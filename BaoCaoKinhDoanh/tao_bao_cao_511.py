"""Tạo báo cáo tổng thể doanh thu (TK 511) theo nhà hàng, qua các tháng và các năm.

Cách dùng:
    python3 tao_bao_cao_511.py "4MFB_Reconcile báo cáo 2026.xlsx" BaoCao_TongThe_511.xlsx

Script đọc sheet "511" theo NHÃN (tên tháng, mã POS) chứ không theo vị trí ô cố định,
nên khi thêm tháng mới / nhà hàng mới vào sheet 511 chỉ cần chạy lại.

Các bước:
  1. Đọc doanh thu Thức ăn + Nước uống của từng POS, từng tháng.
  2. Đối chiếu với bảng TC/TR/TA (cuối sheet 511), tìm số bất thường, công thức tổng sai.
  3. Tự sửa lỗi rõ ràng (số bất thường mà bảng TC/TR/TA cho số khác) và ghi lại.
  4. Xuất file Excel: Tổng quan, Theo tháng, Lũy kế, Tỷ trọng, Thức ăn - Nước uống,
     Kiểm tra dữ liệu, Dữ liệu.
"""

from __future__ import annotations

import re
import statistics
import unicodedata
import sys
from collections import defaultdict
from dataclasses import dataclass

import openpyxl
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

SHEET = "511"
ONLINE_CODE = "ONL"
# Dòng "POS001 - Ăn sáng" được gộp vào nhà hàng POS001 khi xem theo nhà hàng.
BREAKFAST_CODE = "POS001"

# ---------- định dạng ----------
MIL = '#,##0;[Red]-#,##0;"-"'                # số tiền: đồng (VND) đầy đủ
PCT = '0.0%;[Red]-0.0%;"-"'
NAVY = "1F3864"
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
WARN_FILL = PatternFill("solid", fgColor="F8CBAD")
WHITE_BOLD = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


@dataclass(frozen=True)
class Month:
    year: int
    month: int
    col: int  # cột chứa số tiền trong sheet 511

    @property
    def label(self) -> str:
        return f"T{self.month:02d}/{self.year}"


# ======================================================================
# 1. ĐỌC DỮ LIỆU
# ======================================================================

def txt(v) -> str:
    """Chuẩn hoá chữ tiếng Việt (file gốc trộn Unicode dựng sẵn và tổ hợp)."""
    return unicodedata.normalize("NFC", str(v or "")).strip()


def _num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(".", "").replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def find_months(ws) -> list[Month]:
    """Tìm các tháng trên dòng tiêu đề 2, năm lấy từ dòng 1 ('NĂM 2025'...)."""
    years = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        m = re.search(r"(20\d\d)", str(v or ""))
        if m:
            years.append((c, int(m.group(1))))
    months = []
    for c in range(1, ws.max_column + 1):
        m = re.match(r"\s*Tháng\s*0?(\d{1,2})\s*$", txt(ws.cell(2, c).value))
        if not m:
            continue
        # Số tiền nằm ngay cột tiêu đề, hoặc lệch 1 cột (VD: T12/2025 tiêu đề AJ, số ở AK).
        val_col = next(
            (cc for cc in (c, c + 1) if isinstance(_num(ws.cell(3, cc).value), float)
             and _num(ws.cell(3, cc).value) > 1),
            c,
        )
        before = [y for yc, y in years if yc <= val_col]
        # Các cột trước nhãn 'NĂM ...' đầu tiên thuộc năm liền trước (VD: file 2025 có thêm 2024)
        year = before[-1] if before else (years[0][1] - 1 if years else 0)
        months.append(Month(year, int(m.group(1)), val_col))
    return months


def find_section(ws, label: str) -> list[int]:
    """Các dòng POS ngay dưới dòng có cột B = label (đến dòng trống đầu tiên)."""
    start = next(r for r in range(1, ws.max_row + 1)
                 if txt(ws.cell(r, 2).value).lower() == label.lower())
    rows = []
    r = start + 1
    while r <= ws.max_row and ws.cell(r, 2).value not in (None, ""):
        rows.append(r)
        r += 1
    return start, rows


def parse_unit(name: str) -> tuple[str, str]:
    """'POS002 - Tên Lửa' -> ('POS002', 'Tên Lửa'); 'Grab+Shopee' -> ('ONL', ...)."""
    name = txt(name)
    m = re.match(r"(POSA?\d{3})\s*-\s*(.+)", name, re.I)
    if m:
        return m.group(1).upper(), m.group(2).strip()
    return ONLINE_CODE, name


def read_511(path: str):
    wb_v = openpyxl.load_workbook(path, data_only=True)
    wb_f = openpyxl.load_workbook(path)  # để kiểm tra công thức
    ws, wf = wb_v[SHEET], wb_f[SHEET]
    months = find_months(ws)

    # unit key = (code, sub-name). Ăn sáng giữ riêng ở dữ liệu gốc.
    rows = []  # dict: month, code, name, kind ('Thức ăn'/'Nước uống'), value, row
    sections = {}
    for kind in ("Thức ăn", "Nước uống"):
        head, sec_rows = find_section(ws, kind)
        sections[kind] = (head, sec_rows)
        for r in sec_rows:
            code, name = parse_unit(ws.cell(r, 2).value)
            for mo in months:
                v = _num(ws.cell(r, mo.col).value)
                if v is None:
                    continue
                rows.append(dict(month=mo, code=code, name=name, kind=kind, value=v, row=r))

    # Bảng TC / TR / TA (dòng có 'TR' ở tiêu đề)
    tc_head = next(r for r in range(1, ws.max_row + 1)
                   if sum(1 for c in range(1, ws.max_column + 1) if ws.cell(r, c).value == "TR") > 5)
    tr_cols = [c for c in range(1, ws.max_column + 1) if ws.cell(tc_head, c).value == "TR"]
    tc = {}  # (code, month_label) -> TR
    tc_total = {}
    r = tc_head + 1
    while r <= ws.max_row and ws.cell(r, 2).value not in (None, ""):
        label = txt(ws.cell(r, 2).value)
        for i, c in enumerate(tr_cols[: len(months)]):
            v = _num(ws.cell(r, c).value)
            if v is None:
                continue
            if label.lower().startswith("tổng"):
                tc_total[months[i].label] = v
            else:
                code, _ = parse_unit(label)
                tc[(code, months[i].label)] = v
        r += 1

    return dict(ws=ws, wf=wf, months=months, rows=rows, sections=sections,
                tc=tc, tc_total=tc_total)


# ======================================================================
# 2. KIỂM TRA & ĐIỀU CHỈNH
# ======================================================================

def check_and_fix(d):
    ws, wf, months, rows = d["ws"], d["wf"], d["months"], d["rows"]
    warnings = []  # (mức, tháng, đơn vị, nội dung, ô)

    def cell_ref(r, mo):
        return f"{get_column_letter(mo.col)}{r}"

    # 2a. Số bất thường: > 4 lần trung vị các tháng khác của cùng dòng
    by_line = defaultdict(list)
    for x in rows:
        by_line[(x["kind"], x["row"])].append(x)
    for (kind, r), xs in by_line.items():
        for x in xs:
            others = [y["value"] for y in xs if y is not x and y["value"] > 0]
            if len(others) < 3 or x["value"] <= 0:
                continue
            med = statistics.median(others)
            if x["value"] > 4 * med:
                mo = x["month"]
                # Đối chiếu bảng TC/TR/TA
                tc_key = ("POSA001" if "sáng" in x["name"].lower() else x["code"], mo.label)
                tc_val = d["tc"].get(tc_key)
                if tc_val is not None and kind == "Thức ăn":
                    drink = sum(y["value"] for y in rows if y["kind"] == "Nước uống"
                                and y["code"] == x["code"] and y["month"] == mo
                                and "sáng" not in x["name"].lower())
                    fixed = tc_val - drink
                    if abs(fixed - x["value"]) > 1:
                        warnings.append((
                            "ĐÃ SỬA", mo.label, f'{x["code"]} - {x["name"]}',
                            f'Số {x["value"]:,.0f} gấp {x["value"]/med:.0f} lần mức bình thường '
                            f'(~{med:,.0f}). Bảng TC/TR/TA ghi {tc_val:,.0f}. '
                            f'Báo cáo dùng số {fixed:,.0f}. Cần sửa lại ô gốc '
                            f'(vì ô này sai nên tổng doanh thu tháng trong sheet 511 đang bị đội lên '
                            f'{x["value"] - fixed:,.0f}).',
                            cell_ref(r, mo)))
                        x["original"] = x["value"]
                        x["value"] = fixed
                        continue
                warnings.append((
                    "CẦN XEM", mo.label, f'{x["code"]} - {x["name"]}',
                    f'Số {x["value"]:,.0f} gấp {x["value"]/med:.0f} lần mức bình thường (~{med:,.0f}).',
                    cell_ref(r, mo)))

    # 2b. Đối chiếu (Thức ăn + Nước uống) của từng POS với cột TR bảng TC/TR/TA
    agg = defaultdict(float)
    for x in rows:
        code = "POSA001" if "sáng" in x["name"].lower() else x["code"]
        agg[(code, x["month"].label)] += x["value"]
    diffs = defaultdict(list)
    for (code, ml), tr in d["tc"].items():
        mine = agg.get((code, ml), 0.0)
        if abs(mine - tr) > 1000:
            diffs[ml].append((code, mine, tr))
    for ml, items in sorted(diffs.items(), key=lambda kv: (kv[0][-4:], kv[0])):
        online = agg.get((ONLINE_CODE, ml), 0.0)
        gap = sum(m - t for _, m, t in items)
        if online and abs(gap + online) < 1000:
            # Bảng TC/TR/TA đã cộng Grab+Shopee vào từng POS; sheet 511 tách riêng dòng Online.
            warnings.append(("THÔNG TIN", ml, ", ".join(c for c, _, _ in items),
                             f"Bảng TC/TR/TA cộng doanh thu Grab+Shopee ({online:,.0f}) vào từng POS, "
                             "sheet 511 tách riêng dòng Online. Tổng vẫn khớp, không cần sửa.", ""))
            continue
        for code, mine, tr in items:
            warnings.append(("LỆCH", ml, code,
                             f"511 (thức ăn + nước uống) = {mine:,.0f}, bảng TC/TR/TA = {tr:,.0f}, "
                             f"chênh {mine - tr:,.0f}.", ""))

    # 2c. Công thức tổng trong sheet 511: số gõ tay hoặc SUM thiếu dòng
    for kind, (head, sec_rows) in d["sections"].items():
        for mo in months:
            f = wf.cell(head, mo.col).value
            ref = cell_ref(head, mo)
            filled = [r for r in sec_rows if _num(ws.cell(r, mo.col).value)]
            if not (isinstance(f, str) and f.startswith("=")):
                typed = _num(ws.cell(head, mo.col).value) or 0
                detail = sum(_num(ws.cell(r, mo.col).value) or 0 for r in sec_rows)
                state = ("hiện đang khớp với chi tiết, nhưng nên đổi sang công thức SUM để tránh sai khi sửa số"
                         if abs(typed - detail) < 1000 else
                         f"KHÔNG khớp với cộng chi tiết ({detail:,.0f}), chênh {typed - detail:,.0f}")
                warnings.append(("CÔNG THỨC", mo.label, f"Tổng {kind}",
                                 f"Ô tổng là số gõ tay ({typed:,.0f}), {state}.", ref))
                continue
            m = re.search(r"SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)", f.upper())
            if m:
                r1, r2 = int(m.group(2)), int(m.group(4))
                missed = [r for r in filled if not (r1 <= r <= r2)]
                if missed:
                    names = ", ".join(txt(ws.cell(r, 2).value) for r in missed)
                    warnings.append(("CÔNG THỨC", mo.label, f"Tổng {kind}",
                                     f"Công thức {f} bỏ sót: {names}.", ref))

    # 2d. Tổng doanh thu dòng 3 so với tổng chi tiết (sau khi sửa)
    for mo in months:
        stated = _num(ws.cell(3, mo.col).value) or 0
        detail = sum(x.get("original", x["value"]) for x in rows if x["month"] == mo)
        if abs(stated - detail) > 1000:
            warnings.append(("LỆCH", mo.label, "Tổng doanh thu (dòng 3)",
                             f"Sheet ghi {stated:,.0f}, cộng chi tiết các POS = {detail:,.0f}, "
                             f"chênh {stated - detail:,.0f}.", cell_ref(3, mo)))
    return warnings


# ======================================================================
# 2b. SHEET 521 – CÁC KHOẢN GIẢM TRỪ DOANH THU
# ======================================================================

SHEET_521 = "521"
# Thành phần giảm trừ: (khoá, nhãn hiển thị, đoạn chữ nhận diện dòng ở cột B)
PARTS_521 = [
    ("mkt", "Marketing", "bp marketing"),
    ("ns", "Nhân sự", "bp nhân sự"),
    ("onl", "Online", "- online"),
    ("tra", "Hàng trả lại", "trả lại hàng"),
    # Tháng chỉ có số tổng, chưa tách loại (VD: T01–T04/2025 trong file tháng 12.2025)
    ("chua", "Chưa tách loại", None),
]


def pos_code(label) -> str | None:
    """'POS1' / 'POS001' -> 'POS001'; 'TỔNG' -> None."""
    m = re.match(r"POS0*(\d+)$", txt(label).upper().replace(" ", ""))
    return f"POS{int(m.group(1)):03d}" if m else None


def read_521(path: str, d511) -> dict | None:
    """Đọc sheet 521: giảm trừ theo tháng × POS, tách Marketing / Nhân sự / Online / Hàng trả lại.

    Tiêu đề tháng trong sheet 521 không ghi năm, nên năm được suy ra bằng cách so dòng
    'Tổng doanh thu bán lẩu' (cột TỔNG) với tổng doanh thu tháng của sheet 511.
    """
    wb_v = openpyxl.load_workbook(path, data_only=True)
    if SHEET_521 not in wb_v.sheetnames:
        return None
    ws = wb_v[SHEET_521]
    wf = openpyxl.load_workbook(path)[SHEET_521]

    # Dòng tiêu đề tháng và dòng tiêu đề POS
    month_row = next(r for r in range(1, 10)
                     if any(re.match(r"Tháng\s*\d", txt(ws.cell(r, c).value))
                            for c in range(1, ws.max_column + 1)))
    pos_row = month_row + 1

    # Các khối tháng: {month_no, cols: {POS: col}, total_col}
    blocks = []
    for c in range(1, ws.max_column + 1):
        m = re.match(r"Tháng\s*0?(\d{1,2})\s*$", txt(ws.cell(month_row, c).value))
        if m:
            blocks.append(dict(month=int(m.group(1)), cols={}, total_col=None, start=c))
    for i, b in enumerate(blocks):
        end = blocks[i + 1]["start"] if i + 1 < len(blocks) else ws.max_column + 1
        for c in range(b["start"], end):
            h = txt(ws.cell(pos_row, c).value)
            if pos_code(h):
                b["cols"][pos_code(h)] = c
            elif h.upper().startswith("TỔNG"):
                b["total_col"] = c
                break

    # Các dòng cần đọc (nhận diện theo chữ ở cột B)
    def find_row(pred, start=1, stop=None):
        for r in range(start, (stop or ws.max_row) + 1):
            if pred(txt(ws.cell(r, 2).value).lower()):
                return r
        return None

    total_row = find_row(lambda s: s.startswith("tổng các khoản giảm trừ"))
    part_rows = {k: find_row(lambda s, key=key: key in s, start=total_row, stop=total_row + 8)
                 if key else None for k, _, key in PARTS_521}
    dt_row = find_row(lambda s: s.startswith("tổng doanh thu bán lẩu"))
    mkt_head = find_row(lambda s: s == "bộ phận marketing")
    ns_head = find_row(lambda s: s == "bộ phận nhân sự")

    # Suy ra năm: tháng giảm dần => sang năm mới
    def assign(y0):
        out, y, prevm = [], y0, None
        for b in blocks:
            if prevm is not None and b["month"] <= prevm:
                y += 1
            out.append(y)
            prevm = b["month"]
        return out

    tot511 = defaultdict(float)
    for x in d511["rows"]:
        tot511[x["month"].label] += x["value"]
    best = None
    for y0 in range(min(m.year for m in d511["months"]) - 1, max(m.year for m in d511["months"]) + 1):
        ys = assign(y0)
        score = 0
        for b, y in zip(blocks, ys):
            v = _num(ws.cell(dt_row, b["total_col"]).value) if dt_row and b["total_col"] else None
            ref = tot511.get(f"T{b['month']:02d}/{y}")
            if v and ref and abs(v - ref) <= 0.005 * ref:
                score += 1
        if best is None or score > best[0]:
            best = (score, y0)
    years = assign(best[1])

    ded = {}        # (code, label) -> {mkt, ns, onl, tra, total}
    months = []
    warnings = []
    for b, y in zip(blocks, years):
        label = f"T{b['month']:02d}/{y}"
        months.append(label)
        col_tot = defaultdict(float)
        for code, c in b["cols"].items():
            parts = {k: (_num(ws.cell(r, c).value) or 0.0) if r else 0.0 for k, r in part_rows.items()}
            stated = _num(ws.cell(total_row, c).value) or 0.0
            if not any(parts.values()) and stated:
                # Chỉ có dòng tổng, các dòng Marketing / Nhân sự để trống
                parts["chua"] = stated
            parts["total"] = sum(parts.values())
            ded[(code, label)] = parts
            for k, v in parts.items():
                col_tot[k] += v
            ref = f"{get_column_letter(c)}{total_row}"
            if abs(stated - parts["total"]) > 1:
                warnings.append(("LỆCH", label, f"521 – {code}",
                                 f"Dòng 'Tổng các khoản giảm trừ' ghi {stated:,.0f}, cộng Marketing + Nhân sự "
                                 f"+ Online + Trả lại = {parts['total']:,.0f}. Báo cáo dùng số cộng chi tiết.", ref))
            # Dòng tổng Marketing so với chi tiết từng chương trình
            if mkt_head and ns_head and part_rows["mkt"] and not parts["chua"] and txt(ws.cell(mkt_head - 1, c).value) == txt(ws.cell(pos_row, c).value):
                detail = sum(_num(ws.cell(r, c).value) or 0.0 for r in range(mkt_head + 1, ns_head)
                             if isinstance(ws.cell(r, c).value, (int, float)))
                # Chương trình giao hàng online nằm trong chi tiết Marketing nhưng được tách sang dòng Online
                if abs(detail - parts["mkt"]) > 1 and abs(detail - parts["mkt"] - parts["onl"]) > 1:
                    warnings.append(("LỆCH", label, f"521 – {code} – Marketing",
                                     f"Dòng tổng Marketing ghi {parts['mkt']:,.0f}, cộng chi tiết các chương trình "
                                     f"= {detail:,.0f}, chênh {parts['mkt'] - detail:,.0f}.",
                                     f"{get_column_letter(c)}{part_rows['mkt']}"))
        # Cột TỔNG của tháng
        if b["total_col"]:
            tc = b["total_col"]
            stated = _num(ws.cell(total_row, tc).value) or 0.0
            if abs(stated - col_tot["total"]) > 1:
                warnings.append(("LỆCH", label, "521 – cột TỔNG",
                                 f"Cột TỔNG ghi {stated:,.0f}, cộng các POS = {col_tot['total']:,.0f}.",
                                 f"{get_column_letter(tc)}{total_row}"))
            f = wf.cell(total_row, tc).value
            mm = re.search(r"SUM\(([A-Z]+)\d+:([A-Z]+)\d+\)", str(f or "").upper())
            c1, c2 = (column_index_from_string(mm.group(1)), column_index_from_string(mm.group(2))) if mm else (0, 0)
            if mm and c1 != c2 and c2 >= tc >= c1:
                warnings.append(("CÔNG THỨC", label, "521 – cột TỔNG",
                                 f"Công thức {f} tự cộng cả cột TỔNG của chính nó. Số hiện vẫn đúng nhưng nên "
                                 f"sửa thành =SUM({get_column_letter(min(b['cols'].values()))}{total_row}:"
                                 f"{get_column_letter(max(b['cols'].values()))}{total_row}).",
                                 f"{get_column_letter(tc)}{total_row}"))
    if best[0] < len(blocks) // 2:
        warnings.append(("CẦN XEM", months[0], "521 – năm",
                         f"Không xác định chắc năm của các tháng trong sheet 521 (chỉ khớp {best[0]}/{len(blocks)} "
                         f"tháng với sheet 511). Đang hiểu tháng đầu tiên là {months[0]}.", ""))
    split = sorted({lbl for (_, lbl), p in ded.items() if p["chua"]}, key=lambda l: (l[3:], l[:3]))
    if split:
        warnings.append(("THÔNG TIN", f"{split[0]}–{split[-1]}", "521",
                         f"Các tháng {', '.join(split)} chỉ có số tổng giảm trừ, chưa tách Marketing / Nhân sự "
                         "nên báo cáo xếp vào loại 'Chưa tách loại'.", ""))
    return dict(ded=ded, months=months, warnings=warnings)


# ======================================================================
# 3. TỔNG HỢP
# ======================================================================

def build_frame(d):
    rows, months = d["rows"], d["months"]
    names = {}
    for x in rows:  # tên nhà hàng lấy từ dòng Thức ăn (không phải 'Ăn sáng')
        if "sáng" not in x["name"].lower():
            names.setdefault(x["code"], x["name"])
    names[ONLINE_CODE] = "Online (Grab + Shopee)"

    food = defaultdict(float)
    drink = defaultdict(float)
    for x in rows:
        key = (x["code"], x["month"].label)
        (food if x["kind"] == "Thức ăn" else drink)[key] += x["value"]

    order = sorted(names, key=lambda c: (c == ONLINE_CODE, c))
    units = [(c, names[c]) for c in order]
    total = {(c, m.label): food[(c, m.label)] + drink[(c, m.label)] for c, _ in units for m in months}
    years = sorted({m.year for m in months})

    # 521 và doanh thu thuần (chỉ tính cho các tháng sheet 521 có số liệu)
    d521 = d.get("d521")
    ded, ded_parts, net = {}, {k: {} for k, _, _ in PARTS_521}, {}
    months_521 = []
    if d521:
        have = set(d521["months"])
        months_521 = [m for m in months if m.label in have]
        for m in months_521:
            for c, _ in units:
                p = d521["ded"].get((c, m.label))
                ded[(c, m.label)] = p["total"] if p else 0.0
                for k, _, _ in PARTS_521:
                    ded_parts[k][(c, m.label)] = p[k] if p else 0.0
                net[(c, m.label)] = total[(c, m.label)] - ded[(c, m.label)]
    return dict(units=units, months=months, food=food, drink=drink, total=total, years=years,
                ded=ded, ded_parts=ded_parts, net=net, months_521=months_521)


# ======================================================================
# 4. XUẤT EXCEL
# ======================================================================

def style_header(ws, row, c1, c2, fill=HEAD_FILL, font=WHITE_BOLD):
    for c in range(c1, c2 + 1):
        cell = ws.cell(row, c)
        cell.fill, cell.font, cell.alignment, cell.border = fill, font, CENTER, BORDER


def style_body(ws, r1, r2, c1, c2, fmt=MIL):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            cell.border = BORDER
            v = cell.value
            if c > 2 and (isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith("="))):
                cell.number_format = fmt


def style_total(ws, row, c1, c2):
    for c in range(c1, c2 + 1):
        ws.cell(row, c).fill = TOTAL_FILL
        ws.cell(row, c).font = BOLD


def title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=16, color=NAVY)
    ws["A2"] = sub
    ws["A2"].font = Font(italic=True, color="595959")


def unit_label(code, name):
    return name if code == ONLINE_CODE else f"{code} - {name}"


def write_report(fr, warnings, out_path, src_name):
    units, months, total = fr["units"], fr["months"], fr["total"]
    years = fr["years"]
    last = months[-1]
    cur, prev = years[-1], years[-2] if len(years) > 1 else None
    ytd_months = [m.month for m in months if m.year == cur]
    ytd_label = f"T01–T{max(ytd_months):02d}"

    def ysum(code, year, upto=12, src=total):
        return sum(src.get((code, f"T{m:02d}/{year}"), 0.0) for m in range(1, upto + 1))

    n_units = len(units)
    wb = openpyxl.Workbook()

    # ------------------------------------------------------------------ Tổng quan
    ws = wb.active
    ws.title = "Tổng quan"
    ded, net, m521 = fr["ded"], fr["net"], fr["months_521"]
    has521 = bool(m521)
    parts_used = [p for p in PARTS_521 if any(fr["ded_parts"][p[0]].values())]  # bỏ loại không phát sinh
    title(ws, "BÁO CÁO TỔNG THỂ DOANH THU THEO NHÀ HÀNG (511 – 521 – DOANH THU THUẦN)",
          f"Dữ liệu 511: T{months[0].month:02d}/{months[0].year} – {last.label}"
          + (f"  •  521: {m521[0].label} – {m521[-1].label}" if has521 else "")
          + f"  •  ĐVT: đồng (VND)  •  Nguồn: {src_name}")

    # KPI
    tot_prev_full = sum(ysum(c, prev) for c, _ in units) if prev else 0
    tot_prev_ytd = sum(ysum(c, prev, max(ytd_months)) for c, _ in units) if prev else 0
    tot_cur_ytd = sum(ysum(c, cur) for c, _ in units)
    tot_all = sum(total.values())
    kpis = [
        (f"Doanh thu năm {prev}", tot_prev_full, MIL),
        (f"Lũy kế {cur} ({ytd_label})", tot_cur_ytd, MIL),
        (f"511 – Cùng kỳ {prev} ({ytd_label})", tot_prev_ytd, MIL),
        ("511 – Tăng trưởng cùng kỳ", tot_cur_ytd / tot_prev_ytd - 1 if tot_prev_ytd else None, PCT),
        (f"511 – Lũy kế ({months[0].label} – {last.label})", tot_all, MIL),
    ]
    ded_cur = sum(ysum(c, cur, src=ded) for c, _ in units) if has521 else 0
    net_cur = sum(ysum(c, cur, src=net) for c, _ in units) if has521 else 0
    GREEN = PatternFill("solid", fgColor="385723")
    ORANGE = PatternFill("solid", fgColor="C55A11")
    # Phần năm trước có số 521 (VD chỉ T12/2025)
    prev521 = [m for m in m521 if m.year == prev] if has521 else []
    if len(prev521) == 12:
        prev521_lbl = f"Năm {prev}"
    elif len(prev521) > 1:
        prev521_lbl = f"T{prev521[0].month:02d}–T{prev521[-1].month:02d}/{prev}"
    elif prev521:
        prev521_lbl = prev521[0].label
    else:
        prev521_lbl = None
    all521_lbl = f"{m521[0].label} – {m521[-1].label}" if has521 else ""
    # Cùng kỳ năm trước cho 521 / DT thuần: chỉ khi 521 năm trước có đủ các tháng tương ứng
    cmp521 = [m for m in prev521 if m.month in ytd_months]
    if len(cmp521) != len(ytd_months):
        cmp521 = []

    def psum(src, code=None, ms=None):
        cs = [code] if code else [c for c, _ in units]
        return sum(src.get((c, m.label), 0) for c in cs for m in ms)

    kpis[0] = (f"511 – Doanh thu năm {prev}", tot_prev_full, MIL)
    kpis[1] = (f"511 – Lũy kế {cur} ({ytd_label})", tot_cur_ytd, MIL)
    kpi_rows = [(4, kpis, HEAD_FILL)]
    if has521:
        ded_all = psum(ded, ms=m521)
        net_all = psum(net, ms=m521)
        k521 = [(f"521 – {prev521_lbl}", psum(ded, ms=prev521), MIL)] if prev521 else []
        kn = [(f"511−521 – {prev521_lbl}", psum(net, ms=prev521), MIL)] if prev521 else []
        kpi_rows.append((7, k521 + [
            (f"521 – Lũy kế {cur} ({ytd_label})", ded_cur, MIL),
            (f"% 521 / 511 ({cur})", ded_cur / tot_cur_ytd if tot_cur_ytd else None, PCT),
            (f"521 – Lũy kế ({all521_lbl})", ded_all, MIL),
        ], ORANGE))
        net_prev_ytd = psum(net, ms=cmp521) if cmp521 else 0
        kpi_rows.append((10, kn + [
            (f"511−521 – Lũy kế {cur} ({ytd_label})", net_cur, MIL),
        ] + ([("511−521 – Tăng trưởng cùng kỳ", net_cur / net_prev_ytd - 1, PCT)] if net_prev_ytd else []) + [
            (f"% DT thuần / 511 ({cur})", net_cur / tot_cur_ytd if tot_cur_ytd else None, PCT),
            (f"511−521 – Lũy kế ({all521_lbl})", net_all, MIL),
        ], GREEN))
    for kr, items, fill in kpi_rows:
        for i, (k, v, fmt) in enumerate(items):
            c = 1 + i * 2
            ws.merge_cells(start_row=kr, start_column=c, end_row=kr, end_column=c + 1)
            ws.merge_cells(start_row=kr + 1, start_column=c, end_row=kr + 1, end_column=c + 1)
            ws.cell(kr, c, k).font = Font(bold=True, color="FFFFFF")
            ws.cell(kr, c).fill = fill
            ws.cell(kr, c).alignment = CENTER
            cell = ws.cell(kr + 1, c, v)
            cell.number_format = fmt
            cell.font = Font(bold=True, size=14, color=NAVY)
            cell.alignment = CENTER
            cell.fill = SUB_FILL
        ws.row_dimensions[kr].height = 32
        ws.row_dimensions[kr + 1].height = 36

    def write_table(start, heading, fill, hdr, rows_vals, money, pct, ints=(), sums=(), total_vals=None):
        """Bảng theo nhà hàng: dòng tiêu đề mục, dòng tiêu đề cột, các nhà hàng, dòng TỔNG CỘNG."""
        ws.cell(start, 1, heading).font = Font(bold=True, color=fill.fgColor.rgb[-6:], size=12)
        hr = start + 1
        for i, h in enumerate(hdr, 1):
            ws.cell(hr, i, h)
        style_header(ws, hr, 1, len(hdr), fill=fill)
        ws.row_dimensions[hr].height = 36
        r = hr + 1
        for vals in rows_vals:
            for i, v in enumerate(vals, 1):
                ws.cell(r, i, v)
            r += 1
        lr = r - 1
        ws.cell(r, 2, "TỔNG CỘNG")
        for c in sums:
            L = get_column_letter(c)
            ws.cell(r, c, f"=SUM({L}{hr+1}:{L}{lr})")
        for c, v in (total_vals or {}).items():
            ws.cell(r, c, v)
        style_body(ws, hr + 1, r, 1, len(hdr))
        for rr in range(hr + 1, r + 1):
            for c in money:
                ws.cell(rr, c).number_format = MIL
            for c in pct:
                ws.cell(rr, c).number_format = PCT
                ws.cell(rr, c).alignment = Alignment(horizontal="right")
            for c in ints:
                ws.cell(rr, c).number_format = "0"
        style_total(ws, r, 1, len(hdr))
        return hr, lr, r

    # ---- Bảng 1: 511
    hdr = ["Mã", "Nhà hàng",
           f"Năm {prev}", f"{ytd_label}/{prev}", f"{ytd_label}/{cur}", "Tăng trưởng cùng kỳ",
           f"Tỷ trọng {prev}", f"Tỷ trọng {cur}", "Lũy kế toàn bộ", "Tỷ trọng lũy kế",
           "Số tháng hoạt động", "Bình quân / tháng"]
    rows1 = []
    for code, name in units:
        p_full = ysum(code, prev) if prev else 0
        p_ytd = ysum(code, prev, max(ytd_months)) if prev else 0
        c_ytd = ysum(code, cur)
        allv = sum(total.get((code, m.label), 0) for m in months)
        active = sum(1 for m in months if total.get((code, m.label), 0) > 0)
        rows1.append([code, name, p_full, p_ytd, c_ytd,
                      (c_ytd / p_ytd - 1) if p_ytd else ("Mới" if c_ytd else None),
                      p_full / tot_prev_full if tot_prev_full else None,
                      c_ytd / tot_cur_ytd if tot_cur_ytd else None,
                      allv, allv / tot_all if tot_all else None,
                      active, allv / active if active else None])
    T1 = (13 if has521 else 7)
    H, last_row, total_row = write_table(
        T1, "1. DOANH THU BÁN HÀNG (TK 511)", HEAD_FILL, hdr, rows1,
        money=(3, 4, 5, 9, 12), pct=(6, 7, 8, 10), ints=(11,), sums=(3, 4, 5, 9),
        total_vals={7: 1, 8: 1, 10: 1})
    ws.cell(total_row, 6, f"=IFERROR(E{total_row}/D{total_row}-1,\"\")")
    note_r = total_row + 2

    if has521:
        # Bảng theo nhà hàng chỉ tách các loại phát sinh trong năm hiện tại
        parts_cur = [p for p in parts_used
                     if any(v for (_, ml), v in fr["ded_parts"][p[0]].items() if ml.endswith(f"/{cur}"))]
        parts_lbl = [lbl for _, lbl, _ in parts_cur]
        # ---- Bảng 2: 521
        hdr2 = (["Mã", "Nhà hàng"] + ([f"521 {prev521_lbl}"] if prev521 else [])
                + [f"521 {ytd_label}/{cur}"] + [f"– {x}" for x in parts_lbl]
                + [f"% 521 / 511 ({cur})", f"Tỷ trọng {cur}", f"Lũy kế ({all521_lbl})", "Tỷ trọng lũy kế"])
        rows2 = []
        for code, name in units:
            d_cur = ysum(code, cur, src=ded)
            d_all = psum(ded, code, m521)
            rows2.append([code, name] + ([psum(ded, code, prev521)] if prev521 else [])
                         + [d_cur] + [ysum(code, cur, src=fr["ded_parts"][k]) for k, _, _ in parts_cur]
                         + [d_cur / ysum(code, cur) if ysum(code, cur) else None,
                            d_cur / ded_cur if ded_cur else None,
                            d_all, d_all / ded_all if ded_all else None])
        off = 1 if prev521 else 0
        c_cur = 3 + off
        c_pct = c_cur + 1 + len(parts_cur)
        c_all = c_pct + 2
        money2 = tuple(range(3, c_pct)) + (c_all,)
        _, _, tr2 = write_table(
            total_row + 3, "2. GIẢM TRỪ DOANH THU (TK 521)", ORANGE, hdr2, rows2,
            money=money2, pct=(c_pct, c_pct + 1, c_all + 1), sums=money2,
            total_vals={c_pct: ded_cur / tot_cur_ytd if tot_cur_ytd else None, c_pct + 1: 1, c_all + 1: 1})

        # ---- Bảng 3: DT thuần (có cùng kỳ năm trước nếu 521 năm trước đủ các tháng tương ứng)
        n_cur = len([m for m in m521 if m.year == cur])
        cols3 = [("Mã", None), ("Nhà hàng", None)]
        if prev521:
            cols3.append((f"511−521 {prev521_lbl}", "money"))
        if cmp521:
            cols3.append((f"511−521 {ytd_label}/{prev}", "money"))
        cols3.append((f"511−521 {ytd_label}/{cur}", "money"))
        if cmp521:
            cols3.append(("Tăng trưởng cùng kỳ", "growth"))
        cols3 += [(f"% DT thuần / 511 ({cur})", "pct"), (f"Tỷ trọng {cur}", "pct1"),
                  (f"Lũy kế ({all521_lbl})", "money"), ("Tỷ trọng lũy kế", "pct1"),
                  (f"Bình quân / tháng {cur}", "avg")]
        rows3 = []
        for code, name in units:
            n_c = ysum(code, cur, src=net)
            n_p = psum(net, code, cmp521)
            n_all = psum(net, code, m521)
            active = sum(1 for m in m521 if m.year == cur and total.get((code, m.label), 0) > 0)
            vals = {"money": iter([psum(net, code, prev521)] * bool(prev521) + [n_p] * bool(cmp521)
                                  + [n_c, n_all]),
                    "growth": iter([(n_c / n_p - 1) if n_p else ("Mới" if n_c else None)]),
                    "pct": iter([n_c / ysum(code, cur) if ysum(code, cur) else None]),
                    "pct1": iter([n_c / net_cur if net_cur else None, n_all / net_all if net_all else None]),
                    "avg": iter([n_c / active if active else None])}
            rows3.append([code, name] + [next(vals[k]) for _, k in cols3[2:]])
        idx = {k: [i for i, (_, kk) in enumerate(cols3, 1) if kk == k] for k in ("money", "growth", "pct", "pct1", "avg")}
        c3 = [i for i, (h, _) in enumerate(cols3, 1) if h == f"511−521 {ytd_label}/{cur}"][0]
        tv = {i: 1 for i in idx["pct1"]}
        tv[idx["pct"][0]] = net_cur / tot_cur_ytd if tot_cur_ytd else None
        tv[idx["avg"][0]] = net_cur / n_cur if n_cur else None
        _, _, tr3 = write_table(
            tr2 + 3, "3. DOANH THU THUẦN = 511 − 521", GREEN, [h for h, _ in cols3], rows3,
            money=tuple(idx["money"] + idx["avg"]), pct=tuple(idx["pct"] + idx["pct1"] + idx["growth"]),
            sums=tuple(idx["money"]), total_vals=tv)
        if cmp521:
            g = idx["growth"][0]
            Lp, Lc = get_column_letter(c3 - 1), get_column_letter(c3)
            ws.cell(tr3, g, f'=IFERROR({Lc}{tr3}/{Lp}{tr3}-1,"")')
        for rr in range(tr2 + 5, tr3 + 1):
            ws.cell(rr, c3).font = BOLD
        note_r = tr3 + 2
    notes = [
        "Ghi chú:",
        "• Bảng số liệu tính bằng đồng (VND). Riêng trục biểu đồ hiển thị theo triệu đồng cho dễ đọc.",
        f"• POS001 gồm cả doanh thu Ăn sáng. Tăng trưởng cùng kỳ = {ytd_label}/{cur} so với {ytd_label}/{prev}.",
        "• 'Mới' = nhà hàng chưa có doanh thu cùng kỳ năm trước.",
        (f"• DT thuần = Doanh thu 511 trừ các khoản giảm trừ 521 (Marketing, Nhân sự, Online, hàng trả lại). "
         + (f"Sheet 521 chỉ có số liệu từ {m521[0].label}, nên các tháng trước đó chưa tính được 521 và DT thuần."
            if m521[0].label != months[0].label else
            "Các tháng chỉ có số tổng giảm trừ (chưa tách Marketing / Nhân sự) xếp vào cột 'Chưa tách loại'.")
         if has521 else "• Không tìm thấy sheet 521 trong file nguồn nên chưa tính DT thuần."),
        f"• Có {sum(1 for w in warnings if w[0]=='ĐÃ SỬA')} số sai đã được sửa trong báo cáo và "
        f"{sum(1 for w in warnings if w[0] not in ('ĐÃ SỬA','THÔNG TIN'))} điểm cần kế toán rà soát — xem sheet 'Kiểm tra dữ liệu'.",
    ]
    for i, t in enumerate(notes):
        ws.cell(note_r + i, 1, t).font = BOLD if i == 0 else Font(italic=True, color="595959")

    widths = [9, 26, 17, 17, 17, 15, 15, 15, 18, 13, 13, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C1"  # giữ cột Mã, Nhà hàng khi cuộn ngang

    # Biểu đồ: so sánh cùng kỳ theo nhà hàng
    ch = BarChart()
    ch.type = "bar"
    ch.title = f"Doanh thu {ytd_label}: {prev} vs {cur} (triệu đồng)"
    ch.add_data(Reference(ws, min_col=4, max_col=5, min_row=H, max_row=last_row), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=H + 1, max_row=last_row))
    ch.y_axis.numFmt = "#,##0,,"
    ch.y_axis.majorGridlines = None
    ch.x_axis.scaling.orientation = "maxMin"
    ch.x_axis.tickLblSkip = 1
    ch.height, ch.width = 13, 18
    ch.legend.position = "b"
    ws.add_chart(ch, f"A{note_r + 7}")

    pie = PieChart()
    pie.title = f"Tỷ trọng doanh thu lũy kế toàn bộ"
    pie.add_data(Reference(ws, min_col=9, min_row=H + 1, max_row=last_row - 1))  # bỏ Online (quá nhỏ)
    pie.set_categories(Reference(ws, min_col=2, min_row=H + 1, max_row=last_row - 1))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLeaderLines = True
    pie.height, pie.width = 10, 14
    ws.add_chart(pie, f"H{note_r + 7}")

    # ------------------------------------------------------------------ Theo tháng
    def month_sheet(name, heading, getter, fmt=MIL, add_year_totals=True, total_row_label="TỔNG CỘNG",
                    mlist=None, head_fill=HEAD_FILL):
        mlist = mlist or months
        s = wb.create_sheet(name)
        title(s, heading, f"ĐVT: {'đồng (VND)' if fmt == MIL else '%'}  •  {mlist[0].label} – {mlist[-1].label}")
        HR = 4
        s.cell(HR, 1, "Mã")
        s.cell(HR, 2, "Nhà hàng")
        cols = []
        c = 3
        for y in sorted({m.year for m in mlist}):
            ym = [m for m in mlist if m.year == y]
            for m in ym:
                s.cell(HR, c, m.label)
                cols.append(("m", m, c))
                c += 1
            if add_year_totals and (y == cur or len(ym) > 1):  # năm chỉ có 1 tháng thì không cần cột cộng
                if y == cur:
                    lab = f"Lũy kế {y}"
                elif len(ym) == 12:
                    lab = f"Cả năm {y}"
                else:
                    lab = f"Cộng {y} (T{ym[0].month:02d}–T{ym[-1].month:02d})" if len(ym) > 1 else f"Cộng {y} (T{ym[0].month:02d})"
                s.cell(HR, c, lab)
                cols.append(("y", y, c))
                c += 1
        last_c = c - 1
        style_header(s, HR, 1, last_c, fill=head_fill)
        for kind, obj, cc in cols:
            if kind == "y":
                s.cell(HR, cc).fill = PatternFill("solid", fgColor="C00000")
        rr = HR + 1
        for code, uname in units:
            s.cell(rr, 1, code)
            s.cell(rr, 2, uname)
            for kind, obj, cc in cols:
                v = getter(code, obj) if kind == "m" else getter(code, ("year", obj))
                s.cell(rr, cc, v)
            rr += 1
        lr = rr - 1
        if total_row_label:
            s.cell(rr, 2, total_row_label)
            for kind, obj, cc in cols:
                L = get_column_letter(cc)
                v = getter(None, obj) if kind == "m" else getter(None, ("year", obj))
                s.cell(rr, cc, v if fmt != MIL else f"=SUM({L}{HR+1}:{L}{lr})")
            style_total(s, rr, 1, last_c)
        style_body(s, HR + 1, rr, 1, last_c, fmt)
        for kind, obj, cc in cols:
            if kind == "y":
                for x in range(HR + 1, rr + 1):
                    s.cell(x, cc).font = BOLD
        s.column_dimensions["A"].width = 9
        s.column_dimensions["B"].width = 26
        for cc in range(3, last_c + 1):
            s.column_dimensions[get_column_letter(cc)].width = 16 if fmt == MIL else 14
        s.freeze_panes = s.cell(HR + 1, 3)
        return s, HR, lr, rr, cols

    def tot_get(code, obj):
        if isinstance(obj, tuple):
            y = obj[1]
            return ysum(code, y) if code else sum(ysum(c, y) for c, _ in units)
        if code is None:
            return sum(total.get((c, obj.label), 0) for c, _ in units)
        return total.get((code, obj.label), 0) or None

    def src_get(src):
        def g(code, obj):
            if isinstance(obj, tuple):
                y = obj[1]
                cs = [code] if code else [c for c, _ in units]
                return sum(src.get((c, m.label), 0) for c in cs for m in m521 if m.year == y) or None
            if code is None:
                return sum(src.get((c, obj.label), 0) for c, _ in units)
            return src.get((code, obj.label), 0) or None
        return g

    # Theo tháng: 3 khối xếp chồng (511 trên, 521 dưới, rồi 511 − 521), cột tháng thẳng hàng
    s = wb.create_sheet("Theo tháng")
    title(s, "DOANH THU THEO THÁNG – THEO NHÀ HÀNG (511 – 521 – DT THUẦN)",
          f"ĐVT: đồng (VND)  •  511: {months[0].label} – {last.label}"
          + (f"  •  521: {m521[0].label} – {m521[-1].label}"
             + (" (trước đó chưa có số liệu 521)" if m521[0].label != months[0].label else "") if has521 else ""))
    tcols = []
    c = 3
    for y in years:
        ym = [m for m in months if m.year == y]
        for m in ym:
            tcols.append(("m", m, c))
            c += 1
        tcols.append(("y", y, c))
        c += 1
    t_last = c - 1

    def year_label(y):
        n = len([m for m in months if m.year == y])
        return f"Cả năm {y}" if (n == 12 and y != cur) else f"Lũy kế {y}"

    def month_block(start, heading, fill, getter, avail=None):
        s.cell(start, 1, heading).font = Font(bold=True, color=fill.fgColor.rgb[-6:], size=12)
        hr = start + 1
        s.cell(hr, 1, "Mã")
        s.cell(hr, 2, "Nhà hàng")
        for kind, obj, cc in tcols:
            s.cell(hr, cc, obj.label if kind == "m" else year_label(obj))
        style_header(s, hr, 1, t_last, fill=fill)
        for kind, obj, cc in tcols:
            if kind == "y":
                s.cell(hr, cc).fill = PatternFill("solid", fgColor="C00000")

        def ok(kind, obj):  # cột có số liệu không
            if avail is None:
                return True
            if kind == "m":
                return obj.label in avail
            return all(m.label in avail for m in months if m.year == obj)

        rr = hr + 1
        for code, uname in units:
            s.cell(rr, 1, code)
            s.cell(rr, 2, uname)
            for kind, obj, cc in tcols:
                if ok(kind, obj):
                    s.cell(rr, cc, getter(code, obj) if kind == "m" else getter(code, ("year", obj)))
            rr += 1
        lr = rr - 1
        s.cell(rr, 2, "TỔNG CỘNG")
        for kind, obj, cc in tcols:
            if ok(kind, obj):
                L = get_column_letter(cc)
                s.cell(rr, cc, f"=SUM({L}{hr+1}:{L}{lr})")
        style_total(s, rr, 1, t_last)
        style_body(s, hr + 1, rr, 1, t_last)
        for kind, obj, cc in tcols:
            for x in range(hr + 1, rr + 1):
                s.cell(x, cc).number_format = MIL
                if kind == "y":
                    s.cell(x, cc).font = BOLD
        return hr, lr, rr

    _, _, tr = month_block(4, "1. DOANH THU BÁN HÀNG (TK 511)", HEAD_FILL, tot_get)
    if has521:
        avail = {m.label for m in m521}
        _, _, tr = month_block(tr + 3, "2. GIẢM TRỪ DOANH THU (TK 521)", ORANGE, src_get(ded), avail)
        # 521 theo loại – toàn hệ thống (cùng cột tháng)
        start = tr + 2
        s.cell(start, 2, "521 theo loại – toàn hệ thống").font = Font(bold=True, italic=True, color="C55A11")
        for j, (k, lbl, _) in enumerate(parts_used):
            rr = start + 1 + j
            s.cell(rr, 2, f"– {lbl}")
            for kind, obj, cc in tcols:
                ms = [obj] if kind == "m" else [m for m in months if m.year == obj]
                if all(m.label in avail for m in ms):
                    s.cell(rr, cc, sum(fr["ded_parts"][k].get((c, m.label), 0) for c, _ in units for m in ms))
            for kind, obj, cc in tcols:
                s.cell(rr, cc).number_format = MIL
                s.cell(rr, cc).font = Font(italic=True, bold=(kind == "y"))
        tr = start + len(parts_used)
        _, _, tr = month_block(tr + 3, "3. DOANH THU THUẦN = 511 − 521", GREEN, src_get(net), avail)

    s.column_dimensions["A"].width = 9
    s.column_dimensions["B"].width = 26
    for cc in range(3, t_last + 1):
        s.column_dimensions[get_column_letter(cc)].width = 16
    s.freeze_panes = "C4"

    # Bảng phụ + biểu đồ toàn hệ thống theo tháng
    aux = tr + 4
    s.cell(aux, 2, "Bảng phụ cho biểu đồ").font = Font(italic=True, color="808080")
    heads = ["Tháng", "Doanh thu 511"] + (["Giảm trừ 521", "DT thuần (511 − 521)"] if has521 else [])
    for i, h in enumerate(heads):
        s.cell(aux + 1, 2 + i, h)
    for i, m in enumerate(months):
        rr = aux + 2 + i
        s.cell(rr, 2, m.label)
        s.cell(rr, 3, tot_get(None, m)).number_format = MIL
        if has521 and m in m521:
            s.cell(rr, 4, src_get(ded)(None, m)).number_format = MIL
            s.cell(rr, 5, src_get(net)(None, m)).number_format = MIL
    ln = LineChart()
    ln.title = "Toàn hệ thống theo tháng: 511 – 521 – DT thuần (triệu đồng)"
    ln.add_data(Reference(s, min_col=3, max_col=1 + len(heads), min_row=aux + 1, max_row=aux + 1 + len(months)),
                titles_from_data=True)
    ln.set_categories(Reference(s, min_col=2, min_row=aux + 2, max_row=aux + 1 + len(months)))
    ln.y_axis.numFmt = "#,##0,,"
    ln.height, ln.width = 10, 28
    ln.legend.position = "b"
    s.add_chart(ln, f"G{aux}")

    # ------------------------------------------------------------------ % giảm trừ
    if has521:
        def pct_get(code, obj):
            cs = [code] if code else [c for c, _ in units]
            ms = [m for m in m521 if m.year == obj[1]] if isinstance(obj, tuple) else [obj]
            num = sum(ded.get((c, m.label), 0) for c in cs for m in ms)
            den = sum(total.get((c, m.label), 0) for c in cs for m in ms)
            return num / den if den and num else None

        sp, HRp, lrp, trp, colsp = month_sheet(
            "% Giảm trừ", "TỶ LỆ GIẢM TRỪ 521 / DOANH THU 511 THEO NHÀ HÀNG (càng cao = khuyến mãi càng nhiều)",
            pct_get, fmt=PCT, mlist=m521, head_fill=GREEN)
        # Tô màu: tỷ lệ cao (≥ 10%) đỏ nhạt, (≥ 6%) vàng
        for rr in range(HRp + 1, trp + 1):
            for _, _, cc in colsp:
                v = sp.cell(rr, cc).value
                if isinstance(v, float):
                    if v >= 0.10:
                        sp.cell(rr, cc).fill = WARN_FILL
                    elif v >= 0.06:
                        sp.cell(rr, cc).fill = TOTAL_FILL
        sp.cell(trp + 2, 1, "Màu đỏ: giảm trừ ≥ 10% doanh thu; màu vàng: từ 6% đến dưới 10%.").font = Font(
            italic=True, color="595959")

    # ------------------------------------------------------------------ Lũy kế
    def ytd_get(code, obj):
        if isinstance(obj, tuple):
            y = obj[1]
            return ysum(code, y) if code else sum(ysum(c, y) for c, _ in units)
        cs = [code] if code else [c for c, _ in units]
        return sum(ysum(c, obj.year, obj.month) for c in cs) or None

    s2, HR2, lr2, tr2, cols2 = month_sheet(
        "Lũy kế", "DOANH THU LŨY KẾ TỪ ĐẦU NĂM (cộng dồn qua từng tháng)", ytd_get)
    # Lũy kế toàn bộ (từ tháng đầu tiên)
    start = tr2 + 3
    s2.cell(start - 1, 1, "LŨY KẾ TỪ KHI BẮT ĐẦU THEO DÕI (cộng dồn liên tục qua các năm)").font = Font(bold=True, color=NAVY, size=12)
    s2.cell(start, 1, "Tháng")
    for j, (code, uname) in enumerate(units):
        s2.cell(start, 2 + j, unit_label(code, uname))
    s2.cell(start, 2 + n_units, "TỔNG")
    style_header(s2, start, 1, 2 + n_units)
    s2.row_dimensions[start].height = 45
    run = defaultdict(float)
    for i, m in enumerate(months):
        rr = start + 1 + i
        s2.cell(rr, 1, m.label)
        for j, (code, _) in enumerate(units):
            run[code] += total.get((code, m.label), 0)
            s2.cell(rr, 2 + j, run[code] or None)
        s2.cell(rr, 2 + n_units, sum(run.values()))
    end = start + len(months)
    for rr in range(start + 1, end + 1):
        for c in range(1, 3 + n_units):
            s2.cell(rr, c).border = BORDER
            if c > 1:
                s2.cell(rr, c).number_format = MIL
        s2.cell(rr, 2 + n_units).font = BOLD
    lc = LineChart()
    lc.title = "Doanh thu lũy kế từng nhà hàng (triệu đồng)"
    lc.add_data(Reference(s2, min_col=2, max_col=1 + n_units - 1, min_row=start, max_row=end), titles_from_data=True)
    lc.set_categories(Reference(s2, min_col=1, min_row=start + 1, max_row=end))
    lc.y_axis.numFmt = "#,##0,,"
    lc.height, lc.width = 12, 26
    lc.legend.position = "r"
    s2.add_chart(lc, f"{get_column_letter(n_units + 4)}{start}")

    # ------------------------------------------------------------------ Tỷ trọng
    def share_get(code, obj):
        if isinstance(obj, tuple):
            y = obj[1]
            den = sum(ysum(c, y) for c, _ in units)
            return (ysum(code, y) / den if den else None) if code else 1
        den = sum(total.get((c, obj.label), 0) for c, _ in units)
        if code is None:
            return 1
        v = total.get((code, obj.label), 0)
        return v / den if den and v else None

    s3, HR3, lr3, tr3, cols3 = month_sheet(
        "Tỷ trọng", "TỶ TRỌNG DOANH THU TỪNG NHÀ HÀNG TRONG TỔNG HỆ THỐNG", share_get, fmt=PCT)
    mcols3 = [cc for k, _, cc in cols3 if k == "m"]
    # Bảng phụ dạng dọc để vẽ cột chồng 100%
    aux = tr3 + 3
    s3.cell(aux, 1, "Bảng phụ cho biểu đồ (doanh thu, đồng)").font = Font(italic=True, color="808080")
    s3.cell(aux + 1, 1, "Tháng")
    for j, (code, uname) in enumerate(units):
        s3.cell(aux + 1, 2 + j, unit_label(code, uname))
    for i, m in enumerate(months):
        s3.cell(aux + 2 + i, 1, m.label)
        for j, (code, _) in enumerate(units):
            s3.cell(aux + 2 + i, 2 + j, total.get((code, m.label), 0)).number_format = MIL
    sb = BarChart()
    sb.type = "col"
    sb.grouping = "percentStacked"
    sb.overlap = 100
    sb.title = "Cơ cấu doanh thu theo nhà hàng qua các tháng"
    sb.add_data(Reference(s3, min_col=2, max_col=1 + n_units, min_row=aux + 1, max_row=aux + 1 + len(months)),
                titles_from_data=True)
    sb.set_categories(Reference(s3, min_col=1, min_row=aux + 2, max_row=aux + 1 + len(months)))
    sb.y_axis.numFmt = "0%"
    sb.height, sb.width = 12, 28
    sb.legend.position = "r"
    s3.add_chart(sb, f"D{tr3 + 3}")

    # ------------------------------------------------------------------ Thức ăn - Nước uống
    s4 = wb.create_sheet("Thức ăn - Nước uống")
    title(s4, "CƠ CẤU THỨC ĂN – NƯỚC UỐNG THEO NHÀ HÀNG", "ĐVT: đồng (VND)")
    HR4 = 4
    hdr4 = ["Mã", "Nhà hàng"]
    for y in years:
        lab = f"{y}" if y != cur else f"{y} ({ytd_label})"
        hdr4 += [f"Thức ăn {lab}", f"Nước uống {lab}", f"Tổng {lab}", f"% Nước uống {lab}"]
    for i, h in enumerate(hdr4, 1):
        s4.cell(HR4, i, h)
    style_header(s4, HR4, 1, len(hdr4))
    s4.row_dimensions[HR4].height = 36
    rr = HR4 + 1
    for code, uname in units:
        s4.cell(rr, 1, code)
        s4.cell(rr, 2, uname)
        c = 3
        for y in years:
            f_ = ysum(code, y, src=fr["food"])
            d_ = ysum(code, y, src=fr["drink"])
            for v in (f_ or None, d_ or None, (f_ + d_) or None, d_ / (f_ + d_) if f_ + d_ else None):
                s4.cell(rr, c, v)
                c += 1
        rr += 1
    s4.cell(rr, 2, "TỔNG CỘNG")
    c = 3
    for y in years:
        for k in range(3):
            L = get_column_letter(c + k)
            s4.cell(rr, c + k, f"=SUM({L}{HR4+1}:{L}{rr-1})")
        s4.cell(rr, c + 3, f"=IFERROR({get_column_letter(c+1)}{rr}/{get_column_letter(c+2)}{rr},\"\")")
        c += 4
    style_body(s4, HR4 + 1, rr, 1, len(hdr4))
    for x in range(HR4 + 1, rr + 1):
        for i in range(len(years)):
            s4.cell(x, 6 + i * 4).number_format = PCT
            for k in range(3):
                s4.cell(x, 3 + i * 4 + k).number_format = MIL
    style_total(s4, rr, 1, len(hdr4))
    s4.column_dimensions["A"].width = 9
    s4.column_dimensions["B"].width = 26
    for cc in range(3, len(hdr4) + 1):
        s4.column_dimensions[get_column_letter(cc)].width = 16
    s4.freeze_panes = "C5"

    # ------------------------------------------------------------------ Kiểm tra dữ liệu
    s5 = wb.create_sheet("Kiểm tra dữ liệu")
    title(s5, "KIỂM TRA DỮ LIỆU SHEET 511 & 521",
          "Các điểm cần kế toán rà soát lại trong file gốc. 'ĐÃ SỬA' = báo cáo này đã dùng số đúng thay cho số sai.")
    hdr5 = ["Mức", "Tháng", "Đơn vị / Dòng", "Nội dung", "Ô trong sheet 511"]
    for i, h in enumerate(hdr5, 1):
        s5.cell(4, i, h)
    style_header(s5, 4, 1, 5)
    prio = {"ĐÃ SỬA": 0, "CẦN XEM": 1, "LỆCH": 2, "CÔNG THỨC": 3, "THÔNG TIN": 4}
    ws_sorted = sorted(warnings, key=lambda w: (prio.get(w[0], 9), w[1][-4:], w[1]))
    for i, w in enumerate(ws_sorted):
        for j, v in enumerate(w, 1):
            cell = s5.cell(5 + i, j, v)
            cell.border = BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        if w[0] in ("ĐÃ SỬA", "CẦN XEM"):
            for j in range(1, 6):
                s5.cell(5 + i, j).fill = WARN_FILL
    if not warnings:
        s5.cell(5, 1, "Không phát hiện vấn đề.")
    for col, wdt in zip("ABCDE", (12, 11, 28, 90, 16)):
        s5.column_dimensions[col].width = wdt
    s5.freeze_panes = "A5"

    # ------------------------------------------------------------------ Dữ liệu
    s6 = wb.create_sheet("Dữ liệu")
    hdr6 = (["Năm", "Tháng", "Kỳ", "Mã", "Nhà hàng", "Thức ăn", "Nước uống", "Doanh thu 511"]
            + (["Giảm trừ 521"] + [f"521 – {lbl}" for _, lbl, _ in PARTS_521] + ["DT thuần (511 − 521)"]
               if has521 else []))
    for i, h in enumerate(hdr6, 1):
        s6.cell(1, i, h)
    style_header(s6, 1, 1, len(hdr6))
    rr = 2
    for m in months:
        for code, uname in units:
            f_ = fr["food"].get((code, m.label), 0)
            d_ = fr["drink"].get((code, m.label), 0)
            if not (f_ or d_):
                continue
            row = [m.year, m.month, m.label, code, uname, f_, d_, f_ + d_]
            if has521:
                if (code, m.label) in ded:
                    row += ([ded[(code, m.label)]]
                            + [fr["ded_parts"][k][(code, m.label)] for k, _, _ in PARTS_521]
                            + [net[(code, m.label)]])
                else:
                    row += [None] * (2 + len(PARTS_521))
            for i, v in enumerate(row, 1):
                c = s6.cell(rr, i, v)
                if i >= 6:
                    c.number_format = "#,##0"
            rr += 1
    s6.auto_filter.ref = f"A1:{get_column_letter(len(hdr6))}{rr-1}"
    s6.freeze_panes = "A2"
    for i, wdt in enumerate((7, 7, 10, 9, 26) + (16,) * (len(hdr6) - 5), 1):
        s6.column_dimensions[get_column_letter(i)].width = wdt

    for sh in wb.worksheets:
        for chart in sh._charts:  # Excel mới ẩn trục nếu không đặt delete=False
            for ax in (getattr(chart, "x_axis", None), getattr(chart, "y_axis", None)):
                if ax is not None:
                    ax.delete = False
        sh.sheet_view.showGridLines = False
        sh.page_setup.orientation = "landscape"
        sh.sheet_properties.pageSetUpPr.fitToPage = True
        sh.page_setup.fitToWidth = 1
        sh.page_setup.fitToHeight = 0
    wb.save(out_path)


def merge_521_from_other_files(src: str, d, warnings) -> None:
    """Bổ sung 521 cho các tháng file chính chưa có, lấy từ các file *Reconcile*.xlsx khác cùng thư mục
    (VD: file 'Tháng 12.2025' có 521 của T01–T12/2025). Tháng trùng thì giữ số file chính và đối chiếu."""
    import glob
    import os
    folder = os.path.dirname(os.path.abspath(src))
    others = sorted(f for f in glob.glob(os.path.join(folder, "*Reconcile*.xlsx"))
                    if not os.path.basename(f).startswith("~$")
                    and os.path.abspath(f) != os.path.abspath(src))
    if d["d521"] is None:
        d["d521"] = dict(ded={}, months=[], warnings=[])
    main521 = d["d521"]
    have511 = {m.label for m in d["months"]}
    for f in others:
        name = os.path.basename(f)
        try:
            extra = read_521(f, d)
        except Exception as e:  # file phụ lỗi thì bỏ qua, không làm hỏng báo cáo
            warnings.append(("CẦN XEM", "", name, f"Không đọc được sheet 521 của file này ({e}).", ""))
            continue
        if not extra:
            continue
        added = []
        for lbl in extra["months"]:
            if lbl not in have511:
                continue  # tháng ngoài phạm vi doanh thu 511 của file chính (VD: năm 2024)
            items = {k: v for k, v in extra["ded"].items() if k[1] == lbl}
            if lbl in main521["months"]:
                for code in sorted({c for c, _ in items} | {c for c, l in main521["ded"] if l == lbl}):
                    a = main521["ded"].get((code, lbl), {}).get("total", 0.0)
                    b = items.get((code, lbl), {}).get("total", 0.0)
                    if abs(a - b) > 1:
                        warnings.append(("LỆCH", lbl, f"521 – {code}",
                                         f"File chính ghi {a:,.0f}, file '{name}' ghi {b:,.0f}. "
                                         "Báo cáo dùng số của file chính.", ""))
                continue
            main521["ded"].update(items)
            main521["months"].append(lbl)
            added.append(lbl)
        warnings += [w for w in extra["warnings"] if w[1] in added or "–" in w[1]]
        if added:
            warnings.append(("THÔNG TIN", f"{added[0]}–{added[-1]}", "521",
                             f"Giảm trừ 521 của {len(added)} tháng này lấy từ file '{name}'.", ""))


def find_source(argv) -> str:
    """File nguồn: tham số dòng lệnh, hoặc file mặc định, hoặc file *Reconcile*.xlsx cùng thư mục."""
    import glob
    import os
    if len(argv) > 1:
        return argv[1]
    default = "4MFB_Reconcile báo cáo 2026.xlsx"
    if os.path.exists(default):
        return default
    found = sorted(f for f in glob.glob("*Reconcile*.xlsx") if not os.path.basename(f).startswith("~$"))
    if not found:
        raise FileNotFoundError(
            f'Không tìm thấy file nguồn "{default}" trong thư mục {os.getcwd()}')
    return found[-1]


def main(argv):
    import os
    try:
        src = find_source(argv)
        out = argv[2] if len(argv) > 2 else "BaoCao_TongThe_511.xlsx"
        print(f"Đang đọc: {src}")
        d = read_511(src)
        warnings = check_and_fix(d)
        d["d521"] = read_521(src, d)
        if d["d521"]:
            warnings += d["d521"]["warnings"]
        merge_521_from_other_files(src, d, warnings)
        if d["d521"]["months"]:
            # POS có giảm trừ 521 nhưng không có doanh thu 511 trong tháng
            tot = defaultdict(float)
            for x in d["rows"]:
                tot[(x["code"], x["month"].label)] += x["value"]
            for (code, ml), p in d["d521"]["ded"].items():
                if p["total"] > 0 and tot.get((code, ml), 0) == 0:
                    warnings.append(("CẦN XEM", ml, code,
                                     f"Có giảm trừ 521 = {p['total']:,.0f} nhưng sheet 511 không có doanh thu.", ""))
        else:
            warnings.append(("THÔNG TIN", "", "521", "Không có sheet 521 nên báo cáo chưa tính DT thuần.", ""))
        fr = build_frame(d)
        write_report(fr, warnings, out, os.path.basename(src))
    except PermissionError as e:
        print(f"LỖI: Không ghi/đọc được file ({e.filename}). "
              "Hãy ĐÓNG file đó trong Excel rồi chạy lại.")
        return 1
    except FileNotFoundError as e:
        print(f"LỖI: {e}")
        return 1
    except KeyError as e:
        print(f"LỖI: Không tìm thấy sheet {e} trong file nguồn.")
        return 1
    if fr["months_521"]:
        print(f"Sheet 521: {len(fr['months_521'])} tháng ({fr['months_521'][0].label} – {fr['months_521'][-1].label}).")
    print(f"Đã tạo {out}: {len(fr['units'])} đơn vị, {len(fr['months'])} tháng "
          f"({fr['months'][0].label} – {fr['months'][-1].label}), {len(warnings)} cảnh báo.")
    for w in warnings:
        print("  -", w[0], w[1], w[2], "|", w[3])
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
