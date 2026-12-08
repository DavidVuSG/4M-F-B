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
from openpyxl.utils import get_column_letter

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
        year = [y for yc, y in years if yc <= val_col][-1]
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
    return dict(units=units, months=months, food=food, drink=drink, total=total, years=years)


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
    title(ws, "BÁO CÁO TỔNG THỂ DOANH THU THEO NHÀ HÀNG (TK 511)",
          f"Dữ liệu: T{months[0].month:02d}/{months[0].year} – {last.label}  •  "
          f"ĐVT: đồng (VND)  •  Nguồn: {src_name}, sheet 511")

    # KPI
    tot_prev_full = sum(ysum(c, prev) for c, _ in units) if prev else 0
    tot_prev_ytd = sum(ysum(c, prev, max(ytd_months)) for c, _ in units) if prev else 0
    tot_cur_ytd = sum(ysum(c, cur) for c, _ in units)
    tot_all = sum(total.values())
    kpis = [
        (f"Doanh thu năm {prev}", tot_prev_full, MIL),
        (f"Lũy kế {cur} ({ytd_label})", tot_cur_ytd, MIL),
        (f"Cùng kỳ {prev} ({ytd_label})", tot_prev_ytd, MIL),
        ("Tăng trưởng cùng kỳ", tot_cur_ytd / tot_prev_ytd - 1 if tot_prev_ytd else None, PCT),
        ("Lũy kế toàn bộ", tot_all, MIL),
    ]
    for i, (k, v, fmt) in enumerate(kpis):
        c = 1 + i * 2
        ws.merge_cells(start_row=4, start_column=c, end_row=4, end_column=c + 1)
        ws.merge_cells(start_row=5, start_column=c, end_row=5, end_column=c + 1)
        ws.cell(4, c, k).font = Font(bold=True, color="FFFFFF")
        ws.cell(4, c).fill = HEAD_FILL
        ws.cell(4, c).alignment = CENTER
        cell = ws.cell(5, c, v)
        cell.number_format = fmt
        cell.font = Font(bold=True, size=14, color=NAVY)
        cell.alignment = CENTER
        cell.fill = SUB_FILL
    ws.row_dimensions[4].height = 32
    ws.row_dimensions[5].height = 36

    hdr = ["Mã", "Nhà hàng",
           f"Năm {prev}", f"{ytd_label}/{prev}", f"{ytd_label}/{cur}", "Tăng trưởng cùng kỳ",
           f"Tỷ trọng {prev}", f"Tỷ trọng {cur}", "Lũy kế toàn bộ", "Tỷ trọng lũy kế",
           "Số tháng hoạt động", "Bình quân / tháng"]
    H = 7
    for i, h in enumerate(hdr, 1):
        ws.cell(H, i, h)
    style_header(ws, H, 1, len(hdr))
    ws.row_dimensions[H].height = 36
    r = H + 1
    for code, name in units:
        p_full = ysum(code, prev) if prev else 0
        p_ytd = ysum(code, prev, max(ytd_months)) if prev else 0
        c_ytd = ysum(code, cur)
        allv = sum(total.get((code, m.label), 0) for m in months)
        active = sum(1 for m in months if total.get((code, m.label), 0) > 0)
        vals = [code, name, p_full, p_ytd, c_ytd,
                (c_ytd / p_ytd - 1) if p_ytd else ("Mới" if c_ytd else None),
                p_full / tot_prev_full if tot_prev_full else None,
                c_ytd / tot_cur_ytd if tot_cur_ytd else None,
                allv, allv / tot_all if tot_all else None,
                active, allv / active if active else None]
        for i, v in enumerate(vals, 1):
            ws.cell(r, i, v)
        r += 1
    last_row = r - 1
    ws.cell(r, 2, "TỔNG CỘNG")
    for c in (3, 4, 5, 9):
        L = get_column_letter(c)
        ws.cell(r, c, f"=SUM({L}{H+1}:{L}{last_row})")
    ws.cell(r, 6, f"=IFERROR(E{r}/D{r}-1,\"\")")
    for c in (7, 8, 10):
        ws.cell(r, c, 1)
    style_body(ws, H + 1, r, 1, len(hdr))
    for rr in range(H + 1, r + 1):
        for c in (6, 7, 8, 10):
            ws.cell(rr, c).number_format = PCT
        ws.cell(rr, 11).number_format = "0"
        ws.cell(rr, 6).alignment = Alignment(horizontal="right")
    for c in (3, 4, 5, 9, 12):
        for rr in range(H + 1, r + 1):
            ws.cell(rr, c).number_format = MIL
    style_total(ws, r, 1, len(hdr))
    total_row = r
    note_r = total_row + 2
    notes = [
        "Ghi chú:",
        "• Bảng số liệu tính bằng đồng (VND). Riêng trục biểu đồ hiển thị theo triệu đồng cho dễ đọc.",
        f"• POS001 gồm cả doanh thu Ăn sáng. Tăng trưởng cùng kỳ = {ytd_label}/{cur} so với {ytd_label}/{prev}.",
        "• 'Mới' = nhà hàng chưa có doanh thu cùng kỳ năm trước.",
        f"• Có {sum(1 for w in warnings if w[0]=='ĐÃ SỬA')} số sai đã được sửa trong báo cáo và "
        f"{sum(1 for w in warnings if w[0] not in ('ĐÃ SỬA','THÔNG TIN'))} điểm cần kế toán rà soát — xem sheet 'Kiểm tra dữ liệu'.",
    ]
    for i, t in enumerate(notes):
        ws.cell(note_r + i, 1, t).font = BOLD if i == 0 else Font(italic=True, color="595959")

    widths = [9, 26, 17, 17, 17, 13, 11, 11, 18, 11, 11, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(H + 1, 3)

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
    def month_sheet(name, heading, getter, fmt=MIL, add_year_totals=True, total_row_label="TỔNG CỘNG"):
        s = wb.create_sheet(name)
        title(s, heading, f"ĐVT: {'đồng (VND)' if fmt == MIL else '%'}  •  {months[0].label} – {last.label}")
        HR = 4
        s.cell(HR, 1, "Mã")
        s.cell(HR, 2, "Nhà hàng")
        cols = []
        c = 3
        for y in years:
            for m in [m for m in months if m.year == y]:
                s.cell(HR, c, m.label)
                cols.append(("m", m, c))
                c += 1
            if add_year_totals:
                s.cell(HR, c, f"Cả năm {y}" if y != cur else f"Lũy kế {y}")
                cols.append(("y", y, c))
                c += 1
        last_c = c - 1
        style_header(s, HR, 1, last_c)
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

    s, HR, lr, tr, cols = month_sheet("Theo tháng", "DOANH THU THEO THÁNG – THEO NHÀ HÀNG", tot_get)
    mcols = [cc for k, _, cc in cols if k == "m"]
    # Biểu đồ tổng doanh thu theo tháng (dòng TỔNG) — vẽ từ bảng phụ chỉ có cột tháng
    aux = tr + 3
    s.cell(aux, 2, "Bảng phụ cho biểu đồ").font = Font(italic=True, color="808080")
    s.cell(aux + 1, 2, "Tháng")
    s.cell(aux + 1, 3, "Tổng doanh thu")
    for i, (k, m, cc) in enumerate([x for x in cols if x[0] == "m"]):
        s.cell(aux + 2 + i, 2, m.label)
        s.cell(aux + 2 + i, 3, tot_get(None, m)).number_format = MIL
    ln = LineChart()
    ln.title = "Tổng doanh thu toàn hệ thống theo tháng (triệu đồng)"
    ln.add_data(Reference(s, min_col=3, min_row=aux + 1, max_row=aux + 1 + len(mcols)), titles_from_data=True)
    ln.set_categories(Reference(s, min_col=2, min_row=aux + 2, max_row=aux + 1 + len(mcols)))
    ln.y_axis.numFmt = "#,##0,,"
    ln.legend = None
    ln.height, ln.width = 9, 26
    s.add_chart(ln, f"E{tr + 3}")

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
    title(s5, "KIỂM TRA DỮ LIỆU SHEET 511",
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
    hdr6 = ["Năm", "Tháng", "Kỳ", "Mã", "Nhà hàng", "Thức ăn", "Nước uống", "Tổng doanh thu"]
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
            for i, v in enumerate([m.year, m.month, m.label, code, uname, f_, d_, f_ + d_], 1):
                c = s6.cell(rr, i, v)
                if i >= 6:
                    c.number_format = "#,##0"
            rr += 1
    s6.auto_filter.ref = f"A1:H{rr-1}"
    s6.freeze_panes = "A2"
    for col, wdt in zip("ABCDEFGH", (7, 7, 10, 9, 26, 16, 16, 16)):
        s6.column_dimensions[col].width = wdt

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
    print(f"Đã tạo {out}: {len(fr['units'])} đơn vị, {len(fr['months'])} tháng "
          f"({fr['months'][0].label} – {fr['months'][-1].label}), {len(warnings)} cảnh báo.")
    for w in warnings:
        print("  -", w[0], w[1], w[2], "|", w[3])
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
