"""Phân tích tình hình tăng / giảm giá bán qua các tháng từ Sổ chi tiết bán hàng (MISA).

Trả lời câu hỏi: "Tháng rồi có tăng giá bán không? Nếu tăng thì tăng nhóm nào, món nào?"

Cách dùng:
    python phan_tich_gia_ban.py                      # đọc mọi file .xlsx trong thư mục này
    python phan_tich_gia_ban.py SoBH_T10.xlsx SoBH_T11.xlsx   # hoặc chỉ định file / thư mục
    python phan_tich_gia_ban.py ... -o BaoCao_PhanTichGiaBan.xlsx

Đầu vào: file "Sổ chi tiết bán hàng" xuất từ MISA (1 file nhiều tháng hoặc mỗi tháng 1 file).
Script tìm dòng tiêu đề theo TÊN cột (Ngày hạch toán, Mã hàng, Tên hàng, Đơn giá, Số lượng bán,
Doanh số bán, Mã đơn vị kinh doanh, Tên thống kê...), nên file có thêm/bớt cột vẫn đọc được.
Nếu nhiều file cùng chứa một tháng, tháng đó lấy từ file có nhiều dòng nhất (không cộng trùng).

Cách tính (theo TỪNG MÓN tại TỪNG NHÀ HÀNG, vì giá có thể khác nhau giữa các nhà hàng):
  * Giá mỗi ngày  = đơn giá bán nhiều nhất trong ngày (bỏ qua giá lạ chỉ xuất hiện 1 ngày rồi quay lại giá cũ,
                    hoặc chỉ xuất hiện đúng 1 ngày cuối dữ liệu). Các bill giá lạ này liệt kê ở sheet 'Giá lẻ trong tháng'.
  * Giá cuối tháng = giá của ngày bán cuối cùng trong tháng.
  * Giá cũ        = giá của ngày bán gần nhất TRƯỚC tháng (kể cả các tháng trước nữa);
                    nhà hàng chưa từng bán món này thì lấy giá ngày bán đầu tiên trong tháng.
  * Đổi giá        = giá cuối tháng khác giá cũ. Ngày áp dụng = ngày đầu tiên bán liên tục giá mới.
  * DT tăng thêm do giá (thực tế) = (giá mới − giá cũ) × số lượng đã bán ở giá mới từ ngày áp dụng.
  * Tác động cả tháng (ước tính)  = (giá mới − giá cũ) × toàn bộ số lượng bán trong tháng
                                    (= mức tăng doanh thu mỗi tháng nếu lượng bán giữ nguyên).
  * % tăng giá bình quân của nhóm = Σ(giá cuối tháng × SL tháng) / Σ(giá cũ × SL tháng) − 1
                                    (chỉ số giá Paasche, không bị ảnh hưởng bởi thay đổi cơ cấu món).
  * Nhóm = Tên thống kê của món trong chính tháng đó (giống cách lọc tay trên sổ).
Đơn giá trong sổ là giá CHƯA VAT, trước chiết khấu.
"""

from __future__ import annotations

import argparse
import calendar
import datetime as dt
import os
import sys
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUT = "BaoCao_PhanTichGiaBan.xlsx"

# ---------- định dạng ----------
MONEY = '#,##0;[Red]-#,##0;"-"'
QTY = '#,##0.##;[Red]-#,##0.##;"-"'
PCT = '0.0%;[Red]-0.0%;"-"'
NAVY = "1F3864"
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
UP_FILL = PatternFill("solid", fgColor="F8CBAD")     # tăng giá
DOWN_FILL = PatternFill("solid", fgColor="C6EFCE")   # giảm giá
MIX_FILL = PatternFill("solid", fgColor="FFEB9C")
WHITE_BOLD = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14, color=NAVY)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP = Alignment(vertical="top", wrap_text=True)


def txt(v) -> str:
    return unicodedata.normalize("NFC", str(v if v is not None else "")).strip()


def key(v) -> str:
    """Khoá so khớp tên cột: bỏ dấu, chữ thường, bỏ khoảng trắng thừa."""
    s = unicodedata.normalize("NFD", txt(v)).replace("đ", "d").replace("Đ", "D")
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return " ".join(s.lower().split())


def num(v) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def code_str(v) -> str:
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return txt(v)


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = txt(v)
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return dt.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    return None


def mlabel(m) -> str:
    return f"T{m[1]:02d}/{m[0]}"


# ======================================================================
# 1. ĐỌC DỮ LIỆU
# ======================================================================

COLS = {  # tên trong script -> tên cột trong sổ (đã bỏ dấu)
    "date": "ngay hach toan",
    "doc": "so chung tu",
    "ma": "ma hang",
    "ten": "ten hang",
    "dvt": "dvt",
    "qty": "so luong ban",
    "price": "don gia",
    "ds": "doanh so ban",
    "ck": "chiet khau",
    "pos": "ma don vi kinh doanh",
    "posname": "ten don vi kinh doanh",
    "nhom": "ten thong ke",
    "manhom": "ma thong ke",
}
REQUIRED = ("date", "ma", "qty", "price", "ds", "pos")


@dataclass
class Line:
    date: dt.date
    pos: str
    ma: str
    qty: float
    price: float
    ds: float
    ck: float
    nhom: str
    doc: str = ""


@dataclass
class SourceFile:
    path: str
    rows_by_month: dict = field(default_factory=lambda: defaultdict(list))
    note: str = ""


def read_file(path: str, meta: dict) -> SourceFile | None:
    sf = SourceFile(path)
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        sf.note = f"Không mở được: {e}"
        return sf
    for ws in wb.worksheets:
        it = ws.iter_rows(values_only=True)
        idx = None
        for _ in range(20):
            try:
                row = next(it)
            except StopIteration:
                break
            keys = [key(c) for c in row]
            found = {}
            for name, label in COLS.items():
                if label in keys:
                    found[name] = keys.index(label)
            if all(r in found for r in REQUIRED):
                idx = found
                break
        if idx is None:
            continue
        g = lambda row, n: row[idx[n]] if n in idx and idx[n] < len(row) else None  # noqa: E731
        for row in it:
            d = to_date(g(row, "date"))
            ma = code_str(g(row, "ma"))
            if d is None or not ma:
                continue  # dòng Tổng cộng / dòng trống
            pos = txt(g(row, "pos")) or "(không rõ)"
            sf.rows_by_month[(d.year, d.month)].append(Line(
                d, pos, ma, num(g(row, "qty")), num(g(row, "price")),
                num(g(row, "ds")), num(g(row, "ck")),
                txt(g(row, "nhom")) or txt(g(row, "manhom")) or "(chưa phân nhóm)",
                txt(g(row, "doc"))))
            # thông tin mô tả: lấy theo ngày mới nhất
            m = meta["item"].get(ma)
            if m is None or d >= m["date"]:
                meta["item"][ma] = dict(date=d, ten=txt(g(row, "ten")), dvt=txt(g(row, "dvt")),
                                        nhom=txt(g(row, "nhom")) or txt(g(row, "manhom")) or "(chưa phân nhóm)")
            pn = txt(g(row, "posname"))
            if pn:
                meta["pos"][pos] = pn
        break  # chỉ đọc sheet đầu tiên có đúng mẫu
    wb.close()
    if not sf.rows_by_month:
        sf.note = sf.note or "Không phải sổ chi tiết bán hàng (không thấy cột Mã hàng / Đơn giá...)"
    return sf


def collect_inputs(paths: list[str], out_path: str) -> list[str]:
    files = []
    for p in paths:
        if os.path.isdir(p):
            for f in sorted(os.listdir(p)):
                files.append(os.path.join(p, f))
        else:
            files.append(p)
    out_abs = os.path.abspath(out_path)
    res = []
    for f in files:
        b = os.path.basename(f)
        if (not b.lower().endswith((".xlsx", ".xlsm")) or b.startswith("~$")
                or b.lower().startswith("baocao_") or os.path.abspath(f) == out_abs):
            continue
        res.append(f)
    return res


def short(path: str) -> str:
    """Tên file kèm thư mục chứa nó (để phân biệt các file cùng tên)."""
    path = os.path.abspath(path)
    return os.path.join(os.path.basename(os.path.dirname(path)), os.path.basename(path))


def load(paths, out_path):
    meta = {"item": {}, "pos": {}, "nhom_m": {}}
    sources = []
    for f in collect_inputs(paths, out_path):
        print(f"  Đọc {short(f)} ...", flush=True)
        sources.append(read_file(f, meta))
    # mỗi tháng lấy từ file có nhiều dòng nhất
    chosen = {}
    for sf in sources:
        for m, rows in sf.rows_by_month.items():
            if m not in chosen or len(rows) > len(chosen[m].rows_by_month[m]):
                chosen[m] = sf
    lines = {m: chosen[m].rows_by_month[m] for m in sorted(chosen)}
    # nhóm của món trong tháng = Tên thống kê chiếm doanh số (số lượng) lớn nhất của món trong tháng đó
    w = defaultdict(Counter)
    for m, xs in lines.items():
        for x in xs:
            w[(x.ma, m)][x.nhom] += abs(x.ds) + abs(x.qty) * 1e-6
    meta["nhom_m"] = {k: c.most_common(1)[0][0] for k, c in w.items()}
    notes = []
    for sf in sources:
        if sf.note:
            notes.append((short(sf.path), sf.note))
            continue
        used = [mlabel(m) for m in sorted(sf.rows_by_month) if chosen[m] is sf]
        skipped = [mlabel(m) for m in sorted(sf.rows_by_month) if chosen[m] is not sf]
        s = "Dùng tháng: " + (", ".join(used) or "không")
        if skipped:
            s += " | Bỏ qua (đã lấy từ file khác nhiều dòng hơn): " + ", ".join(skipped)
        notes.append((short(sf.path), s))
    return lines, meta, notes


# ======================================================================
# 2. PHÂN TÍCH
# ======================================================================

def modal_price(lines) -> float | None:
    c = Counter()
    for x in lines:
        if x.price > 0:
            c[x.price] += abs(x.qty) or 1
    if not c:
        return None
    return max(c.items(), key=lambda kv: (kv[1], kv[0]))[0]


def daily_prices(lines, main_prices=frozenset()):
    """Chuỗi (ngày, giá phổ biến nhất trong ngày), đã bỏ giá lạ chỉ có 1 ngày.

    main_prices: các giá chủ đạo của món trên toàn hệ thống (theo tháng). Giá thuộc nhóm này
    không bao giờ bị coi là giá lạ (vd. NH bán thưa vừa chuyển sang giá mới chung cả hệ thống).
    """
    by_day = defaultdict(list)
    for x in lines:
        if x.price > 0:
            by_day[x.date].append(x)
    seq = [[d, modal_price(xs)] for d, xs in sorted(by_day.items())]
    for i in range(1, len(seq) - 1):
        if (seq[i][1] != seq[i - 1][1] and seq[i + 1][1] == seq[i - 1][1]
                and seq[i][1] not in main_prices):
            seq[i][1] = seq[i - 1][1]
    # Giá mới chỉ xuất hiện đúng 1 ngày ở cuối dữ liệu: chưa đủ căn cứ là đổi giá
    # (thường là bill lẻ nhập giá khác) -> giữ giá trước; nếu là đổi giá thật, tháng sau sẽ thấy.
    if len(seq) >= 3 and seq[-1][1] != seq[-2][1] and seq[-1][1] not in main_prices:
        seq[-1][1] = seq[-2][1]
    return seq


def nhom_of(meta, ma, m=None) -> str:
    """Nhóm (Tên thống kê) của món trong tháng m; không có thì lấy nhóm mới nhất."""
    if m is not None and (ma, m) in meta["nhom_m"]:
        return meta["nhom_m"][(ma, m)]
    return meta["item"].get(ma, {}).get("nhom", "(chưa phân nhóm)")


def analyse(lines_by_month):
    months = list(lines_by_month)
    cell = defaultdict(list)          # (ma, pos, month) -> lines
    hist = defaultdict(list)          # (ma, pos) -> lines (mọi tháng)
    for m, lines in lines_by_month.items():
        for x in lines:
            cell[(x.ma, x.pos, m)].append(x)
            hist[(x.ma, x.pos)].append(x)
    # giá chủ đạo (bán nhiều nhất) của từng món trong từng tháng, toàn hệ thống
    w = defaultdict(Counter)
    for m, lines in lines_by_month.items():
        for x in lines:
            if x.price > 0:
                w[(x.ma, m)][x.price] += abs(x.qty) or 1
    main = defaultdict(set)
    for (ma, _), c in w.items():
        main[ma].add(c.most_common(1)[0][0])
    seqs = {k: daily_prices(v, frozenset(main[k[0]])) for k, v in hist.items()}

    stats = {}   # (ma,pos,m) -> dict
    changes = []
    for (ma, pos, m), xs in cell.items():
        s = stats[(ma, pos, m)] = dict(
            qty=sum(x.qty for x in xs), ds=sum(x.ds for x in xs), end=None, base=None,
            by_nhom=Counter())
        for x in xs:
            s["by_nhom"][x.nhom] += x.ds
        seq = seqs[(ma, pos)]
        in_m = [i for i, (d, _) in enumerate(seq) if (d.year, d.month) == m]
        if not in_m:
            continue
        i_first, i_last = in_m[0], in_m[-1]
        p1 = s["end"] = seq[i_last][1]
        if i_first > 0:
            p0, base = seq[i_first - 1][1], f"giá bán {seq[i_first - 1][0]:%d/%m}"
        else:
            p0, base = seq[i_first][1], "đầu tháng (trước đó NH chưa bán món này)"
        s["base"] = p0
        if abs(p1 - p0) < 0.5:
            continue
        j = i_last
        while j > i_first and seq[j - 1][1] == p1:
            j -= 1
        eff = seq[j][0]
        q_new = sum(x.qty for x in xs if x.date >= eff and abs(x.price - p1) < 0.5)
        changes.append(dict(
            m=m, ma=ma, pos=pos, p0=p0, p1=p1, base=base, eff=eff,
            qty=s["qty"], q_new=q_new, ds=s["ds"],
            actual=(p1 - p0) * q_new, full=(p1 - p0) * s["qty"]))
    return months, stats, changes


def item_rollup(changes, stats, meta, months):
    """Gộp thay đổi theo (tháng, món)."""
    by = defaultdict(list)
    for c in changes:
        by[(c["m"], c["ma"])].append(c)
    out = []
    for (m, ma), cs in by.items():
        sold_pos = {pos for (a, pos, mm) in stats if a == ma and mm == m and stats[(a, pos, mm)]["end"]}
        w0, w1 = Counter(), Counter()
        for c in cs:
            w0[c["p0"]] += c["qty"]
            w1[c["p1"]] += c["qty"]
        p0 = w0.most_common(1)[0][0]
        p1 = w1.most_common(1)[0][0]
        ups = sum(1 for c in cs if c["p1"] > c["p0"])
        downs = len(cs) - ups
        direction = "Tăng" if downs == 0 else ("Giảm" if ups == 0 else "Hỗn hợp")
        info = meta["item"].get(ma, {})
        qty_m = sum(stats[(ma, pos, m)]["qty"] for pos in sold_pos)
        ds_m = sum(stats[(ma, pos, m)]["ds"] for pos in sold_pos)
        out.append(dict(
            m=m, ma=ma, ten=info.get("ten", ""), dvt=info.get("dvt", ""), nhom=nhom_of(meta, ma, m),
            p0=p0, p1=p1, diff=p1 - p0, pct=(p1 - p0) / p0 if p0 else None, dir=direction,
            eff=min(c["eff"] for c in cs), n_pos=len(cs), n_sold=len(sold_pos),
            pos_list=", ".join(sorted(c["pos"] for c in cs)),
            not_changed="; ".join(f"{p}: {stats[(ma, p, m)]['end']:,.0f}"
                                  for p in sorted(sold_pos - {c["pos"] for c in cs})),
            qty=qty_m, q_new=sum(c["q_new"] for c in cs), ds=ds_m,
            actual=sum(c["actual"] for c in cs), full=sum(c["full"] for c in cs)))
    out.sort(key=lambda r: (r["m"], -(r["full"])), reverse=False)
    return out


def odd_prices(lines_by_month, stats, changes, meta):
    """Dòng bán ở giá KHÁC giá chính mà không phải đổi giá (bán lẻ tẻ xen kẽ giá chuẩn).

    Giá 'được kỳ vọng' của (món, NH, tháng) = giá cuối tháng và giá cũ (kể cả giá trước/sau khi đổi giá).
    Mọi dòng có đơn giá khác các giá đó được gom lại theo (tháng, món, giá lạ).
    """
    expected = defaultdict(set)
    for (ma, pos, m), st in stats.items():
        for p in (st.get("end"), st.get("base")):
            if p:
                expected[(ma, pos, m)].add(p)
    for c in changes:
        expected[(c["ma"], c["pos"], c["m"])].update((c["p0"], c["p1"]))
    main_w = defaultdict(Counter)
    odd = defaultdict(lambda: dict(qty=0.0, ds=0.0, bills=set(), pos=Counter(), first=None, last=None))
    for m, xs in lines_by_month.items():
        for x in xs:
            if x.price <= 0:
                continue
            main_w[(x.ma, m)][x.price] += abs(x.qty) or 1
            if any(abs(x.price - e) < 0.5 for e in expected[(x.ma, x.pos, m)]):
                continue
            o = odd[(m, x.ma, x.price)]
            o["qty"] += x.qty
            o["ds"] += x.ds
            o["bills"].add(x.doc)
            o["pos"][x.pos] += x.qty
            o["first"] = min(o["first"] or x.date, x.date)
            o["last"] = max(o["last"] or x.date, x.date)
    out = []
    for (m, ma, price), o in odd.items():
        w = main_w[(ma, m)]
        main_p, main_q = w.most_common(1)[0]
        info = meta["item"].get(ma, {})
        out.append(dict(m=m, ma=ma, ten=info.get("ten", ""), dvt=info.get("dvt", ""),
                        nhom=nhom_of(meta, ma, m), main_p=main_p, main_q=main_q, price=price,
                        qty=o["qty"], ds=o["ds"], n_bill=len(o["bills"]),
                        share=o["qty"] / sum(w.values()) if sum(w.values()) else None,
                        pos=", ".join(f"{p} ({q:,.0f})" for p, q in sorted(o["pos"].items())),
                        first=o["first"], last=o["last"]))
    out.sort(key=lambda r: (r["m"], r["nhom"], r["ten"], r["price"]))
    return out


def same_name_codes(stats, meta, m):
    """Món cùng tên nhưng khác mã hàng, bán giá khác nhau trong tháng m (vd. menu riêng POS007)."""
    by_name = defaultdict(dict)
    for (ma, pos, mm), st in stats.items():
        if mm != m or not st.get("end"):
            continue
        ten = meta["item"].get(ma, {}).get("ten", "")
        d = by_name[" ".join(ten.upper().split())].setdefault(ma, dict(prices=Counter(), qty=0.0, ds=0.0, pos=[]))
        d["prices"][st["end"]] += st["qty"]
        d["qty"] += st["qty"]
        d["ds"] += st["ds"]
        d["pos"].append(pos)
    out = []
    for ten, codes in sorted(by_name.items()):
        if len(codes) < 2:
            continue
        prices = {c: d["prices"].most_common(1)[0][0] for c, d in codes.items()}
        if len(set(prices.values())) < 2:
            continue
        for c, d in sorted(codes.items(), key=lambda kv: prices[kv[0]]):
            out.append(dict(ten=ten, ma=c, nhom=nhom_of(meta, c, m), price=prices[c],
                            qty=d["qty"], ds=d["ds"], pos=", ".join(sorted(d["pos"]))))
    return out


def group_rollup(stats, items, meta, months):
    g = defaultdict(lambda: dict(ds=0.0, qty=0.0, num=0.0, den=0.0, items=set(), up=0, down=0,
                                 actual=0.0, full=0.0))
    for (ma, pos, m), s in stats.items():
        for nh, v in s["by_nhom"].items():   # doanh số theo Tên thống kê từng dòng (khớp lọc tay)
            g[(m, nh)]["ds"] += v
        r = g[(m, nhom_of(meta, ma, m))]
        r["qty"] += s["qty"]
        r["items"].add(ma)
        if s["end"] is not None and s.get("base") and s["qty"] > 0:
            r["num"] += s["end"] * s["qty"]
            r["den"] += s["base"] * s["qty"]
    for it in items:
        r = g[(it["m"], it["nhom"])]
        if it["dir"] == "Tăng":
            r["up"] += 1
        elif it["dir"] == "Giảm":
            r["down"] += 1
        else:
            r["up"] += 1 if it["diff"] > 0 else 0
            r["down"] += 1 if it["diff"] < 0 else 0
        r["actual"] += it["actual"]
        r["full"] += it["full"]
    return g


def month_info(lines_by_month):
    info = {}
    for m, xs in lines_by_month.items():
        last = max(x.date for x in xs)
        dim = calendar.monthrange(*m)[1]
        info[m] = dict(first=min(x.date for x in xs), last=last, partial=last.day < dim - 1,
                       ds=sum(x.ds for x in xs), lines=len(xs))
    return info


# ======================================================================
# 3. XUẤT EXCEL
# ======================================================================

def hdr(ws, r, c, labels, fill=HEAD_FILL, font=WHITE_BOLD, height=32):
    for i, h in enumerate(labels):
        x = ws.cell(r, c + i, h)
        x.fill, x.font, x.alignment, x.border = fill, font, CENTER, BORDER
    ws.row_dimensions[r].height = height


def put(ws, r, c, v, fmt=None, bold=False, fill=None, align=None):
    x = ws.cell(r, c, v)
    x.border = BORDER
    if fmt:
        x.number_format = fmt
    if bold:
        x.font = BOLD
    if fill:
        x.fill = fill
    if align:
        x.alignment = align
    return x


def widths(ws, ws_w):
    for i, w in enumerate(ws_w, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def dir_fill(d):
    return {"Tăng": UP_FILL, "Giảm": DOWN_FILL}.get(d, MIX_FILL)


def mname(m, minfo):
    s = mlabel(m)
    if minfo[m]["partial"]:
        s += f" (đến {minfo[m]['last']:%d/%m})"
    return s


def summary_text(m, items, groups, minfo, meta):
    """Tóm tắt bằng lời: dòng tháng, dòng nhóm ("   • "), dòng món ("       - ")."""
    its = [i for i in items if i["m"] == m]
    up = [i for i in its if i["diff"] > 0]
    down = [i for i in its if i["diff"] < 0]
    head = f"{mname(m, minfo)}: "
    if not its:
        return [head + "KHÔNG có món nào đổi giá bán."]
    lines = [head + f"có {len(up)} món TĂNG giá, {len(down)} món GIẢM giá. "
             f"DT tăng thêm do đổi giá ≈ {sum(i['actual'] for i in its):,.0f}đ trong tháng; "
             f"≈ {sum(i['full'] for i in its):,.0f}đ/tháng nếu lượng bán giữ nguyên."]
    for label, xs_all in (("tăng giá", up), ("giảm giá", down)):
        byg = defaultdict(list)
        for i in xs_all:
            byg[i["nhom"]].append(i)
        for nh, xs in sorted(byg.items(), key=lambda kv: -abs(sum(i["full"] for i in kv[1]))):
            lines.append(f"   • Nhóm {nh}: {len(xs)} món {label}, DT tăng thêm ≈ "
                         f"{sum(i['actual'] for i in xs):,.0f}đ (≈ {sum(i['full'] for i in xs):,.0f}đ/tháng)")
            for i in sorted(xs, key=lambda i: -abs(i["full"])):
                lines.append(f"       - {i['ten']}: {i['p0']:,.0f} → {i['p1']:,.0f} ({i['pct']:+.1%}), "
                             f"từ {i['eff']:%d/%m}, {i['n_pos']}/{i['n_sold']} NH")
    return lines


def build(out_path, months, minfo, stats, changes, items, groups, meta, notes, odds, same):
    wb = openpyxl.Workbook()
    pos_names = meta["pos"]

    # ---------------- Tổng quan ----------------
    ws = wb.active
    ws.title = "Tổng quan"
    ws["A1"] = "PHÂN TÍCH TÌNH HÌNH TĂNG GIÁ BÁN QUA CÁC THÁNG"
    ws["A1"].font = TITLE
    ws["A2"] = (f"Dữ liệu: Sổ chi tiết bán hàng {minfo[months[0]]['first']:%d/%m/%Y} – "
                f"{minfo[months[-1]]['last']:%d/%m/%Y}. Đơn giá chưa VAT, trước chiết khấu. "
                f"Đơn vị: đồng.")
    ws["A2"].font = Font(italic=True, color="595959")
    r = 4
    hdr(ws, r, 1, ["Tháng", "Doanh số bán", "Số món bán", "Số món tăng giá", "Số món giảm giá",
                   "% tăng giá bình quân", "DT tăng thêm do tăng giá (thực tế trong tháng)",
                   "Tác động cả tháng (ước tính)", "% tác động / Doanh số"], height=48)
    for m in months:
        r += 1
        its = [i for i in items if i["m"] == m]
        num_ = sum(g["num"] for (mm, _), g in groups.items() if mm == m)
        den = sum(g["den"] for (mm, _), g in groups.items() if mm == m)
        full = sum(i["full"] for i in its)
        put(ws, r, 1, mname(m, minfo), bold=True)
        put(ws, r, 2, minfo[m]["ds"], MONEY)
        put(ws, r, 3, len({ma for (ma, _, mm) in stats if mm == m}), QTY)
        put(ws, r, 4, sum(1 for i in its if i["diff"] > 0), QTY, fill=UP_FILL if any(i["diff"] > 0 for i in its) else None)
        put(ws, r, 5, sum(1 for i in its if i["diff"] < 0), QTY)
        put(ws, r, 6, num_ / den - 1 if den else None, PCT)
        put(ws, r, 7, sum(i["actual"] for i in its), MONEY)
        put(ws, r, 8, full, MONEY)
        put(ws, r, 9, full / minfo[m]["ds"] if minfo[m]["ds"] else None, PCT)
    r += 2
    ws.cell(r, 1, "TÓM TẮT").font = TITLE
    for m in reversed(months):
        for s in summary_text(m, items, groups, minfo, meta):
            r += 1
            ws.cell(r, 1, s).alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
            ws.row_dimensions[r].height = 15 * (1 + len(s) // 130)
            if not s.startswith("   "):
                ws.cell(r, 1).font = BOLD
            elif s.startswith("   •"):
                ws.cell(r, 1).font = Font(bold=True, color="C00000")
        r += 1
    r += 1
    ws.cell(r, 1, "Cách đọc").font = BOLD
    for s in [
        "• % tăng giá bình quân = mức giá cuối tháng so với cuối tháng trước, tính trên số lượng bán thực tế "
        "của tháng (không bị ảnh hưởng do khách gọi món đắt/rẻ nhiều hơn).",
        "• DT tăng thêm (thực tế) = (giá mới − giá cũ) × số lượng đã bán ở giá mới trong tháng (từ ngày áp dụng).",
        "• Tác động cả tháng = (giá mới − giá cũ) × toàn bộ số lượng bán trong tháng: mức doanh thu tăng thêm "
        "mỗi tháng từ nay nếu lượng bán giữ nguyên.",
        "• Tháng ghi '(đến dd/mm)' là tháng chưa đủ dữ liệu.",
        "• Món có vài bill lẻ tẻ bán giá khác (vd. Bún tươi 11.000 xen kẽ 13.000) KHÔNG tính là đổi giá vì giá chuẩn "
        "không đổi: xem sheet 'Giá lẻ trong tháng'. Món cùng tên nhưng khác mã hàng, giá khác nhau "
        "(vd. Combo nấm 69.000 / 99.000 ở POS007): xem sheet 'Cùng tên khác mã'.",
        "• Chi tiết: sheet 'Món đổi giá' (theo món), 'Theo nhóm', 'Chi tiết theo NH' (từng nhà hàng), "
        "'Bảng giá theo tháng' (đơn giá – SL – DT từng món mỗi tháng).",
    ]:
        r += 1
        ws.cell(r, 1, s).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
        ws.row_dimensions[r].height = 15 * (1 + len(s) // 130)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    widths(ws, [24, 16, 11, 11, 11, 13, 20, 18, 13])
    ws.freeze_panes = "A5"

    # ---------------- Theo nhóm ----------------
    wg = wb.create_sheet("Theo nhóm")
    wg["A1"] = "TÌNH HÌNH GIÁ BÁN THEO NHÓM HÀNG (MÃ THỐNG KÊ)"
    wg["A1"].font = TITLE
    r = 3
    cols = ["Tháng", "Nhóm", "Doanh số bán", "Số món bán", "Số món tăng giá", "Số món giảm giá",
            "% tăng giá bình quân", "DT tăng thêm (thực tế)", "Tác động cả tháng (ước tính)",
            "% tác động / DS nhóm"]
    hdr(wg, r, 1, cols)
    chart_rows = {}
    for m in reversed(months):
        keys = sorted([k for k in groups if k[0] == m],
                      key=lambda k: (-groups[k]["full"], -groups[k]["ds"]))
        start = r + 1
        for k in keys:
            g = groups[k]
            r += 1
            changed = g["up"] or g["down"]
            fill = (UP_FILL if g["up"] and not g["down"] else DOWN_FILL if g["down"] and not g["up"]
                    else MIX_FILL) if changed else None
            put(wg, r, 1, mname(m, minfo))
            put(wg, r, 2, k[1], bold=bool(changed), fill=fill)
            put(wg, r, 3, g["ds"], MONEY)
            put(wg, r, 4, len(g["items"]), QTY)
            put(wg, r, 5, g["up"], QTY)
            put(wg, r, 6, g["down"], QTY)
            put(wg, r, 7, g["num"] / g["den"] - 1 if g["den"] else None, PCT)
            put(wg, r, 8, g["actual"], MONEY)
            put(wg, r, 9, g["full"], MONEY)
            put(wg, r, 10, g["full"] / g["ds"] if g["ds"] else None, PCT)
        r += 1
        tot = [groups[k] for k in keys]
        num_, den = sum(g["num"] for g in tot), sum(g["den"] for g in tot)
        put(wg, r, 1, mname(m, minfo), bold=True, fill=TOTAL_FILL)
        put(wg, r, 2, "TỔNG", bold=True, fill=TOTAL_FILL)
        for c, v, f in [(3, sum(g["ds"] for g in tot), MONEY),
                        (4, len(set().union(*[g["items"] for g in tot])) if tot else 0, QTY),
                        (5, sum(g["up"] for g in tot), QTY), (6, sum(g["down"] for g in tot), QTY),
                        (7, num_ / den - 1 if den else None, PCT),
                        (8, sum(g["actual"] for g in tot), MONEY), (9, sum(g["full"] for g in tot), MONEY),
                        (10, sum(g["full"] for g in tot) / sum(g["ds"] for g in tot)
                         if sum(g["ds"] for g in tot) else None, PCT)]:
            put(wg, r, c, v, f, bold=True, fill=TOTAL_FILL)
        chart_rows[m] = [rr for rr in range(start, r) if wg.cell(rr, 9).value]
        r += 1
    widths(wg, [22, 26, 16, 10, 10, 10, 12, 17, 17, 12])
    wg.freeze_panes = "C4"
    # biểu đồ: tác động cả tháng theo nhóm của tháng gần nhất có đổi giá
    for m in reversed(months):
        rows = chart_rows.get(m)
        if rows:
            ch = BarChart()
            ch.type = "bar"
            ch.title = f"Tác động tăng/giảm giá theo nhóm – {mlabel(m)} (đồng/tháng)"
            ch.style = 10
            ch.add_data(Reference(wg, min_col=9, min_row=rows[0], max_row=rows[-1]), titles_from_data=False)
            ch.set_categories(Reference(wg, min_col=2, min_row=rows[0], max_row=rows[-1]))
            ch.legend = None
            ch.height, ch.width = 8, 18
            wg.add_chart(ch, "L3")
            break

    # ---------------- Món đổi giá ----------------
    wi = wb.create_sheet("Món đổi giá")
    wi["A1"] = "DANH SÁCH MÓN ĐỔI GIÁ BÁN (đỏ = tăng, xanh = giảm, vàng = nơi tăng nơi giảm)"
    wi["A1"].font = TITLE
    cols = ["Tháng", "Nhóm", "Mã hàng", "Tên hàng", "ĐVT", "Giá cũ", "Giá mới", "Chênh lệch", "% thay đổi",
            "Tăng/Giảm", "Ngày áp dụng", "Số NH đổi giá / số NH bán", "NH đổi giá", "NH không đổi giá (giá cuối tháng)",
            "SL bán trong tháng", "SL bán giá mới", "Doanh số tháng", "DT tăng thêm (thực tế)",
            "Tác động cả tháng (ước tính)"]
    hdr(wi, 3, 1, cols, height=45)
    r = 3
    for it in sorted(items, key=lambda i: (-i["m"][0], -i["m"][1], i["nhom"], -i["full"])):
        r += 1
        f = dir_fill(it["dir"])
        vals = [(mname(it["m"], minfo), None), (it["nhom"], None), (it["ma"], None), (it["ten"], None),
                (it["dvt"], None), (it["p0"], MONEY), (it["p1"], MONEY), (it["diff"], MONEY), (it["pct"], PCT),
                (it["dir"], None), (it["eff"], "dd/mm/yyyy"), (f"{it['n_pos']}/{it['n_sold']}", None),
                (it["pos_list"], None), (it["not_changed"], None), (it["qty"], QTY), (it["q_new"], QTY),
                (it["ds"], MONEY), (it["actual"], MONEY), (it["full"], MONEY)]
        for c, (v, fmt) in enumerate(vals, 1):
            put(wi, r, c, v, fmt, fill=f if c in (4, 10) else None)
    if r == 3:
        wi.cell(4, 1, "Không có món nào đổi giá trong kỳ dữ liệu.")
    widths(wi, [20, 22, 12, 38, 7, 11, 11, 11, 9, 9, 12, 11, 30, 22, 11, 11, 14, 15, 15])
    wi.freeze_panes = "E4"
    wi.auto_filter.ref = f"A3:{get_column_letter(len(cols))}{max(r, 4)}"

    # ---------------- Chi tiết theo NH ----------------
    wp = wb.create_sheet("Chi tiết theo NH")
    wp["A1"] = "ĐỔI GIÁ THEO TỪNG MÓN TẠI TỪNG NHÀ HÀNG"
    wp["A1"].font = TITLE
    cols = ["Tháng", "Nhà hàng", "Nhóm", "Mã hàng", "Tên hàng", "Giá cũ", "So với", "Giá mới",
            "% thay đổi", "Ngày áp dụng", "SL tháng", "SL giá mới", "Doanh số tháng",
            "DT tăng thêm (thực tế)", "Tác động cả tháng (ước tính)"]
    hdr(wp, 3, 1, cols, height=40)
    r = 3
    for c in sorted(changes, key=lambda c: (-c["m"][0], -c["m"][1], c["ma"], c["pos"])):
        r += 1
        info = meta["item"].get(c["ma"], {})
        f = UP_FILL if c["p1"] > c["p0"] else DOWN_FILL
        vals = [(mname(c["m"], minfo), None), (pos_names.get(c["pos"], c["pos"]), None),
                (nhom_of(meta, c["ma"], c["m"]), None), (c["ma"], None), (info.get("ten", ""), None),
                (c["p0"], MONEY), (c["base"], None), (c["p1"], MONEY), ((c["p1"] - c["p0"]) / c["p0"], PCT),
                (c["eff"], "dd/mm/yyyy"), (c["qty"], QTY), (c["q_new"], QTY), (c["ds"], MONEY),
                (c["actual"], MONEY), (c["full"], MONEY)]
        for i, (v, fmt) in enumerate(vals, 1):
            put(wp, r, i, v, fmt, fill=f if i == 9 else None)
    widths(wp, [20, 30, 22, 12, 38, 11, 15, 11, 9, 12, 10, 10, 14, 15, 15])
    wp.freeze_panes = "F4"
    wp.auto_filter.ref = f"A3:{get_column_letter(len(cols))}{max(r, 4)}"

    # ---------------- Bảng giá theo tháng ----------------
    wt = wb.create_sheet("Bảng giá theo tháng")
    wt["A1"] = ("BẢNG GIÁ – SỐ LƯỢNG – DOANH SỐ TỪNG MÓN QUA CÁC THÁNG "
                "(đơn giá = giá cuối tháng phổ biến nhất giữa các nhà hàng; ô tô màu = giá đổi so với tháng trước)")
    wt["A1"].font = TITLE
    sub = ["Nhóm", "Mã hàng", "Tên hàng", "ĐVT"]
    hdr(wt, 3, 1, sub + [""] * (len(months) * 3) + ["Số giá khác nhau giữa NH (tháng cuối)"])
    for i, m in enumerate(months):
        c = 5 + i * 3
        wt.merge_cells(start_row=3, start_column=c, end_row=3, end_column=c + 2)
        wt.cell(3, c, mname(m, minfo))
    hdr(wt, 4, 1, [""] * 4 + ["Đơn giá", "SL bán", "Doanh số"] * len(months) + [""],
        fill=SUB_FILL, font=BOLD, height=18)
    sys_price = {}
    agg = defaultdict(lambda: dict(qty=0.0, ds=0.0, w=Counter()))
    for (ma, pos, m), s in stats.items():
        a = agg[(ma, m)]
        a["qty"] += s["qty"]
        a["ds"] += s["ds"]
        if s["end"] is not None:
            a["w"][s["end"]] += abs(s["qty"]) or 1
    for k, a in agg.items():
        sys_price[k] = a["w"].most_common(1)[0][0] if a["w"] else None
    all_items = sorted({ma for (ma, _) in agg},
                       key=lambda ma: (meta["item"].get(ma, {}).get("nhom", ""),
                                       meta["item"].get(ma, {}).get("ten", "")))
    last_m = months[-1]
    r = 4
    for ma in all_items:
        info = meta["item"].get(ma, {})
        r += 1
        for c, v in enumerate([info.get("nhom", ""), ma, info.get("ten", ""), info.get("dvt", "")], 1):
            put(wt, r, c, v)
        prev = None
        for i, m in enumerate(months):
            c = 5 + i * 3
            a = agg.get((ma, m))
            p = sys_price.get((ma, m))
            fill = None
            if p is not None and prev is not None and abs(p - prev) >= 0.5:
                fill = UP_FILL if p > prev else DOWN_FILL
            put(wt, r, c, p, MONEY, fill=fill)
            put(wt, r, c + 1, a["qty"] if a else None, QTY)
            put(wt, r, c + 2, a["ds"] if a else None, MONEY)
            if p is not None:
                prev = p
        n = len({stats[k]["end"] for k in stats if k[0] == ma and k[2] == last_m and stats[k]["end"]})
        put(wt, r, 5 + len(months) * 3, n if n else None, QTY, fill=MIX_FILL if n > 1 else None)
    widths(wt, [22, 12, 40, 7] + [11, 9, 14] * len(months) + [14])
    wt.freeze_panes = "E5"
    wt.auto_filter.ref = f"A4:{get_column_letter(5 + len(months) * 3)}{r}"

    # ---------------- Giá khác nhau giữa NH ----------------
    wd = wb.create_sheet("Giá giữa các NH")
    wd["A1"] = f"MÓN CÓ GIÁ KHÁC NHAU GIỮA CÁC NHÀ HÀNG – giá cuối {mname(last_m, minfo)}"
    wd["A1"].font = TITLE
    poss = sorted({pos for (_, pos, m) in stats if m == last_m})
    hdr(wd, 3, 1, ["Nhóm", "Mã hàng", "Tên hàng", "Giá thấp nhất", "Giá cao nhất"]
        + [pos_names.get(p, p) for p in poss], height=45)
    r = 3
    for ma in all_items:
        ps = {pos: stats[(ma, pos, last_m)]["end"] for pos in poss
              if (ma, pos, last_m) in stats and stats[(ma, pos, last_m)]["end"]}
        if len(set(ps.values())) <= 1:
            continue
        info = meta["item"].get(ma, {})
        r += 1
        lo, hi = min(ps.values()), max(ps.values())
        for c, v in enumerate([info.get("nhom", ""), ma, info.get("ten", "")], 1):
            put(wd, r, c, v)
        put(wd, r, 4, lo, MONEY)
        put(wd, r, 5, hi, MONEY)
        for i, pos in enumerate(poss):
            v = ps.get(pos)
            put(wd, r, 6 + i, v, MONEY,
                fill=(UP_FILL if v == hi else DOWN_FILL if v == lo else None) if v is not None else None)
    widths(wd, [22, 12, 40, 11, 11] + [14] * len(poss))
    wd.freeze_panes = "D4"
    if r > 3:
        wd.auto_filter.ref = f"A3:{get_column_letter(5 + len(poss))}{r}"

    # ---------------- Giá lẻ trong tháng ----------------
    wo = wb.create_sheet("Giá lẻ trong tháng")
    wo["A1"] = ("BILL BÁN GIÁ KHÁC GIÁ CHUẨN (lẻ tẻ, xen kẽ giá chuẩn – KHÔNG phải đổi giá). "
                "Nên kiểm tra: nhập tay sai giá, giá cũ còn trên máy POS, giá khuyến mãi...")
    wo["A1"].font = TITLE
    cols = ["Tháng", "Nhóm", "Mã hàng", "Tên hàng", "ĐVT", "Giá chuẩn", "SL bán giá chuẩn", "Giá lẻ",
            "Chênh lệch", "SL bán giá lẻ", "% SL", "Doanh số giá lẻ", "Số bill", "Từ ngày", "Đến ngày",
            "Nhà hàng (SL)"]
    hdr(wo, 3, 1, cols, height=40)
    r = 3
    for o in sorted(odds, key=lambda o: (-o["m"][0], -o["m"][1], o["nhom"], o["ten"], o["price"])):
        r += 1
        vals = [(mname(o["m"], minfo), None), (o["nhom"], None), (o["ma"], None), (o["ten"], None),
                (o["dvt"], None), (o["main_p"], MONEY), (o["main_q"], QTY), (o["price"], MONEY),
                (o["price"] - o["main_p"], MONEY), (o["qty"], QTY), (o["share"], PCT), (o["ds"], MONEY),
                (o["n_bill"], QTY), (o["first"], "dd/mm/yyyy"), (o["last"], "dd/mm/yyyy"), (o["pos"], None)]
        for c, (v, fmt) in enumerate(vals, 1):
            put(wo, r, c, v, fmt, fill=(UP_FILL if o["price"] > o["main_p"] else DOWN_FILL) if c == 8 else None)
    if r == 3:
        wo.cell(4, 1, "Không có.")
    widths(wo, [20, 22, 12, 38, 7, 11, 10, 11, 11, 10, 8, 13, 8, 11, 11, 40])
    wo.freeze_panes = "E4"
    wo.auto_filter.ref = f"A3:{get_column_letter(len(cols))}{max(r, 4)}"

    # ---------------- Cùng tên khác mã ----------------
    wc = wb.create_sheet("Cùng tên khác mã")
    wc["A1"] = (f"MÓN CÙNG TÊN NHƯNG KHÁC MÃ HÀNG, GIÁ KHÁC NHAU – {mname(last_m, minfo)} "
                "(là 2 mặt hàng riêng, không phải đổi giá)")
    wc["A1"].font = TITLE
    hdr(wc, 3, 1, ["Tên hàng", "Mã hàng", "Nhóm", "Giá", "SL bán", "Doanh số", "Nhà hàng bán"])
    r = 3
    prev = None
    for o in same:
        r += 1
        fill = SUB_FILL if o["ten"] != prev and (r % 2 == 0) else None
        for c, (v, fmt) in enumerate([(o["ten"], None), (o["ma"], None), (o["nhom"], None), (o["price"], MONEY),
                                      (o["qty"], QTY), (o["ds"], MONEY), (o["pos"], None)], 1):
            put(wc, r, c, v, fmt)
        if o["ten"] == prev:
            wc.cell(r, 1).font = Font(color="808080")
        prev = o["ten"]
    if r == 3:
        wc.cell(4, 1, "Không có.")
    widths(wc, [40, 12, 22, 11, 10, 14, 60])
    wc.freeze_panes = "A4"

    # ---------------- Ghi chú ----------------
    wn = wb.create_sheet("Ghi chú")
    wn["A1"] = "NGUỒN DỮ LIỆU & CÁCH TÍNH"
    wn["A1"].font = TITLE
    hdr(wn, 3, 1, ["File", "Sử dụng"])
    r = 3
    for f, s in notes:
        r += 1
        put(wn, r, 1, f)
        put(wn, r, 2, s, align=WRAP)
    r += 2
    hdr(wn, r, 1, ["Tháng", "Từ ngày – đến ngày / số dòng"])
    for m in months:
        r += 1
        put(wn, r, 1, mname(m, minfo))
        put(wn, r, 2, f"{minfo[m]['first']:%d/%m/%Y} – {minfo[m]['last']:%d/%m/%Y}, {minfo[m]['lines']:,} dòng"
            + (" (CHƯA ĐỦ THÁNG)" if minfo[m]["partial"] else ""))
    r += 2
    doc = (__doc__ or "")
    for s in doc[doc.index("Cách tính"):].strip().splitlines():
        r += 1
        wn.cell(r, 1, s.rstrip())
        if s.startswith("Cách tính"):
            wn.cell(r, 1).font = BOLD
    widths(wn, [45, 110])

    wb.save(out_path)


# ======================================================================

def main(argv=None):
    ap = argparse.ArgumentParser(description="Phân tích tăng giá bán qua các tháng từ Sổ chi tiết bán hàng.")
    ap.add_argument("inputs", nargs="*", help="File / thư mục sổ chi tiết bán hàng (mặc định: thư mục script)")
    ap.add_argument("-o", "--output", default=None, help=f"File kết quả (mặc định {DEFAULT_OUT})")
    a = ap.parse_args(argv)
    inputs = a.inputs or [HERE]
    out = a.output or os.path.join(HERE, DEFAULT_OUT)
    print("Đọc dữ liệu...")
    lines, meta, notes = load(inputs, out)
    if not lines:
        print("[LỖI] Không tìm thấy dữ liệu Sổ chi tiết bán hàng trong:", ", ".join(inputs))
        return 1
    minfo = month_info(lines)
    print("Các tháng:", ", ".join(mname(m, minfo) for m in lines))
    months, stats, changes = analyse(lines)
    items = item_rollup(changes, stats, meta, months)
    groups = group_rollup(stats, items, meta, months)
    print()
    for m in reversed(months):
        for s in summary_text(m, items, groups, minfo, meta):
            print(s)
    odds = odd_prices(lines, stats, changes, meta)
    same = same_name_codes(stats, meta, months[-1])
    print(f"\nGiá lẻ (không phải đổi giá): {len({(o['m'], o['ma']) for o in odds})} món-tháng; "
          f"cùng tên khác mã: {len({o['ten'] for o in same})} tên.")
    build(out, months, minfo, stats, changes, items, groups, meta, notes, odds, same)
    print(f"\nĐã tạo: {out}")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
