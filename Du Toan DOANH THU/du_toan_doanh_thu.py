# -*- coding: utf-8 -*-
"""
BÁO CÁO THEO DÕI DOANH THU THEO NGÀY + DỰ TOÁN CẢ THÁNG
Nguồn: MISA - Sổ chi tiết bán hàng (So_chi_tiet_ban_hang.xlsx), xuất cả tháng tới ngày gần nhất.

Chỉ tiêu:
  - TR (doanh thu thuần)  = Doanh số bán - Chiết khấu - Giá trị trả lại - Giá trị giảm giá
  - Phải thu 131          = Tổng thanh toán (TR + Thuế GTGT) = số phát sinh Nợ 131
Dự toán (các ngày còn lại): xem mô tả phương pháp ở hàm du_toan():
  5111 theo TB cùng thứ từng POS -> 521, VAT theo tỷ lệ lũy kế từng POS -> 131 = 5111 - 521 + VAT.

Tham số user nhập: ThamSo_DuToan.xlsx (chạy lần đầu sẽ tự tạo mẫu)
  - Tăng trưởng chung, theo ngày (Noel, 31/12...), theo POS
  - % chiết khấu dự kiến theo POS (CTKM cuối năm), để trống = dùng tỷ lệ lũy kế
  - Kịch bản + xác suất -> dự toán kỳ vọng;  Kế hoạch TR tháng

Cách chạy:  python du_toan_doanh_thu.py [đường_dẫn_sổ.xlsx]
Kết quả:    BaoCao_DuToan_DoanhThu.xlsx (cùng thư mục)
"""
import sys
import calendar
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
INPUT = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "So_chi_tiet_ban_hang.xlsx"
OUTPUT = HERE / "BaoCao_DuToan_DoanhThu.xlsx"

PARAM_FILE = HERE / "ThamSo_DuToan.xlsx"   # file tham số user tự nhập (tự tạo mẫu nếu chưa có)

THU = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "CN"]
NUM_COLS = ["Doanh số bán", "Chiết khấu", "Giá trị trả lại", "Giá trị giảm giá",
            "Thuế GTGT", "Tổng thanh toán"]


# ----------------------------------------------------------------- đọc dữ liệu
def doc_so(path: Path) -> pd.DataFrame:
    raw = pd.read_excel(path, header=None, nrows=15)
    hdr = next(i for i, r in raw.iterrows() if "Ngày hạch toán" in r.values)
    df = pd.read_excel(path, header=hdr)
    df.columns = [str(c).strip() for c in df.columns]
    df["Ngày"] = pd.to_datetime(df["Ngày hạch toán"], errors="coerce")
    df = df[df["Ngày"].notna()].copy()          # bỏ dòng "Tổng cộng"
    for c in NUM_COLS:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    df["TR"] = df["Doanh số bán"] - df["Chiết khấu"] - df["Giá trị trả lại"] - df["Giá trị giảm giá"]
    df["PT131"] = df["Tổng thanh toán"]
    df["POS"] = df["Mã đơn vị kinh doanh"].fillna("KHÁC").astype(str)
    df["TenPOS"] = df["Tên đơn vị kinh doanh"].fillna(df["POS"]).astype(str)
    df["Nhom"] = df["Tên thống kê"].fillna("KHÁC").astype(str)
    df["Bill"] = df["Số chứng từ"].astype(str)
    return df


# ------------------------------------------------------------ tham số user
DEFAULT_KB = [("Thấp", -0.05, 0.25), ("Cơ sở", 0.0, 0.50), ("Cao", 0.10, 0.25)]


def _pct(v):
    """Nhận 10, '10%', 0.1 -> 0.10 ; trống -> None"""
    if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == "":
        return None
    if isinstance(v, str):
        v = float(v.replace("%", "").replace(",", ".").strip())
        return v / 100
    v = float(v)
    return v / 100 if abs(v) > 1.5 else v      # gõ 10 hiểu là 10%


def tao_mau_tham_so(path, nam, thang, ngay_cuoi, so_ngay, poss, ten_pos, rates):
    wb = Workbook()
    hd = lambda ws, r, t: [setattr(ws.cell(r, j, x), "font", WHITE_B) or setattr(ws.cell(r, j), "fill", BLUE)
                           for j, x in enumerate(t, 1)]
    inp = PatternFill("solid", fgColor="FFF2CC")
    note = Font(italic=True, color="595959")

    ws = wb.active
    ws.title = "Chung"
    ws["A1"] = f"THAM SỐ DỰ TOÁN - THÁNG {thang:02d}/{nam}"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws["A2"] = "Chỉ nhập vào ô nền vàng. Nhập % dạng 10% hoặc 10 (đều hiểu là 10%); số âm = giảm. Để trống = 0."
    ws["A2"].font = note
    hd(ws, 4, ["Tham số", "Giá trị", "Giải thích"])
    rows = [("Tăng trưởng chung (%)", None, "Áp cho MỌI ngày dự toán, mọi POS. VD cuối năm dự kiến đông hơn 2 tuần đầu: 8%"),
            ("Kế hoạch TR tháng (VND)", None, "Chỉ tiêu doanh thu thuần chưa VAT (nếu có) để so sánh")]
    for i, (a, b, c) in enumerate(rows, 5):
        ws.cell(i, 1, a); ws.cell(i, 2, b).fill = inp; ws.cell(i, 3, c).font = note
    ws.cell(6, 2).number_format = "#,##0"

    ws.cell(9, 1, "KỊCH BẢN & XÁC SUẤT").font = Font(bold=True, color="1F4E78")
    ws.cell(10, 1, "Mỗi kịch bản = tăng/giảm thêm so với dự toán cơ sở. Tổng xác suất nên = 100% "
                   "(nếu không, chương trình tự quy đổi). Dự toán KỲ VỌNG = Σ xác suất × kịch bản.").font = note
    hd(ws, 11, ["Kịch bản", "Tăng trưởng thêm (%)", "Xác suất (%)"])
    for i, (n, g, p) in enumerate(DEFAULT_KB, 12):
        ws.cell(i, 1, n).fill = inp
        ws.cell(i, 2, g).fill = inp; ws.cell(i, 2).number_format = "0%"
        ws.cell(i, 3, p).fill = inp; ws.cell(i, 3).number_format = "0%"
    for i in range(15, 17):
        for j in (1, 2, 3):
            ws.cell(i, j).fill = inp
    ws.cell(17, 1, "(có thể thêm kịch bản ở dòng 15-16)").font = note
    for c, w in zip("ABC", [30, 22, 90]):
        ws.column_dimensions[c].width = w

    ws = wb.create_sheet("TheoNgay")
    ws["A1"] = "TĂNG TRƯỞNG THEO NGÀY (cộng dồn với tăng trưởng chung)"
    ws["A1"].font = Font(bold=True, size=13, color="1F4E78")
    ws["A2"] = "VD: 24/12 Noel 30%, 31/12 giao thừa 40%, ngày mưa bão -20%. Chỉ áp cho ngày dự toán (ngày đã có số bỏ qua)."
    ws["A2"].font = note
    hd(ws, 4, ["Ngày", "Thứ", "Tăng trưởng (%)", "Ghi chú"])
    r = 5
    for d in pd.date_range(f"{nam}-{thang:02d}-01", periods=so_ngay):
        ws.cell(r, 1, d.to_pydatetime()).number_format = "dd/mm/yyyy"
        ws.cell(r, 2, THU[d.dayofweek])
        ws.cell(r, 3).number_format = "0%"
        if d > ngay_cuoi:
            ws.cell(r, 3).fill = inp; ws.cell(r, 4).fill = inp
        else:
            ws.cell(r, 4, "đã có số thực tế").font = note
        r += 1
    for c, w in zip("ABCD", [12, 8, 16, 40]):
        ws.column_dimensions[c].width = w

    ws = wb.create_sheet("TheoPOS")
    ws["A1"] = "THEO POS (cộng dồn với tăng trưởng chung & theo ngày)"
    ws["A1"].font = Font(bold=True, size=13, color="1F4E78")
    ws["A2"] = ("Tăng trưởng: VD POS khai trương lại / sửa chữa. % CK dự kiến: để trống = dùng % CK lũy kế "
                "thực tế (cột C); nhập nếu cuối tháng chạy CTKM mạnh hơn/nhẹ hơn.")
    ws["A2"].font = note
    hd(ws, 4, ["Mã POS", "Tên POS", "% CK lũy kế (tham khảo)", "Tăng trưởng (%)", "% CK dự kiến"])
    for i, p in enumerate(poss, 5):
        ws.cell(i, 1, p); ws.cell(i, 2, ten_pos.get(p, p))
        ws.cell(i, 3, float(rates.loc[p, "CK"])).number_format = "0.0%"
        for j in (4, 5):
            ws.cell(i, j).fill = inp; ws.cell(i, j).number_format = "0.0%"
    for c, w in zip("ABCDE", [10, 34, 22, 16, 14]):
        ws.column_dimensions[c].width = w
    wb.save(path)


def doc_tham_so(path, poss):
    ts = {"g_chung": 0.0, "ke_hoach": None, "kb": list(DEFAULT_KB), "g_ngay": {}, "g_pos": {}, "ck_pos": {}}
    if not path.exists():
        return ts
    x = pd.read_excel(path, sheet_name=None, header=None)
    c = x.get("Chung")
    if c is not None:
        for _, r in c.iterrows():
            k = str(r[0]).strip()
            if k.startswith("Tăng trưởng chung"):
                ts["g_chung"] = _pct(r[1]) or 0.0
            elif k.startswith("Kế hoạch TR"):
                v = pd.to_numeric(r[1], errors="coerce")
                ts["ke_hoach"] = float(v) if pd.notna(v) and v > 0 else None
        start = c.index[c[0].astype(str).str.strip() == "Kịch bản"]
        if len(start):
            kb = []
            for _, r in c.loc[start[0] + 1:].iterrows():
                if pd.isna(r[0]) or str(r[0]).startswith("("):
                    continue
                p = _pct(r[2])
                if p:
                    kb.append((str(r[0]).strip(), _pct(r[1]) or 0.0, p))
            if kb:
                tot = sum(k[2] for k in kb)
                ts["kb"] = [(n, g, p / tot) for n, g, p in kb]
    t = x.get("TheoNgay")
    if t is not None:
        for _, r in t.iloc[4:].iterrows():
            d = pd.to_datetime(r[0], errors="coerce", dayfirst=True)
            g = _pct(r[2])
            if pd.notna(d) and g:
                ts["g_ngay"][d.normalize()] = g
    p = x.get("TheoPOS")
    if p is not None:
        for _, r in p.iloc[4:].iterrows():
            code = str(r[0]).strip()
            if code in poss:
                if _pct(r[3]):
                    ts["g_pos"][code] = _pct(r[3])
                if _pct(r[4]) is not None:
                    ts["ck_pos"][code] = _pct(r[4])
    return ts


# --------------------------------------------------------------------- dự toán
# Phương pháp (cơ sở):
#   1) Doanh số 5111 ngày dự toán = TB doanh số các ngày CÙNG THỨ của từng POS
#      (kịch bản thấp/cao = min/max cùng thứ).
#   2) 521 (chiết khấu) = 5111 dự toán × tỷ lệ CK lũy kế của POS đó
#      (CK theo ngày dao động mạnh vì CTKM, tỷ lệ lũy kế theo POS ổn định hơn).
#      Trả lại / giảm giá tính tương tự.
#   3) TR = 5111 - 521 - trả lại - giảm giá
#   4) VAT = TR × thuế suất bình quân lũy kế của POS;  131 = TR + VAT
#   5) Tham số user: 5111 dự toán × (1+TT chung) × (1+TT ngày) × (1+TT POS);
#      % CK POS có thể ghi đè. Kịch bản: × (1+TT kịch bản); KỲ VỌNG = Σ xác suất × kịch bản.
COMP = ["DS", "CK", "TLGG", "TR", "VAT", "PT131"]


def du_toan(df: pd.DataFrame, ts=None):
    nam, thang = df["Ngày"].dt.year.mode()[0], df["Ngày"].dt.month.mode()[0]
    so_ngay = calendar.monthrange(nam, thang)[1]
    ngay_cuoi = df["Ngày"].max()
    all_days = pd.date_range(f"{nam}-{thang:02d}-01", periods=so_ngay)
    poss = sorted(df["POS"].unique())

    d = df.assign(DS=df["Doanh số bán"], CK=df["Chiết khấu"],
                  TLGG=df["Giá trị trả lại"] + df["Giá trị giảm giá"], VAT=df["Thuế GTGT"])
    act = (d.groupby(["Ngày", "POS"])
             .agg(DS=("DS", "sum"), CK=("CK", "sum"), TLGG=("TLGG", "sum"), TR=("TR", "sum"),
                  VAT=("VAT", "sum"), PT131=("PT131", "sum"), Bill=("Bill", "nunique"))
             .reset_index())
    days_act = pd.DatetimeIndex(sorted(df["Ngày"].unique()))
    grid = pd.MultiIndex.from_product([days_act, poss], names=["Ngày", "POS"]).to_frame(index=False)
    full = grid.merge(act, how="left").fillna(0)
    full["dow"] = full["Ngày"].dt.dayofweek

    # tỷ lệ lũy kế theo POS
    s = full.groupby("POS")[["DS", "CK", "TLGG", "TR", "VAT"]].sum()
    rate_ck = (s["CK"] / s["DS"]).fillna(0)
    rate_tg = (s["TLGG"] / s["DS"]).fillna(0)
    rate_vat = (s["VAT"] / s["TR"]).fillna(0)

    by = full.groupby(["POS", "dow"])
    ds_mean, ds_min, ds_max = by["DS"].mean(), by["DS"].min(), by["DS"].max()
    bill_mean = by["Bill"].mean()
    ds_all, bill_all = full.groupby("POS")["DS"].mean(), full.groupby("POS")["Bill"].mean()

    ts = ts or {"g_chung": 0.0, "g_ngay": {}, "g_pos": {}, "ck_pos": {}}
    ck_dt = {p: ts["ck_pos"].get(p, rate_ck[p]) for p in poss}

    def tach(ds, p):
        ck, tg = ds * ck_dt[p], ds * rate_tg[p]
        tr = ds - ck - tg
        vat = tr * rate_vat[p]
        return {"DS": ds, "CK": ck, "TLGG": tg, "TR": tr, "VAT": vat, "PT131": tr + vat}

    idx = full.set_index(["Ngày", "POS"])
    rows = []
    for day in all_days:
        thuc_te = day <= ngay_cuoi
        for p in poss:
            if thuc_te:
                if (day, p) in idx.index:
                    x = idx.loc[(day, p)]
                    v = {c: float(x[c]) for c in COMP}
                    bill = float(x["Bill"])
                else:
                    v, bill = {c: 0.0 for c in COMP}, 0.0
                lo = hi = v["PT131"]
                tr_lo = tr_hi = v["TR"]
            else:
                k = (p, day.dayofweek)
                hs = (1 + ts["g_chung"]) * (1 + ts["g_ngay"].get(day.normalize(), 0.0)) * (1 + ts["g_pos"].get(p, 0.0))
                m = ds_mean[k] if k in ds_mean.index else ds_all[p]
                v = tach(m * hs, p)
                bill = (bill_mean[k] if k in bill_mean.index else bill_all[p]) * hs
                l = tach((ds_min[k] if k in ds_min.index else m) * hs, p)
                h = tach((ds_max[k] if k in ds_max.index else m) * hs, p)
                lo, hi, tr_lo, tr_hi = l["PT131"], h["PT131"], l["TR"], h["TR"]
            rows.append({"Ngày": day, "POS": p, "Loại": "Thực tế" if thuc_te else "Dự toán",
                         **v, "Bill": bill, "TR_thap": tr_lo, "TR_cao": tr_hi,
                         "PT131_thap": lo, "PT131_cao": hi})
    fc = pd.DataFrame(rows)
    rates = pd.DataFrame({"CK": rate_ck, "TLGG": rate_tg, "VAT": rate_vat})
    rates["CK_dt"] = pd.Series(ck_dt)
    return fc, ngay_cuoi, nam, thang, so_ngay, poss, rates


# ---------------------------------------------------------------- xuất Excel
BLUE = PatternFill("solid", fgColor="1F4E78")
LIGHT = PatternFill("solid", fgColor="DDEBF7")
FCST = PatternFill("solid", fgColor="FFF2CC")
TOT = PatternFill("solid", fgColor="E2EFDA")
WHITE_B = Font(bold=True, color="FFFFFF")
B = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUM = "#,##0;[Red]-#,##0"
PCT = "0.0%"


def header(ws, row, titles, widths=None):
    for j, t in enumerate(titles, 1):
        c = ws.cell(row, j, t)
        c.fill, c.font, c.border = BLUE, WHITE_B, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 32
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w


def put(ws, row, vals, fmt=None, fill=None, bold=False):
    for j, v in enumerate(vals, 1):
        c = ws.cell(row, j, v)
        c.border = BOX
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            c.number_format = (fmt[j - 1] if isinstance(fmt, list) else fmt) or NUM
        if fill:
            c.fill = fill
        if bold:
            c.font = B


def title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws["A2"] = sub
    ws["A2"].font = Font(italic=True, color="595959")


def xuat(df, fc, ngay_cuoi, nam, thang, so_ngay, poss, rates, ts):
    wb = Workbook()
    con_lai = so_ngay - ngay_cuoi.day
    sub = (f"Tháng {thang:02d}/{nam} - thực tế đến {ngay_cuoi:%d/%m/%Y}, dự toán {con_lai} ngày còn lại: "
           f"5111 = TB cùng thứ từng POS × tăng trưởng; 521, VAT = tỷ lệ từng POS; 131 = 5111 - 521 + VAT. "
           f"Các sheet chi tiết là dự toán CƠ SỞ (chưa nhân kịch bản)")
    ten_pos = df.groupby("POS")["TenPOS"].first().to_dict()
    is_tt, is_dt = fc["Loại"] == "Thực tế", fc["Loại"] == "Dự toán"
    S = lambda col, mask=None: float(fc.loc[mask, col].sum()) if mask is not None else float(fc[col].sum())
    n_tt = fc.loc[is_tt, "Ngày"].nunique()

    # ================= 1. Tổng quan
    kb = ts["kb"]
    m_kv = sum(p * (1 + g) for _, g, p in kb)          # hệ số kỳ vọng trên phần dự toán
    ws = wb.active
    ws.title = "Tong quan"
    title(ws, "BÁO CÁO DOANH THU & DỰ TOÁN THÁNG", sub)
    cols = (["Chỉ tiêu (tài khoản)", f"Thực tế {n_tt} ngày", "BQ / ngày", f"Dự toán cơ sở {con_lai} ngày còn lại",
             "Cả tháng - CƠ SỞ"] + [f"Cả tháng - KB {n}\n({g:+.0%}, xác suất {p:.0%})" for n, g, p in kb]
            + ["DỰ TOÁN KỲ VỌNG\n(theo xác suất)", "% đã đạt / kỳ vọng"])
    header(ws, 4, cols, [36, 18, 16, 20, 18] + [18] * len(kb) + [20, 12])
    ws.row_dimensions[4].height = 45
    lines = [("Doanh số bán - Có 5111", "DS"), ("(-) Chiết khấu - Nợ 521", "CK"),
             ("(-) Trả lại / giảm giá", "TLGG"), ("= TR doanh thu thuần", "TR"),
             ("(+) Thuế GTGT - Có 3331", "VAT"), ("= Phải thu - Nợ 131", "PT131")]
    r = 5
    kv = {}
    for name, col in lines:
        tt, dt = S(col, is_tt), S(col, is_dt)
        kv[col] = tt + dt * m_kv
        bold = name.startswith("=")
        vals = ([name, tt, tt / n_tt, dt, tt + dt] + [tt + dt * (1 + g) for _, g, _ in kb]
                + [kv[col], tt / kv[col] if kv[col] else None])
        put(ws, r, vals, fmt=[None] + [NUM] * (5 + len(kb)) + [PCT], fill=TOT if bold else None, bold=bold)
        ws.cell(r, 4).fill = FCST
        ws.cell(r, 6 + len(kb)).font = Font(bold=True, color="C00000")
        r += 1

    if ts["ke_hoach"]:
        kh = ts["ke_hoach"]
        r += 1
        put(ws, r, ["Kế hoạch TR tháng", kh]); r += 1
        put(ws, r, ["TR kỳ vọng / Kế hoạch", kv["TR"] / kh], fmt=PCT); r += 1
        put(ws, r, ["Chênh lệch TR kỳ vọng - Kế hoạch", kv["TR"] - kh]); r += 1
        if con_lai:
            put(ws, r, ["TR cần / ngày còn lại để đạt KH", (kh - S("TR", is_tt)) / con_lai]); r += 1
            put(ws, r, ["TR dự toán BQ / ngày còn lại (kỳ vọng)", S("TR", is_dt) * m_kv / con_lai]); r += 1

    # biên độ lịch sử
    r += 1
    put(ws, r, ["Biên độ lịch sử (ngày cùng thứ thấp nhất / cao nhất)", "Thấp", "Cao"], fill=LIGHT, bold=True); r += 1
    for name, col in [("TR cả tháng", "TR"), ("131 cả tháng", "PT131")]:
        put(ws, r, [name, S(col, is_tt) + S(f"{col}_thap", is_dt), S(col, is_tt) + S(f"{col}_cao", is_dt)]); r += 1

    # tham số đang áp dụng
    r += 1
    note = Font(italic=True, color="595959")
    put(ws, r, ["THAM SỐ ĐANG ÁP DỤNG (sửa ở file ThamSo_DuToan.xlsx)", "Giá trị"], fill=LIGHT, bold=True); r += 1
    put(ws, r, ["Tăng trưởng chung", ts["g_chung"]], fmt=PCT); r += 1
    for d, g in sorted(ts["g_ngay"].items()):
        if d > ngay_cuoi:
            put(ws, r, [f"Tăng trưởng ngày {d:%d/%m} ({THU[d.dayofweek]})", g], fmt=PCT); r += 1
    for p, g in ts["g_pos"].items():
        put(ws, r, [f"Tăng trưởng {ten_pos.get(p, p)}", g], fmt=PCT); r += 1
    for p, c in ts["ck_pos"].items():
        put(ws, r, [f"% CK dự kiến {p} (lũy kế {rates.loc[p, 'CK']:.1%})", c], fmt=PCT); r += 1
    for n, g, p in kb:
        put(ws, r, [f"Kịch bản {n}: {g:+.0%}", p], fmt=PCT); r += 1
    put(ws, r, ["Hệ số kỳ vọng trên phần dự toán", m_kv], fmt="0.000"); r += 1
    ws.cell(r, 1, "Công thức ngày dự toán: 5111 = TB cùng thứ × (1+TT chung) × (1+TT ngày) × (1+TT POS) × (1+TT kịch bản); "
                  "521 = 5111 × %CK; VAT = TR × %VAT; 131 = 5111 - 521 + VAT").font = note

    # bình quân theo thứ
    r += 2
    header(ws, r, ["Bình quân theo thứ (thực tế)", "Số ngày", "5111 / ngày", "521 / ngày", "TR / ngày",
                   "% CK", "131 / ngày", "Bill / ngày"])
    a = fc[is_tt].groupby("Ngày")[["DS", "CK", "TR", "PT131", "Bill"]].sum().reset_index()
    a["dow"] = a["Ngày"].dt.dayofweek
    g = a.groupby("dow").agg(n=("DS", "size"), DS=("DS", "mean"), CK=("CK", "mean"), TR=("TR", "mean"),
                             PT=("PT131", "mean"), bill=("Bill", "mean"))
    for dow, x in g.iterrows():
        r += 1
        put(ws, r, [THU[dow], int(x["n"]), x["DS"], x["CK"], x["TR"], x["CK"] / x["DS"] if x["DS"] else 0,
                    x["PT"], x["bill"]], fmt=[None, "0", NUM, NUM, NUM, PCT, NUM, "#,##0"])

    # ================= 2. Theo ngày
    ws = wb.create_sheet("Theo ngay")
    title(ws, "THEO NGÀY: thực tế + dự toán (dòng vàng = dự toán)", sub)
    cols = ["Ngày", "Thứ", "Loại", "5111 Doanh số", "521 Chiết khấu", "Trả lại/GG", "TR thuần",
            "3331 VAT", "131 Phải thu", "Số bill", "TR lũy kế", "131 lũy kế", "131 thấp", "131 cao"]
    header(ws, 4, cols, [12, 8, 9, 16, 15, 11, 16, 14, 16, 8, 17, 17, 15, 15])
    day = fc.groupby(["Ngày", "Loại"])[COMP + ["Bill", "PT131_thap", "PT131_cao"]].sum().reset_index().sort_values("Ngày")
    lk_tr = lk_pt = 0
    r = 5
    for _, x in day.iterrows():
        lk_tr += x["TR"]; lk_pt += x["PT131"]
        f = x["Loại"] == "Dự toán"
        put(ws, r, [x["Ngày"].to_pydatetime(), THU[x["Ngày"].dayofweek], x["Loại"], x["DS"], x["CK"], x["TLGG"],
                    x["TR"], x["VAT"], x["PT131"], round(x["Bill"]), lk_tr, lk_pt,
                    x["PT131_thap"] if f else None, x["PT131_cao"] if f else None],
            fmt=[None, None, None] + [NUM] * 6 + ["#,##0"] + [NUM] * 4, fill=FCST if f else None)
        ws.cell(r, 1).number_format = "dd/mm/yyyy"
        if x["Ngày"].dayofweek >= 5:
            ws.cell(r, 2).font = Font(bold=True, color="C00000")
        r += 1
    put(ws, r, ["TỔNG THÁNG", None, None] + [day[c].sum() for c in COMP] + [round(day["Bill"].sum()), None, None,
                None, None], fill=TOT, bold=True)
    ws.freeze_panes = "D5"
    last = r - 1
    ch = BarChart()
    ch.title = "131 phải thu theo ngày + lũy kế"
    ch.add_data(Reference(ws, min_col=9, min_row=4, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=last))
    ch.height, ch.width = 9, 26
    ln = LineChart()
    ln.add_data(Reference(ws, min_col=12, min_row=4, max_row=last), titles_from_data=True)
    ln.y_axis.axId = 200
    ln.y_axis.crosses = "max"
    ch += ln
    ws.add_chart(ch, "P4")

    # ================= 3. Theo POS
    ws = wb.create_sheet("Theo POS")
    title(ws, "THEO ĐIỂM BÁN (POS) - DỰ TOÁN CẢ THÁNG", sub)
    header(ws, 4, ["Mã POS", "Tên POS", "% CK lũy kế", "% VAT", "131 thực tế", "TR thực tế",
                   "5111 tháng", "521 tháng", "TR THÁNG", "VAT tháng", "131 THÁNG", "131 thấp", "131 cao", "Tỷ trọng TR"],
           [9, 28, 10, 8, 16, 16, 16, 15, 16, 14, 16, 15, 15, 10])
    r = 5
    tot_tr = S("TR")
    agg = lambda m: fc[m].groupby("POS")[COMP + ["PT131_thap", "PT131_cao", "TR_thap"]].sum()
    pa, pt = fc.groupby("POS")[COMP].sum(), agg(is_tt)
    pd_ = agg(is_dt).reindex(poss, fill_value=0)
    for p in poss:
        lo = pt.loc[p, "PT131"] + pd_.loc[p, "PT131_thap"]
        hi = pt.loc[p, "PT131"] + pd_.loc[p, "PT131_cao"]
        put(ws, r, [p, ten_pos.get(p, p), rates.loc[p, "CK"], rates.loc[p, "VAT"], pt.loc[p, "PT131"], pt.loc[p, "TR"],
                    pa.loc[p, "DS"], pa.loc[p, "CK"], pa.loc[p, "TR"], pa.loc[p, "VAT"], pa.loc[p, "PT131"], lo, hi,
                    pa.loc[p, "TR"] / tot_tr], fmt=[None, None, PCT, PCT] + [NUM] * 9 + [PCT])
        r += 1
    put(ws, r, ["TỔNG", None, S("CK") / S("DS"), S("VAT") / S("TR"), S("PT131", is_tt), S("TR", is_tt), S("DS"), S("CK"),
                S("TR"), S("VAT"), S("PT131"), S("PT131", is_tt) + S("PT131_thap", is_dt),
                S("PT131", is_tt) + S("PT131_cao", is_dt), 1.0],
        fmt=[None, None, PCT, PCT] + [NUM] * 9 + [PCT], fill=TOT, bold=True)
    ws.freeze_panes = "C5"

    r += 3
    ws.cell(r - 1, 1, "131 phải thu theo ngày × POS (dòng vàng = dự toán)").font = B
    header(ws, r, ["Ngày", "Loại"] + poss + ["Tổng"])
    mat = fc.pivot_table(index=["Ngày", "Loại"], columns="POS", values="PT131", aggfunc="sum").reset_index()
    for _, x in mat.sort_values("Ngày").iterrows():
        r += 1
        vals = [x[pp] for pp in poss]
        put(ws, r, [x["Ngày"].to_pydatetime(), x["Loại"]] + vals + [sum(vals)],
            fill=FCST if x["Loại"] == "Dự toán" else None)
        ws.cell(r, 1).number_format = "dd/mm/yyyy"

    # ================= 4. Theo nhóm hàng (thực tế)
    ws = wb.create_sheet("Theo nhom hang")
    title(ws, "THEO NHÓM HÀNG (mã thống kê) - lũy kế thực tế", sub)
    header(ws, 4, ["Nhóm hàng", "Số lượng", "5111 Doanh số", "521 Chiết khấu", "% CK", "TR thuần", "131 Phải thu", "Tỷ trọng TR"],
           [26, 12, 16, 15, 9, 16, 16, 11])
    g = (df.groupby("Nhom").agg(SL=("Số lượng bán", "sum"), DS=("Doanh số bán", "sum"),
                                CK=("Chiết khấu", "sum"), TR=("TR", "sum"), PT=("PT131", "sum"))
           .sort_values("TR", ascending=False))
    tr_tt = g["TR"].sum()
    r = 5
    for name, x in g.iterrows():
        put(ws, r, [name, x["SL"], x["DS"], x["CK"], x["CK"] / x["DS"] if x["DS"] else 0, x["TR"], x["PT"], x["TR"] / tr_tt],
            fmt=[None, NUM, NUM, NUM, PCT, NUM, NUM, PCT])
        r += 1
    put(ws, r, ["TỔNG", g["SL"].sum(), g["DS"].sum(), g["CK"].sum(), g["CK"].sum() / g["DS"].sum(), tr_tt,
                g["PT"].sum(), 1.0], fmt=[None, NUM, NUM, NUM, PCT, NUM, NUM, PCT], fill=TOT, bold=True)

    # ================= 5. Đối chiếu
    ws = wb.create_sheet("Doi chieu")
    title(ws, "KIỂM TRA SỐ LIỆU", "Thực tế so với dòng 'Tổng cộng' cuối sổ MISA; dự toán kiểm tra 5111 - 521 - TL/GG + VAT = 131")
    header(ws, 4, ["Chỉ tiêu", "Tính lại", "Sổ MISA", "Chênh lệch"], [34, 18, 18, 14])
    raw = pd.read_excel(INPUT, header=None)
    tong = raw[raw[0].astype(str).str.strip() == "Tổng cộng"]
    hdr = next(i for i, rr in raw.head(15).iterrows() if "Ngày hạch toán" in rr.values)
    cn = [str(c).strip() for c in raw.iloc[hdr]]
    r = 5
    for col in ["Doanh số bán", "Chiết khấu", "Thuế GTGT", "Tổng thanh toán"]:
        misa = float(tong.iloc[0, cn.index(col)]) if len(tong) else None
        tinh = float(df[col].sum())
        put(ws, r, [col, tinh, misa, (tinh - misa) if misa is not None else None])
        r += 1
    r += 1
    for lbl, m in [("Thực tế", is_tt), ("Dự toán", is_dt), ("Cả tháng", None)]:
        lhs = S("DS", m) - S("CK", m) - S("TLGG", m) + S("VAT", m)
        put(ws, r, [f"{lbl}: 5111-521-TL/GG+VAT  vs  131", lhs, S("PT131", m), lhs - S("PT131", m)])
        r += 1

    wb.save(OUTPUT)


def main():
    if not INPUT.exists():
        sys.exit(f"Không thấy file: {INPUT}")
    df = doc_so(INPUT)
    poss = sorted(df["POS"].unique())
    ts = doc_tham_so(PARAM_FILE, poss)
    fc, ngay_cuoi, nam, thang, so_ngay, poss, rates = du_toan(df, ts)
    if not PARAM_FILE.exists():
        tao_mau_tham_so(PARAM_FILE, nam, thang, ngay_cuoi, so_ngay, poss,
                        df.groupby("POS")["TenPOS"].first().to_dict(), rates)
        print(f"Đã tạo file tham số mẫu: {PARAM_FILE.name} -> nhập tăng trưởng/xác suất rồi chạy lại")
    xuat(df, fc, ngay_cuoi, nam, thang, so_ngay, poss, rates, ts)
    m_kv = sum(p * (1 + g) for _, g, p in ts["kb"])
    f = lambda v: f"{v:,.0f}".replace(",", ".")
    print(f"Tháng {thang:02d}/{nam} - thực tế đến {ngay_cuoi:%d/%m/%Y}")
    print(f"{'':22}{'Thực tế':>16}{'Cả tháng CS':>16}{'Kỳ vọng':>16}")
    for name, c in [("5111 Doanh số", "DS"), ("521 Chiết khấu", "CK"), ("TR thuần", "TR"),
                    ("3331 VAT", "VAT"), ("131 Phải thu", "PT131")]:
        tt, dt = fc.loc[fc['Loại'] == 'Thực tế', c].sum(), fc.loc[fc['Loại'] == 'Dự toán', c].sum()
        print(f"  {name:20}{f(tt):>16}{f(tt + dt):>16}{f(tt + dt * m_kv):>16}")
    print(f"Đã xuất: {OUTPUT}")


if __name__ == "__main__":
    main()
