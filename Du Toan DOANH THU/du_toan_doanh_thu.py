# -*- coding: utf-8 -*-
"""
BÁO CÁO THEO DÕI DOANH THU THEO NGÀY + DỰ TOÁN CẢ THÁNG
Nguồn: MISA - Sổ chi tiết bán hàng (So_chi_tiet_ban_hang.xlsx), xuất cả tháng tới ngày gần nhất.

Chỉ tiêu:
  - TR (doanh thu thuần)  = Doanh số bán - Chiết khấu - Giá trị trả lại - Giá trị giảm giá
  - Phải thu 131          = Tổng thanh toán (TR + Thuế GTGT) = số phát sinh Nợ 131
Dự toán: các ngày còn lại trong tháng = trung bình các ngày CÙNG THỨ đã có số liệu,
tính riêng từng POS rồi cộng lại, nhân thêm hệ số ngày đặc biệt (nếu khai báo bên dưới).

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

# Hệ số cho ngày đặc biệt (chỉ áp dụng cho ngày DỰ TOÁN). Ví dụ:
#   {24: 1.3, 25: 1.2, 31: 1.4}  -> 24/12 dự toán = 130% trung bình cùng thứ
# Để trống {} = không điều chỉnh.
HE_SO_NGAY_DAC_BIET = {}

# Kế hoạch / chỉ tiêu tháng (TR, chưa VAT). Để None nếu không có.
KE_HOACH_TR_THANG = None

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


# --------------------------------------------------------------------- dự toán
def du_toan(df: pd.DataFrame):
    nam, thang = df["Ngày"].dt.year.mode()[0], df["Ngày"].dt.month.mode()[0]
    so_ngay = calendar.monthrange(nam, thang)[1]
    ngay_cuoi = df["Ngày"].max()
    all_days = pd.date_range(f"{nam}-{thang:02d}-01", periods=so_ngay)

    # thực tế theo ngày × POS
    act = (df.groupby(["Ngày", "POS"])
             .agg(TR=("TR", "sum"), PT131=("PT131", "sum"), Bill=("Bill", "nunique"))
             .reset_index())
    act["dow"] = act["Ngày"].dt.dayofweek
    poss = sorted(df["POS"].unique())

    # trung bình cùng thứ theo POS (fallback: trung bình mọi ngày của POS)
    days_act = pd.DatetimeIndex(sorted(df["Ngày"].unique()))
    grid = pd.MultiIndex.from_product([days_act, poss], names=["Ngày", "POS"]).to_frame(index=False)
    full = grid.merge(act.drop(columns="dow"), how="left").fillna(0)
    full["dow"] = full["Ngày"].dt.dayofweek
    mean_dow = full.groupby(["POS", "dow"])[["TR", "PT131", "Bill"]].mean()
    mean_all = full.groupby("POS")[["TR", "PT131", "Bill"]].mean()

    rows = []
    for d in all_days:
        thuc_te = d <= ngay_cuoi
        for p in poss:
            if thuc_te:
                r = full[(full["Ngày"] == d) & (full["POS"] == p)]
                v = r[["TR", "PT131", "Bill"]].iloc[0] if len(r) else pd.Series({"TR": 0, "PT131": 0, "Bill": 0})
            else:
                key = (p, d.dayofweek)
                v = mean_dow.loc[key] if key in mean_dow.index else mean_all.loc[p]
                v = v * HE_SO_NGAY_DAC_BIET.get(d.day, 1.0)
            rows.append({"Ngày": d, "POS": p, "Loại": "Thực tế" if thuc_te else "Dự toán",
                         "TR": float(v["TR"]), "PT131": float(v["PT131"]), "Bill": float(v["Bill"])})
    fc = pd.DataFrame(rows)
    return fc, ngay_cuoi, nam, thang, so_ngay, poss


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


def xuat(df, fc, ngay_cuoi, nam, thang, so_ngay, poss):
    wb = Workbook()
    sub = (f"Tháng {thang:02d}/{nam} - số liệu thực tế đến {ngay_cuoi:%d/%m/%Y}, "
           f"dự toán {so_ngay - ngay_cuoi.day} ngày còn lại theo TB cùng thứ từng POS")
    ten_pos = df.groupby("POS")["TenPOS"].first().to_dict()

    day = (fc.groupby(["Ngày", "Loại"])[["TR", "PT131", "Bill"]].sum().reset_index())
    act_d = day[day["Loại"] == "Thực tế"]
    fc_d = day[day["Loại"] == "Dự toán"]
    tr_tt, pt_tt = act_d["TR"].sum(), act_d["PT131"].sum()
    tr_dt, pt_dt = fc_d["TR"].sum(), fc_d["PT131"].sum()
    n_tt = len(act_d)

    # ---------------- 1. Tổng quan
    ws = wb.active
    ws.title = "Tong quan"
    title(ws, "BÁO CÁO DOANH THU & DỰ TOÁN THÁNG", sub)
    header(ws, 4, ["Chỉ tiêu", "TR (thuần, chưa VAT)", "Phải thu 131 (gồm VAT)"], [42, 22, 22])
    lines = [
        (f"Lũy kế thực tế ({n_tt} ngày, đến {ngay_cuoi:%d/%m})", tr_tt, pt_tt, None),
        ("Bình quân / ngày (thực tế)", tr_tt / n_tt, pt_tt / n_tt, None),
        (f"Dự toán {so_ngay - n_tt} ngày còn lại", tr_dt, pt_dt, FCST),
        ("DỰ TOÁN CẢ THÁNG", tr_tt + tr_dt, pt_tt + pt_dt, TOT),
        ("Tỷ lệ đã đạt / dự toán tháng", tr_tt / (tr_tt + tr_dt), pt_tt / (pt_tt + pt_dt), None),
    ]
    r = 5
    for name, a, b, fill in lines:
        fmt = PCT if "Tỷ lệ" in name else NUM
        put(ws, r, [name, a, b], fmt=fmt, fill=fill, bold=fill is TOT)
        r += 1
    if KE_HOACH_TR_THANG:
        put(ws, r, ["Kế hoạch TR tháng", KE_HOACH_TR_THANG, None]); r += 1
        put(ws, r, ["Dự toán / Kế hoạch", (tr_tt + tr_dt) / KE_HOACH_TR_THANG, None], fmt=PCT); r += 1
        con_lai = so_ngay - n_tt
        if con_lai:
            put(ws, r, ["TR cần / ngày còn lại để đạt KH",
                        (KE_HOACH_TR_THANG - tr_tt) / con_lai, None]); r += 1

    # chi tiết chiết khấu/VAT lũy kế
    r += 1
    header(ws, r, ["Cấu thành lũy kế thực tế", "Số tiền", "% Doanh số"])
    ds = df["Doanh số bán"].sum()
    for name, col in [("Doanh số bán (giá niêm yết)", "Doanh số bán"), ("Chiết khấu", "Chiết khấu"),
                      ("Trả lại", "Giá trị trả lại"), ("Giảm giá", "Giá trị giảm giá"),
                      ("TR thuần", "TR"), ("Thuế GTGT", "Thuế GTGT"), ("Phải thu 131", "PT131")]:
        r += 1
        v = df[col].sum()
        put(ws, r, [name, v, v / ds if ds else 0], fmt=[None, NUM, PCT],
            bold=name in ("TR thuần", "Phải thu 131"))

    # bình quân theo thứ
    r += 2
    header(ws, r, ["Bình quân theo thứ (thực tế)", "TR / ngày", "131 / ngày", "Số ngày", "Bill / ngày"])
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 12
    a = act_d.copy()
    a["dow"] = a["Ngày"].dt.dayofweek
    g = a.groupby("dow").agg(TR=("TR", "mean"), PT=("PT131", "mean"), n=("TR", "size"), bill=("Bill", "mean"))
    for dow, x in g.iterrows():
        r += 1
        put(ws, r, [THU[dow], x["TR"], x["PT"], int(x["n"]), x["bill"]])

    # ---------------- 2. Theo ngày
    ws = wb.create_sheet("Theo ngay")
    title(ws, "DOANH THU THEO NGÀY (thực tế + dự toán)", sub)
    header(ws, 4, ["Ngày", "Thứ", "Loại", "TR ngày", "Phải thu 131 ngày", "Số bill",
                   "TR lũy kế", "131 lũy kế", "Chiết khấu", "Thuế GTGT"],
           [12, 8, 10, 16, 18, 9, 18, 18, 14, 14])
    extra = df.groupby("Ngày")[["Chiết khấu", "Thuế GTGT"]].sum()
    lk_tr = lk_pt = 0
    r = 5
    for _, x in day.sort_values("Ngày").iterrows():
        lk_tr += x["TR"]; lk_pt += x["PT131"]
        is_fc = x["Loại"] == "Dự toán"
        ck = vat = None
        if not is_fc and x["Ngày"] in extra.index:
            ck, vat = extra.loc[x["Ngày"], "Chiết khấu"], extra.loc[x["Ngày"], "Thuế GTGT"]
        put(ws, r, [x["Ngày"].to_pydatetime(), THU[x["Ngày"].dayofweek], x["Loại"],
                    x["TR"], x["PT131"], round(x["Bill"]), lk_tr, lk_pt, ck, vat],
            fill=FCST if is_fc else None)
        ws.cell(r, 1).number_format = "dd/mm/yyyy"
        if x["Ngày"].dayofweek >= 5:
            ws.cell(r, 2).font = Font(bold=True, color="C00000")
        r += 1
    put(ws, r, ["TỔNG THÁNG", None, None, day["TR"].sum(), day["PT131"].sum(), round(day["Bill"].sum()),
                None, None, df["Chiết khấu"].sum(), df["Thuế GTGT"].sum()], fill=TOT, bold=True)
    ws.freeze_panes = "A5"
    last = r - 1

    ch = BarChart()
    ch.title = "TR theo ngày (vàng nhạt = dự toán ở bảng)"
    ch.y_axis.title = "VND"
    ch.add_data(Reference(ws, min_col=4, min_row=4, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=last))
    ch.height, ch.width = 9, 26
    ln = LineChart()
    ln.add_data(Reference(ws, min_col=7, min_row=4, max_row=last), titles_from_data=True)
    ln.y_axis.axId = 200
    ln.y_axis.title = "Lũy kế"
    ln.y_axis.crosses = "max"
    ch += ln
    ws.add_chart(ch, "L4")

    # ---------------- 3. Theo POS
    ws = wb.create_sheet("Theo POS")
    title(ws, "THEO ĐIỂM BÁN (POS)", sub)
    header(ws, 4, ["Mã POS", "Tên POS", "TR lũy kế", "131 lũy kế", "TR BQ/ngày",
                   "TR dự toán còn lại", "TR DỰ TOÁN THÁNG", "131 DỰ TOÁN THÁNG", "Tỷ trọng TR"],
           [10, 30, 16, 16, 14, 16, 18, 18, 11])
    p = fc.groupby(["POS", "Loại"])[["TR", "PT131"]].sum().unstack(fill_value=0)
    tot_tr = fc["TR"].sum()
    r = 5
    for pos in poss:
        tt = p.loc[pos, ("TR", "Thực tế")] if ("TR", "Thực tế") in p.columns else 0
        ptt = p.loc[pos, ("PT131", "Thực tế")] if ("PT131", "Thực tế") in p.columns else 0
        dt = p.loc[pos, ("TR", "Dự toán")] if ("TR", "Dự toán") in p.columns else 0
        pdt = p.loc[pos, ("PT131", "Dự toán")] if ("PT131", "Dự toán") in p.columns else 0
        put(ws, r, [pos, ten_pos.get(pos, pos), tt, ptt, tt / n_tt, dt, tt + dt, ptt + pdt,
                    (tt + dt) / tot_tr], fmt=[None] * 8 + [PCT])
        r += 1
    put(ws, r, ["TỔNG", None, tr_tt, pt_tt, tr_tt / n_tt, tr_dt, tr_tt + tr_dt, pt_tt + pt_dt, 1.0],
        fmt=[None] * 8 + [PCT], fill=TOT, bold=True)
    ws.freeze_panes = "C5"

    # ma trận TR ngày × POS
    r += 3
    ws.cell(r - 1, 1, "TR theo ngày × POS (dòng vàng = dự toán)").font = B
    header(ws, r, ["Ngày", "Loại"] + poss + ["Tổng"])
    mat = fc.pivot_table(index=["Ngày", "Loại"], columns="POS", values="TR", aggfunc="sum").reset_index()
    for _, x in mat.sort_values("Ngày").iterrows():
        r += 1
        vals = [x[pp] for pp in poss]
        put(ws, r, [x["Ngày"].to_pydatetime(), x["Loại"]] + vals + [sum(vals)],
            fill=FCST if x["Loại"] == "Dự toán" else None)
        ws.cell(r, 1).number_format = "dd/mm/yyyy"
    for j in range(3, 3 + len(poss) + 1):
        ws.column_dimensions[get_column_letter(j)].width = max(ws.column_dimensions[get_column_letter(j)].width or 0, 14)

    # ---------------- 4. Theo nhóm hàng (thực tế)
    ws = wb.create_sheet("Theo nhom hang")
    title(ws, "THEO NHÓM HÀNG (mã thống kê) - lũy kế thực tế", sub)
    header(ws, 4, ["Nhóm hàng", "Số lượng", "Doanh số", "Chiết khấu", "TR thuần", "Phải thu 131", "Tỷ trọng TR"],
           [26, 12, 16, 14, 16, 16, 11])
    g = (df.groupby("Nhom").agg(SL=("Số lượng bán", "sum"), DS=("Doanh số bán", "sum"),
                                CK=("Chiết khấu", "sum"), TR=("TR", "sum"), PT=("PT131", "sum"))
           .sort_values("TR", ascending=False))
    r = 5
    for name, x in g.iterrows():
        put(ws, r, [name, x["SL"], x["DS"], x["CK"], x["TR"], x["PT"], x["TR"] / tr_tt],
            fmt=[None] * 6 + [PCT])
        r += 1
    put(ws, r, ["TỔNG", g["SL"].sum(), g["DS"].sum(), g["CK"].sum(), g["TR"].sum(), g["PT"].sum(), 1.0],
        fmt=[None] * 6 + [PCT], fill=TOT, bold=True)

    # ---------------- 5. Đối chiếu
    ws = wb.create_sheet("Doi chieu")
    title(ws, "KIỂM TRA SỐ LIỆU", "So với dòng 'Tổng cộng' cuối sổ MISA")
    header(ws, 4, ["Chỉ tiêu", "Tính lại", "Sổ MISA", "Chênh lệch"], [24, 18, 18, 14])
    raw = pd.read_excel(INPUT, header=None)
    tong = raw[raw[0].astype(str).str.strip() == "Tổng cộng"]
    hdr = next(i for i, rr in raw.head(15).iterrows() if "Ngày hạch toán" in rr.values)
    cols = [str(c).strip() for c in raw.iloc[hdr]]
    r = 5
    for col in ["Doanh số bán", "Chiết khấu", "Thuế GTGT", "Tổng thanh toán"]:
        misa = float(tong.iloc[0, cols.index(col)]) if len(tong) else None
        tinh = float(df[col].sum())
        put(ws, r, [col, tinh, misa, (tinh - misa) if misa is not None else None])
        r += 1

    wb.save(OUTPUT)
    return tr_tt, pt_tt, tr_dt, pt_dt


def main():
    if not INPUT.exists():
        sys.exit(f"Không thấy file: {INPUT}")
    df = doc_so(INPUT)
    fc, ngay_cuoi, nam, thang, so_ngay, poss = du_toan(df)
    tr_tt, pt_tt, tr_dt, pt_dt = xuat(df, fc, ngay_cuoi, nam, thang, so_ngay, poss)
    f = lambda v: f"{v:,.0f}".replace(",", ".")
    print(f"Tháng {thang:02d}/{nam} - thực tế đến {ngay_cuoi:%d/%m/%Y}")
    print(f"  TR lũy kế        : {f(tr_tt)}")
    print(f"  131 lũy kế       : {f(pt_tt)}")
    print(f"  TR dự toán tháng : {f(tr_tt + tr_dt)}")
    print(f"  131 dự toán tháng: {f(pt_tt + pt_dt)}")
    print(f"Đã xuất: {OUTPUT}")


if __name__ == "__main__":
    main()
