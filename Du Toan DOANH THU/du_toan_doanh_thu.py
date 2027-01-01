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


def doc_tat_ca(input_path: Path) -> pd.DataFrame:
    """Đọc sổ tháng hiện tại + mọi file lịch sử So_chi_tiet_ban_hang*.xlsx cùng thư mục.
    Ngày nào có ở nhiều file thì lấy file có số liệu mới nhất (ngày cuối lớn nhất)."""
    files = [input_path] + sorted(p for p in input_path.parent.glob("So_chi_tiet_ban_hang*.xlsx")
                                  if p.resolve() != input_path.resolve() and not p.name.startswith("~$"))
    parts = []
    for f in files:
        try:
            d = doc_so(f)
        except Exception as e:  # file lạ / không đúng mẫu thì bỏ qua
            print(f"  ! Bỏ qua {f.name}: {e}")
            continue
        if len(d):
            print(f"  Đọc {f.name}: {d['Ngày'].min():%d/%m/%Y} - {d['Ngày'].max():%d/%m/%Y}, {len(d):,} dòng")
            d["_file"], d["_max"] = f.name, d["Ngày"].max()
            parts.append(d)
    allx = pd.concat(parts, ignore_index=True)
    best = allx.groupby("Ngày")["_max"].transform("max")
    allx = allx[allx["_max"] == best]
    # 2 file cùng ngày cuối & trùng ngày -> giữ 1 file
    keep = allx.groupby("Ngày")["_file"].transform("first")
    return allx[allx["_file"] == keep].drop(columns=["_file", "_max"])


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
            ("Kế hoạch TR tháng (VND)", None, "Chỉ tiêu doanh thu thuần chưa VAT (nếu có) để so sánh"),
            ("Số tuần lịch sử lấy TB", N_TUAN_MAC_DINH, "Mỗi ngày dự toán = TB N ngày cùng thứ gần nhất (đã bỏ ngày sự kiện). "
             "Backtest T10-T11: 4 tuần chính xác nhất")]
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
    ts = {"g_chung": 0.0, "ke_hoach": None, "kb": list(DEFAULT_KB), "g_ngay": {}, "g_pos": {}, "ck_pos": {},
          "n_tuan": N_TUAN_MAC_DINH}
    if not path.exists():
        return ts
    x = pd.read_excel(path, sheet_name=None, header=None)
    c = x.get("Chung")
    if c is not None:
        for _, r in c.iterrows():
            k = str(r[0]).strip()
            if k.startswith("Tăng trưởng chung"):
                ts["g_chung"] = _pct(r[1]) or 0.0
            elif k.startswith("Số tuần lịch sử"):
                v = pd.to_numeric(r[1], errors="coerce")
                if pd.notna(v) and 1 <= v <= 12:
                    ts["n_tuan"] = int(v)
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
# Phương pháp (cơ sở) - đã backtest trên số tháng 10-11/2026:
#   1) Doanh số 5111 ngày dự toán = TB doanh số của N_TUAN ngày CÙNG THỨ gần nhất (vắt qua
#      tháng trước nếu có file lịch sử), tính riêng từng POS, BỎ các ngày sự kiện đột biến
#      toàn chuỗi (tổng doanh số > NGUONG_BAT_THUONG × trung vị cùng thứ, vd 20/10, 24/11).
#      Kịch bản thấp/cao lịch sử = min/max của các ngày đó.
#   2) 521 (chiết khấu) = 5111 × tỷ lệ CK lũy kế THÁNG HIỆN TẠI của POS
#      (CK đổi theo CTKM từng tháng: T10 ~12%, T11 ~8%, T12 ~7%); tháng mới < 7 ngày thì lấy 28 ngày gần nhất.
#      Trả lại / giảm giá tính tương tự.
#   3) TR = 5111 - 521 - trả lại - giảm giá
#   4) VAT = TR × thuế suất bình quân của POS;  131 = TR + VAT
#   5) Tham số user: 5111 dự toán × (1+TT chung) × (1+TT ngày) × (1+TT POS);
#      % CK POS có thể ghi đè. Kịch bản: × (1+TT kịch bản); KỲ VỌNG = Σ xác suất × kịch bản.
COMP = ["DS", "CK", "TLGG", "TR", "VAT", "PT131"]
N_TUAN_MAC_DINH = 4
NGUONG_BAT_THUONG = 1.4


def bang_ngay_pos(dfall):
    """Bảng (Ngày, POS) đủ mọi ngày từ đầu lịch sử, thiếu = 0."""
    d = dfall.assign(DS=dfall["Doanh số bán"], CK=dfall["Chiết khấu"],
                     TLGG=dfall["Giá trị trả lại"] + dfall["Giá trị giảm giá"], VAT=dfall["Thuế GTGT"])
    act = (d.groupby(["Ngày", "POS"])
             .agg(DS=("DS", "sum"), CK=("CK", "sum"), TLGG=("TLGG", "sum"), TR=("TR", "sum"),
                  VAT=("VAT", "sum"), PT131=("PT131", "sum"), Bill=("Bill", "nunique"))
             .reset_index())
    days = pd.date_range(dfall["Ngày"].min(), dfall["Ngày"].max())
    poss = sorted(dfall["POS"].unique())
    grid = pd.MultiIndex.from_product([days, poss], names=["Ngày", "POS"]).to_frame(index=False)
    full = grid.merge(act, how="left").fillna(0)
    return full, poss


def ngay_bat_thuong(full):
    """Ngày sự kiện: tổng doanh số chuỗi > NGUONG × trung vị cùng thứ (cần >= 3 ngày cùng thứ)."""
    tot = full.groupby("Ngày")["DS"].sum()
    dow = tot.index.dayofweek
    med = tot.groupby(dow).transform("median")
    cnt = tot.groupby(dow).transform("size")
    flag = (tot > NGUONG_BAT_THUONG * med) & (cnt >= 3)
    out = pd.DataFrame({"DS": tot, "TrungVi": med, "HeSo": tot / med})[flag]
    return out


def chon_ngay_goc(tot_index, spec, cut, dow, n):
    """N ngày cùng thứ gần nhất <= cut, không phải ngày sự kiện."""
    c = [d for d in tot_index if d <= cut and d.dayofweek == dow and d not in spec]
    return c[-n:]


def backtest(full, spec, n, ngay_cat=(7, 14, 21)):
    """Giả lập dự toán các tháng đã đủ số: biết đến ngày X -> dự toán phần còn lại, so thực tế."""
    tot = full.groupby("Ngày")["DS"].sum()
    rows = []
    months = sorted({(d.year, d.month) for d in tot.index})
    last = tot.index.max()
    for y, m in months:
        so_ngay = calendar.monthrange(y, m)[1]
        end = pd.Timestamp(y, m, so_ngay)
        if end > last:
            continue
        for x in ngay_cat:
            cut = pd.Timestamp(y, m, x)
            days = pd.date_range(cut + pd.Timedelta(days=1), end)
            pred = 0.0
            ok = True
            for d in days:
                g = chon_ngay_goc(tot.index, spec, cut, d.dayofweek, n)
                if not g:
                    ok = False
                    break
                pred += tot[g].mean()
            if not ok:
                continue
            act = tot[days].sum()
            act_ns = tot[[d for d in days if d not in spec]].sum()
            pred_ns = pred * act_ns / act if False else None
            thang_du = tot[pd.Timestamp(y, m, 1):cut].sum() + pred
            thang_tt = tot[pd.Timestamp(y, m, 1):end].sum()
            rows.append({"Tháng": f"{m:02d}/{y}", "Biết đến ngày": x, "Dự toán phần còn lại": pred,
                         "Thực tế phần còn lại": act, "Lệch phần còn lại": pred / act - 1,
                         "Dự toán cả tháng": thang_du, "Thực tế cả tháng": thang_tt,
                         "Lệch cả tháng": thang_du / thang_tt - 1,
                         "Ngày sự kiện trong kỳ": ", ".join(f"{d:%d/%m}" for d in days if d in spec)})
    return pd.DataFrame(rows)


def du_toan(dfall: pd.DataFrame, ts=None):
    ts = ts or {"g_chung": 0.0, "g_ngay": {}, "g_pos": {}, "ck_pos": {}, "n_tuan": N_TUAN_MAC_DINH}
    n_tuan = int(ts.get("n_tuan") or N_TUAN_MAC_DINH)
    ngay_cuoi = dfall["Ngày"].max()
    nam, thang = ngay_cuoi.year, ngay_cuoi.month
    so_ngay = calendar.monthrange(nam, thang)[1]
    all_days = pd.date_range(f"{nam}-{thang:02d}-01", periods=so_ngay)

    full, poss = bang_ngay_pos(dfall)
    spec_df = ngay_bat_thuong(full)
    spec = set(spec_df.index)

    # tỷ lệ CK / TLGG / VAT: tháng hiện tại (>= 7 ngày) hoặc 28 ngày gần nhất
    m0 = pd.Timestamp(nam, thang, 1)
    win_start = m0 if ngay_cuoi.day >= 7 else ngay_cuoi - pd.Timedelta(days=27)
    s = full[full["Ngày"] >= win_start].groupby("POS")[["DS", "CK", "TLGG", "TR", "VAT"]].sum()
    s = s.reindex(poss, fill_value=0)
    rate_ck = (s["CK"] / s["DS"]).replace([float("inf")], 0).fillna(0)
    rate_tg = (s["TLGG"] / s["DS"]).replace([float("inf")], 0).fillna(0)
    rate_vat = (s["VAT"] / s["TR"]).replace([float("inf")], 0).fillna(0)
    if nam >= 2027:   # hết giảm 2% từ 01/01/2027, không lấy tỷ lệ lịch sử 8%
        rate_vat[:] = 0.10

    # mức nền theo (POS, thứ) từ N ngày cùng thứ gần nhất
    piv_ds = full.pivot(index="Ngày", columns="POS", values="DS")
    piv_bill = full.pivot(index="Ngày", columns="POS", values="Bill")
    base, ngay_goc = {}, {}
    for dow in range(7):
        g = chon_ngay_goc(piv_ds.index, spec, ngay_cuoi, dow, n_tuan)
        if not g:  # chưa có ngày cùng thứ: dùng mọi ngày không sự kiện
            g = [d for d in piv_ds.index if d not in spec][-7:]
        ngay_goc[dow] = g
        for p in poss:
            v = piv_ds.loc[g, p]
            base[(p, dow)] = (v.mean(), v.min(), v.max(), piv_bill.loc[g, p].mean())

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
                hs = (1 + ts["g_chung"]) * (1 + ts["g_ngay"].get(day.normalize(), 0.0)) * (1 + ts["g_pos"].get(p, 0.0))
                mean, mn, mx, bl = base[(p, day.dayofweek)]
                v = tach(mean * hs, p)
                bill = bl * hs
                l, h = tach(mn * hs, p), tach(mx * hs, p)
                lo, hi, tr_lo, tr_hi = l["PT131"], h["PT131"], l["TR"], h["TR"]
            rows.append({"Ngày": day, "POS": p, "Loại": "Thực tế" if thuc_te else "Dự toán",
                         **v, "Bill": bill, "TR_thap": tr_lo, "TR_cao": tr_hi,
                         "PT131_thap": lo, "PT131_cao": hi})
    fc = pd.DataFrame(rows)
    rates = pd.DataFrame({"CK": rate_ck, "TLGG": rate_tg, "VAT": rate_vat})
    rates["CK_dt"] = pd.Series(ck_dt)
    info = {"full": full, "spec": spec_df, "ngay_goc": ngay_goc, "n_tuan": n_tuan,
            "backtest": backtest(full, spec, n_tuan), "rate_tu": win_start}
    return fc, ngay_cuoi, nam, thang, so_ngay, poss, rates, info


# ------------------------------------------------------------- tiền thu 131
KENH = ["TM", "ACB", "SMP"]
TY_LE_ACB_THU7 = 0.5   # backtest T10-T12/2026: ~1/2 CK ACB thứ 7 về trong ngày, còn lại + CN về thứ 2
SO_NGAY_TY_LE = 56     # tỷ lệ thu từng kênh / 131 lấy 8 tuần gần nhất


def doc_thu_tien(thu_muc: Path):
    """Tiền thu bán hàng (đối ứng 131) theo ngày, POS, kênh: sổ tiền gửi (NTTK/ACB, NTTK/SMP) + sổ quỹ tiền mặt."""
    parts = []
    ok = lambda p: not p.name.startswith("~$")
    for f in filter(ok, thu_muc.glob("So_tien_gui_ngan_hang*.xlsx")):
        b = pd.read_excel(f, header=3)
        b = b[b["Ngày hạch toán"].map(lambda v: hasattr(v, "year"))      # bỏ dòng tiêu đề TK ngân hàng / tổng
              & b["TK đối ứng"].astype(str).str.startswith("131")]
        k = b["Số chứng từ"].astype(str).str.extract(r"^NTTK/(ACB|SMP)/")[0]
        parts.append(pd.DataFrame({"Ngày": pd.to_datetime(b["Ngày hạch toán"]), "DG": b["Diễn giải"],
                                   "kenh": k, "Tien": pd.to_numeric(b["Thu"], errors="coerce")})[k.notna()])
    for f in filter(ok, thu_muc.glob("So_ke_toan_chi_tiet_quy_tien_mat*.xlsx")):
        m = pd.read_excel(f, header=3)
        m = m[m["Ngày hạch toán"].map(lambda v: hasattr(v, "year"))
              & m["TK đối ứng"].astype(str).str.startswith("131")]
        parts.append(pd.DataFrame({"Ngày": pd.to_datetime(m["Ngày hạch toán"]), "DG": m["Diễn giải"], "kenh": "TM",
                                   "Tien": pd.to_numeric(m["Số phát sinh"], errors="coerce")}))  # cột Nợ
    if not parts:
        return None
    t = pd.concat(parts, ignore_index=True)
    t["POS"] = t["DG"].astype(str).str.extract(r"(POS\d{3})")[0]
    return t.dropna(subset=["POS", "Tien"])


def ngay_ve(d, kenh):
    """Doanh thu ngày d về tiền ngày nào: [(ngày, tỷ lệ)].
    shortcut: chỉ tính T7/CN, chưa tính ngày lễ ngân hàng nghỉ (1/1, Tết) - thêm khi dự toán tháng có lễ."""
    if kenh != "ACB" or d.dayofweek < 5:
        return [(d, 1.0)]
    if d.dayofweek == 5:
        return [(d, TY_LE_ACB_THU7), (d + pd.Timedelta(days=2), 1 - TY_LE_ACB_THU7)]
    return [(d + pd.Timedelta(days=1), 1.0)]


def du_toan_thu(thu, full, fc, ngay_cuoi, nam, thang, so_ngay):
    """Tiền thu theo ngày trong tháng: thực tế đến ngày cuối sổ, sau đó = 131 (thực tế/dự toán) × tỷ lệ kênh × ngày về."""
    L = min(thu["Ngày"].max(), ngay_cuoi)
    m0, m1 = pd.Timestamp(nam, thang, 1), pd.Timestamp(nam, thang, so_ngay)
    w0 = L - pd.Timedelta(days=SO_NGAY_TY_LE - 1)
    ban = full.groupby(["Ngày", "POS"])["PT131"].sum()
    tw = thu[thu["Ngày"].between(w0, L)].groupby(["POS", "kenh"])["Tien"].sum().unstack(fill_value=0)
    bw = ban[(ban.index.get_level_values(0) >= w0) & (ban.index.get_level_values(0) <= L)].groupby(level=1).sum()
    ty_le = tw.reindex(columns=KENH, fill_value=0).div(bw, axis=0).reindex(bw.index).fillna(0)

    # doanh thu 131 từng ngày/POS: thực tế đến ngay_cuoi, sau đó dự toán cơ sở
    dt = fc[fc["Loại"] == "Dự toán"].set_index(["Ngày", "POS"])["PT131"]
    nguon = pd.concat([ban, dt])
    rows = []
    for (d, p), v in nguon.items():
        if d < L - pd.Timedelta(days=2) or p not in ty_le.index:
            continue
        for k in KENH:
            for D, f in ngay_ve(d, k):
                if D > L:
                    rows.append({"Ngày": D, "POS": p, "kenh": k, "Tien": v * ty_le.loc[p, k] * f,
                                 "tu": "dt" if d > ngay_cuoi else "tt"})
    du = pd.DataFrame(rows, columns=["Ngày", "POS", "kenh", "Tien", "tu"])
    tt = thu[thu["Ngày"].between(m0, L)]

    # kiểm tra mô hình: các tháng đủ sổ thu + đủ doanh thu
    kt = []
    for per in pd.period_range(thu["Ngày"].min(), L, freq="M"):
        a, b = per.start_time, per.end_time.normalize()
        if b > L or a < full["Ngày"].min() + pd.Timedelta(days=2):
            continue
        mh = 0.0
        for (d, p), v in ban.items():
            if a - pd.Timedelta(days=2) <= d <= b and p in ty_le.index:
                mh += sum(v * ty_le.loc[p, k] * f for k in KENH for D, f in ngay_ve(d, k) if a <= D <= b)
        thuc = thu[thu["Ngày"].between(a, b)]["Tien"].sum()
        kt.append({"Tháng": f"{per.month:02d}/{per.year}", "Mô hình": mh, "Thực tế": thuc, "Lệch": mh / thuc - 1})
    return dict(L=L, ty_le=ty_le, tt=tt, du=du, m1=m1, kt=pd.DataFrame(kt))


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


def xuat(df, fc, ngay_cuoi, nam, thang, so_ngay, poss, rates, ts, info):
    wb = Workbook()
    con_lai = so_ngay - ngay_cuoi.day
    sub = (f"Tháng {thang:02d}/{nam} - thực tế đến {ngay_cuoi:%d/%m/%Y}, dự toán {con_lai} ngày còn lại: "
           f"5111 = TB {info['n_tuan']} ngày cùng thứ gần nhất từng POS (bỏ ngày sự kiện) × tăng trưởng; "
           f"521, VAT = tỷ lệ tháng này từng POS; 131 = 5111 - 521 + VAT. "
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

    # ================= 5. Lịch sử, sự kiện, backtest
    ws = wb.create_sheet("Lich su & backtest")
    title(ws, "LỊCH SỬ - NGÀY SỰ KIỆN - ĐỘ TIN CẬY DỰ TOÁN", "Dùng toàn bộ file So_chi_tiet_ban_hang*.xlsx trong thư mục")
    full = info["full"]
    spec = info["spec"]
    tot = full.groupby("Ngày")[["DS", "CK", "TR", "VAT", "PT131"]].sum()
    tot["SK"] = tot.index.isin(spec.index)
    header(ws, 4, ["Tháng", "Số ngày", "5111 Doanh số", "521 CK", "% CK", "TR", "131", "TR BQ/ngày",
                   "TR BQ ngày thường (bỏ sự kiện)", "Phụ trội ngày sự kiện (TR)"],
           [12, 9, 17, 15, 9, 17, 17, 15, 18, 18])
    r = 5
    for (y, m), g in tot.groupby([tot.index.year, tot.index.month]):
        n = len(g)
        thuong = g[~g["SK"]]
        tr_ratio = (g["TR"] / g["DS"]).where(g["DS"] > 0, 0)
        phu_troi = 0.0
        for d in g[g["SK"]].index:
            phu_troi += (spec.loc[d, "DS"] - spec.loc[d, "TrungVi"]) * tr_ratio[d]
        put(ws, r, [f"{m:02d}/{y}", n, g["DS"].sum(), g["CK"].sum(), g["CK"].sum() / g["DS"].sum(), g["TR"].sum(),
                    g["PT131"].sum(), g["TR"].mean(), thuong["TR"].mean(), phu_troi],
            fmt=[None, "0", NUM, NUM, PCT, NUM, NUM, NUM, NUM, NUM])
        r += 1

    r += 2
    ws.cell(r - 1, 1, f"Ngày sự kiện đột biến (doanh số chuỗi > {NGUONG_BAT_THUONG}× trung vị cùng thứ) - "
                      "KHÔNG dùng để tính TB; tham khảo để nhập tăng trưởng ngày lễ ở ThamSo").font = B
    header(ws, r, ["Ngày", "Thứ", "5111 thực tế", "5111 bình thường", "Gấp (lần)", "Tăng (%)"])
    for d, x in spec.iterrows():
        r += 1
        put(ws, r, [d.to_pydatetime(), THU[d.dayofweek], x["DS"], x["TrungVi"], x["HeSo"], x["HeSo"] - 1],
            fmt=[None, None, NUM, NUM, "0.00", PCT])
        ws.cell(r, 1).number_format = "dd/mm/yyyy"
    if not len(spec):
        r += 1
        ws.cell(r, 1, "(không có)")

    r += 3
    ws.cell(r - 1, 1, "Ngày gốc dùng tính TB cho từng thứ").font = B
    header(ws, r, ["Thứ", "Các ngày lấy TB"])
    for dow in range(7):
        r += 1
        put(ws, r, [THU[dow], ", ".join(f"{d:%d/%m}" for d in info["ngay_goc"][dow])])
    ws.cell(r + 1, 1, f"Tỷ lệ CK / VAT lấy từ {info['rate_tu']:%d/%m/%Y} đến {ngay_cuoi:%d/%m/%Y}.").font = Font(italic=True, color="595959")

    bt = info["backtest"]
    r += 4
    ws.cell(r - 1, 1, "BACKTEST: giả sử chỉ biết số đến ngày X của tháng cũ, dự toán bằng đúng phương pháp này "
                      "(chưa nhập tăng trưởng/sự kiện) rồi so thực tế - tính trên doanh số 5111").font = B
    cols = ["Tháng", "Biết đến ngày", "Dự toán phần còn lại", "Thực tế phần còn lại", "Lệch phần còn lại",
            "Dự toán cả tháng", "Thực tế cả tháng", "Lệch cả tháng", "Ngày sự kiện trong kỳ"]
    header(ws, r, cols)
    for _, x in bt.iterrows():
        r += 1
        put(ws, r, [x[c] for c in cols], fmt=[None, "0", NUM, NUM, PCT, NUM, NUM, PCT, None])
    if len(bt):
        r += 1
        put(ws, r, ["BQ |lệch|", None, None, None, bt["Lệch phần còn lại"].abs().mean(), None, None,
                    bt["Lệch cả tháng"].abs().mean(), None], fmt=[None, None, None, None, PCT, None, None, PCT, None],
            fill=TOT, bold=True)
        r += 1
        ws.cell(r, 1, "Lệch âm lớn thường do trong kỳ có ngày sự kiện (vd 20/10, 24/11) mà dự toán không biết trước "
                      "-> nên nhập tăng trưởng ngày lễ / tiệc đoàn ở ThamSo.").font = Font(italic=True, color="595959")
    else:
        r += 1
        ws.cell(r, 1, "Chưa có tháng lịch sử đủ số để backtest.")
    ws.column_dimensions["B"].width = max(ws.column_dimensions["B"].width, 12)

    # ================= 5b. Tiền thu 131
    T = info.get("thu")
    if T is not None:
        L, du, tt, m1 = T["L"], T["du"], T["tt"], T["m1"]
        trong = du[du["Ngày"] <= m1]
        ws = wb.create_sheet("Thu tien 131", 1)
        title(ws, "DỰ TOÁN TIỀN THU (Có 131) THEO NGÀY",
              f"Thực tế từ sổ tiền gửi (NTTK ACB/SMP) + sổ quỹ tiền mặt đến {L:%d/%m/%Y}; sau đó = 131 × tỷ lệ kênh "
              f"8 tuần gần nhất từng POS; CK ACB thứ 7 về {TY_LE_ACB_THU7:.0%} trong ngày, còn lại + CN về thứ 2")
        header(ws, 4, ["Ngày", "Thứ", "Loại", "131 phát sinh", "Tiền mặt", "CK ACB", "SMP (thẻ)", "Tổng thu",
                       "131 lũy kế", "Thu lũy kế", "Chưa thu lũy kế"], [12, 8, 9, 16, 15, 15, 15, 16, 17, 17, 17])
        ban_ngay = fc.groupby("Ngày")["PT131"].sum()
        a = tt.groupby(["Ngày", "kenh"])["Tien"].sum().unstack().reindex(columns=KENH, fill_value=0).fillna(0)
        b = trong.groupby(["Ngày", "kenh"])["Tien"].sum().unstack().reindex(columns=KENH, fill_value=0).fillna(0)
        lk_b = lk_t = 0
        r = 5
        for d in ban_ngay.index:
            src, fill = (a, None) if d <= L else (b, FCST)
            v = [float(src.loc[d, k]) if d in src.index else 0.0 for k in KENH]
            lk_b += ban_ngay[d]; lk_t += sum(v)
            put(ws, r, [d.to_pydatetime(), THU[d.dayofweek], "Thực tế" if d <= L else "Dự toán", ban_ngay[d]] + v +
                [sum(v), lk_b, lk_t, lk_b - lk_t], fill=fill)
            ws.cell(r, 1).number_format = "dd/mm/yyyy"
            if d.dayofweek >= 5:
                ws.cell(r, 2).font = Font(bold=True, color="C00000")
            r += 1
        sum_k = [float(a[k].sum() + b[k].sum()) for k in KENH]
        put(ws, r, ["TỔNG THÁNG", None, None, float(ban_ngay.sum())] + sum_k + [sum(sum_k), None, None, None],
            fill=TOT, bold=True)
        ws.freeze_panes = "D5"
        sau = du[du["Ngày"] > m1]["Tien"].sum()
        r += 1
        ws.cell(r, 1, f"Về sau ngày {m1:%d/%m} (CK ACB cuối tuần cuối tháng): {sau:,.0f}đ. ".replace(",", ".") +
                      "Phần còn lại của 131 = thu qua kênh khác (Grab/Shopee, voucher, thẻ thành viên, công nợ) "
                      "hoặc chưa ghi sổ.").font = Font(italic=True, color="595959")

        r += 3
        ws.cell(r - 1, 1, "Tỷ lệ thu / 131 phát sinh, 8 tuần gần nhất").font = B
        header(ws, r, ["POS", "Tiền mặt", "CK ACB", "SMP", "Tổng 3 kênh"])
        for p, x in T["ty_le"].iterrows():
            r += 1
            put(ws, r, [p] + [float(x[k]) for k in KENH] + [float(x.sum())], fmt=[None, PCT, PCT, PCT, PCT])
        if len(T["kt"]):
            r += 3
            ws.cell(r - 1, 1, "Kiểm tra mô hình: tiền thu cả tháng tính từ 131 thực tế so sổ thực tế").font = B
            header(ws, r, ["Tháng", "Mô hình", "Thực tế", "Lệch"])
            for _, x in T["kt"].iterrows():
                r += 1
                put(ws, r, list(x.values), fmt=[None, NUM, NUM, PCT])

        # tóm tắt ở Tổng quan
        wq = wb["Tong quan"]
        rq = wq.max_row + 2
        put(wq, rq, [f"TIỀN THU 131 (sổ đến {L:%d/%m})", f"Thực tế đến {L:%d/%m}", "Dự toán còn lại",
                     "CẢ THÁNG - CƠ SỞ", "CẢ THÁNG - KỲ VỌNG", "% / 131 kỳ vọng"], fill=LIGHT, bold=True)
        pt_kv = S("PT131", is_tt) + S("PT131", is_dt) * m_kv
        for name, k in [("Tiền mặt (1111)", "TM"), ("CK ACB (1121)", "ACB"), ("SMP - thẻ (1121)", "SMP"), ("TỔNG THU", None)]:
            sel = (lambda z: z) if k is None else (lambda z, k=k: z[z["kenh"] == k])
            x_tt = sel(tt)["Tien"].sum()
            x_dt = sel(trong)["Tien"].sum()
            x_kv = x_tt + sel(trong[trong["tu"] == "tt"])["Tien"].sum() + sel(trong[trong["tu"] == "dt"])["Tien"].sum() * m_kv
            rq += 1
            put(wq, rq, [name, x_tt, x_dt, x_tt + x_dt, x_kv, x_kv / pt_kv if pt_kv else None],
                fmt=[None, NUM, NUM, NUM, NUM, PCT], fill=TOT if k is None else None, bold=k is None)
        rq += 1
        put(wq, rq, [f"Về sau {m1:%d/%m} (CK cuối tuần cuối tháng)", None, sau])
        info["thu_tong"] = (tt["Tien"].sum(), trong["Tien"].sum(), sau)

    # ================= 6. Đối chiếu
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
    print("Đọc dữ liệu...")
    dfall = doc_tat_ca(INPUT)
    poss = sorted(dfall["POS"].unique())
    ts = doc_tham_so(PARAM_FILE, poss)
    fc, ngay_cuoi, nam, thang, so_ngay, poss, rates, info = du_toan(dfall, ts)
    df = dfall[(dfall["Ngày"].dt.year == nam) & (dfall["Ngày"].dt.month == thang)]
    if not PARAM_FILE.exists():
        tao_mau_tham_so(PARAM_FILE, nam, thang, ngay_cuoi, so_ngay, poss,
                        df.groupby("POS")["TenPOS"].first().to_dict(), rates)
        print(f"Đã tạo file tham số mẫu: {PARAM_FILE.name} -> nhập tăng trưởng/xác suất rồi chạy lại")
    thu = doc_thu_tien(INPUT.parent)
    if thu is not None and len(thu):
        info["thu"] = du_toan_thu(thu, info["full"], fc, ngay_cuoi, nam, thang, so_ngay)
    xuat(df, fc, ngay_cuoi, nam, thang, so_ngay, poss, rates, ts, info)
    bt = info["backtest"]
    if len(bt):
        print(f"Backtest {len(bt)} lần (T đã đủ số): sai lệch cả tháng BQ {bt['Lệch cả tháng'].abs().mean():.1%}, "
              f"phần còn lại BQ {bt['Lệch phần còn lại'].abs().mean():.1%}")
    m_kv = sum(p * (1 + g) for _, g, p in ts["kb"])
    f = lambda v: f"{v:,.0f}".replace(",", ".")
    print(f"Tháng {thang:02d}/{nam} - thực tế đến {ngay_cuoi:%d/%m/%Y}")
    print(f"{'':22}{'Thực tế':>16}{'Cả tháng CS':>16}{'Kỳ vọng':>16}")
    for name, c in [("5111 Doanh số", "DS"), ("521 Chiết khấu", "CK"), ("TR thuần", "TR"),
                    ("3331 VAT", "VAT"), ("131 Phải thu", "PT131")]:
        tt, dt = fc.loc[fc['Loại'] == 'Thực tế', c].sum(), fc.loc[fc['Loại'] == 'Dự toán', c].sum()
        print(f"  {name:20}{f(tt):>16}{f(tt + dt):>16}{f(tt + dt * m_kv):>16}")
    if "thu_tong" in info:
        a, b, c = info["thu_tong"]
        print(f"  Tiền thu 131: thực tế {f(a)} + dự toán {f(b)} = {f(a + b)} (về sau tháng {f(c)})")
        kt = info["thu"]["kt"]
        if len(kt):
            print("  Kiểm tra mô hình thu: " + ", ".join(f"{x['Tháng']} {x['Lệch']:+.1%}" for _, x in kt.iterrows()))
    print(f"Đã xuất: {OUTPUT}")


if __name__ == "__main__":
    main()
