# -*- coding: utf-8 -*-
"""
DỰ TOÁN DOANH THU CẢ NĂM (mặc định năm sau năm có số liệu cuối, vd 2027)

Nguồn:
  - ../BaoCaoKinhDoanh/BaoCao_TongThe_511.xlsx, sheet "Dữ liệu": 511 / 521 theo tháng, theo POS (từ T01/2025)
  - BaoCao_DuToan_DoanhThu.xlsx (sheet "Theo POS"): 5111 dự toán tháng hiện tại (vd T12/2026) nếu tháng đó chưa có
  - So_chi_tiet_ban_hang*.xlsx: lấy hệ số doanh thu theo thứ (T7/CN ≈ 1,6 lần TB, T2 ≈ 0,6)

Phương pháp (backtest T6-T11/2026 lệch +2..+10%):
  1) "Ngày quy đổi" của tháng = Σ hệ số thứ của các ngày trong tháng (tháng nhiều T7/CN bán được nhiều hơn).
  2) Hệ số mùa vụ tháng: hồi quy log(511 / ngày quy đổi) = xu hướng + 12 hệ số tháng, trên 4 CH chạy đủ 2 năm.
  3) Mức nền từng POS = TB 6 tháng gần nhất của 511 / (mùa vụ × ngày quy đổi), bỏ tháng khai trương.
  4) 511 năm dự toán = mức nền × mùa vụ × ngày quy đổi × (1 + TT POS) × (1 + TT tháng) × (1 + TT kịch bản)
     + cửa hàng mới (tháng khai trương 50%, sau đó 100%).
  5) 521 = 511 × % giảm trừ 12 tháng gần nhất của POS (hoặc % nhập tay);  TR = 511 - 521;
     131 = TR × (1 + VAT).
  6) Tiền thu (nếu có So_tien_gui_ngan_hang*.xlsx / So_ke_toan_chi_tiet_quy_tien_mat*.xlsx):
     131 tháng × tỷ lệ thu từng kênh (TM / CK ACB / SMP) 6 tháng gần nhất từng POS;
     CK ACB của T7/CN cuối tháng chuyển sang tháng sau.

Chạy: python du_toan_nam.py   ->  BaoCao_DuToan_Nam.xlsx ; tham số: ThamSo_DuToan_Nam.xlsx (tự tạo mẫu)
"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill

from du_toan_doanh_thu import (B, BLUE, FCST, KENH, LIGHT, NUM, PCT, THU, TOT, WHITE_B, _pct, doc_tat_ca,
                               doc_thu_tien, header, ngay_ve, put, title)

HERE = Path(__file__).resolve().parent
SRC_511 = HERE.parent / "BaoCaoKinhDoanh" / "BaoCao_TongThe_511.xlsx"
SRC_THANG = HERE / "BaoCao_DuToan_DoanhThu.xlsx"
PARAM = HERE / "ThamSo_DuToan_Nam.xlsx"
OUTPUT = HERE / "BaoCao_DuToan_Nam.xlsx"
SO_CH_MUA_VU = ["POS001", "POS002", "POS003", "POS004"]   # chạy đủ từ T01/2025
KB_MAC_DINH = [("Thấp", -0.05, 0.25), ("Cơ sở", 0.0, 0.50), ("Cao", 0.10, 0.25)]


# ------------------------------------------------------------------ dữ liệu
def doc_lich_su():
    d = pd.read_excel(SRC_511, sheet_name="Dữ liệu")
    d = d[d["Mã"].astype(str).str.startswith("POS")].copy()
    d["t"] = pd.PeriodIndex.from_fields(year=d["Năm"], month=d["Tháng"], freq="M")
    ds = d.pivot_table(index="t", columns="Mã", values="Doanh thu 511", aggfunc="sum")
    ck = d.pivot_table(index="t", columns="Mã", values="Giảm trừ 521", aggfunc="sum")
    ten = d.groupby("Mã")["Nhà hàng"].first().to_dict()
    nguon = pd.Series("Thực tế", index=ds.index)
    # bổ sung tháng đang chạy từ báo cáo dự toán tháng
    if SRC_THANG.exists():
        sub = str(load_workbook(SRC_THANG, read_only=True)["Tong quan"]["A2"].value or "")
        x = pd.read_excel(SRC_THANG, sheet_name="Theo POS", header=3)
        x = x[x["Mã POS"].astype(str).str.startswith("POS")].set_index("Mã POS")
        import re
        m = re.search(r"Tháng (\d{2})/(\d{4})", sub)
        if m:
            t = pd.Period(f"{m.group(2)}-{m.group(1)}", "M")
            if t not in ds.index:
                ds.loc[t] = x["5111 tháng"]
                ck.loc[t] = x["521 tháng"]
                nguon[t] = "Dự toán tháng"
    return ds.sort_index(), ck.sort_index(), ten, nguon.sort_index()


def he_so_thu():
    """Hệ số doanh thu theo thứ, từ sổ chi tiết bán hàng (trung vị từng thứ / TB)."""
    files = sorted(HERE.glob("So_chi_tiet_ban_hang*.xlsx"))
    if not files:
        return pd.Series(1.0, index=range(7))
    df = doc_tat_ca(files[0])
    t = df.groupby("Ngày")["Doanh số bán"].sum()
    w = t.groupby(t.index.dayofweek).median()
    return w / w.mean()


def ngay_quy_doi(per, w):
    days = pd.date_range(per.start_time, per.end_time.normalize())
    return float(w[days.dayofweek].sum())


def mua_vu(ds, dw):
    """log(y/ngày quy đổi) = a + b*t + s_tháng ; trả về hệ số tháng (TB = 1) và xu hướng/tháng."""
    cols = [c for c in SO_CH_MUA_VU if c in ds]
    q = ds[cols].sum(axis=1)
    q = q[q > 0]
    y = np.log(q / dw[q.index])
    X = np.zeros((len(y), 13))
    X[:, 0] = np.arange(len(y))
    for i, per in enumerate(y.index):
        X[i, per.month] = 1
    c = np.linalg.lstsq(X, y.values, rcond=None)[0]
    s = np.exp(c[1:])
    return pd.Series(s / s.mean(), index=range(1, 13)), float(np.exp(c[0]) - 1)


def muc_nen(ds, s, dw, k=6):
    out, thang_goc = {}, {}
    for p in ds:
        a = ds[p].dropna()
        a = a[a > 0].iloc[1:]          # bỏ tháng khai trương (thường chỉ chạy nửa tháng)
        a = a.iloc[-k:]
        if len(a):
            out[p] = float(np.mean([v / (s[t.month] * dw[t]) for t, v in a.items()]))
            thang_goc[p] = f"{a.index[0]} - {a.index[-1]}"
    return pd.Series(out), thang_goc


# ------------------------------------------------------------------ tham số
def tao_mau(path, nam, poss, ten, rate):
    wb = Workbook()
    inp = PatternFill("solid", fgColor="FFF2CC")
    note = Font(italic=True, color="595959")

    def hd(ws, r, t):
        for j, x in enumerate(t, 1):
            c = ws.cell(r, j, x)
            c.font, c.fill = WHITE_B, BLUE

    ws = wb.active
    ws.title = "Chung"
    ws["A1"] = f"THAM SỐ DỰ TOÁN NĂM {nam}"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws["A2"] = "Chỉ nhập ô nền vàng. % nhập 10% hoặc 10 đều hiểu là 10%. Để trống = mặc định."
    ws["A2"].font = note
    hd(ws, 4, ["Tham số", "Giá trị", "Giải thích"])
    rows = [("Thuế suất VAT (%)", 0.08, "8% đang áp dụng; nếu năm sau chính sách giảm thuế không gia hạn thì sửa 10%"),
            ("Số tháng lấy mức nền", 6, "Mức nền = TB N tháng gần nhất đã bỏ mùa vụ. Backtest: 6 tháng ổn định nhất"),
            ("% Giảm trừ 521 chung (%)", None, "Để trống = % 521/511 12 tháng gần nhất của từng POS; CH mở < 6 tháng dùng % chuỗi (xem sheet TheoPOS)"),
            ("Kế hoạch TR năm (VND)", None, "Chỉ tiêu DT thuần cả năm (nếu có) để so sánh")]
    for i, (a, b, c) in enumerate(rows, 5):
        ws.cell(i, 1, a)
        ws.cell(i, 2, b).fill = inp
        ws.cell(i, 3, c).font = note
    ws.cell(5, 2).number_format = "0%"
    ws.cell(8, 2).number_format = "#,##0"
    ws.cell(11, 1, "KỊCH BẢN & XÁC SUẤT").font = Font(bold=True, color="1F4E78")
    ws.cell(12, 1, "Tăng trưởng cùng cửa hàng so với mức nền hiện tại. Q4/2026: 4 CH cũ +0,2%, 6 CH -5,3% so cùng kỳ; "
                   "H2/2026 +8..+11%. Tổng xác suất tự quy đổi về 100%.").font = note
    hd(ws, 13, ["Kịch bản", "Tăng trưởng (%)", "Xác suất (%)"])
    for i, (n, g, p) in enumerate(KB_MAC_DINH, 14):
        for j, v in enumerate((n, g, p), 1):
            ws.cell(i, j, v).fill = inp
        ws.cell(i, 2).number_format = ws.cell(i, 3).number_format = "0%"
    for i in (17, 18):
        for j in (1, 2, 3):
            ws.cell(i, j).fill = inp
    for c, wd in zip("ABC", [30, 18, 95]):
        ws.column_dimensions[c].width = wd

    ws = wb.create_sheet("TheoThang")
    ws["A1"] = "TĂNG TRƯỞNG THÊM THEO THÁNG (Tết, tăng giá, CTKM lớn, sửa chữa...)"
    ws["A1"].font = Font(bold=True, size=13, color="1F4E78")
    hd(ws, 3, ["Tháng", "Tăng trưởng (%)", "Ghi chú"])
    for m in range(1, 13):
        ws.cell(3 + m, 1, f"T{m:02d}/{nam}")
        ws.cell(3 + m, 2).fill = inp
        ws.cell(3 + m, 2).number_format = "0%"
        ws.cell(3 + m, 3).fill = inp
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 12, 16, 50

    ws = wb.create_sheet("TheoPOS")
    ws["A1"] = "THEO CỬA HÀNG"
    ws["A1"].font = Font(bold=True, size=13, color="1F4E78")
    ws["A2"] = "Tăng trưởng riêng (VD sửa chữa, đổi concept). Tháng đóng cửa: nhập số tháng (1-12) nếu CH đóng từ tháng đó."
    ws["A2"].font = note
    hd(ws, 4, ["Mã POS", "Nhà hàng", "% 521 12 tháng (tham khảo)", "Tăng trưởng (%)", "% 521 dự kiến", "Đóng cửa từ tháng"])
    for i, p in enumerate(poss, 5):
        ws.cell(i, 1, p)
        ws.cell(i, 2, ten.get(p, p))
        ws.cell(i, 3, float(rate.get(p, 0))).number_format = "0.0%"
        for j in (4, 5, 6):
            ws.cell(i, j).fill = inp
        ws.cell(i, 4).number_format = ws.cell(i, 5).number_format = "0.0%"
    for c, wd in zip("ABCDEF", [10, 22, 24, 16, 14, 18]):
        ws.column_dimensions[c].width = wd

    ws = wb.create_sheet("CuaHangMoi")
    ws["A1"] = "CỬA HÀNG MỚI DỰ KIẾN KHAI TRƯƠNG"
    ws["A1"].font = Font(bold=True, size=13, color="1F4E78")
    ws["A2"] = ("Doanh thu 511 ổn định/tháng: tham khảo POS008 Cityland ~0,55-0,7 tỷ, POS009 GrandPark ~0,37 tỷ. "
                "Tháng khai trương tính 50%, các tháng sau 100% × mùa vụ.")
    ws["A2"].font = note
    hd(ws, 4, ["Tên cửa hàng", "Tháng khai trương (1-12)", "511 ổn định / tháng (VND)", "% 521"])
    for r in range(5, 10):
        for j in range(1, 5):
            ws.cell(r, j).fill = inp
        ws.cell(r, 3).number_format = "#,##0"
        ws.cell(r, 4).number_format = "0.0%"
    for c, wd in zip("ABCD", [24, 22, 24, 10]):
        ws.column_dimensions[c].width = wd
    wb.save(path)


def doc_ts(path, poss):
    ts = {"vat": 0.08, "k": 6, "ck_chung": None, "ke_hoach": None, "kb": list(KB_MAC_DINH),
          "g_thang": {}, "g_pos": {}, "ck_pos": {}, "dong": {}, "moi": []}
    if not path.exists():
        return ts
    x = pd.read_excel(path, sheet_name=None, header=None)
    c = x["Chung"]
    for _, r in c.iterrows():
        k = str(r[0])
        if k.startswith("Thuế suất VAT") and _pct(r[1]) is not None:
            ts["vat"] = _pct(r[1])
        elif k.startswith("Số tháng lấy"):
            v = pd.to_numeric(r[1], errors="coerce")
            if pd.notna(v) and 1 <= v <= 12:
                ts["k"] = int(v)
        elif k.startswith("% Giảm trừ 521 chung"):
            ts["ck_chung"] = _pct(r[1])
        elif k.startswith("Kế hoạch TR"):
            v = pd.to_numeric(r[1], errors="coerce")
            ts["ke_hoach"] = float(v) if pd.notna(v) and v > 0 else None
    st = c.index[c[0].astype(str).str.strip() == "Kịch bản"]
    if len(st):
        kb = [(str(r[0]).strip(), _pct(r[1]) or 0.0, _pct(r[2])) for _, r in c.loc[st[0] + 1:].iterrows()
              if pd.notna(r[0]) and _pct(r[2])]
        if kb:
            tot = sum(k[2] for k in kb)
            ts["kb"] = [(n, g, p / tot) for n, g, p in kb]
    for _, r in x["TheoThang"].iloc[3:].iterrows():
        m = pd.Series([str(r[0])]).str.extract(r"T(\d+)/")[0][0]
        if m and _pct(r[1]):
            ts["g_thang"][int(m)] = _pct(r[1])
    for _, r in x["TheoPOS"].iloc[4:].iterrows():
        p = str(r[0]).strip()
        if p in poss:
            if _pct(r[3]):
                ts["g_pos"][p] = _pct(r[3])
            if _pct(r[4]) is not None:
                ts["ck_pos"][p] = _pct(r[4])
            v = pd.to_numeric(r[5], errors="coerce")
            if pd.notna(v) and 1 <= v <= 12:
                ts["dong"][p] = int(v)
    for _, r in x["CuaHangMoi"].iloc[4:].iterrows():
        m, v = pd.to_numeric(r[1], errors="coerce"), pd.to_numeric(r[2], errors="coerce")
        if pd.notna(r[0]) and pd.notna(m) and pd.notna(v) and 1 <= m <= 12 and v > 0:
            ts["moi"].append((str(r[0]).strip(), int(m), float(v), _pct(r[3])))
    return ts


# ------------------------------------------------------------------ dự toán
def du_toan_nam():
    print("Đọc dữ liệu...")
    ds, ck, ten, nguon = doc_lich_su()
    w = he_so_thu()
    nam = ds.index[-1].year + 1
    poss = list(ds.columns)
    dw = pd.Series({t: ngay_quy_doi(t, w) for t in ds.index})
    s, trend = mua_vu(ds, dw)

    # % 521 12 tháng gần nhất có số thực tế
    tt12 = [t for t in ds.index if nguon[t] == "Thực tế"][-12:]
    rate = (ck.loc[tt12].sum() / ds.loc[tt12].sum()).fillna(0)
    # CH mở < 6 tháng: % 521 còn mang CTKM khai trương -> dùng % bình quân chuỗi
    chuoi = float(ck.loc[tt12].sum().sum() / ds.loc[tt12].sum().sum())
    rate[(ds.loc[tt12] > 0).sum() < 6] = chuoi
    if not PARAM.exists():
        tao_mau(PARAM, nam, poss, ten, rate)
        print(f"Đã tạo file tham số mẫu: {PARAM.name}")
    ts = doc_ts(PARAM, poss)
    L, thang_goc = muc_nen(ds, s, dw, ts["k"])

    months = pd.period_range(f"{nam}-01", f"{nam}-12", freq="M")
    dwn = pd.Series({t: ngay_quy_doi(t, w) for t in months})
    rows = []
    for p in L.index:
        r521 = ts["ck_pos"].get(p, ts["ck_chung"] if ts["ck_chung"] is not None else rate[p])
        for t in months:
            if p in ts["dong"] and t.month >= ts["dong"][p]:
                v = 0.0
            else:
                v = L[p] * s[t.month] * dwn[t] * (1 + ts["g_pos"].get(p, 0)) * (1 + ts["g_thang"].get(t.month, 0))
            rows.append({"t": t, "POS": p, "Ten": ten.get(p, p), "DS": v, "CK": v * r521})
    for name, m0, v0, r in ts["moi"]:
        r = r if r is not None else chuoi
        for t in months:
            if t.month >= m0:
                v = v0 * s[t.month] * dwn[t] / dwn.mean() * (0.5 if t.month == m0 else 1.0) \
                    * (1 + ts["g_thang"].get(t.month, 0))
                rows.append({"t": t, "POS": "MỚI", "Ten": name, "DS": v, "CK": v * r})
    fc = pd.DataFrame(rows)
    fc["TR"] = fc["DS"] - fc["CK"]
    fc["VAT"] = fc["TR"] * ts["vat"]
    fc["PT131"] = fc["TR"] + fc["VAT"]
    # tự kiểm: phương trình kế toán
    assert abs((fc["DS"] - fc["CK"] + fc["VAT"] - fc["PT131"]).sum()) < 1, "lệch 511-521+VAT != 131"
    return dict(ds=ds, ck=ck, ten=ten, nguon=nguon, w=w, s=s, trend=trend, dw=dw, dwn=dwn, rate=rate,
                L=L, thang_goc=thang_goc, ts=ts, fc=fc, nam=nam, months=months)


def ty_le_ra_thang_sau(t, w):
    """Phần doanh thu CK ACB của tháng t về tiền sang tháng sau (T7/CN cuối tháng), theo hệ số thứ."""
    days = pd.date_range(t.start_time, t.end_time.normalize())
    end = days[-1]
    ra = sum(w[d.dayofweek] * sum(f for D, f in ngay_ve(d, "ACB") if D > end) for d in days)
    return float(ra / w[days.dayofweek].sum())


def du_toan_thu_nam(R):
    """Tiền thu 131 theo tháng, kênh. None nếu chưa có sổ tiền gửi / sổ quỹ."""
    thu = doc_thu_tien(HERE)
    if thu is None or not len(thu):
        return None
    ds, ck, w = R["ds"], R["ck"], R["w"]
    VAT_LS = 0.08   # shortcut: 131 lịch sử ước tính = (511 - 521) × 1,08 (năm 2026 áp 8%); đổi nếu năm trước khác
    L, f0 = thu["Ngày"].max(), thu["Ngày"].min()
    du_so = [t for t in ds.index if R["nguon"][t] == "Thực tế" and t.start_time >= f0 and t.end_time.normalize() <= L]
    th = du_so[-6:]
    pt = ((ds - ck) * (1 + VAT_LS)).fillna(0)
    thu["t"] = thu["Ngày"].dt.to_period("M")
    tm = thu[thu["t"].isin(th)].groupby(["POS", "kenh"])["Tien"].sum().unstack().reindex(columns=KENH).fillna(0)
    co = [p for p in tm.index if p in pt.columns and pt.loc[th, p].sum() > 0]
    ty_le = tm.loc[co].div(pt.loc[th, co].sum(), axis=0)
    chuoi = tm.loc[co].sum() / pt.loc[th, co].sum().sum()

    def thu_thang(pt_pos, t, t_truoc, pt_truoc):
        """pt_pos: Series 131 theo POS tháng t -> DataFrame POS × kênh: tiền thu trong tháng t."""
        ra, vao = ty_le_ra_thang_sau(t, w), ty_le_ra_thang_sau(t_truoc, w)
        out = {}
        for p in pt_pos.index.union(pt_truoc.index):
            v, vt = pt_pos.get(p, 0.0), pt_truoc.get(p, 0.0)
            r = ty_le.loc[p] if p in ty_le.index else chuoi
            out[p] = {k: v * r[k] for k in KENH}
            out[p]["ACB"] = v * r["ACB"] * (1 - ra) + vt * r["ACB"] * vao   # CK cuối tuần cuối tháng trước về tháng này
        return pd.DataFrame.from_dict(out, orient="index", columns=KENH).fillna(0)

    # kiểm tra: các tháng đủ sổ thu
    kt = []
    for t in du_so:
        if t - 1 not in pt.index:
            continue
        mh = thu_thang(pt.loc[t], t, t - 1, pt.loc[t - 1]).to_numpy().sum()
        thuc = thu[thu["t"] == t]["Tien"].sum()
        kt.append({"Tháng": str(t), "Mô hình": mh, "Thực tế": thuc, "Lệch": mh / thuc - 1, "Dùng tính tỷ lệ": "x" if t in th else ""})

    fc = R["fc"]
    fc_key = fc["POS"].where(fc["POS"] != "MỚI", "MỚI:" + fc["Ten"])
    g = fc.assign(key=fc_key).groupby(["t", "key"])["PT131"].sum()
    rows, pos_rows = [], []
    t_truoc = R["months"][0] - 1
    pt_truoc = pt.loc[t_truoc] if t_truoc in pt.index else pd.Series(dtype=float)
    for t in R["months"]:
        cur = g.loc[t]
        x = thu_thang(cur, t, t_truoc, pt_truoc)
        rows.append({"t": t, **x.sum()})
        pos_rows.append(x.assign(t=t, PT131=cur.reindex(x.index).fillna(0)))
        t_truoc, pt_truoc = t, cur
    kq = pd.DataFrame(rows).set_index("t")
    kq["Tong"] = kq[KENH].sum(axis=1)
    pos = pd.concat(pos_rows).rename_axis("key").reset_index()
    pos["Tong"] = pos[KENH].sum(axis=1)
    assert abs(pos["Tong"].sum() - kq["Tong"].sum()) < 1, "POS_TK131 lệch tổng tiền thu"
    return dict(kq=kq, pos=pos, ty_le=ty_le, chuoi=chuoi, th=th, kt=pd.DataFrame(kt), L=L)


def backtest(ds, s, dw, k=6):
    """Cắt tại tháng X, dự toán các tháng sau đến hết số thực tế bằng mức nền phẳng."""
    out = []
    thuc = ds.index[ds.index <= ds.index[-1]]
    for cut in thuc[12:-3]:
        h = ds.loc[:cut]
        Lc, _ = muc_nen(h, s, dw, k)
        fut = [t for t in thuc if cut < t <= cut + 6]
        pred = sum(Lc.get(p, 0) * s[t.month] * dw[t] for t in fut for p in Lc.index)
        act = sum(ds.loc[t, p] for t in fut for p in Lc.index if pd.notna(ds.loc[t, p]))
        out.append({"Biết đến": str(cut), "Dự toán": f"{fut[0]} - {fut[-1]}", "Dự toán 511": pred,
                    "Thực tế 511": act, "Lệch": pred / act - 1})
    return pd.DataFrame(out)


# ------------------------------------------------------------------ xuất
def xuat(R):
    fc, ts, nam, ds = R["fc"], R["ts"], R["nam"], R["ds"]
    kb = ts["kb"]
    m_kv = sum(p * (1 + g) for _, g, p in kb)
    truoc = ds.loc[[t for t in ds.index if t.year == nam - 1]]
    ck_truoc = R["ck"].loc[truoc.index]
    co_du_nam = len(truoc) == 12
    wb = Workbook()
    sub = (f"Dự toán năm {nam} - nền {ts['k']} tháng gần nhất từng CH (bỏ mùa vụ & số ngày T7/CN), "
           f"mùa vụ từ {', '.join(SO_CH_MUA_VU)}; VAT {ts['vat']:.0%}")

    # 1. Tổng quan
    ws = wb.active
    ws.title = "Tong quan"
    title(ws, f"DỰ TOÁN DOANH THU NĂM {nam}", sub)
    yr_ds, yr_ck = truoc.sum().sum(), ck_truoc.sum().sum()
    cols = ["Chỉ tiêu", f"Năm {nam - 1}" + ("" if co_du_nam else " (chưa đủ 12T)"), f"{nam} CƠ SỞ"] + \
           [f"{nam} KB {n}\n({g:+.0%}, xs {p:.0%})" for n, g, p in kb] + [f"{nam} KỲ VỌNG", f"Tăng trưởng kỳ vọng vs {nam - 1}"]
    header(ws, 4, cols, [30, 20, 20] + [20] * len(kb) + [20, 14])
    ws.row_dimensions[4].height = 45
    vat_truoc = (yr_ds - yr_ck) * 0.08
    base = {"DS": fc["DS"].sum(), "CK": fc["CK"].sum(), "TR": fc["TR"].sum(), "VAT": fc["VAT"].sum(), "PT131": fc["PT131"].sum()}
    prev = {"DS": yr_ds, "CK": yr_ck, "TR": yr_ds - yr_ck, "VAT": vat_truoc, "PT131": yr_ds - yr_ck + vat_truoc}
    r = 5
    for name, c in [("Doanh thu 511", "DS"), ("(-) Giảm trừ 521", "CK"), ("= TR doanh thu thuần", "TR"),
                    ("(+) VAT", "VAT"), ("= Phải thu 131", "PT131")]:
        kv = base[c] * m_kv
        bold = name.startswith("=")
        put(ws, r, [name, prev[c], base[c]] + [base[c] * (1 + g) for _, g, _ in kb] + [kv, kv / prev[c] - 1 if prev[c] else None],
            fmt=[None] + [NUM] * (3 + len(kb)) + [PCT], fill=TOT if bold else None, bold=bold)
        ws.cell(r, 4 + len(kb)).font = Font(bold=True, color="C00000")
        r += 1
    ws.cell(r, 1, f"Năm {nam - 1}: số thực tế từ BaoCao_TongThe_511; tháng "
                  f"{', '.join(str(t) for t in truoc.index if R['nguon'][t] != 'Thực tế') or '-'} là số dự toán tháng. "
                  f"VAT/131 năm {nam - 1} ước tính 8% trên TR.").font = Font(italic=True, color="595959")
    T = R.get("thu")
    if T is not None:
        r += 2
        put(ws, r, [f"TIỀN THU 131 NĂM {nam}", "Cơ sở", "Kỳ vọng", "% / 131"], fill=LIGHT, bold=True)
        pt_nam = base["PT131"]
        for name, k in [("Tiền mặt (1111)", "TM"), ("CK ACB (1121)", "ACB"), ("SMP - thẻ (1121)", "SMP"), ("TỔNG THU", "Tong")]:
            r += 1
            v = float(T["kq"][k].sum())
            put(ws, r, [name, v, v * m_kv, v / pt_nam], fmt=[None, NUM, NUM, PCT], fill=TOT if k == "Tong" else None,
                bold=k == "Tong")
        r += 1
        ws.cell(r, 1, f"Tỷ lệ thu từng kênh / 131 lấy {T['th'][0]} - {T['th'][-1]} (sổ tiền gửi + sổ quỹ đến "
                      f"{T['L']:%d/%m/%Y}); phần 131 còn lại thu qua Grab/Shopee, voucher, thẻ thành viên, công nợ. "
                      "Chi tiết theo tháng: sheet Theo thang.").font = Font(italic=True, color="595959")
    if ts["ke_hoach"]:
        r += 2
        put(ws, r, ["Kế hoạch TR năm", ts["ke_hoach"]]); r += 1
        put(ws, r, ["TR kỳ vọng / Kế hoạch", base["TR"] * m_kv / ts["ke_hoach"]], fmt=PCT); r += 1

    # phân rã tăng trưởng
    r += 2
    put(ws, r, [f"Vì sao {nam} khác {nam - 1} (511, kịch bản cơ sở)", "VND", "%"], fill=LIGHT, bold=True)
    dec0 = pd.Period(f"{nam - 2}-12", "M")   # CH đã bán từ T12 năm trước nữa = chạy đủ năm trước
    cung_ch = [p for p in R["L"].index if dec0 in ds.index and ds.loc[dec0, p] > 0] if co_du_nam else []
    moi_26 = [p for p in R["L"].index if p not in cung_ch]
    a1 = fc[fc["POS"].isin(cung_ch)]["DS"].sum() - truoc[cung_ch].sum().sum()
    a2 = fc[fc["POS"].isin(moi_26)]["DS"].sum() - truoc[moi_26].sum().sum()
    a3 = fc[fc["POS"] == "MỚI"]["DS"].sum()
    for name, v in [(f"CH chạy đủ năm {nam - 1} ({len(cung_ch)} CH)", a1),
                    (f"CH mở trong {nam - 1}, năm {nam} chạy đủ 12 tháng ({', '.join(moi_26)})", a2),
                    (f"CH mới mở trong {nam}", a3)]:
        r += 1
        put(ws, r, [name, v, v / yr_ds if yr_ds else None], fmt=[None, NUM, PCT])
    r += 1
    put(ws, r, ["Tổng chênh lệch 511", a1 + a2 + a3, (a1 + a2 + a3) / yr_ds if yr_ds else None], fmt=[None, NUM, PCT], bold=True)

    # tham số
    r += 2
    put(ws, r, ["THAM SỐ (sửa ở ThamSo_DuToan_Nam.xlsx)", "Giá trị"], fill=LIGHT, bold=True)
    items = [("VAT", ts["vat"], PCT), ("Số tháng lấy mức nền", ts["k"], "0"),
             ("% 521 chung", ts["ck_chung"], PCT)] + \
            [(f"TT tháng {m}", g, PCT) for m, g in sorted(ts["g_thang"].items())] + \
            [(f"TT {p}", g, PCT) for p, g in ts["g_pos"].items()] + \
            [(f"% 521 {p}", g, PCT) for p, g in ts["ck_pos"].items()] + \
            [(f"{p} đóng cửa từ tháng", m, "0") for p, m in ts["dong"].items()] + \
            [(f"CH mới {n} (T{m})", v, NUM) for n, m, v, _ in ts["moi"]]
    for name, v, f in items:
        if v is not None:
            r += 1
            put(ws, r, [name, v], fmt=[None, f])

    # 2. Theo tháng
    ws = wb.create_sheet("Theo thang")
    title(ws, f"THEO THÁNG NĂM {nam} (kịch bản cơ sở; cột cuối = kỳ vọng)", sub)
    cols = ["Tháng", "Số ngày", "T7+CN", "Ngày quy đổi", "Hệ số mùa vụ", "511", "521", "TR", "VAT", "131",
            f"511 cùng kỳ {nam - 1}", "Tăng 511", "131 kỳ vọng"]
    T = R.get("thu")
    if T is not None:
        cols += ["Thu tiền mặt", "Thu CK ACB", "Thu SMP", "TỔNG THU", "Tổng thu kỳ vọng"]
    header(ws, 4, cols, [10, 8, 8, 11, 11, 16, 14, 16, 14, 16, 16, 10, 16] + [15, 15, 15, 16, 16])
    g = fc.groupby("t")[["DS", "CK", "TR", "VAT", "PT131"]].sum()
    r = 5
    for t in R["months"]:
        days = pd.date_range(t.start_time, t.end_time.normalize())
        cky = t - 12
        prev_v = ds.loc[cky].sum() if cky in ds.index else None
        x = g.loc[t]
        put(ws, r, [str(t), len(days), int((days.dayofweek >= 5).sum()), R["dwn"][t], R["s"][t.month],
                    x["DS"], x["CK"], x["TR"], x["VAT"], x["PT131"], prev_v,
                    (x["DS"] / prev_v - 1) if prev_v else None, x["PT131"] * m_kv] +
            ([float(T["kq"].loc[t, k]) for k in KENH + ["Tong"]] + [float(T["kq"].loc[t, "Tong"]) * m_kv] if T is not None else []),
            fmt=[None, "0", "0", "0.00", "0.000"] + [NUM] * 6 + [PCT] + [NUM] * 6)
        r += 1
    put(ws, r, ["NĂM", None, None, R["dwn"].sum(), None] + [g[c].sum() for c in ["DS", "CK", "TR", "VAT", "PT131"]] +
        [truoc.sum().sum(), g["DS"].sum() / truoc.sum().sum() - 1 if len(truoc) else None, g["PT131"].sum() * m_kv] +
        ([float(T["kq"][k].sum()) for k in KENH + ["Tong"]] + [float(T["kq"]["Tong"].sum()) * m_kv] if T is not None else []),
        fmt=[None, None, None, "0.00", None] + [NUM] * 6 + [PCT] + [NUM] * 6, fill=TOT, bold=True)
    ch = BarChart()
    ch.title = f"511 theo tháng: {nam} dự toán vs {nam - 1}"
    ch.add_data(Reference(ws, min_col=6, min_row=4, max_row=16), titles_from_data=True)
    ch.add_data(Reference(ws, min_col=11, min_row=4, max_row=16), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=16))
    ch.height, ch.width = 9, 24
    ws.add_chart(ch, "U4")

    # 3. Theo POS × tháng
    ws = wb.create_sheet("Theo POS")
    title(ws, f"511 DỰ TOÁN THEO CỬA HÀNG × THÁNG NĂM {nam} (cơ sở)", sub)
    fc["key"] = fc["POS"].where(fc["POS"] != "MỚI", fc["Ten"])
    mat = fc.pivot_table(index="key", columns="t", values="DS", aggfunc="sum")
    tr = fc.groupby("key")[["DS", "CK", "TR", "PT131"]].sum()
    header(ws, 4, ["Mã", "Nhà hàng", "Mức nền từ", "% 521"] + [f"T{t.month:02d}" for t in mat.columns] +
           ["511 năm", "TR năm", "131 năm", f"511 {nam - 1}", "Tăng"],
           [9, 20, 18, 8] + [13] * 12 + [16, 16, 16, 16, 9])
    r = 5
    for key, row in mat.iterrows():
        nm = R["ten"].get(key, key)
        prev_v = truoc[key].sum() if key in truoc else 0
        put(ws, r, [key, nm, R["thang_goc"].get(key, "CH mới"), tr.loc[key, "CK"] / tr.loc[key, "DS"]] + list(row.fillna(0)) +
            [tr.loc[key, "DS"], tr.loc[key, "TR"], tr.loc[key, "PT131"], prev_v,
             tr.loc[key, "DS"] / prev_v - 1 if prev_v else None],
            fmt=[None, None, None, PCT] + [NUM] * 16 + [PCT])
        r += 1
    put(ws, r, ["TỔNG", None, None, tr["CK"].sum() / tr["DS"].sum()] + list(mat.sum()) +
        [tr["DS"].sum(), tr["TR"].sum(), tr["PT131"].sum(), truoc.sum().sum(), tr["DS"].sum() / truoc.sum().sum() - 1],
        fmt=[None, None, None, PCT] + [NUM] * 16 + [PCT], fill=TOT, bold=True)
    ws.freeze_panes = "E5"

    # 3b. Tiền thu 131 theo POS × tháng
    if T is not None:
        ws = wb.create_sheet("POS_TK131")
        title(ws, f"TK 131 THEO CỬA HÀNG × THÁNG NĂM {nam}: PHÁT SINH VÀ TIỀN THU (cơ sở)", sub)
        pos = T["pos"]
        dong = [("PT131", "131 phát sinh"), ("TM", "Thu tiền mặt"), ("ACB", "Thu CK ACB"), ("SMP", "Thu SMP"),
                ("Tong", "TỔNG THU"), ("CL", "131 còn lại (PS - thu)")]
        pos = pos.assign(CL=pos["PT131"] - pos["Tong"])
        header(ws, 4, ["Mã", "Nhà hàng", "Chỉ tiêu"] + [f"T{t.month:02d}" for t in R["months"]] + ["Năm"],
               [10, 20, 22] + [14] * 12 + [16])
        r = 5
        for key in list(dict.fromkeys(pos["key"])) + ["TỔNG"]:
            x = pos if key == "TỔNG" else pos[pos["key"] == key]
            m = x.groupby("t")[[c for c, _ in dong]].sum().reindex(R["months"]).fillna(0)
            nm = "" if key == "TỔNG" else R["ten"].get(key, key.replace("MỚI:", ""))
            for c, ten in dong:
                put(ws, r, [key, nm, ten] + [float(v) for v in m[c]] + [float(m[c].sum())], fmt=NUM,
                    fill=TOT if c == "Tong" or key == "TỔNG" else None, bold=c == "Tong")
                r += 1
        ws.freeze_panes = "D5"

    # 4. Phân tích
    ws = wb.create_sheet("Phan tich")
    title(ws, "CƠ SỞ DỰ TOÁN", "Số liệu dùng để ra các hệ số")
    header(ws, 4, ["Tháng", "Hệ số mùa vụ", "", "Thứ", "Hệ số thứ"], [12, 14, 4, 10, 12])
    for m in range(1, 13):
        put(ws, 4 + m, [f"T{m:02d}", R["s"][m]], fmt=[None, "0.000"])
    for d in range(7):
        ws.cell(5 + d, 4, THU[d])
        ws.cell(5 + d, 5, float(R["w"][d])).number_format = "0.00"
    ws.cell(18, 1, f"Xu hướng ước lượng 2025-{nam - 1} (4 CH cũ): {R['trend']:+.2%}/tháng - KHÔNG dùng để kéo dài vì "
                   f"đã chững lại (xem bảng tăng trưởng cùng cửa hàng).").font = Font(italic=True, color="C00000")

    r = 21
    ws.cell(r - 1, 1, "Tăng trưởng cùng cửa hàng (511 so cùng kỳ năm trước)").font = B
    header(ws, r, ["Mã", "Nhà hàng", "6T đầu", "6T cuối", "Q4", "Cả năm"])
    for c, wd in zip("CDEF", [12, 12, 12, 12]):
        ws.column_dimensions[c].width = wd
    y1, y0 = nam - 1, nam - 2

    def yo(cols, a, b):
        t1 = [pd.Period(f"{y1}-{m:02d}", "M") for m in range(a, b + 1)]
        t0 = [t - 12 for t in t1]
        if not all(t in ds.index for t in t1 + t0):
            return None
        v1, v0 = ds.loc[t1, cols].sum().sum(), ds.loc[t0, cols].sum().sum()
        return v1 / v0 - 1 if v0 and ds.loc[t0, cols].notna().all().all() else None
    for p in list(ds.columns) + ["4 CH cũ", "6 CH (trừ CH mở 2026)"]:
        cols = SO_CH_MUA_VU if p == "4 CH cũ" else (["POS001", "POS002", "POS003", "POS004", "POS005", "POS006"]
                                                     if p.startswith("6 CH") else [p])
        cols = [c for c in cols if c in ds]
        r += 1
        put(ws, r, [p, R["ten"].get(p, ""), yo(cols, 1, 6), yo(cols, 7, 12), yo(cols, 10, 12), yo(cols, 1, 12)],
            fmt=[None, None, PCT, PCT, PCT, PCT], bold=not p.startswith("POS"))

    r += 3
    ws.cell(r - 1, 1, "Mức nền đã bỏ mùa vụ của 4 CH cũ (511 / (mùa vụ × ngày quy đổi)) - cho thấy xu hướng thật").font = B
    header(ws, r, ["Tháng", "Mức nền", "Nguồn"])
    q = ds[[c for c in SO_CH_MUA_VU if c in ds]].sum(axis=1)
    for t in ds.index:
        r += 1
        put(ws, r, [str(t), q[t] / (R["s"][t.month] * R["dw"][t]), R["nguon"][t]])

    bt = backtest(ds, R["s"], R["dw"], ts["k"])
    r += 3
    ws.cell(r - 1, 1, "BACKTEST: biết đến tháng X, dự toán 6 tháng sau bằng mức nền phẳng (không tăng trưởng)").font = B
    header(ws, r, ["Biết đến", "Kỳ dự toán", "Dự toán 511", "Thực tế 511", "Lệch"])
    for _, x in bt.iterrows():
        r += 1
        put(ws, r, list(x.values), fmt=[None, None, NUM, NUM, PCT])
    if len(bt):
        r += 1
        put(ws, r, ["BQ |lệch|", None, None, None, bt["Lệch"].abs().mean()], fmt=[None] * 4 + [PCT], fill=TOT, bold=True)
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16

    if T is not None:
        r += 3
        ws.cell(r - 1, 1, "TIỀN THU: tỷ lệ thu / 131 theo POS (131 lịch sử ước tính = (511 - 521) × 1,08)").font = B
        header(ws, r, ["POS", "Tiền mặt", "CK ACB", "SMP", "Tổng 3 kênh"])
        for p, x in T["ty_le"].iterrows():
            r += 1
            put(ws, r, [p] + [float(x[k]) for k in KENH] + [float(x.sum())], fmt=[None, PCT, PCT, PCT, PCT])
        r += 1
        put(ws, r, ["Chuỗi (CH mới)"] + [float(T["chuoi"][k]) for k in KENH] + [float(T["chuoi"].sum())],
            fmt=[None, PCT, PCT, PCT, PCT], bold=True)
        if len(T["kt"]):
            r += 3
            ws.cell(r - 1, 1, "Kiểm tra: tiền thu từng tháng theo mô hình so sổ thực tế (x = tháng dùng tính tỷ lệ)").font = B
            header(ws, r, ["Tháng", "Mô hình", "Thực tế", "Lệch", "Dùng tính tỷ lệ"])
            for _, x in T["kt"].iterrows():
                r += 1
                put(ws, r, list(x.values), fmt=[None, NUM, NUM, PCT, None])
            r += 1
            put(ws, r, ["BQ |lệch|", None, None, T["kt"]["Lệch"].abs().mean()], fmt=[None, None, None, PCT],
                fill=TOT, bold=True)

    wb.save(OUTPUT)
    return m_kv, bt


def main():
    if not SRC_511.exists():
        sys.exit(f"Không thấy {SRC_511}")
    R = du_toan_nam()
    R["thu"] = du_toan_thu_nam(R)
    m_kv, bt = xuat(R)
    fc, nam = R["fc"], R["nam"]
    f = lambda v: f"{v:,.0f}".replace(",", ".")
    truoc = R["ds"].loc[[t for t in R["ds"].index if t.year == nam - 1]].sum().sum()
    print(f"Năm {nam} ({len(R['L'])} CH + {len(R['ts']['moi'])} CH mới)   cơ sở / kỳ vọng")
    for n, c in [("511", "DS"), ("521", "CK"), ("TR", "TR"), ("131", "PT131")]:
        print(f"  {n:5}{f(fc[c].sum()):>18}{f(fc[c].sum() * m_kv):>18}")
    print(f"  511 {nam - 1}: {f(truoc)}  ->  tăng {fc['DS'].sum() / truoc - 1:+.1%} (cơ sở)")
    if len(bt):
        print(f"Backtest 6 tháng: lệch BQ {bt['Lệch'].abs().mean():.1%}")
    if R["thu"] is not None:
        T = R["thu"]
        print(f"  Tiền thu 131: {f(T['kq']['Tong'].sum())} cơ sở / {f(T['kq']['Tong'].sum() * m_kv)} kỳ vọng "
              f"({T['kq']['Tong'].sum() / fc['PT131'].sum():.1%} của 131); kiểm tra từng tháng lệch BQ "
              f"{T['kt']['Lệch'].abs().mean():.1%}")
    print(f"Đã xuất: {OUTPUT}")


if __name__ == "__main__":
    main()
