"""TC/bill (số khách trên một bill) và nhu cầu bàn giờ cao điểm theo POS.
Chạy: python phan_tich_tc_bill.py [file.xlsx ...]  (mặc định KAS_T*.xlsx, cần cột "Khu vực", "Bàn")
"""
import glob, sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

NGOAI_BAN = ["mang về", "grab", "shopee"]  # khu vực không chiếm bàn
KHACH_TOI_DA = 100  # trên mức này coi là gõ nhầm
NHOM = [("1-2 khách", 1, 2), ("3-4 khách", 3, 4), ("5-6 khách", 5, 6), ("Từ 7 khách", 7, 9999)]


def doc(files):
    d = pd.concat(pd.read_excel(f, header=3) for f in files)
    d = d[d["Bill"].notna()].drop_duplicates(["Mã chi nhánh", "Bill", "Ngày"]).copy()
    # bill qua nửa đêm: "Giờ vào" ghi kèm ngày ("23:15:18 05/01/2026"), cột "Ngày" là ngày đóng bill
    gio = d["Giờ vào"].str.split(n=1, expand=True).reindex(columns=[0, 1])
    d["vao"] = pd.to_datetime(gio[1].fillna(d["Ngày"]) + " " + gio[0], format="%d/%m/%Y %H:%M:%S")
    d["ra"] = pd.to_datetime(d["Ngày"] + " " + d["Close hour"], format="%d/%m/%Y %H:%M:%S")
    d.loc[d.ra < d.vao, "ra"] += pd.Timedelta(days=1)
    d["Thang"] = d["Ngày"].str[3:]  # theo ngày đóng bill, khớp kỳ của file
    d["Ngày"] = d.vao.dt.strftime("%d/%m/%Y")  # ngày khách vào
    d["Gio"] = d.vao.dt.hour
    d["Loai"] = d.vao.dt.dayofweek.map(lambda x: "Cuối tuần" if x >= 5 else "Ngày thường")
    d["Phut"] = (d.ra - d.vao).dt.total_seconds() / 60
    return d


def dinh(g):
    """Số bàn có khách cùng lúc nhiều nhất; nhiều bill tách trên một bàn chỉ tính 1 bàn."""
    ev = []
    for _, h in g.groupby("Bàn"):
        het = None
        for vao, ra in sorted(zip(h.vao, h.ra)):
            if het is not None and vao < het:
                if ra > het:
                    ev.remove((het, -1))
                    ev.append((ra, -1))
                    het = ra
            else:
                ev += [(vao, 1), (ra, -1)]
                het = ra
    n = m = 0
    for _, k in sorted(ev):
        n += k
        m = max(m, n)
    return m


def nhu_cau_ban(g):
    """Đỉnh từng ngày theo nhóm khách; ngày không có nhóm đó tính 0."""
    ngay = g["Ngày"].unique()
    for ten, a, b in NHOM + [("Tất cả", 1, 9999)]:
        h = g[g["Số khách"].between(a, b)]
        s = pd.Series({k: dinh(v) for k, v in h.groupby("Ngày")}, dtype=float).reindex(ngay, fill_value=0)
        yield ten, s.quantile(0.5), s.quantile(0.9), s.max()


def ti_le(h):
    return [h["Số khách"].between(a, b).mean() for _, a, b in NHOM]


def bang(ws, dau, dong, fmt={}):
    ws.append(dau)
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in dong:
        ws.append(r)
        for i, f in fmt.items():
            ws.cell(ws.max_row, i).number_format = f


def rong(ws, a=34, khac=14):
    ws.column_dimensions["A"].width = a
    for i in range(1, ws.max_column):
        ws.column_dimensions[chr(65 + i)].width = khac


def main(files):
    tat_ca = doc(files)
    loi = tat_ca[tat_ca["Số khách"] > KHACH_TOI_DA]
    ngoai = tat_ca["Khu vực"].str.lower().isin(NGOAI_BAN)
    d = tat_ca[~ngoai & (tat_ca["Số khách"] <= KHACH_TOI_DA)]
    ten = d.groupby("Mã chi nhánh")["Tên chi nhánh"].first()
    pos = list(ten.index)
    n = len(d) + 1
    wb = Workbook()
    pct = [f"% bill {t}" for t, *_ in NHOM]

    tq = wb.active
    tq.title = "TC_bill"
    cot = lambda c: f"DuLieu!${c}$2:${c}${n}"
    A, K = cot("A"), cot("F")
    dong = []
    for i, p in enumerate(pos + ["Toàn hệ thống"], 2):
        dk = f'{A},"{p}"' if p in pos else f'{A},"*"'
        r = [p, ten.get(p, ""), f"=COUNTIFS({dk})", f"=SUMIFS({K},{dk})", f"=D{i}/C{i}"]
        r += [f'=COUNTIFS({dk},{K},">="&{a},{K},"<="&{b})/C{i}' for _, a, b in NHOM]
        dong.append(r)
    bang(tq, ["Mã POS", "Tên", "Số bill tại bàn", "Số khách tại bàn", "TC/bill"] + pct,
         dong, {3: "#,##0", 4: "#,##0", 5: "0.00", 6: "0.0%", 7: "0.0%", 8: "0.0%", 9: "0.0%"})
    rong(tq, 16)
    tq.column_dimensions["B"].width = 34

    th = wb.create_sheet("Theo_thang")
    dong = []
    for (p, t), h in tat_ca[tat_ca["Số khách"] <= KHACH_TOI_DA].groupby(["Mã chi nhánh", "Thang"]):
        tb = h[~h["Khu vực"].str.lower().isin(NGOAI_BAN)]
        dong.append([p, t, h["Số khách"].sum(), h["Số khách"].sum() - tb["Số khách"].sum(),
                     len(tb), tb["Số khách"].sum(), tb["Số khách"].mean()])
    dong = [r for r in dong if r[1].endswith(max(d.Thang.str[-4:]))]
    bang(th, ["Mã POS", "Tháng", "TC tất cả", "TC mang về/GRAB/Shopee", "Bill tại bàn", "TC tại bàn", "TC/bill tại bàn"],
         dong, {3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "0.00"})
    rong(th, 16, 18)

    so_ngay_pos = d.groupby("Mã chi nhánh")["Ngày"].nunique()
    so_tuan = so_ngay_pos / 7
    kv, ban = [], []
    for (p, k), h in d.groupby(["Mã chi nhánh", "Khu vực"]):
        dem = h["Bàn"].value_counts()
        thuong = dem[dem >= so_tuan[p]]
        kv.append([p, k, len(dem), len(thuong), len(h), h["Số khách"].mean(), *ti_le(h),
                   len(h) / len(thuong) / so_ngay_pos[p] if len(thuong) else None, h.Phut.median()])
        for b, v in h.groupby("Bàn"):
            ban.append([p, k, b, len(v), len(v) / so_ngay_pos[p], v["Số khách"].mean(),
                        v["Số khách"].quantile(0.9), v.Phut.median()])
    ws = wb.create_sheet("Khu_vuc")
    bang(ws, ["Mã POS", "Khu vực", "Số mã bàn có bill", "Bàn dùng thường xuyên (từ 1 bill/tuần)", "Số bill",
              "TC/bill"] + pct + ["Bill/bàn thường/ngày", "Phút ngồi (trung vị)"],
         kv, {6: "0.00", 7: "0%", 8: "0%", 9: "0%", 10: "0%", 11: "0.0", 12: "0"})
    rong(ws, 16)
    ws = wb.create_sheet("Tung_ban")
    bang(ws, ["Mã POS", "Khu vực", "Bàn", "Số bill", "Bill/ngày", "TC/bill", "9/10 bill không quá (khách)",
              "Phút ngồi (trung vị)"], ban, {5: "0.00", 6: "0.00", 7: "0", 8: "0"})
    rong(ws, 16)

    ct = wb.create_sheet("Theo_gio_ngay")
    g = d.groupby(["Mã chi nhánh", "Loai", "Gio"])
    so_ngay = d.groupby(["Mã chi nhánh", "Loai"])["Ngày"].nunique()
    bang(ct, ["Mã POS", "Loại ngày", "Giờ vào", "Bill TB/ngày", "Khách TB/ngày", "TC/bill"],
         [[p, l, h, len(v) / so_ngay[p, l], v["Số khách"].sum() / so_ngay[p, l], v["Số khách"].mean()]
          for (p, l, h), v in g], {4: "0.0", 5: "0.0", 6: "0.00"})
    rong(ct, 16)

    nc = wb.create_sheet("Ban_gio_cao_diem")
    dong = [[p, l, *x] for (p, l), v in d.groupby(["Mã chi nhánh", "Loai"]) for x in nhu_cau_ban(v)]
    bang(nc, ["Mã POS", "Loại ngày", "Nhóm bàn", "Bàn dùng cùng lúc - ngày điển hình (trung vị)",
              "Ngày đông (9/10 ngày không vượt)", "Cao nhất trong kỳ"], dong, {4: "0", 5: "0", 6: "0"})
    rong(nc, 16, 22)

    gc = wb.create_sheet("Ghi_chu")
    for t in ["Nguồn: " + ", ".join(files),
              f"Kỳ: {d.vao.min():%d/%m/%Y} - {d.vao.max():%d/%m/%Y}",
              "TC = số khách. TC/bill = tổng số khách / số bill. Bill mang về, GRAB, Shopee không tính (trừ cột TC tất cả).",
              "Số bàn suy từ mã bàn trên bill: bàn không có khách nào sẽ không xuất hiện; số ghế mỗi bàn chưa có.",
              "Cuối tuần = Thứ 7, Chủ nhật. Ngày lễ (vd 01/01) chưa tách riêng.",
              "Bàn cùng lúc tính theo Giờ vào - Close hour; Close hour là giờ đóng bill, có thể trễ hơn giờ khách rời bàn.",
              "Đỉnh của từng nhóm bàn không xảy ra cùng một lúc nên cộng 4 nhóm sẽ lớn hơn dòng 'Tất cả'."] + \
            [f"Đã loại bill nghi gõ nhầm số khách: {r.Bill} ({r['Mã chi nhánh']}, {r['Ngày']}): {r['Số khách']} khách"
       for _, r in loi.iterrows()]:
        gc.append([t])

    raw = wb.create_sheet("DuLieu")
    bang(raw, ["Mã POS", "Bill", "Ngày", "Giờ vào", "Close hour", "Số khách", "Phút", "Khu vực", "Bàn"],
         d[["Mã chi nhánh", "Bill", "Ngày", "Giờ vào", "Close hour", "Số khách", "Phut", "Khu vực", "Bàn"]].values.tolist(), {7: "0"})
    rong(raw, 16)
    for ws in wb:
        ws.freeze_panes = "A2"
    wb.save("BaoCao_TC_Bill.xlsx")

    assert d.groupby("Mã chi nhánh")["Số khách"].sum().sum() == d["Số khách"].sum()
    return d


if __name__ == "__main__":
    t = pd.DataFrame({"Bàn": ["a", "a", "b", "c"], "vao": [1, 2, 2, 5], "ra": [3, 4, 3, 6]})
    assert dinh(t) == 2  # 2 bill tách của bàn a chỉ tính 1 bàn
    main(sys.argv[1:] or sorted(glob.glob("KAS_T*.xlsx")))
