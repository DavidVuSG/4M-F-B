"""Phân nhóm bill và khách theo loại bàn, theo POS / tháng / khu vực.
Chạy: python phan_tich_tc_bill.py [file.xlsx ...]  (mặc định KAS_T*.xlsx, cần cột "Khu vực", "Bàn")
"""
import glob, sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

NGOAI_BAN = ["mang về", "grab", "shopee"]  # khu vực không chiếm bàn
KHACH_TOI_DA = 200  # trên mức này coi là gõ nhầm (tiệc lớn nhất có thật: 105 khách)
# loại bàn suy từ số khách trên bill
NHOM = [("Bàn đơn (1 khách)", 1, 1), ("Bàn đôi (2 khách)", 2, 2), ("Bàn gia đình 4-6 (3-6 khách)", 3, 6),
        ("Bàn 8 (7-8 khách)", 7, 8), ("Bàn 10 (9-10 khách)", 9, 10), ("Ghép bàn (trên 10 khách)", 11, KHACH_TOI_DA)]
TEN_NHOM = [n for n, *_ in NHOM]


def doc(files):
    d = pd.concat((pd.read_excel(f, header=3) for f in files), ignore_index=True)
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


def dinh(bills):
    """bills = (bàn, vào, ra) đã sắp xếp. Số bàn có khách cùng lúc nhiều nhất; bill tách trên một bàn tính 1 bàn."""
    gop = []
    for ban, vao, ra in bills:
        if gop and gop[-1][0] == ban and vao < gop[-1][2]:
            gop[-1][2] = max(gop[-1][2], ra)
        else:
            gop.append([ban, vao, ra])
    n = m = 0
    for _, k in sorted([(v, 1) for _, v, _ in gop] + [(r, -1) for _, _, r in gop]):
        n += k
        m = max(m, n)
    return m


def dinh_ngay(d):
    """Đỉnh bàn từng ngày theo POS, loại ngày, nhóm khách; ngày không có nhóm đó tính 0."""
    out = []
    for (p, l, ngay, thang), g in d.groupby(["Mã chi nhánh", "Loai", "Ngày", "Thang"]):
        rows = sorted(zip(g["Bàn"], g.vao, g.ra, g["Số khách"]))
        for ten, a, b in NHOM + [("Tất cả", 1, 9999)]:
            out.append((p, l, ngay, thang, ten, dinh([r[:3] for r in rows if a <= r[3] <= b])))
    return pd.DataFrame(out, columns=["pos", "loai", "ngay", "thang", "nhom", "ban"])


def bang(ws, tieu_de, dau, dong, fmt):
    """Một bảng có tiêu đề; fmt là định dạng cho mọi ô số."""
    ws.append([tieu_de])
    ws.cell(ws.max_row, 1).font = Font(bold=True, size=13)
    ws.append(dau)
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in dong:
        ws.append(r)
        for c in ws[ws.max_row]:
            if isinstance(c.value, (int, float)):
                c.number_format = fmt
        if r[0] in ("Tổng", "Toàn hệ thống"):
            for c in ws[ws.max_row]:
                c.font = Font(bold=True)
    ws.append([])


def bon_bang(ws, d, khoa, dau):
    """Số bill, % bill, số khách, % khách theo loại bàn; khoa = cột nhóm dòng (POS, hoặc POS + khu vực)."""
    g = d.groupby(khoa + ["Nhom"], observed=False)["Số khách"]
    dong_khoa = d[khoa].drop_duplicates().sort_values(khoa).values.tolist()
    for ten, so in (("bill", g.size()), ("khách", g.sum())):
        so = so.unstack("Nhom", fill_value=0).reindex(columns=TEN_NHOM, fill_value=0)
        dong = [k + [int(x) for x in so.loc[tuple(k) if len(k) > 1 else k[0]]] for k in dong_khoa]
        dong.append(["Tổng"] + [""] * (len(khoa) - 1) + [int(x) for x in so.sum()])
        dong = [r + [sum(r[len(khoa):])] for r in dong]
        assert dong[-1][-1] == (len(d) if ten == "bill" else d["Số khách"].sum())
        bang(ws, f"Số {ten} theo loại bàn", dau + TEN_NHOM + ["Cộng"], dong, "#,##0")
        bang(ws, f"% {ten} theo loại bàn", dau + TEN_NHOM + ["Cộng"],
             [r[:len(khoa)] + [x / r[-1] for x in r[len(khoa):]] for r in dong], "0.0%")


def rong(ws, a=34, khac=15, cot=12):
    ws.column_dimensions["A"].width = a
    for i in range(1, cot):
        ws.column_dimensions[chr(65 + i)].width = khac


def main(files):
    tat_ca = doc(files)
    loi = tat_ca[tat_ca["Số khách"] > KHACH_TOI_DA]
    # bill 0 khách không xếp được vào loại bàn nào
    d = tat_ca[~tat_ca["Khu vực"].str.lower().isin(NGOAI_BAN) & tat_ca["Số khách"].between(1, KHACH_TOI_DA)].copy()
    d["Nhom"] = pd.cut(d["Số khách"], [0] + [b for *_, b in NHOM], labels=TEN_NHOM)
    d["POS"] = d["Tên chi nhánh"].str.replace("POS ", "").str.strip(" .").str.title()
    wb = Workbook()

    ws = wb.active
    ws.title = "Ca_nam"
    bon_bang(ws, d, ["POS"], ["POS"])
    rong(ws, 30)

    for t in sorted(d.Thang.unique(), key=lambda t: (t[3:], t[:2])):
        ws = wb.create_sheet(f"T{t[:2]}-{t[3:]}")
        bon_bang(ws, d[d.Thang == t], ["POS"], ["POS"])
        rong(ws, 30)

    ws = wb.create_sheet("Khu_vuc")
    bon_bang(ws, d, ["POS", "Khu vực"], ["POS", "Khu vực"])
    rong(ws, 28, cot=13)

    ws = wb.create_sheet("So_ban_can")
    dn = dinh_ngay(d)
    ten = d.drop_duplicates("Mã chi nhánh").set_index("Mã chi nhánh")["POS"]
    for loai in ["Cuối tuần", "Ngày thường"]:
        for tieu_de, ham in (("9/10 ngày không vượt", lambda x: x.quantile(0.9)), ("ngày cao nhất năm", max)):
            so = dn[dn.loai == loai].groupby(["pos", "nhom"]).ban.agg(ham).unstack()
            bang(ws, f"Số bàn có khách cùng lúc - {loai.lower()}, {tieu_de}", ["POS"] + TEN_NHOM + ["Cả quán"],
                 [[ten[p]] + [round(float(so.loc[p, n])) for n in TEN_NHOM + ["Tất cả"]] for p in so.index], "0")
    rong(ws, 30)

    ws = wb.create_sheet("Ghi_chu")
    for t in ["Nguồn: " + ", ".join(files),
              f"Kỳ: theo ngày đóng bill {min(d.Thang, key=lambda t: (t[3:], t[:2]))} - {max(d.Thang, key=lambda t: (t[3:], t[:2]))}",
              "Loại bàn suy từ số khách trên bill, không phải bàn thực tế khách ngồi.",
              "Không tính bill mang về, GRAB, Shopee và bill 0 khách.",
              "Sheet So_ban_can: đỉnh của từng loại bàn không xảy ra cùng một lúc nên cộng lại sẽ lớn hơn cột 'Cả quán'."] + \
            [f"Đã loại bill nghi gõ nhầm số khách: {r.Bill} ({r['Mã chi nhánh']}, {r['Ngày']}): {r['Số khách']} khách, {r['Số tiền']:,.0f}đ"
             for _, r in loi.iterrows()]:
        ws.append([t])

    raw = wb.create_sheet("DuLieu")
    cot = ["POS", "Bill", "Thang", "Ngày", "Giờ vào", "Close hour", "Khu vực", "Bàn", "Số khách", "Nhom"]
    raw.append(cot[:2] + ["Tháng"] + cot[3:-1] + ["Loại bàn"])
    for r in d[cot].values.tolist():
        raw.append(r)
    rong(raw, 24)
    for ws in wb:
        ws.freeze_panes = "B1"
        ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    raw.freeze_panes = "A2"
    raw.auto_filter.ref = raw.dimensions
    wb.save("BaoCao_TC_Bill.xlsx")
    return d


if __name__ == "__main__":
    assert dinh([("a", 1, 3), ("a", 2, 4), ("b", 2, 3), ("c", 5, 6)]) == 2  # 2 bill tách của bàn a là 1 bàn
    d = main(sys.argv[1:] or sorted(glob.glob("KAS_T*.xlsx")))
    g = d.groupby("Nhom", observed=False)["Số khách"]
    print(len(d), d["Số khách"].sum(), d.Bill.nunique())
    print(pd.DataFrame({"bill": g.size(), "pb": g.size() / len(d), "khach": g.sum(), "pk": g.sum() / d["Số khách"].sum()}).to_string())
    x = pd.crosstab(d.POS, d.Nhom, normalize="index")
    print((x * 100).round(1).to_string())
