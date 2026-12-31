"""TC/bill (số khách trên một bill) và nhu cầu bàn giờ cao điểm theo POS.
Chạy: python phan_tich_tc_bill.py [file RevenueDetailByPaymentMethodR...xlsx ...]
"""
import glob, sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

NHOM = [("1-2 khách", 1, 2), ("3-4 khách", 3, 4), ("5-6 khách", 5, 6), ("Từ 7 khách", 7, 9999)]


def doc(files):
    d = pd.concat(pd.read_excel(f, header=3) for f in files)
    d = d[d["Bill"].notna()].drop_duplicates(["Mã chi nhánh", "Bill", "Ngày"]).copy()
    # bill qua nửa đêm: "Giờ vào" ghi kèm ngày ("23:15:18 05/01/2026"), cột "Ngày" là ngày đóng bill
    gio = d["Giờ vào"].str.split(n=1, expand=True).reindex(columns=[0, 1])
    d["vao"] = pd.to_datetime(gio[1].fillna(d["Ngày"]) + " " + gio[0], format="%d/%m/%Y %H:%M:%S")
    d["ra"] = pd.to_datetime(d["Ngày"] + " " + d["Close hour"], format="%d/%m/%Y %H:%M:%S")
    d.loc[d.ra < d.vao, "ra"] += pd.Timedelta(days=1)
    d["Ngày"] = d.vao.dt.strftime("%d/%m/%Y")  # ngày khách vào
    d["Thang"] = d.vao.dt.strftime("%m/%Y")
    d["Gio"] = d.vao.dt.hour
    d["Loai"] = d.vao.dt.dayofweek.map(lambda x: "Cuối tuần" if x >= 5 else "Ngày thường")
    d["Phut"] = (d.ra - d.vao).dt.total_seconds() / 60
    return d


def dinh(g):
    """Số bill (bàn) mở cùng lúc nhiều nhất. Trả bàn trước, nhận bàn sau nếu trùng giây."""
    ev = sorted([(t, 1) for t in g.vao] + [(t, -1) for t in g.ra])
    n = m = 0
    for _, k in ev:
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
    d = doc(files)
    ten = d.groupby("Mã chi nhánh")["Tên chi nhánh"].first()
    pos = list(ten.index)
    n = len(d) + 1
    wb = Workbook()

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
    bang(tq, ["Mã POS", "Tên", "Số bill", "Số khách (TC)", "TC/bill"] + [f"% bill {t}" for t, *_ in NHOM],
         dong, {5: "0.00", 6: "0.0%", 7: "0.0%", 8: "0.0%", 9: "0.0%", 3: "#,##0", 4: "#,##0"})
    rong(tq, 16)
    tq.column_dimensions["B"].width = 34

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
              "TC = số khách. TC/bill = tổng số khách / số bill (mỗi bill coi là 1 bàn).",
              "Cuối tuần = Thứ 7, Chủ nhật. Ngày lễ (vd 01/01) chưa tách riêng.",
              "Bàn cùng lúc tính theo Giờ vào - Close hour; Close hour là giờ đóng bill, có thể trễ hơn giờ khách rời bàn.",
              "Đỉnh của từng nhóm bàn không xảy ra cùng một lúc nên cộng 4 nhóm sẽ lớn hơn dòng 'Tất cả'."]:
        gc.append([t])

    raw = wb.create_sheet("DuLieu")
    bang(raw, ["Mã POS", "Bill", "Ngày", "Giờ vào", "Close hour", "Số khách", "Phút"],
         d[["Mã chi nhánh", "Bill", "Ngày", "Giờ vào", "Close hour", "Số khách", "Phut"]].values.tolist(), {7: "0"})
    rong(raw, 16)
    for ws in wb:
        ws.freeze_panes = "A2"
    wb.save("BaoCao_TC_Bill.xlsx")

    assert d.groupby("Mã chi nhánh")["Số khách"].sum().sum() == d["Số khách"].sum()
    return d


if __name__ == "__main__":
    t = pd.DataFrame({"vao": [1, 2, 3], "ra": [3, 4, 5]})
    assert dinh(t) == 2
    d = main(sys.argv[1:] or sorted(glob.glob("RevenueDetailByPaymentMethodR*.xlsx")))
    print(d.Phut.describe())
    s = d.groupby("Mã chi nhánh")["Số khách"]
    print(pd.DataFrame({"bill": s.size(), "khach": s.sum(), "tcb": s.mean(),
                        **{n: s.apply(lambda x: x.between(a, b).mean()) for n, a, b in NHOM}}).round(3).to_string())
    print("all", d["Số khách"].mean(), {n: d["Số khách"].between(a, b).mean() for n, a, b in NHOM})
    for (p, l), v in d.groupby(["Mã chi nhánh", "Loai"]):
        print(p, l, [(a, round(c)) for a, _, c, _ in nhu_cau_ban(v)])
    print(d.groupby(["Loai"])["Số khách"].mean(), d.groupby("Gio").size())
