# -*- coding: utf-8 -*-
"""Dự toán nhanh theo ngày x POS, TK 131 và TK 511. Cách dùng: xem README.md.
131 = số tham chiếu x (1 + % tăng); 511 = 131 / (1 + %VAT) / (1 - %521) theo 28 ngày bán gần nhất."""
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent


def doc_so(path):
    """Đọc Sổ chi tiết bán hàng MISA (dòng tiêu đề nằm trong 15 dòng đầu)."""
    raw = pd.read_excel(path, header=None, nrows=15)
    hdr = next((i for i, r in raw.iterrows() if "Ngày hạch toán" in r.values), None)
    if hdr is None:
        sys.exit(f"{path.name}: không thấy cột 'Ngày hạch toán' - đây có phải Sổ chi tiết bán hàng?")
    df = pd.read_excel(path, header=hdr)
    df.columns = [str(c).strip() for c in df.columns]
    df["Ngày"] = pd.to_datetime(df["Ngày hạch toán"], errors="coerce")
    df = df[df["Ngày"].notna()].copy()   # bỏ dòng "Tổng cộng"
    so = lambda c: pd.to_numeric(df[c], errors="coerce").fillna(0)
    df["Doanh số bán"], df["Thuế GTGT"], df["PT131"] = so("Doanh số bán"), so("Thuế GTGT"), so("Tổng thanh toán")
    df["TR"] = df["Doanh số bán"] - so("Chiết khấu") - so("Giá trị trả lại") - so("Giá trị giảm giá")
    df["POS"] = df["Mã đơn vị kinh doanh"].fillna("KHÁC").astype(str)
    df["TenPOS"] = df["Tên đơn vị kinh doanh"].fillna(df["POS"]).astype(str)
    return df


def _pct(v):
    """10, '10%', 0.1 -> 0.10 ; trống -> None"""
    if v is None or str(v).strip() == "":
        return None
    if isinstance(v, str):
        return float(v.replace("%", "").replace(",", ".")) / 100
    return v / 100 if abs(v) > 1.5 else float(v)


def doc_cac_so():
    parts = []
    for f in HERE.glob("So_chi_tiet_ban_hang*.xlsx"):
        if f.name.startswith("~$"):
            continue
        d = doc_so(f)
        print(f"  Đọc {f.name}: {d['Ngày'].min():%d/%m/%Y} - {d['Ngày'].max():%d/%m/%Y}")
        d["_max"], d["_file"] = d["Ngày"].max(), str(f)
        parts.append(d)
    if not parts:
        sys.exit(f"Không thấy sổ So_chi_tiet_ban_hang*.xlsx trong {HERE}")
    # 1 ngày có ở nhiều file -> chỉ lấy file xuất mới nhất
    a = pd.concat(parts, ignore_index=True).sort_values(["_max", "_file"], kind="stable")
    return a[a["_file"] == a.groupby("Ngày")["_file"].transform("last")]


def doc_bang(ws, cot_dau):
    """Hàng 4 là tiêu đề (mã POS từ cột cot_dau), dữ liệu từ hàng 5."""
    poss = [c.value for c in ws[4][cot_dau:] if c.value]
    rows = {}
    for r in ws.iter_rows(min_row=5, values_only=True):
        if r[0] is None:
            continue
        ngay = pd.to_datetime(r[0], dayfirst=True).normalize()
        rows[ngay] = (r[1:cot_dau], dict(zip(poss, r[cot_dau:])))
    return poss, rows


def main():
    wb = load_workbook(HERE / "ThamSo.xlsx", data_only=True)
    poss, tham_so = doc_bang(wb["ThamSo"], 2)
    _, nhap_tay = doc_bang(wb["SoThamChieu"], 1)
    if not tham_so:
        sys.exit("Sheet ThamSo chưa có ngày dự toán")

    so = doc_cac_so()
    truoc = so[so["Ngày"] < min(tham_so)]
    if truoc.empty:
        sys.exit("Sổ không có ngày nào trước ngày dự toán")
    ngay_pos = lambda d, c: d.pivot_table(index="Ngày", columns="POS", values=c, aggfunc="sum").reindex(columns=poss)
    thuc = ngay_pos(so, "PT131")
    hist = ngay_pos(truoc, "PT131")
    tong = hist.sum(axis=1)
    trung_vi = tong.groupby(tong.index.dayofweek).transform("median")
    hist = hist[tong <= 1.4 * trung_vi]   # bỏ ngày sự kiện
    gan = truoc[truoc["Ngày"] > truoc["Ngày"].max() - pd.Timedelta(days=28)]
    g = gan.groupby("POS")[["Doanh số bán", "TR", "Thuế GTGT"]].sum().reindex(poss)
    ck = (1 - g["TR"] / g["Doanh số bán"]).fillna(1 - g["TR"].sum() / g["Doanh số bán"].sum())
    vat = (g["Thuế GTGT"] / g["TR"]).fillna(g["Thuế GTGT"].sum() / g["TR"].sum())
    ten = so.groupby("POS")["TenPOS"].first()

    f131, nguon = {}, {}
    for ngay, ((ref,), pct) in sorted(tham_so.items()):
        ref = pd.to_datetime(ref, dayfirst=True) if ref else ngay - pd.DateOffset(years=1)
        nen = hist[hist.index.dayofweek == ngay.dayofweek].tail(4).mean()
        he = pd.Series({p: 1 + (_pct(pct.get(p)) or 0) for p in poss})
        goc, src = {}, {}
        for p in poss:
            tay = nhap_tay.get(ngay, ((), {}))[1].get(p)
            if tay not in (None, ""):
                goc[p], src[p] = float(tay), "Nhập tay"
            elif ref in thuc.index and pd.notna(thuc.at[ref, p]):
                goc[p], src[p] = thuc.at[ref, p], f"Sổ {ref:%d/%m/%Y}"
        co = list(goc)
        if len(co) < len(poss):   # POS không có số tham chiếu: TB cùng thứ x mức lễ của các POS có số
            muc = sum(goc[p] * he[p] for p in co) / nen[co].sum() if co else 1.0
            for p in poss:
                if p not in goc:
                    goc[p] = 0 if pd.isna(nen[p]) else nen[p] * muc
                    src[p] = f"Ước: TB cùng thứ x {muc:.2f}"
        f131[ngay] = (pd.Series(goc)[poss] * he).round()
        nguon[ngay] = src

    t131 = pd.DataFrame(f131).T[poss]
    vat = pd.DataFrame([vat] * len(t131), index=t131.index)
    vat.loc[vat.index >= "2027-01-01"] = 0.10   # hết giảm 2% từ 01/01/2027
    tr = t131 / (1 + vat)
    t511 = (tr / (1 - ck)).round()
    t521 = (t511 - tr).round()
    assert ((t511 - t521 + tr * vat - t131).abs() < 2).all().all(), "131 phải = 511 - 521 + VAT"

    out = Workbook()
    out.remove(out.active)
    for ten_sheet, bang in (("TK131", t131), ("TK511", t511), ("TK521", t521), ("Nguon", pd.DataFrame(nguon).T[poss])):
        ws = out.create_sheet(ten_sheet)
        so_hoc = ten_sheet != "Nguon"
        n = len(poss)
        ws.append([f"Dự toán {ten_sheet} từ {bang.index[0]:%d/%m/%Y} đến {bang.index[-1]:%d/%m/%Y}"])
        ws.append(["POS", *poss, "Tổng" if so_hoc else None])
        ws.append([None, *[ten.get(p, p) for p in poss]])
        for i, (ngay, r) in enumerate(bang.iterrows(), 4):
            ws.append([ngay.to_pydatetime(), *r.tolist(),
                       f"=SUM(B{i}:{get_column_letter(n + 1)}{i})" if so_hoc else None])
            ws.cell(i, 1).number_format = "dd/mm/yyyy"
        if so_hoc:
            cuoi = 3 + len(bang)
            ws.append(["Tổng", *[f"=SUM({c}4:{c}{cuoi})" for c in map(get_column_letter, range(2, n + 3))]])
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if c.row <= 3:
                    c.fill = PatternFill("solid", fgColor="EDEDED")
                    c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
                if c.row > 3 and c.column > 1:
                    c.number_format = "#,##0"
                if c.row == 2 or c.column in (1, n + 2) or (so_hoc and c.row == ws.max_row):
                    c.font = Font(bold=True)
        ws["A1"].font = Font(bold=True, size=13)
        ws.row_dimensions[3].height = 45
        for i in range(1, n + 3):
            ws.column_dimensions[get_column_letter(i)].width = 16 if so_hoc else 30
    out.save(HERE / "BaoCao_DuToan_Nhanh.xlsx")
    print(f"Tổng 131: {t131.values.sum():,.0f} | Tổng 511: {t511.values.sum():,.0f}")
    print("Đã ghi BaoCao_DuToan_Nhanh.xlsx")


if __name__ == "__main__":
    main()
