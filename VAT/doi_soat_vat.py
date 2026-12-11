# -*- coding: utf-8 -*-
"""
Đối chiếu hóa đơn bán ra + lập Bảng kê + Phụ lục giảm thuế GTGT (NQ 204/2025/QH15).

Đầu vào (cùng thư mục với script):
  - SoCQT.xlsx   : Danh sách hóa đơn máy tính tiền tải từ cổng Cục Thuế
  - Invoice.xlsx : Danh sách hóa đơn xuất từ hệ thống HĐĐT
  - BangKe.xlsx  : Bảng kê hóa đơn bán ra (chi tiết mặt hàng) từ phần mềm kế toán

Đầu ra:
  - KetQua_VAT_T<MM>.<YYYY>.xlsx

Nguyên tắc:
  * Số liệu tiền của từng hóa đơn lấy theo CQT (nguồn pháp lý).
  * Hóa đơn hợp lệ trong kỳ = trạng thái CQT "Hóa đơn mới" hoặc "Hóa đơn thay thế"
    (loại "Hóa đơn đã bị thay thế").
  * Tách thuế suất 8%/10% theo dòng mặt hàng của BangKe; thuế suất từng dòng xác định
    theo tiền thuế thực tế (Thuế/Doanh số), không theo nhãn, để bắt dòng ghi nhãn sai.
  * Hóa đơn thay thế chưa có trong BangKe: lấy dòng mặt hàng của hóa đơn bị thay thế
    nếu tổng tiền khớp.
  * Chênh lệch làm tròn (vài đồng) dồn vào nhóm thuế suất / mặt hàng lớn nhất để
    tổng khớp đúng số CQT.

Chạy:  python doi_soat_vat.py
"""
import os
import re
import sys
import warnings

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")
D = os.path.dirname(os.path.abspath(__file__))

TOL = 50  # chênh lệch <= 50đ/hóa đơn coi là làm tròn


def load():
    cqt = pd.read_excel(os.path.join(D, "SoCQT.xlsx"), header=5, dtype=str)
    cqt = cqt[cqt["Số hóa đơn"].notna()].copy()
    cqt["key"] = cqt["Ký hiệu hóa đơn"].str.strip() + "-" + cqt["Số hóa đơn"].str.strip()
    for c in ["Tổng tiền chưa thuế", "Tổng tiền thuế", "Tổng tiền chiết khấu thương mại", "Tổng tiền thanh toán"]:
        cqt[c] = pd.to_numeric(cqt[c], errors="coerce").fillna(0)
    cqt["Ngày"] = pd.to_datetime(cqt["Ngày lập"], format="%d/%m/%Y")

    inv = pd.read_excel(os.path.join(D, "Invoice.xlsx"), dtype={"Mã số thuế": str})
    inv = inv.replace("_x0000_", "")
    inv["key"] = inv["Ký hiệu"].astype(str).str.strip() + "-" + inv["Số HĐ"].astype(str).str.strip()

    bk = pd.read_excel(os.path.join(D, "BangKe.xlsx"), header=3,
                       dtype={"Số hóa đơn": str, "Mã số thuế người mua": str})
    title = pd.read_excel(os.path.join(D, "BangKe.xlsx"), header=None, nrows=2).iloc[1, 0]
    bk = bk[bk["Ký hiệu HĐ"].notna()].copy()
    bk["key"] = bk["Ký hiệu HĐ"].str.strip() + "-" + bk["Số hóa đơn"].astype(str).str.strip()
    bk["net"] = pd.to_numeric(bk["Doanh số bán chưa có thuế GTGT"]).fillna(0)
    bk["vat"] = pd.to_numeric(bk["Thuế GTGT"]).fillna(0)
    bk["ts_nhan"] = bk["Thuế suất"].astype(str).str.extract(r"(\d+)")[0].astype(float)
    # thuế suất thực tế theo tiền thuế
    def eff(r):
        if r.net == 0:
            return r.ts_nhan
        d8 = abs(r.vat - r.net * 0.08)
        d10 = abs(r.vat - r.net * 0.10)
        if min(d8, d10) > max(20, abs(r.net) * 0.005):  # không giống cả hai → giữ nhãn
            return r.ts_nhan
        return 8.0 if d8 <= d10 else 10.0
    bk["ts"] = bk.apply(eff, axis=1)
    return cqt, inv, bk, title


def main():
    cqt, inv, bk, title = load()
    # ---------- kiểm tra 3 file cùng kỳ ----------
    def thang(s):
        s = pd.to_datetime(s, errors="coerce").dropna()
        return sorted(s.dt.strftime("%m.%Y").unique())
    ky_cqt = thang(cqt["Ngày"])
    ky_inv = thang(inv["Ngày HĐ"])
    ky_bk = thang(bk["Ngày hóa đơn"])
    if not (ky_cqt == ky_inv == ky_bk) or len(ky_cqt) != 1:
        print("LỖI: 3 file đầu vào không cùng kỳ (tháng.năm theo ngày hóa đơn):")
        print(f"  SoCQT.xlsx   : {', '.join(ky_cqt) or '(trống)'}")
        print(f"  Invoice.xlsx : {', '.join(ky_inv) or '(trống)'}")
        print(f"  BangKe.xlsx  : {', '.join(ky_bk) or '(trống)'}   [{title}]")
        print("→ Tải lại cả 3 file của cùng một tháng rồi chạy lại.")
        return 1
    ky = ky_cqt[0]

    # ---------- map thay thế ----------
    thay_the = {}  # key HĐ thay thế -> key HĐ bị thay thế
    for _, r in inv.iterrows():
        mm = re.search(r"THAY THẾ HĐ\s*(\d+)-(\S+)\s+NGÀY\s+(\S+)", str(r["TT/ĐC"]))
        if mm:
            thay_the[r["key"]] = (f"{mm.group(2)}-{mm.group(1)}", mm.group(3))
    bi_thay = {v[0]: k for k, v in thay_the.items()}
    # chuỗi thay thế không ghi trên Invoice (HĐ thay thế tự nó lại bị thay thế):
    # đoán theo HĐ cùng người mua, cùng số tiền, lập sau, trên CQT
    cq = cqt.set_index("key")
    for k, r in cq[cq["Trạng thái hóa đơn"] == "Hóa đơn đã bị thay thế"].iterrows():
        if k in bi_thay:
            continue
        cand = cq[(cq.index != k) & (cq["Ký hiệu hóa đơn"] == r["Ký hiệu hóa đơn"])
                  & (cq["Tổng tiền chưa thuế"] == r["Tổng tiền chưa thuế"])
                  & (cq["Tổng tiền thuế"] == r["Tổng tiền thuế"]) & (cq["Ngày"] >= r["Ngày"])
                  & (cq["Trạng thái hóa đơn"] != "Hóa đơn mới")
                  & (cq["MST người mua/MST người nhận hàng"].fillna("") == (r["MST người mua/MST người nhận hàng"] or ""))]
        cand = [x for x in cand.index if x not in thay_the]
        if cand:
            bi_thay[k] = cand[0]
            thay_the[cand[0]] = (k, cq.loc[k, "Ngày lập"])

    # ---------- bảng đối chiếu theo hóa đơn ----------
    bkh = bk.groupby("key").agg(bk_net=("net", "sum"), bk_vat=("vat", "sum"),
                                bk_ngay=("Ngày hóa đơn", "first"))
    invh = inv.set_index("key")[["Ngày HĐ", "Thành Tiền Chưa VAT", "Tiền VAT", "TỔNG", "TT/ĐC"]]
    c = cqt.set_index("key")
    keys = list(c.index) + [k for k in invh.index if k not in c.index] + \
        [k for k in bkh.index if k not in c.index and k not in invh.index]
    rows = []
    for k in keys:
        rc = c.loc[k] if k in c.index else None
        ri = invh.loc[k] if k in invh.index else None
        rb = bkh.loc[k] if k in bkh.index else None
        st = rc["Trạng thái hóa đơn"] if rc is not None else "(không có trên CQT)"
        hop_le = st in ("Hóa đơn mới", "Hóa đơn thay thế")
        d = dict(
            key=k, ky_hieu=k.split("-")[0], so=int(k.split("-")[1]),
            ngay=rc["Ngày"] if rc is not None else None,
            mst=(rc["MST người mua/MST người nhận hàng"] if rc is not None else None),
            ten=(rc["Tên người mua/Tên người nhận hàng"] if rc is not None else None),
            trang_thai=st,
            cqt_net=rc["Tổng tiền chưa thuế"] if rc is not None else None,
            cqt_vat=rc["Tổng tiền thuế"] if rc is not None else None,
            inv_net=ri["Thành Tiền Chưa VAT"] if ri is not None else None,
            inv_vat=ri["Tiền VAT"] if ri is not None else None,
            bk_net=rb["bk_net"] if rb is not None else None,
            bk_vat=rb["bk_vat"] if rb is not None else None,
            tt_dc=(ri["TT/ĐC"] if ri is not None else "") or "",
        )
        if k in bi_thay:
            d["tt_dc"] = (d["tt_dc"] + f" Bị thay thế bởi HĐ {bi_thay[k]}").strip()
        notes, loai = [], "Khớp"
        if rc is None:
            notes.append("Không có trên CQT"); loai = "Lỗi"
        if ri is None:
            if st == "Hóa đơn đã bị thay thế":
                notes.append("Không có trên Invoice (đã bị thay thế - đúng)")
            else:
                notes.append("Không có trên Invoice"); loai = "Lỗi"
        elif rc is not None and (abs(d["inv_net"] - d["cqt_net"]) > 0.5 or abs(d["inv_vat"] - d["cqt_vat"]) > 0.5):
            notes.append(f"Invoice lệch CQT: tiền hàng {d['inv_net']-d['cqt_net']:,.0f}, thuế {d['inv_vat']-d['cqt_vat']:,.0f}")
            loai = "Lỗi"
        if hop_le and rb is None:
            if d["cqt_net"] == 0 and d["cqt_vat"] == 0:
                notes.append("HĐ giá trị 0 - BangKe không có")
                loai = "Lưu ý" if loai == "Khớp" else loai
            else:
                notes.append("THIẾU trên BangKe"); loai = "Lỗi"
        if not hop_le and rb is not None:
            notes.append("HĐ đã bị thay thế nhưng VẪN có trên BangKe"); loai = "Lỗi"
        if not hop_le and rb is None and st == "Hóa đơn đã bị thay thế" and k not in bi_thay:
            notes.append("Đã bị thay thế nhưng HĐ thay thế KHÔNG có trong kỳ (kiểm tra HĐ thay thế kỳ sau)")
            loai = "Lỗi"
        if rb is not None and rc is not None:
            dn, dv = d["bk_net"] - d["cqt_net"], d["bk_vat"] - d["cqt_vat"]
            if abs(dn) > TOL or abs(dv) > TOL:
                notes.append(f"BangKe lệch CQT: tiền hàng {dn:,.0f}, thuế {dv:,.0f}"); loai = "Lỗi"
            elif abs(dn) > 0.5 or abs(dv) > 0.5:
                notes.append(f"Lệch làm tròn BangKe: {dn:,.0f} / {dv:,.0f}")
                loai = "Làm tròn" if loai == "Khớp" else loai
        if k in thay_the:
            goc, ng = thay_the[k]
            if goc in c.index and d["cqt_net"] == 0 and c.loc[goc, "Tổng tiền chưa thuế"] != 0:
                notes.append(f"HĐ thay thế giá trị 0 cho HĐ {goc} ({c.loc[goc, 'Tổng tiền chưa thuế']:,.0f}đ) "
                             f"→ doanh thu HĐ gốc bị loại khỏi kỳ, kiểm tra lại có đúng là hủy bán hàng không")
                loai = "Lưu ý" if loai in ("Khớp", "Làm tròn") else loai
            if goc not in c.index:
                notes.append(f"Thay thế HĐ {goc} ngày {ng} (kỳ trước) - kiểm tra kỳ trước đã kê khai HĐ gốc chưa")
                loai = "Lưu ý" if loai in ("Khớp", "Làm tròn") else loai
        d["hop_le"] = hop_le
        d["ket_qua"] = loai
        d["ghi_chu"] = "; ".join(notes)
        rows.append(d)
    dc = pd.DataFrame(rows)

    # ---------- dòng mặt hàng cho hóa đơn hợp lệ ----------
    lines = bk.copy()
    lines["key_hd"] = lines["key"]
    extra = []
    for _, r in dc[dc.hop_le].iterrows():
        k = r.key
        if k in bkh.index:
            continue
        goc = thay_the.get(k, (None,))[0]
        if goc and goc in bkh.index and abs(bkh.loc[goc, "bk_net"] - r.cqt_net) <= TOL:
            x = bk[bk.key == goc].copy(); x["key_hd"] = k
            extra.append(x)
            dc.loc[dc.key == k, "ghi_chu"] += f" → dùng dòng mặt hàng của HĐ {goc}"
    valid_keys = set(dc[dc.hop_le].key)
    lines = lines[lines.key_hd.isin(valid_keys)]
    if extra:
        lines = pd.concat([lines, *extra], ignore_index=True)
    lines = lines.reset_index(drop=True)

    # ---------- điều chỉnh làm tròn ở cấp dòng mặt hàng ----------
    # Chênh lệch (CQT - tổng dòng) của từng HĐ dồn vào dòng có doanh số lớn nhất của HĐ
    # → tổng dòng mặt hàng = CQT cho từng hóa đơn, bảng kê và phụ lục không còn lệch.
    lines["dc_net"] = 0.0
    lines["dc_vat"] = 0.0
    cqt_amt = dc[dc.hop_le].set_index("key")[["cqt_net", "cqt_vat"]]
    sums = lines.groupby("key_hd")[["net", "vat"]].sum()
    idx_max = lines.loc[lines.groupby("key_hd")["net"].idxmax()].set_index("key_hd")
    for k, s in sums.iterrows():
        dn = cqt_amt.loc[k, "cqt_net"] - s["net"]
        dv = cqt_amt.loc[k, "cqt_vat"] - s["vat"]
        if dn == 0 and dv == 0:
            continue
        i = lines.index[(lines.key_hd == k) & (lines.net == idx_max.loc[k, "net"])][0]
        lines.loc[i, "dc_net"] = dn
        lines.loc[i, "dc_vat"] = dv
    lines["net0"], lines["vat0"] = lines["net"], lines["vat"]
    lines["net"] = lines["net"] + lines["dc_net"]
    lines["vat"] = lines["vat"] + lines["dc_vat"]
    adj = lines.groupby("key_hd")[["dc_net", "dc_vat"]].sum()
    dc["dc_net"] = dc.key.map(adj["dc_net"]).fillna(0)
    dc["dc_vat"] = dc.key.map(adj["dc_vat"]).fillna(0)

    # ---------- bảng kê theo hóa đơn x thuế suất ----------
    by = lines.groupby(["key_hd", "ts"]).agg(net=("net", "sum"), vat=("vat", "sum")).reset_index()
    bkrows = []
    for _, r in dc[dc.hop_le].sort_values(["ky_hieu", "so"]).iterrows():
        g = by[by.key_hd == r.key].set_index("ts")
        if len(g):
            parts = {ts: [g.loc[ts, "net"], g.loc[ts, "vat"]] for ts in g.index}
            assert abs(sum(p[0] for p in parts.values()) - r.cqt_net) < 0.5, r.key
            assert abs(sum(p[1] for p in parts.values()) - r.cqt_vat) < 0.5, r.key
        else:
            # HĐ không có dòng mặt hàng trên BangKe: lấy số CQT, thuế suất suy từ tỷ lệ thuế/tiền hàng
            ts = 10.0 if r.cqt_net and abs(r.cqt_vat - r.cqt_net * 0.10) < abs(r.cqt_vat - r.cqt_net * 0.08) else 8.0
            parts = {ts: [r.cqt_net, r.cqt_vat]}
        for ts in sorted(parts):
            bkrows.append(dict(key=r.key, ky_hieu=r.ky_hieu, so=r.so, ngay=r.ngay, ten=r.ten, mst=r.mst,
                               ts=ts, net=parts[ts][0], vat=parts[ts][1], trang_thai=r.trang_thai,
                               ghi_chu=r.tt_dc))
    bkb = pd.DataFrame(bkrows)
    tong8 = bkb[bkb.ts == 8][["net", "vat"]].sum()
    tong10 = bkb[bkb.ts == 10][["net", "vat"]].sum()

    # ---------- phụ lục giảm thuế: mục II ----------
    l8 = lines[(lines.ts == 8) & (lines.net != 0)]
    pl = l8.groupby("Mặt hàng").agg(net=("net", "sum")).reset_index()
    pl = pl[pl.net != 0].sort_values("Mặt hàng", key=lambda s: s.str.upper()).reset_index(drop=True)
    resid = tong8["net"] - pl.net.sum()
    if abs(resid) >= 0.5:
        # phần 8% của các HĐ thiếu chi tiết mặt hàng trên BangKe → dòng riêng để người dùng xử lý
        pl = pd.concat([pl, pd.DataFrame([{"Mặt hàng": "(HĐ THIẾU CHI TIẾT MẶT HÀNG TRÊN BANGKE - xem TongHop)",
                                            "net": resid}])], ignore_index=True)
        print(f"  CẢNH BÁO: {resid:,.0f}đ doanh thu 8% thuộc HĐ không có chi tiết mặt hàng trên BangKe")
    pl["ts_qd"] = 10
    pl["ts_giam"] = 8
    pl["giam"] = (pl.net * 0.02).round().astype("int64")

    # dòng ghi nhãn thuế suất khác thuế thực tế
    sai_ts = bk[(bk.ts != bk.ts_nhan) & bk.key.isin(valid_keys)]

    # ---------- xuất Excel ----------
    out = os.path.join(D, f"KetQua_VAT_T{ky}.xlsx")
    write_excel(out, ky, cqt, inv, bk, dc, bkb, pl, sai_ts, tong8, tong10, resid, lines)
    print("Đã tạo:", out)
    print(f"  Bảng kê: {bkb.key.nunique()} HĐ | Doanh thu chưa thuế {bkb.net.sum():,.0f} | Thuế {bkb.vat.sum():,.0f}")
    print(f"  Phụ lục II: {len(pl)} mặt hàng | Giá trị {pl.net.sum():,.0f} | Thuế được giảm {pl.giam.sum():,.0f}")
    print(f"  Đối chiếu: {dc.ket_qua.value_counts().to_dict()}")


# ======================= ghi Excel =======================
THIN = Side(style="thin", color="999999")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HFILL = PatternFill("solid", fgColor="D9E1F2")
RED = PatternFill("solid", fgColor="F8CBAD")
YEL = PatternFill("solid", fgColor="FFF2CC")
B = Font(bold=True)
NUM = "#,##0;(#,##0);-"


def hdr(ws, row, cols, widths=None):
    for i, t in enumerate(cols, 1):
        c = ws.cell(row, i, t)
        c.font = B; c.fill = HFILL; c.border = BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[row].height = 45


def put(ws, row, vals, fmt=None, bold=False, fill=None):
    for i, v in enumerate(vals, 1):
        if isinstance(v, float) and pd.isna(v):
            v = None
        if isinstance(v, pd.Timestamp):
            v = v.to_pydatetime()
        c = ws.cell(row, i, v)
        c.border = BOX
        if fmt and i in fmt:
            c.number_format = fmt[i]
        if bold:
            c.font = B
        if fill:
            c.fill = fill


def write_excel(out, ky, cqt, inv, bk, dc, bkb, pl, sai_ts, tong8, tong10, resid, lines):
    wb = Workbook()
    adjs = lines.groupby("key_hd")[["net", "vat"]].sum()
    dc = dc.copy()
    dc["bk2_net"] = dc.key.map(adjs["net"])
    dc["bk2_vat"] = dc.key.map(adjs["vat"])
    thang, nam = ky.split(".")

    # ---- 1. Tổng hợp
    ws = wb.active; ws.title = "TongHop"
    ws["A1"] = f"ĐỐI CHIẾU HÓA ĐƠN BÁN RA - THÁNG {thang}/{nam}"; ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "CÔNG TY TNHH 4M F&B - MST 0317806688"
    r = 4
    hdr(ws, r, ["Nguồn", "Số HĐ", "Tiền hàng chưa thuế", "Thuế GTGT", "Ghi chú"], [48, 10, 20, 18, 70])
    hl = dc[dc.hop_le]
    data = [
        ("CQT - tất cả hóa đơn", len(cqt), cqt["Tổng tiền chưa thuế"].sum(), cqt["Tổng tiền thuế"].sum(), ""),
    ]
    for st, g in cqt.groupby("Trạng thái hóa đơn"):
        data.append((f"   CQT - {st}", len(g), g["Tổng tiền chưa thuế"].sum(), g["Tổng tiền thuế"].sum(), ""))
    data += [
        ("CQT - hóa đơn hợp lệ (mới + thay thế)", len(hl), hl.cqt_net.sum(), hl.cqt_vat.sum(), "→ Số phải kê khai"),
        ("Invoice (hệ thống HĐĐT)", len(inv), inv["Thành Tiền Chưa VAT"].sum(), inv["Tiền VAT"].sum(),
         "Gồm cả HĐ gốc đã bị thay thế mà HĐ thay thế chưa phát sinh trong kỳ"),
        ("BangKe (phần mềm kế toán)", bk.key.nunique(), bk.net.sum(), bk.vat.sum(), ""),
        ("Chênh lệch BangKe - CQT hợp lệ", "", bk.net.sum() - hl.cqt_net.sum(), bk.vat.sum() - hl.cqt_vat.sum(),
         "Lệch do làm tròn khi phân bổ chiết khấu xuống từng dòng + HĐ thay thế ghi sai"),
        ("Điều chỉnh làm tròn (dồn vào dòng lớn nhất từng HĐ)", int(((dc.dc_net != 0) | (dc.dc_vat != 0)).sum()), dc.dc_net.sum(), dc.dc_vat.sum(),
         "Chi tiết từng dòng ở sheet BangKe_ChiTiet_DaDC (cột Điều chỉnh)"),
        ("BangKe SAU ĐIỀU CHỈNH", int(dc.bk2_net.notna().sum()), lines.net.sum(), lines.vat.sum(), ""),
        ("Chênh lệch BangKe sau điều chỉnh - CQT hợp lệ", "", lines.net.sum() - hl.cqt_net.sum(),
         lines.vat.sum() - hl.cqt_vat.sum(), "Phải = 0"),
    ]
    for d in data:
        r += 1; put(ws, r, d, {3: NUM, 4: NUM})
    r += 2
    ws.cell(r, 1, "SỐ LIỆU KÊ KHAI ĐỀ XUẤT (tờ khai 01/GTGT)").font = B
    r += 1; hdr(ws, r, ["Chỉ tiêu", "", "Giá trị HHDV chưa thuế", "Thuế GTGT", "Ghi chú"])
    for d in [
        ("[32]/[33] HHDV bán ra chịu thuế 10% (gồm phần áp dụng 8%)", "", bkb.net.sum(), bkb.vat.sum(),
         "Theo mẫu tháng 04/2026: phần giảm còn 8% vẫn khai ở chỉ tiêu 10%"),
        ("   trong đó: áp dụng thuế suất 8% (NQ 204)", "", tong8["net"], tong8["vat"], ""),
        ("   trong đó: thuế suất 10% (không được giảm)", "", tong10["net"], tong10["vat"],
         "Bia, soju, nước ngọt có đường... (thuộc diện chịu TTĐB)"),
        ("Phụ lục NQ 204 - mục II: thuế GTGT bán ra được giảm [08]", "", pl.net.sum(), pl.giam.sum(), ""),
    ]:
        r += 1; put(ws, r, d, {3: NUM, 4: NUM})
    r += 2
    ws.cell(r, 1, "CÁC VẤN ĐỀ CẦN XỬ LÝ").font = B
    r += 1; hdr(ws, r, ["Hóa đơn", "Kết quả", "Tiền hàng", "Thuế", "Nội dung"])
    for _, x in dc[dc.ket_qua.isin(["Lỗi", "Lưu ý"])].iterrows():
        r += 1
        put(ws, r, (x.key, x.ket_qua, x.cqt_net, x.cqt_vat, x.ghi_chu), {3: NUM, 4: NUM},
            fill=RED if x.ket_qua == "Lỗi" else YEL)
    for _, x in sai_ts.iterrows():
        r += 1
        put(ws, r, (x.key, "Lưu ý", x.net, x.vat,
                    f"Dòng '{x['Mặt hàng']}' ghi thuế suất {x.ts_nhan:.0f}% nhưng tiền thuế tương ứng {x.ts:.0f}% "
                    f"→ bảng kê/phụ lục tính theo {x.ts:.0f}%"), {3: NUM, 4: NUM}, fill=YEL)
    for row in ws.iter_rows(min_row=5):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    # ---- 2. Đối chiếu chi tiết
    ws = wb.create_sheet("DoiChieu")
    cols = ["Ký hiệu", "Số HĐ", "Ngày", "MST người mua", "Tên người mua", "Trạng thái CQT",
            "CQT - Tiền hàng", "CQT - Thuế", "Invoice - Tiền hàng", "Invoice - Thuế",
            "BangKe gốc - Tiền hàng", "BangKe gốc - Thuế", "Lệch BK gốc-CQT tiền hàng", "Lệch BK gốc-CQT thuế",
            "Điều chỉnh tiền hàng", "Điều chỉnh thuế", "BK sau ĐC - Tiền hàng", "BK sau ĐC - Thuế",
            "Lệch sau ĐC tiền hàng", "Lệch sau ĐC thuế",
            "Thay thế / điều chỉnh", "Kết quả", "Ghi chú"]
    W = [9, 8, 11, 15, 35, 20, 14, 12, 14, 12, 14, 12, 11, 11, 11, 11, 14, 12, 11, 11, 40, 10, 60]
    hdr(ws, 1, cols, W)
    fm = {i: NUM for i in range(7, 21)}; fm[3] = "dd/mm/yyyy"

    def rowvals(x):
        dn = (x.bk_net - x.cqt_net) if pd.notna(x.bk_net) and pd.notna(x.cqt_net) else None
        dv = (x.bk_vat - x.cqt_vat) if pd.notna(x.bk_vat) and pd.notna(x.cqt_vat) else None
        hl_ = x.hop_le
        a_n = (x.bk2_net - x.cqt_net) if hl_ and pd.notna(x.bk2_net) else None
        a_v = (x.bk2_vat - x.cqt_vat) if hl_ and pd.notna(x.bk2_vat) else None
        return (x.ky_hieu, x.so, x.ngay, x.mst, x.ten, x.trang_thai, x.cqt_net, x.cqt_vat, x.inv_net,
                x.inv_vat, x.bk_net, x.bk_vat, dn, dv, x.dc_net if hl_ else None, x.dc_vat if hl_ else None,
                x.bk2_net, x.bk2_vat, a_n, a_v, x.tt_dc, x.ket_qua, x.ghi_chu)
    for i, x in enumerate(dc.itertuples(), 2):
        put(ws, i, rowvals(x), fm,
            fill=RED if x.ket_qua == "Lỗi" else (YEL if x.ket_qua == "Lưu ý" else None))
    ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions

    # ---- 3. Chênh lệch
    ws = wb.create_sheet("ChenhLech")
    hdr(ws, 1, cols, W)
    i = 1
    for x in dc[dc.ket_qua != "Khớp"].itertuples():
        i += 1
        put(ws, i, rowvals(x), fm,
            fill=RED if x.ket_qua == "Lỗi" else (YEL if x.ket_qua == "Lưu ý" else None))
    ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions

    # ---- 4. Bảng kê bán ra
    ws = wb.create_sheet("BangKe_BanRa")
    ws["A1"] = "BẢNG KÊ HÓA ĐƠN, CHỨNG TỪ HÀNG HÓA, DỊCH VỤ BÁN RA"; ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"Kỳ tính thuế: Tháng {thang} năm {nam}  -  Người nộp thuế: CÔNG TY TNHH 4M F&B - MST: 0317806688"
    ws["A3"] = "Đơn vị tiền: đồng Việt Nam. Số liệu theo CQT; tách thuế suất theo dòng mặt hàng."
    cols = ["STT", "Mẫu số", "Ký hiệu", "Số hóa đơn", "Ngày lập", "Tên người mua", "MST người mua",
            "Doanh thu chưa thuế", "Thuế suất", "Thuế GTGT", "Trạng thái CQT", "Ghi chú"]
    hdr(ws, 5, cols, [7, 7, 9, 10, 11, 40, 16, 16, 8, 14, 18, 40])
    r = 5; stt = 0
    for ts, lbl in [(8.0, "1. Hàng hóa, dịch vụ áp dụng thuế suất 8% (giảm theo NQ 204/2025/QH15)"),
                    (10.0, "2. Hàng hóa, dịch vụ chịu thuế suất 10%")]:
        g = bkb[bkb.ts == ts]
        r += 1
        put(ws, r, (lbl, None, None, None, None, None, None, g.net.sum(), None, g.vat.sum(), None, None),
            {8: NUM, 10: NUM}, bold=True, fill=HFILL)
        for x in g.itertuples():
            r += 1; stt += 1
            put(ws, r, (stt, "1", x.ky_hieu, x.so, x.ngay, x.ten, x.mst, x.net, f"{x.ts:.0f}%", x.vat,
                        x.trang_thai, x.ghi_chu), {8: NUM, 10: NUM, 5: "dd/mm/yyyy"})
    r += 1
    put(ws, r, ("Tổng cộng", None, None, None, None, None, None, bkb.net.sum(), None, bkb.vat.sum(), None, None),
        {8: NUM, 10: NUM}, bold=True, fill=HFILL)
    ws.freeze_panes = "A6"

    # ---- 5. Phụ lục giảm thuế
    ws = wb.create_sheet("PL_GiamThue_NQ204")
    ws.merge_cells("A1:F1"); ws.merge_cells("A2:F2"); ws.merge_cells("A3:F3")
    ws["A1"] = "GIẢM THUẾ GIÁ TRỊ GIA TĂNG THEO NGHỊ QUYẾT SỐ 204/2025/QH15"
    ws["A2"] = f"(Kèm theo Tờ khai thuế GTGT Kỳ tính thuế: Tháng {thang} năm {nam})"
    for a in ("A1", "A2"):
        ws[a].alignment = Alignment(horizontal="center"); ws[a].font = B
    ws["A4"] = "[01] Tên người nộp thuế: CÔNG TY TNHH 4M F&B"
    ws["A5"] = "[02] Mã số thuế: 0317806688"
    ws["F6"] = "Đơn vị tiền: đồng Việt Nam"
    ws["A7"] = ("I. Hàng hóa, dịch vụ mua vào trong kỳ được áp dụng mức thuế suất 8%: "
                "CHƯA LẬP - cần bảng kê mua vào tháng này (không có trong dữ liệu đầu vào) → [06]")
    ws["A7"].font = Font(bold=True, color="C00000")
    ws["A9"] = "II. Hàng hóa, dịch vụ bán ra trong kỳ"; ws["A9"].font = B
    hdr(ws, 10, ["STT", "Tên hàng hóa, dịch vụ", "Giá trị hàng hóa, dịch vụ chưa có thuế GTGT",
                 "Thuế suất thuế GTGT theo quy định", "Thuế suất thuế GTGT sau giảm",
                 "Thuế GTGT của hàng hóa, dịch vụ bán ra được giảm"], [7, 50, 22, 14, 14, 22])
    put(ws, 11, ("(1)", "(2)", "(3)", "(4)", "(5)=(4)x80%", "(6)=(3)x[(4)-(5)]"), bold=True)
    r = 11
    for i, x in enumerate(pl.itertuples(), 1):
        r += 1
        put(ws, r, (i, x._1, x.net, x.ts_qd, x.ts_giam, x.giam), {3: NUM, 6: NUM})
    r += 1
    put(ws, r, (None, "Tổng cộng: [08]", pl.net.sum(), None, None, pl.giam.sum()), {3: NUM, 6: NUM}, bold=True,
        fill=HFILL)
    r += 2
    ws.cell(r, 1, f"III. Chênh lệch thuế GTGT: [09] = [08] - [06] = {pl.giam.sum():,.0f} - [06] (điền sau khi có mục I)")
    ws.freeze_panes = "A12"

    # ---- 6. Dòng thuế suất bất thường
    ws = wb.create_sheet("ThueSuat_BatThuong")
    hdr(ws, 1, ["Hóa đơn", "Ngày", "Mặt hàng", "Doanh số chưa thuế", "Thuế suất ghi", "Thuế GTGT",
                "Thuế suất thực tế", "Ghi chú"], [15, 11, 35, 16, 10, 12, 12, 60])
    for i, x in enumerate(sai_ts.itertuples(), 2):
        put(ws, i, (x.key, x._4, x._10, x.net, f"{x.ts_nhan:.0f}%", x.vat, f"{x.ts:.0f}%",
                    "Nhãn thuế suất trên BangKe không khớp tiền thuế - kiểm tra lại hóa đơn"),
            {4: NUM, 6: NUM, 2: "dd/mm/yyyy"})

    # ---- 7. Bảng kê chi tiết mặt hàng đã điều chỉnh (khớp CQT từng HĐ)
    ws = wb.create_sheet("BangKe_ChiTiet_DaDC")
    hdr(ws, 1, ["Ký hiệu mẫu HĐ", "Ký hiệu HĐ", "Số hóa đơn", "Ngày hóa đơn", "Tên người mua", "MST người mua",
                "Mặt hàng", "Doanh số gốc", "Thuế GTGT gốc", "Điều chỉnh doanh số", "Điều chỉnh thuế",
                "Doanh số bán chưa có thuế GTGT", "Thuế suất", "Thuế GTGT", "Ghi chú"],
        [8, 9, 9, 11, 35, 15, 35, 14, 12, 11, 11, 16, 8, 13, 40])
    L = lines.rename(columns={"Ngày hóa đơn": "ngay_hd", "Tên người mua": "ten_mua",
                              "Mã số thuế người mua": "mst_mua", "Mặt hàng": "mat_hang"})
    L["ky"] = L.key_hd.str.split("-").str[0]
    L["so"] = L.key_hd.str.split("-").str[1].astype(int)
    L = L.sort_values(["ky", "so"], kind="stable")
    fm7 = {4: "dd/mm/yyyy", 8: NUM, 9: NUM, 10: NUM, 11: NUM, 12: NUM, 14: NUM}
    for i, x in enumerate(L.itertuples(), 2):
        note = []
        if x.key_hd != x.key:
            note.append(f"Dòng lấy từ HĐ {x.key} (bị thay thế)")
        if x.ts != x.ts_nhan:
            note.append(f"Nhãn gốc {x.ts_nhan:.0f}% → theo tiền thuế {x.ts:.0f}%")
        if x.dc_net or x.dc_vat:
            note.append("Dòng nhận chênh lệch làm tròn của HĐ")
        put(ws, i, ("1", x.ky, x.so, x.ngay_hd, x.ten_mua, x.mst_mua, x.mat_hang, x.net0, x.vat0,
                    x.dc_net or None, x.dc_vat or None, x.net, f"{x.ts:.0f}%", x.vat, "; ".join(note)), fm7,
            fill=YEL if note else None)
    n = len(L) + 2
    put(ws, n, ("Tổng cộng", None, None, None, None, None, None, L.net0.sum(), L.vat0.sum(), L.dc_net.sum(),
                L.dc_vat.sum(), L.net.sum(), None, L.vat.sum(), None), fm7, bold=True, fill=HFILL)
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:O{n-1}"

    wb.save(out)


if __name__ == "__main__":
    sys.exit(main())
