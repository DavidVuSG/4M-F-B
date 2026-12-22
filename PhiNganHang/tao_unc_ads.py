"""Tao file import UNC thanh toan tien quang cao Facebook / TikTok (tra 331) tu sao ke ACB.

Moi dong sao ke "... GD TAI FACEBK ... ST <tien>VND - dd/mm/yyyy..." hoac "... 9PAY*TIKTOK ADS ... ST ..."
-> 1 UNC so tien = ST (tien quang cao; phan phi ngan hang lam rieng bang tao_unc_phi_fb.py),
ngay = ngay hieu luc, noi dung ghi ngay giao dich tren the. Hach toan theo UNC quang cao T11/2026 tren MISA.

Ma doi tuong / TK No / khoan muc / don vi / ma thong ke / noi dung: sheet ADS cua MaThongKe.xlsx
(thieu thi dung MAC_DINH duoi day). TK Co theo STK: sheet TaiKhoanNH.
Dong da co tren So_tien_gui_ngan_hang*.xlsx (cung TK, ngay, so tien, Facebook/Tiktok, doi ung 331) -> bo qua.
So UNC noi tiep so lon nhat tren so MISA va cac file IMPORT_UNC_*.xlsx trong thu muc; chay lai giu so cu.

Chay: python tao_unc_ads.py [THU_MUC] [--tu dd/mm/yyyy] [--den dd/mm/yyyy] [--so N] [--saoke THU_MUC_SAO_KE]
Ra:   IMPORT_UNC_ADS_<tu>-<den>.xlsx (sheet UNC = import MISA, sheet KiemTra = tung dong sao ke)
"""
import datetime as dt
import glob
import os
import re
import sys

import openpyxl
from openpyxl.styles import Font, Alignment

import tao_unc_phi_fb as p

# (loai, STK) -> cach hach toan; "{ngay}" = ngay giao dich tren the
MAC_DINH = {
    ("FACEBOOK", "317806688"): dict(ma_dt="NCC_FACEBOOK", tk_no="331", khoan_muc="HOS_01.5", don_vi="HOS_NS",
                                    ma_thong_ke="HOS_NS",
                                    noi_dung="Thanh toán phí Marketing quảng cáo Facebook ngày {ngay} - HR tuyển dụng"),
    ("FACEBOOK", "42152157"): dict(ma_dt="NCC_FACEBOOK", tk_no="331", khoan_muc="HOS_07.1", don_vi="HOS_MA",
                                   ma_thong_ke="HOS_MA", noi_dung="Thanh toán phí Marketing quảng cáo Facebook ngày {ngay}"),
    ("TIKTOK", "317806688"): dict(ma_dt="NCC_TIKTOK", tk_no="331", khoan_muc="HOS_07.1", don_vi="HOS_MA",
                                  ma_thong_ke="HOS_MA", noi_dung="Thanh toán phí Marketing quảng cáo Tiktok ngày {ngay}"),
}
LY_DO_CHI = "Trả tiền nhà cung cấp"
COT_ADS = {"loại": "loai", "stkacb": "stk", "mãđốitượng": "ma_dt", "tknợ": "tk_no", "khoảnmục": "khoan_muc",
           "mãđơnvị": "don_vi", "mãthốngkê": "ma_thong_ke", "nộidung": "noi_dung", "lýdochi": "ly_do"}


def loai_gd(nd):
    s = nd.upper()
    return "TIKTOK" if "TIKTOK" in s else "FACEBOOK" if "FACEBK" in s else None


def doc_cau_hinh(thu_muc):
    """MaThongKe.xlsx: sheet ADS -> MAC_DINH, TaiKhoanNH -> p.TK_MISA."""
    for f in p.tim(thu_muc, r"^MaThongKe"):
        p.doc_mtk_sms(thu_muc)                      # chi de nap TK MISA theo STK
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        if "ADS" in wb.sheetnames:
            rows = list(wb["ADS"].iter_rows(values_only=True))
            # tieu de bo phan ghi chu trong ngoac, vd "Noi dung ({ngay} = ...)"
            cot = {COT_ADS[k]: j for j, x in enumerate(rows[0])
                   if (k := re.sub(r"\(.*\)", "", p.chuan(x)).replace(" ", "")) in COT_ADS}
            for r in rows[1:]:
                if r and r[cot["loai"]] and r[cot["stk"]]:
                    v = {k: str(r[j]).strip() for k, j in cot.items() if r[j] not in (None, "")}
                    MAC_DINH[(v.pop("loai").upper(), v.pop("stk"))] = v
        return os.path.basename(f)
    return None


def doc_giao_dich(thu_muc, them):
    gd, nguon = {}, []
    for f in [f for d in (thu_muc, *them) for f in p.tim(d, r"^ACB.*\.xls") + p.tim(d, r"SAOKE")]:
        rows = p.doc_acb_gop(f) or p.doc_sao_ke_goc(f)
        if rows:
            nguon.append(os.path.basename(f))
        for r in rows:
            gd[(r["STK"], r["SoGD"])] = r
    out = []
    for r in gd.values():
        m = p.ST_RE.search(r["ND"])
        if not (loai_gd(r["ND"]) and m and r["Rut"] > 0):
            continue
        m2 = p.NGAY_GD_RE.search(r["ND"])
        r.update(Loai=loai_gd(r["ND"]), ST=round(p.so(m.group(1))), NgayGD=m2.group(1) if m2 else dmy(r["HL"]))
        out.append(r)
    out.sort(key=lambda r: (r["HL"], r["STK"] != "317806688", int(r["SoGD"]) if r["SoGD"].isdigit() else 0))
    return out, nguon


def dmy(d):
    return d.strftime("%d/%m/%Y")


def doc_so_misa_ads(thu_muc):
    """(STK, ngay, so tien) cac UNC Facebook/Tiktok doi ung 331 da co tren so MISA (moi dong 1 lan)."""
    da = []
    for f in p.tim(thu_muc, r"^So_tien_gui_ngan_hang"):
        rows = list(openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))
        hdr = next((i for i, r in enumerate(rows[:10]) if r and p.chuan(r[0]) == "ngày hạch toán"), None)
        if hdr is None:
            continue
        cot = {p.chuan(x): j for j, x in enumerate(rows[hdr]) if x}
        stk = ""
        for r in rows[hdr + 1:]:
            if r and str(r[0] or "").startswith("Tài khoản ngân hàng"):
                stk = (re.search(r"(\d{6,})", str(r[0])) or [""])[0]
                continue
            if not r or not isinstance(r[0], dt.datetime):
                continue
            dg = str(r[cot["diễn giải"]] or "")
            if str(r[cot["tk đối ứng"]]) == "331" and re.search(r"facebook|tiktok", dg, re.I):
                da.append((stk, r[0].date(), round(p.so(r[cot["chi"]]))))
    return da


def so_cu(thu_muc):
    """(STK, So GD) -> so UNC trong file IMPORT_UNC_ADS lan truoc."""
    out = {}
    for f in sorted(glob.glob(os.path.join(thu_muc, "IMPORT_UNC_ADS*.xlsx"))):
        if not os.path.basename(f).startswith("~$"):
            for r in openpyxl.load_workbook(f, read_only=True)["KiemTra"].iter_rows(min_row=2, values_only=True):
                if r and r[0] and r[8]:
                    out[(str(r[0]), str(r[2]))] = str(r[8])
    return out


def ghi(path, gd):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "UNC"
    ws["A1"] = "UNC"
    moi = [g for g in gd if g["TrangThai"] in ("Mới", "Giữ số cũ")]
    ws["G1"] = f"=SUBTOTAL(9,G3:G{max(3, len(moi) + 2)})"
    for j, t in enumerate(p.HEADER, 1):
        c = ws.cell(2, j, t)
        c.font, c.fill = Font(bold=True), p.VANG
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for j, w in enumerate(p.WIDTH, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    for i, g in enumerate(moi, 3):
        c = g["cfg"]
        nd = c["noi_dung"].format(ngay=g["NgayGD"])
        d = dt.datetime.combine(g["HL"], dt.time())
        v = ["Ủy nhiệm chi", d, d, g["SoCT"], int(c["tk_no"]) if c["tk_no"].isdigit() else c["tk_no"],
             p.TK_MISA.get(g["STK"]), g["ST"], nd, nd, g["STK"], c["khoan_muc"], c["ma_dt"], c["don_vi"],
             c.get("ly_do", LY_DO_CHI), c["ma_dt"], c["ma_thong_ke"]] + [None] * 11 + [c["ma_dt"]]
        for j, x in enumerate(v, 1):
            cell = ws.cell(i, j, x)
            cell.number_format = "DD/MM/YYYY" if j in (2, 3) else "#,##0" if j == 7 else cell.number_format
    ws.freeze_panes = "A3"

    kt = wb.create_sheet("KiemTra")
    cols = ["STK", "Ngày hiệu lực", "Số GD", "Loại", "Ngày GD thẻ", "Tiền rút ra", "Tiền quảng cáo (ST)",
            "Phí NH (làm riêng)", "Số chứng từ", "Trạng thái", "Nội dung giao dịch"]
    for j, t in enumerate(cols, 1):
        c = kt.cell(1, j, t)
        c.font, c.fill = Font(bold=True), p.VANG
    for i, g in enumerate(gd, 2):
        v = [g["STK"], dmy(g["HL"]), g["SoGD"], g["Loai"], g["NgayGD"], g["Rut"], g["ST"], round(g["Rut"]) - g["ST"],
             g.get("SoCT", ""), g["TrangThai"], g["ND"]]
        for j, x in enumerate(v, 1):
            c = kt.cell(i, j, x)
            c.number_format = "#,##0" if j in (6, 7, 8) else c.number_format
            if g["TrangThai"] == "Chưa cấu hình":
                c.fill = p.DO
    for j, w in enumerate([11, 11, 8, 10, 11, 12, 12, 10, 17, 22, 90], 1):
        kt.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    kt.freeze_panes = "A2"
    kt.auto_filter.ref = kt.dimensions
    wb.save(path)
    return moi


def main(argv):
    args, opt, i = [], {}, 0
    while i < len(argv):
        if argv[i].startswith("--") and i + 1 < len(argv):
            opt[argv[i][2:]], i = argv[i + 1], i + 2
        else:
            args.append(argv[i])
            i += 1
    thu_muc = args[0] if args else os.path.dirname(os.path.abspath(__file__))

    mtk = doc_cau_hinh(thu_muc)
    gd, nguon = doc_giao_dich(thu_muc, [opt["saoke"]] if "saoke" in opt else [])
    if not gd:
        sys.exit("Không thấy dòng FACEBK / TIKTOK nào. Cần ACB*.xlsx (gộp) hoặc *SAOKE*.xlsx trong " + thu_muc)
    print("Sao kê:", ", ".join(nguon))
    print("Cấu hình:", mtk or "mặc định trong script")
    for (lo, stk), c in MAC_DINH.items():
        print(f"  {lo} {stk}: Có {p.TK_MISA.get(stk)} | {c['ma_dt']} | Nợ {c['tk_no']} | {c['khoan_muc']} | "
              f"{c['don_vi']} / {c['ma_thong_ke']}")

    tu = p.ngay(p.hoi("Từ ngày hiệu lực (dd/mm/yyyy)", opt.get("tu", dmy(gd[0]["HL"]))))
    den = p.ngay(p.hoi("Đến ngày hiệu lực (dd/mm/yyyy)", opt.get("den", dmy(gd[-1]["HL"]))))
    gd = [g for g in gd if tu <= g["HL"] <= den]

    da_co, cu = doc_so_misa_ads(thu_muc), so_cu(thu_muc)
    _, so_max = p.doc_unc_cu(thu_muc)
    so_max = p.doc_so_misa(thu_muc, so_max)
    for f in glob.glob(os.path.join(thu_muc, "IMPORT_UNC_ADS*.xlsx")):   # so trong file ADS lan truoc
        for r in openpyxl.load_workbook(f, read_only=True)["UNC"].iter_rows(min_row=3, values_only=True):
            m = p.UNC_RE.match(str(r[3] or "")) if r else None
            if m:
                so_max[m.group(1)] = max(so_max.get(m.group(1), 0), int(m.group(2)))

    so_bd = {}
    for g in gd:
        g["cfg"] = MAC_DINH.get((g["Loai"], g["STK"]))
        k = (g["STK"], g["HL"], g["ST"])
        if g["cfg"] is None:
            g["TrangThai"] = "Chưa cấu hình"
        elif (g["STK"], g["SoGD"]) in cu:
            g["SoCT"], g["TrangThai"] = cu[(g["STK"], g["SoGD"])], "Giữ số cũ"
        elif k in da_co:
            da_co.remove(k)
            g["TrangThai"] = "Đã có trên sổ MISA"
        else:
            g["TrangThai"] = "Mới"
    for g in gd:
        if g["TrangThai"] == "Mới":
            yymm = g["HL"].strftime("%y%m")
            if yymm not in so_bd:
                so_bd[yymm] = int(opt["so"]) if "so" in opt and not so_bd else int(
                    p.hoi(f"Số UNC bắt đầu tháng {yymm[2:]}/20{yymm[:2]} (UNC/ACB/{yymm}/...)",
                          str(so_max.get(yymm, 0) + 1)))
            g["SoCT"] = f"UNC/ACB/{yymm}/{so_bd[yymm]:02d}"
            so_bd[yymm] += 1

    out = os.path.join(thu_muc, f"IMPORT_UNC_ADS_{tu:%d%m}-{den:%d%m%Y}.xlsx")
    try:
        moi = ghi(out, gd)
    except PermissionError:
        sys.exit(f"Không ghi được {out} - đang mở trong Excel? Đóng file rồi chạy lại.")
    assert len({g["SoCT"] for g in moi}) == len(moi), "trùng số chứng từ"

    from collections import Counter
    print("\nKết quả:", ", ".join(f"{k}: {v}" for k, v in Counter(g["TrangThai"] for g in gd).items()))
    for k, n in Counter((g["Loai"], g["STK"]) for g in moi).items():
        print(f"  {k[0]} {k[1]}: {n} UNC, {sum(g['ST'] for g in moi if (g['Loai'], g['STK']) == k):,.0f}đ")
    for g in gd:
        if g["TrangThai"] == "Chưa cấu hình":
            print(f"  ! {g['Loai']} {g['STK']} {dmy(g['HL'])} GD {g['SoGD']}: chưa có cách hạch toán trong sheet ADS")
    print("\nĐã ghi:", out)


if __name__ == "__main__":
    main(sys.argv[1:])
