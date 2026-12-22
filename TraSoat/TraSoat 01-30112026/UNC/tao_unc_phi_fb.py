"""Tao file import UNC phi ngan hang cua cac giao dich the Facebook (ADS) tren sao ke ACB.

Moi dong sao ke "... GD TAI FACEBK ... ST <so tien>VND ..." co:
    So tien rut ra = ST (tien ADS Facebook) + phi ngan hang
=> phi ngan hang = So tien rut ra - ST. Script lay phan phi nay, ghep voi hoa don phi ACB
(BangKeHoaDon_ACB.xlsx: cung so tien, ngay hoa don tu ngay hieu luc toi +NGAY_TOI_DA ngay),
tach tien truoc thue / thue GTGT 10% va ghi ra file theo dung mau UNC_PHINGANHANG.xlsx de import MISA.

Tai khoan:
    317806688 -> ADS cho HR (tuyen dung)    -> Co 11212.P1
    42152157  -> ADS cho Marketing          -> Co 11212.MA

Cach dung: bo vao cung thu muc voi script (hoac chi thu muc qua tham so):
    - ACB*.xlsx (file gop sao ke, co cot STK) va/hoac *SAOKE*.xlsx (sao ke goc tai tu ACB)
    - BangKeHoaDon*.xlsx (moi sheet 1 thang)
    - UNC_PHINGANHANG*.xlsx / IMPORT_UNC_PHI_FB*.xlsx cu (tuy chon): hoa don nao da co thi GIU SO cu
      (van dua vao file import), so moi noi tiep -> chay lai nhieu lan so khong doi
    - So_tien_gui_ngan_hang*.xlsx (tuy chon): so MISA -> lay so UNC lon nhat de goi y so tiep theo
    - MaThongKe.xlsx (tuy chon): sheet TaiKhoanNH, cot STK ACB / TK MISA / Ma don vi / Ma thong ke
      -> ghi de tk_co / don_vi / ma_thong_ke trong TAI_KHOAN ben duoi
Chay: python tao_unc_phi_fb.py [THU_MUC] [--so 40] [--tu dd/mm/yyyy] [--den dd/mm/yyyy] [--saoke THU_MUC_SAO_KE]
Ra:   IMPORT_UNC_PHI_FB_<tu>-<den>.xlsx (sheet UNC = import MISA, sheet KiemTra = tung dong FACEBK)

Phi SMS Banking (--loai sms): dong sao ke "THU PHI DICH VU SMS BANKING SO DIEN THOAI <sdt> KY mm/yyyy"
o bat ky TK POS nao, ca so tien la phi -> ghep hoa don cung so tien, hach toan nhu UNC SMS T11/2026
(Co 11212.Px theo TK, khoan muc HOS_03.6, don vi / ma thong ke HOS_KT, doi tuong NCC_ACB).
Ra:   IMPORT_UNC_PHI_SMS_<tu>-<den>.xlsx
"""
import datetime as dt
import glob
import os
import re
import sys
import unicodedata

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# ------------------------------------------------------------------ cau hinh (sua o day)
TAI_KHOAN = {
    "317806688": dict(tk_co="11212.P1",
                      noi_dung="Thanh toán tiền phí ngân hàng cho quảng cáo Facebook - HR tuyển dụng",
                      khoan_muc="HOS_03.6", don_vi="HOS_NS", ma_thong_ke="HOS_NS"),
    "42152157": dict(tk_co="11212.MA",
                     noi_dung="Thanh toán tiền phí ngân hàng cho Marketing quảng cáo Facebook",
                     khoan_muc="HOS_03.6", don_vi="HOS_MA", ma_thong_ke="HOS_MA"),
}
TK_NO = 64236
MA_NCC = "NH_ACB"
LY_DO_CHI = "Chi mua ngoài có hóa đơn"
THUE_SUAT = 10
TK_THUE = 1331
NHOM_HHDV = 1
NGAY_TOI_DA = 7          # hoa don phi xuat tre toi da bao nhieu ngay sau ngay hieu luc

# Phi SMS Banking (--loai sms). Neu co MaThongKe.xlsx: TK Co lay sheet TaiKhoanNH (cot TK MISA),
# 4 ma duoi lay sheet HangSo (dong "Phi SMS - ..."); gia tri o day chi dung khi thieu MaThongKe.
TK_MISA = {"317806688": "11212.P1", "327806688": "11212.P2", "337806688": "11212.P3", "347806688": "11212.P4",
           "357806688": "11212.P5", "367806688": "11212.P6", "817806688": "11212.CH", "377806688": "11212.P8",
           "397806688": "11212.P9", "42152157": "11212.MA", "307806688": "11212.ONLINE"}
SMS = dict(khoan_muc="HOS_03.6", don_vi="HOS_KT", ma_thong_ke="HOS_KT", ma_ncc="NCC_ACB")
SMS_RE = re.compile(r"SMS BANKING SO DIEN THOAI\s*(\d+)\s*KY\s*(\d{1,2}/\d{4})", re.I)

HEADER = ['Phương thức thanh toán', 'Ngày hạch toán (*)', 'Ngày chứng từ (*)', 'Số chứng từ (*)', 'TK Nợ (*)',
          'TK Có (*)', 'Số tiền', 'Nội dung thanh toán', 'Diễn giải (hạch toán)', 'Số tài khoản chi',
          'Mã khoản mục chi phí', 'Mã đối tượng ', 'Mã đơn vị', 'Lý do chi', 'Mã đối tượng (hạch toán)',
          'Mã thống kê', 'Mã đối tượng THCP', 'Diễn giải thuế', 'Có hóa đơn', '% thuế GTGT', 'Tiền thuế GTGT',
          'TK thuế GTGT', 'Ngày hóa đơn', 'Số hóa đơn', 'Mẫu số HĐ', 'Ký hiệu HĐ', 'Nhóm HHDV mua vào', 'Mã NCC']
WIDTH = [16, 12, 12, 18, 9, 10, 11, 50, 50, 12, 12, 10, 10, 22, 10, 10, 10, 55, 8, 8, 9, 8, 12, 11, 7, 9, 8, 9]
VANG = PatternFill("solid", fgColor="FFFF00")
DO = PatternFill("solid", fgColor="FFC7CE")

ST_RE = re.compile(r"\bST\s*([\d,\.]+)\s*VND", re.I)
NGAY_GD_RE = re.compile(r"VND\s*-\s*(\d{2}/\d{2}/\d{4})")
UNC_RE = re.compile(r"^UNC/ACB/(\d{4})/(\d+)$")


# ------------------------------------------------------------------ tien ich
def chuan(s):
    return unicodedata.normalize("NFC", str(s or "")).strip().lower()


def so(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip() or 0)
    except ValueError:
        return 0.0


def ngay(v):
    """'30/11/2026', '31-10-26', datetime (Excel hay dao ngay/thang khi go dd/mm) -> date."""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        # Excel doc '12/10/26' thanh 10/12 -> dao lai (file nguon luon ghi ngay/thang)
        if v.day <= 12:
            return dt.date(v.year, v.day, v.month)
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip().split(" ")[0]
    for f in ("%d/%m/%Y", "%d-%m-%Y", "%d-%m-%y", "%d/%m/%y", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def dmy(d):
    return d.strftime("%d/%m/%Y")


def tim(thu_muc, mau):
    out = []
    for f in sorted(glob.glob(os.path.join(thu_muc, "*.xls*"))):
        ten = os.path.basename(f)
        if ten.startswith("~$") or ten.upper().startswith("IMPORT_UNC_PHI"):
            continue
        if re.search(mau, ten, re.I):
            out.append(f)
    return out


# ------------------------------------------------------------------ doc sao ke
def doc_acb_gop(path):
    """File gop ACB.xlsx: dong tieu de co cot STK."""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hdr = next((i for i, r in enumerate(rows[:10]) if r and chuan(r[0]) == "stk"), None)
    if hdr is None:
        return []
    cot = {chuan(x): j for j, x in enumerate(rows[hdr]) if x}
    out = []
    for r in rows[hdr + 1:]:
        if not r or r[cot["stk"]] in (None, ""):
            continue
        out.append(dict(STK=str(r[cot["stk"]]).strip(), HL=ngay(r[cot["ngày hiệu lực"]]),
                        SoGD=str(r[cot["số gd"]]).strip(), ND=str(r[cot["nội dung giao dịch"]] or ""),
                        Rut=so(r[cot["số tiền rút ra"]])))
    return out


def doc_sao_ke_goc(path):
    """Sao ke tai tu ACB: STK o dong 'So tai khoan', du lieu sau dong 'Ngay hieu luc'."""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    stk, hdr = None, None
    for i, r in enumerate(rows[:20]):
        t = " ".join(str(x) for x in r if x not in (None, ""))
        m = re.search(r"Số tài khoản.*?(\d{6,})", unicodedata.normalize("NFC", t))
        if m:
            stk = m.group(1)
        if r and chuan(r[0]) == "ngày hiệu lực":
            hdr = i
            break
    if stk is None or hdr is None:
        return []
    out = []
    for r in rows[hdr + 1:]:
        d = ngay(r[0]) if r else None
        if d is None:
            continue
        out.append(dict(STK=stk, HL=d, SoGD=str(r[2]).strip(), ND=str(r[3] or ""), Rut=so(r[4])))
    return out


def doc_giao_dich_fb(thu_muc, them=(), loai="fb"):
    gd, nguon = {}, []
    for f in [f for d in (thu_muc, *them) for f in tim(d, r"^ACB.*\.xls") + tim(d, r"SAOKE")]:
        rows = doc_acb_gop(f) or doc_sao_ke_goc(f)
        if rows:
            nguon.append(os.path.basename(f))
        for r in rows:
            gd[(r["STK"], r["SoGD"])] = r          # bo trung STK + So GD
    out = []
    for r in gd.values():
        if loai == "sms":
            m = SMS_RE.search(r["ND"])
            if m and r["Rut"] > 0:
                r.update(ST=0, Phi=round(r["Rut"]), NgayFB=m.group(2),
                         NoiDung=f"Thanh toán phí dịch vụ SMS ACB tháng {int(m.group(2)[:-5]):02d}/{m.group(2)[-4:]}"
                                 f" - {m.group(1)}")
                out.append(r)
            continue
        if "FACEBK" not in r["ND"].upper() or r["Rut"] <= 0:
            continue
        m = ST_RE.search(r["ND"])
        if not m:
            continue
        st = so(m.group(1))
        m2 = NGAY_GD_RE.search(r["ND"])
        r.update(ST=st, Phi=round(r["Rut"] - st), NgayFB=m2.group(1) if m2 else "")
        out.append(r)
    out.sort(key=lambda r: (r["HL"], r["STK"], int(r["SoGD"]) if r["SoGD"].isdigit() else 0))
    return out, nguon


# ------------------------------------------------------------------ hoa don, UNC cu, so MISA
def doc_hoa_don(thu_muc):
    hd = []
    mau = r"BangKe|Bang_Ke|HoaDon"
    txt = [f for f in sorted(glob.glob(os.path.join(thu_muc, "*.txt"))) if re.search(mau, os.path.basename(f), re.I)]
    for f in tim(thu_muc, mau) + txt:
        if f.lower().endswith(".txt"):          # bang ke copy tu web ACB, cot cach nhau bang tab
            with open(f, encoding="utf-8-sig") as fh:
                sheets = [[tuple(x.strip() for x in ln.rstrip("\r\n").split("\t")) for ln in fh if ln.strip()]]
        else:
            sheets = [list(ws.iter_rows(values_only=True))
                      for ws in openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets]
        for rows in sheets:
            hdr = next((i for i, r in enumerate(rows[:10]) if r and any(chuan(x) == "số hđ" for x in r)), None)
            if hdr is None:
                continue
            cot = {chuan(x): j for j, x in enumerate(rows[hdr]) if x}
            for r in rows[hdr + 1:]:
                if not r or r[cot["số hđ"]] in (None, ""):
                    continue
                kh = str(r[cot.get("ký hiệu", 0)] or "").strip()
                hd.append(dict(So=str(r[cot["số hđ"]]).strip(), Tien=round(so(r[cot["tổng tiền hđ"]])),
                               Ngay=ngay(r[cot["ngày xuất hđ"]]), KyHieu=kh,
                               ND=str(r[cot.get("nội dung", 0)] or "")))
    hd = [h for h in hd if h["Ngay"]]
    hd.sort(key=lambda h: (h["Ngay"], h["So"]))
    return hd


def doc_unc_cu(thu_muc):
    """Hoa don da co (-> so UNC cu) + so UNC lon nhat trong file UNC_PHINGANHANG dang lam."""
    da_hd, so_max = {}, {}
    cu = tim(thu_muc, r"^UNC_PHINGANHANG") + sorted(glob.glob(os.path.join(thu_muc, "IMPORT_UNC_*.xlsx")))
    for f in [x for x in cu if not os.path.basename(x).startswith("~$")]:
        ws = openpyxl.load_workbook(f, read_only=True, data_only=False).worksheets[0]
        for r in ws.iter_rows(min_row=3, values_only=True):
            if not r or not r[3]:
                continue
            m = UNC_RE.match(str(r[3]).strip())
            if m:
                so_max[m.group(1)] = max(so_max.get(m.group(1), 0), int(m.group(2)))
            if len(r) > 23 and r[23]:
                da_hd[str(r[23]).strip()] = str(r[3]).strip()
    return da_hd, so_max


def doc_so_misa(thu_muc, so_max):
    for f in tim(thu_muc, r"^So_tien_gui_ngan_hang"):
        ws = openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets[0]
        for r in ws.iter_rows(values_only=True):
            for x in (r or [])[:4]:
                m = UNC_RE.match(str(x or "").strip())
                if m:
                    so_max[m.group(1)] = max(so_max.get(m.group(1), 0), int(m.group(2)))
    return so_max


def doc_so_misa_dong(thu_muc, loc):
    """(STK, ngay HT, so tien Chi) cac dong da co tren so MISA thoa loc(dien_giai, tk_doi_ung)."""
    da = []
    for f in tim(thu_muc, r"^So_tien_gui_ngan_hang"):
        rows = list(openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))
        hdr = next((i for i, r in enumerate(rows[:10]) if r and chuan(r[0]) == "ngày hạch toán"), None)
        if hdr is None:
            continue
        cot = {chuan(x): j for j, x in enumerate(rows[hdr]) if x}
        stk = ""
        for r in rows[hdr + 1:]:
            if r and str(r[0] or "").startswith("Tài khoản ngân hàng"):
                stk = (re.search(r"(\d{6,})", str(r[0])) or [""])[0]
            elif r and isinstance(r[0], dt.datetime) and loc(str(r[cot["diễn giải"]] or ""), str(r[cot["tk đối ứng"]])):
                da.append((stk, r[0].date(), round(so(r[cot["chi"]]))))
    return da


def doc_ma_thong_ke(thu_muc):
    """MaThongKe.xlsx sheet TaiKhoanNH: cap nhat TK Co / Ma don vi / Ma thong ke cho cac TK trong TAI_KHOAN."""
    for f in tim(thu_muc, r"^MaThongKe"):
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        ws = next((w for w in wb.worksheets if chuan(w.title).replace(" ", "") == "taikhoannh"), None)
        if ws is None:
            continue
        rows = list(ws.iter_rows(values_only=True))
        cot = {chuan(x).replace(" ", ""): j for j, x in enumerate(rows[0]) if x}
        for r in rows[1:]:
            stk = str(r[cot["stkacb"]] or "").strip() if "stkacb" in cot else ""
            if stk not in TAI_KHOAN:
                continue
            for khoa, ten in (("tk_co", "tkmisa"), ("don_vi", "mãđơnvị"), ("ma_thong_ke", "mãthốngkê")):
                if ten in cot and r[cot[ten]] not in (None, ""):
                    TAI_KHOAN[stk][khoa] = str(r[cot[ten]]).strip()
        return os.path.basename(f)
    return None


def doc_mtk_sms(thu_muc):
    """MaThongKe.xlsx: TaiKhoanNH -> TK_MISA, HangSo 'Phi SMS - ...' -> SMS."""
    ten_hs = {"phí sms - khoản mục chi phí": "khoan_muc", "phí sms - mã đơn vị": "don_vi",
              "phí sms - mã thống kê": "ma_thong_ke", "phí sms - mã đối tượng / ncc": "ma_ncc"}
    for f in tim(thu_muc, r"^MaThongKe"):
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            cot = {chuan(x).replace(" ", ""): j for j, x in enumerate(rows[0]) if x}
            if "stkacb" in cot and "tkmisa" in cot:
                for r in rows[1:]:
                    if r[cot["stkacb"]] and r[cot["tkmisa"]]:
                        TK_MISA[str(r[cot["stkacb"]]).strip()] = str(r[cot["tkmisa"]]).strip()
            for r in rows[1:]:
                if r and chuan(r[0]) in ten_hs and len(r) > 1 and r[1] not in (None, ""):
                    SMS[ten_hs[chuan(r[0])]] = str(r[1]).strip()
        return os.path.basename(f)
    return None


# ------------------------------------------------------------------ ghep phi <-> hoa don
def ghep(gd_fb, hoa_don, da_hd):
    dung = set()
    for g in gd_fb:
        g["HD"], g["TrangThai"] = None, ""
        if g["Phi"] <= 0:
            g["TrangThai"] = "Không có phí"
            continue
        if g["STK"] not in TAI_KHOAN:
            g["TrangThai"] = "TK chưa cấu hình"
            continue
        # ACB co the xuat hoa don truoc ngay hieu luc, nhung khong truoc ngay GD tren the
        tu = ngay(g["NgayFB"]) if len(g["NgayFB"]) == 10 else g["HL"]
        ung_vien = [h for h in hoa_don if h["So"] not in dung and h["Tien"] == g["Phi"]
                    and tu <= h["Ngay"] and (h["Ngay"] - g["HL"]).days <= NGAY_TOI_DA]
        if not ung_vien:
            g["TrangThai"] = "Chưa có hóa đơn"
            continue
        h = ung_vien[0]                            # hoa don som nhat
        dung.add(h["So"])
        g["HD"] = h
        if h["So"] in da_hd:
            g["SoCT"], g["TrangThai"] = da_hd[h["So"]], "Có trong UNC cũ (giữ số)"
        else:
            g["TrangThai"] = "Mới"


def tach_thue(tong):
    truoc = round(tong / (1 + THUE_SUAT / 100))
    return truoc, tong - truoc


# ------------------------------------------------------------------ ghi file
def ghi(path, moi, gd_fb, so_bd, loai="fb"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "UNC"
    ws["A1"] = "UNC"
    ws["G1"] = f"=SUBTOTAL(9,G3:G{max(3, len(moi) + 2)})"
    for j, t in enumerate(HEADER, 1):
        c = ws.cell(2, j, t)
        c.font = Font(bold=True)
        c.fill = VANG
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for j, w in enumerate(WIDTH, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    so_ct = dict(so_bd)
    for i, g in enumerate(moi, 3):
        h, cfg = g["HD"], TAI_KHOAN[g["STK"]]
        if not g.get("SoCT"):
            yymm = h["Ngay"].strftime("%y%m")
            so_ct[yymm] = so_ct.get(yymm, 1)
            g["SoCT"] = f"UNC/ACB/{yymm}/{so_ct[yymm]}"
            so_ct[yymm] += 1
        truoc, thue = tach_thue(h["Tien"])
        nd, ncc, dg_thue = cfg.get("noi_dung"), MA_NCC, "Thuế GTGT -"
        if loai == "sms":
            nd, ncc, dg_thue = g["NoiDung"], SMS["ma_ncc"], "Thuế GTGT - "
        mau, ky = (h["KyHieu"][:1], h["KyHieu"][1:]) if h["KyHieu"][:1].isdigit() else ("1", h["KyHieu"])
        ngay_hd = dt.datetime.combine(h["Ngay"], dt.time())
        v = ["Ủy nhiệm chi", ngay_hd, ngay_hd, g["SoCT"], TK_NO, cfg["tk_co"], truoc, nd,
             nd, g["STK"], cfg["khoan_muc"], ncc, cfg["don_vi"], LY_DO_CHI, ncc,
             cfg["ma_thong_ke"], None, dg_thue + nd, "Có", THUE_SUAT, thue, TK_THUE,
             dmy(h["Ngay"]), int(h["So"]) if h["So"].isdigit() else h["So"], int(mau), ky, NHOM_HHDV, ncc]
        for j, x in enumerate(v, 1):
            c = ws.cell(i, j, x)
            if j in (2, 3):
                c.number_format = "DD/MM/YYYY"
            elif j in (7, 21):
                c.number_format = "#,##0"
    ws.freeze_panes = "A3"

    kt = wb.create_sheet("KiemTra")
    cols = ["STK", "Ngày hiệu lực", "Số GD", "Kỳ SMS" if loai == "sms" else "Ngày GD Facebook", "Tiền rút ra",
            "Tiền ADS (ST)",
            "Phí NH (tổng)", "Số HĐ", "Ngày HĐ", "Tiền trước thuế", "Thuế GTGT", "Số chứng từ", "Trạng thái",
            "Nội dung giao dịch"]
    for j, t in enumerate(cols, 1):
        c = kt.cell(1, j, t)
        c.font = Font(bold=True)
        c.fill = VANG
    for i, g in enumerate(gd_fb, 2):
        h = g["HD"]
        truoc, thue = tach_thue(h["Tien"]) if h else (None, None)
        v = [g["STK"], dmy(g["HL"]), g["SoGD"], g["NgayFB"], g["Rut"], g["ST"], g["Phi"],
             h["So"] if h else "", dmy(h["Ngay"]) if h else "", truoc, thue, g.get("SoCT", ""),
             g["TrangThai"], g["ND"]]
        for j, x in enumerate(v, 1):
            c = kt.cell(i, j, x)
            if j in (5, 6, 7, 10, 11):
                c.number_format = "#,##0"
            if g["TrangThai"] in ("Chưa có hóa đơn", "TK chưa cấu hình"):
                c.fill = DO
    for j, w in enumerate([11, 11, 8, 12, 12, 12, 10, 11, 11, 11, 9, 17, 18, 90], 1):
        kt.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    kt.freeze_panes = "A2"
    kt.auto_filter.ref = kt.dimensions
    wb.save(path)


# ------------------------------------------------------------------ main
def hoi(cau, mac_dinh):
    if not sys.stdin.isatty():
        return mac_dinh
    s = input(f"{cau} [{mac_dinh}]: ").strip()
    return s or mac_dinh


def main(argv):
    args, opt = [], {}
    i = 0
    while i < len(argv):
        if argv[i].startswith("--") and i + 1 < len(argv):
            opt[argv[i][2:]] = argv[i + 1]
            i += 2
        else:
            args.append(argv[i])
            i += 1
    thu_muc = args[0] if args else os.path.dirname(os.path.abspath(__file__))
    loai = opt.get("loai", "fb").lower()
    if loai == "sms":
        mtk_sms = doc_mtk_sms(thu_muc)
        print(f"Phí SMS: khoản mục {SMS['khoan_muc']} | đơn vị {SMS['don_vi']} | mã thống kê {SMS['ma_thong_ke']}"
              f" | đối tượng {SMS['ma_ncc']}" + (f" (theo {mtk_sms})" if mtk_sms else " (mặc định trong script)"))
        TAI_KHOAN.clear()
        TAI_KHOAN.update({stk: dict(SMS, tk_co=tk) for stk, tk in TK_MISA.items()})

    gd_fb, nguon = doc_giao_dich_fb(thu_muc, [opt["saoke"]] if "saoke" in opt else [], loai)
    if not gd_fb:
        sys.exit(f"Không thấy dòng {'SMS BANKING' if loai == 'sms' else 'FACEBK'} nào. "
                 "Cần file ACB*.xlsx (gộp) hoặc *SAOKE*.xlsx trong " + thu_muc)
    hoa_don = doc_hoa_don(thu_muc)
    if not hoa_don:
        sys.exit("Không thấy bảng kê hóa đơn (BangKe*.xlsx / .txt) trong " + thu_muc)
    da_hd, so_max = doc_unc_cu(thu_muc)
    so_max = doc_so_misa(thu_muc, so_max)
    mtk = doc_ma_thong_ke(thu_muc) if loai == "fb" else None
    print("Sao kê:", ", ".join(nguon))
    for stk, cfg in (TAI_KHOAN.items() if loai == "fb" else []):
        print(f"  {stk}: TK Có {cfg['tk_co']} | Mã đơn vị {cfg['don_vi']} | Mã thống kê {cfg['ma_thong_ke']}"
              + (f" (theo {mtk})" if mtk else ""))
    print(f"Dòng {'SMS' if loai == 'sms' else 'FACEBK'}: {len(gd_fb)} | Hóa đơn phí: {len(hoa_don)} | HĐ đã có trong UNC cũ: {len(da_hd)}")

    tu = ngay(hoi("Từ ngày hiệu lực (dd/mm/yyyy)", opt.get("tu", dmy(gd_fb[0]["HL"]))))
    den = ngay(hoi("Đến ngày hiệu lực (dd/mm/yyyy)", opt.get("den", dmy(gd_fb[-1]["HL"]))))
    gd_fb = [g for g in gd_fb if tu <= g["HL"] <= den]
    ghep(gd_fb, hoa_don, da_hd)
    # UNC phi da nhap tren MISA (cung TK, ngay hoa don, tien truoc thue, doi ung TK No) -> khong nhap lai
    da_co = doc_so_misa_dong(thu_muc, lambda dg, du: du == str(TK_NO) and not dg.startswith("Thuế"))
    for g in gd_fb:
        k = (g["STK"], g["HD"]["Ngay"], tach_thue(g["Phi"])[0]) if g["HD"] else None
        if g["TrangThai"] == "Mới" and k in da_co:
            da_co.remove(k)
            g["TrangThai"] = "Đã có trên sổ MISA"
    moi = sorted([g for g in gd_fb if g["HD"] and g["TrangThai"] != "Đã có trên sổ MISA"],
                 key=lambda g: (g["HD"]["Ngay"], g["STK"] != "317806688", g["HL"], g["SoGD"]))

    so_bd = {}
    for yymm in sorted({g["HD"]["Ngay"].strftime("%y%m") for g in moi if not g.get("SoCT")}):
        goi_y = so_max.get(yymm, 0) + 1
        so_bd[yymm] = int(opt["so"]) if "so" in opt and len(so_bd) == 0 else \
            int(hoi(f"Số UNC bắt đầu tháng {yymm[2:]}/20{yymm[:2]} (UNC/ACB/{yymm}/...)", str(goi_y)))

    out = os.path.join(thu_muc, f"IMPORT_UNC_PHI_{loai.upper()}_{tu:%d%m}-{den:%d%m%Y}.xlsx")
    try:
        ghi(out, moi, gd_fb, so_bd, loai)
    except PermissionError:
        sys.exit(f"Không ghi được {out} - đang mở trong Excel? Đóng file rồi chạy lại.")

    from collections import Counter
    dem = Counter(g["TrangThai"] for g in gd_fb)
    print("\nKết quả:", ", ".join(f"{k}: {v}" for k, v in dem.items()))
    for stk in TAI_KHOAN:
        n = [g for g in moi if g["STK"] == stk]
        if n:
            print(f"  {stk}: {len(n)} UNC, tổng phí {sum(g['Phi'] for g in n):,.0f}đ")
    for g in gd_fb:
        if g["TrangThai"] in ("Chưa có hóa đơn", "TK chưa cấu hình"):
            print(f"  ! {g['STK']} {dmy(g['HL'])} GD {g['SoGD']}: phí {g['Phi']:,}đ - {g['TrangThai']}")
    print("\nĐã ghi:", out)


if __name__ == "__main__":
    main(sys.argv[1:])
