"""Doi soat thu tien bill KAS: moi bill KAS da xuat ban cho khach -> da thu tien chua, thu bang gi.

    Cach 1 (de nhat): dat doi_chieu.py + Chay_DoiChieu.bat vao thu muc co 5 file KAS, ACB, SMP, SMP_CK,
                     MaThongKe roi bam dup Chay_DoiChieu.bat -> ra file KetQua_DoiChieu.xlsx cung thu muc.
    Cach 2: python doi_chieu.py KAS.xlsx ACB.xlsx SMP.xlsx SMP_CK.xlsx MaThongKe.xlsx OUTPUT.xlsx [--import TU DEN]

  --import 11/11/2026 15/11/2026 : xuat them 3 file import MISA (IMPORT_TK / IMPORT_SMP / IMPORT_DTTM) - khong doi.

Nguyen tac doi soat (trung tam la BILL KAS):
  1. Hinh thuc thu cua bill:
       SMP  = bill co tren SmartPay (file xuat SMP hoac file mail SMP_CK, theo ma bill)
       CK   = bill co tien CK tren ACB (ma bill trong noi dung, hoac cot Bill ban dien trong file ACB)
       Free = bill KOC / Test / R&D (ghi chu KAS) khong co tien ve, hoac bill 0d -> khong thu
       DTTM = con lai: tien mat, POS cong don theo ngay ban va nop 1 lan (hoac theo ca) vao ACB
     Bill KAS ghi CK ma khong thay tien CK -> neu tien mat POS nop du dung bang bill do thi tinh la DTTM.
  2. Bill SMP / CK: doi chieu tung bill (da thu du / thieu / du / chua thu / cho sao ke / truoc ky sao ke).
     Bill DTTM: doi chieu theo tong POS / ngay ban (tien mat KAS so voi tien POS nop, ngay ban doc tu noi dung nop).
  3. SMP -> ACB 317806688: doi chieu theo dot chuyen (file mail SMP_CK khop dong SMP THANH TOAN theo so tien).
  4. Tien ve khong gan duoc bill -> goi y bill (cung POS, dung so tien, gan gio dong bill).

Sheet: Tong quan / Can xu ly / Chi tiet bill / Tien mat / SMP ve ACB / Tien ve chua khop
"""
import re
import sys
from datetime import datetime, timedelta

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

BILL_RE = r"(?<![A-Z0-9])(P\d{7})(?!\d)"
DTTM_RE = r"NOP|DTTM|NTDT|DTHU|STHU|DOANH THU|TIEN MAT|DT ?TM|(?<![A-Z])DT\d{4}"


# ------------------------------------------------------------------ doc file
def _norm(x):
    import unicodedata
    return " ".join(unicodedata.normalize("NFC", str(x)).split()).lower()


def _pos_table(path):
    """Doc danh muc POS. Ho tro MaThongKe moi (sheet POS + HangSo) va file cu (sheet MaThongKe, cot AE:AT).
    Ten cot so khop khong phan biet hoa thuong / khoang trang. Cot 'Ma SMP khac' khong bat buoc."""
    xl = pd.ExcelFile(path)
    if "POS" in xl.sheet_names:
        m = pd.read_excel(xl, sheet_name="POS", header=1, dtype=str)
        ten = {"mã pos": "Mã POS", "mã đơn vị": "DV", "mã khách hàng": "KH", "khoản mục thu": "KM",
               "tk tiền gửi (ck)": "TKCK", "tk tiền mặt": "TKTM", "tk smartpay": "TKSMP", "stk acb": "STK",
               "mã smartpay": "Mã SmartPay", "mã smp khác (file mail)": "SMPKHAC"}
        m = m.rename(columns={c: ten[_norm(c)] for c in m.columns if _norm(c) in ten})
        hs = {}
        if "HangSo" in xl.sheet_names:
            h = pd.read_excel(xl, sheet_name="HangSo", dtype=str)
            hs = {_norm(k): str(v).strip() for k, v in zip(h.iloc[:, 0], h.iloc[:, 1])}
        m["KMNOP"] = hs.get(_norm("Khoản mục nộp tiền mặt / CTNB SMP"), "HOS_15")
        m["NOPSMP"] = hs.get(_norm("Nộp vào TK (SmartPay)"), "SmartPay_00000231")
    else:
        m = pd.read_excel(xl, sheet_name=0, usecols="AE:AT", dtype=str)
        m.columns = [str(c).strip() for c in m.columns]
        m = m.rename(columns={"Mã đơn vị": "DV", "Mã Khách hàng": "KH", "Khoản mục CP": "KM", "TK Chuyển khoản": "TKCK",
                              "Tiền mặt": "TKTM", "Phiếu Tiền mặt POS nộp\nKhoản mục CP": "KMNOP",
                              "TK thu nợ SMP": "TKSMP", "Nộp vào TK": "NOPSMP"})
    if "SMPKHAC" not in m.columns:
        m["SMPKHAC"] = None
    can = {"Mã POS": "Mã POS", "DV": "Mã đơn vị", "KH": "Mã khách hàng", "KM": "Khoản mục thu",
           "TKCK": "TK tiền gửi (CK)", "TKTM": "TK tiền mặt", "TKSMP": "TK SmartPay", "STK": "STK ACB",
           "Mã SmartPay": "Mã SmartPay"}
    thieu = [v for k, v in can.items() if k not in m.columns]
    if thieu:
        print("File MaThongKe, sheet POS thiếu cột: " + ", ".join(thieu))
        print("Các cột đang có: " + ", ".join(str(c) for c in m.columns))
        sys.exit(1)
    m = m[m["Mã POS"].notna() & m["Mã POS"].str.strip().str.match(r"P\d+$")].copy()
    for col in m.columns:
        m[col] = m[col].where(m[col].isna(), m[col].astype(str).str.strip())
    m["Mã POS"] = m["Mã POS"].str.strip()
    return m.set_index("Mã POS")


def load_master(path):
    m = _pos_table(path)
    stk_pos = {k: p for p, k in m["STK"].items()}
    smp_pos = {k: p for p, k in m["Mã SmartPay"].items()}
    smp_pos.update({f"CN{p[1:]}": p for p in m.index})  # SMP_CK co luc ghi CN9
    smp_pos.update({k: p for p, k in m["SMPKHAC"].dropna().items()})
    return stk_pos, smp_pos


def load_kas(path):
    k = pd.read_excel(path, header=3)
    b = k[k["Bill"].notna()].copy()
    b["Bill"] = b["Bill"].astype(str).str.strip().str.upper()
    b["POS"] = b["Bill"].str[:2]
    b["Ngay"] = pd.to_datetime(b["Ngày"], format="%d/%m/%Y")
    gv = b["Giờ vào"].astype(str).str.extract(r"(\d{2}/\d{2}/\d{4})")[0]
    b["NgayDT"] = pd.to_datetime(gv, format="%d/%m/%Y").fillna(b["Ngay"])  # bill qua dem -> ngay mo bill
    b["Close"] = pd.to_datetime(b["Ngày"] + " " + b["Close hour"].astype(str),
                                format="%d/%m/%Y %H:%M:%S", errors="coerce")
    for c in ["Tổng thanh toán", "Tiền khách trả", "Chuyển khoản", "Tiền thẻ VIP"]:
        b[c] = pd.to_numeric(b[c], errors="coerce").fillna(0)
    return b.reset_index(drop=True)




def clean_note(s):
    s = re.sub(r"^MBVCB\.[\d.]+", "", str(s).upper())
    return re.split(r"(?:-GD-| GD | FT\d|\.CT TU)", s)[0]


def ngay_nop(s, gd):
    """Doc ngay ban trong noi dung nop tien mat. Chap nhan nhieu dang: 11.11.26, 1111, 111 (=1/11), 11126, 7112026,
    DT1211, 121126, 10/11, 21 11 ... Chi nhan ngay nam trong 0-6 ngay truoc ngay giao dich.
    Tra ve (ngay, cach_doc): cach_doc = 'noi dung' hoac 'gio nop' (noi dung khong co ngay -> nop truoc 12h = hom truoc)."""
    if pd.isna(gd):
        return None, None
    t = clean_note(s)
    t = re.sub(r"(?<![\d.,])\d{1,3}(?:[.,]\d{3})+(?![\d.,])", " ", t)      # so tien 1.169.880 / 1,134,000
    t = re.sub(r"POS\s?0?\d|CA\s?0?\d(?!\d{2})|\bCA\d", " ", t)
    t = re.sub(r"BILL P\d{7}.*", " ", t)
    cand = []
    for m in re.finditer(r"(?<!\d)(\d{1,2})[ ./-](\d{1,2})(?:[ ./-](?:20)?\d{2})?(?!\d)", t):
        cand.append((m.start(), [(int(m.group(1)), int(m.group(2)))]))
    for m in re.finditer(r"(?<!\d)\d{3,8}(?!\d)", t):
        g, n = m.group(0), len(m.group(0))
        opt = {3: [(g[:2], g[2:]), (g[:1], g[1:])], 4: [(g[:2], g[2:])], 5: [(g[:1], g[1:3]), (g[:2], g[2:3])],
               6: [(g[:2], g[2:4]), (g[:1], g[1:3])], 7: [(g[:1], g[1:3]), (g[:2], g[2:3])], 8: [(g[:2], g[2:4])]}[n]
        cand.append((m.start(), [(int(d), int(mo)) for d, mo in opt]))
    ngay_gd = gd.normalize()
    for _, opts in sorted(cand, key=lambda x: x[0]):
        for d, mo in opts:
            for y in (gd.year, gd.year - 1):
                try:
                    x = pd.Timestamp(datetime(y, mo, d))
                except ValueError:
                    continue
                if timedelta(0) <= ngay_gd - x <= timedelta(days=6):
                    if x == ngay_gd and gd.hour < 6:   # ghi ngay hom nay nhung nop luc rang sang -> doanh thu hom truoc
                        return x - timedelta(days=1), "nội dung (nộp rạng sáng → tính hôm trước)"
                    return x, "nội dung"
    return (ngay_gd - timedelta(days=1) if gd.hour < 12 else ngay_gd), "giờ nộp (nội dung không ghi ngày)"


def load_acb(path, stk_pos, year=None, months=None):
    a = pd.read_excel(path, header=1, dtype={"STK": str})
    a = a[a["STK"].notna() & a["STK"].str.strip().str.match(r"^\d+$")].copy()
    a["POS"] = a["STK"].str.strip().map(stk_pos)
    a["In"] = pd.to_numeric(a["Số tiền gửi vào"], errors="coerce").fillna(0)
    a["GD"] = pd.to_datetime(a["Ngày giao dịch"], format="%d/%m/%Y %H:%M:%S", errors="coerce")
    nd = a["Nội dung giao dịch"].astype(str)
    a["Code"] = nd.str.upper().str.extract(BILL_RE)[0]
    a["Loai"] = "Khác"
    a.loc[a["In"] <= 0, "Loai"] = "Tiền ra"
    vao = a["In"] > 0
    a.loc[vao & nd.str.upper().str.contains("SMP THANH TOAN"), "Loai"] = "SMP chuyển về"
    a.loc[vao & (a["Loai"] == "Khác") & a["Code"].notna(), "Loai"] = "CK"
    is_dt = vao & (a["Loai"] == "Khác") & nd.map(lambda t: bool(re.search(DTTM_RE, clean_note(t))))
    a.loc[is_dt, "Loai"] = "Nộp TM"
    a.loc[vao & (a["Loai"] == "Khác") & nd.str.upper().str.contains("LAI NHAP VON"), "Loai"] = "Lãi"
    a.loc[vao & (a["Loai"] == "Khác"), "Loai"] = "CK không mã bill"
    # Cot "Hinh thuc" ban tu dien trong file ACB (CK / DTTM / SMP) -> uu tien theo cot nay
    if "Hình thức" in a.columns:
        ht = a["Hình thức"].astype(str).str.strip().str.upper()
        a.loc[vao & (ht == "DTTM"), "Loai"] = "Nộp TM"
        a.loc[vao & (ht == "SMP"), "Loai"] = "SMP chuyển về"
        a.loc[vao & (ht == "CK") & a["Code"].notna(), "Loai"] = "CK"
        a.loc[vao & (ht == "CK") & a["Code"].isna(), "Loai"] = "CK không mã bill"
    # Cot "Bill" ban tu dien trong file ACB: dung cho dong CK khong ghi ma bill
    a["BillTay"] = False
    if "Bill" in a.columns:
        tay = a["Bill"].astype(str).str.upper().str.extract(BILL_RE)[0]
        dung = (a["Loai"] == "CK không mã bill") & tay.notna()
        a.loc[dung, "Code"] = tay[dung]
        a.loc[dung, "Loai"] = "CK"
        a.loc[dung, "BillTay"] = True
    a.loc[a["Loai"] == "Nộp TM", "Code"] = None
    nn = [ngay_nop(t, g) if l == "Nộp TM" else (None, None) for t, g, l in zip(nd, a["GD"], a["Loai"])]
    a["NgayNop"] = pd.to_datetime([x[0] for x in nn])
    a["NgayNopTu"] = [x[1] for x in nn]
    a["NgayCK"] = pd.to_datetime(nd.str.extract(r"9800000231\s*(\d{8})")[0], format="%d%m%Y", errors="coerce")
    return a.reset_index(drop=True)
def load_smp(path, smp_pos):
    s = pd.read_excel(path)
    s = s[s["Trạng thái"] == "Thành công"].copy()
    s["POS"] = s["Mã chi nhánh"].astype(str).str.strip().map(smp_pos)
    s["Code"] = s["Mô tả"].astype(str).str.upper().str.extract(BILL_RE)[0]
    s["GD"] = pd.to_datetime(s["Ngày phát sinh giao dịch"], format="%d/%m/%Y %H:%M:%S", errors="coerce")
    s["Tien"] = pd.to_numeric(s["Số tiền thực trả"], errors="coerce").fillna(0)
    return s.reset_index(drop=True)


def load_smp_ck(path):
    c = pd.read_excel(path)
    c["Code"] = c["Mô tả"].astype(str).str.upper().str.extract(BILL_RE)[0]
    if "Mã bill" in c.columns:  # cot Ma bill (da sua loi go tay trong Mo ta) -> uu tien
        mb = c["Mã bill"].astype(str).str.upper().str.extract(BILL_RE)[0]
        c["Code"] = mb.fillna(c["Code"])
    c["NgayCK"] = pd.to_datetime(c["Ngay CK"].astype(str).str.strip(), format="%d.%m.%Y", errors="coerce")
    c["Tien"] = pd.to_numeric(c["Số tiền thực trả"], errors="coerce").fillna(0)
    return c



import numpy as np


def load_smp_all(path, smp_pos):
    s = pd.read_excel(path)
    s["POS"] = s["Mã chi nhánh"].astype(str).str.strip().map(smp_pos)
    s["Code"] = s["Mô tả"].astype(str).str.upper().str.extract(BILL_RE)[0]
    s["GD"] = pd.to_datetime(s["Ngày phát sinh giao dịch"], format="%d/%m/%Y %H:%M:%S", errors="coerce")
    s["QT"] = pd.to_datetime(s["Ngày Quyết Toán"], format="%d/%m/%Y %H:%M:%S", errors="coerce")
    s["Tien"] = pd.to_numeric(s["Số tiền thực trả"], errors="coerce").fillna(0)
    ok = s[s["Trạng thái"] == "Thành công"].reset_index(drop=True)
    other = s[s["Trạng thái"] != "Thành công"].reset_index(drop=True)
    return ok, other


def next_bday(d):
    """Ngay lam viec ke tiep SAU ngay d (T7, CN don sang thu 2)."""
    return pd.Timestamp(np.busday_offset(np.datetime64((d + timedelta(days=1)).date()), 0, roll="forward"))


def vnd(x):
    return f"{x:,.0f}".replace(",", ".")


VOUCHER = {20000, 30000, 40000, 50000}



# ------------------------------------------------------------------ doi chieu (nguyen tac: moi bill KAS da ban -> da thu tien chua)
FREE_RE = r"\bKOC\b|TEST|R\s*&\s*D|\bRND\b|\bFREE\b|MI[EỄ]N PH[IÍ]|MARKETING|\bMKT\b"
HT_TEN = {"SMP": "SMP (cà thẻ)", "CK": "CK (chuyển khoản ACB)", "DTTM": "DTTM (tiền mặt)", "FREE": "Free (không thu)"}
TT_OK, TT_THIEU, TT_CHUA, TT_DU = "Đã thu đủ", "Thu thiếu", "Chưa thu", "Thu dư"
TT_CHO, TT_TRUOC, TT_FREE = "Chờ sao kê", "Trước kỳ sao kê", "Free – không thu"
TT_NOP_THIEU, TT_NOP_DU = "POS nộp thiếu", "POS nộp dư"
TT_NHO = "Đủ – lệch nhỏ"
LAM_TRON = 1000   # lech <= 1.000d (khach CK lam tron, nop le) -> coi nhu du, chi luu y
TT_LOI = {TT_THIEU, TT_CHUA, TT_DU, TT_NOP_THIEU, TT_NOP_DU}


def _subset(items, target, max_k=3, tol=1):
    """items: [(key, so_tien)]. Tim tap con <= max_k phan tu co tong = target. Uu tien khop dung (lech < 1d),
    sau do moi chap nhan lech <= tol."""
    from itertools import combinations
    items = [x for x in items if 0 < x[1] <= target + tol][:25]
    for t in ([1] if tol <= 1 else [1, tol + 0.5]):
        for k in range(1, max_k + 1):
            for comb in combinations(items, k):
                if abs(sum(v for _, v in comb) - target) < t:
                    return [x[0] for x in comb]
    return None


def _ngan(nd, n=55):
    return str(nd).split(" GD ")[0].split("-GD-")[0][:n]


def doi_chieu(b, a, s, s_other, c):
    b = b.copy()
    meta = dict(kas_start=b["Ngay"].min(), kas_end=b["NgayDT"].max(), acb_start=a["GD"].min(), acb_cut=a["GD"].max(),
                smp_start=s["GD"].min(), smp_cut=s["GD"].max(), ck_last=c["NgayCK"].max())
    acb_start, acb_cut = meta["acb_start"], meta["acb_cut"]
    acb_bd = a.groupby("POS")["GD"].min().to_dict()      # sao ke tung TK POS bat dau tu luc nao
    bills = set(b["Bill"])

    # ---- 1. tien ve theo tung bill
    ck = a[a["Loai"] == "CK"]
    ck_tien = ck.groupby("Code")["In"].sum()
    ck_lan = ck.groupby("Code").size()
    ck_tk = ck.groupby("Code")["POS"].agg(lambda x: ",".join(sorted(set(x.dropna()))))
    ck_luc = ck.groupby("Code").apply(lambda g: "; ".join(f"ACB {t:%d/%m %H:%M} {vnd(v)}" for t, v in zip(g["GD"], g["In"])))
    smp_tien = s.groupby("Code")["Tien"].sum()
    smp_lan = s.groupby("Code").size()
    smp_luc = s.groupby("Code").apply(lambda g: "; ".join(f"SMP {t:%d/%m %H:%M} {vnd(v)}" for t, v in zip(g["GD"], g["Tien"])))
    c_tien = c.dropna(subset=["Code"]).groupby("Code")["Tien"].sum()
    c_ngay = c.dropna(subset=["Code"]).groupby("Code")["NgayCK"].max()

    for col in ["Tổng thanh toán", "Tiền khách trả", "Chuyển khoản", "Tiền thẻ VIP"]:
        b[col] = pd.to_numeric(b[col], errors="coerce").fillna(0)
    b["ThucThu"] = b["Chuyển khoản"] + b["Tiền khách trả"]          # = tong bill - the thanh vien
    tag_src = (b["Ghi chú"].fillna("").astype(str) + " | " + b["Khu vực"].fillna("").astype(str) + " | "
               + b["Bàn"].fillna("").astype(str)).str.upper()
    b["FreeTag"] = tag_src.str.extract(f"({FREE_RE})")[0]

    def hinh_thuc(r):
        x = r["Bill"]
        if x in smp_tien.index or x in c_tien.index:
            return "SMP"
        if x in ck_tien.index:
            return "CK"
        if r["ThucThu"] <= 0:
            return "FREE"
        if isinstance(r["FreeTag"], str):
            return "FREE"
        return "CK" if r["Chuyển khoản"] > 0 else "DTTM"

    b["HT"] = b.apply(hinh_thuc, axis=1)
    b["DaThu"] = [smp_tien.get(x, c_tien.get(x, 0)) if h == "SMP" else ck_tien.get(x, 0) if h == "CK" else 0
                  for x, h in zip(b["Bill"], b["HT"])]
    b["Nguon"] = [smp_luc.get(x, f"SMP (file mail) {vnd(c_tien.get(x, 0))}") if h == "SMP"
                  else ck_luc.get(x, "") if h == "CK" else "" for x, h in zip(b["Bill"], b["HT"])]
    b["DoiSoat"] = [[] for _ in range(len(b))]
    for i, r in b.iterrows():
        n = b.at[i, "DoiSoat"]
        if r["HT"] == "FREE":
            n.append(f"Bill {r['FreeTag']} – không thu tiền" if isinstance(r["FreeTag"], str) else "Bill 0đ")
        if r["HT"] in ("CK", "SMP") and r["Chuyển khoản"] == 0 and r["Tiền khách trả"] > 0 and r["DaThu"] > 0:
            n.append("KAS ghi tiền mặt nhưng tiền về " + r["HT"])
        if r["HT"] == "SMP" and smp_lan.get(r["Bill"], 0) > 1:
            n.append(f"Quẹt thẻ {smp_lan[r['Bill']]} lần")
        if r["HT"] == "CK" and ck_lan.get(r["Bill"], 0) > 1:
            n.append(f"CK {ck_lan[r['Bill']]} lần")
        tk = ck_tk.get(r["Bill"], "")
        if tk and tk != r["POS"]:
            n.append(f"Tiền vào TK của {tk}")
        if r["NgayDT"] != r["Ngay"]:
            n.append(f"Bill qua đêm (đóng {r['Close']:%d/%m %H:%M})")
        if r["Tiền thẻ VIP"] > 0:
            n.append(f"Thẻ thành viên {vnd(r['Tiền thẻ VIP'])}")

    # ---- 2. tien mat: POS cong don theo ngay ban, nop 1 lan vao ACB
    nop = a[a["Loai"] == "Nộp TM"].copy()
    nop["Ghi"] = ""

    def bang_tm():
        tm = b[b["HT"] == "DTTM"].groupby(["POS", "NgayDT"])["ThucThu"].sum()
        dp = nop.groupby(["POS", "NgayNop"])["In"].sum()
        dp.index = dp.index.set_names(["POS", "NgayDT"])
        t = pd.concat([tm.rename("KAS"), dp.rename("Nop")], axis=1).fillna(0)
        t["Lech"] = t["Nop"] - t["KAS"]
        return t

    def ngay_xong(d):
        """Ngay ban d da co du sao ke de ket luan tien mat (POS nop dem d hoac sang d+1)."""
        return d + timedelta(days=1, hours=14) <= acb_cut

    t = bang_tm()
    # 2a. bill KAS ghi CK, khong thay tien CK, ma tien mat POS nop DU dung bang bill -> khach tra tien mat
    for (p, d), r in t[t["Lech"] >= 1].iterrows():
        cand = b[(b["HT"] == "CK") & (b["DaThu"] == 0) & (b["POS"] == p) & b["NgayDT"].between(d - timedelta(days=1), d)]
        hit = _subset(list(zip(cand.index, cand["ThucThu"])), r["Lech"], tol=LAM_TRON)
        if hit:
            for i in hit:
                b.at[i, "HT"] = "DTTM"
                if b.at[i, "NgayDT"] != d:
                    b.at[i, "NgayDT"] = d
                b.at[i, "DoiSoat"].append("KAS ghi CK nhưng không có tiền CK – tiền nằm trong tiền mặt POS nộp (khớp đúng số dư)")
    t = bang_tm()
    # 2b. dong nop tien ghi lech ngay: ngay d thieu X, ngay ke ben du dung X -> chuyen dong nop sang ngay d
    for (p, d), r in t[t["Lech"] <= -1].iterrows():
        for d2 in (d + timedelta(days=1), d - timedelta(days=1)):
            if (p, d2) not in t.index or t.at[(p, d2), "Lech"] < 1:
                continue
            g = nop[(nop["POS"] == p) & (nop["NgayNop"] == d2)]
            hit = _subset(list(zip(g.index, g["In"])), min(-r["Lech"], t.at[(p, d2), "Lech"]))
            if hit:
                for i in hit:
                    nop.at[i, "Ghi"] = f"Đọc ra ngày {d2:%d/%m}, tính cho ngày {d:%d/%m} (khớp số tiền)"
                    nop.at[i, "NgayNop"] = d
                t = bang_tm()
                break
    # 2c. ngay thieu tien mat dung bang bill Free (KOC/Test/R&D) -> bill Free
    for (p, d), r in t[t["Lech"] <= -1].iterrows():
        cand = b[(b["HT"] == "DTTM") & (b["POS"] == p) & (b["NgayDT"] == d) & b["FreeTag"].notna()]
        hit = _subset(list(zip(cand.index, cand["ThucThu"])), -r["Lech"])
        if hit:
            for i in hit:
                b.at[i, "HT"] = "FREE"
                b.at[i, "DoiSoat"].append(f"Bill {b.at[i, 'FreeTag']} – POS không nộp tiền (khớp đúng số thiếu)")
    t = bang_tm()
    nop["Ghi"] = [g or (f"Ngày bán suy theo {src}" if src and src.startswith("giờ") else "")
                  for g, src in zip(nop["Ghi"], nop["NgayNopTu"])]

    # trang thai tien mat theo POS / ngay ban
    tm_tt = {}
    for (p, d), r in t.iterrows():
        if d + timedelta(days=1) <= acb_start.normalize() and acb_start.hour >= 12 and r["Nop"] == 0:
            tm_tt[(p, d)] = TT_TRUOC
        elif abs(r["Lech"]) < 1:
            tm_tt[(p, d)] = TT_OK
        elif abs(r["Lech"]) <= LAM_TRON:
            tm_tt[(p, d)] = TT_NHO
        elif r["Lech"] < 0 and not ngay_xong(d):
            tm_tt[(p, d)] = TT_CHO
        else:
            tm_tt[(p, d)] = TT_NOP_THIEU if r["Lech"] < 0 else TT_NOP_DU
    lan_nop = nop.sort_values("GD").groupby(["POS", "NgayNop"]).apply(
        lambda g: "; ".join(f"{x:%d/%m %H:%M} {vnd(v)}" for x, v in zip(g["GD"], g["In"])))

    # ---- 3. trang thai tung bill
    def trang_thai(r):
        if r["HT"] == "FREE":
            return TT_FREE
        if r["HT"] == "DTTM":
            return tm_tt.get((r["POS"], r["NgayDT"]), TT_CHO)
        if r["HT"] == "CK" and r["DaThu"] == 0:
            if r["Close"] < acb_bd.get(r["POS"], acb_start):
                return TT_TRUOC
            if r["Close"] >= acb_cut - timedelta(minutes=30):
                return TT_CHO
            return TT_CHUA
        d = r["DaThu"] - r["ThucThu"]
        return TT_OK if abs(d) < 1 else TT_NHO if abs(d) <= LAM_TRON else TT_DU if d > 0 else TT_THIEU

    b["KQ"] = b.apply(trang_thai, axis=1)
    b["DaThu"] = b["DaThu"].astype(float)
    tm_bill = b["HT"] == "DTTM"
    b.loc[tm_bill, "DaThu"] = b.loc[tm_bill, "ThucThu"].where(b.loc[tm_bill, "KQ"].isin([TT_OK, TT_NHO, TT_NOP_DU])).astype(float)
    b.loc[tm_bill, "Nguon"] = pd.Series([f"Tiền mặt POS nộp: {lan_nop.get((p, d), 'chưa thấy')}"
                                         for p, d in zip(b.loc[tm_bill, "POS"], b.loc[tm_bill, "NgayDT"])],
                                        index=b.index[tm_bill])

    # ---- 4. SMP chuyen ve ACB 317806688 (theo dot, khop so tien)
    acb_smp = a[a["Loai"] == "SMP chuyển về"].copy()
    dot = c.groupby("NgayCK").agg(SoGD=("Tien", "size"), Tien=("Tien", "sum"))
    dung = set()
    dot_acb = {}
    for d, r in dot.iterrows():
        g = acb_smp[~acb_smp.index.isin(dung) & ((acb_smp["In"] - r["Tien"]).abs() < 1)
                    & acb_smp["GD"].between(d, d + timedelta(days=5))]
        if len(g):
            dung.add(g.index[0])
            dot_acb[d] = g.iloc[0]
    pend = s[~s["Code"].isin(set(c["Code"].dropna()))].copy()
    pend["QTd"] = pend["QT"].dt.normalize().fillna(pend["GD"].dt.normalize() + timedelta(days=1))
    pend["DuKien"] = pend["QTd"].map(next_bday)
    batches = []
    for d, r in dot.iterrows():
        g = c[c["NgayCK"] == d]
        x = dot_acb.get(d)
        row = dict(Loai="SMP đã chuyển (file mail)", Ngay=d, SoGD=int(r["SoGD"]), Tien=r["Tien"],
                   ACB=None if x is None else x["In"], NgayACB=None if x is None else x["GD"],
                   TT="Đã về ACB" if x is not None else ("Chưa thấy trên ACB" if d + timedelta(days=1) <= acb_cut
                                                          else "Chờ sao kê"))
        for p in [f"P{i}" for i in range(1, 10)]:
            row[p] = g.loc[g["Code"].fillna("").str[:2] == p, "Tien"].sum()
        batches.append(row)
    for _, x in acb_smp[~acb_smp.index.isin(dung)].iterrows():
        batches.append(dict(Loai="ACB nhận – không có file mail", Ngay=x["NgayCK"], SoGD=None, Tien=None, ACB=x["In"],
                            NgayACB=x["GD"], TT="Thiếu file SMP_CK của đợt này"))
    for (qt, dk), g in pend.groupby(["QTd", "DuKien"]):
        qh = dk + timedelta(hours=18) <= acb_cut
        row = dict(Loai="Chờ SMP chuyển", Ngay=dk, QT=qt, SoGD=len(g), Tien=g["Tien"].sum(), ACB=None,
                   TT=(f"Quá hạn – lẽ ra về {dk:%d/%m}" if qh else f"Dự kiến về {dk:%d/%m}"))
        for p in [f"P{i}" for i in range(1, 10)]:
            row[p] = g.loc[g["POS"] == p, "Tien"].sum()
        batches.append(row)
    batches = pd.DataFrame(batches).sort_values(["Ngay", "Loai"]).reset_index(drop=True)
    ve = {d: (f"Về ACB {x['GD']:%d/%m}" if x is not None else None) for d, x in dot_acb.items()}
    pend_dk = pend.dropna(subset=["Code"]).groupby("Code")["DuKien"].min()

    def ve_acb(x):
        if x in c_ngay.index:
            d = c_ngay[x]
            return ve.get(d) or f"SMP chuyển {d:%d/%m} – chưa thấy trên ACB"
        if x in pend_dk.index:
            dk = pend_dk[x]
            return (f"SMP chưa chuyển – quá hạn (dự kiến {dk:%d/%m})" if dk + timedelta(hours=18) <= acb_cut
                    else f"SMP chưa chuyển (dự kiến {dk:%d/%m})")
        return ""

    b["VeACB"] = [ve_acb(x) if h == "SMP" else "" for x, h in zip(b["Bill"], b["HT"])]

    # ---- 5. tien ve chua gan duoc bill (+ goi y)
    lines = []
    for _, r in a[a["Loai"].isin(["CK", "CK không mã bill"])].iterrows():
        if r["Code"] in bills:
            continue
        lines.append(dict(GD=r["GD"], Nguon="ACB", POS=r["POS"], ND=str(r["Nội dung giao dịch"]), Tien=r["In"],
                          Loai="Trước kỳ KAS" if r["GD"] < meta["kas_start"] else
                          ("Mã bill không có trên KAS" if isinstance(r["Code"], str) else "CK không ghi mã bill")))
    for _, r in s[~s["Code"].isin(bills)].iterrows():
        mt = "(trống)" if pd.isna(r["Mô tả"]) else str(r["Mô tả"]).strip()
        lines.append(dict(GD=r["GD"], Nguon="SMP", POS=r["POS"], ND=f"Mô tả: {mt}", Tien=r["Tien"],
                          Loai="Trước kỳ KAS" if r["GD"] < meta["kas_start"] else "SMP không ghi mã bill"))
    un = pd.DataFrame(lines, columns=["GD", "Nguon", "POS", "ND", "Tien", "Loai"])
    un["Note"] = ""
    b["GoiY"] = None
    cho = b[(b["HT"] == "CK") & (b["KQ"].isin([TT_CHUA, TT_CHO]))]
    used = set()
    for i, r in un[un["Loai"] != "Trước kỳ KAS"].iterrows():
        cand = cho[(cho["POS"] == r["POS"]) & ((cho["ThucThu"] - r["Tien"]).abs() < 1) & ~cho.index.isin(used)]
        cand = cand[((r["GD"] - cand["Close"]).dt.total_seconds() / 3600).between(-3, 24)]
        if len(cand):
            j = (r["GD"] - cand["Close"]).abs().idxmin()
            used.add(j)
            un.at[i, "Note"] = f"Có thể là bill {b.at[j, 'Bill']}"
            b.at[j, "GoiY"] = f"{r['Nguon']} {r['GD']:%d/%m %H:%M} {vnd(r['Tien'])} – {_ngan(r['ND'], 45)}"
    un = un.sort_values(["Loai", "GD"]).reset_index(drop=True)

    # ---- 6. viec can xu ly
    todo = []

    def add(muc, nhom, ngay, p, bill, tien, van_de, huong):
        todo.append(dict(Muc=muc, Nhom=nhom, Ngay=ngay, POS=p, Bill=bill, Tien=tien, VanDe=van_de, Huong=huong))

    for _, r in b[b["KQ"].isin([TT_CHUA, TT_THIEU, TT_DU])].iterrows():
        diff = r["DaThu"] - r["ThucThu"]
        if r["KQ"] == TT_CHUA:
            vd = f"Bill {r['HT']} {vnd(r['ThucThu'])} – chưa thấy tiền về"
            hx = f"Có thể là: {r['GoiY']} → xác nhận rồi điền bill vào cột Bill file ACB" if r["GoiY"] \
                else "Hỏi POS: khách trả bằng gì, chuyển vào TK nào"
        elif r["KQ"] == TT_DU:
            vd = f"Tiền về {r['HT']} dư {vnd(diff)} ({r['Nguon']})"
            hx = "Khách trả 2 lần / KAS ghi thiếu → hỏi POS; hoàn tiền hoặc hạch toán 711"
        else:
            vd = f"Tiền về {r['HT']} thiếu {vnd(-diff)} ({r['Nguon']})"
            hx = "Đúng mức thẻ thành viên → KAS chưa ghi voucher" if -diff in VOUCHER else "Hỏi POS / kiểm tra giảm giá"
        add("Cần xử lý", "1. Bill chưa thu đủ", r["NgayDT"], r["POS"], r["Bill"], diff, vd, hx)
    for (p, d), st in tm_tt.items():
        if st in (TT_NOP_THIEU, TT_NOP_DU):
            diff = t.at[(p, d), "Lech"]
            gt = b[(b["NgayDT"] == d) & (b["POS"] == p) & (b["HT"] == "DTTM")]
            goi_y = []
            for k in (1, -1, 2, -2, 3, -3):
                d2 = d + timedelta(days=k)
                if (p, d2) in t.index and abs(t.at[(p, d2), "Lech"] + diff) <= LAM_TRON:
                    goi_y.append(f"Ngày {d2:%d/%m} lệch ngược dấu {vnd(t.at[(p, d2), 'Lech'])} → nhiều khả năng "
                                 f"nộp gộp/nộp bù giữa 2 ngày, cộng lại là đủ")
                    break
            ck_l = b[(b["POS"] == p) & (b["NgayDT"] == d) & b["KQ"].isin([TT_THIEU, TT_DU, TT_CHUA])]
            if len(ck_l):
                goi_y.append("Cùng ngày có bill " + ", ".join(f"{x} {k.lower()}" for x, k in zip(ck_l["Bill"], ck_l["KQ"]))
                             + " → có thể khách trả một phần tiền mặt")
            if abs(diff) in VOUCHER:
                goi_y.append("Đúng mức thẻ thành viên → KAS chưa ghi voucher?")
            if not goi_y:
                goi_y.append("Thiếu: có thể có bill Free (KOC/Test/R&D) chưa ghi chú trên KAS → hỏi POS" if diff < 0 else
                             "Dư: có thể nộp gộp ngày khác hoặc bill KAS ghi CK/SMP nhưng khách trả tiền mặt → hỏi POS")
            add("Cần xử lý", "2. Tiền mặt POS nộp lệch", d, p,
                ", ".join(gt["Bill"]) if len(gt) <= 3 else f"{len(gt)} bill tiền mặt", diff,
                f"Tiền mặt KAS {vnd(t.at[(p, d), 'KAS'])}, POS nộp {vnd(t.at[(p, d), 'Nop'])} → "
                f"{'thiếu' if diff < 0 else 'dư'} {vnd(abs(diff))}", "; ".join(goi_y))
        elif st == TT_NHO:
            add("Lưu ý", "6. Đủ tiền nhưng cần lưu ý", d, p, None, t.at[(p, d), "Lech"],
                f"Tiền mặt POS nộp lệch nhỏ {vnd(t.at[(p, d), 'Lech'])} (≤ {vnd(LAM_TRON)})", "Hạch toán chênh lệch nhỏ")
    for _, r in un[(un["Loai"] != "Trước kỳ KAS") & (un["Note"] == "")].iterrows():
        add("Cần xử lý", "3. Tiền về chưa gán bill", r["GD"], r["POS"], None, r["Tien"],
            f"{r['Nguon']}: {_ngan(r['ND'])} ({r['Loai'].lower()})", "Tìm bill rồi điền vào cột Bill file ACB")
    for _, r in batches[batches["TT"].str.startswith(("Quá hạn", "Chưa thấy"))].iterrows():
        add("Cần xử lý", "4. SMP chưa chuyển về ACB", r["Ngay"], "P1", None, -(r["Tien"] or 0),
            f"{r['Loai']}: {int(r['SoGD'] or 0)} GD, {vnd(r['Tien'] or 0)} – {r['TT'].lower()}",
            "Liên hệ SmartPay / kiểm tra sao kê TK 317806688")
    for _, r in batches[batches["Loai"] == "ACB nhận – không có file mail"].iterrows():
        add("Lưu ý", "4. SMP chưa chuyển về ACB", r["NgayACB"], "P1", None, r["ACB"],
            f"ACB nhận SMP {vnd(r['ACB'])} nhưng không có đợt nào trong SMP_CK khớp số tiền",
            "Bổ sung file mail SmartPay của đợt này vào SMP_CK")
    for _, r in b[b["DoiSoat"].map(lambda n: any(x.startswith("KAS ghi CK nhưng") for x in n))].iterrows():
        add("Lưu ý", "5. Đã tự xử lý – kiểm tra lại", r["NgayDT"], r["POS"], r["Bill"], None,
            f"KAS ghi CK {vnd(r['ThucThu'])}, không có tiền CK; tiền mặt POS nộp dư đúng bằng bill → tính là DTTM",
            "Báo POS sửa hình thức thanh toán trên KAS")
    for _, r in nop[nop["Ghi"].str.startswith("Đọc ra")].iterrows():
        add("Lưu ý", "5. Đã tự xử lý – kiểm tra lại", r["NgayNop"], r["POS"], None, r["In"],
            f"Nộp tiền mặt {r['GD']:%d/%m %H:%M}: {r['Ghi'].lower()}", "Không cần làm gì nếu đúng")
    for _, r in b[b["KQ"].eq(TT_NHO) & (b["HT"] != "DTTM")].iterrows():
        add("Lưu ý", "6. Đủ tiền nhưng cần lưu ý", r["NgayDT"], r["POS"], r["Bill"], r["DaThu"] - r["ThucThu"],
            f"Tiền về {r['HT']} lệch nhỏ {vnd(r['DaThu'] - r['ThucThu'])} ({r['Nguon']})",
            "Khách CK làm tròn → hạch toán theo tiền thực về")
    for _, r in b[b["KQ"].eq(TT_OK) & b["DoiSoat"].map(lambda n: any(x.startswith(("KAS ghi tiền mặt", "Tiền vào TK", "Quẹt thẻ")) for x in n))].iterrows():
        add("Lưu ý", "6. Đủ tiền nhưng cần lưu ý", r["NgayDT"], r["POS"], r["Bill"], None,
            "; ".join(x for x in r["DoiSoat"] if x.startswith(("KAS ghi tiền mặt", "Tiền vào TK", "Quẹt thẻ"))),
            "Hạch toán theo tiền thực về")
    todo = pd.DataFrame(todo, columns=["Muc", "Nhom", "Ngay", "POS", "Bill", "Tien", "VanDe", "Huong"])
    todo = todo.sort_values(["Nhom", "Ngay", "POS"], kind="stable").reset_index(drop=True)

    b["Note"] = b["DoiSoat"].map("; ".join)
    det = b.sort_values(["NgayDT", "POS", "HT", "Close"]).reset_index(drop=True)
    tm = t.reset_index()
    tm["TT"] = [tm_tt[(p, d)] for p, d in zip(tm["POS"], tm["NgayDT"])]
    tm["SoBill"] = [int(((b["POS"] == p) & (b["NgayDT"] == d) & (b["HT"] == "DTTM")).sum()) for p, d in zip(tm["POS"], tm["NgayDT"])]
    tm["LanNop"] = [lan_nop.get((p, d), "") for p, d in zip(tm["POS"], tm["NgayDT"])]
    tm["Ghi"] = ["; ".join(sorted(set(x for x in nop.loc[(nop["POS"] == p) & (nop["NgayNop"] == d), "Ghi"] if x)))
                 for p, d in zip(tm["POS"], tm["NgayDT"])]
    tm = tm.sort_values(["NgayDT", "POS"]).reset_index(drop=True)
    a.loc[nop.index, "NgayNop"] = nop["NgayNop"]   # dong nop da chuyen ngay -> dung cho PCTM
    a.loc[nop.index, "GhiNop"] = nop["Ghi"]
    meta["nop"] = nop
    return tm, det, un, batches, todo, meta


# ------------------------------------------------------------------ xuat Excel
F = "Arial"
HF = Font(name=F, bold=True, color="FFFFFF", size=10)
BODY, BOLD = Font(name=F, size=10), Font(name=F, size=10, bold=True)
SEC = Font(name=F, bold=True, size=12, color="1F4E78")
NOTE = Font(name=F, size=9, italic=True, color="595959")
NUM, LECH, DATE, DTM = "#,##0", "#,##0;[Red]-#,##0;0", "dd/mm/yyyy", "dd/mm/yyyy hh:mm"
OK, BAD, WAIT, WARN, FREEC, INFO = "C6EFCE", "FFC7CE", "EDEDED", "FFEB9C", "DDEBF7", "F2F2F2"
GFILL = {"SMP": "7030A0", "CK": "2E75B6", "DTTM": "548235", "Free": "808080", "": "1F4E78"}
STATUS_COLOR = {TT_OK: OK, TT_THIEU: BAD, TT_CHUA: BAD, TT_DU: WARN, TT_NOP_THIEU: BAD, TT_NOP_DU: WARN,
                TT_CHO: WAIT, TT_TRUOC: INFO, TT_FREE: FREEC, TT_NHO: OK}
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP = Alignment(vertical="top", wrap_text=True)
HT_SHOW = {"FREE": "Free"}


def hdr(ws, row, col, text, color="1F4E78"):
    c = ws.cell(row, col, text)
    c.font, c.fill, c.alignment = HF, PatternFill("solid", fgColor=color), CENTER
    return c


def put(ws, r, c, v, fmt=None, font=BODY, align=None):
    if v is pd.NaT or (isinstance(v, float) and pd.isna(v)):
        v = None
    if isinstance(v, pd.Timestamp):
        v = v.to_pydatetime()
    cell = ws.cell(r, c, v)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if align:
        cell.alignment = align
    return cell


def widths(ws, ws_list):
    for j, w in enumerate(ws_list, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def cf_status(ws, rng, col, first):
    for k, v in STATUS_COLOR.items():
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${col}{first}="{k}"'],
                                                       fill=PatternFill("solid", bgColor=v)))


def add_table(ws, name, ref):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    ws.add_table(t)


# ---- Chi tiet bill: 1 dong = 1 bill KAS
BILL_HEAD = ["Ngày bán", "POS", "Bill", "Giờ đóng bill", "Hình thức", "Tổng bill", "Thẻ thành viên", "Phải thu",
             "Đã thu", "Chênh lệch", "Trạng thái", "Tiền về từ", "SMP về ACB", "Ghi chú KAS", "Ghi chú đối soát"]


def sheet_chi_tiet(wb, det):
    ws = wb.create_sheet("Chi tiet bill")
    for j, h in enumerate(BILL_HEAD, 1):
        hdr(ws, 1, j, h)
    ws.row_dimensions[1].height = 30
    for i, (_, r) in enumerate(det.iterrows(), 2):
        free = r["HT"] == "FREE"
        da = None if r["KQ"] in (TT_CHO, TT_TRUOC) else r["DaThu"]
        vals = [(r["NgayDT"], DATE), (r["POS"], None), (r["Bill"], None), (r["Close"], DTM),
                (HT_SHOW.get(r["HT"], r["HT"]), None), (r["Tổng thanh toán"], NUM), (r["Tiền thẻ VIP"], NUM),
                (0 if free else r["ThucThu"], NUM), (0 if free else da, NUM), (f'=IF(I{i}="","",I{i}-H{i})', LECH),
                (r["KQ"], None), (r["Nguon"], None), (r["VeACB"], None),
                (None if pd.isna(r["Ghi chú"]) else str(r["Ghi chú"]).strip(), None), (r["Note"], None)]
        for j, (v, fmt) in enumerate(vals, 1):
            put(ws, i, j, v, fmt)
    last = len(det) + 1
    add_table(ws, "tblBill", f"A1:O{last}")
    ws.freeze_panes = "D2"
    cf_status(ws, f"K2:K{last}", "K", 2)
    ws.conditional_formatting.add(f"M2:M{last}", FormulaRule(formula=['ISNUMBER(SEARCH("quá hạn",$M2))'],
                                                            fill=PatternFill("solid", bgColor=BAD)))
    widths(ws, [11, 6, 11, 16, 8, 13, 11, 13, 13, 12, 15, 40, 22, 12, 60])
    return last


# ---- Tien mat: POS cong don theo ngay ban, nop 1 lan
def sheet_tien_mat(wb, tm, names):
    ws = wb.create_sheet("Tien mat")
    put(ws, 1, 1, "TIỀN MẶT (DTTM) – POS cộng dồn theo ngày bán rồi nộp vào ACB", font=SEC)
    put(ws, 2, 1, "Bill tiền mặt = bill không có trên SMP và không có tiền CK trên ACB. Đối chiếu theo tổng POS / ngày bán.",
        font=NOTE)
    heads = ["Ngày bán", "POS", "Chi nhánh", "Số bill TM", "Tiền mặt KAS", "POS đã nộp", "Lệch (nộp − KAS)",
             "Trạng thái", "Các lần nộp ACB", "Ghi chú"]
    for j, h in enumerate(heads, 1):
        hdr(ws, 4, j, h, GFILL["DTTM"])
    ws.row_dimensions[4].height = 30
    for i, (_, r) in enumerate(tm.iterrows(), 5):
        vals = [(r["NgayDT"], DATE), (r["POS"], None), (names.get(r["POS"], ""), None), (r["SoBill"], NUM),
                (r["KAS"], NUM), (r["Nop"], NUM), (f"=F{i}-E{i}", LECH), (r["TT"], None), (r["LanNop"], None),
                (r["Ghi"], None)]
        for j, (v, fmt) in enumerate(vals, 1):
            put(ws, i, j, v, fmt)
    last = max(len(tm) + 4, 5)
    add_table(ws, "tblTienMat", f"A4:J{last}")
    ws.freeze_panes = "C5"
    cf_status(ws, f"H5:H{last}", "H", 5)
    widths(ws, [11, 6, 24, 9, 14, 14, 14, 15, 70, 45])
    return last


def sheet_smp(wb, batches):
    ws = wb.create_sheet("SMP ve ACB")
    put(ws, 1, 1, "SMP chuyển tiền thẻ về ACB 317806688", font=SEC)
    put(ws, 2, 1, "Mỗi đợt trong file mail SMP_CK khớp với dòng 'SMP THANH TOAN' trên ACB theo số tiền. Giao dịch quyết "
                  "toán ngày D → chuyển ngày làm việc kế tiếp (T6, T7, CN dồn sang T2). Cột P1–P9 dùng cho CTNB SMP.",
        font=NOTE)
    heads = ["Loại", "Ngày chuyển", "Số GD", "Tiền SMP", "ACB nhận", "Ngày ACB", "Lệch", "Trạng thái"] + \
            [f"P{i}" for i in range(1, 10)]
    for j, h in enumerate(heads, 1):
        hdr(ws, 4, j, h, GFILL["SMP"])
    ws.row_dimensions[4].height = 30
    for i, (_, r) in enumerate(batches.iterrows(), 5):
        vals = [(r["Loai"], None), (r["Ngay"], DATE), (r.get("SoGD"), NUM), (r.get("Tien"), NUM), (r.get("ACB"), NUM),
                (r.get("NgayACB"), DTM), (f'=IF(OR(D{i}="",E{i}=""),"",E{i}-D{i})', LECH), (r["TT"], None)] + \
               [(r.get(f"P{k}"), NUM) for k in range(1, 10)]
        for j, (v, fmt) in enumerate(vals, 1):
            put(ws, i, j, v, fmt)
        col = OK if r["TT"] == "Đã về ACB" else BAD if str(r["TT"]).startswith(("Quá hạn", "Chưa thấy")) else WAIT
        ws.cell(i, 8).fill = PatternFill("solid", fgColor=col)
    widths(ws, [28, 12, 8, 15, 15, 16, 10, 30] + [12] * 9)
    ws.freeze_panes = "B5"


def sheet_chua_khop(wb, un):
    ws = wb.create_sheet("Tien ve chua khop")
    for j, h in enumerate(["Ngày GD", "Nguồn", "POS", "Nội dung", "Số tiền", "Loại", "Gợi ý"], 1):
        hdr(ws, 1, j, h)
    for i, (_, r) in enumerate(un.iterrows(), 2):
        for j, (k, fmt) in enumerate([("GD", DTM), ("Nguon", None), ("POS", None), ("ND", None), ("Tien", NUM),
                                      ("Loai", None), ("Note", None)], 1):
            put(ws, i, j, r[k], fmt)
    last = max(len(un) + 1, 2)
    add_table(ws, "tblChuaKhop", f"A1:G{last}")
    ws.freeze_panes = "A2"
    widths(ws, [16, 7, 6, 75, 13, 24, 26])


def sheet_can_xu_ly(wb, todo):
    ws = wb.create_sheet("Can xu ly", 1)
    n_can = int((todo["Muc"] == "Cần xử lý").sum())
    put(ws, 1, 1, f"VIỆC CẦN XỬ LÝ — {n_can} cần xử lý, {len(todo) - n_can} lưu ý", font=Font(name=F, bold=True, size=14))
    put(ws, 2, 1, "Lọc theo cột Nhóm. Cần xử lý = bill/tiền chưa khớp. Lưu ý = đã khớp hoặc script đã tự xử lý, "
                  "nên xem lại. Ghi kết quả vào cột vàng.", font=NOTE)
    heads = ["Mức", "Nhóm", "Ngày", "POS", "Bill", "Số tiền", "Vấn đề", "Gợi ý xử lý", "Kết quả xử lý"]
    for j, h in enumerate(heads, 1):
        hdr(ws, 4, j, h)
    for i, (_, t) in enumerate(todo.iterrows(), 5):
        put(ws, i, 1, t["Muc"], align=WRAP).fill = PatternFill("solid", fgColor=BAD if t["Muc"] == "Cần xử lý" else WARN)
        put(ws, i, 2, t["Nhom"], align=WRAP)
        put(ws, i, 3, t["Ngay"], DATE, align=WRAP)
        put(ws, i, 4, t["POS"], align=WRAP)
        put(ws, i, 5, t["Bill"], align=WRAP)
        put(ws, i, 6, t["Tien"], LECH, align=WRAP)
        put(ws, i, 7, t["VanDe"], align=WRAP)
        put(ws, i, 8, t["Huong"], align=WRAP)
        ws.cell(i, 9).fill = PatternFill("solid", fgColor="FFFF00")
        ws.row_dimensions[i].height = 15 * max(1, -(-len(str(t["VanDe"])) // 60), -(-len(str(t["Huong"])) // 50))
    last = max(len(todo) + 4, 5)
    add_table(ws, "tblViec", f"A4:I{last}")
    widths(ws, [11, 27, 11, 6, 18, 13, 62, 52, 22])
    ws.freeze_panes = "A5"


def sheet_tong_quan(ws, det, tm, todo, batches, meta, names, last_b, last_t):
    B, T, V = "'Chi tiet bill'!", "'Tien mat'!", "'Can xu ly'!"
    rb = lambda col: f"{B}${col}$2:${col}${last_b}"
    rt = lambda col: f"{T}${col}$5:${col}${last_t}"
    loi = '{"' + '","'.join([TT_THIEU, TT_CHUA, TT_DU]) + '"}'
    widths(ws, [9, 25] + [12.5] * 30)
    put(ws, 1, 1, "ĐỐI SOÁT THU TIỀN BILL KAS — bill đã bán đã thu tiền chưa?", font=Font(name=F, bold=True, size=15))
    put(ws, 2, 1, f"Bill KAS {meta['kas_start']:%d/%m} – {meta['kas_end']:%d/%m/%Y}  ·  Sao kê ACB "
                  f"{meta['acb_start']:%d/%m %H:%M} → {meta['acb_cut']:%d/%m %H:%M}  ·  SMP {meta['smp_start']:%d/%m} → "
                  f"{meta['smp_cut']:%d/%m %H:%M}  ·  File mail SMP_CK đến đợt {meta['ck_last']:%d/%m}", font=NOTE)
    put(ws, 3, 1, "Hình thức: SMP = có trên SmartPay · CK = có tiền CK trên ACB (KAS ghi CK) · DTTM = còn lại, tiền mặt "
                  "POS nộp gộp theo ngày · Free = bill KOC/Test/R&D (ghi chú KAS) không thu tiền.", font=NOTE)

    # ---- A. ket qua theo hinh thuc
    r = 5
    put(ws, r, 1, "A. KẾT QUẢ THU TIỀN THEO HÌNH THỨC", font=SEC)
    r += 1
    heads = ["Hình thức", "", "Số bill", "Phải thu", "Đã thu đủ", "Chưa thu đủ", "Tiền lệch", "Chờ sao kê", "Trước kỳ",
             "Free"]
    for j, h in enumerate(heads, 1):
        hdr(ws, r, j, h)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    h0 = r + 1
    for k, (code, ten) in enumerate([("SMP", "SMP – cà thẻ"), ("CK", "CK – chuyển khoản ACB"),
                                     ("DTTM", "DTTM – tiền mặt"), ("Free", "Free – KOC/Test/R&D")]):
        i = h0 + k
        put(ws, i, 1, ten, font=BOLD)
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
        ws.cell(i, 1).fill = PatternFill("solid", fgColor=GFILL[code])
        ws.cell(i, 1).font = Font(name=F, size=10, bold=True, color="FFFFFF")
        e = f'{rb("E")},"{code}"'
        put(ws, i, 3, f"=COUNTIFS({e})", NUM)
        put(ws, i, 4, f"=SUMIFS({rb('H')},{e})", NUM)
        if code == "DTTM":
            put(ws, i, 5, f'=COUNTIFS({e},{rb("K")},"{TT_OK}")+COUNTIFS({e},{rb("K")},"{TT_NHO}")', NUM)
            put(ws, i, 6, f'=COUNTIFS({e},{rb("K")},"{TT_NOP_THIEU}")+COUNTIFS({e},{rb("K")},"{TT_NOP_DU}")', NUM)
            put(ws, i, 7, f'=SUMIFS({rt("G")},{rt("H")},"{TT_NOP_THIEU}")+SUMIFS({rt("G")},{rt("H")},"{TT_NOP_DU}")', LECH)
        else:
            put(ws, i, 5, f'=COUNTIFS({e},{rb("K")},"{TT_OK}")+COUNTIFS({e},{rb("K")},"{TT_NHO}")', NUM)
            put(ws, i, 6, f"=SUMPRODUCT(COUNTIFS({e},{rb('K')},{loi}))", NUM)
            put(ws, i, 7, f"=SUMPRODUCT(SUMIFS({rb('J')},{e},{rb('K')},{loi}))", LECH)
        put(ws, i, 8, f'=COUNTIFS({e},{rb("K")},"{TT_CHO}")', NUM)
        put(ws, i, 9, f'=COUNTIFS({e},{rb("K")},"{TT_TRUOC}")', NUM)
        put(ws, i, 10, f'=COUNTIFS({e},{rb("K")},"{TT_FREE}")', NUM)
    tr = h0 + 4
    put(ws, tr, 1, "Tổng", font=BOLD)
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=2)
    for j in range(3, 11):
        L = get_column_letter(j)
        put(ws, tr, j, f"=SUM({L}{h0}:{L}{tr - 1})", LECH if j == 7 else NUM, BOLD)
    ws.conditional_formatting.add(f"F{h0}:F{tr}", FormulaRule(formula=[f"F{h0}>0"], fill=PatternFill("solid", bgColor=BAD)))
    put(ws, tr + 1, 1, "Chưa thu đủ = Chưa thu + Thu thiếu + Thu dư (DTTM: số bill của các ngày POS nộp thiếu). "
                       "Tiền lệch âm = còn thiếu. Bill DTTM không chia tiền theo bill, xem sheet Tien mat.", font=NOTE)

    # ---- B. bang POS x ngay
    r = tr + 4
    put(ws, r, 1, "B. BẢNG POS × NGÀY BÁN", font=SEC)
    put(ws, r + 1, 1, "✓ = mọi bill đã thu đủ  ·  chờ = còn bill chờ sao kê  ·  số = tiền lệch (âm = thiếu)  ·  "
                      "'n lệch' = có lệch nhưng bù trừ nhau = 0  ·  Free / trước kỳ không tính là lệch", font=NOTE)
    r += 2
    days = sorted(set(det["NgayDT"]) | set(tm["NgayDT"]))
    poss = sorted(set(det["POS"]))
    hdr(ws, r, 1, "POS")
    hdr(ws, r, 2, "Chi nhánh")
    for j, d in enumerate(days, 3):
        hdr(ws, r, j, pd.Timestamp(d).to_pydatetime()).number_format = "dd/mm"
    g0 = r + 1
    for i, p in enumerate(poss, g0):
        put(ws, i, 1, p, font=BOLD)
        put(ws, i, 2, names.get(p, ""))
        for j, d in enumerate(days, 3):
            L = get_column_letter(j)
            kb = f'{rb("B")},$A{i},{rb("A")},{L}${r}'
            kt = f'{rt("B")},$A{i},{rt("A")},{L}${r}'
            nloi = (f"SUMPRODUCT(COUNTIFS({kb},{rb('K')},{loi}))+COUNTIFS({kt},{rt('H')},\"{TT_NOP_THIEU}\")"
                    f"+COUNTIFS({kt},{rt('H')},\"{TT_NOP_DU}\")")
            tien = f"(SUMPRODUCT(SUMIFS({rb('J')},{kb},{rb('K')},{loi}))+SUMIFS({rt('G')},{kt},{rt('H')},\"{TT_NOP_THIEU}\")" \
                   f"+SUMIFS({rt('G')},{kt},{rt('H')},\"{TT_NOP_DU}\"))"
            cho = f'COUNTIFS({kb},{rb("K")},"{TT_CHO}")+COUNTIFS({kt},{rt("H")},"{TT_CHO}")'
            f = (f'=IF(COUNTIFS({kb})+COUNTIFS({kt})=0,"",IF({nloi}>0,IF(ABS({tien})>=1,{tien},{nloi}&" lệch"),'
                 f'IF({cho}>0,"chờ","✓")))')
            put(ws, i, j, f, LECH, align=Alignment(horizontal="center"))
    g1 = g0 + len(poss) - 1
    grid = f"C{g0}:{get_column_letter(2 + len(days))}{g1}"
    ws.conditional_formatting.add(grid, FormulaRule(formula=[f'C{g0}="✓"'], fill=PatternFill("solid", bgColor=OK)))
    ws.conditional_formatting.add(grid, FormulaRule(formula=[f'C{g0}="chờ"'], fill=PatternFill("solid", bgColor=WAIT)))
    ws.conditional_formatting.add(grid, FormulaRule(formula=[f'AND(C{g0}<>"",C{g0}<>"✓",C{g0}<>"chờ")'],
                                                   fill=PatternFill("solid", bgColor=BAD)))
    for j in range(3, 3 + len(days)):
        ws.column_dimensions[get_column_letter(j)].width = 11

    # ---- C. viec can lam
    r = g1 + 3
    put(ws, r, 1, "C. VIỆC CẦN LÀM (chi tiết ở sheet 'Can xu ly', lọc theo cột Nhóm)", font=SEC)
    r += 1
    for j, h in enumerate(["Nhóm", "", "Cần xử lý", "Lưu ý", "Số tiền"], 1):
        hdr(ws, r, j, h)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    nhoms = sorted(set(todo["Nhom"])) if len(todo) else []
    last_v = max(len(todo) + 4, 5)
    rv = lambda col: f"{V}${col}$5:${col}${last_v}"
    for k, nh in enumerate(nhoms, r + 1):
        put(ws, k, 1, nh)
        ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=2)
        put(ws, k, 3, f'=COUNTIFS({rv("B")},A{k},{rv("A")},"Cần xử lý")', NUM)
        put(ws, k, 4, f'=COUNTIFS({rv("B")},A{k},{rv("A")},"Lưu ý")', NUM)
        put(ws, k, 5, f'=SUMIFS({rv("F")},{rv("B")},A{k},{rv("A")},"Cần xử lý")', LECH)
    if nhoms:
        ws.conditional_formatting.add(f"C{r + 1}:C{r + len(nhoms)}",
                                      FormulaRule(formula=[f"C{r + 1}>0"], fill=PatternFill("solid", bgColor=BAD)))
    ws.freeze_panes = "C1"
    ws.sheet_view.zoomScale = 90


# ================================================================== XUAT FILE IMPORT MISA
H_TK = ['Nộp vào TK', 'Ngày hạch toán (*)', 'Ngày chứng từ (*)', 'Số chứng từ (*)', 'Mã đơn vị', 'Mã đối tượng ',
        'Mã khoản mục chi phí', 'TK Nợ (*)', 'Số tiền', 'Diễn giải lý do thu', 'Diễn giải (hạch toán)', 'TK Có (*)',
        'Mã đối tượng (hạch toán)', 'Mã thống kê', 'Lý do thu']
W_TK = [10.5, 11.8, 10.4, 18.2, 9.8, 12.4, 13.4, 13.0, 12.5, 38.8, 31.2, 13.0, 12.2, 13.8, 32.2]
H_SMP = ['Ngày hạch toán (*)', 'Ngày chứng từ (*)', 'Số chứng từ (*)', 'Mã đơn vị', 'Mã đối tượng ',
         'Mã khoản mục chi phí', 'TK Nợ (*)', 'TK Có (*)', 'Số tiền', 'Diễn giải lý do thu', 'Diễn giải (hạch toán)',
         'Mã đối tượng (hạch toán)', 'Mã thống kê', 'Nộp vào TK', 'Lý do thu', 'Tên đối tượng', 'Địa chỉ',
         'Mở tại ngân hàng', 'Mã nhân viên thu', 'Loại tiền', 'Tỷ giá', 'Quy đổi', 'Số khế ước đi vay',
         'Số khế ước cho vay', 'Mã đối tượng THCP', 'Mã công trình', 'Số đơn đặt hàng', 'Số đơn mua hàng',
         'Số hợp đồng mua', 'Số hợp đồng bán', 'CP không hợp lý']
W_SMP = [16.4, 16.4, 18.8, 10.5, 15.0, 13.4, 11.5, 9.2, 14.2, 40.8, 18.6, 15.0, 11.8, 16.2, 32.2] + [13] * 16
H_CTNB = ['Ngày hạch toán (*)', 'Ngày chứng từ (*)', 'Số tiền', 'Số chứng từ (*)', 'TK Có (*)', 'Mã thống kê',
          'Lý do chuyển', 'Diễn giải (hạch toán)', 'Mã khoản mục chi phí', 'Số tài khoản đi (*)',
          'Số tài khoản đến (*)', 'TK Nợ (*)', 'Mã đơn vị']
W_CTNB = [13.0, 11.1, 14.4, 19.2, 14.5, 10.8, 37.6, 37.1, 11.2, 16.2, 8.8, 9.0, 13.0]
_TAIL = ['Tên đối tượng', 'Mã đối tượng THCP', 'Người nhận', 'Địa chỉ', 'Mã nhân viên', 'Số lượng chứng từ kèm theo',
         'Loại tiền', 'Tỷ giá', 'Quy đổi']
_TAX = ['Số khế ước đi vay', 'Số khế ước cho vay', 'Nghiệp vụ', 'Mã công trình', 'Số đơn đặt hàng', 'Số đơn mua hàng',
        'Số hợp đồng mua', 'Số hợp đồng bán', 'CP không hợp lý', 'Hạch toán gộp nhiều hóa đơn', 'Diễn giải thuế',
        'Có hóa đơn', 'Giá trị HHDV chưa thuế', '% thuế GTGT', '% thuế suất KHAC', 'Tiền thuế GTGT',
        'Tiền thuế GTGT quy đổi', 'TK thuế GTGT', 'Ngày hóa đơn', 'Số hóa đơn', 'Mẫu số HĐ', 'Ký hiệu HĐ',
        'Nhóm HHDV mua vào', 'Mã NCC', 'Tên NCC', 'Mã số thuế NCC']
H_PT = ['Ngày chứng từ (*)', 'Ngày hạch toán (*)', 'Số chứng từ (*)', 'Mã đơn vị', 'Mã đối tượng ',
        'Mã khoản mục chi phí', 'TK Nợ (*)', 'TK Có (*)', 'Số tiền', 'Diễn giải lý do nộp', 'Diễn giải (hạch toán)',
        'Mã đối tượng (hạch toán)', 'Mã thống kê', 'Lý do nộp'] + _TAIL + ['Số TK ngân hàng', 'Tên ngân hàng'] + \
       [x for x in _TAX if x != 'Mã đối tượng THCP']
H_PC = ['Số TK ngân hàng', 'Ngày chứng từ (*)', 'Ngày hạch toán (*)', 'Số chứng từ (*)', 'Mã đơn vị', 'TK Nợ (*)',
        'TK Có (*)', 'Số tiền', 'Diễn giải lý do chi', 'Diễn giải (hạch toán)', 'Mã thống kê', 'Mã khoản mục chi phí',
        'Lý do chi', 'Mã đối tượng ', 'Mã đối tượng (hạch toán)', 'Tên đối tượng', 'Người nhận', 'Địa chỉ',
        'Mã nhân viên', 'Số lượng chứng từ kèm theo', 'Loại tiền', 'Tỷ giá', 'Quy đổi', 'Tên ngân hàng',
        'Số khế ước đi vay', 'Số khế ước cho vay', 'Nghiệp vụ', 'Mã đối tượng THCP', 'Mã công trình',
        'Số đơn đặt hàng', 'Số đơn mua hàng', 'Số hợp đồng mua', 'Số hợp đồng bán', 'CP không hợp lý',
        'Hạch toán gộp nhiều hóa đơn', 'Diễn giải thuế', 'Có hóa đơn', 'Giá trị HHDV chưa thuế', '% thuế GTGT',
        '% thuế suất KHAC', 'Tiền thuế GTGT', 'Tiền thuế GTGT quy đổi', 'TK thuế GTGT', 'Ngày hóa đơn',
        'Số hóa đơn', 'Mẫu số HĐ', 'Ký hiệu HĐ', 'Nhóm HHDV mua vào', 'Mã NCC', 'Tên NCC', 'Mã số thuế NCC']
W_PT = [16.4, 17.8, 15.0, 10.5, 15.0, 13.4, 11.5, 9.2, 12.5, 39.9, 18.6, 15.0, 11.8, 35.9] + [13] * 37
W_PC = [15.4, 14.5, 14.5, 15.0, 10.5, 11.5, 9.2, 16.8, 35.9, 35.9, 11.8, 13.4, 20.0] + [13] * 38
LY_DO_THU = "Thu tiền khách hàng (không theo hóa đơn)"
ACC = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)'
DMY = "[$-14C09]dd/mm/yyyy;@"
HDR_FONT = Font(name=F, bold=True, size=10)
HDR_FILL = PatternFill("solid", fgColor="FFFF00")


def load_master_full(path):
    return _pos_table(path)


def stt_hieu_luc(d):
    """So thu tu ngay hieu luc trong thang = so ngay thu 2 - thu 7 tu mung 1 den ngay d (CN khong co hieu luc)."""
    return sum(1 for k in range(1, d.day + 1) if datetime(d.year, d.month, k).weekday() != 6)


def ma_pos(p):
    return f"P{int(p[1:]):02d}"


def sheet_import(wb, title, headers, widths_, rows, total_col, label=None, label_col=None, first=False):
    ws = wb.active if first else wb.create_sheet(title)
    ws.title = title
    if label:
        ws.cell(1, label_col, label).font = HDR_FONT
    for j, h in enumerate(headers, 1):
        c = ws.cell(2, j, h)
        c.font, c.fill = HDR_FONT, HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 30
    for i, row in enumerate(rows, 3):
        for j, (v, fmt) in enumerate(row, 1):
            if v is None:
                continue
            c = ws.cell(i, j, v.to_pydatetime() if isinstance(v, pd.Timestamp) else v)
            c.font = Font(name=F, size=10)
            if fmt:
                c.number_format = fmt
    L = get_column_letter(total_col)
    c = ws.cell(1, total_col, f"=SUBTOTAL(9,{L}3:{L}{max(len(rows) + 2, 3)})")
    c.font, c.number_format = HDR_FONT, "#,##0"
    if title.startswith("NTTK"):
        ws.cell(1, 11, "Chi tiết hạch toán").font = HDR_FONT
    for j, w in enumerate(widths_, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    return ws


SO_CT_LOAI = [("NTTK_ACB", "NTTK ACB", "ngày hiệu lực"), ("NTTK_SMP", "NTTK SMP", "ngày SMP chuyển"),
              ("CTNB_SMP", "CTNB SMP", "ngày SMP chuyển"), ("PT", "PT", "ngày bán"), ("PC", "PC", "ngày hiệu lực")]
SO_CT_FILE = "SoCT_da_dung.json"


def _doc_so_da_dung(outdir):
    """Doc so chung tu da dung o cac lan truoc: file SoCT_da_dung.json trong cac thu muc ky (cung thu muc cha)."""
    import glob
    import json
    import os
    da = {}
    cha = os.path.dirname(os.path.abspath(outdir))
    cac_file = [f for f in glob.glob(os.path.join(cha, "*", SO_CT_FILE))
                if os.path.dirname(os.path.abspath(f)) != os.path.abspath(outdir)]
    cac_file.append(os.path.join(outdir, SO_CT_FILE))  # thu muc hien tai doc sau cung -> uu tien
    for f in cac_file:
        try:
            with open(f, encoding="utf-8") as fh:
                data = json.load(fh)
        except (OSError, ValueError):
            continue
        for loai, mp in data.items():
            for d, n in mp.items():
                da.setdefault(loai, {})[d] = int(n)
    return da


def _ghi_so_da_dung(outdir, so):
    import json
    import os
    f = os.path.join(outdir, SO_CT_FILE)
    try:
        with open(f, encoding="utf-8") as fh:
            data = json.load(fh)
    except (OSError, ValueError):
        data = {}
    for loai, mp in so.items():
        for d, n in mp.items():
            data.setdefault(loai, {})[f"{d:%Y-%m-%d}"] = int(n)
    with open(f, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1, sort_keys=True)


def chon_so_bat_dau(nhom, goi_y_lich, outdir, so_cli):
    """nhom: {loai: [ngay...]}. Hoi user so bat dau cho tung loai (moi thang 1 lan), ngay dau = so bat dau,
    ngay sau +1; cung ngay -> cung so cho moi POS. Tra ve {loai: {ngay: so}}."""
    da = _doc_so_da_dung(outdir)
    hoi = sys.stdin is not None and sys.stdin.isatty()
    kq, da_in_tieu_de = {}, False
    for loai, ten, loai_ngay in SO_CT_LOAI:
        ngays = sorted(set(nhom.get(loai) or []))
        if not ngays:
            continue
        kq[loai] = {}
        for yymm in sorted({f"{d:%y%m}" for d in ngays}):
            dm = [d for d in ngays if f"{d:%y%m}" == yymm]
            cu = {pd.Timestamp(k): v for k, v in da.get(loai, {}).items() if f"{pd.Timestamp(k):%y%m}" == yymm}
            if dm[0] in cu:
                goi_y, ghi = cu[dm[0]], f"lần trước đã dùng số {cu[dm[0]]} cho ngày {dm[0]:%d/%m}"
            elif any(k < dm[0] for k in cu):
                last_d = max(k for k in cu if k < dm[0])
                goi_y, ghi = cu[last_d] + 1, f"lần trước dùng đến số {cu[last_d]} ngày {last_d:%d/%m}"
            else:
                goi_y, ghi = goi_y_lich[loai](dm[0]), "gợi ý theo lịch"
            if loai in so_cli:
                s = so_cli[loai]
            elif hoi:
                if not da_in_tieu_de:
                    print()
                    print("SỐ BẮT ĐẦU CHỨNG TỪ — xem số tiếp theo trên MISA. Bấm Enter = dùng số gợi ý.")
                    da_in_tieu_de = True
                pv = f"{dm[0]:%d/%m}" + (f"–{dm[-1]:%d/%m}" if len(dm) > 1 else "")
                while True:
                    x = input(f"  {ten:<9} tháng {dm[0]:%m/%Y}, {loai_ngay} {pv} ({len(dm)} ngày) — "
                              f"gợi ý {goi_y} ({ghi}): ").strip()
                    if not x:
                        s = goi_y
                        break
                    if x.isdigit() and int(x) > 0:
                        s = int(x)
                        break
                    print("    Nhập số nguyên dương, hoặc Enter để dùng gợi ý.")
            else:
                s = goi_y
            for i, d in enumerate(dm):
                kq[loai][d] = s + i
    return kq


def xuat_import(det, a, c, un, master, meta, tu, den, outdir, so_cli=None):
    """3 file import: TK (NTTK ACB), SMP (NTTK SMP + CTNB SMP), DTTM (PTTM + PCTM)."""
    acb_cut = meta["acb_cut"]
    a = a.copy()
    a["HL"] = pd.to_datetime(a["Ngày hiệu lực"].astype(str).str.strip(), format="%d/%m/%Y", errors="coerce")
    # Theo sao ke: sao ke co ngay hieu luc nao trong khoang [tu, den] thi lay ngay do
    hl_den = min(den, a["HL"].max())
    hl_le = acb_cut.hour < 23 and hl_den >= pd.Timestamp(acb_cut.date())  # ngay cuoi chua du ca ngay
    M = master
    out, report = {}, []

    def vn(d):
        return f"{d:%d/%m/%Y}"

    # ---------- chon du lieu tung loai
    ck = a[a["Loai"].isin(["CK", "CK không mã bill"]) & a["HL"].between(tu, hl_den)].sort_values(["POS", "HL", "GD"])
    alias = {M.loc[p, "Mã SmartPay"] if "Mã SmartPay" in M.columns else "": p for p in M.index}
    alias.update({f"CN{p[1:]}": p for p in M.index})
    cc_ = c.copy()
    cc_["GD"] = pd.to_datetime(cc_["Ngày phát sinh giao dịch"], errors="coerce")
    cc_["POS"] = cc_["Code"].str[:2].where(cc_["Code"].notna(), cc_["Mã chi nhánh"].astype(str).str.strip().map(alias))
    ngay_dt = det.set_index("Bill")["NgayDT"]
    cc_["NgayBan"] = [ngay_dt.get(x, None) if isinstance(x, str) and x in ngay_dt.index
                      else (g - timedelta(hours=6)).normalize() for x, g in zip(cc_["Code"], cc_["GD"])]
    dots_all = sorted(cc_["NgayCK"].dropna().unique())
    sel = cc_[cc_["NgayCK"].between(tu, den)].sort_values(["NgayCK", "POS", "GD"])
    pt = det[(det["HT"] == "DTTM") & det["NgayDT"].between(tu, den)].sort_values(["NgayDT", "POS", "Close"])
    pc = a[(a["Loai"] == "Nộp TM") & a["HL"].between(tu, hl_den)].sort_values(["POS", "HL", "GD"])
    pc_ok = pc[pc["NgayNop"].notna()]

    # ---------- so chung tu: user nhap so bat dau, cung ngay cung so
    goi_y_lich = {
        "NTTK_ACB": stt_hieu_luc, "PC": stt_hieu_luc, "PT": lambda d: d.day,
        "NTTK_SMP": lambda d: int(max(x.day for x in sel.loc[sel["NgayCK"] == d, "NgayBan"])),
        "CTNB_SMP": lambda d: [x for x in dots_all if pd.Timestamp(x).month == d.month].index(d) + 1,
    }
    nhom = {"NTTK_ACB": list(ck["HL"]), "NTTK_SMP": list(sel["NgayCK"]), "CTNB_SMP": list(sel["NgayCK"]),
            "PT": list(pt["NgayDT"]), "PC": list(pc_ok["HL"])}
    so = chon_so_bat_dau(nhom, goi_y_lich, outdir, so_cli or {})

    # ---------- 1. NTTK ACB (theo ngay hieu luc) = TOAN BO tien CK vao tren sao ke
    rows, can_xn = [], []
    for _, r in ck.iterrows():
        mt = M.loc[r["POS"]]  # theo TK nhan tien
        bill = r["Code"] if isinstance(r["Code"], str) else None
        if bill is None:  # CK khong ghi ma bill -> lay bill goi y (neu co), van dua vao NTTK
            g = un[(un["GD"] == r["GD"]) & (un["Tien"] == r["In"])]["Note"]
            goi_y = g.iloc[0].replace("Có thể là bill ", "") if len(g) and g.iloc[0] else None
            bill = goi_y
            can_xn.append((r, goi_y))
        mb = M.loc[bill[:2]] if bill and bill[:2] in M.index else mt  # theo bill
        hl = vn(r["HL"])
        dg = f"Thu tiền bill {bill}" if bill else "Thu tiền chuyển khoản chưa xác định bill"
        rows.append([(str(r["STK"]).strip(), "@"), (hl, "@"), (hl, "@"),
                     (f"NTTK/ACB/{ma_pos(r['POS'])}/{r['HL']:%y%m}/{so['NTTK_ACB'][r['HL']]}", "@"),
                     (mb["DV"], "@"), (mb["KH"], "@"), (mt["KM"], "@"), (mt["TKCK"], "@"), (int(r["In"]), "#,##0"),
                     (f"Thu tiền bán hàng {mt['DV']} (ACB) ngày {hl}", None), (dg, None),
                     (131, "@"), (mb["KH"], ACC), (mb["DV"], ACC), (LY_DO_THU, None)])
    wb = Workbook()
    sheet_import(wb, "NTTK", H_TK, W_TK, rows, 9, first=True)
    if can_xn:
        ws = wb.create_sheet("Can xac nhan")
        heads = ["Ngày hiệu lực", "Ngày GD", "POS (TK)", "Nội dung", "Số tiền", "Bill đã điền trong NTTK", "Ghi chú"]
        for j, h in enumerate(heads, 1):
            cc = ws.cell(1, j, h)
            cc.font, cc.fill = HDR_FONT, HDR_FILL
        for i, (r, goi_y) in enumerate(can_xn, 2):
            vals = [vn(r["HL"]), r["GD"].to_pydatetime(), r["POS"], str(r["Nội dung giao dịch"]), int(r["In"]),
                    goi_y or "(chưa xác định)",
                    "Bill gợi ý: cùng POS, đúng số tiền, gần giờ đóng bill – kiểm tra lại" if goi_y
                    else "Tìm bill rồi sửa cột 'Diễn giải (hạch toán)' trong sheet NTTK"]
            for j, v in enumerate(vals, 1):
                ws.cell(i, j, v).font = Font(name=F, size=10)
            ws.cell(i, 2).number_format = DTM
            ws.cell(i, 5).number_format = "#,##0"
        widths(ws, [12, 16, 8, 80, 13, 22, 60])
        put(ws, len(can_xn) + 3, 1, "Các khoản CK không ghi mã bill ĐÃ được đưa vào sheet NTTK (để tổng NTTK = tổng CK "
                                    "trên sao kê). Kiểm tra / sửa bill trước khi import.", font=NOTE)
    f_tk = f"{outdir}/IMPORT_TK_{tu:%d}-{hl_den:%d%m%Y}.xlsx"
    wb.calculation.fullCalcOnLoad = True
    wb.save(f_tk)
    out["TK"] = f_tk
    for d, g in ck.groupby("HL"):
        report.append(("NTTK ACB", f"hiệu lực {d:%d/%m}", len(g), int(g["In"].sum()),
                       f"số /{so['NTTK_ACB'][d]}; = tổng CK trên sao kê"
                       + (f"; có {int((g['Loai'] == 'CK không mã bill').sum())} khoản không mã bill"
                          f" ({vnd(g.loc[g['Loai'] == 'CK không mã bill', 'In'].sum())}) – xem sheet 'Can xac nhan'"
                          if (g["Loai"] == "CK không mã bill").any() else "")))
    if hl_le:
        report.append(("Lưu ý", f"hiệu lực {hl_den:%d/%m}", 0, 0,
                       f"Sao kê chỉ đến {acb_cut:%d/%m %H:%M} → ngày {hl_den:%d/%m} mới có một phần. Lần sau tải sao kê "
                       f"tiếp, các dòng {hl_den:%d/%m} đã có trong lần này KHÔNG nhập lại."))

    # ---------- 2. NTTK SMP + CTNB SMP (theo ngay SMP chuyen tien - Ngay CK)
    acb_smp = a[a["Loai"] == "SMP chuyển về"].groupby("NgayCK")["In"].sum()
    rows, rows_ct = [], []
    for _, r in sel.iterrows():
        m = M.loc[r["POS"]]
        d = r["NgayCK"]
        rows.append([(d, "dd/mm/yyyy"), (d, DMY), (f"NTTK/SMP/{ma_pos(r['POS'])}/{d:%y%m}/{so['NTTK_SMP'][d]}", "@"),
                     (m["DV"], "@"), (m["KH"], "@"), (m["KM"], "@"), (m["TKSMP"], "@"), (131, "@"), (int(r["Tien"]), ACC),
                     (f"Thu tiền bán hàng {m['DV']} (SMP) ngày {vn(d)}", None),
                     (f"Thu tiền bill {r['Code']}" if isinstance(r["Code"], str) else f"Thu tiền {r['Mô tả']}", None),
                     (m["KH"], "@"), (m["DV"], "@"), (m["NOPSMP"], "@"), (LY_DO_THU, None)])
    for d, g in sel.groupby("NgayCK"):
        seq = so["CTNB_SMP"][d]
        for p, gp in g.groupby("POS"):
            m = M.loc[p]
            ly = f"SmartPay chuyển tiền ngày  {d:%d.%m.%Y}"
            rows_ct.append([(d, DMY), (d, DMY), (int(gp["Tien"].sum()), "#,##0"), (f"CTNB/SMP/{d:%y%m}/{seq:02d}", None),
                            (m["TKSMP"], None), (m["DV"], None), (ly, None), (ly, None), (m["KMNOP"], "@"),
                            (m["NOPSMP"], "@"), (str(M.loc["P1", "STK"]), "@"), (M.loc["P1", "TKCK"], "@"), (m["DV"], "@")])
        tong = g["Tien"].sum()
        ve = acb_smp.get(d, None)
        report.append(("NTTK SMP + CTNB", f"SMP chuyển {d:%d/%m}", len(g), int(tong),
                       f"số /{so['NTTK_SMP'][d]} và CTNB /{seq:02d}; "
                       + ("khớp dòng SMP trên ACB 317806688" if ve is not None and abs(ve - tong) < 1
                          else "CHƯA thấy trên ACB 317806688" if ve is None else f"ACB nhận {vnd(ve)} – LỆCH")))
    wb = Workbook()
    sheet_import(wb, "NTTK (SMP)", H_SMP, W_SMP, rows, 9, first=True)
    sheet_import(wb, "CTNB_SMP", H_CTNB, W_CTNB, rows_ct, 3, label="CTNB: SMP", label_col=1)
    if len(sel):
        f_smp = f"{outdir}/IMPORT_SMP_{sel['NgayCK'].min():%d}-{sel['NgayCK'].max():%d%m%Y}.xlsx"
        wb.calculation.fullCalcOnLoad = True
        wb.save(f_smp)
        out["SMP"] = f_smp
    con = [d for d in pd.date_range(tu, den) if d.weekday() < 5 and d not in set(sel["NgayCK"])]
    if con:
        report.append(("NTTK SMP + CTNB", "chưa có trong SMP_CK", 0, 0,
                       "Ngày chuyển " + ", ".join(f"{d:%d/%m}" for d in con) + " chưa có file mail SMP"))

    # ---------- 3. DTTM: PTTM (theo ngay ban) + PCTM (theo ngay hieu luc)
    rows_pt = []
    for _, r in pt.iterrows():
        m, d = M.loc[r["POS"]], r["NgayDT"]
        rows_pt.append([(d, DMY), (d, DMY), (f"PT/{ma_pos(r['POS'])}/{d:%y%m}/{so['PT'][d]}", "@"), (m["DV"], "@"),
                        (m["KH"], "@"), (m["KM"], "@"), (m["TKTM"], "@"), ("131", "@"), (int(r["ThucThu"]), ACC),
                        (f"Thu tiền bán hàng {m['DV']} (TM) ngày {vn(d)}", None), (f"Thu tiền bill {r['Bill']}", None),
                        (m["KH"], "@"), (m["DV"], "@"), (LY_DO_THU, None)])
    rows_pc, pc_loi = [], []
    for _, r in pc.iterrows():
        if pd.isna(r["NgayNop"]):
            pc_loi.append(r)
            continue
        m, hl = M.loc[r["POS"]], vn(r["HL"])
        dg = f"{m['DV']} nộp tiền bán hàng ngày {vn(r['NgayNop'])}"
        rows_pc.append([(str(r["STK"]).strip(), None), (hl, DMY), (hl, DMY),
                        (f"PC/{ma_pos(r['POS'])}/{r['HL']:%y%m}/{so['PC'][r['HL']]}", None), (m["DV"], None),
                        (m["TKCK"], None), (m["TKTM"], None), (int(r["In"]), "#,##0"), (dg, None), (dg, None),
                        (m["DV"], ACC), (m["KMNOP"], None), ("Gửi tiền vào ngân hàng", None)])
    wb = Workbook()
    sheet_import(wb, "PTTM_MISA", H_PT, W_PT, rows_pt, 9, label="Phiếu Thu tiền mặt", label_col=1, first=True)
    sheet_import(wb, "PCTM_MISA", H_PC, W_PC, rows_pc, 8, label="Phiếu Chi CTNB POS nộp tiền", label_col=2)
    f_tm = f"{outdir}/IMPORT_DTTM_{tu:%d}-{den:%d%m%Y}.xlsx"
    wb.calculation.fullCalcOnLoad = True
    wb.save(f_tm)
    out["DTTM"] = f_tm
    for loai, ten, _ in [("PT", "PTTM", None), ("PC", "PCTM", None)]:
        mp = so.get(loai, {})
        if mp:
            ds = sorted(mp)
            report.append((ten, ", ".join(f"{d:%d/%m}→/{mp[d]}" for d in ds), 0, 0, ""))
    report.append(("PTTM", f"ngày bán {tu:%d/%m}–{den:%d/%m}", len(rows_pt), int(pt["ThucThu"].sum()), ""))
    report.append(("PCTM", f"hiệu lực {tu:%d/%m}–{hl_den:%d/%m}", len(rows_pc), int(sum(x[7][0] for x in rows_pc)),
                   f"{len(pc_loi)} dòng nộp tiền không đọc được ngày bán" if pc_loi else ""))
    _ghi_so_da_dung(outdir, so)
    return out, report


def _tim_file(thu_muc, ten):
    """Tim file theo ten (khong phan biet hoa thuong), chap nhan .xlsx / .xls / .xlsm."""
    import os
    for f in os.listdir(thu_muc):
        goc, duoi = os.path.splitext(f)
        if goc.strip().lower() == ten.lower() and duoi.lower() in (".xlsx", ".xlsm", ".xls") and not f.startswith("~$"):
            return os.path.join(thu_muc, f)
    return None



def main():
    import os
    import warnings
    warnings.filterwarnings("ignore")
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    args = sys.argv[1:]
    co_import = "--import" in args
    ngay = []
    if co_import:  # kiem tra ngay truoc khi chay
        k = args.index("--import")
        for x in args[k + 1:k + 3]:
            if x.startswith("--"):
                break
            x = x.strip().replace("-", "/").replace(".", "/")
            try:
                ngay.append(pd.Timestamp(datetime.strptime(x, "%d/%m/%Y")))
            except ValueError:
                print(f"Ngày '{x}' không đúng dạng dd/mm/yyyy (ví dụ 11/11/2026).")
                sys.exit(1)
    # --so ACB=9,SMP=10,CTNB=8,PT=11,PC=9 : so bat dau (khong hoi lai)
    so_cli = {}
    if "--so" in args:
        ten_loai = {"ACB": "NTTK_ACB", "SMP": "NTTK_SMP", "CTNB": "CTNB_SMP", "PT": "PT", "PC": "PC"}
        try:
            for cap in args[args.index("--so") + 1].split(","):
                kk, vv = cap.split("=")
                so_cli[ten_loai[kk.strip().upper()]] = int(vv)
        except (IndexError, ValueError, KeyError):
            print("--so phải có dạng ACB=9,SMP=10,CTNB=8,PT=11,PC=9")
            sys.exit(1)
    vi_tri = [x for x in args[:args.index("--import")]] if co_import else args
    if len(vi_tri) >= 6:
        kas, acb, smp, smp_ck, mtk, out = vi_tri[:6]
    else:
        # Che do bam dup: tim 5 file trong thu muc dang chay (hoac thu muc truyen vao)
        thu_muc = vi_tri[0] if vi_tri else os.getcwd()
        ten = ["KAS", "ACB", "SMP", "SMP_CK", "MaThongKe"]
        tim = {t: _tim_file(thu_muc, t) for t in ten}
        thieu = [t for t, f in tim.items() if f is None]
        if thieu:
            print(f"THIẾU FILE trong thư mục {thu_muc}: " + ", ".join(t + ".xlsx" for t in thieu))
            print("Cần đủ 5 file: KAS, ACB, SMP, SMP_CK, MaThongKe")
            sys.exit(1)
        kas, acb, smp, smp_ck, mtk = (tim[t] for t in ten)
        out = os.path.join(thu_muc, "KetQua_DoiChieu.xlsx")
        print("Đang đối chiếu các file trong:", thu_muc)
    if os.path.exists(out):
        try:
            os.rename(out, out)
        except OSError:
            print(f"File {os.path.basename(out)} đang mở trong Excel → đóng file rồi chạy lại.")
            sys.exit(1)
    stk_pos, smp_pos = load_master(mtk)
    b = load_kas(kas)
    year = int(b["Ngay"].dt.year.mode()[0])
    ms = set(b["Ngay"].dt.month)
    months = ms | {((m - 2) % 12) + 1 for m in ms}
    a = load_acb(acb, stk_pos, year, months)
    s, s_other = load_smp_all(smp, smp_pos)
    c = load_smp_ck(smp_ck)
    tm, det, un, batches, todo, meta = doi_chieu(b, a, s, s_other, c)
    names = b.drop_duplicates("POS").set_index("POS")["Tên chi nhánh"].to_dict()
    wb = Workbook()
    ws = wb.active
    ws.title = "Tong quan"
    last_b = sheet_chi_tiet(wb, det)
    last_t = sheet_tien_mat(wb, tm, names)
    sheet_smp(wb, batches)
    sheet_chua_khop(wb, un)
    sheet_can_xu_ly(wb, todo)
    sheet_tong_quan(ws, det, tm, todo, batches, meta, names, last_b, last_t)
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    n_can = int((todo["Muc"] == "Cần xử lý").sum()) if len(todo) else 0
    print(f"XONG → {out}")
    print(f"{n_can} việc cần xử lý, {len(todo) - n_can} lưu ý (xem sheet Can xu ly).")
    if "--import" in args:
        if not ngay:
            tu, den = meta["kas_start"], meta["kas_end"]
        else:
            tu, den = ngay[0], ngay[-1]
        if den < tu:
            tu, den = den, tu
        print()
        print(f"TẠO FILE IMPORT MISA {tu:%d/%m/%Y} – {den:%d/%m/%Y}")
        files, report = xuat_import(det, a, c, un, load_master_full(mtk), meta, tu, den,
                                    os.path.dirname(os.path.abspath(out)), so_cli)
        print()
        for loai, pham_vi, so_dong, tien, ghi_chu in report:
            dong = f"  {loai:<16} {pham_vi:<24}"
            if so_dong:
                dong += f" {so_dong:>4} dòng  {vnd(tien):>14}"
            print(dong + (f"   {ghi_chu}" if ghi_chu else ""))
        for f in files.values():
            print("  ->", os.path.basename(f))


if __name__ == "__main__":
    main()
