"""Doi soat doanh thu KAS voi tien ve thuc te - chi can 3 file: KAS, ACB, SMP (khong can MaThongKe / SMP_CK).

    Cach 1: dat doi_soat_doanh_thu.py + Chay_DoiSoat.bat vao thu muc co KAS.xlsx, ACB.xlsx, SMP.xlsx roi bam dup .bat
            -> ra KetQua_DoiSoat.xlsx cung thu muc.
    Cach 2: python doi_soat_doanh_thu.py [THU_MUC]

Nguyen tac: moi bill KAS da ban -> tien da ve chua? KAS tu tach hinh thuc cua tung bill:
    Tien khach tra  = tien mat (DTTM)  -> doi voi dong ACB 'DTTM' (POS nop tien mat), theo POS x ngay ban
    Chuyen khoan    = CK hoac SMP      -> doi voi dong ACB 'CK' (theo ma bill) + giao dich SmartPay (ma bill trong Mo ta)
    The VIP         = khong co tien ve (chi thong ke)

Sheet:
    Tong quan       : bang POS - doanh thu KAS theo hinh thuc / tien da ve / chenh lech
    Can xu ly       : danh sach viec can xu ly + goi y bill / dong tien co the khop
    Chi tiet bill   : 1 dong = 1 bill KAS (chi nhanh, ngay, tien bill, tien thuc thu, chenh lech)
    Bill dac biet   : bill the thanh vien / voucher / 0d / marketing
    DoiTru CK       : 1 dong = 1 dong sao ke ACB CK x bill  (xep theo bill + ngay -> doi tru chung tu tren MISA)
    DoiTru TM       : 1 dong = 1 lan POS nop tien mat x bill tien mat (phan bo lan luot theo gio dong bill)
    DoiTru SMP      : 1 dong = 1 giao dich SmartPay x bill
    Tien mat        : POS x ngay ban - tien mat KAS vs tien POS nop
    Tien ve chua khop: dong ACB / SMP chua gan duoc bill
"""
import os
import re
import sys
from datetime import datetime, timedelta

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BILL_RE = r"(?<![A-Z0-9])(P\d{7})(?!\d)"
LAM_TRON = 1000          # lech <= 1.000d -> coi nhu du (khach CK lam tron, nop le)
SO_NGAY_GOI_Y = 5        # tien ve trong vong N ngay sau ngay ban moi goi y
GIO_CHOT = 5             # bill dong truoc 5h sang -> tinh doanh thu ngay hom truoc

OK, NHO, THIEU, CHUA, DU, TRUNG = "Đã thu đủ", "Đủ – lệch nhỏ", "Thu thiếu", "Chưa thu", "Thu dư", "Thu trùng (CK + SMP)"
CHO, FREE, VIP = "Chờ sao kê", "Free / 0đ", "Thẻ VIP"
KHONG_THU = "Không thu (Marketing/KOC)"   # bill marketing / KOC / R&D: khong co tien ve, khong phai loi
TT_LOI = {THIEU, CHUA, DU, TRUNG}
FREE_RE = r"\bKOC\b|TEST|R\s*&\s*D|\bRND\b|\bFREE\b|MI[EỄ]N PH[IÍ]|MARKETING|\bMKT\b"


# ------------------------------------------------------------------ tien ich
def vnd(x):
    return f"{x:,.0f}".replace(",", ".")


def _ma_bill(s):
    """Tat ca ma bill trong chuoi (bo khoang trang trong ma: 'P4020 541' -> P4020541)."""
    t = re.sub(r"(?<=P\d)(\d*)\s+(?=\d)", r"\1", str(s).upper())
    return list(dict.fromkeys(re.findall(BILL_RE, t)))


def lech_ma(x, y):
    """So ky tu khac nhau giua 2 ma bill (Levenshtein) - de bat ma go sai 1-2 so."""
    x, y = str(x), str(y)
    d = list(range(len(y) + 1))
    for i, cx in enumerate(x, 1):
        p, d[0] = d[0], i
        for j, cy in enumerate(y, 1):
            p, d[j] = d[j], min(d[j] + 1, d[j - 1] + 1, p + (cx != cy))
    return d[-1]


def clean_note(s):
    s = re.sub(r"^MBVCB\.[\d.]+", "", str(s).upper())
    return re.split(r"(?:-GD-| GD | FT\d|\.CT TU)", s)[0]


def ngay_ban_nop(s, gd):
    """Ngay ban ghi trong noi dung nop tien mat (11.11.26, 1111, 111, 11126, 7112026, DT1211, 21 11 ...).
    Chi nhan ngay nam trong 0-6 ngay truoc ngay nop. Khong co ngay -> nop truoc 12h tinh doanh thu hom truoc."""
    if pd.isna(gd):
        return None, None
    t = clean_note(s)
    t = re.sub(r"(?<![\d.,])\d{1,3}(?:[.,]\d{3})+(?![\d.,])", " ", t)      # so tien 1.169.880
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
                    if x == ngay_gd and gd.hour < 6:
                        return x - timedelta(days=1), "nội dung (nộp rạng sáng → hôm trước)"
                    return x, "nội dung"
    return (ngay_gd - timedelta(days=1) if gd.hour < 12 else ngay_gd), "giờ nộp (nội dung không ghi ngày)"


def tim_file(thu_muc, ten):
    for f in sorted(os.listdir(thu_muc)):
        g, e = os.path.splitext(f)
        if g.lower() == ten.lower() and e.lower() in (".xlsx", ".xlsm", ".xls") and not f.startswith("~$"):
            return os.path.join(thu_muc, f)
    return None


def bill_marketing(thu_muc):
    """Bill khong thu tien tu bao cao doanh thu lam tay (*BAO CAO DOANH THU*.xlsx, sheet Note, Type = MARKETING/KOC/R&D).
    KAS hay thieu ghi chu nen lay them tu bao cao. Khong co file -> rong."""
    out = {}
    for f in sorted(os.listdir(thu_muc)):
        if "BAO CAO DOANH THU" in f.upper() and f.lower().endswith((".xlsx", ".xlsm")) and not f.startswith("~$"):
            try:
                n = pd.read_excel(os.path.join(thu_muc, f), sheet_name="Note", dtype=str)
            except Exception:
                continue
            if not {"Type", "Mã bill"} <= set(n.columns):
                continue
            n = n[n["Type"].fillna("").str.upper().str.contains(FREE_RE)]
            for x, g in zip(n["Mã bill"], n.get("Ghi chú (dòng gốc)", n["Type"])):
                if isinstance(x, str) and re.fullmatch(r"P\d{7}", x.strip().upper()):
                    out[x.strip().upper()] = f"{f}: {g}"
    return out


# ------------------------------------------------------------------ doc file
def load_kas(path):
    k = pd.read_excel(path, header=3)
    b = k[k["Bill"].notna()].copy()
    b["Bill"] = b["Bill"].astype(str).str.strip().str.upper()
    b["POS"] = b["Bill"].str[:2]
    b["NgayKAS"] = pd.to_datetime(b["Ngày"], format="%d/%m/%Y")
    b["Close"] = pd.to_datetime(b["Ngày"] + " " + b["Close hour"].astype(str), format="%d/%m/%Y %H:%M:%S",
                                errors="coerce")
    # Ngay kinh doanh: bill dong sau 0h (truoc GIO_CHOT) thuoc ca hom truoc - KAS ghi theo ngay dong bill
    b["Ngay"] = (b["Close"] - timedelta(hours=GIO_CHOT)).dt.normalize().fillna(b["NgayKAS"])
    for c in ["Tổng thanh toán", "Tiền khách trả", "Chuyển khoản", "Tiền thẻ VIP", "Khách nợ", "Credit Card/ATM",
              "Tiền voucher", "Khác"]:
        b[c] = pd.to_numeric(b.get(c, 0), errors="coerce").fillna(0)
    b["TM"] = b["Tiền khách trả"]
    b["CKSMP"] = b["Chuyển khoản"] + b["Credit Card/ATM"]
    b["KhacHT"] = b["Tiền thẻ VIP"] + b["Khách nợ"] + b["Tiền voucher"] + b["Khác"]
    b["Ghi chú"] = b["Ghi chú"].fillna("").astype(str)
    return b.sort_values(["POS", "Close"]).reset_index(drop=True)


def load_acb(path):
    a = pd.read_excel(path, header=1, dtype=str)
    a = a.rename(columns={a.columns[0]: "STK"})
    a = a[a["STK"].notna() & a["STK"].str.strip().str.match(r"^\d+$")].copy()
    a["STK"] = a["STK"].str.strip()
    a["In"] = pd.to_numeric(a["Số tiền gửi vào"], errors="coerce").fillna(0)
    a["Out"] = pd.to_numeric(a["Số tiền rút ra"], errors="coerce").fillna(0)
    a["GD"] = pd.to_datetime(a["Ngày giao dịch"], format="%d/%m/%Y %H:%M:%S", errors="coerce")
    a["HL"] = pd.to_datetime(a["Ngày hiệu lực"], format="%d/%m/%Y", errors="coerce")
    a["ND"] = a["Nội dung giao dịch"].fillna("").astype(str)
    for c in ["Hình thức", "POS", "Bill", "Ghi chú"]:
        if c not in a.columns:
            a[c] = None
    a["HT"] = a["Hình thức"].fillna("").astype(str).str.strip().str.upper()
    # POS chua dien -> lay POS chiem da so cua cung so tai khoan
    pos_tk = a.dropna(subset=["POS"]).groupby("STK")["POS"].agg(lambda s: s.mode()[0]).to_dict()
    a["POS"] = a["POS"].fillna(a["STK"].map(pos_tk))
    # Hinh thuc chua dien -> tu phan loai
    tu = (a["HT"] == "") & (a["In"] > 0)
    a.loc[tu & a["ND"].str.upper().str.contains("SMP THANH TOAN"), "HT"] = "SMP"
    a.loc[tu & (a["HT"] == "") & a["ND"].map(lambda t: bool(_ma_bill(t))), "HT"] = "CK"
    a.loc[tu & (a["HT"] == "") & a["ND"].str.upper().str.contains("NOP|DOANH THU|DTTM"), "HT"] = "DTTM"
    # Ma bill: cot Bill (dien tay) uu tien, sau do noi dung
    a["Codes"] = [(_ma_bill(bc) if pd.notna(bc) else []) or _ma_bill(nd) for bc, nd in zip(a["Bill"], a["ND"])]
    a["Ghi chú"] = a["Ghi chú"].fillna("").astype(str)
    return a.reset_index().rename(columns={"index": "Dong"})


def load_smp(path):
    s = pd.read_excel(path, dtype=str)
    s["Dong"] = s.index + 2                      # so dong trong SMP.xlsx (header dong 1) de nguoi dung tim sua
    s["Tien"] = pd.to_numeric(s["Số tiền thực trả"], errors="coerce").fillna(0)
    s["Phi"] = pd.to_numeric(s.get("Phí dịch vụ - Merchant", s.get("Phí dịch vụ")), errors="coerce").fillna(0)
    s["Net"] = s["Tien"] - s["Phi"]
    s["GD"] = pd.to_datetime(s["Ngày phát sinh giao dịch"], format="%d/%m/%Y %H:%M:%S", errors="coerce")
    s["GhiCo"] = pd.to_datetime(s.get("Ngày Ghi Có"), format="%d/%m/%Y %H:%M:%S", errors="coerce")
    s["Codes"] = s["Mô tả"].map(_ma_bill)
    s["Code"] = s["Codes"].map(lambda c: c[0] if c else None)
    s["CN"] = s["Mã chi nhánh"].fillna("").astype(str).str.strip()
    s["OK"] = s["Trạng thái"].astype(str).str.strip() == "Thành công"
    return s.sort_values("GD").reset_index(drop=True)


# ------------------------------------------------------------------ doi soat
def doi_soat(b, a, s, mkt=None):
    """mkt: {bill: ly do} bill khong thu tien (bao cao lam tay); them bill co ghi chu KAS khop FREE_RE."""
    mkt = dict(mkt or {})
    viec = []          # (muc do, loai, POS, ngay, bill, so tien, chi tiet, goi y)
    bills = b.set_index("Bill")
    min_bill = b.groupby("POS")["Bill"].min().to_dict()
    last_gd = a["GD"].max()

    # ---- 1. CK ACB: phan bo tung dong sao ke cho bill
    dt_ck = []
    da_ck = {}                                   # bill -> tien CK da gan
    ck = a[(a["HT"] == "CK") & (a["In"] > 0)]
    for _, r in ck.iterrows():
        codes = r["Codes"]
        con = r["In"]
        if not codes:
            dt_ck.append([r, None, 0, "Chưa có mã bill"])
            continue
        trong = [c for c in codes if c in bills.index]
        if len(codes) > 1 and trong:           # 1 lan CK tra nhieu bill -> chia theo tien CK cua tung bill
            for i, c in enumerate(trong):
                can = max(bills.at[c, "CKSMP"] - da_ck.get(c, 0), 0)
                x = con if i == len(trong) - 1 else min(con, can)
                da_ck[c] = da_ck.get(c, 0) + x
                con -= x
                dt_ck.append([r, c, x, "Gộp nhiều bill"])
            continue
        c = codes[0]
        if c in bills.index:
            da_ck[c] = da_ck.get(c, 0) + con
            dt_ck.append([r, c, con, ""])
        elif c < min_bill.get(c[:2], c):
            dt_ck.append([r, c, 0, "Bill kỳ trước"])
        else:
            dt_ck.append([r, c, 0, "Bill không có trong KAS"])

    # ---- 2. SMP: giao dich thanh cong theo ma bill
    sok = s[s["OK"]]
    # map Ma chi nhanh SMP -> POS theo bill da khop
    cn_pos = (sok[sok["Code"].isin(bills.index)].assign(P=lambda d: d["Code"].str[:2]).groupby("CN")["P"]
              .agg(lambda x: x.mode()[0]).to_dict())
    s["POS"] = s["CN"].map(cn_pos)
    s["MaGoc"] = s["Code"]
    s["SuaMa"] = ""

    # ---- 2b. tu sua ma bill go sai (ACB CK / SMP): cung POS, cung so tien, ma lech <= 2 ky tu, bill chua co tien,
    #          chi co dung 1 bill thoa -> gan luon (ghi chu 'Sửa mã ...')
    sua = {}                                     # bill -> ghi chu
    def con_thieu(c):
        da = da_ck.get(c, 0) + s.loc[s["OK"] & (s["Code"] == c), "Tien"].sum()
        return bills.at[c, "CKSMP"] - da

    def tim_bill(ma, pos, tg, tien):
        if not ma or pd.isna(tg):
            return None
        c = b[(b["POS"] == pos) & (b["CKSMP"] > 0) & (abs(b["CKSMP"] - tien) <= LAM_TRON)
              & ((tg.normalize() - b["Ngay"]).dt.days.between(-1, SO_NGAY_GOI_Y))]
        c = [x for x in c["Bill"] if lech_ma(ma, x) <= 2 and con_thieu(x) > LAM_TRON]
        return c[0] if len(c) == 1 else None

    def tim_bill_gio(pos, tg, tien):
        # SMP quet ngay luc tinh tien: GD thuong truoc gio dong bill < 1 phut (99% trong -25'..+3')
        if pd.isna(tg):
            return None
        lech = (tg - b["Close"]).dt.total_seconds() / 60
        c = b[(b["POS"] == pos) & (abs(b["CKSMP"] - tien) <= LAM_TRON) & lech.between(-60, 10)]
        c = [x for x in c["Bill"] if con_thieu(x) > LAM_TRON]
        return c[0] if len(c) == 1 else None

    # CK 2 dong cung 1 ma bill (khach go/ke toan dien nham ma bill ke ben): dong sau lam bill thu du -> chuyen sang
    # dung 1 bill cung POS, cung tien, ma lech <= 2 ky tu, chua co tien (vd P3052322 x2 -> P3052340)
    for e in dt_ck:
        r, c, x, note = e
        if note == "" and c in bills.index and da_ck.get(c, 0) > bills.at[c, "CKSMP"] + LAM_TRON:
            da_ck[c] -= x
            m = tim_bill(c, r["POS"], r["GD"], x)
            if m and m != c:
                e[1], e[3] = m, f"Sửa mã {c} → {m} (mã {c} đã nhận đủ)"
                da_ck[m] = da_ck.get(m, 0) + x
                sua[m] = f"ACB ghi trùng mã {c}"
            else:
                da_ck[c] += x
    for e in dt_ck:
        r, c, x, note = e
        if note == "Bill không có trong KAS":
            m = tim_bill(c, r["POS"], r["GD"], r["In"])
            if m:
                e[1], e[2], e[3] = m, r["In"], f"Sửa mã {c} → {m}"
                da_ck[m] = da_ck.get(m, 0) + r["In"]
                sua[m] = f"ACB ghi mã {c}"
    for i, r in s[s["OK"] & ~s["Code"].isin(bills.index)].iterrows():
        # Mo ta go thieu/du so (p305041, P90452243) -> regex khong bat duoc, so sanh thang chuoi Mo ta
        ma = r["Code"] or re.sub(r"\s", "", str(r["Mô tả"] if pd.notna(r["Mô tả"]) else "")).upper()
        m, cach = tim_bill(ma, r["POS"], r["GD"], r["Tien"]), "Sửa mã"
        if not m:
            m, cach = tim_bill_gio(r["POS"], r["GD"], r["Tien"]), "Đoán theo giờ"
        if m:
            s.at[i, "Code"] = m
            s.at[i, "SuaMa"] = f"{cach} {r['MaGoc'] or r['Mô tả'] or '(trống)'} → {m}"
            sua[m] = f"SMP ghi mã {r['MaGoc'] or r['Mô tả'] or '(trống)'}"
    def goi_y_smp(pos, tg, tien):
        # bill cung POS, cung tien, con thieu, ngay ban gan -> xep theo do gan gio dong bill, lay 3
        if pd.isna(tg):
            return ""
        c = b[(b["POS"] == pos) & (abs(b["CKSMP"] - tien) <= LAM_TRON)
              & ((tg.normalize() - b["Ngay"]).dt.days.between(-1, SO_NGAY_GOI_Y))].copy()
        c = c[c["Bill"].map(lambda x: con_thieu(x) > LAM_TRON).astype(bool)]
        if c.empty:
            return ""
        c["lech"] = (tg - c["Close"]).abs()
        return "; ".join(f"{r['Bill']} (đóng {r['Close']:%d/%m %H:%M}, {vnd(r['CKSMP'])})"
                         for _, r in c.nsmallest(3, "lech").iterrows())

    s["GoiY"] = ""
    for i, r in s[s["OK"] & ~s["Code"].isin(bills.index)].iterrows():
        s.at[i, "GoiY"] = goi_y_smp(r["POS"], r["GD"], r["Tien"])
    sok = s[s["OK"]]
    da_smp = sok[sok["Code"].isin(bills.index)].groupby("Code")["Tien"].sum().to_dict()
    loi_smp = s[~s["OK"]].groupby("Code")["Trạng thái"].agg(lambda x: ", ".join(sorted(set(x)))).to_dict()

    # ---- 3. Tien chua gan bill (de goi y)
    pool = []   # (nguon, key, POS, thoi diem, so tien, mo ta)
    for r, c, x, note in dt_ck:
        if note in ("Chưa có mã bill", "Bill không có trong KAS"):
            pool.append(("ACB CK", f"Dòng {r['Dong'] + 3} – GD {r['Số GD']}", r["POS"], r["GD"], r["In"],
                         r["ND"][:70]))
    for _, r in sok[~sok["Code"].isin(bills.index)].iterrows():
        pool.append(("SMP", f"GD {r['Mã giao dịch']}", r["POS"], r["GD"], r["Tien"], f"Mô tả: {r['Mô tả']}"))

    def goi_y_tien(pos, ngay, tien):
        out = [p for p in pool if p[2] == pos and pd.notna(p[3]) and abs(p[4] - tien) <= LAM_TRON
               and -1 <= (p[3].normalize() - ngay).days <= SO_NGAY_GOI_Y]
        return "; ".join(f"{p[0]} {p[1]} {vnd(p[4])} ({p[3]:%d/%m %H:%M}) {p[5]}" for p in out[:3])

    # ---- 4. trang thai tung bill (phan CK/SMP)
    b["ACB CK"] = b["Bill"].map(da_ck).fillna(0)
    b["SMP"] = b["Bill"].map(da_smp).fillna(0)
    b["Đã về"] = b["ACB CK"] + b["SMP"]

    # ---- uu tien sao ke: KAS chi dung tong tien, chia TM / CK-SMP lai theo tien thuc ve
    nop = a[(a["HT"] == "DTTM") & (a["In"] > 0)].copy()
    nn = [ngay_ban_nop(t, g) for t, g in zip(nop["ND"], nop["GD"])]
    nop["NgayBan"] = pd.to_datetime([x[0] for x in nn])
    nop["Cach"] = [x[1] for x in nn]
    nop = nop.sort_values("GD")
    # (a) KAS ghi tien mat nhung CK/SMP da ve cho bill -> phan do la CK/SMP
    chuyen = (b["Đã về"] - b["CKSMP"]).clip(lower=0).clip(upper=b["TM"])
    chuyen = chuyen.where(chuyen > LAM_TRON, 0)
    b["TM"] -= chuyen
    b["CKSMP"] += chuyen
    doi_ht = {x: f"KAS ghi tiền mặt, sao kê nhận CK/SMP {vnd(v)} → tính theo sao kê"
              for x, v in zip(b["Bill"], chuyen) if v > 0}
    # (b) KAS ghi CK/SMP, khong dong nao ve, tien mat cung POS x ngay nop du du tien bill -> khach tra tien mat
    du = {k: v for k, v in nop.groupby(["POS", "NgayBan"])["In"].sum().items()}
    for k, v in b.groupby(["POS", "Ngay"])["TM"].sum().items():
        du[k] = du.get(k, 0) - v
    for i, r in b[(b["CKSMP"] > 0) & (b["Đã về"] <= 0) & ~b["Bill"].isin(loi_smp)].iterrows():
        k = (r["POS"], r["Ngay"])
        # ngay gan nop thieu >= tien bill -> co the chi la ghi nham ngay nop, khong tu chuyen (thieu le vai chuc nghin thi bo qua)
        lech_ngay = any(v < -(r["CKSMP"] - LAM_TRON) for (p, d), v in du.items()
                        if p == k[0] and 0 < abs((d - k[1]).days) <= 3)
        if du.get(k, 0) >= r["CKSMP"] - LAM_TRON and not lech_ngay:
            du[k] -= r["CKSMP"]
            b.at[i, "TM"] += r["CKSMP"]
            b.at[i, "CKSMP"] = 0
            doi_ht[r["Bill"]] = f"KAS ghi CK/SMP nhưng không có tiền về, tiền mặt ngày {k[1]:%d/%m} nộp dư → tính là tiền mặt"

    def ht(r):
        # chi CK/SMP/DTTM (ghep neu tra nhieu cach); the VIP/voucher la chiet khau, da co cot rieng
        p = [n for n, v in (("CK", r["ACB CK"]), ("SMP", r["SMP"])) if v > 0]
        if r["CKSMP"] > 0 and not p:
            p = ["CK"]                                # chua ve dong nao -> mac dinh CK
        if r["TM"] > 0:
            p.append("DTTM")
        return " + ".join(p) or "DTTM"

    b["Hình thức"] = b.apply(ht, axis=1)
    so_lan_smp = sok["Code"].value_counts().to_dict()
    so_lan_ck = pd.Series([c for e in dt_ck if e[1] for c in [e[1]]]).value_counts().to_dict()
    tt, gy = [], []
    for _, r in b.iterrows():
        can, ve = r["CKSMP"], r["Đã về"]
        g = ""
        if r["Tổng thanh toán"] <= 0:
            t = FREE
        elif can <= 0 and ve <= 0:
            t = "Tiền mặt" if r["TM"] > 0 else (VIP if r["KhacHT"] > 0 else OK)
        elif r["ACB CK"] > 0 and r["SMP"] > 0 and r["ACB CK"] >= can - LAM_TRON and r["SMP"] >= can - LAM_TRON:
            t = TRUNG
            g = f"Khách trả cả CK {vnd(r['ACB CK'])} và SMP {vnd(r['SMP'])} → hoàn tiền / kiểm tra bill khác"
        elif abs(ve - can) < 1:
            t = OK
        elif abs(ve - can) <= LAM_TRON:
            t = NHO
        elif ve <= 0 and (r["Bill"] in mkt or re.search(FREE_RE, r["Ghi chú"].upper())):
            t = KHONG_THU
            g = mkt.get(r["Bill"]) or f"Ghi chú KAS: {r['Ghi chú']}"
        elif ve <= 0:
            if pd.notna(last_gd) and r["Close"] >= last_gd - timedelta(hours=2):
                t = CHO
            else:
                t = CHUA
                g = goi_y_tien(r["POS"], r["Ngay"], can)
                if r["Bill"] in loi_smp:
                    g = (g + "; " if g else "") + f"SMP có GD {loi_smp[r['Bill']]} cho bill này"
        elif ve < can:
            t = THIEU
            g = goi_y_tien(r["POS"], r["Ngay"], can - ve)
        else:
            t = DU
            if can <= 0:
                g = f"KAS ghi bill trả {'tiền mặt' if r['TM'] > 0 else 'hình thức khác'} nhưng có tiền CK/SMP về"
            else:
                thua = ve - can
                cand = b[(b["POS"] == r["POS"]) & (b["CKSMP"] > 0) & (abs(b["CKSMP"] - thua) <= LAM_TRON)
                         & (abs((b["Ngay"] - r["Ngay"]).dt.days) <= 1) & (b["Bill"] != r["Bill"])]
                cand = cand[~cand["Bill"].isin(da_ck) & ~cand["Bill"].isin(da_smp)]
                n_smp, n_ck = so_lan_smp.get(r["Bill"], 0), so_lan_ck.get(r["Bill"], 0)
                if len(cand):
                    g = "Có thể khách trả gộp cho bill " + ", ".join(cand["Bill"].head(3))
                elif n_smp >= 2:
                    g = f"SMP quẹt {n_smp} lần cho bill này → kiểm tra hoàn tiền / quẹt trùng"
                elif n_ck >= 2:
                    g = f"ACB nhận {n_ck} lần CK cho bill này → khách chuyển trùng hoặc ghi nhầm mã bill"
                else:
                    g = f"Dư {vnd(thua)}"
        tt.append(t)
        gy.append(g)
    b["Trạng thái"] = tt
    b["Gợi ý"] = [(f"Mã bill gõ sai – {sua[x]}, đã tự gán" + (f"; {g}" if g else "")) if x in sua else g
                  for x, g in zip(b["Bill"], gy)]
    b["Gợi ý"] = [doi_ht[x] + (f"; {g}" if g else "") if x in doi_ht else g for x, g in zip(b["Bill"], b["Gợi ý"])]

    for _, r in b[b["Trạng thái"].isin(TT_LOI)].iterrows():
        viec.append(("Cao" if r["Trạng thái"] in (CHUA, TRUNG) else "TB", f"Bill {r['Trạng thái'].lower()}",
                     r["POS"], r["Ngay"], r["Bill"], r["CKSMP"] - r["Đã về"],
                     f"KAS CK/SMP {vnd(r['CKSMP'])} – ACB {vnd(r['ACB CK'])} – SMP {vnd(r['SMP'])}", r["Gợi ý"]))

    # ---- 5. tien mat: POS x ngay ban
    kas_tm = b[b["TM"] > 0].groupby(["POS", "Ngay"])["TM"].sum()
    nop_sum = nop.groupby(["POS", "NgayBan"])["In"].sum()
    keys = sorted(set(kas_tm.index) | set(nop_sum.index))
    tm = pd.DataFrame(keys, columns=["POS", "Ngày bán"])
    tm["Tiền mặt KAS"] = [kas_tm.get(k, 0) for k in keys]
    tm["POS đã nộp"] = [nop_sum.get(k, 0) for k in keys]
    tm["Chênh lệch"] = tm["POS đã nộp"] - tm["Tiền mặt KAS"]
    tm["Lần nộp"] = [" | ".join(f"{g:%d/%m %H:%M} {vnd(v)}" for g, v in
                                zip(nop.loc[(nop["POS"] == p) & (nop["NgayBan"] == d), "GD"],
                                    nop.loc[(nop["POS"] == p) & (nop["NgayBan"] == d), "In"])) for p, d in keys]
    tt = []
    for _, r in tm.iterrows():
        c = r["Chênh lệch"]
        if r["Ngày bán"] < b["NgayKAS"].min():
            tt.append("Kỳ trước")
        elif abs(c) <= LAM_TRON:
            tt.append(OK if abs(c) < 1 else NHO)
        elif r["POS đã nộp"] == 0 and pd.notna(last_gd) and r["Ngày bán"] >= last_gd.normalize() - timedelta(days=2):
            tt.append(CHO)
        elif r["POS đã nộp"] == 0:
            tt.append("Chưa nộp")
        else:
            tt.append("Nộp thiếu" if c < 0 else "Nộp dư")
    tm["Trạng thái"] = tt
    # goi y: ngay thieu + ngay du cung POS bu tru nhau -> co the ghi nham ngay
    gy = [""] * len(tm)
    for i, r in tm.iterrows():
        if r["Trạng thái"] in ("Nộp thiếu", "Nộp dư", "Chưa nộp"):
            o = tm[(tm["POS"] == r["POS"]) & (abs((tm["Ngày bán"] - r["Ngày bán"]).dt.days) <= 3)
                   & (abs(tm["Chênh lệch"] + r["Chênh lệch"]) <= LAM_TRON) & (tm.index != i)]
            if len(o):
                gy[i] = f"Bù trừ với ngày {o.iloc[0]['Ngày bán']:%d/%m} → có thể nội dung nộp ghi nhầm ngày"
                continue
            gan = b[(b["POS"] == r["POS"]) & (abs((b["Ngay"] - r["Ngày bán"]).dt.days) <= 1)]
            if r["Chênh lệch"] > 0:      # nop du: bill CK/SMP chua thu co the khach tra tien mat
                c = gan[(gan["Trạng thái"] == CHUA) & (abs(gan["CKSMP"] - r["Chênh lệch"]) <= LAM_TRON)]
                if len(c):
                    gy[i] = (f"Bill {', '.join(c['Bill'].head(3))} KAS ghi CK/SMP nhưng chưa có tiền về – "
                             "có thể khách trả tiền mặt (thu ngân bấm nhầm)")
            else:                         # nop thieu: bill tien mat nhung tien lai ve CK/SMP
                c = gan[(gan["TM"] > 0) & (gan["Đã về"] > 0) & (abs(gan["TM"] - (-r["Chênh lệch"])) <= LAM_TRON)]
                if len(c):
                    gy[i] = (f"Bill {', '.join(c['Bill'].head(3))} KAS ghi tiền mặt nhưng tiền về CK/SMP – "
                             "thu ngân bấm nhầm hình thức")
    tm["Gợi ý"] = gy
    for _, r in tm[tm["Trạng thái"].isin(["Nộp thiếu", "Nộp dư", "Chưa nộp"])].iterrows():
        viec.append(("Cao" if r["Trạng thái"] == "Chưa nộp" else "TB", f"Tiền mặt {r['Trạng thái'].lower()}",
                     r["POS"], r["Ngày bán"], "", r["Chênh lệch"],
                     f"KAS {vnd(r['Tiền mặt KAS'])} – nộp {vnd(r['POS đã nộp'])} ({r['Lần nộp'] or 'không có'})",
                     r["Gợi ý"]))

    # ---- 6. doi tru tien mat: phan bo lan nop cho tung bill (theo gio dong bill)
    dt_tm = []
    for (p, d), g in b[b["TM"] > 0].groupby(["POS", "Ngay"]):
        bl = [[r["Bill"], r["TM"]] for _, r in g.sort_values("Close").iterrows()]
        i = 0
        for _, n in nop[(nop["POS"] == p) & (nop["NgayBan"] == d)].iterrows():
            con = n["In"]
            while con > 0.5 and i < len(bl):
                x = min(con, bl[i][1])
                dt_tm.append((n, p, d, bl[i][0], g.set_index("Bill").at[bl[i][0], "TM"], x))
                bl[i][1] -= x
                con -= x
                if bl[i][1] <= 0.5:
                    i += 1
            if con > 0.5:
                dt_tm.append((n, p, d, None, 0, con))
        for j in range(i, len(bl)):
            if bl[j][1] > 0.5:
                dt_tm.append((None, p, d, bl[j][0], g.set_index("Bill").at[bl[j][0], "TM"], 0))
    # lan nop khong co bill tien mat cung ngay
    co_kas = set(kas_tm.index)
    for _, n in nop.iterrows():
        if (n["POS"], n["NgayBan"]) not in co_kas:
            dt_tm.append((n, n["POS"], n["NgayBan"], None, 0, n["In"]))

    # ---- 7. tien ve chua gan bill
    for r, c, x, note in dt_ck:
        if note in ("Chưa có mã bill", "Bill không có trong KAS"):
            cand = b[(b["POS"] == r["POS"]) & (b["Trạng thái"].isin([CHUA, THIEU]))
                     & (abs(b["CKSMP"] - b["Đã về"] - r["In"]) <= LAM_TRON)
                     & ((r["GD"].normalize() - b["Ngay"]).dt.days.between(-1, SO_NGAY_GOI_Y))]
            viec.append(("TB", f"ACB CK – {note.lower()}", r["POS"], r["GD"], c or "", r["In"],
                         f"Dòng {r['Dong'] + 3}, GD {r['Số GD']}: {r['ND'][:80]}",
                         ("Có thể là bill " + ", ".join(cand["Bill"].head(3))) if len(cand) else ""))
    for _, r in sok[~sok["Code"].isin(bills.index)].iterrows():
        viec.append(("TB", "SMP không khớp bill KAS", r["POS"], r["GD"], r["Code"] or "", r["Tien"],
                     f"Dòng SMP {r['Dong']}, GD {r['Mã giao dịch']} – Mô tả: {r['Mô tả']} – {r['Tên chi nhánh']}",
                     ("Có thể là bill " + r["GoiY"]) if r["GoiY"] else ""))

    # goi y cheo tien mat <-> CK/SMP: gan vao dong bill tuong ung
    cheo = {}
    for g_, (p_, d_) in zip(tm["Gợi ý"], zip(tm["POS"], tm["Ngày bán"])):
        for x in re.findall(BILL_RE, g_ or ""):
            cheo[x] = f"Ngày {d_:%d/%m} POS {p_}: {g_}"
    viec = [v[:7] + ((v[7] + "; " if v[7] else "") + cheo[v[4]],) if v[4] in cheo else v for v in viec]
    b["Gợi ý"] = [(g_ + "; " if g_ else "") + cheo[x] if x in cheo else g_ for x, g_ in zip(b["Bill"], b["Gợi ý"])]
    viec = pd.DataFrame(viec, columns=["Mức độ", "Loại", "POS", "Ngày", "Bill", "Số tiền", "Chi tiết", "Gợi ý"])
    viec = viec.sort_values(["Mức độ", "Loại", "POS", "Ngày"]).reset_index(drop=True)
    return dict(b=b, dt_ck=dt_ck, dt_tm=dt_tm, tm=tm, viec=viec, s=s, a=a, nop=nop, last_gd=last_gd)


# ------------------------------------------------------------------ xuat Excel
F = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
FILL = {"ok": PatternFill("solid", fgColor="E2EFDA"), "warn": PatternFill("solid", fgColor="FFF2CC"),
        "bad": PatternFill("solid", fgColor="F8CBAD"), "info": PatternFill("solid", fgColor="DDEBF7")}
MAU_TT = {OK: "ok", NHO: "ok", "Tiền mặt": None, FREE: "info", KHONG_THU: "info", VIP: "info", CHO: "info", "Bill kỳ trước": "info",
          THIEU: "warn", DU: "warn", "Nộp thiếu": "warn", "Nộp dư": "warn", "Gộp nhiều bill": "info",
          CHUA: "bad", TRUNG: "bad", "Chưa nộp": "bad", "Chưa có mã bill": "bad", "Bill không có trong KAS": "bad",
          "Chưa đối trừ": "bad", "Kỳ trước": "info", "Nộp dư – chưa có bill": "warn", "Đối trừ đủ": "ok", "Đối trừ một phần": "warn"}


def ghi_sheet(wb, ten, df, rong=None, tieu_de=None, cot_tt="Trạng thái"):
    ws = wb.create_sheet(ten)
    r0 = 1
    if tieu_de:
        ws.cell(1, 1, tieu_de).font = Font(name=F, bold=True, size=12, color="1F4E78")
        r0 = 3
    for j, c in enumerate(df.columns, 1):
        x = ws.cell(r0, j, c)
        x.font = Font(name=F, bold=True, color="FFFFFF")
        x.fill = HDR_FILL
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[r0].height = 32
    jt = list(df.columns).index(cot_tt) + 1 if cot_tt in df.columns else None
    for i, row in enumerate(df.itertuples(index=False), r0 + 1):
        for j, v in enumerate(row, 1):
            if isinstance(v, float) and pd.isna(v):
                v = None
            if isinstance(v, pd.Timestamp):
                v = None if pd.isna(v) else v.to_pydatetime()
            x = ws.cell(i, j, v)
            x.font = Font(name=F, size=10)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                x.number_format = "#,##0"
            elif isinstance(v, datetime):
                x.number_format = "dd/mm/yyyy hh:mm" if (v.hour or v.minute) else "dd/mm/yyyy"
        if jt:
            m = MAU_TT.get(row[jt - 1])
            if m:
                ws.cell(i, jt).fill = FILL[m]
    for j, c in enumerate(df.columns, 1):
        w = (rong or {}).get(c, min(max(len(str(c)) + 2, 11), 18))
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(r0 + 1, 1)
    if len(df):
        ws.auto_filter.ref = f"A{r0}:{get_column_letter(len(df.columns))}{r0 + len(df)}"
    return ws


def xuat(kq, out, ten_pos):
    b, tm, viec, a = kq["b"], kq["tm"], kq["viec"], kq["a"]
    wb = Workbook()
    ws = wb.active
    ws.title = "Tong quan"

    # ---- Tong quan theo POS
    nop = kq["nop"]
    g = b.groupby("POS").agg(Bill=("Bill", "size"), DT=("Tổng thanh toán", "sum"), CKSMP=("CKSMP", "sum"),
                             TM=("TM", "sum"), Khac=("KhacHT", "sum"), ACB=("ACB CK", "sum"), SMP=("SMP", "sum"))
    g["Nop"] = nop.groupby("POS")["In"].sum()
    g = g.fillna(0)
    loi_bill = b[b["Trạng thái"].isin(TT_LOI)].groupby("POS").size()
    loi_tm = tm[tm["Trạng thái"].isin(["Nộp thiếu", "Nộp dư", "Chưa nộp"])].groupby("POS").size()
    rows = []
    for p, r in g.iterrows():
        ve = r["ACB"] + r["SMP"] + r["Nop"]
        rows.append([p, ten_pos.get(p, ""), int(r["Bill"]), r["DT"], r["CKSMP"], r["TM"], r["Khac"],
                     r["ACB"], r["SMP"], r["Nop"], ve, ve - r["CKSMP"] - r["TM"],
                     int(loi_bill.get(p, 0)), int(loi_tm.get(p, 0))])
    cols = ["POS", "Chi nhánh", "Số bill", "Doanh thu KAS", "KAS: CK + SMP", "KAS: Tiền mặt", "KAS: Thẻ VIP/khác",
            "Về ACB (CK)", "Về SMP", "POS nộp TM", "Tổng tiền về", "Chênh lệch (về - KAS)", "Bill lỗi", "Ngày TM lỗi"]
    t = pd.DataFrame(rows, columns=cols)
    tong = ["TỔNG", "", t["Số bill"].sum()] + [t[c].sum() for c in cols[3:]]
    t.loc[len(t)] = tong
    ws.cell(1, 1, "ĐỐI SOÁT DOANH THU KAS – TIỀN VỀ (ACB + SMARTPAY)").font = Font(name=F, bold=True, size=14,
                                                                                   color="1F4E78")
    ws.cell(2, 1, f"Kỳ bán: {b['Ngay'].min():%d/%m/%Y} – {b['Ngay'].max():%d/%m/%Y}   ·   Sao kê ACB đến: "
                  f"{kq['last_gd']:%d/%m/%Y %H:%M}   ·   Lập lúc {datetime.now():%d/%m/%Y %H:%M}").font = Font(
        name=F, italic=True, size=10)
    r0 = 4
    for j, c in enumerate(cols, 1):
        x = ws.cell(r0, j, c)
        x.font = Font(name=F, bold=True, color="FFFFFF")
        x.fill = HDR_FILL
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[r0].height = 32
    for i, row in enumerate(t.itertuples(index=False), r0 + 1):
        for j, v in enumerate(row, 1):
            x = ws.cell(i, j, v)
            x.font = Font(name=F, size=10, bold=(row[0] == "TỔNG"))
            if isinstance(v, (int, float)):
                x.number_format = "#,##0"
    for j, w in enumerate([7, 28, 8] + [15] * 9 + [9, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    # ---- Tong quan trang thai
    r = r0 + len(t) + 3
    ws.cell(r, 1, "TRẠNG THÁI BILL (phần CK + SMP)").font = Font(name=F, bold=True, size=11, color="1F4E78")
    st = b.groupby("Trạng thái").agg(n=("Bill", "size"), can=("CKSMP", "sum"), ve=("Đã về", "sum"))
    for k, (tt_, v) in enumerate(st.sort_values("n", ascending=False).iterrows(), r + 1):
        ws.cell(k, 2, tt_).font = Font(name=F, size=10)
        m = MAU_TT.get(tt_)
        if m:
            ws.cell(k, 2).fill = FILL[m]
        for j, x in enumerate([v["n"], v["can"], v["ve"]], 3):
            c = ws.cell(k, j, x)
            c.font = Font(name=F, size=10)
            c.number_format = "#,##0"
    ws.cell(r, 3, "Số bill").font = Font(name=F, bold=True)
    ws.cell(r, 4, "KAS CK/SMP").font = Font(name=F, bold=True)
    ws.cell(r, 5, "Đã về").font = Font(name=F, bold=True)
    r = r + len(st) + 3
    ws.cell(r, 1, "TIỀN MẶT (POS × ngày bán)").font = Font(name=F, bold=True, size=11, color="1F4E78")
    st = tm.groupby("Trạng thái").agg(n=("POS", "size"), kas=("Tiền mặt KAS", "sum"), nop=("POS đã nộp", "sum"))
    for k, (tt_, v) in enumerate(st.iterrows(), r + 1):
        ws.cell(k, 2, tt_).font = Font(name=F, size=10)
        m = MAU_TT.get(tt_)
        if m:
            ws.cell(k, 2).fill = FILL[m]
        for j, x in enumerate([v["n"], v["kas"], v["nop"]], 3):
            c = ws.cell(k, j, x)
            c.font = Font(name=F, size=10)
            c.number_format = "#,##0"
    ws.freeze_panes = "C5"

    # ---- Can xu ly
    ghi_sheet(wb, "Can xu ly", viec, {"Loại": 26, "Chi tiết": 70, "Gợi ý": 70, "Ngày": 15},
              f"VIỆC CẦN XỬ LÝ: {len(viec)} dòng", cot_tt="Mức độ")

    # ---- Chi tiet bill: thuc thu = CK/SMP ve + tien mat da doi tru vao bill
    tmv = pd.DataFrame([(bl, x) for *_, bl, _, x in kq["dt_tm"] if bl], columns=["Bill", "x"]).groupby("Bill")["x"].sum()
    b["Thực thu"] = b["Đã về"] + b["Bill"].map(tmv).fillna(0)
    cb = b[["POS", "Tên chi nhánh", "Ngay", "Bill", "Hình thức", "Tổng thanh toán", "KhacHT", "Thực thu",
            "Trạng thái", "Gợi ý"]].copy()
    cb.insert(8, "Chênh lệch", cb["Thực thu"] - (cb["Tổng thanh toán"] - cb["KhacHT"]))
    cb = cb.rename(columns={"Tên chi nhánh": "Chi nhánh", "Ngay": "Ngày", "Tổng thanh toán": "Tiền bill KAS",
                            "KhacHT": "Thẻ VIP / voucher", "Thực thu": "Tiền thực thu"})
    ghi_sheet(wb, "Chi tiet bill", cb, {"Chi nhánh": 24, "Gợi ý": 60, "Hình thức": 14},
              "CHI TIẾT BILL – Chênh lệch = thực thu − (tiền bill − thẻ VIP/voucher)")

    # ---- Bill dac biet: the thanh vien, voucher, 0d, marketing
    mkt = b["Ghi chú"].str.upper().str.contains(FREE_RE)
    so = lambda c: b[c].map(lambda v: "" if pd.isna(v) else str(int(v)) if isinstance(v, float) else str(v)) if c in b else ""
    loai = pd.DataFrame({"Thẻ thành viên": b["Tiền thẻ VIP"] > 0, "Voucher": b["Tiền voucher"] > 0,
                         "Bill 0đ": b["Tổng thanh toán"] <= 0, "Marketing": mkt})
    db = b[loai.any(axis=1)].copy()
    db["Loại"] = loai[loai.any(axis=1)].apply(lambda r: " + ".join(r.index[r]), axis=1)
    db["Số thẻ / voucher"] = (so("Thẻ VIP") + " " + so("Voucher")).str.strip()
    db = db[["Tên chi nhánh", "Ngay", "Bill", "Loại", "Tổng thanh toán", "Tiền thẻ VIP", "Tiền voucher", "Thực thu",
             "Số thẻ / voucher", "Ghi chú"]].rename(columns={
        "Tên chi nhánh": "Chi nhánh", "Ngay": "Ngày", "Tổng thanh toán": "Tiền bill KAS", "Tiền thẻ VIP": "Thẻ thành viên",
        "Tiền voucher": "Voucher", "Thực thu": "Tiền thực thu", "Ghi chú": "Ghi chú KAS"})
    ghi_sheet(wb, "Bill dac biet", db, {"Chi nhánh": 24, "Loại": 22, "Số thẻ / voucher": 18, "Ghi chú KAS": 24},
              "BILL ĐẶC BIỆT: thẻ thành viên · voucher · bill 0đ · marketing (KOC/Test/R&D)")

    # ---- Doi tru CK (theo thu tu sao ke)
    bi = b.set_index("Bill")
    rows = []
    for r, c, x, note in kq["dt_ck"]:
        co = c is not None and c in bi.index
        tt_ = note or ("Đối trừ đủ" if co and abs(bi.at[c, "CKSMP"] - bi.at[c, "Đã về"]) <= LAM_TRON
                       else "Đối trừ một phần")
        rows.append([r["Dong"] + 3, r["STK"], r["HL"], r["GD"], r["Số GD"], r["ND"], r["In"], r["POS"], c,
                     bi.at[c, "Ngay"] if co else None, bi.at[c, "CKSMP"] if co else None, x, tt_, r["Ghi chú"]])
    dck = pd.DataFrame(rows, columns=["Dòng sao kê", "STK", "Ngày hiệu lực", "Ngày giao dịch", "Số GD",
                                      "Nội dung", "Số tiền dòng", "POS", "Bill đối trừ", "Ngày bill",
                                      "Tiền bill (CK+SMP)", "Số tiền đối trừ", "Trạng thái", "Ghi chú ACB"])
    dck = dck.sort_values(["Bill đối trừ", "Ngày giao dịch"], na_position="last")   # MISA xem theo bill + ngay
    ghi_sheet(wb, "DoiTru CK", dck, {"Nội dung": 50, "Ngày giao dịch": 16, "Trạng thái": 20},
              "ĐỐI TRỪ CK: mỗi dòng sao kê ACB (CK) → bill KAS (xếp theo bill + ngày; dòng chưa có bill ở cuối)")

    # ---- Doi tru TM
    rows = []
    for n, p, d, bill, tien_bill, x in kq["dt_tm"]:
        if n is None:
            tt_ = "Chưa đối trừ"
        elif bill is None:
            tt_ = "Nộp dư – chưa có bill"
        else:
            tt_ = "Đối trừ đủ" if abs(x - tien_bill) < 1 else "Đối trừ một phần"
        rows.append([None if n is None else n["Dong"] + 3, None if n is None else n["STK"],
                     None if n is None else n["HL"], None if n is None else n["GD"],
                     None if n is None else n["Số GD"], None if n is None else n["ND"],
                     None if n is None else n["In"], p, d, None if n is None else n["Cach"], bill,
                     tien_bill or None, x, tt_])
    dtm = pd.DataFrame(rows, columns=["Dòng sao kê", "STK", "Ngày hiệu lực", "Ngày nộp", "Số GD", "Nội dung",
                                      "Số tiền nộp", "POS", "Ngày bán", "Đọc ngày bán từ", "Bill đối trừ",
                                      "Tiền mặt bill", "Số tiền đối trừ", "Trạng thái"])
    dtm = dtm.sort_values(["Bill đối trừ", "Ngày nộp"], na_position="last")
    ghi_sheet(wb, "DoiTru TM", dtm, {"Nội dung": 45, "Ngày nộp": 16, "Đọc ngày bán từ": 22, "Trạng thái": 20},
              "ĐỐI TRỪ TIỀN MẶT: mỗi lần POS nộp → các bill tiền mặt cùng POS, cùng ngày bán (lần lượt theo giờ đóng bill)")

    # ---- Doi tru SMP
    s = kq["s"]
    rows = []
    for _, r in s.iterrows():
        co = r["Code"] in bi.index if r["Code"] else False
        if not r["OK"]:
            tt_ = f"GD {r['Trạng thái']}"
        elif not co:
            tt_ = "Bill không có trong KAS" if r["Code"] else "Chưa có mã bill"
        else:
            tt_ = bi.at[r["Code"], "Trạng thái"]
        if r["SuaMa"] and r["OK"]:
            tt_ = r["SuaMa"]
        rows.append([r["Dong"], r["GD"], r["GhiCo"], r["CN"], r["POS"], r["Mã giao dịch"], r["Mô tả"], r["Code"],
                     bi.at[r["Code"], "Ngay"] if co else None, r["Tien"], r["Phi"], r["Net"],
                     bi.at[r["Code"], "CKSMP"] if co else None, r["Trạng thái thanh toán"], tt_, r["GoiY"]])
    dsmp = pd.DataFrame(rows, columns=["Dòng SMP", "Ngày GD", "Ngày ghi có", "Mã CN SMP", "POS", "Mã GD", "Mô tả",
                                       "Bill đối trừ", "Ngày bill", "Số tiền", "Phí", "Thực nhận",
                                       "Tiền bill (CK+SMP)", "TT thanh toán SMP", "Trạng thái", "Gợi ý bill"])
    dsmp = dsmp.sort_values(["Bill đối trừ", "Ngày GD"], na_position="last")
    ghi_sheet(wb, "DoiTru SMP", dsmp, {"Ngày GD": 16, "Ngày ghi có": 16, "Mã GD": 20, "Trạng thái": 20, "Gợi ý bill": 60},
              "ĐỐI TRỪ SMP – xem dòng có Gợi ý bill / Sửa mã / Đoán theo giờ → sửa cột Mô tả ở đúng 'Dòng SMP' trong SMP.xlsx rồi chạy lại")

    # ---- Tien mat
    tmo = tm.copy()
    tmo.insert(1, "Chi nhánh", tmo["POS"].map(ten_pos))
    ghi_sheet(wb, "Tien mat", tmo, {"Chi nhánh": 24, "Lần nộp": 50, "Gợi ý": 50, "Trạng thái": 14},
              "TIỀN MẶT: POS × ngày bán – tiền mặt KAS vs tiền POS nộp vào ACB")

    # ---- Tien ve khac (de biet het dong sao ke da dung chua)
    kh = a[~a["HT"].isin(["CK", "DTTM", "SMP"])][["Dong", "STK", "HL", "GD", "Số GD", "ND", "In", "Out", "HT",
                                                   "POS", "Ghi chú"]].copy()
    kh["Dong"] += 3
    kh.columns = ["Dòng sao kê", "STK", "Ngày hiệu lực", "Ngày giao dịch", "Số GD", "Nội dung", "Tiền vào",
                  "Tiền ra", "Hình thức", "POS", "Ghi chú"]
    ghi_sheet(wb, "ACB khac", kh, {"Nội dung": 60, "Ngày giao dịch": 16},
              "DÒNG SAO KÊ KHÔNG PHẢI DOANH THU (CTNB, phí, quảng cáo ...) – để kiểm tra không bỏ sót")
    wb.save(out)


# ------------------------------------------------------------------ main
def main():
    thu_muc = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__))
    f = {t: tim_file(thu_muc, t) for t in ["KAS", "ACB", "SMP"]}
    thieu = [t for t, p in f.items() if p is None]
    if thieu:
        print(f"THIẾU FILE trong {thu_muc}: " + ", ".join(t + ".xlsx" for t in thieu))
        sys.exit(1)
    out = os.path.join(thu_muc, "KetQua_DoiSoat.xlsx")
    if os.path.exists(out):
        try:
            os.rename(out, out)
            open(out, "a").close()
        except OSError:
            print("File KetQua_DoiSoat.xlsx đang mở trong Excel → đóng file rồi chạy lại.")
            sys.exit(1)
    print("Đang đọc KAS, ACB, SMP trong:", thu_muc)
    b = load_kas(f["KAS"])
    a = load_acb(f["ACB"])
    s = load_smp(f["SMP"])
    print(f"  KAS {len(b)} bill · ACB {len(a)} dòng · SMP {len(s)} giao dịch")
    kq = doi_soat(b, a, s, bill_marketing(thu_muc))
    ten_pos = b.drop_duplicates("POS").set_index("POS")["Tên chi nhánh"].to_dict()
    xuat(kq, out, ten_pos)

    b = kq["b"]
    print("\nKẾT QUẢ")
    print(f"  Doanh thu KAS      : {vnd(b['Tổng thanh toán'].sum())}")
    print(f"    CK + SMP         : {vnd(b['CKSMP'].sum())}  → đã về {vnd(b['Đã về'].sum())}")
    print(f"    Tiền mặt         : {vnd(b['TM'].sum())}  → POS đã nộp {vnd(kq['tm']['POS đã nộp'].sum())}")
    for t_, n in b["Trạng thái"].value_counts().items():
        print(f"    {t_:<22}: {n} bill")
    print(f"  Việc cần xử lý     : {len(kq['viec'])} dòng (sheet 'Can xu ly')")
    print("→ Đã ghi", out)


if __name__ == "__main__":
    main()
