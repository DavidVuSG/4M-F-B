"""Tao file import MISA (sao ke thu CK / SMP / DTTM) tu ket qua doi_soat_doanh_thu.py.

    python tao_import_doanh_thu.py [THU_MUC] [--tu dd/mm/yyyy] [--den dd/mm/yyyy] [--so ACB=9,PC=9,PT=11,SMP=10,CTNB=8]
    Can: KAS, ACB, SMP, SMP_CK, MaThongKe (+ So_tien_gui_ngan_hang*, So_nhat_ky_thu_tien* xuat tu MISA de goi y so /
    chan nhap trung).

NGUYEN TAC (chot 02/12/2026): tien di qua TK trung gian -> 2 phieu.
  Phieu THU KHACH (Co 131) theo NGAY BAN; phieu CHUYEN VE ACB theo ngay tien vao ACB. SMP va DTTM y chang nhau:
                 thu khach (ngay ban)          TK trung gian      chuyen ve ACB
    DTTM         PTTM  (KAS tien mat)          11112.Px           PCTM     (ACB, Hinh thuc DTTM, ngay hieu luc)
    SMP          NTTK SMP (SMP.xlsx)           11213.Px           CTNB SMP (SMP_CK.xlsx, Ngay CK)
    CK           NTTK ACB: tien vao thang ACB -> 1 phieu theo ngay hieu luc.

Phieu (1 dong / phieu, POS x ngay):
  NTTK ACB : ACB Hinh thuc CK, tru dong lai (LAI NHAP VON)       ngay hieu luc   No 11212.Px / Co 131
  Lai ACB  : dong LAI NHAP VON -> NTTK/ACB/yymm/00N              ngay hieu luc   No 11212.Px / Co 515
  PCTM     : ACB Hinh thuc DTTM (POS nop tien mat)               ngay hieu luc   No 11212.Px / Co 11112.Px
  PTTM     : tien mat KAS (sheet Tien mat cua doi soat)          ngay ban        No 11112.Px / Co 131
  NTTK SMP : GD Thanh cong tren SMP.xlsx, So tien thuc tra       ngay ban        No 11213.Px / Co 131
             (ngay ban = ngay ca the; ca the truoc 6h sang -> hom truoc; khop ngay ban KAS 1.592/1.592 GD T11)
  CTNB SMP : dot chuyen tien trong SMP_CK.xlsx                   Ngay CK         No 11212.P1 / Co 11213.Px
  CTNB MB  : ACB tien rut ra Hinh thuc CTNB (ND '... - MB' / '- MAR' hoac Ghi chu MBBANK / MARKETING)
             1 dong sao ke = 1 phieu CTNB/yymm/NN                ngay hieu luc   No 11211.HO | 11212.MA / Co 11212.Px
             -> IMPORT_CTNB_MB_*.xlsx (--so MB=n; goi y = so CTNB/yymm lon nhat tren so tien gui + 1)
"""
import os
import re
import sys
from datetime import datetime, timedelta

import pandas as pd
from openpyxl import Workbook

import doi_soat_doanh_thu as ds
from tao_import import (ACC, DMY, H_CTNB, H_PC, H_PT, H_SMP, H_TK, LY_DO_THU, W_CTNB, W_PC, W_PT, W_SMP, W_TK,
                        bang_kiem_tra, chon_so, doc_ngay, load_master, load_smp_ck, load_so_misa, luu, ma_pos,
                        misa_vs_acb, sheet_import, tim, vn)

GIO_CHOT = 6   # ca the truoc 6h sang -> doanh thu hom truoc (giong bill qua dem / PTTM theo ngay mo bill)

LAI = "LAI NHAP VON"


def so_quy_tm(thu_muc):
    """Phieu thu PT/... da co tren MISA tu So_ke_toan_chi_tiet_quy_tien_mat*.xlsx (cung cot voi load_so_misa)."""
    import glob
    from openpyxl import load_workbook
    fs = sorted((f for f in glob.glob(os.path.join(thu_muc, "So_ke_toan_chi_tiet_quy_tien_mat*.xlsx"))
                 if not os.path.basename(f).startswith("~$")), key=os.path.getmtime)
    out = []
    if fs:
        for r in load_workbook(fs[-1], read_only=True, data_only=True).worksheets[0].iter_rows(min_row=7, values_only=True):
            m = re.search(r"/(\d{4})/(\d+)$", r[2]) if isinstance(r[2], str) and r[2].startswith("PT/") else None
            if m and isinstance(r[0], datetime):
                out.append(dict(Loai="PT", SoCT=r[2], Ngay=pd.Timestamp(r[0]).normalize(), YYMM=m.group(1),
                                So=int(m.group(2)), Tien=r[7] or 0, File=os.path.basename(fs[-1])))
    return pd.DataFrame(out, columns=["Loai", "SoCT", "Ngay", "YYMM", "So", "Tien", "File"])


def ngay_smp_misa(thu_muc):
    """Ngay da co NTTK SMP (TK doi ung 131) / CTNB SMP (doi ung 11213.*) that tren So tien gui NH.
    Can vi so CTNB/SMP/... va NTTK/SMP/... con dung cho chuyen ACB -> MBBank, chiet khau, lai MB."""
    import glob
    from openpyxl import load_workbook
    fs = sorted(glob.glob(os.path.join(thu_muc, "So_tien_gui_ngan_hang*.xlsx")), key=os.path.getmtime)
    kq = {"NTTK_SMP": set(), "CTNB_SMP": set(), "TIEN_SMP": {}}
    # doc het cac file so (vd 1 file TK 317806688 + 1 file TK 112 tong hop co 11213.Px); dong trung giua 2 file bo
    dong = {}
    for f in fs:
        if os.path.basename(f).startswith("~$"):
            continue
        for r in load_workbook(f, read_only=True, data_only=True).worksheets[0].iter_rows(min_row=5, values_only=True):
            if isinstance(r[2], str) and isinstance(r[0], datetime):
                dong[(r[0], r[2], str(r[4] or ""), r[5], r[6])] = r
    for r in dong.values():
        du = str(r[4] or "")
        if r[2].startswith("NTTK/SMP") and du == "131":
            d = pd.Timestamp(r[0]).normalize()
            kq["NTTK_SMP"].add(d)
            m = re.match(r"NTTK/SMP/P(\d{2})/", r[2])
            if m:
                k = (d, f"P{int(m.group(1))}")
                kq["TIEN_SMP"][k] = kq["TIEN_SMP"].get(k, 0) + (r[5] or 0)
        elif r[2].startswith("CTNB/SMP") and du.startswith("11213"):
            kq["CTNB_SMP"].add(pd.Timestamp(r[0]).normalize())
    return kq


# CTNB ACB (TK POS) -> MBBank / Marketing: TYPE -> (so TK den, TK No). Ghi de bang sheet co cot TYPE trong MaThongKe.
CTNB_DEN = {"MBBANK": ("2250488888", "11211.HO"), "MARKETING": ("42152157", "11212.MA")}
H_MB = ["Ngày hạch toán (*)", "Ngày chứng từ (*)", "Số chứng từ (*)", "TK Có (*)", "Số tiền", "Lý do chuyển",
        "Diễn giải (hạch toán)", "Mã thống kê", "Mã khoản mục chi phí", "Số tài khoản đi (*)", "Số tài khoản đến (*)",
        "TK Nợ (*)", "Mã đơn vị"]
W_MB = [13.0, 13.0, 15.0, 11.0, 15.0, 55.0, 55.0, 11.0, 11.0, 14.0, 14.0, 11.0, 10.0]


def ctnb_den(path_master):
    """Bang TYPE -> (TK den, TK No) tu sheet co cot TYPE trong MaThongKe (neu co), khong co thi dung CTNB_DEN."""
    den = dict(CTNB_DEN)
    try:
        for ten, df in pd.read_excel(path_master, sheet_name=None, dtype=str).items():
            if "TYPE" in df.columns and len(df.columns) >= 3:
                for ty, stk, tk in df.iloc[:, :3].dropna().itertuples(index=False):
                    den[str(ty).strip().upper()] = (str(stk).strip(), str(tk).strip())
    except Exception:
        pass
    return den


def loai_ctnb(nd, ghi):
    """Dong CTNB rut ra: 'CHUYEN TIEN NOI BO POS00x - MB...' -> MBBANK, '- MAR' -> MARKETING; cot Ghi chu ACB uu tien."""
    g = str(ghi or "").upper()
    for k in ("MARKETING", "MBBANK"):
        if k in g:
            return k
    m = re.search(r"NOI BO.*?-\s*(MB|MAR)", str(nd).upper())
    return {"MB": "MBBANK", "MAR": "MARKETING"}.get(m.group(1)) if m else None


def so_ctnb_misa(thu_muc):
    """CTNB/yymm/NN (chuyen ACB -> MB / Marketing) da co tren So tien gui NH: {(ngay, tien)} va so lon nhat theo yymm."""
    import glob
    from openpyxl import load_workbook
    fs = sorted(glob.glob(os.path.join(thu_muc, "So_tien_gui_ngan_hang*.xlsx")), key=os.path.getmtime)
    da, so_max = set(), {}
    if fs:
        for r in load_workbook(fs[-1], read_only=True, data_only=True).worksheets[0].iter_rows(min_row=5, values_only=True):
            m = re.match(r"CTNB/(\d{4})/(\d+)$", r[2]) if isinstance(r[2], str) else None
            if m and isinstance(r[0], datetime):
                da.add((pd.Timestamp(r[0]).normalize(), round(float(r[6] or r[5] or 0))))
                so_max[m.group(1)] = max(so_max.get(m.group(1), 0), int(m.group(2)))
    return da, so_max


def ngay_bill_smp(sg, bk):
    """NTTK SMP theo NGAY BILL KAS: GD ca the da gan bill (Code sau doi soat) -> ngay ban cua bill (= ngay mo bill,
    giong PTTM va bao cao doanh thu); GD chua gan bill -> ngay ca the (truoc 6h -> hom truoc)."""
    ngay = bk.set_index("Bill")["NgayMo"]
    sg = sg.copy()
    sg["NgayBan"] = sg["Code"].map(ngay).fillna(sg["NgayBan"]) if "Code" in sg.columns else sg["NgayBan"]
    return sg


def smp_theo_ngay_ban(s, M):
    """NTTK SMP: GD Thanh cong tren SMP.xlsx, cong So tien thuc tra theo POS x ngay ban.
    Tra ve (DataFrame GD da them NgayBan, ngay ca the cuoi cung)."""
    ok = s[s["OK"]].copy() if "OK" in s.columns else s[s["Trạng thái"] == "Thành công"].copy()
    gd = ok["GD"] if "GD" in ok.columns else pd.Series(pd.NaT, index=ok.index)
    gd = gd.fillna(pd.to_datetime(ok["Ngày phát sinh giao dịch"].astype(str).str.strip(),
                                  format="%d/%m/%Y %H:%M:%S", errors="coerce"))
    ok["GD"] = gd
    ok["NgayBan"] = (gd - timedelta(hours=GIO_CHOT)).dt.normalize()
    if "Tien" not in ok.columns:
        ok["Tien"] = pd.to_numeric(ok["Số tiền thực trả"], errors="coerce").fillna(0)
    if "POS" not in ok.columns or ok["POS"].isna().any():
        alias = {str(v).strip(): p for p, v in M["Mã SmartPay"].items() if pd.notna(v)} if "Mã SmartPay" in M else {}
        pos = ok["Mã chi nhánh"].astype(str).str.strip().map(alias)
        ok["POS"] = ok["POS"].fillna(pos) if "POS" in ok.columns else pos
    return ok, gd.max()


def doi_chieu_bill(kq, bk, sa, tu, den, ck_ngay, smp_ngay, pt_ngay, so, da_co, bo_sung, hl_du, tu_smp=None):
    """1 dong / bill KAS (ngay ban trong ky): tien CK / SMP / TM / khong thu theo sao ke + phieu MISA chua tien do.
    Kiem: phai thu = CK + SMP + TM + khong thu (con lech -> bill bi sot hoac thu sai)."""
    b = bk[bk["NgayMo"].between(tu, den)].copy()

    def phieu(loai, pfx, d, p, ngay_tao, ngay_misa):
        if pd.isna(d):
            return ""
        if (d, p) in bo_sung.get(loai, ()):
            return f"MISA + {pfx}/{ma_pos(p)}/{d:%y%m}/{so[loai][d]} (bổ sung)"
        if d in ngay_misa:
            return f"Đã có trên MISA {d:%d/%m}"
        if loai == "NTTK_SMP" and tu_smp is not None and d < tu_smp:
            return f"CHƯA KIỂM ĐƯỢC ({d:%d/%m}) – thiếu sổ TK 11213"
        if d in ngay_tao:
            return f"{pfx}/{ma_pos(p)}/{d:%y%m}/{so[loai][d]}"
        if d < tu:
            return f"Kỳ trước ({d:%d/%m})"
        return f"Chờ lần sau ({d:%d/%m})"

    # CK: dong sao ke ACB da gan bill -> ngay hieu luc, POS cua TK nhan
    ck_p = {}
    for r, c, x, note in kq["dt_ck"]:
        if c and x:
            hl = r["HL"]
            ten = (phieu("NTTK_ACB", "NTTK/ACB", hl, r["POS"], ck_ngay, da_co["NTTK_ACB"]) if hl <= den
                   else f"Chờ sao kê/lần sau (HL {hl:%d/%m})")
            ck_p.setdefault(c, []).append(ten)
    sm = sa[sa["Code"].notna()] if "Code" in sa.columns else sa.iloc[0:0]
    smp_p = {}
    for c, d, p in zip(sm["Code"], sm["NgayBan"], sm["POS"]):
        smp_p.setdefault(c, []).append(phieu("NTTK_SMP", "NTTK/SMP", d, p, smp_ngay, da_co["NTTK_SMP"]))
    rows = []
    for _, r in b.iterrows():
        phai = r["Tổng thanh toán"] - r["KhacHT"]
        ck, sp, tm = r["ACB CK"], r["SMP"], r["TM"]
        kt_ = phai if r["Trạng thái"] == ds.KHONG_THU else 0
        lech = ck + sp + tm + kt_ - phai
        ten_tm = phieu("PT", "PT", r["NgayMo"], r["POS"], pt_ngay, da_co["PT"]) if tm > 0 else ""
        if abs(lech) <= ds.LAM_TRON:
            tt = "Đủ"
        elif ck + sp + tm == 0:
            tt = "SÓT – chưa có tiền, chưa vào phiếu nào"
        else:
            tt = "Thu dư" if lech > 0 else "Thu thiếu"
        rows.append([r["POS"], r["NgayMo"], r["Bill"], r["Tổng thanh toán"], r["KhacHT"], phai,
                     ck, "; ".join(dict.fromkeys(ck_p.get(r["Bill"], []))),
                     sp, "; ".join(dict.fromkeys(smp_p.get(r["Bill"], []))),
                     tm, ten_tm, kt_, r["Khách nợ"], lech, tt, r["Gợi ý"], r["Ghi chú"]])
    cols = ["POS", "Ngày bán", "Bill", "Tiền bill KAS", "Thẻ VIP / voucher / nợ", "Phải thu", "CK (ACB)", "Phiếu CK",
            "SMP", "Phiếu SMP", "Tiền mặt", "Phiếu TM", "Không thu (MKT/KOC)", "Khách nợ", "Chênh lệch", "Kết quả",
            "Gợi ý", "Ghi chú KAS"]
    return pd.DataFrame(rows, columns=cols).sort_values(["Ngày bán", "POS", "Bill"])


def ghi_doi_chieu_bill(path, df, kq):
    from openpyxl import load_workbook
    from openpyxl.styles import Font
    wb = load_workbook(path)
    # tom tat dat dau: tong phai thu = CK + SMP + TM + khong thu
    ws0 = wb.create_sheet("Doi chieu bill", 0)
    ws0["A1"] = "ĐỐI CHIẾU BILL: mỗi bill KAS phải nằm đúng 1 chỗ – CK / SMP / Tiền mặt / Không thu"
    ws0["A1"].font = Font(bold=True, size=12, color="1F4E78")
    tong = [("Số bill", len(df)), ("Phải thu (KAS − VIP/voucher/nợ)", df["Phải thu"].sum()),
            ("CK (ACB)", df["CK (ACB)"].sum()), ("SMP", df["SMP"].sum()), ("Tiền mặt", df["Tiền mặt"].sum()),
            ("Không thu (MKT/KOC)", df["Không thu (MKT/KOC)"].sum()), ("Chênh lệch (phải = 0)", df["Chênh lệch"].sum()),
            ("Bill SÓT", int(df["Kết quả"].str.startswith("SÓT").sum())),
            ("Bill thu thiếu / dư", int(df["Kết quả"].isin(["Thu thiếu", "Thu dư"]).sum()))]
    for i, (k, v) in enumerate(tong, 2):
        ws0.cell(i, 1, k).font = Font(bold=True)
        ws0.cell(i, 2, v).number_format = "#,##0"
    r0 = len(tong) + 3
    for j, c in enumerate(df.columns, 1):
        x = ws0.cell(r0, j, c)
        x.font = Font(bold=True, color="FFFFFF")
        x.fill = ds.HDR_FILL
    loi = ds.FILL["bad"]
    for i, row in enumerate(df.itertuples(index=False), r0 + 1):
        for j, v in enumerate(row, 1):
            if isinstance(v, float) and pd.isna(v):
                v = None
            x = ws0.cell(i, j, v.to_pydatetime() if isinstance(v, pd.Timestamp) else v)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                x.number_format = "#,##0"
        ws0.cell(i, 2).number_format = "dd/mm/yyyy"
        if row[15] != "Đủ":
            ws0.cell(i, 16).fill = loi
    for j, w in enumerate([6, 11, 11, 13, 12, 13, 13, 28, 13, 28, 13, 28, 13, 11, 12, 24, 50, 20], 1):
        ws0.column_dimensions[chr(64 + j)].width = w
    ws0.freeze_panes = ws0.cell(r0 + 1, 4)
    ws0.auto_filter.ref = f"A{r0}:R{r0 + len(df)}"
    # tien ve co ma bill nhung KAS khong co bill -> file KAS xuat thieu
    ngoai = [(f"ACB dòng {r['Dong'] + 3}", r["GD"], c, r["In"]) for r, c, x, note in kq["dt_ck"] if note == "Bill không có trong KAS"]
    s = kq["s"]
    ngoai += [(f"SMP dòng {r['Dong']}", r["GD"], r["Code"], r["Tien"])
              for _, r in s[s["OK"] & s["Code"].notna() & ~s["Code"].isin(kq["b"]["Bill"])].iterrows()]
    if ngoai:
        ws1 = wb.create_sheet("Bill ngoai KAS", 1)
        for j, h in enumerate(["Nguồn", "Thời điểm", "Mã bill", "Số tiền", "Ghi chú"], 1):
            ws1.cell(1, j, h).font = Font(bold=True)
        for i, (n, g, c, x) in enumerate(ngoai, 2):
            for j, v in enumerate([n, g.to_pydatetime() if pd.notna(g) else None, c, x,
                                   "Bill ngày sau kỳ KAS – bình thường, có trong KAS lần sau"
                                   if pd.notna(g) and (g - timedelta(hours=ds.GIO_CHOT)).normalize() > kq["b"]["Ngay"].max()
                                   else "KAS XUẤT THIẾU bill này → xuất lại KAS (tiền vẫn nằm trong phiếu theo sao kê)"], 1):
                ws1.cell(i, j, v)
            ws1.cell(i, 2).number_format = "dd/mm/yyyy hh:mm"
            ws1.cell(i, 4).number_format = "#,##0"
        for j, w in enumerate([14, 16, 11, 13, 80], 1):
            ws1.column_dimensions[chr(64 + j)].width = w
    wb.save(path)
    n_sot = int((df["Kết quả"] != "Đủ").sum())
    thieu_kas = [c for _, g, c, _ in ngoai if pd.isna(g) or (g - timedelta(hours=ds.GIO_CHOT)).normalize() <= kq["b"]["Ngay"].max()]
    print(f"\n  ĐỐI CHIẾU BILL: {len(df)} bill · chênh lệch {ds.vnd(df['Chênh lệch'].sum())} · {n_sot} bill chưa đủ"
          + (f" · KAS XUẤT THIẾU {len(thieu_kas)} bill có tiền về: {', '.join(thieu_kas)} → xuất lại KAS" if thieu_kas else ""))


def main():
    import warnings
    warnings.filterwarnings("ignore")
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    args = sys.argv[1:]

    def opt(k):
        return args[args.index(k) + 1] if k in args and args.index(k) + 1 < len(args) else None

    so_cli = {}
    if opt("--so"):
        ten = {"ACB": "NTTK_ACB", "PC": "PC", "PT": "PT", "SMP": "NTTK_SMP", "CTNB": "CTNB_SMP", "MB": "CTNB_MB"}
        try:
            for cap in opt("--so").split(","):
                k, v = cap.split("=")
                so_cli[ten[k.strip().upper()]] = int(v)
        except (ValueError, KeyError):
            sys.exit("--so phải có dạng ACB=9,PC=9,PT=11,SMP=10,CTNB=8,MB=1")
    vi_tri = [x for i, x in enumerate(args) if not x.startswith("--") and (i == 0 or not args[i - 1].startswith("--"))]
    thu_muc = os.path.abspath(vi_tri[0] if vi_tri else os.path.dirname(os.path.abspath(__file__)))

    f = {t: ds.tim_file(thu_muc, t) for t in ["KAS", "ACB", "SMP"]}
    f["SMP_CK"] = tim(thu_muc, "SMP_CK")
    f["MaThongKe"] = tim(thu_muc, "MaThongKe")
    thieu = [t for t, p in f.items() if p is None]
    if thieu:
        sys.exit(f"THIẾU FILE trong {thu_muc}: " + ", ".join(t + ".xlsx" for t in thieu))
    print("Đang đối soát KAS, ACB, SMP trong:", thu_muc)
    M = load_master(f["MaThongKe"])
    a = ds.load_acb(f["ACB"])
    mkt = ds.bill_marketing(thu_muc)
    if mkt:
        print(f"  Bill không thu tiền (Marketing/KOC) từ báo cáo làm tay: {len(mkt)}")
    kq = ds.doi_soat(ds.load_kas(f["KAS"]), a, ds.load_smp(f["SMP"]), mkt)
    a = kq["a"]
    misa = pd.concat([x for x in (load_so_misa(thu_muc), so_quy_tm(thu_muc)) if len(x)] or [load_so_misa(thu_muc)],
                     ignore_index=True).drop_duplicates(["SoCT", "Ngay", "Tien"])
    if len(misa):
        print("  Sổ MISA:", ", ".join(sorted(set(misa["File"]))))
    if not (misa["Loai"] == "PT").any():
        print("  (không có sổ quỹ tiền mặt / nhật ký thu tiền → số PTTM gợi ý từ 1 và không chặn ngày PTTM đã nhập)")

    # ---- ky
    gd_max, hl_max = a["GD"].max(), a["HL"].max()
    # ngay hieu luc cuoi da du: ACB chot hieu luc ~17h30-18h; file loc theo ngay hieu luc nen GD sau chot (ngay sau)
    # khong co trong file -> GD cuoi tu 17h tro di (hoac sang ngay sau) la du
    # shortcut: chieu thu 7 ACB chot ~10h, sao ke xuat thu 7 truoc 17h se bi coi la chua du -> nhap --den neu can
    hl_du = hl_max if gd_max.normalize() > hl_max or gd_max.hour >= 17 else hl_max - timedelta(days=1)
    da_nhap = misa[misa["Loai"] == "NTTK_ACB"]["Ngay"].max() if len(misa) else None
    goi_tu = da_nhap + timedelta(days=1) if da_nhap is not None and pd.notna(da_nhap) else a["HL"].min()
    hoi = sys.stdin is not None and sys.stdin.isatty()
    x = "" if opt("--tu") or not hoi else input(f"Từ ngày (Enter = {goi_tu:%d/%m/%Y}): ").strip()
    tu = doc_ngay(opt("--tu") or x) if (opt("--tu") or x) else goi_tu
    # mac dinh den ngay cuoi sao ke: CK/PC ngay chua du tu hoan (loc), dot SMP da ve thi tao luon
    x = "" if opt("--den") or not hoi else input(f"Đến ngày (Enter = {hl_max:%d/%m/%Y}): ").strip()
    den = doc_ngay(opt("--den") or x) if (opt("--den") or x) else hl_max
    tu, den = min(tu, den), max(tu, den)
    print(f"\nTẠO FILE IMPORT {tu:%d/%m/%Y} – {den:%d/%m/%Y}")

    bo_qua, kt = [], []
    da_co = {l: set(misa.loc[misa["Loai"] == l, "Ngay"]) for l in ["NTTK_ACB", "PC", "PT"]}
    da_co.update(ngay_smp_misa(thu_muc))

    def loc(loai, ten, s_):
        """s_: Series tien theo ngay -> tap ngay duoc tao (bo ngay da co tren MISA, ngay hieu luc chua du)."""
        giu = set()
        for d, v in s_.items():
            if d in da_co[loai]:
                bo_qua.append((ten, d, v, "Ngày này đã có phiếu trên MISA (theo file sổ) → không tạo lại"))
            elif loai in ("NTTK_ACB", "PC") and d > hl_du:
                bo_qua.append((ten, d, v, f"Sao kê mới đến {gd_max:%d/%m %H:%M} → ngày {d:%d/%m} chưa đủ, để lần sau"))
            elif loai == "NTTK_SMP" and d > smp_ngay_du:
                bo_qua.append((ten, d, v, f"File SMP.xlsx mới đến {smp_gd_max:%d/%m %H:%M} → ngày bán {d:%d/%m} chưa đủ, "
                                          "để lần sau"))
            else:
                giu.add(d)
        return giu

    ky = a[(a["In"] > 0) & a["HL"].between(tu, den)]
    lai = ky[ky["ND"].str.upper().str.contains(LAI)]
    ky = ky.drop(lai.index)
    ck = ky[ky["HT"] == "CK"].groupby(["HL", "POS", "STK"])["In"].sum()
    dt = ky[ky["HT"] == "DTTM"]
    dt_g = dt.groupby(["HL", "POS", "STK"])["In"].sum()
    for _, r in ky[~ky["HT"].isin(["CK", "DTTM", "SMP"])].iterrows():
        bo_qua.append(("ACB", r["HL"], r["In"], f"Tiền vào chưa có Hình thức CK/DTTM/SMP: {r['ND'][:60]}"))
    # PTTM theo ngay MO bill (cot Gio vao co ngay khi mo hom truoc; khong co -> ngay KAS), giong so quy MISA 20-27/11
    bk = kq["b"].copy()
    mo = pd.to_datetime(bk["Giờ vào"].astype(str).str.extract(r"(\d{2}/\d{2}/\d{4})")[0], format="%d/%m/%Y")
    bk["NgayMo"] = mo.fillna(bk["NgayKAS"])
    # THU KHACH (Co 131) theo NGAY BILL KAS, khong bo sot bill: co so MISA cua loai phieu do thi quet tu dau thang
    # (ngay da nhap -> chi bo sung phan thieu), khong co so thi chi tu --tu
    dau_thang = tu.replace(day=1)
    tu_pt = dau_thang if (misa["Loai"] == "PT").any() else tu
    tu_smp = dau_thang if da_co["NTTK_SMP"] else tu
    if not da_co["NTTK_SMP"] and tu > dau_thang:
        bo_qua.append(("NTTK SMP", dau_thang, 0, f"Sổ tiền gửi không có phiếu NTTK/SMP (thiếu TK 11213) → NTTK SMP chỉ tạo "
                                                 f"từ {tu:%d/%m}, chưa kiểm được {dau_thang:%d/%m}–{tu - timedelta(days=1):%d/%m}: "
                                                 "xuất Sổ tiền gửi TK 112 (tổng hợp mọi TK) bỏ vào thư mục"))
    pt = bk[bk["NgayMo"].between(tu_pt, den) & (bk["TM"] > 0)].groupby(["NgayMo", "POS"])["TM"].sum()
    # NTTK SMP (thu khach): SMP.xlsx theo POS x NGAY BAN - giong PTTM
    sg, smp_gd_max = smp_theo_ngay_ban(kq["s"], M)
    sg = ngay_bill_smp(sg, bk)
    sg = sg[sg["NgayBan"].between(tu_smp, den)]
    for _, r in sg[sg["POS"].isna()].iterrows():
        bo_qua.append(("NTTK SMP", r["NgayBan"], r["Tien"], f"SMP.xlsx: mã chi nhánh {r['Mã chi nhánh']} không có trong "
                                                            "MaThongKe → bổ sung cột Mã SmartPay"))
    sm_g = sg.dropna(subset=["POS"]).groupby(["NgayBan", "POS"])["Tien"].sum()
    # ngay ban cuoi chi du khi file SMP xuat sau gio dong cua (>= 22h) hoac sang ngay sau
    smp_ngay_du = smp_gd_max.normalize() if smp_gd_max.hour >= 22 else smp_gd_max.normalize() - timedelta(days=1)
    # CTNB SMP (chuyen ve ACB): SMP_CK.xlsx theo POS x Ngay CK - giong PCTM
    c = load_smp_ck(f["SMP_CK"], M)
    ck_dot = c[c["NgayCK"].between(tu, den)]
    for _, r in ck_dot[ck_dot["POS"].isna()].iterrows():
        bo_qua.append(("CTNB SMP", r["NgayCK"], r["Tien"], f"SMP_CK: không xác định được POS (mã chi nhánh "
                                                           f"{r['Mã chi nhánh']}) → sửa SMP_CK"))
    ct_g = ck_dot.dropna(subset=["POS"]).groupby(["NgayCK", "POS"])["Tien"].sum()
    co_dot = set(c["NgayCK"].dropna())
    for d in pd.date_range(tu, min(den, gd_max.normalize())):
        if d.weekday() < 5 and d not in co_dot:
            bo_qua.append(("CTNB SMP", d, 0, "Ngày thường nhưng SMP_CK chưa có đợt chuyển này (thiếu file mail?)"))

    # Ngay da co phieu tren MISA: khong bo ca ngay ma so tung POS (script - MISA). Thieu > LAM_TRON -> phieu BO SUNG
    # (phuong an B, khong sua phieu cu). PT: so quy 11112 co du POS -> POS khong co tren MISA = thieu ca POS.
    # NTTK SMP: so tien gui co the khong du TK 11213 -> POS khong thay tren so chi canh bao.
    pt_misa = {}
    for _, r in misa[misa["Loai"] == "PT"].iterrows():
        m_ = re.match(r"PT/P(\d{2})/", r["SoCT"])
        if m_:
            k = (r["Ngay"], f"P{int(m_.group(1))}")
            pt_misa[k] = pt_misa.get(k, 0) + (r["Tien"] or 0)
    bo_sung = {"PT": set(), "NTTK_SMP": set()}            # (ngay, POS) la phieu bo sung

    def bu(loai, ten, s_, tren_misa, du_pos):
        s_ = s_.copy()
        for d in sorted(set(s_.index.get_level_values(0)) & da_co[loai]):
            co_pos = {p for (dd, p) in tren_misa if dd == d}
            for p in sorted(set(s_[s_.index.get_level_values(0) == d].index.get_level_values(1)) | co_pos):
                dung, cu = s_.get((d, p), 0), tren_misa.get((d, p), 0)
                lech = dung - cu
                if not du_pos and p not in co_pos:
                    s_.loc[(d, p)] = 0
                    if dung:
                        bo_qua.append((ten, d, dung, f"{p}: không thấy trên sổ MISA (sổ thiếu TK?) → kiểm tra tay, chưa tạo"))
                elif lech > ds.LAM_TRON:
                    s_.loc[(d, p)] = lech
                    bo_sung[loai].add((d, p))
                    bo_qua.append((ten, d, lech, f"{p}: MISA {ds.vnd(cu)} < đúng {ds.vnd(dung)} → tạo phiếu BỔ SUNG {ds.vnd(lech)}"))
                else:
                    s_.loc[(d, p)] = 0
                    if lech < -ds.LAM_TRON:
                        bo_qua.append((ten, d, lech, f"{p}: MISA {ds.vnd(cu)} > đúng {ds.vnd(dung)} → MISA thừa, kiểm tra tay"))
        s_ = s_[s_ > 0]
        da_co[loai] -= {d for d, _ in bo_sung[loai]}
        return s_

    da_co_goc = {k: set(v) for k, v in da_co.items() if isinstance(v, set)}
    pt = bu("PT", "PTTM", pt, pt_misa, True)
    sm_g = bu("NTTK_SMP", "NTTK SMP", sm_g, da_co["TIEN_SMP"], bool(da_co["NTTK_SMP"]))

    ngay = lambda s_: s_.groupby(level=0).sum() if len(s_) else pd.Series(dtype=float)
    ck_ngay = loc("NTTK_ACB", "NTTK ACB", ngay(ck))
    pc_ngay = loc("PC", "PCTM", ngay(dt_g))
    pt_ngay = loc("PT", "PTTM", ngay(pt))
    smp_ngay = loc("NTTK_SMP", "NTTK SMP", ngay(sm_g))
    ct_ngay = loc("CTNB_SMP", "CTNB SMP", ngay(ct_g))
    so = chon_so({"NTTK_ACB": ck_ngay, "PC": pc_ngay, "PT": pt_ngay, "NTTK_SMP": smp_ngay, "CTNB_SMP": ct_ngay},
                 misa, so_cli)

    # ---- 1. NTTK ACB + lai
    rows = []
    for (d, p, stk), v in ck.items():
        if d not in ck_ngay:
            continue
        m, hl = M.loc[p], vn(d)
        dg = f"Thu tiền bán hàng {m['DV']} (ACB) ngày {hl}"
        rows.append([(stk, "@"), (hl, "@"), (hl, "@"), (f"NTTK/ACB/{ma_pos(p)}/{d:%y%m}/{so['NTTK_ACB'][d]}", "@"),
                     (m["DV"], "@"), (m["KH"], "@"), (m["KM"], "@"), (m["TKCK"], "@"), (int(v), "#,##0"),
                     (dg, None), (dg, None), (131, "@"), (m["KH"], ACC), (m["DV"], ACC), (LY_DO_THU, None)])
    for d in sorted(ck_ngay):
        g = ck[ck.index.get_level_values(0) == d]
        kt.append(("NTTK ACB", d, len(g), int(g.sum()), "Sao kê ACB, Hình thức = CK (trừ lãi)", int(g.sum()), None,
                   f"số /{so['NTTK_ACB'][d]}"))
    # lai: so rieng NTTK/ACB/yymm/00N (khong co POS), tiep so lon nhat tren MISA
    so_lai = {}
    for _, r in lai.sort_values("STK").iterrows():
        yymm = f"{r['HL']:%y%m}"
        if yymm not in so_lai:
            cu = misa[misa["SoCT"].str.match(rf"^NTTK/ACB/{yymm}/\d{{3}}$")] if len(misa) else misa
            so_lai[yymm] = int(cu["SoCT"].str[-3:].astype(int).max()) if len(cu) else 0
        if r["HL"] in da_co["NTTK_ACB"] and len(misa[(misa["Ngay"] == r["HL"]) & misa["SoCT"].str.match(r"^NTTK/ACB/\d{4}/\d{3}$")]):
            bo_qua.append(("Lãi ACB", r["HL"], r["In"], "Ngày này đã có phiếu lãi trên MISA → không tạo lại"))
            continue
        so_lai[yymm] += 1
        m, hl = M.loc[r["POS"]], vn(r["HL"])
        dg = f"Lãi ngân hàng ACB tháng {r['HL']:%m/%Y} - {r['STK']}"
        rows.append([(r["STK"], "@"), (hl, "@"), (hl, "@"), (f"NTTK/ACB/{yymm}/{so_lai[yymm]:03d}", "@"),
                     ("HOS_KT", "@"), (None, "@"), ("HOS_12", "@"), (m["TKCK"], "@"), (int(r["In"]), "#,##0"),
                     (dg, None), (dg, None), (515, "@"), (None, ACC), ("HOS_KT", ACC), ("Thu khác", None)])
        kt.append(("Lãi ACB", r["HL"], 1, int(r["In"]), "Sao kê ACB, LAI NHAP VON", int(r["In"]), None,
                   f"NTTK/ACB/{yymm}/{so_lai[yymm]:03d} – TK {r['STK']}, Có 515"))
    wb = Workbook()
    sheet_import(wb, "NTTK", H_TK, W_TK, rows, 9, first=True)
    out = [os.path.join(thu_muc, f"IMPORT_TK_{tu:%d}-{den:%d%m%Y}.xlsx")]
    luu(wb, out[-1])

    # ---- 2. NTTK SMP (ngay ban, SMP.xlsx) + CTNB SMP (Ngay CK, SMP_CK.xlsx)
    rows, rows_ct = [], []
    p1 = M.loc["P1"]
    for (d, p), v in sm_g.items():
        if d not in smp_ngay:
            continue
        m, ng = M.loc[p], vn(d)
        dg = ("Bổ sung thu" if (d, p) in bo_sung["NTTK_SMP"] else "Thu") + f" tiền bán hàng {m['DV']} (SMP) ngày {ng}"
        rows.append([(d, "dd/mm/yyyy"), (d, DMY), (f"NTTK/SMP/{ma_pos(p)}/{d:%y%m}/{so['NTTK_SMP'][d]}", "@"),
                     (m["DV"], "@"), (m["KH"], "@"), (m["KM"], "@"), (m["TKSMP"], "@"), (131, "@"), (int(v), ACC),
                     (dg, None), (dg, None), (m["KH"], "@"), (m["DV"], "@"), (m["NOPSMP"], "@"), (LY_DO_THU, None)])
    for d in sorted(smp_ngay):
        g = sm_g[sm_g.index.get_level_values(0) == d]
        n_gd = int((sg["NgayBan"] == d).sum())
        if any(dd == d for dd, _ in bo_sung["NTTK_SMP"]):
            kt.append(("NTTK SMP", d, len(g), int(g.sum()), "Bổ sung (đúng − MISA)", None, None,
                       f"số /{so['NTTK_SMP'][d]}; BỔ SUNG"))
            continue
        kt.append(("NTTK SMP", d, len(g), int(g.sum()), "SMP.xlsx, GD thành công theo ngày bán", int(g.sum()), None,
                   f"số /{so['NTTK_SMP'][d]}; {n_gd} GD cà thẻ"))
    for (d, p), v in ct_g.items():
        if d not in ct_ngay:
            continue
        m = M.loc[p]
        ly = f"SmartPay chuyển tiền ngày  {d:%d/%m/%Y}"
        rows_ct.append([(d, DMY), (d, DMY), (int(v), "#,##0"),
                        (f"CTNB/SMP/{d:%y%m}/{so['CTNB_SMP'][d]:02d}", None), (m["TKSMP"], None),
                        (m["DV"], None), (ly, None), (ly, None), (m["KMNOP"], "@"), (m["NOPSMP"], "@"),
                        (str(p1["STK"]), "@"), (p1["TKCK"], "@"), (m["DV"], "@")])
    acb_smp = a[(a["HT"] == "SMP") & (a["In"] > 0)]
    dung = set()
    for d in sorted(ct_ngay):
        g = ct_g[ct_g.index.get_level_values(0) == d]
        tong = g.sum()
        khop = acb_smp[~acb_smp.index.isin(dung) & ((acb_smp["In"] - tong).abs() < 1)
                       & acb_smp["GD"].between(d, d + timedelta(days=5))]
        if len(khop):
            dung.add(khop.index[0])
            ghi = f"ACB 317806688 nhận {khop.iloc[0]['GD']:%d/%m} (SMP THANH TOAN, khớp số tiền)"
        else:
            ghi = "CHƯA thấy dòng SMP THANH TOAN khớp số tiền trên ACB"
        kt.append(("CTNB SMP", d, len(g), int(tong), "Dòng SMP về ACB 317806688",
                   int(khop.iloc[0]["In"]) if len(khop) else None, None, f"số /{so['CTNB_SMP'][d]:02d}; {ghi}"))
    # 11213 cuoi ky = GD ca the (ngay ban <= den) chua nam trong dot chuyen SMP_CK nao (Ngay CK <= den), khop ma bill + so tien
    R = r"(?<![A-Z0-9])(P\d{7})(?!\d)"
    sa, _ = smp_theo_ngay_ban(kq["s"], M)
    sa_all = ngay_bill_smp(sa.copy(), bk)
    sa = sa[sa["NgayBan"] <= den].copy()
    sa["Code"] = sa["Mô tả"].astype(str).str.upper().str.extract(R)[0]
    cc = c[c["NgayCK"] <= den].copy()
    cc["Code"] = cc["Mô tả"].astype(str).str.upper().str.extract(R)[0]
    if "Mã bill" in cc.columns:
        cc["Code"] = cc["Mã bill"].astype(str).str.upper().str.extract(R)[0].fillna(cc["Code"])
    da_chuyen = cc.groupby(["Code", "Tien"]).size().to_dict()
    sa = sa.sort_values("GD")
    sa["n"] = sa.groupby(["Code", "Tien"]).cumcount() + 1
    sa["Treo"] = [pd.isna(x) or n > da_chuyen.get((x, t), 0) for x, t, n in zip(sa["Code"], sa["Tien"], sa["n"])]
    treo = sa[sa["Treo"]]
    for p in sorted(M.index):
        g = treo[treo["POS"] == p]
        if len(g):
            kt.append(("11213 cuối kỳ", den, len(g), int(g["Tien"].sum()), f"{p}: cà thẻ chưa có trong đợt SMP_CK",
                       None, None, "ngày bán " + ", ".join(f"{d:%d/%m}" for d in sorted(set(g["NgayBan"])))
                       + ("; có GD Mô tả không có mã bill → kiểm tra tay" if g["Code"].isna().any() else "")))
    if not len(treo):
        kt.append(("11213 cuối kỳ", den, 0, 0, "Mọi GD cà thẻ đã nằm trong đợt SMP_CK", None, None, "11213 phải = 0"))
    if rows or rows_ct:
        wb = Workbook()
        sheet_import(wb, "NTTK (SMP)", H_SMP, W_SMP, rows, 9, first=True)
        sheet_import(wb, "CTNB_SMP", H_CTNB, W_CTNB, rows_ct, 3, label="CTNB: SMP", label_col=1)
        out.append(os.path.join(thu_muc, f"IMPORT_SMP_{tu:%d}-{den:%d%m%Y}.xlsx"))
        luu(wb, out[-1])

    # ---- 3. PTTM (ngay ban) + PCTM (ngay hieu luc)
    rows_pt = []
    for (d, p), v in pt.items():
        if d not in pt_ngay:
            continue
        m, ng = M.loc[p], vn(d)
        dg = ("Bổ sung thu" if (d, p) in bo_sung["PT"] else "Thu") + f" tiền bán hàng {m['DV']} (TM) ngày {ng}"
        rows_pt.append([(d, DMY), (d, DMY), (f"PT/{ma_pos(p)}/{d:%y%m}/{so['PT'][d]}", "@"), (m["DV"], "@"),
                        (m["KH"], "@"), (m["KM"], "@"), (m["TKTM"], "@"), ("131", "@"), (int(v), ACC),
                        (dg, None), (dg, None), (m["KH"], "@"), (m["DV"], "@"), (LY_DO_THU, None)])
    for d in sorted(pt_ngay):
        g = pt[pt.index.get_level_values(0) == d]
        bs = any(dd == d for dd, _ in bo_sung["PT"])
        kt.append(("PTTM", d, len(g), int(g.sum()), "Bổ sung (đúng − MISA)" if bs else "Tiền mặt KAS (đối soát, đã chia theo sao kê)",
                   None if bs else int(g.sum()), None, f"số /{so['PT'][d]}" + ("; BỔ SUNG" if bs else "")))
    rows_pc = []
    for (d, p, stk), v in dt_g.items():
        if d not in pc_ngay:
            continue
        m, hl = M.loc[p], vn(d)
        g = dt[(dt["HL"] == d) & (dt["STK"] == stk)]
        nb = sorted({ds.ngay_ban_nop(s_, t)[0] for s_, t in zip(g["ND"], g["GD"])} - {None})
        dg = f"{m['DV']} nộp tiền bán hàng ngày " + (", ".join(f"{x:%d/%m}" for x in nb[:-1]) + (", " if len(nb) > 1 else "")
                                                     + f"{nb[-1]:%d/%m/%Y}" if nb else hl)
        rows_pc.append([(stk, None), (hl, DMY), (hl, DMY), (f"PC/{ma_pos(p)}/{d:%y%m}/{so['PC'][d]}", None),
                        (m["DV"], None), (m["TKCK"], None), (m["TKTM"], None), (int(v), "#,##0"), (dg, None), (dg, None),
                        (m["DV"], ACC), (m["KMNOP"], None), ("Gửi tiền vào ngân hàng", None)])
    for d in sorted(pc_ngay):
        g = dt_g[dt_g.index.get_level_values(0) == d]
        kt.append(("PCTM", d, len(g), int(g.sum()), "Sao kê ACB, Hình thức = DTTM", int(g.sum()), None,
                   f"số /{so['PC'][d]}"))
    wb = Workbook()
    sheet_import(wb, "PTTM_MISA", H_PT, W_PT, rows_pt, 9, label="Phiếu Thu tiền mặt", label_col=1, first=True)
    sheet_import(wb, "PCTM_MISA", H_PC, W_PC, rows_pc, 8, label="Phiếu Chi CTNB POS nộp tiền", label_col=2)
    out.append(os.path.join(thu_muc, f"IMPORT_DTTM_{tu:%d}-{den:%d%m%Y}.xlsx"))
    luu(wb, out[-1])

    # ---- 4. CTNB MB: ACB (TK POS) chuyen noi bo sang MBBank / Marketing - 1 dong sao ke = 1 phieu, ngay hieu luc
    den_tk = ctnb_den(f["MaThongKe"])
    stk_pos = {str(v): p for p, v in M["STK"].items()}
    da_mb, so_mb_max = so_ctnb_misa(thu_muc)
    mb = a[(a["Out"] > 0) & (a["HT"] == "CTNB") & a["HL"].between(tu, den)].copy()
    mb["_p"] = mb["STK"].map(stk_pos).fillna("P99").str[1:].astype(int)
    mb = mb.sort_values(["HL", "_p", "GD"])          # moi dong sao ke 1 phieu -> khong can cho ngay du
    rows_mb, mb_ok = [], []
    for _, r in mb.iterrows():
        ty = loai_ctnb(r["ND"], r["Ghi chú"])
        p = stk_pos.get(r["STK"])
        if ty not in den_tk or p is None:
            bo_qua.append(("CTNB MB", r["HL"], r["Out"], f"Không rõ chuyển đi đâu / TK {r['STK']}: {r['ND'][:60]} "
                                                         "→ ghi MBBANK / MARKETING vào cột Ghi chú ACB"))
        elif (r["HL"], round(r["Out"])) in da_mb:
            bo_qua.append(("CTNB MB", r["HL"], r["Out"], f"{p} → {ty}: đã có phiếu CTNB trên MISA → không tạo lại"))
        else:
            mb_ok.append((r, ty, p))
    if mb_ok:
        yymm0 = f"{mb_ok[0][0]['HL']:%y%m}"
        goi_y = so_mb_max.get(yymm0, 0) + 1
        if "CTNB_MB" in so_cli:
            s0 = so_cli["CTNB_MB"]
        elif hoi:
            x = input(f"  CTNB MB   ({len(mb_ok)} phiếu, mỗi dòng sao kê 1 số) — gợi ý {goi_y}: ").strip()
            s0 = int(x) if x.isdigit() and int(x) > 0 else goi_y
        else:
            s0 = goi_y
        so_mb, n_thang = {}, {}
        for i, (r, ty, p) in enumerate(mb_ok):
            yymm = f"{r['HL']:%y%m}"
            n_thang[yymm] = n_thang.get(yymm, (s0 if yymm == yymm0 else so_mb_max.get(yymm, 0) + 1) - 1) + 1
            m, hl = M.loc[p], r["HL"]
            stk_den, tk_no = den_tk[ty]
            ly = f"Chuyển tiền nội bộ từ ACB ( {m['DV']}- {r['STK']}) sang {ty})"
            so_ct = f"CTNB/{yymm}/{n_thang[yymm]:02d}"
            so_mb[r.name] = so_ct
            rows_mb.append([(hl, DMY), (hl, DMY), (so_ct, "@"), (m["TKCK"], "@"), (int(r["Out"]), "#,##0"), (ly, None),
                            (ly, None), ("HOS_KT", "@"), (m["KMNOP"], "@"), (r["STK"], "@"), (stk_den, "@"),
                            (tk_no, "@"), (m["DV"], "@")])
        for d in sorted({r["HL"] for r, _, _ in mb_ok}):
            g = [(r, ty) for r, ty, _ in mb_ok if r["HL"] == d]
            tong = sum(r["Out"] for r, _ in g)
            ghi = "; ".join(f"{ty}: {ds.vnd(sum(r['Out'] for r, t_ in g if t_ == ty))}" for ty in sorted({t_ for _, t_ in g}))
            kt.append(("CTNB MB", d, len(g), int(tong), "Sao kê ACB, tiền rút ra Hình thức = CTNB", int(tong), None,
                       f"số {so_mb[g[0][0].name]}–{so_mb[g[-1][0].name][-2:]}; {ghi}"))
        wb = Workbook()
        sheet_import(wb, "CTNB", H_MB, W_MB, rows_mb, 5, label="CTNB: MB", label_col=1, first=True)
        out.append(os.path.join(thu_muc, f"IMPORT_CTNB_MB_{tu:%d}-{den:%d%m%Y}.xlsx"))
        luu(wb, out[-1])

    # ---- kiem tra
    thu_tu = ["NTTK ACB", "Lãi ACB", "PCTM", "PTTM", "NTTK SMP", "CTNB SMP", "CTNB MB", "11213 cuối kỳ"]
    kt.sort(key=lambda r: (thu_tu.index(r[0]), r[1]))
    out.append(os.path.join(thu_muc, f"KiemTra_Import_{tu:%d}-{den:%d%m%Y}.xlsx"))
    bang_kiem_tra(out[-1], kt, bo_qua, misa_vs_acb(thu_muc, a, M))
    dcb = doi_chieu_bill(kq, bk, sa_all, min(tu_pt, tu_smp), den, ck_ngay, smp_ngay, pt_ngay, so, da_co_goc, bo_sung, hl_du,
                         tu_smp)
    ghi_doi_chieu_bill(out[-1], dcb, kq)

    print()
    for loai, d, n, tien, dc_ten, dc, _, ghi in kt:
        lech = "" if dc is None or abs(tien - dc) < 1 else f"  LỆCH {ds.vnd(tien - dc)}"
        if loai.startswith("11213"):
            print(f"  {loai:<16} {d:%d/%m}  {n:>2} GD     {ds.vnd(tien):>14}   {dc_ten.split(':')[0]} – {ghi}")
            continue
        print(f"  {loai:<16} {d:%d/%m}  {n:>2} phiếu  {ds.vnd(tien):>14}   {ghi}{lech}")
    if bo_qua:
        print(f"\n  {len(bo_qua)} mục KHÔNG đưa vào import (xem sheet 'Khong dua vao import'):")
        for loai, d, v, ly in bo_qua[:12]:
            print(f"    {loai:<9} {d:%d/%m}  {ds.vnd(v):>14}  {ly}")
    print()
    for x in out:
        print("  ->", os.path.basename(x))


if __name__ == "__main__":
    main()
