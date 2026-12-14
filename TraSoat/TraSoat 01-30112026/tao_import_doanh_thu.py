"""Tao file import MISA (sao ke thu CK / SMP / DTTM) tu ket qua doi_soat_doanh_thu.py - khong can SMP_CK, KetQua_DoiChieu.

    python tao_import_doanh_thu.py [THU_MUC] [--tu dd/mm/yyyy] [--den dd/mm/yyyy] [--so ACB=9,PC=9,PT=11,SMP=10,CTNB=8]
    Can: KAS, ACB, SMP, MaThongKe (+ So_tien_gui_ngan_hang*, So_nhat_ky_thu_tien* xuat tu MISA de goi y so / chan nhap trung).

Phieu giong file import 20-27/11 (1 dong / phieu, POS x ngay):
  NTTK ACB : ACB Hinh thuc CK, tru dong lai (LAI NHAP VON)       ngay hieu luc   No 11212.Px / Co 131
  Lai ACB  : dong LAI NHAP VON -> NTTK/ACB/yymm/00N              ngay hieu luc   No 11212.Px / Co 515
  PCTM     : ACB Hinh thuc DTTM (POS nop tien mat)               ngay hieu luc   No 11212.Px / Co 11112.Px
  PTTM     : tien mat KAS (sheet Tien mat cua doi soat)          ngay ban        No 11112.Px / Co 131
  NTTK SMP : GD the thanh cong SMP.xlsx, POS x ngay MO bill (nhu PTTM)  ngay ban     No 11213.Px / Co 131
             (quet the = da thu tien, giong cam tien mat; khong cho SmartPay tra ve ACB)
  CTNB SMP : moi dong "SMP THANH TOAN" ve ACB, chia POS theo SMP.xlsx   ngay hieu luc  No 11212.P1 / Co 11213.Px
"""
import os
import re
import sys
from datetime import datetime, timedelta

import pandas as pd
from openpyxl import Workbook

import doi_soat_doanh_thu as ds
from tao_import import (ACC, DMY, H_CTNB, H_PC, H_PT, H_SMP, H_TK, LY_DO_THU, W_CTNB, W_PC, W_PT, W_SMP, W_TK,
                        bang_kiem_tra, chon_so, doc_ngay, load_master, load_so_misa, luu, ma_pos, misa_vs_acb,
                        sheet_import, tim, vn)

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
    kq = {"NTTK_SMP": set(), "CTNB_SMP": set()}
    if fs:
        for r in load_workbook(fs[-1], read_only=True, data_only=True).worksheets[0].iter_rows(min_row=5, values_only=True):
            if isinstance(r[2], str) and isinstance(r[0], datetime):
                du = str(r[4] or "")
                if r[2].startswith("NTTK/SMP") and du == "131":
                    kq["NTTK_SMP"].add(pd.Timestamp(r[0]).normalize())
                elif r[2].startswith("CTNB/SMP") and du.startswith("11213"):
                    kq["CTNB_SMP"].add(pd.Timestamp(r[0]).normalize())
    return kq


def chia_smp(a, s):
    """Moi dong SMP THANH TOAN tren ACB = tong cac ngay quyet toan (SMP.xlsx) chua tra, lien tiep, truoc ngay ve.
    Tra ve [(dong ACB, {POS: tien}, phan khong ro POS)]. Phan khong ro = GD thang truoc khong co trong SMP.xlsx."""
    ok = s[s["OK"]].copy()
    ok["QT"] = pd.to_datetime(ok["Ngày Quyết Toán"], format="%d/%m/%Y %H:%M:%S", errors="coerce").dt.normalize()
    ngay = ok.groupby("QT")["Tien"].sum()
    con = list(ngay.index)
    out = []
    for _, r in a[(a["HT"] == "SMP") & (a["In"] > 0)].sort_values("GD").iterrows():
        tong, lay = 0, []
        for d in [d for d in con if d < r["GD"].normalize()]:
            if tong + ngay[d] > r["In"] + 1:
                break
            tong += ngay[d]
            lay.append(d)
        con = [d for d in con if d not in lay]
        theo_pos = ok[ok["QT"].isin(lay)].groupby("POS")["Tien"].sum().to_dict()
        out.append((r, theo_pos, r["In"] - tong))
    return out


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
        ten = {"ACB": "NTTK_ACB", "PC": "PC", "PT": "PT", "SMP": "NTTK_SMP", "CTNB": "CTNB_SMP"}
        try:
            for cap in opt("--so").split(","):
                k, v = cap.split("=")
                so_cli[ten[k.strip().upper()]] = int(v)
        except (ValueError, KeyError):
            sys.exit("--so phải có dạng ACB=9,PC=9,PT=11,SMP=10,CTNB=8")
    vi_tri = [x for i, x in enumerate(args) if not x.startswith("--") and (i == 0 or not args[i - 1].startswith("--"))]
    thu_muc = os.path.abspath(vi_tri[0] if vi_tri else os.path.dirname(os.path.abspath(__file__)))

    f = {t: ds.tim_file(thu_muc, t) for t in ["KAS", "ACB", "SMP"]}
    f["MaThongKe"] = tim(thu_muc, "MaThongKe")
    thieu = [t for t, p in f.items() if p is None]
    if thieu:
        sys.exit(f"THIẾU FILE trong {thu_muc}: " + ", ".join(t + ".xlsx" for t in thieu))
    print("Đang đối soát KAS, ACB, SMP trong:", thu_muc)
    M = load_master(f["MaThongKe"])
    a = ds.load_acb(f["ACB"])
    kq = ds.doi_soat(ds.load_kas(f["KAS"]), a, ds.load_smp(f["SMP"]))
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
            elif loai in ("NTTK_ACB", "PC") and d > hl_du:      # SMP: dot ve 1 lan/ngay, da co dong la du
                bo_qua.append((ten, d, v, f"Sao kê mới đến {gd_max:%d/%m %H:%M} → ngày {d:%d/%m} chưa đủ, để lần sau"))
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
    pt = bk[bk["NgayMo"].between(tu, den) & (bk["TM"] > 0)].groupby(["NgayMo", "POS"])["TM"].sum()
    # NTTK SMP theo NGAY BAN = ngay mo bill (giong PTTM): quet the la da thu tien, khong cho SmartPay tra ve ACB.
    # GD khong gan duoc bill KAS (ma bill go sai...) -> ngay kinh doanh cua gio GD, POS theo ma chi nhanh SMP
    sk = kq["s"][kq["s"]["OK"]].copy()
    mo_bill = bk.drop_duplicates("Bill").set_index("Bill")["NgayMo"]
    co_bill = sk["Code"].isin(mo_bill.index)
    sk["NgayBan"] = sk["Code"].map(mo_bill).fillna((sk["GD"] - timedelta(hours=ds.GIO_CHOT)).dt.normalize())
    sk["P"] = sk["Code"].where(co_bill).str[:2].fillna(sk["POS"])
    sk = sk[sk["NgayBan"].between(tu, den)]
    for _, r in sk[sk["P"].isna()].iterrows():
        bo_qua.append(("NTTK SMP", r["NgayBan"], r["Tien"], f"GD SMP dòng {r['Dong']} ({r['Mô tả']}) không rõ POS "
                                                            f"(mã chi nhánh {r['CN']}) → sửa Mô tả trong SMP.xlsx"))
    for _, r in sk[~co_bill.reindex(sk.index) & sk["P"].notna()].iterrows():
        bo_qua.append(("NTTK SMP", r["NgayBan"], 0, f"(vẫn import) GD SMP dòng {r['Dong']} mô tả '{r['Mô tả']}' "
                                                    f"{ds.vnd(r['Tien'])} không khớp bill KAS → tính {r['P']} ngày "
                                                    f"{r['NgayBan']:%d/%m} theo giờ GD"))
    smp_ban = sk[sk["P"].notna()].groupby(["NgayBan", "P"])["Tien"].sum()
    # CTNB SMP: moi dot SMP THANH TOAN ve ACB (ngay hieu luc) chia POS theo ngay quyet toan SMP.xlsx
    smp = [(r, p, du) for r, p, du in chia_smp(a, kq["s"]) if tu <= r["HL"] <= den]
    # 1 ngay co the ve 2 dot (16/11) -> cong lai theo HL x POS
    sm_g = pd.DataFrame([(r["HL"], pos, v) for r, p, _ in smp for pos, v in p.items()],
                        columns=["HL", "POS", "v"]).groupby(["HL", "POS"])["v"].sum()
    for r, _, du in smp:
        if abs(du) >= 1:
            bo_qua.append(("SMP", r["HL"], du, f"Đợt SMP {ds.vnd(r['In'])} ngày {r['HL']:%d/%m}: {ds.vnd(du)} không khớp "
                                               "ngày quyết toán nào trong SMP.xlsx (GD tháng trước?) → nhập tay phần này"))

    ngay = lambda s_: s_.groupby(level=0).sum() if len(s_) else pd.Series(dtype=float)
    ck_ngay = loc("NTTK_ACB", "NTTK ACB", ngay(ck))
    pc_ngay = loc("PC", "PCTM", ngay(dt_g))
    pt_ngay = loc("PT", "PTTM", ngay(pt))
    smp_ngay = loc("NTTK_SMP", "NTTK SMP", ngay(smp_ban))
    ct_ngay = set()
    for d, v in ngay(sm_g).items():
        if d in da_co["CTNB_SMP"]:
            bo_qua.append(("CTNB SMP", d, v, "Ngày này đã có CTNB SMP trên MISA (theo file sổ) → không tạo lại"))
        else:
            ct_ngay.add(d)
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

    # ---- 2. NTTK SMP + CTNB SMP
    if len(smp_ngay) or len(ct_ngay):
        rows, rows_ct = [], []
        p1 = M.loc["P1"]
        for (d, p), v in smp_ban.items():
            if d not in smp_ngay:
                continue
            m, ng = M.loc[p], vn(d)
            dg = f"Thu tiền bán hàng {m['DV']} (SMP) ngày {ng}"
            rows.append([(d, "dd/mm/yyyy"), (d, DMY), (f"NTTK/SMP/{ma_pos(p)}/{d:%y%m}/{so['NTTK_SMP'][d]}", "@"),
                         (m["DV"], "@"), (m["KH"], "@"), (m["KM"], "@"), (m["TKSMP"], "@"), (131, "@"), (int(v), ACC),
                         (dg, None), (dg, None), (m["KH"], "@"), (m["DV"], "@"), (m["NOPSMP"], "@"), (LY_DO_THU, None)])
        for (d, p), v in sm_g.items():
            if d not in ct_ngay:
                continue
            m = M.loc[p]
            ly = f"SmartPay chuyển tiền ngày  {d:%d/%m/%Y}"
            rows_ct.append([(d, DMY), (d, DMY), (int(v), "#,##0"),
                            (f"CTNB/SMP/{d:%y%m}/{so['CTNB_SMP'][d]:02d}", None), (m["TKSMP"], None),
                            (m["DV"], None), (ly, None), (ly, None), (m["KMNOP"], "@"), (m["NOPSMP"], "@"),
                            (str(p1["STK"]), "@"), (p1["TKCK"], "@"), (m["DV"], "@")])
        # doi chieu NTTK SMP voi tien SMP doi soat gan cho bill KAS (cung ngay mo bill)
        smp_bill = bk.groupby("NgayMo")["SMP"].sum()
        for d in sorted(smp_ngay):
            g = smp_ban[smp_ban.index.get_level_values(0) == d]
            kt.append(("NTTK SMP", d, len(g), int(g.sum()), "SMP đã gán bill KAS (ngày mở bill)",
                       int(smp_bill.get(d, 0)), None, f"số /{so['NTTK_SMP'][d]}; ngày bán = ngày mở bill như PTTM"))
        for d in sorted(ct_ngay):
            g = sm_g[sm_g.index.get_level_values(0) == d]
            ve = sum(r["In"] for r, _, _ in smp if r["HL"] == d)
            kt.append(("CTNB SMP", d, len(g), int(g.sum()), "SMP THANH TOAN về ACB", int(ve), None,
                       f"CTNB /{so['CTNB_SMP'][d]:02d}; chia POS theo ngày quyết toán SMP.xlsx"))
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
        dg = f"Thu tiền bán hàng {m['DV']} (TM) ngày {ng}"
        rows_pt.append([(d, DMY), (d, DMY), (f"PT/{ma_pos(p)}/{d:%y%m}/{so['PT'][d]}", "@"), (m["DV"], "@"),
                        (m["KH"], "@"), (m["KM"], "@"), (m["TKTM"], "@"), ("131", "@"), (int(v), ACC),
                        (dg, None), (dg, None), (m["KH"], "@"), (m["DV"], "@"), (LY_DO_THU, None)])
    for d in sorted(pt_ngay):
        g = pt[pt.index.get_level_values(0) == d]
        kt.append(("PTTM", d, len(g), int(g.sum()), "Tiền mặt KAS (đối soát, đã chia theo sao kê)", int(g.sum()), None,
                   f"số /{so['PT'][d]}"))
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

    # ---- kiem tra
    thu_tu = ["NTTK ACB", "Lãi ACB", "PCTM", "PTTM", "NTTK SMP", "CTNB SMP"]
    kt.sort(key=lambda r: (thu_tu.index(r[0]), r[1]))
    out.append(os.path.join(thu_muc, f"KiemTra_Import_{tu:%d}-{den:%d%m%Y}.xlsx"))
    bang_kiem_tra(out[-1], kt, bo_qua, misa_vs_acb(thu_muc, a, M))

    print()
    for loai, d, n, tien, _, dc, _, ghi in kt:
        lech = "" if dc is None or abs(tien - dc) < 1 else f"  LỆCH {ds.vnd(tien - dc)}"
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
