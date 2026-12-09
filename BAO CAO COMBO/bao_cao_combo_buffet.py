# -*- coding: utf-8 -*-
"""
BÁO CÁO ALACARTE + COMBO & BUFFET từ MISA
------------------------------------------
Đầu vào (đặt chung thư mục với script, hoặc truyền đường dẫn):
  - SoBH*.xlsx         : MISA Sổ chi tiết bán hàng (tháng cần báo cáo)
  - SoVT*.xlsx         : MISA Sổ chi tiết vật tư hàng hóa (cùng tháng)
  - DanhMuc_BHXK.xlsx  : danh mục dùng chung với script BHXK (sheet HangHoa: Loại THCP, Master)

Logic:
  1. Alacarte   = SoBH, dòng Đơn giá > 0, gom theo POS + Mã thống kê + Mã hàng (SL, Doanh số).
  2. Combo/Buffet:
       - Mã cha  = mã có Loại THCP trong DanhMuc, hoặc Mã thống kê BUFFET/COMBO trên SoBH,
                   hoặc mã THCP trên SoVT có tên chứa COMBO/BUFFET/VÉ/SET.
       - Nhóm    = Master (DanhMuc). Mã cha không có Master -> tự làm Master.
       - Dòng cha: SL bán + Doanh số lấy từ SoBH (đơn giá > 0).
       - Dòng con: SoVT, Mã đối tượng THCP thuộc nhóm, Mã hàng <> Mã THCP (dòng 0đ đi kèm).
       - Món 0đ "THCP là chính nó" (gạo, hấp hương...), THCP tặng kèm không bán (PANNA COTTA - Tặng khi dùng
         combo), hàng tặng/KM: lần theo chứng từ bán hàng ghi ở Diễn giải SoVT ("... của chứng từ P1029417")
         -> đơn có combo/buffet món chính thì gắn vào nhóm đó (ô vàng, có ghi chú).
  3. Alacarte 0đ đi kèm: món 0đ THCP là chính nó trong đơn không có combo (lẩu đi kèm LẨU / NGƯỜI, gạo...)
     -> sheet Alacarte_0d_DiKem.
  4. Sheet KiemTra: mã cha mới chưa khai Master, THCP bị bỏ qua (phiếu quà tặng/KM), đối chiếu tổng.

Chạy:  python bao_cao_combo_buffet.py [SoBH.xlsx] [SoVT.xlsx] [DanhMuc_BHXK.xlsx]
"""
import sys, os, glob, re, unicodedata, time
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

# ---------------- cấu hình ----------------
MTK_CHA = {"BUFFET", "COMBO"}                       # Mã thống kê SoBH coi là mã cha
TU_KHOA_CHA = ["COMBO", "BUFFET", "VÉ", "SET"]      # tên THCP chứa -> mã cha
POS_MAC_DINH = [f"POS{i:03d}" for i in range(1, 10)]
MAU_CT_BH = r"\bP\d{6,}\b"                          # số chứng từ SoBH trong Diễn giải SoVT ("... của chứng từ P1029417")
LOAI_MON_CHINH = {"THCP", "THCP_A"}                # Loại THCP của combo/buffet món chính (khác: Vé Buffet, Panna)
DI_KEM_ALACARTE = {"311200206": "LẨU"}              # đơn có bán mã này (LẨU / NGƯỜI) -> món 0đ tên bắt đầu "LẨU" là của Alacarte
GAN_HANG_TANG_VAO_COMBO = True                      # hàng tặng/KM (vd CUA HẤP XỐT TOMYUM - HÀNG TẶNG) xuất trong đơn combo
                                                    # -> True: hiện trong nhóm combo của đơn; False: để ở KiemTra


def engine():
    if os.environ.get("XL_ENGINE"):
        return os.environ["XL_ENGINE"]
    try:
        import python_calamine  # noqa: F401
        return "calamine"
    except ImportError:
        return "openpyxl"


def ma(x):
    """Chuẩn hóa mã hàng về chuỗi (310201565.0 -> 310201565)."""
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    s = str(x).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return s


def khoa_vn(s):
    """Khóa sắp xếp tiếng Việt đơn giản (bỏ dấu, Đ sau D)."""
    s = str(s).upper().replace("Đ", "D￿")
    s = unicodedata.normalize("NFD", s)
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def doc_misa(path, sheet_hint):
    """Đọc báo cáo MISA: tự tìm dòng tiêu đề (có 'Mã hàng'), ghép dòng tiêu đề phụ (Số lượng/Giá trị)."""
    xl = pd.ExcelFile(path, engine=engine())
    sh = next((s for s in xl.sheet_names if sheet_hint.upper() in s.upper()), xl.sheet_names[0])
    raw = xl.parse(sh, header=None, dtype=object)
    hdr = next(i for i in range(min(15, len(raw))) if "Mã hàng" in [str(v).strip() for v in raw.iloc[i]])
    top = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[hdr]]
    sub = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[hdr + 1]]
    co_sub = any(v in ("Số lượng", "Giá trị") for v in sub)
    cols, prev = [], ""
    for t, s in zip(top, sub):
        prev = t or prev
        cols.append(f"{prev}|{s}" if co_sub and s else (t or prev))
    df = raw.iloc[hdr + (2 if co_sub else 1):].copy()
    df.columns = cols
    df = df.loc[:, ~pd.Index(cols).duplicated()]
    df["Mã hàng"] = df["Mã hàng"].map(ma)
    df = df[df["Mã hàng"] != ""]
    return df, sh


def tim_file(mau, loai_tru=()):
    for f in sorted(glob.glob(mau)):
        if not any(x in os.path.basename(f) for x in loai_tru) and not os.path.basename(f).startswith("~$"):
            return f
    return None


def main():
    t0 = time.time()
    here = os.path.dirname(os.path.abspath(__file__))
    a = sys.argv[1:]
    f_bh = a[0] if len(a) > 0 else tim_file(os.path.join(here, "*SoBH*.xlsx"))
    f_vt = a[1] if len(a) > 1 else tim_file(os.path.join(here, "*SoVT*.xlsx"))
    f_dm = a[2] if len(a) > 2 else tim_file(os.path.join(here, "*DanhMuc*.xlsx"))
    for n, f in [("SoBH", f_bh), ("SoVT", f_vt), ("DanhMuc", f_dm)]:
        if not f or not os.path.exists(f):
            sys.exit(f"Không tìm thấy file {n}")
        print(f"{n:8}: {os.path.basename(f)}")

    # ---------- Danh mục ----------
    dm = pd.read_excel(f_dm, sheet_name="HangHoa", dtype=str)
    dm["Mã KAS"] = dm["Mã KAS"].map(ma)
    dm = dm[dm["Mã KAS"] != ""].drop_duplicates("Mã KAS")
    ten_dm = dict(zip(dm["Mã KAS"], dm["Tên hàng"].str.strip()))
    loai = {k: v for k, v in zip(dm["Mã KAS"], dm["Loại THCP"]) if pd.notna(v) and str(v).strip()}
    master_dm = {k: ma(v) for k, v in zip(dm["Mã KAS"], dm["Master"]) if pd.notna(v) and ma(v)}
    try:
        pos_dm = pd.read_excel(f_dm, sheet_name="POS", dtype=str)["Đơn vị"].dropna().tolist()
    except Exception:
        pos_dm = POS_MAC_DINH

    # ---------- SoBH ----------
    bh, _ = doc_misa(f_bh, "BÁN HÀNG")
    bh = bh[bh["Số chứng từ"].notna()].copy()
    for c in ["Số lượng bán", "Đơn giá", "Doanh số bán"]:
        bh[c] = pd.to_numeric(bh[c], errors="coerce").fillna(0)
    bh["POS"] = bh["Mã đơn vị kinh doanh"].astype(str).str.strip()
    bh["MTK"] = bh["Mã thống kê"].fillna("").astype(str).str.strip()
    thang = pd.to_datetime(bh["Ngày hạch toán"], errors="coerce").dropna()
    nhan_thang = f"{thang.dt.month.mode()[0]:02d}.{thang.dt.year.mode()[0]}" if len(thang) else "??"
    bh_ban = bh[bh["Đơn giá"] > 0]

    # ---------- SoVT ----------
    vt, _ = doc_misa(f_vt, "VẬT TƯ")
    c_sl = "Xuất (SL)" if "Xuất (SL)" in vt.columns else "Xuất|Số lượng"
    vt["SL"] = pd.to_numeric(vt[c_sl], errors="coerce").fillna(0)
    if "Loại chứng từ" in vt.columns:
        vt = vt[vt["Loại chứng từ"].astype(str).str.contains("Xuất kho bán hàng", na=False)]
    vt["THCP"] = vt["Mã đối tượng THCP"].map(ma)
    vt["POS"] = vt["Mã đơn vị"].astype(str).str.strip()
    vt = vt[(vt["SL"] != 0) & (vt["THCP"] != "")].copy()
    vt["DGB"] = pd.to_numeric(vt["Đơn giá bán"], errors="coerce").fillna(0) if "Đơn giá bán" in vt.columns else 0
    vt["SoCT"] = vt["Số chứng từ"].astype(str).str.strip()
    vt["CT_goc"] = vt["SoCT"].str.replace(r"\.\d+$", "", regex=True)   # PXK0175093.1 -> PXK0175093
    dg = vt["Diễn giải"] if "Diễn giải" in vt.columns else pd.Series("", index=vt.index)
    vt["DON"] = [tuple(re.findall(MAU_CT_BH, str(x))) for x in dg]      # chứng từ bán hàng (SoBH) được tham chiếu
    vt["MTK"] = vt["Mã thống kê"].fillna("").astype(str).str.strip() if "Mã thống kê" in vt.columns else ""
    ten_thcp = vt.groupby("THCP")["Tên đối tượng THCP"].agg(lambda s: s.mode().iat[0])

    # ---------- Xác định mã cha ----------
    cha = set(loai)
    cha |= set(bh_ban.loc[bh_ban["MTK"].str.upper().isin(MTK_CHA), "Mã hàng"])
    co_con = set(vt.loc[vt["Mã hàng"] != vt["THCP"], "THCP"])   # THCP thực sự có món con đi kèm
    for k, t in ten_thcp.items():
        if k in co_con and any(w in str(t).upper() for w in TU_KHOA_CHA):
            cha.add(k)
    master = {c: master_dm.get(c, c) for c in cha}

    def goi_y_master(code, name):
        """Gợi ý Master cho mã cha mới: bỏ đuôi (TRẺ EM) / - Mua... rồi tìm tên Master trùng."""
        goc = re.sub(r"\s*(\(TRẺ EM\)|-\s*MUA.*|-\s*HÀNG.*|-\s*SOFT.*|-\s*GIỮ.*|-\s*ƯU ĐÃI.*)\s*$", "",
                     str(name).upper()).strip()
        for m in set(master_dm.values()) | {k for k, v in loai.items() if k not in master_dm}:
            if khoa_vn(ten_dm.get(m, "")).strip() == khoa_vn(goc) and m != code:
                return m
        return ""

    def ten(code, fallback=""):
        return ten_dm.get(code) or fallback or code

    ten_bh = bh.groupby("Mã hàng")["Tên hàng"].agg(lambda s: s.mode().iat[0])
    ten_vt = vt.groupby("Mã hàng")["Tên hàng"].agg(lambda s: s.mode().iat[0])

    POS = list(dict.fromkeys(pos_dm + sorted(set(bh["POS"]) | set(vt["POS"]))))
    POS = [p for p in POS if p and p != "nan"]

    # ---------- Alacarte ----------
    ala = (bh_ban.groupby(["POS", "MTK", "Mã hàng"], as_index=False)
           .agg(SL=("Số lượng bán", "sum"), DS=("Doanh số bán", "sum")))
    ala["Tên"] = [ten(c, ten_bh.get(c, "")) for c in ala["Mã hàng"]]
    ala = ala.sort_values(["POS", "MTK", "Mã hàng"]).reset_index(drop=True)

    # ---------- Combo / Buffet ----------
    head = (bh_ban[bh_ban["Mã hàng"].isin(cha)]
            .pivot_table(index="Mã hàng", columns="POS", values=["Số lượng bán", "Doanh số bán"],
                         aggfunc="sum", fill_value=0))
    cha_ban = cha & set(head.index)                 # mã cha có dòng bán thực tế (đơn giá > 0)

    # Mã cha + doanh số theo từng chứng từ bán hàng (SoBH) và theo phiếu xuất gốc (SoVT, dòng có giá)
    don_cha = (bh_ban[bh_ban["Mã hàng"].isin(cha_ban)]
               .groupby(["Số chứng từ", "Mã hàng"])["Doanh số bán"].sum())
    cha_theo_don = {}
    for (d, c), v in don_cha.items():
        cha_theo_don.setdefault(str(d).strip(), {})[c] = float(v)
    pxk_cha = (vt[(vt["DGB"] > 0) & vt["Mã hàng"].isin(cha_ban)]
               .assign(GT=lambda d: d["DGB"] * d["SL"]).groupby(["CT_goc", "Mã hàng"])["GT"].sum())
    cha_theo_pxk = {}
    for (d, c), v in pxk_cha.items():
        cha_theo_pxk.setdefault(d, {})[c] = float(v)

    def cha_cua_dong(don, ct_goc):
        """Các mã cha bán trong cùng đơn: ưu tiên chứng từ SoBH ghi ở Diễn giải, không có thì theo phiếu xuất gốc."""
        kq = {}
        for d in don:
            for c, v in cha_theo_don.get(d, {}).items():
                kq[c] = kq.get(c, 0) + v
        return kq or cha_theo_pxk.get(ct_goc, {})

    # Phân loại dòng xuất kho 0đ:
    #   CON   : món con gắn THCP = mã cha có bán (logic cũ)
    #   KEM   : 0đ trong đơn có combo món chính nhưng THCP là chính nó (gạo, hấp hương...), THCP tặng kèm
    #           không có dòng bán (PANNA COTTA - Tặng khi dùng combo), hoặc hàng tặng/KM -> gắn vào combo của đơn
    #   ALA0  : 0đ, THCP là chính nó, đơn không có combo món chính (lẩu đi kèm LẨU / NGƯỜI, gạo đi kèm món hấp...)
    #   KHAC  : phiếu quà tặng / KM ngoài đơn combo
    vt0 = vt[(vt["DGB"] == 0)].copy()
    la_con = vt0["THCP"].isin(cha_ban) & (vt0["Mã hàng"] != vt0["THCP"])
    mon_nhom = {}                                    # Master -> các món con vốn có của nhóm
    for mh, c in zip(vt0.loc[la_con, "Mã hàng"], vt0.loc[la_con, "THCP"]):
        mon_nhom.setdefault(master[c], set()).add(mh)

    def nhan_mon(c, mh):
        """Mã cha c có nhận món 0đ mh của đơn không: combo/buffet món chính (Loại THCP / THCP_A, hoặc mã cha
        tự phát hiện có món con); vé buffet tráng miệng / set panna chỉ nhận món vốn có trong nhóm."""
        return la_mon_chinh(c) or mh in mon_nhom.get(master[c], ())

    def la_mon_chinh(c):
        return str(loai[c]).strip() in LOAI_MON_CHINH if c in loai else bool(mon_nhom.get(master[c]))

    ma_ban_don = bh_ban.groupby(bh_ban["Số chứng từ"].astype(str).str.strip())["Mã hàng"].apply(set).to_dict()
    ma_ban_pxk = vt[vt["DGB"] > 0].groupby("CT_goc")["Mã hàng"].apply(set).to_dict()

    def thuoc_alacarte(mh, don, ctg):
        """Món 0đ đi kèm một món Alacarte có giá trong cùng đơn (vd LẨU NẤM đi kèm LẨU / NGƯỜI)."""
        ban = set().union(*(ma_ban_don.get(d, set()) for d in don)) if don else ma_ban_pxk.get(ctg, set())
        tmh = ten_vt.get(mh, "").upper()
        return any(k in ban and tmh.startswith(tien_to) for k, tien_to in DI_KEM_ALACARTE.items())

    loai_dong, cha_gan = [], []
    for con_, thcp, mh, don, ctg in zip(la_con, vt0["THCP"], vt0["Mã hàng"], vt0["DON"], vt0["CT_goc"]):
        if con_:
            loai_dong.append("CON"); cha_gan.append(thcp); continue
        if mh == thcp and mh in cha and str(loai.get(mh, "THCP")).strip() in LOAI_MON_CHINH:
            # chính mã combo/buffet xuất 0đ (vd BUFFET 349K - Mua 1 tặng 1) -> không là món con
            loai_dong.append("CHA0"); cha_gan.append(""); continue
        tang = thcp not in cha and mh != thcp            # THCP quà tặng/KM
        ds_cha = {c: v for c, v in cha_cua_dong(don, ctg).items() if nhan_mon(c, mh)}
        if ds_cha and (not tang or GAN_HANG_TANG_VAO_COMBO) and not thuoc_alacarte(mh, don, ctg):
            loai_dong.append("KEM"); cha_gan.append(ds_cha); continue
        if thcp in cha and mh != thcp:                   # THCP cha không có bán, đơn không có combo
            loai_dong.append("CON"); cha_gan.append(thcp); continue
        loai_dong.append("ALA0" if mh == thcp else "KHAC"); cha_gan.append("")
    vt0["LOAI"] = loai_dong

    # Mã cha cho dòng KEM khi đơn có nhiều nhóm combo: ưu tiên combo món chính, rồi nhóm vốn có món này,
    # rồi nhóm doanh số lớn nhất
    nhieu_nhom = 0
    chon = []
    for mh, ds in zip(vt0["Mã hàng"], cha_gan):
        if not isinstance(ds, dict):
            chon.append(ds); continue
        if len({master[c] for c in ds}) > 1:
            nhieu_nhom += 1
        chon.append(max(ds, key=lambda c: (la_mon_chinh(c), mh in mon_nhom.get(master[c], ()), ds[c], c)))
    vt0["CHA"] = chon

    con = vt0[vt0["LOAI"].isin(["CON", "KEM"])].copy()
    con["THCP"] = con["CHA"]
    con["Master"] = con["THCP"].map(master)
    con_pv = con.pivot_table(index=["Master", "Mã hàng"], columns="POS", values="SL",
                             aggfunc="sum", fill_value=0)
    kem_sl = con[con["LOAI"] == "KEM"].groupby(["Master", "Mã hàng"])["SL"].sum()
    ala0 = (vt0[vt0["LOAI"] == "ALA0"].groupby(["POS", "MTK", "Mã hàng"], as_index=False)
            .agg(SL=("SL", "sum")))
    ala0["Tên"] = [ten(c, ten_vt.get(c, "")) for c in ala0["Mã hàng"]]
    ala0 = ala0.sort_values(["POS", "MTK", "Mã hàng"]).reset_index(drop=True)

    groups = {}
    for c in cha:
        co_ban = c in head.index
        co_con = c in set(con["THCP"])
        if co_ban or co_con:
            groups.setdefault(master[c], set()).add(c)
    for m in groups:
        groups[m].add(m) if m in head.index else None

    def ten_nhom(m):
        return ten(m, ten_bh.get(m, "") or ten_thcp.get(m, ""))

    thu_tu = sorted(groups, key=lambda m: khoa_vn(ten_nhom(m)))

    # ---------- Ghi Excel ----------
    wb = Workbook()
    ws = wb.active
    ws.title = "Report Combo Buffet"
    b = Font(bold=True)
    thin = Side(style="thin", color="999999")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_cha = PatternFill("solid", fgColor="FFF2CC")
    fill_tong = PatternFill("solid", fgColor="DDEBF7")
    fill_kem = PatternFill("solid", fgColor="FFFF99")   # dòng có món 0đ gắn theo chứng từ
    fill_hdr = PatternFill("solid", fgColor="D9D9D9")
    numf = "#,##0;-#,##0;"

    nP = len(POS)
    cTSL, cTGT = 3 + 2 * nP, 4 + 2 * nP
    ws.cell(1, 1, "Báo Cáo BUFFET COMBO").font = Font(bold=True, size=14)
    ws.cell(1, 3, f"Tháng {nhan_thang.replace('.', '/')}").font = b
    ws.cell(2, 1, "Mã hàng"); ws.cell(2, 2, "Tên hàng")
    ws.merge_cells(start_row=2, start_column=1, end_row=3, end_column=1)
    ws.merge_cells(start_row=2, start_column=2, end_row=3, end_column=2)
    for i, p in enumerate(POS):
        c = 3 + 2 * i
        ws.cell(2, c, p)
        ws.merge_cells(start_row=2, start_column=c, end_row=2, end_column=c + 1)
        ws.cell(3, c, "Số lượng bán"); ws.cell(3, c + 1, "Giá trị")
    ws.cell(2, cTSL, "Tổng SL"); ws.cell(2, cTGT, "Tổng Giá trị")
    ws.merge_cells(start_row=2, start_column=cTSL, end_row=3, end_column=cTSL)
    ws.merge_cells(start_row=2, start_column=cTGT, end_row=3, end_column=cTGT)
    for r in (2, 3):
        for c in range(1, cTGT + 1):
            x = ws.cell(r, c); x.font = b; x.fill = fill_hdr; x.border = bd
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def ghi_tong_dong(r):
        sl = "+".join(f"{get_column_letter(3 + 2 * i)}{r}" for i in range(nP))
        gt = "+".join(f"{get_column_letter(4 + 2 * i)}{r}" for i in range(nP))
        ws.cell(r, cTSL, f"={sl}"); ws.cell(r, cTGT, f"={gt}")

    r = 4
    tong_cha_gt = 0.0
    tong_con_sl = 0.0
    tong_kem_sl = 0.0
    canh_bao_nhom = []
    for m in thu_tu:
        heads = sorted(groups[m], key=lambda c: (c != m, c))
        for h in heads:
            ws.cell(r, 1, h); ws.cell(r, 2, ten(h, ten_bh.get(h, "") or ten_thcp.get(h, "")))
            for i, p in enumerate(POS):
                sl = head.loc[h, ("Số lượng bán", p)] if (h in head.index and ("Số lượng bán", p) in head.columns) else 0
                gt = head.loc[h, ("Doanh số bán", p)] if (h in head.index and ("Doanh số bán", p) in head.columns) else 0
                if sl: ws.cell(r, 3 + 2 * i, float(sl))
                if gt: ws.cell(r, 4 + 2 * i, float(gt)); tong_cha_gt += float(gt)
            ghi_tong_dong(r)
            for c in range(1, cTGT + 1):
                ws.cell(r, c).fill = fill_cha; ws.cell(r, c).font = b; ws.cell(r, c).border = bd
            if h not in head.index:
                canh_bao_nhom.append((h, ten(h, ten_thcp.get(h, "")), "Có món con trên SoVT nhưng không có dòng bán (đơn giá > 0) trên SoBH"))
            r += 1
        r0 = r
        if m in con_pv.index.get_level_values(0):
            sub = con_pv.loc[m]
            for code in sorted(sub.index):
                ws.cell(r, 1, code); ws.cell(r, 2, ten(code, ten_vt.get(code, "")))
                for i, p in enumerate(POS):
                    v = sub.loc[code, p] if p in sub.columns else 0
                    if v: ws.cell(r, 3 + 2 * i, float(v)); tong_con_sl += float(v)
                ghi_tong_dong(r)
                for c in range(1, cTGT + 1):
                    ws.cell(r, c).border = bd
                kem = float(kem_sl.get((m, code), 0))
                if kem:
                    tong_kem_sl += kem
                    for c in (1, 2):
                        ws.cell(r, c).fill = fill_kem
                    ws.cell(r, 2).comment = Comment(
                        f"Trong đó {kem:,.0f} là món 0đ gắn theo chứng từ bán combo "
                        "(THCP là chính nó / tặng kèm / hàng tặng)", "BaoCao")
                r += 1
        else:
            canh_bao_nhom.append((m, ten_nhom(m), "Có bán nhưng không có món con 0đ nào trên SoVT"))
        ws.cell(r, 1, "Tổng cộng món ăn")
        for c in range(3, cTGT + 1):
            L = get_column_letter(c)
            ws.cell(r, c, f"=SUM({L}{r0}:{L}{r - 1})" if r > r0 else 0)
        for c in range(1, cTGT + 1):
            ws.cell(r, c).fill = fill_tong; ws.cell(r, c).font = b; ws.cell(r, c).border = bd
        r += 2

    for row in ws.iter_rows(min_row=4, max_row=r, min_col=3, max_col=cTGT):
        for x in row:
            x.number_format = numf
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 45
    for c in range(3, cTGT + 1):
        ws.column_dimensions[get_column_letter(c)].width = 12 if c % 2 else 14
    ws.column_dimensions[get_column_letter(cTGT)].width = 16
    ws.freeze_panes = "C4"

    # Alacarte
    wa = wb.create_sheet(f"Alacarte_T{nhan_thang}")
    wa.cell(1, 1, "BÁO CÁO ALACARTE").font = Font(bold=True, size=14)
    wa.cell(1, 4, f"THÁNG {nhan_thang.replace('.', '-')}").font = b
    n = len(ala)
    wa.cell(2, 2, "Tổng cộng").font = b
    wa.cell(2, 6, f"=SUBTOTAL(9,F4:F{n + 3})").font = b
    wa.cell(2, 7, f"=SUBTOTAL(9,G4:G{n + 3})").font = b
    for i, h in enumerate(["STT", "POS", "Mã thống kê", "Ma TP", "Tên hàng", "Số lượng", "Doanh số"], 1):
        x = wa.cell(3, i, h); x.font = b; x.fill = fill_hdr; x.border = bd
    for i, row in enumerate(ala.itertuples(index=False), 4):
        wa.cell(i, 1, i - 3); wa.cell(i, 2, row.POS); wa.cell(i, 3, row.MTK)
        wa.cell(i, 4, row[2]); wa.cell(i, 5, row.Tên)
        wa.cell(i, 6, float(row.SL)).number_format = numf
        wa.cell(i, 7, float(row.DS)).number_format = numf
    wa.cell(2, 6).number_format = numf; wa.cell(2, 7).number_format = numf
    for col, w in zip("ABCDEFG", [6, 9, 24, 14, 45, 11, 16]):
        wa.column_dimensions[col].width = w
    wa.auto_filter.ref = f"A3:G{n + 3}"
    wa.freeze_panes = "A4"

    # Món 0đ đi kèm đơn Alacarte (THCP là chính nó, đơn không có combo): lẩu đi kèm LẨU / NGƯỜI, gạo, hấp hương...
    w0 = wb.create_sheet(f"Alacarte_0d_DiKem_T{nhan_thang}")
    w0.cell(1, 1, "MÓN 0Đ ĐI KÈM ĐƠN ALACARTE (SoVT, THCP là chính nó)").font = Font(bold=True, size=14)
    w0.cell(1, 6, f"THÁNG {nhan_thang.replace('.', '-')}").font = b
    n0 = len(ala0)
    w0.cell(2, 2, "Tổng cộng").font = b
    w0.cell(2, 6, f"=SUBTOTAL(9,F4:F{n0 + 3})").font = b
    w0.cell(2, 6).number_format = numf
    for i, h in enumerate(["STT", "POS", "Mã thống kê", "Ma TP", "Tên hàng", "Số lượng"], 1):
        x = w0.cell(3, i, h); x.font = b; x.fill = fill_hdr; x.border = bd
    for i, row in enumerate(ala0.itertuples(index=False), 4):
        w0.cell(i, 1, i - 3); w0.cell(i, 2, row.POS); w0.cell(i, 3, row.MTK)
        w0.cell(i, 4, row[2]); w0.cell(i, 5, row.Tên)
        w0.cell(i, 6, float(row.SL)).number_format = numf
    for col, w in zip("ABCDEF", [6, 9, 24, 14, 45, 11]):
        w0.column_dimensions[col].width = w
    w0.auto_filter.ref = f"A3:F{n0 + 3}"
    w0.freeze_panes = "A4"

    # KiemTra
    wk = wb.create_sheet("KiemTra")
    rows = []
    tong_bh = bh["Doanh số bán"].sum()
    tong_ala = ala["DS"].sum()
    rows += [("ĐỐI CHIẾU", "", "", ""),
             ("Tổng doanh số SoBH (mọi dòng)", tong_bh, "", ""),
             ("Tổng doanh số Alacarte (đơn giá > 0)", tong_ala, "", "Lệch = dòng đơn giá 0" if abs(tong_bh - tong_ala) > 0.5 else "Khớp"),
             ("Tổng giá trị dòng cha Combo/Buffet", tong_cha_gt, "", ""),
             ("Tổng SL món con Combo/Buffet (SoVT)", tong_con_sl, "", ""),
             ("  trong đó món 0đ gắn theo chứng từ (lẩu, gạo, tặng kèm...)", tong_kem_sl, "", "ô vàng trên sheet Report"),
             ("  số dòng 0đ trong đơn có nhiều nhóm combo", float(nhieu_nhom), "",
              "ưu tiên combo món chính, rồi nhóm vốn có món đó, rồi nhóm doanh số lớn nhất"),
             ("Tổng SL món 0đ đi kèm đơn Alacarte", float(ala0["SL"].sum()), "", "sheet Alacarte_0d_DiKem"),
             ("Mã cha xuất 0đ (vé/buffet tặng, không tính món con)", float(vt0.loc[vt0["LOAI"] == "CHA0", "SL"].sum()), "", ""),
             ("", "", "", "")]
    moi = sorted(c for c in cha if c not in loai and (c in head.index or c in set(con["THCP"])))
    rows.append(("MÃ CHA CHƯA CÓ 'Loại THCP' TRONG DanhMuc (đang tự làm Master riêng)", "", "", ""))
    rows.append(("Mã", "Tên", "Master gợi ý", "Việc cần làm"))
    for c in moi:
        tn = ten(c, ten_bh.get(c, "") or ten_thcp.get(c, ""))
        gy = goi_y_master(c, tn)
        rows.append((c, tn, gy or "(tự làm Master)",
                     f"Thêm vào DanhMuc_BHXK: Loại THCP = THCP" + (f", Master = {gy}" if gy else "") + " rồi chạy lại"))
    if not moi:
        rows.append(("(không có)", "", "", ""))
    rows.append(("", "", "", ""))
    rows.append(("NHÓM CẦN XEM", "", "", ""))
    rows.append(("Mã", "Tên", "Ghi chú", ""))
    for c, t, g in canh_bao_nhom:
        rows.append((c, t, g, ""))
    rows.append(("", "", "", ""))
    bo = vt0[vt0["LOAI"] == "KHAC"]
    bo = bo.groupby("THCP").agg(SL=("SL", "sum")).reset_index()
    rows.append(("THCP KHÁC (phiếu quà tặng / KM) ngoài đơn combo - KHÔNG đưa vào Combo/Buffet", "", "", ""))
    rows.append(("Mã THCP", "Tên THCP", "SL món con", ""))
    for x in bo.itertuples(index=False):
        rows.append((x.THCP, ten_thcp.get(x.THCP, ""), float(x.SL), ""))
    for i, rw in enumerate(rows, 1):
        for j, v in enumerate(rw, 1):
            cell = wk.cell(i, j, v)
            if isinstance(v, float):
                cell.number_format = "#,##0"
        if rw[0] and isinstance(rw[0], str) and rw[0].isupper() and rw[1] == "":
            wk.cell(i, 1).font = b
    for col, w in zip("ABCD", [55, 50, 22, 60]):
        wk.column_dimensions[col].width = w

    out = os.path.join(os.path.dirname(os.path.abspath(f_bh)), f"BaoCao_Alacarte_ComboBuffet_T{nhan_thang}.xlsx")
    try:
        from openpyxl.workbook.properties import CalcProperties
        wb.calculation = CalcProperties(fullCalcOnLoad=True)
    except Exception:
        pass
    wb.save(out)
    print(f"Tháng   : {nhan_thang}")
    print(f"Alacarte: {n} dòng, doanh số {tong_ala:,.0f} (SoBH {tong_bh:,.0f})")
    print(f"Combo/Buffet: {len(thu_tu)} nhóm, giá trị dòng cha {tong_cha_gt:,.0f}")
    print(f"Món 0đ gắn vào combo theo chứng từ: {tong_kem_sl:,.0f} | Món 0đ đi kèm Alacarte: {ala0['SL'].sum():,.0f}")
    print(f"Mã cha mới chưa khai DanhMuc: {len(moi)} | Nhóm cần xem: {len(canh_bao_nhom)}")
    print(f"Xong -> {out}  ({time.time() - t0:.0f}s)")


if __name__ == "__main__":
    main()
