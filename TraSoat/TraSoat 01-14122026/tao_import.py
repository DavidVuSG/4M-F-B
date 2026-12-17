"""Tao file import MISA dang TONG (1 dong / phieu) tu sao ke ACB + SMP_CK + ket qua doi soat.
Doi tru bill lam tay tren MISA nen import khong chia theo bill.

    Cach 1: dat tao_import.py + Tao_Import.bat vao thu muc tra soat (cung cho voi ACB.xlsx, SMP_CK.xlsx, MaThongKe.xlsx,
            KetQua_DoiChieu.xlsx) roi bam dup Tao_Import.bat. Co the bo them 2 so xuat tu MISA (ten bat dau bang
            So_tien_gui_ngan_hang..., So_nhat_ky_thu_tien...) de script goi y so chung tu va chan nhap trung.
    Cach 2: python tao_import.py [THU_MUC] [--tu 11/11/2026] [--den 22/11/2026] [--so ACB=9,PC=9,PT=11,SMP=10,CTNB=8]

Phieu (1 dong = 1 phieu):
  NTTK ACB : ACB, Hinh thuc = CK      -> POS (TK nhan) x ngay hieu luc  Nợ 11212.Px / Có 131
  PCTM     : ACB, Hinh thuc = DTTM    -> POS x ngay hieu luc            Nợ 11212.Px / Có 11112.Px
  PTTM     : KetQua_DoiChieu, sheet Tien mat (Tien mat KAS) -> POS x ngay ban   Nợ 11112.Px / Có 131
  NTTK SMP : SMP_CK                   -> POS x Ngay CK                  Nợ 11213.Px / Có 131
  CTNB SMP : SMP_CK                   -> POS x Ngay CK                  Nợ 11212.P1 / Có 11213.Px
So chung tu: cung ngay -> cung so cho moi POS, ngay sau +1. So bat dau: nhap tay (Enter = goi y tu so MISA).
"""
import glob
import os
import re
import sys
import unicodedata
from datetime import datetime, timedelta

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ------------------------------------------------------------------ mau cot MISA (giu nguyen nhu file import cu)
F = "Arial"
H_TK = ['Nộp vào TK', 'Ngày hạch toán (*)', 'Ngày chứng từ (*)', 'Số chứng từ (*)', 'Mã đơn vị', 'Mã đối tượng ',
        'Mã khoản mục chi phí', 'TK Nợ (*)', 'Số tiền', 'Diễn giải lý do thu', 'Diễn giải (hạch toán)', 'TK Có (*)',
        'Mã đối tượng (hạch toán)', 'Mã thống kê', 'Lý do thu']
W_TK = [10.5, 11.8, 10.4, 18.2, 9.8, 12.4, 13.4, 13.0, 12.5, 38.8, 38.8, 13.0, 12.2, 13.8, 32.2]
H_SMP = ['Ngày hạch toán (*)', 'Ngày chứng từ (*)', 'Số chứng từ (*)', 'Mã đơn vị', 'Mã đối tượng ',
         'Mã khoản mục chi phí', 'TK Nợ (*)', 'TK Có (*)', 'Số tiền', 'Diễn giải lý do thu', 'Diễn giải (hạch toán)',
         'Mã đối tượng (hạch toán)', 'Mã thống kê', 'Nộp vào TK', 'Lý do thu', 'Tên đối tượng', 'Địa chỉ',
         'Mở tại ngân hàng', 'Mã nhân viên thu', 'Loại tiền', 'Tỷ giá', 'Quy đổi', 'Số khế ước đi vay',
         'Số khế ước cho vay', 'Mã đối tượng THCP', 'Mã công trình', 'Số đơn đặt hàng', 'Số đơn mua hàng',
         'Số hợp đồng mua', 'Số hợp đồng bán', 'CP không hợp lý']
W_SMP = [16.4, 16.4, 18.8, 10.5, 15.0, 13.4, 11.5, 9.2, 14.2, 40.8, 40.8, 15.0, 11.8, 16.2, 32.2] + [13] * 16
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
W_PT = [16.4, 17.8, 15.0, 10.5, 15.0, 13.4, 11.5, 9.2, 12.5, 39.9, 39.9, 15.0, 11.8, 35.9] + [13] * 37
W_PC = [15.4, 14.5, 14.5, 15.0, 10.5, 11.5, 9.2, 16.8, 45.0, 45.0, 11.8, 13.4, 20.0] + [13] * 38
LY_DO_THU = "Thu tiền khách hàng (không theo hóa đơn)"
ACC = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)'
DMY = "[$-14C09]dd/mm/yyyy;@"
HDR_FONT = Font(name=F, bold=True, size=10)
HDR_FILL = PatternFill("solid", fgColor="FFFF00")

LOAI = [("NTTK_ACB", "NTTK ACB", "ACB", "NTTK/ACB", "ngày hiệu lực"),
        ("PC", "PCTM", "PC", "PC/", "ngày hiệu lực"),
        ("PT", "PTTM", "PT", "PT/", "ngày bán"),
        ("NTTK_SMP", "NTTK SMP", "SMP", "NTTK/SMP", "Ngày CK"),
        ("CTNB_SMP", "CTNB SMP", "CTNB", "CTNB/SMP", "Ngày CK")]


def vnd(x):
    return f"{x:,.0f}".replace(",", ".")


def vn(d):
    return f"{d:%d/%m/%Y}"


def ma_pos(p):
    return f"P{int(p[1:]):02d}"


def _norm(x):
    return " ".join(unicodedata.normalize("NFC", str(x)).split()).lower()


# ------------------------------------------------------------------ doc file
def load_master(path):
    xl = pd.ExcelFile(path)
    if "POS" in xl.sheet_names:
        m = pd.read_excel(xl, sheet_name="POS", header=1, dtype=str)
        ten = {"mã pos": "Mã POS", "mã đơn vị": "DV", "mã khách hàng": "KH", "khoản mục thu": "KM",
               "tk tiền gửi (ck)": "TKCK", "tk tiền mặt": "TKTM", "tk smartpay": "TKSMP", "stk acb": "STK",
               "mã smartpay": "Mã SmartPay"}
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
    thieu = [k for k in ["Mã POS", "DV", "KH", "KM", "TKCK", "TKTM", "TKSMP", "STK"] if k not in m.columns]
    if thieu:
        sys.exit(f"File MaThongKe thiếu cột: {', '.join(thieu)}")
    m = m[m["Mã POS"].notna() & m["Mã POS"].str.strip().str.match(r"P\d+$")].copy()
    for col in m.columns:
        m[col] = m[col].where(m[col].isna(), m[col].astype(str).str.strip())
    return m.set_index("Mã POS")


def ngay_ban_nop(s, gd):
    """Ngay ban ghi trong noi dung nop tien mat (111, 11126, 7112026, 21 11, DT1211, 11.11.26 ...); None neu khong doc duoc."""
    if pd.isna(gd):
        return None
    t = re.sub(r"^MBVCB\.[\d.]+", "", str(s).upper())
    t = re.split(r"(?:-GD-| GD | FT\d|\.CT TU)", t)[0]
    t = re.sub(r"(?<![\d.,])\d{1,3}(?:[.,]\d{3})+(?![\d.,])", " ", t)
    t = re.sub(r"POS\s?0?\d|CA\s?0?\d(?!\d{2})|\bCA\d|BILL P\d{7}.*", " ", t)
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
                    return x - timedelta(days=1) if (x == ngay_gd and gd.hour < 6) else x
    return None


def load_acb(path, M):
    a = pd.read_excel(path, header=1, dtype={"STK": str})
    a = a[a["STK"].notna() & a["STK"].astype(str).str.strip().str.match(r"^\d+$")].copy()
    if "Hình thức" not in a.columns:
        sys.exit("File ACB.xlsx chưa có cột 'Hình thức' (chạy Gop_SaoKe trước).")
    a["STK"] = a["STK"].astype(str).str.strip()
    stk_pos = {v: k for k, v in M["STK"].items()}
    a["POSTK"] = a["STK"].map(stk_pos)
    a["In"] = pd.to_numeric(a["Số tiền gửi vào"], errors="coerce").fillna(0)
    a["HL"] = pd.to_datetime(a["Ngày hiệu lực"].astype(str).str.strip(), format="%d/%m/%Y", errors="coerce")
    a["GD"] = pd.to_datetime(a["Ngày giao dịch"].astype(str).str.strip(), format="%d/%m/%Y %H:%M:%S", errors="coerce")
    a["HT"] = a["Hình thức"].astype(str).str.strip().str.upper()
    return a


def load_smp_ck(path, M):
    c = pd.read_excel(path)
    c["NgayCK"] = pd.to_datetime(c["Ngay CK"].astype(str).str.strip(), format="%d.%m.%Y", errors="coerce")
    c["Tien"] = pd.to_numeric(c["Số tiền thực trả"], errors="coerce").fillna(0)
    alias = {}
    if "Mã SmartPay" in M.columns:
        alias = {str(v).strip(): p for p, v in M["Mã SmartPay"].items() if pd.notna(v)}
    alias.update({f"CN{p[1:]}": p for p in M.index})
    pos = c["Mã chi nhánh"].astype(str).str.strip().map(alias)
    if "Mã POS" in c.columns:
        pos = c["Mã POS"].where(c["Mã POS"].astype(str).str.match(r"^P\d$"), pos)
    c["POS"] = pos
    return c


def load_tien_mat(path):
    """Tien mat KAS theo POS x ngay ban tu KetQua_DoiChieu (sheet 'Tien mat'; ban cu: sheet 'Theo POS' cot DTTM KAS)."""
    xl = pd.ExcelFile(path)
    if "Tien mat" in xl.sheet_names:
        t = pd.read_excel(xl, sheet_name="Tien mat", header=3)
        t = t.rename(columns={"Ngày bán": "Ngay", "Tiền mặt KAS": "Tien"})[["Ngay", "POS", "Tien"]]
    elif "Theo POS" in xl.sheet_names:
        t = pd.read_excel(xl, sheet_name="Theo POS", header=1)
        t = pd.DataFrame({"Ngay": t.iloc[:, 0], "POS": t.iloc[:, 1], "Tien": t.iloc[:, 12]})
    else:
        sys.exit("KetQua_DoiChieu.xlsx không có sheet 'Tien mat' → chạy Chay_DoiChieu.bat trước.")
    t["Ngay"] = pd.to_datetime(t["Ngay"], errors="coerce")
    t["Tien"] = pd.to_numeric(t["Tien"], errors="coerce").fillna(0)
    return t.dropna(subset=["Ngay", "POS"])


def load_so_misa(thu_muc):
    """Doc so chung tu da co tren MISA tu So tien gui ngan hang + So nhat ky thu tien (neu co).
    Tra ve DataFrame: Loai, SoCT, Ngay, So (stt cuoi), Tien."""
    from openpyxl import load_workbook
    out = []
    for pat, kind in [("So_tien_gui_ngan_hang*.xlsx", "TGNH"), ("So_nhat_ky_thu_tien*.xlsx", "NKTT")]:
        fs = sorted((f for f in glob.glob(os.path.join(thu_muc, pat)) if not os.path.basename(f).startswith("~$")),
                    key=os.path.getmtime)
        if not fs:
            continue
        wb = load_workbook(fs[-1], read_only=True, data_only=True)
        ws = wb.worksheets[0]
        for r in ws.iter_rows(min_row=5, values_only=True):
            if kind == "TGNH":
                ngay, so, thu = r[0], r[2], r[5]
            else:
                ngay, so, thu = r[0], r[1], r[4]
            if not isinstance(so, str) or not isinstance(ngay, datetime):
                continue
            for loai, _, _, pfx, _ in LOAI:
                if so.startswith(pfx):
                    m = re.search(r"/(\d{4})/(\d+)$", so)
                    out.append(dict(Loai=loai, SoCT=so, Ngay=pd.Timestamp(ngay).normalize(),
                                    YYMM=m.group(1) if m else "", So=int(m.group(2)) if m else 0,
                                    Tien=thu or 0, File=os.path.basename(fs[-1])))
    return pd.DataFrame(out, columns=["Loai", "SoCT", "Ngay", "YYMM", "So", "Tien", "File"])


# ------------------------------------------------------------------ so chung tu
def chon_so(nhom, misa, so_cli):
    """nhom: {loai: [ngay...]} -> {loai: {ngay: so}}. Hoi so bat dau (Enter = goi y = so lon nhat tren MISA + 1)."""
    hoi = sys.stdin is not None and sys.stdin.isatty()
    kq, da_in = {}, False
    for loai, ten, _, _, loai_ngay in LOAI:
        ngays = sorted(set(nhom.get(loai) or []))
        if not ngays:
            continue
        kq[loai] = {}
        for yymm in sorted({f"{d:%y%m}" for d in ngays}):
            dm = [d for d in ngays if f"{d:%y%m}" == yymm]
            cu = misa[(misa["Loai"] == loai) & (misa["YYMM"] == yymm)]
            goi_y, ghi = (int(cu["So"].max()) + 1, f"MISA đang đến số {int(cu['So'].max())}") if len(cu) \
                else (1, "chưa có trên MISA / không có file sổ")
            if loai in so_cli:
                s = so_cli[loai]
            elif hoi:
                if not da_in:
                    print("\nSỐ BẮT ĐẦU CHỨNG TỪ — bấm Enter = dùng số gợi ý.")
                    da_in = True
                pv = f"{dm[0]:%d/%m}" + (f"–{dm[-1]:%d/%m}" if len(dm) > 1 else "")
                while True:
                    x = input(f"  {ten:<9} {loai_ngay} {pv} ({len(dm)} ngày) — gợi ý {goi_y} ({ghi}): ").strip()
                    if not x:
                        s = goi_y
                        break
                    if x.isdigit() and int(x) > 0:
                        s = int(x)
                        break
                    print("    Nhập số nguyên dương, hoặc Enter.")
            else:
                s = goi_y
            for i, d in enumerate(dm):
                kq[loai][d] = s + i
    return kq


# ------------------------------------------------------------------ ghi Excel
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


def luu(wb, path):
    wb.calculation.fullCalcOnLoad = True
    try:
        wb.save(path)
    except PermissionError:
        sys.exit(f"File {os.path.basename(path)} đang mở trong Excel → đóng file rồi chạy lại.")


def bang_kiem_tra(path, kt, bo_qua, so_misa_ck):
    wb = Workbook()
    ws = wb.active
    ws.title = "Tong theo ngay"
    heads = ["Loại", "Ngày", "Số phiếu (POS)", "Tiền import", "Đối chiếu với", "Số tiền đối chiếu", "Lệch", "Ghi chú"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = HDR_FONT, HDR_FILL
    for i, r in enumerate(kt, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v.to_pydatetime() if isinstance(v, pd.Timestamp) else v).font = Font(name=F, size=10)
        ws.cell(i, 2).number_format = "dd/mm/yyyy"
        for j in (4, 6):
            ws.cell(i, j).number_format = "#,##0"
        ws.cell(i, 7, f'=IF(F{i}="","",D{i}-F{i})').number_format = "#,##0;[Red]-#,##0;0"
    for j, w in enumerate([12, 12, 10, 16, 30, 16, 12, 60], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    ws2 = wb.create_sheet("Khong dua vao import")
    for j, h in enumerate(["Loại", "Ngày", "Số tiền", "Lý do"], 1):
        c = ws2.cell(1, j, h)
        c.font, c.fill = HDR_FONT, HDR_FILL
    for i, r in enumerate(bo_qua, 2):
        for j, v in enumerate(r, 1):
            ws2.cell(i, j, v.to_pydatetime() if isinstance(v, pd.Timestamp) else v).font = Font(name=F, size=10)
        ws2.cell(i, 2).number_format = "dd/mm/yyyy"
        ws2.cell(i, 3).number_format = "#,##0"
    for j, w in enumerate([12, 12, 16, 80], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    if len(so_misa_ck):
        ws3 = wb.create_sheet("MISA vs sao ke")
        heads = ["TK ngân hàng", "POS", "Ngày hiệu lực", "Loại", "Trên MISA", "Trên sao kê ACB", "Lệch"]
        for j, h in enumerate(heads, 1):
            c = ws3.cell(1, j, h)
            c.font, c.fill = HDR_FONT, HDR_FILL
        for i, r in enumerate(so_misa_ck.itertuples(index=False), 2):
            for j, v in enumerate(r, 1):
                ws3.cell(i, j, v.to_pydatetime() if isinstance(v, pd.Timestamp) else v).font = Font(name=F, size=10)
            ws3.cell(i, 3).number_format = "dd/mm/yyyy"
            for j in (5, 6):
                ws3.cell(i, j).number_format = "#,##0"
            ws3.cell(i, 7, f"=E{i}-F{i}").number_format = "#,##0;[Red]-#,##0;0"
        for j, w in enumerate([14, 6, 12, 10, 16, 16, 12], 1):
            ws3.column_dimensions[get_column_letter(j)].width = w
        ws3.freeze_panes = "A2"
    luu(wb, path)


def misa_vs_acb(thu_muc, a, M):
    """Ngay da co tren MISA: so tong thu tren So tien gui (NTTK ACB / PC theo TK) voi sao ke ACB (CK / DTTM)."""
    from openpyxl import load_workbook
    fs = sorted(glob.glob(os.path.join(thu_muc, "So_tien_gui_ngan_hang*.xlsx")), key=os.path.getmtime)
    if not fs:
        return pd.DataFrame()
    rows, tk = [], None
    for r in load_workbook(fs[-1], read_only=True, data_only=True).worksheets[0].iter_rows(min_row=5, values_only=True):
        if isinstance(r[0], str) and r[0].startswith("Tài khoản ngân hàng"):
            tk = r[0].split(":", 1)[1].split("-")[0].strip()
            continue
        if isinstance(r[2], str) and isinstance(r[0], datetime):
            loai = "CK" if r[2].startswith("NTTK/ACB") else "DTTM" if r[2].startswith("PC/") else None
            if loai:
                rows.append((tk, pd.Timestamp(r[0]).normalize(), loai, r[5] or 0))
    if not rows:
        return pd.DataFrame()
    m = pd.DataFrame(rows, columns=["STK", "HL", "HT", "Tien"]).groupby(["STK", "HL", "HT"])["Tien"].sum()
    s = a[a["HT"].isin(["CK", "DTTM"])].groupby(["STK", "HL", "HT"])["In"].sum()
    ngay = sorted(set(m.index.get_level_values(1)))
    s = s[s.index.get_level_values(1).isin(ngay)]
    t = pd.concat([m.rename("MISA"), s.rename("ACB")], axis=1).fillna(0).reset_index()
    stk_pos = {v: k for k, v in M["STK"].items()}
    t.insert(1, "POS", t["STK"].map(stk_pos))
    return t[["STK", "POS", "HL", "HT", "MISA", "ACB"]].sort_values(["HL", "STK", "HT"])


# ------------------------------------------------------------------ chinh
def tim(thu_muc, ten):
    for f in os.listdir(thu_muc):
        goc, duoi = os.path.splitext(f)
        if goc.strip().lower() == ten.lower() and duoi.lower() in (".xlsx", ".xlsm") and not f.startswith("~$"):
            return os.path.join(thu_muc, f)
    return None


def doc_ngay(x):
    x = x.strip().replace("-", "/").replace(".", "/")
    try:
        return pd.Timestamp(datetime.strptime(x, "%d/%m/%Y"))
    except ValueError:
        sys.exit(f"Ngày '{x}' không đúng dạng dd/mm/yyyy.")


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
    thu_muc = os.path.abspath(vi_tri[0] if vi_tri else os.getcwd())

    f = {t: tim(thu_muc, t) for t in ["ACB", "SMP_CK", "MaThongKe", "KetQua_DoiChieu"]}
    for t in ["ACB", "MaThongKe"]:
        if not f[t]:
            sys.exit(f"THIẾU FILE {t}.xlsx trong {thu_muc}")
    print("Đang đọc file trong:", thu_muc)
    M = load_master(f["MaThongKe"])
    a = load_acb(f["ACB"], M)
    c = load_smp_ck(f["SMP_CK"], M) if f["SMP_CK"] else None
    tm = load_tien_mat(f["KetQua_DoiChieu"]) if f["KetQua_DoiChieu"] else None
    misa = load_so_misa(thu_muc)
    if not f["SMP_CK"]:
        print("  (không có SMP_CK.xlsx → bỏ qua NTTK SMP / CTNB SMP)")
    if tm is None:
        print("  (không có KetQua_DoiChieu.xlsx → bỏ qua PTTM; chạy Chay_DoiChieu.bat trước)")
    if len(misa):
        print("  Sổ MISA:", ", ".join(sorted(set(misa["File"]))))

    # ---- ky
    gd_max = a["GD"].max()
    hl_max = a["HL"].max()
    hl_du = hl_max if gd_max.normalize() > hl_max else hl_max - timedelta(days=1)   # ngay hieu luc cuoi da du
    da_nhap = misa[misa["Loai"] == "NTTK_ACB"]["Ngay"].max() if len(misa) else None
    goi_tu = (da_nhap + timedelta(days=1)) if pd.notna(da_nhap) and da_nhap is not None else a["HL"].min()
    hoi = sys.stdin is not None and sys.stdin.isatty()
    if opt("--tu"):
        tu = doc_ngay(opt("--tu"))
    elif hoi:
        x = input(f"Từ ngày (Enter = {goi_tu:%d/%m/%Y}): ").strip()
        tu = doc_ngay(x) if x else goi_tu
    else:
        tu = goi_tu
    if opt("--den"):
        den = doc_ngay(opt("--den"))
    elif hoi:
        x = input(f"Đến ngày (Enter = {hl_du:%d/%m/%Y}, ngày hiệu lực cuối đã đủ trên sao kê): ").strip()
        den = doc_ngay(x) if x else hl_du
    else:
        den = hl_du
    if den < tu:
        tu, den = den, tu
    print(f"\nTẠO FILE IMPORT {tu:%d/%m/%Y} – {den:%d/%m/%Y}")

    bo_qua, kt = [], []
    da_co = {l: set(misa.loc[misa["Loai"] == l, "Ngay"]) for l, *_ in LOAI}
    # dot SMP: ngay CTNB SMP tren MISA = Ngay CK (on dinh) -> da co CTNB thi coi nhu da nhap ca NTTK SMP cua dot do
    da_co["NTTK_SMP"] = da_co["NTTK_SMP"] | da_co["CTNB_SMP"]

    def loc(loai, ten, ngays, tien):
        """bo ngay da co tren MISA va ngay hieu luc chua du."""
        giu = []
        for d, v in zip(ngays, tien):
            if d in da_co.get(loai, set()):
                bo_qua.append((ten, d, v, "Ngày này đã có phiếu trên MISA (theo file sổ) → không tạo lại"))
            elif loai in ("NTTK_ACB", "PC") and d > hl_du:
                bo_qua.append((ten, d, v, f"Sao kê mới đến {gd_max:%d/%m %H:%M} → ngày hiệu lực {d:%d/%m} chưa đủ, "
                                          f"để lần sau"))
            else:
                giu.append(d)
        return set(giu)

    # ---- du lieu tong
    ck = a[(a["HT"] == "CK") & (a["In"] > 0) & a["HL"].between(tu, den)].groupby(["HL", "POSTK", "STK"])["In"].sum()
    dt = a[(a["HT"] == "DTTM") & (a["In"] > 0) & a["HL"].between(tu, den)]
    dt_g = dt.groupby(["HL", "POSTK", "STK"])["In"].sum()
    chua_pl = a[(a["In"] > 0) & ~a["HT"].isin(["CK", "DTTM", "SMP"]) & a["HL"].between(tu, den)]
    for _, r in chua_pl.iterrows():
        bo_qua.append(("ACB", r["HL"], r["In"], f"Tiền vào chưa có Hình thức CK/DTTM/SMP ({r['Hình thức']}): "
                                                f"{str(r['Nội dung giao dịch'])[:60]}"))
    ck_ngay = loc("NTTK_ACB", "NTTK ACB", *zip(*ck.groupby(level=0).sum().items())) if len(ck) else set()
    pc_ngay = loc("PC", "PCTM", *zip(*dt_g.groupby(level=0).sum().items())) if len(dt_g) else set()
    pt = tm[tm["Ngay"].between(tu, den) & (tm["Tien"] > 0)].groupby(["Ngay", "POS"])["Tien"].sum() \
        if tm is not None else pd.Series(dtype=float)
    pt_ngay = loc("PT", "PTTM", *zip(*pt.groupby(level=0).sum().items())) if len(pt) else set()
    if c is not None:
        sm = c[c["NgayCK"].between(tu, den)]
        for _, r in sm[sm["POS"].isna()].iterrows():
            bo_qua.append(("SMP", r["NgayCK"], r["Tien"], f"SMP_CK không xác định được POS (mã chi nhánh "
                                                          f"{r['Mã chi nhánh']}) → sửa SMP_CK"))
        sm_g = sm.dropna(subset=["POS"]).groupby(["NgayCK", "POS"])["Tien"].sum()
        smp_ngay = loc("NTTK_SMP", "NTTK SMP", *zip(*sm_g.groupby(level=0).sum().items())) if len(sm_g) else set()
        ct_ngay = {d for d in smp_ngay if d not in da_co.get("CTNB_SMP", set())}
        co = set(c["NgayCK"].dropna())
        for d in pd.date_range(tu, min(den, gd_max.normalize())):
            if d.weekday() < 5 and d not in co:
                bo_qua.append(("SMP", d, 0, "Ngày thường nhưng SMP_CK chưa có đợt chuyển này (thiếu file mail?)"))
    else:
        sm_g, smp_ngay, ct_ngay = pd.Series(dtype=float), set(), set()

    so = chon_so({"NTTK_ACB": ck_ngay, "PC": pc_ngay, "PT": pt_ngay, "NTTK_SMP": smp_ngay, "CTNB_SMP": ct_ngay},
                 misa, so_cli)

    # ---- 1. NTTK ACB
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
        kt.append(("NTTK ACB", d, len(g), int(g.sum()), "Sao kê ACB, Hình thức = CK",
                   int(a[(a["HT"] == "CK") & (a["HL"] == d)]["In"].sum()), None, f"số /{so['NTTK_ACB'][d]}"))
    wb = Workbook()
    sheet_import(wb, "NTTK", H_TK, W_TK, rows, 9, first=True)
    out = [os.path.join(thu_muc, f"IMPORT_TK_{tu:%d}-{den:%d%m%Y}.xlsx")]
    luu(wb, out[-1])

    # ---- 2. NTTK SMP + CTNB SMP
    if c is not None and len(sm_g):
        rows, rows_ct = [], []
        p1 = M.loc["P1"]
        acb_smp = a[(a["HT"] == "SMP") & (a["In"] > 0)]
        dung = set()
        for (d, p), v in sm_g.items():
            if d not in smp_ngay:
                continue
            m, ng = M.loc[p], vn(d)
            dg = f"Thu tiền bán hàng {m['DV']} (SMP) ngày {ng}"
            rows.append([(d, "dd/mm/yyyy"), (d, DMY), (f"NTTK/SMP/{ma_pos(p)}/{d:%y%m}/{so['NTTK_SMP'][d]}", "@"),
                         (m["DV"], "@"), (m["KH"], "@"), (m["KM"], "@"), (m["TKSMP"], "@"), (131, "@"), (int(v), ACC),
                         (dg, None), (dg, None), (m["KH"], "@"), (m["DV"], "@"), (m["NOPSMP"], "@"), (LY_DO_THU, None)])
            if d in ct_ngay:
                ly = f"SmartPay chuyển tiền ngày  {d:%d/%m/%Y}"
                rows_ct.append([(d, DMY), (d, DMY), (int(v), "#,##0"),
                                (f"CTNB/SMP/{d:%y%m}/{so['CTNB_SMP'][d]:02d}", None), (m["TKSMP"], None),
                                (m["DV"], None), (ly, None), (ly, None), (m["KMNOP"], "@"), (m["NOPSMP"], "@"),
                                (str(p1["STK"]), "@"), (p1["TKCK"], "@"), (m["DV"], "@")])
        for d in sorted(smp_ngay):
            g = sm_g[sm_g.index.get_level_values(0) == d]
            tong = g.sum()
            khop = acb_smp[~acb_smp.index.isin(dung) & ((acb_smp["In"] - tong).abs() < 1)
                           & acb_smp["GD"].between(d, d + timedelta(days=5))]
            if len(khop):
                dung.add(khop.index[0])
                ghi = f"ACB 317806688 nhận {khop.iloc[0]['GD']:%d/%m} (SMP THANH TOAN, khớp số tiền)"
            else:
                ghi = "CHƯA thấy dòng SMP THANH TOAN khớp số tiền trên ACB"
            kt.append(("NTTK SMP + CTNB", d, len(g), int(tong), "Dòng SMP về ACB 317806688",
                       int(khop.iloc[0]["In"]) if len(khop) else None, None,
                       f"số /{so['NTTK_SMP'][d]}" + (f", CTNB /{so['CTNB_SMP'][d]:02d}" if d in ct_ngay else
                                                    ", CTNB đã có trên MISA") + f"; {ghi}"))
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
        kt.append(("PTTM", d, len(g), int(g.sum()), "Tiền mặt KAS (KetQua_DoiChieu)", int(g.sum()), None,
                   f"số /{so['PT'][d]}"))
    rows_pc = []
    for (d, p, stk), v in dt_g.items():
        if d not in pc_ngay:
            continue
        m, hl = M.loc[p], vn(d)
        g = dt[(dt["HL"] == d) & (dt["STK"] == stk)]
        nb = sorted({x for x in (ngay_ban_nop(s, t) for s, t in zip(g["Nội dung giao dịch"], g["GD"])) if x is not None})
        dg = f"{m['DV']} nộp tiền bán hàng ngày " + (", ".join(f"{x:%d/%m}" for x in nb[:-1]) + (", " if len(nb) > 1 else "")
                                                     + f"{nb[-1]:%d/%m/%Y}" if nb else hl)
        rows_pc.append([(stk, None), (hl, DMY), (hl, DMY), (f"PC/{ma_pos(p)}/{d:%y%m}/{so['PC'][d]}", None),
                        (m["DV"], None), (m["TKCK"], None), (m["TKTM"], None), (int(v), "#,##0"), (dg, None), (dg, None),
                        (m["DV"], ACC), (m["KMNOP"], None), ("Gửi tiền vào ngân hàng", None)])
    for d in sorted(pc_ngay):
        g = dt_g[dt_g.index.get_level_values(0) == d]
        kt.append(("PCTM", d, len(g), int(g.sum()), "Sao kê ACB, Hình thức = DTTM",
                   int(a[(a["HT"] == "DTTM") & (a["HL"] == d)]["In"].sum()), None, f"số /{so['PC'][d]}"))
    wb = Workbook()
    sheet_import(wb, "PTTM_MISA", H_PT, W_PT, rows_pt, 9, label="Phiếu Thu tiền mặt", label_col=1, first=True)
    sheet_import(wb, "PCTM_MISA", H_PC, W_PC, rows_pc, 8, label="Phiếu Chi CTNB POS nộp tiền", label_col=2)
    out.append(os.path.join(thu_muc, f"IMPORT_DTTM_{tu:%d}-{den:%d%m%Y}.xlsx"))
    luu(wb, out[-1])

    # ---- kiem tra
    kt.sort(key=lambda r: (["NTTK ACB", "PCTM", "PTTM", "NTTK SMP + CTNB"].index(r[0]), r[1]))
    out.append(os.path.join(thu_muc, f"KiemTra_Import_{tu:%d}-{den:%d%m%Y}.xlsx"))
    bang_kiem_tra(out[-1], kt, bo_qua, misa_vs_acb(thu_muc, a, M))

    print()
    for loai, d, n, tien, _, dc, _, ghi in kt:
        lech = "" if dc is None or abs(tien - dc) < 1 else f"  LỆCH {vnd(tien - dc)}"
        print(f"  {loai:<16} {d:%d/%m}  {n:>2} phiếu  {vnd(tien):>14}   {ghi}{lech}")
    if bo_qua:
        print(f"\n  {len(bo_qua)} mục KHÔNG đưa vào import (xem sheet 'Khong dua vao import'):")
        for loai, d, v, ly in bo_qua[:12]:
            print(f"    {loai:<9} {d:%d/%m}  {vnd(v):>14}  {ly}")
    print()
    for x in out:
        print("  ->", os.path.basename(x))


if __name__ == "__main__":
    main()
