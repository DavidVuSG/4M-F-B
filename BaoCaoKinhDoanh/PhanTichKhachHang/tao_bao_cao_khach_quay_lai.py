"""Báo cáo TỶ LỆ KHÁCH QUAY LẠI (khách có thẻ thành viên).

Cách dùng (chạy trong thư mục PhanTichKhachHang):
    python3 tao_bao_cao_khach_quay_lai.py [thư_mục_dữ_liệu] [file_kết_quả.xlsx]

Mặc định đọc các file cùng thư mục với script và ghi BaoCao_KhachQuayLai.xlsx.

Phân khúc khách (mỗi bill trong Sổ BH thuộc 1 nhóm):
  * Công ty / tổ chức – có MST 10/13 số → nhận diện theo MST, đo được quay lại
  * Cá nhân / hộ KD lấy HĐ – MST 12 số (CCCD) hoặc 9 số → nhận diện theo MST
  * Khách lẻ có thẻ thành viên – nhận diện theo SĐT
  * Khách lẻ ẩn danh – không HĐ, không thẻ → chỉ báo cáo quy mô, KHÔNG đo được quay lại

Nguồn dữ liệu (xuất từ phần mềm POS, cùng một kỳ):
  * MemberTransationHistory.xlsx  – lịch sử giao dịch thành viên (từng bill của từng thẻ)  [BẮT BUỘC]
  * MemberTransactionHistory.xlsx – danh sách thẻ (ngày phát hành) → tách khách cũ / mới   [tuỳ chọn]
  * SoBH.xlsx                     – sổ chi tiết bán hàng → TR toàn hệ thống, khách công ty   [tuỳ chọn]
  * GiftCardUse.xlsx              – lượt dùng voucher theo ngày → giải thích ngày đột biến   [tuỳ chọn]

Sheet "So sánh tháng" (cần SoBH): TR (doanh thu 511) từng tháng, loại bill bán tháng trước xuất HĐ
tháng này, ngày đột biến (lễ / khuyến mãi), phân rã chênh lệch (số ngày, ngày đột biến, chi nhánh mới,
sức bán thật), theo chi nhánh / nhóm khách / thứ, khách công ty tháng trước không quay lại.

Định nghĩa:
  * 1 "lượt đến" = 1 ngày có giao dịch (nhiều bill cùng ngày tính 1 lượt, tránh đếm trùng tách bill).
  * Khách quay lại = có từ 2 lượt đến trở lên trong kỳ.
  * Cohort tháng N → N+k: trong số khách có đến ở tháng N, bao nhiêu % có đến lại ở tháng N+k.
  * Khách cũ = thẻ phát hành TRƯỚC ngày đầu kỳ; khách mới = thẻ phát hành trong kỳ.
  * Chi nhánh = 2 ký tự đầu số bill (P1 → POS001, P2 → POS002 ...).

Giới hạn: chỉ đo được khách có quẹt thẻ thành viên; khách lẻ không có mã định danh.
"""

from __future__ import annotations

import os
import re
import statistics
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FILE_GD = "MemberTransationHistory.xlsx"
FILE_THE = "MemberTransactionHistory.xlsx"
FILE_SOBH = "SoBH.xlsx"
FILE_VOUCHER = "GiftCardUse.xlsx"
FILE_OUT = "BaoCao_KhachQuayLai.xlsx"

# ---------- định dạng ----------
NUM = '#,##0;[Red]-#,##0;"-"'
PCT = '0.0%;[Red]-0.0%;"-"'
NAVY = "1F3864"
HDR_FILL = PatternFill("solid", fgColor=NAVY)
HDR_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14, color=NAVY)
BOLD = Font(bold=True)
NOTE_FONT = Font(italic=True, color="595959")
GOOD_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ======================================================================
# Đọc dữ liệu
# ======================================================================
@dataclass
class Bill:
    so_bill: str
    ngay: datetime
    so_khach: int
    tien: float            # doanh thu dùng trong báo cáo (511 nếu có Sổ BH, ngược lại tiền POS)
    tien_pos: float = 0.0  # "Tổng tiền" theo POS thành viên (khách trả, gồm VAT)

    @property
    def chi_nhanh(self) -> str:
        m = re.match(r"P(\d)", self.so_bill or "")
        return f"POS{int(m.group(1)):03d}" if m else "Khác"


@dataclass
class Member:
    ma: str
    ten: str
    hang: str
    bills: list[Bill] = field(default_factory=list)
    ngay_phat_hanh: date | None = None

    @property
    def ngay_den(self) -> list[date]:
        return sorted({b.ngay.date() for b in self.bills})

    @property
    def so_luot(self) -> int:
        return len(self.ngay_den)

    @property
    def tong_tien(self) -> float:
        return sum(b.tien for b in self.bills)

    @property
    def quay_lai(self) -> bool:
        return self.so_luot >= 2

    @property
    def chi_nhanh_chinh(self) -> str:
        c = Counter(b.chi_nhanh for b in self.bills)
        return c.most_common(1)[0][0] if c else ""

    def loai(self, dau_ky: date) -> str:
        if self.ngay_phat_hanh is None:
            return "Không rõ"
        return "Khách cũ" if self.ngay_phat_hanh < dau_ky else "Khách mới"


def parse_dt(v) -> datetime | None:
    if isinstance(v, datetime):
        return v
    if not v:
        return None
    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y"):
        try:
            return datetime.strptime(str(v).strip(), fmt)
        except ValueError:
            pass
    return None


def find_header(ws, must: str, max_scan: int = 15) -> tuple[int, dict[str, int]]:
    """Tìm dòng tiêu đề theo NHÃN, trả về (số dòng, {tên cột: index})."""
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=max_scan, values_only=True), 1):
        labels = [str(x).strip() if x is not None else "" for x in row]
        if must in labels:
            return i, {lab: j for j, lab in enumerate(labels) if lab}
    raise ValueError(f"Không tìm thấy cột '{must}' trong sheet {ws.title}")


def doc_ky(ws) -> str:
    for row in ws.iter_rows(min_row=1, max_row=3, values_only=True):
        for v in row:
            if v and "ngày" in str(v).lower():
                return str(v)
    return ""


def doc_giao_dich(path: str) -> tuple[list[Member], str]:
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb.active
    hdr, col = find_header(ws, "Số bill")
    c_ma, c_ten, c_hang = col["Mã thành viên"], col["Tên thành viên"], col["Hạng thẻ"]
    c_bill, c_ngay = col["Số bill"], col["Ngày"]
    c_sk, c_tien = col.get("Số khách"), col["Tổng tiền"]
    members: list[Member] = []
    cur: Member | None = None
    for r in ws.iter_rows(min_row=hdr + 1, values_only=True):
        bill = r[c_bill]
        if not bill:
            if r[c_ma] or r[c_ten]:  # dòng đầu nhóm = 1 thành viên
                ma = str(r[c_ma]).strip() if r[c_ma] else f"(không mã) {r[c_ten]}"
                cur = Member(ma, str(r[c_ten] or ""), str(r[c_hang] or ""))
                members.append(cur)
            continue
        ngay = parse_dt(r[c_ngay])
        if cur is None or ngay is None:
            continue
        cur.bills.append(Bill(str(bill).strip(), ngay, int(r[c_sk] or 0) if c_sk is not None else 0,
                              float(r[c_tien] or 0)))
    ky = doc_ky(ws)
    wb.close()
    # gộp thẻ trùng mã (nếu file có 2 nhóm cùng mã) và bỏ thẻ không có bill
    gop: dict[str, Member] = {}
    for m in members:
        if m.ma in gop:
            gop[m.ma].bills.extend(m.bills)
        else:
            gop[m.ma] = m
    return [m for m in gop.values() if m.bills], ky


def doc_the(path: str) -> dict[str, date]:
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb.active
    hdr, col = find_header(ws, "Ngày phát hành")
    out = {}
    for r in ws.iter_rows(min_row=hdr + 1, values_only=True):
        ma, nph = r[col["Mã thẻ"]], parse_dt(r[col["Ngày phát hành"]])
        if ma and nph:
            out[str(ma).strip()] = nph.date()
    wb.close()
    return out


@dataclass
class SoBill:
    """1 chứng từ bán hàng trong Sổ BH (gộp các dòng hàng)."""
    so_ct: str
    ngay: date
    ten_kh: str
    mst: str
    tien: float = 0.0        # doanh thu 511 = Doanh số bán (trước chiết khấu, chưa VAT)
    tong_tt: float = 0.0     # Tổng thanh toán (sau chiết khấu, gồm VAT) – dùng đối chiếu với POS
    chiet_khau: float = 0.0
    la_thanh_vien: bool = False
    dien_giai: str = ""

    @property
    def chi_nhanh(self) -> str:
        return Bill(self.so_ct, datetime.now(), 0, 0).chi_nhanh

    @property
    def an_danh(self) -> bool:
        return not self.mst and self.ten_kh.lower().startswith("khách lẻ")

    @property
    def khach_id(self) -> str | None:
        """Mã nhận diện khách: MST, hoặc tên (khách có tên nhưng không MST); None nếu ẩn danh."""
        if self.mst:
            return self.mst
        return None if self.an_danh else "TÊN:" + re.sub(r"\s+", " ", self.ten_kh.upper()).strip()

    @property
    def phan_khuc(self) -> str:
        if self.mst:
            so = re.sub(r"\D", "", self.mst)
            return PK_CA_NHAN if len(so) in (9, 12) else PK_CONG_TY
        if not self.an_danh:
            return PK_CONG_TY  # tổ chức ghi tên trên hoá đơn nhưng không có MST (vd: Công đoàn)
        return PK_THANH_VIEN if self.la_thanh_vien else PK_AN_DANH


PK_CONG_TY = "Công ty / tổ chức (có MST)"
PK_CA_NHAN = "Cá nhân / hộ KD lấy HĐ (MST 12 số)"
PK_THANH_VIEN = "Khách lẻ có thẻ thành viên"
PK_AN_DANH = "Khách lẻ ẩn danh (không HĐ, không thẻ)"
PHAN_KHUC = [PK_CONG_TY, PK_CA_NHAN, PK_THANH_VIEN, PK_AN_DANH]


def doc_sobh(path: str) -> dict[str, SoBill]:
    """{số chứng từ: SoBill} từ sổ chi tiết bán hàng."""
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb.active
    hdr, col = find_header(ws, "Số chứng từ")
    c_ct, c_ngay = col["Số chứng từ"], col["Ngày chứng từ"]
    c_ten, c_mst = col["Tên khách hàng"], col["Mã số thuế"]
    c_ds = col["Doanh số bán"]
    c_ck = col.get("Chiết khấu")
    c_tt = col.get("Tổng thanh toán")
    c_dg = col.get("Diễn giải chung")
    out: dict[str, SoBill] = {}
    for r in ws.iter_rows(min_row=hdr + 1, values_only=True):
        v = r[c_ct]
        if not v:
            continue
        so = str(v).strip()
        b = out.get(so)
        if b is None:
            ngay = parse_dt(r[c_ngay])
            b = out[so] = SoBill(so, ngay.date() if ngay else None, str(r[c_ten] or "").strip(),
                                 str(r[c_mst] or "").strip(),
                                 dien_giai=str(r[c_dg] or "").strip() if c_dg is not None else "")
        b.tien += float(r[c_ds] or 0)
        if c_ck is not None:
            b.chiet_khau += float(r[c_ck] or 0)
        if c_tt is not None:
            b.tong_tt += float(r[c_tt] or 0)
    wb.close()
    return out


# ======================================================================
# Tính toán
# ======================================================================
def ty_le(a: float, b: float) -> float | None:
    return a / b if b else None


def nhom(members: list[Member]) -> dict:
    n = len(members)
    ql = [m for m in members if m.quay_lai]
    dt = sum(m.tong_tien for m in members)
    return {
        "so_khach": n,
        "quay_lai": len(ql),
        "ty_le": ty_le(len(ql), n),
        "doanh_thu": dt,
        "dt_quay_lai": sum(m.tong_tien for m in ql),
        "ty_trong_dt": ty_le(sum(m.tong_tien for m in ql), dt),
        "bill_tb": ty_le(dt, sum(len(m.bills) for m in members)),
    }


def thang(d: date) -> tuple[int, int]:
    return (d.year, d.month)


def nhan_thang(t: tuple[int, int]) -> str:
    return f"T{t[1]:02d}/{t[0]}"


def cohort_table(group: list[Member], months: list[tuple]) -> tuple[list, list, list]:
    """(headers, rows, formats) bảng cohort tháng N → N+k cho một nhóm khách."""
    by_month: dict[tuple, set[str]] = {t: set() for t in months}
    by_ma = {m.ma + "|" + m.ten: m for m in group}
    for key, m in by_ma.items():
        for d in m.ngay_den:
            if thang(d) in by_month:
                by_month[thang(d)].add(key)
    hdr = ["Tháng (N)", "Số khách"] + [f"N+{k}" for k in range(1, len(months))] + ["Quay lại trong cùng tháng"]
    rows = []
    for i, t in enumerate(months):
        base = by_month[t]
        row = [nhan_thang(t), len(base)]
        for k in range(1, len(months)):
            row.append(ty_le(len(base & by_month[months[i + k]]), len(base)) if i + k < len(months) else None)
        same = sum(1 for key in base if sum(1 for d in by_ma[key].ngay_den if thang(d) == t) >= 2)
        row.append(ty_le(same, len(base)))
        rows.append(row)
    return hdr, rows, [None, NUM] + [PCT] * len(months)


# ======================================================================
# Ghi Excel
# ======================================================================
def ws_table(ws, r0: int, headers: list[str], rows: list[list], fmts: list[str | None] | None = None,
             widths: list[int] | None = None) -> int:
    for j, h in enumerate(headers, 1):
        c = ws.cell(r0, j, h)
        c.fill, c.font, c.border = HDR_FILL, HDR_FONT, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(r0 + i, j, v)
            c.border = BORDER
            if fmts and j - 1 < len(fmts) and fmts[j - 1]:
                c.number_format = fmts[j - 1]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    return r0 + len(rows)


def title(ws, text: str, sub: str = "") -> None:
    ws["A1"] = text
    ws["A1"].font = TITLE_FONT
    if sub:
        ws["A2"] = sub
        ws["A2"].font = NOTE_FONT


# ======================================================================
# So sánh doanh thu theo tháng (toàn hệ thống – TR)
# ======================================================================
THU = ["T2", "T3", "T4", "T5", "T6", "T7", "CN"]
RE_CT_NGAY = re.compile(r"chứng từ ngày\s*(\d{1,2}/\d{1,2}/\d{4})", re.I)
HE_SO_DOT_BIEN = 1.8   # ngày có DT > 1,8 lần trung vị cùng thứ trong tháng = ngày đột biến (lễ, sự kiện)


def ngay_ban_thuc(b: SoBill) -> date | None:
    """Bill có diễn giải 'Bán hàng chứng từ ngày dd/mm/yyyy' → ngày bán thực tế."""
    m = RE_CT_NGAY.search(b.dien_giai or "")
    if not m:
        return None
    d = parse_dt(m.group(1))
    return d.date() if d else None


def doc_voucher(path: str) -> dict[date, Counter]:
    """{ngày: Counter(chương trình)} số lượt dùng voucher / thẻ giảm giá theo ngày (GiftCardUse.xlsx)."""
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb.active
    hdr, col = find_header(ws, "Ngày sử dụng")
    out: dict[date, Counter] = defaultdict(Counter)
    for r in ws.iter_rows(min_row=hdr + 1, values_only=True):
        d = parse_dt(r[col["Ngày sử dụng"]])
        if d and r[col["Số chứng từ"]]:
            out[d.date()][str(r[col["Ghi chú thẻ"]] or "").strip()[:60]] += 1
    wb.close()
    return out


def tr_bills(sbills: dict[str, SoBill]) -> tuple[list[SoBill], list[SoBill]]:
    """(bill tính vào TR tháng hạch toán, bill bán tháng trước – xuất HĐ tháng này → loại khỏi TR)."""
    trong, ngoai = [], []
    for b in sbills.values():
        if b.ngay is None:
            continue
        nb = ngay_ban_thuc(b)
        (ngoai if nb and thang(nb) != thang(b.ngay) else trong).append(b)
    return trong, ngoai


def so_ngay(t: tuple[int, int], ngay_co_bill: set[date]) -> int:
    ds = [d for d in ngay_co_bill if thang(d) == t]
    return (max(ds) - min(ds)).days + 1 if ds else 0


def ghi_so_sanh_thang(wb, sbills: dict[str, SoBill], khach_hd_list: list[Member], index: int,
                      voucher: dict[date, Counter] | None = None) -> list[list]:
    voucher = voucher or {}
    bills, ngoai = tr_bills(sbills)
    months = sorted({thang(b.ngay) for b in bills})
    ngay_co_bill = {b.ngay for b in bills}
    ws = wb.create_sheet("So sánh tháng", index)
    title(ws, "DOANH THU TOÀN HỆ THỐNG (TR = doanh thu 511, trước chiết khấu, chưa VAT) – so sánh tháng",
          "Gồm TẤT CẢ bill trong Sổ BH: khách lẻ, khách công ty, khách thành viên.")
    r = 4
    prev, last = (months[-2], months[-1]) if len(months) >= 2 else (None, months[-1])

    def chg(a, b):
        return ty_le(b - a, a) if a else None

    # ---- 1. Tổng theo tháng ----
    daily = defaultdict(float)
    for b in bills:
        daily[b.ngay] += b.tien
    dot_bien: dict[date, float] = {}       # ngày đột biến → phần vượt trung vị
    for t in months:
        for wd in range(7):
            ds = [d for d in daily if thang(d) == t and d.weekday() == wd]
            if len(ds) < 3:
                continue
            med = statistics.median(daily[d] for d in ds)
            for d in ds:
                if med and daily[d] > HE_SO_DOT_BIEN * med:
                    dot_bien[d] = med

    tong_rows = []
    for t in months:
        bs = [b for b in bills if thang(b.ngay) == t]
        dt_ = sum(b.tien for b in bs)
        nd = so_ngay(t, ngay_co_bill)
        db = [d for d in dot_bien if thang(d) == t]
        dt_db = sum(daily[d] for d in db)
        dt_ngoai = sum(b.tien for b in ngoai if thang(b.ngay) == t)
        tong_rows.append([nhan_thang(t), dt_, dt_ngoai, len(bs), ty_le(dt_, len(bs)), nd, ty_le(dt_, nd),
                          ", ".join(f"{d:%d/%m}" for d in sorted(db)) or None, dt_db,
                          ty_le(dt_ - dt_db, nd - len(db))])
    if prev:
        a, b = tong_rows[-2], tong_rows[-1]
        tong_rows.append([f"Chênh {nhan_thang(last)} vs {nhan_thang(prev)}", b[1] - a[1], None, b[3] - a[3],
                          (b[4] or 0) - (a[4] or 0), None, (b[6] or 0) - (a[6] or 0), None, None,
                          (b[9] or 0) - (a[9] or 0)])
        tong_rows.append(["  % thay đổi", chg(a[1], b[1]), None, chg(a[3], b[3]), chg(a[4], b[4]), None,
                          chg(a[6], b[6]), None, None, chg(a[9], b[9])])
    ws.cell(r, 1, "1. Tổng doanh thu theo tháng").font = BOLD
    hdr = ["Tháng", "TR (doanh thu 511)", "DT tháng trước xuất HĐ tháng này (đã loại)", "Số bill", "Bill TB",
           "Số ngày", "DT / ngày", "Ngày đột biến (lễ, sự kiện)", "DT ngày đột biến", "DT / ngày thường"]
    last_r = ws_table(ws, r + 1, hdr, tong_rows, [None, NUM, NUM, NUM, NUM, NUM, NUM, None, NUM, NUM],
                      [34, 16, 18, 10, 12, 9, 14, 22, 15, 15])
    if prev:
        for j in range(1, 11):
            ws.cell(last_r, j).number_format = PCT if j not in (1, 6, 8, 9, 3) else ws.cell(last_r, j).number_format
            ws.cell(last_r, j).font = ws.cell(last_r - 1, j).font = BOLD
    ws.row_dimensions[r + 1].height = 45
    r = last_r + 1
    if ngoai:
        ws.cell(r, 1, "Bill bán tháng trước, xuất HĐ trong tháng (không tính vào TR tháng hạch toán): " +
                ", ".join(f"{b.so_ct} ({b.tien:,.0f}đ, bán {ngay_ban_thuc(b):%d/%m/%Y})" for b in ngoai)).font = NOTE_FONT
        r += 1
    ws.cell(r, 1, f"Ngày đột biến = DT ngày > {HE_SO_DOT_BIEN} lần trung vị các ngày cùng thứ trong tháng.").font = NOTE_FONT
    r += 2
    if dot_bien:
        vc_tb = statistics.median(sum(v.values()) for v in voucher.values()) if voucher else None
        ws.cell(r, 1, "Chi tiết ngày đột biến").font = BOLD
        rows = []
        for d in sorted(dot_bien):
            v = voucher.get(d, Counter())
            rows.append([d, THU[d.weekday()], daily[d], dot_bien[d], ty_le(daily[d], dot_bien[d]),
                         sum(v.values()) or None, ty_le(sum(v.values()), vc_tb) if v and vc_tb else None,
                         "; ".join(f"{k} ({n})" for k, n in v.most_common(3)) or None])
        r = ws_table(ws, r + 1, ["Ngày", "Thứ", "TR ngày", "Trung vị cùng thứ", "Gấp lần", "Lượt dùng voucher",
                                 "Gấp lần ngày thường", "Chương trình dùng nhiều nhất"], rows,
                     ["dd/mm/yyyy", None, NUM, NUM, "0.0", NUM, "0.0", None])
        ws.cell(r + 1, 1, "Ngày đột biến thường là ngày lễ (20/10, 20/11...) hoặc ngày chạy khuyến mãi lớn "
                          "(lượt dùng voucher tăng vọt).").font = NOTE_FONT
        r += 2
    r += 2

    if not prev:
        return []

    # ---- 2. Phân rã chênh lệch ----
    a_bs = [b for b in bills if thang(b.ngay) == prev]
    b_bs = [b for b in bills if thang(b.ngay) == last]
    A, B = sum(x.tien for x in a_bs), sum(x.tien for x in b_bs)
    nda, ndb = so_ngay(prev, ngay_co_bill), so_ngay(last, ngay_co_bill)
    cn_a: dict[str, date] = {}
    for b in bills:
        if b.chi_nhanh not in cn_a or b.ngay < cn_a[b.chi_nhanh]:
            cn_a[b.chi_nhanh] = b.ngay
    dau_prev = min(d for d in ngay_co_bill if thang(d) == prev)
    cn_moi = sorted(cn for cn, d0 in cn_a.items() if (d0 - dau_prev).days > 3)
    daily_cu = defaultdict(float)   # DT ngày của chi nhánh cũ (không tính chi nhánh mới)
    for b in bills:
        if b.chi_nhanh not in cn_moi:
            daily_cu[b.ngay] += b.tien
    db_a = sum(daily_cu[d] for d in dot_bien if thang(d) == prev)
    db_b = sum(daily_cu[d] for d in dot_bien if thang(d) == last)
    moi_a = sum(x.tien for x in a_bs if x.chi_nhanh in cn_moi)
    moi_b = sum(x.tien for x in b_bs if x.chi_nhanh in cn_moi)
    ndba = len([d for d in dot_bien if thang(d) == prev])
    ndbb = len([d for d in dot_bien if thang(d) == last])
    base_a = (A - db_a - moi_a) / max(nda - ndba, 1)
    base_b = (B - db_b - moi_b) / max(ndb - ndbb, 1)
    tac_dong = [
        ["Chênh lệch số ngày thường trong tháng", ((ndb - ndbb) - (nda - ndba)) * base_a],
        ["Ngày đột biến (lễ, sự kiện)", db_b - db_a],
        [f"Chi nhánh mới mở ({', '.join(cn_moi) or 'không có'})", moi_b - moi_a],
        ["Sức bán ngày thường của chi nhánh cũ", (base_b - base_a) * (ndb - ndbb)],
    ]
    tac_dong.append(["Sai số làm tròn / giao thoa", (B - A) - sum(x[1] for x in tac_dong)])
    tac_dong.append(["TỔNG CHÊNH LỆCH", B - A])
    ws.cell(r, 1, f"2. Vì sao TR {nhan_thang(last)} khác {nhan_thang(prev)}? (phân rã chênh lệch)").font = BOLD
    last_r = ws_table(ws, r + 1, ["Yếu tố", "Tác động (đ)", "% so với TR tháng trước"],
                      [[k, v, ty_le(v, A)] for k, v in tac_dong], [None, NUM, PCT])
    for j in (1, 2, 3):
        ws.cell(last_r, j).font = BOLD
    r = last_r + 1
    ws.cell(r, 1, f"→ Sức bán ngày thường của chi nhánh cũ (bỏ ngày đột biến, bỏ chi nhánh mới): "
                  f"{base_a / 1e6:,.1f} → {base_b / 1e6:,.1f} triệu/ngày "
                  f"({chg(base_a, base_b):+.1%}). Đây là mức tăng/giảm THỰC cần quan tâm.").font = BOLD
    r += 3
    tom_tat = [["Sức bán ngày thường chi nhánh cũ (%)", chg(base_a, base_b)]]

    # ---- 3. Theo chi nhánh ----
    def bang(key, labels, nhan, title_txt):
        nonlocal r
        ws.cell(r, 1, title_txt).font = BOLD
        rows = []
        for lab in labels:
            xa = [x for x in a_bs if key(x) == lab]
            xb = [x for x in b_bs if key(x) == lab]
            ta, tb = sum(x.tien for x in xa), sum(x.tien for x in xb)
            rows.append([lab + (" (mới mở)" if lab in cn_moi else ""), ta, tb, tb - ta, chg(ta, tb), len(xa), len(xb),
                         chg(len(xa), len(xb)), ty_le(ta, len(xa)), ty_le(tb, len(xb)),
                         chg(ty_le(ta, len(xa)), ty_le(tb, len(xb))) if xa and xb else None,
                         ty_le(tb, B)])
        rows.sort(key=lambda x: x[3])
        rows.append(["TỔNG", A, B, B - A, chg(A, B), len(a_bs), len(b_bs), chg(len(a_bs), len(b_bs)),
                     ty_le(A, len(a_bs)), ty_le(B, len(b_bs)), chg(ty_le(A, len(a_bs)), ty_le(B, len(b_bs))), 1.0])
        lr = ws_table(ws, r + 1, [nhan, f"DT {nhan_thang(prev)}", f"DT {nhan_thang(last)}", "Chênh", "% DT",
                                  f"Bill {nhan_thang(prev)}", f"Bill {nhan_thang(last)}", "% bill",
                                  f"Bill TB {nhan_thang(prev)}", f"Bill TB {nhan_thang(last)}", "% bill TB",
                                  f"Tỷ trọng {nhan_thang(last)}"], rows,
                      [None, NUM, NUM, NUM, PCT, NUM, NUM, PCT, NUM, NUM, PCT, PCT])
        for j in range(1, 13):
            ws.cell(lr, j).font = BOLD
        r = lr + 3
        return rows

    rows_cn = bang(lambda x: x.chi_nhanh, sorted({x.chi_nhanh for x in bills}), "Chi nhánh",
                   "3. Theo chi nhánh (sắp theo mức chênh, giảm nhiều nhất lên đầu)")
    rows_pk = bang(lambda x: x.phan_khuc, PHAN_KHUC, "Nhóm khách", "4. Theo nhóm khách")
    bang(lambda x: "Bill hội viên (có quẹt thẻ)" if x.la_thanh_vien else "Bill không phải hội viên",
         ["Bill hội viên (có quẹt thẻ)", "Bill không phải hội viên"], "Loại bill", "5. Hội viên vs không hội viên")

    # ---- 6. Theo thứ trong tuần ----
    ws.cell(r, 1, "6. DT trung bình theo thứ trong tuần").font = BOLD
    rows = []
    for wd in range(7):
        row = [THU[wd]]
        for t in (prev, last):
            ds = [d for d in daily if thang(d) == t and d.weekday() == wd]
            row += [len(ds), ty_le(sum(daily[d] for d in ds), len(ds))]
        row.append(chg(row[2], row[4]))
        rows.append(row)
    r = ws_table(ws, r + 1, ["Thứ", f"Số ngày {nhan_thang(prev)}", f"DT TB/ngày {nhan_thang(prev)}",
                             f"Số ngày {nhan_thang(last)}", f"DT TB/ngày {nhan_thang(last)}", "% thay đổi"],
                 rows, [None, NUM, NUM, NUM, NUM, PCT]) + 3

    # ---- 7. Khách công ty tháng trước không quay lại ----
    cty = [k for k in khach_hd_list if k.hang == PK_CONG_TY]
    mat = []
    for k in cty:
        ta = sum(x.tien for x in k.bills if thang(x.ngay.date()) == prev)
        tb = sum(x.tien for x in k.bills if thang(x.ngay.date()) == last)
        if ta and not tb:
            mat.append([k.ma, k.ten, sum(1 for d in k.ngay_den if thang(d) == prev), ta, k.chi_nhanh_chinh,
                        max(k.ngay_den)])
    mat.sort(key=lambda x: -x[3])
    co_a = sum(1 for k in cty if any(thang(d) == prev for d in k.ngay_den))
    ws.cell(r, 1, f"7. Khách công ty có đến {nhan_thang(prev)} nhưng KHÔNG quay lại {nhan_thang(last)}: "
                  f"{len(mat):,}/{co_a:,} công ty – DT {nhan_thang(prev)} của nhóm này "
                  f"{sum(x[3] for x in mat):,.0f}đ (top 100)").font = BOLD
    ws_table(ws, r + 1, ["MST", "Tên công ty", f"Số lượt {nhan_thang(prev)}", f"DT {nhan_thang(prev)}",
                         "Chi nhánh", "Lần đến cuối"], mat[:100], [None, None, NUM, NUM, None, "dd/mm/yyyy"])
    ws.column_dimensions["B"].width = 16

    # ---- sheet DT theo ngày ----
    ws2 = wb.create_sheet("DT theo ngày", index + 1)
    cns = sorted({b.chi_nhanh for b in bills})
    per = defaultdict(float)
    nb = Counter()
    for b in bills:
        per[(b.ngay, b.chi_nhanh)] += b.tien
        nb[b.ngay] += 1
    rows = []
    for d in sorted(daily):
        rows.append([d, THU[d.weekday()], nb[d], daily[d], "Đột biến" if d in dot_bien else None,
                     ty_le(daily[d], dot_bien[d]) if d in dot_bien else None,
                     sum(voucher.get(d, Counter()).values()) or None] + [per[(d, cn)] or None for cn in cns])
    lr = ws_table(ws2, 1, ["Ngày", "Thứ", "Số bill", "TR", "Ghi chú", "Gấp trung vị cùng thứ",
                           "Lượt dùng voucher"] + cns, rows,
                  ["dd/mm/yyyy", None, NUM, NUM, None, "0.0", NUM] + [NUM] * len(cns),
                  [11, 6, 8, 15, 10, 10, 10] + [13] * len(cns))
    for i, row in enumerate(rows, 2):
        if row[4]:
            for j in range(1, 8):
                ws2.cell(i, j).fill = GOOD_FILL
    ws2.freeze_panes = "B2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(7 + len(cns))}{lr}"
    ch = BarChart()
    ch.title, ch.height, ch.width = "TR theo ngày", 8, 30
    ch.add_data(Reference(ws2, min_col=4, min_row=1, max_row=lr), titles_from_data=True)
    ch.set_categories(Reference(ws2, min_col=1, min_row=2, max_row=lr))
    ch.legend = None
    ws2.add_chart(ch, f"{get_column_letter(9 + len(cns))}2")

    return [[f"TR {r_[0]}", r_[1], NUM] for r_ in tong_rows[:len(months)]] + [
        [f"TR {nhan_thang(last)} vs {nhan_thang(prev)}", chg(A, B), PCT],
        ["Sức bán ngày thường chi nhánh cũ (bỏ lễ, CN mới)", chg(base_a, base_b), PCT],
    ]


def main() -> None:
    here = os.path.dirname(os.path.abspath(__file__))
    folder = sys.argv[1] if len(sys.argv) > 1 else here
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(folder, FILE_OUT)

    p_gd = os.path.join(folder, FILE_GD)
    if not os.path.exists(p_gd):
        sys.exit(f"[LỖI] Không thấy file {FILE_GD} trong {folder}")
    print(f"Đọc {FILE_GD} ...")
    members, ky = doc_giao_dich(p_gd)

    the: dict[str, date] = {}
    p_the = os.path.join(folder, FILE_THE)
    if os.path.exists(p_the):
        print(f"Đọc {FILE_THE} ...")
        the = doc_the(p_the)
        for m in members:
            m.ngay_phat_hanh = the.get(m.ma)

    sobh: dict[str, set[str]] = defaultdict(set)   # {chi nhánh: số chứng từ}
    sbills: dict[str, SoBill] = {}
    bill_hv: dict[str, tuple[Member, Bill]] = {}
    p_sobh = os.path.join(folder, FILE_SOBH)
    if os.path.exists(p_sobh):
        print(f"Đọc {FILE_SOBH} (file lớn, chờ chút) ...")
        sbills = doc_sobh(p_sobh)
        member_bill_set = {b.so_bill for m in members for b in m.bills}
        bill_hv = {b.so_bill: (m, b) for m in members for b in m.bills}   # số bill → (hội viên, bill POS)
        for b in sbills.values():
            sobh[b.chi_nhanh].add(b.so_ct)
            b.la_thanh_vien = b.so_ct in member_bill_set
        # Doanh thu hội viên lấy theo 511 của bill đã ghép trong Sổ BH.
        # Bill bị gộp (không có trong Sổ BH) = 0, vì doanh thu đã nằm trong bill nhận gộp.
        for m in members:
            for b in m.bills:
                b.tien_pos = b.tien
                b.tien = sbills[b.so_bill].tien if b.so_bill in sbills else 0.0
    sobh = dict(sobh)

    # Khách nhận diện qua hoá đơn (MST / tên trên HĐ) → dựng như "thành viên" để dùng chung cách tính
    khach_hd: dict[str, Member] = {}
    for b in sbills.values():
        kid = b.khach_id
        if kid is None or b.ngay is None:
            continue
        k = khach_hd.get(kid)
        if k is None:
            k = khach_hd[kid] = Member(b.mst or "(không MST)", b.ten_kh, b.phan_khuc)
        k.bills.append(Bill(b.so_ct, datetime.combine(b.ngay, datetime.min.time()), 0, b.tien))
    khach_hd_list = list(khach_hd.values())

    voucher: dict[date, Counter] = {}
    p_vc = os.path.join(folder, FILE_VOUCHER)
    if os.path.exists(p_vc):
        print(f"Đọc {FILE_VOUCHER} ...")
        voucher = doc_voucher(p_vc)

    all_days = [d for m in members for d in m.ngay_den]
    dau_ky, cuoi_ky = min(all_days), max(all_days)
    m_ky = re.search(r"(\d{4}-\d{2}-\d{2}).*?(\d{4}-\d{2}-\d{2})", ky)
    if m_ky:
        dau_ky = datetime.strptime(m_ky.group(1), "%Y-%m-%d").date()
        cuoi_ky = datetime.strptime(m_ky.group(2), "%Y-%m-%d").date()
    ky_txt = f"{dau_ky:%d/%m/%Y} – {cuoi_ky:%d/%m/%Y}"
    months = sorted({thang(d) for d in all_days})

    tong = nhom(members)
    member_bills = {b.so_bill for m in members for b in m.bills}
    tong_bill_ht = sum(len(v) for v in sobh.values())

    wb = openpyxl.Workbook()

    # ---------------- 1. Tổng quan ----------------
    ws = wb.active
    ws.title = "Tổng quan"
    title(ws, "BÁO CÁO TỶ LỆ KHÁCH QUAY LẠI", f"Kỳ dữ liệu: {ky_txt}")
    gaps = [(m.ngay_den[1] - m.ngay_den[0]).days for m in members if m.quay_lai]
    kpi = [
        ["— KHÁCH THÀNH VIÊN (theo SĐT) —", None, None],
        ["Số khách thành viên có giao dịch", tong["so_khach"], NUM],
        ["Số khách quay lại (≥ 2 lượt đến)", tong["quay_lai"], NUM],
        ["TỶ LỆ KHÁCH QUAY LẠI", tong["ty_le"], PCT],
        ["Khách đến ≥ 3 lượt", sum(1 for m in members if m.so_luot >= 3), NUM],
        ["Tỷ lệ đến ≥ 3 lượt", ty_le(sum(1 for m in members if m.so_luot >= 3), tong["so_khach"]), PCT],
        ["Số lượt đến trung bình / khách", ty_le(sum(m.so_luot for m in members), tong["so_khach"]), "0.00"],
        ["Khoảng cách lần 1 → lần 2 (trung vị, ngày)", statistics.median(gaps) if gaps else None, "0"],
        ["Doanh thu 511 khách thành viên" if sbills else "Doanh thu khách thành viên (POS, gồm VAT)",
         tong["doanh_thu"], NUM],
        ["  trong đó từ khách quay lại", tong["dt_quay_lai"], NUM],
        ["  tỷ trọng doanh thu khách quay lại", tong["ty_trong_dt"], PCT],
        ["Chi tiêu TB / khách quay lại", ty_le(tong["dt_quay_lai"], tong["quay_lai"]), NUM],
        ["Chi tiêu TB / khách 1 lần", ty_le(tong["doanh_thu"] - tong["dt_quay_lai"],
                                            tong["so_khach"] - tong["quay_lai"]), NUM],
    ]
    if len(months) >= 2:
        a, b = months[-2], months[-1]
        sa = {m.ma for m in members if any(thang(d) == a for d in m.ngay_den)}
        sb = {m.ma for m in members if any(thang(d) == b for d in m.ngay_den)}
        kpi.append([f"Khách {nhan_thang(a)} quay lại {nhan_thang(b)}", ty_le(len(sa & sb), len(sa)), PCT])
    if the:
        for loai in ("Khách cũ", "Khách mới"):
            g = nhom([m for m in members if m.loai(dau_ky) == loai])
            kpi.append([f"Tỷ lệ quay lại – {loai}", g["ty_le"], PCT])
    if sobh:
        kpi += [
            ["— TOÀN HỆ THỐNG (Sổ BH) —", None, None],
            ["Tổng bill toàn hệ thống (Sổ BH)", tong_bill_ht, NUM],
            ["Doanh thu 511 toàn hệ thống", sum(b.tien for b in sbills.values()), NUM],
            ["Bill có quẹt thẻ thành viên", len(member_bills), NUM],
            ["ĐỘ PHỦ thẻ thành viên (% bill)", ty_le(len(member_bills), tong_bill_ht), PCT],
        ]
    if khach_hd_list:
        nd = sum(1 for b in sbills.values() if b.phan_khuc != PK_AN_DANH)
        kpi.append(["% bill nhận diện được khách (thẻ / MST)", ty_le(nd, len(sbills)), PCT])
        for pk, lab in ((PK_CONG_TY, "công ty / tổ chức"), (PK_CA_NHAN, "cá nhân lấy HĐ")):
            g = nhom([k for k in khach_hd_list if k.hang == pk])
            kpi += [[f"Số khách {lab} (theo MST)", g["so_khach"], NUM],
                    [f"TỶ LỆ QUAY LẠI – {lab.upper()}", g["ty_le"], PCT]]
    if sbills:
        kpi = [["— DOANH THU TOÀN HỆ THỐNG (TR, Sổ BH) —", None, None]] + \
            ghi_so_sanh_thang(wb, sbills, khach_hd_list, 1, voucher) + kpi
    ws_table(ws, 4, ["Chỉ số", "Giá trị"], [[k, v] for k, v, _ in kpi], widths=[48, 20])
    for i, (k, _, f) in enumerate(kpi, 5):
        if f:
            ws.cell(i, 2).number_format = f
        if k.isupper() or k.startswith("TỶ LỆ") or k.startswith("ĐỘ PHỦ"):
            ws.cell(i, 1).font = ws.cell(i, 2).font = BOLD
            ws.cell(i, 1).fill = ws.cell(i, 2).fill = GOOD_FILL
    r = 6 + len(kpi)
    notes = [
        "Định nghĩa:",
        "• Doanh thu = doanh thu 511 (Doanh số bán trong Sổ BH: TRƯỚC chiết khấu, CHƯA VAT).",
        "• Doanh thu hội viên lấy theo số bill đã ghép trong Sổ BH; bill bị gộp tính vào bill nhận gộp.",
        "• 1 lượt đến = 1 ngày có giao dịch (nhiều bill cùng ngày tính 1 lượt).",
        "• Khách quay lại = có ≥ 2 lượt đến trong kỳ.",
        "• Khách cũ = thẻ phát hành trước đầu kỳ; khách mới = thẻ làm trong kỳ.",
        "Giới hạn:",
        "• Đo được khách có thẻ thành viên (SĐT) và khách lấy hoá đơn (MST).",
        "• Khách lẻ không thẻ, không lấy HĐ là ẩn danh – không đo được quay lại (xem sheet Phân khúc khách).",
        "• Kỳ ngắn làm tỷ lệ thấp hơn thực tế (khách đến cuối kỳ chưa kịp quay lại).",
        "• Tăng độ phủ (thu SĐT / tích điểm mọi bill) để con số đại diện cho toàn hệ thống.",
    ]
    for t in notes:
        ws.cell(r, 1, t).font = BOLD if t.endswith(":") else NOTE_FONT
        r += 1

    # ---------------- 1b. Phân khúc khách (toàn hệ thống, từ Sổ BH) ----------------
    if sbills:
        ws = wb.create_sheet("Phân khúc khách")
        title(ws, "Toàn hệ thống theo phân khúc khách (Sổ bán hàng)",
              "Mỗi bill thuộc đúng 1 phân khúc. Bill có cả thẻ thành viên và HĐ công ty được xếp vào nhóm có HĐ.")
        tong_tien_ht = sum(b.tien for b in sbills.values())
        grp_kh = {PK_CONG_TY: [k for k in khach_hd_list if k.hang == PK_CONG_TY],
                  PK_CA_NHAN: [k for k in khach_hd_list if k.hang == PK_CA_NHAN],
                  PK_THANH_VIEN: members}
        rows = []
        for pk in PHAN_KHUC:
            bs = [b for b in sbills.values() if b.phan_khuc == pk]
            tien = sum(b.tien for b in bs)
            row = [pk, len(bs), ty_le(len(bs), len(sbills)), tien, ty_le(tien, tong_tien_ht), ty_le(tien, len(bs))]
            if pk in grp_kh:
                g = nhom(grp_kh[pk])
                row += [g["so_khach"], g["quay_lai"], g["ty_le"], g["ty_trong_dt"]]
            else:
                row += ["Không nhận diện được", None, None, None]
            rows.append(row)
        rows.append(["TỔNG", len(sbills), 1.0, tong_tien_ht, 1.0, ty_le(tong_tien_ht, len(sbills)),
                     None, None, None, None])
        last = ws_table(ws, 4, ["Phân khúc", "Số bill", "% bill", "Doanh thu 511", "% doanh thu",
                                "Giá trị bill TB", "Số khách nhận diện", "Quay lại", "Tỷ lệ quay lại",
                                "% DT từ khách quay lại"], rows,
                        [None, NUM, PCT, NUM, PCT, NUM, NUM, NUM, PCT, PCT],
                        [40, 10, 9, 20, 11, 14, 14, 10, 12, 14])
        for j in range(1, 11):
            ws.cell(last, j).font = BOLD
        r = last + 2
        nhan_dien = sum(1 for b in sbills.values() if b.phan_khuc != PK_AN_DANH)
        for t in [
            f"• Bill nhận diện được khách: {nhan_dien:,}/{len(sbills):,} = {ty_le(nhan_dien, len(sbills)):.1%}. "
            "Phần còn lại là khách lẻ ẩn danh – không đo được quay lại.",
            "• Thành viên: nhận diện theo SĐT (số khách & tỷ lệ quay lại tính trên toàn bộ bill thẻ, kể cả bill có HĐ).",
            "• Công ty / cá nhân lấy HĐ: nhận diện theo MST (chi nhánh công ty có MST riêng được tính là 1 khách).",
            "• MST 12 số (CCCD) / 9 số = cá nhân, hộ kinh doanh; MST 10 / 13 số = công ty, tổ chức.",
        ]:
            ws.cell(r, 1, t).font = NOTE_FONT
            r += 1
        # theo chi nhánh × phân khúc
        r += 1
        ws.cell(r, 1, "Cơ cấu bill theo chi nhánh").font = BOLD
        rows = []
        for cn in sorted(sobh):
            bs = [b for b in sbills.values() if b.chi_nhanh == cn]
            rows.append([cn, len(bs)] + [ty_le(sum(1 for b in bs if b.phan_khuc == pk), len(bs)) for pk in PHAN_KHUC])
        ws_table(ws, r + 1, ["Chi nhánh", "Số bill"] + PHAN_KHUC, rows, [None, NUM] + [PCT] * 4)
        for j in range(3, 7):
            ws.cell(r + 1, j).alignment = Alignment(wrap_text=True, horizontal="center")
        ws.row_dimensions[r + 1].height = 45

    # ---------------- 1c. Hội viên vs không hội viên (ghép số bill Sổ BH ↔ lịch sử thành viên) ----------------
    if sbills:
        ws = wb.create_sheet("Hội viên vs Không")
        title(ws, "Đối chiếu số bill: Sổ bán hàng ↔ Lịch sử giao dịch thành viên",
              "Bill trong Sổ BH có số bill xuất hiện trong MemberTransationHistory → bill HỘI VIÊN")
        hv = [b for b in sbills.values() if b.la_thanh_vien]
        khv = [b for b in sbills.values() if not b.la_thanh_vien]
        tong_tien_ht = sum(b.tien for b in sbills.values())

        def dong(lab, bs):
            t = sum(b.tien for b in bs)
            return [lab, len(bs), ty_le(len(bs), len(sbills)), t, ty_le(t, tong_tien_ht), ty_le(t, len(bs))]

        rows = [dong("Bill HỘI VIÊN", hv),
                dong("  – hội viên + lấy HĐ (có MST)", [b for b in hv if b.mst]),
                dong("  – hội viên không lấy HĐ", [b for b in hv if not b.mst]),
                dong("Bill KHÔNG phải hội viên", khv),
                dong("  – công ty / cá nhân lấy HĐ (có MST hoặc tên)", [b for b in khv if not b.an_danh]),
                dong("  – khách lẻ ẩn danh", [b for b in khv if b.an_danh]),
                dong("TỔNG", list(sbills.values()))]
        last = ws_table(ws, 4, ["Nhóm bill", "Số bill", "% bill", "Doanh thu 511", "% doanh thu",
                                "Giá trị bill TB"], rows, [None, NUM, PCT, NUM, PCT, NUM], [46, 10, 9, 22, 11, 14])
        for rr in (5, 8, last):
            for j in range(1, 7):
                ws.cell(rr, j).font = BOLD
        r = last + 2
        # kiểm tra ghép
        khong_thay = sorted(set(bill_hv) - set(sbills))
        lech = [(so, bill_hv[so][0], bill_hv[so][1].tien_pos, sbills[so].tong_tt) for so in bill_hv
                if so in sbills and abs(bill_hv[so][1].tien_pos - sbills[so].tong_tt) > 1000]
        ws.cell(r, 1, "Kiểm tra ghép số bill").font = BOLD
        chk = [["Bill trong lịch sử thành viên", len(bill_hv)],
               ["  ghép được với Sổ BH", len(bill_hv) - len(khong_thay)],
               ["  KHÔNG tìm thấy trong Sổ BH", len(khong_thay)],
               ["  ghép được nhưng lệch tiền > 1.000đ", len(lech)]]
        r = ws_table(ws, r + 1, ["Chỉ tiêu", "Số bill"], chk, [None, NUM]) + 2
        if khong_thay:
            ws.cell(r, 1, "Bill hội viên không có trong Sổ BH (có thể bill huỷ / khác kỳ / chưa hạch toán)").font = BOLD
            def gop_vao(so: str) -> str | None:
                """Tìm bill trong Sổ BH đã gộp bill này: diễn giải có nhắc số bill, hoặc
                bill hội viên cùng chi nhánh bị lệch đúng bằng số tiền bill này."""
                for b in sbills.values():
                    if so in b.dien_giai:
                        return f"{b.so_ct} (diễn giải: gộp bill)"
                tien = bill_hv[so][1].tien_pos
                for so2, _, a, bb in lech:
                    if so2[:2] == so[:2] and abs((bb - a) - tien) <= 1000:
                        return f"{so2} (lệch đúng số tiền)"
                return None

            r = ws_table(ws, r + 1, ["Số bill", "Mã thẻ", "Tên hội viên", "Ngày giờ", "Tiền POS (gồm VAT)",
                                     "Có thể đã gộp vào bill"],
                         [[so, bill_hv[so][0].ma, bill_hv[so][0].ten, bill_hv[so][1].ngay, bill_hv[so][1].tien_pos,
                           gop_vao(so)] for so in khong_thay],
                         [None, None, None, "dd/mm/yyyy hh:mm", NUM, None]) + 2
        if lech:
            ws.cell(r, 1, "Bill lệch tiền giữa POS thành viên và Sổ BH (top 50 theo mức lệch)").font = BOLD
            lech.sort(key=lambda x: -abs(x[2] - x[3]))
            r = ws_table(ws, r + 1, ["Số bill", "Mã thẻ", "Tên hội viên", "Tiền POS (gồm VAT)", "Tổng thanh toán Sổ BH", "Chênh lệch"],
                         [[so, m.ma, m.ten, a, b, a - b] for so, m, a, b in lech[:50]],
                         [None, None, None, NUM, NUM, NUM]) + 2
        # theo chi nhánh
        ws.cell(r, 1, "Theo chi nhánh").font = BOLD
        rows = []
        for cn in sorted(sobh):
            bs = [b for b in sbills.values() if b.chi_nhanh == cn]
            h = [b for b in bs if b.la_thanh_vien]
            t, th = sum(b.tien for b in bs), sum(b.tien for b in h)
            rows.append([cn, len(bs), len(h), ty_le(len(h), len(bs)), t, th, ty_le(th, t),
                         ty_le(th, len(h)), ty_le(t - th, len(bs) - len(h))])
        r = ws_table(ws, r + 1, ["Chi nhánh", "Tổng bill", "Bill hội viên", "% bill HV", "Doanh thu",
                                 "DT hội viên", "% DT HV", "Bill TB hội viên", "Bill TB không HV"], rows,
                     [None, NUM, NUM, PCT, NUM, NUM, PCT, NUM, NUM]) + 2
        # theo tháng
        ws.cell(r, 1, "Theo tháng").font = BOLD
        rows = []
        for t in sorted({thang(b.ngay) for b in sbills.values() if b.ngay}):
            bs = [b for b in sbills.values() if b.ngay and thang(b.ngay) == t]
            h = [b for b in bs if b.la_thanh_vien]
            tt, th = sum(b.tien for b in bs), sum(b.tien for b in h)
            rows.append([nhan_thang(t), len(bs), len(h), ty_le(len(h), len(bs)), tt, th, ty_le(th, tt)])
        ws_table(ws, r + 1, ["Tháng", "Tổng bill", "Bill hội viên", "% bill HV", "Doanh thu", "DT hội viên",
                             "% DT HV"], rows, [None, NUM, NUM, PCT, NUM, NUM, PCT])

    # ---------------- 2. Cohort theo tháng ----------------
    ws = wb.create_sheet("Cohort tháng")
    title(ws, "Cohort: khách của tháng N quay lại ở các tháng sau",
          "Tỷ lệ = số khách tháng N có đến lại ở tháng N+k / số khách tháng N")
    r = 4
    cohort_groups = [("KHÁCH THÀNH VIÊN (theo SĐT)", members)]
    if khach_hd_list:
        cohort_groups.append(("KHÁCH CÔNG TY / TỔ CHỨC (theo MST)",
                              [k for k in khach_hd_list if k.hang == PK_CONG_TY]))
        cohort_groups.append(("CÁ NHÂN / HỘ KD LẤY HOÁ ĐƠN (theo MST)",
                              [k for k in khach_hd_list if k.hang == PK_CA_NHAN]))
    for name, grp in cohort_groups:
        ws.cell(r, 1, name).font = BOLD
        r = ws_table(ws, r + 1, *cohort_table(grp, months),
                     widths=[14, 12] + [12] * (len(months) - 1) + [16]) + 3

    # ---------------- 3. Khách cũ / mới ----------------
    if the:
        ws = wb.create_sheet("Cũ - Mới")
        title(ws, "Khách cũ vs khách mới làm thẻ trong kỳ")
        rows = []
        groups = [("Khách cũ", lambda m: m.loai(dau_ky) == "Khách cũ"),
                  ("Khách mới", lambda m: m.loai(dau_ky) == "Khách mới")]
        for t in months:
            groups.append((f"  Khách mới làm thẻ {nhan_thang(t)}",
                           lambda m, t=t: m.ngay_phat_hanh is not None and m.ngay_phat_hanh >= dau_ky
                           and thang(m.ngay_phat_hanh) == t))
        groups.append(("Không rõ ngày phát hành", lambda m: m.loai(dau_ky) == "Không rõ"))
        for name, f in groups:
            g = nhom([m for m in members if f(m)])
            if g["so_khach"]:
                rows.append([name, g["so_khach"], g["quay_lai"], g["ty_le"], g["doanh_thu"],
                             g["ty_trong_dt"], g["bill_tb"]])
        ws_table(ws, 3, ["Nhóm", "Số khách", "Quay lại", "Tỷ lệ quay lại", "Doanh thu",
                         "% DT từ khách quay lại", "Giá trị bill TB"], rows,
                 [None, NUM, NUM, PCT, NUM, PCT, NUM], [34, 12, 12, 14, 18, 16, 16])

    # ---------------- 4. Theo hạng thẻ ----------------
    ws = wb.create_sheet("Hạng thẻ")
    title(ws, "Tỷ lệ quay lại theo hạng thẻ")
    rows = []
    for hang in sorted({m.hang for m in members}, key=lambda h: -sum(1 for m in members if m.hang == h)):
        g = nhom([m for m in members if m.hang == hang])
        rows.append([hang or "(trống)", g["so_khach"], g["quay_lai"], g["ty_le"], g["doanh_thu"], g["bill_tb"]])
    ws_table(ws, 3, ["Hạng thẻ", "Số khách", "Quay lại", "Tỷ lệ quay lại", "Doanh thu", "Giá trị bill TB"],
             rows, [None, NUM, NUM, PCT, NUM, NUM], [16, 12, 12, 14, 18, 16])

    # ---------------- 5. Theo chi nhánh ----------------
    ws = wb.create_sheet("Chi nhánh")
    title(ws, "Theo chi nhánh (chi nhánh khách đến nhiều nhất)",
          "Độ phủ = bill có quẹt thẻ / tổng bill chi nhánh (Sổ BH)")
    cn_bills: dict[str, set[str]] = defaultdict(set)
    for m in members:
        for b in m.bills:
            cn_bills[b.chi_nhanh].add(b.so_bill)
    rows = []
    for cn in sorted(set(cn_bills) | set(sobh)):
        g = nhom([m for m in members if m.chi_nhanh_chinh == cn])
        rows.append([cn, g["so_khach"], g["quay_lai"], g["ty_le"], g["doanh_thu"],
                     len(sobh.get(cn, ())) or None, len(cn_bills.get(cn, ())),
                     ty_le(len(cn_bills.get(cn, ())), len(sobh.get(cn, ())))])
    last = ws_table(ws, 3, ["Chi nhánh", "Số khách TV", "Quay lại", "Tỷ lệ quay lại", "Doanh thu TV",
                            "Tổng bill (Sổ BH)", "Bill có thẻ", "Độ phủ thẻ"], rows,
                    [None, NUM, NUM, PCT, NUM, NUM, NUM, PCT], [12, 12, 12, 14, 18, 16, 12, 12])
    ch = BarChart()
    ch.title, ch.y_axis.title = "Tỷ lệ quay lại theo chi nhánh", "%"
    ch.y_axis.numFmt = "0%"
    ch.add_data(Reference(ws, min_col=4, min_row=3, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=4, max_row=last))
    ch.height, ch.width = 8, 16
    ws.add_chart(ch, "J3")

    # ---------------- 6. Tần suất & khoảng cách ----------------
    ws = wb.create_sheet("Tần suất")
    title(ws, "Phân bố số lượt đến và khoảng cách giữa 2 lần đến")
    c = Counter(min(m.so_luot, 6) for m in members)
    rows = []
    for k in range(1, 7):
        g = [m for m in members if min(m.so_luot, 6) == k]
        rows.append([f"{k}{'+' if k == 6 else ''} lượt", c[k], ty_le(c[k], len(members)),
                     sum(m.tong_tien for m in g), ty_le(sum(m.tong_tien for m in g), tong["doanh_thu"])])
    last = ws_table(ws, 3, ["Số lượt đến", "Số khách", "% khách", "Doanh thu", "% doanh thu"], rows,
                    [None, NUM, PCT, NUM, PCT], [18, 12, 12, 18, 14])
    ch = BarChart()
    ch.title = "Số khách theo số lượt đến"
    ch.add_data(Reference(ws, min_col=2, min_row=3, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=4, max_row=last))
    ch.height, ch.width = 7, 14
    ws.add_chart(ch, "H3")

    r0 = last + 3
    ws.cell(r0 - 1, 1, "Khoảng cách từ lần 1 đến lần 2").font = BOLD
    buckets = [(0, 7, "≤ 1 tuần"), (8, 14, "1–2 tuần"), (15, 30, "2–4 tuần"), (31, 60, "1–2 tháng"),
               (61, 10 ** 6, "> 2 tháng")]
    rows = [[lab, sum(1 for g in gaps if lo <= g <= hi), ty_le(sum(1 for g in gaps if lo <= g <= hi), len(gaps))]
            for lo, hi, lab in buckets]
    ws_table(ws, r0, ["Khoảng cách", "Số khách", "%"], rows, [None, NUM, PCT])

    # ---------------- 7. Danh sách khách ----------------
    ws = wb.create_sheet("DS khách")
    title(ws, "Danh sách khách thành viên (sắp theo số lượt đến, doanh thu)")
    rows = []
    for m in sorted(members, key=lambda m: (-m.so_luot, -m.tong_tien)):
        d = m.ngay_den
        gap_tb = ty_le((d[-1] - d[0]).days, len(d) - 1) if len(d) > 1 else None
        rows.append([m.ma, m.ten, m.hang, m.ngay_phat_hanh, m.loai(dau_ky) if the else "",
                     m.so_luot, len(m.bills), m.tong_tien, ty_le(m.tong_tien, len(m.bills)),
                     d[0], d[-1], gap_tb, m.chi_nhanh_chinh,
                     ", ".join(sorted({b.chi_nhanh for b in m.bills})), "Có" if m.quay_lai else ""])
    last = ws_table(ws, 3, ["Mã thẻ / SĐT", "Tên", "Hạng", "Ngày phát hành", "Cũ/Mới", "Số lượt đến",
                            "Số bill", "Tổng tiền", "Bill TB", "Lần đầu", "Lần cuối",
                            "Khoảng cách TB (ngày)", "Chi nhánh chính", "Các chi nhánh", "Quay lại"],
                    rows, [None, None, None, "dd/mm/yyyy", None, NUM, NUM, NUM, NUM,
                           "dd/mm/yyyy", "dd/mm/yyyy", "0", None, None, None],
                    [14, 24, 10, 13, 10, 10, 8, 14, 12, 12, 12, 12, 12, 22, 9])
    ws.freeze_panes = "C4"
    ws.auto_filter.ref = f"A3:O{last}"

    # ---------------- 7b. Danh sách khách công ty / lấy HĐ ----------------
    if khach_hd_list:
        ws = wb.create_sheet("DS khách HĐ")
        title(ws, "Khách công ty / cá nhân lấy hoá đơn (theo MST), sắp theo số lượt đến")
        rows = []
        for k in sorted(khach_hd_list, key=lambda k: (-k.so_luot, -k.tong_tien)):
            d = k.ngay_den
            rows.append([k.ma, k.ten, k.hang, k.so_luot, len(k.bills), k.tong_tien,
                         ty_le(k.tong_tien, len(k.bills)), d[0], d[-1], k.chi_nhanh_chinh,
                         ", ".join(sorted({b.chi_nhanh for b in k.bills})), "Có" if k.quay_lai else ""])
        last = ws_table(ws, 3, ["MST", "Tên khách", "Phân khúc", "Số lượt đến", "Số bill", "Doanh thu 511",
                                "Bill TB", "Lần đầu", "Lần cuối", "Chi nhánh chính", "Các chi nhánh", "Quay lại"],
                        rows, [None, None, None, NUM, NUM, NUM, NUM, "dd/mm/yyyy", "dd/mm/yyyy", None, None, None],
                        [16, 50, 30, 10, 8, 16, 14, 12, 12, 12, 22, 9])
        ws.freeze_panes = "C4"
        ws.auto_filter.ref = f"A3:L{last}"

    # ---------------- 7c. Đối chiếu từng bill Sổ BH ----------------
    if sbills:
        ws = wb.create_sheet("Đối chiếu bill")
        rows = []
        for b in sorted(sbills.values(), key=lambda b: (b.ngay or date.min, b.so_ct)):
            m, pb = bill_hv.get(b.so_ct, (None, None))
            rows.append([b.so_ct, b.ngay, b.chi_nhanh, b.ten_kh, b.mst or None, b.tien, b.chiet_khau,
                         b.tong_tt, b.phan_khuc, "Có" if m else "Không", m.ma if m else None,
                         m.ten if m else None, m.hang if m else None, pb.tien_pos if pb else None,
                         (pb.tien_pos - b.tong_tt) if pb else None])
        last = ws_table(ws, 1, ["Số bill", "Ngày", "Chi nhánh", "Tên khách (Sổ BH)", "MST",
                                "Doanh thu 511", "Chiết khấu", "Tổng thanh toán (gồm VAT)",
                                "Phân khúc", "Hội viên?", "Mã thẻ / SĐT", "Tên hội viên", "Hạng thẻ",
                                "Tiền POS thành viên (gồm VAT)", "Chênh lệch POS – Tổng TT"], rows,
                        [None, "dd/mm/yyyy", None, None, None, NUM, NUM, NUM, None, None, None, None, None,
                         NUM, NUM],
                        [11, 11, 9, 40, 15, 15, 13, 15, 34, 9, 13, 20, 10, 15, 14])
        ws.freeze_panes = "B2"
        ws.auto_filter.ref = f"A1:O{last}"

    # ---------------- 8. Chi tiết bill ----------------
    ws = wb.create_sheet("Chi tiết bill")
    rows = [[m.ma, m.ten, b.so_bill, b.ngay, b.chi_nhanh, b.so_khach, b.tien, b.tien_pos or b.tien]
            for m in members for b in sorted(m.bills, key=lambda b: b.ngay)]
    last = ws_table(ws, 1, ["Mã thẻ / SĐT", "Tên", "Số bill", "Ngày giờ", "Chi nhánh", "Số khách",
                            "Doanh thu 511" if sbills else "Tiền POS", "Tiền POS (gồm VAT)"],
                    rows, [None, None, None, "dd/mm/yyyy hh:mm", None, NUM, NUM, NUM],
                    [14, 24, 12, 17, 10, 9, 14, 14])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{last}"

    wb.save(out)
    print(f"\nKỳ: {ky_txt}")
    print(f"Khách thành viên: {tong['so_khach']:,} | quay lại: {tong['quay_lai']:,} "
          f"| TỶ LỆ QUAY LẠI: {tong['ty_le']:.1%}")
    if sobh:
        print(f"Độ phủ thẻ: {len(member_bills):,}/{tong_bill_ht:,} bill = "
              f"{len(member_bills) / tong_bill_ht:.1%}")
    if khach_hd_list:
        g = nhom([k for k in khach_hd_list if k.hang == PK_CONG_TY])
        print(f"Khách công ty (MST): {g['so_khach']:,} | quay lại: {g['quay_lai']:,} | TỶ LỆ: {g['ty_le']:.1%}")
        an = sum(1 for b in sbills.values() if b.phan_khuc == PK_AN_DANH)
        print(f"Khách lẻ ẩn danh: {an:,} bill ({an / len(sbills):.1%}) – không đo được quay lại")
    print(f"Đã ghi: {out}")


if __name__ == "__main__":
    main()
