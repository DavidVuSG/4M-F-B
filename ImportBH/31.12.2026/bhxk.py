# -*- coding: utf-8 -*-
"""
bhxk.py - Tạo file import MISA "Bán hàng + Xuất kho" (BHXK) từ dữ liệu KAS.

Đặt trong thư mục kỳ (vd "Import DT 13-15.11.2026"):
    SalesSummaryByInvoiceReport.xlsx   (KAS - báo cáo bán hàng chi tiết theo hóa đơn; nhiều file cũng được)
    Invoice.xlsx                       (HĐĐT; nhiều file cũng được)
    GiftCardUse.xlsx                   (KAS - báo cáo sử dụng thẻ giảm giá; không có cũng chạy)
    DanhMuc_BHXK.xlsx                  (danh mục; để ở thư mục kỳ hoặc thư mục cha;
                                        sheet Combo = mã cha & món con dùng gán THCP)
Chạy:  Tao_BHXK.bat   (hoặc: python bhxk.py [thư mục] [--pxk 177502])
Kết quả:  <kỳ>_IMPORT_BHXK.xlsx  (2 sheet ImportBH_GOC, ImportXK_GOC theo mẫu MISA)
          KetQua_BHXK.xlsx       (Tổng quan, Cần xử lý, Điều chỉnh, Đối chiếu HĐ, Data)
Chỉ cần Python 3.9+ và openpyxl.
"""
import argparse, datetime, glob, hashlib, itertools, json, os, re, sys, unicodedata
from collections import Counter, OrderedDict, defaultdict

try:
    import openpyxl
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print('Thiếu thư viện openpyxl. Chạy: pip install openpyxl'); sys.exit(1)

PHIEN_BAN = '1.11 (01/01/2027)'
FILE_SO = 'SoPXK_da_dung.json'
FILE_DM = 'DanhMuc_BHXK.xlsx'
FILE_KQ = 'KetQua_BHXK.xlsx'

# ============================== tiện ích ==============================
def s(v):
    """Chuỗi sạch: bỏ khoảng trắng thừa, _x0000_, NBSP."""
    if v is None: return ''
    if isinstance(v, float):
        if v != v: return ''
        if v.is_integer(): v = int(v)
    t = str(v).replace('\xa0', ' ').replace('_x0000_', '')
    return re.sub(r'\s+', ' ', t).strip()

def t(v):
    """Chữ hiển thị (tên hàng, tên khách): giữ nguyên như nguồn, chỉ bỏ _x0000_, NBSP và khoảng trắng đầu/cuối."""
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return str(v).replace('\xa0', ' ').replace('_x0000_', '').strip()

def k(v):
    """Khoá so sánh: không phân biệt hoa thường / dạng Unicode / khoảng trắng."""
    return unicodedata.normalize('NFC', s(v)).casefold()

def so(v):
    if v is None or v == '': return 0
    if isinstance(v, (int, float)): return int(v) if float(v).is_integer() else float(v)
    t = s(v).replace(',', '')
    try:
        f = float(t); return int(f) if f.is_integer() else f
    except ValueError:
        return 0

def ngay(v):
    """-> date hoặc None. Nhận datetime, 'dd/mm/yyyy', 'd/m/yyyy', 'yyyy-mm-dd[ ...]'."""
    if v is None or v == '': return None
    if isinstance(v, datetime.datetime): return v.date()
    if isinstance(v, datetime.date): return v
    t = s(v)
    m = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})', t)
    if m: return datetime.date(int(m[1]), int(m[2]), int(m[3]))
    m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})', t)
    if m: return datetime.date(int(m[3]), int(m[2]), int(m[1]))
    return None

def dmy(d): return d.strftime('%d/%m/%Y') if d else ''

class Loi(Exception): pass

# ============================== đọc file ==============================
def mo(path):
    try:
        return openpyxl.load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise Loi(f'Không mở được "{os.path.basename(path)}" - đang mở trong Excel? Đóng file rồi chạy lại.')

def doc_bang(path, bat_buoc, tuy_chon=(), sheet=None):
    """Tìm dòng tiêu đề chứa đủ cột bắt buộc (trong 15 dòng đầu). Trả về (list dict, tên sheet)."""
    wb = mo(path)
    sheets = [wb[sheet]] if sheet else wb.worksheets
    can = [k(c) for c in bat_buoc]
    for ws in sheets:
        it = ws.iter_rows(values_only=True)
        for i, row in enumerate(it):
            if i > 15: break
            hdr = [k(c) for c in row]
            if all(c in hdr for c in can):
                idx = {}
                for c in list(bat_buoc) + list(tuy_chon):
                    kc = k(c)
                    if kc in hdr: idx[c] = hdr.index(kc)
                data = []
                for r in it:
                    if r is None or all(x is None or s(x) == '' for x in r): continue
                    data.append({c: (r[j] if j < len(r) else None) for c, j in idx.items()})
                wb.close()
                return data, ws.title
    wb.close()
    raise Loi(f'File "{os.path.basename(path)}" không có đủ cột: {", ".join(bat_buoc)}')

def tim_file(thu_muc, mau, bat_buoc=True, ten=''):
    fs = []
    for f in sorted(glob.glob(os.path.join(thu_muc, '*.xlsx'))):
        b = os.path.basename(f)
        if b.startswith('~$') or 'IMPORT_BHXK' in b.upper() or b == FILE_KQ or b == FILE_DM: continue
        if re.search(mau, b, re.I): fs.append(f)
    if not fs and bat_buoc:
        raise Loi(f'Không thấy file {ten} trong thư mục "{thu_muc}" (tên file phải chứa "{mau}").')
    return fs

def tim_danh_muc(thu_muc):
    d = os.path.abspath(thu_muc)
    for _ in range(4):
        p = os.path.join(d, FILE_DM)
        if os.path.exists(p): return p
        d2 = os.path.dirname(d)
        if d2 == d: break
        d = d2
    raise Loi(f'Không thấy {FILE_DM} ở thư mục kỳ hoặc các thư mục cha.')

# ============================== danh mục ==============================
def vat_theo_ngay(r, ngay):
    # Hết giảm 2% từ 01/01/2027: danh mục còn ghi 8% thì tính 10%.
    return 0.1 if r == 0.08 and ngay and ngay >= datetime.date(2027, 1, 1) else r

class DanhMuc:
    def __init__(self, path):
        self.path = path
        hh, _ = doc_bang(path, ['Mã KAS', 'Tên hàng', 'Mã thống kê', 'Mã kho', 'TK giá vốn', 'TK kho'],
                         ['VAT', 'Mã MISA', 'ĐVT MISA', 'Loại THCP', 'Master', 'Mã THCP gán sẵn',
                          'Vé buffet tráng miệng', 'Mã khoản mục KM', 'Type'], sheet='HangHoa')
        self.hh = {}
        for r in hh:
            m = s(r['Mã KAS'])
            if not m or m in self.hh: continue
            v = r.get('VAT')
            if isinstance(v, str):
                v = so(v.replace('%', '')); v = v / 100 if v and v > 1 else v
            self.hh[m] = dict(ten=t(r['Tên hàng']), mtk=s(r['Mã thống kê']), kho=s(r['Mã kho']),
                              tkgv=s(r['TK giá vốn']), tkkho=s(r['TK kho']),
                              vat=(None if v in (None, '') else float(v)),
                              misa=s(r.get('Mã MISA')), dvt=s(r.get('ĐVT MISA')),
                              loai=s(r.get('Loại THCP')), master=s(r.get('Master')),
                              gansan=s(r.get('Mã THCP gán sẵn')), ve=bool(s(r.get('Vé buffet tráng miệng'))),
                              kmkm=s(r.get('Mã khoản mục KM')), type=s(r.get('Type')))
        pos, _ = doc_bang(path, ['Mã POS', 'Đơn vị', 'TK doanh thu', 'TK chiết khấu', 'Mã khách hàng',
                                 'Tên khách hàng'], sheet='POS')
        self.pos = {s(r['Mã POS']).upper(): {c: t(r[c]) for c in r} for r in pos if s(r['Mã POS'])}
        km, _ = doc_bang(path, ['Ghi chú thẻ', 'Mã khoản mục CP'], sheet='KhuyenMai')
        self.km = {k(r['Ghi chú thẻ']): s(r['Mã khoản mục CP']) for r in km if s(r['Ghi chú thẻ'])}
        try:
            tk, _ = doc_bang(path, ['Mã số thuế', 'Tên dùng trên MISA'], sheet='TenKH_MISA')
            self.ten_kh = {s(r['Mã số thuế']): t(r['Tên dùng trên MISA']) for r in tk if s(r['Mã số thuế'])}
        except (Loi, KeyError):
            self.ten_kh = {}
        cd, _ = doc_bang(path, ['Tham số', 'Giá trị'], sheet='CaiDat')
        c = {k(r['Tham số']): r['Giá trị'] for r in cd}
        def g(name, default):
            v = c.get(k(name)); return default if v is None or s(v) == '' else v
        vat = g('VAT mặc định', 0.08)
        self.vat_md = float(so(str(vat).replace('%', ''))) / (100 if '%' in str(vat) or so(vat) > 1 else 1)
        self.bo_ma = [x.strip() for x in s(g('Bỏ dòng: mã bắt đầu bằng', 'N0')).split(';') if x.strip()]
        self.bo_ten_dau = [k(x) for x in s(g('Bỏ dòng: tên bắt đầu bằng', 'NỒI')).split(';') if x.strip()]
        self.bo_ten_chua = [k(x) for x in s(g('Bỏ dòng: tên có chứa', 'CHỌN THÊM')).split(';') if x.strip()]
        self.type_kw = [k(x) for x in s(g('Type COMBO, BUFFET khi tên THCP chứa', 'COMBO; BUFFET; VÉ; SET')).split(';') if x.strip()]
        self.tien_to = s(g('Tiền tố PXK', 'PXK'))
        self.so_chu_so = int(so(g('Số chữ số PXK', 7)))
        self.duoi_xk = s(g('Đuôi số chứng từ XK', '.1'))
        self.tk_thue = s(g('TK thuế GTGT', '33311'))
        self.tk_no = s(g('TK Tiền/Chi phí/Nợ', '131'))
        self.hinh_thuc = s(g('Hình thức bán hàng', 'Bán hàng hóa trong nước'))
        self.pttt = s(g('Phương thức thanh toán', 'Chưa thu tiền'))
        # 1.9: bill bán ăn sáng nhận theo cột Kênh bán của KAS
        self.kenh_an_sang = [' '.join(k(x).split()) for x in s(g('Kênh bán ăn sáng', 'KHU ĂN SÁNG;ĂN SÁNG')).split(';') if x.strip()]
        self.loai_xk = s(g('Loại xuất kho', 'Xuất kho bán hàng'))
        self.lech_toi_da = so(g('Lệch HĐ tối đa tự chỉnh (đ)', 100))
        self.dai_ten = int(so(g('Độ dài tối đa tên khách hàng', 128)))
        # bảng phụ cho quy tắc THCP (khoá = mã sau khi đổi sang mã MISA)
        self.ma_tp = {m: v['misa'] for m, v in self.hh.items() if v['misa']}
        self.loai, self.ten_cha, self.master, self.gansan, self.ve, self.loai_goc = {}, {}, {}, {}, set(), {}
        for m, v in self.hh.items():
            tp = v['misa'] or m
            if v['loai'] and tp not in self.loai:
                self.loai[tp] = nhom_loai(v['loai']); self.ten_cha[tp] = v['ten']; self.master[tp] = v['master']
                self.loai_goc[tp] = v['loai']
            if v['gansan'] and tp not in self.gansan: self.gansan[tp] = v['gansan']
            if v['ve']: self.ve.add(tp)
        # Type ghi đè (cột Type ở HangHoa): vd COMBO RAU, COMBO NẤM là món lẻ -> ALACARTE
        self.type_ep, self.loi_dm = {}, []
        for m, v in self.hh.items():
            if v['loai'] and k(v['loai']) not in ('thcp', 'thcp_a', 'riêng', 'rieng') and nhom_loai(v['loai']) != 'VE':
                self.loi_dm.append(('Loại THCP không hợp lệ', m, v['ten'],
                                    f"'{v['loai']}' - chỉ dùng THCP / THCP_A / Vé Buffet / Riêng (xem sheet HuongDan); "
                                    f"đang coi như Riêng"))
            ty = k(v.get('type'))
            if not ty: continue
            if not (ty.startswith('ala') or ty.replace(' ', '') in ('combo,buffet', 'combo', 'buffet')):
                self.loi_dm.append(('Type không hợp lệ', m, v['ten'],
                                    f"'{v.get('type')}' - chỉ dùng ALACARTE hoặc COMBO, BUFFET; đang coi là COMBO, BUFFET"))
            ty = 'ALACARTE' if ty.startswith('ala') else 'COMBO, BUFFET'
            self.type_ep.setdefault(v['misa'] or m, ty)
        # Sheet Combo: mã cha (combo, mã KM / quà tặng) & món con -> gán THCP cho món con 0đ.
        # Combo có >= 2 món con, Mã thống kê COMBO/BUFFET mà chưa khai Loại THCP thì tự coi là THCP
        # (nhóm Buffet/Combo) và báo ở CanXuLy để bổ sung HangHoa.
        ct = defaultdict(OrderedDict)
        self.co_sheet_combo = True
        try:
            data, _ = doc_bang(path, ['Mã cha', 'Mã con'], ['Số lượng'], sheet='Combo')
        except (Loi, KeyError):
            data, self.co_sheet_combo = [], False
        for r in data:
            cha, con = s(r['Mã cha']), s(r['Mã con'])
            if cha and con and cha != con: ct[cha][con] = ct[cha].get(con, 0) + (so(r.get('Số lượng')) or 1)
        self.cau_truc, self.tu_them = dict(ct), []
        for cha, ds in self.cau_truc.items():
            it = self.hh.get(cha)
            if not it or len(ds) < 2: continue
            tp = it['misa'] or cha
            if tp in self.loai or k(it['mtk']) not in ('combo', 'buffet'): continue
            self.loai[tp], self.ten_cha[tp], self.master[tp], self.loai_goc[tp] = 'THCP', it['ten'], '', 'THCP'
            self.tu_them.append((cha, it['ten']))

def nhom_loai(t):
    t = k(t)
    if t == 'thcp': return 'THCP'
    if t == 'thcp_a': return 'THCP_A'
    if t.startswith('v') and t.endswith('buffet'): return 'VE'
    return 'KHAC'

# ============================== xử lý ==============================
class Ky:
    def __init__(self, thu_muc, dm, canh_bao):
        self.dir, self.dm, self.cb = thu_muc, dm, canh_bao
        self.dieu_chinh = []        # (loại, bill, bill gốc, mã, tên, cột, trước, sau, ghi chú)
        self.files = {}

    def bao(self, loai, bill='', ma='', ten='', chi_tiet='', muc=2):
        self.cb.append(dict(muc=muc, loai=loai, bill=bill, ma=ma, ten=ten, chi_tiet=chi_tiet))

    # ---------- 1. KAS ----------
    def doc_kas(self):
        cols = ['STT', 'Ngày', 'Mã hóa đơn', 'Mã hàng', 'Tên hàng', 'Đơn vị tính', 'Số lượng', 'Đơn giá',
                'Tiền hàng', 'Giảm giá', 'Thuế']
        fs = tim_file(self.dir, r'SalesSummary', ten='KAS (SalesSummaryByInvoiceReport)')
        self.files['KAS'] = fs
        seen, lines, n_bo, bo_tien = set(), [], 0, []
        for f in fs:
            data, _ = doc_bang(f, cols, ['Phụ thu', 'Tiền thanh toán', 'Ghi chú', 'Kênh bán'])
            for r in data:
                if not isinstance(r['STT'], (int, float)) and not re.fullmatch(r'\d+', s(r['STT'])): continue
                bill = s(r['Mã hóa đơn']).upper()
                if not bill: continue
                ln = dict(stt=so(r['STT']), ngay=ngay(r['Ngày']), bill=bill, bill_goc=bill, ma=s(r['Mã hàng']),
                          ten=t(r['Tên hàng']), dvt=t(r['Đơn vị tính']), sl=so(r['Số lượng']), dg=so(r['Đơn giá']),
                          tien=so(r['Tiền hàng']), giam=so(r['Giảm giá']), thue=so(r['Thuế']),
                          phuthu=so(r.get('Phụ thu')), ghichu=s(r.get('Ghi chú')), kenh=t(r.get('Kênh bán')))
                sig = (bill, ln['stt'], ln['ma'], ln['sl'], ln['tien'], ln['giam'], ln['thue'])
                if sig in seen: continue
                seen.add(sig)
                if ln['ngay'] is None:
                    self.bao('Ngày KAS không đọc được', bill, ln['ma'], ln['ten'], s(r['Ngày']), 1)
                if self.bo_dong(ln):
                    n_bo += 1
                    if ln['tien'] or ln['giam'] or ln['thue']: bo_tien.append(ln)
                    continue
                lines.append(ln)
        if not lines: raise Loi('File KAS không có dòng chi tiết nào.')
        for ln in bo_tien:
            self.bao('Dòng bị bỏ (NỒI / CHỌN THÊM) nhưng có tiền', ln['bill'], ln['ma'], ln['ten'],
                     f"Tiền hàng {ln['tien']:,} - Giảm {ln['giam']:,} - Thuế {ln['thue']:,}: kiểm tra lại", 1)
        self.n_bo = n_bo
        self.lines = lines
        # thứ tự POS & bill như trong KAS
        self.thu_tu_pos = list(OrderedDict.fromkeys(ln['bill'][:2] for ln in lines))
        self.thu_tu_bill = {b: i for i, b in enumerate(OrderedDict.fromkeys(ln['bill'] for ln in lines))}

    def bo_dong(self, ln):
        dm = self.dm
        if any(ln['ma'].upper().startswith(p.upper()) for p in dm.bo_ma): return True
        t = k(ln['ten'])
        if any(t.startswith(p) for p in dm.bo_ten_dau): return True
        if any(p in t for p in dm.bo_ten_chua): return True
        return False

    # ---------- 2. Hóa đơn ----------
    def doc_hoa_don(self):
        cols = ['Mẫu số', 'Ký hiệu', 'Số HĐ', 'Ngày HĐ', 'T.T.Khác', 'Thành tiền doanh thu', 'Tiền Giảm/C.Khấu', 'Tiền VAT']
        fs = tim_file(self.dir, r'^(?!.*SalesSummary).*(Invoice|HoaDon|Hoa ?don)', ten='hóa đơn (Invoice)')
        self.files['HĐĐT'] = fs
        inv, seen = [], set()
        for f in fs:
            data, _ = doc_bang(f, cols, ['Công Ty/Tổ chức', 'Mã số thuế', 'Người mua', 'TÌNH TRẠNG', 'TỔNG', 'OID',
                                         'TT/ĐC', 'Ghi Chú'])
            for r in data:
                key = (s(r['Ký hiệu']), s(r['Số HĐ']))
                if key in seen or not key[1]: continue
                seen.add(key)
                tt = k(r.get('TÌNH TRẠNG'))
                if any(x in tt for x in ('hủy', 'huỷ', 'bị thay thế', 'xóa', 'xoá')): continue
                bills = [b.upper() for b in re.findall(r'(?<![A-Za-z0-9])P\d{7}(?!\d)', s(r['T.T.Khác']))]
                h = dict(mau=so(r['Mẫu số']), kh=s(r['Ký hiệu']), so=so(r['Số HĐ']), ngay=ngay(r['Ngày HĐ']),
                         bills=bills, S=so(r['Thành tiền doanh thu']), T=so(r['Tiền Giảm/C.Khấu']), Z=so(r['Tiền VAT']),
                         cty=t(r.get('Công Ty/Tổ chức')), mst=s(r.get('Mã số thuế')), nguoi_mua=t(r.get('Người mua')),
                         tinh_trang=s(r.get('TÌNH TRẠNG')), ttdc=s(r.get('TT/ĐC')),
                         # cột Q "Ghi Chú": user ghi các bill gộp chung HĐ (cách nhau khoảng trắng / dấu phẩy...)
                         bills_gc=[b.upper() for b in re.findall(r'(?<![A-Za-z0-9])P\d{7}(?!\d)', s(r.get('Ghi Chú')))])
                if not bills:
                    self.bao('HĐ không ghi mã bill (T.T.Khác)', '', '', '', f"HĐ {h['kh']}-{h['so']}", 2)
                    continue
                inv.append(h)
        self.hd = {}
        for h in inv:
            b0 = h['bills'][0]
            if b0 in self.hd:
                old = self.hd[b0]
                self.bao('Bill có nhiều hóa đơn', b0, '', '',
                         f"{old['kh']}-{old['so']} và {h['kh']}-{h['so']}: dùng HĐ số sau, kiểm tra lại", 1)
            self.hd[b0] = h
        self.hd_list = inv

    # ---------- 3. Gộp bill (1 HĐ cho nhiều bill) ----------
    def gop_bill(self):
        tien = defaultdict(int); giam = defaultdict(int); ngay_b = {}
        for ln in self.lines:
            tien[ln['bill']] += ln['tien']; giam[ln['bill']] += ln['giam']
            ngay_b.setdefault(ln['bill'], ln['ngay'])
        bills = list(self.thu_tu_bill)
        co_hd = {b for b in self.hd}
        # (a) bill gộp do user chỉ định: T.T.Khác ghi nhiều bill, hoặc cột Q "Ghi Chú" của Invoice
        map_to, nguon = {}, {}
        for b, h in self.hd.items():
            hd_txt = f"HĐ {h['kh']}-{h['so']}"
            ds = [(x, 'T.T.Khác') for x in h['bills'][1:]] + [(x, 'Ghi Chú') for x in h.get('bills_gc', [])]
            for b2, src in ds:
                if b2 == b or map_to.get(b2) == b: continue
                if b2 not in tien:
                    if src == 'Ghi Chú':
                        self.bao('Bill gộp không có trong KAS', b, '', '',
                                 f"{hd_txt}: cột Ghi Chú ghi {b2} nhưng file KAS không có bill này "
                                 f"(bill ngày khác? thêm file KAS của ngày đó) - chưa gộp", 1)
                elif b2 in co_hd:
                    if src == 'Ghi Chú':
                        o = self.hd[b2]
                        self.bao('Bill gộp đã có HĐ riêng', b, '', '',
                                 f"{hd_txt}: cột Ghi Chú ghi {b2} nhưng {b2} đã có HĐ {o['kh']}-{o['so']} "
                                 f"- chưa gộp, kiểm tra lại", 1)
                elif b2 in map_to:
                    o = self.hd[map_to[b2]]
                    self.bao('Bill gộp ghi ở 2 HĐ', b, '', '',
                             f"{hd_txt} và HĐ {o['kh']}-{o['so']} cùng ghi {b2} - đang gộp vào {map_to[b2]}, "
                             f"kiểm tra lại", 1)
                else:
                    map_to[b2] = b; nguon[b2] = f'theo cột {src} của HĐ'
        # (b) tự dò theo số tiền: HĐ có S lớn hơn bill của nó = tổng 1-3 bill chưa có HĐ cùng POS
        con = [b for b in bills if b not in co_hd and b not in map_to and tien[b]]
        for b, h in self.hd.items():
            if b not in tien: continue
            if any(y == b for x, y in map_to.items() if x in nguon): continue   # user đã chỉ định
            gap = h['S'] - tien[b] - sum(tien[x] for x, y in map_to.items() if y == b)
            if gap <= 0: continue
            ung = [x for x in con if x[:2] == b[:2] and x not in map_to]
            khop = []
            for n in (1, 2, 3):
                for combo in itertools.combinations(ung, n):
                    if sum(tien[x] for x in combo) == gap:
                        khop.append(combo)
                if khop: break
            if len(khop) == 1:
                for x in khop[0]: map_to[x] = b
            elif not khop:
                goi_y = ', '.join(f'{x} ({tien[x]:,}đ)' for x in ung[:5])
                self.bao('HĐ lớn hơn bill', b, '', '',
                         f"HĐ {h['kh']}-{h['so']}: tiền hàng HĐ lớn hơn KAS {gap:,}đ" +
                         (f'. Bill chưa có HĐ cùng POS: {goi_y}' if goi_y else '') +
                         ' - nếu xuất chung HĐ: ghi các bill vào cột Ghi Chú (Q) của Invoice rồi chạy lại; '
                         'HĐ chỉ lấy một phần món thì sửa file KAS', 1)
            elif len(khop) > 1:
                self.bao('Gộp bill: nhiều cách ghép', b, '', '',
                         f"HĐ {h['kh']}-{h['so']} lớn hơn bill {gap:,}đ; có thể là: " +
                         ' | '.join('+'.join(c) for c in khop[:5]) +
                         ' - chưa tự gộp; ghi đúng các bill vào cột Ghi Chú (Q) của Invoice rồi chạy lại', 1)
        for x, b in map_to.items():
            nb = ngay_b.get(b)
            for ln in self.lines:
                if ln['bill'] == x:
                    ln['bill'] = b
                    if nb: ln['ngay'] = nb
            h = self.hd[b]
            self.dieu_chinh.append(('Gộp bill', b, x, '', '', 'Mã bill', x, b,
                                    f"HĐ {h['kh']}-{h['so']} xuất chung cho {b} và {x} "
                                    f"(tiền hàng {tien[x]:,}đ) - chuyển dòng của {x} sang {b} "
                                    f"({nguon.get(x, 'tự dò theo số tiền')})"))
        # bill gộp theo chỉ định của user mà tiền hàng không khớp HĐ -> báo (HĐ chỉ lấy một phần món?)
        for b in sorted({b for x, b in map_to.items() if x in nguon}):
            h = self.hd[b]
            xs = [x for x, y in map_to.items() if y == b]
            kas = tien[b] + sum(tien[x] for x in xs)
            if kas != h['S']:
                self.bao('Bill gộp lệch tiền hàng với HĐ', b, '', '',
                         f"HĐ {h['kh']}-{h['so']} tiền hàng {h['S']:,}đ, KAS {', '.join([b] + xs)} cộng lại "
                         f"{kas:,}đ (lệch {h['S'] - kas:+,}đ). HĐ chỉ lấy một phần món? Sửa file KAS rồi chạy lại", 1)
        self.gop = map_to

    # ---------- 3b. Nhắc bổ sung Diễn giải (user tự gõ vào cột Diễn giải của ImportBH_GOC) ----------
    def nhac_dien_giai(self):
        """Chỉ cảnh báo trong KetQua, không ghi vào file import."""
        co_bill = {ln['bill'] for ln in self.lines}
        phu = defaultdict(list)
        for x, b in self.gop.items(): phu[b].append(x)
        ds = set()
        an_sang = self.bill_an_sang()
        for b, xs in phu.items():
            h = self.hd[b]
            self.bao('Bổ sung Diễn giải (bill gộp)', b, '', '',
                     f"HĐ {h['kh']}-{h['so']} xuất chung cho {b} và {', '.join(xs)}. "
                     f"Gợi ý: Bán hàng{' ăn sáng' if b in an_sang else ''} theo bill: {', '.join([b] + xs)}", 2)
            ds.add(b)
        for b, h in self.hd.items():
            tt = h.get('ttdc', '')
            if not tt or b not in co_bill: continue
            m = re.search(r'THAY\s*TH[EẾ]\s*H[ĐD]\s*(\d+)\s*-\s*([A-Z0-9]+)\s*NG[AÀ]Y\s*(\d{1,2})/(\d{1,2})/(\d{4})',
                          tt, re.I)
            if m:
                so_cu, kh_cu, dd, mm, yy = m.groups()
                goi_y = (f"Hoá đơn {h['so']} Thay thế cho hóa đơn Mẫu số {h['mau']} ký hiệu {kh_cu.upper()} "
                         f"số {so_cu} ngày {int(dd):02d} tháng {int(mm):02d} năm {yy}")
                self.bao('Bổ sung Diễn giải (HĐ thay thế)', b, '', '',
                         f"HĐ {h['kh']}-{h['so']}: {tt}. Gợi ý: {goi_y}. "
                         f"Nếu HĐ {so_cu} cũng là HĐ thay thế thì ghi thêm lần thay thế trước", 2)
            else:
                self.bao('Bổ sung Diễn giải (HĐ thay thế / điều chỉnh)', b, '', '',
                         f"HĐ {h['kh']}-{h['so']}: {tt}", 2)
            ds.add(b)
        self.n_dien_giai = len(ds)
        self.can_dien_giai = ds

    def bill_an_sang(self):
        """Bill (sau gộp HĐ) có dòng Kênh bán = kênh ăn sáng (CaiDat 'Kênh bán ăn sáng', mặc định KHU ĂN SÁNG; ĂN SÁNG)."""
        ds = set(self.dm.kenh_an_sang)
        return {ln['bill'] for ln in self.lines if ' '.join(k(ln.get('kenh')).split()) in ds}

    # ---------- 4. Gán mã / THCP (theo macro TaoCotTHCP + ưu tiên mã Master) ----------
    def cau_truc_cha(self, kb):
        """Món cha theo từng bill. kb = 'bill_goc' (từ 1.5: theo bill KAS gốc, làm trước khi gộp)
        hoặc 'bill' (cách cũ <= 1.4: theo bill sau khi gộp HĐ) - chỉ dùng để so sánh."""
        dm = self.dm
        ds_cha, cha_trong_bill = defaultdict(list), defaultdict(set)
        tien_cha = defaultdict(int)          # (bill, mã cha) -> thành tiền sau giảm giá
        for ln in self.lines:
            tp, b = ln['matp'], ln[kb]
            if tp in dm.loai:
                cha_trong_bill[b].add(tp)
                tien_cha[(b, tp)] += ln['tien'] - ln['giam']
                nhom = {'THCP': 'BF', 'THCP_A': 'BF', 'VE': 'VE'}.get(dm.loai[tp])
                if nhom and tp not in ds_cha[(b, nhom)]: ds_cha[(b, nhom)].append(tp)
        # Mỗi nhóm (buffet/combo; vé tráng miệng) chọn 1 món cha cho món 0đ ("gần Master"):
        #   1) có thành tiền sau giảm giá > 0 (Mua 3 tặng 1 / Mua 1 tặng 1 giảm 100% = 0đ xếp sau)
        #   2) người lớn trước trẻ em (THCP_A)  3) mã Master trước biến thể  4) đứng trước trong KAS
        cha_dau, nhieu_cha = {}, set()
        for key, ds in ds_cha.items():
            b = key[0]
            hang = lambda x: (tien_cha[(b, x)] <= 0, dm.loai[x] == 'THCP_A', (dm.master.get(x) or x) != x)
            chon = sorted(ds, key=lambda x: (hang(x), ds.index(x)))
            cha_dau[key] = chon[0]
            if len(chon) > 1 and hang(chon[0]) == hang(chon[1]): nhieu_cha.add(key)
        return cha_dau, nhieu_cha, cha_trong_bill, tien_cha

    def chon_thcp(self, ln, kho, b, ct):
        """Đối tượng THCP của 1 dòng trong bill b. Trả về (mã THCP, ghi chú kiểm tra)."""
        dm = self.dm
        cha_dau, nhieu_cha, cha_trong_bill, _ = ct
        tp, cb = ln['matp'], []
        gs = dm.gansan.get(tp, '')
        if kho == '156': t = ''
        elif ln.get('thcp_ct') and ln['dg'] == 0: t = ln['thcp_ct']   # từ 1.7: món con 0đ theo sheet Combo
        elif tp in dm.loai: t = tp
        elif ln['dg'] != 0: t = tp
        elif tp in dm.ve:
            if (b, 'VE') in cha_dau:
                t = cha_dau[(b, 'VE')]
                if (b, 'VE') in nhieu_cha: cb.append('Bill có nhiều Vé Buffet ngang hàng - lấy mã đứng trước')
            elif gs and gs in cha_trong_bill[b]:
                t = gs                                    # vd SET PANNA COTTA có trong bill
            else:
                t = gs or tp; cb.append('Món tráng miệng nhưng bill không có Vé Buffet')
        elif (b, 'BF') in cha_dau:
            t = cha_dau[(b, 'BF')]
            if (b, 'BF') in nhieu_cha: cb.append('Bill có nhiều Combo/Buffet ngang hàng - lấy mã đứng trước')
        elif gs: t = gs
        else: t = tp
        return t, cb

    # ---------- 4c. THCP theo cấu trúc combo (sheet Combo của DanhMuc) ----------
    def gan_cau_truc(self):
        """Món 0đ là món con của một mã cha có trong bill (theo sheet Combo) -> THCP = mã cha đó.
        Mỗi mã cha nhận tối đa SL cha x SL món con trong combo; bill có nhiều mã cha cùng chứa món đó
        (vd COMBO THANH XUÂN + mã KM 999901687 cùng có CÁ DIÊU HỒNG nửa con) thì chia SL:
        mã KM / quà tặng nhận trước, combo/buffet nhận sau; SL còn thừa đi theo cách cũ."""
        dm = self.dm
        self.n_ct, self.tach_ct = 0, []
        if not dm.cau_truc: return
        theo_bill = defaultdict(list)
        for ln in self.lines: theo_bill[ln['bill_goc']].append(ln)
        thay = {}                                   # id(dòng) -> các dòng sau khi tách
        for b, ls in theo_bill.items():
            sl_cha = OrderedDict()
            for ln in ls:
                if ln['ma'] in dm.cau_truc and ln['sl'] > 0:
                    sl_cha[ln['ma']] = sl_cha.get(ln['ma'], 0) + ln['sl']
            if not sl_cha: continue
            nhom_bf = lambda c: dm.loai.get(dm.ma_tp.get(c) or c) in ('THCP', 'THCP_A')
            thu_tu = sorted(sl_cha, key=lambda c: (nhom_bf(c), list(sl_cha).index(c)))
            con_lai = {(c, x): sl_cha[c] * n for c in thu_tu for x, n in dm.cau_truc[c].items()}
            for ln in ls:
                it = dm.hh.get(ln['ma']) or {}
                if (ln['dg'] != 0 or ln['ma'] in sl_cha or it.get('kho') == '156'
                        or ln['sl'] <= 0):
                    continue
                can, chia = ln['sl'], []
                for c in thu_tu:
                    q = min(can, con_lai.get((c, ln['ma']), 0))
                    if q <= 0: continue
                    chia.append((c, q)); con_lai[(c, ln['ma'])] -= q; can -= q
                    if can <= 0: break
                if not chia: continue
                if can > 0: chia.append((None, can))
                if len(chia) > 1 and (ln['tien'] or ln['giam'] or ln['thue']):
                    chia = chia[:1]                         # dòng có tiền: không tách, gán cả dòng
                ds_dong = []
                for c, q in chia:
                    x = dict(ln, sl=q) if len(chia) > 1 else ln
                    x['thcp_ct'] = (dm.ma_tp.get(c) or c) if c else ''
                    ds_dong.append(x)
                    if c: self.n_ct += 1
                if len(chia) > 1:
                    ds = ', '.join(f"{q} vào {dm.ma_tp.get(c) or c}" if c else f"{q} theo cách cũ" for c, q in chia)
                    self.tach_ct.append((b, ln['ma'], ln['ten'], ds))
                    for x in ds_dong: x['ghi_ct'] = f'Tách SL theo combo trong bill: {ds}'
                thay[id(ln)] = ds_dong
        self.lines = [x for ln in self.lines for x in thay.get(id(ln), [ln])]
        for b, ma, ten, ds in self.tach_ct:
            self.bao('Tách SL món con giữa các mã cha (sheet Combo)', b, ma, ten, ds, 3)

    def gan_ma(self):
        dm = self.dm
        ten_data = {}
        for ln in self.lines:
            ln['matp'] = dm.ma_tp.get(ln['ma']) or ln['ma']
            ten_data.setdefault(ln['matp'], ln['ten'])
        self.gan_cau_truc()
        # Từ 1.5: THCP làm theo bill KAS gốc TRƯỚC, gộp HĐ chỉ đổi mã bill (user chốt 26/11/2026)
        ct = self.cau_truc_cha('bill_goc')
        cha_dau, nhieu_cha, cha_trong_bill, tien_cha = ct
        thieu_ma = Counter()
        for ln in self.lines:
            cb = []
            it = dm.hh.get(ln['ma'])
            kho = mtk = ''
            if it:
                kho, mtk = it['kho'], it['mtk']
                if not mtk: cb.append('Chưa khai báo Mã thống kê')
            else:
                cb.append('Mã hàng chưa có trong HangHoa'); thieu_ma[(ln['ma'], ln['ten'])] += 1
            tp = ln['matp']
            t, cb2 = self.chon_thcp(ln, kho, ln['bill_goc'], ct)
            cb += cb2
            if ln.get('ghi_ct'): cb.append(ln['ghi_ct'])
            ln.update(kho=kho, mtk=mtk, thcp=t, ten_thcp=self.ten_ma(t, ten_data),
                      master=(dm.master.get(t) or t) if t else '',
                      tkgv=(it or {}).get('tkgv', ''), tkkho=(it or {}).get('tkkho', ''),
                      ma_misa=tp, dvt_misa=((it or {}).get('dvt') or ln['dvt']),
                      kiem_tra='; '.join(cb))
            ln['type'] = self.loai_type(ln['ten_thcp'], t)
            if (it or {}).get('dvt') and k(it['dvt']) != k(ln['dvt']):
                ln['kiem_tra'] = '; '.join(x for x in [ln['kiem_tra'], f"ĐVT KAS '{ln['dvt']}' -> MISA '{it['dvt']}'"] if x)
        for (m, t), n in thieu_ma.items():
            self.bao('Mã hàng chưa có trong danh mục', '', m, t, f'{n} dòng - thêm vào sheet HangHoa', 1)
        self.so_sanh_cach_cu(ten_data)
        self.n_canh_bao_thcp = sum(1 for ln in self.lines if ln['kiem_tra'])
        self.lap_check_thcp(cha_dau, nhieu_cha, tien_cha, ten_data)

    def ten_ma(self, t, ten_data):
        if not t: return ''
        return ten_data.get(t) or self.dm.ten_cha.get(t) or (self.dm.hh.get(t) or {}).get('ten', '')

    def loai_type(self, ten_t, ma_t=''):
        if ma_t and ma_t in self.dm.type_ep: return self.dm.type_ep[ma_t]
        return 'COMBO, BUFFET' if any(w in k(ten_t) for w in self.dm.type_kw) else 'ALACARTE'

    # ---------- 4a. Bill gộp: so THCP mới (theo bill gốc) với cách cũ (theo bill sau gộp, bản <= 1.4) ----------
    def so_sanh_cach_cu(self, ten_data):
        self.thcp_gop = []
        dich = set(self.gop.values()) if getattr(self, 'gop', None) else set()
        if not dich: return
        ct_cu = self.cau_truc_cha('bill')
        theo_bill = defaultdict(list)
        for ln in self.lines:
            if ln['bill'] not in dich: continue
            t_cu, _ = self.chon_thcp(ln, ln['kho'], ln['bill'], ct_cu)
            if t_cu == ln['thcp']: continue
            ten_cu = self.ten_ma(t_cu, ten_data)
            self.thcp_gop.append([ln['bill'], ln['bill_goc'], ln['ma_misa'], ln['ten'], ln['sl'],
                                  ln['thcp'], ln['ten_thcp'], ln['type'], t_cu, ten_cu, self.loai_type(ten_cu, t_cu)])
            ln['kiem_tra'] = '; '.join(x for x in [ln['kiem_tra'],
                                       f"Bill gộp: THCP theo bill gốc {ln['bill_goc']} (bản cũ <= 1.4 ra {t_cu})"] if x)
            theo_bill[ln['bill']].append(f"{ln['ten']} ({ln['bill_goc']}): {ln['thcp']} - cũ {t_cu}")
        for b, ds in theo_bill.items():
            self.bao('Bill gộp: THCP khác bản cũ (xem sheet BillGop_THCP)', b, '', '',
                     f'{len(ds)} dòng THCP tính theo bill gốc trước khi gộp: ' + '; '.join(ds), 2)

    # ---------- 4b. CheckTHCP: món cha theo từng bill (giống sheet CHECKTHCP làm tay) ----------
    def lap_check_thcp(self, cha_dau, nhieu_cha, tien_cha, ten_data):
        dm = self.dm
        def nhom(tp):
            g = dm.loai.get(tp)
            return {'THCP': 'Buffet/Combo', 'THCP_A': 'Buffet trẻ em', 'VE': 'Vé Buffet'}.get(g) or dm.loai_goc.get(tp) or 'Khác'
        cha = OrderedDict()                 # (nhóm, bill, mã) -> [kênh, tên, SL, có dòng đơn giá > 0]
        gan = Counter()                     # (bill, mã THCP) -> số dòng 0đ gán vào
        for ln in self.lines:
            tp, b = ln['matp'], ln['bill_goc']
            if tp in dm.loai:
                x = cha.setdefault((nhom(tp), b, tp), [ln.get('kenh', ''), ln['ten'], 0, False])
                x[2] += ln['sl']
                if ln['dg'] > 0: x[3] = True
            if ln['dg'] == 0 and ln['thcp'] and ln['thcp'] != tp: gan[(b, ln['thcp'])] += 1
        # chỉ đếm món cha khách mua (đơn giá > 0); dòng món cha 0đ nằm trong combo khác không tính
        dem = Counter((g, b) for (g, b, _), v in cha.items() if v[3])
        thu_tu = {'Buffet/Combo': 0, 'Buffet trẻ em': 1, 'Vé Buffet': 2}
        rows, can_xem = [], set()
        for (g, b, tp), (kenh, ten, sl, mua) in sorted(cha.items(), key=lambda kv: (thu_tu.get(kv[0][0], 3), kv[0][0], kv[0][1], kv[1][1])):
            n = dem[(g, b)]
            ghi_chu, muc = '', 0
            if n > 1:
                key = (b, 'BF') if g == 'Buffet/Combo' else ((b, 'VE') if g == 'Vé Buffet' else None)
                chon = cha_dau.get(key) if key else None
                if key in nhieu_cha:
                    muc = 2
                    ghi_chu = (f'{n} món cha có tiền ngang hàng - món 0đ đang gán hết vào {chon} '
                               f'{ten_data.get(chon, "")}: KIỂM TRA, chia tay nếu cần')
                    can_xem.add(b)
                elif chon:
                    muc = 1
                    ghi_chu = f'Món 0đ gán vào {chon} {ten_data.get(chon, "")} (có tiền / mã Master)'
                else:
                    muc = 1
                    ghi_chu = f'{n} món cha cùng nhóm'
            rows.append([g, b, kenh, tp, ten, sl, tien_cha[(b, tp)], gan[(b, tp)], n, ghi_chu, muc])
        for b in can_xem:
            ds = [r for r in rows if r[1] == b and r[0] == 'Buffet/Combo' and r[6] > 0]
            self.bao('Bill có nhiều combo/buffet có tiền', b, '', '',
                     ' + '.join(f'{r[3]} {r[4]} ({r[6]:,}đ)' for r in ds) +
                     f' - món 0đ đang gán hết vào {cha_dau[(b, "BF")]}; xem sheet CheckTHCP, chia tay nếu cần', 2)
        self.check_thcp = rows
        self.n_bill_lap = len({(r[0], r[1]) for r in rows if r[8] > 1})
        self.n_bill_can_xem = len(can_xem)

    # ---------- 5. VAT, khoản mục, khách hàng ----------
    def gan_hd(self):
        dm = self.dm
        # VAT
        for ln in self.lines:
            it = dm.hh.get(ln['ma']) or {}
            r_dm = vat_theo_ngay(it.get('vat') if it.get('vat') is not None else dm.vat_md, ln['ngay'])
            r = r_dm
            base = ln['tien'] - ln['giam']
            if ln['dg'] > 0 and base > 0:
                tol = max(2, base * 0.0005)
                if abs(ln['thue'] - base * r_dm) > tol:
                    khac = [x for x in (0.1, 0.08, 0.05, 0.0) if abs(ln['thue'] - base * x) <= tol]
                    if khac:
                        r = khac[0]
                        self.bao('VAT khác danh mục', ln['bill'], ln['ma'], ln['ten'],
                                 f'Danh mục {r_dm:.0%} nhưng KAS tính {r:.0%} - dùng {r:.0%}; sửa cột VAT ở HangHoa', 2)
                    else:
                        self.bao('Thuế KAS không khớp mức VAT nào', ln['bill'], ln['ma'], ln['ten'],
                                 f"Tiền {base:,} - thuế {ln['thue']:,}; dùng {r_dm:.0%}", 2)
            ln['vat'] = r
        # Khoản mục chi phí theo GiftCardUse
        fs = tim_file(self.dir, r'GiftCard', bat_buoc=False)
        self.files['GiftCardUse'] = fs
        gift = defaultdict(list)
        da_doc = set()
        for f in fs:
            data, _ = doc_bang(f, ['Ký hiệu'], ['Ghi chú', 'Ghi chú thẻ', 'Mã khoản mục', 'Mã khoản mục CP', 'Column1', 'Mã KM',
                                                'Số tiền', 'Mã thẻ', 'Số chứng từ'])
            for r in data:
                b = s(r['Ký hiệu']).upper()
                if not re.fullmatch(r'P\d{7}', b): continue
                ma_km = s(r.get('Mã khoản mục') or r.get('Mã khoản mục CP') or r.get('Mã KM') or r.get('Column1'))
                note = s(r.get('Ghi chú')) or s(r.get('Ghi chú thẻ'))
                if not ma_km:
                    ma_km = dm.km.get(k(note)) or dm.km.get(k(r.get('Ghi chú thẻ'))) or ''
                tien = so(r.get('Số tiền'))
                # file GiftCardUse cộng dồn có thể lặp nguyên dòng (cùng thẻ, cùng chứng từ) -> chỉ lấy 1 lần
                khoa = (b, s(r.get('Mã thẻ')), s(r.get('Số chứng từ')), k(note), tien)
                if s(r.get('Mã thẻ')) and khoa in da_doc: continue
                da_doc.add(khoa)
                gift[b].append((ma_km, note, tien))
        thieu_km = set()
        nhieu_ctkm = OrderedDict()      # bill gốc -> (danh sách thẻ, các dòng giảm giá) - tách khoản mục theo dòng (1.6)
        for ln in self.lines:
            ln['km'] = ''
            if ln['dg'] > 0 and ln['giam'] > 0:
                ds = gift.get(ln['bill_goc']) or gift.get(ln['bill']) or []
                codes = list(OrderedDict.fromkeys(c for c, _, _ in ds if c))
                if codes:
                    ln['km'] = codes[0]
                    if len(codes) > 1:
                        nhieu_ctkm.setdefault(ln['bill_goc'], (ds, []))[1].append(ln)
                elif ln['bill_goc'] not in thieu_km:
                    thieu_km.add(ln['bill_goc'])
                    notes = '; '.join(sorted({n for _, n, _ in ds if n})) or 'không có trong GiftCardUse'
                    self.bao('Thiếu mã khoản mục (giảm giá)', ln['bill'], '', '',
                             f'Ghi chú thẻ: {notes}. Thêm ghi chú vào sheet KhuyenMai, hoặc thêm dòng GiftCardUse '
                             f'(Ký hiệu = bill, Ghi chú = "Chiết khấu hóa đơn")', 1)
        self.tach_km = []
        for b, (ds, L) in nhieu_ctkm.items():
            self.tach_khoan_muc(b, ds, L)
        # Khách hàng + thông tin HĐ theo bill
        self.kh = {}
        da_bao = set()
        for b in OrderedDict.fromkeys(ln['bill'] for ln in self.lines):
            pos = dm.pos.get(b[:2])
            if not pos:
                raise Loi(f'POS "{b[:2]}" của bill {b} chưa có trong sheet POS của danh mục.')
            h = self.hd.get(b)
            ten, mst = pos['Tên khách hàng'], ''
            if h and h['mst']:
                mst = h['mst']
                ten = dm.ten_kh.get(mst) or h['cty'] or h['nguoi_mua'] or ten
                if len(ten) > dm.dai_ten and mst not in dm.ten_kh and mst not in da_bao:
                    da_bao.add(mst)
                    self.bao('Tên khách hàng quá dài', b, '', '',
                             f'{len(ten)} ký tự (MST {mst}). Thêm tên rút gọn vào sheet TenKH_MISA nếu MISA báo lỗi', 2)
            self.kh[b] = dict(pos=pos, ten=ten, mst=mst, hd=h)

    # ---------- 5b. Bill có >= 2 CTKM (mã khoản mục khác nhau): tách khoản mục theo dòng (1.6) ----------
    # Bill 1 mã khoản mục: giữ như cũ. Bill >= 2 mã:
    #   B1. Món có cột "Mã khoản mục KM" (HangHoa) -> lấy mã đó.
    #   B2. Dòng còn lại -> thẻ còn lại; còn >= 2 thẻ thì ghép theo số tiền
    #       (Số tiền thẻ GiftCardUse = tổng giảm giá các dòng x (1 + VAT)); không ghép được -> thẻ đầu + mức 1.
    #   B3. Đối chiếu số tiền từng thẻ với tổng dòng đã gán -> lệch thì mức 2.
    def tach_khoan_muc(self, b, ds, L):
        dm = self.dm
        tong = OrderedDict()
        for c, _, tien in ds:
            if c: tong[c] = tong.get(c, 0) + (tien or 0)
        codes = list(tong); cu = codes[0]
        def tien_vat(ln, vat=True): return ln['giam'] * (1 + (ln['vat'] if vat else 0))
        cach = {}
        con = []
        for ln in L:
            m = (dm.hh.get(ln['ma']) or {}).get('kmkm')
            if m:
                ln['km'] = m; cach[id(ln)] = 'Cột Mã khoản mục KM'
                if m not in tong:
                    self.bao('Mã khoản mục KM không có trong thẻ của bill', ln['bill'], ln['ma'], ln['ten'],
                             f'Danh mục ghi {m}, thẻ của bill: {" / ".join(codes)} - dùng {m}. Xem lại cột Mã khoản mục KM '
                             f'(HangHoa) hoặc sheet KhuyenMai', 2)
            else:
                con.append(ln)
        loi = ''
        if con:
            n1 = Counter(ln['km'] for ln in L if id(ln) in cach)
            du = OrderedDict((c, tong[c] - sum(tien_vat(x) for x in L if id(x) in cach and x['km'] == c)) for c in codes)
            ung = [c for c in codes if du[c] > 3 * (1 + n1[c])]
            ghep = None
            if len(ung) == 1:
                ghep = {id(ln): ung[0] for ln in con}; cach_con = 'Thẻ còn lại của bill'
            elif len(ung) > 1:
                for vat in (True, False):
                    ghep = self.ghep_so_tien(con, [(c, du[c]) for c in ung], lambda x: tien_vat(x, vat))
                    if ghep: break
                cach_con = 'Ghép theo số tiền thẻ'
            if not ghep:
                dau = ung[0] if ung else cu
                ghep = {id(ln): dau for ln in con}; cach_con = f'KHÔNG TÁCH ĐƯỢC - dùng {dau}'
                loi = dau
            for ln in con:
                ln['km'] = ghep[id(ln)]; cach[id(ln)] = cach_con
        # B3. đối chiếu số tiền thẻ
        lech = []
        for c in codes:
            gan = [x for x in L if x['km'] == c]
            sv, s0 = sum(tien_vat(x) for x in gan), sum(tien_vat(x, False) for x in gan)
            tol = 3 * max(1, len(gan))
            if abs(sv - tong[c]) > tol and abs(s0 - tong[c]) > tol:
                lech.append(f'{c}: thẻ {tong[c]:,.0f} - dòng gán {sv:,.0f} (gồm VAT)')
        the_txt = ' / '.join(f'{c} {tong[c]:,.0f}' for c in codes)
        for ln in L:
            self.tach_km.append([ln['bill'], ln['bill_goc'], ln['ma'], ln['ten'], ln['giam'], round(tien_vat(ln)),
                                 ln['km'], cach[id(ln)], cu, the_txt])
            if ln['km'] != cu:
                ln['kiem_tra'] = '; '.join(x for x in [ln['kiem_tra'],
                                           f'Khoản mục tách theo dòng: {ln["km"]} (bản cũ <= 1.5 ra {cu})'] if x)
        bill = L[0]['bill']
        if loi:
            self.bao('Bill nhiều CTKM: không tách được khoản mục', bill, '', '',
                     f'Thẻ: {the_txt}. {sum(1 for x in L if cach[id(x)].startswith("KHÔNG"))} dòng tạm để {loi} - '
                     f'sửa tay theo sheet TachKhoanMuc, hoặc điền cột Mã khoản mục KM (HangHoa) cho món KM rồi chạy lại', 1)
        elif lech:
            self.bao('Bill nhiều CTKM: số tiền thẻ lệch dòng gán', bill, '', '', '; '.join(lech) + ' - xem sheet TachKhoanMuc', 2)
        dem = Counter(ln['km'] for ln in L)
        self.bao('Bill nhiều CTKM: đã tách khoản mục theo dòng', bill, '', '',
                 ', '.join(f'{c} {n} dòng' for c, n in dem.items()) + f' (bản cũ dùng {cu} cho cả bill) - xem sheet TachKhoanMuc', 3)

    @staticmethod
    def ghep_so_tien(con, the, tien):
        """Gán mỗi dòng vào 1 thẻ sao cho tổng tiền khớp; chỉ nhận khi mỗi bước có đúng 1 cách ghép."""
        import math
        con = list(con); ghep = {}
        the = sorted(the, key=lambda x: x[1])
        for i, (c, A) in enumerate(the):
            if i == len(the) - 1:
                if abs(sum(tien(x) for x in con) - A) > 3 * max(1, len(con)): return None
                for x in con: ghep[id(x)] = c
                return ghep
            nghiem = []
            for r in range(1, len(con)):
                if math.comb(len(con), r) > 200000: break
                for comb in itertools.combinations(range(len(con)), r):
                    if abs(sum(tien(con[j]) for j in comb) - A) <= 3 * r:
                        nghiem.append(comb)
                        if len(nghiem) > 1: break
                if nghiem: break
            if len(nghiem) != 1: return None
            for j in nghiem[0]: ghep[id(con[j])] = c
            con = [x for j, x in enumerate(con) if j not in nghiem[0]]
        return ghep

    # ---------- 6. Khớp tổng kỳ với HĐĐT (1 dòng) ----------
    def khop_hd(self):
        dm = self.dm
        kas = defaultdict(lambda: [0, 0, 0])
        for ln in self.lines:
            a = kas[ln['bill']]; a[0] += ln['tien']; a[1] += ln['giam']; a[2] += ln['thue']
        self.doi_chieu = []
        tong_k = [0, 0, 0]; tong_h = [0, 0, 0]
        for b, a in kas.items():
            h = self.hd.get(b)
            if not h:
                if a[0] or a[1] or a[2]:
                    self.bao('Bill chưa có hóa đơn', b, '', '',
                             f'Tiền hàng {a[0]:,}đ. Nếu HĐ xuất sau: thêm file Invoice có HĐ đó vào thư mục rồi chạy lại', 1)
                else:
                    self.bao('Bill không có tiền, không có HĐ (chỉ xuất kho)', b, '', '', '', 3)
                self.doi_chieu.append([b, *a, None, None, None, None, None, None, '', '', 'Chưa có HĐ'])
                continue
            for i, x in enumerate((h['S'], h['T'], h['Z'])):
                tong_k[i] += a[i]; tong_h[i] += x
            self.doi_chieu.append([b, *a, h['S'], h['T'], h['Z'], h['S'] - a[0], h['T'] - a[1], h['Z'] - a[2],
                                   h['kh'], h['so'], ''])
        da_dung = set(kas)
        for h in self.hd_list:
            if h['bills'][0] not in da_dung:
                self.bao('HĐ không có bill trong KAS kỳ này', h['bills'][0], '', '',
                         f"HĐ {h['kh']}-{h['so']} ngày {dmy(h['ngay'])}, tiền hàng {h['S']:,}đ - bỏ qua", 3)
        self.tong_kas_truoc = list(tong_k); self.tong_hd = tong_h
        d_tien, d_giam, d_thue = (tong_h[i] - tong_k[i] for i in range(3))
        self.lech = (d_tien, d_giam, d_thue)
        if d_tien:
            self.bao('Lệch TIỀN HÀNG với HĐĐT', '', '', '',
                     f'Tổng HĐ - KAS = {d_tien:,}đ. Không tự chỉnh - xem sheet DoiChieuHD', 1)
        if not d_giam and not d_thue: return
        if abs(d_giam) > dm.lech_toi_da or abs(d_thue) > dm.lech_toi_da:
            self.bao('Lệch giảm giá / thuế lớn', '', '', '',
                     f'Giảm giá lệch {d_giam:,}đ, thuế lệch {d_thue:,}đ (> {dm.lech_toi_da:,}đ) - không tự chỉnh, xem DoiChieuHD', 1)
            return
        ung = [ln for ln in self.lines if ln['dg'] > 0 and ln['bill'] in self.hd]
        if not ung: return
        def ok(ln): return 0 <= ln['giam'] + d_giam <= ln['tien'] and ln['thue'] + d_thue >= 0
        cand = [ln for ln in ung if ln['giam'] > 0 and ok(ln)] or [ln for ln in ung if ok(ln)]
        if not cand:
            self.bao('Không tìm được dòng để chỉnh lệch HĐ', '', '', '', f'Giảm giá {d_giam:,} / thuế {d_thue:,}', 1); return
        ln = max(cand, key=lambda x: (x['giam'], x['tien']))
        if d_giam:
            self.dieu_chinh.append(('Khớp tổng HĐ', ln['bill'], ln['bill_goc'], ln['ma_misa'], ln['ten'], 'Giảm giá',
                                    ln['giam'], ln['giam'] + d_giam, f'Tổng giảm giá HĐ - KAS = {d_giam:+,}đ'))
            ln['giam'] += d_giam
        if d_thue:
            self.dieu_chinh.append(('Khớp tổng HĐ', ln['bill'], ln['bill_goc'], ln['ma_misa'], ln['ten'], 'Thuế',
                                    ln['thue'], ln['thue'] + d_thue, f'Tổng thuế HĐ - KAS = {d_thue:+,}đ'))
            ln['thue'] += d_thue
        ln['kiem_tra'] = '; '.join(x for x in [ln['kiem_tra'], 'Dòng chỉnh lệch tổng HĐ'] if x)

    # ---------- 7. Số PXK ----------
    def thu_tu_pxk(self):
        pos_i = {p: i for i, p in enumerate(self.thu_tu_pos)}
        first = {}
        for ln in self.lines: first.setdefault(ln['bill'], ln['ngay'] or datetime.date.max)
        return sorted(first, key=lambda b: (first[b], pos_i.get(b[:2], 99), self.thu_tu_bill.get(b, 0)))

    def gan_pxk(self, bat_dau):
        dm = self.dm
        self.bills = self.thu_tu_pxk()
        self.pxk = {b: f'{dm.tien_to}{bat_dau + i:0{dm.so_chu_so}d}' for i, b in enumerate(self.bills)}
        self.pxk_dau, self.pxk_cuoi = bat_dau, bat_dau + len(self.bills) - 1

    def ten_ky(self):
        ds = sorted({ln['ngay'] for ln in self.lines if ln['ngay']})
        a, b = ds[0], ds[-1]
        if a == b: return a.strftime('%d%m%Y'), dmy(a)
        if (a.month, a.year) == (b.month, b.year): return f"{a:%d}-{b:%d%m%Y}", f'{dmy(a)} - {dmy(b)}'
        return f"{a:%d%m}-{b:%d%m%Y}", f'{dmy(a)} - {dmy(b)}'

# ============================== số PXK: lịch sử + hỏi user ==============================
def hash_bills(bills): return hashlib.sha1('|'.join(sorted(bills)).encode()).hexdigest()[:16]

def lich_su(thu_muc):
    d = os.path.abspath(thu_muc); out = []
    paths = set(glob.glob(os.path.join(d, FILE_SO)))
    parent = os.path.dirname(d)
    paths |= set(glob.glob(os.path.join(parent, '*', FILE_SO))) | set(glob.glob(os.path.join(parent, FILE_SO)))
    for p in paths:
        try:
            j = json.load(open(p, encoding='utf-8')); j['_path'] = p; out.append(j)
        except Exception:
            pass
    return out

def ngay_ky(j):
    """Ngày cuối của kỳ ghi trong json ('09/12/2026' hoặc '01/12/2026 - 05/12/2026')."""
    ds = re.findall(r'(\d{1,2})/(\d{1,2})/(\d{4})', str(j.get('ky', '')))
    if not ds: return None
    try: return max(datetime.date(int(y), int(m), int(d)) for d, m, y in ds)
    except ValueError: return None

def hoi_pxk(thu_muc, ky, dm, tham_so):
    hs = lich_su(thu_muc)
    here = os.path.join(os.path.abspath(thu_muc), FILE_SO)
    h_bill = hash_bills(ky.thu_tu_bill)
    cung = [j for j in hs if os.path.abspath(j['_path']) == here and j.get('hash') == h_bill]
    khac = [j for j in hs if os.path.abspath(j['_path']) != here]
    if cung:
        goi_y, ly_do = cung[0]['dau'], 'chạy lại cùng kỳ - giữ số cũ'
    elif khac:
        # Từ 1.8: gợi ý theo KỲ GẦN NHẤT trước kỳ đang chạy (không theo số PXK lớn nhất) - tránh 1 kỳ
        # nhập nhầm số (vd 07/12/2026 dùng 182924-183059 trong khi dải đúng là ~11xxx) kéo gợi ý sai mãi.
        hom_nay = max((ln['ngay'] for ln in ky.lines if ln['ngay']), default=None)
        truoc = [j for j in khac if ngay_ky(j) and (hom_nay is None or ngay_ky(j) < hom_nay)]
        j = max(truoc or khac, key=lambda x: (ngay_ky(x) or datetime.date.min, x.get('cuoi', 0)))
        goi_y, ly_do = j['cuoi'] + 1, f"số cuối kỳ {j.get('ky', '?')} là {dm.tien_to}{j['cuoi']:0{dm.so_chu_so}d} + 1"
        lon = max(khac, key=lambda x: x.get('cuoi', 0))
        if lon is not j and lon.get('cuoi', 0) > j['cuoi']:
            ly_do += (f"; lưu ý kỳ {lon.get('ky', '?')} ghi số lớn hơn "
                      f"({dm.tien_to}{lon['dau']:0{dm.so_chu_so}d}-{dm.tien_to}{lon['cuoi']:0{dm.so_chu_so}d}) - kiểm tra lại kỳ đó")
    else:
        goi_y, ly_do = None, ''
    if tham_so is not None:
        bat_dau = tham_so
    else:
        if not sys.stdin or not sys.stdin.isatty():
            if goi_y is None: raise Loi('Chưa có số PXK bắt đầu: chạy lại với --pxk <số>')
            bat_dau = goi_y
        else:
            while True:
                if goi_y is not None:
                    t = input(f'\nSố PXK đầu tiên? Gợi ý {dm.tien_to}{goi_y:0{dm.so_chu_so}d} ({ly_do})\n'
                              f'  Enter = dùng gợi ý, hoặc gõ số: ').strip()
                    if not t: bat_dau = goi_y; break
                else:
                    t = input(f'\nSố PXK đầu tiên (vd {dm.tien_to}0177502 hoặc 177502): ').strip()
                m = re.search(r'(\d+)', t)
                if m: bat_dau = int(m[1]); break
                print('  Không hiểu số vừa gõ, gõ lại.')
    cuoi = bat_dau + len(ky.thu_tu_bill) - 1
    for j in khac:
        if j.get('dau', 0) <= cuoi and bat_dau <= j.get('cuoi', -1):
            msg = (f"Số PXK {bat_dau}-{cuoi} trùng với kỳ {j.get('ky', '?')} "
                   f"({j['dau']}-{j['cuoi']}, {os.path.dirname(j['_path'])})")
            if sys.stdin and sys.stdin.isatty() and tham_so is None:
                if input(f'  CẢNH BÁO: {msg}. Vẫn dùng? (c/k): ').strip().lower() not in ('c', 'co', 'có', 'y'):
                    raise Loi('Đã dừng - chạy lại và nhập số PXK khác.')
            ky.bao('Số PXK trùng kỳ trước', '', '', '', msg, 1)
    return bat_dau

def luu_pxk(thu_muc, ky, ten_ky):
    j = dict(ky=ten_ky, dau=ky.pxk_dau, cuoi=ky.pxk_cuoi, so_bill=len(ky.bills), hash=hash_bills(ky.thu_tu_bill),
             tien_to=ky.dm.tien_to, luc=datetime.datetime.now().isoformat(timespec='seconds'))
    json.dump(j, open(os.path.join(thu_muc, FILE_SO), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

# ============================== ghi file import MISA ==============================
HDR_BH = ['Ngày hạch toán (*)', 'Ngày chứng từ (*)', 'Số chứng từ (*)', 'Mã hàng (*)', 'Tên hàng', 'ĐVT', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Tiền chiết khấu', 'Tiền thuế GTGT', '% thuế GTGT', 'Số phiếu xuất', 'Mã đối tượng THCP', 'Mã thống kê', 'Mã khoản mục chi phí', 'Địa chỉ', 'Đơn vị giao đại lý', 'Người nộp', 'Nộp vào TK', 'Mã nhân viên bán hàng', 'Số chứng từ kèm theo (Phiếu thu)', 'Số chứng từ kèm theo (Phiếu xuất)', 'Hạn thanh toán', 'Loại tiền', 'Tỷ giá', 'Là dòng ghi chú', 'Hàng khuyến mại', 'TK thuế GTGT', 'TK Tiền/Chi phí/Nợ (*)', 'Thành tiền quy đổi', 'Tỷ lệ CK (%)', 'Tiền chiết khấu quy đổi', 'Giá tính thuế XK', '% thuế xuất khẩu', 'Tiền thuế xuất khẩu', 'TK thuế xuất khẩu', '% thuế suất KHAC', 'Tiền thuế GTGT quy đổi', 'HH không TH trên tờ khai thuế GTGT', 'Thuộc combo', 'Mã đơn vị', 'Mã công trình', 'Số đơn đặt hàng', 'Số hợp đồng bán', 'CP không hợp lý', 'TK Doanh thu/Có (*)', 'Đơn vị', 'Tài khoản chiết khấu', 'Mã khách hàng', 'Tên khách hàng', 'Mã số thuế', 'Hình thức bán hàng', 'Phương thức thanh toán', 'Kiêm phiếu xuất kho', 'Lập kèm hóa đơn', 'Đã lập hóa đơn', 'Mẫu số HĐ', 'Ký hiệu HĐ', 'Số hóa đơn', 'Ngày hóa đơn', 'Mã kho', 'TK giá vốn', 'TK Kho', 'Đơn giá vốn', 'Tiền vốn', 'Hàng hóa giữ hộ/bán hộ', 'Không cập nhật giá xuất', 'Diễn giải', 'Lý do xuất']
HDR_XK = ['Loại xuất kho', 'Ngày hạch toán (*)', 'Ngày chứng từ (*)', 'Mã đối tượng', 'Tên đối tượng', 'Địa chỉ/Bộ phận', 'Người nhận', 'Mã nhân viên bán hàng', 'Số chứng từ kèm theo', 'Mã hàng (*)', 'Tên hàng', 'ĐVT', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Là dòng ghi chú', 'Hàng khuyến mại', 'Hàng hóa giữ hộ/bán hộ', 'Số lệnh sản xuất', 'Mã khoản mục chi phí', 'Mã đơn vị', 'Mã kho', 'TK Nợ (*)', 'TK Có (*)', 'Số chứng từ (*)', 'Lý do xuất', 'Mã đối tượng THCP', 'Mã thống kê', 'Mã công trình', 'Số đơn đặt hàng', 'Số hợp đồng mua', 'Số hợp đồng bán', 'CP không hợp lý']
TXT_BH = 'A,B,C,D,E,F,M,N,O,P,AC,AD,AU,AV,AW,AX,AY,AZ,BA,BB,BC,BD,BE,BG,BI,BJ,BK,BL,BQ'
TXT_XK = 'A,B,C,J,K,L,U,V,W,X,Y,Z,AA,AB'

def ci(L):
    n = 0
    for ch in L: n = n * 26 + ord(ch) - 64
    return n - 1

FONT = Font(name='Arial', size=10)
FONT_B = Font(name='Arial', size=10, bold=True)
FONT_H = Font(name='Arial', size=10, bold=True, color='FFFFFF')
FILL_H = PatternFill('solid', fgColor='305496')
FILL_V = PatternFill('solid', fgColor='FFEB9C')

def ghi_sheet_import(wb, ten, hdr, rows, txt, sub_cols, extra_r1=None, pct_col=None, tien_cols=''):
    ws = wb.create_sheet(ten)
    n = len(rows)
    widths = {c: 12 for c in range(len(hdr))}
    for c, w in {0: 12, 1: 12, 2: 14, 3: 14, 4: 36, 9: 14, 10: 36, 24: 15, 25: 44, 50: 40}.items():
        if c < len(hdr): widths[c] = w
    for c, w in widths.items(): ws.column_dimensions[get_column_letter(c + 1)].width = w
    ws.freeze_panes = 'A3'
    tx = {ci(c) for c in txt.split(',')}
    tc = {ci(c) for c in tien_cols}
    r1 = [None] * len(hdr)
    for L in sub_cols:
        cell = WriteOnlyCell(ws, value=f'=SUBTOTAL(9,{L}3:{L}{n + 2})'); cell.font = FONT_B; cell.number_format = '#,##0'
        r1[ci(L)] = cell
    if extra_r1:
        for L, f in extra_r1.items():
            cell = WriteOnlyCell(ws, value=f); cell.font = FONT_B; cell.number_format = '#,##0'; r1[ci(L)] = cell
    ws.append(r1)
    hrow = []
    for h in hdr:
        c = WriteOnlyCell(ws, value=h); c.font = FONT_H; c.fill = FILL_H
        c.alignment = Alignment(wrap_text=True, vertical='center'); hrow.append(c)
    ws.append(hrow)
    for r in rows:
        out = []
        for j, v in enumerate(r):
            if v is None or v == '': out.append(None); continue
            c = WriteOnlyCell(ws, value=v); c.font = FONT
            if j in tx: c.number_format = '@'
            elif j == pct_col: c.number_format = '0%'
            elif j in tc: c.number_format = '#,##0' if float(v).is_integer() else '#,##0.###'
            out.append(c)
        ws.append(out)
    return ws

def tao_import(ky, path):
    dm = ky.dm
    bh, xk = [], []
    an_sang = ky.bill_an_sang()                       # 1.9: bill ăn sáng
    tu_go = getattr(ky, 'can_dien_giai', set())       # bill gộp / HĐ thay thế: kế toán tự gõ Diễn giải
    for ln in ky.lines:
        info = ky.kh[ln['bill']]; pos = info['pos']; h = info['hd'] or {}
        nd = dmy(ln['ngay'])
        if ln['dg'] > 0:
            r = [None] * len(HDR_BH)
            vals = dict(A=nd, B=nd, C=ln['bill'], D=ln['ma_misa'], E=ln['ten'], F=ln['dvt_misa'], G=ln['sl'], H=ln['dg'],
                        I=ln['tien'], J=ln['giam'], K=ln['thue'], L=ln['vat'], M=ky.pxk[ln['bill']], N=ln['thcp'],
                        O=ln['mtk'], P=ln['km'], AC=dm.tk_thue, AD=dm.tk_no, AU=pos['TK doanh thu'], AV=pos['Đơn vị'],
                        AW=pos['TK chiết khấu'], AX=pos['Mã khách hàng'], AY=info['ten'], AZ=info['mst'],
                        BA=dm.hinh_thuc, BB=dm.pttt, BC='Có', BD='Có', BE='Đã lập',
                        BF=h.get('mau'), BG=h.get('kh'), BH=h.get('so'), BI=dmy(h.get('ngay')),
                        BJ=ln['kho'], BK=ln['tkgv'], BL=ln['tkkho'])
            if ln['bill'] in an_sang and ln['bill'] not in tu_go:
                vals['BQ'] = f"Bán hàng ăn sáng theo bill {ln['bill']}"
            for L, v in vals.items(): r[ci(L)] = v
            bh.append(r)
        else:
            r = [None] * len(HDR_XK)
            # I: Số chứng từ kèm theo = mã bill (1.8)
            vals = dict(A=dm.loai_xk, B=nd, C=nd, I=ln['bill'], J=ln['ma_misa'], K=ln['ten'], L=ln['dvt_misa'], M=ln['sl'], N=ln['dg'],
                        O=ln['tien'], U=pos['Đơn vị'], V=ln['kho'], W=ln['tkgv'], X=ln['tkkho'],
                        Y=ky.pxk[ln['bill']] + dm.duoi_xk, Z=f"Xuất kho bán {ln['type']} của chứng từ  {ln['bill']}",
                        AA=ln['thcp'], AB=ln['mtk'])
            if ln['bill'] in an_sang:
                vals['Z'] = f"Xuất kho bán Ăn sáng {ln['type']} của chứng từ  {ln['bill']}"
            for L, v in vals.items(): r[ci(L)] = v
            xk.append(r)
    wb = openpyxl.Workbook(write_only=True)
    ghi_sheet_import(wb, 'ImportBH_GOC', HDR_BH, bh, TXT_BH, 'GHIJK', {'N': '=+I1-J1+K1'}, pct_col=ci('L'), tien_cols='GHIJK')
    ghi_sheet_import(wb, 'ImportXK_GOC', HDR_XK, xk, TXT_XK, 'MNOPQR', tien_cols='MNO')
    wb.save(path)
    return len(bh), len(xk), bh

# ============================== báo cáo kết quả ==============================
FILL_HONG = PatternFill('solid', fgColor='FFC7CE')

def ghi_bang(wb, ten, hdr, rows, widths=None, so_cols=(), vang=None, tab=None, pct_cols=(), mau=None):
    ws = wb.create_sheet(ten)
    if tab: ws.sheet_properties.tabColor = tab
    for i, w in enumerate(widths or []): ws.column_dimensions[get_column_letter(i + 1)].width = w
    ws.freeze_panes = 'A2'
    if rows: ws.auto_filter.ref = f'A1:{get_column_letter(len(hdr))}{len(rows) + 1}'
    hrow = []
    for h in hdr:
        c = WriteOnlyCell(ws, value=h); c.font = FONT_H; c.fill = FILL_H
        c.alignment = Alignment(wrap_text=True, vertical='center'); hrow.append(c)
    ws.append(hrow)
    for r in rows:
        out = []
        hl = vang(r) if vang else False
        fill = mau(r) if mau else (FILL_V if hl else None)
        for j, v in enumerate(r):
            c = WriteOnlyCell(ws, value=v); c.font = FONT
            if j in so_cols and isinstance(v, (int, float)): c.number_format = '#,##0;-#,##0;-'
            if j in pct_cols and isinstance(v, (int, float)): c.number_format = '0%'
            if fill: c.fill = fill
            out.append(c)
        ws.append(out)
    return ws

def tao_ket_qua(ky, path, ten_import, n_bh, n_xk, ten_ky_hien):
    dm = ky.dm
    wb = openpyxl.Workbook(write_only=True)
    # --- Tổng quan
    tk = ky.tong_kas_truoc; th = ky.tong_hd
    sau = [0, 0, 0]
    for ln in ky.lines:
        if ln['bill'] in ky.hd: sau[0] += ln['tien']; sau[1] += ln['giam']; sau[2] += ln['thue']
    can = sorted(ky.cb, key=lambda x: x['muc'])
    n1 = sum(1 for x in can if x['muc'] == 1)
    ket_luan = ('SẴN SÀNG IMPORT' if n1 == 0 else f'CÓ {n1} VIỆC CẦN XỬ LÝ TRƯỚC KHI IMPORT (sheet CanXuLy, mức 1)')
    rows = [
        ['Kết luận', ket_luan, '', ''],
        ['Kỳ', ten_ky_hien, '', ''],
        ['File import', ten_import, '', ''],
        ['Số bill', len(ky.bills), '', ''],
        ['Số PXK', f'{ky.pxk[ky.bills[0]]} → {ky.pxk[ky.bills[-1]]}', '', ''],
        ['Dòng KAS dùng / bỏ (NỒI, CHỌN THÊM)', len(ky.lines), ky.n_bo, ''],
        ['Dòng ImportBH_GOC / ImportXK_GOC', n_bh, n_xk, ''],
        ['Bill gộp (1 HĐ nhiều bill)', len(ky.gop), '', ''],
        ['  trong đó dòng có THCP khác bản cũ <= 1.4 (sheet BillGop_THCP)', len(ky.thcp_gop), '', ''],
        ['Bill nhiều CTKM - tách khoản mục theo dòng (sheet TachKhoanMuc)', len({r[1] for r in ky.tach_km}), '', ''],
        ['  trong đó dòng có khoản mục khác bản cũ <= 1.5', sum(1 for r in ky.tach_km if r[6] != r[8]), '', ''],
        ['Bill cần bổ sung Diễn giải (bill gộp / HĐ thay thế - CanXuLy)', ky.n_dien_giai, '', ''],
        ['Dòng 0đ gán THCP theo sheet Combo / dòng tách SL', getattr(ky, 'n_ct', 0), len(getattr(ky, 'tach_ct', [])), ''],
        ['Dòng cần xem THCP (cột Kiểm tra ở Data)', ky.n_canh_bao_thcp, '', ''],
        ['Bill có ≥ 2 món cha cùng nhóm (CheckTHCP tô hồng)', ky.n_bill_lap, '', ''],
        ['  trong đó cần kiểm tra tay (combo có tiền ngang hàng, tô vàng)', ky.n_bill_can_xem, '', ''],
        ['', '', '', ''],
        ['ĐỐI CHIẾU (bill có HĐ)', 'KAS gốc', 'HĐĐT', 'File import'],
        ['Tiền hàng', tk[0], th[0], sau[0]],
        ['Giảm giá', tk[1], th[1], sau[1]],
        ['Thuế', tk[2], th[2], sau[2]],
        ['Tiền hàng - Giảm giá + Thuế', tk[0] - tk[1] + tk[2], th[0] - th[1] + th[2], sau[0] - sau[1] + sau[2]],
        ['', '', '', ''],
        ['File đã đọc', '', '', ''],
    ]
    for kk, fs in ky.files.items():
        for f in fs: rows.append([kk, os.path.basename(f), '', ''])
    rows.append(['Danh mục', dm.path, '', ''])
    rows.append(['Chạy lúc', datetime.datetime.now().strftime('%d/%m/%Y %H:%M'), f'bhxk.py {PHIEN_BAN}', ''])
    ws = ghi_bang(wb, 'TongQuan', ['Mục', 'Giá trị', '', ''], rows, [40, 42, 18, 18], so_cols={1, 2, 3}, tab='305496')
    # --- Cần xử lý
    muc_txt = {1: '1 - Phải xử lý', 2: '2 - Nên xem', 3: '3 - Thông tin'}
    ghi_bang(wb, 'CanXuLy', ['Mức', 'Loại', 'Bill', 'Mã hàng', 'Tên hàng', 'Chi tiết'],
             [[muc_txt[x['muc']], x['loai'], x['bill'], x['ma'], x['ten'], x['chi_tiet']] for x in can],
             [16, 34, 11, 13, 34, 100], vang=lambda r: r[0].startswith('1'), tab='C00000')
    # --- CheckTHCP
    ghi_bang(wb, 'CheckTHCP', ['Nhóm', 'Bill', 'Kênh bán', 'Mã hàng', 'Tên hàng', 'Số lượng', 'Thành tiền sau giảm',
                               'Số dòng 0đ gán vào', 'Số món cha cùng nhóm', 'Ghi chú'],
             [r[:10] for r in ky.check_thcp], [13, 11, 13, 13, 46, 8, 14, 10, 10, 90], so_cols={5, 6, 7, 8},
             mau=lambda r: FILL_V if 'KIỂM TRA' in r[9] else (FILL_HONG if r[8] > 1 else None), tab='FF9999')
    # --- Bill gộp: THCP mới (theo bill gốc, từ 1.5) so với cách cũ (theo bill sau gộp, <= 1.4)
    ghi_bang(wb, 'BillGop_THCP', ['Bill (sau gộp)', 'Bill gốc', 'Mã hàng', 'Tên hàng', 'Số lượng',
                                  'THCP mới (1.5)', 'Tên THCP mới', 'Type mới', 'THCP cũ (<= 1.4)',
                                  'Tên THCP cũ', 'Type cũ'],
             ky.thcp_gop, [12, 11, 13, 34, 8, 13, 30, 15, 13, 30, 15], so_cols={4},
             vang=lambda r: True, tab='FFC000')
    # --- Bill nhiều CTKM: khoản mục theo từng dòng (1.6)
    ghi_bang(wb, 'TachKhoanMuc', ['Bill', 'Bill gốc', 'Mã hàng', 'Tên hàng', 'Giảm giá', 'Giảm giá + VAT',
                                  'Khoản mục (1.6)', 'Cách gán', 'Khoản mục bản cũ (<= 1.5)', 'Thẻ của bill (mã: số tiền)'],
             ky.tach_km, [11, 11, 13, 40, 12, 13, 13, 26, 13, 60], so_cols={4, 5},
             mau=lambda r: FILL_HONG if r[7].startswith('KHÔNG') else (FILL_V if r[6] != r[8] else None), tab='7030A0')
    # --- Điều chỉnh
    ghi_bang(wb, 'DieuChinh', ['Loại', 'Bill', 'Bill gốc', 'Mã hàng', 'Tên hàng', 'Cột', 'Trước', 'Sau', 'Ghi chú'],
             [list(x) for x in ky.dieu_chinh], [14, 11, 11, 13, 34, 10, 12, 12, 80], so_cols={6, 7})
    # --- Đối chiếu HĐ theo bill
    ghi_bang(wb, 'DoiChieuHD', ['Bill', 'KAS Tiền hàng', 'KAS Giảm giá', 'KAS Thuế', 'HĐ Tiền hàng', 'HĐ Giảm giá',
                                'HĐ Thuế', 'Lệch Tiền hàng', 'Lệch Giảm giá', 'Lệch Thuế', 'Ký hiệu', 'Số HĐ', 'Ghi chú'],
             ky.doi_chieu, [11, 14, 13, 12, 14, 13, 12, 13, 13, 11, 10, 9, 14], so_cols=set(range(1, 10)),
             vang=lambda r: bool(r[12]) or any(abs(x or 0) > 5 for x in r[7:10]))
    # --- Data
    hdr = ['Ngày', 'Bill', 'Bill gốc', 'POS', 'Mã KAS', 'Mã MISA', 'Tên hàng', 'ĐVT', 'Số lượng', 'Đơn giá', 'Tiền hàng',
           'Giảm giá', 'Thuế', 'VAT', 'File', 'Số phiếu xuất', 'Số CT XK', 'Mã kho', 'Mã DT THCP', 'Tên DT THCP',
           'Mã thống kê', 'Master', 'Type', 'Mã khoản mục', 'Ký hiệu HĐ', 'Số HĐ', 'Tên khách hàng', 'MST', 'Kiểm tra']
    rows = []
    for ln in ky.lines:
        info = ky.kh[ln['bill']]; h = info['hd'] or {}
        bh = ln['dg'] > 0
        rows.append([dmy(ln['ngay']), ln['bill'], ln['bill_goc'] if ln['bill_goc'] != ln['bill'] else '', ln['bill'][:2],
                     ln['ma'], ln['ma_misa'], ln['ten'], ln['dvt_misa'], ln['sl'], ln['dg'], ln['tien'], ln['giam'],
                     ln['thue'], ln['vat'] if bh else None, 'BH' if bh else 'XK', ky.pxk[ln['bill']],
                     '' if bh else ky.pxk[ln['bill']] + dm.duoi_xk, ln['kho'], ln['thcp'], ln['ten_thcp'], ln['mtk'],
                     ln['master'], ln['type'], ln['km'], h.get('kh', ''), h.get('so', ''), info['ten'], info['mst'],
                     ln['kiem_tra']])
    ghi_bang(wb, 'Data', hdr, rows, [11, 10, 10, 5, 12, 12, 36, 7, 8, 10, 11, 10, 9, 6, 5, 12, 14, 7, 12, 30, 16, 12,
                                    14, 11, 9, 7, 30, 14, 40], so_cols={8, 9, 10, 11, 12}, pct_cols={13},
             vang=lambda r: bool(r[-1]))
    wb.save(path)
    return n1

# ============================== main ==============================
def chay(thu_muc, pxk=None):
    thu_muc = os.path.abspath(thu_muc)
    print(f'BHXK {PHIEN_BAN} - thư mục: {thu_muc}')
    dm = DanhMuc(tim_danh_muc(thu_muc))
    print(f'  Danh mục: {len(dm.hh)} mã hàng, {len(dm.pos)} POS, {len(dm.km)} khuyến mãi')
    cb = []
    ky = Ky(thu_muc, dm, cb)
    if dm.co_sheet_combo:
        print(f'  Sheet Combo: {len(dm.cau_truc)} mã cha')
    else:
        ky.bao('DanhMuc chưa có sheet Combo', '', '', '',
               'Món con 0đ chưa gán THCP theo mã cha (mã KM / quà tặng có thể bị gán vào combo/buffet cùng bill). '
               'Thêm sheet Combo (Mã cha | Mã con | Số lượng) vào DanhMuc rồi chạy lại', 2)
    for loai, m, t, ct in dm.loi_dm: ky.bao(loai, '', m, t, ct, 2)
    for m, t in dm.tu_them:
        ky.bao('Combo trong sheet Combo chưa khai Loại THCP', '', m, t,
               'Đang tự coi là THCP (nhóm Buffet/Combo) - bổ sung cột Loại THCP ở sheet HangHoa', 2)
    ky.doc_kas()
    print(f"  KAS: {len(ky.lines):,} dòng, {len(ky.thu_tu_bill)} bill (bỏ {ky.n_bo} dòng NỒI / CHỌN THÊM)")
    ky.doc_hoa_don()
    print(f'  HĐĐT: {len(ky.hd_list)} hóa đơn')
    ky.gop_bill()
    if ky.gop: print(f'  Gộp bill: {len(ky.gop)} bill xuất chung HĐ với bill khác')
    ky.nhac_dien_giai()
    if ky.n_dien_giai: print(f'  Cần bổ sung Diễn giải: {ky.n_dien_giai} bill (xem sheet CanXuLy)')
    n_as = len(ky.bill_an_sang())
    if n_as: print(f'  Bill ăn sáng (Kênh bán {" / ".join(ky.dm.kenh_an_sang).upper()}): {n_as} bill')
    ky.gan_ma()
    ky.gan_hd()
    ky.khop_hd()
    ten_file, ten_hien = ky.ten_ky()
    ky.thu_tu_bill = OrderedDict((b, i) for i, b in enumerate(OrderedDict.fromkeys(ln['bill'] for ln in ky.lines)))
    bat_dau = hoi_pxk(thu_muc, ky, dm, pxk)
    ky.gan_pxk(bat_dau)
    out_imp = os.path.join(thu_muc, f'{ten_file}_IMPORT_BHXK.xlsx')
    try:
        n_bh, n_xk, _ = tao_import(ky, out_imp)
        n1 = tao_ket_qua(ky, os.path.join(thu_muc, FILE_KQ), os.path.basename(out_imp), n_bh, n_xk, ten_hien)
    except PermissionError as e:
        raise Loi(f'Không ghi được file kết quả (đang mở trong Excel?): {e.filename}')
    luu_pxk(thu_muc, ky, ten_hien)
    d = ky.lech
    print(f'\n  Số PXK: {ky.pxk[ky.bills[0]]} → {ky.pxk[ky.bills[-1]]} ({len(ky.bills)} bill)')
    print(f'  ImportBH_GOC: {n_bh:,} dòng | ImportXK_GOC: {n_xk:,} dòng')
    print(f'  Lệch HĐ trước chỉnh: tiền hàng {d[0]:+,} | giảm giá {d[1]:+,} | thuế {d[2]:+,}')
    for x in ky.dieu_chinh:
        if x[0] == 'Khớp tổng HĐ': print(f'    đã chỉnh {x[5]} dòng {x[4]} (bill {x[1]}): {x[6]:,} → {x[7]:,}')
    print(f'\n  -> {os.path.basename(out_imp)}')
    print(f'  -> {FILE_KQ}  ({len(cb)} ghi chú, {n1} việc mức 1)')
    if n1:
        print('\n  CẦN XỬ LÝ TRƯỚC KHI IMPORT:')
        for x in sorted(cb, key=lambda x: x['muc']):
            if x['muc'] == 1: print(f"   - {x['loai']}: {x['bill']} {x['ma']} {x['chi_tiet']}"[:200])
    else:
        print('\n  Sẵn sàng import MISA.')
    return ky

def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='Tạo file import MISA Bán hàng + Xuất kho từ KAS')
    ap.add_argument('thu_muc', nargs='?', default=os.getcwd())
    ap.add_argument('--pxk', type=lambda t: int(re.search(r'\d+', t)[0]), help='số PXK đầu tiên (vd 177502)')
    a = ap.parse_args()
    try:
        chay(a.thu_muc, a.pxk)
    except Loi as e:
        print(f'\nLỖI: {e}'); sys.exit(1)

if __name__ == '__main__':
    main()
