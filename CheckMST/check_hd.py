#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_hd.py - Kiểm tra hoá đơn hằng ngày (gộp check_mst.py + check bill).

  1) MST : tên + địa chỉ trên hoá đơn có khớp file MST (file đúng) không
  2) Tiền: Chưa VAT = Doanh thu - Chiết khấu ; TỔNG = Chưa VAT + Tiền VAT ; Tiền VAT lệch làm tròn
  3) Bill: bill trong Revenue (KAS) đã xuất HĐ chưa. Có HĐ và lệch tiền dưới 10.000đ -> OK.

CÀI (Linux Mint, 1 lần):   sudo apt install python3-openpyxl
CHẠY: đặt check_hd.py cùng thư mục với Invoice*.xlsx, MST*.xlsx, Revenue*.xlsx, mở Terminal tại thư mục đó:
        python3 check_hd.py                 # tự tìm file
        python3 check_hd.py --mo            # chạy xong mở luôn file kết quả
        python3 check_hd.py Invoice.xlsx --mst MST.xlsx --rev Revenue.xlsx
  - File hoá đơn: tên chứa Invoice / HoaDon (bỏ qua SalesSummary...). Nhiều file thì gộp lại.
  - File MST: tên bắt đầu bằng "MST". Có nhiều file thì lấy file mới sửa nhất.
  - File Revenue: tên chứa "Revenue" (báo cáo doanh thu hoá đơn chi tiết của KAS). Nhiều file thì gộp lại.
  Thiếu file MST thì bỏ qua phần MST, thiếu Revenue thì bỏ qua phần Bill, các phần khác vẫn chạy.
  Cột được tìm theo TÊN TIÊU ĐỀ, KAS đổi thứ tự cột vẫn chạy.
KẾT QUẢ: KetQua_CheckHD.xlsx (sheet CheckMST, CheckTien, CheckBill) + tóm tắt trên màn hình.

Gặp kiểu viết khác nhưng vẫn đúng -> thêm vào QUY_DOI_TEN / QUY_DOI_DC ngay bên dưới.
Chỉ cần Python 3.8+ và openpyxl.
"""
import argparse, datetime, difflib, glob, os, re, subprocess, sys, unicodedata

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print('Thiếu thư viện openpyxl. Cài: sudo apt install python3-openpyxl'); sys.exit(1)

PHIEN_BAN = '2.0 (24/11/2026)'
FILE_RA = 'KetQua_CheckHD.xlsx'

# ============================ QUY ĐỔI (sửa/thêm được) ============================
# Áp dụng cho CẢ HAI bên trước khi so. So theo nguyên từ, không phân biệt hoa/thường.
# "" = bỏ chữ đó. Cụm dài đặt trước cụm ngắn.
QUY_DOI_TEN = [
    ('THƯƠNG MẠI CỔ PHẦN', 'TMCP'), ('TRÁCH NHIỆM HỮU HẠN', 'TNHH'), ('MỘT THÀNH VIÊN', 'MTV'),
    ('XUẤT NHẬP KHẨU', 'XNK'), ('CỔ PHẦN', 'CP'), ('CÔNG TY', 'CTY'), ('CHI NHÁNH', 'CN'),
    ('NGÂN HÀNG', 'NH'), ('THƯƠNG MẠI', 'TM'), ('SẢN XUẤT', 'SX'), ('DỊCH VỤ', 'DV'),
    ('XÂY DỰNG', 'XD'), ('ĐẦU TƯ', 'ĐT'), ('VIỆT NAM', 'VN'),
]
QUY_DOI_DC = [
    ('VIỆT NAM', ''), ('VN', ''), ('TỈNH', ''), ('THÀNH PHỐ', ''), ('TP', ''),
    ('PHƯỜNG', 'P'), ('QUẬN', 'Q'), ('HUYỆN', 'H'), ('THỊ XÃ', 'TX'), ('THỊ TRẤN', 'TT'),
    ('XÃ', 'X'), ('KHU PHỐ', 'KP'), ('KHU CÔNG NGHIỆP', 'KCN'), ('ĐƯỜNG', ''), ('Đ', ''),
]
# Thống nhất kiểu bỏ dấu mới (Hoà) và cũ (Hòa)
DAU = [('OÀ', 'ÒA'), ('OÁ', 'ÓA'), ('OẢ', 'ỎA'), ('OÃ', 'ÕA'), ('OẠ', 'ỌA'),
       ('UỲ', 'ÙY'), ('UÝ', 'ÚY'), ('UỶ', 'ỦY'), ('UỸ', 'ŨY'), ('UỴ', 'ỤY')]

# ============================ KIỂM TRA TIỀN ============================
THUE_SUAT = (0.08, 0.10)   # giả định HĐ chỉ có 2 mức thuế suất
SAI_SO = 10                # Tiền VAT lệch thuế suất trong khoảng này (đ) coi là lỗi làm tròn

# ============================ KIỂM TRA BILL ============================
LECH_BILL = 10000          # HĐ lệch bill DƯỚI mức này (đ) vẫn coi là OK
MA_BILL = re.compile(r'(?<![A-Za-z0-9])P\d{7}(?!\d)', re.I)   # mã bill KAS: P + 7 số, vd P8045403

# Tên cột trong file hoá đơn (KAS), file MST, file Revenue
COT_HD = dict(kh='Ký hiệu', so='Số HĐ', mst='Mã số thuế', ten='Công Ty/Tổ chức', dc='Địa chỉ',
              dt='Thành tiền doanh thu', ck='Tiền Giảm/C.Khấu', cv='Thành Tiền Chưa VAT', vat='Tiền VAT', tong='TỔNG')
COT_HD_PHU = dict(ngay='Ngày HĐ', bill='T.T.Khác', ghi_chu='Ghi Chú', tt='TÌNH TRẠNG')
COT_MST = dict(mst=['Mã số thuế'], ten=['Tên người nộp thuế', 'Tên'], dc=['Địa chỉ trụ sở/kinh doanh', 'Địa chỉ'])
COT_MST_PHU = dict(tt=['Trạng thái MST'], cqt=['Cơ quan thuế quản lý'])
COT_REV = dict(bill='Bill', tong='Tổng thanh toán')
COT_REV_PHU = dict(pos='Mã chi nhánh', ten_pos='Tên chi nhánh', ngay='Ngày', gio='Close hour', ghi_chu='Ghi chú')


# ============================ tiện ích ============================
def s(v):
    """Chữ sạch: bỏ _x0000_, NBSP, khoảng trắng thừa."""
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)
    if isinstance(v, datetime.datetime): v = v.strftime('%d/%m/%Y') if not (v.hour or v.minute) else v.strftime('%d/%m/%Y %H:%M:%S')
    t = str(v).replace('\xa0', ' ').replace('_x0000_', '').replace('\x00', '')
    return re.sub(r'\s+', ' ', t).strip()


def k(v):
    return unicodedata.normalize('NFC', s(v)).casefold()


def so(v):
    if v is None or v == '': return 0
    if isinstance(v, (int, float)): return int(v) if float(v).is_integer() else float(v)
    try:
        f = float(s(v).replace(',', '')); return int(f) if f.is_integer() else f
    except ValueError:
        return 0


def chuan_mst(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return f'{int(v):010d}'
    return s(v).replace(' ', '')


def co_to_hop(t):
    """Có dấu gõ kiểu Unicode tổ hợp (nhìn giống nhưng mã khác)?"""
    return s(t) != unicodedata.normalize('NFC', s(t))


def chuan(t, bang):
    t = unicodedata.normalize('NFC', s(t)).upper()
    t = re.sub(r'[^\w]+', ' ', t)          # bỏ mọi dấu câu: , . - ( ) / ; & : ...
    t = f' {re.sub(r"[ ]+", " ", t).strip()} '
    for a, b in bang:
        t = t.replace(f' {a} ', f' {b} ')
    for a, b in DAU:
        t = t.replace(a, b)
    return re.sub(r'\s+', ' ', t).strip()


def cho_khac(a, b):
    """Mô tả chỗ khác giữa 2 chuỗi đã chuẩn hoá (theo từ)."""
    x, y = a.split(), b.split()
    out = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, x, y, autojunk=False).get_opcodes():
        if op == 'replace': out.append(f'HĐ "{" ".join(x[i1:i2])}" ≠ Thuế "{" ".join(y[j1:j2])}"')
        elif op == 'delete': out.append(f'HĐ thừa "{" ".join(x[i1:i2])}"')
        elif op == 'insert': out.append(f'HĐ thiếu "{" ".join(y[j1:j2])}"')
    return '; '.join(out)


def fmt(n):
    return f'{n:,.0f}'.replace(',', '.') if isinstance(n, (int, float)) and float(n).is_integer() else str(n)


def dau(n):
    return ('+' if n > 0 else '') + fmt(n)


# ============================ đọc file ============================
class Loi(Exception): pass


def doc_bang(path, can, phu=None):
    """can/phu: dict khoá -> tên cột (hoặc list tên thay thế). Tìm dòng tiêu đề trong 15 dòng đầu."""
    phu = phu or {}
    lst = lambda v: v if isinstance(v, list) else [v]
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise Loi(f'Không mở được {os.path.basename(path)}')
    for ws in wb.worksheets:
        it = ws.iter_rows(values_only=True)
        for i, row in enumerate(it):
            if i > 15: break
            hdr = [k(c) for c in row]
            idx = {}
            for key, names in list(can.items()) + list(phu.items()):
                for n in lst(names):
                    if k(n) in hdr:
                        idx[key] = hdr.index(k(n)); break
            if all(key in idx for key in can):
                data = []
                for r in it:
                    if r is None or all(s(x) == '' for x in r): continue
                    data.append({key: (r[j] if j < len(r) else None) for key, j in idx.items()})
                wb.close()
                return data
    wb.close()
    thieu = ', '.join(lst(v)[0] for v in can.values())
    raise Loi(f'File {os.path.basename(path)} không có đủ cột: {thieu}')


def tim_file(thu_muc):
    hd, mst, rev = [], [], []
    for f in sorted(glob.glob(os.path.join(thu_muc, '*.xlsx'))):
        b = os.path.basename(f)
        if b.startswith(('~$', '.~lock', 'KetQua_')) or b == FILE_RA: continue
        if re.match(r'MST', b, re.I): mst.append(f)
        elif re.search(r'Revenue', b, re.I): rev.append(f)
        elif re.search(r'^(?!.*SalesSummary).*(Invoice|HoaDon|Hoa ?don)', b, re.I): hd.append(f)
    return hd, mst, rev


# ============================ kiểm tra ============================
def check_mst(hds, mst_db):
    rows = []
    for h in hds:
        m = h['mst']
        if not m: continue
        r = dict(kh=h['kh'], so=h['so'], ngay=h['ngay'], bill=h['bill'], mst=m, ten_hd=h['ten'], dc_hd=h['dc'],
                 ten_t='', dc_t='', kq_ten='', kq_dc='', ket_luan='', cho_khac='', luu_y='', tt='')
        t = mst_db.get(m)
        luu_y = []
        if co_to_hop(h['ten']) or co_to_hop(h['dc']):
            luu_y.append('HĐ gõ Unicode tổ hợp (đã tự chuyển trước khi so)')
        if len(m.replace('-', '')) == 12 and re.search(r'\b(CÔNG TY|CTY|CHI NHÁNH|NGÂN HÀNG)\b', h['ten'].upper()):
            luu_y.append('MST 12 số là MST cá nhân / hộ kinh doanh nhưng tên HĐ là tổ chức: kiểm tra lại MST')
        if not t:
            r['ket_luan'] = 'Không có trong file MST'
        elif not t['ten'] and not t['dc']:
            r.update(tt=t['tt'], ket_luan='Tra MST không có kết quả')
            if t['tt']: luu_y.append(t['tt'])
        else:
            r.update(ten_t=t['ten'], dc_t=t['dc'], tt=t['tt'])
            a, b = chuan(h['ten'], QUY_DOI_TEN), chuan(t['ten'], QUY_DOI_TEN)
            c, d = chuan(h['dc'], QUY_DOI_DC), chuan(t['dc'], QUY_DOI_DC)
            r['kq_ten'] = 'OK' if a == b else 'LỆCH'
            r['kq_dc'] = 'OK' if c == d else 'LỆCH'
            khac = []
            if a != b: khac.append('Tên: ' + cho_khac(a, b))
            if c != d: khac.append('Địa chỉ: ' + cho_khac(c, d))
            r['cho_khac'] = ' | '.join(khac)
            loi = [x for x, y in (('Sai tên', a != b), ('Sai địa chỉ', c != d)) if y]
            r['ket_luan'] = ' + '.join(loi) or 'OK'
            if t['tt'] and 'đang hoạt động' not in k(t['tt']):
                luu_y.append(f'Trạng thái MST: {t["tt"]}')
        r['luu_y'] = '; '.join(luu_y)
        rows.append(r)
    return rows


def check_tien(hds):
    r1, r2 = THUE_SUAT
    out = []
    for h in hds:
        dt, ck, cv, vat, tong = h['dt'], h['ck'], h['cv'], h['vat'], h['tong']
        l_cv = round(cv - (dt - ck), 2)
        l_tong = round(tong - (cv + vat), 2)
        v1, v2 = round(cv * r1), round(cv * r2)
        ts = (vat / cv) if cv else None
        ghi = []
        if l_cv:
            ghi.append(f'Chưa VAT ≠ Doanh thu − Chiết khấu (lệch {dau(l_cv)}đ)')
        if l_tong:
            x = f'TỔNG ≠ Chưa VAT + Tiền VAT (lệch {dau(l_tong)}đ)'
            if vat in (v1, v2): x += f' → sai TỔNG, đúng = {fmt(cv + vat)}'
            elif tong - cv in (v1, v2): x += f' → sai Tiền VAT, đúng = {fmt(tong - cv)}'
            else: x += ' → HĐ nhiều thuế suất, đối chiếu chi tiết KAS'
            ghi.append(x)
        else:
            for v, r in ((v1, r1), (v2, r2)):
                if vat != v and abs(vat - v) <= SAI_SO:
                    ghi.append(f'Tiền VAT lệch làm tròn {dau(vat - v)}đ so với {r:.0%} (đúng = {fmt(v)}, TỔNG cũng lệch theo)')
        if abs(vat) < abs(cv) * r1 - SAI_SO or abs(vat) > abs(cv) * r2 + SAI_SO:
            ghi.append(f'Thuế suất BQ {ts * 100:.2f}% ngoài khoảng {r1:.0%}–{r2:.0%}' if ts is not None
                       else 'Có Tiền VAT nhưng Chưa VAT = 0')
        out.append(dict(kh=h['kh'], so=h['so'], ngay=h['ngay'], bill=h['bill'], mst=h['mst'], dt=dt, ck=ck, cv=cv,
                        vat=vat, tong=tong, l_cv=l_cv, l_tong=l_tong, ts=ts, ket_luan='; '.join(ghi) or 'OK'))
    return out


def check_bill(bills, hds):
    """bills: {mã bill: dòng Revenue}. Bill có HĐ và |TỔNG HĐ − tiền bill| < LECH_BILL -> OK."""
    hd_cua_bill = {}                     # mã bill -> các HĐ ghi bill đó
    for h in hds:
        if re.search(r'hủy|huỷ|bị thay thế', k(h['tt'])): continue     # HĐ đã huỷ / bị thay thế: không tính
        for b in h['ds_bill']:
            hd_cua_bill.setdefault(b, []).append(h)
    out = []
    for b, r in bills.items():
        hs = hd_cua_bill.get(b, [])
        d = dict(pos=r['pos'], bill=b, ngay=r['ngay'], gio=r['gio'], ten_pos=r['ten_pos'], ghi_chu_kas=r['ghi_chu'],
                 tong_bill=r['tong'], hd='', tong_hd=None, lech=None, ket_luan='', ghi_chu='')
        if not hs:
            d['ket_luan'] = 'CHƯA XUẤT HĐ'
        else:
            # HĐ xuất chung nhiều bill: so TỔNG các HĐ với tổng tiền các bill trên HĐ đó
            bill_chung = sorted({x for h in hs for x in h['ds_bill']})
            thieu = [x for x in bill_chung if x not in bills]
            d['hd'] = ', '.join(f'{h["kh"]}-{h["so"]}' for h in hs)
            d['tong_hd'] = sum(h['tong'] for h in hs)
            d['lech'] = round(d['tong_hd'] - sum(bills[x]['tong'] for x in bill_chung if x in bills), 2)
            d['ket_luan'] = 'OK' if abs(d['lech']) < LECH_BILL else f'Lệch tiền {dau(d["lech"])}đ'
            ghi = []
            if len(bill_chung) > 1: ghi.append('HĐ chung với ' + ', '.join(x for x in bill_chung if x != b))
            if thieu: ghi.append(f'{", ".join(thieu)} không có trong Revenue')
            if len(hs) > 1: ghi.append(f'{len(hs)} HĐ cho 1 bill')
            d['ghi_chu'] = '; '.join(ghi)
        out.append(d)
    out.sort(key=lambda d: (d['ket_luan'] == 'OK', d['ket_luan'] != 'CHƯA XUẤT HĐ', d['pos'], d['bill']))   # lỗi lên đầu
    # HĐ ghi bill không có trong Revenue (thường là bill ngày khác) / HĐ không ghi mã bill
    hd_la = []
    for h in hds:
        if re.search(r'hủy|huỷ|bị thay thế', k(h['tt'])): continue
        ngoai = [x for x in h['ds_bill'] if x not in bills]
        if not h['ds_bill']:
            hd_la.append((h, 'HĐ không ghi mã bill (T.T.Khác / Ghi Chú)'))
        elif len(ngoai) == len(h['ds_bill']):
            hd_la.append((h, f'{", ".join(ngoai)} không có trong Revenue (bill ngày khác?)'))
    return out, hd_la


# ============================ ghi file ============================
FONT = Font(name='Arial', size=10)
FONT_H = Font(name='Arial', size=10, bold=True, color='FFFFFF')
FILL_H = PatternFill('solid', fgColor='1D4ED8')
DO = PatternFill('solid', fgColor='FDE2E1')
VANG = PatternFill('solid', fgColor='FEF3C7')
XANH = PatternFill('solid', fgColor='DCFCE7')


def ghi_sheet(wb, ten, cot, rows, to_mau):
    ws = wb.create_sheet(ten)
    ws.append([c[0] for c in cot])
    for c in ws[1]:
        c.font, c.fill = FONT_H, FILL_H
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for r in rows:
        ws.append([c[1](r) for c in cot])
    for row in ws.iter_rows(min_row=2):
        mau = to_mau(row)
        for j, c in enumerate(row):
            c.font = FONT
            fmt_ = cot[j][3] if len(cot[j]) > 3 else None
            if fmt_: c.number_format = fmt_
            if mau and j in mau[0]: c.fill = mau[1]
    for i, c in enumerate(cot, 1):
        ws.column_dimensions[get_column_letter(i)].width = c[2]
    ws.freeze_panes = 'D2'
    if rows: ws.auto_filter.ref = f'A1:{get_column_letter(len(cot))}{len(rows) + 1}'
    ws.row_dimensions[1].height = 30
    return ws


def tao_file(path, r_mst, r_tien, r_bill):
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    N = '#,##0;-#,##0;0'
    if r_mst is not None:
        cot_mst = [('Ký hiệu', lambda r: r['kh'], 10), ('Số HĐ', lambda r: r['so'], 8), ('MST', lambda r: r['mst'], 16, '@'),
                   ('KẾT LUẬN', lambda r: r['ket_luan'], 24), ('Chỗ khác', lambda r: r['cho_khac'], 60),
                   ('Lưu ý', lambda r: r['luu_y'], 36),
                   ('Tên (HĐ)', lambda r: r['ten_hd'], 45), ('Tên (Thuế)', lambda r: r['ten_t'], 45),
                   ('Địa chỉ (HĐ)', lambda r: r['dc_hd'], 55), ('Địa chỉ (Thuế)', lambda r: r['dc_t'], 55),
                   ('Trạng thái MST', lambda r: r['tt'], 18), ('Mã bill', lambda r: r['bill'], 11), ('Ngày HĐ', lambda r: r['ngay'], 11)]
        ghi_sheet(wb, 'CheckMST', cot_mst, r_mst,
                  lambda row: ({3, 4}, DO) if row[3].value != 'OK' else (({5}, VANG) if row[5].value else ({3}, XANH)))
    cot_tien = [('Ký hiệu', lambda r: r['kh'], 10), ('Số HĐ', lambda r: r['so'], 8), ('MST', lambda r: r['mst'], 16, '@'),
                ('KẾT LUẬN', lambda r: r['ket_luan'], 60),
                ('Doanh thu (511)', lambda r: r['dt'], 13, N), ('Chiết khấu (521)', lambda r: r['ck'], 13, N),
                ('Chưa VAT', lambda r: r['cv'], 13, N), ('Tiền VAT', lambda r: r['vat'], 11, N), ('TỔNG', lambda r: r['tong'], 13, N),
                ('Lệch Chưa VAT', lambda r: r['l_cv'], 10, N), ('Lệch TỔNG', lambda r: r['l_tong'], 10, N),
                ('Thuế suất BQ', lambda r: r['ts'], 10, '0.00%'), ('Mã bill', lambda r: r['bill'], 11), ('Ngày HĐ', lambda r: r['ngay'], 11)]
    ghi_sheet(wb, 'CheckTien', cot_tien, r_tien,
              lambda row: ({3, 9, 10}, DO) if row[3].value != 'OK' else ({3}, XANH))
    if r_bill is not None:
        bills, hd_la = r_bill
        rows = bills + [dict(pos='', bill=', '.join(h['ds_bill']), ket_luan='HĐ lạ', tong_bill=None,
                             hd=f'{h["kh"]}-{h["so"]}', tong_hd=h['tong'], lech=None, ghi_chu=ly_do,
                             ngay=h['ngay'], gio='', ten_pos='', ghi_chu_kas='') for h, ly_do in hd_la]
        cot_bill = [('POS', lambda r: r['pos'], 14), ('Bill', lambda r: r['bill'], 11), ('Tổng bill', lambda r: r['tong_bill'], 13, N),
                    ('KẾT LUẬN', lambda r: r['ket_luan'], 20), ('Hoá đơn', lambda r: r['hd'], 18),
                    ('TỔNG HĐ', lambda r: r['tong_hd'], 13, N), ('Lệch (HĐ − bill)', lambda r: r['lech'], 11, N),
                    ('Ghi chú', lambda r: r['ghi_chu'], 50), ('Ngày', lambda r: r['ngay'], 11), ('Giờ đóng', lambda r: r['gio'], 10),
                    ('Chi nhánh', lambda r: r['ten_pos'], 28), ('Ghi chú KAS', lambda r: r['ghi_chu_kas'], 14)]
        ghi_sheet(wb, 'CheckBill', cot_bill, rows,
                  lambda row: ({3}, XANH) if row[3].value == 'OK' else (({3, 7}, VANG) if row[3].value == 'HĐ lạ' else ({3, 6}, DO)))
    wb.save(path)


# ============================ main ============================
def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='Kiểm tra hoá đơn: MST (tên, địa chỉ), tiền VAT, bill đã xuất HĐ chưa')
    ap.add_argument('hoa_don', nargs='*', help='file hoá đơn (mặc định: tự tìm Invoice*/HoaDon* trong thư mục)')
    ap.add_argument('--mst', help='file MST đúng (mặc định: file MST*.xlsx mới nhất trong thư mục)')
    ap.add_argument('--rev', nargs='+', help='file Revenue KAS (mặc định: các file *Revenue*.xlsx trong thư mục)')
    ap.add_argument('--ra', default=FILE_RA, help=f'file kết quả (mặc định {FILE_RA})')
    ap.add_argument('--mo', action='store_true', help='chạy xong mở file kết quả')
    a = ap.parse_args()
    print(f'Check HĐ {PHIEN_BAN}')
    try:
        tu_tim_hd, tu_tim_mst, tu_tim_rev = tim_file(os.getcwd())
        fs_hd = a.hoa_don or tu_tim_hd
        f_mst = a.mst or (max(tu_tim_mst, key=os.path.getmtime) if tu_tim_mst else None)
        fs_rev = a.rev or tu_tim_rev
        if not fs_hd: raise Loi('Không thấy file hoá đơn (tên chứa Invoice / HoaDon) trong thư mục.')

        # hoá đơn
        hds, seen = [], set()
        for f in fs_hd:
            data = doc_bang(f, COT_HD, COT_HD_PHU)
            n = 0
            for r in data:
                key = (s(r['kh']), s(r['so']))
                if not key[1] or key in seen: continue
                seen.add(key); n += 1
                ds_bill = []
                for x in MA_BILL.findall(f'{s(r.get("bill"))} {s(r.get("ghi_chu"))}'):
                    if x.upper() not in ds_bill: ds_bill.append(x.upper())
                hds.append(dict(kh=s(r['kh']), so=so(r['so']) or s(r['so']), ngay=s(r.get('ngay'))[:10],
                                bill=s(r.get('bill')), ds_bill=ds_bill, tt=s(r.get('tt')),
                                mst=chuan_mst(r['mst']) if s(r['mst']) else '',
                                ten=s(r['ten']), dc=s(r['dc']), dt=so(r['dt']), ck=so(r['ck']), cv=so(r['cv']),
                                vat=so(r['vat']), tong=so(r['tong'])))
            print(f'  Hoá đơn: {os.path.basename(f)} ({n} HĐ)')
        # MST
        mst_db = None
        if f_mst:
            mst_db = {}
            for r in doc_bang(f_mst, COT_MST, COT_MST_PHU):
                m = chuan_mst(r['mst'])
                if m and m not in mst_db:
                    mst_db[m] = dict(ten=s(r['ten']), dc=s(r['dc']), tt=s(r.get('tt')))
            print(f'  MST    : {os.path.basename(f_mst)} ({len(mst_db)} MST)'
                  + ('' if a.mst or len(tu_tim_mst) < 2 else f'  [mới nhất trong {len(tu_tim_mst)} file MST]'))
        else:
            print('  MST    : không có file MST*.xlsx -> bỏ qua phần MST')
        # Revenue
        bills = None
        if fs_rev:
            bills = {}
            for f in fs_rev:
                n = 0
                for r in doc_bang(f, COT_REV, COT_REV_PHU):
                    b = s(r['bill']).upper()
                    if not re.fullmatch(r'P\d{7}', b) or b in bills: continue   # bỏ dòng tổng POS / tổng cộng
                    bills[b] = dict(tong=so(r['tong']), pos=s(r.get('pos')), ten_pos=s(r.get('ten_pos')),
                                    ngay=s(r.get('ngay'))[:10], gio=s(r.get('gio')), ghi_chu=s(r.get('ghi_chu')))
                    n += 1
                print(f'  Revenue: {os.path.basename(f)} ({n} bill)')
        else:
            print('  Revenue: không có file *Revenue*.xlsx -> bỏ qua phần Bill')

        r_mst = check_mst(hds, mst_db) if mst_db is not None else None
        r_tien = check_tien(hds)
        r_bill = check_bill(bills, hds) if bills is not None else None
        try:
            tao_file(a.ra, r_mst, r_tien, r_bill)
        except PermissionError:
            raise Loi(f'Không ghi được {a.ra} (đang mở?). Đóng file rồi chạy lại.')
    except Loi as e:
        print(f'\nLỖI: {e}'); sys.exit(1)

    # tóm tắt
    print()
    if r_mst is not None:
        bad_m = [r for r in r_mst if r['ket_luan'] != 'OK']
        luu_y = [r for r in r_mst if r['luu_y'] and r['ket_luan'] == 'OK']
        print(f'  MST : {len(r_mst)} HĐ có MST  ->  OK {len(r_mst) - len(bad_m)} | cần xem {len(bad_m)}'
              + (f' | lưu ý {len(luu_y)}' if luu_y else ''))
        for r in bad_m:
            print(f'    - {r["kh"]}-{r["so"]}  {r["mst"]}  {r["ket_luan"]}' + (f'  ({r["cho_khac"]})' if r['cho_khac'] else '')
                  + (f'  [{r["luu_y"]}]' if r['luu_y'] else ''))
        for r in luu_y:
            print(f'    * {r["kh"]}-{r["so"]}  {r["mst"]}  lưu ý: {r["luu_y"]}')
    bad_t = [r for r in r_tien if r['ket_luan'] != 'OK']
    print(f'  Tiền: {len(r_tien)} HĐ  ->  OK {len(r_tien) - len(bad_t)} | cần xem {len(bad_t)}')
    for r in bad_t:
        print(f'    - {r["kh"]}-{r["so"]}  {r["ket_luan"]}')
    if r_bill is not None:
        rb, hd_la = r_bill
        chua = [r for r in rb if r['ket_luan'] == 'CHƯA XUẤT HĐ']
        lech = [r for r in rb if r['ket_luan'].startswith('Lệch')]
        print(f'  Bill: {len(rb)} bill  ->  OK {len(rb) - len(chua) - len(lech)} | chưa xuất HĐ {len(chua)}'
              f' | lệch từ {fmt(LECH_BILL)}đ {len(lech)}' + (f' | HĐ lạ {len(hd_la)}' if hd_la else ''))
        for r in chua:
            print(f'    - {r["pos"]}  {r["bill"]}  {fmt(r["tong_bill"])}đ  CHƯA XUẤT HĐ' + (f'  [{r["ghi_chu_kas"]}]' if r['ghi_chu_kas'] else ''))
        for r in lech:
            print(f'    - {r["pos"]}  {r["bill"]}  {r["hd"]}  {r["ket_luan"]}' + (f'  ({r["ghi_chu"]})' if r['ghi_chu'] else ''))
        for h, ly_do in hd_la:
            print(f'    * {h["kh"]}-{h["so"]}  {fmt(h["tong"])}đ  {ly_do}')
    print(f'\n  -> {a.ra}')
    if a.mo:
        try:
            if sys.platform == 'win32': os.startfile(a.ra)
            else: subprocess.Popen(['xdg-open', a.ra], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except OSError:
            pass


if __name__ == '__main__':
    main()
