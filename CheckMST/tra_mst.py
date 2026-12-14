#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tra_mst.py - Tra cứu hàng loạt MST qua API, ghi ra MST_TraCuu.xlsx cho check_hd.py dùng.

  Lấy danh sách MST từ file hoá đơn (Invoice*/HoaDon*, cột "Mã số thuế") hoặc file danh sách bất kỳ,
  bỏ trùng, gọi API từng mã (có giãn cách + thử lại khi bị chặn), lưu cache để lần sau không gọi lại.
  File ra có đúng các cột của MST.xlsx, nên check_hd.py tự nhận (file MST*.xlsx mới nhất).

WINDOWS: để tra_mst.py + Tra_MST.bat cùng thư mục với check_mst.py (hoặc check_hd.py).
  Bấm đúp Tra_MST.bat (tự lấy MST trong Invoice*.xlsx của thư mục), hoặc KÉO THẢ file Invoice*.xlsx
  / file .txt (mỗi dòng 1 MST) lên Tra_MST.bat. Tra xong .bat tự chạy check_mst.py và mở kết quả.

CHẠY (cùng thư mục với check_hd.py / check_mst.py):
        python3 tra_mst.py                          # MST trong các file Invoice*.xlsx, nguồn vietqr (miễn phí)
        python3 tra_mst.py --ds DanhSach.xlsx       # file danh sách: .xlsx (cột "Mã số thuế"/"MST") hoặc .txt/.csv mỗi dòng 1 MST
        python3 tra_mst.py --cho 2 --lam-moi 0      # giãn 2 giây/mã, tra lại cả mã đã có trong cache
        python3 check_hd.py                         # sau đó chạy check như bình thường

  Nguồn khác (doanhnghiep.vn, CheckMST, ...): truyền URL mẫu có {mst}, API key để trong biến môi trường:
        export MST_API_KEY=...                      # Windows: set MST_API_KEY=...
        python3 tra_mst.py --url "https://doanhnghiep.vn/api/v1/companies/{mst}" --header "Authorization: Bearer {key}"
  Script tự dò các trường tên/địa chỉ/trạng thái thường gặp trong JSON trả về (xem TRUONG bên dưới).
  Nguồn trả tên trường khác thì thêm tên đó vào TRUONG.

KẾT QUẢ: MST_TraCuu.xlsx + cache MST_cache.json (xoá file cache = tra lại từ đầu).
Chỉ cần Python 3.8+ và openpyxl (gọi HTTP bằng thư viện chuẩn).
"""
import argparse, datetime, json, os, re, sys, time, urllib.error, urllib.request

try:                                  # dùng chung hàm đọc file với check_hd.py, máy nào chỉ có check_mst.py thì lấy từ đó
    from check_hd import Loi, chuan_mst, doc_bang, k, s, tim_file
except ImportError:
    from check_mst import Loi, chuan_mst, doc_bang, k, s, tim_file

import openpyxl
from openpyxl.styles import Font, PatternFill

PHIEN_BAN = '1.1 (14/12/2026)'
FILE_RA = 'MST_TraCuu.xlsx'
FILE_CACHE = 'MST_cache.json'
URL_VIETQR = 'https://api.vietqr.io/v2/business/{mst}'

# Tên trường JSON có thể gặp ở các nguồn (không phân biệt hoa/thường, bỏ _ và -)
TRUONG = dict(
    ten=['name', 'ten', 'tencongty', 'companyname', 'tennguoinopthue', 'taxpayername', 'tendoanhnghiep'],
    dc=['address', 'diachi', 'diachitruso', 'registeredaddress', 'diachitrusokinhdoanh'],
    tt=['status', 'trangthai', 'taxstatus', 'trangthaimst', 'tinhtrang'],
    cqt=['taxauthority', 'coquanthue', 'coquanthuequanly', 'cqtquanly'],
    loai=['type', 'loaihinh', 'companytype', 'loaihinhdoanhnghiep'],
)
COT_RA = ['STT', 'Mã số thuế', 'Loại hình', 'Tên người nộp thuế', 'Địa chỉ trụ sở/kinh doanh',
          'Cơ quan thuế quản lý', 'Trạng thái MST', 'Thời gian cập nhật']
KHONG_THAY = 'Không tìm thấy'


def hop_le(m):
    """MST 10 số, 10-3 (chi nhánh) hoặc 12 số (cá nhân theo CCCD)."""
    return bool(re.fullmatch(r'\d{10}(-\d{3})?|\d{12}', m))


def lay_truong(obj, ten_truong):
    """Tìm giá trị chữ đầu tiên có khoá thuộc ten_truong, duyệt cả dict lồng nhau."""
    if isinstance(obj, dict):
        for key, v in obj.items():
            if re.sub(r'[_\-\s]', '', str(key)).lower() in ten_truong and isinstance(v, (str, int)) and s(v):
                return s(v)
        for v in obj.values():
            if isinstance(v, (dict, list)):
                r = lay_truong(v, ten_truong)
                if r: return r
    elif isinstance(obj, list):
        for v in obj:
            r = lay_truong(v, ten_truong)
            if r: return r
    return ''


def goi_api(url, headers, timeout, so_lan=4):
    """Trả (json hoặc None nếu 404). Thử lại khi 429/5xx/mất mạng, chờ tăng dần."""
    cho = 2
    for lan in range(so_lan):
        try:
            req = urllib.request.Request(url, headers={'Accept': 'application/json', 'User-Agent': 'tra_mst/1.0', **headers})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return json.loads(r.read().decode('utf-8'))
        except urllib.error.HTTPError as e:
            if e.code == 404: return None
            if e.code in (401, 403): raise Loi(f'API từ chối ({e.code}): kiểm tra API key / gói dịch vụ')
            if e.code != 429 and e.code < 500: raise
            loi = f'HTTP {e.code}'
            cho = max(cho, int(e.headers.get('Retry-After') or 0))
        except (urllib.error.URLError, TimeoutError) as e:
            loi = str(getattr(e, 'reason', e))
        if lan < so_lan - 1:
            print(f'    {loi}, chờ {cho}s rồi thử lại...')
            time.sleep(cho); cho *= 2
    raise RuntimeError(loi)


def tra_1(m, url_mau, headers, timeout):
    data = goi_api(url_mau.format(mst=m), headers, timeout)
    # vietqr: {"code": "00", "data": {...}} ; mã khác "00" = không có
    if data is None or (isinstance(data, dict) and 'code' in data and str(data['code']) not in ('00', '0', '200')):
        return dict(ten='', dc='', tt=KHONG_THAY, cqt='', loai='')
    kq = {key: lay_truong(data, set(v)) for key, v in TRUONG.items()}
    if not kq['ten'] and not kq['dc']: kq['tt'] = kq['tt'] or KHONG_THAY
    return kq


def doc_ds(path):
    if path.lower().endswith(('.txt', '.csv')):
        with open(path, encoding='utf-8-sig') as f:
            return [x.split(',')[0] for x in f.read().splitlines()]
    return [r['mst'] for r in doc_bang(path, dict(mst=['Mã số thuế', 'MST', 'Ma so thue']))]


def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='Tra cứu hàng loạt MST qua API -> MST_TraCuu.xlsx')
    ap.add_argument('hoa_don', nargs='*', help='file hoá đơn (mặc định: các file Invoice*/HoaDon* trong thư mục); '
                    'file .txt/.csv thì coi là danh sách MST như --ds')
    ap.add_argument('--ds', help='file danh sách MST (.xlsx có cột "Mã số thuế"/"MST", hoặc .txt/.csv)')
    ap.add_argument('--url', default=URL_VIETQR, help='URL mẫu có {mst} (mặc định vietqr miễn phí)')
    ap.add_argument('--header', action='append', default=[], help='"Tên: giá trị", {key} = biến môi trường MST_API_KEY')
    ap.add_argument('--cho', type=float, default=1.0, help='giây chờ giữa 2 lần gọi (mặc định 1)')
    ap.add_argument('--lam-moi', type=int, default=30, help='tra lại mã trong cache cũ hơn N ngày (0 = tra lại hết)')
    ap.add_argument('--toi-da', type=int, default=0, help='tối đa bao nhiêu lần gọi API lần này (0 = không giới hạn)')
    ap.add_argument('--timeout', type=float, default=15)
    ap.add_argument('--ra', default=FILE_RA)
    a = ap.parse_args()
    print(f'Tra MST {PHIEN_BAN}')
    ds_txt = [f for f in a.hoa_don if f.lower().endswith(('.txt', '.csv'))]
    if ds_txt and not a.ds:
        a.ds = ds_txt[0]
    a.hoa_don = [f for f in a.hoa_don if f not in ds_txt]
    try:
        key = os.environ.get('MST_API_KEY', '')
        headers = {}
        for h in a.header:
            if ':' not in h: raise Loi(f'--header phải có dạng "Tên: giá trị": {h}')
            if '{key}' in h and not key: raise Loi('Thiếu biến môi trường MST_API_KEY')
            n, v = h.split(':', 1)
            headers[n.strip()] = v.strip().replace('{key}', key)

        # danh sách MST
        if a.ds:
            tho = doc_ds(a.ds); print(f'  Danh sách: {os.path.basename(a.ds)}')
        else:
            fs = a.hoa_don or tim_file(os.getcwd())[0]
            if not fs: raise Loi('Không thấy file hoá đơn (Invoice*/HoaDon*). Dùng --ds <file danh sách>.')
            tho = []
            for f in fs:
                tho += [r['mst'] for r in doc_bang(f, dict(mst='Mã số thuế'))]
                print(f'  Hoá đơn: {os.path.basename(f)}')
        ds, sai = [], []
        for x in tho:
            m = chuan_mst(x) if s(x) else ''
            if not m or m in ds or m in sai: continue
            (ds if hop_le(m) else sai).append(m)
        print(f'  {len(ds)} MST hợp lệ (đã bỏ trùng)' + (f', {len(sai)} MST sai định dạng: {", ".join(sai[:5])}' if sai else ''))

        # cache
        cache = {}
        if os.path.exists(FILE_CACHE):
            with open(FILE_CACHE, encoding='utf-8') as f: cache = json.load(f)
        han = datetime.datetime.now() - datetime.timedelta(days=a.lam_moi)
        can_tra = [m for m in ds if m not in cache or a.lam_moi == 0
                   or datetime.datetime.fromisoformat(cache[m]['luc']) < han]
        if a.toi_da: can_tra = can_tra[:a.toi_da]
        print(f'  Cache: {len(ds) - len(can_tra)} mã dùng lại, {len(can_tra)} mã cần gọi API'
              + (f' (~{len(can_tra) * a.cho / 60:.0f} phút)' if len(can_tra) * a.cho > 60 else ''))

        loi = {}
        try:
            for i, m in enumerate(can_tra, 1):
                try:
                    kq = tra_1(m, a.url, headers, a.timeout)
                    cache[m] = dict(kq, luc=datetime.datetime.now().isoformat(timespec='seconds'))
                    print(f'  [{i}/{len(can_tra)}] {m}: {kq["ten"] or kq["tt"]}')
                except (RuntimeError, urllib.error.HTTPError, ValueError) as e:
                    loi[m] = str(e); print(f'  [{i}/{len(can_tra)}] {m}: LỖI {e}')
                if i % 20 == 0:   # lưu dần, ngắt giữa chừng không mất kết quả
                    with open(FILE_CACHE, 'w', encoding='utf-8') as f: json.dump(cache, f, ensure_ascii=False, indent=1)
                if i < len(can_tra): time.sleep(a.cho)
        except KeyboardInterrupt:
            print('\n  Dừng giữa chừng: đã lưu những mã tra xong, chạy lại sẽ tra tiếp.')
        finally:
            with open(FILE_CACHE, 'w', encoding='utf-8') as f: json.dump(cache, f, ensure_ascii=False, indent=1)

        # ghi file theo đúng cột MST.xlsx
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Tra cứu MST'
        ws.append(COT_RA)
        for c in ws[1]: c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='DDEBF7')
        vang = PatternFill('solid', fgColor='FFF2CC')
        for i, m in enumerate(ds, 1):
            t = cache.get(m)
            if t: row = [i, m, t['loai'], t['ten'], t['dc'], t['cqt'], t['tt'], t['luc'].replace('T', ' ')]
            else: row = [i, m, '', '', '', '', f'Lỗi tra cứu: {loi.get(m, "chưa tra")}', '']
            ws.append(row)
            ws.cell(ws.max_row, 2).number_format = '@'
            if not row[3]:
                for c in ws[ws.max_row]: c.fill = vang
        for col, w in zip('ABCDEFGH', (6, 16, 10, 45, 60, 28, 22, 20)): ws.column_dimensions[col].width = w
        ws.freeze_panes = 'A2'
        try:
            wb.save(a.ra)
        except PermissionError:
            raise Loi(f'Không ghi được {a.ra} (đang mở?). Đóng file rồi chạy lại.')
    except Loi as e:
        print(f'\nLỖI: {e}'); sys.exit(1)

    co = sum(1 for m in ds if cache.get(m, {}).get('ten'))
    print(f'\nXong: {a.ra} - {co}/{len(ds)} MST có kết quả, {len(loi)} lỗi gọi API'
          + (', chạy lại để tra tiếp các mã lỗi' if loi else '') + '. Tiếp theo: python check_mst.py (hoặc check_hd.py)')


if __name__ == '__main__':
    main()
