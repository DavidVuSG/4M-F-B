# -*- coding: utf-8 -*-
"""
Kiem tra doi tru cong no phai thu theo hoa don (131) va tao file import MISA
Nghiep vu khac (NVK) xu ly chenh lech le (1, 2 dong...).

Dau vao (trong thu muc):
  Chi_tiet_cong_no_phai_thu_theo_hoa_don*.xlsx  (MISA: Chi tiet cong no phai thu theo hoa don, TK 131)

Quy tac (giong cach lam quy 2 - SoNVK.xlsx):
  - Chung tu ghi No 131 (bill/hoa don, UNC hoan tien...) con phai thu > 0 va <= NGUONG:
        thu thieu le  ->  No 8111 / Co 131   
  - Chung tu thu (NTTK/PT...) con du chua doi tru (con phai thu < 0) va |x| <= NGUONG:
        thu du le     ->  No 131 / Co 711    
  - Tao 2 chung tu NVK: 1 thu du, 1 thu thieu (khong chia POS), khoan muc HOS_22.
  - Chenh lech > NGUONG: KHONG dua vao import, liet ke de xem xet.
  - Chung tu sau thang xu ly (vd 01/12) bo qua.

Sau khi import NVK vao MISA: vao Doi tru chung tu 131, doi tru tung dong NVK voi
dung bill / phieu thu ghi trong cot "Dien giai (Hach toan)".

Chay:
  python xu_ly_chenh_lech_cong_no.py [THU_MUC] [--thang 11/2026] [--nguong 20]
                                     [--so 7] [--ngay 30/11/2026]
"""
import sys, os, re, glob, argparse, calendar
from datetime import datetime
from itertools import combinations

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

H_NVK = ['Ngày chứng từ (*)', 'Ngày hạch toán (*)', 'Số chứng từ (*)', 'Mã thống kê',
         'Mã đối tượng Nợ', 'Mã đối tượng Có', 'TK Nợ (*)', 'TK Có (*)', 'Số tiền',
         'Diễn giải', 'Diễn giải (Hạch toán)', 'Mã khoản mục chi phí', 'Mã đơn vị',
         'Loại nghiệp vụ', 'Hạn thanh toán', 'Loại tiền', 'Tỷ giá', 'Số tiền quy đổi',
         'Nghiệp vụ', 'Mã nhân viên', 'Số TK ngân hàng', 'Tên ngân hàng',
         'Số khế ước đi vay', 'Số khế ước cho vay', 'Mã đối tượng THCP', 'Mã công trình',
         'Số đơn đặt hàng', 'Số đơn mua hàng', 'Số hợp đồng mua', 'Số hợp đồng bán',
         'CP không hợp lý', 'Hạch toán gộp nhiều hóa đơn', 'Diễn giải thuế', 'Có hóa đơn',
         'Loại thuế', 'Giá trị HHDV chưa thuế', 'Giá trị HHDV chưa thuế quy đổi',
         '% thuế GTGT', '% thuế suất KHAC', 'Tiền thuế GTGT', 'Tiền thuế GTGT quy đổi',
         'TK thuế GTGT', 'Ngày hóa đơn', 'Số hóa đơn', 'Mẫu số HĐ', 'Ký hiệu HĐ',
         'Nhóm HHDV mua vào', 'Mã đối tượng thuế', 'Tên đối tượng thuế',
         'Mã số thuế đối tượng thuế']
W_NVK = [16.4, 17.8, 15, 13.6, 13, 11.8, 11.5, 9.3, 11, 50.1, 40, 13.4, 11.8, 14.8]
DMY = '[$-14C09]dd/mm/yyyy;@'
ACC = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)'
VANG = PatternFill('solid', fgColor='FFFFFF00')
XAM = PatternFill('solid', fgColor='FFD9E1F2')
BILL_RE = re.compile(r'^P\d{7}$')
KHOAN_MUC = 'HOS_22'   # ma khoan muc chi phi cho moi dong NVK chenh lech


def tim_file(thu_muc, mau):
    fs = [f for f in glob.glob(os.path.join(thu_muc, '*.xlsx'))
          if re.match(mau, os.path.basename(f), re.I) and not os.path.basename(f).startswith('~$')]
    return sorted(fs, key=os.path.getmtime)[-1] if fs else None


def doc_cong_no(path):
    raw = pd.read_excel(path, header=None)
    hdr = next(i for i in range(15) if str(raw.iat[i, 0]).strip() == 'Mã khách hàng')
    df = pd.read_excel(path, header=hdr)
    df.columns = [str(c).strip() for c in df.columns]
    df = df[df['Mã khách hàng'].astype(str).str.match(r'^KH_')].copy()
    df['Ngày hạch toán'] = pd.to_datetime(df['Ngày hạch toán'])
    df['Số chứng từ'] = df['Số chứng từ'].astype(str).str.strip()
    df['Diễn giải'] = df['Diễn giải'].fillna('').astype(str)
    for c in ['Giá trị hóa đơn', 'Trả lại/giảm giá', 'CK thanh toán/giảm trừ khác',
              'Số đã thu', 'Số còn phải thu']:
        df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0).round(0).astype('int64')
    df['KH'] = df['Mã khách hàng']
    df['POS'] = 'POS0' + df['KH'].str[-2:]
    df['Loại CT'] = df['Số chứng từ'].map(
        lambda s: 'Bill' if BILL_RE.match(s) else s.split('/')[0] if '/' in s else re.sub(r'\d.*', '', s))
    return df


def goi_y_doi_tru(df_thang, nguong=20):
    """NVK da ghi No 131 (vd NVK2611/06 'khach chuyen du') con treo: tim to hop phieu thu
    du cung POS, ngay <= ngay NVK, co tong = so tien NVK."""
    out = []
    no = df_thang[(df_thang['Số còn phải thu'] > 0) & (df_thang['Loại CT'] != 'Bill')
                  & df_thang['Số chứng từ'].str.startswith('NVK')]
    for _, r in no.iterrows():
        du = df_thang[(df_thang['KH'] == r['KH']) & (df_thang['Số còn phải thu'] < 0)
                      & (df_thang['Ngày hạch toán'] <= r['Ngày hạch toán'])]
        items = [(x['Số chứng từ'], -x['Số còn phải thu']) for _, x in du.iterrows()]
        can = r['Số còn phải thu']
        best = None
        for k in range(1, min(len(items), 8) + 1):
            for comb in combinations(items, k):
                s = sum(v for _, v in comb)
                if best is None or abs(s - can) < abs(best[0] - can):
                    best = (s, comb)
                if s == can:
                    break
            if best and best[0] == can:
                break
        khop = best is not None and abs(best[0] - can) <= nguong
        out.append({'POS': r['POS'], 'Chứng từ treo': r['Số chứng từ'],
                    'Diễn giải': r['Diễn giải'], 'Còn treo': can,
                    'Đối trừ với phiếu thu': (', '.join(f'{c} ({v:,})' for c, v in best[1]) if khop
                                              else 'Không tìm được phiếu thu dư khớp số tiền - kiểm tra tay'),
                    'Tổng phiếu thu': best[0] if khop else None,
                    'Lệch sau đối trừ': best[0] - can if khop else None})
    return pd.DataFrame(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('thu_muc', nargs='?', default=os.path.dirname(os.path.abspath(__file__)))
    ap.add_argument('--thang', help='mm/yyyy (mặc định: tháng có nhiều chứng từ nhất)')
    ap.add_argument('--nguong', type=int, default=20, help='ngưỡng lệch lẻ (đ), mặc định 20')
    ap.add_argument('--so', type=int, help='số NVK bắt đầu, vd 7 -> NVK2611/07')
    ap.add_argument('--ngay', help='ngày chứng từ dd/mm/yyyy (mặc định: cuối tháng)')
    a = ap.parse_args()

    f = tim_file(a.thu_muc, r'^Chi_tiet_cong_no_phai_thu_theo_hoa_don')
    if not f:
        sys.exit('Không thấy file Chi_tiet_cong_no_phai_thu_theo_hoa_don*.xlsx')
    print('Đọc', os.path.basename(f))
    df = doc_cong_no(f)

    if a.thang:
        m, y = map(int, a.thang.split('/'))
    else:
        p = df['Ngày hạch toán'].dt.to_period('M').value_counts().idxmax()
        m, y = p.month, p.year
    ngay = (datetime.strptime(a.ngay, '%d/%m/%Y') if a.ngay
            else datetime(y, m, calendar.monthrange(y, m)[1]))
    yymm = f'{y % 100:02d}{m:02d}'

    so = a.so
    if so is None:
        da_dung = [int(x) for x in df['Số chứng từ'].str.extract(rf'^NVK{yymm}/(\d+)$')[0].dropna()]
        goi_y = max(da_dung, default=0) + 1
        if sys.stdin.isatty():
            s = input(f'Số NVK bắt đầu (NVK{yymm}/..) [Enter = {goi_y:02d}]: ').strip()
            so = int(s) if s else goi_y
        else:
            so = goi_y
    nguong = a.nguong

    th = df[(df['Ngày hạch toán'].dt.month == m) & (df['Ngày hạch toán'].dt.year == y)].copy()
    sau = df[df['Ngày hạch toán'] > ngay]
    cl = th[th['Số còn phải thu'] != 0].copy()
    cl['Hướng'] = cl['Số còn phải thu'].map(lambda v: 'Thu thiếu' if v > 0 else 'Thu dư')
    cl['|Lệch|'] = cl['Số còn phải thu'].abs()
    le = cl[cl['|Lệch|'] <= nguong].sort_values(['POS', 'Hướng', 'Ngày hạch toán', 'Số chứng từ'])
    lon = cl[cl['|Lệch|'] > nguong].sort_values(['POS', 'Ngày hạch toán'])

    # ---- Tao dong NVK: 2 chung tu (thu du, thu thieu), khong chia theo POS.
    # Moi dong van giu ma doi tuong KH_LEPxx de doi tru 131 dung khach.
    rows, so_ct = [], so
    for huong in ['Thu dư', 'Thu thiếu']:
        g = le[le['Hướng'] == huong].sort_values(['Ngày hạch toán', 'POS', 'Số chứng từ'])
        if g.empty:
            continue
        sct = f'NVK{yymm}/{so_ct:02d}'
        so_ct += 1
        for _, r in g.iterrows():
            v, kh = int(r['|Lệch|']), r['KH']
            if huong == 'Thu thiếu':
                tk_no, tk_co = '8111', '131'
                dg = f'Chênh lệch thanh toán tiền bán hàng tháng {m:02d}/{y} (thu thiếu lẻ)'
                dght = f'{r["Số chứng từ"]} ngày {r["Ngày hạch toán"]:%d/%m} thu thiếu {v}đ'
            else:
                tk_no, tk_co = '131', '711'
                dg = f'Chênh lệch thanh toán tiền bán hàng tháng {m:02d}/{y} (thu dư lẻ)'
                dght = f'{r["Số chứng từ"]} ngày {r["Ngày hạch toán"]:%d/%m} thu dư {v}đ'
            rows.append([ngay, ngay, sct, None, kh, kh, tk_no, tk_co, v, dg, dght,
                         KHOAN_MUC, None, 'Khác'])

    # ---- Tong hop kiem tra theo POS
    th_bill = th[th['Loại CT'] == 'Bill']
    tong = []
    for pos, g in th.groupby('POS'):
        b = g[g['Loại CT'] == 'Bill']
        c = cl[cl['POS'] == pos]
        tong.append({
            'POS': pos, 'Mã KH': g['KH'].iat[0], 'Số bill': len(b),
            'Bill đã thu đủ': int((b['Số còn phải thu'] == 0).sum()),
            'Bill lệch lẻ': int(((b['Số còn phải thu'] != 0) & (b['Số còn phải thu'].abs() <= nguong)).sum()),
            'Bill lệch lớn': int((b['Số còn phải thu'].abs() > nguong).sum()),
            'Bill chưa thu đồng nào': int(((b['Số đã thu'] == 0) & (b['Số còn phải thu'] > 0)).sum()),
            'Thu thiếu lẻ (8111)': int(c[(c['Hướng'] == 'Thu thiếu') & (c['|Lệch|'] <= nguong)]['|Lệch|'].sum()),
            'Thu dư lẻ (711)': int(c[(c['Hướng'] == 'Thu dư') & (c['|Lệch|'] <= nguong)]['|Lệch|'].sum()),
            'Lệch lớn còn phải thu (+)': int(c[(c['Hướng'] == 'Thu thiếu') & (c['|Lệch|'] > nguong)]['Số còn phải thu'].sum()),
            'Lệch lớn thu dư (-)': int(c[(c['Hướng'] == 'Thu dư') & (c['|Lệch|'] > nguong)]['Số còn phải thu'].sum()),
            'Còn phải thu tháng (sổ)': int(g['Số còn phải thu'].sum()),
        })
    tong = pd.DataFrame(tong)
    tong['Còn lại sau NVK'] = tong['Còn phải thu tháng (sổ)'] - tong['Thu thiếu lẻ (8111)'] + tong['Thu dư lẻ (711)']
    tong.loc[len(tong)] = ['Tổng cộng', ''] + [tong[c].sum() for c in tong.columns[2:]]

    gy = goi_y_doi_tru(th, nguong)

    # ---- Ghi file
    out = os.path.join(a.thu_muc, f'IMPORT_NVK_ChenhLech_{m:02d}{y}.xlsx')
    wb = Workbook()
    ws = wb.active
    ws.title = 'NVK'
    ws['A1'] = 'Voucher'
    ws['A1'].font = Font(bold=True)
    ws['I2'] = f'=SUBTOTAL(9,I4:I{max(4, len(rows) + 3)})'
    ws['I2'].number_format = ACC
    for j, h in enumerate(H_NVK, 1):
        c = ws.cell(3, j, h)
        c.fill, c.font = VANG, Font(bold=True)
        c.number_format = DMY if j == 1 else ACC if j == 9 else '@'
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (1, 2):
                c.number_format = DMY
            elif j == 9:
                c.number_format = '#,##0'
    for j, w in enumerate(W_NVK, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'B4'
    ws.auto_filter.ref = f'A3:{get_column_letter(len(H_NVK))}{max(4, len(rows) + 3)}'

    def sheet_df(ten, d, rong=None):
        s = wb.create_sheet(ten)
        if d is None or d.empty:
            s['A1'] = '(không có)'
            return s
        for j, h in enumerate(d.columns, 1):
            c = s.cell(1, j, h)
            c.fill, c.font = XAM, Font(bold=True)
            c.alignment = Alignment(wrap_text=True, vertical='center')
        for i, r in enumerate(d.itertuples(index=False), 2):
            for j, v in enumerate(r, 1):
                if isinstance(v, pd.Timestamp):
                    v = v.to_pydatetime()
                c = s.cell(i, j, v)
                if isinstance(v, datetime):
                    c.number_format = 'dd/mm/yyyy'
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    c.number_format = '#,##0;-#,##0;0'
        for j, h in enumerate(d.columns, 1):
            w = (rong or {}).get(h) or min(60, max(10, len(str(h)) + 2,
                     *(len(str(x)) + 2 for x in d.iloc[:, j - 1].head(200))))
            s.column_dimensions[get_column_letter(j)].width = w
        s.freeze_panes = 'A2'
        s.auto_filter.ref = s.dimensions
        return s

    sheet_df('Tong quan', tong)
    cot = ['POS', 'Mã khách hàng', 'Ngày hạch toán', 'Số chứng từ', 'Loại CT', 'Diễn giải',
           'Giá trị hóa đơn', 'CK thanh toán/giảm trừ khác', 'Số đã thu', 'Số còn phải thu', 'Hướng']
    le2 = le[cot].copy()
    so_map = {}
    for r in rows:
        so_map[r[10].split(' ngày ')[0]] = r[2]
    le2['Số NVK'] = le2['Số chứng từ'].map(so_map)
    sheet_df('Chi tiet le (NVK)', le2)
    lon2 = lon[cot].copy()
    lon2['Gợi ý'] = lon2.apply(goi_y_lon, axis=1)
    sheet_df('Can xem xet (lon)', lon2, {'Diễn giải': 60, 'Gợi ý': 70})
    sheet_df('Goi y doi tru', gy, {'Đối trừ với phiếu thu': 70, 'Diễn giải': 55})
    if not sau.empty:
        s2 = sau[sau['Số còn phải thu'] != 0][cot[:-1]]
        sheet_df('Sau thang (bo qua)', s2)

    try:
        wb.save(out)
    except PermissionError:
        sys.exit(f'Không ghi được {out} - hãy đóng file trong Excel rồi chạy lại.')

    # ---- In ket qua
    print(f'\nTháng {m:02d}/{y}: {len(th_bill)} bill, {int((th_bill["Số còn phải thu"] == 0).sum())} bill đã thu đủ.')
    print(f'Chứng từ còn lệch: {len(cl)}  (lẻ <= {nguong}đ: {len(le)}, lớn: {len(lon)})')
    print(f'  Thu thiếu lẻ -> Nợ 8111/Có 131: {int(le[le["Hướng"] == "Thu thiếu"]["|Lệch|"].sum()):,}đ '
          f'({int((le["Hướng"] == "Thu thiếu").sum())} dòng)')
    print(f'  Thu dư lẻ    -> Nợ 131/Có 711 : {int(le[le["Hướng"] == "Thu dư"]["|Lệch|"].sum()):,}đ '
          f'({int((le["Hướng"] == "Thu dư").sum())} dòng)')
    if rows:
        print(f'  Số NVK: NVK{yymm}/{so:02d} -> NVK{yymm}/{so_ct - 1:02d}, ngày {ngay:%d/%m/%Y}')
    print(f'Lệch lớn cần xem xét: {len(lon)} chứng từ (sheet "Can xem xet (lon)")')
    print('->', out)


def goi_y_lon(r):
    v, dg, ct = r['Số còn phải thu'], r['Diễn giải'], r['Số chứng từ']
    if ct.startswith('NVK') and v > 0:
        return 'NVK đã ghi Nợ 131 nhưng chưa đối trừ - xem sheet "Goi y doi tru"'
    if v < 0 and re.search(r'2 lần|hai lần', dg, re.I):
        return 'Khách thanh toán 2 lần: hoàn tiền (Nợ 131/Có 112) hoặc ghi nhận 711 nếu không hoàn được'
    if v < 0 and re.search(r'dư|thừa', dg, re.I):
        return 'Khách trả dư: hoàn tiền hoặc ghi nhận 711 (như NVK "khách chuyển dư")'
    if v < 0:
        return 'Phiếu thu còn dư chưa đối trừ: kiểm tra bill cùng POS còn thiếu / khách chuyển dư'
    if r['Loại CT'] == 'Bill' and r['Số đã thu'] == 0:
        return 'Bill chưa thu đồng nào'
    if r['Loại CT'] == 'Bill':
        return 'Bill thu thiếu: kiểm tra voucher/thẻ thành viên (CK giảm trừ), marketing hoặc tiền chưa về'
    return 'Kiểm tra chứng từ'


if __name__ == '__main__':
    main()
