# -*- coding: utf-8 -*-
"""
Xu ly chenh lech cong no phai thu theo hoa don (TK 131) cuoi thang bang NVK.

Dau vao (trong thu muc):
  Chi_tiet_cong_no_phai_thu_theo_hoa_don*.xlsx  (MISA: Chi tiet cong no phai thu theo hoa don, TK 131)

Moi chung tu trong thang con "So con phai thu" khac 0:
  - Thu thieu (con phai thu > 0)  ->  No 8111 / Co 131
  - Thu du    (con phai thu < 0)  ->  No 131  / Co 711
Tao 2 chung tu NVK (1 thu du, 1 thu thieu), khong chia POS, khoan muc HOS_22.
Moi POS cong don thanh 1 dong / chung tu, giu ma doi tuong KH_LEPxx de doi tru 131 dung khach.

NVK da ghi No 131 truoc do (vd NVK2611/06 "khach chuyen du", da ghi Co 711) ma chua doi tru:
khong ghi them, ma doi tru voi phieu thu du cung khach (sheet "Doi tru NVK cu"),
chi phan con lai moi dua vao NVK moi -> tranh ghi 711 hai lan.

Sau khi import: vao Doi tru chung tu 131, doi tru dong NVK cua tung POS voi cac chung tu
liet ke o sheet "Chi tiet" (cot So NVK).

Chay:
  python xu_ly_chenh_lech_cong_no.py [THU_MUC] [--thang 11/2026] [--so 7] [--ngay 30/11/2026]
                                     [--nguong N]   (tuy chon: chi lay chenh lech <= N dong)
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
W_NVK = [16.4, 17.8, 15, 13.6, 13, 11.8, 11.5, 9.3, 12, 50.1, 45, 13.4, 11.8, 14.8]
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
    for c in ['Giá trị hóa đơn', 'CK thanh toán/giảm trừ khác', 'Số đã thu', 'Số còn phải thu']:
        df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0).round(0).astype('int64')
    df['KH'] = df['Mã khách hàng']
    df['POS'] = 'POS0' + df['KH'].str[-2:]
    return df.reset_index(drop=True)


def doi_tru_nvk_cu(cl):
    """NVK cu (No 131) con treo: doi tru voi phieu thu du cung khach, ngay <= ngay NVK.
    Uu tien to hop khop dung so tien, neu khong thi tru dan tu phieu lon nhat.
    Tra ve (bang doi tru, cac chung tu con lech sau khi doi tru)."""
    cl = cl.copy()
    out = []
    treo = cl[(cl['Số còn phải thu'] > 0) & cl['Số chứng từ'].str.startswith('NVK')]
    for i, r in treo.iterrows():
        du = cl[(cl['KH'] == r['KH']) & (cl['Số còn phải thu'] < 0)
                & (cl['Ngày hạch toán'] <= r['Ngày hạch toán'])]
        items = [(j, -int(v)) for j, v in du['Số còn phải thu'].items()]
        can = int(r['Số còn phải thu'])
        chon = None
        for k in range(1, min(len(items), 8) + 1):
            chon = next((c for c in combinations(items, k) if sum(v for _, v in c) == can), None)
            if chon:
                break
        if not chon:
            chon = sorted(items, key=lambda x: -x[1])
        con = can
        for j, v in chon:
            if con <= 0:
                break
            tru = min(v, con)
            out.append({'POS': r['POS'], 'NVK cũ (Nợ 131)': r['Số chứng từ'],
                        'Diễn giải NVK cũ': r['Diễn giải'], 'Số tiền NVK cũ': can,
                        'Đối trừ với phiếu thu': cl.at[j, 'Số chứng từ'],
                        'Phiếu thu còn dư': v, 'Số đối trừ': tru})
            cl.at[j, 'Số còn phải thu'] += tru
            con -= tru
        cl.at[i, 'Số còn phải thu'] = con
    return pd.DataFrame(out), cl[cl['Số còn phải thu'] != 0]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('thu_muc', nargs='?', default=os.path.dirname(os.path.abspath(__file__)))
    ap.add_argument('--thang', help='mm/yyyy (mặc định: tháng có nhiều chứng từ nhất)')
    ap.add_argument('--nguong', type=int, help='chỉ lấy chênh lệch <= N đồng (mặc định: lấy hết)')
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

    th = df[(df['Ngày hạch toán'].dt.month == m) & (df['Ngày hạch toán'].dt.year == y)]
    sau = df[(df['Ngày hạch toán'] > ngay) & (df['Số còn phải thu'] != 0)]
    cl0 = th[th['Số còn phải thu'] != 0]
    dt_cu, cl = doi_tru_nvk_cu(cl0)
    cl = cl.copy()
    cl['Hướng'] = cl['Số còn phải thu'].map(lambda v: 'Thu thiếu' if v > 0 else 'Thu dư')
    cl['Số tiền'] = cl['Số còn phải thu'].abs()
    bo = cl[cl['Số tiền'] > a.nguong] if a.nguong is not None else cl.iloc[0:0]
    cl = cl.drop(bo.index)

    # ---- 2 chung tu: thu du (131/711), thu thieu (8111/131)
    rows, so_ct, so_cua = [], so, {}
    for huong in ['Thu dư', 'Thu thiếu']:
        g = cl[cl['Hướng'] == huong].sort_values(['Ngày hạch toán', 'POS', 'Số chứng từ'])
        if g.empty:
            continue
        sct = f'NVK{yymm}/{so_ct:02d}'
        so_ct += 1
        if huong == 'Thu thiếu':
            tk_no, tk_co, chu = '8111', '131', 'thu thiếu'
        else:
            tk_no, tk_co, chu = '131', '711', 'thu dư'
        dg = f'Chênh lệch thanh toán tiền bán hàng tháng {m:02d}/{y} ({chu})'
        for (pos, kh), gp in g.groupby(['POS', 'KH']):   # 1 dong / POS: cong don
            rows.append([ngay, ngay, sct, pos, kh, kh, tk_no, tk_co, int(gp['Số tiền'].sum()), dg,
                         f'Chênh lệch thanh toán T{m:02d}.{y} - {pos}', KHOAN_MUC, pos, 'Khác'])
            for i in gp.index:
                so_cua[i] = sct

    # ---- Tong quan theo POS
    tong = []
    for pos, g in th.groupby('POS'):
        b = g[g['Số chứng từ'].str.match(BILL_RE)]
        c = cl[cl['POS'] == pos]
        tong.append({
            'POS': pos, 'Mã KH': g['KH'].iat[0], 'Số bill': len(b),
            'Bill đã thu đủ': int((b['Số còn phải thu'] == 0).sum()),
            'Bill còn lệch': int((b['Số còn phải thu'] != 0).sum()),
            'Còn phải thu (sổ)': int(g['Số còn phải thu'].sum()),
            'Đối trừ NVK cũ': int(dt_cu[dt_cu['POS'] == pos]['Số đối trừ'].sum()) if len(dt_cu) else 0,
            'Thu thiếu (8111)': int(c[c['Hướng'] == 'Thu thiếu']['Số tiền'].sum()),
            'Thu dư (711)': int(c[c['Hướng'] == 'Thu dư']['Số tiền'].sum()),
            'Còn lại sau NVK': int(bo[bo['POS'] == pos]['Số còn phải thu'].sum()),
        })
    tong = pd.DataFrame(tong)
    tong.loc[len(tong)] = ['Tổng cộng', ''] + [tong[c].sum() for c in tong.columns[2:]]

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
            return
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
                     *(len(str(x)) + 2 for x in d.iloc[:, j - 1].head(300))))
            s.column_dimensions[get_column_letter(j)].width = w
        s.freeze_panes = 'A2'
        s.auto_filter.ref = s.dimensions

    cot = ['POS', 'Mã khách hàng', 'Ngày hạch toán', 'Số chứng từ', 'Diễn giải',
           'Giá trị hóa đơn', 'CK thanh toán/giảm trừ khác', 'Số đã thu', 'Số còn phải thu']
    ct = cl[cot + ['Hướng', 'Số tiền']].copy()
    ct['Số NVK'] = [so_cua.get(i) for i in ct.index]
    sheet_df('Tong quan', tong)
    sheet_df('Chi tiet', ct.sort_values(['Hướng', 'Số tiền', 'POS'], ascending=[True, False, True]),
             {'Diễn giải': 60})
    sheet_df('Doi tru NVK cu', dt_cu, {'Diễn giải NVK cũ': 55})
    if len(bo):
        sheet_df('Khong dua vao (> nguong)', bo[cot], {'Diễn giải': 60})
    if not sau.empty:
        sheet_df('Sau thang (bo qua)', sau[cot], {'Diễn giải': 60})

    try:
        wb.save(out)
    except PermissionError:
        sys.exit(f'Không ghi được {out} - hãy đóng file trong Excel rồi chạy lại.')

    tt, td = cl[cl['Hướng'] == 'Thu thiếu'], cl[cl['Hướng'] == 'Thu dư']
    print(f'\nTháng {m:02d}/{y}: {len(cl0)} chứng từ còn lệch trên sổ 131.')
    if len(dt_cu):
        print(f'  Đối trừ NVK cũ với phiếu thu dư: {int(dt_cu["Số đối trừ"].sum()):,}đ '
              f'({dt_cu["POS"].nunique()} POS, sheet "Doi tru NVK cu")')
    print(f'  Thu dư    -> Nợ 131/Có 711  : {int(td["Số tiền"].sum()):,}đ ({len(td)} dòng)')
    print(f'  Thu thiếu -> Nợ 8111/Có 131 : {int(tt["Số tiền"].sum()):,}đ ({len(tt)} dòng)')
    if rows:
        print(f'  Số NVK: NVK{yymm}/{so:02d} -> NVK{yymm}/{so_ct - 1:02d}, ngày {ngay:%d/%m/%Y}, '
              f'khoản mục {KHOAN_MUC}')
    if len(bo):
        print(f'  Không đưa vào (> {a.nguong:,}đ): {len(bo)} chứng từ')
    print('->', out)


if __name__ == '__main__':
    main()
