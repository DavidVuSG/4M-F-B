# -*- coding: utf-8 -*-
"""
Bao cao viec can lam tu So chi tiet cong no phai thu theo hoa don (TK 131, MISA).

Moi lan co file Chi_tiet_cong_no_phai_thu_theo_hoa_don*.xlsx moi, chay script nay de biet:
  - Bill nao doi tru duoc voi phieu thu nao (phieu thu con du khop tong bill chua thu cua 1 ngay)
  - Bill nao con thieu / chua thu -> di thu khach hoac kiem tra tien ve
  - Phieu thu nao du -> hoan khach / 711
  - Chung tu khac (hoa don ban hang S..., UNC hoan tien...) con treo
  - Lech le (<= LE dong) -> de NVK cuoi thang (xu_ly_chenh_lech_cong_no.py)
va ghi NHAT KY cap nhat: moi lan chay luu anh chup so con phai thu (CongNo_snapshot.json),
lan sau so sanh -> biet chung tu nao da doi tru xong / moi phat sinh ke tu lan cap nhat truoc.

Chay:  python bao_cao_cong_no.py [THU_MUC] [--le 1000] [--cho 2]
  --le   : chenh lech <= so nay coi la le (mac dinh 1000d)
  --cho  : so ngay gan nhat coi la "chua den han" doi tru (mac dinh 2)
Ket qua: BaoCao_CongNo.xlsx + NhatKy_CongNo.md (them 1 muc moi o dau file)
"""
import sys, os, re, glob, json, argparse, hashlib
from datetime import datetime, timedelta, timezone
VN = timezone(timedelta(hours=7))

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

BILL_RE = re.compile(r'^P\d{7}$')
XAM = PatternFill('solid', fgColor='FFD9E1F2')
MAU = {'Đối trừ': 'FFC6EFCE', 'Đi thu khách': 'FFFFC7CE', 'Kiểm tra': 'FFFFEB9C',
       'Hoàn khách/711': 'FFFFEB9C', 'NVK lẻ': 'FFEDEDED', 'Chờ': 'FFFFFFFF'}
SNAP = 'CongNo_snapshot.json'
NHAT_KY = 'NhatKy_CongNo.md'


def tim_file(thu_muc, mau):
    fs = [f for f in glob.glob(os.path.join(thu_muc, '*.xlsx'))
          if re.match(mau, os.path.basename(f), re.I) and not os.path.basename(f).startswith('~$')]
    return sorted(fs, key=os.path.getmtime)[-1] if fs else None


def doc(path):
    raw = pd.read_excel(path, header=None, nrows=15)
    hdr = next(i for i in range(15) if str(raw.iat[i, 0]).strip() == 'Mã khách hàng')
    ky = ' '.join(str(v) for v in raw.iloc[:hdr, 0] if isinstance(v, str))
    m = re.search(r'Từ ngày (\d\d/\d\d/\d{4}) đến ngày (\d\d/\d\d/\d{4})', ky)
    tu, den = (datetime.strptime(x, '%d/%m/%Y') for x in m.groups()) if m else (None, None)
    df = pd.read_excel(path, header=hdr)
    df.columns = [str(c).strip() for c in df.columns]
    df = df[df['Mã khách hàng'].astype(str).str.match(r'^KH_')].copy()
    df['Ngày'] = pd.to_datetime(df['Ngày hạch toán'])
    df['Số CT'] = df['Số chứng từ'].astype(str).str.strip()
    df['Diễn giải'] = df['Diễn giải'].fillna('').astype(str)
    for c in ['Giá trị hóa đơn', 'CK thanh toán/giảm trừ khác', 'Số đã thu', 'Số còn phải thu']:
        df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0).round(0).astype('int64')
    df['KH'] = df['Mã khách hàng']
    df['POS'] = 'POS0' + df['KH'].str[-2:]
    df['Loại'] = df['Số CT'].map(loai_ct)
    df['Còn'] = df['Số còn phải thu']
    return df.reset_index(drop=True), tu, den


def loai_ct(s):
    if BILL_RE.match(s):
        return 'Bill'
    for k, v in (('/ACB/', 'Thu ACB'), ('/SMP/', 'Thu SMP'), ('/MBB/', 'Thu MBB')):
        if k in s:
            return 'UNC' if s.startswith('UNC') else v
    if s.startswith('PT/'):
        return 'Thu TM'
    if s.startswith('NVK'):
        return 'NVK'
    return 'Khác'


def ghep_doi_tru(df, le):
    """Ghep phieu thu con du voi tron bo bill chua thu cua 1 ngay (cung POS).
    Thu: tung phieu; tong cac phieu cung ngay; voi bill ngay D, D-1, D-2. Lech <= le coi la khop."""
    ket = []
    bill = df[(df['Loại'] == 'Bill') & (df['Còn'] > 0)]
    thu = df[df['Loại'].str.startswith('Thu') & (df['Còn'] < -le)]
    da_bill, da_thu = set(), set()
    for kh in sorted(thu['KH'].unique()):
        t_kh = thu[thu['KH'] == kh].sort_values('Ngày')
        b_kh = bill[bill['KH'] == kh]
        # nhom phieu: tung phieu truoc, sau do ca ngay
        nhom = [[i] for i in t_kh.index] + [list(g.index) for _, g in t_kh.groupby('Ngày') if len(g) > 1]
        for idx in nhom:
            if any(i in da_thu for i in idx):
                continue
            tien = -int(t_kh.loc[idx, 'Còn'].sum())
            d0 = t_kh.loc[idx[0], 'Ngày']
            for lui in (0, 1, 2, 3):
                bd = b_kh[(b_kh['Ngày'] == d0 - timedelta(days=lui)) & ~b_kh.index.isin(da_bill)]
                if len(bd) and abs(int(bd['Còn'].sum()) - tien) <= le:
                    ket.append((idx, list(bd.index), tien, int(bd['Còn'].sum())))
                    da_thu.update(idx)
                    da_bill.update(bd.index)
                    break
    return ket, da_bill, da_thu


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('thu_muc', nargs='?', default=os.path.dirname(os.path.abspath(__file__)))
    ap.add_argument('--le', type=int, default=1000)
    ap.add_argument('--cho', type=int, default=2)
    a = ap.parse_args()
    f = tim_file(a.thu_muc, r'^Chi_tiet_cong_no_phai_thu_theo_hoa_don')
    if not f:
        sys.exit('Không thấy file Chi_tiet_cong_no_phai_thu_theo_hoa_don*.xlsx')
    df, tu, den = doc(f)
    den = den or df['Ngày'].max()
    moc_cho = df['Ngày'].max() - timedelta(days=a.cho)   # bill sau moc nay: chua den han
    cl = df[df['Còn'] != 0].copy()

    ket, da_bill, da_thu = ghep_doi_tru(cl, a.le)
    viec = []   # (index, Hành động, Ghi chú)
    for idx_t, idx_b, tien, tb in ket:
        ct_thu = ', '.join(cl.loc[idx_t, 'Số CT'])
        for i in idx_b:
            viec.append((i, 'Đối trừ', f'với {ct_thu} (phiếu dư {tien:,} – {len(idx_b)} bill {tb:,})'))
        for i in idx_t:
            viec.append((i, 'Đối trừ', f'với {len(idx_b)} bill ngày {cl.loc[idx_b[0], "Ngày"]:%d/%m} '
                                      f'(tổng {tb:,}, lệch {tien - tb:+,})'))
    xong = {v[0] for v in viec}
    thu_du = cl[cl['Loại'].str.startswith('Thu') & (cl['Còn'] < -a.le) & ~cl.index.isin(xong)]
    bill_no = cl[(cl['Loại'] == 'Bill') & (cl['Còn'] > a.le) & ~cl.index.isin(xong)]
    for i, r in cl.iterrows():
        if i in xong:
            continue
        v, loai, dg = int(r['Còn']), r['Loại'], r['Diễn giải']
        mp = re.search(r'/P0?(\d)/', r['Số CT'])
        if mp and mp.group(1) != r['KH'][-1]:
            viec.append((i, 'Kiểm tra', f'Chứng từ của POS00{mp.group(1)} nhưng hạch toán cho {r["KH"]} '
                                        f'– kiểm tra mã khách'))
            continue
        if abs(v) <= a.le:
            viec.append((i, 'NVK lẻ', 'thu thiếu → 8111' if v > 0 else 'thu dư → 711'))
            continue
        if loai == 'Bill' and v > 0:
            ds = thu_du[(thu_du['KH'] == r['KH']) & (thu_du['Ngày'] >= r['Ngày'])
                        & (thu_du['Ngày'] <= r['Ngày'] + timedelta(days=3))]
        elif loai.startswith('Thu') and v < 0:
            ds = bill_no[(bill_no['KH'] == r['KH']) & (bill_no['Ngày'] <= r['Ngày'])
                         & (bill_no['Ngày'] >= r['Ngày'] - timedelta(days=3))]
        else:
            ds = cl.iloc[0:0]
        if r['Ngày'] > moc_cho and loai in ('Bill', 'Thu ACB', 'Thu SMP', 'Thu TM'):
            viec.append((i, 'Chờ', 'Mới phát sinh, chờ sao kê / đối trừ'))
        elif len(ds) and loai == 'Bill':
            viec.append((i, 'Đối trừ', 'Chưa đối trừ – có phiếu thu dư cùng POS: '
                         + ', '.join(f'{c} ({-x:,})' for c, x in zip(ds['Số CT'], ds['Còn']))))
        elif len(ds):
            viec.append((i, 'Đối trừ', f'Chưa đối trừ – còn {len(ds)} bill chưa thu cùng POS '
                         f'ngày {ds["Ngày"].min():%d/%m}–{ds["Ngày"].max():%d/%m} (tổng {int(ds["Còn"].sum()):,})'))
        elif loai == 'Bill' and r['Số đã thu'] > 0:
            viec.append((i, 'Đi thu khách', f'Thu thiếu {v:,} (đã thu {int(r["Số đã thu"]):,})'))
        elif loai == 'Bill':
            viec.append((i, 'Kiểm tra', 'Bill chưa thu đồng nào, không có phiếu thu dư – kiểm tra tiền về / đi thu khách'))
        elif v > 0:
            viec.append((i, 'Đi thu khách', 'Chứng từ ghi Nợ 131 chưa thu / chưa đối trừ'))
        elif re.search(r'2 lần|hai lần|dư|thừa', dg, re.I):
            viec.append((i, 'Hoàn khách/711', f'Khách trả dư {-v:,}: hoàn tiền hoặc NVK 711'))
        else:
            viec.append((i, 'Kiểm tra', f'Phiếu thu còn dư {-v:,}, không có bill chưa thu gần ngày '
                                        f'– khách chuyển dư / nhầm bill'))
    vk = pd.DataFrame(viec, columns=['i', 'Hành động', 'Ghi chú']).set_index('i')
    cl = cl.join(vk)

    # ---- So sanh voi lan truoc
    snap_p = os.path.join(a.thu_muc, SNAP)
    truoc = json.load(open(snap_p, encoding='utf-8')) if os.path.exists(snap_p) else None
    hien = {r['Số CT'] + '|' + r['KH']: int(r['Còn']) for _, r in cl.iterrows()}
    md5 = hashlib.md5(open(f, 'rb').read()).hexdigest()
    thay = []
    if truoc:
        cu = truoc['con']
        for k, v in cu.items():
            if k not in hien:
                thay.append((k, v, 0, 'Đã xử lý xong'))
            elif hien[k] != v:
                thay.append((k, v, hien[k], 'Thay đổi'))
        for k, v in hien.items():
            if k not in cu:
                thay.append((k, 0, v, 'Mới phát sinh'))
    thay = pd.DataFrame(thay, columns=['Chứng từ|KH', 'Lần trước', 'Lần này', 'Tình trạng'])

    # ---- Tong hop theo POS x hanh dong
    th = cl.pivot_table(index='POS', columns='Hành động', values='Còn', aggfunc='count', fill_value=0)
    th['Còn phải thu (sổ)'] = cl.groupby('POS')['Còn'].sum()
    th = th.reset_index()

    # ---- Ghi Excel
    out = os.path.join(a.thu_muc, 'BaoCao_CongNo.xlsx')
    wb = Workbook()
    wb.remove(wb.active)

    def sheet(ten, d, rong=None, mau_cot=None):
        s = wb.create_sheet(ten)
        if d.empty:
            s['A1'] = '(không có)'
            return
        for j, h in enumerate(d.columns, 1):
            c = s.cell(1, j, h)
            c.fill, c.font = XAM, Font(bold=True)
            c.alignment = Alignment(wrap_text=True, vertical='center')
        cj = list(d.columns).index(mau_cot) + 1 if mau_cot else None
        for i, r in enumerate(d.itertuples(index=False), 2):
            for j, v in enumerate(r, 1):
                if isinstance(v, pd.Timestamp):
                    v = v.to_pydatetime()
                c = s.cell(i, j, v)
                if isinstance(v, datetime):
                    c.number_format = 'dd/mm/yyyy'
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    c.number_format = '#,##0;-#,##0;0'
            if cj and r[cj - 1] in MAU:
                for j in range(1, len(d.columns) + 1):
                    s.cell(i, j).fill = PatternFill('solid', fgColor=MAU[r[cj - 1]])
        for j, h in enumerate(d.columns, 1):
            w = (rong or {}).get(h) or min(55, max(10, len(str(h)) + 2,
                     *(len(str(x)) + 2 for x in d.iloc[:, j - 1].head(300))))
            s.column_dimensions[get_column_letter(j)].width = w
        s.freeze_panes = 'A2'
        s.auto_filter.ref = s.dimensions

    thu_tu = {'Đi thu khách': 0, 'Kiểm tra': 1, 'Hoàn khách/711': 2, 'Đối trừ': 3, 'NVK lẻ': 4, 'Chờ': 5}
    cot = ['Hành động', 'Ghi chú', 'POS', 'KH', 'Ngày', 'Số CT', 'Loại', 'Diễn giải',
           'Giá trị hóa đơn', 'Số đã thu', 'Còn']
    v = cl.assign(_k=cl['Hành động'].map(thu_tu)).sort_values(['_k', 'POS', 'Ngày', 'Số CT'])[cot]
    sheet('Viec can lam', v[~v['Hành động'].isin(['NVK lẻ', 'Chờ'])],
          {'Ghi chú': 55, 'Diễn giải': 45}, 'Hành động')
    sheet('Tong hop POS', th)
    sheet('Thay doi tu lan truoc', thay)
    sheet('Le (NVK cuoi thang)', v[v['Hành động'] == 'NVK lẻ'], {'Diễn giải': 45})
    sheet('Cho (moi)', v[v['Hành động'] == 'Chờ'], {'Diễn giải': 45})
    try:
        wb.save(out)
    except PermissionError:
        sys.exit(f'Không ghi được {out} - hãy đóng file trong Excel rồi chạy lại.')

    # ---- Nhat ky + snapshot
    dem = cl['Hành động'].value_counts()
    tien = cl.groupby('Hành động')['Còn'].sum()
    dong = [f'## {datetime.now(VN):%d/%m/%Y %H:%M} – sổ công nợ {tu:%d/%m/%Y}–{den:%d/%m/%Y}' if tu else
            f'## {datetime.now(VN):%d/%m/%Y %H:%M}',
            f'- File: `{os.path.basename(f)}` (md5 {md5[:8]}, {os.path.getsize(f):,} byte)'
            + (' – **giống lần trước, chưa cập nhật**' if truoc and truoc.get('md5') == md5 else ''),
            f'- Còn phải thu trên sổ: {int(cl["Còn"].sum()):,}đ, {len(cl)} chứng từ còn lệch']
    for k in thu_tu:
        if k in dem:
            dong.append(f'  - {k}: {dem[k]} chứng từ ({int(tien[k]):,}đ)')
    if truoc:
        dong.append(f'- So với lần trước ({truoc["luc"]}): '
                    + ', '.join(f'{k} {n}' for k, n in thay['Tình trạng'].value_counts().items())
                    if len(thay) else f'- So với lần trước ({truoc["luc"]}): không đổi')
    nk = os.path.join(a.thu_muc, NHAT_KY)
    cu = open(nk, encoding='utf-8').read() if os.path.exists(nk) else '# Nhật ký cập nhật sổ công nợ 131\n\n'
    tieu_de, _, than = cu.partition('\n\n')
    open(nk, 'w', encoding='utf-8').write(tieu_de + '\n\n' + '\n'.join(dong) + '\n\n' + than)
    json.dump({'luc': f'{datetime.now(VN):%d/%m/%Y %H:%M}', 'md5': md5, 'con': hien},
              open(snap_p, 'w', encoding='utf-8'), ensure_ascii=False)

    print('\n'.join(dong))
    print('->', out)


if __name__ == '__main__':
    main()
