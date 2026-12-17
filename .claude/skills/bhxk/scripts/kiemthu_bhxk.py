"""Kiểm thử hồi quy bhxk.py: chạy bản CŨ (đã được user chấp nhận) và bản MỚI trên cùng dữ liệu
từng kỳ, mỗi bản một thư mục riêng, rồi so từng ô (giá trị, kiểu, định dạng số) mọi sheet của
file IMPORT và KetQua. Thêm phép so theo khóa (bill, mã hàng) cho trường hợp dòng bị tách / dời.

Ví dụ:
  python kiemthu_bhxk.py --cu bhxk_cu.py --moi ImportBH/16.12.2026/bhxk.py \
      --ky 07.12.2026 08.12.2026 09.12.2026 10.12.2026 16.12.2026 --out /tmp/kt
  # đổi DanhMuc cho bản mới (so ảnh hưởng của danh mục, cùng 1 script):
  python kiemthu_bhxk.py --cu bhxk.py --moi bhxk.py --dm-moi DanhMuc_moi.xlsx --ky 16.12.2026 --out /tmp/kt2

Lấy bản cũ từ git:  git show origin/main:ImportBH/<kỳ>/bhxk.py > bhxk_cu.py
Số PXK: lấy 'dau' trong SoPXK_da_dung.json của kỳ (hoặc --pxk KỲ=SỐ để ghi đè).
"""
import argparse, json, os, shutil, subprocess, sys
from collections import Counter, defaultdict
import openpyxl
from openpyxl.utils import get_column_letter as L

INPUT = ['DanhMuc_BHXK.xlsx', 'GiftCardUse.xlsx', 'Invoice.xlsx', 'SalesSummaryByInvoiceReport.xlsx']


def chay(goc, ky, out, ten, script, pxk, dm=None):
    d = os.path.join(out, ky, ten, 'run')
    if os.path.exists(d): shutil.rmtree(d)
    os.makedirs(d)
    for f in INPUT:
        src = os.path.join(goc, ky, f)
        if not os.path.exists(src): src = os.path.join(goc, f)      # DanhMuc có thể ở thư mục cha
        shutil.copy(src, d)
    if dm: shutil.copy(dm, os.path.join(d, 'DanhMuc_BHXK.xlsx'))
    shutil.copy(script, os.path.join(d, 'bhxk.py'))
    # PYTHONHASHSEED cố định: bhxk.py duyệt set ở vài chỗ (vd thứ tự dòng CanXuLy) - không cố định thì
    # hai lần chạy có thể đổi chỗ dòng dù code giống nhau
    env = dict(os.environ, PYTHONHASHSEED='0')
    p = subprocess.run([sys.executable, os.path.join(d, 'bhxk.py'), d, '--pxk', str(pxk)],
                       stdin=subprocess.DEVNULL, capture_output=True, text=True, env=env)
    return d, p


def so_o(pa, pb, bo_qua=lambda sn, x, y: False):
    A, B = openpyxl.load_workbook(pa), openpyxl.load_workbook(pb)
    out = []
    if A.sheetnames != B.sheetnames: out.append(f'  KHÁC danh sách sheet: {A.sheetnames} / {B.sheetnames}')
    for sn in A.sheetnames:
        if sn not in B.sheetnames: continue
        a, b = A[sn], B[sn]
        if (a.max_row, a.max_column) != (b.max_row, b.max_column):
            out.append(f'  {sn}: KHÁC kích thước {a.max_row}x{a.max_column} / {b.max_row}x{b.max_column}')
        khac = {}
        for r in range(1, max(a.max_row, b.max_row) + 1):
            for c in range(1, max(a.max_column, b.max_column) + 1):
                x, y = a.cell(r, c), b.cell(r, c)
                if bo_qua(sn, x.value, y.value): continue
                if (x.value, type(x.value), x.number_format) != (y.value, type(y.value), y.number_format):
                    khac.setdefault(L(c), []).append((r, x.value, y.value))
        if khac:
            out.append(f'  {sn}: khác ở cột ' + ', '.join(
                f'{c} ({len(v)} ô, vd dòng {v[0][0]}: {v[0][1]!r} -> {v[0][2]!r})' for c, v in khac.items()))
        else:
            out.append(f'  {sn}: {a.max_row} dòng - GIỐNG HỆT')
    return out


def so_khoa(pa, pb):
    """XK: tổng SL theo (bill = cột I, mã = cột J) và các bill có dòng thay đổi. BH: giống hệt không."""
    def rows(f, sn): return list(openpyxl.load_workbook(f, read_only=True)[sn].iter_rows(min_row=3, values_only=True))
    xa, xb = rows(pa, 'ImportXK_GOC'), rows(pb, 'ImportXK_GOC')
    def tong(rs):
        d = defaultdict(float)
        for r in rs: d[(r[8], r[9])] += r[12] or 0
        return d
    ta, tb = tong(xa), tong(xb)
    lech = [(k, ta.get(k), tb.get(k)) for k in set(ta) | set(tb) if abs((ta.get(k) or 0) - (tb.get(k) or 0)) > 1e-9]
    def theo_bill(rs):
        d = defaultdict(Counter)
        for r in rs: d[r[8]][r] += 1
        return d
    ba, bb = theo_bill(xa), theo_bill(xb)
    doi = sorted(b for b in set(ba) | set(bb) if ba[b] != bb[b])
    bh = rows(pa, 'ImportBH_GOC') == rows(pb, 'ImportBH_GOC')
    return [f'  [theo khóa] ImportBH_GOC giống hệt: {bh}',
            f'  [theo khóa] XK dòng {len(xa)} -> {len(xb)}, tổng SL {sum(ta.values())} -> {sum(tb.values())}, '
            f'(bill, mã) lệch SL: {lech or "không"}',
            f'  [theo khóa] bill có dòng XK thay đổi ({len(doi)}): {doi}']


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--cu', required=True, help='bhxk.py bản đã được chấp nhận')
    ap.add_argument('--moi', required=True, help='bhxk.py bản mới')
    ap.add_argument('--ky', nargs='+', required=True, help='tên thư mục kỳ, vd 16.12.2026')
    ap.add_argument('--goc', default='ImportBH', help='thư mục chứa các thư mục kỳ')
    ap.add_argument('--out', required=True, help='thư mục làm việc (scratch)')
    ap.add_argument('--dm-moi', help='DanhMuc dùng cho bản mới (mặc định: DanhMuc của kỳ)')
    ap.add_argument('--pxk', nargs='*', default=[], help='ghi đè số PXK đầu: KỲ=SỐ')
    a = ap.parse_args()
    ep = dict(x.split('=') for x in a.pxk)
    for ky in a.ky:
        pxk = ep.get(ky) or json.load(open(os.path.join(a.goc, ky, 'SoPXK_da_dung.json')))['dau']
        print(f'\n######## Kỳ {ky}  (--pxk {pxk})', flush=True)
        da, pa = chay(a.goc, ky, a.out, 'cu', a.cu, pxk)
        db, pb = chay(a.goc, ky, a.out, 'moi', a.moi, pxk, a.dm_moi)
        print(f'  exit code cũ={pa.returncode} mới={pb.returncode}')
        if pa.returncode or pb.returncode:
            print(pa.stderr[-1500:], pb.stderr[-1500:]); continue
        la = [l for l in pa.stdout.splitlines() if a.out not in l]
        lb = [l for l in pb.stdout.splitlines() if a.out not in l]
        print(f'  màn hình: dòng khác {[(x, y) for x, y in zip(la, lb) if x != y][:5]}')
        imp = [f for f in os.listdir(da) if f.endswith('_IMPORT_BHXK.xlsx')][0]
        print(' ', imp)
        for x in so_o(os.path.join(da, imp), os.path.join(db, imp)): print(x)
        for x in so_khoa(os.path.join(da, imp), os.path.join(db, imp)): print(x)
        print('  KetQua_BHXK.xlsx')
        bq = lambda sn, x, y: isinstance(x, str) and isinstance(y, str) and (a.out in x or 'bhxk.py 1.' in x
                                                                           or sn == 'TongQuan' and x[:2].isdigit() and ':' in x)
        for x in so_o(os.path.join(da, 'KetQua_BHXK.xlsx'), os.path.join(db, 'KetQua_BHXK.xlsx'), bq): print(x)
        sys.stdout.flush()


if __name__ == '__main__':
    main()
