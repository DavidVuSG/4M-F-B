"""Sửa DanhMuc_BHXK.xlsx bằng cách sửa XML trực tiếp - KHÔNG dùng openpyxl để lưu
(openpyxl làm mất 3 ô chọn sẵn x14 dataValidation ở sheet HangHoa: cột J, M, P).

Lệnh (mỗi lệnh đọc VAO, ghi RA; có thể gọi nối tiếp, RA của lệnh trước là VAO lệnh sau):
  python danhmuc_xml.py VAO RA dat   --ma 323302027 J="Vé Buffet" L=323302027 M=x
      đặt ô của dòng HangHoa có Mã KAS = --ma (J Loại THCP, K Master, L Mã THCP gán sẵn,
      M Vé buffet tráng miệng, O Mã khoản mục KM, P Type...)
  python danhmuc_xml.py VAO RA them  A=310602004 B="COMBO CHINGHONG" C="ĂN SÁNG" D=155 E=6321 F=1551 J=THCP
      thêm 1 dòng cuối HangHoa (bỏ qua nếu Mã KAS đã có), cập nhật vùng bảng tblHangHoa
  python danhmuc_xml.py VAO RA combo --tu productOption.xlsx --cha 310602000 310602001 [--ghi-chu "..."]
      thêm vào sheet Combo các mã cha (và món con) lấy từ file KAS productOption.xlsx
      (bỏ qua mã cha đã có trong sheet Combo). productOption = DANH SÁCH COMBO:
      cột B Mã hàng (cha), C Tên hàng, D Mã combo (con), E Tên combo, F Số lượng.
Sau khi sửa: mở bằng openpyxl (read-only) để kiểm, và so ô cũ không bị đổi.
"""
import re, sys, zipfile
from xml.sax.saxutils import escape

SHEET_HH = 'HangHoa'
SHEET_COMBO = 'Combo'


class Book:
    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        self.files = {n: self.z.read(n) for n in self.z.namelist()}
        self.sst = re.findall(r'<si>(.*?)</si>', self.get('xl/sharedStrings.xml'), re.S)
        self.idx = {}
        for i, si in enumerate(self.sst):
            self.idx.setdefault(self.txt(si), i)

    def get(self, n): return self.files[n].decode('utf-8')
    def put(self, n, s): self.files[n] = s.encode('utf-8')
    @staticmethod
    def txt(si): return ''.join(re.findall(r'<t[^>]*>([^<]*)</t>', si))

    def sheet_path(self, name):
        wb, rels = self.get('xl/workbook.xml'), self.get('xl/_rels/workbook.xml.rels')
        rid = re.search(rf'<sheet name="{re.escape(name)}"[^>]*r:id="([^"]+)"', wb).group(1)
        tgt = re.search(rf'<Relationship Id="{rid}"[^>]*Target="([^"]+)"', rels) or \
              re.search(rf'<Relationship [^>]*Target="([^"]+)"[^>]*Id="{rid}"', rels)
        return 'xl/' + tgt.group(1).lstrip('/').replace('xl/', '')

    def table_of(self, sheet_xml_path):
        rel = sheet_xml_path.replace('worksheets/', 'worksheets/_rels/') + '.rels'
        if rel not in self.files: return None
        m = re.search(r'Target="\.\./tables/(table\d+\.xml)"', self.get(rel))
        return 'xl/tables/' + m.group(1) if m else None

    def cell(self, ref, text, style):
        text = str(text)
        if text in self.idx: return f'<c r="{ref}" s="{style}" t="s"><v>{self.idx[text]}</v></c>'
        return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{escape(text)}</t></is></c>'

    def val(self, cxml):
        m = re.search(r'<v>([^<]*)</v>', cxml)
        if 't="s"' in cxml and m: return self.txt(self.sst[int(m.group(1))])
        m2 = re.search(r'<t[^>]*>([^<]*)</t>', cxml)
        return m2.group(1) if m2 else (m.group(1) if m else None)

    def rows_by_A(self, x):
        out = {}
        for m in re.finditer(r'<row r="(\d+)"[^>]*>.*?</row>', x, re.S):
            a = re.search(r'<c r="A\d+"[^>]*?(?:/>|>.*?</c>)', m.group(0), re.S)
            if a: out.setdefault(str(self.val(a.group(0))), (m.group(1), m.group(0)))
        return out

    def save(self, path):
        infos = {i.filename: i for i in self.z.infolist()}
        with zipfile.ZipFile(path, 'w') as o:
            for n in self.z.namelist():
                o.writestr(infos[n], self.files[n], compress_type=zipfile.ZIP_DEFLATED)


def col_num(c):
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n


def set_cell(bk, row_xml, rnum, col, text, style='2'):
    ref = f'{col}{rnum}'
    m = re.search(rf'<c r="{ref}"[^>]*?(/>|>.*?</c>)', row_xml, re.S)
    if m:
        s = re.search(r' s="(\d+)"', m.group(0))
        return row_xml.replace(m.group(0), bk.cell(ref, text, s.group(1) if s else style), 1)
    cells = list(re.finditer(r'<c r="([A-Z]+)\d+"', row_xml))
    after = [c for c in cells if col_num(c.group(1)) > col_num(col)]
    pos = after[0].start() if after else row_xml.rindex('</row>')
    row_xml = row_xml[:pos] + bk.cell(ref, text, style) + row_xml[pos:]
    return re.sub(r' spans="\d+:\d+"', '', row_xml, count=1)


def kv(args):
    out = {}
    for a in args:
        k, v = a.split('=', 1); out[k.strip().upper()] = v
    return out


def cmd_dat(bk, args):
    ma = args[args.index('--ma') + 1]
    vals = kv([a for i, a in enumerate(args) if a != '--ma' and (i == 0 or args[i - 1] != '--ma')])
    p = bk.sheet_path(SHEET_HH); x = bk.get(p)
    rows = bk.rows_by_A(x)
    if ma not in rows: sys.exit(f'Không thấy Mã KAS {ma} trong HangHoa')
    rnum, rx = rows[ma]; nx = rx
    for col, v in vals.items(): nx = set_cell(bk, nx, rnum, col, v)
    bk.put(p, x.replace(rx, nx, 1))
    print(f'HangHoa dòng {rnum} ({ma}): ' + ', '.join(f'{c}={v}' for c, v in vals.items()))


def cmd_them(bk, args):
    vals = kv(args)
    p = bk.sheet_path(SHEET_HH); x = bk.get(p)
    if vals.get('A') in bk.rows_by_A(x): print(f"Bỏ qua: {vals['A']} đã có trong HangHoa"); return
    last = max(int(r) for r in re.findall(r'<row r="(\d+)"', x)) + 1
    style = {'A': '5', 'B': '5', 'C': '14'}
    row = f'<row r="{last}">' + ''.join(bk.cell(f'{c}{last}', vals[c], style.get(c, '2'))
                                        for c in sorted(vals, key=col_num)) + '</row>'
    x = x.replace('</sheetData>', row + '</sheetData>', 1)
    x = re.sub(r'<dimension ref="A1:([A-Z]+)\d+"/>', rf'<dimension ref="A1:\g<1>{last}"/>', x, count=1)
    bk.put(p, x)
    t = bk.table_of(p)
    if t: bk.put(t, re.sub(r'ref="A1:([A-Z]+)\d+"', rf'ref="A1:\g<1>{last}"', bk.get(t)))
    print(f'HangHoa thêm dòng {last}: ' + ', '.join(f'{c}={v}' for c, v in vals.items()))


def cmd_combo(bk, args):
    import openpyxl
    tu = args[args.index('--tu') + 1]
    i = args.index('--cha') + 1; cha_ds = []
    while i < len(args) and not args[i].startswith('--'): cha_ds.append(args[i]); i += 1
    ghi = args[args.index('--ghi-chu') + 1] if '--ghi-chu' in args else ''
    op = {}
    for r in openpyxl.load_workbook(tu, read_only=True).active.iter_rows(min_row=5, values_only=True):
        if r and r[1]: op.setdefault(str(r[1]), (r[2], []))[1].append((str(r[3]), r[4], r[5]))
    p = bk.sheet_path(SHEET_COMBO); x = bk.get(p)
    co = {str(bk.val(m.group(0))) for m in re.finditer(r'<c r="A\d+"[^>]*?(?:/>|>.*?</c>)', x, re.S)}
    last = max(int(r) for r in re.findall(r'<row r="(\d+)"', x))
    them = ''
    for cha in cha_ds:
        if cha in co: print(f'Bỏ qua {cha}: đã có trong sheet Combo'); continue
        if cha not in op: print(f'Bỏ qua {cha}: không có trong {tu}'); continue
        ten, ds = op[cha]
        for con, ten_con, sl in ds:
            last += 1
            them += (f'<row r="{last}">' + bk.cell(f'A{last}', cha, '25') + bk.cell(f'B{last}', ten, '25')
                     + bk.cell(f'C{last}', con, '25') + bk.cell(f'D{last}', ten_con, '25')
                     + f'<c r="E{last}" s="25"><v>{int(sl)}</v></c>'
                     + (bk.cell(f'F{last}', ghi, '25') if ghi else '') + '</row>')
        print(f'Combo thêm {cha} {ten}: {len(ds)} món con')
    x = x.replace('</sheetData>', them + '</sheetData>', 1)
    x = re.sub(r'<dimension ref="A1:F\d+"/>', f'<dimension ref="A1:F{last}"/>', x, count=1)
    x = re.sub(r'<autoFilter ref="A1:F\d+"', f'<autoFilter ref="A1:F{last}"', x, count=1)
    bk.put(p, x)


if __name__ == '__main__':
    if len(sys.argv) < 4: sys.exit(__doc__)
    vao, ra, lenh, rest = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4:]
    bk = Book(vao)
    {'dat': cmd_dat, 'them': cmd_them, 'combo': cmd_combo}[lenh](bk, rest)
    bk.save(ra)
