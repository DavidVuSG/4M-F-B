# Lập bảng kê thuế nhà thầu từ hoá đơn Meta (markdown).
# Chạy: python khaithue.py [file.md]   (mặc định HoaDonFB.md cạnh script)
# Tên tài khoản quảng cáo: nhập trong MaThongKe.xlsx
import re,sys,datetime as D
from pathlib import Path
import openpyxl
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.formatting.rule import FormulaRule
sys.stdout.reconfigure(encoding='utf-8')
md=Path(sys.argv[1]) if len(sys.argv)>1 else Path(__file__).with_name('HoaDonFB.md')
t=md.read_text(encoding='utf-8-sig')
MA=Path(__file__).with_name('MaThongKe.xlsx')  # USER nhập tên tài khoản quảng cáo ở đây
def doc_ma(ids):
    """Trả về {ID tài khoản: tên}. ID chưa có tên: ghi sẵn vào MaThongKe.xlsx rồi dừng."""
    if MA.exists():
        wb=openpyxl.load_workbook(MA); ws=wb['MaThongKe']
    else:
        wb=openpyxl.Workbook(); ws=wb.active; ws.title='MaThongKe'
        ws.append(['ID tài khoản quảng cáo','Tên tài khoản (bạn nhập)'])
        for c in ws[1]: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='0F766E')
        ws.column_dimensions['A'].width=28; ws.column_dimensions['B'].width=30
        ws.column_dimensions['A'].number_format='@'
    tk,seen={},set()
    for a,b in ws.iter_rows(min_row=2,max_col=2,values_only=True):
        if a is None: continue
        if not isinstance(a,str) and a>=10**15: sys.exit(f'MaThongKe: ID {a} bị Excel lưu dạng số nên có thể sai chữ số cuối. Định dạng cột A là Text rồi nhập lại.')
        a=str(a).strip(); name=str(b or '').strip()
        if name and tk.get(a,name)!=name: sys.exit(f'MaThongKe: ID {a} có hai tên khác nhau.')
        seen.add(a)
        if name: tk[a]=name
    new=[i for i in ids if i not in seen]
    for i in new:
        ws.append([i,None]); c=ws.cell(ws.max_row,1); c.number_format='@'
        ws.cell(ws.max_row,2).fill=PatternFill('solid',fgColor='FFF4D6')
    if new: wb.save(MA)
    missing=[i for i in ids if i not in tk]
    if missing: sys.exit(f'Chưa có tên cho tài khoản: {", ".join(missing)}\nMở {MA}, sheet MaThongKe, nhập tên ở cột B, lưu, đóng file rồi chạy lại.')
    return tk
num=lambda s:int(re.sub(r'\D','',s))
rows=[];prev=0;acc=None
for m in re.finditer(r'(?:Hóa đơn|Invoice) # (FBADS-[\d-]+)',t):
    s=re.sub(r'\s+',' ',re.sub(r'<br>|\||\*',' ',t[prev:m.end()]));prev=m.end()
    acc=re.findall(r'(?:ID tài khoản|Account ID): (\d+)',s)[-1]
    tx=re.findall(r'\b\d{17}-\d{17}\b',s);assert len(tx)==1
    d=re.search(r'(\d\d):(\d\d) (\d+) tháng (\d+), (\d{4}) Phương',s)
    when=D.datetime(*[int(d[i]) for i in (5,4,3,1,2)]) if d else D.datetime.strptime(re.search(r'Dec \d+, 2026, \d+:\d\d [AP]M',s)[0],'%b %d, %Y, %I:%M %p')
    assert re.search('Đã thanh toán|Paid',s),f'{m[1]}: chưa thanh toán'
    v=re.search(r'Tổng phụ: ([\d.]+) VND VAT: ([\d.]+)',s)
    if v:
        net,vat=num(v[1]),num(v[2]); assert num(re.search(r'([\d.]+) ₫ ID giao dịch',s)[1])==net+vat,f'{m[1]}: tổng không khớp VAT'
    else:
        net,vat=num(re.search(r'₫([\d,]{5,})',s)[1]),0
        lines=sum(num(x) for x in re.findall(r'Impressions ₫([\d,]+)',s)); assert lines==net,f'{m[1]}: cộng chiến dịch {lines} khác tổng {net}'
    rows.append([when,acc,acc,tx[0],net,vat,'Visa .... '+re.search(r'Visa ···· (\d{4})',s)[1],'Đã thanh toán',m[1]])
TK=doc_ma(sorted({r[1] for r in rows}))
for r in rows: r[2]=TK[r[1]]
rows.sort(key=lambda r:r[0])
assert rows and len(rows)==len({r[3] for r in rows})==len(re.findall(r'\b\d{17}-\d{17}\b',t)),'Số ID giao dịch không khớp số hoá đơn (thiếu dòng Hóa đơn #, hoặc trùng)'
months={(r[0].month,r[0].year) for r in rows}
assert len(months)==1,f'File có nhiều tháng: {months}'
mm,yy=months.pop()
rnd=lambda x:int(x+0.5)  # làm tròn kiểu Excel

NAVY,TEAL,PALE,GREY,AMBER='1F3A5F','0F766E','E6F4F1','F4F6F8','FFF4D6'
fill=lambda c:PatternFill('solid',fgColor=c)
F=lambda **k:Font(name='Calibri',**k)
line=Border(bottom=Side('thin',color='D9DEE4'))
MONEY='#,##0;-#,##0;–'
def put(ws,ref,v,size=10,bold=False,color='222222',bg=None,h=None,fmt=None,wrap=False,border=None):
    a=ref.split(':')[0]
    if ':' in ref: ws.merge_cells(ref)
    c=ws[a]; c.value=v; c.font=F(size=size,bold=bold,color=color)
    c.alignment=Alignment(horizontal=h,vertical='center',wrap_text=wrap)
    if bg:
        for row in (ws[ref] if ':' in ref else [[c]]):
            for x in row: x.fill=fill(bg)
    if fmt: c.number_format=fmt
    if border: c.border=border
def base(ws,widths,title,sub):
    ws.sheet_view.showGridLines=False
    for i,w in enumerate(widths): ws.column_dimensions['ABCDEFGHIJKL'[i]].width=w
    last='ABCDEFGHIJKL'[len(widths)-1]
    put(ws,f'A1:{last}1',title,17,True,'FFFFFF',NAVY,'left'); ws.row_dimensions[1].height=34
    put(ws,f'A2:{last}2',sub,10,False,'FFFFFF',NAVY,'left'); ws.row_dimensions[2].height=18
    ws.page_setup.orientation='landscape'; ws.page_setup.paperSize=9; ws.page_setup.fitToHeight=0
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_margins.left=ws.page_margins.right=.3
def head(ws,r,names,bg=TEAL):
    for i,n in enumerate(names): put(ws,f'{"ABCDEFGHIJKL"[i]}{r}',n,10,True,'FFFFFF',bg,'center',wrap=True)
    ws.row_dimensions[r].height=30
wb=openpyxl.Workbook()

# ---- Sheet 1: tổng hoá đơn
a=wb.active; a.title='Tổng hoá đơn'
n=len(rows); s,e=5,4+n
base(a,[6,17,12,19,22,37,16,15,13,16,10,22],f'TỔNG HỢP HOÁ ĐƠN QUẢNG CÁO META · THÁNG {mm}/{yy}','CÔNG TY TNHH 4M F&B · MST 0317806688 · Nhà cung cấp: Meta Platforms Ireland Limited')
head(a,4,['STT','Ngày giao dịch','Tài khoản','ID tài khoản','Số hoá đơn','ID giao dịch','Thẻ thanh toán','Tiền trước VAT','VAT Meta đã thu','Tổng thanh toán','Nhóm HHDV','Xử lý'])
for i,(when,acc,name,tx,net,vat,card,status,inv) in enumerate(rows,1):
    r=4+i
    vals=[i,when,name,acc,inv,tx,card,net,vat,net+vat,4 if vat else None,'Không lên bảng kê' if vat else 'Khai thuế nhà thầu']
    for j,v in enumerate(vals):
        col='ABCDEFGHIJKL'[j]
        put(a,f'{col}{r}',v,border=line,bg=GREY if i%2==0 else None,h='center' if col in 'ACKL' else None,
            fmt='dd/mm/yyyy hh:mm' if col=='B' else MONEY if col in 'HIJ' else None)
a.conditional_formatting.add(f'L{s}:L{e}',FormulaRule(formula=[f'$I{s}=0'],fill=fill(AMBER),font=Font(bold=True,color='8A5A00')))
a.conditional_formatting.add(f'L{s}:L{e}',FormulaRule(formula=[f'$I{s}>0'],fill=fill(PALE),font=Font(color=TEAL)))
put(a,f'A{e+1}:G{e+1}',f'TỔNG CỘNG ({n} hoá đơn)',11,True,'FFFFFF',NAVY,'right')
N,V=sum(x[4] for x in rows),sum(x[5] for x in rows)
for c,v in zip('HIJ',[N,V,N+V]): put(a,f'{c}{e+1}',v,11,True,'FFFFFF',NAVY,fmt=MONEY)
put(a,f'K{e+1}:L{e+1}',None,bg=NAVY)
a.freeze_panes='C5'; a.auto_filter.ref=f'A4:L{e}'; a.print_title_rows='4:4'

# ---- Sheet 2 (cuối): khai thuế nhà thầu
b=wb.create_sheet(f'Khai thuế nhà thầu T{mm}.{yy}')
base(b,[6,18,13,19,23,38,17,17],f'TỜ TỔNG HỢP THUẾ NHÀ THẦU · THÁNG {mm}/{yy}','CÔNG TY TNHH 4M F&B · Hoá đơn Meta CHƯA thu VAT')
u=[(i,r) for i,r in enumerate(rows) if not r[5]]; accs=sorted({r[2] for _,r in u})
T=15; h=T+len(accs)+3; s2,e2=h+1,h+len(u)
tot=T+len(accs)+1
tax=[]
for x in accs:
    q=[r for _,r in u if r[2]==x]; rev=sum(r[4] for r in q); vat=rnd(rev*0.1)
    tax.append((x,len(q),q[0][1],rev,vat,rnd((rev+vat)/0.95*0.05)))
REV,VAT,CIT=(sum(z[i] for z in tax) for i in (3,4,5))
for ref,label,src,color in [('A4:B4','Doanh thu chưa thu VAT',REV,NAVY),('C4:D4','Thuế VAT',VAT,TEAL),('E4','Thuế TNDN',CIT,TEAL),('F4:H4','TỔNG THUẾ PHẢI NỘP',VAT+CIT,'B45309')]:
    put(b,ref,label,10,False,'FFFFFF',color,'center')
    put(b,ref.replace('4','5'),src,20,True,'FFFFFF',color,'center',MONEY)
b.row_dimensions[4].height=20; b.row_dimensions[5].height=38
put(b,'A7:H7','Cách tính: VAT = Doanh thu × 10%. TNDN = (Doanh thu + VAT) ÷ 95% × 5%. Làm tròn theo từng tài khoản.',10,False,'6B7280')
put(b,'A13:H13','Thuế theo tài khoản quảng cáo',11,True,NAVY,border=line)
def th(r,pairs):
    for ref,n_ in pairs: put(b,ref,n_,10,True,'FFFFFF',TEAL,'center',wrap=True)
    b.row_dimensions[r].height=30
th(14,[('A14:B14','Tài khoản'),('C14','Số hoá đơn'),('D14','ID tài khoản'),('E14','Doanh thu'),('F14','VAT'),('G14','TNDN'),('H14','Cộng thuế')])
for k,(x,cnt,acc,rev,vat,cit) in enumerate(tax):
    r=T+k
    put(b,f'A{r}:B{r}',x,border=line,bold=True)
    put(b,f'C{r}',cnt,h='center',border=line)
    put(b,f'D{r}',acc,border=line)
    for c,v in zip('EFGH',[rev,vat,cit,vat+cit]): put(b,f'{c}{r}',v,fmt=MONEY,border=line,bold=c=='H')
r=T+len(accs)
put(b,f'A{r}:B{r}','CỘNG',11,True,bg=PALE)
put(b,f'C{r}',len(u),11,True,bg=PALE,h='center'); put(b,f'D{r}',None,bg=PALE)
for c,v in zip('EFGH',[REV,VAT,CIT,VAT+CIT]): put(b,f'{c}{r}',v,11,True,bg=PALE,fmt=MONEY)
put(b,f'A{h-1}:H{h-1}','Bảng kê hoá đơn chưa thu VAT',11,True,NAVY,border=line)
head(b,h,['STT','Ngày giao dịch','Tài khoản','ID tài khoản','Số hoá đơn','ID giao dịch','Thẻ thanh toán','Số tiền (VNĐ)'])
for k,(_,(when,acc,name,tx,net,vat,card,status,inv)) in enumerate(u,1):
    r=h+k
    for col,v in zip('ABCDEFGH',[k,when,name,acc,inv,tx,card,net]):
        put(b,f'{col}{r}',v,border=line,bg=GREY if k%2==0 else None,h='center' if col in 'AC' else None,fmt='dd/mm/yyyy hh:mm' if col=='B' else MONEY if col=='H' else None)
put(b,f'A{e2+1}:G{e2+1}','TỔNG CỘNG',11,True,'FFFFFF',NAVY,'right')
put(b,f'H{e2+1}',REV,11,True,'FFFFFF',NAVY,fmt=MONEY)
b.page_setup.fitToHeight=1
for r in (9,10,11,12): b.row_dimensions[r].height=6
wb.active=1
out=md.with_name(f'Bang_Ke_Hoa_Don_Meta_khai thuế T{mm}.{yy}.xlsx')
wb.save(out)
print(f'{len(rows)} hoá đơn, {len(u)} tờ khai nhà thầu · VAT {VAT:,} + TNDN {CIT:,} = {VAT+CIT:,}\n{out}')
