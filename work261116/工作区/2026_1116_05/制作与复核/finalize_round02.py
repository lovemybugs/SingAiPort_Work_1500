from pathlib import Path
from openpyxl import load_workbook,Workbook
from openpyxl.styles import Font
from copy import copy
import math,zipfile,xml.etree.ElementTree as ET,json,hashlib
B=Path('/root/Work/work261116/工作区/2026_1116_05');W=B/'制作与复核';dst=B/'第02轮/标准答案附件/D包粮食候选方案签发表.xlsx';src=W/'第02轮重算/D包粮食候选方案签发表.xlsx'
f=load_workbook(dst)
s=f['签发说明'];prefix='D包整体1000批，襄城县900、建安区100；粮食11细类计划合计49批，细类地区拆分待批准实施方案。'
if not s['B2'].value.startswith('D包整体'):s['B2']=prefix+s['B2'].value
for s in f:
 for row in s:
  lines=1
  for c in row:
   ff=copy(c.font);ff.name='宋体';ff.scheme=None;c.font=ff
   if c.value and c.data_type!='f':
    units=sum(2 if ord(ch)>255 else 1 for ch in str(c.value));width=s.column_dimensions[c.column_letter].width or 13;lines=max(lines,math.ceil(units/max(5,width-1)))
  s.row_dimensions[row[0].row].height=max(44,min(240,lines*15+10))
 s.row_dimensions[1].height=54
 for foot in [s.oddFooter,s.evenFooter,s.firstFooter]:foot.center.font='宋体,Regular';foot.center.size=9
 for h in [s.oddHeader,s.evenHeader,s.firstHeader]:h.center.font='宋体,Regular'
f._named_styles[0].font=Font(name='宋体',size=11,scheme=None);f.save(dst)
ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
with zipfile.ZipFile(dst) as z:orig={n:z.read(n) for n in z.namelist()}
with zipfile.ZipFile(src) as z:cached={n:z.read(n) for n in z.namelist()}
counter=0
for n,data in list(orig.items()):
 if not(n.startswith('xl/worksheets/sheet') and n.endswith('.xml')):continue
 root=ET.fromstring(data);calc=ET.fromstring(cached[n]);by={c.get('r'):c for c in calc.iter(ns+'c')}
 for c in root.iter(ns+'c'):
  if c.find(ns+'f') is None:continue
  sc=by[c.get('r')]
  assert sc.get('t')!='e',(n,c.get('r'),sc.find(ns+'v').text)
  for x in list(c.findall(ns+'v')):c.remove(x)
  sv=sc.find(ns+'v')
  if sv is not None:c.append(ET.fromstring(ET.tostring(sv)))
  if sc.get('t') in ['str','b']:c.set('t',sc.get('t'))
  else:c.attrib.pop('t',None)
  counter+=1
 orig[n]=ET.tostring(root,encoding='utf-8',xml_declaration=True)
with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as z:
 for n,data in orig.items():z.writestr(n,data)
# 对实际保存包再读；预览仅取实际缓存内容，不重新演算成另一份答案。
w=load_workbook(dst,data_only=True);ff=load_workbook(dst,data_only=False)
assert not[(s.title,c.coordinate,c.value) for s in w for row in s for c in row if c.data_type=='e']
assert {c.font.name for s in ff for row in s for c in row if c.value is not None}=={'宋体'}
assert all(s.oddFooter.center.font=='宋体,Regular' for s in ff)
preview=Workbook();preview.remove(preview.active)
for name in ['签发说明','签发汇总','单项变更校验','路径校验']:
 source=w[name];style=ff[name];s=preview.create_sheet(name)
 last=61 if name=='路径校验' else source.max_row
 for row in source.iter_rows(max_row=last):
  for c in row:
   cell=s.cell(c.row,c.column,c.value);sc=style.cell(c.row,c.column)
   cell.alignment=copy(sc.alignment);cell.fill=copy(sc.fill);cell.border=copy(sc.border);cell.number_format=sc.number_format;cell.protection=copy(sc.protection)
   ft=copy(sc.font);ft.name='Noto Serif CJK SC';ft.scheme=None;cell.font=ft
 for k,d in style.column_dimensions.items():s.column_dimensions[k].width=d.width
 for r in range(1,last+1):s.row_dimensions[r].height=style.row_dimensions[r].height
 s.page_setup=copy(style.page_setup);s.sheet_properties.pageSetUpPr=copy(style.sheet_properties.pageSetUpPr);s.print_title_rows='1:1';s.print_title_cols='A:B' if s.max_column>10 else None;s.print_area=s.dimensions
 for foot in [s.oddFooter,s.evenFooter,s.firstFooter]:foot.center.text='第 &P 页 / 共 &N 页';foot.center.font='Noto Serif CJK SC,Regular';foot.center.size=9
preview._named_styles[0].font=Font(name='Noto Serif CJK SC',size=11,scheme=None);preview.save(W/'第02轮版式预览.xlsx')
stats={'formula_caches':counter,'sha256':hashlib.sha256(dst.read_bytes()).hexdigest(),'bytes':dst.stat().st_size,'sheets':ff.sheetnames,'actual_cell_fonts':['宋体'],'footer_font':'宋体,Regular','errors':0}
(W/'第02轮文件核验.json').write_text(json.dumps(stats,ensure_ascii=False,indent=2));print(stats)
