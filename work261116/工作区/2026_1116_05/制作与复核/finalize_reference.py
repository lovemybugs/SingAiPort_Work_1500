from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font
from copy import copy
import math,zipfile,xml.etree.ElementTree as ET
b=Path('/root/Work/work261116/工作区/2026_1116_05');dst=b/'第01轮/标准答案附件/D包粮食抽检执行附表.xlsx';cached=b/'制作与复核/重算/D包粮食抽检执行附表.xlsx'
w=load_workbook(dst)
for s in w:
 for row in s:
  maxlines=1
  for c in row:
   if not c.value:continue
   # 成品直接格式及命名样式均保留宋体
   f=copy(c.font);f.name='宋体';f.scheme=None;c.font=f
   if c.data_type=='f':continue
   width=s.column_dimensions[c.column_letter].width or 13
   widthunits=sum(2 if ord(ch)>255 else 1 for ch in str(c.value))
   maxlines=max(maxlines,math.ceil(widthunits/max(5,width-1)))
  s.row_dimensions[row[0].row].height=max(40,min(220,maxlines*15+10))
 s.row_dimensions[1].height=44
 if s.max_column>20:
  s.page_setup.fitToWidth=2;s.print_title_cols='A:B'
 elif s.max_column>10:
  s.page_setup.fitToWidth=2;s.print_title_cols='A:B'
 w._named_styles[0].font=Font(name='宋体',size=11,scheme=None)
w.save(dst)
# 仅合并LibreOffice已计算的公式值，保留原样式、字体、验证和公式。
ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
with zipfile.ZipFile(dst) as z:original={n:z.read(n) for n in z.namelist()}
with zipfile.ZipFile(cached) as z:src={n:z.read(n) for n in z.namelist()}
count=0
for n,data in list(original.items()):
 if not(n.startswith('xl/worksheets/sheet') and n.endswith('.xml')):continue
 root=ET.fromstring(data);other=ET.fromstring(src[n]);by={c.get('r'):c for c in other.iter(ns+'c')}
 for c in root.iter(ns+'c'):
  if c.find(ns+'f') is None:continue
  sc=by[c.get('r')];sv=sc.find(ns+'v')
  for v in list(c.findall(ns+'v')):c.remove(v)
  if sv is not None:c.append(ET.fromstring(ET.tostring(sv)))
  if sc.get('t') in ['str','b','e']:c.set('t',sc.get('t'))
  else:c.pop('t',None) if False else c.attrib.pop('t',None)
  count+=1
 original[n]=ET.tostring(root,encoding='utf-8',xml_declaration=True)
with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as z:
 for n,data in original.items():z.writestr(n,data)
f=load_workbook(dst);v=load_workbook(dst,data_only=True)
assert set(c.font.name for s in f for row in s for c in row if c.value is not None)=={'宋体'}
assert not[(s.title,c.coordinate,c.value) for s in v for row in s for c in row if c.data_type=='e']
print('Final font declarations 宋体; formula caches',count)
# 阅读预览使用明确实装字体，不改交付文件。
for s in f:
 for row in s:
  for c in row:
   ft=copy(c.font);ft.name='Noto Serif CJK SC';ft.scheme=None;c.font=ft
f._named_styles[0].font=Font(name='Noto Serif CJK SC',size=11,scheme=None)
f.save(b/'制作与复核/版式预览.xlsx')
