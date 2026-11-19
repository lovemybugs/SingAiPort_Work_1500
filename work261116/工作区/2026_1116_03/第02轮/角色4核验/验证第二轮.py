from pathlib import Path
import json,subprocess,openpyxl,zipfile,copy
from 模型独算 import solve,DEFAULT,GRADES,MASKS
R=Path('/root/Work/work261116/工作区/2026_1116_03/第02轮');W=R/'角色4核验';F=R/'标准答案附件/象山县消防建设采购批次会审工作簿.xlsx';T=W/'改参输入';O=W/'改参重算';T.mkdir(exist_ok=True);O.mkdir(exist_ok=True)
cases={'默认':({},{}),'B恢复优先':({'B4':3715,'B5':1615},{'p1_money':3715,'p2_money':1615}),'C首批两站':({'B4':4000,'B5':1330,'B6':132},{'p1_money':4000,'p2_money':1330,'p1_people':132}),'全启用162人':({'B7':162},{'full_people':162}),'首批100人':({'B6':100},{'p1_people':100}),'总盘不足':({'B4':2000,'B5':500},{'p1_money':2000,'p2_money':500}),'B大目湾改二级':({'B20':'二级'},{})}
for name,(changes,_) in cases.items():
 w=openpyxl.load_workbook(F)
 for c,v in changes.items():w['参数'][c]=v
 w.save(T/f'{name}.xlsx')
r=subprocess.run(['libreoffice',f'-env:UserInstallation=file://{W}/lo_r02_tests','--headless','--convert-to','xlsx','--outdir',str(O)]+[str(x) for x in T.glob('*.xlsx')],capture_output=True,text=True,timeout=60);(W/'重算运行日志.txt').write_text(r.stdout+r.stderr)
results=[]
for name,(changes,p) in cases.items():
 g=copy.deepcopy(GRADES)
 if name=='B大目湾改二级':g[1][0]='二级'
 expected=solve(p,g);w=openpyxl.load_workbook(O/f'{name}.xlsx',data_only=True);errors=[(s.title,c.coordinate,c.value) for s in w for row in s for c in row if c.data_type=='e'];assert not errors,(name,errors)
 actual=[]
 for k,e in enumerate(expected['summary']):
  r=4+k;v=[w['两步结论'].cell(r,c).value for c in range(1,12)];actual.append(v)
  assert v[1]==e['count'],(name,'count',v,e)
  label=lambda bits:'+'.join(n for n,b in zip(['大目湾','工业园','西周'],bits) if b) or '不新启用'
  def name_list(ids):return '；'.join(label(MASKS[i]) for i in ids)+'；' if ids else None
  assert v[2]==name_list(e['first_masks']),(name,'first',v,e)
  assert v[3] in [name_list(e['second_masks']),'' if not e['second_masks'] else name_list(e['second_masks'])],(name,'second',v,e)
  for col,key in [(4,'delta'),(5,'first_allowance'),(6,'second_allowance'),(7,'full_cost'),(8,'full_people'),(9,'extra_people')]:assert v[col]==(e[key] if e[key] is not None else '无可行重排'),(name,key,v,e)
 results.append({'test':name,'inputs':changes,'results':actual,'formula_errors':errors})
# All native cached formula outputs must match actual Calc recalculation.
f=openpyxl.load_workbook(F);a=openpyxl.load_workbook(F,data_only=True);b=openpyxl.load_workbook(O/'默认.xlsx',data_only=True);diff=[];count=0
for s in f:
 for row in s:
  for c in row:
   if c.data_type=='f':
    count+=1;x=a[s.title][c.coordinate].value;y=b[s.title][c.coordinate].value
    if x!=y and not (x=='' and y is None):diff.append((s.title,c.coordinate,x,y))
assert not diff,diff
assert all(c.font.name=='宋体' for s in f for row in s for c in row if c.value is not None)
results.append({'formula_count':count,'all_cached_differences':diff,'declared_font':'宋体','sheet_count':len(f.sheetnames)})
(W/'改参核验结果.json').write_text(json.dumps(results,ensure_ascii=False,indent=2));print(json.dumps(results,ensure_ascii=False,indent=2))
# Render separate font-substituted preview without changing final cache or font declarations.
P=W/'最终渲染';P.mkdir(exist_ok=True)
with zipfile.ZipFile(F) as z:parts={n:z.read(n) for n in z.namelist()}
parts['xl/styles.xml']=parts['xl/styles.xml'].replace('宋体'.encode(),b'Noto Serif CJK SC')
for n in parts:
 if n.startswith('xl/worksheets/'):parts[n]=parts[n].replace('宋体,Regular'.encode(),b'Noto Serif CJK SC,Regular')
preview=P/'思源宋体预览.xlsx'
with zipfile.ZipFile(preview,'w',zipfile.ZIP_DEFLATED) as z:
 for n,v in parts.items():z.writestr(n,v)
r=subprocess.run(['libreoffice',f'-env:UserInstallation=file://{W}/lo_r02_preview','--headless','--convert-to','pdf','--outdir',str(P),str(preview)],capture_output=True,text=True,timeout=60);(W/'渲染运行日志.txt').write_text(r.stdout+r.stderr);print(r.stdout)
