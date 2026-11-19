from pathlib import Path
import zipfile,re,subprocess,json,openpyxl
from xml.sax.saxutils import escape
R=Path('/root/Work/work261116/工作区/2026_1116_03/第02轮');W=R/'角色4核验';F=R/'标准答案附件/象山县消防建设采购批次会审工作簿.xlsx'
with zipfile.ZipFile(F) as z:parts={n:z.read(n) for n in z.namelist()}
t=parts['xl/worksheets/sheet13.xml'].decode();edits=[]
for k in range(3):
 cell='B'+str(4+k);start=4+k*8;end=start+7;formula=f'IF(MAX(稳健组合!M{start}:M{end})<0,"首批必办升级不可行",INT(MAX(稳健组合!M{start}:M{end})/2))'
 pat=r'(<c r="'+cell+r'"[^>]*><f>)(.*?)(</f>)';m=re.search(pat,t);assert m is not None;edits.append({'cell':cell,'before':m.group(2),'after':formula});t=re.sub(pat,lambda m:m.group(1)+escape(formula)+m.group(3),t)
parts['xl/worksheets/sheet13.xml']=t.encode()
with zipfile.ZipFile(F,'w',zipfile.ZIP_DEFLATED) as z:
 for n,v in parts.items():z.writestr(n,v)
p=W/'制作第二轮.py';s=p.read_text();s=s.replace("f(s,r,1,f'=INT(MAX(稳健组合!M{start}:M{end})/2)',x['count'])","f(s,r,1,f'=IF(MAX(稳健组合!M{start}:M{end})<0,\"首批必办升级不可行\",INT(MAX(稳健组合!M{start}:M{end})/2))',x['count'])");p.write_text(s)
T=W/'边界输入';O=W/'边界重算';T.mkdir(exist_ok=True);O.mkdir(exist_ok=True)
for name,amt in [('默认',3650),('首批1000',1000)]:
 w=openpyxl.load_workbook(F);w['参数']['B4']=amt;w.save(T/f'{name}.xlsx')
r=subprocess.run(['libreoffice',f'-env:UserInstallation=file://{W}/lo_r02_edge','--headless','--convert-to','xlsx','--outdir',str(O)]+[str(p) for p in T.glob('*.xlsx')],capture_output=True,text=True,timeout=60);(W/'边界运行日志.txt').write_text(r.stdout+r.stderr)
res=[]
for name in ['默认','首批1000']:
 w=openpyxl.load_workbook(O/f'{name}.xlsx',data_only=True);rows=list(w['两步结论'].values)[3:6];errors=[(s.title,c.coordinate,c.value) for s in w for row in s for c in row if c.data_type=='e'];assert not errors
 if name=='默认':assert [x[1] for x in rows]==[2,2,1]
 else:assert all(x[1]=='首批必办升级不可行' and x[4]=='无可行重排' for x in rows)
 res.append({'test':name,'summary':rows,'errors':errors})
final=openpyxl.load_workbook(F);v=openpyxl.load_workbook(F,data_only=True);defv=openpyxl.load_workbook(O/'默认.xlsx',data_only=True)
for s in final:
 for row in s:
  for c in row:
   if c.data_type=='f':
    a=v[s.title][c.coordinate].value;b=defv[s.title][c.coordinate].value;assert a==b or a=='' and b is None
(W/'无可行边界核验.json').write_text(json.dumps({'three_formula_edits':edits,'tests':res,'all_default_caches_equal':True},ensure_ascii=False,indent=2));print(json.dumps(res,ensure_ascii=False))
