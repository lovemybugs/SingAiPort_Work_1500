from pathlib import Path
import openpyxl, subprocess, shutil, json, copy
R=Path('/root/Work/work261116/工作区/2026_1116_03/第01轮');W=R/'角色4核验';F=R/'标准答案附件/象山县近期消防建设会审工作簿.xlsx'
old=R/'标准答案附件/象山县近期消防建设会审测算.xlsx'
if old.exists(): old.rename(W/'初稿_已替代.xlsx')
p=W/'文字标答草稿.md'; t=p.read_text().replace('人数为同班同时执勤人数。','资源比较中的人数为同班同时执勤人数；现状人员列按原表记录，未据此认定同班。').replace('三级情景','三组情景');p.write_text(t)
T=W/'改参输入';O=W/'改参重算';T.mkdir(exist_ok=True);O.mkdir(exist_ok=True)
cases={'默认':({},[3,2,1]),'提高3315及60':({'B4':3315,'B5':60},[3,3,2]),'资金2200':({'B4':2200},[2,2,1]),'人数44':({'B5':44},[2,2,1]),'上限4000及100':({'B4':4000,'B5':100},[3,3,3]),'B大目湾改二级':({'B15':'二级'},[3,3,1])}
for name,(changes,expected) in cases.items():
 wb=openpyxl.load_workbook(F)
 for cell,val in changes.items():wb['参数'][cell]=val
 wb.save(T/f'{name}.xlsx')
cmd=['libreoffice',f'-env:UserInstallation=file://{W}/lo_test','--headless','--convert-to','xlsx','--outdir',str(O)]+[str(p) for p in T.glob('*.xlsx')]
r=subprocess.run(cmd,capture_output=True,text=True,timeout=60);(W/'重算运行.txt').write_text(r.stdout+r.stderr)
results=[]
for name,(changes,expected) in cases.items():
 wb=openpyxl.load_workbook(O/f'{name}.xlsx',data_only=True); sh=wb['情景汇总']; counts=[sh.cell(r,7).value for r in range(4,7)];errors=[(s.title,c.coordinate,c.value) for s in wb for row in s for c in row if c.data_type=='e'];assert not errors,errors;assert counts==expected,(name,counts)
 if name in ['资金2200','人数44']:assert sh['H5'].value=='工业园+西周；',sh['H5'].value
 if name=='B大目湾改二级':assert [sh.cell(5,c).value for c in [2,3,4]]==[6,45,3060]
 results.append({'case':name,'input':changes,'max_stations':counts,'optimal_sets':[sh.cell(r,8).value for r in range(4,7)],'errors':errors})
# Compare all cached outputs in original to independently recalculated default copy.
a=openpyxl.load_workbook(F,data_only=True);b=openpyxl.load_workbook(O/'默认.xlsx',data_only=True);f=openpyxl.load_workbook(F);diff=[]
for s in f:
 for row in s:
  for c in row:
   if c.data_type=='f':
    x=a[s.title][c.coordinate].value;y=b[s.title][c.coordinate].value
    if x!=y and not (x=='' and y is None):diff.append((s.title,c.coordinate,x,y))
assert not diff,diff
assert all(c.font.name=='宋体' for s in f for row in s for c in row if c.value is not None)
results.append({'formula_count':sum(c.data_type=='f' for s in f for row in s for c in row),'cached_result_differences':diff,'declared_font':'宋体','validations':len(f['参数'].data_validations.dataValidation)})
(W/'联动核验结果.json').write_text(json.dumps(results,ensure_ascii=False,indent=2));print(json.dumps(results,ensure_ascii=False,indent=2))
# Create explicitly labelled preview only. Final file keeps 宋体 declaration and validated caches.
P=W/'预览';P.mkdir(exist_ok=True)
for s in f:
 for row in s:
  for c in row:
   ff=copy.copy(c.font);ff.name='Noto Serif CJK SC';c.font=ff
f.save(P/'思源宋体预览.xlsx')
r=subprocess.run(['libreoffice',f'-env:UserInstallation=file://{W}/lo_preview','--headless','--convert-to','pdf','--outdir',str(P),str(P/'思源宋体预览.xlsx')],capture_output=True,text=True,timeout=60);(W/'预览运行.txt').write_text(r.stdout+r.stderr);print(r.stdout)
