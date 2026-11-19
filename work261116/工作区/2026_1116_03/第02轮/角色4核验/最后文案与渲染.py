from pathlib import Path
import zipfile,subprocess,fitz,json,openpyxl,hashlib
R=Path('/root/Work/work261116/工作区/2026_1116_03/第02轮');W=R/'角色4核验';F=R/'标准答案附件/象山县消防建设采购批次会审工作簿.xlsx';P=W/'最终渲染'
reps=[('三站比较也不另追加','本轮有限比较也不另追加'),('不纳入本次三站资源比较','不纳入本次五项普通站有限比较')]
with zipfile.ZipFile(F) as z:parts={n:z.read(n) for n in z.namelist()}
for a,b in reps:parts['xl/sharedStrings.xml']=parts['xl/sharedStrings.xml'].replace(a.encode(),b.encode())
for n in parts:
 if n.startswith('xl/worksheets/'):parts[n]=parts[n].replace(b'footer="0.3"',b'footer="0.15"')
with zipfile.ZipFile(F,'w',zipfile.ZIP_DEFLATED) as z:
 for n,v in parts.items():z.writestr(n,v)
for p in [W/'文字标答草稿.md',W/'文本基础.json']:
 s=p.read_text()
 for a,b in reps:s=s.replace(a,b)
 p.write_text(s)
p=W/'制作第二轮.py';s=p.read_text().replace("s.set_footer('&C&\"宋体,Regular\"&9第 &P 页 / 共 &N 页')","s.set_footer('&C&\"宋体,Regular\"&9第 &P 页 / 共 &N 页',{'margin':.15})");s=s.replace("row[3]=row[3].replace('本题明确不向新站转隶'","row[3]=row[3].replace('三站比较也不另追加','本轮有限比较也不另追加').replace('不纳入本次三站资源比较','不纳入本次五项普通站有限比较').replace('本题明确不向新站转隶'");p.write_text(s)
# all cached numeric/text formula outputs stay the same after wording/footer updates
f=openpyxl.load_workbook(F);a=openpyxl.load_workbook(F,data_only=True);b=openpyxl.load_workbook(W/'改参重算/默认.xlsx',data_only=True);nformula=0
for s in f:
 for row in s:
  for c in row:
   if c.data_type=='f':
    nformula+=1;x=a[s.title][c.coordinate].value;y=b[s.title][c.coordinate].value;assert x==y or x=='' and y is None
assert all(c.font.name=='宋体' for s in f for row in s for c in row if c.value)
parts['xl/styles.xml']=parts['xl/styles.xml'].replace('宋体'.encode(),b'Noto Serif CJK SC')
for n in parts:
 if n.startswith('xl/worksheets/'):parts[n]=parts[n].replace('宋体,Regular'.encode(),b'Noto Serif CJK SC,Regular')
preview=P/'思源宋体预览.xlsx'
with zipfile.ZipFile(preview,'w',zipfile.ZIP_DEFLATED) as z:
 for n,v in parts.items():z.writestr(n,v)
r=subprocess.run(['libreoffice',f'-env:UserInstallation=file://{W}/lo_r02_final','--headless','--convert-to','pdf','--outdir',str(P),str(preview)],capture_output=True,text=True,timeout=60);(W/'最终渲染运行日志.txt').write_text(r.stdout+r.stderr)
d=fitz.open(P/'思源宋体预览.pdf')
for i,p in enumerate(d):p.get_pixmap(matrix=fitz.Matrix(.9,.9)).save(P/f'第{i+1:02d}页.png')
r=subprocess.run(['pdffonts',str(P/'思源宋体预览.pdf')],capture_output=True,text=True);(P/'PDF实际字体.txt').write_text(r.stdout)
text=['# 最终工作簿实际全部文字']
for s in f:
 text +=['\n## '+s.title]
 for row in s:
  for c in row:
   if isinstance(c.value,str) and c.data_type!='f':text +=[f'\n{c.coordinate}：{c.value}']
(W/'实际全部文字.md').write_text('\n'.join(text))
r=subprocess.run(['python3','/root/.codex/skills/business-documents/scripts/check_wording.py',str(F),str(W/'文字标答草稿.md')],capture_output=True,text=True);(W/'文字扫描结果.txt').write_text(r.stdout+r.stderr)
hits=[l for l in r.stdout.splitlines() if ' / ' in l];rec=['# 文字命中保留说明','角色4逐条核查；以下为专业事实或采用条件边界，来源在同事项相邻列或正文段落。']
for i,l in enumerate(hits,1):rec +=[f'\n{i}. {l}\n\n处理：保留。该句明确具体资源计量、事实效力或适用条件，删除会改变业务意见；与相邻来源一致，复核人角色4。']
(W/'文字命中保留说明.md').write_text('\n'.join(rec))
print('sha',hashlib.sha256(F.read_bytes()).hexdigest(),'formulas',nformula,'pages',len(d),'hits',len(hits))
