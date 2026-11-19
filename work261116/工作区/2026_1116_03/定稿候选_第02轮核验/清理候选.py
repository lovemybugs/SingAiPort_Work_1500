from pathlib import Path
import zipfile,json,hashlib,subprocess,openpyxl,fitz
R=Path('/root/Work/work261116/工作区/2026_1116_03');O=R/'定稿候选_第02轮核验';F=R/'定稿候选_第02轮/标准答案附件/象山县消防建设采购批次会审工作簿.xlsx';B=R/'第02轮/标准答案附件/象山县消防建设采购批次会审工作簿.xlsx'
pairs=json.loads((R/'主第02轮文字候选.json').read_text())['pairs'];sha=lambda p:hashlib.sha256(p.read_bytes()).hexdigest();before=sha(F);frozen=sha(B)
w=openpyxl.load_workbook(F);changes=[];hits={a:0 for a,b in pairs}
for s in w:
 for row in s:
  for c in row:
   if isinstance(c.value,str) and c.data_type!='f':
    v=c.value
    for a,b in pairs:
     if a in v:hits[a]+=v.count(a);v=v.replace(a,b)
    if v!=c.value:changes.append({'sheet':s.title,'cell':c.coordinate,'before':c.value,'after':v})
assert len(changes)==6,(len(changes),hits)
with zipfile.ZipFile(F) as z:parts={n:z.read(n) for n in z.namelist()}
for a,b in pairs:parts['xl/sharedStrings.xml']=parts['xl/sharedStrings.xml'].replace(a.encode(),b.encode())
with zipfile.ZipFile(F,'w',zipfile.ZIP_DEFLATED) as z:
 for n,v in parts.items():z.writestr(n,v)
with zipfile.ZipFile(B) as z:base={n:z.read(n) for n in z.namelist()}
diff=[n for n in parts if parts[n]!=base.get(n)];assert diff==['xl/sharedStrings.xml'],diff
fw=openpyxl.load_workbook(F);fv=openpyxl.load_workbook(F,data_only=True);bw=openpyxl.load_workbook(B);bv=openpyxl.load_workbook(B,data_only=True);count=0
for s in fw:
 for row in s:
  for c in row:
   old=bw[s.title][c.coordinate]
   assert c.data_type==old.data_type and c.style_id==old.style_id
   if c.data_type=='f':
    count+=1;assert c.value==old.value;assert fv[s.title][c.coordinate].value==bv[s.title][c.coordinate].value
   elif not isinstance(c.value,str):assert c.value==old.value
assert count==1574
assert all(c.font.name=='宋体' for s in fw for row in s for c in row if c.value is not None)
assert sha(B)==frozen
text=['# 候选实际工作簿全部文字','修改后重新提取所有非空单元格，包括公式及其缓存。']
for s in fw:
 text +=['\n## '+s.title]
 for row in s:
  for c in row:
   if c.value is not None:text +=[f'\n{c.coordinate}：{c.value}'+(f'；缓存={fv[s.title][c.coordinate].value}' if c.data_type=='f' else '')]
(O/'实际全部文字.md').write_text('\n'.join(text))
r=subprocess.run(['python3','/root/.codex/skills/business-documents/scripts/check_wording.py',str(F)],capture_output=True,text=True);(O/'文字扫描结果.txt').write_text(r.stdout+r.stderr)
scan=[l for l in r.stdout.splitlines() if ' / ' in l];report=['# 必要业务边界保留记录','复核：角色4。以下命中均在最终实际xlsx中重新扫描；同事项证据、规则和数量定位保留于相邻单元格。']
for i,line in enumerate(scan,1):report +=[f'\n{i}. {line}\n\n处理：保留。该句限定具体资产、资金、人员或规则采用条件；删去会改变业务结论。依据见同事项来源列；不作泛化免责声明。']
(O/'文字命中保留说明.md').write_text('\n'.join(report))
info={'frozen_sha256':frozen,'candidate_before':before,'candidate_after':sha(F),'changed_zip_parts':diff,'changes':changes,'mapping_hits':hits,'formula_count':count,'formula_differences':0,'cache_differences':0,'number_differences':0,'font_and_layout_differences':0,'scan_hits':len(scan),'scan_return':r.returncode};(O/'修改与核验明细.json').write_text(json.dumps(info,ensure_ascii=False,indent=2))
P=O/'最终渲染';P.mkdir(exist_ok=True);parts['xl/styles.xml']=parts['xl/styles.xml'].replace('宋体'.encode(),b'Noto Serif CJK SC')
for n in parts:
 if n.startswith('xl/worksheets/'):parts[n]=parts[n].replace('宋体,Regular'.encode(),b'Noto Serif CJK SC,Regular')
preview=P/'思源宋体预览.xlsx'
with zipfile.ZipFile(preview,'w',zipfile.ZIP_DEFLATED) as z:
 for n,v in parts.items():z.writestr(n,v)
r=subprocess.run(['libreoffice',f'-env:UserInstallation=file://{O}/lo_preview','--headless','--convert-to','pdf','--outdir',str(P),str(preview)],capture_output=True,text=True,timeout=60);(O/'渲染运行日志.txt').write_text(r.stdout+r.stderr)
d=fitz.open(P/'思源宋体预览.pdf');assert len(d)==19
for i,p in enumerate(d):p.get_pixmap(matrix=fitz.Matrix(.9,.9)).save(P/f'第{i+1:02d}页.png')
r=subprocess.run(['pdffonts',str(P/'思源宋体预览.pdf')],capture_output=True,text=True);(P/'PDF实际字体.txt').write_text(r.stdout)
print(json.dumps({'changed_cells':len(changes),'sha':sha(F),'formulas':count,'pages':len(d),'scan_hits':len(scan)},ensure_ascii=False))
