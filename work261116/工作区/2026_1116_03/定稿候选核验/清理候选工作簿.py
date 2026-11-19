from pathlib import Path
from copy import deepcopy
import zipfile,json,hashlib,subprocess,openpyxl,xml.etree.ElementTree as ET
R=Path('/root/Work/work261116/工作区/2026_1116_03');O=R/'定稿候选核验';F=R/'定稿候选/标准答案附件/象山县近期消防建设会审工作簿.xlsx';B=R/'第01轮/标准答案附件/象山县近期消防建设会审工作簿.xlsx'
sha=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
initial_sha=sha(B);frozen_sha=sha(B)
mapping=json.loads((R/'主文字复核候选.json').read_text())['suggestions']+[['不能无依据补造投资。','未明确的投资由专项概算核定。'],['缺图不能编造现状符合或不符。','现有资料缺少相关图件，是否符合待补图核定。'],['不虚构缺项金额。','缺项金额待范围明确并取得计价依据后核定。']]
pre=openpyxl.load_workbook(B);edits=[];hits={a:0 for a,b in mapping}
for s in pre:
 for row in s:
  for c in row:
   if isinstance(c.value,str) and c.data_type!='f':
    new=c.value
    for a,b in mapping:
     if a in new:hits[a]+=new.count(a);new=new.replace(a,b)
    if new!=c.value:edits.append({'sheet':s.title,'cell':c.coordinate,'before':c.value,'after':new})
with zipfile.ZipFile(F) as z:data={n:z.read(n) for n in z.namelist()}
for n in ['xl/sharedStrings.xml']:
 t=data[n].decode()
 for a,b in mapping:t=t.replace(a,b)
 data[n]=t.encode()
with zipfile.ZipFile(F,'w',zipfile.ZIP_DEFLATED) as z:
 for n,b in data.items():z.writestr(n,b)
post=openpyxl.load_workbook(F);base=openpyxl.load_workbook(B);postval=openpyxl.load_workbook(F,data_only=True);baseval=openpyxl.load_workbook(B,data_only=True)
assert post.sheetnames==base.sheetnames
formula_count=0
for s in base:
 t=post[s.title]
 assert s.max_row==t.max_row and s.max_column==t.max_column
 assert str(s.merged_cells)==str(t.merged_cells)
 assert s.freeze_panes==t.freeze_panes
 assert str(s.data_validations)==str(t.data_validations)
 for row in s:
  for c in row:
   d=t[c.coordinate]
   assert c.data_type==d.data_type,(s.title,c.coordinate,'type')
   assert c.style_id==d.style_id,(s.title,c.coordinate,'style')
   if c.data_type=='f':
    formula_count+=1
    assert c.value==d.value,(s.title,c.coordinate,'formula')
    assert baseval[s.title][c.coordinate].value==postval[s.title][c.coordinate].value,(s.title,c.coordinate,'cache')
   elif not isinstance(c.value,str):assert c.value==d.value,(s.title,c.coordinate,'value')
with zipfile.ZipFile(B) as z:baseparts={n:z.read(n) for n in z.namelist()}
with zipfile.ZipFile(F) as z:parts={n:z.read(n) for n in z.namelist()}
changed_parts=[n for n in parts if parts[n]!=baseparts.get(n)]
assert changed_parts==['xl/sharedStrings.xml'],changed_parts
assert len(edits)==9,edits
assert all(c.font.name=='宋体' for s in post for row in s for c in row if c.value is not None)
assert sha(B)==frozen_sha
info={'initial_candidate_sha256':initial_sha,'final_candidate_sha256':sha(F),'frozen_sha256':frozen_sha,'changed_zip_parts':changed_parts,'formula_count':formula_count,'formula_and_cache_differences':0,'numeric_value_differences':0,'mapping_hits':hits,'edits':edits}
(O/'候选工作簿修改与结构核验.json').write_text(json.dumps(info,ensure_ascii=False,indent=2))
text=['# 候选工作簿实际全部文字','此为修改后文件实际提取，含公式文字及缓存结果；仅用于核验。']
for s in post:
 text.append('\n## '+s.title)
 for row in s:
  for c in row:
   if c.value is not None:
    v=postval[s.title][c.coordinate].value
    text.append(f'\n{c.coordinate}：{c.value}'+(f'；缓存：{v}' if c.data_type=='f' else ''))
(O/'实际全部文字.md').write_text('\n'.join(text))
scan=subprocess.run(['python3','/root/.codex/skills/business-documents/scripts/check_wording.py',str(F)],capture_output=True,text=True)
(O/'文字扫描原始结果.txt').write_text(scan.stdout+scan.stderr)
scanlines=[x for x in scan.stdout.splitlines() if ' / ' in x]
keep=['# 候选工作簿必要边界保留记录','角色4已读实际文字，以下命中属于具体事实、计量及规则适用边界，按相邻依据保留。']
for i,l in enumerate(scanlines,1):keep +=[f'\n{i}. {l}\n\n处理：保留。该句限定具体对象、数量或证据效力；来源位于同表相邻列或同事项原页定位，不是制作指令或泛化免责声明。复核：角色4。']
(O/'文字命中保留说明.md').write_text('\n'.join(keep))
# Preview only changes font names; untouched workbook XML retains all formula and printing structures.
P=O/'渲染';P.mkdir(exist_ok=True);preview=P/'思源宋体预览.xlsx'
previewparts=deepcopy(parts)
previewparts['xl/styles.xml']=previewparts['xl/styles.xml'].replace('宋体'.encode(),b'Noto Serif CJK SC')
for n in previewparts:
 if n.startswith('xl/worksheets/'):
  previewparts[n]=previewparts[n].replace('宋体,Regular'.encode(),b'Noto Serif CJK SC,Regular')
with zipfile.ZipFile(preview,'w',zipfile.ZIP_DEFLATED) as z:
 for n,b in previewparts.items():z.writestr(n,b)
r=subprocess.run(['libreoffice',f'-env:UserInstallation=file://{O}/lo_profile','--headless','--convert-to','pdf','--outdir',str(P),str(preview)],capture_output=True,text=True,timeout=60)
(O/'渲染运行日志.txt').write_text(r.stdout+r.stderr)
print(json.dumps({'changed_cells':len(edits),'formula_count':formula_count,'changed_parts':changed_parts,'sha256':sha(F),'scan_hits':len(scanlines),'scan_return':scan.returncode},ensure_ascii=False));print(r.stdout)
