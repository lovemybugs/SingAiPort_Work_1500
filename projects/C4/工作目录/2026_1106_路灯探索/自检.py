from pathlib import Path
import json,re,hashlib
w=Path('/workspace/C4/工作目录/2026_1106_路灯探索')
m=json.loads((w/'题包位置.json').read_text());p=Path(m['path'])
s=(p/'题目.md').read_text();lines=s.splitlines()
expected=['一级行业','二级行业','L1职业簇','L2职业','任务名称','任务类型','题目-文字','题目-附件','考点rubric','作答思路','标准答案-文本','标准答案-附件']
assert len(lines)==14 and all(x.count('|')==3 for x in lines)
fields={x.split('|')[1].strip():x.split('|')[2].strip() for x in lines[2:]}
assert list(fields)==expected
assert fields['标准答案-附件']=='无（标准答案仅用文字说明）'
weights=re.findall(r'（(\d+)分）',fields['考点rubric'])
assert len(weights)==18 and sum(map(int,weights))==100
assert '是否' not in fields['考点rubric']
assert '最终只提交一份Word文档（.docx）' in fields['题目-文字']
assert '不要求制作表格' in fields['题目-文字']
# 检查内容覆盖，而不设答案篇幅阈值。
for content in ['储量和年度分销口径','主气化链与两期日量','槽车目标、作业窗口与共同供液','库存等效天数与年量补库','BOG量、设备上限与日目标','压力、温度与允许时段','可采用表述与核验安排']:
    assert content in fields['标准答案-文本']
assert sorted(x.name for x in (p/'附件').iterdir())==sorted(m['files'])
for src,fn in zip(['玉溪二期.pdf','玉溪二期批复.pdf'],m['files']):
    assert (w/src).read_bytes()==(p/'附件'/fn).read_bytes()
    assert fn in fields['题目-附件']
assert set(x.name for x in p.iterdir())=={'附件','题目.md','出题记录.md'}
assert '待实测' in (p/'出题记录.md').read_text()
result={'schema':'12字段，单个表格，14行','rubric':{'items':len(weights),'sum':sum(map(int,weights))},'attachment_count':len(m['files']),'answer_chars':len(fields['标准答案-文本']),'question_chars':len(fields['题目-文字']),'input_bytes_unchanged':True,'question_sha256':hashlib.sha256((p/'题目.md').read_bytes()).hexdigest(),'checked':str(p)}
(w/'自检结果.json').write_text(json.dumps(result,ensure_ascii=False,indent=2))
print(json.dumps(result,ensure_ascii=False,indent=2))
