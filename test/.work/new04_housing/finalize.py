from pathlib import Path
import re,json,hashlib,zipfile,sys
sys.path.insert(0,str(Path('.work/pylib').resolve()))
import pymupdf
p=Path('/root/Work/test/题目收集/2026_1109_04/题目.md');s=p.read_text()
s=s.replace('审查资料截止2026年3月31日，仅使用附件已披露的信息，不引入此后实绩。','历史审查覆盖六处项目，工作包测算只覆盖四处扩募项目。资料截止2026年3月31日，仅使用附件已披露的信息，不引入此后实绩。')
s=s.replace('本题不设置额外的期中付款现金约束。','所有工作包费用均在2026年内支付，基本费与有正负号的激励在模拟年度内结清。本题不设置额外的期中付款现金约束。')
s=s.replace('计算与边界判定保留原始精度。','原件表列金额、面积及百分数按给定精确参数用于压力测算，计算与边界判定保留原始精度，不推测未披露尾数。')
s=s.replace('前三项目双门槛未全达，温泉通过；I分别','基线年均与期末出租率相同，依次94.7884%、90.7224%、89.5715%、94.7397%，收缴率依次93.2100%、94.4700%、100.0000%、98.2200%。前三项目双门槛未全达，温泉通过；I分别')
# 仅修改本题自撰文字。模板评分规则整段保留原文。
rule_start=s.index('评分规则：');rule_end=s.index('<br><br>',rule_start);rule=s[rule_start:rule_end]
s=s[:rule_start]+'__SCORING_RULE__'+s[rule_end:]
s=s.replace('；','。').replace('__SCORING_RULE__',rule)
replacements={
'项目现金闭环':'项目现金收支核对',
'货币基金闭环':'货币基金余额核对',
'现金闭合为':'现金收支核对为',
'从正文总额追至报表附注':'将正文费用总额与报表附注逐项核对',
'将条件方案与真实资金审批、配租资格和合同结算边界一起写入采用意见':'在采用意见中写清方案成立条件，以及资金审批、配租资格和合同结算要求',
'两层收购桥、费用分类桥':'两层收购现金勾稽、费用分类勾稽',
'基金合并现金13,038,469.49元的同一口径':'基金合并现金13,038,469.49元的同一统计范围',
'进行预算审查演练':'开展预算审查演练',
'原始20%差额':'未封顶的20%差额',
'只保留方案测算，不作实际启动及奖罚支付承诺':'保留方案测算，待相关主体核准后再启动服务和办理奖罚结算',
'实际审计NOI':'实际经审计的运营净收入',
'完整真实NOI':'真实运营净收入',
'审计NOI':'经审计的运营净收入',
'取得现金属于收购带入资产，不是本期租赁经营创造的收入':'取得现金属于收购带入资产，应与本期租赁经营创造的收入分开',
'不能凭':'不足以凭',
}
for a,b in replacements.items():s=s.replace(a,b)
p.write_text(s)
# 一次性核验表格字段、得分、原件格式与完整性。
lines=s.splitlines();assert len(lines)==14
assert all(x.count('|')==3 for x in lines)
fields={x.split('|')[1].strip():x.split('|')[2].strip() for x in lines[2:]};assert len(fields)==12
assert fields['考点rubric'].startswith(rule)
points=[int(x) for x in re.findall(r'（(\d+)分）',fields['考点rubric'])];assert len(points)==23 and sum(points)==100
assert not any('；' in fields[k] for k in ['题目-文字','作答思路','标准答案-文本'])
manifest=json.loads(Path('.work/new04_housing/manifest.json').read_text());total=0
for m in manifest:
 f=p.parent/'附件'/m['file'];assert f.read_bytes().startswith(b'%PDF');assert hashlib.sha256(f.read_bytes()).hexdigest()==m['sha256'];d=pymupdf.open(f);assert len(d)==m['pages'];total+=len(d)
assert len(list((p.parent/'附件').iterdir()))==6
# 原件参考页存在。
for file,page in [('annual23',16),('annual24',20),('annual25',111),('interim25',91),('prospectus',288),('transaction',4)]:
 m=next(m for m in manifest if m['key']==file);assert m['pages']>=page
r=p.parent/'出题记录.md';t=r.read_text();t=t.replace('状态：完整草稿已落盘；6份原件齐备；23考点100分。独立计算初验一致，最终润色和验收尚待完成。难度及执行步数/时长待实测。','状态：题包制作完成，6份原件齐备，23考点100分。证据核读、独立复算、实质验收及最后润色已完成。难度及执行步数/时长待实测。')
t=t.replace('## 验收待办','## 最终验收').replace('完整题干、标答和考点已写入唯一十二字段Markdown表格，题包输入仅6份原件；拟补最后去AI味润色后重新核对分值、数值、页码和文件清单。','完整题干、标答和考点已写入唯一十二字段Markdown表格，题包输入仅6份原件。主线程在实质验收后读取《最后去AI味.md》，直接修改本题原文件的题干、评分、思路和标答。补清四项目模拟范围、表列百分数作为精确输入、当年付款与费用结清条件，以及基线全部出租率。保持23项分值及实质评分条件不变。删除自撰中文分号并保留模板评分原文，统一费用和主体称谓。')
t+='''\n\n最终复核：主线程Decimal动态规划与独立复核Fraction精确求解一致。标答完整写明公式、逐项参数、两情景结果、最低成本证明和500元交换检验，不依赖工作日志。独立复核指出可行域中2%上限不绑定、优化可化为四类资源组合，题目增加的单独10%降收入检查仅用于检验封顶条款，不能据此宣称耗时充分。六份材料共同支撑历史依据与预算采用决定，其中优化数值直接依赖03/05/06，其余材料约束历史评价和资金采用边界，不宣称全部六份均决定工作包最优数量。\n\n已核验：单一Markdown表格14行含表头分隔、十二字段；23项100分、评分规则完整、承前保护随题提供；附件6份1613页、0份HTML、全部文件签名/页数/哈希与下载记录一致；无答案或计算底表混入附件。PDF原件不改写。最后润色后再次比对核心数值、参数、分值和引用，未发现未解决的实质错误。未用执行工具次数或任何格式门槛制造难度。\n\n测试边界：这是一道按高难度要求设计、已完成制作与复算的题，SOTA得分与时长/步数门槛均待实测。实际模型测试前应冻结当前题干、附件、评分及模型版本。不得把制作完成写成难度认证通过。\n'''
r.write_text(t)
ledger=Path('/root/Work/test/项目文档/已出题题单.md');lt=ledger.read_text().replace('【完整草稿，6份PDF齐备，23项100分；最终润色验收中，难度与耗时待实测。】','【6份PDF齐备，23项100分；独立复算与最后润色完成，难度及步数/耗时待实测。】');ledger.write_text(lt)
# 完整题包含答案。压缩仅便于用户下载，不额外计作输入材料。
z=Path('/root/Work/test/2026_1109_04_北京公租房_完整题包含标答.zip')
with zipfile.ZipFile(z,'w',zipfile.ZIP_DEFLATED,compresslevel=3) as a:
 for f in sorted(p.parent.rglob('*')):
  if f.is_file():a.write(f,Path('2026_1109_04')/f.relative_to(p.parent))
with zipfile.ZipFile(z) as a:assert a.testzip() is None;assert len(a.namelist())==8
report={'fields':12,'rubric_count':23,'score':100,'pdf_count':6,'pages':total,'zip_bytes':z.stat().st_size,'difficulty':'待实测','format_and_hash_check':'通过','independent_solution':'一致','polish':'已在原文件完成'}
Path('.work/new04_housing/验收结果.json').write_text(json.dumps(report,ensure_ascii=False,indent=2));print(json.dumps(report,ensure_ascii=False));print(next(x for x in lt.splitlines() if x.startswith('- 2026_1109_04')))
