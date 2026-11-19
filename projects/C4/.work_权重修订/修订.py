from pathlib import Path
import re,shutil,hashlib,csv,json
root=Path('/workspace/C4');base=root/'题目收集';src=base/'2026_1024_01'
original=(src/'题目.md').read_text()
original_sha=hashlib.sha256((src/'题目.md').read_bytes()).hexdigest()
assert original_sha=='ea43322668e4b8f636461f5d7e2b40da1b9e6691e6428bd6b3d9ab057d851930'
fields={l.split('|')[1].strip():l.split('|')[2].strip() for l in original.splitlines()[2:]}
parts=fields['考点rubric'].split('<br>');assert len(parts)==34
oldweights=[int(re.search(r'【(\d+)分】',s).group(1)) for s in parts[1:]]
changes={3:4,4:4,6:5,7:5,8:2,9:3,11:2,12:3,13:3,14:3,15:3,16:3,18:3,19:2,20:2,22:4,23:4,25:6,26:2,28:4,30:3,32:3}
newweights=[changes.get(i,v) for i,v in enumerate(oldweights,1)]
passed={1,2,8,9,11,12,13,14,15,16,17,18,19,20,24,26,27,30}
assert len(newweights)==33 and sum(newweights)==100 and sum(oldweights)==100
assert sum(oldweights[i-1] for i in passed)==57
assert sum(newweights[i-1] for i in passed)==46
oldnote='本版为新增工作范围后的独立评分，不回改原版实测64分。'
newnote='本版仅调整各考点权重，通过条件及承前计算保护与原33项规则一致。这是知悉上一版57分后的事后权重修订；原57分保留，同一答卷的加权回算须单独标明，不能作新一轮独立实测结果。'
assert oldnote in parts[0]
newparts=[parts[0].replace(oldnote,newnote)]
for i,(t,w) in enumerate(zip(parts[1:],newweights),1):
 assert t.startswith(f'{i:02d}．')
 changed=re.sub(r'【\d+分】',f'【{w}分】',t,count=1)
 assert re.sub(r'【\d+分】','【分值】',changed)==re.sub(r'【\d+分】','【分值】',t)
 newparts.append(changed)
fields['考点rubric']='<br>'.join(newparts)
newtext='| 字段 | 内容 |\n| --- | --- |\n'+''.join(f'| {k} | {v} |\n' for k,v in fields.items())
serial=1
while (base/f'2026_1024_{serial:02d}').exists():serial+=1
dest=base/f'2026_1024_{serial:02d}';dest.mkdir();shutil.copytree(src/'附件',dest/'附件')
shutil.copy2(src/'来源与附件校验清单.tsv',dest/'来源与附件校验清单.tsv')
(dest/'题目.md').write_text(newtext)
rows=[]
for i,(old,new,t) in enumerate(zip(oldweights,newweights,parts[1:]),1):
 title=t.split('】',1)[1].split('：',1)[0]
 rows.append(f'| {i:02d} | {title} | {old} | {new} | {"通过" if i in passed else "未通过"} | {new if i in passed else 0} |')
modules=[('项目事实、资金桥接与收入权属',1,7),('成本审查与现金流复核',8,13),('双参数敏感性与资金属性',14,22),('债券付款与到期资金核验',23,25),('发行披露核对与纠正',26,29),('审议意见与整改闭环',30,33)]
modrows=[]
for title,lo,hi in modules:
 op=sum(oldweights[lo-1:hi]);np=sum(newweights[lo-1:hi]);os=sum(oldweights[i-1] for i in passed if lo<=i<=hi);ns=sum(newweights[i-1] for i in passed if lo<=i<=hi)
 modrows.append(f'| {title} | {lo:02d}—{hi:02d} | {os}/{op} | {ns}/{np} |')
explanation='''# 权重修订及回算说明（不投喂被测模型）

本版按用户2026年10月24日的最新要求，仅调整评分权重。题干、七份输入、标准答案、33项考点的通过条件及承前计算保护均保持原样。源版本为 `../2026_1024_01/题目.md`，不覆盖该版本及其冻结记录；本目录另存新版供后续使用。

按用户评价报告提供的18项通过、15项未通过判定，原权重57/100分，新权重回算46/100分。这里只做明确标识的事后加权回算，不是重新阅卷，也不是新一轮模型实测。没有原始Word和运行记录，不能独立确认报告中的各项判定；若今后原件复核改变通过项集合，须按同一新权重据实重算，不保证仍低于50分。

本次保留承前保护、原误差容限和等效答案，不增加考点或修改原通过条件。评分侧重可供主管部门采用的复核意见：收入取得机制、资金属性、旧券责任边界和付款日前资金核验的权重提高；经营模型和敏感性仍占较大比重。具体调整是资金及收入权属20→25分、付款核验9→12分；成本与现金流18→15分、双参数及资金属性31→26分。披露及审议两模块各保持11分，内部提高完整指标纠正和修订闭环的相对权重。

这是在看到旧答卷表现之后选择的权重，存在事后选择偏差。不能用46分反过来宣称题目实际变难，或宣称完成了新规则下得分≤50分的独立测试。原57分必须与46分一并保留。后续测试前固定本版规则，再记录新答卷、逐项证据、模型版本及实际步数/时长；不再按新答卷结果临时调权。题干未变，任务本身的推理复杂度没有因改分值而增加。

## 模块回算

| 模块 | 考点 | 原规则得分/满分 | 新规则回算/满分 |
| --- | --- | --- | --- |
'''+ '\n'.join(modrows)+'''
| 合计 | 33项 | 57/100 | 46/100 |

## 逐项权重与回算

以下通过状态全部沿用用户提供的评价报告，没有自行将任何“通过”改成“未通过”。原报告第10项票息错误产生的后续0.15万元传导继续受保护，不在后续项再扣分；第17项的通过判定也原样沿用，不因希望低分而另行收紧。

| 编号 | 考点 | 原分值 | 新分值 | 用户报告判定 | 新权重得分 |
| --- | --- | --- | --- | --- | --- |
'''+ '\n'.join(rows)+'''
| 合计 | 33项 | 100 | 100 | 18项通过 | 46 |

测试投喂仍只使用题目.md的“题目-文字”字段和附件目录七份材料，不投喂整份题目.md、评分标准、标准答案或本说明。输入材料已齐备，本次不需要新增或手动下载。
'''
(dest/'权重修订及回算说明.md').write_text(explanation)
finalfields={l.split('|')[1].strip():l.split('|')[2].strip() for l in newtext.splitlines()[2:]}
oldfields={l.split('|')[1].strip():l.split('|')[2].strip() for l in original.splitlines()[2:]}
assert len(newtext.splitlines())==14 and all(l.count('|')==3 for l in newtext.splitlines())
assert len(finalfields)==12 and all(finalfields[k]==v for k,v in oldfields.items() if k!='考点rubric')
assert all(re.sub(r'【\d+分】','【分值】',a)==re.sub(r'【\d+分】','【分值】',b) for a,b in zip(newparts[1:],parts[1:]))
assert '是否' not in finalfields['考点rubric']
assert finalfields['标准答案-附件']=='无（标准答案仅用文字说明）'
assert len(list((dest/'附件').iterdir()))==7
for r in csv.DictReader((dest/'来源与附件校验清单.tsv').open(),delimiter='\t'):
 p=dest/'附件'/r['文件名'];raw=p.read_bytes()
 assert p.name in finalfields['题目-附件'] and raw==(src/'附件'/p.name).read_bytes()
 assert len(raw)==int(r['字节数']) and hashlib.sha256(raw).hexdigest()==r['SHA256']
assert hashlib.sha256((src/'题目.md').read_bytes()).hexdigest()==original_sha
newsha=hashlib.sha256((dest/'题目.md').read_bytes()).hexdigest()
record=f'''# 验收记录（不投喂被测模型）

修订日期：2026-10-24。源题目SHA256：`{original_sha}`；新题目SHA256：`{newsha}`。

- 原目录及当日已占用序号均未覆盖，本版新建于 `{dest.name}`。
- 题目.md保持一个两列表格、十二个指定字段；除“考点rubric”外其余十一字段与源版逐字一致。
- 33项考点通过条件逐字一致，仅分值与版本说明改变；共100分，仍为二元计分，等效答案、数值误差及承前保护保持原样。
- 七份输入及来源清单与源版逐字节一致，文件名称、字节数及SHA256复核相符，没有增加解答、评分或计算文件到输入附件。
- 回算程序验证原18个通过项按旧权重为57分、按新权重为46分；未改变任何通过状态。原57分和新46分均在说明中保留。
- 本版权重在收到57分反馈后修订，46分标为事后加权回算。没有本版独立模型实测或对原Word的重新阅卷记录，不据此宣布满足难度得分、步数或时长门槛。
'''
(dest/'验收记录.md').write_text(record)
result={'destination':str(dest),'criteria':len(newweights),'total':sum(newweights),'old_score':57,'retrospective_score':46,'source_sha256':original_sha,'new_sha256':newsha,'all_other_fields_identical':True,'passing_conditions_identical':True,'attachments_identical':True}
(root/'.work_权重修订/校验结果.json').write_text(json.dumps(result,ensure_ascii=False,indent=2))
print(json.dumps(result,ensure_ascii=False,indent=2))
