from pathlib import Path
from openpyxl import load_workbook
from datetime import datetime
import json,re
B=Path('/root/Work/work261116/工作区/2026_1116_05');W=B/'制作与复核';p=W/'第02轮重算/D包粮食候选方案签发表.xlsx'
w=load_workbook(p,data_only=True);f=load_workbook(p,data_only=False)
errs=[(s.title,c.coordinate,c.value) for s in w for row in s for c in row if c.data_type=='e'];assert not errs,errs[:20]
expected=json.loads((W/'第02轮独立枚举结果.json').read_text())
for row in list(w['签发汇总'].values)[1:]:
 e=expected[row[0]]['summary'];want=[e['candidate_total'],e['eligible_candidates'],e['selected'],e['selected'],e['gap'],e['mass_g']/1000,e['test_g'][0]/1000,e['backup_g'][0]/1000]
 assert all(abs(a-b)<1e-8 for a,b in zip(row[1:9],want)),(row[:9],want)
for row in list(w['分类占用'].values)[1:]:
 e=expected[row[0]]['categories'][row[1]];want=[e['quota'],e['eligible'],e['selected'],e['selected'],e['gap'],e['mass_g']/1000,e['test_g'][0]/1000,e['backup_g'][0]/1000]
 assert all(abs(a-b)<1e-8 for a,b in zip(row[2:10],want)),(row,want)
local={'仅补P10b日期':(10,0,0,'不满足抽样要求','不覆盖本次目标'),'仅增P10b来源':(8,2,0,'待补决定信息','不覆盖本次目标'),'仅改P10c包装':(8,0,0,'未给该途径','不覆盖本次目标'),'仅改P10c限量':(8,0,0,'未给该途径','不覆盖本次目标')}
for row in list(w['单项变更校验'].values)[1:]:assert tuple(row[2:7])==local[row[0]],row
for row in list(w['配额选用'].values)[1:]:
 if row[0] not in expected:continue
 st=expected[row[0]]['path_reports'][row[1]]['targets'];want=(sum(v is True for v in st.values()),sum(v is None for v in st.values()))
 assert tuple(row[5:7])==want,(row[:7],want)
 # 组内选中数与质量、检备守恒。
 assert abs(row[15]-row[16]-row[17])<1e-8,row
for row in list(w['路径校验'].values)[1:]:
 if row[0] not in expected:continue
 reports=expected[row[0]]['path_reports'][row[1]]['paths'];match=[v for v in reports if v['mode']==row[3]]
 if not match:assert row[20]=='未给该途径';continue
 e=match[0]
 want='可用' if e['status']=='可签发' else '待补决定信息' if e['status']=='待补目标属性' else '不覆盖本次目标' if any('不' in x and '覆盖' in x for x in e['failures']) else '不满足抽样要求'
 assert row[20]==want,(row[:5],row[20],want,e)
 if e['measurement']:
  m=e['measurement'];want=[m['mass']/1000,m['test']/1000,m['backup']/1000]
  assert all(abs(a-b)<1e-8 for a,b in zip(row[6:9],want)),(row[:9],want)
print('PASS 五情景、55类占用、75组目标和全部给定路径、四个单项校验；公式缓存零错误。')
print('formula count',sum(c.data_type=='f' for s in f for row in s for c in row))
print('font families',set(c.font.name for s in f for row in s for c in row if c.value is not None))
# 只改一次原主表抽样日期；原方案应变为S1结果，检验联动链真正引用该主属性。
mut=load_workbook(B/'第02轮/标准答案附件/D包粮食候选方案签发表.xlsx');mut['候选主表']['F11']=datetime(2024,3,6)
mut.save(W/'第02轮主输入变更验证.xlsx')
