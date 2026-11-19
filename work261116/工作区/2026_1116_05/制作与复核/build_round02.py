from pathlib import Path
from datetime import datetime
from copy import copy
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.properties import CalcProperties
from openpyxl.utils import get_column_letter as L
import math,json
B=Path('/root/Work/work261116/工作区/2026_1116_05');W=B/'制作与复核';OUT=B/'第02轮/标准答案附件/D包粮食候选方案签发表.xlsx'
# 只载入独立候选与规则，不执行独解脚本末尾写文件段。
ns={};code=(W/'第02轮独立枚举.py').read_text();exec(code[:code.index("out={s:solve(s)")],ns)
groups=ns['GROUPS'];cats=ns['CATS'];quota=ns['QUOTA'];minimum=ns['MIN_M'];minn=ns['MIN_N']
oldwb=load_workbook(B/'第01轮/标准答案附件/D包粮食抽检执行附表.xlsx',data_only=True)
wb=Workbook();wb.remove(wb.active);wb._named_styles[0].font=Font(name='宋体',size=11,scheme=None);wb.calculation=CalcProperties(fullCalcOnLoad=True)
BLUE='17365D';YELLOW='FFF2CC';SCES=['原候选','S1','S2','S3','S2+S3']
LOCAL=['仅补P10b日期','仅增P10b来源','仅改P10c包装','仅改P10c限量']
ALLSC=SCES+LOCAL
def gs(label):
 return groups if label in SCES else [g for g in groups if g['id']==('P10b' if 'P10b' in label else 'P10c')]
def sh(name,headers,widths):
 s=wb.create_sheet(name);s.append(headers);s.freeze_panes='C2'
 for j,v in enumerate(widths,1):s.column_dimensions[L(j)].width=v
 return s
def tab(name,headers,rows,widths):
 s=sh(name,headers,widths)
 for row in rows:s.append(row)
 return s
def yes(v):return '是' if v is True else '否' if v is False else '未提供'
def dt(v):return datetime.fromisoformat(v) if v else None
# 采购计划与规则源表
rules=sh('计划与样量规则',['真实细类','采购计划批次','完整包装最低包数','常规最低kg','玉米分支最低kg','常规备样硬下界kg','玉米备样硬下界kg','生产分装最低份数','生产每份最低kg','玉米生产每份最低kg','流通或无包常规最低kg','流通或无包玉米最低kg','生产一般原包数','依据PDF页'],[27,20,24,20,24,26,27,25,25,27,30,30,24,35])
pg=['6','8','10','13','13—14','13—14','13—14','14','15','14—15','15']
for i,c in enumerate(cats):
 hard=1 if i in [0,1,3,4] else .6 if i in [7,9] else 0
 rules.append([c,quota[c],minn[c],minimum[c]/1000,2 if i==2 else 4 if i==10 else minimum[c]/1000,hard,1 if i in [2,10] else hard,8 if i>=8 else 0,.3 if i==9 else .2 if i>=8 else 0,.5 if i==10 else .3 if i==9 else .2 if i>=8 else 0,.5 if i in [2,8,10] else 1.2 if i==9 else minimum[c]/1000,2 if i in [2,10] else .5 if i==8 else 1.2 if i==9 else minimum[c]/1000,2 if i in [0,1,3,4,5,6,7] else 1,pg[i]])
# 命名与分类映射；来源从产品种类重建，未用候选错误登记分类。
products=['小麦粉','黑米','糙米','小米','挂面','玉米粉（片、渣）','汤圆粉','燕麦片','生湿面','发酵面','米线','玉米制成的其他谷物粉类制成品']
prodcat=[cats[i] for i in [0,3,1,3,2,4,5,6,7,8,9,10]]
tab('产品归类',['品名','实际细类','识别依据','细则PDF页'],[[p,c,'按产品种类核定；登记类别仅供比对，不驱动配额', '7、11—12'] for p,c in zip(products,prodcat)],[44,30,85,25])
# 完整11类检项规则静态源表，正式内容复用已逐项核原件的规则库。
lib=sh('检项规则库',list(next(oldwb['检项规则库'].values)),[28,43,16,86,23,15])
for row in list(oldwb['检项规则库'].values)[1:]:lib.append(row)
itemlist=[];cond={};lookup={}
for c,it,k,ex,p,t in list(oldwb['检项规则库'].values)[1:]:
 if it not in itemlist:itemlist.append(it)
 cond[k]=ex;lookup[c,it]=k
matrix=sh('条件矩阵',['真实细类']+itemlist,[28]+[25]*len(itemlist))
for c in cats:matrix.append([c]+[lookup.get((c,it),'na') for it in itemlist])
# 主输入：每组属性和可用路径仅录一次。编号与派生分类固定，黄色为输入。
headers=['组号','候选批次','品名','登记类别','含玉米/玉米制品','抽样日','生产日','色泽需检测','配料仅大米/大米粉','即食','非定量包装','菌落总数有限量','大肠菌群有限量','微生物二级/三级采样','完整路径给定','完整每包kg','完整可用包数','生产路径给定','生产原包数','生产分装份数','生产每份kg','流通路径给定','流通原包数','流通可得kg','无包路径给定','无包可得kg','一般作业及文书条件符合','实际细类（派生）','本次验算配额（引用计划）','输入说明']
master=sh('候选主表',headers,[15,18,44,28]+[23]*10+[22,22,25,22,20,22,22,22,20,22,22,22,32,30,32,85])
productby={'P01':products[0],'P02':products[1],'P03':products[2],'P04':products[3],'P05':products[4],'P06':products[5],'P07':products[6],'P08':products[7],'P09a':products[8],'P09b':products[8],'P10a':products[9],'P10b':products[9],'P10c':products[9],'P11':products[10],'P12':products[11]}
for r,g in enumerate(groups,2):
 paths={p['mode']:p for p in g['paths']};f=paths.get('完整包装');p=paths.get('生产大包分装');t=paths.get('流通大包分装');u=paths.get('无包装')
 vals=[g['id'],g['n'],productby[g['id']],g.get('registered',g['cat']),yes(g.get('corn')),dt(g.get('sample')),dt(g.get('produced')),yes(g.get('color')),yes(g.get('rice')),yes(g.get('ready')),yes(g.get('nonquant')),yes(g.get('limits')),yes(g.get('limits')),'是' if g.get('micro_sampling') else '未提供','是' if f else '否',f['g']/1000 if f else None,('充足' if f['cap']==100 else f['cap']) if f else None,'是' if p else '否',p['source'] if p else None,p['parts'] if p else None,p['g']/1000 if p else None,'是' if t else '否',t['source'] if t else None,t['available']/1000 if t else None,'是' if u else '否',u['available']/1000 if u else None,'是',f'=IFERROR(VLOOKUP(C{r},\'产品归类\'!$A$2:$B$13,2,FALSE),"待核分类")',f'=IFERROR(VLOOKUP(AB{r},\'计划与样量规则\'!$A$2:$N$12,2,FALSE),0)','非餐饮；一般条件含同批、合法来源、封样储运文书及生产清洁分装/密封/分别采样；数值仍单独校验。']
 master.append(vals)
 for col in range(2,28):master.cell(r,col).fill=PatternFill('solid',fgColor=YELLOW)
 for col in [6,7]:master.cell(r,col).number_format='yyyy-mm-dd'
# 本轮新增情景输入只录在变更表；组合情景引用S2/S3，不复制改写主表。
changes=tab('情景变更',['变更','作用组','抽样日变为','原包来源变为','非定量变为','菌落限量变为','大肠限量变为','含义'],[
['S1','P09b',datetime(2024,3,6),None,None,None,None,'其余保留主表原值'],['S2','P10b',datetime(2024,3,6),5,None,None,None,'同时补日期并增来源'],['S3','P10c',None,None,'是','是','是','可用路径仍引用主表；不新增生产途径'],['S2+S3','P10b','=C3','=D3',None,None,None,'组合引用S2'],['S2+S3','P10c',None,None,'=E4','=F4','=G4','组合引用S3']],[20,20,23,25,24,24,24,90])
for r in range(2,7):changes.cell(r,3).number_format='yyyy-mm-dd'
for r,cols in [(2,[3]),(3,[3,4]),(4,[5,6,7])]:
 for col in cols:changes.cell(r,col).fill=PatternFill('solid',fgColor=YELLOW)
# 五情景有效属性，全部从主表与变更表引用。列映射比主表右移一列。
eff=sh('情景属性',['情景']+headers,[18]+[master.column_dimensions[L(i)].width for i in range(1,31)])
rowmap={};blocks={}
for label in ALLSC:
 st=eff.max_row+1
 for g in gs(label):
  j=next(i+2 for i,z in enumerate(groups) if z["id"]==g["id"])
  r=eff.max_row+1;rowmap[label,g['id']]=r;vals=[label]
  override={}
  if label=='S1' and g['id']=='P09b':override={6:('C',2)}
  if label in ['S2','S2+S3'] and g['id']=='P10b':override={6:('C',3 if label=='S2' else 5),19:('D',3 if label=='S2' else 5)}
  if label in ['S3','S2+S3'] and g['id']=='P10c':override={11:('E',4 if label=='S3' else 6),12:('F',4 if label=='S3' else 6),13:('G',4 if label=='S3' else 6)}
  if label=='仅补P10b日期':override={6:('C',3)}
  if label=='仅增P10b来源':override={19:('D',3)}
  if label=='仅改P10c包装':override={11:('E',4)}
  if label=='仅改P10c限量':override={12:('F',4),13:('G',4)}
  for col in range(1,31):
   ref=f"'情景变更'!{override[col][0]}{override[col][1]}" if col in override else f"'候选主表'!{L(col)}{j}"
   vals.append(f'=IF({ref}="","",{ref})')
  eff.append(vals)
  for col in [7,8]:eff.cell(r,col).number_format='yyyy-mm-dd'
 blocks[label]=(st,eff.max_row)
# 条件项目通用公式。所有产品属性来自同一情景主记录，类别可随品名路由。
jud=sh('目标项目',['情景','组号','实际细类','项目','条件代码','适用状态','条件说明','待补字段','依据PDF页'],[18,17,29,43,20,24,92,65,25]);jranges={};micro_names=['菌落总数','大肠菌群','沙门氏菌','金黄色葡萄球菌'];micro_rows={}
for label in ALLSC:
 for g in gs(label):
  er=rowmap[label,g['id']];a=lambda c:f"'情景属性'!{c}{er}"
  st=jud.max_row+1;micro_rows[label,g['id']]=[]
  for k,it in enumerate(itemlist,2):
   r=jud.max_row+1;code=f'IFERROR(INDEX(\'条件矩阵\'!$B$2:${L(len(itemlist)+1)}$12,MATCH(C{r},\'条件矩阵\'!$A$2:$A$12,0),{k-1}),"unknown")'
   # 情景属性 F玉米 G抽样 H生产 I色泽 J米料 K即食 L非定量 M菌限 N肠限
   unknown=lambda c:f'OR({a(c)}="未提供",{a(c)}="")'
   dateunk=f'{a("G")}=""';old=f'AND({a("G")}<>"",{a("G")}<DATE(2024,3,6))'
   stat={
   'fixed':'"执行"',
   'corn':f'IF({a("F")}="是","执行",IF({a("F")}="否","不适用","待补"))',
   'date':f'IF({dateunk},"待补",IF({old},"不适用","执行"))',
   'color':f'IF(OR({a("I")}="否",{old}),"不适用",IF(OR({dateunk},{unknown("I")}),"待补","执行"))',
   'rice':f'IF(OR({a("J")}="否",AND({a("H")}<>"",{a("H")}<DATE(2023,6,30))),"不适用",IF(OR({a("H")}="",{unknown("J")}),"待补","执行"))',
   'oat':f'IF(OR({a("D")}="燕麦片",{a("D")}="豆粉"),"执行",IF({a("D")}="","待补","不适用"))',
   'tpc':f'IF({a("M")}="是","执行",IF({a("M")}="否","不适用","待补"))',
   'col':f'IF({a("N")}="是","执行",IF({a("N")}="否","不适用","待补"))',
   'path':f'IF(OR({a("L")}="否",{a("K")}="否"),"不适用",IF(OR({unknown("L")},{unknown("K")}),"待补","执行"))',
   'na':'"非本细类"'}
   result='"待核分类"'
   for codekey,expr in reversed(list(stat.items())):result=f'IF(E{r}="{codekey}",{expr},{result})'
   explain='"本项目类别和属性待核"'
   for codekey,text in reversed(list(cond.items())):explain=f'IF(E{r}="{codekey}","{text}",{explain})'
   explain=f'IF(E{r}="na","",{explain})'
   fields={'corn':'含玉米/是否玉米制品','date':'抽样日期','color':'抽样日期与色泽','rice':'生产日期与配料','oat':'具体品种','tpc':'明示菌落限量','col':'明示大肠限量','path':'非定量及即食属性'}
   fexpr='"实际分类"'
   for codekey,text in reversed(list(fields.items())):fexpr=f'IF(E{r}="{codekey}","{text}",{fexpr})'
   jud.append([f'={a("A")}',f'={a("B")}',f'={a("AC")}',it,'='+code,'='+result,'='+explain,f'=IF(F{r}="待补",{fexpr},IF(F{r}="待核分类","实际分类",""))','细则6—18；目标按合规完整包装参考'])
   if it in micro_names:micro_rows[label,g['id']].append(r)
  jranges[label,g['id']]=(st,jud.max_row)
# 每条路径的目标数、样量与独立来源分开核验；未给路径占位不能入选。
paths=sh('路径校验',['情景','组号','实际细类','路径','题设给定','所需完整包数','抽取总kg','检验kg','备份kg','原包来源下界','给定原包数','生产份数/完整可用包数','生产每份/完整每包kg','供给上限kg','目标执行项数','目标待定项数','目标微生物项数','微生物待定项数','样量及来源条件','当前目标覆盖','路径结论','处理动作','目标差额说明','路径参考最低kg','备样硬下界kg'],[18,17,28,24,20,24,20,20,20,25,23,32,32,25,24,24,25,25,43,34,35,94,90,27,24]);pranges={}
MODES=['完整包装','生产大包分装','流通大包分装','无包装']
for label in ALLSC:
 for g in gs(label):
  er=rowmap[label,g['id']];a=lambda c:f"'情景属性'!{c}{er}";st,en=jranges[label,g['id']];prs=[]
  for mi,mode in enumerate(MODES):
   r=paths.max_row+1;prs.append(r)
   # 规则数据引用按真实类别动态路由。
   lk=lambda col:f'IFERROR(VLOOKUP(C{r},\'计划与样量规则\'!$A$2:$N$12,{col},FALSE),0)'
   corn=f'{a("F")}="是"';mm=f'IF({corn},{lk(5)},{lk(4)})';hard=f'IF({corn},{lk(7)},{lk(6)})';n0=lk(3)
   fulln=f'IF({n0}=8,IF(AND(8*{a("Q")}>={mm},2*{a("Q")}>={hard}),8,ROUNDUP(MAX(10,{mm}/{a("Q")},2*{hard}/{a("Q")})/2,0)*2),ROUNDUP(MAX({n0},{mm}/{a("Q")},2*{hard}/{a("Q")})/2,0)*2)'
   reqsplit=f'IF({corn},{lk(12)},{lk(11)})'
   if mode=='完整包装':
    given=a('P');nexpr=f'IF(OR(NOT(ISNUMBER({a("Q")})),{a("Q")}<=0),0,{fulln})';mass=f'F{r}*{a("Q")}';back=f'IF(AND({n0}=8,F{r}=8),G{r}/4,G{r}/2)';sources='0';supplied='0';parts=a('R');unit=a('Q');cap='0';floor=mm
    bad=f'OR(AND(ISNUMBER({a("Q")}),{a("Q")}<=0),AND(ISNUMBER({a("R")}),{a("R")}<F{r}),{a("AB")}="否")';pending=f'OR(NOT(ISNUMBER({a("Q")})),AND({a("R")}<>"充足",NOT(ISNUMBER({a("R")}))),{a("AB")}<>"是")'
   elif mode=='生产大包分装':
    given=a('S');nexpr='0';mass=f'{a("U")}*{a("V")}';back=f'IF(AND({n0}=8,{a("U")}=8),G{r}/4,G{r}/2)';sources=f'IF(AND(Q{r}>0,{a("O")}="是"),5,{lk(13)})';supplied=a('T');parts=a('U');unit=a('V');cap='0';floor=mm
    lowerpart=f'IF({corn},{lk(10)},{lk(9)})'
    bad=f'OR(AND(ISNUMBER({a("T")}),{a("T")}<J{r}),AND(ISNUMBER({a("U")}),{a("U")}<{lk(8)}),AND(ISNUMBER({a("V")}),{a("V")}<{lowerpart}),AND(ISNUMBER({a("U")}),ISNUMBER({a("V")}),OR(G{r}<X{r},I{r}<Y{r})),{a("AB")}="否")'
    pending=f'OR(NOT(ISNUMBER({a("T")})),NOT(ISNUMBER({a("U")})),NOT(ISNUMBER({a("V")})),AND(Q{r}>0,{a("O")}="未提供"),{a("AB")}<>"是")'
   elif mode=='流通大包分装':
    given=a('W');nexpr='0';mass=reqsplit;back=f'G{r}/2';sources='1';supplied=a('X');parts='0';unit='0';cap=a('Y');floor=reqsplit
    bad=f'OR(AND(ISNUMBER({a("X")}),{a("X")}<1),AND(ISNUMBER({a("Y")}),{a("Y")}<G{r}),{a("AB")}="否")';pending=f'OR(NOT(ISNUMBER({a("X")})),NOT(ISNUMBER({a("Y")})),{a("AB")}<>"是",C{r}="挂面")'
   else:
    given=a('Z');nexpr='0';mass=reqsplit;back=f'G{r}/2';sources='0';supplied='0';parts='0';unit='0';cap=a('AA');floor=reqsplit
    bad=f'OR(AND(ISNUMBER({a("AA")}),{a("AA")}<G{r}),{a("AB")}="否")';pending=f'OR(NOT(ISNUMBER({a("AA")})),{a("AB")}<>"是")'
   mt='+'.join(f'IF(\'目标项目\'!F{q}="执行",1,0)' for q in micro_rows[label,g['id']]);mu='+'.join(f'IF(\'目标项目\'!F{q}="待补",1,0)' for q in micro_rows[label,g['id']])
   cover=f'IF(Q{r}>0,"不覆盖已定微生物",IF(R{r}>0,"待定微生物目标","覆盖已定目标"))' if mi>=2 else '"覆盖已定目标"'
   rows=[f'={a("A")}',f'={a("B")}',f'={a("AC")}',mode,f'={given}',f'=IF(E{r}="是",{nexpr},0)',f'=IF(E{r}="是",IFERROR({mass},0),0)',f'=G{r}-I{r}',f'=IF(E{r}="是",{back},0)',f'=IF(E{r}="是",{sources},0)',f'=IF(E{r}="是",{supplied},0)',f'=IF(E{r}="是",{parts},0)',f'=IF(E{r}="是",{unit},0)',f'=IF(E{r}="是",{cap},0)',f'=COUNTIF(\'目标项目\'!F{st}:F{en},"执行")',f'=COUNTIF(\'目标项目\'!F{st}:F{en},"待补")+COUNTIF(\'目标项目\'!F{st}:F{en},"待核分类")','='+mt,'='+mu,f'=IF(E{r}<>"是","未给该途径",IF({bad},"已知数量/来源或作业不符",IF({pending},"路径参数待补","符合")))',f'=IF(E{r}<>"是","—",{cover})',f'=IF(E{r}<>"是","未给该途径",IF(S{r}="已知数量/来源或作业不符","不满足抽样要求",IF(T{r}="不覆盖已定微生物","不覆盖本次目标",IF(OR(S{r}="路径参数待补",P{r}>0,T{r}="待定微生物目标"),"待补决定信息","可用"))))',None,None,f'=IF(E{r}="是",{floor},0)',f'=IF(E{r}="是",{hard},0)']
   paths.append(rows)
   paths.cell(r,22,f'=IF(U{r}="未给该途径","无可选路径，不补造库存",IF(U{r}="不满足抽样要求","保留已知缺陷；补正或按规范重新采样，实际不规范来样书面拒收并报组织部门",IF(U{r}="不覆盖本次目标","向组织部门申请调整途径或任务；本题不自行减少目标",IF(U{r}="待补决定信息","抽样单位补标签、日期或路径资料，承检机构核目标与样量后再签发","可列入候选；实际接收核样品记录、方法需量与独立来源"))))')
   paths.cell(r,23,f'=IF(E{r}<>"是","",IF(P{r}>0,"另有决定性目标待补；见目标项目","")&IF(T{r}="不覆盖已定微生物","；该路径不实施4类微生物，缺少当前已定微生物目标","")&IF(AND(D{r}="生产大包分装",K{r}<J{r}),"；原大包来源少于要求","")&IF(AND(D{r}="完整包装",ISNUMBER(L{r}),L{r}<F{r}),"；完整包装供给少于所需整数包数",""))')
  pranges[label,g['id']]=prs
# 配额选择：先取得每组最小可行途径，再同类按净量排序；相同净量用固定组序展示一个并列解。
sel=sh('配额选用',['情景','组号','实际细类','候选数','本次配额','目标执行项','目标待补项','合格候选数','最小单批kg','同类先序候选数','选中批数','展示途径','同量可替代途径','单批检验kg','单批备份kg','合计净质量kg','合计检验kg','合计备份kg','展示选中编号','未入选原因'],[18,18,29,19,20,22,22,22,22,25,21,29,75,23,23,25,25,25,45,94]);srows={};sblocks={}
for label in ALLSC:
 begin=sel.max_row+1
 for g in gs(label):
  r=sel.max_row+1;srows[label,g['id']]=r;er=rowmap[label,g['id']];prs=pranges[label,g['id']];a=lambda c:f"'情景属性'!{c}{er}"
  candidates=','.join(f'IF(\'路径校验\'!U{p}="可用",\'路径校验\'!G{p},1E+9)' for p in prs)
  count='+'.join(f'IF(\'路径校验\'!U{p}="可用",1,0)' for p in prs)
  best=f'MIN({candidates})'
  def pick(col,default='0'):
   expr=default
   for p in reversed(prs):expr=f'IF(AND(\'路径校验\'!U{p}="可用",\'路径校验\'!G{p}=I{r}),\'路径校验\'!{col}{p},{expr})'
   return expr
  alts='&'.join(f'IF(AND(\'路径校验\'!U{p}="可用",\'路径校验\'!G{p}=I{r}),\'路径校验\'!D{p}&"；","")' for p in prs)
  sel.append([label,f'={a("B")}',f'={a("AC")}',f'={a("C")}',f'={a("AD")}',f"='路径校验'!O{prs[0]}",f"='路径校验'!P{prs[0]}",f'=IF(({count})>0,D{r},0)',f'=IF(H{r}>0,{best},0)',None,None,'='+pick('D','"—"'),'='+alts,'='+pick('H'),'='+pick('I'),f'=K{r}*I{r}',f'=K{r}*N{r}',f'=K{r}*O{r}',f'=IF(K{r}=0,"—",B{r}&"-1至"&B{r}&"-"&K{r})',None])
 end=sel.max_row;sblocks[label]=(begin,end)
 for r in range(begin,end+1):
  if label in SCES:
   less=f'SUMIFS($H${begin}:$H${end},$C${begin}:$C${end},C{r},$I${begin}:$I${end},"<"&I{r})'
   equal='0' if r==begin else f'SUMIFS($H${begin}:H{r-1},$C${begin}:C{r-1},C{r},$I${begin}:I{r-1},I{r})'
   sel.cell(r,10,f'={less}+{equal}');sel.cell(r,11,f'=MAX(0,MIN(H{r},E{r}-J{r}))')
   sel.cell(r,20,f'=IF(H{r}=0,"无目标齐备且符合条件的途径；逐条见路径校验",IF(K{r}<H{r},"资格合格；受本细类配额和最小净量排序约束，未入选不等于不合规","本组全部入选；可行并列替代范围见证明"))')
  else:
   sel.cell(r,10,0);sel.cell(r,11,0);sel.cell(r,19,'局部核验不重新分配全体配额');sel.cell(r,20,f'=IF(H{r}=0,"本次单项变更后仍无目标齐备的合格途径","单项变更后候选资格成立")')
# 逐类计划占用、配额上界、质量和缺口。
bycat=sh('分类占用',['情景','实际细类','计划配额','合格候选数','最大批数上界','实际选中','缺口','最小质量kg','检验kg','备份kg','上界达成','缺口处理'],[19,30,20,24,24,22,18,25,24,24,24,95]);catblocks={}
for label in SCES:
 st,en=sblocks[label];first=bycat.max_row+1
 for i,c in enumerate(cats,2):
  r=bycat.max_row+1
  ss=lambda col:f'SUMIF(\'配额选用\'!$C${st}:$C${en},B{r},\'配额选用\'!${col}${st}:${col}${en})'
  bycat.append([label,c,f"='计划与样量规则'!B{i}",'='+ss('H'),f'=MIN(C{r},D{r})','='+ss('K'),f'=C{r}-F{r}','='+ss('P'),'='+ss('Q'),'='+ss('R'),f'=IF(E{r}=F{r},"已达到逐类上界","待检查方案")',f'=IF(G{r}=0,"配额已由合格候选覆盖",IF(B{r}="大米","组织部门补充真正大米细类合法候选；黑米不能跨类填补",IF(B{r}="生湿面制品","抽样单位核抽样日期以确定柠檬黄目标；获证后重新判定",IF(B{r}="发酵面制品","核目标日期及独立来源；组织部门审批合法途径/任务调整，不自行削减微生物","补同细类合法候选或决定性证据"))))'])
 catblocks[label]=(first,bycat.max_row)
summary=sh('签发汇总',['情景','候选总数','合格候选（配额前）','最大批数上界','实际选中批数','总缺口','最小净质量kg','检验kg','备份kg','数量较原差','质量较原差kg','检备守恒','题设原值说明（非实时结果）'],[19,23,29,26,26,21,27,24,24,25,27,25,118])
notes={'原候选':'大米供给不足2，生湿面日期待补2；黑米与小米竞争谷物配额。','S1':'补P09b日期使2个候选合格且有剩余生湿配额，选中增加2。','S2':'P10b增加2个合格候选；发酵配额仍3，低量P10c优先，另从P10a/P10b任选1个生产候选。','S3':'P10c目标增入微生物，唯一流通路径不覆盖目标，损失2个合格候选与选中任务。','S2+S3':'P10a及P10b三个生产候选填满发酵配额；P10c流通路径不覆盖目标，较原方案相同批数但更高质量。'}
for label in SCES:
 r=summary.max_row+1;cs,ce=catblocks[label];ss,se=sblocks[label]
 summary.append([label,f'=SUM(\'配额选用\'!D{ss}:D{se})',f'=SUM(\'分类占用\'!D{cs}:D{ce})',f'=SUM(\'分类占用\'!E{cs}:E{ce})',f'=SUM(\'分类占用\'!F{cs}:F{ce})',f'=SUM(\'分类占用\'!G{cs}:G{ce})',f'=SUM(\'分类占用\'!H{cs}:H{ce})',f'=SUM(\'分类占用\'!I{cs}:I{ce})',f'=SUM(\'分类占用\'!J{cs}:J{ce})',f'=E{r}-E$2',f'=G{r}-G$2',f'=IF(ABS(G{r}-H{r}-I{r})<0.000001,"成立","不成立")',notes[label]])
local=sh('单项变更校验',['局部变化','对应组','执行目标数','待定目标数','合格候选数','生产路径结论','流通路径结论','题设原值下的单改解析'],[27,18,24,24,25,36,36,115])
ln=['P10b日期补齐，微生物目标已定；原包仍4不足5，联合整改缺来源。','P10b来源增5后采样要求满足，但甜蜜素/安赛蜜仍待抽样日；联合整改缺日期。','仅改非定量即增两致病菌；流通路径已不足以覆盖全部目标，无需等限量也改变才失去资格。','仅明示两项限量即增菌落总数/大肠菌群；流通路径已不覆盖，定量包装继续排除两致病菌。']
for label,note in zip(LOCAL,ln):
 g=gs(label)[0];r=srows[label,g['id']];prs=pranges[label,g['id']]
 local.append([label,g['id'],f"='配额选用'!F{r}",f"='配额选用'!G{r}",f"='配额选用'!H{r}",f"='路径校验'!U{prs[1]}",f"='路径校验'!U{prs[2]}",note])
# 可操作行政与抽样规则，复制已核证据的静态内容，未改第一轮文件。
for oldname,newname in [('抽样接收规则','抽样接收规则'),('时限与验收','行政与履约')]:
 vals=list(oldwb[oldname].values);s=sh(newname,list(vals[0]),[29,105,105,39] if len(vals[0])==4 else [29,36,35,115,38])
 for row in vals[1:]:s.append(list(row))
# 第二轮不使用首轮数值模型与年度诊断，也不保留首轮样品属性入口。
intro=tab('签发说明',['事项','执行意见','依据/记录入口'],[
['决定范围','D包整体1000批，襄城县900、建安区100；粮食11细类计划合计49批，细类地区拆分待批准实施方案。按采购计划事实重建11细类；本题不追加任务，计划数作为本次验算配额，超额不跨类抵扣。先最大化可签发批数，再最小化实际抽取购买的净质量；未购买原大包装其余部分不计。','采购PDF7—8；本题任务约定'],
['输入与派生','黄色格为主表与变更表输入；计算结果自动引用。品名决定实际分类，登记类别仅供纠正比对。非定量属性与给定包重分别记录。更改主属性即传导目标、路径、选择与数值汇总。签发汇总M列、单项校验H列及最优性证明为题设原值说明；改参后以实时结果为准。','候选主表→情景属性→目标项目→路径校验→配额选用→分类占用/签发汇总'],
['真实数据边界','全部54个候选是本题验算，不代表库存、台账、样品或已完成记录。可签发是实施方案资格，实际接收仍核送样与方法所需量；计费另核实际完成、上传和实质验收证据。','题设；办法PDF8第22条；采购PDF31、70、72'],
['委托目标','先按产品属性及合规完整包装参考条件确定目标，再评价其他路径是否覆盖。生产/流通环节按题设，全部非餐饮。流通分装用于化学项目可合法，本次目标含微生物时因覆盖不足而不能选择该路径。','细则PDF17—18、393；题设目标固定约定'],
['未知与缺陷','已知排除条件优先，使无关未知不阻断结论；决定性未知单独列待补。已知数量或独立来源不足同时保留，不被日期待补覆盖。当前目标覆盖不足与样品不规范分别处理。','目标项目和路径校验两维输出'],
['并列方案','同量未设第三目标。公式为显示一个方案，在同细类、同最小净量时按固定组序先选；这只是展示选择。P12完整/生产等量时显示完整优先，同时列出可替代路径。其他最优身份与路径范围见最优性证明。','配额选用；最优性证明'],
['路径占位','路径表为每组列四类入口，标为未给该途径的条目只用于规则引用，始终排除签发；不会自动增加题设未给来源、库存或规格。','路径校验E列与结论列'],
['精确化约定','整包完整样品按整数包分检备；粉类制成品恰8包分支6检2备，其他情况按对应各半。细则原文为约，本题仅作精确诊断；分装/无包装按连续净质量。实际方法和复检需量由承检机构取样前核定，需加量则记录。','细则PDF6、8、10、13—15；本题约定'],
['签发意见','可按计算确定计划内候选组合、最低样量及路径。P09b由抽样单位补真实抽样日期；P10b同时补日期和规范独立来源。大米缺候选由组织部门补同细类合法候选；调整路径或任务须采购人书面同意，验算不自行新增。','采购PDF70—71；办法PDF8'],
['履约期限','采购PDF3交付实施至2024-12-31，PDF30同一字段至2024-10-31；PDF70拟合同有效期至12月31日为辅证。采购人须书面统一实施期限并写入正式合同及方案，未明确前不自行采用较晚日期；已经明确的检验报送节点继续执行。','采购PDF3、30、70'],
['实施适用','按2024年任务、所附2024细则与2022修正办法。国抽细则附注1.1的范围与采购第30页援引分别说明；地方另有要求先书面协调。基础标准分类用于判定，明示更高要求按其执行，双重不符合同时反映。','细则PDF7、9、11、19、393；采购PDF30'],
],[28,118,79])
# 把使用入口放首页。
wb._sheets.remove(intro);wb._sheets.insert(0,intro)
proof=tab('最优性证明',['题设原值下的对象','上界/下界和可达方案','并列范围与处置边界'],[
['通用证明','逐类可选数≤min(本次配额,目标齐备且至少一条合格路径的候选数)。各类互不替代，因此上界可以相加。达到最大数量后，各类必须达到对应上界；在每类选最低单批质量候选，路径先取该候选最小可用质量。','所有公式汇总会随输入更新；本页具体数值为题干原值及指定变更的解析证明，修改题干外输入后须重作相应证明。'],
['原候选最大数量','11类上界6、4、5、5、5、5、5、3、3、2、2合计45。50个资格合格候选不代表可签50，谷物10候选仅有5配额；大米和生湿各缺2。','谷物多余候选不填大米缺口。P02黑米按谷物分类；P03糙米才进入大米。'],
['原候选质量','谷物为4个小米各3kg加1个黑米4kg，共16；燕麦5批选流通各1kg共5；发酵P10a生产1.6加P10c两批各0.5共2.6。其余各类质量18、12、10、15、5、3.6、4.8、8kg。合计100kg，检53.6备46.4。','P02六个身份任选1；P12两个身份各自任选完整或生产路径。其余入选身份和最小路径固定，候选/路径层面24种并列方案。'],
['完整包装离散下界','P02每包2kg，至少2包，故最少4kg；P05玉米挂面至少8个0.25包才达2kg及检备各1kg，现仅7包；P08至少3个0.4包才能达1kg，但整包各半要求偶数，故4包1.6kg。','P05改用给定无包路径2kg。P08流通1kg低于完整1.6kg。不同批次包装不能合并调剂。'],
['P11与P12','P11完整8×0.15=1.2kg不足2.4kg，8包分支备0.3也不足0.6；仅给8包无可行完整方案。生产5原包8×0.3=2.4，检1.8备0.6可行。P12完整或生产均8×0.5=4，检3备1。','P11/P12流通量虽达到其取样分支下界，均不覆盖4个已定微生物目标。'],
['S1','生湿P09b两批补日期后6项目全部确定，配额尚余2，故选中从45增47。新增质量2×1.2=2.4，总102.4，检54.8备47.6。','剩余缺口仅大米2；原24种并列方案加入两个P09b。'],
['S2','P10b日期/来源共同修正后新增2个合格候选，但发酵已有3配额被覆盖。最小为P10c两批各0.5加P10a/P10b任一生产批1.6，仍2.6kg；全局45批100kg。','发酵三个生产身份任选1，与谷物6种和P12四种组合，共72种最优方案。选两个生产加一个流通为3.7，三个生产为4.8，均不是最小质量。'],
['S3','P10c改非定量且有两项限量，目标新增4微生物，唯一路径流通不覆盖，资格和选中各减2。发酵仅P10a1批，上界全局43，质量99，检53.1备45.9。','缺口大米2、生湿2、发酵2；24种并列。质量下降由批数减少导致。'],
['S2+S3','P10a和两个P10b生产共3批填满发酵，P10c不可用。发酵质量4.8而原为2.6；全局仍45批，总102.2，检55.5备46.7。','配额前合格候选50与原相同，但组成不同；整体质量增加2.2；24种并列。'],
['单项因果校验','P10b只补日期仍4原包不足；只增来源仍甜蜜素/安赛蜜日期待定，二者须共同整改。P10c只改非定量即增加2致病菌；只改限量即增加2指示菌；任一项改变均使唯一流通路径不覆盖目标。','单项校验调用相同主引擎，只报告对应候选，不把局部选中数量拼进全体汇总。'],
],[29,120,115])
# 输入约束与数值类型。
for s,colletters in [(master,['E','H','I','J','K','L','M','N','O','R','V','Y','AA'])]:
 dv=DataValidation(type='list',formula1='"是,否,未提供"');dv.showErrorMessage=True;dv.error='请选择是、否或未提供';s.add_data_validation(dv)
 for c in colletters:dv.add(f'{c}2:{c}16')
dv=DataValidation(type='list',formula1="'产品归类'!$A$2:$A$13");master.add_data_validation(dv);dv.add('C2:C16')
# 统一宋体声明，包括页脚。宽表分页重复组标识。
for s in wb:
 s.auto_filter.ref=s.dimensions;s.sheet_view.zoomScale=85
 s.sheet_properties.pageSetUpPr.fitToPage=True;s.page_setup.orientation='landscape';s.page_setup.paperSize=s.PAPERSIZE_A3;s.page_setup.fitToWidth=2 if s.max_column>10 else 1;s.page_setup.fitToHeight=0
 s.print_title_rows='1:1';s.print_title_cols='A:B' if s.max_column>10 else None;s.print_area=s.dimensions
 for footer in [s.oddFooter,s.evenFooter,s.firstFooter]:
  footer.center.text='第 &P 页 / 共 &N 页';footer.center.font='宋体,Regular';footer.center.size=9
 for header in [s.oddHeader,s.evenHeader,s.firstHeader]:header.center.font='宋体,Regular'
 for row in s:
  lines=1
  for c in row:
   c.font=Font(name='宋体',size=11,scheme=None);c.alignment=Alignment(vertical='top',wrap_text=True);c.border=Border(bottom=Side(style='hair',color='D9E1F2'))
   if c.value and c.data_type!='f':
    units=sum(2 if ord(ch)>255 else 1 for ch in str(c.value));width=s.column_dimensions[c.column_letter].width or 13;lines=max(lines,math.ceil(units/max(5,width-1)))
  s.row_dimensions[row[0].row].height=max(42,min(220,lines*15+10))
 for c in s[1]:c.font=Font(name='宋体',size=11,bold=True,color='FFFFFF',scheme=None);c.fill=PatternFill('solid',fgColor=BLUE)
 s.row_dimensions[1].height=52
for s,cols in [(master,[16,21,24,26]),(rules,[4,5,6,7,9,10,11,12]),(eff,[17,22,25,27]),(paths,[7,8,9,13,14,24,25]),(sel,[9,14,15,16,17,18]),(bycat,[8,9,10]),(summary,[7,8,9,11])]:
 for col in cols:
  for r in range(2,s.max_row+1):s.cell(r,col).number_format='0.00'
wb.save(OUT)
print(str(OUT));print('sheets',len(wb.sheetnames),'effective groups',eff.max_row-1,'item outputs',jud.max_row-1,'path rows',paths.max_row-1,'formulas',sum(c.data_type=='f' for s in wb for row in s for c in row))
# 保存坐标便于独立重算测试定位，不作为答案内容。
(W/'第02轮坐标.json').write_text(json.dumps(dict(rowmap={f'{k[0]}|{k[1]}':v for k,v in rowmap.items()},pranges={f'{k[0]}|{k[1]}':v for k,v in pranges.items()},srows={f'{k[0]}|{k[1]}':v for k,v in srows.items()},blocks=blocks,sblocks=sblocks),ensure_ascii=False,indent=2))
