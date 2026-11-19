from pathlib import Path
from datetime import datetime
from copy import copy
import math,json
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.properties import CalcProperties
from openpyxl.utils import get_column_letter as L
BASE=Path('/root/Work/work261116/工作区/2026_1116_05')
OUT=BASE/'第01轮/标准答案附件/D包粮食抽检执行附表.xlsx'
wb=Workbook();wb.remove(wb.active);wb._named_styles[0].font=Font(name='宋体',size=11,scheme=None);wb.calculation=CalcProperties(calcId=191029,fullCalcOnLoad=True)
blue='17365D';light='E8EFF7';inp='FFF2CC'
def sheet(name,heads,widths):
 w=wb.create_sheet(name);w.append(heads);w.freeze_panes='A2'
 for i,x in enumerate(widths,1):w.column_dimensions[L(i)].width=x
 return w
def table(name,heads,rows,widths):
 w=sheet(name,heads,widths)
 for row in rows:w.append(row)
 return w
cats=['小麦粉','大米','挂面','谷物加工品','玉米粉（片、渣）','米粉','其他谷物碾磨加工品','生湿面制品','发酵面制品','米粉制品','其他谷物粉类制成品']
batches=[6,6,5,5,5,5,5,5,3,2,2];spec=[1.5,1.5,.25,1.5,1.5,.5,.5,.3,.2,.3,.2];minn=[2,2,2,2,2,2,2,4,8,8,8];mass=[3,3,.5,3,3,1,1,1.2,1.6,2.4,1.6]
Pb='铅（以Pb计）';Cd='镉（以Cd计）';BaP='苯并[a]芘';AF='黄曲霉毒素B1';OTA='赭曲霉毒素A';ZEN='玉米赤霉烯酮';DON='脱氧雪腐镰刀菌烯醇';As='无机砷（以As计）';Hg='总汞（以Hg计）';Cr='铬（以Cr计）';BA='苯甲酸及其钠盐（以苯甲酸计）';SA='山梨酸及其钾盐（以山梨酸计）';DA='脱氢乙酸及其钠盐（以脱氢乙酸计）';SO='二氧化硫残留量';SAC='糖精钠（以糖精计）';CYC='甜蜜素（以环己基氨基磺酸计）';ACE='安赛蜜';TPC='菌落总数';COL='大肠菌群';SAL='沙门氏菌';STA='金黄色葡萄球菌'
items=[[(Cd,'fixed'),(BaP,'fixed'),(ZEN,'fixed'),(DON,'fixed'),(OTA,'fixed'),(AF,'fixed'),('偶氮甲酰胺','fixed'),('过氧化苯甲酰','fixed')],[(Pb,'fixed'),(Cd,'fixed'),(As,'fixed'),(BaP,'fixed'),(AF,'fixed'),(OTA,'fixed')],[(Pb,'fixed'),(AF,'corn'),(DA,'fixed'),('合成着色剂（柠檬黄、日落黄）','color')],[(Pb,'fixed'),(Cd,'fixed'),(AF,'fixed'),(OTA,'fixed')],[(BaP,'fixed'),(AF,'fixed'),(OTA,'fixed'),(ZEN,'fixed'),(DON,'fixed')],[(Pb,'fixed'),(Cd,'rice'),(Hg,'rice'),(As,'rice'),(BaP,'rice')],[(Pb,'fixed'),(Cr,'fixed'),(OTA,'oat')],[(Pb,'fixed'),(BA,'fixed'),(SA,'fixed'),(DA,'fixed'),(SO,'fixed'),('柠檬黄','color')],[(BA,'fixed'),(SA,'fixed'),(DA,'fixed'),(SAC,'fixed'),(CYC,'date'),(ACE,'date'),('合成着色剂（柠檬黄、胭脂红）','color'),(TPC,'tpc'),(COL,'col'),(SAL,'path'),(STA,'path')],[(BA,'fixed'),(SA,'fixed'),(DA,'fixed'),(SO,'fixed'),(TPC,'tpc'),(COL,'col'),(SAL,'path'),(STA,'path')],[(AF,'corn'),(BA,'fixed'),(SA,'fixed'),(DA,'fixed'),(TPC,'tpc'),(COL,'col'),(SAL,'path'),(STA,'path')]]
pages=['6—7','8—9','10—11','13、16','13—14、16','13—14、16','13—14、16','14、17','15、17','14—15、18','15、18']
cond={'fixed':'本表无另列条件；按适用标准及方法检验','corn':'含玉米（粉）/玉米制品时执行','color':'抽样日≥2024-03-06且色泽判断需检测','date':'抽样日≥2024-03-06','rice':'生产日≥2023-06-30且配料仅为大米或大米粉','oat':'限燕麦片、豆粉类','tpc':'明示菌落总数限量；同时满足取样方式允许微生物检验','col':'明示大肠菌群限量；同时满足取样方式允许微生物检验','path':'非定量包装、即食、非餐饮；同时满足取样方式允许微生物检验'}
intro=[
['签发意见','可据采购原件核定D包粮食49批，按本表的细类、检项条件和抽样规则编制执行计划。具体产品属性、来源批次及样品状态经抽样人员和承检机构核实后执行；当前资料不能证明任何批次已经完成或验收合格。','采购PDF7—8、30—31；细则PDF5—19'],
['适用版本','按2024年任务及所附全国食品安全监督抽检实施细则（2024年版）、2022年修正管理办法审查。国抽细则附注1.1限定总局本级和中央转移支付任务；本采购第30页已明确援引，作为项目执行依据，地方主管部门另有实施要求时先书面协调。','细则PDF393；采购PDF30'],
['工作簿使用','黄色格为可改输入；属性与检项通过编号串联。先查任务基表/归类入口，再在样品属性核对字段，在检项判定筛选编号，最后看样量与接收。未知属性明确保留为未知，不自动视作否。','本表操作'],
['模型输入','五情景中的规格、含玉米、形态可修改；检验/备份按题设精确比例且整包分配。完整包总包数先最小化，分装方案另列原大包下界与质量，不把分装份数冒充完整独立包装。','细则PDF6、8、10、13—15；题设演算约定'],
['诊断边界','情景和公开边界样品均为规则诊断输入，不是实际库存、台账、检验结果或已完成记录；不合并不同批次优化。数量下界忽略额外检测用量，承检机构核对方法实际需要后可提出增加并留痕。','题设；细则各抽样数量段'],
['签发前补证','采购人提供正式合同、批准实施方案、委托书及区域批次分配；抽样人员提供标签、配料、生产/抽样日、明示限量、即食/包装、同批与原包来源、封样运输记录；承检机构核验资质、方法、实际需量、接收与报送流程。','采购PDF70—72；办法PDF6—10'],
['期限协调','采购PDF3交付实施期限至2024-12-31，PDF30同项至2024-10-31，直接不一致；PDF70拟合同有效期至12月31日作辅助证据。采购人须书面统一实施期限并落实于方案和正式合同；未明确前不自行采用较晚日期。','采购PDF3、30、70'],
['费用边界','只建立单批中标价格×可计费批次数规则，不填入不存在的成交价、实际完成数或应付金额。每包70万元是整个1000批任务预算/最高限价，不能当作粮食预算或推定700元成交单价。','采购PDF7、31、70、72'],
['分装待明确事项','挂面章节未单列大包装分装规则，选择该形态时输出待补方案；由组织部门与承检机构依据适用规范书面明确后执行。','细则PDF10'],
['判定与报告','细则分类用于抽检任务路由；污染物、添加剂等判定按各基础标准分类。明示要求更高时按更高要求；同时不符合食品安全标准与明示要求时结论同时体现。','细则PDF7、9、11、19、393'],
]
table('签发与使用',['事项','执行意见','依据（PDF物理页）'],intro,[21,104,40])
task=sheet('任务基表',['细类','D批次','E批次','F批次','G批次','完整包最低包数','常规最低kg','含玉米最低kg','备份比例','常规备份硬下界kg','玉米备份硬下界kg','基准规格kg','检项行数','细则PDF页'],[27,10,10,10,10,14,14,14,12,18,18,14,13,22])
for i,c in enumerate(cats):task.append([c,batches[i],5 if i==0 else batches[i],5 if i==0 else batches[i],5 if i==0 else batches[i],minn[i],mass[i],2 if i==2 else 4 if i==10 else mass[i],.25 if i>=8 else .5,1 if i in [0,1,3,4] else .6 if i in [7,9] else 0,1 if i in [2,10] else 1 if i in [0,1,3,4] else .6 if i in [7,9] else 0,spec[i],len(items[i]),pages[i]])
task.append(['合计','=SUM(B2:B12)','=SUM(C2:C12)','=SUM(D2:D12)','=SUM(E2:E12)'])
task.append(['D包全部任务',1000,'襄城县900批、建安区100批；粮食49批是其中一部分。采购表未给粮食在两地逐类分配，由批准实施方案落实。'])
task.append(['粮食占D包比例','=B13/B14'])
task.append(['采购预算上限（元）',700000,'全D包；非本工作簿粮食费用，不作为成交价。'])
lookup=sheet('检项规则库',['细类','项目','规则代码','适用条件','细则PDF页','表号'],[27,40,15,85,20,12])
for i,c in enumerate(cats):
 for it,k in items[i]:lookup.append([c,it,k,cond[k],pages[i],f'1-{i+1}'])
table('归类入口',['产品或识别点','应归细类','实际调用样品编号','核验重点','细则PDF页'],[
['黑米','谷物加工品','R01','色稻米排除于大米；调用4项及3kg规则','7、11、13、16'],['汤圆粉','米粉','R02','包括糯米粉；核生产日及是否仅大米/大米粉','12、16'],['米线','米粉制品','R03','与米粉原料不同；8包/2.4kg及微生物条件','12、14—15、18'],['玉米粉','玉米粉（片、渣）','R04','5项、2包/3kg；与玉米制成品不同','12—14、16'],['玉米制成的其他谷物粉类制成品','其他谷物粉类制成品','R05','含玉米为是，调用黄曲霉毒素B1及8包/4kg规则','12、15、18']],[39,29,21,83,20])
# 属性行输入字段：26列；场景均仅为公开诊断。
heads=['编号','细类','具体产品/用途','生产日','抽样日','含玉米或玉米制品','色泽需检测','配料仅大米或大米粉','碾磨品种','菌落总数有限量','大肠菌群有限量','非定量包装','即食','环节','形态','完整包规格kg','原大包净含量kg','原大包来源数','分装份数','每份kg','同批次','封样合规','运输合规','来源合规','文书完整','补充说明']
attr=sheet('样品属性',heads,[13,28,35,15,15]+[18]*8+[13,16]+[17]*5+[15]*5+[70])
cases=[]
def add(id,i,note='',**kw):
 d=dict(id=id,i=i,C=note,D=None,E=None,F='未知',G='未知',H='未知',I='未知',J='未知',K='未知',L='未知',M='未知',N='未知',O='完整包装',P=spec[i],Q=5,R=1,S=8,T=.3 if i==9 else .2,U='是',V='是',W='是',X='是',Y='是',Z='诊断字段；实际执行应核原始凭证')
 d.update(kw);cases.append(d)
for j,(i,name) in enumerate([(3,'黑米'),(5,'汤圆粉'),(9,'米线'),(4,'玉米粉'),(10,'玉米制成品')],1):add(f'R{j:02}',i,name,F='是' if i in [4,10] else '未知',P=.5 if i==10 else spec[i])
for i in range(11):add(f'Y{i+1:02}',i,'年度基准属性入口',F='否' if i in [2,10] else '未知')
d1=datetime(2024,3,5);d2=datetime(2024,3,6)
j=0
for corn in ['是','否']:
 for dt in [d1,d2]:
  for color in ['是','否']:
   j+=1;add(f'G{j:02}',2,'挂面日期/色泽/玉米交叉',D=datetime(2024,3,1),E=dt,F=corn,G=color)
for i,prefix in [(7,'W'),(8,'F')]:
 j=0
 for dt in [d1,d2]:
  for color in ['是','否']:
   j+=1;add(f'{prefix}{j:02}',i,'日期/色泽交叉',D=datetime(2024,3,1),E=dt,G=color)
j=0
for dt in [datetime(2023,6,29),datetime(2023,6,30)]:
 for rice in ['是','否']:
  j+=1;add(f'M{j:02}',5,'生产日期/配料交叉',D=dt,E=d2,H=rice)
for j,kind in enumerate(['燕麦片','豆粉','荞麦粉'],1):add(f'O{j:02}',6,kind,I=kind)
for i,pre in [(8,'FM'),(9,'RM'),(10,'OM')]:
 for j,v in enumerate(['是','否','未知'],1):add(f'{pre}L{j}',i,'明示限量边界',J=v,K=v,L='否',M='是',N='流通',F='否')
 path=[('是','是','流通'),('否','是','流通'),('是','否','流通'),('是','是','餐饮'),('未知','是','流通')]
 for j,(pack,ready,stage) in enumerate(path,1):add(f'{pre}P{j}',i,'致病菌属性边界',J='否',K='否',L=pack,M=ready,N=stage,F='否')
 modes=[('完整包装','流通',1),('大包分装','流通',1),('无包装','流通',1),('大包分装','生产',1),('大包分装','生产',5)]
 for j,(form,stage,sources) in enumerate(modes,1):add(f'{pre}S{j}',i,'取样方式/原大包来源校验；微生物二级或三级采样',J='是',K='是',L='是',M='是',N=stage,O=form,R=sources,F='否')
for d in cases:
 row=[d['id'],cats[d['i']]]+[d[c] for c in 'CDEFGHIJKLMNOPQRSTUVWXYZ'];attr.append(row)
for r in range(2,attr.max_row+1):
 for c in range(3,27):attr.cell(r,c).fill=PatternFill('solid',fgColor=inp)
 for c in [4,5]:attr.cell(r,c).number_format='yyyy-mm-dd'
for cols,options in [(['F','G','H','J','K','L','M','U','V','W','X','Y'],'是,否,未知'),(['N'],'生产,流通,餐饮,未知'),(['O'],'完整包装,大包分装,无包装,未知'),(['I'],'燕麦片,豆粉,荞麦粉,其他,未知')]:
 dv=DataValidation(type='list',formula1='"'+options+'"');dv.errorTitle='请选择规定值';dv.error='未知属性请选择未知';dv.showErrorMessage=True;attr.add_data_validation(dv)
 for c in cols:dv.add(f'{c}2:{c}{attr.max_row}')
# 条件判断，明确未知与排除的先后。
def status(r,k):
 a=lambda c:f"'样品属性'!{c}{r}"
 yes=lambda c:f'{a(c)}="是"';no=lambda c:f'{a(c)}="否"';unk=lambda c:f'OR({a(c)}="未知",{a(c)}="")'
 dt=f'OR({a("E")}="",{a("E")}=0)';old=f'AND({a("E")}<>"",{a("E")}<DATE(2024,3,6))'
 if k=='fixed':return '"执行"'
 if k=='corn':return f'IF({yes("F")},"执行",IF({no("F")},"不适用","待补属性"))'
 if k=='date':return f'IF({dt},"待补属性",IF({a("E")}>=(DATE(2024,3,6)),"执行","不适用"))'
 if k=='color':return f'IF(OR({no("G")},{old}),"不适用",IF(OR({dt},{unk("G")}),"待补属性","执行"))'
 if k=='rice':return f'IF(OR({no("H")},AND({a("D")}<>"",{a("D")}<DATE(2023,6,30))),"不适用",IF(OR({unk("H")},{a("D")}=""),"待补属性","执行"))'
 if k=='oat':return f'IF(OR({a("I")}="燕麦片",{a("I")}="豆粉"),"执行",IF({unk("I")},"待补属性","不适用"))'
 exclude=f'OR({a("O")}="无包装",AND({a("O")}="大包分装",OR({a("N")}="流通",{a("N")}="餐饮")))'
 modeunk=f'OR({unk("O")},AND({a("O")}="大包分装",{unk("N")}))'
 if k in ['tpc','col']:
  c='J' if k=='tpc' else 'K'
  return f'IF(OR({exclude},{no(c)}),"不适用",IF(OR({unk(c)},{modeunk}),"待补属性","执行"))'
 return f'IF(OR({exclude},{no("L")},{no("M")},{a("N")}="餐饮"),"不适用",IF(OR({unk("L")},{unk("M")},{unk("N")},{modeunk}),"待补属性","执行"))'
jud=sheet('检项判定',['样品编号','细类','检验项目','状态（联动）','判定条件','待补字段','依据PDF页'],[15,28,42,18,76,46,22]);ranges={}
missing={'corn':'配料含玉米/是否玉米制品','date':'抽样日期','color':'抽样日期和具体色泽判断','rice':'生产日期及完整配料','oat':'具体碾磨品种','tpc':'菌落总数明示限量、取样形态/环节','col':'大肠菌群明示限量、取样形态/环节','path':'非定量、即食、环节、取样形态','fixed':''}
for r,d in enumerate(cases,2):
 start=jud.max_row+1
 for it,k in items[d['i']]:
  q=jud.max_row+1
  jud.append([f"='样品属性'!A{r}",f"='样品属性'!B{r}",it,'='+status(r,k),cond[k],f'=IF(D{q}="待补属性","{missing[k]}","")',f"细则{pages[d['i']]}"])
 ranges[r]=(start,jud.max_row)
# 样量接收：公式通过类别与动态玉米属性确定质量。未知玉米输出区间与补证，不静默沿用最小值。
qty=sheet('样量与接收',['样品编号','细类','形态','最低完整包数','最低总kg','最低备kg','最低检kg','生产/流通原包下界','分装份数下界','每份下界kg','应执行项数','待补项数','微生物应执行项数','样量结论','接收结论','接收动作'],[14,28,18,17,15,15,15,22,20,18,17,15,22,55,21,75])
for r,d in enumerate(cases,2):
 i=d['i'];tr=i+2;st,en=ranges[r];a=lambda c:f"'样品属性'!{c}{r}"
 corn=f'{a("F")}="是"';unknown=f'OR({a("F")}="未知",{a("F")}="")' if i in [2,10] else 'FALSE'
 basem=f'IF({corn},\'任务基表\'!H{tr},\'任务基表\'!G{tr})'
 back=f'IF({corn},\'任务基表\'!K{tr},\'任务基表\'!J{tr})'
 denom=4 if i>=8 else 2;ratio=.25 if i>=8 else .5
 n=f'ROUNDUP(MAX(\'任务基表\'!F{tr},{basem}/{a("P")},{back}/({a("P")}*0.5))/2,0)*2'
 if i>=8:
  n=f'IF(AND(8*{a("P")}>={basem},2*{a("P")}>={back}),8,ROUNDUP(MAX(10,{basem}/{a("P")},{back}/({a("P")}*0.5))/2,0)*2)'
 splitmass=basem
 if i==8:splitmass='0.5'
 if i==9:splitmass='1.2'
 if i==10:splitmass=f'IF({corn},2,0.5)'
 mexpr=f'IF({a("O")}="完整包装",D{r}*{a("P")},IF(AND({a("O")}="大包分装",{a("N")}="生产"),{basem},{splitmass}))'
 backup=f'E{r}/2'
 if i>=8:
  backup=f'IF(OR(AND({a("O")}="完整包装",D{r}=8),AND({a("O")}="大包分装",{a("N")}="生产",{a("S")}=8)),E{r}/4,E{r}/2)'
 source=f'IF({a("O")}="大包分装",IF({a("N")}="生产",IF(M{r}>0,5,{2 if i in [0,1,3,4,5,6,7] else 1}),1),0)'
 per='.3' if i==9 else f'IF({corn},0.5,0.2)' if i==10 else '.2'
 micro_positions=[q for q,(it,k) in zip(range(st,en+1),items[i]) if k in ['tpc','col','path']]
 mic='+'.join(f'IF(\'检项判定\'!D{q}="执行",1,0)' for q in micro_positions) or '0'
 incomplete=f'OR({unknown},{a("O")}="未知",AND({a("O")}="大包分装",{a("N")}="未知"),AND({a("O")}="完整包装",OR({a("P")}="",{a("P")}<=0)))'
 special=f'AND({a("O")}="大包分装",{str(i==2).upper()})'
 nformula=f'=IF(OR({incomplete},{special}),"",IF({a("O")}="完整包装",{n},0))'
 qty.append([f"='样品属性'!A{r}",f"='样品属性'!B{r}",f"={a('O')}",nformula,f'=IF(OR({incomplete},{special}),"",{mexpr})',f'=IF(E{r}="","",{backup})',f'=IF(E{r}="","",E{r}-F{r})',f'={source}',f'=IF(AND({a("O")}="大包分装",{a("N")}="生产"),{8 if i>=8 else 0},0)',f'=IF(I{r}>0,{per},0)',f'=COUNTIF(\'检项判定\'!D{st}:D{en},"执行")',f'=COUNTIF(\'检项判定\'!D{st}:D{en},"待补属性")','='+mic,f'=IF({special},"挂面分装方案待组织部门书面明确",IF({incomplete},"补配料、形态、环节或有效规格后确定样量","数量下界已确定；实际方法用量另核"))',None,None])
 bad=f'OR({a("U")}="否",{a("V")}="否",{a("W")}="否",{a("X")}="否",AND({a("O")}="大包分装",OR(AND(ISNUMBER({a("Q")}),{a("Q")}<5),AND(ISNUMBER({a("R")}),{a("R")}<H{r}),AND(I{r}>0,OR(AND(ISNUMBER({a("S")}),{a("S")}<I{r}),AND(ISNUMBER({a("T")}),{a("T")}<J{r}))))))'
 missing_source=f'AND({a("O")}="大包分装",OR(NOT(ISNUMBER({a("Q")})),NOT(ISNUMBER({a("R")})),AND(I{r}>0,OR(NOT(ISNUMBER({a("S")})),NOT(ISNUMBER({a("T")}))))))'
 pending=f'OR({missing_source},E{r}="",L{r}>0,{a("U")}<>"是",{a("V")}<>"是",{a("W")}<>"是",{a("X")}<>"是",{a("Y")}<>"是")'
 qty.cell(r,15,f'=IF({bad},"拒收",IF({pending},"补证","可接收（核实实抽量）"))')
 qty.cell(r,16,f'=IF(O{r}="拒收","书面说明抽样不规范理由，及时报告组织或实施部门；重新规范抽样",IF(O{r}="补证","按检项判定待补列、样量结论及接收规则补齐资料；未决项目暂缓","按本行数量、备样及原包来源下界核对实抽记录，分别标识入库"))')
# 诊断情景
sce=sheet('情景测算',['情景','细类','批次','含玉米','取样形态','每完整包kg','单批最低总kg','单批最低包数','备份比例','单批实抽包数','单批总kg','单批检kg','单批备kg','合计完整包数','合计总kg','合计检kg','合计备kg','最低原大包个数','合计分装kg','单批检验整包','单批备份整包'],[12,28,10,13,17,17,20,18,13,18,15,15,15,19,15,15,15,21,18,21,21])
scerows={}
for label in ['基准','A','B','AB','C']:
 start=sce.max_row+1
 for i,c in enumerate(cats):
  r=sce.max_row+1;t=i+2;corn=label in ['A','AB'] and i==2 or label in ['B','AB'] and i==10;split=label=='C' and i>=8
  s=.5 if label in ['B','AB'] and i==10 else spec[i]
  mn=f'IF(D{r}="是",\'任务基表\'!H{t},\'任务基表\'!G{t})'
  sm=f'IF(B{r}="米粉制品",1.2,IF(AND(B{r}="其他谷物粉类制成品",D{r}="是"),2,0.5))'
  sce.append([label,c,f"='任务基表'!B{t}",'是' if corn else '否','流通大包分装' if split else '完整包装',s,f'=IF(E{r}="完整包装",{mn},{sm})',f"='任务基表'!F{t}",f'=IF(AND(E{r}="完整包装",H{r}=8,J{r}=8),0.25,0.5)',f'=IF(E{r}="完整包装",IF(H{r}=8,IF(AND(8*F{r}>=G{r},2*F{r}>=IF(D{r}="是",\'任务基表\'!K{t},\'任务基表\'!J{t})),8,ROUNDUP(MAX(10,G{r}/F{r},2*IF(D{r}="是",\'任务基表\'!K{t},\'任务基表\'!J{t})/F{r})/2,0)*2),ROUNDUP(MAX(H{r},G{r}/F{r},2*IF(D{r}="是",\'任务基表\'!K{t},\'任务基表\'!J{t})/F{r})/2,0)*2),0)',f'=IF(E{r}="完整包装",J{r}*F{r},G{r})',f'=K{r}-M{r}',f'=K{r}*I{r}',f'=C{r}*J{r}',f'=C{r}*K{r}',f'=C{r}*L{r}',f'=C{r}*M{r}',f'=IF(E{r}="流通大包分装",C{r},0)',f'=IF(E{r}="流通大包分装",O{r},0)',f'=IF(E{r}="完整包装",J{r}*(1-I{r}),0)',f'=IF(E{r}="完整包装",J{r}*I{r},0)'])
  for col in [4,5,6]:sce.cell(r,col).fill=PatternFill('solid',fgColor=inp)
 scerows[label]=(start,sce.max_row)
sumw=sheet('情景汇总',['情景','完整包装合计个','总kg','检验kg','备份kg','原大包来源下界个','分装kg','包数较基准差','总kg较基准差','检kg较基准差','备kg较基准差','范围与检项后果'],[12,23,16,16,16,25,18,22,22,22,22,100])
notes={'基准':'49批；其余未给属性不能推定全部列示项目都适用。完整独立包装，各批分别满足下界。','A':'挂面每批8包2kg、检备各4包1kg，5批40包10kg；黄曲霉毒素B1转为执行。色素仍须抽样日和色泽。','B':'其他谷物粉类制成品每批8包4kg、检6包3kg、备2包1kg；2批16包8kg；黄曲霉毒素B1转为执行。','AB':'A、B作用于不同细类，差额可加；各批独立满足整包分配及质量下界。','C':'7批改流通大包分装：发酵3批共1.50kg、米粉制品2批共2.40kg、其他非玉米制品2批共1.00kg；分装共4.90kg，检备各2.45kg。这7批不检测微生物，完整包装原本满足条件的微生物项目随之退出。不得用C减少本来需要微生物监督抽检的任务；由采购人确认取样方式及任务目的。'}
for label,(st,en) in scerows.items():
 r=sumw.max_row+1
 row=[label]+[f"=SUM('情景测算'!{c}{st}:{c}{en})" for c in ['N','O','P','Q','R','S']]+[f'={c}{r}-{c}$2' for c in ['B','C','D','E']]+[notes[label]];sumw.append(row)
# 操作规则
rules=[
['完整包装','小麦粉、大米、谷物加工品：≥2包、3kg，备≥1kg；玉米粉（片渣）同。米粉/其他碾磨≥2包、1kg。挂面非玉米≥2包0.5kg，含玉米≥2包2kg、备≥1kg。生湿面≥4包1.2kg、备≥0.6kg。','约1/2检验、1/2备份；本题诊断精确1:1。','细则6、8、10、13—14'],
['完整包装（粉类制成品）','发酵、其他非玉米制品≥8包1.6kg；米粉制品≥8包2.4kg、备≥0.6kg；其他玉米制品≥8包4kg、备≥1kg。','恰8包分支约3/4检验、1/4备份；本题诊断精确6检2备。其他包数约各半，整包诊断求偶数。','细则14—15'],
['生产大包分装','净含量≥5kg。小麦粉/大米/谷物加工品/碾磨品/生湿面来自同批≥2完整大包；相应质量同一般规则。发酵、非玉米制品≥8份且各≥0.2kg；米粉制品≥8份各≥0.3kg；其他玉米制品≥8份各≥0.5kg。','粉类制成品8份分支3/4检验、1/4备；其余约各半。备样硬下界不变。挂面分装需先明确。','细则6、8、13—15'],
['生产分装微生物','满足检项触发条件时应检。二/三级采样方案从5个原大包装分别采样；不能以1个原大包分8份替代。包装车间或企业选定清洁作业区分装密封，销售包装或无菌包装。','液体采前均质；固体同一包装不同部位取样混匀；保留不同原大包独立来源。抽样单备注清洁作业区分装，记录原包编号、份数、重量。','细则393附注1.6'],
['流通/餐饮大包分装','从1个或同批1个以上≥5kg完整大包分装。发酵/其他非玉米≥0.5kg，米粉制品/生湿面≥1.2kg，其他玉米制品≥2kg；粮食/碾磨相应质量同一般规则。','约各半；米粉制品/生湿面备≥0.6kg，玉米制品备≥1kg。分装样品不检微生物。','细则6、8、13—15、18、393'],
['无包装','从容器不同部位采样混匀；粮食/碾磨质量按一般最低值；挂面0.5或2kg；生湿面/米粉制品1.2kg；发酵/其他非玉米0.5kg；其他玉米2kg。','约各半及相应备份硬下界；不检测微生物。','细则6、8、10、13—15、18'],
['封样与送样','同批抽样。现场检验/备份分别封样并采取防拆封措施，双方签字/盖章，照片录像留证；网上抽样按办法留订单拆封证据，不要求被抽样者当场签章。','抽样人员5工作日内送样，延长需组织部门同意；保冷等按标签与实际要求，不由被抽样者自行送样。','细则各封样段；办法6—8'],
['接收可接受','核对来源追溯信息、同批、实抽包数/总质量/备样、5原包来源（适用时）、抽样单、封条外观状态及运输记录全部符合；检项和方法所需量满足。','记录外观状态、封条及异常；样品与文书一致，检验/备份分别标识按要求入库。','办法8第22条'],
['接收补证','缺标签、日期、配料、色泽、明示限量、即食/包装/环节、原包来源及完整文书等，尚不足以判明适用检项和样量。','列具体缺项，由抽样单位补齐；不把未知属性视为否。仅确定项目可拟定，样品适用及接收未完成时不启动未决检验。','细则表1-3、1-6—1-11；办法22条'],
['接收拒收','抽样已知不规范：非同批、数量不足、来源不符、原包独立性不足、封样破坏或运输致影响结论等。','拒收并书面说明理由，及时向组织/实施部门报告；重新按规范抽样，不能通过修改检项回避缺陷。','办法8第22条'],
['内部复验','初检机构自行复验使用检验样品。','保持备份样品完整，不以备样补初检消耗；法定复检另走申请、受理和移交程序。','细则6、8、10、15'],
['采样字段未给','模型未设置实际重量/实际包数时，样量与接收仅输出最低下界和条件接收意见。','实际接收必须按本表核实实抽量；拒收规则覆盖已知不规范事实。','本表接收操作边界'],
]
table('抽样接收规则',['环节','条件与下界','执行动作','依据PDF页'],rules,[28,110,110,35])
admin=[
['抽样记录保存','抽样形成记录','不少于2年','抽样单位保存文书及证据','办法7第19条'],
['送样','现场抽样','5个工作日','抽样人员携带/寄送；延长经组织部门同意','办法7—8第20条'],
['采购检验报告','抽样完成','20个工作日','本项目按采购约定；办法一般为收样起20工作日，允许另约定。记录抽样/收样两时点。','采购30；办法9第24条'],
['一般汇总','报告出具','7天','指定专人邮件汇总并填写信息系统；自然天不改成工作日','采购30'],
['合格结论报送','检验结论作出','7个工作日','报组织或委托实施部门，与邮件汇总分别控制','办法10第26条'],
['不合格结论报送','检验结论作出','2个工作日','向组织或委托实施部门报告，不等待7天一般汇总','办法10第26条'],
['严重危害','结论提示可能严重危害健康生命','立即','监管部门和承检机构按规定立即报告/通报；采购亦要求严重安全/明显异常确认后立即报甲方','办法11第28条；采购72'],
['不合格送达','监管部门收到不合格结论','5个工作日','向经营者等送达报告/通知书并告知权利义务；跨省及网络平台按办法27条通报','办法10—11第27、29条'],
['复检申请','当事人收到检验结论','7个工作日','书面向实施监督抽检部门或其上一级申请；过期不受理','办法12第30条'],
['不予复检','申请审查','按法定情形','微生物不合格、备样过期、申请逾期、其他无法实现复检目的、法规标准其他情形','办法12第31条'],
['复检受理与选机构','收到材料/出具受理通知','分别5个工作日','选公布名录内不同初检机构，随机、便捷高效；客观原因选机构延5并说明；利益关系回避','办法12—13第32条'],
['备样移交','复检机构确定','3个工作日','客观原因经同意延3；拍照录像确认包装封条完整，记录接收；异常书面报告','办法13第33条'],
['复检实施','收到备份样品','10个工作日','可另约定；原则同初检方法，新标准方法另有规定从其规定。复检结论最终；监管收到后5工作日通知申请人。','办法13—14第34—35条'],
['复检费用','申请/复检结论形成','先付、按结果承担','申请人先付；一致申请人承担，不一致监督抽检部门承担。拟合同乙方承担属甲乙内部费用安排，核最终合同后追偿，不改写法定程序。','办法14第36条；采购72'],
['抽样过程异议','抽样完成','7个工作日申请','向实施部门书面申请及证据；受理5工作日；受理后20工作日审核','办法14—16第37—39条'],
['真实性/方法/标准异议','收到不合格结论通知','7个工作日申请','向组织实施部门书面申请及证明；补正当场或5工作日一次告知；受理5工作日，受理后30工作日审核，商请依据时间另计','办法14—16第37—39条'],
['合格备样保存','检验结论作出','3个月或保质期结束孰先','符合省级以上要求并能合理再利用的合格样品可不受上述时限；处置留记录','办法9—10第25条'],
['不合格备样保存','检验结论作出','6个月或保质期结束孰先','妥善保存与法定复检衔接；不得因申请复检停止风险控制','办法10、16第25、40条'],
['风险控制','收到不合格结论','立即且复检/异议期间持续','封存、暂停生产经营、通知、召回、排查整改，报告处理情况并配合调查','办法16第40条'],
['履约实质验收','收到供应商验收建议','7个工作日','成立验收组按合同各项技术服务安全标准验收，出具双方签署的验收书','采购31、73'],
['计费及付款','有效完成且上传、验收合格并收到发票','收到发票后5个工作日','核正式合同/成交单价、批准任务、合法抽样、有效报告和时效、系统上传、汇总记录、验收书及发票。计费=合同单批价×核定可计费批次数；缺资料不记已验收/应付。','采购31、70、72'],
['实施/合同期限','合同生效/签订','2024-10-31/2024-12-31','邀请PDF3交付实施期限12月31日与需求PDF30的10月31日不一致；拟合同PDF70有效期为12月31日。由采购人书面统一实施期限并落实方案、合同，不自行采用较晚期限。','采购3、30、70'],
['3%及违约','拟合同承诺与实际履约','依据最终合同审查','缺实际结果分母及最终合同，不能算扣款或宣称达标；不能为满足发现率制造不合格。合同列擅自转委托、逾期、借用设备、调区域等拒付情形逐项核证。','采购72—73'],
]
table('时限与验收',['事项','起算事件','期限/单位','操作要求','依据PDF页'],admin,[27,35,33,115,32])
proof=[
['模型','每批设总包数n、规格w、最低包数n0、最低质量m0、备样硬下界b0。前8类求满足n≥n0、nw≥m0、nw/2≥b0的最小偶数n。后三类先检验8包且6检2备可行性；可行则8最小，否则转其他情况，求大于8的最小偶数n且检备各半。','后三类仅恰8包时备份1/4，其他包数备份1/2。题设把“约”精确化，仅诊断用。'],
['基准下界','逐类单批最少包数为2、2、2、2、2、2、2、4、8、8、8。各类基准规格乘最少包数恰达总量下界，整数检备分配也成立；每批无更少包数的可行解。','逐类乘6、6、5、5、5、5、5、5、3、2、2批：12、12、10、10、10、10、10、20、24、16、16，共150包。'],
['A下界','含玉米挂面需总量≥2kg且备≥1kg，规格0.25kg、各半分配，n≥8并且为偶数。n=8给检备各4包1kg；5批为40包10kg，其余类下界不变。','年度总180包104.80kg；增加30包7.50kg，检备各增加3.75kg。'],
['B与AB','B其他玉米制品规格0.5kg，8包达到4kg，检6包3kg/备2包1kg。替换非玉米基准后包数不变，质量加4.80kg，检加3.60kg、备加1.20kg。','AB将不相交两类增量相加：180包109.60kg，较基准加30包12.30kg，检加7.35kg、备加4.95kg。'],
['C下界','改分装的3、2、2批分别用0.5、1.2、0.5kg，均各半分配；米粉备0.6kg恰达硬下界。7批分别至少1完整原大包，不合并批次，合计至少7原包。','其余42批完整包装94包84.50kg，检备各42.25kg；分装4.90kg检备各2.45kg，合计89.40kg检备各44.70kg。完整包数减少56、质量减少7.90kg，检减少7.15kg、备减少0.75kg。'],
['C适用关系','C适用于流通大包装分装的样量和排除微生物分支，不是同等检项覆盖下替代完整包装的“优化”。采购人先核任务目的、环节与检项要求；需要微生物的任务保留能够实施微生物检验的合规采样方案。','诊断最低量不替代承检机构实际方法需量评估。'],
['未知属性','含玉米、日期或明示标准等未给时，列示基础执行项与待补项目；不能把基准演算的包装、质量推定为全部项目都具备执行条件。','样量与接收对影响样量的玉米属性缺失留空并要求补证；公开边界测试与年度49批分开。'],
]
table('模型与复核',['复核对象','构造和下界证明','核对结果及边界'],proof,[25,120,110])
# 通用版式
for w in wb:
 w.auto_filter.ref=w.dimensions
 w.sheet_view.zoomScale=85
 w.sheet_properties.pageSetUpPr.fitToPage=True
 w.page_setup.orientation='landscape';w.page_setup.paperSize=w.PAPERSIZE_A3;w.page_setup.fitToWidth=1;w.page_setup.fitToHeight=0
 w.print_title_rows='1:1';w.print_options.horizontalCentered=True
 w.oddFooter.center.text='第 &P 页 / 共 &N 页'
 for row in w:
  for c in row:
   c.font=Font(name='宋体',size=11,scheme=None)
   c.alignment=Alignment(vertical='top',wrap_text=True)
   c.border=Border(bottom=Side(style='hair',color='D9E1F2'))
  w.row_dimensions[row[0].row].height=62 if w.title in ['签发与使用','抽样接收规则','时限与验收','模型与复核'] else 44
 for c in w[1]:c.font=Font(name='宋体',size=11,bold=True,color='FFFFFF',scheme=None);c.fill=PatternFill('solid',fgColor=blue)
 w.row_dimensions[1].height=38
 w.print_area=w.dimensions
# 格式数字
for w,cols in [(task,[7,8,10,11,12]),(attr,[16,17,20]),(qty,[5,6,7,10]),(sce,[6,7,11,12,13,15,16,17,19]),(sumw,[3,4,5,7,9,10,11])]:
 for col in cols:
  for r in range(2,w.max_row+1):w.cell(r,col).number_format='0.00'
for r in range(2,13):task.cell(r,9).number_format='0%'
task['B15'].number_format='0.00%'
for r in range(2,sce.max_row+1):sce.cell(r,9).number_format='0%'
# 单元格输入说明也进入成品
attr['Z1']='补充说明：编号/细类固定；每类选已有行改属性；未知填未知；日期用日期值'
attr.freeze_panes='C2'
wb.save(OUT)
# 独立Python计算留证，不进入输入包
res={}
for label in ['基准','A','B','AB','C']:
 vals=[]
 for i in range(11):
  s=.5 if label in ['B','AB'] and i==10 else spec[i];m=2 if label in ['A','AB'] and i==2 else 4 if label in ['B','AB'] and i==10 else mass[i];ratio=.25 if i>=8 else .5
  if label=='C' and i>=8:n=0;m=[.5,1.2,.5][i-8];ratio=.5
  else:n=math.ceil(max(minn[i],m/s)/(1/ratio)-1e-10)*int(1/ratio);m=n*s
  vals.append([batches[i]*n,batches[i]*m,batches[i]*m*(1-ratio),batches[i]*m*ratio])
 res[label]=[round(sum(v[j] for v in vals),8) for j in range(4)]
(BASE/'制作与复核/独立计算.json').write_text(json.dumps(res,ensure_ascii=False,indent=2))
print(OUT, 'cases',len(cases),'item outputs',jud.max_row-1,'sheets',len(wb.sheetnames))
