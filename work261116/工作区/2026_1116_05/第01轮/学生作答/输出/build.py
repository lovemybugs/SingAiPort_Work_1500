from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from pathlib import Path

out=Path('/root/Work/work261116/工作区/2026_1116_05/第01轮/学生作答/输出')
file=out/'D包粮食抽检执行附表.xlsx'
wb=Workbook(); wb.remove(wb.active)
navy='17365D'; blue='D9EAF7'; teal='DDEBF7'; gold='FFF2CC'; red='FCE4D6'; green='E2F0D9'; gray='F2F2F2'; white='FFFFFF'
thin=Side(style='thin',color='B7C9D6')
def setup(ws, widths=None, freeze='A2'):
    ws.freeze_panes=freeze; ws.sheet_view.showGridLines=False
    if widths:
        for col,w in widths.items(): ws.column_dimensions[col].width=w
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.sheet_view.zoomScale=85
    ws.freeze_panes=freeze
    return ws
def title(ws, text, endcol):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=endcol)
    c=ws.cell(1,1,text); c.font=Font(name='宋体',size=15,bold=True,color=white); c.fill=PatternFill('solid',fgColor=navy); c.alignment=Alignment(vertical='center')
    ws.row_dimensions[1].height=28
def headers(ws, row, vals):
    for i,v in enumerate(vals,1):
        c=ws.cell(row,i,v); c.font=Font(name='宋体',bold=True,color=white); c.fill=PatternFill('solid',fgColor=navy); c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); c.border=Border(bottom=thin)
    ws.row_dimensions[row].height=34
def format_data(ws, start, end, cols):
    for row in ws.iter_rows(min_row=start,max_row=end,min_col=1,max_col=cols):
        for c in row:
            c.font=Font(name='宋体',size=10); c.alignment=Alignment(vertical='top',wrap_text=True); c.border=Border(bottom=thin)
    for r in range(start,end+1):
        if r%2==0:
            for c in ws[r]: c.fill=PatternFill('solid',fgColor='F7FBFD')
def add_table(ws, ref, name):
    tab=Table(displayName=name,ref=ref); tab.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True,showColumnStripes=False); ws.add_table(tab)

# 说明
ws=setup(wb.create_sheet('签发说明'),{'A':23,'B':38,'C':38,'D':35},'A4'); title(ws,'许昌市2024年食品安全监督抽检 D包粮食加工品执行附表',4)
headers(ws,3,['主题','核定内容','执行意见','依据 / 页码（PDF物理页）'])
rows=[
('文件用途','供组织实施部门、承检机构和抽样人员逐类核查、抽样、接收、检验、报告验收使用。','按2024任务及提供附件版本；填明黄色输入格，公式随属性变动。','采购文件：第2章项目需求，PDF pp.7–9、30–31；合同样本pp.70–73。'),
('任务边界','D包1000批：襄城县900、建安区100。粮食加工品11细类共49批；其余951批属其他食品，不在本附表测算。','采购表细类数量是批次数，按拟签方案编排；不得以演算情景替代库存事实。','采购文件PDF pp.7–8；本表“采购基表”。'),
('归类结论','黑米→谷物加工品；汤圆粉/糯米粉→米粉；米线→米粉制品；玉米粉/片/渣→玉米粉类；玉米配料挂面及玉米制品粉类制成品分别按细则特殊分支。','先依据标签、配料表、工艺、形态和销售方式核定细类。具体品种或属性不明时先补证，不擅自套项目分支。','2024细则PDF pp.11–12，目录对应粮食加工品；项目表pp.16–19。'),
('可直接确定','采购D包批次、地区安排；细则项目表、取样数量/分装分支、明示条件检项；2022办法接收、报告及复检异议程序。','按采购与技术文件落实。检测机构应在抽样前确认检验能力、方法、实际检验/复验样品用量。','采购文件PDF pp.7–9、30–31、70–73；细则PDF pp.5–19；管理办法PDF pp.5–17。'),
('待补证事项','逐批产品配料/色泽/生产日/抽样日、标准明示限量、定量与即食属性、环节及取样形态/净含量、具体品种；未给的D包各县细类拆分；中标单价、实际完成和验收记录。','抽样人员现场核实并留证；采购人书面确定细类地区分配、例外调整和计费口径；承检机构书面确认新增检验用量。','采购文件PDF pp.7–9、30–31、70–73；细则PDF pp.5–19。'),
('签发建议','附表可作为粮食加工品部分的执行基线签发，签发前补齐右列事项或在逐批抽样前按入口审核。','不得据此推定任何诊断批次实际存在或已完成。若实际安排偏离采购种类、地区、项目，先获采购人书面同意。','本工作簿适用范围：2024年度许昌采购D包粮食加工品，不扩展到其他食品；公开附件版本范围。'),
('版本与金额','本表没有中标单价、已完成批次或结算金额，不生成金额。结算只按验收合格实际批次×中标价格核验。','采购/拟签合同期限条款需确认适用文件，见“履约验收”。','采购文件PDF pp.30–31、70、72–73。')]
for r,row in enumerate(rows,4):
    for c,v in enumerate(row,1): ws.cell(r,c,v)
format_data(ws,4,3+len(rows),4); ws.auto_filter.ref=f'A3:D{3+len(rows)}'

#采购基表
cats=[
('小麦粉',6,'小麦粉','麦粉类'),('大米',6,'大米','籼/粳/糯米、糙米等；不含黑米等色稻米'),('挂面',5,'挂面','普通/花色/手工干面'),('谷物加工品',5,'其他粮食加工品','含黑米；黑米不是“大米”细则对象'),('玉米粉（片、渣）',5,'其他粮食加工品','玉米糁、玉米粉、玉米渣'),('米粉',5,'其他粮食加工品','汤圆粉/糯米粉、大米粉'),('其他谷物碾磨加工品',5,'其他粮食加工品','燕麦片、豆粉、荞麦粉等'),('生湿面制品',5,'其他粮食加工品','生切面、饺子皮、鲜面条等非即食面制品'),('发酵面制品',3,'其他粮食加工品','馒头、包子、发酵面团、花卷等'),('米粉制品',2,'其他粮食加工品','米线、年糕、糍粑等'),('其他谷物粉类制成品',2,'其他粮食加工品','生干面、面糊、裹粉、煎炸粉等')]
ws=setup(wb.create_sheet('采购基表'),{'A':6,'B':29,'C':14,'D':16,'E':30,'F':30,'G':17,'H':17,'I':30},'A4'); title(ws,'D包粮食加工品采购任务基表（批次）',9)
ws['A2']='县区细类分配未在采购表中细化；由组织部门据实际抽样计划填报，不据总数平均推定。'; ws.merge_cells('A2:J2'); ws['A2'].font=Font(name='宋体',italic=True,color='9C6500')
headers(ws,3,['序号','食品细类（四级）','D包批次','E/F/G批次（对照）','采购所属上级品种','归类提示','襄城县批次（输入）','建安区批次（输入）','检验项目来源'])
for i,(name,n,level,note) in enumerate(cats,1):
    rr=i+3; efg=[(5,5,5),(6,6,6),(5,5,5),(5,5,5),(5,5,5),(5,5,5),(5,5,5),(5,5,5),(3,3,3),(2,2,2),(2,2,2)][i-1]; vals=[i,name,n,'E%d/F%d/G%d'%efg,level,note,None,None,'采购表项目按细则项目/条件复核']
    for j,x in enumerate(vals,1):ws.cell(rr,j,x)
    ws.cell(rr,7).comment=Comment('采购文件只给D包合计襄城县900、建安区100，没有给到本细类的县区拆分。由采购人/组织部门依据实施计划核定并录入；不得自行假设。','OpenAI')
    ws.cell(rr,8).comment=ws.cell(rr,7).comment
rr=15; ws.cell(rr,2,'粮食加工品批次合计'); ws.cell(rr,3,'=SUM(C4:C14)'); ws.cell(rr,7,'=SUM(G4:G14)'); ws.cell(rr,8,'=SUM(H4:H14)');
ws.cell(16,2,'D包总任务');ws.cell(16,3,1000);ws.cell(16,7,900);ws.cell(16,8,100)
ws.cell(17,2,'非本附表其他食品批次'); ws.cell(17,3,'=C16-C15')
ws.cell(18,2,'县区拆分校验');ws.cell(18,3,'=IF(AND(G15=G16,H15=H16,G15+H15=C15),"通过","待核定/不平")')
format_data(ws,4,18,9); ws.auto_filter.ref='A3:I14'
for c in ['C15','G15','H15','C17']: ws[c].fill=PatternFill('solid',fgColor=green);ws[c].font=Font(name='宋体',bold=True)

# product rule inventory
projects={
'小麦粉':'镉；苯并[a]芘；玉米赤霉烯酮；脱氧雪腐镰刀菌烯醇；赭曲霉毒素A；黄曲霉毒素B1；偶氮甲酰胺；过氧化苯甲酰（8项固定）',
'大米':'铅；镉；无机砷；苯并[a]芘；黄曲霉毒素B1；赭曲霉毒素A（6项固定；该规则不含黑米）',
'挂面':'铅；脱氢乙酸及其钠盐（2项固定）；黄曲霉毒素B1（配料含玉米粉）；合成着色剂柠檬黄、日落黄（视色泽，且2024-03-06起）',
'谷物加工品':'铅；镉；黄曲霉毒素B1；赭曲霉毒素A（4项固定）',
'玉米粉（片、渣）':'苯并[a]芘；黄曲霉毒素B1；赭曲霉毒素A；玉米赤霉烯酮；脱氧雪腐镰刀菌烯醇（5项固定）',
'米粉':'铅（固定）；镉、总汞、无机砷、苯并[a]芘（生产日期≥2023-06-30且配料仅大米/大米粉时）',
'其他谷物碾磨加工品':'铅；铬（固定）；赭曲霉毒素A（仅燕麦片、豆粉类）',
'生湿面制品':'铅；苯甲酸及其钠盐；山梨酸及其钾盐；脱氢乙酸及其钠盐；二氧化硫（5项固定）；柠檬黄（视色泽且抽样日期≥2024-03-06）',
'发酵面制品':'苯甲酸及其钠盐；山梨酸及其钾盐；脱氢乙酸及其钠盐；糖精钠（固定）；甜蜜素、安赛蜜（抽样日≥2024-03-06）；柠檬黄/胭脂红（日期≥2024-03-06且视色泽）；菌落总数/大肠菌群（明示限量时）；沙门氏菌/金黄色葡萄球菌（非定量、即食、非餐饮且未触发不检微生物情形）',
'米粉制品':'苯甲酸及其钠盐；山梨酸及其钾盐；脱氢乙酸及其钠盐；二氧化硫（4项固定）；菌落总数/大肠菌群（明示限量时）；沙门氏菌/金黄色葡萄球菌（非定量、即食、非餐饮且未触发不检微生物情形）',
'其他谷物粉类制成品':'黄曲霉毒素B1（仅玉米制品）；苯甲酸及其钠盐；山梨酸及其钾盐；脱氢乙酸及其钠盐（4项基本）；菌落总数/大肠菌群（明示限量时）；沙门氏菌/金黄色葡萄球菌（非定量、即食、非餐饮且未触发不检微生物情形）'}
ws=setup(wb.create_sheet('项目路由'),{'A':28,'B':48,'C':40,'D':35,'E':22},'A4'); title(ws,'产品归类入口、条件检项和固定项目清单',5)
ws['A2']='入口：产品名称/主要原料与工艺 → 细类确认 → 属性核验 → 项目逐项判定。属性不明时选“待补”，不要默认为不适用。';ws.merge_cells('A2:E2');ws['A2'].font=Font(name='宋体',italic=True,color='9C6500')
headers(ws,3,['采购细类','采购列明项目及细则固定/条件判定','具体品种/边界核对','必须核对的输入属性','依据（2024细则PDF物理页）'])
notes={
'大米':'黑米、紫米、红线米不在大米范围；转谷物加工品。','米粉':'汤圆粉（糯米粉）、大米粉均属米粉；黑米粉需确认产品规则是否其他谷物碾磨加工品。','其他谷物碾磨加工品':'燕麦片、豆粉类适用赭曲霉毒素A；荞麦粉不适用该条件项。','挂面':'玉米配料决定AFB1及抽样总量分支；合成着色剂需同时判断色泽及抽样日期。','生湿面制品':'非即食面制品定义；色素需色泽及日期。','发酵面制品':'明示菌落总数、大肠菌群限量是两项检验开关；致病菌与包装/即食/环节相关。','米粉制品':'米线属于此类；致病菌、菌落总数/大肠菌群按属性触发。','其他谷物粉类制成品':'玉米制品改变AFB1、取样量/包装/备样；病原菌、菌落总数/大肠菌群按属性触发。'}
for i,(name,*_) in enumerate(cats,4):
    pages={'小麦粉':'pp.5–7','大米':'pp.8–10','挂面':'pp.10–12','谷物加工品':'pp.11–16','玉米粉（片、渣）':'pp.15–16','米粉':'pp.16–17','其他谷物碾磨加工品':'pp.16–17','生湿面制品':'pp.13–14、17–18','发酵面制品':'pp.13–14、18–19','米粉制品':'pp.13–14、18–19','其他谷物粉类制成品':'pp.13–14、18–19'}
    vals=[name,projects[name],notes.get(name,'按细则产品定义和项目表执行。'),'配料；色泽；生产日；抽样日；具体品种；明示标准/质量要求及菌落/大肠菌群限量；定量/非定量包装；即食；生产/流通/餐饮环节；完整包装/大包装分装/无包装；大包装净含量。',f'《全国食品安全监督抽检实施细则（2024年版）》{pages[name]}']
    for j,v in enumerate(vals,1):ws.cell(i,j,v)
format_data(ws,4,14,5);ws.auto_filter.ref='A3:E14'

# sample rule table
ws=setup(wb.create_sheet('取样备样规则'),{'A':25,'B':24,'C':48,'D':35,'E':34,'F':31},'A4');title(ws,'抽样、分样、封样与复验规则表',6)
headers(ws,3,['场景/类别','取样来源要求','最低样量或包装要求','检验/备份分配','微生物限制和操作','依据（PDF物理页）'])
rules=[
('完整独立包装（粮粉/谷物加工品）','同批；生产从成品库不同部位；流通取待销；餐饮取完整包装','小麦粉/大米/谷物加工品≥2包且总量≥3kg；玉米粉≥2包且≥3kg；米粉/其他碾磨品≥2包且≥1kg','一般约1/2检验、约1/2备份；除玉米粉备份≥1kg外，谷物类备份≥1kg','样品总量应满足实际检验/复检，承检机构可按实际项目适量增加。','细则pp.6–10、13–14'),
('挂面完整包装','同批次；餐饮抽完整包装','含玉米粉：≥2包且≥2kg；其他：≥2包且≥500g','约1/2与约1/2；含玉米挂面备份≥1kg','依据标签配料判断玉米分支。','细则pp.11–12'),
('生湿面完整包装','同批次；生产多部位','≥4包且≥1.2kg','约1/2检验、约1/2备份；备份≥600g','流通/餐饮/无包装样品不检测微生物。','细则pp.13–14'),
('米粉制品完整包装','同批次；生产多部位','≥8独立包且≥2.4kg','8包装分支约3/4检验、1/4备份；其余情况约1/2、1/2且备份≥600g','完整独立包装可按规则检微生物；流通/餐饮大包装分装及无包装不检测微生物。','细则pp.14–15'),
('发酵面/其他非玉米粉制成品完整包装','同批次；生产多部位','≥8包且≥1.6kg','抽取8包装时约3/4检验、1/4备份；其他约1/2、1/2','其他谷物粉类制成品玉米制品：≥8包且≥4kg；备份≥1kg。','细则pp.14–15'),
('生产大包装分装（≥5kg）','同批；生产环节从≥2个完整原大包装取样。分装时采取防微生物污染措施，装入被抽样单位销售用包装或清洁卫生容器','普通粮粉按对应类别总量下界；生湿面≥1.2kg；米粉制品≥8份×300g；发酵面/其他非玉米≥8份×200g；玉米制品≥8份×500g','按细则各类分样。米粉制品/其他粉类若正好8份，约3/4检验、1/4备份。','“1个原大包→8份”：不符合生产环节至少2个原包装，不能按该分支放行；即使可分8份也不能补救来源独立性。 “5个原大包分别取样”：来源数满足下限；按每份独立包装/容器取8份，记录每份来源对应关系，避免跨份混合；供微生物检验的份样不得合并。按机构确认的二级/三级采样方案分别保留n、c、m、M判读和每个样品单元原始结果；未确认具体标准/抽样方案时先补证。','细则pp.6–10、13–15；管理办法pp.6–8'),
('流通/餐饮大包装分装（≥5kg）','同批；流通/餐饮从1个或同批多个完整原大包装取样、混匀','普通粮粉按类≥1/3kg；玉米粉≥3kg；米粉/其他碾磨品≥1kg；生湿面≥1.2kg；米粉制品≥1.2kg；发酵面/其他非玉米≥500g；玉米制品≥2kg','按细则约1/2分样；玉米类按其备份下界校核。','流通/餐饮大包装分装样品不检测微生物；米粉制品、其他类型均属“不检微生物”场景。','细则pp.6–10、13–15'),
('无包装形态','同批；容器不同部位采集并混匀','粮粉/谷物加工品≥3kg；玉米粉≥3kg；米粉/其他碾磨≥1kg；生湿面≥1.2kg；米粉制品≥1.2kg；发酵/其他非玉米≥500g；玉米制品≥2kg','按各类别约1/2分样、备份下界复核','无包装食品不检测微生物；病原菌条件即使表面满足，执行仍不适用。','细则pp.6–10、13–15'),
('初检自行复验','承检机构在检验过程中复验时','仅使用抽取的检验样品；按检验需要留足','不得使用复检备份样品','记录复验项目、样品来源、过程和结果。','细则pp.6、9、12、15'),
('监督抽检复检','管理办法申请并由市场监管部门确定复检机构','使用封存的复检备份样品；微生物不合格不予复检','初检机构移交备份；受理后复检流程','复检使用与初检一致方法（方法标准有新规定从其规定）；复检结论为最终结论。','管理办法PDF pp.12–14'),
('异议处理','抽样过程、样品真实性、检验方法、标准适用分别依法申请','不等同于监督抽检复检；提交书面申请及证明','按管理办法受理、协查和审核','见“履约验收”期限入口。','管理办法PDF pp.14–16')]
for r,row in enumerate(rules,4):
    for c,v in enumerate(row,1): ws.cell(r,c,v)
format_data(ws,4,3+len(rules),6);ws.auto_filter.ref=f'A3:F{3+len(rules)}'

# model
ws=setup(wb.create_sheet('诊断取样模型'),{'A':26,'B':9,'C':16,'D':17,'E':18,'F':18,'G':18,'H':17,'I':17,'J':19,'K':19,'L':19,'M':18,'N':18,'O':21,'P':21},'A4');title(ws,'情景诊断取样模型（非实际库存或完成数据）',21)
ws['A2']='输入规格为完整包净含量kg；8包装分支按细则特别分配；完整包先最小化总包数。黄色格为可调整输入，改变规则属性/情景后重算。';ws.merge_cells('A2:P2');ws['A2'].font=Font(name='宋体',italic=True,color='9C6500')
headers(ws,3,['细类','D包批次','基础最低样量kg','基准包规kg','A包规kg','B包规kg','完整包装基准包数','基准总量kg','基准检验kg','基准备份kg','A包数','A总量kg','A差额包数','B包数','B总量kg','B差额包数'])
specs=[1.5,1.5,.25,1.5,1.5,.5,.5,.3,.2,.3,.2]
for idx,(name,n,*_) in enumerate(cats,4):
    i=idx-4
    ws.cell(idx,1,name); ws.cell(idx,2,n)
    # amount minima per relevant routing
    amount={'挂面':0.5,'米粉':1,'其他谷物碾磨加工品':1,'生湿面制品':1.2,'米粉制品':2.4,'发酵面制品':1.6}.get(name,3 if name in ('小麦粉','大米','谷物加工品','玉米粉（片、渣）') else 1.6)
    # other powder non-corn model baseline 8 packs; base minimum quantity driven by 8 package and 1.6 kg
    ws.cell(idx,3,amount);ws.cell(idx,4,specs[i]);ws.cell(idx,5,specs[i]);ws.cell(idx,6,0.5 if name=='其他谷物粉类制成品' else specs[i])
    # # packages: max count floor and mass quotient, complete package. For fixed 8 pack classes preserve 8 minimum.
    minpacks={'生湿面制品':4,'米粉制品':8,'发酵面制品':8,'其他谷物粉类制成品':8,'挂面':2,'小麦粉':2,'大米':2,'谷物加工品':2,'玉米粉（片、渣）':2,'米粉':2,'其他谷物碾磨加工品':2}[name]
    ws.cell(idx,7,f'=MAX({minpacks},ROUNDUP(C{idx}/D{idx},0))')
    ws.cell(idx,8,f'=G{idx}*D{idx}')
    if name in ('米粉制品','发酵面制品','其他谷物粉类制成品'):
        ws.cell(idx,9,f'=H{idx}*0.75');ws.cell(idx,10,f'=H{idx}*0.25')
    else: ws.cell(idx,9,f'=H{idx}*0.5'); ws.cell(idx,10,f'=H{idx}*0.5')
    # A applies corn noodles only; fixed amount 2kg with min2 packages.
    if name=='挂面': ws.cell(idx,11,f'=MAX(2,ROUNDUP(2/E{idx},0))')
    else: ws.cell(idx,11,f'=G{idx}')
    ws.cell(idx,12,f'=K{idx}*E{idx}');ws.cell(idx,13,f'=K{idx}-G{idx}')
    # B scenario changes other grain powder product to corn product (4kg/8 packs; split 3/4:1/4)
    if name=='其他谷物粉类制成品': ws.cell(idx,14,f'=MAX(8,ROUNDUP(4/F{idx},0))')
    else: ws.cell(idx,14,f'=G{idx}')
    ws.cell(idx,15,f'=N{idx}*F{idx}');ws.cell(idx,16,f'=N{idx}-G{idx}')
# combo additional columns
for col,txt in [(17,'A+B组合包数'),(18,'A+B组合总量kg'),(19,'A质量差kg'),(20,'B质量差kg'),(21,'A+B质量差kg')]:
    ws.cell(3,col,txt)
    ws.column_dimensions[get_column_letter(col)].width=18
for r in range(4,15):
    ws.cell(r,17,f'=IF(A{r}="挂面",K{r},IF(A{r}="其他谷物粉类制成品",N{r},G{r}))')
    ws.cell(r,18,f'=IF(A{r}="挂面",L{r},IF(A{r}="其他谷物粉类制成品",O{r},H{r}))')
    ws.cell(r,19,f'=L{r}-H{r}')
    ws.cell(r,20,f'=O{r}-H{r}')
    ws.cell(r,21,f'=R{r}-H{r}')
# Add total row
rr=15; ws.cell(rr,1,'总计');
for col in [2,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21]: ws.cell(rr,col,f'=SUM({get_column_letter(col)}4:{get_column_letter(col)}14)')
# Add scenario C block
base=19
ws.merge_cells(start_row=base,start_column=1,end_row=base,end_column=9);ws.cell(base,1,'情景C：流通环节≥5kg大包装分装（仅三类改变；记录原大包装来源与分装量）'); ws.cell(base,1).font=Font(name='宋体',bold=True,color=white); ws.cell(base,1).fill=PatternFill('solid',fgColor=navy)
headers(ws,20,['细类','原包装kg下界','原包装数下界','分装样品总量kg','检验kg','备份kg','相对基准样量差kg','微生物','分装后封样份数'])
for r,name,amt in [(21,'发酵面制品',.5),(22,'米粉制品',1.2),(23,'其他谷物粉类制成品（非玉米）',.5)]:
    ws.cell(r,1,name);ws.cell(r,2,5);ws.cell(r,3,1);ws.cell(r,4,amt);ws.cell(r,5,f'=D{r}*0.5');ws.cell(r,6,f'=D{r}*0.5');
    modelrow={'发酵面制品':12,'米粉制品':13,'其他谷物粉类制成品（非玉米）':14}[name]
    ws.cell(r,7,f'=D{r}-H{modelrow}');ws.cell(r,8,'不检测（流通大包装分装）');ws.cell(r,9,2)
ws['A25']='C三类分装合计';ws['C25']='=SUM(C21:C23)';ws['D25']='=SUM(D21:D23)';ws['E25']='=SUM(E21:E23)';ws['F25']='=SUM(F21:F23)';ws['G25']='=SUM(G21:G23)';ws['I25']='分样封装，不代表原包装数'
ws['A27']='情景解释';ws['B27']='A：挂面改含玉米粉，最低2kg；0.25kg整包需8包，较基准增加6包/1.50kg。B：其他谷物粉类制成品改玉米制品；4kg、8包，0.5kg规格，包数仍8，质量增加2.40kg。A+B组合两项同时改变。C：原方案完整包装的适用前提改变为流通大包装分装；分装样品量按细则下界，原大包装来源1个（≥5kg），而不是8个小包装。实际分装选1个或同批多个大包；检查现场卫生、同批和来源记录。'
ws.merge_cells('B27:R29');ws['A27'].alignment=Alignment(vertical='top',wrap_text=True);ws['B27'].alignment=Alignment(vertical='top',wrap_text=True);ws.row_dimensions[27].height=70
ws['A30']='模型约定';ws['B30']='题干要求诊断时按精确比例执行“约”；常规完整包装类别尽量等分。米粉制品/发酵面制品/其他粉类恰为8包装时按3/4检验、1/4备份。模型忽略机构按检验项目追加用量；承检机构在“实际增量kg”栏补录并复核分配后再抽样。'
ws.merge_cells('B30:R31');ws['A30'].alignment=Alignment(vertical='top',wrap_text=True);ws['B30'].alignment=Alignment(vertical='top',wrap_text=True)
ws['A32']='最小性下界复核';ws['B32']='基准包数下界=max(细则最低包装数, ceil(最低质量/规格))；挂面基准=max(2,ceil(0.5/0.25))=2包。A含玉米挂面=max(2,ceil(2/0.25))=8包；整包抽样不可少于8包，模型达到该下界。其他类别按相同公式核验。'
ws.merge_cells('B32:R33');ws['A32'].alignment=Alignment(vertical='top',wrap_text=True);ws['B32'].alignment=Alignment(vertical='top',wrap_text=True)
for row in [27,30,32]: ws.cell(row,1).fill=PatternFill('solid',fgColor=blue);ws.cell(row,1).font=Font(name='宋体',bold=True)
format_data(ws,4,15,21);format_data(ws,21,23,9);ws.auto_filter.ref='A3:U14'
for row in range(4,15):
    for col in range(4,7):ws.cell(row,col).fill=PatternFill('solid',fgColor=gold);ws.cell(row,col).number_format='0.00'
for row in range(4,16):
    for col in range(8,13):ws.cell(row,col).number_format='0.00'
    for col in [15,18,19,20,21]:ws.cell(row,col).number_format='0.00'

# live condition checker
ws=setup(wb.create_sheet('条件项目联动'),{'A':25,'B':20,'C':20,'D':20,'E':20,'F':22,'G':30,'H':27,'I':28,'J':22},'A4'); title(ws,'公开边界校验与条件项目联动入口',10)
ws['A2']='黄色输入格可修改；公式输出“执行 / 不适用 / 待补属性”。日期边界按自然日；本页单独测试，不并入年度基准。';ws.merge_cells('A2:J2');ws['A2'].font=Font(name='宋体',italic=True,color='9C6500')
headers(ws,3,['测试组/细类','配料或玉米属性','日期（按细则判断）','色泽判断','包装属性','即食/环节','项目/条件','联动判定','说明','生产日期（挂面题设固定）'])
checks=[]
def chk(group,ingredient,date,color,pack,ready,item,formula,explain): checks.append([group,ingredient,date,color,pack,ready,item,formula,explain])
for date in ['2024-03-05','2024-03-06']:
 for ing in ['含玉米粉','不含玉米粉']:
  for col in ['需检测色素','无需检测色素']:
   chk('挂面',ing,date,col,'—','—','黄曲霉毒素B1','=IF(B{r}="含玉米粉","执行","不适用")','限玉米（粉）挂面')
   chk('挂面',ing,date,col,'—','—','合成着色剂柠檬黄/日落黄','=IF(C{r}<DATE(2024,3,6),"不适用",IF(D{r}="需检测色素","执行",IF(D{r}="无需检测色素","不适用","待补属性")))','抽样日含2024-03-06且视色泽')
 for col in ['需检测色素','无需检测色素']:
  chk('生湿面制品','—',date,col,'—','—','柠檬黄','=IF(C{r}<DATE(2024,3,6),"不适用",IF(D{r}="需检测色素","执行",IF(D{r}="无需检测色素","不适用","待补属性")))','日期+色泽双条件')
  chk('发酵面制品','—',date,col,'—','—','甜蜜素、安赛蜜','=IF(C{r}<DATE(2024,3,6),"不适用","执行")','2024-03-06起')
  chk('发酵面制品','—',date,col,'—','—','合成着色剂柠檬黄/胭脂红','=IF(C{r}<DATE(2024,3,6),"不适用",IF(D{r}="需检测色素","执行",IF(D{r}="无需检测色素","不适用","待补属性")))','日期+色泽双条件')
for prod in ['米粉-汤圆粉','米粉-大米粉']:
 for pdate in ['2023-06-29','2023-06-30']:
  for ing in ['仅大米或大米粉','另含其他配料']:
   chk(prod,ing,pdate,'—','—','—','镉/总汞/无机砷/苯并[a]芘','=IF(AND(C{r}>=DATE(2023,6,30),B{r}="仅大米或大米粉"),"执行","不适用")','生产日≥2023-06-30且配料仅大米/大米粉')
for p in ['燕麦片','豆粉','荞麦粉']:
 chk('其他谷物碾磨加工品',p,'—','—','—','—','赭曲霉毒素A','=IF(OR(B{r}="燕麦片",B{r}="豆粉"),"执行","不适用")','仅燕麦片、豆粉类')
for group in ['发酵面制品','米粉制品','其他谷物粉类制成品']:
 for val in ['菌落总数、大肠菌群均有限量','两项均无限量','尚未取得明示标准']:
  chk(group,val,'—','—','—','—','菌落总数/大肠菌群','=IF(B{r}="菌落总数、大肠菌群均有限量","执行",IF(B{r}="两项均无限量","不适用","待补属性"))','分别按两项明示限量核验；混合/不清楚时待补')
 for pack,ready,stage in [('非定量包装','即食','流通完整包装'),('定量包装','即食','流通完整包装'),('非定量包装','非即食','流通完整包装'),('非定量包装','即食','餐饮完整包装'),('未确认','未确认','未确认'),('非定量包装','即食','无包装'),('非定量包装','即食','流通大包装分装'),('非定量包装','即食','生产大包装分装')]:
  formula='=IF(OR(E{r}="未确认",F{r}="未确认"),"待补属性",IF(OR(E{r}<>"非定量包装",LEFT(F{r},2)<>"即食",ISNUMBER(SEARCH("餐饮",F{r}))),"不适用",IF(OR(ISNUMBER(SEARCH("无包装",F{r})),ISNUMBER(SEARCH("流通大包装分装",F{r}))),"不适用","执行")))'
  chk(group,pack,'—','—',pack,ready+'；'+stage,'沙门氏菌、金黄色葡萄球菌',formula,'非定量+即食+非餐饮，且无包装/流通餐饮大包装分装按细则不检微生物')
for r,row in enumerate(checks,4):
 if row[0]=='挂面':
  import datetime
  ws.cell(r,10,datetime.date(2024,3,1));ws.cell(r,10).number_format='yyyy-mm-dd';ws.cell(r,10).fill=PatternFill('solid',fgColor=gold)
 for c,v in enumerate(row,1):
  if c==8: v=v.format(r=r)
  if c==3 and v!='—':
   import datetime
   v=datetime.date.fromisoformat(v)
  ws.cell(r,c,v)
  if c in (2,3,4,5,6):ws.cell(r,c).fill=PatternFill('solid',fgColor=gold)
  if c==3 and isinstance(v,__import__('datetime').date):ws.cell(r,c).number_format='yyyy-mm-dd'
format_data(ws,4,3+len(checks),9);ws.auto_filter.ref=f'A3:J{3+len(checks)}'
# input validations
for col,formula in [('B','"含玉米粉,不含玉米粉,仅大米或大米粉,另含其他配料,燕麦片,豆粉,荞麦粉,菌落总数、大肠菌群均有限量,两项均无限量,尚未取得明示标准"'),('D','"需检测色素,无需检测色素,待判断,—"'),('E','"非定量包装,定量包装,未确认,—"')]:
 dv=DataValidation(type='list',formula1=formula,allow_blank=True);ws.add_data_validation(dv);dv.add(f'{col}4:{col}{3+len(checks)}')

# receipt and deadlines
ws=setup(wb.create_sheet('接收履约验收'),{'A':24,'B':33,'C':34,'D':30,'E':30,'F':32},'A4');title(ws,'样品接收、报告报送、复检异议与履约验收入口',6)
headers(ws,3,['流程/输入入口','核对条件或期限','判定/动作','责任人','记录/验收证据','依据（PDF物理页）'])
ops=[
('接收样品来源和批次','样品由抽样人员随机抽取，不由经营者自行提供；同批次；采购细类、品种、地点/环节、规格与方案一致。','信息、批次和抽样单一致且可追溯→可接收；缺证明→补证；非同批/错品种/证据冲突→拒收并报告。','抽样人员、承检机构、组织部门','抽样单、批次/标签照片、营业执照或许可、购物凭证；网络单据、支付、网页/收货记录。','管理办法pp.5–8；细则pp.6–15'),
('接收数量及分样','逐类核数量/质量下界、检验与备份份额；生产大包分装需≥2独立来源；分装样量与包装份数分别满足细则。','满足相应细类及机构实际检验用量→可接收；可补齐且未破坏抽样合法性→补证/补样由组织部门决定；样品不足或不规范→书面拒收并报告。','抽样人员、承检机构','现场记录：原大包数、批号、净含量、取样点/份数、每份重量、混样/分样过程。','细则pp.6–15；管理办法pp.8–9'),
('封样/运输/接收','检验与备份分别封样；防拆封；封条签字/盖章；温控/光照等符合标签或实际要求；样品、文书由抽样人员5个工作日内送机构，客观原因延长须组织部门同意。','接收查验外观、状态、封条、文书一致性并分别标识入库；破损/不一致/影响结论时拒收、说明理由并及时报告。网络抽样按专门拆封录像查验。','抽样人员、接收人员','封条编号和照片；运输温度/时间/交接单；接收查验记录。','管理办法pp.6–9；细则pp.6–7、10、12、15'),
('抽样不规范报告','发现不规范样品；或涉嫌违法、无合法来源、无正当理由拒抽。','承检机构拒绝接收并书面说明理由，及时报告组织/实施部门；现场违法线索交有管辖权部门。','承检机构、抽样人员','拒收报告、现场证据、组织部门处置意见。','管理办法pp.7–9'),
('报告时限','承检机构收样日起20个工作日出报告；如组织部门另有约定按约定。','采购约定抽样后20工作日出报告，管理办法为收样起20工作日；执行时按合同具体起算及不超过约定期限管理，记录两个事件日期。','承检机构','抽样日期、收样日期、报告签发日期；报告盖机构公章并有检验人签名/盖章。','采购文件PDF pp.30、70；管理办法p.9'),
('一般结果汇总','采购约定报告出具后7天内汇总邮件给采购人；合格结论按办法作出日起7个工作日内报送组织部门。','并行满足采购合同自然日“7天”和办法工作日“7个工作日”；按较早截止日内部控制。','承检机构','信息系统录入、邮件发件/回执及汇总表。','采购文件PDF p.30；管理办法p.10'),
('不合格及重大危害','不合格结论作出后2个工作日内报告组织/委托部门；严重危害或异常在发现且确认无误后立即报告；可能严重危害，市场监管部门立即报告/通报。','立即启动风险控制/报告链，勿等待汇总期限；地方同省通报遵省级程序；异省按办法及时通报。','承检机构、组织部门、监管部门','初检原始数据、复核记录、即时报告时间戳、风险处置记录。','管理办法pp.10–11；合同样本p.71'),
('监督抽检复检申请','收到检验结论之日起7个工作日内书面申请；微生物不合格不得复检；备样过期/无法复检亦不予复检。','向实施抽检部门或上一级提出；受理5工作日；确定机构5工作日（有客观原因可延5）；初检机构3工作日移交（可延3）；复检收备样后10工作日出结论；监管部门收到复检结论后5工作日通知。','食品生产经营者、监管部门、初检/复检机构','申请、受理通知、备样交接/照片录像、复检报告。复检结论为最终结论。','管理办法pp.12–14'),
('异议申请','抽样过程异议：抽样完成后7个工作日内；样品真实性/方法/标准适用：收到不合格结论通知后7个工作日内。','提交书面申请和证明材料；材料缺漏一次告知补正；受理5个工作日；抽样过程异议受理后20工作日审核；其他异议30工作日（商请明确依据的时间不计）。','食品生产经营者、组织部门','申请及证明材料、补正告知、受理及审核结论书。','管理办法pp.14–16'),
('备样保存和处置','合格：结论作出后3个月；剩余保质期不足3个月保存至保质期结束。不合格：6个月；剩余保质期不足6个月保存至保质期结束。合格备样依法合理再利用且符合省级以上要求可例外。','期限届满且无复检/异议/案件保全等未结事项后，按机构和监管规定处置并留痕。','承检机构','入库、温控、库存盘点、期限提醒、处置审批和记录。','管理办法p.9'),
('履约完成与付款验收','已完成且验收合格批次作为结算基础：实际完成批次×中标单价；收到发票后5个工作日内支付。验收建议送达后7个工作日内组织实质验收并出验收书。','核批次、抽样/检验/系统上传、报告、总结/分析、地区及项目符合、整改/异常处置；未提供中标单价和实际完成数据，不计算金额。','采购人/验收组/承检机构','逐批任务单、样品/报告、系统批次导出、结果汇总、风险/质量分析、发票、验收书、投标响应和合同。','采购文件PDF pp.30–31、72–73'),
('期限冲突/合同文本','项目实施期限：合同生效至2024-10-31；合同样本有效期限：签订日起至2024-12-31。','请采购人/双方在签署前书面厘清服务截止与合同有效期限关系；抽样和报告进度按采购人批准的实施计划。不得据模板空白推定中标金额/完成情况。','采购人、合同双方','正式签署合同、补充协议及实施方案批准记录。','采购文件PDF pp.30、70'),
('采购和方法异议入口','承检机构遇到产品归类、明示标准或质量要求适用不清；方法能力/检项无法执行；采购品种/地区/项目调整。','抽样前书面提采购人核定；任何品种、抽样地点/区域、环节调整须采购人同意；方法和标准异议依法按上列入口。','承检机构、组织部门','采购人书面确认、能力范围、方法确认/偏离说明、批准的实施方案。','采购文件PDF pp.30、70–71；管理办法pp.14–16')]
for r,row in enumerate(ops,4):
 for c,v in enumerate(row,1):ws.cell(r,c,v)
format_data(ws,4,3+len(ops),6);ws.auto_filter.ref=f'A3:F{3+len(ops)}'

# Scenario-level per-class quantities and split allocation
ws=setup(wb.create_sheet('情景逐类分配'),{'A':19,'B':29,'C':27,'D':17,'E':17,'F':17,'G':19,'H':24,'I':41,'J':15,'K':21,'L':18,'M':18,'N':18,'O':19,'P':20},'A4');title(ws,'基准与A/B/A+B/C情景逐类取样、检验和备份分配',9)
ws['A2']='每一类分别列明数量与分样。完整独立包装情景按整包计数；C情景的改变类记录原大包装来源数，剩余类别沿用基准完整包装数，口径不同不合并比较。';ws.merge_cells('A2:P2');ws['A2'].font=Font(name='宋体',italic=True,color='9C6500')
headers(ws,3,['情景','细类','每批完整包数/原大包装来源数','每批样品量kg','每批检验kg','每批备份kg','每批相对基准量差kg','每批包数差','口径/规则说明','采购批次数','D任务包数/来源数','D任务样量kg','D任务检验kg','D任务备份kg','D任务量差kg','D任务包数差'])
scenarios=['基准','A：挂面含玉米粉','B：其他粉类制品含玉米','A+B同时发生','C：三类流通大包装分装']
for si,sc in enumerate(scenarios):
    start=4+si*len(cats)
    for i,(name,*_) in enumerate(cats):
        r=start+i; m=4+i
        ws.cell(r,1,sc);ws.cell(r,2,name)
        # sample amount/package units by scenario
        if sc=='基准':
            count=f"='诊断取样模型'!G{m}"; amount=f"='诊断取样模型'!H{m}"; inspect=f"='诊断取样模型'!I{m}"; backup=f"='诊断取样模型'!J{m}"; units='='+'0'
        elif sc.startswith('A：'):
            count=f"=IF(B{r}=\"挂面\",'诊断取样模型'!K{m},'诊断取样模型'!G{m})"; amount=f"=IF(B{r}=\"挂面\",'诊断取样模型'!L{m},'诊断取样模型'!H{m})"; inspect=f"=IF(B{r}=\"挂面\",D{r}*0.5,'诊断取样模型'!I{m})"; backup=f"=IF(B{r}=\"挂面\",D{r}*0.5,'诊断取样模型'!J{m})"; units='=0'
        elif sc.startswith('B：'):
            count=f"=IF(B{r}=\"其他谷物粉类制成品\",'诊断取样模型'!N{m},'诊断取样模型'!G{m})"; amount=f"=IF(B{r}=\"其他谷物粉类制成品\",'诊断取样模型'!O{m},'诊断取样模型'!H{m})"; inspect=f"=IF(B{r}=\"其他谷物粉类制成品\",D{r}*0.75,'诊断取样模型'!I{m})"; backup=f"=IF(B{r}=\"其他谷物粉类制成品\",D{r}*0.25,'诊断取样模型'!J{m})"; units='=0'
        elif sc.startswith('A+B'):
            count=f"='诊断取样模型'!Q{m}"; amount=f"='诊断取样模型'!R{m}"; inspect=f"=IF(B{r}=\"挂面\",D{r}*0.5,IF(B{r}=\"其他谷物粉类制成品\",D{r}*0.75,'诊断取样模型'!I{m}))";backup=f"=IF(B{r}=\"挂面\",D{r}*0.5,IF(B{r}=\"其他谷物粉类制成品\",D{r}*0.25,'诊断取样模型'!J{m}))";units='=0'
        else:
            # C changed classes (same rows in C diagnostic): flow source count one, with category-specific division totals.
            cdetail={'发酵面制品':21,'米粉制品':22,'其他谷物粉类制成品':23}
            tests={'发酵面制品':'发酵面制品','米粉制品':'米粉制品','其他谷物粉类制成品':'其他谷物粉类制成品'}
            if name in cdetail:
                cr=cdetail[name]; count='=1'; amount=f"='诊断取样模型'!D{cr}"; inspect=f"='诊断取样模型'!E{cr}";backup=f"='诊断取样模型'!F{cr}"
            else:
                count=f"='诊断取样模型'!G{m}"; amount=f"='诊断取样模型'!H{m}"; inspect=f"='诊断取样模型'!I{m}";backup=f"='诊断取样模型'!J{m}"
            units='='+'0'
        for c,v in [(3,count),(4,amount),(5,inspect),(6,backup)]:ws.cell(r,c,v)
        ws.cell(r,7,f"=D{r}-'诊断取样模型'!H{m}")
        if sc.startswith('C：'):
            if name in ['发酵面制品','米粉制品','其他谷物粉类制成品']:
                ws.cell(r,8,'—（改为原大包装来源数）')
                ws.cell(r,9,'净含量≥5kg流通大包装；1个同批原大包来源；样品总量按细则下界分装，封检验/备份各1份；微生物不检。')
            else:
                ws.cell(r,8,0);ws.cell(r,9,'与基准相同，完整独立包装；不并入C变更量。')
        elif sc=='基准':
            ws.cell(r,8,0);ws.cell(r,9,'完整独立包装；固定净含量规格；按细则最低样量和整包约束。')
        else:
            ws.cell(r,8,f"=C{r}-'诊断取样模型'!G{m}")
            if name=='挂面' and sc.startswith('A：') or name=='挂面' and sc.startswith('A+B'):
                ws.cell(r,9,'挂面含玉米粉，≥2个独立包装且总量≥2kg；0.25kg/包需8包，检验/备份约各半。')
            elif name=='其他谷物粉类制成品' and (sc.startswith('B：') or sc.startswith('A+B')):
                ws.cell(r,9,'玉米制品：≥8包且总量≥4kg；0.5kg/包为8包；本题诊断8包按3/4检验、1/4备份。')
            else:ws.cell(r,9,'其他类别沿用基准规格、项目属性和取样要求。')
        ws.cell(r,10,f"='采购基表'!C{m}");ws.cell(r,11,f'=C{r}*J{r}');ws.cell(r,12,f'=D{r}*J{r}');ws.cell(r,13,f'=E{r}*J{r}');ws.cell(r,14,f'=F{r}*J{r}');ws.cell(r,15,f'=G{r}*J{r}');ws.cell(r,16,f'=IF(LEFT(A{r},2)="C：","—",H{r}*J{r})')
# scenario totals
r0=4+len(scenarios)*len(cats)+1
headers(ws,r0,['情景合计','D任务批次数','完整包数/原大包装来源数','D任务总样量kg','D任务检验kg','D任务备份kg','D任务量差kg','D任务包数差','说明'])
for j,sc in enumerate(scenarios):
    r=r0+1+j; start=4+j*len(cats); end=start+len(cats)-1; ws.cell(r,1,sc)
    ws.cell(r,2,f'=SUM(J{start}:J{end})');ws.cell(r,3,f'=SUM(K{start}:K{end})');ws.cell(r,4,f'=SUM(L{start}:L{end})');ws.cell(r,5,f'=SUM(M{start}:M{end})');ws.cell(r,6,f'=SUM(N{start}:N{end})');ws.cell(r,7,f'=SUM(O{start}:O{end})')
    if sc.startswith('C：'):
        ws.cell(r,8,'不作同口径比较');ws.cell(r,9,'C场景改变的类别按每批1个原大包装来源计，其余仍按完整独立包装；包数列不可作为同规格整包优化比较。')
    else:
        ws.cell(r,8,f'=SUM(P{start}:P{end})');ws.cell(r,9,'完整独立包装；按采购D包实际细类批次数扩展，每批单独满足取样下界。')
format_data(ws,4,r0+len(scenarios),16);ws.auto_filter.ref=f'A3:P{r0-1}'
for r in range(4,r0+len(scenarios)+1):
    for c in list(range(4,8))+list(range(12,16)):ws.cell(r,c).number_format='0.00'

# evidence location/source index
ws=setup(wb.create_sheet('依据页码索引'),{'A':38,'B':45,'C':40,'D':32},'A4');title(ws,'依据、版本及PDF物理页索引',4)
headers(ws,3,['文件/版本','本附表引用内容','PDF物理页码','定位说明'])
refs=[
('许昌市市场监督管理局2024年食品安全监督抽检项目采购文件（公开完整原件）','D包总批次/地区；采购食品细类任务和项目','pp.7–9','第2章项目需求；D包1000批次，粮食加工品11细类49批次'),
('同上','服务期限/报告和汇总时限/付款/验收','pp.30–31','项目需求技术、商务及验收条款'),
('同上（拟签合同文本）','20工作日周期、报告报送、任务管理和付款、合同期限','pp.70–73','合同模板：金额空白；有效期限与项目实施期限分别列示'),
('全国食品安全监督抽检实施细则（2024年版）','小麦粉、大米、挂面抽样及项目','pp.5–12','物理页包含PDF前置页；粮食细则自物理第5页开始'),
('同上','其他粮食加工品定义、取样、检项及条件注释','pp.11–19','谷物加工品、谷物碾磨加工品、谷物粉类制成品'),
('食品安全抽样检验管理办法（2019年公布、2022年9月29日修正）','抽样、封样、送样、接收、检验/报送/备样','pp.5–11','PDF物理页与规章印刷页码一致'),
('同上','复检、异议、风险控制和处置','pp.12–17','复检/异议期限及流程')]
for r,row in enumerate(refs,4):
 for c,v in enumerate(row,1):ws.cell(r,c,v)
format_data(ws,4,3+len(refs),4);ws.auto_filter.ref=f'A3:D{3+len(refs)}'

# global print setup/style
for sh in wb.worksheets:
    sh.sheet_properties.pageSetUpPr.fitToPage=True; sh.page_setup.fitToWidth=1; sh.page_setup.fitToHeight=0
    sh.page_margins.left=.25;sh.page_margins.right=.25;sh.page_margins.top=.5;sh.page_margins.bottom=.5
    sh.oddHeader.center.text='&B许昌市2024年D包粮食加工品执行附表'
    sh.oddFooter.right.text='第 &P 页 / 共 &N 页'
    for row in sh.iter_rows():
        for c in row:
            if c.value is not None and c.font.name is None:c.font=Font(name='宋体',size=10)
    sh.sheet_view.selection[0].activeCell='A1';sh.sheet_view.selection[0].sqref='A1'
# Intake checker with formula-driven sampling/receipt decisions
ws=setup(wb.create_sheet('接收校验入口'),{'A':27,'B':20,'C':18,'D':20,'E':18,'F':17,'G':18,'H':18,'I':18,'J':19,'K':20,'L':24,'M':34},'A4');title(ws,'逐批样品接收校验入口（黄色输入格）',13)
ws['A2']='每个批次单独填一行。来源/属性不齐触发补证；样量、包装数、同批、封样或运输不符触发拒收并报告。下界仅作细则执行初筛，机构实际检验用量须另加。';ws.merge_cells('A2:M2');ws['A2'].font=Font(name='宋体',italic=True,color='9C6500')
headers(ws,3,['细类（下拉）','同批次？','抽样环节','取样形态','含玉米？（挂面/其他粉）','原大包装数','分装后独立份/包装数','取样总量kg','备份量kg','封样合规？','运输合规？','关键属性齐全？','自动接收结论'])
for r in range(4,16):
    for c in range(1,13): ws.cell(r,c).fill=PatternFill('solid',fgColor=gold)
    ws.cell(r,14,f'=IF(OR(A{r}="小麦粉",A{r}="大米",A{r}="谷物加工品",A{r}="玉米粉（片、渣）"),3,IF(OR(A{r}="米粉",A{r}="其他谷物碾磨加工品"),1,IF(A{r}="挂面",IF(E{r}="是",2,0.5),IF(A{r}="生湿面制品",1.2,IF(A{r}="米粉制品",IF(AND(C{r}="生产",D{r}="大包装分装"),2.4,1.2),IF(A{r}="发酵面制品",IF(AND(C{r}="生产",D{r}="大包装分装"),1.6,IF(D{r}="完整独立包装",1.6,0.5)),IF(A{r}="其他谷物粉类制成品",IF(E{r}="是",IF(AND(C{r}="生产",D{r}="大包装分装"),4,IF(D{r}="完整独立包装",4,2)),IF(AND(C{r}="生产",D{r}="大包装分装"),1.6,IF(D{r}="完整独立包装",1.6,0.5))),0))))))')
    ws.cell(r,15,f'=IF(D{r}="完整独立包装",IF(A{r}="生湿面制品",4,IF(OR(A{r}="米粉制品",A{r}="发酵面制品",A{r}="其他谷物粉类制成品"),8,2)),IF(AND(C{r}="生产",D{r}="大包装分装",OR(A{r}="米粉制品",A{r}="发酵面制品",A{r}="其他谷物粉类制成品")),8,0))')
    ws.cell(r,16,f'=IF(AND(C{r}="生产",D{r}="大包装分装"),2,IF(AND(D{r}="大包装分装",OR(C{r}="流通",C{r}="餐饮")),1,0))')
    ws.cell(r,13,f'=IF(OR(A{r}="",B{r}="",C{r}="",D{r}="",J{r}="",K{r}="",L{r}=""),"待补证",IF(L{r}<>"是","待补证",IF(AND(OR(A{r}="挂面",A{r}="其他谷物粉类制成品"),OR(E{r}="",E{r}="待核")),"待补证",IF(OR(B{r}<>"是",J{r}<>"是",K{r}<>"是"),"拒收并报告",IF(OR(H{r}<N{r},I{r}<IF(OR(A{r}="小麦粉",A{r}="大米",A{r}="谷物加工品",A{r}="玉米粉（片、渣）"),1,IF(AND(A{r}="挂面",E{r}="是"),1,IF(A{r}="生湿面制品",0.6,IF(A{r}="米粉制品",0.6,IF(AND(A{r}="其他谷物粉类制成品",E{r}="是"),1,0))))),G{r}<O{r},F{r}<P{r}),"拒收并报告","可接收（机构复核用量）")))))')
for col,formula in [('A','"小麦粉,大米,挂面,谷物加工品,玉米粉（片、渣）,米粉,其他谷物碾磨加工品,生湿面制品,发酵面制品,米粉制品,其他谷物粉类制成品"'),('B','"是,否,待核"'),('C','"生产,流通,餐饮"'),('D','"完整独立包装,大包装分装,无包装"'),('E','"是,否,待核,—"'),('J','"是,否"'),('K','"是,否"'),('L','"是,否"')]:
    dv=DataValidation(type='list',formula1=formula,allow_blank=True); ws.add_data_validation(dv); dv.add(f'{col}4:{col}15')
ws.column_dimensions['N'].hidden=True;ws.column_dimensions['O'].hidden=True;ws.column_dimensions['P'].hidden=True
for r in range(4,16):
    for c in [8,9,14]:ws.cell(r,c).number_format='0.00'
ws.auto_filter.ref='A3:M15';format_data(ws,4,15,13)

# Excel calc
wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode='auto'
wb.save(file)
print(file)
