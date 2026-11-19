from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from pathlib import Path

out=Path('/tmp/care_exam_a2e6f34733ba/答卷/舟山六院护理承接与认知照料模块复核.xlsx')
wb=Workbook(); ws=wb.active; ws.title='会议结论'
for sh in ['证据索引','逐院测算','模块比较','承接方案','启用条件','口径与参数']:
    wb.create_sheet(sh)
navy='17365D'; blue='D9EAF7'; teal='DDEBF7'; gold='FFF2CC'; red='FCE4D6'; green='E2F0D9'; gray='F2F2F2'; white='FFFFFF'
thin=Side(style='thin',color='B7C9D6')
def setup(s,widths=None):
    s.sheet_view.showGridLines=False
    s.freeze_panes='A3'
    if widths:
        for col,w in widths.items(): s.column_dimensions[col].width=w
    s.sheet_properties.pageSetUpPr.fitToPage=True
    s.page_setup.orientation='landscape'; s.page_setup.fitToWidth=1; s.page_setup.fitToHeight=0
    s.sheet_view.zoomScale=90

def title(s, text, subtitle, endcol):
    s.merge_cells(start_row=1,start_column=1,end_row=1,end_column=endcol)
    c=s.cell(1,1,text); c.font=Font(name='Microsoft YaHei',size=16,bold=True,color=white); c.fill=PatternFill('solid',fgColor=navy); c.alignment=Alignment(vertical='center')
    s.row_dimensions[1].height=30
    s.merge_cells(start_row=2,start_column=1,end_row=2,end_column=endcol)
    c=s.cell(2,1,subtitle); c.font=Font(name='Microsoft YaHei',size=10,color='404040'); c.fill=PatternFill('solid',fgColor=blue); c.alignment=Alignment(wrap_text=True,vertical='center')
    s.row_dimensions[2].height=32

def header(s,row, n):
    for c in range(1,n+1):
        x=s.cell(row,c); x.font=Font(name='Microsoft YaHei',bold=True,color=white,size=10); x.fill=PatternFill('solid',fgColor=navy); x.alignment=Alignment(wrap_text=True,vertical='center'); x.border=Border(bottom=thin)

def body(s,min_row,max_row,min_col,max_col):
    for row in s.iter_rows(min_row=min_row,max_row=max_row,min_col=min_col,max_col=max_col):
        for c in row:
            c.font=Font(name='Microsoft YaHei',size=10,color='202020'); c.alignment=Alignment(wrap_text=True,vertical='top'); c.border=Border(bottom=thin)

def section(s, row, text, endcol):
    s.merge_cells(start_row=row,start_column=1,end_row=row,end_column=endcol)
    c=s.cell(row,1,text); c.font=Font(name='Microsoft YaHei',bold=True,color=navy,size=11); c.fill=PatternFill('solid',fgColor=teal); c.alignment=Alignment(vertical='center')

# meeting conclusion
s=wb['会议结论']; setup(s,{'A':25,'B':110}); title(s,'舟山六院护理承接与认知照料模块部署复核','会议版｜资料基期：舟山市养老服务设施专项规划（2021—2035年说明书，2023年3月版）｜蓝色为可编辑输入，主要结果由公式复算。',2)
rows=[
('决策结论','在“六院原住民全部保留、均按完全不能自理、护理员不跨院共享、现有护理人员不削减”的压力假设下，六院达到 MZ/T 187—2021 配备下限共需 344 名直接照护护理员；规划现状护理人员合计 164 名，逐院补足缺口需新增 181 名（本地院际余量不可抵扣）。50 名上限不足，且仍差 131 名。因此不存在同时满足“先保障原住民”和增配额度的方案。'),
('本轮可接人数','严格按前置约束审查的可行承接方案：认知类 0 人、普通类 0 人；43 人全部暂缓接收。不得把“剩余50名”直接作为本批护理员使用。若将 50 名全部投向存量缺口，仍存在逐院护理员短缺 131 名。'),
('模块比较','按 JGJ 450—2018 照料单元护理型床位房间限值（多床间最多6床）并采用四间居室的容量比较：四间普通护理居室满配上界 24 床；认知单元按推荐上限 20 床（每间5床）作为本轮模块参数。认知模块所需居室使用面积合计至少120㎡、起居厅40㎡、独立集中餐厅至少8席/32㎡。普通对照居室至少144㎡、起居厅48㎡、独立集中餐厅至少10席/40㎡。均为最低使用面积推算，不含卫生间、护理站、走道及其他配套。'),
('建设/部署建议','现有六院规划床位余量从纸面容量看可容纳20床模块，但不能据规划表确认“核定床位中可独立占用的护理床位”或空间现场条件。建议先补齐各院存量护理人员并核对护理床位、场地、产权/租赁和运营许可；达标后再比较配置在普济老人公寓、百叶颐养院或广华颐养院等具备床位规模的院点。当前不宜确定单院或启动收住。'),
('责任与后续','工作簿“承接方案”提供额度/床位/人员/模块约束提示，“启用条件”列明阶段、岗位、证据记录。最终人员、设施、风险评估、分级及服务计划均须针对实际个体和现场核验；不得以本表替代个体评估或现场设计。')]
s.append([])
for i,(a,b) in enumerate(rows,4): s.cell(i,1,a); s.cell(i,2,b); s.row_dimensions[i].height=62 if i in (4,5) else 54
body(s,4,8,1,2)
for c in s['A'][3:8]: c.fill=PatternFill('solid',fgColor=teal); c.font=Font(name='Microsoft YaHei',bold=True,color=navy)

# evidence
s=wb['证据索引']; setup(s,{'A':20,'B':43,'C':28,'D':60,'E':54}); title(s,'证据索引','附件资料定位与本表采用边界；页码均为附件 PDF 顺序页。规划现状视为基期事实，不等同于当前现场核验。',5)
heads=['来源','附件/条款','页码','证据摘要','本次采用/需补证']
for j,h in enumerate(heads,1): s.cell(4,j,h)
header(s,4,5)
items=[
['规划基期','舟山市养老服务设施专项规划2021-2035.pdf，3.2.1新城片区表','PDF 11','福利中心150床/150入住/护理17/持证13；普济250/191/29/13；百叶308/277/42/31；广华447/402/72/28；性质、登记类型及产权并列。','规划统计日期/具体统计口径未在该表摘录中标明；作历史基期，不视为当前台账。广华产权栏“租赁”，普济亦租赁；须核验租约、床位核定及经营授权。持证人数单列，不得自动等同全部专职直接照护员。'],
['规划基期','同上，3.2.2普朱片区表','PDF 12','普陀山颐养院（普陀山镇居家养老服务中心）132床、入住4、护理2、持证2；普陀山敬老院12床、入住3、护理2、持证1。前者机构性质公建民营、登记类型企业、产权自有；后者公办事业自有。','颐养院入住率表列2.7%，4/132=3.03%；此处重算并提示差异，核实原台账。颐养院是题干列入的第5家，但非敬老院。'],
['规划/项目性质','舟山市养老服务设施专项规划2021-2035.pdf，正文表5-2、表5-3及普朱片区布局','PDF 12','规划期布局将福利中心三期列为新建100床、福利中心/百叶/广华等列为扩建或提升；普陀山敬老院及颐养院列扩建安排。该表为规划项目，不是建设验收/床位核定证明。','规划项目床位及建设安排不得计入现状床位或护理员。注意广华产权性质与现状统计表不同：现状统计列“租赁”，规划布局列“自有”；应核验权属/租赁及经营授权，不自行择一。项目进度、床位和人员需补证。'],
['人员配备','养老机构岗位设置及人员配备规范.pdf，MZ/T 187—2021 6.3、表1','PDF 5','直接护理员须为培训合格、专职直接照护；完全不能自理按1:3—1:5配备，使用下限1:3。6.2(c)：每200名老人（不足200按200）配1名社会工作者。','本表按题设全部完全不能自理、取1:3下限、每院独立向上取整。现状“护理人员数”暂按可投入人数仅为情景假设，需补证岗位、培训、专职与排班。'],
['护理分级','浙江养老机构护理分级与服务规范.pdf，DB33/T 2267—2020 4.2、4.3.5—4.3.7','PDF 3','分级使用BI、感知沟通、精神状态、定向社会参与、压疮等评估；BI≤40可对应特2；特3另有无法翻身、昏迷、大便失禁无法处理、高压疮风险；专需包括医学诊断痴呆且无攻击/特殊麻烦行为。','BI35通常提示特2条件；如触发特3或专需，以相应条款及全面评估确定，专需不是普通BI档次。护理服务分级≠MZ/T 187人员配置的自理/部分自理/完全不能自理分类。'],
['建筑居室','老年照料建筑标准.pdf，JGJ 450—2018 5.2.2—5.2.3','PDF 14—15','居室使用面积≥6㎡/床；单人间≥10㎡、双人间≥16㎡；护理型床位多床间不超过6床。室内需留轮椅回转空间、床边护理/急救空间。','四间5床房按每床6㎡为最低面积推算；四间6床房普通对照同理。每个房间仍须经平面、卫生间、净高、采光、通风、疏散及实际家具布置核验。'],
['建筑单元公共空间','同上 5.2.5—5.2.6','PDF 15','单元起居厅≥2㎡/床；护理型照料单元餐厅座位数≥服务床位数40%，每座使用面积≥4㎡；餐厅可与起居厅兼用时须同时满足两者。','题设要求起居厅和独立集中餐厅分别设置，按独立空间分别计算；座位数向上取整。'],
['模块床位上限','老年照料建筑标准.pdf，JGJ 450—2018 5.1.4','PDF 13','失智老年人照料单元应单独设置；每个照料单元设计床位数不宜大于20床。','按“不宜大于20床”推荐上限作本题模块约束；单元不能替代核定床位，不新增总核定床位。'],
['安全管理','养老机构服务安全基本规范.pdf，GB 38600—2019 5.1—5.4、6、7','PDF 5—7（标准正文页1—3）','入住前结合日常活动、精神状态、感知沟通、社会参与做服务安全风险评估；涵盖噎食/食品药品误食、压疮、烫伤、坠床、跌倒、其他伤害和自伤、走失、文娱活动意外；每年至少评估1次并保存记录，告知相关第三方；依结果划分风险等级。','本表不从规划信息推断个人危险行为；依个体评估制定对应措施、告知并留档。核查机构制度、人员培训、风险评估记录和处置记录。'],
['护理服务记录','浙江养老机构护理分级与服务规范.pdf，DB33/T 2267—2020 4.2、5章','PDF 3—7','入住后全面评估确定护理级别，按护理规范实施服务；需依据能力变化复评。','未获取个体信息，不对43人作最终护理级别判定；BI35是题干画像而非评估结论。']]
for row in items:s.append(row)
body(s,5,4+len(items),1,5)
for r in range(5,5+len(items)): s.row_dimensions[r].height=72
s.auto_filter.ref=f'A4:E{4+len(items)}'

# inputs / per facility
s=wb['口径与参数']; setup(s,{'A':30,'B':20,'C':78}); title(s,'口径与参数','蓝色输入可编辑；逐院计算引用此处。模型将比例作为严格下限，并以整数护理员向上取整。',3)
for j,h in enumerate(['参数','值','说明/来源'],1):s.cell(4,j,h)
header(s,4,3)
params=[['最多新增直接照护护理员',50,'题干比较假设；新增人数为机构合计额度。'],['完全不能自理比例分母',3,'MZ/T 187—2021 表1下限1:3；用床位数÷3向上取整。'],['模块居室数',4,'题干指定由四间护理居室组成。'],['推荐模块上限床位',20,'本表采用JGJ 450条款推荐上限作为比较约束，启用前复核扫描原文。'],['护理型多床间上限',6,'JGJ 450—2018 5.2.3(2)。'],['居室面积下限㎡/床',6,'JGJ 450—2018 5.2.2。'],['单元起居厅㎡/床',2,'JGJ 450—2018 5.2.5。'],['集中餐厅座位率',0.4,'护理型床位照料单元按服务床位数40%配置，JGJ 450—2018 5.2.6。'],['餐厅㎡/座',4,'JGJ 450—2018 5.2.6。'],['本批认知对象',23,'题干假设。'],['本批普通对象',20,'题干假设。']]
for row in params:s.append(row)
body(s,5,4+len(params),1,3)
for r in range(5,5+len(params)):
    s.cell(r,2).fill=PatternFill('solid',fgColor='DDEBF7')
    s.row_dimensions[r].height=34
s['B12'].number_format='0.00%'

s=wb['逐院测算']; setup(s,{'A':34,'B':11,'C':11,'D':13,'E':13,'F':13,'G':13,'H':13,'I':13,'J':14,'K':15,'L':14,'M':22}); title(s,'六院基期事实与存量护理员复算','事实列来自规划说明书2023年3月版；蓝色输入为规划基期摘录。情景假设：现有护理人员均暂按可用的专职直接照护护理员计；逐院计算且不跨院共享。',13)
heads=['机构','核定床位','基期入住','规划入住率%','复算入住率%','护理人员数（基期）','持证护理员数（基期）','规划机构性质/登记/产权','基期需护理员下限','需新增补足','院内余量（不跨院）','床位余量','核对/补证提示']
for j,h in enumerate(heads,1):s.cell(4,j,h)
header(s,4,len(heads))
fac=[
['舟山市社会福利中心',150,150,1.00,17,13,'公办/事业/自有','规划统计日期及现有人员直接照护岗位、培训、排班需核验。'],
['普济老人公寓',250,191,.764,29,13,'公建民营/企业/租赁','核对租赁授权、核定护理床位和持证/专职人员台账。'],
['舟山市百叶颐养院',308,277,.90,42,31,'民办/企业/自有','核对核定床位、住民台账、岗位与排班。'],
['定海区广华颐养院',447,402,.90,72,28,'民办/民非/租赁','规划表产权为租赁；核对产权/租赁和经营授权、核定床位。'],
['普陀山颐养院（普陀山镇居家养老服务中心）',132,4,.027,2,2,'公建民营/企业/自有','4/132=3.03%，与规划表列2.7%不符；核对原始台账及机构服务对象。'],
['普陀山敬老院',12,3,.25,2,1,'公办/事业/自有','床位数10以上，MZ/T 187范围适用；核对小型院护理排班。']]
for i,row in enumerate(fac,5):
    name,beds,occ,rate,staff,cert,prop,note=row
    vals=[name,beds,occ,rate,f'=C{i}/B{i}',staff,cert,prop,f'=ROUNDUP(C{i}/\'口径与参数\'!$B$6,0)',f'=MAX(0,I{i}-F{i})',f'=MAX(0,F{i}-I{i})',f'=B{i}-C{i}',note]
    for j,v in enumerate(vals,1):s.cell(i,j,v)
    s.cell(i,4).number_format='0.00%'; s.cell(i,5).number_format='0.00%'
    s.row_dimensions[i].height=48
tr=11
s.cell(tr,1,'合计/逐院约束');
for col in [2,3,6,7,9,10,11,12]:s.cell(tr,col,f'=SUM({get_column_letter(col)}5:{get_column_letter(col)}10)')
s.cell(tr,4,'=C11/B11');s.cell(tr,5,'=C11/B11');s.cell(tr,13,'逐院需补足合计181；规划护理人员数合计164。持证人数不能与直接照护人数重复相加。')
s.cell(13,1,'存量可行性');s.cell(13,2,'新增额度');s.cell(13,3,"='口径与参数'!B5");s.cell(13,4,'逐院需补');s.cell(13,5,'=J11');s.cell(13,6,'尚缺');s.cell(13,7,'=MAX(0,E13-C13)');s.cell(13,8,'判断');s.cell(13,9,'=IF(C13>=E13,"可补齐","不可行：50人不足")')
for c in s[11]+s[13]:c.fill=PatternFill('solid',fgColor=gold); c.font=Font(name='Microsoft YaHei',bold=True,color='7F6000')
body(s,5,13,1,13)
for r in [11,13]:
    for c in range(1,14):s.cell(r,c).fill=PatternFill('solid',fgColor=gold)
s['D11'].number_format=s['E11'].number_format='0.00%'
s.auto_filter.ref='A4:M10'

# module sheet
s=wb['模块比较']; setup(s,{'A':31,'B':19,'C':19,'D':67}); title(s,'认知模块与普通护理居室空间对照','四间房均按护理型居室计算；模块独立占用原院核定床位。按题设，起居厅与独立集中餐厅分开设置。面积为规范最低使用面积的算术推导。',4)
for j,h in enumerate(['项目','四室认知模块','普通护理对照','公式/适用说明'],1):s.cell(4,j,h)
header(s,4,4)
# formulas point to params
modrows=[
['居室数量',"='口径与参数'!B7","='口径与参数'!B7",'均为4间；参数可编辑。'],
['每室床位分配', '详见下方可编辑分房表','6, 6, 6, 6','认知模块分房输入可编辑；本方案默认每室5床。普通四室满配24床。每室≤护理型多床间6床。'],
['床位合计','=SUM(B18:B21)',"='口径与参数'!B7*'口径与参数'!B9",'认知模块合计不得超过20床推荐上限；普通对照每间按6床满配。'],
['居室面积下限（㎡）',"=B7*'口径与参数'!B10","=C7*'口径与参数'!B10",'最低6㎡/床。认知每室5床×6=30㎡；普通每室6床×6=36㎡。'],
['单室床位分配（床）','5床×4间','6床×4间','需按实际平面核对单间面积≥6㎡/床、无障碍与护理操作空间。'],
['单元起居厅面积下限（㎡）',"=B7*'口径与参数'!B11","=C7*'口径与参数'!B11",'≥2㎡/床；认知40㎡，普通48㎡。'],
['独立餐厅最低座位数',"=ROUNDUP(B7*'口径与参数'!B12,0)","=ROUNDUP(C7*'口径与参数'!B12,0)",'≥所服务床位数40%，人数取整向上；认知8席，普通10席。'],
['独立餐厅面积下限（㎡）',"=B11*'口径与参数'!B13","=C11*'口径与参数'!B13",'≥4㎡/座；认知32㎡，普通40㎡。'],
['新增核定床位',0,0,'模块与普通对照均占用原核定床位，不增加总核定床位。'],
['适用边界','需另核卫生间、护理站、走道、储藏、餐厨及消防疏散','同左','空间面积仅为列明规范分项最低数，不等同可直接施工的总建筑面积；现场测绘、功能流线、结构和审批另行核验。'],
['认知单元床位约束','=IF(OR(B7>\'口径与参数\'!B8,B7>20,MAX(B18:B21)>\'口径与参数\'!B9),"违反20床推荐上限或单间6床限制","约束通过")','普通居室床位约束','=IF(C7<=C5*\'口径与参数\'!B9,"约束通过","普通居室超6床/间")'],
['认知对象未安排',"=MAX(0,'口径与参数'!B14-B7)",'—','根据23名认知对象与模块床位差额计算；超出模块床位不得安排在单元外。']]
for row in modrows:s.append(row)
body(s,5,4+len(modrows),1,4)
for r in range(5,5+len(modrows)):s.row_dimensions[r].height=43
s.cell(17,1,'认知单元分房输入'); s.cell(17,2,'床位数');s.cell(17,3,'每室最低使用面积（㎡）');s.cell(17,4,'约束')
header(s,17,4)
for idx,r in enumerate(range(18,22),1):
    s.cell(r,1,f'认知居室{idx}');s.cell(r,2,5);s.cell(r,3,f"=B{r}*'口径与参数'!B10");s.cell(r,4,f"=IF(B{r}>'口径与参数'!B9,\"超单间床位上限\",\"OK\")")
    s.cell(r,2).fill=PatternFill('solid',fgColor='DDEBF7');s.row_dimensions[r].height=28
body(s,18,21,1,4)

# receiving plan
s=wb['承接方案']; setup(s,{'A':34,'B':12,'C':12,'D':12,'E':12,'F':14,'G':14,'H':14,'I':14,'J':14,'K':16,'L':22}); title(s,'承接方案：可行性约束先行','目标顺序：先最大化认知接收，再最大化总接收。因存量护理约束先行且50人额度不足以覆盖原住民护理员缺口，严格可行域为空，故本轮合规方案接收为0。',12)
heads=['机构','原住民','新增护理员（可编辑）','认知新增','普通新增','最终入住','护理需员下限','护理缺口/余量','床位约束','认知单元占用','院内状态','备注']
for j,h in enumerate(heads,1):s.cell(4,j,h)
header(s,4,12)
for i in range(5,11):
    src=i
    s.cell(i,1,f"='逐院测算'!A{src}");s.cell(i,2,f"='逐院测算'!C{src}");s.cell(i,3,0);s.cell(i,4,0);s.cell(i,5,0)
    s.cell(i,6,f'=B{i}+D{i}+E{i}')
    s.cell(i,7,f'=ROUNDUP(F{i}/\'口径与参数\'!$B$6,0)')
    s.cell(i,8,f'=C{i}+\'逐院测算\'!F{src}-G{i}')
    s.cell(i,9,f'=IF(F{i}<=\'逐院测算\'!B{src},"OK","超核定床位")')
    s.cell(i,10,f'=IF(D{i}<=\'模块比较\'!B7,"OK","超认知模块上限")')
    s.cell(i,11,f'=IF(H{i}<0,"护理员不足","可复核")')
    s.cell(i,12,'当前未接收；所有人员分配为0的严格方案。')
    s.row_dimensions[i].height=36
s.cell(11,1,'总计');
for col in [2,3,4,5,6,7,8]:s.cell(11,col,f'=SUM({get_column_letter(col)}5:{get_column_letter(col)}10)')
s.cell(11,9,'=IF(MAX(0,C11-\'口径与参数\'!B5)>0,"超新增额度","额度内")')
s.cell(11,10,'=IF(D11<=\'口径与参数\'!B8,"认知容量内","超认知上限")')
s.cell(11,11,'=IF(MIN(H5:H10)<0,"不可行","约束通过")')
s.cell(11,12,'全院原住民保障缺口必须先补齐。')
for c in range(1,13):s.cell(11,c).fill=PatternFill('solid',fgColor=gold);s.cell(11,c).font=Font(name='Microsoft YaHei',bold=True,color='7F6000')
# candidates and aggregate ceilings
section(s,13,'上界与约束核验',12)
checks=[
['批次上限',"='口径与参数'!B14",'认知对象上限',"='口径与参数'!B15",'普通对象上限',"='口径与参数'!B16",'本方案认知接收','=D11','总接收','=D11+E11','接收上限提示','=IF(C11<0,"新增护理员分配为负","见逐院存量约束")'],
['床位空余合计',"='逐院测算'!L11",'护理员新增总额','=C11','需补存量护理员',"='逐院测算'!J11",'存量补齐后余量','=MAX(0,\'口径与参数\'!B5-F15)','容量校验','=IF(\'口径与参数\'!B5<F15,"不可行：存量缺口高于额度","可继续评估新增对象")','理论新增上界','=MAX(0,MIN(B15,3*(\'逐院测算\'!F11+\'口径与参数\'!B5)-\'逐院测算\'!C11))']]
for ri,row in enumerate(checks,14):
    for ci,v in enumerate(row,1):s.cell(ri,ci,v)
body(s,5,15,1,12)
for r in range(14,16):
    for c in range(1,13):s.cell(r,c).fill=PatternFill('solid',fgColor=gray)
s['A17']='社会工作者需求';s['B17']='按MZ/T 187—2021每院每200名（不足200按200）1人：'
s['C17']="=SUM('逐院测算'!C5/200)" # replaced below
s['C17']='逐院计算见右侧明细；不得用全市合并抵销各院。'
for c in range(1,13):s.cell(17,c).fill=PatternFill('solid',fgColor=teal)
s.cell(18,1,'机构');s.cell(18,2,'基期住民');s.cell(18,3,'含接收后');s.cell(18,4,'社工需求');s.cell(18,5,'社工实际人数');s.cell(18,6,'新增缺口判断')
header(s,18,6)
for i in range(19,25):
    r=i-14
    s.cell(i,1,f"='逐院测算'!A{r}");s.cell(i,2,f"='逐院测算'!C{r}");s.cell(i,3,f'=F{r}');s.cell(i,4,f'=ROUNDUP(C{i}/200,0)');s.cell(i,5,'待核');s.cell(i,6,'實有人数/资格待补证')
body(s,19,24,1,6)
s['A25']='合计';s['B25']='=SUM(B19:B24)';s['C25']='=SUM(C19:C24)';s['D25']='=SUM(D19:D24)';s['E25']='—';s['F25']='基期需求9人；实际配置未知，缺口不可判断。'
for c in range(1,7):s.cell(25,c).fill=PatternFill('solid',fgColor=gold)

# conditions
s=wb['启用条件']; setup(s,{'A':16,'B':26,'C':34,'D':65,'E':55}); title(s,'转入实际收住的证据、动作与检查记录','按阶段设置闭环；本次画像仅用于比较，不替代逐人的服务能力评估、风险判断或服务计划。',5)
for j,h in enumerate(['阶段','责任岗位','动作/证据要求','可检查记录','启用判据'],1):s.cell(4,j,h)
header(s,4,5)
steps=[
['收住前：机构与床位','机构负责人、护理部/护理站、床位管理、资产/法务','核对机构有效登记、运营授权、房屋产权或租赁期限、核定床位清单；确认20张护理床可由模块独立占用且不超院核定数，不把规划新建/扩建计划计入现状。','登记/备案文件、租赁合同及授权、核定床位证明、床位台账、项目竣工/验收材料、现场测绘平面图。','床位、场地、权属、用途与运营许可一致，建设/消防/卫生相关手续满足要求。'],
['收住前：空间核验','建设/后勤负责人、护理部、消防安全责任人','现场核实四间居室每室≤6床；本模块按5床/室、居室使用面积≥30㎡/室；起居厅≥40㎡；独立餐厅≥8席且≥32㎡。另核无障碍、轮椅回转、床边照护空间、卫生间/洗浴、采光通风、疏散及单元边界。','带尺寸竣工图/现场测量记录、房间家具布置图、消防疏散核查、设施设备清单、问题整改闭环。','所需独立空间真实可用；不存在将同一面积重复计入起居厅和独立餐厅的情形。'],
['收住前：人员与排班','院长/人事、护理部、培训负责人','先逐院满足原住民按完全不能自理1:3下限的护理员人数，再核验新入住后需求；护理员须培训合格、专职直接照护，健康证明有效；评估夜班、休假和岗位覆盖。','劳动/岗位名册、培训合格证、健康证明、排班表、岗位职责、护理员与住民能力结构测算。','新增人数不超过批次总额；各院需求均满足，护理员不跨院抵扣。'],
['入住前：对象安全风险','评估人员（护理/医护）、安全管理责任人、家属/监护人参与','按GB 38600—2019 5.1—5.4对每位对象开展入住前风险评估，至少覆盖噎食/食品药品误食、压疮、烫伤、坠床、跌倒、其他伤害/自伤、走失及文娱活动意外；结合环境、健康和日常活动划分风险等级。按评估结果制定与对象一一对应的措施并告知相关第三方。','个体入住前风险评估表、风险等级、风险告知/知情沟通、对象对应的防范措施、应急联系人及处置流程；依GB 38600至少年度评估并保存记录。','风险与措施对应、责任岗位明确；题设无攻击/特殊麻烦行为不替代现场个体筛查。'],
['入住时：全面能力评估','具备相应专业背景并经培训的评估人员；护理部复核','按 DB33/T 2267—2020 评估BI、自理能力、精神状态、感知与沟通、定向和社会参与、压疮风险及疾病状况，结合病历和医嘱决定护理级别与服务安排。','入住评估表、BI表及其他量表、病历/医嘱核验、护理级别确认、家属沟通记录。','BI35支持特2判定条件但须结合其他指标；符合专需或特3条件分别判定，禁止仅凭类别/BI机械定级。'],
['入住后：服务与记录','责任护理员、护理组长、护理部/护士、医师（按职责）','按个人护理计划落实照护；记录服务执行、异常、拒绝服务、风险事件、交接班和医嘱；认知障碍对象采取个体化、尊严与安全兼顾的沟通及环境措施。','护理计划、护理服务记录、交接班、异常事件/处置、医嘱执行、家属沟通记录。','记录可追溯到人、时间、措施及结果；异常及时升级处置。'],
['动态复评','护理部/评估人员，必要时医师、家属参与','能力、健康、风险或服务需求变化时复评并调整级别及计划；按机构/标准制度定期复评，风险事件后即时复评。','复评量表、护理级别变更、计划修订、告知记录、整改和跟踪记录。','结论、措施和人员配置同步更新；审计可追踪变化原因及责任人。']]
for row in steps:s.append(row)
body(s,5,4+len(steps),1,5)
for r in range(5,5+len(steps)): s.row_dimensions[r].height=82

# formatting all and formulas
for sh in wb.worksheets:
    sh.sheet_properties.pageSetUpPr.fitToPage=True
    sh.print_title_rows='1:4'
    for row in sh.iter_rows():
        for c in row:
            if c.data_type=='f': c.font=Font(name='Microsoft YaHei',size=10,color='008000')
    sh.sheet_view.zoomScale=85
# number input formatting and validations
ws=wb['承接方案']
for r in range(5,11):
    for col in (3,4,5): ws.cell(r,col).fill=PatternFill('solid',fgColor='DDEBF7')
    for col in (3,4,5): ws.cell(r,col).number_format='0'
dv=DataValidation(type='whole',operator='greaterThanOrEqual',formula1='0',allow_blank=False);dv.error='请输入非负整数。';dv.errorTitle='人数须为整数';ws.add_data_validation(dv);dv.add('C5:E10')
ws.conditional_formatting.add('C11',CellIsRule(operator='greaterThan',formula=["'口径与参数'!B5"],fill=PatternFill('solid',fgColor=red)))
ws.conditional_formatting.add('H5:H10',CellIsRule(operator='lessThan',formula=['0'],fill=PatternFill('solid',fgColor=red)))
# Excel calc mode
try: wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode='auto'
except Exception: pass
wb.save(out)
# check workbook structure and formula references exist
w=load_workbook(out, data_only=False)
assert w.sheetnames==['会议结论','证据索引','逐院测算','模块比较','承接方案','启用条件','口径与参数']
assert w['逐院测算']['J11'].value.startswith('=SUM')
assert w['模块比较']['B7'].value.startswith('=')
print(out)
print('req:',sum((n+2)//3 for n in [150,191,277,402,4,3]),'staff:',sum([17,29,42,72,2,2]),'local deficits:',sum(max(0,(n+2)//3-st) for n,st in zip([150,191,277,402,4,3],[17,29,42,72,2,2])))
