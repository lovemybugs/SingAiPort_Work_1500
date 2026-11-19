from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.comments import Comment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.properties import CalcProperties
from pathlib import Path
p=Path('/tmp/care_exam_b0a8317b57b2/答卷/舟山六院分阶段护理承接与认知单元配置.xlsx')
wb=Workbook(); wb.remove(wb.active)
navy='17365D'; blue='D9EAF7'; pale='E2F0D9'; orange='FCE4D6'; gray='F2F2F2'; white='FFFFFF'; gold='FFF2CC'
thin=Side(style='thin',color='B4C6E7')
def setup(ws,widths=None,freeze='A2'):
    ws.freeze_panes=freeze; ws.sheet_view.showGridLines=False
    if widths:
        for col,w in widths.items(): ws.column_dimensions[col].width=w
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.sheet_properties.outlinePr.summaryBelow=True

def title(ws,text,lastcol):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=lastcol)
    c=ws.cell(1,1,text); c.font=Font(name='宋体',size=15,bold=True,color=white); c.fill=PatternFill('solid',fgColor=navy); c.alignment=Alignment(vertical='center'); ws.row_dimensions[1].height=30

def header(ws,row,cols):
    for j,v in enumerate(cols,1):
        c=ws.cell(row,j,v); c.font=Font(bold=True,color=white); c.fill=PatternFill('solid',fgColor=navy); c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); c.border=Border(bottom=thin)
    ws.row_dimensions[row].height=32

def body(ws,minr,maxr,minc,maxc):
    for row in ws.iter_rows(min_row=minr,max_row=maxr,min_col=minc,max_col=maxc):
        for c in row:
            c.font=Font(name='宋体',size=10,color='000000' if c.data_type!='f' else '0000FF')
            c.alignment=Alignment(vertical='top',wrap_text=True)
            c.border=Border(bottom=thin)
            if c.row%2==0: c.fill=PatternFill('solid',fgColor='F7FAFC')

def note(ws,row,text,lastcol):
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=lastcol); c=ws.cell(row,1,text); c.alignment=Alignment(wrap_text=True,vertical='top'); c.font=Font(name='宋体',size=10,color='404040'); c.fill=PatternFill('solid',fgColor=gold); ws.row_dimensions[row].height=40

# 01 meeting conclusions
ws=wb.create_sheet('会议结论'); setup(ws,{'A':22,'B':28,'C':28,'D':28,'E':28,'F':30},'A3'); title(ws,'舟山六院分阶段护理承接与认知单元空间配置｜会议结论',6)
ws.append(['']); header(ws,3,['议题','第Ⅰ阶段甲｜原空间','第Ⅰ阶段乙｜原空间','第Ⅱ阶段乙｜原空间','第Ⅲ阶段乙｜追加空间','结论与依据'])
rows=[
['可接本批人数','38：认知20 + 普通18','38：认知21 + 普通17','42：认知22 + 普通20','43：认知23 + 普通20','先尽量多接认知，再最大化总人数；甲、乙第Ⅰ阶段互斥，乙为连续路线。'],
['认知单元地点','普陀山颐养院（132床）','普陀山颐养院（132床）','普陀山颐养院（132床）','普陀山颐养院（132床）','选择院有核定床余量；普陀山敬老院仅12床，不能承载本题多床认知模块。'],
['护理员增员（累计）','49','49','50','50','原住民按各院1:5先保障需46名新增护理员；阶段额度剩余分别3/4名投入模块院。'],
['认知单元上限','20床，1个单元','22床，2个单元','22床，2个单元','23床，2个单元','标准推荐单元规模≤20床；乙分为12+10、追加后12+11，分别取整餐位。'],
['人员上界（含全部原住民）','1,065人','1,065人','1,070人','1,070人','全院原住民1,027人；49人额度时床位/护理人员上界外部接收38人，50人额度时43人。'],
['本阶段未接对象','3名认知、2名普通','2名认知、3名普通','1名认知','0','阶段I总量38受护理员+床位限制；阶段II空间餐位使认知人数限22；阶段III三项追加空间同步解除最后1名认知容量。'],
['可部署判断','可部署，目标最优','可部署，目标最优','可部署，目标最优','可部署，目标最优','新增护理员分配按院固定；所有既有居民与已接收者保留，不跨院共享。'],
['社会工作者需求','按最终入住逐院测算：见配置表','按最终入住逐院测算：见配置表','需求9名（阶段II）','需求9名（阶段III）','MZ/T 187—2021：每院每200人（不足200按200）1名；此额度另核，不抵护理员缺口。'],
['忽略类别/认知空间的总量上界','=MIN(43,1299-1027,49*5-(1027-164*5))','=MIN(43,1299-1027,49*5-(1027-164*5))','=MIN(43,1299-1027,50*5-(1027-164*5))','=MIN(43,1299-1027,50*5-(1027-164*5))','现有员容量缺口=1,027−164×5=207人；49/50名新增员分别增加245/250人容量，净上界38/43；可用核定床余272张，不构成上界。'],
]
for r in rows: ws.append(r)
body(ws,4,12,1,6);
for rr in range(4,13): ws.row_dimensions[rr].height=44
note(ws,13,'决策建议：采用乙连续路线。第Ⅰ阶段在普陀山颐养院设置两单元，先收21名认知对象；第Ⅱ阶段增配1名护理员并沿用空间包，达到22名认知+20名普通；第Ⅲ阶段不再增员，追加居室6㎡、单元起居厅2㎡、独立餐厅4㎡，接收最后1名认知对象。启用前须完成床位核定、面积实测、施工与消防/无障碍/岗位证据核验。',6); body(ws,13,13,1,6)

# 02 baseline
ws=wb.create_sheet('逐院基期与人员'); setup(ws,{'A':8,'B':34,'C':12,'D':12,'E':12,'F':12,'G':12,'H':14,'I':14,'J':12,'K':14,'L':14,'M':18,'N':30},'A4'); title(ws,'逐院底表｜舟山规划2023年3月版现状基期',14)
note(ws,2,'蓝字为可编辑基期输入；入住率、保留原住民需求、先补缺口和余床均保留公式。题设暂将“护理人员数”视为合格专职直接护理员；持证人数单独列示，不代表其必然等于直接照护排班。',14)
header(ws,3,['序号','机构','核定床位','入住人数','规划披露入住率','复算入住率','护理人员','持证护理员','完全不能自理需求员（ceil入住/5）','先补护理员=max(需求-现员,0)','补足原住民缺口后可承接余量（人）','未入住核定床位','规划权属/阶段审查','可计资源与待补证'])
fac=[
('舟山市社会福利中心（新城片区）',150,150,100,17,13,'自有；中期扩建，规划150床，建设内容提升护理/认知床比例。','核验项目边界、验收与床位许可；新旧床位不得重复计。'),
('普济老人公寓',250,191,76.4,29,13,'租赁；近期现状保留，规划250床。','核验租赁期限、产权人同意改造、床位许可及运营授权。'),
('舟山市百叶颐养院',308,277,90,42,31,'自有；近期扩建，规划308床，建设内容提升护理/认知床比例。','扩建项目验收、消防/备案、床位许可与现状是否已实施需补证。'),
('定海区广华颐养院',447,402,90,72,28,'现状表记租赁；规划表记自有；近期扩建，规划447床。','权属冲突须以不动产登记、租赁/运营合同、改造授权核实；扩建许可验收及床位证需补。'),
('普陀山颐养院（普陀山镇居家养老服务中心）',132,4,2.7,2,2,'自有；中期扩建，规划132床，提升护理床比例。','核验兼具居家养老中心功能的登记/许可范围、现状床位使用及单元改造审批。'),
('普陀山敬老院',12,3,25,2,1,'自有；中期扩建，规划12床，提升护理床比例。','仅12张现状核定床，不可承担22床模块；改造后床位仍按12计，核对敬老院事业编制/岗位。')]
for i,(name,beds,occ,rate,staff,cert,project,evidence) in enumerate(fac,4):
    vals=[i-3,name,beds,occ,rate,f'=D{i}/C{i}',staff,cert,f'=ROUNDUP(D{i}/\'控制与說明\'!$B$3,0)',f'=MAX(I{i}-G{i},0)',f'=MAX((G{i}+J{i})*\'控制与說明\'!$B$3-D{i},0)',f'=C{i}-D{i}',project,evidence]
    for j,v in enumerate(vals,1): ws.cell(i,j,v)
body(ws,4,9,1,14)
for rr in range(4,10): ws.row_dimensions[rr].height=54
for r in range(4,10):
    for c in [3,4,5,7,8]: ws.cell(r,c).font=Font(color='0070C0',name='宋体',size=10)
    ws.cell(r,6).number_format='0.00%'
    ws.cell(r,5).number_format='0.00%'
# sums
ws.cell(10,2,'合计');
for c in [3,4,7,8,9,10,11,12]: ws.cell(10,c,f'=SUM({get_column_letter(c)}4:{get_column_letter(c)}9)')
ws.cell(10,6,'=D10/C10'); ws.cell(10,5,'—'); body(ws,10,10,1,14)
note(ws,12,'汇总校核：核定床位1,299；入住1,027；复算入住率79.06%；护理人员164；持证护理员88。原住民逐院1:5护理员需求合计208，逐院先补人数合计46。超额现有护理员不可跨院抵扣缺口。普陀山颐养院规划披露入住率2.7%，按4/132复算为3.03%，须核对统计口径/人数时点。',14)

# control sheet before formulas link
ws=wb.create_sheet('控制与說明'); setup(ws,{'A':36,'B':18,'C':65},'A3'); title(ws,'可编辑情景控制与约束口径',3); header(ws,2,['输入/口径','值','说明'])
controls=[('最大服务人数/护理员',5,'题设统一按1:5；按完整不能自理口径。'),('第Ⅰ阶段护理员增员总额',49,'累计新增，不含社会工作者。'),('第Ⅱ/Ⅲ阶段护理员累计额',50,'乙连续路线累计新增。'),('原空间居室面积额度㎡',132,'四间房合计，单独控制。'),('原空间单元起居厅面积额度㎡',44,'独立单元分别合计，单独控制。'),('原空间独立集中餐厅面积额度㎡',36,'单元餐位分别取整，单独控制。'),('追加居室面积㎡',6,'第Ⅲ阶段追加，只能用于居室。'),('追加起居厅面积㎡',2,'第Ⅲ阶段追加，只能用于单元起居厅。'),('追加独立餐厅面积㎡',4,'第Ⅲ阶段追加，只能用于餐厅。'),('单元推荐规模上限床',20,'JGJ 450—2018：失智老年人照料单元设计床位数不宜大于20；作为本题约束。'),('居室使用面积㎡/床',6,'JGJ 450—2018 5.2.2。'),('照料单元起居厅㎡/床',2,'JGJ 450—2018 5.2.5。'),('护理型床位餐位比例',0.4,'JGJ 450—2018 5.2.6，按每个单元向上取整。'),('每餐位面积㎡',4,'JGJ 450—2018 5.2.6，护理床位餐厅。'),('本批认知申请者',23,'逐批申请者画像输入。'),('本批普通申请者',20,'逐批申请者画像输入。'),('社会工作者服务规模/人',200,'MZ/T 187—2021 6.2 c；不足200按200计。')]
for i,row in enumerate(controls,3):
    for j,v in enumerate(row,1): ws.cell(i,j,v)
body(ws,3,19,1,3)
for r in range(3,20): ws.cell(r,2).font=Font(color='0070C0')
note(ws,21,'可编辑性说明：基期和控制表蓝字输入后，逐院人员需求、入住率、面积/房间合规、餐位取整、分阶段逐院人员/床位与约束告警将自动重算。分配方案本身是构造解；若修改基础数据导致告警，需重新安排院址/房间/增员分配。工作簿不含宏或自动优化器。',3)
# maps cells B3..B19 references
# control sheet occupies index values above

# space comparisons
ws=wb.create_sheet('空间设计比较'); setup(ws,{'A':10,'B':14,'C':18,'D':18,'E':18,'F':18,'G':18,'H':17,'I':17,'J':17,'K':21,'L':30},'A4'); title(ws,'认知单元空间设计｜逐室面积与分类上界',12)
note(ws,2,'每个房间按每床≥6㎡，且单人间≥10㎡、双人间≥16㎡；本构造均为双人或多床房。独立单元分别核床数≤20、起居厅≥2㎡/床；护理床位集中餐厅餐位数≥40%，每单元向上取整，≥4㎡/餐位。',12)
header(ws,3,['设计','单元','房间','床数','房间使用面积㎡','按6㎡/床下限㎡','单元床数','单元起居厅㎡','最低餐位（ceil40%）','餐厅面积㎡','说明','本设计逐项汇总/结论'])
roomrows=[
('甲原空间','甲单元','1（双人）',2,16),('甲原空间','甲单元','2',6,36),('甲原空间','甲单元','3',6,36),('甲原空间','甲单元','4',6,36),
('乙原空间','乙单元1','1',6,36),('乙原空间','乙单元1','2',6,36),('乙原空间','乙单元2','3',4,24),('乙原空间','乙单元2','4',6,36),
('乙追加空间','乙单元1','1',6,36),('乙追加空间','乙单元1','2',6,36),('乙追加空间','乙单元2','3',5,30),('乙追加空间','乙单元2','4',6,36)]
for i,(design,unit,room,beds,area) in enumerate(roomrows,4):
    r=[design,unit,room,beds,f'=MAX(D{i}*\'控制与說明\'!$B$13,16)',f'=D{i}*\'控制与說明\'!$B$13',None,None,None,None,'房间实际最低面积按6㎡/床且双人及以上居室单间≥16㎡。',None]
    for j,v in enumerate(r,1): ws.cell(i,j,v)
body(ws,4,15,1,12)
# totals block
header(ws,17,['设计','总床位','居室㎡合计','单元1床位','单元2床位','起居㎡合计','餐位合计','餐厅㎡合计','空间额度居室㎡','空间额度起居㎡','空间额度餐厅㎡','检查'])
for r,design,rr1,rr2,cap_room,cap_liv,cap_din in [(18,'甲原空间',4,7,'原','原','原'),(19,'乙原空间',8,11,'原','原','原'),(20,'乙追加空间',12,15,'追加','追加','追加')]:
    ws.cell(r,1,design)
    ws.cell(r,2,f'=SUMIF($A$4:$A$15,A{r},$D$4:$D$15)')
    ws.cell(r,3,f'=SUMIF($A$4:$A$15,A{r},$E$4:$E$15)')
    # beds by unit based exact row positions
    if r==18: unit1='=B18'; unit2='=0'
    elif r==19: unit1='=SUM(D8:D9)'; unit2='=SUM(D10:D11)'
    else: unit1='=SUM(D12:D13)'; unit2='=SUM(D14:D15)'
    ws.cell(r,4,unit1); ws.cell(r,5,unit2)
    ws.cell(r,6,f'=B{r}*\'控制与說明\'!$B$14')
    ws.cell(r,7,f'=ROUNDUP(D{r}*\'控制与說明\'!$B$15,0)+ROUNDUP(E{r}*\'控制与說明\'!$B$15,0)')
    ws.cell(r,8,f'=G{r}*\'控制与說明\'!$B$16')
    ws.cell(r,9,"='控制与說明'!$B$6" if r<20 else "='控制与說明'!$B$6+'控制与說明'!$B$9")
    ws.cell(r,10,"='控制与說明'!$B$7" if r<20 else "='控制与說明'!$B$7+'控制与說明'!$B$10")
    ws.cell(r,11,"='控制与說明'!$B$8" if r<20 else "='控制与說明'!$B$8+'控制与說明'!$B$11")
    ws.cell(r,12,f'=IF(AND(C{r}<=I{r},F{r}<=J{r},H{r}<=K{r},D{r}<=\'控制与說明\'!$B$12,E{r}<=\'控制与說明\'!$B$12,COUNTIFS($A$4:$A$15,A{r},$D$4:$D$15,">6")=0),"空间可行","超限")')
body(ws,18,20,1,12)
for rr in range(18,21): ws.row_dimensions[rr].height=30
# design results formulas for individual rows informative
for i in range(4,16):
    # underlying unit aggregate lookup formula based on design+unit
    ws.cell(i,7,f'=SUMIFS($D$4:$D$15,$A$4:$A$15,A{i},$B$4:$B$15,B{i})')
    ws.cell(i,8,f'=G{i}*\'控制与說明\'!$B$14')
    ws.cell(i,9,f'=ROUNDUP(G{i}*\'控制与說明\'!$B$15,0)')
    ws.cell(i,10,f'=I{i}*\'控制与說明\'!$B$16')
# target and omit tests
header(ws,22,['第Ⅲ阶段追加缺项测试','所需资源（23床）','仅原包额度','结论','依据','','','','','','',''])
missing=[('居室面积','138㎡','132㎡','不可达','23×6㎡最低已需138㎡，四房取值亦138㎡。'),('单元起居厅','46㎡','44㎡','不可达','两单元12+11床，分别24㎡+22㎡。'),('独立餐厅','10个餐位 / 40㎡','9餐位 / 36㎡','不可达','两单元分别ceil(12×40%)=5、ceil(11×40%)=5，共10餐位。')]
for r,row in enumerate(missing,23):
    for j,v in enumerate(row,1): ws.cell(r,j,v)
body(ws,23,25,1,5); note(ws,27,'房间分配说明：甲为2+6+6+6=20床，一个独立单元；乙原包为(6+6)=12床、(4+6)=10床，两单元共22床；追加后为12+11=23床。乙原包刚好用满居室132㎡、起居厅44㎡、餐厅36㎡。追加包三项分别必要，任何一项缺失都不能达到23床。',12)

# phase allocations
ws=wb.create_sheet('分阶段配置与约束'); setup(ws,{'A':10,'B':34,'C':12,'D':12,'E':12,'F':12,'G':14,'H':14,'I':14,'J':14,'K':14,'L':14,'M':14,'N':14,'O':18,'P':20,'Q':20,'R':24},'A4'); title(ws,'逐阶段衔接｜按院人员、接收人数、床位与服务比例',18)
note(ws,2,'逐院蓝字为人员/接收构造输入。模块路线固定在普陀山颐养院。新增护理员是累计新增人数；入住数=规划基期原住民+累计接收。连续阶段不得减少累计新增人员/既接收人数。检查列自动提示护理员、床位、1:5、人数类别/模块约束。',18)
header(ws,3,['阶段','机构','原入住','原护理员','新增护理员累计','本阶段新增护理员','累计认知接收','累计普通接收','本阶段认知','本阶段普通','最终入住','最终护理员','护理员需求ceil(入住/5)','余床','本阶段接收合计','社会工作者需求','护理员/床比','约束检查'])
stages=['Ⅰ甲','Ⅰ乙','Ⅱ乙','Ⅲ乙']
plan={
'Ⅰ甲':[(13,0,0,0),(10,0,4,0),(14,0,3,0),(9,0,3,0),(3,20,1,20),(0,0,7,0)],
'Ⅰ乙':[(13,0,0,0),(10,0,4,0),(14,0,3,0),(9,0,3,0),(3,21,0,21),(0,0,7,0)],
'Ⅱ乙':[(13,0,0,0),(10,0,4,0),(14,0,3,0),(9,0,3,0),(4,22,3,1),(0,0,7,0)],
'Ⅲ乙':[(13,0,0,0),(10,0,4,0),(14,0,3,0),(9,0,3,0),(4,23,3,1),(0,0,7,0)]}
for idx,s in enumerate(stages):
    for j,(name,beds,occ,rate,staff,cert,project,evid) in enumerate(fac):
        r=4+idx*6+j
        ws.cell(r,1,s); ws.cell(r,2,name); ws.cell(r,3,occ); ws.cell(r,4,staff)
        add,cog,normal,phasecog=plan[s][j]
        # cumulative vs phase change
        if s=='Ⅰ甲' or s=='Ⅰ乙': phase_new=add
        elif s=='Ⅱ乙': phase_new=add - plan['Ⅰ乙'][j][0]
        else: phase_new=0
        ws.cell(r,5,add); ws.cell(r,6,phase_new)
        ws.cell(r,7,cog); ws.cell(r,8,normal)
        if s=='Ⅰ甲' or s=='Ⅰ乙': ws.cell(r,9,cog); ws.cell(r,10,normal)
        else:
            prev='Ⅰ乙' if s=='Ⅱ乙' else 'Ⅱ乙'; prow=4+stages.index(prev)*6+j
            ws.cell(r,9,f'=G{r}-G{prow}'); ws.cell(r,10,f'=H{r}-H{prow}')
        ws.cell(r,11,f'=C{r}+G{r}+H{r}')
        ws.cell(r,12,f'=D{r}+E{r}')
        ws.cell(r,13,f'=ROUNDUP(K{r}/\'控制与說明\'!$B$3,0)')
        ws.cell(r,14,f"='逐院基期与人员'!C{4+j}-K{r}")
        ws.cell(r,15,f'=I{r}+J{r}')
        ws.cell(r,16,f'=ROUNDUP(K{r}/\'控制与說明\'!$B$19,0)')
        ws.cell(r,17,f'=K{r}/L{r}')
        # formula check individual staff ratio, bed, cumulative monotonic refs and broad class totals, location cap
        capref = {'Ⅰ甲':49,'Ⅰ乙':49,'Ⅱ乙':50,'Ⅲ乙':50}[s]
        modulecheck = f'IF(B{r}="普陀山颐养院（普陀山镇居家养老服务中心）",IF(G{r}<={20 if s=="Ⅰ甲" else 21 if s=="Ⅰ乙" else 22 if s=="Ⅱ乙" else 23},"模块OK","模块超限"),"普通床位")'
        prevcheck='TRUE'
        if s=='Ⅱ乙': prevcheck=f'AND(E{r}>=E{4+stages.index("Ⅰ乙")*6+j},G{r}>=G{4+stages.index("Ⅰ乙")*6+j},H{r}>=H{4+stages.index("Ⅰ乙")*6+j})'
        if s=='Ⅲ乙': prevcheck=f'AND(E{r}>=E{4+stages.index("Ⅱ乙")*6+j},G{r}>=G{4+stages.index("Ⅱ乙")*6+j},H{r}>=H{4+stages.index("Ⅱ乙")*6+j})'
        ws.cell(r,18,f'=IF(AND(K{r}<=\'逐院基期与人员\'!C{4+j},L{r}>=M{r},E{r}<=\'控制与說明\'!$B${4 if s.startswith("Ⅰ") else 5}, {prevcheck}),"通过","超限/连续性错误")')
body(ws,4,27,1,18)
for rr in range(4,28): ws.row_dimensions[rr].height=28
for r in range(4,28):
    for c in [3,4,5,7,8,9,10]: ws.cell(r,c).font=Font(color='0070C0')
    ws.cell(r,17).number_format='0.00'
    ws.cell(r,18).alignment=Alignment(wrap_text=True,vertical='top')
# totals per stage
header(ws,29,['阶段','原住民','累计认知','累计普通','总接收','最终入住','新增护理员累计','新增额度','额度余量','认知空间上限','社工需求合计','总约束状态','','','','','',''])
for i,s in enumerate(stages):
    r=30+i; start=4+i*6; end=start+5
    ws.cell(r,1,s); ws.cell(r,2,'=SUM(C{}:C{})'.format(start,end)); ws.cell(r,3,f'=SUM(G{start}:G{end})'); ws.cell(r,4,f'=SUM(H{start}:H{end})'); ws.cell(r,5,f'=C{r}+D{r}'); ws.cell(r,6,f'=SUM(K{start}:K{end})'); ws.cell(r,7,f'=SUM(E{start}:E{end})'); ws.cell(r,8,f"='控制与說明'!$B${4 if s.startswith('Ⅰ') else 5}"); ws.cell(r,9,f'=H{r}-G{r}'); ws.cell(r,10,20 if s=='Ⅰ甲' else 21 if s=='Ⅰ乙' else 22 if s=='Ⅱ乙' else 23); ws.cell(r,11,f'=SUM(P{start}:P{end})'); ws.cell(r,12,f'=IF(AND(E{r}<=\'控制与說明\'!$B$17+\'控制与說明\'!$B$18,G{r}<=H{r},C{r}<=23,D{r}<=20),"汇总通过","汇总超限")')
body(ws,30,33,1,12)
note(ws,35,'约束解释：原住民护理员需求逐院向上取整为30/39/56/81/1/1人，新增缺口13/10/14/9/0/0共46人。Ⅰ阶段各院累计增员13/10/14/9/3/0，模块院为普陀山颐养院，5名员服务原4人+最多21人；Ⅱ/Ⅲ阶段累计增员13/10/14/9/4/0，6名员服务原4人+23认知+3普通=30人。普通接收配置：普济4、百叶3、广华3、颐养3（阶段II/III）、敬老院7；普通床位与认知单元分开。',18)

# evidence and launch
ws=wb.create_sheet('证据索引与启用条件'); setup(ws,{'A':22,'B':35,'C':48,'D':42,'E':42},'A3'); title(ws,'证据索引｜规划核对、标准口径与启用责任',5); header(ws,2,['主题/环节','责任人','应核验证据或动作','可检查记录','依据/说明'])
items=[
('基期规划表','方案牵头人/六院运营方','舟山市养老服务设施专项规划（2021—2035年，2023年3月版本）3.2.1新城、3.2.2普朱；附表1机构现状；核对六院床位、入住、护理人员、持证员、性质/登记/权属。','底表逐项复核签字；差异清单；入住率=人数/床位复算。','现状数据：规划说明书PDF顺序约11–13；附表1 PDF顺序约54–55。'),
('规划项目变化与权属','建设单位/资产权利人/民政审批方','规划表5-2、5-3、5-5核项目阶段：社福中心中期扩建150床；普济近期保留250床；百叶近期扩建308床；广华近期扩建447床；颐养院中期扩建132床；敬老院中期扩建12床。规划床数与现状核定数相同，不能视作已新增床。','不动产登记、租赁合同/授权、项目立项/施工/竣工验收、消防/备案、养老机构许可与核定床位证明。','广华：现状附表权属“租赁”，规划表5-3记“自有”，权属冲突须核实。'),
('面积/床位现场核验','建设单位/设计单位/院方安全负责人','普陀山颐养院四间护理居室净使用面积、门宽/走道/轮椅回转、卫生间、床间距、起居厅和独立餐厅面积实测；核定床位及认知单元20床推荐规模上限。','带尺寸竣工图/实测图，房间逐间面积记录，床位/餐位清单，现场照片，消防/无障碍/疏散验收与启用批准。','JGJ 450—2018 5.1.4、5.2.2–5.2.6；所有必要用房、设备设施另行核查，不在三项包虚拟扣补。'),
('岗位与排班证据','院长/护理部/人事','实际护理员劳动关系、培训合格、健康证明、排班与休息替班，区分直接护理员工与管理/后勤；逐院至少覆盖模拟护理员工数。','名册、证书/培训记录、健康证明、劳动合同、月班表、岗位说明书、签到/考勤、替班表。','题设暂按规划“护理人员数”全部合格专职直接照护；上线须用实际直接照护名单核验，持证数不等于全员。'),
('入住前安全风险评估','医护/护理/社工/老人及监护人','逐人风险评估噎食、误食、压疮、烫伤、坠床、跌倒、走失、他伤/自伤、文娱意外；痴呆认知对象补充定向、夜间活动、沟通/触发因素、药物/疾病、可用支持。','入住安全评估表、医学资料核对、个案照护计划、风险告知/同意、药物核对与应急联系卡。','DB33/T 2267—2020 5.1.9；GB 38600—2019（安全基本规范，随附扫描版）。按个体评估决定实际是否收住。'),
('风险控制措施','护理部/医护/社工/后勤','依个体风险落实防噎食饮食/喂养观察，压疮翻身与皮肤检查，跌倒/坠床环境和陪护，走失识别/交接与院区巡查，药物双核对，热水/电器管理，文娱活动看护；制定突发事件预案并培训演练。','个体照护计划、风险防控措施清单、巡查表、翻身/皮肤/进食/用药记录、交接班记录、应急演练签到和整改闭环。','DB33/T 2267—2020 5.1.10–5.1.13；尊重个体尊严、知情沟通，不以空间配置替代照护措施。'),
('入住后全面评估与护理分级','经培训的评估组（医/护/康复/养老/社工）','入住后全面评估BI、精神状态、感知沟通、时间空间/人物定向与社会参与、Braden压疮等；复核病情、照护难易和专需护理条件。','评估量表、护理等级审批/告知、个性化护理计划和复评日期；至少每年1次，重大变化及时复评。','DB33/T 2267—2020 4.1–4.2；BI≤40可定特2，认知诊断且无攻击/特殊麻烦行为符合专需护理；题干所给普通对象亦BI35属特2测算情景。'),
('班次记录与动态复评','护理员/班组长/护理部/院长','每日按护理级别执行照护、巡视、交接班，异常及时报告；社工支持定向/参与和家属沟通；复评后调整级别、照护计划与排班。','床旁/护理记录、异常事件/处置记录、交班簿、服务计划更新、老人/家属意见、动态评估表及岗位排班修订记录。','DB33/T 2267—2020 4.2.4、5.1.5、5.1.8–5.1.12。'),
('社会工作者','各院人事/社工负责人','按入住总人数每200名或不足200名按200计，逐院配置；第Ⅲ阶段最终逐院所需1、1、2、3、1、1人，合计9名。','社工岗位/资质、岗位履职记录、个案与活动记录、督导/培训记录。','MZ/T 187—2021 6.2(c)；新增护理员额度不含社工，不可用于抵补。'),
('人员配备比例历史口径','人事/护理部','完全不能自理护理员1:3–1:5，本测算采用1:5下限；现状护理员数只作本题情景资源输入。','逐院按住民数复算需求；班次与实际护理工作量校核。','MZ/T 187—2021表1；JGJ 450—2018单元规模等推荐值按题设作为硬约束，不设突破例外。')]
for r,item in enumerate(items,3):
    for c,v in enumerate(item,1): ws.cell(r,c,v)
body(ws,3,2+len(items),1,5)
for rr in range(3,3+len(items)): ws.row_dimensions[rr].height=68
note(ws,15,'标准解释：浙江地方标准将护理分级分为三级、二级、一级、特1、特2、特3、专需七类；BI与医学诊断属于不同判定维度。认知障碍诊断并符合条件对应专需护理，不自动改变其身体依赖程度；BI 35在身体自理能力维度落入特2范围。机构应综合评定最终护理级别并动态复评。岗位配备分类/社会工作岗位按机构总入住数另配。',5)

# global formatting/validation/formula cache policy
for s in wb.worksheets:
    s.sheet_properties.pageSetUpPr.fitToPage=True
    s.sheet_view.zoomScale=85
    for row in s.iter_rows():
        for c in row:
            if c.value is not None and c.font.name is None: c.font=Font(name='宋体',size=10)
    s.auto_filter.ref = s.dimensions
# Validations input cells
for sheet, cells in [('控制与說明',[f'B{i}' for i in range(3,20)]),('逐院基期与人员',[f'{col}{r}' for col in ['C','D','G','H'] for r in range(4,10)]),('分阶段配置与约束',[f'{col}{r}' for col in ['E','G','H'] for r in range(4,28)]),('空间设计比较',[f'D{r}' for r in range(4,16)])]:
    ws=wb[sheet]; dv=DataValidation(type='whole',operator='greaterThanOrEqual',formula1='0',allow_blank=False); dv.error='请输入不小于0的整数。'; dv.errorTitle='输入校验'; dv.prompt='只输入非负整数。'; ws.add_data_validation(dv)
    for cell in cells: dv.add(ws[cell])
# formatting highlight formula errors
for sheet, ranges in [('空间设计比较',['L18:L20']),('分阶段配置与约束',['R4:R27','L30:L33'])]:
    ws=wb[sheet]
    for rg in ranges:
        ws.conditional_formatting.add(rg,FormulaRule(formula=['OR(ISNUMBER(SEARCH("超限",'+rg.split(':')[0]+')),ISNUMBER(SEARCH("错误",'+rg.split(':')[0]+')))'],fill=PatternFill('solid',fgColor='FFC7CE')))
wb.calculation=CalcProperties(calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True)
wb.save(p)
print(p)
