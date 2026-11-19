from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl import Workbook
from pathlib import Path

out=Path('/tmp/public_service_03_r02_01a1e47b/答卷/象山县消防近期建设与装备采购会审.xlsx')
wb=Workbook(); intro=wb.active; intro.title='会审结论'; evidence=wb.create_sheet('对象证据与修订'); budget=wb.create_sheet('投资复核'); params=wb.create_sheet('参数'); combos=wb.create_sheet('组合测算'); batch=wb.create_sheet('诊断与批次')
# Colors/styles
navy='17365D'; blue='D9EAF7'; teal='DDEBF7'; gold='FFF2CC'; green='E2F0D9'; red='FCE4D6'; gray='E7E6E6'; white='FFFFFF'; dark='1F1F1F'
edge=Side(style='thin',color='B7C9D6')

def setup(ws,widths=None):
    ws.sheet_view.showGridLines=False
    ws.freeze_panes='A3'
    if widths:
        for col,w in widths.items(): ws.column_dimensions[col].width=w

def title(ws,txt,n):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=n)
    c=ws.cell(1,1,txt); c.fill=PatternFill('solid',fgColor=navy); c.font=Font(name='宋体',size=16,bold=True,color=white); c.alignment=Alignment(vertical='center')
    ws.row_dimensions[1].height=30

def header(ws,row,vals):
    for i,v in enumerate(vals,1):
        c=ws.cell(row,i,v); c.fill=PatternFill('solid',fgColor=navy); c.font=Font(name='宋体',size=10,bold=True,color=white); c.alignment=Alignment(wrap_text=True,vertical='center',horizontal='center'); c.border=Border(bottom=edge)
    ws.row_dimensions[row].height=32

def style_all(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                c.font = c.font.copy(name='宋体')
                c.alignment=Alignment(vertical='top',wrap_text=True,horizontal=c.alignment.horizontal)
                c.border=Border(bottom=Side(style='hair',color='D9E1F2'))
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.page_margins.left=.25; ws.page_margins.right=.25

# Cover
setup(intro,{'A':25,'B':37,'C':62,'D':28})
title(intro,'象山县消防近期建设与装备采购批次会审（以2021年12月报批稿为评价时点）',4)
header(intro,3,['会审事项','结论','依据与计算','下达动作'])
rows=[
('近期对象身份','5项普通站任务：大队升级、石浦升级、大目湾新建、工业园新建、西周新建。','说明书表13.1（正文页124）与表13.2（正文页125—126）；规划布局表4.3（正文页69）。','将三座新站与现状产业园区站、乡镇队分账；不得转入后两者资产。'),
('近期等级','说明书建设计划口径：三座新站近期二级；大目湾布局表将近期二级、远期一级。会审基准另设三站均按一级的GB通常口径。','规划规范GB 51080-2015第4.1.2条：建设用地范围应设一级；仅建成区确有困难且经论证可设二级。','二级列作有论证条件的计划口径；建设用地范围如无二级例外论证，按一级补齐方案测算。'),
('投资核对','逐项复算10,260万元；原表合计10,180万元，少计80万元（市政消火栓）。五项普通站5,330万元，其余近期项目4,930万元。','规划说明书表13.2，正文页125—126。原表金额逐项录入“投资复核”。','80万元差异由编制/财务经办核明并更正总计；不得据错误合计压减市政消火栓任务。'),
('既有车辆','逐站表13辆；分类装备表12辆，差1辆。暂作三种差额归属状态；状态仅影响可保留数诊断，不证明真实减少。','规划说明书表1.2、表1.5，正文页6—9。','大队、石浦、产业园区逐车核VIN/牌证、购置/调拨凭证、使用年限、检测和维修记录、出勤配置；财务资产账与装备台账逐项勾稽。'),
('首批固定额度下的结果','方案口径二级：基线、稳健均可首批启用2个新站；保留大目湾后，工业园或西周均为等效。一级基准：最多1个，优先大目湾。','“组合测算”逐组合枚举；固定首批3650万元、后批1680万元；人员上限125。稳健按石浦差额状态的最高首批费用约束。','二级方案先完成既有升级及大目湾和工业园/西周之一；一级方案先完成既有升级及大目湾。'),
('额度重排','二级口径现有额度足以按稳健方案完成两批，建议不调；一级口径全启用要求后批至少2,550万元，建议首批2780、后批2550，首批调减870万元。','“诊断与批次”公式取距现额度最近的可行首批额。两批总盘5,330万元不变。','额度调整仅为会审建议，履行预算调整程序；一级方案全启用还须追加12名同班人员上限。'),
('119中心及训练基地','119中心与大队合设、近期立项建设，但表13.2未列独立费用。训练基地近期立项，说明书表内大目湾项目注“含消防训练基地建设”，应核对范围是否重复/覆盖。','规划说明书正文页68、123—126；表13.2大目湾行。','大队与规划、发改、财政核定功能任务书、建设边界、是否共建、费用归属和资金来源；补完整估算后另列，不在本次补价。'),
('水上站与通信','近期表列松兰山水上站350万元及艇1500万元，无通信装备费；布局要求专业码头/消防艇，水上站还须岸线、陆上基地及专业装备核实。','规划说明书正文页60、124—127；GB 51080-2015第4.1.6、4.1.11、4.2.1—4.2.3条。','水务/港航/住建核岸线、码头、航道、基地、艇型及救援装备；消防大队补通信系统联网设计与清单。艇和专业装备不得据普通车单价套算。'),
('采购边界','测算车辆总量不等于采购批准。现车性能、车种匹配、退役替换与实际新购均须分项核定。','建标152-2017第23条表5、表6、表7、表8；消防站人员按每车6人、一级30—45人、二级15—25人。','采购前按任务核验车种和主要性能、车辆证照与检测、全寿命费用、报废处置批复、财政采购程序；通信依GB 50313/50401，不用旧119专线条文替代联网验收。')]
for r,row in enumerate(rows,4):
    for c,v in enumerate(row,1): intro.cell(r,c,v)
intro.freeze_panes='A4'; intro.auto_filter.ref=f'A3:D{3+len(rows)}'; intro.row_dimensions[4].height=45

# Evidence sheet
setup(evidence,{'A':23,'B':24,'C':25,'D':29,'E':30,'F':47,'G':42})
title(evidence,'逐对象证据、差异与办理清单',7)
header(evidence,3,['对象/类别','项目身份及地点','现状—布局—近期计划对应','建设性质/近期等级/分期','原表工程费用边界（万元）','修订动作与采用条件','补证材料与责任'])
rows=[
('象山消防救援大队','现状象山消防救援站；象山河路477号，表4.3称天安路与象山河路交叉口处（核实称谓/地址一致性）。','现状一级，38人7车；布局表4.3现状保留，近期一级、远期特勤；表13.1近期提升改造，2025投入使用。','既有站升级；近期一级。按升级项目实施，不视为新建服务起点。','建筑100；车辆170（2辆）；器材300；合计570。模型固定非车辆400。','按近期一级完成；对应本模型保留车7辆、不补购的基线；稳健差额若落此站则暂留6辆仍超过一级最低5辆。不能以最低车辆数自动退役多余车。','大队/资产管理：资产卡片、车辆VIN及车型、等级与现况评估、升级工程立项/初设/概算、消防车库匹配、拟购2车项目与规划车辆总数口径。说明书表1.2（正文页6）、表4.3（正文页69）、表13.1/13.2（页124—125）。'),
('石浦消防救援站','现状石浦消防救援站，石浦镇金山路延伸段；规划表4.1为石浦中心站，军民路与金山路交叉口。','现状二级、22人4车；规划布局一级；近期计划一级升级，2025投入。地点表述不完全一致。','既有站升级；近期一级。当前4车按可留假设需净购1车；诊断差额落此站则留3、净购2。','建筑650；车辆255（3辆）；器材200；合计1105。模型固定非车辆850。','先做地址/站址身份衔接及用地、等级论证；两辆车的模型数不等于原采购表3车审批数，逐车核定车种、替换关系和采购需求。','大队、石浦镇、资产管理/财政：不动产权/用地红线、项目代码、施工范围、现车清册及车况、原三车配置依据、退役更新清单、地址地图与规划批复。说明书表1.2页6、表4.1正文页60、表13.1/13.2页124—126。'),
('大目湾消防救援站','智慧路与巨鹰路交叉口；大目湾新城。不得与松兰山水上站混同。','中心城区规划表4.3近期二级、远期一级；近期建设表13.1为二级、2020立项、2025投入。','新建；计划近期二级，远期升一级。城市建设用地范围的GB常规一级基准另作情景。','建筑650+器材200+车辆425（5辆）=1275；备注称含消防训练基地建设。固定非车辆850。','近期二级口径可修正采用，但须有“建成区一级确有困难”论证；缺论证按一级基准保留额度。大目湾训练基地是否纳入650/200的范围、同表单列基地计划，须先核边界、避免重复。','规划/消防大队/发改住建：地块控规与建设用地属性、一级困难论证、5分钟服务圈/辖区边缘、用地约7000㎡与规范一级用地指标、训练设施任务清单、项目概算拆分、车辆清单。规划说明书表4.3页69、表13.1/13.2页124—125；GB 51080第4.1.2条。'),
('工业园消防救援站','新建对象为金开路与海迎路交叉口处规划工业园消防救援站。须与愉溪路/开元路现状产业园区消防救援站分开。','现状产业园区站二级、14人2车；规划表4.3工业园新站近期二级、远期二级、远景一级；表13.1近期二级、2021立项、2025投入。','新建，近期二级计划口径；规范情景一级。现有产业园区站车辆/人员一律不转入新站。','建筑650+器材200+车辆340（4辆）=1190。固定非车辆850。','更正/统一项目名称、防止将新建和现状站合并计资产；二级须适用例外论证。原4车预算与二级最低2车不一致，审定车型和留存、增配用途后才采购。','消防大队、园区管委会、规划/建设：站址红线和用地性质、与现状站空间对象边界、项目代码、风险服务区、二级论证、工程量及4车逐项功能/配置依据；现状产业园区资产仍另行核查。说明书表1.2页6、表4.3页69、表13.1/13.2页124—125。'),
('西周消防救援站','新建西周镇区普通消防站；布局表4.1列西周镇区标准型中队二级。与西周镇现有专职队2车分开。','表13.1近期二级，2022立项、2025投入；专职队表1.3现状8人2车，规划要求不作为新站现车资产。','新建，近期二级计划口径；规范情景一级。','建筑650+器材200+车辆340（4辆）=1190。固定非车辆850。','不得将乡镇专职队车辆/人员转隶新站；原预算4车高于二级最低2辆，核对服务任务和车种后决定。一级通常配置作为建设用地基准。','消防大队/西周镇/规划建设：地块红线、用地属性、建成区例外证明、服务圈、项目立项、4车配置理由、与专职队队伍边界和互通机制。说明书表1.3页7、表4.1正文页60—61、表13.1/13.2页124—126。'),
('茅洋、高塘岛、泗洲头、定塘、新桥、大徐专职消防队','表13.1列六乡镇队，近期二级；其中大徐正文页125—126续表，其他表13.1页124—125。','近期建设计划6支，原表每队500万元；没有提供规划附件所涉队站人员/器材具体硬指标。','乡镇队建设，不作为普通站车辆和人员转隶来源。','每队500，备注含建筑及消防救援装备，不含征地，车1辆、摩托1辆及相关设备；合3000。','仅校核阶段和财务总账；不核套未提供硬指标。征地、场外配套等费用缺口待估。','各乡镇与消防大队：站房用地、人员编制/劳动关系、车辆清单及车型、器材配置、征地和配套概算。'),
('松兰山水上消防救援站','规划结合亚帆中心；表13.1近期小型，2021立项、2025投入。不得和大目湾普通站合并。','布局表4.3设站；总体布局规定水上站及消防专用码头和艇。','专业水上站，按任务设陆上基地、岸线和船艇；“小型”普通陆站等级不能替代专业设施核验。','站350（不含车艇和通信）；消防救援艇1艘1500；合计1850。无通信及水域器材独立费用。','暂保留额度；不得以艇单价覆盖码头岸线、陆上基地、艇型配置及救生/水域装备缺项。非标准消防船艇方案补证。','消防大队、港航、水利、自然资源/住建：水域风险、岸线长度/使用许可、靠泊水深与航道、基地选址及面积、艇/指挥艇/辅助船艇清单及适航方案、专业水域装备、通信与估算。GB 51080第4.1.6—4.1.7、4.1.11；规划正文页60、124—126。'),
('119应急救援指挥中心','与消防大队合设；表13.1近期立项建设，2025投入。正文强调全县指挥中心。','消防通信现状问题包括未统一接处警、无线通信保障不足；站与中心联网要求明确。','中心与站升级工程协同，不独立成站级；近期功能建设。','表13.2未列中心单项工程费；不得将缺项视作零费用。','只下达可核实既有项目内已含工作，新增系统/机房/联网费用先单列待核。老规划所述电话专线、119监听线是建设构想，不作为现行系统验收替代。','消防大队/信息化主管部门/电信：系统现状测评、接处警/调度/情报功能需求、站点联网清单、网络安全和无线覆盖方案、与公安及电信平台接口、建设概算和运维费。规划正文页68、123、126—127；GB 51080第4.2.1—4.2.3。'),
('消防训练培训基地','规划依托现有大队设施，近期建设计划列消防训练培训基地，2021立项、2025投入。','建设内容多功能训练培训场地；表13.2大目湾项目备注明“含消防训练基地建设”。','依托改造或单建未决；先以大队现有资产改造/共建论证。','表13.2无独立费用；可能含在大目湾1275万元，必须核界面，不能重复计列。','预留额度/开展前期：明确训练设施在大队既有设施、大目湾项目或独立建设中的唯一归属后再下建设采购。','消防大队/规划建设/财政：现有用房资产与结构检测、GA/T 623—2006所列教学/生活/体能/模拟训练功能清单、使用对象、地块和消防设施、方案概算、与大目湾合同边界。说明书正文页123—125。'),
('市政消火栓','近期建设200个；费用列在城市道路建设。','表13.2列80万元但总计疑漏。','道路建设配套，不能从消防站资金重复计。','80万元；原表总计未包含该项。','保持建设任务与道路项目同步，核实是否已列道路预算后更新消防专账，避免重复安排。','住建/水务/道路建设单位：200个点位、现状缺口、管网压力和验收台账、道路建设合同预算。说明书表13.2正文页126—127。')]
for r,row in enumerate(rows,4):
    for c,v in enumerate(row,1): evidence.cell(r,c,v)
# Standards relationship and vehicle species adoption conditions
extra=evidence.max_row+1
for row in [
('标准年代衔接','国家标准引用关系','GB 51080-2015第4.1.11条仍写《城市消防站建设标准》建标152-2011；2017年已施行建标152-2017。','规划审查按GB 51080-2015判断站级例外与系统布局；车辆数量、品种、人员和装备明细按作答时已施行的建标152-2017。','GB规范条款沿用规划功能要求；车辆、人员和装备测算采用报批时已施行的2017版建设标准明细。','GB51080条款中旧版引用不改变标准4.1.2等级要求；本表车辆/人员采用建标152-2017第12、23条。','消防大队与规划部门在批复文本中注明版本对应，并在采购文件引用现行标准。'),
('普通车辆种类条件','各站车型','建标152-2017表5规定一级普通站5—7辆、二级2—4辆；表6对水罐/泵浦车列一级2辆、二级1辆；一级含登高平台车1辆、抢险救援车1辆。','云梯/喷射、压缩空气泡沫、干粉、排烟、照明及其他△车型按火灾风险和任务选配；表7/8核主要车辆技术性能。','模型只比最低总车数，不能把车数直接替代车种合规。逐站车型清单和现有车辆去向补齐后才可形成采购批复。','依据建标152-2017第23条、表5—表8（PDF顺序页28—31）；现状分类表合计12辆但没有逐车逐站车种映射。','消防大队装备部门按每站任务编制逐车清单，资产管理按VIN/性能/完好率复核；采购审批核退役更新与净增。')]:
    for c,v in enumerate(row,1): evidence.cell(extra,c,v)
    evidence.row_dimensions[extra].height=92; extra+=1
evidence.freeze_panes='A4'; evidence.auto_filter.ref=f'A3:G{3+len(rows)}'
for r in range(4,4+len(rows)): evidence.row_dimensions[r].height=118

# Budget sheet
setup(budget,{'A':27,'B':13,'C':14,'D':14,'E':14,'F':14,'G':15,'H':18,'I':46})
title(budget,'表13.2投资逐项留存与复算（万元）',9)
header(budget,3,['原表项目','数量/内容','建筑/站房','消防车辆/艇','器材/装备','原表小计','复算小计','模型固定非车辆费','复核说明/责任'])
items=[
('象山消防救援大队升级','1座；2辆；器材',100,170,300,570,400,'车辆170按原表保留；比较时资产留用车辆不再计购车款。'),
('大目湾消防救援站（含训练基地建设）','1座；5辆',650,425,200,1275,850,'原表5车金额425；是否含独立训练基地工作范围待大队/建设单位核验。'),
('工业园消防救援站','1座；4辆',650,340,200,1190,850,'新建站与既有产业园区站分开。'),
('松兰山水上消防救援站','1座；1艘艇',350,1500,0,1850,350,'艇价与专业码头、基地、通信和水域装备范围待补证。'),
('石浦消防救援站升级','1座；3辆',650,255,200,1105,850,'原表车辆数保留审计；模型按可保留资产净购测算。'),
('西周消防救援站','1座；4辆',650,340,200,1190,850,'不得将西周乡镇专职队车辆并入。'),
('茅洋专职消防队','1队；车1、摩托1',500,0,0,500,500,'不含征地；其他费用不擅自补价。'),
('高塘岛专职消防队','1队；车1、摩托1',500,0,0,500,500,'不含征地。'),
('泗洲头专职消防队','1队；车1、摩托1',500,0,0,500,500,'不含征地。'),
('定塘专职消防队','1队；车1、摩托1',500,0,0,500,500,'不含征地。'),
('新桥专职消防队','1队；车1、摩托1',500,0,0,500,500,'不含征地。'),
('大徐专职消防队','1队；车1、摩托1',500,0,0,500,500,'不含征地。'),
('市政消火栓','200个',80,0,0,80,80,'原表注明纳入新建道路建设；总计疑漏80万元。')]
for r,it in enumerate(items,4):
    name,qty,a,v,e,sub,fixed,note=it
    budget.cell(r,1,name); budget.cell(r,2,qty); budget.cell(r,3,a);budget.cell(r,4,v);budget.cell(r,5,e);budget.cell(r,6,sub)
    budget.cell(r,7,f'=SUM(C{r}:E{r})'); budget.cell(r,8,fixed);budget.cell(r,9,note)
    if r in (4,5,6,8,9): budget.cell(r,9).comment=Comment('来源：象山县消防专项规划（2020—2035年）说明书，表13.2，正文页125—126。','会审')
# totals lines
for r,label,lo,hi in [(17,'五项普通站（大队、石浦、大目湾、工业园、西周）',4,9),(18,'其余近期项目（水上站、6支专职队、消火栓）',7,16),(19,'逐项复算合计',4,16)]:
    budget.cell(r,1,label); budget.cell(r,6,f'=SUM(F{lo}:F{hi})');budget.cell(r,7,f'=SUM(G{lo}:G{hi})');budget.cell(r,8,f'=SUM(H{lo}:H{hi})')
# Correct ranges per indices: rows 4-16 are all 13 items; 17 sum 4:6,8:9 not contiguous formula
budget['F17']='=SUM(F4:F6)+SUM(F8:F9)';budget['G17']='=SUM(G4:G6)+SUM(G8:G9)';budget['H17']='=SUM(H4:H6)+SUM(H8:H9)'
budget['F18']='=SUM(F7:F7)+SUM(F10:F16)';budget['G18']='=SUM(G7:G7)+SUM(G10:G16)';budget['H18']='=SUM(H7:H7)+SUM(H10:H16)'
budget['F19']='=SUM(F17:F18)';budget['G19']='=SUM(G17:G18)';budget['H19']='=SUM(H17:H18)'
budget['A21']='原表列示总计'; budget['F21']=10180; budget['A22']='逐项复算差额';budget['F22']='=G19-F21';budget['I21']='复算总额按13项原列数值相加；市政消火栓80万元属于其余近期项目，原合计少计该项。'
budget['A24']='待核费用';budget['B24']='119中心未列独立估算；通信联网未列装备/系统费用；水上站专业岸线、码头、陆上基地、水域装备和通信缺项；6队不含征地；消防站标准第31—32条所列室外及场地相关工程是否纳入原概算待逐项目核对。'
budget.merge_cells('B24:I25');budget['B24'].alignment=Alignment(wrap_text=True,vertical='top');budget.row_dimensions[24].height=45
budget.freeze_panes='A4'; budget.auto_filter.ref='A3:I16'

# Parameters
setup(params,{'A':32,'B':19,'C':24,'D':24,'E':24,'F':56})
title(params,'可调会审参数与等级情景',6)
header(params,3,['参数/情景','数值/候选等级','单位/选项','来源或约定','计算用途','调整说明'])
parameter_rows=[
('原首批额度',3650,'万元','本题统一比较约定','原表与方案比较分开；预算复核不改原值','可调整；两批总盘取当前两批相加。'),
('原后批额度',1680,'万元','本题统一比较约定','当前总盘=两批当前额度之和','可调整。'),
('普通车辆比较单价',85,'万元/辆','本题统一比较约定','只用于普通站车辆比较','其他艇/专业设备不套价。'),
('首批同时执勤人员上限',125,'人','本题统一比较约定','首批组合约束','可调整。'),
('全启用同时执勤人员上限',150,'人','本题统一比较约定','全启用缺口核算','可调整。'),
('大队现状车辆',7,'辆','规划说明书表1.2，正文页6','比较按可留假设；逐站表列数','资产核验前不作为认定。'),
('石浦现状车辆',4,'辆','规划说明书表1.2，正文页6','比较按可留假设','资产核验前不作为认定。'),
('差额诊断控制数',1,'辆','表1.2逐站合计13减表1.5分类总量12','分配至大队/石浦/产业园区任一站，构造3状态','仅审慎诊断，不证明减少或归属。'),
('大队升级固定非车辆费','=预算复核!H4','万元','原表建筑100+器材300','项目固定非车辆费','随预算原值。'),
('石浦升级固定非车辆费','=预算复核!H8','万元','原表建筑650+器材200','项目固定非车辆费','随预算原值。'),
('大队现车同班人数','=MAX(30,B7*6)','人','建标152-2017第12条（PDF顺序页17）；题设取一级下限与车数×6较大值','站内同班人数','需按留车状态动态重算。'),
('石浦现车同班人数','=MAX(30,MAX(5,B8)*6)','人','建标152-2017第12条；题设现车/最低等级规则','基线人数；诊断情形单列。'),
('方案口径：大目湾近期等级',2,'1或2','规划说明书表4.3正文页69、表13.1正文页124均列近期二级','候选等级；未来一级另行分期','数据验证仅允许1/2。'),
('方案口径：工业园近期等级',2,'1或2','规划说明书表4.3正文页69、表13.1正文页124列近期二级','候选等级','现状站资产不转入。'),
('方案口径：西周近期等级',2,'1或2','规划说明书表4.1正文页60—61、表13.1正文页124列二级','候选等级','西周专职队资产不转入。'),
('一级基准：大目湾等级',1,'1或2','GB 51080-2015第4.1.2条，城市建设用地范围一级；二级限经论证确有困难的建成区','基准情景候选等级','参数允许敏感性调整。'),
('一级基准：工业园等级',1,'1或2','同上','基准情景候选等级','参数允许敏感性调整。'),
('一级基准：西周等级',1,'1或2','同上；该站用地属性与建成区情况须补证','基准情景候选等级','参数允许敏感性调整。')]
for r,row in enumerate(parameter_rows,4):
    for c,v in enumerate(row,1): params.cell(r,c,v)
    if row[0] in ['方案口径：大目湾近期等级','方案口径：工业园近期等级','方案口径：西周近期等级','一级基准：大目湾等级','一级基准：工业园等级','一级基准：西周等级']:
        params.cell(r,2).fill=PatternFill('solid',fgColor=gold)
dv=DataValidation(type='whole',operator='between',formula1='1',formula2='2',allow_blank=False); params.add_data_validation(dv)
for r in [16,17,18,19,20,21]: dv.add(params.cell(r,2))
params['B12']="='投资复核'!H4"; params['B13']="='投资复核'!H8"; params['B14']='=MAX(30,B9*6)'; params['B15']='=MAX(30,MAX(5,B10)*6)'

# Combos
setup(combos,{'A':18,'B':23,'C':13,'D':13,'E':17,'F':17,'G':17,'H':17,'I':16,'J':16,'K':17,'L':17})
title(combos,'首批新站组合枚举（两种等级口径、逐组合公式）',12)
header(combos,3,['等级口径','首批集合','含大目湾','新站数','基线费用','基线同班人数','稳健费用','稳健同班人数','基线可行','稳健可行','基线最优','稳健最优'])
sets=[(0,'无',0,0,0),(1,'大目湾',1,0,0),(2,'工业园',0,1,0),(3,'大目湾+工业园',1,1,0),(4,'西周',0,0,1),(5,'大目湾+西周',1,0,1),(6,'工业园+西周',0,1,1),(7,'大目湾+工业园+西周',1,1,1)]
# Scenario parameter rows: plan rows 16-18, normative rows 19-21
for sc,base in [('计划二级口径',16),('一级常规基准',19)]:
    for mask,name,dm,ind,xiz in sets:
        r=combos.max_row+1
        combos.cell(r,1,sc);combos.cell(r,2,name);combos.cell(r,3,dm);combos.cell(r,4,dm+ind+xiz)
        # grade params refs
        pr=[base,base+1,base+2]
        # row formulas cost: fixed nonvehicle 1250 plus shippu purchases: baseline 1, robust max2. new costs
        nv=f"SUM(参数!$B$12:$B$13)*0+1250"
        grade_cost=lambda pref,sel: f"IF({sel}=1,850+MAX(0,IF(参数!$B${pref}=1,5,2))*参数!$B$6,0)"
        grade_staff=lambda pref,sel: f"IF({sel}=1,MAX(IF(参数!$B${pref}=1,30,15),IF(参数!$B${pref}=1,5,2)*6),0)"
        combos.cell(r,5,f'=1335+{grade_cost(pr[0],dm)}+{grade_cost(pr[1],ind)}+{grade_cost(pr[2],xiz)}')
        combos.cell(r,6,f'=72+{grade_staff(pr[0],dm)}+{grade_staff(pr[1],ind)}+{grade_staff(pr[2],xiz)}')
        combos.cell(r,7,f'=1420+{grade_cost(pr[0],dm)}+{grade_cost(pr[1],ind)}+{grade_cost(pr[2],xiz)}')
        combos.cell(r,8,f'=72+{grade_staff(pr[0],dm)}+{grade_staff(pr[1],ind)}+{grade_staff(pr[2],xiz)}')
        combos.cell(r,9,f'=IF(AND(E{r}<=参数!$B$4,F{r}<=参数!$B$7),1,0)')
        combos.cell(r,10,f'=IF(AND(G{r}<=参数!$B$4,H{r}<=参数!$B$7),1,0)')
        # Score cols hidden M:N
        combos.cell(r,13,f'=IF(I{r}=1,D{r}*10+C{r},-1)')
        combos.cell(r,14,f'=IF(J{r}=1,D{r}*10+C{r},-1)')
# update score formulas with dynamic maximum within scenario rows
for r in range(4,20):
    # group1 4:11 group2 12:19
    lo,hi=(4,11) if r<=11 else (12,19)
    combos.cell(r,11,f'=IF(M{r}=MAX(M${lo}:M${hi}),"最优","")')
    combos.cell(r,12,f'=IF(N{r}=MAX(N${lo}:N${hi}),"稳健最优","")')
combos.column_dimensions['M'].hidden=True; combos.column_dimensions['N'].hidden=True
combos.freeze_panes='A4'; combos.auto_filter.ref='A3:L19'

# Diagnostics / batch
setup(batch,{'A':23,'B':20,'C':19,'D':20,'E':22,'F':20,'G':25,'H':25,'I':16,'J':16,'K':20})
title(batch,'既有资产差额诊断与两步批次复核（公式联动）',8)
header(batch,3,['诊断状态','差额扣减归属','大队保留/净购/建成','石浦保留/净购/建成','产业园区站影响','既有两站费用','核验含义','责任/办理','大队同班人数','石浦同班人数','既有站建成车数合计'])
# states across rows 4-6
states=[('状态A','大队站'),('状态B','石浦站'),('状态C','产业园区站')]
for r,(st,site) in enumerate(states,4):
    batch.cell(r,1,st); batch.cell(r,2,site)
    xi=f'=参数!$B$9-IF(B{r}="大队站",参数!$B$11,0)'
    sh=f'=参数!$B$10-IF(B{r}="石浦站",参数!$B$11,0)'
    batch.cell(r,3,f'=MAX(0,参数!$B$9-IF(B{r}="大队站",参数!$B$11,0))&" / "&MAX(0,5-MAX(0,参数!$B$9-IF(B{r}="大队站",参数!$B$11,0)))&" / "&MAX(MAX(0,参数!$B$9-IF(B{r}="大队站",参数!$B$11,0)),5)')
    batch.cell(r,4,f'=MAX(0,参数!$B$10-IF(B{r}="石浦站",参数!$B$11,0))&" / "&MAX(0,5-MAX(0,参数!$B$10-IF(B{r}="石浦站",参数!$B$11,0)))&" / "&MAX(MAX(0,参数!$B$10-IF(B{r}="石浦站",参数!$B$11,0)),5)')
    batch.cell(r,5,'不转入；差额落此处不改变五项模型资产')
    batch.cell(r,6,f'=1250+MAX(0,5-MAX(0,参数!$B$10-IF(B{r}="石浦站",参数!$B$11,0)))*参数!$B$6')
    batch.cell(r,9,f'=MAX(30,MAX(0,参数!$B$9-IF(B{r}="大队站",参数!$B$11,0))*6)')
    batch.cell(r,10,f'=MAX(30,MAX(5,MAX(0,参数!$B$10-IF(B{r}="石浦站",参数!$B$11,0)))*6)')
    batch.cell(r,11,f'=MAX(MAX(0,参数!$B$9-IF(B{r}="大队站",参数!$B$11,0)),5)+MAX(MAX(0,参数!$B$10-IF(B{r}="石浦站",参数!$B$11,0)),5)')
    batch.cell(r,7,'保留数按站内原列数扣1；不推断车种、车况或报废事实。格式：保留/净购/建成。')
    batch.cell(r,8,'消防大队/资产管理/财务逐车核验并勾稽两张现状表。')
# Batch scenario calculations table
header(batch,9,['等级口径','稳健首批最优集合数','稳健最优集合名称','首批稳健实需','后批完成余项','现首批/后批','可行首批额度范围','建议首批/后批/调额'])
# Refer combo robust best rows by scenario; calculations use min levels and robust optimal count count = combo row index via COUNTIF; get chosen new station count max among best statuses. Use all level values to derive cost by grade input, count according optimal robust formulas
for r,(sc,base) in enumerate([('计划二级口径',16),('一级常规基准',19)],10):
    # target selected site count via MAXIFS (Excel/LibreOffice support) for robust optimal rows
    combo_lo,combo_hi=(4,11) if r==10 else (12,19)
    batch.cell(r,1,sc)
    batch.cell(r,2,f'=MAX('+','.join([f'IF(组合测算!$L${i}="稳健最优",组合测算!$D${i},0)' for i in range(combo_lo,combo_hi+1)])+')')
    batch.cell(r,3,'='+'&'.join([f'IF(组合测算!$L${i}="稳健最优",组合测算!$B${i}&"；","")' for i in range(combo_lo,combo_hi+1)]))
    # robust cost for existing using formula and chosen total site count. Since all pair site type costs may differ only by input levels (different), sum selected sites: compute via sum max formulas for 3 candidate using variable selection. simpler use MIN total robust cost among optimal rows, first required.
    batch.cell(r,4,f'=MIN('+','.join([f'IF(组合测算!$L${i}="稳健最优",组合测算!$G${i},999999)' for i in range(combo_lo,combo_hi+1)])+')')
    # total all 3 robust cost minus first required
    batch.cell(r,5,f'=1420+SUM(850+MAX(0,IF(参数!$B${base}=1,5,2))*参数!$B$6,850+MAX(0,IF(参数!$B${base+1}=1,5,2))*参数!$B$6,850+MAX(0,IF(参数!$B${base+2}=1,5,2))*参数!$B$6)-D{r}')
    batch.cell(r,6,'=参数!B4&" / "&参数!B5')
    batch.cell(r,7,f'=D{r}&"—"&(参数!$B$4+参数!$B$5-E{r})')
    batch.cell(r,8,f'=MIN(MAX(参数!$B$4,D{r}),参数!$B$4+参数!$B$5-E{r})&" / "&(参数!$B$4+参数!$B$5-MIN(MAX(参数!$B$4,D{r}),参数!$B$4+参数!$B$5-E{r}))&" / "&(MIN(MAX(参数!$B$4,D{r}),参数!$B$4+参数!$B$5-E{r})-参数!$B$4)')
# Full staffing table with worst state upper bound and incremental personnel
header(batch,13,['等级口径','既有人员最坏值','3个新站人员合计','全启用人数上界','全启用上限','最少追加人员','说明'])
for r,(sc,base) in enumerate([('计划二级口径',16),('一级常规基准',19)],14):
    batch.cell(r,1,sc); batch.cell(r,2,72)
    batch.cell(r,3,f'=SUM(MAX(IF(参数!$B${base}=1,30,15),IF(参数!$B${base}=1,5,2)*6),MAX(IF(参数!$B${base+1}=1,30,15),IF(参数!$B${base+1}=1,5,2)*6),MAX(IF(参数!$B${base+2}=1,30,15),IF(参数!$B${base+2}=1,5,2)*6))')
    batch.cell(r,4,f'=B{r}+C{r}');batch.cell(r,5,'=参数!B8');batch.cell(r,6,f'=MAX(0,D{r}-E{r})')
    batch.cell(r,7,'全启用按现状两站最坏同班人员72人及三个新站人数上界；人员追加不以现状表人员抵扣。')
batch['A20']='优化复核';batch['B20']='最多站数优先；同数优先包含大目湾；含大目湾时其余站费用等价/或逐组合保留全部等效最优。预算与人员约束均按公式逐组合校验。基线按13辆逐站表保留；稳健按差额落石浦导致既有净购最多的1420万元作为首批稳健成本。'
batch.merge_cells('B20:K21');batch['B20'].alignment=Alignment(wrap_text=True,vertical='top');batch.row_dimensions[20].height=35
batch.freeze_panes='A4'


# Existing station original procurement vs retained asset comparison and full-scope ranges
header(batch,23,['既有站原采购与最低补足对照','原列购车数','基线留存数','原列采购+留存规模','一级最低总量','基线净补购','差额诊断净补购范围','解释/采用边界'])
for r,row in enumerate([('象山消防救援大队',2,7),('石浦消防救援站',3,4)],24):
    name,planned,retained=row
    batch.cell(r,1,name);batch.cell(r,2,planned);batch.cell(r,3,f'=参数!$B${9 if r==24 else 10}')
    batch.cell(r,4,f'=B{r}+C{r}');batch.cell(r,5,5);batch.cell(r,6,f'=MAX(0,E{r}-C{r})')
    if r==24: batch.cell(r,7,'0—0')
    else: batch.cell(r,7,'1—2')
    batch.cell(r,8,'原表购车数与现车相加仅为原列采购全部落实时的规模；会审比较另按保留资产补至最低总量，不据最低量决定退役，也不据原列数自动批准采购。')
header(batch,27,['全五项完成资源范围/上界','站级口径','基线投资费用','稳健投资上界','建成车辆总数范围','同班人员范围/上界','后批需求','人员缺口上界'])
for r,(sc,base) in enumerate([('计划二级口径',16),('一级常规基准',19)],28):
    batch.cell(r,1,'全五项');batch.cell(r,2,sc)
    newcost=f'SUM(850+MAX(0,IF(参数!$B${base}=1,5,2))*参数!$B$6,850+MAX(0,IF(参数!$B${base+1}=1,5,2))*参数!$B$6,850+MAX(0,IF(参数!$B${base+2}=1,5,2))*参数!$B$6)'
    newvehicles=f'SUM(IF(参数!$B${base}=1,5,2),IF(参数!$B${base+1}=1,5,2),IF(参数!$B${base+2}=1,5,2))'
    newpeople=f'SUM(MAX(IF(参数!$B${base}=1,30,15),IF(参数!$B${base}=1,5,2)*6),MAX(IF(参数!$B${base+1}=1,30,15),IF(参数!$B${base+1}=1,5,2)*6),MAX(IF(参数!$B${base+2}=1,30,15),IF(参数!$B${base+2}=1,5,2)*6))'
    batch.cell(r,3,f'=1335+{newcost}');batch.cell(r,4,f'=1420+{newcost}')
    batch.cell(r,5,f'=(11+{newvehicles})&"—"&(12+{newvehicles})')
    batch.cell(r,6,f'=(66+{newpeople})&"—"&(72+{newpeople})')
    batch.cell(r,7,'=E10' if r==28 else '=E11')
    batch.cell(r,8,f'=MAX(0,72+{newpeople}-参数!$B$8)')


header(batch,32,['新建普通站单站满额需求（动态候选等级）','等级参数','现车留用','最低/比较车辆总量','净购车辆','同班人数','固定非车辆费','比较车辆费','本项目比较费用'])
for r,(sc,station,paramrow) in enumerate([
('计划二级口径','大目湾',16),('计划二级口径','工业园',17),('计划二级口径','西周',18),
('一级常规基准','大目湾',19),('一级常规基准','工业园',20),('一级常规基准','西周',21)],33):
    batch.cell(r,1,f'{sc}｜{station}');batch.cell(r,2,f'=参数!B{paramrow}');batch.cell(r,3,0)
    batch.cell(r,4,f'=IF(B{r}=1,5,2)');batch.cell(r,5,f'=MAX(0,D{r}-C{r})')
    batch.cell(r,6,f'=MAX(IF(B{r}=1,30,15),D{r}*6)');batch.cell(r,7,850)
    batch.cell(r,8,f'=E{r}*参数!$B$6');batch.cell(r,9,f'=G{r}+H{r}')

# Apply style, row heights, number formats
for ws in wb.worksheets:
    style_all(ws)
    ws.sheet_view.zoomScale=85
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    for row in ws.iter_rows():
        for cell in row:
            if cell.data_type=='f': cell.number_format='#,##0;[Red]-#,##0;–'
for ws in [intro,evidence,budget,params,combos,batch]:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value,str) and cell.value.startswith('='):
                cell.font=Font(name='宋体',size=10,color='0070C0')
# Highlight inputs
for ref in ['B4','B5','B6','B7','B8','B9','B10','B11']:
    params[ref].fill=PatternFill('solid',fgColor=gold)
for row in range(16,22): params.cell(row,2).fill=PatternFill('solid',fgColor=gold)
for ws in [intro,evidence,budget,params,combos,batch]:
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.orientation='landscape'
    ws.page_setup.fitToWidth=1
    ws.sheet_properties.outlinePr.summaryBelow=True
for ws in [evidence,budget,combos,batch]:
    ws.page_setup.fitToWidth=2
wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode='auto'
wb.save(out)
print(out)
