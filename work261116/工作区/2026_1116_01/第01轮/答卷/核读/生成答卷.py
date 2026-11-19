from pathlib import Path
from math import floor
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension

ROOT = Path('/tmp/psm_case_20261116_01_r01')
OUT = ROOT / '答卷'
OUT.mkdir(parents=True, exist_ok=True)
XLSX = OUT / '复核工作簿.xlsx'
DOCX = OUT / '审查意见.docx'

# Source facts / model inputs, monetary values in 万元 unless noted.
start_cash = 2920.0
floor_cash = 2000.0
annual_volume_wan_ton = 100.0
service_price_yuan_ton = 173.0
service_vat = 0.06
electric_vat = 0.13
qualifying_kwh_per_ton = 280.0
central_subsidy_yuan_kwh = 0.1902
grant_loss = annual_volume_wan_ton*10000*qualifying_kwh_per_ton*central_subsidy_yuan_kwh/(1+electric_vat)/10000
fee_cap = annual_volume_wan_ton*service_price_yuan_ton
income_base = 395153982.54/10000
penalty_rate = 0.65
annual_revenue = [37836.05]*5
op_cost = [30703.38,31629.03,30645.91,29514.41,30275.76]
tax_surcharge = [506.08,501.61,443.22,507.68,480.00]
management_fee = [359.28,312.71,281.74,277.74,294.40]
other_income = [1179.86,1151.53,781.99,1189.98,1014.77]
reported_ebitda = [15266.34,14210.90,13899.75,14243.28,14095.75]
da = [7819.17,7666.67,6652.58,5517.08,6295.09]
capex = [4340.00,4140.00,7883.10,3754.92,5552.24]
wc_add = [1339.62,1538.68,-46.22,235.54,-124.08]
reported_fcf = [9586.72,8532.22,6062.87,10252.82,8667.59]
years = [2026,2027,2028,2029,2030]
base_ebit = [annual_revenue[i]-op_cost[i]-tax_surcharge[i]-management_fee[i]+other_income[i] for i in range(5)]
base_fcf = [reported_ebitda[i]-capex[i]-wc_add[i] for i in range(5)]
subsidy_adj = [0.0,0.0,0.0,-grant_loss,-grant_loss]
penalties = [0.0]+[max(0,income_base-(annual_revenue[i]+subsidy_adj[i]))*penalty_rate for i in range(1,5)]
scen_fcf = {
    'A': base_fcf[:],
    'B': [base_fcf[i]+subsidy_adj[i] for i in range(5)],
    'C': [base_fcf[i]+subsidy_adj[i]+penalties[i] for i in range(5)],
}
limits = {}
results = {}
for scenario,flows in scen_fcf.items():
    cum=0.0; lim=[]
    for n,f in enumerate(flows,1):
        cum += f
        lim.append((start_cash+cum-floor_cash)/n)
    theoretical=min(fee_cap,min(lim))
    executable=floor(theoretical*100+1e-8)/100
    bind_index=lim.index(min(lim)) if min(lim) <= fee_cap else -1
    balances=[]; bal=start_cash
    for f in flows:
        bal += f-executable
        balances.append(bal)
    balances_plus=[]; bal=start_cash
    for f in flows:
        bal += f-(executable+0.01)
        balances_plus.append(bal)
    binding_year=years[bind_index] if bind_index>=0 else '年度服务费限额'
    limits[scenario]=lim
    results[scenario]={'theory':theoretical,'exec':executable,'bind':binding_year,'balances':balances,'plus':balances_plus,'flows':flows,'max_cash':min(balances)}

# ---------- Excel workbook ----------
wb=Workbook()
ws=wb.active
ws.title='阅读说明'
for s in list(wb.worksheets):
    s.sheet_view.showGridLines=False
navy='17365D'; blue='D9EAF7'; pale='E2F0D9'; yellow='FFF2CC'; lightgray='F2F2F2'; white='FFFFFF'; orange='FCE4D6'; green='E2F0D9'
thin=Side(style='thin',color='B7C9D6')
medium=Side(style='medium',color=navy)
fmt_money='#,##0.00;[Red]-#,##0.00;–'
fmt_pct='0.00%'

def set_title(ws, title, subtitle=None, endcol=6):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=endcol)
    c=ws.cell(1,1,title); c.font=Font(name='Microsoft YaHei',size=16,bold=True,color=white); c.fill=PatternFill('solid',fgColor=navy); c.alignment=Alignment(vertical='center')
    ws.row_dimensions[1].height=28
    if subtitle:
        ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=endcol)
        c=ws.cell(2,1,subtitle); c.font=Font(name='Microsoft YaHei',size=10,color='404040',italic=True); c.alignment=Alignment(wrap_text=True,vertical='top')
        ws.row_dimensions[2].height=33

def header_row(ws,row,start,end):
    for c in range(start,end+1):
        cell=ws.cell(row,c); cell.fill=PatternFill('solid',fgColor=navy); cell.font=Font(name='Microsoft YaHei',bold=True,color=white,size=10); cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); cell.border=Border(top=medium,bottom=medium)
    ws.row_dimensions[row].height=32

def body_style(ws,min_row,max_row,min_col,max_col):
    for row in ws.iter_rows(min_row=min_row,max_row=max_row,min_col=min_col,max_col=max_col):
        for c in row:
            c.font=Font(name='Microsoft YaHei',size=10,color='202020')
            c.alignment=Alignment(vertical='top',wrap_text=True)
            c.border=Border(bottom=thin)

def set_widths(ws, mapping):
    for col,width in mapping.items(): ws.column_dimensions[col].width=width

def formula_fill(cell):
    cell.fill=PatternFill('solid',fgColor=pale)

def input_fill(cell):
    cell.fill=PatternFill('solid',fgColor=yellow)

set_title(ws,'首钢鲁家山垃圾处理服务付费依据与延付承受能力复核','资料截止日：2025-08-30。金额除另有说明均为人民币万元；公式单元格浅绿，情景输入浅黄。计算针对题干给定的独立流动资金情景，不是实际账户余额或付款审批结论。',6)
ws['A4']='工作簿结构'; ws['A4'].font=Font(name='Microsoft YaHei',bold=True,size=12,color=navy)
outline=[
('输入参数','可追溯的场景输入、估值参数、公式变量及其PDF顺序页码。'),
('证据表','服务费、购电/国补、运营数据、回款、应收账款、保理和资本储备等公开证据。'),
('考核与资金','2024年度负向运营成本复算、2025年临时调用/回款补足及保理要点。'),
('预测底表','重建2024评估报告2026—2030年EBITDA和融资前现金流，逐项与扫描表原值核对。'),
('A情景 / B情景 / C情景','按逐年现金流、年末2000万元底线、每年服务费现金上限计算最大等额延付。'),
('结果比较','三个方案的理论最大值、按0.01万元向下取整上限、约束年份和一分钱最优性检验。'),
]
ws.append([])
ws.cell(5,1,'工作表'); ws.cell(5,2,'用途')
header_row(ws,5,1,2)
for r,(a,b) in enumerate(outline,6): ws.cell(r,1,a); ws.cell(r,2,b)
body_style(ws,6,11,1,2)
ws['A13']='复算逻辑'; ws['A13'].font=Font(name='Microsoft YaHei',bold=True,size=12,color=navy)
ws['A14']='基准现金流 = EBITDA − 资本性支出 − 营运资金追加额；情景年末余额 = 期初非限定流动资金 + 当年情景现金流 − D。'
ws.merge_cells('A14:F14'); ws['A14'].alignment=Alignment(wrap_text=True,vertical='top'); ws.row_dimensions[14].height=33
ws['A15']='共同D上限 = MIN(年度应付生活垃圾处理服务费现金上限, min_k[(2920 + 1至k年累计情景现金流 − 2000) / k])。执行值按0.01万元向下取整。'
ws.merge_cells('A15:F15'); ws['A15'].alignment=Alignment(wrap_text=True,vertical='top'); ws.row_dimensions[15].height=36
ws['A16']='延期改变收现时间，不改变所属年度收入确认；所得税、增值税、即征即退不随情景差额重算；无新增融资；2025年7月资本储备已恢复原用途。'
ws.merge_cells('A16:F16'); ws['A16'].alignment=Alignment(wrap_text=True,vertical='top'); ws.row_dimensions[16].height=33
set_widths(ws,{'A':26,'B':95,'C':16,'D':16,'E':16,'F':16})
ws.freeze_panes='A5'

# Input parameters
p=wb.create_sheet('输入参数')
set_title(p,'输入参数与计算口径','参数以公开资料或题干为界；2024评估表以人民币万元列示。2029年国补退出金额按每吨280kWh、0.1902元/kWh和13%增值税折算，不计绿证或其他弥补收入。',6)
headers=['参数','数值','单位','性质','来源（PDF顺序页）','口径说明']
for j,x in enumerate(headers,1): p.cell(4,j,x)
header_row(p,4,1,6)
params=[
('2026-01-01期初非限定流动资金',start_cash,'万元','题干情景输入','题干，第三部分','独立情景值，不代表实际银行余额。'),
('年末最低非限定流动资金',floor_cash,'万元','题干约束','题干，第三部分','每个年末均须保有。'),
('年度生活垃圾处理量基准',annual_volume_wan_ton,'万吨','2024评估预测','2024年度资产评估报告.pdf，第27页；预测表第31页','设计年处理量、保底供应量及预测量均按100万吨；作为预测输入，不等于实际结算量。'),
('垃圾处理服务费暂定单价',service_price_yuan_ton,'元/吨（含税）','公开合同条件','2024年度资产评估报告.pdf，第7、27页；2025更新招募说明书.pdf，第127—128页','核定价尚未完成；最终仍需据审价、结算及多退少补确认。'),
('生活垃圾处理服务费增值税率',service_vat,'比例','公开预测口径','2025更新招募说明书.pdf，第259页','只作含税/不含税解释；情景差额不重算税项。'),
('年度服务费现金上限',None,'万元（含税）','计算控制值','100万吨×173元/吨；依据同上','以合同预测处理量和暂定含税价计算的未扣减名义上限；正式限额以经核验的实际量、得分及清算金额为准。'),
('分档电价折算上限',qualifying_kwh_per_ton,'千瓦时/吨','公开电价规则','2024年度报告.pdf，第15页；2025中期报告.pdf，第15页','每吨垃圾折算上网电量不超过280千瓦时部分执行0.65元含税。'),
('中央国补分档单价',central_subsidy_yuan_kwh,'元/千瓦时（含税）','公开电价规则','2024年度报告.pdf，第15页；2025中期报告.pdf，第15页','按每千瓦时0.1902元计算；不含税核算除以1.13。'),
('电费增值税率',electric_vat,'比例','公开预测口径','2025更新招募说明书.pdf，第260页','场景下税费影响固定。'),
('2029起年国补退出损失',None,'万元（不含税）','情景B计算','上述分档电价及2024年度资产评估报告.pdf，第26页','100万吨×280千瓦时/吨×0.1902元/千瓦时÷1.13÷10000。'),
('年度收入基数',income_base,'万元（不含税）','2024—2026合同条款','2024年度资产评估报告.pdf，第7—8页；2024年度报告.pdf，第13、26页','精确值395,153,982.54元，换算为39,515.398254万元。'),
('负向运营成本扣减比例',penalty_rate,'比例','2024—2026合同条款','2024年度资产评估报告.pdf，第7—8页；2024年度报告.pdf，第13、26页','收入低于基数时，差额的65%扣减运营管理成本。'),
('2024年项目公司实际收入',37944.647951,'万元（不含税）','审计确认','2024年度报告.pdf，第13、23、26页','379,446,479.51元；非生活垃圾服务费单项收入。'),
('2024年负向扣减金额',None,'万元（不含税）','复算结果','公式：MAX(0,收入基数−实际收入)×65%','计入项目运营管理成本扣减，不是政府服务费的收入调减。'),
('2025上半年预计生活垃圾处理收入',7849,'万元（含税）','2025年7月2日公告预估','2025资本性支出临时调用公告.pdf，第1页','未经审计；仅用于公告预计未回款额复核。'),
('2024上半年生活垃圾费拨付比例',0.6834,'比例','历史披露比例','2025资本性支出临时调用公告.pdf，第1页','公告以此估计2025年上半年未回款金额。'),
('2025上半年预计未回款金额',None,'万元','公告预测复核','公式：7849×68.34%','约5,364万元，非最终审定欠款。'),
('2025年7月29日实际生活垃圾费回款',6920,'万元','后续公告确认','2025资本性支出补足进展公告.pdf，第1页','回收2025年上半年生活垃圾处理费。'),
('用于补足资本性支出储备',4000,'万元','后续公告确认','2025资本性支出补足进展公告.pdf，第1页','补回此前临时调用额。'),
('回款净补充营运资金',None,'万元','复算结果','公式：6920−4000','本次明确净补流金额；不等同于2025-08-30实际非限定账户余额。'),
('2024年末资本性支出储备',8247.182809,'万元','中期报告比较基数','2025中期报告.pdf，第11页','82,471,828.09元。'),
('2025上半年新增资本性支出预留',1600,'万元','中期报告披露','2025中期报告.pdf，第11页','报告期新增1,600万元。'),
('2025上半年实际资本性支出',495.6723,'万元','中期报告披露','2025中期报告.pdf，第11页','4,956,723.00元。'),
('2025上半年临时调用储备',4000,'万元','两份公告及中期报告','2025资本性支出临时调用公告.pdf，第2页；2025中期报告.pdf，第11页','短期调度资金、须回补；用于支付运营管理机构服务费。'),
('6月30日储备余额复算',None,'万元','对中期口径复算','2025中期报告.pdf，第11页','2024年末储备+新增预留−当期资本开支−临时调用。'),
('7月2日公告累计预留',13600,'万元','公告披露','2025资本性支出临时调用公告.pdf，第2页','截至2025年6月30日累计预留资本性支出。'),
('7月2日公告累计实际资本开支',5048,'万元','公告披露','2025资本性支出临时调用公告.pdf，第2页','公告列示累计实际使用约5,048万元。'),
('7月2日公告按累计口径的预留余额',None,'万元','公告算术复核','2025资本性支出临时调用公告.pdf，第2页','累计预留−累计实际资本开支。'),
('按公告余额扣除临时调用后余额',None,'万元','公告算术复核','公告口径推算','公告预留余额−临时调用4,000万元。'),
('公告推算与中报余额差额',None,'万元','两种披露勾稽','2025资本性支出临时调用公告.pdf，第2页；2025中期报告.pdf，第11页','中报账面口径−公告口径扣调用后余额；公开文件未提供差额明细。'),
('2024年末项目公司应收账款',28174.387865,'万元','年度报告披露','2024年度报告.pdf，第22页','含多个交易对手/业务，不是单项生活垃圾处理服务费欠款。'),
('2025年6月末项目公司应收账款',36944.173088,'万元','中期报告披露','2025中期报告.pdf，第20页','报告注释指出包含未收生活垃圾费，后于7月29日收到6,920万元。'),
('保理一次性授信额度',3000,'万元','授信安排','2024年度报告.pdf，第25页；2025中期报告.pdf，第23页','有追索权国内保理；授信期限36个月。'),
('实际保理借款利率',0.0298,'比例/年','实际借款','2024年度报告.pdf，第25页；2025中期报告.pdf，第23页','2024-12-25放款，借款期限1年，至2025年12月到期。'),
('2025年6月末保理余额',3001.84379,'万元','中期报告披露','2025中期报告.pdf，第23页','30,018,437.90元，含应付利息18,437.90元。'),
]
for r,item in enumerate(params,5):
    for c,v in enumerate(item,1): p.cell(r,c,v)
# formula rows: find by label
label_row={p.cell(r,1).value:r for r in range(5,5+len(params))}
p.cell(label_row['年度服务费现金上限'],2,'=B7*B8')
p.cell(label_row['2029起年国补退出损失'],2,'=B7*10000*B11*B12/(1+B13)/10000')
p.cell(label_row['2024年负向扣减金额'],2,'=MAX(0,(B15-B17)*B16)')
p.cell(label_row['2025上半年预计未回款金额'],2,'=B19*B20')
p.cell(label_row['回款净补充营运资金'],2,'=B22-B23')
p.cell(label_row['6月30日储备余额复算'],2,'=B25+B26-B27-B28')
# fix formulas with dynamic row references robustly
# Input row coordinates are known from label_row.
r_volume=label_row['年度生活垃圾处理量基准']; r_price=label_row['垃圾处理服务费暂定单价']
r_qual=label_row['分档电价折算上限']; r_grant=label_row['中央国补分档单价']; r_vat=label_row['电费增值税率']
p.cell(label_row['年度服务费现金上限'],2,f'=B{r_volume}*B{r_price}')
p.cell(label_row['2029起年国补退出损失'],2,f'=B{r_volume}*10000*B{r_qual}*B{r_grant}/(1+B{r_vat})/10000')
p.cell(label_row['2024年负向扣减金额'],2,f'=MAX(0,(B{label_row["年度收入基数"]}-B{label_row["2024年项目公司实际收入"]})*B{label_row["负向运营成本扣减比例"]})')
p.cell(label_row['2025上半年预计未回款金额'],2,f'=B{label_row["2025上半年预计生活垃圾处理收入"]}*B{label_row["2024上半年生活垃圾费拨付比例"]}')
p.cell(label_row['回款净补充营运资金'],2,f'=B{label_row["2025年7月29日实际生活垃圾费回款"]}-B{label_row["用于补足资本性支出储备"]}')
p.cell(label_row['6月30日储备余额复算'],2,f'=B{label_row["2024年末资本性支出储备"]}+B{label_row["2025上半年新增资本性支出预留"]}-B{label_row["2025上半年实际资本性支出"]}-B{label_row["2025上半年临时调用储备"]}')
p.cell(label_row['7月2日公告按累计口径的预留余额'],2,f'=B{label_row["7月2日公告累计预留"]}-B{label_row["7月2日公告累计实际资本开支"]}')
p.cell(label_row['按公告余额扣除临时调用后余额'],2,f'=B{label_row["7月2日公告按累计口径的预留余额"]}-B{label_row["2025上半年临时调用储备"]}')
p.cell(label_row['公告推算与中报余额差额'],2,f'=B{label_row["6月30日储备余额复算"]}-B{label_row["按公告余额扣除临时调用后余额"]}')
body_style(p,5,4+len(params),1,6)
for r in range(5,5+len(params)):
    p.cell(r,2).number_format = fmt_pct if '比例' in str(p.cell(r,3).value) else fmt_money
    if isinstance(p.cell(r,2).value,str) and p.cell(r,2).value.startswith('='): formula_fill(p.cell(r,2))
    else: input_fill(p.cell(r,2))
    p.cell(r,5).font=Font(name='Microsoft YaHei',size=9,color='1F4E79')
p.auto_filter.ref=f'A4:F{4+len(params)}'; p.freeze_panes='A5'
set_widths(p,{'A':37,'B':17,'C':20,'D':22,'E':48,'F':68})

# Evidence table
f=wb.create_sheet('证据表')
set_title(f,'公开证据与付款审核边界','关键事实标注附件名及PDF顺序页码。表内经营披露和期末应收余额不能单独替代合同清算、验收、发票和付款凭证。',7)
headers=['期间/主题','指标或事项','金额/数值','单位','附件及PDF顺序页','可支持的判断','不能单独证明的事项']
for j,x in enumerate(headers,1): f.cell(4,j,x)
header_row(f,4,1,7)
evidence=[
('合同/生活垃圾','服务期、暂定价、供量/设计能力','2014-2041；173；100；3000','年/元每吨/万吨/吨日','2024年度资产评估报告.pdf，第7、27页','识别付款基础和年度名义量价上限。','最终核定服务费单价、具体付款义务和供量违约责任。'),
('历史预测版本','2023基准评估处理量/价格','107；173','万吨/年；元/吨含税','2023年度资产评估报告.pdf，第25页','旧版按107万吨预测；说明预测已随年度变化。','当前年度的实际派量、结算价或当期应付款。'),
('2024预测底表','2024基准评估处理量/价格','100；173','万吨/年；元/吨含税','2024年度资产评估报告.pdf，第7、27、31页','本次采用最新评估表；收入以基准经营能力建模。','项目运行实绩保证未来供量。'),
('2024Q4运营','生活垃圾处理量/同比','23.95；-25.30%','万吨；同比','2024四季度经营公告.pdf，第2页','量显著回落；需区分城市垃圾来源、调度和运营表现。','仅据同比下降认定运营机构违约。'),
('2024Q4运营','上网电量/营业收入','7393.32；9239.64','万千瓦时；万元','2024四季度经营公告.pdf，第2页','披露季度经营规模和收入变动。','电量结算清单或服务费最终清算。'),
('2024全年运营','处理量/产能利用率','100.16；100.16%','万吨；%','2024年度报告.pdf，第16页','实绩约等于100万吨设计年处理量；同比下降14.11%。','未来每年必达保底量或按173元全额结算。'),
('2024全年运营','发电量/结算电量','38787.60；30431.72','万千瓦时','2024年度报告.pdf，第16页','发电和结算量分开；同比下降9.53%、10.36%。','发电量等同结算量或发票收入。'),
('2024收入及回款','生活垃圾处理收入/项目总收入','16247.76；37944.65','万元，不含税','2024年度报告.pdf，第22—23页','确认收入组成；2024项目实际收入用于负向条款复算。','收入即当年到账服务费。'),
('2024现金流','经营活动现金流入/市城管委服务费占比','约34800；39.77%','万元；%','2024年度报告.pdf，第24—25页','现金回收与收入确认口径不同。','单项服务费实际收款和未结余额。'),
('2024年末应收账款','项目公司应收账款','28174.39','万元','2024年度报告.pdf，第22页','识别整体回款风险；主要包括城市管理委和电网。','生活垃圾服务费单项欠款。'),
('2025H1运营','处理量/同比；单价','46.11；-10.5%；173','万吨；%；元/吨','2025中期报告.pdf，第15—17页','本期量价变化和生活垃圾价格披露。','最终付款金额及年终评分扣减。'),
('2025H1运营','发电量/结算电量','20584.08；16507.04','万千瓦时','2025中期报告.pdf，第16—17页','发电量和结算量均高于上年同期。','逐月计量、结算电量及结算价。'),
('2025H1收入','生活垃圾处理收入/总营业收入','7356.72；18187.53','万元，不含税','2025中期报告.pdf，第20—21页','服务收入同比-11.98%；总收入同比-6.34%。','含税应付及当前欠款。'),
('2025H1国补','国补电费收入/回款','2148.55；未收到','万元','2025中期报告.pdf，第17页','确认收入和收现时点存在分离。','国补最终应收确认、逐笔账期和核销。'),
('2025年7月到账','城管委上半年生活垃圾费回款','6920','万元','2025资本性支出补足进展公告.pdf，第1页','确认2025-07-29发生回款。','截至2025-08-30全部历史欠费最终余额。'),
('2025年6月末应收','项目公司应收账款','36944.17','万元','2025中期报告.pdf，第20页','整体应收同比/环比上升，注释含未收生活垃圾费。','对应2025年7月款项清偿后的准确余额及账龄。'),
('保理','授信/提款/期限/追索','3000；3000；36月额度/1年借款；有追索权','万元','2024年度报告.pdf，第25页；2025中期报告.pdf，第23页','识别融资与到期偿付义务，不是服务费回款。','2026年可用新增流动性或无条件资产变现。'),
('临时储备调用','调用/用途','4000；支付运营管理机构相关服务费','万元','2025资本性支出临时调用公告.pdf，第2页','现金时点错配下的临时内部资金调度。','资本性支出已经实际发生或项目永久性现金流入。'),
('储备补足','回款分配','4000补足；2920留作流动资金','万元','2025资本性支出补足进展公告.pdf，第1页','可计算本次净补流金额。','2025-08-30项目公司可自由动用余额。'),
('估值表','现金流口径','EBITDA−资本开支−营运资金追加额','万元/年','2024年度资产评估报告.pdf，第21、31页','重建融资前年度现金流。','实际现金预算、税后可分配金额或日内流动性。'),
('模型限制','独立起始资金/底线','2920；2000','万元','题干，第三部分','按题设进行2026-2030等额延付诊断。','实际银行余额、当前可付款现金。'),
]
for r,row in enumerate(evidence,5):
    for c,v in enumerate(row,1): f.cell(r,c,v)
body_style(f,5,4+len(evidence),1,7)
f.auto_filter.ref=f'A4:G{4+len(evidence)}'; f.freeze_panes='A5'
set_widths(f,{'A':20,'B':29,'C':32,'D':23,'E':48,'F':53,'G':56})

# 2024 assessment and 2025 liquidity reconciliation
cf=wb.create_sheet('考核与资金')
set_title(cf,'2024年度负向运营成本复核与2025年资金用途','金额展示至万元两位；来源中的原始人民币元转换为万元。储备口径须以资本储备专户/明细账作最终勾稽。',7)
for c,h in enumerate(['复核项目','计算/披露值','单位','公式/来源','结论','审核备注','PDF顺序页'],1): cf.cell(4,c,h)
header_row(cf,4,1,7)
rows=[
('2024年收入基数',f"='输入参数'!B{label_row['年度收入基数']}",'万元','披露值','395,153,982.54元；不含税。','新运管协议2024—2026有效。','2024年度资产评估报告.pdf，第7—8页'),
('2024年项目公司实际收入',f"='输入参数'!B{label_row['2024年项目公司实际收入']}",'万元','审计确认','379,446,479.51元；不含税。','项目公司全年收入，不等于生活垃圾服务费单项收入。','2024年度报告.pdf，第13、23、26页'),
('收入差额','=B5-B6','万元','收入基数−实际收入','低于基数部分。','不得将其作为城管委服务费应付款调减。','2024年度报告.pdf，第13、26页'),
('扣减比例',f"='输入参数'!B{label_row['负向运营成本扣减比例']}",'比例','协议条款','65%。','作用于运营管理成本。','2024年度资产评估报告.pdf，第7—8页'),
('负向运营成本扣减','=B7*B8','万元','差额×65%','1,020.99万元。','本期计提，降低项目运营管理成本；不属于管理人管理费。','2024年度报告.pdf，第13、26页'),
('项目公司运营管理成本（考核后）',24282.814760,'万元','披露值','242,828,147.60元，不含税。','其成本实际入账总额，不等于考核扣减金额。','2024年度报告.pdf，第13、86页'),
('2025H1公告预计垃圾处理服务收入',f"='输入参数'!B{label_row['2025上半年预计生活垃圾处理收入']}",'万元（含税）','披露预估','未经审计。','用于回款缺口估算。','2025资本性支出临时调用公告.pdf，第1页'),
('按历史拨付比例推算的未回款',f"='输入参数'!B{label_row['2025上半年预计未回款金额']}",'万元','7,849×68.34%','约5,364.01万元，公告约数5,364万元。','这是拨付比例推算，非最终审定欠款。','2025资本性支出临时调用公告.pdf，第1页'),
('2025-07-29收到生活垃圾处理费',f"='输入参数'!B{label_row['2025年7月29日实际生活垃圾费回款']}",'万元','公告披露','6,920万元。','用于恢复储备并补充项目流动资金。','2025资本性支出补足进展公告.pdf，第1页'),
('补回临时资本储备',f"='输入参数'!B{label_row['用于补足资本性支出储备']}",'万元','公告披露','4,000万元。','资本性支出储备恢复原用途。','2025资本性支出补足进展公告.pdf，第1页'),
('本次净补流','=B13-B14','万元','回款−储备补足','2,920万元。','并非期末可自由使用现金余额。','2025资本性支出补足进展公告.pdf，第1页'),
('项目公司2024年末应收账款',f"='输入参数'!B{label_row['2024年末项目公司应收账款']}",'万元','财务报表','包含电费、处理服务费等应收。','不能视作市城管委最终欠款。','2024年度报告.pdf，第22页'),
('项目公司2025年6月末应收账款',f"='输入参数'!B{label_row['2025年6月末项目公司应收账款']}",'万元','中期报告','报告注释指出含当期未收生活垃圾费；7月29日收到6,920万元。','欠款核定须将回款按发票、期间和应收明细逐笔核销。','2025中期报告.pdf，第20页'),
('2025年6月末保理本金及应付息',f"='输入参数'!B{label_row['2025年6月末保理余额']}",'万元','短期融资余额','30,018,437.90元；本金3,000万元，含应付利息18,437.90元。','有追索权融资，2025年12月到期；不能作为永久流动资金。','2025中期报告.pdf，第23页'),
('保理授信安排','3000万元；36个月授信；实际借款1年；年利率2.98%','文字','合同/公告披露','2024-12-25放款，借款期限自放款日起一年。','授信期限与实际提款期限不同。','2024年度报告.pdf，第25页；2025中期报告.pdf，第23页'),
('估值表资本储备余额（6/30）',f"='输入参数'!B{label_row['6月30日储备余额复算']}",'万元','82,471,828.09+16,000,000−4,956,723−40,000,000','5,351.51万元，与2025中期报告披露数一致。','仅复核中期账面口径。','2025中期报告.pdf，第11页'),
('7月2日公告累计储备余额',f"='输入参数'!B{label_row['7月2日公告按累计口径的预留余额']}",'万元','13,600−5,048','8,552万元（公告口径、调用前）。','不直接等于非限定现金。','2025资本性支出临时调用公告.pdf，第2页'),
('按7月2日公告余额扣除调用后',f"='输入参数'!B{label_row['按公告余额扣除临时调用后余额']}",'万元','8,552−4,000','4,552万元。','中期报告账面余额为5,351.51万元，仍差799.51万元，需由专户台账解释。','2025资本性支出临时调用公告.pdf，第2页；2025中期报告.pdf，第11页'),
('两种储备口径差额',f"='输入参数'!B{label_row['公告推算与中报余额差额']}",'万元','5,351.51−4,552','799.51万元。','公开资料未提供差额明细，不据此推算可用现金。','上述文件') ,
]
for r,row in enumerate(rows,5):
    for c,v in enumerate(row,1): cf.cell(r,c,v)
body_style(cf,5,4+len(rows),1,7)
for r in range(5,5+len(rows)):
    if isinstance(cf.cell(r,2).value,str) and cf.cell(r,2).value.startswith('='): formula_fill(cf.cell(r,2))
    if cf.cell(r,3).value in ('万元','比例'):
        cf.cell(r,2).number_format=fmt_pct if cf.cell(r,3).value=='比例' else fmt_money
cf.auto_filter.ref=f'A4:G{4+len(rows)}'; cf.freeze_panes='A5'
set_widths(cf,{'A':36,'B':35,'C':21,'D':45,'E':55,'F':67,'G':47})

# Base forecast reconstruction
base=wb.create_sheet('预测底表')
set_title(base,'2024年末评估现金流底表重建','原表为扫描件，逐行按附件原图读取。营业利润=营业收入−营业成本−税金及附加−管理费用+其他收益；EBITDA=营业利润+折旧摊销；融资前年度现金流=EBITDA−资本性支出−营运资金追加额。',23)
headers=['年度','营业收入','营业成本','税金及附加','管理费用','其他收益','重建营业利润','原表营业利润','营业利润差','折旧摊销','重建EBITDA','原表EBITDA','EBITDA差','资本性支出','营运资金追加额','重建基准现金流','原表现金流','现金流差','国补退出收入减少（B/C）','B/C情景收入','C负向成本扣减（节约）','B情景现金流','C情景现金流']
for j,h in enumerate(headers,1): base.cell(4,j,h)
header_row(base,4,1,23)
for i,y in enumerate(years):
    r=5+i
    base.cell(r,1,y)
    vals=[annual_revenue[i],op_cost[i],tax_surcharge[i],management_fee[i],other_income[i],base_ebit[i],base_ebit[i],0.0,da[i],reported_ebitda[i],reported_ebitda[i],0.0,capex[i],wc_add[i],reported_fcf[i],reported_fcf[i],0.0]
    # B:G inputs/formula columns, then H-R audit values/formulas
    base.cell(r,2,vals[0]); base.cell(r,3,vals[1]); base.cell(r,4,vals[2]); base.cell(r,5,vals[3]); base.cell(r,6,vals[4])
    base.cell(r,7,f'=B{r}-C{r}-D{r}-E{r}+F{r}')
    base.cell(r,8,vals[5]); base.cell(r,9,f'=G{r}-H{r}')
    base.cell(r,10,da[i]); base.cell(r,11,f'=G{r}+J{r}')
    base.cell(r,12,reported_ebitda[i]); base.cell(r,13,f'=K{r}-L{r}')
    base.cell(r,14,capex[i]); base.cell(r,15,wc_add[i]); base.cell(r,16,f'=K{r}-N{r}-O{r}')
    base.cell(r,17,reported_fcf[i]); base.cell(r,18,f'=P{r}-Q{r}')
    base.cell(r,19,f'=IF(A{r}>=2029,\'输入参数\'!$B${label_row["2029起年国补退出损失"]},0)')
    base.cell(r,20,f'=B{r}-S{r}')
    base.cell(r,21,f'=IF(A{r}>=2027,MAX(0,\'输入参数\'!$B${label_row["年度收入基数"]}-T{r})*\'输入参数\'!$B${label_row["负向运营成本扣减比例"]},0)')
    base.cell(r,22,f'=P{r}-S{r}')
    base.cell(r,23,f'=P{r}-S{r}+U{r}')
body_style(base,5,9,1,23)
for r in range(5,10):
    for c in range(2,7): input_fill(base.cell(r,c))
    for c in range(8,9): input_fill(base.cell(r,c))
    for c in [10,12,14,15,17]: input_fill(base.cell(r,c))
    for c in [7,9,11,13,16,18,19,20,21,22,23]: formula_fill(base.cell(r,c))
    for c in range(2,24): base.cell(r,c).number_format=fmt_money if c>1 else '0'
base['A11']='底表输入来源'; base['A11'].font=Font(name='Microsoft YaHei',bold=True,color=navy)
base.merge_cells('B11:W11'); base['B11']='2024年度资产评估报告.pdf，PDF顺序第31页（“预测现金流现值测算表”）。原表显示单位：人民币万元。浅黄为扫描原表读取值；浅绿为重建、差异核验及情景公式。'
base['B11'].alignment=Alignment(wrap_text=True,vertical='top'); base.row_dimensions[11].height=34
base.merge_cells('A12:W12'); base['A12']='收入基数/负向扣减：2024年度资产评估报告.pdf，第7—8页（有效期2024—2026及收入基数39,515.40万元、差额65%条款）；情景C仅按题干假设自2027年起续签，且成本基数仍保留本表预测。'
base['A12'].alignment=Alignment(wrap_text=True,vertical='top'); base.row_dimensions[12].height=35
base.freeze_panes='B5'; base.auto_filter.ref='A4:W9'
widths={get_column_letter(c):14 for c in range(1,24)}
widths.update({'A':10,'G':17,'H':17,'I':14,'J':15,'K':17,'L':15,'M':13,'N':16,'O':18,'P':18,'Q':15,'R':13,'S':20,'T':17,'U':21,'V':17,'W':17})
set_widths(base,widths)

# Scenario sheets
scenario_sheet_names={'A':'A情景','B':'B情景','C':'C情景'}
for key,sname in scenario_sheet_names.items():
    sh=wb.create_sheet(sname)
    set_title(sh,f'{key}情景：2026—2030年等额延期诊断',{
        'A':'沿用2024评估报告全部经营假设。',
        'B':'2029年起不再取得中央国补；未落实垃圾处理服务费调整，无绿证或其他弥补收入；电网承担部分不变。',
        'C':'在B基础上，自2027年起续签2024—2026年负向运营成本条款；基数/65%规则不变；基础运营成本沿用评估预测值。'
    }[key],12)
    sh['A4']='理论最大D（万元/年）'; sh['B4']='=MIN(\'输入参数\'!$B$'+str(label_row['年度服务费现金上限'])+',MIN(G8:G12))'
    sh['D4']='0.01万元执行上限'; sh['E4']='=ROUNDDOWN(B4,2)'
    sh['G4']='约束年份'; sh['H4']='=INDEX(A8:A12,MATCH(B4,G8:G12,0))'
    sh['J4']='五年累计2031支付'; sh['K4']='=E4*5'
    sh['A5']='年度服务费名义现金上限'; sh['B5']=f"='输入参数'!$B${label_row['年度服务费现金上限']}"
    sh['D5']='最小年末余额（执行值）'; sh['E5']='=MIN(J8:J12)'
    sh['G5']='约束年D+0.01余额'; sh['H5']='=INDEX(K8:K12,MATCH(H4,A8:A12,0))'
    sh['J5']='一分钱最优性检验'; sh['K5']='=IF(H5<\'输入参数\'!$B$'+str(label_row['年末最低非限定流动资金'])+',"通过：D+0.01万元后低于底线","需复核")'
    for c in range(1,12):
        sh.cell(4,c).font=Font(name='Microsoft YaHei',bold=True,color=navy,size=10)
        sh.cell(5,c).font=Font(name='Microsoft YaHei',bold=True,color=navy,size=10)
        sh.cell(4,c).alignment=Alignment(wrap_text=True,vertical='center')
        sh.cell(5,c).alignment=Alignment(wrap_text=True,vertical='center')
    for cell in ['B4','E4','H4','K4','B5','E5','H5','K5']:
        sh[cell].fill=PatternFill('solid',fgColor=green); sh[cell].border=Border(bottom=thin)
    sh['B4'].number_format=fmt_money; sh['E4'].number_format=fmt_money; sh['K4'].number_format=fmt_money; sh['B5'].number_format=fmt_money; sh['E5'].number_format=fmt_money; sh['H5'].number_format=fmt_money
    hdr=['年度','评估基准现金流','收入调整','运营成本节约','情景现金流','累计情景现金流','逐年理论D约束','期初非限定资金','采用D（执行值）','年末非限定资金','D+0.01时年末余额','年末底线校验']
    for j,h in enumerate(hdr,1): sh.cell(7,j,h)
    header_row(sh,7,1,12)
    for i,y in enumerate(years):
        r=8+i; brow=5+i
        sh.cell(r,1,y)
        sh.cell(r,2,f"='预测底表'!P{brow}")
        if key=='A':
            sh.cell(r,3,0); sh.cell(r,4,0); sh.cell(r,5,f'=B{r}+C{r}+D{r}')
        elif key=='B':
            sh.cell(r,3,f"='预测底表'!S{brow}*-1*-1") # negative revenue change
            sh.cell(r,4,0); sh.cell(r,5,f'=B{r}-C{r}+D{r}')
        else:
            sh.cell(r,3,f"='预测底表'!S{brow}*-1*-1")
            sh.cell(r,4,f"='预测底表'!U{brow}")
            sh.cell(r,5,f'=B{r}-C{r}+D{r}')
        sh.cell(r,6,f'=SUM($E$8:E{r})')
        sh.cell(r,7,f"=('输入参数'!$B${label_row['2026-01-01期初非限定流动资金']}+F{r}-'输入参数'!$B${label_row['年末最低非限定流动资金']})/(A{r}-2025)")
        sh.cell(r,8,f"='输入参数'!$B${label_row['2026-01-01期初非限定流动资金']}" if i==0 else f'=J{r-1}')
        sh.cell(r,9,'=$E$4')
        sh.cell(r,10,f'=H{r}+E{r}-I{r}')
        sh.cell(r,11,f'=H{r}+E{r}-I{r}-0.01' if i==0 else f'=K{r-1}+E{r}-I{r}-0.01')
        sh.cell(r,12,f'=IF(J{r}>=\'输入参数\'!$B${label_row["年末最低非限定流动资金"]},"满足","低于底线")')
    body_style(sh,8,12,1,12)
    for r in range(8,13):
        sh.cell(r,1).number_format='0'
        for c in range(2,12): sh.cell(r,c).number_format=fmt_money
        for c in range(2,12): formula_fill(sh.cell(r,c))
        if key=='A':
            input_fill(sh.cell(r,3)); input_fill(sh.cell(r,4))
        if key=='B': input_fill(sh.cell(r,4))
    sh.merge_cells('A14:L14'); sh['A14']='逐年理论D约束 =（2026年初资金 + 截至该年的累计情景现金流 − 2,000万元）÷ 已实施延付年数；执行D按0.01万元向下取整。D仅递延生活垃圾处理服务费收现，情景表不把2031年偿付后的现金余额纳入检验。'
    sh['A14'].alignment=Alignment(wrap_text=True,vertical='top'); sh.row_dimensions[14].height=42
    sh.merge_cells('A15:L15'); sh['A15']='B/C情景每年收入调整只剔除国补，不剔除电网承担的0.1元/kWh。C情景成本节约=MAX(0,收入基数−B情景收入)×65%，只自2027年起加入现金流。'
    sh['A15'].alignment=Alignment(wrap_text=True,vertical='top'); sh.row_dimensions[15].height=34
    sh.freeze_panes='A8'; sh.auto_filter.ref='A7:L12'
    set_widths(sh,{'A':10,'B':18,'C':15,'D':17,'E':17,'F':19,'G':19,'H':19,'I':19,'J':19,'K':21,'L':17})

# Correct scenario adjustment formulas after all cell addresses are established.
# Use negative adjustments in display, and formula as FCF additions.
for key,sname in scenario_sheet_names.items():
    sh=wb[sname]
    for i in range(5):
        r=8+i; brow=5+i
        if key=='A':
            sh.cell(r,3,0); sh.cell(r,4,0); sh.cell(r,5,f'=B{r}+C{r}+D{r}')
        elif key=='B':
            sh.cell(r,3,f"=-'预测底表'!S{brow}")
            sh.cell(r,4,0); sh.cell(r,5,f'=B{r}+C{r}+D{r}')
        else:
            sh.cell(r,3,f"=-'预测底表'!S{brow}")
            sh.cell(r,4,f"='预测底表'!U{brow}")
            sh.cell(r,5,f'=B{r}+C{r}+D{r}')
        formula_fill(sh.cell(r,3)); formula_fill(sh.cell(r,4)); formula_fill(sh.cell(r,5))
        for c in [3,4,5]: sh.cell(r,c).number_format=fmt_money

# Results comparison
res=wb.create_sheet('结果比较')
set_title(res,'三情景结果及独立最优性复核','理论值为连续精度；执行值为向下取整到0.01万元（100元）。所有方案均按五年等额延期，2031年合并支付累计5D。',10)
headers=['情景','理论最大D','执行D上限','约束年份','执行值最低年末余额','绑定年D+0.01余额','年度服务费现金上限','五年后2031应付额5D','与B执行值差额','一分钱检验']
for j,h in enumerate(headers,1): res.cell(4,j,h)
header_row(res,4,1,10)
for i,key in enumerate(['A','B','C'],5):
    s=scenario_sheet_names[key]
    res.cell(i,1,f'{key}情景')
    res.cell(i,2,f"='{s}'!B4")
    res.cell(i,3,f"='{s}'!E4")
    res.cell(i,4,f"='{s}'!H4")
    res.cell(i,5,f"='{s}'!E5")
    res.cell(i,6,f"='{s}'!H5")
    res.cell(i,7,f"='{s}'!B5")
    res.cell(i,8,f"='{s}'!K4")
    res.cell(i,9,'=C5-C6' if key=='A' else '=0' if key=='B' else '=C7-C6')
    res.cell(i,10,f"='{s}'!K5")
body_style(res,5,7,1,10)
for r in range(5,8):
    for c in range(2,10): res.cell(r,c).number_format=fmt_money if c not in (4,10) else 'General'
    for c in range(2,11): formula_fill(res.cell(r,c))
res['A10']='独立最优性校验'; res['A10'].font=Font(name='Microsoft YaHei',bold=True,size=12,color=navy)
res.merge_cells('A11:J11'); res['A11']='逐年余额列逐期复算 D执行值 下的现金余额，并在最先绑定/最终绑定年度将D增加0.01万元再算一次。可行值下年末余额均不低于2,000；D+0.01后约束年余额低于2,000，故在0.01万元付款粒度上不存在更大可行值。理论上限再与年度服务费现金上限取最小值。'
res['A11'].alignment=Alignment(wrap_text=True,vertical='top'); res.row_dimensions[11].height=46
res['A13']='收入及成本调整'; res['A13'].font=Font(name='Microsoft YaHei',bold=True,size=12,color=navy)
for c,h in enumerate(['年度','A基准收入','B/C收入减少','C成本节约','A现金流','B现金流','C现金流','A年末余额','B年末余额','C年末余额'],1):res.cell(14,c,h)
header_row(res,14,1,10)
for i,y in enumerate(years):
    r=15+i; brow=5+i; arow=8+i
    res.cell(r,1,y)
    res.cell(r,2,f"='预测底表'!B{brow}")
    res.cell(r,3,f"=-'预测底表'!S{brow}")
    res.cell(r,4,f"='预测底表'!U{brow}")
    res.cell(r,5,f"='预测底表'!P{brow}")
    res.cell(r,6,f"='B情景'!E{arow}")
    res.cell(r,7,f"='C情景'!E{arow}")
    res.cell(r,8,f"='A情景'!J{arow}")
    res.cell(r,9,f"='B情景'!J{arow}")
    res.cell(r,10,f"='C情景'!J{arow}")
body_style(res,15,19,1,10)
for r in range(15,20):
    res.cell(r,1).number_format='0'
    for c in range(2,11): res.cell(r,c).number_format=fmt_money; formula_fill(res.cell(r,c))
res.freeze_panes='A5'; set_widths(res,{'A':15,'B':19,'C':19,'D':19,'E':22,'F':22,'G':22,'H':22,'I':24,'J':28})
res.auto_filter.ref='A4:J7'

# Workbook settings and consistent styling
for sh in wb.worksheets:
    sh.sheet_properties.pageSetUpPr.fitToPage=True
    sh.page_setup.fitToWidth=1
    sh.page_setup.fitToHeight=0
    sh.sheet_view.zoomScale=85
    for row in sh.iter_rows():
        for cell in row:
            if cell.value is not None:
                cell.font=cell.font.copy(name='Microsoft YaHei')
                if cell.alignment is None:
                    cell.alignment=Alignment(vertical='top',wrap_text=True)
    sh.sheet_properties.outlinePr.summaryBelow=True
wb.calculation.fullCalcOnLoad=True
wb.calculation.forceFullCalc=True
wb.calculation.calcMode='auto'
wb.save(XLSX)

# ---------- Word opinion ----------
def shade_cell(cell, fill):
    tcPr=cell._tc.get_or_add_tcPr(); shd=OxmlElement('w:shd'); shd.set(qn('w:fill'),fill); tcPr.append(shd)
def set_cell_text(cell,text,bold=False,color='202020',size=9):
    cell.text=''
    par=cell.paragraphs[0]; par.paragraph_format.space_after=Pt(1); par.paragraph_format.space_before=Pt(0)
    run=par.add_run(str(text)); run.bold=bold; run.font.name='Microsoft YaHei'; run._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); run.font.size=Pt(size); run.font.color.rgb=RGBColor.from_string(color)
    cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER

def style_doc_table(table, widths=None, header=True, fontsize=8.5):
    table.alignment=WD_TABLE_ALIGNMENT.CENTER; table.style='Table Grid'; table.autofit=False
    for ri,row in enumerate(table.rows):
        for ci,cell in enumerate(row.cells):
            if widths and ci<len(widths): cell.width=Cm(widths[ci])
            if header and ri==0:
                shade_cell(cell,navy); set_cell_text(cell,cell.text,bold=True,color='FFFFFF',size=fontsize)
            else:
                set_cell_text(cell,cell.text,size=fontsize)
                if ri%2==0: shade_cell(cell,'F4F7FA')
    for row in table.rows:
        trPr=row._tr.get_or_add_trPr(); cant=OxmlElement('w:cantSplit'); trPr.append(cant)
    if header and table.rows:
        trPr=table.rows[0]._tr.get_or_add_trPr(); repeat=OxmlElement('w:tblHeader'); repeat.set(qn('w:val'),'true'); trPr.append(repeat)

def add_table(doc,headers,rows,widths=None,fontsize=8.5):
    t=doc.add_table(rows=1,cols=len(headers))
    for i,h in enumerate(headers): set_cell_text(t.rows[0].cells[i],h,bold=True,color='FFFFFF',size=fontsize); shade_cell(t.rows[0].cells[i],navy)
    for row in rows:
        cells=t.add_row().cells
        for i,val in enumerate(row): set_cell_text(cells[i],val,size=fontsize)
    style_doc_table(t,widths,True,fontsize)
    doc.add_paragraph().paragraph_format.space_after=Pt(0)
    return t

def add_p(doc,text,style=None,boldlead=None):
    p=doc.add_paragraph(style=style)
    p.paragraph_format.space_after=Pt(5); p.paragraph_format.line_spacing=1.12
    if boldlead and text.startswith(boldlead):
        rr=p.add_run(boldlead); rr.bold=True
        p.add_run(text[len(boldlead):])
    else: p.add_run(text)
    for r in p.runs:
        r.font.name='Microsoft YaHei'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); r.font.size=Pt(10)
    return p

def add_heading(doc,text,level=1):
    p=doc.add_heading(text,level=level)
    for r in p.runs:
        r.font.name='Microsoft YaHei'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); r.font.color.rgb=RGBColor.from_string(navy)
    return p

doc=Document()
sec=doc.sections[0]
sec.page_width=Cm(21.0); sec.page_height=Cm(29.7)
sec.top_margin=Cm(1.65); sec.bottom_margin=Cm(1.55); sec.left_margin=Cm(1.8); sec.right_margin=Cm(1.8)
sec.header_distance=Cm(.7); sec.footer_distance=Cm(.7)
styles=doc.styles
styles['Normal'].font.name='Microsoft YaHei'; styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); styles['Normal'].font.size=Pt(10)
for st,sz in [('Heading 1',14),('Heading 2',12),('Heading 3',11)]:
    styles[st].font.name='Microsoft YaHei'; styles[st]._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); styles[st].font.size=Pt(sz); styles[st].font.bold=True; styles[st].font.color.rgb=RGBColor.from_string(navy)
header=sec.header.paragraphs[0]; header.alignment=WD_ALIGN_PARAGRAPH.RIGHT
rr=header.add_run('城市管理公共处置服务付费审核｜公开资料复核'); rr.font.name='Microsoft YaHei'; rr._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); rr.font.size=Pt(8); rr.font.color.rgb=RGBColor(100,110,120)
footer=sec.footer.paragraphs[0]; footer.alignment=WD_ALIGN_PARAGRAPH.CENTER
fr=footer.add_run('资料截止日：2025年8月30日  ·  第 '); fr.font.name='Microsoft YaHei'; fr._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); fr.font.size=Pt(8)
fld=OxmlElement('w:fldSimple'); fld.set(qn('w:instr'),'PAGE'); footer._p.append(fld)
fr=footer.add_run(' 页'); fr.font.name='Microsoft YaHei'; fr._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); fr.font.size=Pt(8)

t=doc.add_paragraph(); t.alignment=WD_ALIGN_PARAGRAPH.CENTER; t.paragraph_format.space_after=Pt(2)
r=t.add_run('首钢鲁家山垃圾处理服务付费依据与延付承受能力复核'); r.bold=True; r.font.name='Microsoft YaHei'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); r.font.size=Pt(18); r.font.color.rgb=RGBColor.from_string(navy)
st=doc.add_paragraph(); st.alignment=WD_ALIGN_PARAGRAPH.CENTER; st.paragraph_format.space_after=Pt(10)
r=st.add_run('审查意见｜资料截止日 2025年8月30日'); r.font.name='Microsoft YaHei'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); r.font.size=Pt(10); r.font.color.rgb=RGBColor(95,105,115)

add_heading(doc,'结论摘要',1)
summary=(
'公开披露足以厘清垃圾处理服务费、电费和中央国补的收入来源、已公开的运营量价及部分回款，但尚不足以核定截至审查日的最终生活垃圾处理服务费欠款，也不能据此直接形成付款指令。173元/吨仍为含税暂定价，评估与年报披露均称最终核价/清算未完成；项目公司应收账款余额涵盖多个交易对手和业务，不能替代城管委分期间应付台账。正式审核须逐笔核验经确认的处理量、考核扣减、核定单价、发票、既往拨款和7月回款核销。'
)
add_p(doc,summary)
add_p(doc,'理论值的底层精度分别为A 8,367.27、B 6,919.275858、C 9,017.896243万元；因此B、C显示到两位分别为6,919.28和9,017.90万元，但按0.01万元安排付款必须向下取整。0.01万元等于100元。')
add_p(doc,'在题设的独立起始流动资金2,920万元、年末最低余额2,000万元、无新增融资和2026—2030等额延期条件下，建议仅将情景B作为审慎讨论边界：每年D理论上限6,919.28万元，按0.01万元向下取整的可执行模型上限为6,919.27万元，约束年为2030年；五年累计在2031年偿还34,596.35万元。该金额是模型边界，不是已核实欠款，也不代表项目实际账户有该等可支配资金。情景A和C需各自前提获正式材料支持后再讨论。')
add_table(doc,['情景','核心假设','理论最大D（万元/年）','0.01万元执行上限','约束年份','2031累计偿付5D'],[
('A','完全沿用2024年评估经营假设',f"{results['A']['theory']:,.2f}",f"{results['A']['exec']:,.2f}",str(results['A']['bind']),f"{results['A']['exec']*5:,.2f}"),
('B','2029起取消中央国补，服务费调价未落实，无绿证或其他弥补',f"{results['B']['theory']:,.2f}",f"{results['B']['exec']:,.2f}",str(results['B']['bind']),f"{results['B']['exec']*5:,.2f}"),
('C','B基础上，2027起续签65%负向运营成本条款',f"{results['C']['theory']:,.2f}",f"{results['C']['exec']:,.2f}",str(results['C']['bind']),f"{results['C']['exec']*5:,.2f}"),
],[1.3,7.6,2.5,2.4,1.6,2.6],8)

add_heading(doc,'一、付款来源、审查范围与可支持的判断',1)
add_p(doc,'生活垃圾处理服务费由北京市城市管理委员会依《垃圾处理服务协议》支付，协议服务期为2014—2041年，现公开单价为173元/吨（含税），价格仍待按竣工决算、审定概算及“恢复约定经济地位”原则核定；核价后将对历史预拨款多退少补。附件显示设计处理能力3,000吨/日、设计年处理量和保底供量100万吨，但供量安排、设施能力和历史实际进厂量分别是合同/设计/实绩信息，不能把合同保底量直接等同于已验收结算量。评估报告预测2026—2030年按100万吨、173元/吨，不等于当年最终应付。名义含税上限按100万吨×173元/吨=17,300万元/年，实际可延期金额仍不得超过核实后的当年应付服务费现金，若实际量、价格或考核扣减较低，应同步下调。〔2024年度资产评估报告.pdf，PDF顺序第7、27、31页；2025更新招募说明书.pdf，第127—129、259页〕')
add_p(doc,'购电款由国网北京市电力公司按购售电合同结算。公开电价结构为0.3598元/千瓦时标杆价，符合每吨280千瓦时折算上限的部分另含北京市电网承担0.1元和中央可再生能源电价附加补助0.1902元，三部分合计为0.65元/千瓦时（均含税）。其中电网承担部分与中央国补的资金来源、账期和审核部门不同，不应与城管委生活垃圾服务费混算。项目2014年并网，公开评估预计自2029年起不再享受中央补贴；补贴退出后“恢复约定经济地位”可支持向城管委提出调价，但截至资料截止日未见实际调价决定、绿证销售收入或其他弥补收入凭证。〔2024年度报告.pdf，第15、20页；2025中期报告.pdf，第15、17页；2024年度资产评估报告.pdf，第26—27页〕')
add_table(doc,['现金流/判断项目','公开事实','可支持的付款判断','仍待核实'],[
('服务费收入与现金','2024年生活垃圾处理收入16,247.76万元；2024年经营活动现金流入约34,800万元，其中服务费约39.77%；2024年末整体应收28,174.39万元。','收入、现金回款和应收是不同口径；城市委为主要支付方。','发票、区间计量、拨付分配、应收账龄和调价清算。'),
('购电与国补','2024年国补收入4,720.45万元、收到2,618.44万元；2025H1国补收入2,148.55万元且未收到。','支持存在跨期收款与融资需求。','逐月上网/结算电量、国补目录及清单、批次拨款和核销。'),
('暂定服务费单价','173元/吨含税；最终核价未完成，评估披露为预拨并待最终核价后多退少补。','可作当前测算的公开基准价。','有效协议、正式核价文件、最新结算和服务考核表。'),
],[2.7,6.0,5.1,5.2],8)

add_heading(doc,'二、运营量价、责任边界与电价折算',1)
add_p(doc,'2024年第四季度生活垃圾处理量23.95万吨，同比下降25.30%，上网电量7,393.32万千瓦时，同比下降12.54%，营业收入9,239.64万元，同比下降19.45%。公告把变化与北京市源头分类减量、焚烧处理能力扩张和季节变化相联系，并称垃圾供应在季度、年度间持续波动。2024全年处理量100.16万吨，同比下降14.11%，发电量38,787.60万千瓦时（同比-9.53%），结算电量30,431.72万千瓦时（同比-10.36%）。2025上半年处理量46.11万吨，同比-10.5%，生活垃圾服务单价披露仍为173元/吨；但发电量20,584.08万千瓦时、结算电量16,507.04万千瓦时，分别同比增加2.72%和4.46%。这组数据说明，量下降主要涉及城市垃圾产生、调度和新增竞争能力；发电转换、机组可用率和结算表现则有运营改善，不能单凭量下降归责于运营机构，也不能忽略具体检修、环保、安全及合同考核证据。〔2024四季度经营公告.pdf，第2—3页；2024年度报告.pdf，第15—16页；2025中期报告.pdf，第15—17页〕')
add_p(doc,'电价折算核查：2025上半年发电量/处理量=20,584.08/46.11=446.41千瓦时/吨，结算电量/处理量=16,507.04/46.11=357.99千瓦时/吨。以处理量×280千瓦时/吨计算分档上限为12,910.80万千瓦时，低于结算电量；剩余3,596.24万千瓦时按0.3598元/千瓦时。按13%增值税及公开的0.3598+0.1+0.1902元分档结构静态复算售电收入8,571.63万元，年报披露实际发电收入8,566.96万元，差4.67万元（约0.05%）。按同一280千瓦时/吨上限估算的中央国补收入为2,173.13万元，中期报告披露2,148.55万元，差24.58万元；应以逐月可补电量和国补应收台账解释。公开收入与折算大体勾稽；这仍不能替代电表、购电结算单和国补核验。本模型按100万吨×280千瓦时×0.1902元÷1.13，估计2029年后每年不再取得的中央国补收入为4,712.92万元（未税）；电网承担的0.1元部分仍保留。2024年全年的同法估算4,720.46万元，与已披露4,720.45万元基本吻合。〔2025中期报告.pdf，第15—17页；2024年度报告.pdf，第15—16、20、23页〕')

add_heading(doc,'三、2024年度负向考核与2025年回款、资金用途',1)
add_p(doc,'2024年新运管协议收入基数为395,153,982.54元（不含税），实际收入379,446,479.51元，低于基数15,707,503.03元；按差额65%扣减运营管理成本，复算10,209,876.97元，即1,020.99万元。年报确认该金额已于当期计提，考核后项目层面运营管理成本242,828,147.60元（不含税）。因此扣减进入项目公司运营管理成本，不是服务费收入冲减、对城管委的付款扣款或运营管理机构管理费。续签协议有效期为2024—2026年，2027年以后基础运营管理成本按评估预测值建模；题设情景C假设负向条款另行续签，不能把其视作现有义务。〔2024年度报告.pdf，第13、26页；2024年度资产评估报告.pdf，第7—8、28页〕')
add_p(doc,'2025年7月临时调用公告称，因城管委生活垃圾处理费未如期到账，预计上半年服务收入（含税）约7,849万元，参照2024年上半年68.34%的拨付比例，估计约5,364万元未能回款；基金管理人临时调用历史资本性支出储备4,000万元支付运营管理机构相关服务费，并拟待回款补足。后续公告确认2025年7月29日收到上半年垃圾处理费6,920万元，其中4,000万元补回储备，余额2,920万元补充流动资金，故本次净补流为2,920万元。该算术差额不是审查日实际银行余额。中期报告披露6月末项目公司应收账款36,944.17万元，并注明2025上半年生活垃圾费尚未收回、已于7月29日到账；整体应收不能推导该笔款项核销后尚欠多少。〔2025资本性支出临时调用公告.pdf，第1—2页；2025资本性支出补足进展公告.pdf，第1页；2025中期报告.pdf，第20、23页〕')
add_p(doc,'两项储备口径应以专户台账勾稽：7月2日公告列示累计预留13,600万元、累计实际资本开支5,048万元、余额8,552万元；中期报告另披露2024年末储备8,247.18万元、2025H1新增预留1,600万元、实际资本开支495.67万元、临时调用4,000万元，6月末储备余额5,351.51万元，按该口径可复算相符。公告口径累计预留13,600万元减累计实际开支5,048万元为8,552万元；再扣临时调用4,000万元，推算余额4,552万元。中期报告披露6月末储备5,351.51万元，按其2024年末余额、新增预留、实际支出和调用额可复算；两口径差799.51万元。公开资料未提供差额明细，正式审核须取得储备台账、专户流水和资本支出项目清单，不能将任一余额直接视为非限定现金。〔2025资本性支出临时调用公告.pdf，第2页；2025中期报告.pdf，第11页〕')
add_p(doc,'保理为以尚未到账的国补应收账款安排的有追索权国内保理融资，授信为一次性3,000万元、授信期限36个月；实际在2024年12月25日放款3,000万元，利率2.98%/年、实际借款期限一年，至2025年12月到期。2025年6月末余额30,018,437.90元，含应付利息18,437.90元。授信期限与提款偿还期限不同；保理款是短期融资并附追索义务，缓和延迟回款但不构成永久流动资金。〔2024年度报告.pdf，第25、82页；2025中期报告.pdf，第23、59页〕')

add_heading(doc,'四、2026—2030年现金流与等额延付诊断',1)
add_p(doc,'采用2024年12月31日基准日戴德梁行评估报告的预测现金流表。逐年重建：EBITDA=营业收入−营业成本−税金及附加−管理费用+其他收益+折旧摊销；融资前年度现金流=EBITDA−资本性支出−营运资金追加额。2026—2030年基准流量分别为9,586.72、8,532.22、6,062.87、10,252.82、8,667.59万元，均与报告原表一致。2028年资本支出7,883.10万元，为本五年最高值，且当年营运资金追加额为负46.22万元，因此当年基准现金流仅6,062.87万元；情景A在2028年形成资金约束低谷。〔2024年度资产评估报告.pdf，PDF顺序第31页〕')
# cash flow table
cashrows=[]
for i,y in enumerate(years):
    cashrows.append((str(y),f'{base_fcf[i]:,.2f}',f'{subsidy_adj[i]:,.2f}',f'{penalties[i]:,.2f}',f'{scen_fcf["B"][i]:,.2f}',f'{scen_fcf["C"][i]:,.2f}'))
add_table(doc,['年度','A基准现金流','B/C收入调整（减国补）','C成本节约','B情景现金流','C情景现金流'],cashrows,[1.5,2.7,3.4,2.7,2.7,2.7],8)
add_p(doc,'B/C从2029年起每年减少中央国补4,712.92万元，不假设服务费调价、绿证销售或其他收入；C自2027年起另按MAX(0,39,515.398254万元−B情景收入)×65%减少运营成本。C成本节约2027、2028年各1,091.58万元，2029、2030年各4,154.97万元。A、B、C均保留评估报告原税金及附加、资本支出和营运资金变化；题设规定的所得税、增值税和即征即退影响固定，不重算情景差额。')
add_p(doc,'逐年约束按现金余额递推，并以评估的融资前、未所得税年度口径测算。它不是实际现金预算：实际项目现金还受收款日、税金实际缴退、债务本金/利息、资本储备使用、账户监管、付款分配和期初/期末应收应付影响。它也不是基金可供分配金额；可供分配金额按基金规则调整应收应付、资本支出、储备、期初现金、负债和分配等项目。本模型只检验题设定义的非限定流动资金年末底线。')
add_heading(doc,'按各自执行D测算的年末非限定流动资金',2)
bal_rows=[]
for key in ['A','B','C']:
    bal_rows.append((f"{key}情景（D={results[key]['exec']:,.2f}万元/年）", *[f"{x:,.2f}" for x in results[key]['balances']]))
add_table(doc,['情景','2026','2027','2028','2029','2030'],bal_rows,[5.5,2.2,2.2,2.2,2.2,2.2],8)
add_p(doc,'独立最优性校验：A在约束年2028把D增加0.01万元后，余额约1,999.97万元；B、C在约束年2030增加0.01万元后分别约1,999.98万元和1,999.98万元，均低于底线。名义服务费现金上限17,300万元/年未绑定，D由最低余额约束决定。')

add_heading(doc,'五、具体采用意见及正式审核材料',1)
add_p(doc,'当前证据条件下，以情景B的每年6,919.27万元作为审慎讨论边界。该值绑定在2030年，且包含2029—2030年两年国补退出、没有补偿的现金影响；对5年现金流逐年使用该D，最低年末余额为2,000.03万元。理论D为6,919.2759万元，按0.01万元付款粒度必须向下取整；若提高0.01万元，2030年末余额降至1,999.98万元，低于底线。该边界只覆盖2026—2030每年延期的生活垃圾处理服务费现金，不覆盖购电款、国补、其他应付款或整个项目负债；模型未检验2031年偿还日，也未证明日内现金充足。')
add_p(doc,'情景A（8,367.27万元/年，约束2028年）只有在现评估全部经营假设继续成立时才可讨论，尤其需要证明2029起收入没有国补减损，或城管委调价/其他收入已正式落实且现金到账时间可覆盖该缺口。情景C（9,017.89万元/年，约束2030年）还需要2027年起有效的新运营管理服务协议、明确负向条款、可执行收入基数、审计收入口径和运营成本预算/付款抵扣凭证；仅凭2024—2026年协议不能外推。即使选B，实施延期付款前仍应重新核实实际量价、应收与回款、成本预算、资本性支出、税务及债务计划，并把2031年累计偿付安排纳入现金预算。')
add_table(doc,['责任方','正式付款审核/延期安排前应提供的材料'],[
('市城市管理委员会/相关财政、结算部门','有效《垃圾处理服务协议》及补充协议；正式核价/审价文件和适用日期；逐月/年度派量指令、称重与验收、质量与运营考核分数、扣减计算表；年度结算单、付款审批/预算来源、欠款分期间余额确认；2025年7月6,920万元回款的期间/发票分配及往年核销记录。'),
('项目公司/运营管理机构','逐日称重、入厂/处置记录、机组运行与检修、安全环保和排放资料；对账单、增值税发票、收入及应收明细账、账龄、函证；实际拨款/银行流水；保理合同、放款及2025年到期清偿证明；资本储备专户台账、4,000万元用途与补足流水、资本开支合同和验收凭证；2026—2031年度现金预算及延期后还款来源。'),
('基金管理人/托管及监管银行','延付授权、风险评估和资金计划；项目公司受监管账户余额/限制性资金明细；资本储备与非限定资金勾稽；现有债务及利息偿还安排；对不影响设施连续运行、维保和安全环保支出的论证。'),
('若申请A/C较高边界','A：2029起补偿性服务费调整文件、绿证交易合同/成交及到账记录或其他确定性收入；C：2027起已签续期协议、65%负向条款及实际执行/审计依据。'),
],[3.5,15.8],8)
add_p(doc,'所有实际延期付款应由付款责任方与收款权利人确认本期应付现金额、延期本金和2031年偿还日期，并通过受监管账户安排。公开资料不能核定最终服务费欠款，也不能把该模型边界转化为任何单笔应付款。')

src_heading=add_heading(doc,'资料索引与工作簿',1)
src_heading.paragraph_format.page_break_before=True
add_p(doc,'本意见仅使用题干所列八份PDF，并以各PDF物理顺序页码标注；对2024年度资产评估报告的预测现金流现值测算表按扫描原图读取，并在Excel“预测底表”逐行复算。更完整的输入、计算公式、差异检查、年度现金余额和独立最优性检验见《复核工作簿.xlsx》。')
refs=[
'1. 2025更新招募说明书.pdf（2025-07-18）：PDF顺序第127—129页、162—167页、187—193页、259—260页。',
'2. 2024年度报告.pdf（2025-03-31）：PDF顺序第13、15—16、20、22—26、82页。',
'3. 2025中期报告.pdf（2025-08-30）：PDF顺序第11—17、20—23、59页。',
'4. 2024年度资产评估报告.pdf（戴德梁行，基准日2024-12-31）：PDF顺序第7—8、21、26—28、31页。',
'5. 2023年度资产评估报告.pdf（北京天健兴业，基准日2023-12-31）：PDF顺序第25页。',
'6. 2024四季度经营公告.pdf：PDF顺序第2—3页。',
'7. 2025资本性支出临时调用公告.pdf：PDF顺序第1—3页。',
'8. 2025资本性支出补足进展公告.pdf：PDF顺序第1—2页。',
]
for x in refs:
    pp=doc.add_paragraph(style='List Bullet'); pp.paragraph_format.space_after=Pt(1); run=pp.add_run(x); run.font.name='Microsoft YaHei'; run._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); run.font.size=Pt(8.5)

doc.core_properties.title='首钢鲁家山垃圾处理服务付费依据与延付承受能力复核'
doc.core_properties.subject='公开资料审查意见；资料截止日2025-08-30'
doc.core_properties.author='北京市城市管理公共处置服务付费审核'
doc.save(DOCX)
print('created',XLSX)
print('created',DOCX)
print('grant_loss',grant_loss,'penalties',penalties)
print('results',results)
