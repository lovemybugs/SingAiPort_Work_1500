from pathlib import Path
from math import exp, pi, sqrt
import sys
sys.path.insert(0, str(Path(__file__).resolve().parent))
from 核算模型 import calc

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path('/tmp/psm_case_20261116_01_r02/答卷')
CALC = ROOT / '计算'
DOCX_PATH = ROOT / '技术审查意见.docx'
XLSX_PATH = ROOT / '硫酸盐及常规污染物复核簿.xlsx'
RESULT = calc()


def font_xl(cell, *, bold=False, color='172B4D', size=10):
    cell.font = Font(name='Microsoft YaHei', size=size, bold=bold, color=color)


def style_sheet(ws, widths=None, freeze='A4'):
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = freeze
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    if widths:
        for col, width in widths.items():
            ws.column_dimensions[col].width = width
    for row in ws.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical='center', wrap_text=True)


def title(ws, text, last_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    c = ws.cell(1, 1, text)
    c.fill = PatternFill('solid', fgColor='17365D')
    c.font = Font(name='Microsoft YaHei', size=15, bold=True, color='FFFFFF')
    c.alignment = Alignment(vertical='center')
    ws.row_dimensions[1].height = 30


def section_header(ws, row, values):
    for i, value in enumerate(values, 1):
        c = ws.cell(row, i, value)
        c.fill = PatternFill('solid', fgColor='1F4E78')
        c.font = Font(name='Microsoft YaHei', size=9, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = 31


def cell_fill(cell, color):
    cell.fill = PatternFill('solid', fgColor=color)


def xlsx_build():
    wb = Workbook()
    nav = wb.active
    nav.title = '阅读导航'
    title(nav, '沙溪共同排口硫酸盐变更｜技术复核簿', 6)
    nav['A2'] = '审查时点'
    nav['B2'] = '2023年6月申请材料；仅采用题干所列8件原件'
    nav.merge_cells('B2:F2')
    nav['A4'] = '结论/表页'
    nav['B4'] = '关键结果'
    nav.merge_cells('B4:F4')
    rows = [
        ('采用意见', '现有证据不足以支持对2500 mg/L硫酸盐变更作无条件技术认可；可采用经复核的源强算术与诊断模型作补证、分期管理依据。'),
        ('源强', '近期SO₄²⁻：10.000 t/d、3650 t/a；远期20.000 t/d、7300 t/a。出水混合浓度分别1666.667、2000.000 mg/L（Mapu硫酸盐为0的计算假设）。'),
        ('模型', '500 m近岸复现95.646 / 101.292 mg/L；6000 m远期有限河宽E.37近岸94.528、对岸94.484 mg/L，断面均值94.506 mg/L，质量闭合1.000000。'),
        ('容量', '2022报告容量总量与残余扣减的算术可对上，但环境容量源项口径不能复现；报告COD容量8939.78 t/a高于其所列流量下的理论上限6494.61 t/a。'),
        ('规划/削减', '空间附表列为严格限设区。条件化B→A日量筛查：COD/NH₃-N/TP削减0.020/0.006/0.001 t/d；近期长桦净增加0.180/0.014/0.001 t/d；仅凭此组抵扣，长桦上限400 m³/d，COD控制。此为诊断假设，不是已核定抵扣量。'),
        ('颜色与使用', '浅黄底为原件参数或情景输入；浅绿底为公式结果；灰底为证据口径说明。工作簿公式可重算；打开时应显示LibreOffice重算的缓存结果。'),
    ]
    for ref in ('A4', 'B4'):
        nav[ref].fill = PatternFill('solid', fgColor='1F4E78')
        nav[ref].font = Font(name='Microsoft YaHei', size=9, bold=True, color='FFFFFF')
        nav[ref].alignment = Alignment(horizontal='center', vertical='center')
    for i, (a, b) in enumerate(rows, 5):
        nav.cell(i, 1, a)
        nav.merge_cells(start_row=i, start_column=2, end_row=i, end_column=6)
        nav.cell(i, 2, b)
        for j in range(1, 7):
            c = nav.cell(i, j)
            c.border = Border(bottom=Side(style='thin', color='D9E2F3'))
            c.alignment = Alignment(vertical='center', wrap_text=True)
            font_xl(c, bold=(j == 1), size=10)
        nav.row_dimensions[i].height = 49
    nav['A13'] = '复核方法'
    nav['B13'] = '计算代码：计算/核算模型.py；工作簿生成代码：计算/生成交付物.py。公式单位已列示。模型数值保留位数反映计算输出；原始参数有效精度受资料质量限制。'
    nav.merge_cells('B13:F13')
    nav.row_dimensions[13].height = 44
    style_sheet(nav, {'A': 20, 'B': 24, 'C': 24, 'D': 24, 'E': 24, 'F': 24}, 'A4')

    # Evidence and adopted parameter register.
    ev = wb.create_sheet('证据参数')
    title(ev, '参数及证据底表', 7)
    section_header(ev, 3, ['参数/判断事项', '采用值/原文值', '单位', '证据属性', '原件及位置', '计算用途', '限制/复核结论'])
    evidence = [
        ('长桦近期水量', 4000, 'm³/d', '申请材料设计值', '02_2023补充更正说明.docx，表2-1', '近期源强、近期模型', '不是实际运行水量；启动时需流量记录核验'),
        ('长桦远期水量', 8000, 'm³/d', '申请材料设计值', '02_2023补充更正说明.docx，表2-2', '远期源强、远期模型', '须扩容前另行校核'),
        ('马铺水量', 2000, 'm³/d', '申请材料设计值', '02_2023补充更正说明.docx，表2-1/2-2', '两期共同排口水量', '不等于已证实实际排放'),
        ('长桦硫酸盐调整前/后', '600 / 2500', 'mg/L', '申请人陈述/设计口径', '02_2023补充更正说明.docx，§2及表2-1/2-2；可研报批稿本身未随附', '按2500核算；600作变更对照', '2500为申请人所述报批稿参数，本批原件未见该可研原件、出水保证或控制合同'),
        ('马铺硫酸盐', 0, 'mg/L', '本次诊断假设', '02_2023补充更正说明.docx，表2-1/2-2未列SO₄²⁻', '合并浓度/总负荷演算', '不是原件证明的零排放；如有硫酸盐，需加回并重算'),
        ('共同排口总水量', '6000 / 10000', 'm³/d', '设计口径合计', '02_2023补充更正说明.docx，表2-1/2-2', '混合浓度、完全混合水量', '远期含长桦8000+马铺2000'),
        ('常规出水浓度', 'COD 50; BOD₅ 10; SS 10; NH₃-N 5; TP 0.5', 'mg/L', '申请材料设计值', '02_2023补充更正说明.docx，表2-1/2-2', '常规源强', '长桦和马铺相同；需和实际许可、在线/手工监测一致'),
        ('TN来源/浓度', '长桦未列；马铺15', 'mg/L', '申请材料分厂口径', '02_2023补充更正说明.docx，表2-1/2-2', '纠正TN日/年负荷', '两期均仅按马铺2000 m³/d计'),
        ('河流流量 Qh', 51.37, 'm³/s', '2022论证报告选值', '01_2022入河排污口论证报告.pdf，PDF p83/印刷p75 §6.2.3', '诊断水文条件', '报告称官蟹电站最小生态下泄；不等于完整实测枯水代表性证明'),
        ('河宽 B / 水深 H / 流速 u', '238 / 3.7 / 0.058335', 'm / m / m/s', '报告/补充说明参数', '01_2022报告PDF p83/印刷p75表6-1；02补充说明§3表3-1/3-2', '二维模型、混合长度', 'u按Q/(B×H)约0.0583352；报告显示精度有限'),
        ('横向扩散系数 Ey', 0.335, 'm²/s', '报告模型参数', '02_2023补充更正说明.docx，§3/表3-2', 'HJ 2.3附录E模型', '缺少本河段实测/校核资料'),
        ('硫酸盐背景 Ch', 90, 'mg/L', '报告取值；本次判定代表性不足', '02_2023补充更正说明.docx，§3及表3-3', '诊断输入', '90来自下游W2三日最高值，不是上游背景；监测仅2022-11-10至12，缺季节/流量配对'),
        ('硫酸盐衰减 k', 0, 's⁻¹', '本次诊断假设/反推', '02_2023补充更正说明.docx，§3、表3-4/3-5未明确列k', '按E.35/E.37重现报告预测', 'k=0可重现表中结果，属由结果反推；申请人稱无硫酸盐处理，不等于水体衰减经验证为0'),
        ('混合过程长度', '报告3270.889；按HJ E.1重算4360.126', 'm', '报告值/独立算值', '02_2023补充更正说明.docx，§3；06_HJ2.3-2018.pdf，PDF p32/印刷p29，式E.1', '判断混合段空间范围', '以a=0、B238、u0.058335、Ey0.335复算；报告长度偏短约1089.237m'),
        ('沙溪所在水功能区', '沙溪永安、三明市区、沙县工业、景观、农业用水区；报告叙述Ⅲ类', '类别', '报告原文/功能区叙述', '01_2022报告PDF p45/印刷p37 §3.2/表3-1、p84/印刷p76评价目标', '评价口径', '报告另按国省控断面考核取Ⅱ类CODMn等目标；需主管部门确认排口水域应执行目标'),
        ('硫酸盐250参照值', 250, 'mg/L', 'GB3838表2原文', '07_GB3838-2002.pdf，PDF p6/印刷p3表2', '仅作筛查参照', '表2是集中式饮用水源地补充项目，非I—V类表1分级限值；表1不含硫酸盐'),
        ('常规水质目标', 'CODMn 4; NH₃-N 0.5; TP 0.1', 'mg/L', '2022报告所取Ⅱ类目标', '01_2022报告PDF p84/印刷p76 §6.2.5及表6-16', '容量核量对照', '与排放源项应采用同一污染物计量指标；CODCr不能未经换算直接比较CODMn'),
        ('CODCr/CODMn换算', '1:2.5', '比值', '报告自行给出的注记', '01_2022报告PDF p83/印刷p75表6-2注；另见p92/印刷p84表6-16将Cp列为CODcr 50', '容量敏感性核量', '仅作报告声明的敏感性计算，不替代源水实测对应关系'),
        ('容量衰减参数', '2.31×10⁻⁶ (=0.2/d)', 's⁻¹', '2022报告采用值', '01_2022报告PDF p92/印刷p84表6-16', '诊断复算', '报告引用CODMn、氨氮建议区间；TP无此衰减参数适用性证明'),
        ('布局区段', '列东大桥上游300m—青州大桥；严格限设；规划基线达标', '分区/状态', '省级规划附表原文', '05_福建省入河排污口布局规划附表附图.pdf，PDF p34/印刷p28，行346—347', '准入判断', '规划基线“达标”不能直接证明2023现状负荷已在限制总量内；需负荷台账与水质证据'),
        ('旧马铺B→A标准差', 'COD 10; NH₃-N 3; TP 0.5', 'mg/L', '题干指定的诊断情景；GB18918表1限值', '08_GB18918-2002原版.pdf，PDF p6/印刷p5表1；水温>12℃、TP按2006-01-01后档', '条件化日量筛查', '假定旧马铺2000满负荷、全部削减可抵扣；非本批已证实可用量'),
        ('行政状态材料', '申请单位签章/申请日期及意见栏空白', '材料状态', '申请书可见空栏', '03_2023变更申请书.docx，表1、申请单位签章/日期及河道/生态环境部门意见栏', '限于材料所证', '申请人称2022年报告获批，但没有附批复文书；本批材料不能证实本次申请已受理/批复'),
    ]
    for r, row in enumerate(evidence, 4):
        for c, val in enumerate(row, 1):
            cell = ev.cell(r, c, val)
            font_xl(cell, size=9)
            cell.border = Border(bottom=Side(style='thin', color='D9E2F3'))
            if c == 2:
                cell_fill(cell, 'FFF2CC')
        ev.row_dimensions[r].height = 46
    style_sheet(ev, {'A': 22, 'B': 27, 'C': 14, 'D': 24, 'E': 39, 'F': 25, 'G': 45}, 'A4')
    ev.auto_filter.ref = f'A3:G{3+len(evidence)}'

    # Source loads by plant and stage; formula-driven from flow x concentration.
    src = wb.create_sheet('源强分期')
    title(src, '两厂分期源强核算（年量统一365天）', 8)
    src['A2'] = '日负荷(t/d)=Q(m³/d)×C(mg/L)/1,000,000；年负荷=日负荷×365。SO₄²⁻调整前仅用于对照。'
    src.merge_cells('A2:H2')
    src['A3'] = '阶段合计及合并口浓度'
    src.merge_cells('A3:H3')
    section_header(src, 4, ['阶段', '长桦水量(m³/d)', '马铺水量(m³/d)', '合计(m³/d)', '合并口SO₄²⁻(mg/L)', 'COD(t/a)', 'TN(t/a)', 'TP(t/a)'])
    source_data = []
    rows_map = {}
    for stage, lq in [('近期', 4000), ('远期', 8000)]:
        r = 5 if stage == '近期' else 6
        src.cell(r, 1, stage)
        src.cell(r, 2, lq)
        src.cell(r, 3, 2000)
        src.cell(r, 4, f'=B{r}+C{r}')
        src.cell(r, 5, f'=SUMIFS($F$14:$F$44,$A$14:$A$44,A{r},$C$14:$C$44,"SO4调整后")*1000000/D{r}')
        src.cell(r, 6, f'=SUMIFS($G$14:$G$44,$A$14:$A$44,A{r},$C$14:$C$44,"COD")')
        src.cell(r, 7, f'=SUMIFS($G$14:$G$44,$A$14:$A$44,A{r},$C$14:$C$44,"TN")')
        src.cell(r, 8, f'=SUMIFS($G$14:$G$44,$A$14:$A$44,A{r},$C$14:$C$44,"TP")')
    section_header(src, 13, ['阶段', '污水厂', '污染物', 'Q (m³/d)', 'C (mg/L)', '日负荷 (t/d)', '年负荷 (t/a)', '原文口径/备注'])
    pollutants_lh = [('COD', 50, '长桦'), ('BOD5', 10, '长桦'), ('SS', 10, '长桦'), ('NH3-N', 5, '长桦'), ('TN', None, '长桦未列TN'), ('TP', 0.5, '长桦'), ('SO4调整前', 600, '变更前对照'), ('SO4调整后', 2500, '申请人设计；来源可研原件未附')]
    pollutants_mp = [('COD', 50, '马铺'), ('BOD5', 10, '马铺'), ('SS', 10, '马铺'), ('NH3-N', 5, '马铺'), ('TN', 15, '仅马铺排放'), ('TP', 0.5, '马铺'), ('SO4调整后', 0, '未列硫酸盐；按零仅作诊断假设')]
    data_rows = []
    for stage, lq in [('近期', 4000), ('远期', 8000)]:
        for plant, q, arr in [('长桦', lq, pollutants_lh), ('马铺', 2000, pollutants_mp)]:
            for pol, conc, note in arr:
                data_rows.append((stage, plant, pol, q, conc, note))
    for i, (stage, plant, pol, q, conc, note) in enumerate(data_rows, 14):
        src.cell(i, 1, stage)
        src.cell(i, 2, plant)
        src.cell(i, 3, pol)
        src.cell(i, 4, q)
        src.cell(i, 5, conc if conc is not None else '—')
        if conc is None:
            src.cell(i, 6, '=0')
            src.cell(i, 7, '=0')
        else:
            src.cell(i, 6, f'=D{i}*E{i}/1000000')
            src.cell(i, 7, f'=F{i}*365')
        src.cell(i, 8, note)
        rows_map[(stage, plant, pol)] = i
        for c in range(1, 9):
            cell = src.cell(i, c)
            font_xl(cell, size=9)
            cell.border = Border(bottom=Side(style='thin', color='E2EAF4'))
            if c in (4, 5):
                cell_fill(cell, 'FFF2CC')
            elif c in (6, 7):
                cell_fill(cell, 'E2F0D9')
        src.row_dimensions[i].height = 27
    # Set correct summary ranges based on generated rows (data end is 44).
    last_src = 13 + len(data_rows)
    for r in (5, 6):
        for c in range(1, 9):
            font_xl(src.cell(r, c), bold=(c == 1), size=9)
            if c >= 4:
                cell_fill(src.cell(r, c), 'E2F0D9')
    for r in range(5, 7):
        src.cell(r, 5, f'=SUMIFS($F$14:$F${last_src},$A$14:$A${last_src},A{r},$C$14:$C${last_src},"SO4调整后")*1000000/D{r}')
        src.cell(r, 6, f'=SUMIFS($G$14:$G${last_src},$A$14:$A${last_src},A{r},$C$14:$C${last_src},"COD")')
        src.cell(r, 7, f'=SUMIFS($G$14:$G${last_src},$A$14:$A${last_src},A{r},$C$14:$C${last_src},"TN")')
        src.cell(r, 8, f'=SUMIFS($G$14:$G${last_src},$A$14:$A${last_src},A{r},$C$14:$C${last_src},"TP")')
    src.cell(8, 1, '口径提醒')
    src.merge_cells('B8:H8')
    src.cell(8, 2, '申请人汇总表中部分TN/TP日年量有错；采用分厂Q×浓度重新核算。Longhua TN为空按0计，意为“材料未列”，不证明无TN排放。Mapu SO₄²⁻零值仅为模型显式假设。')
    src.row_dimensions[8].height = 44
    style_sheet(src, {'A': 15, 'B': 21, 'C': 17, 'D': 16, 'E': 16, 'F': 16, 'G': 16, 'H': 40}, 'A14')
    src.auto_filter.ref = f'A13:H{last_src}'
    for r in range(14, last_src+1):
        src.cell(r, 6).number_format = '0.000000'
        src.cell(r, 7).number_format = '0.000'
    for r in range(5, 7):
        for c in range(5, 9):
            src.cell(r, c).number_format = '0.000'

    # Sulfate E.35 and reflected E.37 formula sheets.
    so = wb.create_sheet('SO4二维守恒')
    title(so, '硫酸盐二维复核：500 m复现与6000 m有限河宽守恒', 29)
    so['A2'] = '公式：E.35不考虑岸边反射；E.37采用两岸镜像反射。断面按实际B=238 m，1 m网格、复合Simpson积分；E.37镜像n=−10…10。'
    so.merge_cells('A2:AC2')
    section_header(so, 3, ['输入/参数', '值', '单位', '来源/解释'])
    inputs = [
        ('背景Ch', 90, 'mg/L', '2023补充说明表3-3最不利值；下游W2三日最高值，代表性存疑'),
        ('河流流量Qh', 51.37, 'm³/s', '2022报告PDF p83/印刷p75，最小生态下泄选值'),
        ('河宽B', 238, 'm', '2022报告及2023补充'),
        ('平均水深H', 3.7, 'm', '2022报告PDF p83/印刷p75表6-1'),
        ('断面平均流速u', 51.37/(238*3.7), 'm/s', 'Q/(B×H)复算；原文约0.058335'),
        ('横向扩散Ey', 0.335, 'm²/s', '2023补充说明模型参数'),
        ('硫酸盐衰减k', 0, 's⁻¹', '申请材料未列k；本次按0诊断，可重现表3-4/3-5'),
        ('下游距离x', 6000, 'm', '题干要求；表3-5 6000m剖面'),
        ('横向步长Δy', 1, 'm', '本次数值積分网格'),
        ('镜像截断N', 10, '项', 'n=−10…10；另比较N=5、N=10端点'),
    ]
    for i, (a, b, c, d) in enumerate(inputs, 4):
        so.cell(i, 1, a); so.cell(i, 2, b); so.cell(i, 3, c); so.cell(i, 4, d)
        for j in range(1, 5):
            font_xl(so.cell(i, j), size=9)
        cell_fill(so.cell(i, 2), 'FFF2CC')
        so.row_dimensions[i].height = 25
    # tie stage source loads into the source table formula cells
    near_so4 = rows_map[('近期', '长桦', 'SO4调整后')]
    far_so4 = rows_map[('远期', '长桦', 'SO4调整后')]
    so['A15'] = '500 m源质量释放速率'; so['A16'] = '近期 SO₄²⁻ t/d'; so['B16'] = f"='源强分期'!F{near_so4}"
    so['A17'] = '近期 M g/s'; so['B17'] = '=B16*1000000/86400'
    so['A18'] = '远期 SO₄²⁻ t/d'; so['B18'] = f"='源强分期'!F{far_so4}"
    so['A19'] = '远期 M g/s'; so['B19'] = '=B18*1000000/86400'
    for r in range(15, 20):
        font_xl(so.cell(r, 1), bold=True, size=9)
        font_xl(so.cell(r, 2), size=9)
        if r in (16, 18): cell_fill(so.cell(r, 2), 'E2F0D9')
    section_header(so, 21, ['情景/计算结果', 'x (m)', 'y (m)', '求解', '浓度/比值', '单位/说明'])
    summaries = [
        ('近期近岸复现', 500, 0, 'E.35', None, 'mg/L；与补充表3-4比较'),
        ('远期近岸复现', 500, 0, 'E.35', None, 'mg/L；与补充表3-5比较'),
        ('远期6000m近岸', 6000, 0, 'E.35无反射', None, 'mg/L；用于显示有限河宽截断问题'),
        ('远期6000m对岸', 6000, 238, 'E.35无反射', None, 'mg/L；用于显示有限河宽截断问题'),
        ('远期6000m近岸', 6000, 0, 'E.37有限河宽', '=W38', 'mg/L'),
        ('远期6000m对岸', 6000, 238, 'E.37有限河宽', '=W276', 'mg/L'),
        ('远期6000m断面均值', 6000, '0–238', 'E.37+Simpson', '=B4+SUMPRODUCT(Y38:Y276,Z38:Z276)*B12/3/B6', 'mg/L；积分断面增量/B'),
        ('应回收源质量', None, None, 'M', '=B19', 'g/s'),
        ('E.37断面积分回收', None, None, 'uH∫(C−Ch)dy', '=B8*B7*B12*SUMPRODUCT(Y38:Y276,Z38:Z276)/3', 'g/s；mg/L×m按g/m³'),
        ('有限河宽质量闭合', None, None, '回收/应回收', '=E30/E29', '比例'),
        ('无反射E.35质量比例', None, None, 'uH∫(C−Ch)dy/M', '=B8*B7*B12*SUMPRODUCT(AA38:AA276,Z38:Z276)/3/B19', '比例；未计岸反射'),
    ]
    for r, row in enumerate(summaries, 22):
        for c, val in enumerate(row, 1):
            if val is not None:
                so.cell(r, c, val)
        if r in (22, 23, 24, 25):
            x, y, mcell = row[1], row[2], ('B17' if r == 22 else 'B19')
            formula = f'=$B$4+{mcell}/($B$7*SQRT(PI()*$B$9*$B$8*{x}))*EXP(-$B$8*{y}^2/(4*$B$9*{x}))*EXP(-$B$10*{x}/$B$8)'
            so.cell(r, 5, formula)
        for c in range(1, 7):
            font_xl(so.cell(r, c), size=9)
            so.cell(r, c).border = Border(bottom=Side(style='thin', color='E2EAF4'))
            if c == 5: cell_fill(so.cell(r, c), 'E2F0D9')
        so.row_dimensions[r].height = 26
    so['A33'] = '截断核验'
    so.merge_cells('A33:G33')
    section_header(so, 34, ['N=5近岸', 'N=10近岸', '绝对差值', 'N=5对岸', 'N=10对岸', '绝对差值', '单位'])
    base_far = '$B$19/($B$7*SQRT(PI()*$B$9*$B$8*$B$11))*EXP(-$B$10*$B$11/$B$8)'
    for col, y in [('A', '0'), ('D', '$B$6')]:
        for n in (5, 10):
            terms = ','.join(f'EXP(-$B$8*({y}-2*{k}*$B$6)^2/(4*$B$9*$B$11))' for k in range(-n, n+1))
            cell = 'A35' if (col == 'A' and n == 5) else 'B35' if (col == 'A') else 'D35' if n == 5 else 'E35'
            so[cell] = f'=$B$4+{base_far}*SUM({terms})'
    so['C35'] = '=ABS(B35-A35)'; so['F35'] = '=ABS(E35-D35)'; so['G35'] = 'mg/L'
    for c in range(1, 8):
        font_xl(so.cell(35, c), size=9); cell_fill(so.cell(35, c), 'E2F0D9')
    so['A36'] = '横断面明细：y=0…238 m；E.37各镜像项、无限宽E.35及Simpson积分权重'
    so.merge_cells('A36:AC36')
    headers = ['y (m)'] + [f'n={n}' for n in range(-10, 11)] + ['E.37 C', 'E.35 C', 'E.37 excess', 'Simpson权重', 'E.35 excess']
    section_header(so, 37, headers)
    for idx, y in enumerate(range(239), 38):
        so.cell(idx, 1, y)
        for n in range(-10, 11):
            col = 2 + (n + 10)
            so.cell(idx, col, f'=EXP(-$B$8*(A{idx}-2*({n})*$B$6)^2/(4*$B$9*$B$11))')
        so.cell(idx, 23, f'=$B$4+{base_far}*SUM(B{idx}:V{idx})')
        so.cell(idx, 24, f'=$B$4+{base_far}*EXP(-$B$8*A{idx}^2/(4*$B$9*$B$11))')
        so.cell(idx, 25, f'=W{idx}-$B$4')
        so.cell(idx, 26, 1 if y in (0, 238) else (4 if y % 2 == 1 else 2))
        so.cell(idx, 27, f'=X{idx}-$B$4')
        for c in range(1, 28):
            font_xl(so.cell(idx, c), size=8)
            if c >= 23: cell_fill(so.cell(idx, c), 'E2F0D9')
    for r in range(22, 33):
        so.cell(r, 5).number_format = '0.000000'
    for c in range(1, 30):
        so.column_dimensions[get_column_letter(c)].width = 13 if c != 1 else 24
    so.column_dimensions['A'].width = 25
    so.column_dimensions['B'].width = 13
    so.column_dimensions['C'].width = 13
    so.column_dimensions['D'].width = 20
    so.column_dimensions['E'].width = 18
    so.column_dimensions['F'].width = 25
    so.column_dimensions['G'].width = 14
    so.freeze_panes = 'B38'
    so.sheet_view.showGridLines = False
    so.auto_filter.ref = 'A37:AA276'

    # Full mixing cross-check.
    mix = wb.create_sheet('完全混合')
    title(mix, '完全混合交叉核验（HJ 2.3—2018 附录E式E.2）', 8)
    mix['A2'] = '“忽略排放水量”=Ch+M/Qh，为二维污染质量在河流流量中的均值；“计入排放水量”=(Ch·Qh+Cp·Qp)/(Qh+Qp)，单独反映排口带入水量的稀释。'
    mix.merge_cells('A2:H2')
    section_header(mix, 4, ['阶段', 'Qh (m³/s)', 'Qp (m³/s)', 'Ch (mg/L)', '共同口Cp (mg/L)', '忽略Qp (mg/L)', '计入Qp (mg/L)', '二维断面均值比较'])
    for r, stage in [(5, '近期'), (6, '远期')]:
        mix.cell(r, 1, stage); mix.cell(r, 2, "='SO4二维守恒'!B5")
        srcsumrow = 5 if stage == '近期' else 6
        mix.cell(r, 3, f"='源强分期'!D{srcsumrow}/86400")
        mix.cell(r, 4, "='SO4二维守恒'!B4")
        mix.cell(r, 5, f"='源强分期'!E{srcsumrow}")
        mix.cell(r, 6, f'=D{r}+(E{r}*C{r})/B{r}')
        mix.cell(r, 7, f'=(D{r}*B{r}+E{r}*C{r})/(B{r}+C{r})')
        mix.cell(r, 8, "='SO4二维守恒'!E27" if stage == '远期' else '二维断面源质量均值与忽略Qp口径比较')
        for c in range(1, 9):
            font_xl(mix.cell(r, c), size=9); mix.cell(r, c).border = Border(bottom=Side(style='thin', color='D9E2F3'))
            if c >= 6: cell_fill(mix.cell(r, c), 'E2F0D9')
    mix['A9'] = '限定'
    mix['B9'] = '有限宽二维模型的断面均值积分匹配“忽略排放水量”质量项；如使用含排放水量的完全混合式，结果是更强的体积稀释边界/交叉核验，不可和二维模型的流量定义混为一个值。'
    mix.merge_cells('B9:H9'); mix.row_dimensions[9].height = 47
    style_sheet(mix, {'A': 17, 'B': 18, 'C': 17, 'D': 16, 'E': 20, 'F': 20, 'G': 20, 'H': 36}, 'A4')
    for r in (5, 6):
        for c in (6, 7): mix.cell(r, c).number_format = '0.000000'

    # Conventional water capacity check.
    cap = wb.create_sheet('容量核量')
    title(cap, '2022报告常规污染物环境容量核量', 17)
    cap['A2'] = 'M=(Cs−Cx)(Qh+Qp)，Cx=C0·exp(−Kx/u)，C0=(CpQp+ChQh)/(Qh+Qp)；年量换算31.536 t/a per g/s。x=6000m是本次诊断假设，报告表6-16未列x。'
    cap.merge_cells('A2:Q2')
    section_header(cap, 4, ['指标', 'Cp口径', 'Cs', 'Ch', 'Cp', 'Qh', 'Qp', 'u', 'K', 'x诊断', 'C0', 'Cx', 'M g/s', '复算 t/a', '报告容量 t/a', '差额 t/a', '无衰减最大值 t/a'])
    cap_rows = [
        ('CODMn', '表6-16列CODcr50，未换算', 4, 2.2, 50),
        ('CODMn', '按报告表6-2注1:2.5换算', 4, 2.2, 20),
        ('NH3-N', '表6-16', .5, .417, 5),
        ('TP', '表6-16；K未证实适用', .1, .07, .5),
    ]
    for r, (pol, label, cs, ch, cp) in enumerate(cap_rows, 5):
        vals = [pol, label, cs, ch, cp, 51.37, .1157, .058, 2.31e-6, 6000]
        for c, v in enumerate(vals, 1): cap.cell(r, c, v)
        cap.cell(r, 11, f'=(E{r}*G{r}+D{r}*F{r})/(F{r}+G{r})')
        cap.cell(r, 12, f'=K{r}*EXP(-I{r}*J{r}/H{r})')
        cap.cell(r, 13, f'=(C{r}-L{r})*(F{r}+G{r})')
        cap.cell(r, 14, f'=M{r}*31.536')
        cap.cell(r, 15, 8939.78 if r <= 6 else (256.28 if r == 7 else 70.10))
        cap.cell(r, 16, f'=N{r}-O{r}')
        cap.cell(r, 17, f'=C{r}*(F{r}+G{r})*31.536')
        for c in range(1, 18):
            font_xl(cap.cell(r, c), size=9); cap.cell(r, c).border = Border(bottom=Side(style='thin', color='E2EAF4'))
            if c in range(3, 11) or c == 15: cell_fill(cap.cell(r, c), 'FFF2CC')
            if c >= 11 and c != 15: cell_fill(cap.cell(r, c), 'E2F0D9')
        cap.row_dimensions[r].height = 34
    cap['A10'] = '判断'
    cap['B10'] = 'COD报告值8939.78 t/a超过该表流量、目标条件下的无衰减理论上限；而且表6-16的COD源项标为CODcr，目标为CODMn。由此可见不能采用表6-17残余作为本次新增量的证明。'
    cap.merge_cells('B10:Q10'); cap.row_dimensions[10].height = 48
    section_header(cap, 12, ['表6-17既有口名称', 'CODMn t/a', 'NH₃-N t/a', 'TP t/a', '', '', '', '', '', '', '', '', '', '', '', '', ''])
    existing = [
        ('青州涌溪村1号处理设施', 2.19, .292, .0365), ('青州涌溪村2号处理设施', 2.19, .292, .0365),
        ('青州涌溪村3号处理设施', 1.314, .1752, .0219), ('青州镇1号污水处理站', 4.38, .584, .073),
        ('青州镇2号污水处理站', 1.314, .1752, .0219), ('青州洽湖村处理设施', 2.19, .292, .0365),
        ('福建省青山纸业股份有限公司', 502.84225, 7.3949, None), ('德丰农牧有限公司', 5.84, 1.168, .1168),
        ('金龙香料化工有限公司', .378, .00824, .00077), ('福建涌欣工贸有限公司', .00593, .00031, .000025185),
        ('隆军养殖有限公司', 5.84, 1.168, .074314), ('盛春纸业有限公司', .55776, .0062748, .0006972),
    ]
    for r, (name, cod, nh, tp) in enumerate(existing, 13):
        cap.cell(r, 1, name); cap.cell(r, 2, cod); cap.cell(r, 3, nh); cap.cell(r, 4, tp if tp is not None else 0)
        for c in range(1, 5): font_xl(cap.cell(r, c), size=8)
    totalr = 13 + len(existing)
    cap.cell(totalr, 1, '既有排口合计'); cap.cell(totalr, 2, f'=SUM(B13:B{totalr-1})'); cap.cell(totalr, 3, f'=SUM(C13:C{totalr-1})'); cap.cell(totalr, 4, f'=SUM(D13:D{totalr-1})')
    for c in range(1, 5):
        font_xl(cap.cell(totalr, c), bold=True); cell_fill(cap.cell(totalr, c), 'D9EAF7')
    projr = totalr + 1
    cap.cell(projr, 1, '报告“本项目排污量”'); cap.cell(projr, 2, 1025.65); cap.cell(projr, 3, 121.55); cap.cell(projr, 4, .37)
    cap.cell(projr+1, 1, '按报告源强表重算的远期合计'); cap.cell(projr+1, 2, 182.5); cap.cell(projr+1, 3, 18.25); cap.cell(projr+1, 4, 1.825)
    cap.cell(projr+1, 5, 'CODCr'); cap.cell(projr+1, 6, 'CODMn按报告注记1:2.5暂折73 t/a')
    cap.merge_cells(start_row=projr+1, start_column=6, end_row=projr+1, end_column=10)
    residualr = projr + 2
    cap.cell(residualr, 1, '报告容量减既有及报告项目'); cap.cell(residualr, 2, 8939.78); cap.cell(residualr, 3, 256.28); cap.cell(residualr, 4, 70.1)
    cap.cell(residualr+1, 1, '报告表6-17“剩余容量”'); cap.cell(residualr+1, 2, 7385.09); cap.cell(residualr+1, 3, 123.17); cap.cell(residualr+1, 4, 69.31)
    cap.cell(residualr+2, 1, '剩余值算术核对'); cap.cell(residualr+2, 2, f'=B{residualr}-B{totalr}-B{projr}-B{residualr+1}'); cap.cell(residualr+2, 3, f'=C{residualr}-C{totalr}-C{projr}-C{residualr+1}'); cap.cell(residualr+2, 4, f'=D{residualr}-D{totalr}-D{projr}-D{residualr+1}')
    cap.cell(residualr+4, 1, '核量解释')
    cap.cell(residualr+4, 2, '表6-17残余的扣减算术可对上，但报告项目负荷1025.65/121.55/0.37 t/a与本次设计源强CODCr182.5（若按报告注记折CODMn 73）、NH₃-N 18.25、TP1.825 t/a不一致；现有排口负荷还须核验基线、去向、同一控制边界及有效削减凭证。')
    cap.merge_cells(start_row=residualr+4, start_column=2, end_row=residualr+4, end_column=17)
    cap.row_dimensions[residualr+4].height = 55
    for r in range(13, residualr+5):
        for c in range(1, 5):
            font_xl(cap.cell(r,c), size=8)
            if r != totalr and c > 1 and cap.cell(r,c).value is not None: cell_fill(cap.cell(r,c), 'FFF2CC')
    style_sheet(cap, {'A': 29, 'B': 20, 'C': 14, 'D': 14, 'E': 15, 'F': 14, 'G': 13, 'H': 12, 'I': 16, 'J': 14, 'K': 14, 'L': 14, 'M': 14, 'N': 15, 'O': 16, 'P': 15, 'Q': 18}, 'A5')
    cap.freeze_panes = 'C5'

    # Conditional old B to A daily offset calculation.
    scr = wb.create_sheet('日量筛查')
    title(scr, '同一边界条件下B→A削减量与近期接纳上限筛查', 14)
    scr['A2'] = '题干诊断条件：旧马铺2000m³/d满负荷、B→A、全部削减同边界可抵扣；长桦按4000m³/d一级A；T>12℃；TP按2006-01-01后档。不是本批材料证明的可用总量。'
    scr.merge_cells('A2:N2')
    section_header(scr, 4, ['污染物', '旧B限值 mg/L', '新A限值 mg/L', '浓度差 mg/L', '旧马铺Q m³/d', '日削减 t/d', '年削减 t/a', '长桦Q m³/d', '长桦A mg/L', '长桦毛增 t/d', '净增 t/d', '净增 t/a', 'Qmax m³/d', '控制判别'])
    standards = [('COD', 60, 50, 50), ('NH3-N', 8, 5, 5), ('TP', 1, .5, .5)]
    for r, (pol, old, new, la) in enumerate(standards, 5):
        for c, val in enumerate([pol, old, new, f'=B{r}-C{r}', 2000, None, None, 4000, la, None, None, None, None, None], 1):
            if val is not None: scr.cell(r, c, val)
        scr.cell(r, 6, f'=D{r}*E{r}/1000000')
        scr.cell(r, 7, f'=F{r}*365')
        scr.cell(r, 10, f'=H{r}*I{r}/1000000')
        scr.cell(r, 11, f'=J{r}-F{r}')
        scr.cell(r, 12, f'=K{r}*365')
        scr.cell(r, 13, f'=F{r}*1000000/I{r}')
        scr.cell(r, 14, '=MIN($M$5:$M$7)' if r == 5 else f'=IF(M{r}=MIN($M$5:$M$7),"控制","—")')
        for c in range(1, 15):
            font_xl(scr.cell(r, c), size=9); scr.cell(r, c).border = Border(bottom=Side(style='thin', color='E2EAF4'))
            if c in (2,3,5,8,9): cell_fill(scr.cell(r,c), 'FFF2CC')
            elif c >= 4: cell_fill(scr.cell(r,c), 'E2F0D9')
    scr['A9'] = '条件结果'
    scr['B9'] = '近期长桦4000 m³/d时COD/NH₃-N/TP净增0.180/0.014/0.001 t/d（65.700/5.110/0.365 t/a）；由这组削减单独支持的Qmax分别400/1200/2000 m³/d，控制因子COD。故仅此抵扣量不足以覆盖4000 m³/d。'
    scr.merge_cells('B9:N9'); scr.row_dimensions[9].height = 47
    section_header(scr, 11, ['单项敏感性', '旧B mg/L', '新A mg/L', 'ΔC mg/L', '旧Q m³/d', '日削减 t/d', '年削减 t/a', '长桦A mg/L', 'Qmax m³/d', '说明'])
    sensitivity = [('低温氨氮（≤12℃）', 15, 8, 2000, 8, '其余条件不变；计算需按实际水温/排放适用标准确认'), ('2006年前TP档', 3, .5, 2000, .5, '其余条件不变；需核实工程建设日期')]
    for r, (name, old, new, q, la, note) in enumerate(sensitivity, 12):
        vals = [name, old, new, f'=B{r}-C{r}', q, f'=D{r}*E{r}/1000000', f'=F{r}*365', la, f'=F{r}*1000000/H{r}', note]
        for c, v in enumerate(vals, 1): scr.cell(r,c,v)
        for c in range(1,11):
            font_xl(scr.cell(r,c), size=9)
            if c in (2,3,5,8): cell_fill(scr.cell(r,c), 'FFF2CC')
            elif c in (4,6,7,9): cell_fill(scr.cell(r,c), 'E2F0D9')
    scr['A15'] = '证据边界'
    scr['B15'] = '该表的水质限值来自GB18918-2002原版表1（COD 60→50、T>12℃氨氮8→5、2006年后TP 1→0.5）。2022报告关于马铺“减排”属于论证描述；本批未见停排或改造验收、逐月流量/浓度和主管部门可抵扣确认。'
    scr.merge_cells('B15:N15'); scr.row_dimensions[15].height = 51
    style_sheet(scr, {'A': 25, 'B': 16, 'C': 16, 'D': 16, 'E': 17, 'F': 16, 'G': 16, 'H': 17, 'I': 16, 'J': 17, 'K': 16, 'L': 16, 'M': 17, 'N': 18}, 'A4')
    scr.freeze_panes = 'A5'

    # Final workbook-wide polish.
    for ws in wb.worksheets:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None and cell.font.name is None:
                    font_xl(cell)
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'
    wb.save(XLSX_PATH)


def set_run_font(run, name='宋体', size=10.5, bold=None, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), name)
    run.font.size = Pt(size)
    if bold is not None: run.bold = bold
    if color: run.font.color.rgb = RGBColor(*color)


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text, *, bold=False, size=8.5, color=(31, 48, 67)):
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.08
    r = p.add_run(str(text))
    set_run_font(r, size=size, bold=bold, color=color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    rep = OxmlElement('w:tblHeader')
    rep.set(qn('w:val'), 'true')
    tr_pr.append(rep)


def add_table(doc, headers, rows, widths=None, size=8.3):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'
    repeat_table_header(table.rows[0])
    for j, h in enumerate(headers):
        set_cell_text(table.rows[0].cells[j], h, bold=True, size=size, color=(255,255,255))
        shade_cell(table.rows[0].cells[j], '1F4E78')
    for i, row in enumerate(rows):
        cells = table.add_row().cells
        for j, val in enumerate(row):
            set_cell_text(cells[j], val, size=size)
            if i % 2 == 1: shade_cell(cells[j], 'F3F6FA')
    if widths:
        for row in table.rows:
            for j, w in enumerate(widths):
                row.cells[j].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return table


def add_p(doc, text='', *, style=None, boldlead=None, after=5, before=0):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.line_spacing = 1.18
    if boldlead and text.startswith(boldlead):
        r = p.add_run(boldlead); set_run_font(r, size=10.5, bold=True)
        r2 = p.add_run(text[len(boldlead):]); set_run_font(r2, size=10.5)
    else:
        r = p.add_run(text); set_run_font(r, size=10.5)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent = Cm(.55)
    p.paragraph_format.first_line_indent = Cm(-.25)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.14
    r = p.add_run(text); set_run_font(r, size=10.2)
    return p


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(style=f'Heading {level}')
    p.paragraph_format.space_before = Pt(10 if level == 1 else 6)
    p.paragraph_format.space_after = Pt(5)
    r = p.add_run(text)
    set_run_font(r, name='黑体', size=14 if level == 1 else 11.5, bold=True, color=(31,78,121))
    return p


def add_page_number(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run('沙溪共同排口硫酸盐变更技术审查意见   ·   ')
    set_run_font(r, size=8, color=(100,116,139))
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), 'PAGE')
    p._p.append(fld)


def docx_build():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21); sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0); sec.bottom_margin = Cm(1.8)
    sec.left_margin = Cm(2.15); sec.right_margin = Cm(2.15)
    add_page_number(sec)
    styles = doc.styles
    for name in ['Normal', 'Body Text', 'List Bullet']:
        st = styles[name]
        st.font.name = '宋体'; st._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        st.font.size = Pt(10.5)

    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(28); p.paragraph_format.space_after = Pt(7)
    r = p.add_run('沙县共同排口硫酸盐变更申请'); set_run_font(r, name='黑体', size=21, bold=True, color=(31,78,121))
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(16)
    r = p.add_run('技术审查意见'); set_run_font(r, name='黑体', size=22, bold=True, color=(31,78,121))
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(18)
    r = p.add_run('审查时点：2023年6月申请材料   |   受审排口：青州长桦与水南马铺共同入沙溪排口')
    set_run_font(r, size=10, color=(78,91,108))
    add_table(doc, ['事项', '审查意见'], [
        ('结论性质', '技术诊断意见，供主管部门判断；不代替行政机关作出许可、审批或准入决定。'),
        ('采用依据', '题干所列2022论证报告、2023补充更正说明、2023变更申请书、布局规划正文及附表附图、HJ 2.3—2018、GB 3838—2002和GB 18918—2002原版；未纳入2023年6月之后项目事实。'),
        ('核心判断', '现有材料可支持对设计源强进行算术复核和开展诊断性模型计算；尚不足以支持硫酸盐2500 mg/L变更的无条件技术认可，也不能用报告环境容量残余或未核实削减量证明新增常规污染物已获总量空间。'),
    ], widths=[3.1, 13.5], size=9)
    add_p(doc, '本意见严格区分原件事实、申请人陈述/假设和本次诊断条件。源强年量均按365天核算；计算位数用于复核，不能提高原始数据的准确度。', after=10)

    add_heading(doc, '一、审查结论与分期采用意见', 1)
    add_p(doc, '不建议依据当前提交材料直接确认“硫酸盐变更已具备充分技术支持”。主要缺口是：2500 mg/L来源文件未随附；GB 3838中的硫酸盐250 mg/L并非本河段按Ⅱ类适用的硫酸盐标准；背景值取自下游W2且仅三日；二维预测未说明衰减系数，忽略岸边反射后在有限河宽内缺失约36.460%源质量；远期6000 m浓度剖面需采用有限河宽公式修正。补充后的远期断面均值与报告不反射计算接近，但近岸和对岸浓度高于原剖面，且证据尚不足以将该诊断当作已验证的达标结论。')
    add_p(doc, '近期：现阶段可采用长桦4000 m³/d、硫酸盐2500 mg/L作为申请设计工况开展保守核算，但应先完成本意见第七节所列源项、受纳水体、运行和总量补证。主管部门在证据闭合前不宜将“低于250 mg/L参照值”或“容量有余量”作为批准依据。若仅依据题干指定的B→A削减情景，则近期4000 m³/d超过该组削减可支持上限400 m³/d；此情景不能直接等同项目实际可接纳量。')
    add_p(doc, '远期：长桦扩至8000 m³/d后，共同口设计总水量10000 m³/d，硫酸盐按本次假设达到20 t/d、7300 t/a；不得以近期诊断结果自动外推。扩容前需重新核定源强和累积负荷，复测枯水条件下水文与硫酸盐背景，按有限河宽模型重新预测并完成校核，另行核定总量/削减边界及工程运行能力。')
    add_p(doc, '行政状态：申请人陈述2022年论证报告于2022年2月22日获批，但本批附件未提供该批复原件；2023申请书申请人签章、申请日期和河道/生态环境部门意见栏为空。因此，仅凭本批材料不能认定2022批复具体条件，也不能证明本次变更已受理或获批。', boldlead='行政状态：')

    add_heading(doc, '二、参数、证据及分期源强', 1)
    add_p(doc, '申请资料把共同排口分为长桦近期4000、远期8000 m³/d和马铺2000 m³/d。硫酸盐调整只列于长桦；补充说明称由原600调整为2500 mg/L。马铺表中未列硫酸盐。本次将马铺硫酸盐暂按0计，仅用于诊断计算，不视作“零排放”事实。两厂常规设计出水浓度均按COD 50、BOD₅ 10、SS 10、NH₃-N 5、TP 0.5 mg/L；TN只列马铺15 mg/L，长桦未列。资料定位：02《补充更正说明》表2-1、表2-2；长桦2500的依据为申请人叙述其可研报批稿，未附该可研原件。')
    add_table(doc, ['阶段/来源', 'Q (m³/d)', 'SO₄²⁻设计浓度 (mg/L)', 'SO₄²⁻负荷 (t/d)', 'SO₄²⁻负荷 (t/a)', '共同口混合浓度 (mg/L)'], [
        ('近期 长桦', '4000', '2500（原600）', '10.000（原2.400）', '3650.000（原876.000）', '—'),
        ('近期 马铺', '2000', '未列；诊断按0', '0（假设）', '0（假设）', '—'),
        ('近期合计', '6000', '—', '10.000', '3650.000', '1666.667'),
        ('远期 长桦', '8000', '2500（原600）', '20.000（原4.800）', '7300.000（原1752.000）', '—'),
        ('远期 马铺', '2000', '未列；诊断按0', '0（假设）', '0（假设）', '—'),
        ('远期合计', '10000', '—', '20.000', '7300.000', '2000.000'),
    ], widths=[2.8, 2.0, 3.2, 2.3, 2.5, 3.0], size=8.4)
    add_p(doc, '硫酸盐调整导致源质量相对600 mg/L口径增加：近期+7.600 t/d、+2774 t/a；远期+15.200 t/d、+5548 t/a。上表的共同口浓度是两股污水按水量加权的浓度，未计入河水稀释；日年负荷由分厂Q×C独立复算。')
    add_table(doc, ['项目', '近期正确值', '远期正确值', '材料差异及采用口径'], [
        ('COD', '0.300 t/d；109.500 t/a', '0.500 t/d；182.500 t/a', '按两厂合计Q×50 mg/L；若仅按报告注记将CODCr折CODMn，远期暂为73.000 t/a，须验证关系。'),
        ('BOD₅、SS', '各0.060 t/d；21.900 t/a', '各0.100 t/d；36.500 t/a', '按两厂浓度汇总。'),
        ('NH₃-N', '0.030 t/d；10.950 t/a', '0.050 t/d；18.250 t/a', '报告表5-8近期10.92 t/a有四舍差；本次统一365天得10.95。'),
        ('TN', '0.030 t/d；10.950 t/a', '0.030 t/d；10.950 t/a', '仅马铺2000×15 mg/L。报告表5-8、申请表将近期/远期写成0.090/0.150 t/d，分别高3倍/5倍。'),
        ('TP', '0.003 t/d；1.095 t/a', '0.005 t/d；1.825 t/a', '报告表5-8列近期0.030、远期0.050 t/d，均高10倍；补充说明分厂表2-1/2-2的算术正确。'),
    ], widths=[2.4, 3.1, 3.1, 7.2], size=8.3)
    add_p(doc, '采用分厂、分期表2-1/2-2重新核算的源强用于本次设计负荷。表5-8/申请书的错误汇总不用于后续预测。上述设计值是核算上限/工况输入，不是实际稳定排放负荷；许可与启动总量仍需由有效排污许可、环评/批复和实际监测流量浓度核对。申请表列单一10000 t/d及365万t/a口径，未拆近期/远期，且其TP年量与日量乘365不一致。')

    add_heading(doc, '三、受纳水体目标、监测背景与二维模型条件', 1)
    add_p(doc, '2022论证报告PDF p45/印刷p37列排口所在水域为“沙溪列东大桥上游300m—青州大桥”、水功能二级区为“沙溪永安、三明市区、沙县工业、景观、农业用水区”，描述为Ⅲ类；同时报告按福建省国省控断面考核将沙溪干流CODMn、NH₃-N、TP取Ⅱ类目标（PDF p84/印刷p76：4、0.5、0.1 mg/L）。应由主管部门核清具体控制断面、水功能区目标及排口评价采用的约束，不能把一个类别陈述替换另一个。')
    add_p(doc, '硫酸盐标准：GB 3838—2002表1列水质类别基本项目但不含硫酸盐；表2（PDF物理p6/标准印刷p3）将硫酸盐250 mg/L列为集中式生活饮用水地表水源地补充项目。报告描述该排口非饮用水源保护区（PDF p45/印刷p37）。因此，补充说明所称“Ⅱ类250 mg/L”缺乏该标准表格依据。250 mg/L仅可在主管部门确认适用范围前作为筛查参考，不是本案Ⅱ类硫酸盐限值。')
    add_p(doc, '补充说明表3-3列W1上游500 m三日83、85、89 mg/L；W2下游1500 m三日90、87、88 mg/L。其取最不利90作为Ch，但最大值来自下游W2，不是上游背景断面；监测期只有2022-11-10至12日，缺少与模型枯水流量同步的采样、季节覆盖、分析质控与断面横向代表性材料。因此本模型保留90仅作诊断输入，不能据此建立长期/不利背景范围。')
    add_p(doc, '水文/适用性：报告采用Qh=51.37 m³/s（称官蟹电站最小生态下泄）、B=238 m、H=3.7 m、u约0.058335 m/s；补充给Ey=0.335 m²/s（2022报告PDF p83/印刷p75表6-1；补充说明§3）。HJ 2.3—2018表4/模型适用条件允许垂向均匀时采用河流二维模型；完全混合后可用一维/均匀混合（PDF p15/印刷p12）。HJ §7.10.1.1允许受控排放采用最小生态流量作预测条件之一（PDF p17/印刷p14），但§7.11—7.12要求参数依据、模型适用和验证/质量守恒等得到说明（PDF p18/印刷p15）。材料未提供本河段横向扩散实测、模型校准或同时段水位流量剖面。')

    add_heading(doc, '四、硫酸盐模型独立复算及采用范围', 1)
    add_p(doc, '模型采用HJ 2.3—2018附录E岸边连续稳定排放式E.35，并按有限河宽岸边反射式E.37复核（PDF p38/印刷p35）；混合过程长度按式E.1（PDF p32/印刷p29）。使用Ch=90、u=51.37/(238×3.7)=0.0583352 m/s、Ey=0.335、H=3.7、k=0、B=238和由硫酸盐负荷换算的M。取k=0是申请材料未明示k时为复现其表格而采用的诊断假设，不是已实测验证的衰减结论。')
    add_table(doc, ['复核项目', '报告值/报告口径', '本次结果', '说明'], [
        ('近期500m近岸', '95.64 mg/L（表3-4）', '95.646 mg/L', 'E.35，以10 t/d SO₄²⁻、90背景复现。'),
        ('远期500m近岸', '101.28 mg/L（表3-5）', '101.292 mg/L', 'E.35，以20 t/d复现。'),
        ('远期6000m近岸/对岸，不反射', '表3-5约93.26 / 92.16 mg/L', '93.260 / 92.161 mg/L', '无限宽E.35在有限河宽0–238 m内仅容纳约63.5397%源质量，不能作为质量闭合的全断面剖面。'),
        ('远期6000m近岸/对岸，有限宽E.37', '原剖面未处理两岸反射', '94.528 / 94.484 mg/L', '实际河宽边界的镜像反射计算；横向梯度很小但仍可见。'),
        ('远期6000m断面均值', '原剖面不足以闭合', '94.506 mg/L', '对0–238m按1m网格复合Simpson积分；平均增量与M/(Qh)相符。'),
        ('质量闭合比例', '未提供', '1.000000', '反射式断面回收质量/输入质量；报告的小数输入精度低于显示精度。'),
        ('混合段长度', '3270.889 m', '4360.126 m', '以原参数代入HJ E.1；较原报告长约1089.237 m，报告长度计算需更正。'),
    ], widths=[3.3, 3.1, 3.1, 7.0], size=8.3)
    add_p(doc, '镜像求和截断精度：N=5与N=10在6000m两岸计算值差异小于0.000001 mg/L（本组参数下），故N=10足以覆盖可报告精度；本次横向积分采用1m复合Simpson求积，闭合比约1.000000。表格保留至少三位小数，但B、H、Ey、Ch及流量来自有限位数/短期监测，不能把结果解释到微量级。源文件计算脚本和逐点Excel公式留存于答卷/计算及工作簿。')
    add_p(doc, '完全混合交叉复核：忽略排放水量时，近期Ch+M/Qh=92.253 mg/L，远期=94.506 mg/L；远期与有限宽断面均值吻合。按HJ E.2把排放水量计入时，近期92.129 mg/L、远期94.294 mg/L。前一组把污染物质量加到河流Qh上，和二维公式一致；后一组增加排放水体积导致额外稀释，单列为体积计入核验，不能与前一口径混作同一个预测结果。')
    add_p(doc, '安全裕量与工况：相对补充说明引用的250 mg/L筛查值，6000m有限宽结果尚低于该值约155.5 mg/L，但该限值并未证实适用于该功能水域，背景90又取自下游，故此差值不是法定达标裕量。模型校正较原无反射远期剖面使近岸增加约1.269 mg/L、对岸增加约2.323 mg/L。报告称长桦无硫酸盐处理；只有在同样水量和2500 mg/L源浓度时，正常/事故硫酸盐源强才相同。材料没有给出事故时流量、绕排、进水波动或硫酸盐峰值；不能由该假设推出事故情景已覆盖。')
    add_p(doc, '可采用范围：500m复现证明申请模型运算与其表格一致；有限宽6000m剖面和完全混合仅为独立诊断。待核实硫酸盐排放标准/管控目标、上游背景及水文代表性，并取得Ey/k和模型验证依据前，不宜把上述浓度当作实际环境预测保证值或无条件许可依据。')

    add_heading(doc, '五、常规污染物容量核算审查', 1)
    add_p(doc, '2022报告PDF p92/印刷p84表6-16列目标CODMn 4、NH₃-N 0.5、TP 0.1 mg/L，背景2.2、0.417、0.07 mg/L，Qp=0.1157 m³/s（10000 m³/d）、Cp列CODcr 50、NH₃-N 5、TP0.5，u=0.058 m/s、K=2.31×10⁻⁶ s⁻¹（0.2/d）。表内未列计算距离x；报告文字的计算河段为官蟹电站—水汾桥。')
    add_p(doc, '指标可比性：评价目标是CODMn，排放源项写CODcr。报告在源强表6-2注称CODMn与CODCr按1:2.5换算，但表6-16把CODcr 50直接放入Cp，缺少该换算/使用依据说明。本次不擅自补入实测转换关系，而分别按Cp=50和按报告注记暂折为20 mg/L作诊断敏感性。')
    add_table(doc, ['指标/源项口径', '报告容量 t/a', 'x=6000m诊断复算 t/a', '无衰减上限 t/a', '判断'], [
        ('CODMn，Cp=CODCr 50', '8939.78', '3544.504', '6494.612', '报告值高于流量/目标约束下理论上限；且浓度指标不一致。'),
        ('CODMn，按注记暂换算Cp=20', '8939.78', '3630.698', '6494.612', '换算可降低源项浓度但仍不能复现报告容量；转换关系须实测/依法确认。'),
        ('NH₃-N，Cp=5', '256.28', '265.511', '812.733', 'x=6000m诊断值接近但不等于报告值；需给出真实计算x及参数来源。'),
        ('TP，Cp=0.5', '70.10', '71.633', '812.733', '采用K=0.2/d仅因表中统一取值；报告未证明TP可用该衰减系数。'),
    ], widths=[3.0, 2.2, 3.2, 2.5, 5.5], size=8.2)
    add_p(doc, '复核值按报告公式M=(Cs−Cx)(Qh+Qp)、C0=(CpQp+ChQh)/(Qp+Qh)、Cx=C0e^(−Kx/u)诊断，x=6000m仅为本次比较条件，不能说是报告重现。尤其COD无论Cx取何非负值，最大容量≤Cs×(Qh+Qp)×31.536=6494.612 t/a，仍低于报告8939.78 t/a，表明报告数值与表列参数/公式不相容。')
    add_p(doc, '表6-17的总容量扣减既有源和“本项目”后，剩余CODMn 7385.09、NH₃-N 123.17、TP69.31 t/a的减法算术可以对上；但所列项目负荷1025.65/121.55/0.37 t/a不能由本次分厂远期设计源强复核。远期正确源强为CODCr182.5 t/a（仅按报告注记暂折CODMn73.0）、NH₃-N18.25、TP1.825 t/a。应补齐容量计算单元边界、x、源项指标转换、各既有排口近年负荷和可用于本项目的限制排污总量/削减凭证，重算后再判断是否有余量。')

    add_heading(doc, '六、布局规划准入与削减边界', 1)
    add_p(doc, '《福建省入河排污口布局规划附表附图》PDF p34/印刷p28行346列明“列东大桥上游300m—青州大桥”属严格限设排污区，规划基线现状水质状态填“达标”，依据包括沙溪梅列段、沙溪沙县段重要湿地；相邻下游区段见行347。规划正文PDF p100/印刷p94 §5.2(2)(ii)规定，在现状入河量未削减到限制总量范围内或水质未达目标前，原则上不得新建/扩大；达到条件后也要求不新增污染物入河量、可采取“以新带老、削老增新”并严格限制新排口。§5.2(2)(iii)要求严格限设区排口用数学模型预测；§5.2(3)(i)要求园区污水处理厂纳入论证范围并限制污染物量/种类。规划表的基线“达标”不能替代项目边界内的现状负荷、限制总量及削减凭据。')
    add_p(doc, '可进入同一核算边界的量，须证明同一受纳水域/控制单元、同一污染物指标、同一时间口径，且减排发生、持续、可监测、可依法/由主管部门确认抵扣。2022报告PDF p87/印刷p79称其设置依赖马铺停止向马铺溪排放，并列CODCr 7.3、NH₃-N 2.19、TP 0.365 t/a减排；这属于论证前提，不是本批材料证明的实际完成、同边界或主管部门核定抵扣量。亦不能将CODCr减排抵扣CODMn新增。长桦与马铺共用物理出口本身不证明其污染总量或既有排口削减属于同一控制边界。')
    add_heading(doc, '条件化日量筛查（不作已证实量）', 2)
    add_p(doc, '按题干假定旧马铺2000m³/d满负荷，一级B升级一级A，全部削减可抵扣；水温>12℃，总磷为2006年1月1日起建设档。GB 18918—2002原版PDF p6/印刷p5表1：COD 60→50、NH₃-N 8→5、TP 1→0.5 mg/L。')
    add_table(doc, ['污染物', '假定削减浓度差 mg/L', '马铺可用削减 t/d', '长桦4000毛增 t/d', '长桦净增 t/d', '长桦净增 t/a', '按这组削减Q上限 m³/d'], [
        ('COD', '10', '0.020', '0.200', '0.180', '65.700', '400'),
        ('NH₃-N', '3', '0.006', '0.020', '0.014', '5.110', '1200'),
        ('TP', '0.5', '0.001', '0.002', '0.001', '0.365', '2000'),
    ], widths=[2,2.5,2.4,2.6,2.3,2.3,3.0], size=8.1)
    add_p(doc, '三项均以标准差×2000 m³/d计算。长桦Qmax=削减t/d×10⁶÷长桦一级A浓度；COD控制，上限400 m³/d。仅这组标准差抵扣不足以覆盖长桦近期4000 m³/d。本批材料未证明旧马铺实际按一级B满负荷排放、已升级至一级A、削减已经实现或主管部门确认同一边界，因此0.020/0.006/0.001 t/d是诊断条件结果，不是实际可用量。')
    add_p(doc, '敏感性：若水温≤12℃，氨氮B/A为15/8 mg/L，氨氮削减量变为0.014 t/d、对应长桦上限1750 m³/d；COD仍为400 m³/d控制。若TP按2006年前档B=3、A=0.5，TP削减量变为0.005 t/d、上限10000 m³/d，COD仍控制。若实际流量、浓度基线、建设年份/水温、排放标准或核算边界改变，须以核定实绩及适用标准重新计算三项削减与Q上限。')

    add_heading(doc, '七、分期处理条件与补件清单', 1)
    add_table(doc, ['阶段/事项', '启动或扩容前应提交/落实', '解决的审查判断'], [
        ('硫酸盐源项', '提交经批准/审定的长桦可研报批稿相关水质页、项目环评及批复/排污许可对应硫酸盐条款、两家入园企业进水协议与水质控制值、处理工艺及无硫酸盐去除的说明、长桦设计保证值；提交马铺硫酸盐排放浓度及实测结果。', '证明2500 mg/L来源和法律/许可边界；确定马铺是否为零、共同口真实源质量和启动条件。'),
        ('背景与目标', '取得主管部门对所在控制单元水功能目标、国省控断面控制要求和硫酸盐参照/目标的书面确认；补充上游对照断面和排口近区硫酸盐采样方案，覆盖枯水/丰水及与流量同步的监测数据、检测方法/质控。', '确定250 mg/L是否可用于本河段及模型背景上下界，避免用下游W2替代上游背景。'),
        ('水文与模型', '提交Q=51.37 m³/s的来源、频率/保证率及断面对应关系，补测/提供B、H、流速剖面和横向扩散系数依据；更正Lm计算；提交二维模型方程参数、k取值说明、有限河宽岸边反射、网格/收敛和质量守恒校验，必要时用现场剖面校准。', '证明模型适用、输入可代表不利工况，并核实6000m及控制断面预测。'),
        ('常规总量/容量', '按同一污染物指标重编两厂分厂、近期/远期及正常/事故源强表；交代TN实际排放，纠正表5-8/申请表TN、TP量；提交CODCr/CODMn成对样品或适用换算依据；补完整容量模型x/边界/K及既有排口近年流量浓度、许可量/实际量和削减凭证。', '确定项目负荷、容量是否可复现、标准目标与排放量可比性以及真实新增常规总量。'),
        ('马铺削减抵扣', '提交马铺改造/停排验收、升级前后有代表性的流量与COD/NH₃-N/TP监测、实际运行时间、排污许可变更/关闭记录和边界图；由主管部门逐污染物确认可抵扣总量、时段、受纳水域边界及持续性。', '将题干诊断情景与依法可用削减量区分，判断规划“以新带老”条件是否满足。'),
        ('运行与事故防控', '明确共同口流量、硫酸盐、COD、NH₃-N、TP及pH的监测/记录频率、超限停排或调蓄阈值、异常进水和停电/故障时截流方案；补集水池/事故池容量、联锁及应急预案和演练记录。', '保证2500 mg/L设计值不被瞬时高浓度或旁路排放突破，补足事故情景判断。'),
        ('远期扩容', '长桦扩至8000 m³/d前重新提交扩容工况环评/许可、两厂实测源项和水文季节数据、有限宽模型预测、总量边界/新增削减、第三方取水与湿地影响材料，并通过主管部门复核。', '避免把近期预测、背景和削减量直接外推至10000 m³/d共同口。'),
        ('行政材料', '提供2022年2月22日明环水沙〔2022〕1号批复原件及附加条件；补齐2023申请书签章、申请日期和河道主管机关、生态环境部门意见/受理记录。', '确认既有批准的法律边界、当前变更申请程序状态和主管意见。'),
    ], widths=[2.5, 8.1, 5.3], size=7.8)
    add_p(doc, '建议主管部门在上述补件完成前，将本次计算仅作为问题定位与补正依据。补正后应以经确认的排放标准、实际流量浓度和控制边界重跑近期与远期，明确可核定的排放量和运行条件，再作许可判断。')

    add_heading(doc, '八、原件索引与复核文件', 1)
    add_table(doc, ['原件', '本意见引用位置/用途'], [
        ('01_2022入河排污口论证报告.pdf', 'PDF p45/37区段；p80/72表5-8；p83/75表6-1/§6.2.3；p84/76评价目标；p87/79马铺减排前提；p92—93/84—85表6-16/17容量。'),
        ('02_2023补充更正说明.docx', '§2表2-1/2-2源强；§3表3-1—3-5水文、背景和预测。无稳定页码，按节号/表号引用。'),
        ('03_2023变更申请书.docx', '表1—3；申请人陈述2022批复及变更；签章、日期、主管部门意见栏为空。'),
        ('04_福建省入河排污口布局规划正文.pdf', 'PDF p100/94 §5.2准入及园区污水厂要求。'),
        ('05_福建省入河排污口布局规划附表附图.pdf', 'PDF p34/28行346—347分区、状态及湿地依据。'),
        ('06_HJ2.3-2018.pdf', 'PDF p15/12表4；p17/14 §7.10.1.1；p18/15 §§7.11—7.12；p32/29式E.1；p38/35式E.35、E.37。'),
        ('07_GB3838-2002.pdf', '扫描件：PDF物理p5/印刷p2表1无SO₄²⁻；p6/印刷p3表2硫酸盐250 mg/L用途。核读记录见答卷/核读提取。'),
        ('08_GB18918-2002原版.pdf', 'PDF p6/印刷p5表1 A/B限值；p9/印刷p8 §4.4.5建设时间。'),
    ], widths=[5.3, 10.7], size=7.2)
    doc.save(DOCX_PATH)


if __name__ == '__main__':
    CALC.mkdir(parents=True, exist_ok=True)
    xlsx_build()
    docx_build()
    print(DOCX_PATH)
    print(XLSX_PATH)
