from pathlib import Path
from math import *
from docx import Document
from docx.shared import Inches,Pt,Cm,RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
p=Path('/root/Work/work261116/工作区/2026_1116_01/第02轮'); o=p/'标准答案附件'; w=p/'制作核验/角色4'
s=(o/'独立标答.md').read_text();(w/'独立标答.md').write_text(s)
d=Document();sec=d.sections[0];sec.top_margin=Cm(2);sec.bottom_margin=Cm(2);sec.left_margin=Cm(2.3);sec.right_margin=Cm(2.3)
for name in ['Normal','Title','Heading 1','Heading 2']:
 st=d.styles[name];st.font.name='Noto Sans CJK SC';st._element.rPr.rFonts.set(qn('w:eastAsia'),'Noto Sans CJK SC');st.font.size=Pt(10.5 if name=='Normal' else 16 if name=='Title' else 13)
 st.paragraph_format.space_after=Pt(7);st.paragraph_format.line_spacing=1.15
for line in s.splitlines():
 if not line:continue
 if line.startswith('# '):d.add_heading(line[2:],0)
 elif line.startswith('## '):d.add_heading(line[3:],1)
 else:d.add_paragraph(line)
footer=sec.footer.paragraphs[0];footer.alignment=2;footer.add_run('技术审查意见  ·  ')
fld=OxmlElement('w:fldSimple');fld.set(qn('w:instr'),'PAGE');footer._p.append(fld)
d.save(o/'技术审查意见.docx')
wb=Workbook();wb.remove(wb.active)
def sheet(name,heads,rows,widths=None):
 ws=wb.create_sheet(name);ws.append(heads)
 for row in rows:ws.append(row)
 ws.freeze_panes='B2';ws.auto_filter.ref=ws.dimensions
 for c in ws[1]:c.fill=PatternFill('solid',fgColor='183F55');c.font=Font(name='Noto Sans CJK SC',size=10,bold=True,color='FFFFFF');c.alignment=Alignment(wrap_text=True,vertical='center')
 for row in ws.iter_rows(min_row=2):
  for c in row:
   c.font=Font(name='Noto Sans CJK SC',size=10,color='164F82' if c.data_type=='f' else '202020');c.alignment=Alignment(vertical='top',wrap_text=True)
   if c.data_type=='f' or isinstance(c.value,(int,float)):c.number_format='0.000000'
  if row[0].row%2==0:
   for c in row:c.fill=PatternFill('solid',fgColor='F0F5F7')
 ws.row_dimensions[1].height=30
 for j in range(1,len(heads)+1):ws.column_dimensions[get_column_letter(j)].width=(widths or [24]*len(heads))[j-1]
 ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.orientation='landscape';ws.page_setup.paperSize=ws.PAPERSIZE_A3;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=0;ws.print_title_rows='1:1';ws.print_options.horizontalCentered=True
 ws.print_area=ws.dimensions
 return ws
params=[
['天数',365,'d/a','题干统一核算','名义全年设计量，不是实测年排放'],
['河流流量Qh',51.37,'m³/s','02表3-1','电站最小生态下泄量，需验证代表性'],
['河宽B',238,'m','02表3-1','恒定矩形断面诊断'],
['水深h',3.7,'m','02表3-1','同上'],
['流速u',.058335,'m/s','02表3-1','主采用组'],
['横向扩散Ey',.335,'m²/s','02表3-1后文字','主采用明示数值'],
['水力坡降I',.001,'无量纲','02表3-1：1‰','不是1%'],
['背景Ch',90,'mg/L','02表3-3，六值最大','下游最不利值，非已验证枯水上游值'],
['硫酸盐k',0,'s⁻¹','02第3节无处理能力假设','沿用诊断保守不衰减'],
['离岸a',0,'m','01 PDF81/正文73','明示岸边源'],
['长桦近期Q',4000,'m³/d','02表2-1','设计'],
['长桦远期Q',8000,'m³/d','02表2-2','设计'],
['马铺Q',2000,'m³/d','02表2-1/2-2','设计；诊断满负荷'],
['长桦硫酸盐C',2500,'mg/L','02表2-1/2-2','变更后设计'],
['长桦硫酸盐原C',600,'mg/L','02表2-1/2-2','变更前'],
['马铺硫酸盐C',0,'mg/L','02表2-1/2-2为/','仅诊断不计，须核证非零可能'],
['COD一级A',50,'mg/L','08表1 PDF6；02表2-1','控制设计值'],
['BOD5一级A',10,'mg/L','08表1 PDF6；02表2-1','控制设计值'],
['SS一级A',10,'mg/L','08表1 PDF6；02表2-1','控制设计值'],
['氨氮一级A高温',5,'mg/L','08表1注② PDF6','水温>12℃'],
['TN一级A',15,'mg/L','08表1 PDF6','分厂来源不等于共同控制上限'],
['TP一级A',.5,'mg/L','08表1 PDF6','题设2006年起建设档'],
['硫酸盐参照值',250,'mg/L','07表2 PDF6','水源地补充项目，无Ⅱ/Ⅲ分档'],
['秒/日',86400,'s/d','单位换算','固定'],
['COD一级B',60,'mg/L','08表1 PDF6','诊断'],
['氨氮一级B高温',8,'mg/L','08表1注② PDF6','诊断>12℃'],
['TP一级B',1,'mg/L','08表1 PDF6','题设2006年起建设档'],
['高砂背景CODMn',2.2,'mg/L','01表6-16 PDF92','2020年1月背景'],
['高砂背景氨氮',.417,'mg/L','01表6-16 PDF92','同上'],
['高砂背景TP',.07,'mg/L','01表6-16 PDF92','同上'],
['原报告衰减K',2.31e-6,'s⁻¹','01表6-16 PDF92','CODMn/NH3参考，TP无依据'],
['几何流量','=B4*B5*B6','m³/s','Q=uBh','舍入核验'],
['泰勒Ey g9.8','=(0.058*B5+0.0065*B4)*SQRT(9.8*B5*B8)','m²/s','01 PDF81','重现Lm笔误来源'],
['泰勒Ey g9.81','=(0.058*B5+0.0065*B4)*SQRT(9.81*B5*B8)','m²/s','02第3节','解释原表两位小数差异']]
sheet('参数证据',['参数','值','单位','原件位置','采用条件'],params,[25,20,14,34,50])
# source rows
rows=[]
for period,qrow in [('近期',12),('远期',13)]:
 for fac,qr in [('长桦',qrow),('马铺',14)]:
  for pol,cr in [('COD',18),('BOD5',19),('SS',20),('氨氮',21),('TN',22),('TP',23),('硫酸盐',15)]:
   r=len(rows)+2;c=f"='参数证据'!B{cr}";note='设计上限'
   if pol=='TN' and fac=='长桦':c=0;note='来源假设，须实测，不改变15 mg/L控制要求'
   if pol=='硫酸盐' and fac=='马铺':c="='参数证据'!B17";note='仅诊断不计'
   rows.append([period,fac,pol,f"='参数证据'!B{qr}",c,f'=D{r}*E{r}/1000',f'=F{r}/1000',f"=G{r}*'参数证据'!B2",f"=F{r}*1000/'参数证据'!B25",note])
sheet('分厂源强',['阶段','污水厂','污染物','水量m³/d','浓度mg/L','日量kg/d','日量t/d','年量t/a','速率g/s','口径'],rows,[12,12,14,18,18,18,18,18,18,44])
rows=[]
for per,qrow in [('近期',12),('远期',13)]:
 for pol in ['COD','BOD5','SS','氨氮','TN','TP','硫酸盐']:
  r=len(rows)+2; rows.append([per,pol,f"='参数证据'!B{qrow}+'参数证据'!B14",f'=SUMIFS(分厂源强!F:F,分厂源强!A:A,A{r},分厂源强!C:C,B{r})',f'=D{r}*1000/C{r}',f"=D{r}*'参数证据'!B2/1000",'TN为来源预测；硫酸盐假设马铺不计；其余名义设计上限'])
sheet('共同口汇总',['阶段','指标','共同水量m³/d','日量kg/d','加权浓度mg/L','年量t/a','口径'],rows,[12,16,20,20,24,20,60])
rows=[['近期TN共同浓度控制',6000,15,'=B2*C2/1000','=D2*365/1000','上限，不冒作分厂实测'],['远期TN共同浓度控制',10000,15,'=B3*C3/1000','=D3*365/1000','上限，不冒作分厂实测'],['近期原硫酸盐',4000,600,'=B4*C4/1000','=D4*365/1000','共同原浓度400'],['远期原硫酸盐',8000,600,'=B5*C5/1000','=D5*365/1000','共同原浓度480'],['近期硫酸盐增量',4000,'=2500-600','=B6*C6/1000','=D6*365/1000','变更差额'],['远期硫酸盐增量',8000,'=2500-600','=B7*C7/1000','=D7*365/1000','变更差额']]
sheet('口径与更正',['情景','水量m³/d','浓度mg/L','日量kg/d','年量t/a','用途'],rows,[35,20,20,20,20,45])
rows=[['正确E1主组',"=(0.11+0.7*SQRT(0.5-参数证据!B11/参数证据!B4-1.1*(0.5-参数证据!B11/参数证据!B4)^2))*参数证据!B6*参数证据!B4^2/参数证据!B7",'m','HJ E.1，花括号包0.11'],['正确E1 g9.8',"=B2*参数证据!B7/参数证据!B34",'m','泰勒未舍入Ey'],['复现3270.889错误',"=0.11+0.7*SQRT(0.5-1.1*0.5^2)*参数证据!B6*参数证据!B4^2/参数证据!B34",'m','0.11误置于乘积外，不能采用'],['正确E1 g9.81',"=B2*参数证据!B7/参数证据!B35",'m','补充g=9.81'],['几何流量差',"=参数证据!B3-参数证据!B33",'m³/s','明示流量减uBh']]
sheet('混合段长度',['项目','结果','单位','说明'],rows,[35,25,15,70])
# formula profile with direct params alias
h='参数证据!$B$5';u='参数证据!$B$6';E='参数证据!$B$7';B='参数证据!$B$4';Ch='参数证据!$B$9'
def image_expr(r,N):return f'{Ch}+C{r}/({h}*SQRT(PI()*{E}*{u}*A{r}))*('+ '+'.join(f'EXP(-{u}*(B{r}-2*({n})*{B})^2/(4*{E}*A{r}))' for n in range(-N,N+1))+')'
rows=[]
for x,y,m in [(500,0,115.74074074074075),(500,0,231.4814814814815),(6000,0,231.4814814814815),(6000,238,231.4814814814815)]+[(6000,y,231.4814814814815) for y in range(0,239,7)]:
 r=len(rows)+2;mf='=共同口汇总!D8*1000/参数证据!B25' if m<200 else '=共同口汇总!D15*1000/参数证据!B25'
 rows.append([x,y,mf,'='+image_expr(r,0),'='+image_expr(r,1),'='+image_expr(r,4),'='+image_expr(r,5),f'=ABS(F{r}-G{r})',f'=参数证据!B24-F{r}'])
sheet('二维预测',['x m','y m','源强g/s','原E35 mg/L','E37三项mg/L','镜像±4 mg/L','镜像±5 mg/L','截断差mg/L','参照裕量mg/L'],rows,[14,14,18,22,22,22,22,22,22])
rows=[]
for N in [0,1,2,3,4,5]:
 r=len(rows)+2;expr='+'.join(f'(ERF(({B}-2*({n})*{B})*SQRT({u}/(4*{E}*6000)))-ERF((-2*({n})*{B})*SQRT({u}/(4*{E}*6000))))' for n in range(-N,N+1));rows.append([N,'='+expr,f'=1-B{r}',f'=B{r}*共同口汇总!D15/1000','原式/有限镜像对0…B解析积分；通量除m'])
sheet('横断面守恒',['镜像正负项数N','质量闭合比','遗漏比例','实际回收t/d','计算说明'],rows,[24,22,22,22,65])
rows=[]
for per,sr in [('近期',8),('远期',15)]:
 r=len(rows)+2;rows.append([per,f'=共同口汇总!C{sr}/参数证据!B25',f'=共同口汇总!E{sr}',f'=B{r}*C{r}',f'=参数证据!B9+D{r}/参数证据!B3',f'=参数证据!B9+D{r}/参数证据!B33',f'=(参数证据!B9*参数证据!B3+D{r})/(参数证据!B3+B{r})',f'=B{r}/参数证据!B3'])
sheet('完全混合',['阶段','Qp m³/s','Cp mg/L','m g/s','忽略Qp mg/L','几何Q均值mg/L','计入Qp mg/L','Qp占Qh比例'],rows,[14,20,20,20,22,22,22,22])
vs=[['涌溪村1',2.19,.292,.0365],['涌溪村2',2.19,.292,.0365],['涌溪村3',1.314,.1752,.0219],['青州镇1',4.38,.584,.073],['青州镇2',1.314,.1752,.0219],['洽湖村',2.19,.292,.0365],['青山纸业',502.84225,7.3949,0],['德丰农牧',5.84,1.168,.1168],['金龙香料',.378,.00824,.00077],['涌欣工贸',.00593,.00031,.000025185],['隆军养殖',5.84,1.168,.074314],['盛春纸业',.55776,.0062748,.0006972]]
rows=[v+['01表6-17 PDF93；COD列口径待核；青山TP原为/，暂算0非证实0'] for v in vs]
rows += [['既有合计','=SUM(B2:B13)','=SUM(C2:C13)','=SUM(D2:D13)','仅原表算术'],['原列水环境容量',8939.78,256.28,70.10,'指标、衰减、X及边界均待核，不批准采用'],['原列本项目',1025.65,121.55,.37,'与远期源强不符'],['原表剩余复算','=B15-B14-B16','=C15-C14-C16','=D15-D14-D16','可复现原表算术，不能认可容量'],['远期设计名义年量','=共同口汇总!F9','=共同口汇总!F12','=共同口汇总!F14','CODCr；按50/5/.5连续365日，氨氮不代表实际全年温度'],['更正项目行机械差额','=B15-B14-B18','=C15-C14-C18','=D15-D14-D18','COD不可比，其余也非认可容量'],['远期减近期新增','=共同口汇总!F9-共同口汇总!F2','=共同口汇总!F12-共同口汇总!F5','=共同口汇总!F14-共同口汇总!F7','阶段新增，非相对既有马铺净新增'],['原假定CODMn 1:2.5','=B18/2.5','','','仅展示报告假定，缺项目实测关系，不批准'],['K折日','=参数证据!B32*参数证据!B25','','','d^-1；无TP衰减依据']]
sheet('常规容量核量',['来源或项目','COD列 t/a','氨氮 t/a','总磷 t/a','来源及限制'],rows,[31,23,23,23,80])
rows=[]
for pol,ar,br in [('COD',18,26),('氨氮',21,27),('总磷',23,28)]:
 r=len(rows)+2;rows.append([pol,f'=参数证据!B{br}',f'=参数证据!B{ar}','=参数证据!B14',f'=D{r}*(B{r}-C{r})/1000','=参数证据!B12',f'=F{r}*C{r}/1000',f'=G{r}-E{r}',f'=E{r}*1000/C{r}','诊断：同一边界、满负荷、全部抵扣、水温>12℃，TP2006年起档'])
rows+=[['总可接纳','','','','','','','','=MIN(I2:I4)','长桦；COD约束'],['共同口可接纳','','','','','','','','=I5+参数证据!B14','含马铺2000'],['低温氨氮',15,8,'=参数证据!B14','=D7*(B7-C7)/1000','=参数证据!B12','=F7*C7/1000','=G7-E7','=E7*1000/C7','≤12℃；其余不变，COD仍约束']]
sheet('日量接纳筛查',['指标','一级B mg/L','一级A mg/L','马铺m³/d','削减kg/d','长桦m³/d','新增kg/d','净增kg/d','长桦上限m³/d','条件'],rows,[15,18,18,18,18,18,18,18,22,60])
notes=[['源强修正','02表4-1硫酸盐近期3650.7改3650，远期6084.55改7300；03总磷18.25改1.825；02近期氨氮10.92改10.95、TP1.092改1.095','02表2-1/2-2、表4-1；03主要污染物表'],['目标','硫酸盐250为水源地补充项目，不是Ⅱ类或Ⅲ类分档标准','07表2 PDF6；01 PDF45/84'],['规划','346行严格限设区；容量剩余不能替代不新增入河量，诊断削减未证实实际可用','05 PDF34，第346/347行；04 PDF100 5.2(2)'],['程序','材料记载2022既有批复；2023申请意见栏空，专家复核不等于变更审批完成','02第1节、附件2；03意见栏'],['补件','实测源强及峰值；背景点位/季节水文；模型校核；容量同指标同边界；减排核证分配；旧口退出；工程验收在线监控事故联锁','对应Word第七节'],['公式使用','蓝色数字/公式为计算，黑色为输入。各表均有来源和条件。质量闭合采用增量浓度通量，未把背景重复算源强。','主计算Ey=.335；所有三位及以上小数均为复算精度']]
sheet('采用及补件',['事项','判断与动作','依据'],notes,[22,110,70])
# print heights adjusted
for ws in wb:
 for i in range(2,ws.max_row+1):ws.row_dimensions[i].height=45 if ws.title in ['参数证据','采用及补件','常规容量核量','日量接纳筛查'] else 33
 ws.sheet_view.showGridLines=False
wb.save(o/'复核工作簿.xlsx')
print('saved',len(wb.sheetnames),'sheets')
