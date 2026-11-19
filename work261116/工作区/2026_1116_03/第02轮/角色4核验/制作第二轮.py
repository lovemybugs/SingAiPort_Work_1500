from pathlib import Path
import sys, json, itertools, openpyxl
sys.path.insert(0,'/root/Work/work261116/工作区/2026_1116_03/第01轮/角色4核验/deps')
import xlsxwriter
from 模型独算 import solve,DEFAULT,GRADES,STATES,MASKS
R=Path('/root/Work/work261116/工作区/2026_1116_03');W=R/'第02轮/角色4核验';F=R/'第02轮/标准答案附件/象山县消防建设采购批次会审工作簿.xlsx';data=solve()
prior=openpyxl.load_workbook(R/'定稿候选/标准答案附件/象山县近期消防建设会审工作簿.xlsx',data_only=True)
wb=xlsxwriter.Workbook(F);wb.set_properties({'title':'象山县消防建设两批任务会审','subject':'2021年12月报批材料，五项普通站采购与分期','author':''})
base={'font_name':'宋体','font_size':11,'text_wrap':True,'valign':'top','border':1,'border_color':'#D9D9D9'}
fmt=wb.add_format(base);title=wb.add_format({**base,'bold':True,'font_size':16,'bg_color':'#DCE6F1'});hd=wb.add_format({**base,'bold':True,'bg_color':'#E7E6E6'});inp=wb.add_format({**base,'font_color':'#005A9C','bg_color':'#EAF4FF'});good=wb.add_format({**base,'bg_color':'#E2EFDA'});num=wb.add_format({**base,'num_format':'0'})
sheets={};textparts=[]
def sheet(name,widths,headers):
 s=wb.add_worksheet(name);sheets[name]=s;s.hide_gridlines(2);s.freeze_panes(3,1);s.set_landscape();s.set_paper(8);s.fit_to_pages(1,0);s.set_margins(.3,.3,.35,.35);s.set_footer('&C&"宋体,Regular"&9第 &P 页 / 共 &N 页',{'margin':.15});s.set_default_row(27);s.repeat_rows(0,2)
 for i,v in enumerate(widths):s.set_column(i,i,v,fmt)
 s.merge_range(0,0,0,len(headers)-1,name,title);s.set_row(0,30);s.write_row(2,0,headers,hd);return s
def rows(s,rs,height=90):
 for r,row in enumerate(rs,3):s.set_row(r,height);s.write_row(r,0,row,fmt)
 s.print_area(0,0,2+len(rs),len(rs[0])-1)
def f(s,r,c,formula,val):s.write_formula(r,c,formula,num if isinstance(val,(int,float)) else fmt,val)
def label(bits):return '+'.join(n for n,b in zip(['大目湾','工业园','西周'],bits) if b) or '不新启用'
def joins(ref,start,selected):
 return '='+'&'.join(f'IF({ref}!N{start+i}="首批优选","{label(bits)}；","")' for i,bits in enumerate(MASKS)),'；'.join(label(MASKS[i]) for i in selected)+'；' if selected else ''

opinions=[
('结论','原报批稿应先统一项目身份、近期等级、资产台账和概算边界，再确定两批建设采购任务。本次可确认原投资算术以及附题设条件的数量方案；不将诊断状态视为真实盘点，也不据此直接批准采购或投运。','历史时点2021年12月，近期至2025年；报告封面、表4.3、表13.1—13.2。'),
('范围与原预算','五项为现象山大队升级、石浦升级、大目湾、工业园、西周，原估算合计5330万元。其余项目4930万元单列：松兰山水上1850、六专职队3000、消火栓80；合计10260，较原10180高80。119中心及基地范围先核，不重复加价。','报告PDF128—130。训练基地PDF72依托旧大队，与PDF129计入大目湾须统一。'),
('基线与诊断','逐站7+4+2=13车，分类表合计12，差1的去向未明。基线保留7/4/2；诊断分别按6/4/2、7/3/2、7/4/1。三种诊断互斥；未确认差额原因，不认定真实丢失车辆。现产业园不向拟工业园转隶，也不进入五项资金。','报告PDF10—12表1.2、1.5；敏感性分配为题设约定。'),
('首批任务','两既有站的升级任务首批必办，原服务继续。默认额度3650万元、同班125人时，同一首批集合须在全部诊断状态可行：A最多两新站，保留大目湾+工业园及大目湾+西周；B最多两新站但仅工业园+西周；C最多一新站，选大目湾。','第一步只审首批资源；后批1680不得自动结转。现状人员列不抵扣同班需求。'),
('B口径的变化','仅基线时，大目湾+任一二级为3630万元/117人，可在首批额度内；差归石浦时，补购增加1辆、同班不变，金额变3715，超65万元。因此第一步跨状态共同可行的两站集合为工业园+西周，最不利3460万元/102人。','见存量与补购、状态组合、稳健组合。差额归产业园不影响本范围底座。'),
('限定站数后的重排','第二步不增加第一步新站数，在保持两批总额5330、首批人员125的条件下尽量保持或恢复大目湾优先：A不调；B从后批向首批调65，额度3715/1615，恢复大目湾+任一二级；C从首批向后批调870，额度2780/2550，首批仍大目湾。','重排须经审议；不是已有自动结转规则。两组等效B方案均保留。'),
('全启用保障','全五项最不利A4480万元/117人、B4735/132、C5245/162。A、B未超全启用150人；C须追加至少12名同班人员。C首批余款即使足够，总盘也足够，原后批1680仍不足两一级2550，须先调批次额度。','金额与同班人员是独立约束；所有保留车均编入班次，人员按建成总车数计算。'),
('采用前提','A的三个二级、B的工业园和西周二级均须逐站证明在城市建成区设置一级确有困难且经论证。C是未援引例外的一级通常配置对照，不等于实际项目已批准升级。数量补足也须核旧车适用、品种、技术性能及处置。','建标152—2017 PDF7、10、13、28—30；GB51080 PDF12。'),
('执行与补正','编制及主管部门统一大目湾、城南、丹西等近期任务；消防核逐车台账、可用性、车种和人员班次；财政及项目单位核通信、基地与道路费用归集。依据本表测算提出额度预留及前期任务；逐车证据未齐时不下达确定车种数量。核定后形成分批建设及采购清单，经相应审批验收并具备业务条件后投入执勤。','建议办理分工；具体证据和补正事项见对象任务与依据补正。'),
('页码与使用','“报告”指象山县消防专项规划_2021报批说明书.pdf；“建标”指城市消防站建设标准_建标152-2017.pdf；“GB51080”指城市消防规划规范_GB51080-2015_公开转载.pdf。均用PDF顺序页。参数表蓝格及候选等级可改；后续公式自动重算。','三份公开原件138+77+37=252页。静态会审说明为默认参数结果，改参后以计算表重审。')]
s=sheet('会审意见',[20,86,47],['事项','会审意见与默认结果','依据及条件']);rows(s,opinions,100)

# Retain complete evidence and explicit actions, replacing only former one-round model statements.
objects=[list(row) for row in list(prior['对象任务'].values)[3:] if row[0]]
for row in objects:
 row[3]=row[3].replace('三站比较也不另追加','本轮有限比较也不另追加').replace('不纳入本次三站资源比较','不纳入本次五项普通站有限比较').replace('本题明确不向新站转隶','本次比较不向新站转隶').replace('不得默默加入三站有限资源题','不纳入本次有限资源比较')
 if row[0]=='象山消防救援大队':row[3]+=' 本轮数量基线保7辆、净购0辆、总7辆、同班42人，非车400万元；只给最低总量结果，实际采购需装备方案确认。'
 if row[0]=='石浦消防救援站':row[3]+=' 本轮数量基线保4辆、净购1辆、总5辆、同班30人、935万元；差归石浦时保3购2，总5辆及同班30人不变，费用增至1020万元。'
 if row[0]=='现状产业园区站':row[3]+=' 诊断差归该站时其原车2改1，仅作统计敏感性，五项资源不受影响。'
s=sheet('对象任务',[20,35,38,65,30],['对象','现状或身份','原近期任务与金额','修订及本轮采用条件','来源']);rows(s,objects,133)
rules=[list(row) for row in list(prior['依据与补正'].values)[3:] if row[0]]
for row in rules:
 if row[0]=='人员计量口径':row[2]='新站按max(等级人数下限,最低车数×6)；既有两一级站按max(30,保留+净购后的总车数×6)。保留车全部同班编入；现状38/22/14未写同班，均不得抵扣本次人数。单班不等于总员额。'
 if row[0]=='预算采用边界':row[2]='大队非车100+300=400，其他四项非车650+200=850；统一85万元/车及各批完整费用均为题设比较约定。实际概算按审定等级、通信/基地/征地等范围重编；缺项金额待范围及计价依据核定。'
s=sheet('依据补正',[20,46,62,29,24],['事项','原件规则或事实','采用与补正','来源','建议办理单位']);rows(s,rules,105)

s=sheet('原投资核对',[25,13,14,13,13,15,14,12,18,50],['项目','建筑等','原列车辆艇费','器材','其他','复算小计','原列小计','差额','本轮归类','数量与来源（万元）'])
invest=[('象山大队',100,170,300,0,570,'五项','新增2车；PDF129'),('大目湾',650,425,200,0,1275,'五项','新增5车；含基地；PDF129'),('工业园',650,340,200,0,1190,'五项','新增4车；PDF129'),('石浦',650,255,200,0,1105,'五项','新增3车；PDF129—130'),('西周',650,340,200,0,1190,'五项','新增4车；PDF130'),('松兰山',350,1500,0,0,1850,'其余','1艘消防救援艇；PDF129')]+[(x,0,0,0,500,500,'其余','1车、1摩托及装备整包；不含征地；PDF130') for x in ['茅洋','高塘岛','泗洲头','定塘','新桥','大徐']]+[('市政消火栓',0,0,0,80,80,'其余','计划200个；PDF130')]
for i,row in enumerate(invest,3):
 name,b,v,e,o,total,grp,src=row;s.write_row(i,0,[name,b,v,e,o],fmt);f(s,i,5,f'=SUM(B{i+1}:E{i+1})',total);s.write(i,6,total,num);f(s,i,7,f'=F{i+1}-G{i+1}',0);s.write_row(i,8,[grp,src],fmt);s.set_row(i,46)
s.write('A18','五项原估算',hd);f(s,17,5,'=SUM(F4:F8)',5330);s.write('A19','其余项目',hd);f(s,18,5,'=SUM(F9:F16)',4930);s.write('A20','逐项合计',hd);f(s,19,5,'=SUM(F18:F19)',10260);s.write('G20',10180,num);f(s,19,7,'=F20-G20',80)
s.merge_range('A22:J23','五项原列购车2+5+4+3+4=18辆，1530万元；非车辆400+4×850=3800万元，共5330。逐项10260比原10180高80，差额同消火栓行，不据此确定编者原因。其余4930单列，不挪入五项批次比较。',fmt)
s.merge_range('A25:J26','原表未单列费用以0参与算术仅表示未分列，不能证明没有实际需求。119中心不单加金额；训练基地虽计入大目湾名称，依托旧大队的地点和工程边界仍需核定。原估算、数量补足测算、真实审定采购三者分别保留。',fmt);s.print_area('A1:J26')

s=sheet('参数',[32,18,62,9,20,18,20],['参数','值','说明','','等级','车辆下限','同班人数下限'])
paramrows=[('首批资金万元','p1_money'),('后批资金万元','p2_money'),('首批同班人数','p1_people'),('全启用同班人数','full_people'),('大队非车辆费万元','old_fixed'),('其他四项非车辆费万元','other_fixed'),('单车价万元','price'),('每辆车同班人数','per_car'),('现大队基线保留车','retained_d'),('现石浦基线保留车','retained_s'),('现产业园基线车','retained_i'),('两表统计差诊断辆数','gap')]
for r,(labelp,key) in enumerate(paramrows,3):s.write(r,0,labelp,fmt);s.write(r,1,DEFAULT[key],inp if r<11 else fmt);s.write(r,2,'题设比较条件' if r<=6 else ('报告PDF129—130及题设：固定费/统一单价' if r<=9 else '原件现状或题设诊断；不表示台账已确认'),fmt);s.set_row(r,33)
f(s,15,1,'=SUM(B4:B5)',5330);s.write('A16','两批总额万元',hd);s.write('C16','默认等于原五项5330；重排保持该总额，不自动结转。',fmt)
s.write_row('E4',['一级',5,30],fmt);s.write_row('E5',['二级',2,15],fmt);s.merge_range('E7:G11','建标2017表5、第12条及说明；既有两站近期一级固定。蓝色参数为比较输入，变更后仍须适用条件审查。',fmt)
s.write_row('A18',['口径','大目湾','工业园','西周','原件依据'],hd)
for k,gs in enumerate(GRADES):
 r=18+k;s.write(r,0,'ABC'[k],fmt);s.write_row(r,1,gs,inp);s.merge_range(r,4,r,6,['报告表4.3/13.1三二级；逐站须例外论证','报告近期目标大目湾一级，其余二级须论证','未援引二级例外的一级通常配置对照'][k],fmt);s.set_row(r,52);s.data_validation(r,1,r,3,{'validate':'list','source':['一级','二级'],'error_type':'stop','error_message':'请选择一级或二级'})
s.data_validation('B4:B11',{'validate':'decimal','criteria':'>=','value':0,'error_type':'stop'})
s.merge_range('A23:G25','两旧站升级首批必办且不停止原服务。首批人数覆盖两旧站和本批新站；全启用人数覆盖五项。全部保留车纳入同班，每人每车只计一次，无新旧转隶。第二步限定首批新站数等于第一步确定数，不重新增加站数。',fmt);s.print_area('A1:G25')

f(s,14,1,'=台账诊断!C17',1)
s=sheet('台账诊断',[18,27,17,40,6,20,17,17,17,17,17],['统计侧','对象或车辆类别','车辆数量','来源','','状态','大队保留','石浦保留','现产业园保留','三站合计','合计扣减'])
for i,name in enumerate(['象山大队','石浦','现产业园']):
 s.write_row(3+i,0,['逐站',name],fmt);f(s,3+i,2,f'=参数!B{12+i}',[7,4,2][i]);s.write(3+i,3,'报告PDF10—11表1.2',fmt)
s.write('B7','逐站合计',hd);f(s,6,2,'=SUM(C4:C6)',13)
for i,(name,n) in enumerate([('水罐或泵浦',2),('水罐或泡沫',1),('压缩空气泡沫',3),('云梯',1),('举高喷射',3),('抢险救援',2)]):s.write_row(8+i,0,['分类',name,n,'报告PDF12表1.5'],fmt)
s.write('B15','分类合计',hd);f(s,14,2,'=SUM(C9:C14)',12);s.write('B17','逐站高于分类的差额',hd);f(s,16,2,'=C7-C15',1)
for h,(name,dd,ds,di) in enumerate(STATES):
 r=3+h;er=r+1;s.write(r,5,name,fmt)
 for j,dec in enumerate([dd,ds,di]):f(s,r,6+j,f'=参数!B{12+j}-{dec}*$C$17',[7,4,2][j]-dec)
 f(s,r,9,f'=SUM(G{er}:I{er})',13-(dd+ds+di));f(s,r,10,f'=$C$7-J{er}',dd+ds+di)
s.merge_range('F9:K13','差额为1时，非负整数分配(d大,d石,d产)满足三者和为1，仅有(1,0,0)、(0,1,0)、(0,0,1)，均未超各站原数，诊断状态已穷尽；基线另列，不是第四种扣减。',fmt)
s.merge_range('F15:K18','现产业园与拟工业园不同对象；差归产业园不改变五项采购，但不证明旧产业园现实配置合规。差额来源可能为口径或时点，须核逐车台账；本表分配仅为敏感性比较。',fmt);s.print_area('A1:K18')

s=sheet('存量与补购',[17,18,16,16,17,18,18,18,18,20,48],['状态','对象','原基线车辆','本状态扣减','本状态保留','净购至最低','建成总车','同班人数','非车费万元','本批费用万元','条件'])
for idx,x in enumerate(data['old']):
 r=3+idx;er=r+1;h=idx//2;j=idx%2;dec=STATES[h][1+j];s.write_row(r,0,[STATES[h][0],['象山大队','石浦'][j]],fmt)
 f(s,r,2,f'=参数!B{12+j}',[7,4][j]);f(s,r,3,f'={dec}*参数!$B$15',dec);f(s,r,4,f'=C{er}-D{er}',x['retain']);f(s,r,5,f'=MAX(参数!$F$4-E{er},0)',x['buy']);f(s,r,6,f'=E{er}+F{er}',x['total']);f(s,r,7,f'=MAX(参数!$G$4,G{er}*参数!$B$11)',x['people']);f(s,r,8,f'=参数!B{8+j}',x['fixed']);f(s,r,9,f'=I{er}+F{er}*参数!$B$10',x['cost']);s.write(r,10,'比较内假定保留车可用；模型净购量须经实际资产和车种核定后才形成采购批次。',fmt);s.set_row(r,50)
s.merge_range('A13:K15','基线大队7保留+0净购=7车、42人、400万元；石浦4+1=5车、30人、935万元。底座1335/72。差归大队：6+0=6车、36人，底座1335/66；差归石浦：3+2=5车、30人，底座1420/72；差归产业园仅其2改1，本范围仍1335/72。',fmt)
s.merge_range('A17:K19','诊断三状态分别把差额1辆全部归于大队、石浦、现产业园，互斥而非同时减3辆。基线用于对照；共同可行筛选取各状态最大资金与最大人数，最大值不要求来自同一状态。实际台账尚未确认；不得把诊断当作事实盘点。',fmt);s.print_area('A1:K19')

s=sheet('新站需求',[12,18,16,16,18,19,19,20,55],['口径','新站','候选等级','净购车数','人数下限','车辆对应人数','同班人数','完整费用万元','条件'])
for idx,x in enumerate(data['new']):
 r=3+idx;er=r+1;k=idx//3;j=idx%3;s.write_row(r,0,['ABC'[k],['大目湾','工业园','西周'][j]],fmt);f(s,r,2,f'=参数!{chr(66+j)}{19+k}',x['grade']);f(s,r,3,f'=VLOOKUP(C{er},参数!$E$4:$G$5,2,FALSE)',x['cars']);f(s,r,4,f'=VLOOKUP(C{er},参数!$E$4:$G$5,3,FALSE)',x['lower']);f(s,r,5,f'=D{er}*参数!$B$11',x['cars']*6);f(s,r,6,f'=MAX(E{er},F{er})',x['people']);f(s,r,7,f'=参数!$B$9+D{er}*参数!$B$10',x['cost']);s.write(r,8,'新站无保留/转隶。二级：城市建成区一级确有困难且经论证；一级：通常配置，仍须建设及投运条件。',fmt);s.set_row(r,55)
s.print_area('A1:I12')

s=sheet('全启用',[12,18,17,17,17,16,17,18,18,17],['口径','状态','两旧站资金','两旧站同班','新站净购车','五项净购车','五项总车数','五项总额万元','五项总同班','需追加同班'])
for idx,x in enumerate(data['full']):
 r=3+idx;er=r+1;k=idx//4;h=idx%4;oldr=4+h*2;newr=4+k*3;s.write_row(r,0,['ABC'[k],STATES[h][0]],fmt)
 for c,form,val in [(2,f'=SUM(存量与补购!J{oldr}:J{oldr+1})',x['old_cost']),(3,f'=SUM(存量与补购!H{oldr}:H{oldr+1})',x['old_people']),(4,f'=SUM(新站需求!D{newr}:D{newr+2})',x['new_buy']),(5,f'=SUM(存量与补购!F{oldr}:F{oldr+1})+E{er}',x['all_buy']),(6,f'=SUM(存量与补购!G{oldr}:G{oldr+1})+E{er}',x['all_cars']),(7,f'=C{er}+SUM(新站需求!H{newr}:H{newr+2})',x['all_cost']),(8,f'=D{er}+SUM(新站需求!G{newr}:G{newr+2})',x['all_people']),(9,f'=MAX(I{er}-参数!$B$7,0)',x['extra_people'])]:f(s,r,c,form,val)
 s.set_row(r,35)
s.merge_range('A18:J20','对两旧站：新购=max(等级最低车数−保留车数,0)，总车=保留+新购，同班=max(30,总车×6)，资金=固定非车费+85×新购。全五项资金=3800+85×净购总数。人员按各站分别取高后相加，不能直接用五项总车×6替代各二级15人下限。',fmt);s.print_area('A1:J20')

s=sheet('状态组合',[10,17,17,10,10,10,12,17,17,17,15,14,20],['口径','状态','集合','大目湾','工业园','西周','新站数','首批资金','首批同班','后批资金','首批可行','排序值','本状态优选'])
for idx,x in enumerate(data['combinations']):
 r=3+idx;er=r+1;k=x['scenario'];h=x['state'];m=x['mask'];newr=4+k*3;fr=4+k*4+h;start=4+k*32+h*8;end=start+7
 s.write_row(r,0,['ABC'[k],STATES[h][0],''.join(map(str,x['bits']))],fmt);s.write_row(r,3,x['bits'],num);f(s,r,6,f'=SUM(D{er}:F{er})',x['count']);f(s,r,7,f'=全启用!C{fr}+D{er}*新站需求!H{newr}+E{er}*新站需求!H{newr+1}+F{er}*新站需求!H{newr+2}',x['cost']);f(s,r,8,f'=全启用!D{fr}+D{er}*新站需求!G{newr}+E{er}*新站需求!G{newr+1}+F{er}*新站需求!G{newr+2}',x['people']);f(s,r,9,f'=全启用!H{fr}-H{er}',x['back']);f(s,r,10,f'=IF(AND(H{er}<=参数!$B$4,I{er}<=参数!$B$6),1,0)',x['feasible']);f(s,r,11,f'=IF(K{er}=1,2*G{er}+D{er},-1)',x['score']);f(s,r,12,f'=IF(AND(K{er}=1,L{er}=MAX($L${start}:$L${end})),"本状态优选","")','本状态优选' if x['best'] else '')
s.autofilter('A3:M99');s.print_area('A1:M99')

s=sheet('稳健组合',[10,16,10,10,10,12,17,17,17,18,18,15,14,20],['口径','集合','大目湾','工业园','西周','新站数','首批最不利资金','首批最不利同班','后批资金','全启用最不利资金','全启用最不利同班','首批均可行','排序值','第一步选择'])
for idx,x in enumerate(data['robust']):
 r=3+idx;er=r+1;k=x['scenario'];m=x['mask'];start=4+k*8;end=start+7;refs=[4+k*32+h*8+m for h in range(4)];fr=4+k*4
 s.write_row(r,0,['ABC'[k],''.join(map(str,x['bits']))],fmt);s.write_row(r,2,x['bits'],num);f(s,r,5,f'=SUM(C{er}:E{er})',x['count']);f(s,r,6,'=MAX('+','.join(f'状态组合!H{t}' for t in refs)+')',x['cost']);f(s,r,7,'=MAX('+','.join(f'状态组合!I{t}' for t in refs)+')',x['people']);f(s,r,8,f'=状态组合!J{refs[0]}',x['back']);f(s,r,9,f'=G{er}+I{er}',x['full_cost']);f(s,r,10,f'=MAX(全启用!I{fr}:I{fr+3})',x['full_people']);f(s,r,11,f'=IF(AND(G{er}<=参数!$B$4,H{er}<=参数!$B$6),1,0)',x['feasible']);f(s,r,12,f'=IF(L{er}=1,2*F{er}+C{er},-1)',x['score']);f(s,r,13,f'=IF(AND(L{er}=1,M{er}=MAX($M${start}:$M${end})),"首批优选","")','首批优选' if x['best'] else '')
s.merge_range('A29:N31','同一集合在基线及三种诊断状态下均须满足首批两约束。排序值=2×新站数+大目湾0/1，因此站数优先，大目湾仅为同数时优先。第一步不预支后批额度，也不因后批暂缺款而删除C首批可行集合；第二步另核两批完成条件。',fmt);s.print_area('A1:N31')

s=sheet('额度重排',[10,16,13,14,17,17,17,15,14,18,18,18,18,18,18,20,18,18],['口径','集合','新站数','第一步定数','首批必要下界L','首批允许上界U','首批同班','第二步可比较','含大目湾优先','向首批调入净额','调动绝对值','调整后首批额','调整后后批额','后批支出','优先内调动比较','第二步选择','向首批调额下界','向首批调额上界'])
for idx,x in enumerate(data['rearrange']):
 r=3+idx;er=r+1;k=x['scenario'];m=x['mask'];start=4+k*8;end=start+7;sr=4+k
 s.write_row(r,0,['ABC'[k],''.join(map(str,x['bits']))],fmt)
 vals=[(2,f'=稳健组合!F{er}',x['count']),(3,f'=INT(MAX(稳健组合!M{start}:M{end})/2)',data['summary'][k]['count']),(4,f'=稳健组合!G{er}',x['L']),(5,f'=参数!$B$16-稳健组合!I{er}',x['U']),(6,f'=稳健组合!H{er}',x['people']),(7,f'=IF(AND(C{er}=D{er},G{er}<=参数!$B$6,E{er}<=F{er}),1,0)',x['feasible']),(8,f'=IF(H{er}=1,稳健组合!C{er},-1)',x['priority']),(9,f'=IF(H{er}=1,MAX(E{er},MIN(参数!$B$4,F{er}))-参数!$B$4,0)',x['delta']),(10,f'=IF(H{er}=1,ABS(J{er}),1000000000000)',x['abs']),(11,f'=IF(H{er}=1,参数!$B$4+J{er},0)',x['first_allowance']),(12,f'=IF(H{er}=1,参数!$B$16-L{er},0)',x['second_allowance']),(13,f'=稳健组合!I{er}',x['back']),(14,f'=IF(AND(H{er}=1,I{er}=MAX($I${start}:$I${end})),K{er},1000000000000)',x['eligible_abs']),(15,f'=IF(AND(H{er}=1,O{er}=MIN($O${start}:$O${end})),"重排优选","")','重排优选' if x['best'] else '')]
 for c,fo,v in vals:f(s,r,c,fo,v)
 f(s,r,16,f'=E{er}-参数!$B$4',x['L']-3650);f(s,r,17,f'=F{er}-参数!$B$4',x['U']-3650)
s.merge_range('A29:P31','先固定第一步新站数，保持首批125人；再在可由总盘覆盖两批的集合中优先大目湾，最后取最少调动。设调后首批额度t，则t≥首批最不利费用L，t≤两批总额−后批费用U。区间非空时t=max(L,min(原首批额,U))；净额正为后批调向首批，负为首批调向后批。H=0的行不进入比较，1000000000000仅为比较哨兵值。',fmt);s.print_area('A1:R31')

s=sheet('两步结论',[10,14,42,42,17,18,18,18,18,18,18],['口径','第一步新站数','第一步全部优选','第二步全部优选','向首批净调万元','调后首批额度','调后后批额度','全启用最不利额','全启用最不利同班','最少追加同班','总盘剩余万元'])
for k,x in enumerate(data['summary']):
 r=3+k;er=r+1;start=4+k*8;end=start+7;fr=4+k*4;s.write(r,0,'ABC'[k],fmt);f(s,r,1,f'=IF(MAX(稳健组合!M{start}:M{end})<0,"首批必办升级不可行",INT(MAX(稳健组合!M{start}:M{end})/2))',x['count']);fo,v=joins('稳健组合',start,x['first_masks']);f(s,r,2,fo,v)
 fo='='+'&'.join(f'IF(额度重排!P{start+i}="重排优选","{label(bits)}；","")' for i,bits in enumerate(MASKS));f(s,r,3,fo,'；'.join(label(MASKS[i]) for i in x['second_masks'])+'；' if x['second_masks'] else '')
 # All tied optima have the same minimum absolute transfer; report the first optimal row, retain all rows above.
 match=f'MATCH("重排优选",额度重排!P{start}:P{end},0)'
 for c,col,key in [(4,'J','delta'),(5,'L','first_allowance'),(6,'M','second_allowance')]:f(s,r,c,f'=IFERROR(INDEX(额度重排!{col}{start}:{col}{end},{match}),"无可行重排")',x[key] if x[key] is not None else '无可行重排')
 f(s,r,7,f'=MAX(全启用!H{fr}:H{fr+3})',x['full_cost']);f(s,r,8,f'=MAX(全启用!I{fr}:I{fr+3})',x['full_people']);f(s,r,9,f'=MAX(I{er}-参数!$B$7,0)',x['extra_people']);f(s,r,10,f'=参数!$B$16-H{er}',5330-x['full_cost']);s.set_row(r,90)
s.merge_range('A8:K10','默认采用：A首批两新二级，含大目湾两组等效，最不利3460/102；后余1020，无需调额。B固定额度先工+西3460/102、后大目湾1275；重排65后改含大目湾两组，每组3715/117、后余二级1020。C首批大目湾2695/102；原后批1680缺870，调后2780/2550，原首批仍可，全启用162需加12人。',fmt)
s.merge_range('A12:K14','最小性：B恢复大目湾的两站组合在差归石浦时至少3715，故首批至少调入65；后批1615≥1020，构造可行。C后两一级至少2550，故后批至少增加870；首批降为2780仍≥2695，构造可行。A已同时满足，无须重排。总盘节余不自动转成后批授权；C总盘余85仍不能省略调额程序。',fmt)
s.merge_range('A16:K18','授权边界：第二步不增加第一步新站数。A若另获扩大首批范围授权，可把首批提升到4480（调入830）全开3站；该结果不属于本题第二步可采用集合。所有定量结果均是可用车辆、统一单价及固定非车费用假设下的数量筛查，不替代实际车种方案和采购审批。',fmt);s.print_area('A1:K18')
wb.close()
# Save text ingredients for complete self-contained prose assembly after final question arrives.
(W/'文本基础.json').write_text(json.dumps({'opinions':opinions,'objects':objects,'rules':rules,'invest':invest},ensure_ascii=False,indent=2))
print(F)
