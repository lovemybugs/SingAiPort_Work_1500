from pathlib import Path
import xlsxwriter,json,math
root=Path('/root/Work/work261116/工作区/2026_1116_04');out=root/'第02轮/标准答案附件/六院分阶段承接方案.xlsx';w=xlsxwriter.Workbook(out)
base={'font_name':'宋体','font_size':11,'valign':'vcenter','text_wrap':True,'border':1,'border_color':'#CED4DA'}
f=w.add_format(base);head=w.add_format({**base,'bold':True,'bg_color':'#DCE6EF'});title=w.add_format({**base,'font_size':16,'bold':True,'bg_color':'#DCE6EF'});inp=w.add_format({**base,'font_color':'#1755A0','bg_color':'#F0F6FC'});pct=w.add_format({**base,'num_format':'0.00%'});bad=w.add_format({**base,'bg_color':'#FCE2DF'})
def sheet(name,headers,widths):
 s=w.add_worksheet(name);s.hide_gridlines(2);s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_margins(.3,.3,.4,.6);s.freeze_panes(3,1);s.repeat_rows(0,2)
 for j,z in enumerate(widths):s.set_column(j,j,z,f)
 s.write(0,0,name,title);[s.write(0,j,'',title) for j in range(1,len(headers))];s.set_row(0,30);s.write_row(2,0,headers,head);s.set_row(2,35);return s
def fx(s,row,col,formula,val,fmt=f):s.write_formula(row,col,formula,fmt,val)
P=lambda row:f"参数!$B${row}"
s=sheet('参数',['参数','比较值','含义与可编辑边界'],[29,16,100])
pars=[('Ⅰ阶段护理员累计增配额度',49,'甲乙互斥设计，均先保障原住民'),('Ⅱ/Ⅲ护理员累计增配额度',50,'相对基期的累计新增，不是每阶段再加50'),('每名护理员支持住民上限',5,'本轮明确的服务比较口径，完全不能自理'),('本批认知需求',23,'全部接入所选院认知单元'),('本批普通需求',20,'可用所选院其余普通床及其他院普通床'),('连续路线院址序号',5,'1—6对应底表；数字可编辑，人员和住民分配须同步调整'),('原居室总面积额度',132,'㎡，四室全用，分项预算不可互挪'),('原起居总面积额度',44,'㎡，各单元独立配置'),('原独立餐厅面积额度',36,'㎡，各单元餐位分别向上取整'),('追加居室面积',6,'㎡，仅Ⅲ阶段取得'),('追加起居面积',2,'㎡，仅Ⅲ阶段取得'),('追加餐厅面积',4,'㎡，仅Ⅲ阶段取得'),('每名社工对应住民上限',200,'逐院取整，现员待核，另计于护理员额度'),('单认知单元采用床位上限',20,'JGJ5.1.4不宜大于20，本题采纳推荐上限'),('每护理居室床位上限',6,'JGJ5.2.3'),('居室每床使用面积',6,'㎡/床；另核单人/双人房下限'),('起居每床使用面积',2,'㎡/床，逐单元配置'),('护理餐位占床比例',.4,'各单元向上取整'),('独立餐厅每餐位面积',4,'㎡/座'),('单人居室下限',10,'㎡，编辑构造时使用'),('双人居室下限',16,'㎡，甲固定一间2床房')]
for i,row in enumerate(pars,3):s.set_row(i,37);[s.write(i,j,x,inp if j==1 else f) for j,x in enumerate(row)]
s.data_validation('B4:B9',{'validate':'integer','criteria':'>=','value':1});s.data_validation('B9',{'validate':'integer','criteria':'between','minimum':1,'maximum':6});s.data_validation('B10:B15',{'validate':'decimal','criteria':'>=','value':0});s.data_validation('B16:B24',{'validate':'decimal','criteria':'>','value':0});s.data_validation('B21',{'validate':'decimal','criteria':'between','minimum':.01,'maximum':1})
s.merge_range(26,0,28,2,'蓝色为输入；公式复核给定布局和分配，不自动优化。单元数与四室结构按各设计固定，变更结构须重新构造。结论文字对应基准参数，改变输入后以校验及重新求解为准。',f)
NAMES=['舟山市社会福利中心（新城片区）','普济老人公寓','舟山市百叶颐养院','定海区广华颐养院','普陀山颐养院（普陀山镇居家养老服务中心）','普陀山敬老院'];B=[150,250,308,447,132,12];N=[150,191,277,402,4,3];S=[17,29,42,72,2,2];cert=[13,13,31,28,2,1]
s=sheet('基期与人员',['机构','核定床','原住民','原护理员','持证数','重算率','最低员','保留后员','先补员','新增住民余量','证据与待核'],[30,10,10,11,10,12,11,11,11,15,42])
notes=['规划PDF87；中期扩建；原床已满','规划PDF88/17；现状保留','规划PDF88/17；近期扩建仍308床，提升护理/认知比例','现状租赁、规划自有；权属及租赁时点待核；近期扩建仍447床','原率2.7%与4/132=3.03%有差；核台账及全日照护范围；中期扩建','规划PDF88/17；中期扩建；空床9，基期人员仅支持新增7']
for i,n in enumerate(NAMES,3):
 k=i-3;r=i+1;s.set_row(i,70);s.write_row(i,0,[n,B[k],N[k],S[k],cert[k]],inp);fx(s,i,5,f'=C{r}/B{r}',N[k]/B[k],pct);fx(s,i,6,f'=ROUNDUP(C{r}/{P(6)},0)',math.ceil(N[k]/5));fx(s,i,7,f'=MAX(D{r},G{r})',max(S[k],math.ceil(N[k]/5)));fx(s,i,8,f'=H{r}-D{r}',[13,10,14,9,0,0][k]);fx(s,i,9,f'=MAX(0,MIN(B{r},H{r}*{P(6)})-C{r})',[0,4,3,3,6,7][k]);s.write(i,10,notes[k],f)
s.write(9,0,'合计',head)
for j,col,val in [(1,'B',1299),(2,'C',1027),(3,'D',164),(4,'E',88),(6,'G',208),(7,'H',210),(8,'I',46),(9,'J',23)]:fx(s,9,j,f'=SUM({col}4:{col}9)',val)
s.merge_range(11,0,13,10,'基期为2023年3月规划披露的现状表；仅计现状核定床。原护理员暂按合格专职直接照护，持证另列；实际岗位、培训、健康证明、能力结构及排班待核。MZ/T187比例分类与DB七级护理分别适用。',f)
s=sheet('空间构造',['居室','所属单元','设计床数','居室最低㎡','居室检验','','单元','单元床数','起居㎡','餐位数','餐厅㎡'],[18,12,12,15,24,3,13,13,13,13,13]);space={}
for a,(name,beds,units,budget,cap) in enumerate([('甲原空间；固定一间双人房',[2,6,6,6],[1,1,1,1],[132,44,36],20),('乙原空间；两独立单元',[6,6,5,5],[1,1,2,2],[132,44,36],22),('乙追加空间；两独立单元',[6,6,6,5],[1,1,2,2],[138,46,40],23)]):
 st=3+a*14;sr=st+3;er=st+6;sumr=st+8;bur=st+9;check=st+10;space[a]={'sum':sumr+1,'check':check+1,'rows':(sr,er)}
 s.merge_range(st,0,st,10,name,head);s.set_row(st,26);s.write_row(st+1,0,['房间','单元','床位','居室面积','房间状态','','单元','床位','起居','餐位','餐厅'],head)
 for k,b in enumerate(beds):
  i=st+2+k;r=i+1;s.set_row(i,35);s.write(i,0,f'R{k+1}',f);s.write(i,1,units[k],f);s.write(i,2,b,inp);area=max(6*b,10 if b==1 else 16 if b==2 else 0);fx(s,i,3,f'=IF(C{r}=1,MAX({P(23)},C{r}*{P(19)}),IF(C{r}=2,MAX({P(24)},C{r}*{P(19)}),C{r}*{P(19)}))',area);extra=f',C{r}=2' if a==0 and k==0 else '';fx(s,i,4,f'=IF(AND(C{r}>=1,C{r}<={P(18)},MOD(C{r},1)=0{extra}),"通过","超限")','通过')
 for u in range(1,2 if a==0 else 3):
  i=st+1+u;r=i+1;tot=sum(b for b,x in zip(beds,units) if x==u);s.write(i,6,u,f);fx(s,i,7,f'=SUMIF(B{sr}:B{er},G{r},C{sr}:C{er})',tot);fx(s,i,8,f'=H{r}*{P(20)}',2*tot);fx(s,i,9,f'=ROUNDUP(H{r}*{P(21)},0)',math.ceil(.4*tot));fx(s,i,10,f'=J{r}*{P(22)}',4*math.ceil(.4*tot))
 s.write(sumr,0,'设计合计',head);fx(s,sumr,2,f'=SUM(C{sr}:C{er})',sum(beds));fx(s,sumr,3,f'=SUM(D{sr}:D{er})',sum(max(6*b,10 if b==1 else 16 if b==2 else 0) for b in beds));last=st+3 if a==0 else st+4
 for j,col,val in [(7,'H',cap),(8,'I',2*cap),(9,'J',8 if a==0 else 9 if a==1 else 10),(10,'K',32 if a==0 else 36 if a==1 else 40)]:fx(s,sumr,j,f'=SUM({col}{st+3}:{col}{last})',val)
 s.write(bur,0,'空间额度',head)
 for j,row,add,val in [(3,10,13,budget[0]),(8,11,14,budget[1]),(10,12,15,budget[2])]:fx(s,bur,j,f'={P(row)}'+(f'+{P(add)}' if a==2 else ''),val)
 s.write(check,0,'独立空间/单元',head);r=sumr+1;br=bur+1
 fx(s,check,2,f'=IF(AND(COUNTIF(E{sr}:E{er},"超限")=0,D{r}<=D{br},I{r}<=I{br},K{r}<=K{br},MAX(H{st+3}:H{last})<={P(17)}),"通过","超限")','通过')
 s.merge_range(st+11,0,st+12,10,['甲20床最低居室124㎡，双人房16㎡；起居40㎡、8席32㎡。房型为比较约定。','乙22须10+12单元；11+11各需5席，合40㎡超原餐厅36㎡。当前各房空间独立。','乙23为11+12，10席40㎡。三项追加各自必要，缺任何一项均达不到23。'][a],f)
s.data_validation('C6:C9',{'validate':'integer','criteria':'between','minimum':1,'maximum':6});s.data_validation('C20:C23',{'validate':'integer','criteria':'between','minimum':1,'maximum':6});s.data_validation('C34:C37',{'validate':'integer','criteria':'between','minimum':1,'maximum':6})
# Stages: each set independent inputs; cumulative comparisons for the selected path only.
s=sheet('阶段配置',['机构','累计增员','累计认知','累计普通','最终入住','最终护理员','床余量','人力余量','类别/院址','保留/增量','社工','综合检验'],[30,11,11,11,13,14,11,11,16,18,10,14]);stage={}
adds=[[13,10,14,9,3,0],[13,10,14,9,3,0],[13,10,14,9,4,0],[13,10,14,9,4,0]];cogs=[[0,0,0,0,x,0] for x in [20,21,22,23]];ords=[[0,4,3,3,1,7],[0,4,3,3,0,7],[0,4,3,3,3,7],[0,4,3,3,3,7]]
for a,label in enumerate(['Ⅰ甲：49员；互斥对照','Ⅰ乙：49员；连续起点','Ⅱ乙：50员；原空间','Ⅲ乙：50员；追加空间']):
 st=3+a*13;sr=st+3;er=st+8;sumr=st+9;ck=st+10;stage[a]={'sr':sr,'er':er,'sum':sumr+1,'check':ck+1};s.merge_range(st,0,st,11,label,head);s.set_row(st,27);s.write_row(st+1,0,['机构','累计增员','累计认知','累计普通','最终入住','护理员','床余','人力余','集中校验','连续保留','社工','逐院通过'],head)
 for k,n in enumerate(NAMES):
  i=st+2+k;r=i+1;br=k+4;final=N[k]+cogs[a][k]+ords[a][k];workers=S[k]+adds[a][k];s.set_row(i,56);s.write(i,0,n,f);s.write_row(i,1,[adds[a][k],cogs[a][k],ords[a][k]],inp)
  for j,fo,v in [(4,f"='基期与人员'!C{br}+C{r}+D{r}",final),(5,f"='基期与人员'!D{br}+B{r}",workers),(6,f"='基期与人员'!B{br}-E{r}",B[k]-final),(7,f'=F{r}*{P(6)}-E{r}',workers*5-final)]:fx(s,i,j,fo,v)
  fx(s,i,8,f'=IF(AND(C{r}>=0,D{r}>=0,MOD(C{r},1)=0,MOD(D{r},1)=0,IF({P(9)}={k+1},C{r}<=\'空间构造\'!C{space[0 if a==0 else 2 if a==3 else 1]["sum"]},C{r}=0)),"通过","超限")','通过')
  if a<2:fx(s,i,9,f'=IF(B{r}>=0,"通过","超限")','通过')
  else:
   pr=stage[a-1]['sr']+k;fx(s,i,9,f'=IF(AND(B{r}>=B{pr},C{r}>=C{pr},D{r}>=D{pr}),"通过","减少或迁出")','通过')
  fx(s,i,10,f'=ROUNDUP(E{r}/{P(16)},0)',math.ceil(final/200));fx(s,i,11,f'=IF(AND(G{r}>=0,H{r}>=0,I{r}="通过",J{r}="通过",B{r}>=0,MOD(B{r},1)=0),"通过","超限")','通过')
 s.write(sumr,0,'累计合计',head)
 for j,col,val in [(1,'B',49 if a<2 else 50),(2,'C',[20,21,22,23][a]),(3,'D',[18,17,20,20][a]),(4,'E',[1065,1065,1069,1070][a]),(5,'F',213 if a<2 else 214),(6,'G',1299-[1065,1065,1069,1070][a]),(7,'H',[0,0,1,0][a]),(10,'K',9)]:fx(s,sumr,j,f'=SUM({col}{sr}:{col}{er})',val)
 s.write(ck,0,'总额/类别/空间',head);tr=sumr+1;sp=space[0 if a==0 else 2 if a==3 else 1]
 prevcheck=f',B{stage[a-1]["check"]}="通过"' if a>=2 else ''
 fx(s,ck,1,f'=IF(AND(B{tr}<={P(4 if a<2 else 5)},C{tr}<={P(7)},D{tr}<={P(8)},COUNTIF(L{sr}:L{er},"超限")=0,\'空间构造\'!C{sp["check"]}="通过"{prevcheck}),"通过","超限")','通过')
 s.write(ck,3,'未接认知',head);fx(s,ck,4,f'={P(7)}-C{tr}',[3,2,1,0][a]);s.write(ck,6,'未接普通',head);fx(s,ck,7,f'={P(8)}-D{tr}',[2,3,0,0][a])
 s.data_validation(f'B{sr}:D{er}',{'validate':'integer','criteria':'>=','value':0});s.set_h_pagebreaks([16,29,42])
# bounds and stage totals
s=sheet('上界与增量',['情景/项目','认知数','普通数','总新增','护理员累计新增','说明或证明'],[30,13,13,13,17,84])
for a,label in enumerate(['Ⅰ甲','Ⅰ乙','Ⅱ乙','Ⅲ乙'],3):
 k=a-3;sr=stage[k]['sum'];s.set_row(a,55);s.write(a,0,label,f)
 for j,co,val in [(1,'C',[20,21,22,23][k]),(2,'D',[18,17,20,20][k]),(4,'B',[49,49,50,50][k])]:fx(s,a,j,f"='阶段配置'!{co}{sr}",val)
 fx(s,a,3,f'=B{a+1}+C{a+1}',[38,38,42,43][k]);s.write(a,5,['单元20、人力38；E20认知+1普通，其他17普通','原空间可22，49员时E人力仅21，其他院最多19；总人力38','原空间22认知+本批20普通=42；E多1护理员后多1认知+3普通','空间扩到23，批次43与纯人力43上界同时达到'][k],f)
s.write_row(8,0,['变化口径','认知变化','普通变化','总变化','新增护理员变化','业务含义'],head)
for i,(label,ra,rb,vals,note) in enumerate([('Ⅰ甲与Ⅰ乙互斥比较',4,5,[1,-1,0,0],'不累加接收；认知优先使普通少1'),('乙Ⅰ→Ⅱ',5,6,[1,3,4,1],'只在E增加1护理员，原已接类别均保留'),('乙Ⅱ→Ⅲ',6,7,[1,0,1,0],'人员不变，由三项空间补足余下1认知')],9):
 s.set_row(i,47);s.write(i,0,label,f)
 for j,col,val in zip(range(1,5),['B','C','D','E'],vals):fx(s,i,j,f'={col}{rb}-{col}{ra}',val)
 s.write(i,5,note,f)
s.write(14,0,'纯容量49',head);fx(s,14,3,f"=IF({P(4)}<'基期与人员'!I10,\"原住民不可保障\",'基期与人员'!J10+({P(4)}-'基期与人员'!I10)*{P(6)})",38);s.write(14,5,'23余量+3名×5；在E投入3名达到38。若预算低于先补人数，应显示原住民不可保障。',f)
s.write(15,0,'纯容量50',head);fx(s,15,3,f"=IF({P(5)}<'基期与人员'!I10,\"原住民不可保障\",'基期与人员'!J10+({P(5)}-'基期与人员'!I10)*{P(6)})",43);s.write(15,5,'23余量+4名×5；在E投入4名达到43，原空间阶段仍受认知22限制。',f)
s.write_row(18,0,['候选院','49额度该院最多新增','Ⅰ甲最多认知','Ⅰ乙最多认知','数值资格','判断'],head)
for i,n in enumerate(NAMES,19):
 k=i-19;br=k+4;r=i+1;cap=[0,19,18,18,21,9][k];s.set_row(i,54);s.write(i,0,n,f);fx(s,i,1,f"=MAX(0,MIN('基期与人员'!B{br},('基期与人员'!H{br}+MAX(0,{P(4)}-'基期与人员'!I10))*{P(6)})-'基期与人员'!C{br})",cap);fx(s,i,2,f'=MIN(B{r},空间构造!C{space[0]["sum"]},{P(7)})',min(cap,20));fx(s,i,3,f'=MIN(B{r},空间构造!C{space[1]["sum"]},{P(7)})',min(cap,22));s.write(i,4,'阶段Ⅰ最优院址' if k==4 else '非阶段Ⅰ最优',f);s.write(i,5,'阶段Ⅰ需比较全部剩余3员投给该院的最大容量；真实空间资格另核。',f)
s.set_h_pagebreaks([18])
s.write_row(27,0,['缺少的增量','居室预算','起居预算','餐厅预算','23认知','必要性'],head)
for i,row in enumerate([('缺居室6㎡',132,46,40,'不可','23床居室至少138㎡，原132只能22'),('缺起居2㎡',138,44,40,'不可','23床起居至少46㎡，原44只能22'),('缺餐厅4㎡',138,46,36,'不可','两个单元各最多12床，23须11+12、10席，原36㎡只有9席')],28):s.set_row(i,45);s.write_row(i,0,row,f)
# standalone conclusion
s=sheet('会议结论',['事项','基准参数下采用意见'],[29,126])
texts=[('推荐连续路线','选择乙，两独立单元，数值院址E普陀山颐养院。Ⅰ接21认知+17普通=38，Ⅱ接22+20=42，Ⅲ接23+20=43；累计增配护理员49/50/50。原空间132/44/36，追加6/2/4㎡，数据对应基准输入；编辑后须重新求解并形成建议。'),('人员放置','先补六院13/10/14/9/0/0共46。Ⅰ余3全投E；Ⅱ再加1至E，Ⅲ维持。固定院址与逐院人数不减已在阶段表检查。'),('设计比较','甲保留一间恰2床房，最大20、居室124㎡；乙原空间22床，但Ⅰ受单院人力限仅能接21认知。甲20认知+18普通与乙21+17同38，属于互斥设计，不能相加或串成不减普通人数的路径。'),('餐厅与追加空间','乙22床须12+10单元，5+4席36㎡；11+11需10席40㎡不适用原包。23须12+11，10席40㎡；居室138、起居46，追加包三项分别必要。'),('候补与增量','乙Ⅰ待2认知+3普通；Ⅱ增加1护理员后加1认知+3普通，待1认知；Ⅲ空间到位加1认知，候补清零。普通余量不替代认知空间。'),('配套岗位','按各阶段最终入住，社工均逐院1/1/2/3/1/1共9。现员未知，净增缺口待核，不含于护理员49/50额度。'),('事实与条件','历史规划底表、政策压力情景和实际启用条件分开。全体完全不能自理、现员岗位合格及空间预算均为比较假设；未确认2026实况、既有图纸或获批编制。'),('实际启用','E原社区托老所服务范围、场地净面积、配套、消防无障碍、权属与岗位资格、24小时排班需核。连续数值不证明可带住民施工；改造时序与临时安置另行确定。')]
for i,(a,b) in enumerate(texts,3):s.set_row(i,75);s.write(i,0,a,head);s.write(i,1,b,f)
s=sheet('证据与实施',['依据或阶段','事实、判定与动作','责任及可检查材料'],[34,98,46])
items=[('规划PDF87—88/17','六院床位1299、住民1027、护理164、持证88。A/E/F中期扩建，B保留，C/D近期扩建仍原床数。E率2.7%与4/132有差；D产权租赁与自有跨表待核。','业务处室及院方：入住/床位台账、规划实施、权属及租赁资料，采用现状口径。'),('MZ/T187 PDF4—5 §1/6.2/6.3','护理员按实际住民与能力分类，本题明确1∶5；各院独立取整并保留原员。每200住民配1社工、逐院向上。六院均超过10床，E实际全日集中住宿照护范围须核。','人事护理负责人：专职直接护理名册、培训、健康证明、社工资格现员及24小时排班。'),('JGJ PDF13—15 §5.1.4/5.2','失智单元独立，设计不宜大于20床，本题采纳。护理多人间≤6，居室6㎡/床且双人16㎡、单人10㎡；起居2㎡/床；餐位逐单元≥40%向上、4㎡/席。','设施负责人：房间净面积、各单元独立布局、餐位和必要配套、无障碍消防；抽象预算仅支持条件性比较。'),('DB PDF6—7/9 §4.3/5.8','痴呆医学诊断且行为条件符合专需，安排专门区域、针对性认知训练与个别计划。普通BI35且排除更高条件可综合定特2。DB七级与MZ三类用途不同。','评估及护理负责人：全面评估结果、等级、专需计划、区域安排与认知训练记录。'),('入住前 GB PDF5—6 §5.1—5.5','结合活动、精神、感知沟通、社会参与评服务安全风险，划分风险等级、告知第三方、保存记录。认知走失用识别信息、登记陪护和交接核查；全失能噎食用合适进食及照看，压疮用翻身减压和皮肤观察，坠床用防护检查。','评估/护理人员：风险表、第三方告知、个体措施、外出登记、翻身及防护检查记录。按真实评估确定措施。'),('入住后 DB PDF5—6 §4.2','相关专业背景且受训人员评估BI、精神、感知沟通、社会参与、压疮及疾病，以决定性指标和照护难易定级，形成个别计划。入住前与入住后评估各自留痕。','评估负责人：完整工具评估表、护理等级及个体照护计划。'),('每班 DB PDF9 §5.6/5.8','特2和专需均每班记录1次，特殊情况随时记；按护嘱或需要记出入量，落实持续床边护理及个别服务。','当班护理员：每班档案、出入量与交接记录、认知训练及计划执行。'),('复评 DB PDF6 §4.2.4','每年至少一次定期评估，重大变化及时再评，动态调整护理等级及服务计划，复核人力安排。','评估负责人：年度评估计划、再评表、等级及计划变更记录。'),('版本与改造边界','五独立PDF204页；按所附历史版本。JGJ1.0.2适用于设计总床数或老年人数不少于20的新改扩建照料设施；F原12床仅作统一抽象比较，不据此认定其真实建筑义务。所列三项空间是使用面积，配套用房、交通墙体等未包含；原空间和追加为抽象政策约定，不是某院图纸。','主管部门及机构核建筑、消防、服务范围与改造时序，形成正式启用材料后实施。')]
for i,row in enumerate(items,3):s.set_row(i,113);s.write_row(i,0,row,f)
for s in w.worksheets():s.print_area(0,0,s.dim_rowmax,s.dim_colmax)
w.close();print(out)
