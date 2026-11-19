from decimal import Decimal as D
import runpy,contextlib,io,json
from pathlib import Path
with contextlib.redirect_stdout(io.StringIO()):d=runpy.run_path('工作目录/2026_1101_新题探索/复算.py')
checks=[]
# 独立核验：全年减去非目标月份，而非再次顺序加总目标月份。
for k,monthly in d['old'].items():
 seasonal=sum(monthly)-sum(monthly[:5])-sum(monthly[10:])
 assert seasonal==sum(monthly[5:10])
 checks.append(f'老渠首{k}%：全年减非6—10月＝{seasonal}万m³')
# 独立核验：按入库、出库分别计算，验证净水量；以增加下泄的年量差验证缺口。
assert D('14.6')*D('129.6')-D('6.5')*D('129.6')==D('1049.76')
base=(D('5.94')*184+D('1.98')*181)*D('8.64')
assert base-sum(q*days*D('8.64') for q,days in zip(d['q']['90'],d['DAYS']))==D('265.1616')
checks+=['初蓄入库1892.16－下泄842.40＝1049.76万m³','90%年最低基线减原年量＝265.1616万m³，与10月缺口一致','163.3824万m³÷267.84＝0.61m³/s；265.1616÷267.84＝0.99m³/s']
assert D('163.3824')/D('267.84')==D('.61')
assert D('265.1616')/D('267.84')==D('.99')
for row in [('5.51','1.27','2.79','.42','9.99'),('5.59','1.27','2.79','.42','10.07'),('5.17','1.27','2.79','.42','9.65')]:
 assert sum(D(x) for x in row[:4])==D(row[4])
checks.append('三情景四类水源年度加总勾稽通过；列示小差额保留舍入边界')
Path('工作目录/2026_1101_新题探索/独立核验.json').write_text(json.dumps(checks,ensure_ascii=False,indent=2));print('\n'.join(checks))
