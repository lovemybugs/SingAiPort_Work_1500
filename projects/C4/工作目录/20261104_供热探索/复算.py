from decimal import Decimal as D
import json
v={}
v['recent_peak']=D('58.5')*D('.75');v['recent_avg']=D(37)*D('.9')
v['remote_peak_row']=D('83.5')*D('.75');v['remote_peak_sum']=D('93.5')*D('.75');v['remote_avg']=D('61.3')*D('.9')
v['bio_original']=D(40)*D(5600)*D(660000)/(D(2800)*D('.90')*1000)
v['bio_check']=D(40)*D(5600)*D(660000)/(D(2800)*D('.83')*1000)
v['bio_design']=D(40)*D(5600)*D(660000)/(D(3400)*D('.83')*1000)
v['gas_original']=D(40)*D(400)*D(660000)/(D(8500)*D('.97'))
v['gas_check']=D(40)*D(400)*D(660000)/(D(8500)*D('.96'))
v['bio_shortage']=v['bio_check']-59000;v['bio_pct']=v['bio_shortage']/59000*100
v['gas_add']=v['gas_check']-1280000
F=v['bio_check'];G=v['gas_check']
# emissions from unrounded coefficients, flying ash source recalculated from combustion capture
v['bio_PM']=F*D('37.6')/1000*D('.001')
v['bio_SO2']=F*D('17')*D('.05')/1000*D('.105')
v['bio_NOx']=F*D('1.02')/1000*D('.234')
v['yard_PM']=F*D('.08')/1000*D('.2')
v['captured']=F*D('37.6')/1000*D('.999')
v['ash_PM']=v['captured']*D('.197')/1000*D('.003')
v['gas_PM']=G*D('.00016')/1000
v['gas_SO2']=G/10000*D('.02')*100/1000
v['gas_NOx']=G/10000*D(107753)*D(50)/D(10)**9
v['PM']=v['bio_PM']+v['yard_PM']+v['ash_PM']+v['gas_PM']
v['SO2']=v['bio_SO2']+v['gas_SO2'];v['NOx']=v['bio_NOx']+v['gas_NOx']
for k,b in [('PM','3.368'),('SO2','5.522'),('NOx','14.772')]:v[k+'_delta']=v[k]-D(b)
v['baseline_ash_PM']=D('2216.182')*D('.197')/1000*D('.003')
v['old_ash_PM']=D('1789.97')*D('.197')/1000*D('.003')
v['baseline_PM']=D('59000')*D('37.6')/1000*D('.001')+D('59000')*D('.08')/1000*D('.2')+v['baseline_ash_PM']+D('1280000')*D('.00016')/1000
for r in [D('.95'),D(0)]:
 key='base' if r else 'zero'
 steam=D(240000);blow=steam*D('.03');soft=steam*(1-r)+blow;raw=soft/D('.95');reject=raw-soft;back=soft*D('.01');water=raw+back+3000+450;ww=blow+reject+back
 v[key+'_soft']=soft;v[key+'_raw']=raw;v[key+'_reject']=reject;v[key+'_back']=back;v[key+'_water']=water;v[key+'_ww']=ww;v[key+'_reuse']=ww+5340
 # Independent plant mass balance (steam loss/user return regarded outside plant sinks, annual reuse counts at boundary)
 assert abs(water+5340-(steam*(1-r)+ww+5340+D(1800)+90+1560))<D('.0000001')
v['water_add']=v['zero_water']-v['base_water']
v['zero_max_steam']=D(50)/D('1.03')
for q in ['40','43.875','60','80','62.625','70.125']:
 v['soft_at_'+q]=D(q)*D('1.03');v['min_return_at_'+q]=max(D(0),D('1.03')-50/D(q))
# independent combustion total: use hourly rates instead of yearly formula
assert abs(v['bio_check']-D(26400000)/(D(2800)*D('.83'))/1000*5600)<D('.00001')
# total pollution alternative: closed-form unit factors times fuel totals
assert abs(v['PM']-(F*(D('.0376')+D('.0000221993784')+D('.016'))/1000+G*D('.00000016')))<D('.000001')
print(json.dumps({k:str(x) for k,x in v.items()},ensure_ascii=False,indent=2))
open('工作目录/20261104_供热探索/复算结果.json','w').write(json.dumps({k:str(x) for k,x in v.items()},ensure_ascii=False,indent=2))
