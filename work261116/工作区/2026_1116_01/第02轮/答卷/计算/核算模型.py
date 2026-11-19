from math import exp, erf, pi, sqrt
from pathlib import Path
import json

OUT = Path('/tmp/psm_case_20261116_01_r02/答卷/计算')
DAYS = 365


def annual_load_t(flow_m3d, conc_mgL):
    return flow_m3d * conc_mgL / 1_000_000 * DAYS


def daily_load_t(flow_m3d, conc_mgL):
    return flow_m3d * conc_mgL / 1_000_000


def sulfate_profile(x, y, m_gs, ch=90.0, u=0.058335, ey=0.335, h=3.7, k=0.0):
    return ch + m_gs / (h * sqrt(pi * ey * u * x)) * exp(-u * y*y/(4*ey*x)) * exp(-k*x/u)


def sulfate_reflected_profile(x, y, m_gs, B=238.0, ch=90.0, u=0.058335, ey=0.335, h=3.7, k=0.0, nmax=10):
    base = m_gs / (h * sqrt(pi * ey * u * x)) * exp(-k*x/u)
    alpha = u/(4*ey*x)
    image_sum = sum(exp(-alpha*(y-2*n*B)**2) for n in range(-nmax, nmax+1))
    return ch + base * image_sum


def calc():
    qh, b, h, ey, u, ch, k, x = 51.37, 238.0, 3.7, 0.335, 51.37/(238*3.7), 90.0, 0.0, 6000.0
    qp_near, qp_far = 6000/86400, 10000/86400
    m_near, m_far = 10_000_000/86400, 20_000_000/86400
    lmix_factor = 0.11 + 0.7*sqrt(0.5 - 0/b - 1.1*(0.5-0/b)**2)
    # The source's rounded flow speed for the reported mixing-length calculation is 0.058335 m/s.
    lm_calc = lmix_factor * 0.058335*b*b/ey
    alpha = u/(4*ey*x)
    # Composite Simpson integration at 1 m spacing; 238 intervals is even.
    ys = list(range(int(b)+1))
    cs = [sulfate_reflected_profile(x, float(y), m_far, B=b, ch=ch, u=u, ey=ey, h=h, k=k, nmax=10) for y in ys]
    simpson_sum = (cs[0]-ch) + (cs[-1]-ch)
    simpson_sum += 4*sum(cs[i]-ch for i in range(1, len(cs)-1, 2))
    simpson_sum += 2*sum(cs[i]-ch for i in range(2, len(cs)-1, 2))
    integral_excess = simpson_sum/3
    m_recovered = integral_excess*u*h
    no_ref_values = [sulfate_profile(x, float(y), m_far, ch=ch, u=u, ey=ey, h=h, k=k) for y in ys]
    unbounded_simpson = ((no_ref_values[0]-ch)+(no_ref_values[-1]-ch)
                         +4*sum(no_ref_values[i]-ch for i in range(1, len(no_ref_values)-1, 2))
                         +2*sum(no_ref_values[i]-ch for i in range(2, len(no_ref_values)-1, 2)))/3
    no_ref_mass_fraction = unbounded_simpson*u*h/m_far
    # conventional capacity formula printed in 2022 report, with the listed 6 km control reach as a diagnostic.
    qpa = 0.1157
    u_cap = 0.058
    k_cap = 2.31e-6
    x_cap = 6000.0
    cap_inputs = {
        'CODMn': {'Cs': 4.0, 'Ch': 2.2, 'Cp_listed': 50.0, 'Cp_converted': 20.0, 'reported': 8939.78},
        'NH3-N': {'Cs': 0.5, 'Ch': 0.417, 'Cp_listed': 5.0, 'Cp_converted': None, 'reported': 256.28},
        'TP': {'Cs': 0.1, 'Ch': 0.07, 'Cp_listed': 0.5, 'Cp_converted': None, 'reported': 70.10},
    }
    caps = {}
    for name, z in cap_inputs.items():
        cps = [z['Cp_listed']]
        if z['Cp_converted'] is not None:
            cps.append(z['Cp_converted'])
        outputs=[]
        for cp in cps:
            c0=(cp*qpa+z['Ch']*qh)/(qh+qpa)
            cx=c0*exp(-k_cap*x_cap/u_cap)
            m=(z['Cs']-cx)*(qh+qpa)
            outputs.append({'Cp_mgL':cp,'C0_mgL':c0,'Cx_mgL':cx,'M_gs':m,'capacity_ta':m*31.536})
        caps[name]={'reported_ta':z['reported'],'diagnostic':outputs}
    # GB 18918 standards-based diagnostic: B-to-A reductions at 2,000 m3/d, T > 12 C, TP post-2006.
    q_mapu = 2000.0
    differences = {'COD':10.0,'NH3-N':3.0,'TP':0.5}
    a_conc = {'COD':50.0,'NH3-N':5.0,'TP':0.5}
    reductions={n:daily_load_t(q_mapu,differences[n]) for n in differences}
    gross={n:daily_load_t(4000.0,a_conc[n]) for n in differences}
    net={n:gross[n]-reductions[n] for n in differences}
    qmax={n:reductions[n]*1_000_000/a_conc[n] for n in differences}
    result={
        'year_days':DAYS,
        'hydraulics':{'Qh_m3s':qh,'B_m':b,'H_m':h,'u_m_s':u,'Ey_m2_s':ey,'a_m':0,'k_s':k,'Ch_mgL':ch},
        'Lm':{'factor':lmix_factor,'report_m':3270.889,'recalculated_m':lm_calc,'difference_m':lm_calc-3270.889},
        'sulfate':{
            'near':{'QL_m3d':4000,'Qmapu_m3d':2000,'C_longhua_mgL':2500,'mixed_C_mgL':2500*4000/6000,'load_t_d':10.0,'load_t_a':3650.0,'m_g_s':m_near,'x500_y0_mgL':sulfate_profile(500,0,m_near,ch=ch,u=u,ey=ey,h=h,k=k),'x6000_unbounded_y0_mgL':sulfate_profile(6000,0,m_near,ch=ch,u=u,ey=ey,h=h,k=k),'fullymixed_ignore_Qp_mgL':90+m_near/qh,'fullymixed_include_Qp_mgL':(90*qh+(2500*4000/6000)*qp_near)/(qh+qp_near)},
            'far':{'QL_m3d':8000,'Qmapu_m3d':2000,'C_longhua_mgL':2500,'mixed_C_mgL':2500*8000/10000,'load_t_d':20.0,'load_t_a':7300.0,'m_g_s':m_far,'x500_y0_mgL':sulfate_profile(500,0,m_far,ch=ch,u=u,ey=ey,h=h,k=k),'x6000_unbounded_y0_mgL':sulfate_profile(6000,0,m_far,ch=ch,u=u,ey=ey,h=h,k=k),'x6000_unbounded_yB_mgL':sulfate_profile(6000,b,m_far,ch=ch,u=u,ey=ey,h=h,k=k),'x6000_reflected_y0_mgL':sulfate_reflected_profile(6000,0,m_far,B=b,ch=ch,u=u,ey=ey,h=h,k=k),'x6000_reflected_yB_mgL':sulfate_reflected_profile(6000,b,m_far,B=b,ch=ch,u=u,ey=ey,h=h,k=k),'x6000_reflected_avg_mgL':ch+integral_excess/b,'mass_expected_g_s':m_far,'mass_recovered_g_s':m_recovered,'mass_closure_ratio':m_recovered/m_far,'unbounded_section_mass_ratio':no_ref_mass_fraction,'n5_y0_mgL':sulfate_reflected_profile(6000,0,m_far,B=b,ch=ch,u=u,ey=ey,h=h,k=k,nmax=5),'n10_y0_mgL':sulfate_reflected_profile(6000,0,m_far,B=b,ch=ch,u=u,ey=ey,h=h,k=k,nmax=10),'n5_yB_mgL':sulfate_reflected_profile(6000,b,m_far,B=b,ch=ch,u=u,ey=ey,h=h,k=k,nmax=5),'n10_yB_mgL':sulfate_reflected_profile(6000,b,m_far,B=b,ch=ch,u=u,ey=ey,h=h,k=k,nmax=10),'fullymixed_ignore_Qp_mgL':90+m_far/qh,'fullymixed_include_Qp_mgL':(90*qh+2000*qp_far)/(qh+qp_far)},
            'old600':{'near_load_t_d':2.4,'near_load_t_a':876,'far_load_t_d':4.8,'far_load_t_a':1752,'near_mixed_mgL':600*4000/6000,'far_mixed_mgL':600*8000/10000},
            'increases':{'near_t_d':7.6,'near_t_a':2774,'far_t_d':15.2,'far_t_a':5548},
        },
        'capacity':caps,
        'screening':{'reductions_t_d':reductions,'reductions_t_a':{n:v*365 for n,v in reductions.items()},'gross_longhua_near_t_d':gross,'net_increase_t_d':net,'net_increase_t_a':{n:v*365 for n,v in net.items()},'qmax_m3d':qmax,'controlling':min(qmax,key=qmax.get)},
        'project_far_source_loads':{
            'CODCr_ta':182.5,'CODMn_ta_if_2p5_ratio':73.0,'BOD5_ta':36.5,'SS_ta':36.5,'NH3N_ta':18.25,'TN_ta':10.95,'TP_ta':1.825,'SO4_ta':7300.0,
        }
    }
    return result


if __name__ == '__main__':
    r=calc()
    path=OUT/'核算结果.json'
    path.write_text(json.dumps(r,ensure_ascii=False,indent=2),encoding='utf-8')
    for key in ['Lm','sulfate','capacity','screening']:
        print(key, json.dumps(r[key],ensure_ascii=False,indent=2))
