"""Default Q3FY27E drivers (rule-based) + judgement overrides; python mirror of the workbook formulas."""
import statistics as st
from data import extract, model_estimates

clamp = lambda v, lo, hi: max(lo, min(hi, v))

# name -> (driver overrides, reason)
# Assumed Q3 change in annualised NII/loans from the Oct and Dec-2026 repo hikes, in bps (house assumption by group)
NIM = {'Public Sector Banks':(5,'More MCLR-linked loans; slower repricing'),
 'Private Sector Banks':(8,'Higher repo-linked share reprices fastest; deposits lag'),
 'Small Finance Banks':(-3,'Largely fixed-rate loans; costlier deposits'),
 'Diversified NBFCs':(-5,'Funding cost rises ahead of lending rates'),
 'Gold Finance':(-5,'Fixed-rate short-tenor loans; bank borrowing reprices'),
 'Housing Finance':(-3,'Floating home loans pass through with a lag'),
 'MSME Finance':(-3,'Fixed-rate, high-yield book; limited near-term impact'),
 'Vehicle Finance':(-8,'Fixed-rate book against floating/market borrowing'),
 'Microfinance':(-5,'Fixed-rate loans; funding cost rises'),
 'Credit Cards':(-8,'Card rates sticky; funding is short-term')}
NIM_OVR = {'Sammaan Capital':0}   # negative NII, low visibility

OVR = {
 'State Bank of India': ({'oi':165000,'opb':322000,'opg':0.02,'tax':0.245}, 'Q2 had an exceptional gain and high opex; opex set near H1 average, tax at normal rate'),
 'RBL Bank': ({'lg':0.06}, 'Q2 loan jump not extrapolated'),
 'IndusInd Bank': ({'cc':0.0145}, 'Credit cost assumed to keep easing'),
 'Indian Bank': ({'cc':0.0072}, 'Q2 provision spike not repeated'),
 'City Union Bank': ({'oi':3000}, 'Q2 other income spike partly retained'),
 'Federal Bank': ({'oi':12200,'opg':0.025}, 'Q2 other income normalised'),
 'Piramal Finance': ({'tax':0.05,'cc':0.0135}, 'Low effective tax as in Q2; credit cost easing'),
 'Satin Creditcare': ({'oi':1350}, 'Q2 other income partly normalised'),
 'LIC Housing Finance': ({'cc':0.0005}, 'Write-backs of last two quarters not assumed to repeat'),
 'PNB Housing Finance': ({'cc':-0.0010}, 'Smaller net recovery than Q2'),
 'Sammaan Capital': ({'cc':-0.008}, 'Smaller write-back; low visibility'),
 'Jana Small Finance Bank': ({'tax':0.0}, 'Nil tax as in H1'),
 'Utkarsh Small Finance Bank': ({'tax':0.0}, 'Loss-making; no tax credit assumed'),
}

def drivers(x, e):
    g = lambda m, q: x[(m, q)]
    L1, L2, L0 = g('loans','Q1FY27'), g('loans','Q2FY27'), g('loans','Q3FY26')
    run = (L2/L0)**(1/3) - 1
    mod = None
    if e.get('advFY26') and e.get('advFY27') and e['advFY26'] > 0:
        mod = (e['advFY27']/e['advFY26'])**0.25 - 1
    lg = run if mod is None else (run + mod)/2
    lg = clamp(lg, -0.03, 0.10)
    d = {'lg': lg, 'run': run, 'mod': mod, 'nimbps': NIM_OVR.get(x['name'], NIM[x['group']][0])}
    oi = [g('total',q) - g('nii',q) for q in ('Q3FY26','Q1FY27','Q2FY27')]
    med = st.median(oi)
    q2 = oi[2]
    odd = med == 0 or abs(q2 - med) > 0.25*abs(med)
    d['oi'] = med if odd else q2*1.02
    d['oi_flag'] = odd and abs(q2-med) > 1
    ox = [g('total',q) - g('ppop',q) for q in ('Q3FY26','Q1FY27','Q2FY27')]
    opg = clamp((ox[2]/ox[0])**(1/3) - 1, 0.0, 0.06) if ox[0] > 0 and ox[2] > 0 else 0.02
    d['opg'] = opg
    omed = st.median(ox)
    d['opex_flag'] = abs(ox[2]-omed) > 0.12*abs(omed) and not (ox[0] <= ox[1] <= ox[2])
    d['opb'] = omed if d['opex_flag'] else ox[2]
    cc = []
    prevL = {'Q3FY26': L0, 'Q1FY27': L1, 'Q2FY27': (L1+L2)/2}
    for q in ('Q3FY26','Q1FY27','Q2FY27'):
        cc.append(g('prov',q)*4/prevL[q])
    d['cc'] = (cc[1] + cc[2])/2
    d['cc_hist'] = cc
    pbt = g('ppop','Q2FY27') - g('prov','Q2FY27')
    t = 1 - g('pat','Q2FY27')/pbt if pbt > 0 else 0.25
    d['tax'] = t if 0.05 <= t <= 0.33 else 0.25
    return d

def compute(x, d):
    g = lambda m, q: x[(m, q)]
    L1, L2 = g('loans','Q1FY27'), g('loans','Q2FY27')
    L3 = L2*(1+d['lg'])
    avg_g = (L2+L3)/(L1+L2) - 1
    vol = min(avg_g, d['lg'] + 0.01) if g('nii','Q2FY27') > 0 else 0
    nii = g('nii','Q2FY27')*(1 + vol) + d['nimbps']/10000*(L2+L3)/2/4
    opex = d['opb']*(1+d['opg'])
    ppop = nii + d['oi'] - opex
    prov = d['cc']*(L2+L3)/2/4
    pat = (ppop - prov)*(1 - d['tax'] if ppop > prov else 1)
    return dict(loans=L3, nii=nii, oi=d['oi'], opex=opex, total=nii+d['oi'], ppop=ppop, prov=prov, pat=pat)

def implied(x, e):
    """Q3 implied by the model's FY27E: (FY27E - H1 actual)/2"""
    out = {}
    for m in ('nii','ppop','pat'):
        v = e.get(m+'FY27')
        out[m] = None if v is None else (v - x[(m,'Q1FY27')] - x[(m,'Q2FY27')])/2
    return out

def run():
    est = model_estimates()
    res = []
    for x in extract():
        e = est[x['name']]
        d = drivers(x, e)
        if x['name'] in OVR:
            o, why = OVR[x['name']]
            d.update(o); d['why'] = why
        res.append((x, e, d, compute(x, d), implied(x, e)))
    return res

if __name__ == '__main__':
    for x, e, d, c, i in run():
        n = x['name']
        r = lambda a, b: (a/b - 1)*100 if b and b > 0 else float('nan')
        flag = ''
        if i['pat'] and i['pat'] > 0: flag = f"{(c['pat']/i['pat']-1)*100:+.0f}%"
        else: flag = f"impl={i['pat']}"
        print(f"{n[:22]:22} lg={d['lg']*100:5.1f}(r{d['run']*100:5.1f}/m{(d['mod'] or 0)*100:5.1f}) cc={d['cc']*100:5.2f} t={d['tax']:.2f} opg={d['opg']*100:.1f} | NII {c['nii']:>9,.0f} y{r(c['nii'],x[('nii','Q3FY26')]):+4.0f} q{r(c['nii'],x[('nii','Q2FY27')]):+4.0f} | PPOP {c['ppop']:>9,.0f} y{r(c['ppop'],x[('ppop','Q3FY26')]):+4.0f} q{r(c['ppop'],x[('ppop','Q2FY27')]):+4.0f} | PAT {c['pat']:>9,.0f} y{r(c['pat'],x[('pat','Q3FY26')]):+4.0f} q{r(c['pat'],x[('pat','Q2FY27')]):+4.0f} | vs model {flag}  PATq={[round(x[('pat',q)]) for q in ('Q3FY26','Q1FY27','Q2FY27')]} OI={[round(x[('total',q)]-x[('nii',q)]) for q in ('Q3FY26','Q1FY27','Q2FY27')]} Prov={[round(x[('prov',q)]) for q in ('Q3FY26','Q1FY27','Q2FY27')]}")
