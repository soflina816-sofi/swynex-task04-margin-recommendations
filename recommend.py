"""Usage (project root): python scripts/recommend.py [input.csv] [output_dir] [--cost-cut X] [--ret-cut X] [--price-up X] [--volume-change X]
Cleans the raw CSV (Task 02 rules), measures the baseline, and estimates three margin levers.
Writes output_dir/recommendations.json and output_dir/recommendations.xlsx."""
import argparse, json, os, sys
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from task02_analyze import clean

RET_CATS, COST_CATS, PRICE_TIERS = ['Accessories', 'Electronics'], ['Accessories', 'Office'], [120, 250]
BASE = dict(cost_cut=0.02, ret_cut=0.25, price_up=0.01, volume_change=-0.01)
RANGES = dict(cost_cut=(0, 0.2), ret_cut=(0, 1), price_up=(0, 0.1), volume_change=(-0.2, 0))
LEVERS = [('returns', 'Cut returns in Electronics and Accessories'), ('cost', 'Negotiate unit costs for Accessories and Office'), ('price', 'Raise price on the 120 and 250 price tiers')]
SCEN = {'low': 0.5, 'base': 1.0, 'high': 1.5}

def validate(p):
    for k, (lo, hi) in RANGES.items():
        if not lo <= p[k] <= hi: raise ValueError(f'Assumption {k}={p[k]} is outside the allowed range {lo} to {hi}')

def scen_params(p, s):
    f = SCEN[s]; q = dict(p)
    for k in ('cost_cut', 'ret_cut', 'price_up'): q[k] = min(p[k] * f, RANGES[k][1])
    return q

def engine(g, flags, p):
    """Row-level scenario: returns (net_sales, gross_profit). Independent of the Excel closed-form formulas."""
    q, price, cost = g.quantity.astype(float), g.unit_price.astype(float), g.unit_cost.astype(float)
    w = (g.returned == 0).astype(float)
    if 'returns' in flags: w = w + ((g.returned == 1) & g.category.isin(RET_CATS)) * p['ret_cut']
    if 'cost' in flags: cost = cost * (1 - np.where(g.category.isin(COST_CATS), p['cost_cut'], 0))
    if 'price' in flags:
        m = g.unit_price.isin(PRICE_TIERS)
        price = price * (1 + np.where(m, p['price_up'], 0)); w = w * (1 + np.where(m, p['volume_change'], 0))
    s = float((w * q * price).sum()); return s, s - float((w * q * cost).sum())

def analyse(inp, p):
    validate(p); raw, g, bad = clean(inp)
    g = g.copy(); g['sales'] = g.quantity * g.unit_price; g['cost'] = g.quantity * g.unit_cost
    k, r = g[g.returned == 0], g[g.returned == 1]
    bs, bg = engine(g, [], p); mar = bg / bs if bs else None
    obs = dict(base_sales=bs, base_cost=bs - bg, base_gp=bg, base_margin=mar, raw=len(raw), clean=len(g), excluded=len(bad), returned_count=int(len(r)),
        return_rate=len(r) / len(g), returned_sales=float(r.sales.sum()), returned_gp=float((r.sales - r.cost).sum()), date_min=g.date.min(), date_max=g.date.max(),
        ret_target_sales=float(r[r.category.isin(RET_CATS)].sales.sum()), ret_target_cost=float(r[r.category.isin(RET_CATS)].cost.sum()),
        cost_target_cost=float(k[k.category.isin(COST_CATS)].cost.sum()), tier_sales=float(k[k.unit_price.isin(PRICE_TIERS)].sales.sum()), tier_cost=float(k[k.unit_price.isin(PRICE_TIERS)].cost.sum()))
    obs['ret_target_gp'] = obs['ret_target_sales'] - obs['ret_target_cost']
    cat = g.groupby('category').apply(lambda d: pd.Series(dict(rate=d.returned.mean(), margin=1 - (d[d.returned == 0].cost.sum() / d[d.returned == 0].sales.sum()), sales=d[d.returned == 0].sales.sum())), include_groups=False)
    tier = k.groupby('unit_price').apply(lambda d: 1 - d.cost.sum() / d.sales.sum(), include_groups=False)
    obs['category'] = {c: dict(rate=float(v.rate), margin=float(v.margin), sales=float(v.sales)) for c, v in cat.iterrows()}
    obs['tier_margin'] = {str(int(t)): float(m) for t, m in tier.items()}
    out = dict(params=p, observed=obs, levers=[], combined={})
    for key, name in LEVERS:
        sc = {}
        for s in SCEN:
            q = scen_params(p, s); ns, ng = engine(g, [key], q)
            sc[s] = dict(delta_sales=ns - bs, delta_gp=ng - bg, delta_pct=(ng - bg) / bg, new_margin=ng / ns, margin_pts=(ng / ns - mar) * 100, params=q)
        out['levers'].append(dict(key=key, name=name, scenarios=sc))
    for s in SCEN:
        ns, ng = engine(g, ['returns', 'cost', 'price'], scen_params(p, s))
        out['combined'][s] = dict(delta_gp=ng - bg, delta_pct=(ng - bg) / bg, new_margin=ng / ns, margin_pts=(ng / ns - mar) * 100)
    order = sorted(out['levers'], key=lambda l: -l['scenarios']['base']['delta_gp'])
    for i, l in enumerate(order, 1): l['rank'] = i
    return out, g

def write_xlsx(res, path):
    p, o = res['params'], res['observed']; wb = Workbook(); a = wb.active; a.title = 'Assumptions'
    blue = Font(name='Arial', color='0000FF'); yel = PatternFill('solid', fgColor='FFFF00')
    a.append(['assumption', 'low', 'base', 'high', 'note'])
    notes = {'cost_cut': 'Unit cost reduction on Accessories and Office (supplier negotiation)', 'ret_cut': 'Share of returns prevented in Electronics and Accessories; prevented returns become kept sales',
             'price_up': 'Price increase on the 120 and 250 price tiers', 'volume_change': 'Volume change on those tiers after the price rise (fixed for all scenarios)'}
    for i, k in enumerate(['cost_cut', 'ret_cut', 'price_up', 'volume_change'], 2):
        if k == 'volume_change': a.append([k, f'=C{i}', p[k], f'=C{i}', notes[k]])
        else: a.append([k, f'=C{i}*0.5', p[k], f'=MIN(C{i}*1.5,{RANGES[k][1]})', notes[k]])
        a[f'C{i}'].font = blue; a[f'C{i}'].fill = yel
        for c in 'BCD': a[f'{c}{i}'].number_format = '0.0%'
    a['A8'] = 'Yellow cells are inputs. Low = 50% and high = 150% of base (capped at the allowed maximum). Impacts cover the 5-month sample (Jan-May 2026), not a year.'
    ob = wb.create_sheet('Observed'); ob.append(['observed value (from data)', 'value'])
    rows = [('Baseline net sales', o['base_sales']), ('Baseline cost', o['base_cost']), ('Baseline gross profit', '=B2-B3'), ('Baseline margin', '=B4/B2'),
            ('Returned sales, Electronics + Accessories', o['ret_target_sales']), ('Returned cost, Electronics + Accessories', o['ret_target_cost']), ('Returned gross profit, Electronics + Accessories', '=B6-B7'),
            ('Kept cost, Accessories + Office', o['cost_target_cost']), ('Kept net sales, price tiers 120 and 250', o['tier_sales']), ('Kept cost, price tiers 120 and 250', o['tier_cost'])]
    for r in rows: ob.append(list(r))
    for i in (2, 3, 6, 7, 9, 10, 11): ob[f'B{i}'].font = blue
    for i in range(2, 12): ob[f'B{i}'].number_format = '#,##0.00'
    ob['B5'].number_format = '0.00%'
    ob['A13'] = 'Source: input/retail-sales-raw.csv after Task 02 cleaning (483 valid rows). Blue = values pasted from the data.'
    im = wb.create_sheet('Impact'); im.append(['lever', 'scenario', 'delta_net_sales', 'delta_gross_profit', 'pct_of_baseline_gp', 'new_margin', 'margin_points_change'])
    col = {'low': 'B', 'base': 'C', 'high': 'D'}; r = 2
    for key, name in LEVERS:
        for s in SCEN:
            c = col[s]
            if key == 'returns': ds, dg = f'=Assumptions!{c}3*Observed!B6', f'=Assumptions!{c}3*Observed!B8'
            elif key == 'cost': ds, dg = 0, f'=Assumptions!{c}2*Observed!B9'
            else:
                P, V, S, C = f'Assumptions!{c}4', f'Assumptions!{c}5', 'Observed!B10', 'Observed!B11'
                ds, dg = f'={S}*(1+{P})*(1+{V})-{S}', f'={S}*(1+{P})*(1+{V})-{C}*(1+{V})-({S}-{C})'
            im.append([name, s, ds, dg, f'=D{r}/Observed!$B$4', f'=(Observed!$B$4+D{r})/(Observed!$B$2+C{r})', f'=(F{r}-Observed!$B$5)*100'])
            for cc in 'CD': im[f'{cc}{r}'].number_format = '#,##0.00'
            im[f'E{r}'].number_format = '0.00%'; im[f'F{r}'].number_format = '0.00%'; im[f'G{r}'].number_format = '0.000'; r += 1
    rk = wb.create_sheet('Ranking'); rk.append(['lever', 'base_gross_profit_impact', 'rank'])
    for i, rr in enumerate((3, 6, 9), 2):
        rk.append([f'=Impact!A{rr}', f'=Impact!D{rr}', f'=RANK(B{i},$B$2:$B$4)']); rk[f'B{i}'].number_format = '#,##0.00'
    rk['A6'] = 'All three levers together (row-level engine, includes overlap)'; rk['A7'] = 'scenario'; rk['B7'] = 'delta_gross_profit'; rk['C7'] = 'pct_of_baseline_gp'
    for i, s in enumerate(SCEN, 8):
        rk[f'A{i}'] = s; rk[f'B{i}'] = round(res['combined'][s]['delta_gp'], 2); rk[f'B{i}'].font = blue; rk[f'B{i}'].number_format = '#,##0.00'; rk[f'C{i}'] = f'=B{i}/Observed!$B$4'; rk[f'C{i}'].number_format = '0.00%'
    rk['A11'] = 'Sum of the three base impacts'; rk['B11'] = '=B2+B3+B4'; rk['A12'] = 'Overlap (combined minus sum)'; rk['B12'] = '=B9-B11'
    for c in ('B11', 'B12'): rk[c].number_format = '#,##0.00'
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if c.font.name != 'Arial': c.font = Font(name='Arial', bold=c.font.bold, color=c.font.color)
        for c in ws[1]: c.font = Font(name='Arial', bold=True); c.fill = PatternFill('solid', fgColor='D9E1F2')
        for c in 'ABCDEFG': ws.column_dimensions[c].width = 26
    a.column_dimensions['E'].width = 70; ob.column_dimensions['A'].width = 52; rk.column_dimensions['A'].width = 52; im.column_dimensions['A'].width = 48
    wb.save(path)

if __name__ == '__main__':
    ap = argparse.ArgumentParser(); ap.add_argument('input', nargs='?', default='input/retail-sales-raw.csv'); ap.add_argument('outdir', nargs='?', default='output')
    ap.add_argument('--cost-cut', type=float, default=BASE['cost_cut']); ap.add_argument('--ret-cut', type=float, default=BASE['ret_cut'])
    ap.add_argument('--price-up', type=float, default=BASE['price_up']); ap.add_argument('--volume-change', type=float, default=BASE['volume_change'])
    a = ap.parse_args(); p = dict(cost_cut=a.cost_cut, ret_cut=a.ret_cut, price_up=a.price_up, volume_change=a.volume_change)
    try: res, g = analyse(a.input, p)
    except ValueError as ex: sys.exit(f'ERROR: {ex}')
    os.makedirs(a.outdir, exist_ok=True)
    json.dump(res, open(os.path.join(a.outdir, 'recommendations.json'), 'w'), indent=1); write_xlsx(res, os.path.join(a.outdir, 'recommendations.xlsx'))
    o = res['observed']; print(f"raw={o['raw']} clean={o['clean']} excluded={o['excluded']} baseline_gp={o['base_gp']:.2f} margin={o['base_margin']:.4%}")
    for l in sorted(res['levers'], key=lambda l: l['rank']):
        s = l['scenarios']; print(f"rank {l['rank']}: {l['name']}: low={s['low']['delta_gp']:.2f} base={s['base']['delta_gp']:.2f} high={s['high']['delta_gp']:.2f}")
    print('combined base', round(res['combined']['base']['delta_gp'], 2))
