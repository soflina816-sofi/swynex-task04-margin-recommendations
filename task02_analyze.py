"""Usage (from project root): python scripts/analyze.py [input.csv] [output.xlsx]"""
import sys, os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

COLS = ['order_id','date','region','category','quantity','unit_price','unit_cost','returned']
REGIONS = {'North','South','East','West'}
CATS = {'Electronics','Home','Accessories','Office'}

def clean(path):
    if not os.path.exists(path): raise ValueError(f'Input file not found: {path}')
    try: raw = pd.read_csv(path, dtype=str, keep_default_na=False)
    except pd.errors.EmptyDataError: raise ValueError('Input file is empty')
    miss = [c for c in COLS if c not in raw.columns]
    if miss: raise ValueError(f'Missing columns: {miss}')
    if raw.empty: raise ValueError('Input has no data rows')
    d = raw[COLS].apply(lambda s: s.str.strip()); d['category'] = d.category.str.title()
    reason = pd.Series('', index=d.index)
    def flag(mask, text): reason.loc[mask & (reason == '')] = text
    flag(d.duplicated(), 'Exact duplicate')
    flag(pd.to_datetime(d.date, format='%Y-%m-%d', errors='coerce').isna(), 'Invalid date')
    num = {c: pd.to_numeric(d[c], errors='coerce') for c in ['quantity','unit_price','unit_cost','returned']}
    for c in ['quantity','unit_price','unit_cost']:
        flag(num[c].isna(), f'Missing/non-numeric {c}')
        flag(num[c] <= 0, f'{c} not positive')
    flag(num['quantity'] % 1 != 0, 'quantity not a whole number')
    flag(~num['returned'].isin([0,1]), 'returned not 0/1')
    flag(~d.region.isin(REGIONS), 'Unknown region')
    flag(~d.category.isin(CATS), 'Unknown category')
    u = d[~d.duplicated()]; flag(d.order_id.isin(u.order_id[u.order_id.duplicated()]), 'Conflicting duplicate order_id')
    good = d[reason == ''].copy()
    for c in num: good[c] = num[c][good.index]
    good.insert(2, 'month', good.date.str[:7])
    bad = raw[reason != ''].copy(); bad.insert(0, 'source_line', bad.index + 2); bad['reason'] = reason[reason != '']
    return raw, good.reset_index(drop=True), bad

def sheet(wb, name, header, rows, formats={}):
    s = wb.create_sheet(name); s.append(header)
    for r in rows: s.append(list(r))
    for row in s.iter_rows():
        for c in row: c.font = Font(name='Arial', bold=c.row == 1)
    for c in s[1]:
        c.fill = PatternFill('solid', fgColor='D9E1F2'); s.column_dimensions[c.column_letter].width = 18
        for i in range(2, s.max_row + 1): s[f'{c.column_letter}{i}'].number_format = formats.get(c.value, 'General')
    s.freeze_panes = 'A2'; return s

def build(path, out):
    raw, g, bad = clean(path)
    wb = Workbook(); wb.remove(wb.active)
    money, pct = '#,##0.00', '0.00%'
    F = dict(net_sales=money, cost=money, gross_profit=money, margin_pct=pct, return_rate=pct, unit_price=money, unit_cost=money)
    n = len(g) + 1
    # Clean_Data: A id,B date,C month,D region,E category,F qty,G price,H unit_cost,I returned,J sales,K cost,L profit
    rows = [list(r) + [f'=IF(I{i}=0,F{i}*G{i},0)', f'=IF(I{i}=0,F{i}*H{i},0)', f'=J{i}-K{i}'] for i, r in enumerate(g.itertuples(index=False), 2)]
    R = lambda c: f'Clean_Data!${c}$2:${c}${n}'
    def summary(name, keys):
        cols = dict(month='C', region='D', category='E'); k = len(keys); out_rows = []
        groups = g[keys].drop_duplicates().sort_values(keys).values.tolist() if keys else [[]]
        L = 'ABCDEFGHIJ'
        for i, vals in enumerate(groups, 2):
            crit = ''.join(f',{R(cols[key])},{L[j]}{i}' for j, key in enumerate(keys))
            S = lambda c: f'=SUMIFS({R(c)}{crit})' if k else f'=SUM({R(c)})'
            count = f'COUNTIFS({crit[1:]})' if k else f'COUNTA({R("A")})'
            w = max(k,1); sales, profit = f'{L[w]}{i}', f'{L[w+1]}{i}'
            label = vals if k else ['All']
            out_rows.append(label + [S('J'), S('L'), f'=IF({sales}=0,"N/A",{profit}/{sales})', f'=IFERROR({S("I")[1:]}/{count},"N/A")'])
        sheet(wb, name, (keys or ['scope']) + ['net_sales','gross_profit','margin_pct','return_rate'], out_rows, F)
    summary('Analysis', ['month','region','category'])
    summary('Month_Category', ['month','category'])
    for name, key in [('By_Month','month'), ('By_Category','category'), ('By_Region','region')]: summary(name, [key])
    summary('Total', [])
    sheet(wb, 'Clean_Data', list(g.columns) + ['net_sales','cost','gross_profit'], rows, F)
    sheet(wb, 'Exclusions', list(bad.columns), bad.values.tolist())
    e = len(bad)
    rec = sheet(wb, 'Reconciliation', ['check','value'], [
        ['Raw rows', len(raw)], ['Excluded rows', f'=COUNTA(Exclusions!A2:A{e+1})' if e else 0],
        ['Clean rows', f'=COUNTA({R("A")})'], ['Row difference (should be 0)', '=B2-B3-B4'],
        ['Net sales: Analysis minus Clean_Data', f'=ROUND(SUM(Analysis!D:D)-SUM({R("J")}),2)'],
        ['Profit: Month_Category minus Clean_Data', f'=ROUND(SUM(Month_Category!D:D)-SUM({R("L")}),2)']])
    rec.column_dimensions['A'].width = 45
    wb.save(out); return raw, g, bad

if __name__ == '__main__':
    a = sys.argv[1:]
    try: raw, g, bad = build(a[0] if a else 'input/retail-sales-raw.csv', a[1] if len(a) > 1 else 'output/retail-analysis.xlsx')
    except ValueError as ex: sys.exit(f'ERROR: {ex}')
    print(f'raw={len(raw)} clean={len(g)} excluded={len(bad)}'); print(bad.reason.value_counts().to_string())
