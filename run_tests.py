"""Run from project root: python scripts/run_tests.py
Needs pandas, openpyxl, python-docx, python-pptx and LibreOffice (to recalculate the Excel check)."""
import csv, json, os, shutil, subprocess, sys, tempfile
import pandas as pd, openpyxl
from docx import Document
from pptx import Presentation

RAW = 'input/retail-sales-raw.csv'; TMP = tempfile.mkdtemp(); results = []
f2 = lambda x: f'{x:,.2f}'
def py(*a):
    r = subprocess.run([sys.executable, *a], capture_output=True, text=True); return r.returncode, (r.stdout + r.stderr).strip()
def recalc(path):
    rc = '/mnt/skills/public/xlsx/scripts/recalc.py'
    if os.path.exists(rc): subprocess.run([sys.executable, rc, path, '120'], capture_output=True)
    else:
        o = os.path.join(TMP, 'rc'); os.makedirs(o, exist_ok=True); subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', o, path], capture_output=True); shutil.copy(os.path.join(o, os.path.basename(path)), path)
def record(tid, name, exp, obs, ok, log=None):
    open(f'evidence/{tid}.log', 'w').write((log or obs) + '\n'); results.append([tid, name, exp, obs, 'PASS' if ok else 'FAIL', f'evidence/{tid}.log'])
out1 = os.path.join(TMP, 'o1')
c, o = py('scripts/recommend.py', RAW, out1); J = json.load(open(os.path.join(out1, 'recommendations.json'))); O = J['observed']
t2 = pd.read_excel('input/task02-retail-analysis.xlsx', 'Total').iloc[0]
ok = c == 0 and O['clean'] == 483 and abs(O['base_sales'] - t2.net_sales) < 0.005 and abs(O['base_gp'] - t2.gross_profit) < 0.005
record('T01', 'Normal input: baseline reconciles to Task 02', f'Exit 0; 483 clean rows; net sales {f2(t2.net_sales)}; gross profit {f2(t2.gross_profit)}', f"exit {c}; clean {O['clean']}; net sales {f2(O['base_sales'])}; gross profit {f2(O['base_gp'])}", ok, o)
open(os.path.join(TMP, 'empty.csv'), 'w').close(); c, o = py('scripts/recommend.py', os.path.join(TMP, 'empty.csv'), os.path.join(TMP, 'o2'))
record('T02', 'Missing or empty input', 'Non-zero exit, clear error, no outputs', o, c != 0 and 'empty' in o and not os.path.exists(os.path.join(TMP, 'o2')), f'exit_code={c}\n{o}')
c, o = py('scripts/recommend.py', RAW, os.path.join(TMP, 'o3'), '--cost-cut', '1.5')
record('T03', 'Constraint violation: cost cut of 150% (allowed 0% to 20%)', 'Non-zero exit, error names the allowed range, no outputs', o, c != 0 and 'allowed range' in o and not os.path.exists(os.path.join(TMP, 'o3')), f'exit_code={c}\n{o}')
syn = 'evidence/synthetic_handcalc.csv'
open(syn, 'w').write('order_id,date,region,category,quantity,unit_price,unit_cost,returned\nSYN-1,2026-01-05,North,Electronics,10,100,60,1\nSYN-2,2026-01-06,North,Office,5,120,80,0\n')
c, o = py('scripts/recommend.py', syn, os.path.join(TMP, 'o4'), '--cost-cut', '0.1', '--ret-cut', '0.5', '--price-up', '0.1', '--volume-change', '0')
S = json.load(open(os.path.join(TMP, 'o4', 'recommendations.json')))
got = {l['key']: round(l['scenarios']['base']['delta_gp'], 2) for l in S['levers']}; exp = {'returns': 200.0, 'cost': 40.0, 'price': 60.0}
record('T04', 'Hand-calculated subset (2 synthetic rows)', 'returns 200.00 (0.5 x 10 x (100-60)); cost 40.00 (0.1 x 5 x 80); price 60.00 (0.1 x 5 x 120)', f'returns {got["returns"]}; cost {got["cost"]}; price {got["price"]}', got == exp, f'{o}\nexpected={exp}\nobserved={got}')
p = os.path.join(TMP, 'x.xlsx'); shutil.copy(os.path.join(out1, 'recommendations.xlsx'), p); recalc(p); w = openpyxl.load_workbook(p, data_only=True)
xl = [w['Impact'].cell(r, 4).value for r in range(2, 11)]; en = [l['scenarios'][s]['delta_gp'] for l in J['levers'] for s in ('low', 'base', 'high')]
order = [l['key'] for l in J['levers']]; xr = [w['Ranking'].cell(r, 3).value for r in (2, 3, 4)]; er = [l['rank'] for l in J['levers']]
ok = all(abs(a - b) < 0.01 for a, b in zip(xl, en)) and xr == er
record('T05', 'Excel formulas equal the row-level engine (9 scenarios) and ranks', 'All 9 impacts within 0.01; Excel ranks equal engine ranks', f'max diff {max(abs(a-b) for a,b in zip(xl,en)):.6f}; Excel ranks {xr}; engine ranks {er}', ok)
d = pd.read_csv(RAW, dtype=str, keep_default_na=False).drop_duplicates(); d['category'] = d.category.str.strip().str.title()
d = d[pd.to_datetime(d.date, format='%Y-%m-%d', errors='coerce').notna() & (d.unit_price != '')].copy()
for col in ['quantity', 'unit_price', 'unit_cost', 'returned']: d[col] = pd.to_numeric(d[col])
kept = d[d.returned == 0]; rt = d[(d.returned == 1) & d.category.isin(['Electronics', 'Accessories'])]
ret = 0.25 * (rt.quantity * (rt.unit_price - rt.unit_cost)).sum(); cost = 0.02 * (kept[kept.category.isin(['Accessories', 'Office'])].quantity * kept[kept.category.isin(['Accessories', 'Office'])].unit_cost).sum()
tt = kept[kept.unit_price.isin([120, 250])]; Sx, Cx = (tt.quantity * tt.unit_price).sum(), (tt.quantity * tt.unit_cost).sum(); pr = Sx * 1.01 * 0.99 - Cx * 0.99 - (Sx - Cx)
ind = {'returns': ret, 'cost': cost, 'price': pr}; eng = {l['key']: l['scenarios']['base']['delta_gp'] for l in J['levers']}
record('T06', 'Independent recalculation of base impacts from the raw CSV', 'Closed-form values equal engine values within 0.01', '; '.join(f'{k} {ind[k]:.2f} vs {eng[k]:.2f}' for k in ind), all(abs(ind[k] - eng[k]) < 0.01 for k in ind))
base = [l['scenarios']['base']['delta_gp'] for l in sorted(J['levers'], key=lambda l: l['rank'])]
record('T07', 'Ranking is in descending base-case impact with unique ranks', 'Ranks 1,2,3 unique; impacts descending', f"ranks {sorted(l['rank'] for l in J['levers'])}; impacts {[round(b, 2) for b in base]}", base == sorted(base, reverse=True) and sorted(l['rank'] for l in J['levers']) == [1, 2, 3])
od = os.path.join(TMP, 'o5'); os.makedirs(od); shutil.copy(os.path.join(out1, 'recommendations.json'), od)
c, o = py('scripts/build_docs.py', os.path.join(od, 'recommendations.json'), od, '--no-pdf')
dt = Document(os.path.join(od, 'decision-memo.docx')); mtext = '\n'.join([p.text for p in dt.paragraphs] + [c.text for t in dt.tables for r in t.rows for c in r.cells])
pt = '\n'.join(sh.text_frame.text for s in Presentation(os.path.join(od, 'presentation.pptx')).slides for sh in s.shapes if sh.has_text_frame)
need = [f2(O['base_gp'])] + [f2(l['scenarios']['base']['delta_gp']) for l in J['levers']] + [f2(J['combined']['base']['delta_gp'])]
miss = [n for n in need if n not in mtext or n not in pt]
record('T08', 'Memo and presentation numbers equal the computed results', 'Baseline GP, three base impacts and combined impact appear in both files', f'{len(need)-len(miss)}/{len(need)} found; missing {miss}', c == 0 and not miss, f'{o}\nchecked={need}\nmissing={miss}')
with open('evidence/validation-results.csv', 'w', newline='') as f:
    w_ = csv.writer(f); w_.writerow(['test_id', 'test_case', 'expected', 'observed', 'pass_fail', 'evidence']); w_.writerows(results)
for r in results: print(r[0], r[4], '-', r[1])
sys.exit(0 if all(r[4] == 'PASS' for r in results) else 1)
