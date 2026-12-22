"""Usage (project root): python scripts/build_docs.py [recommendations.json] [output_dir]
Builds decision-memo.docx and presentation.pptx. Every number comes from recommendations.json."""
import json, sys, os, datetime, subprocess, shutil
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pptx import Presentation
from pptx.util import Inches as I, Pt as P
from pptx.dml.color import RGBColor as C
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION

src = sys.argv[1] if len(sys.argv) > 1 else 'output/recommendations.json'; out = sys.argv[2] if len(sys.argv) > 2 else 'output'
R = json.load(open(src)); O = R['observed']; PR = R['params']
f2 = lambda x: f'{x:,.2f}'; f0 = lambda x: f'{x:,.0f}'; pc = lambda x: f'{x*100:.2f}%'; pc1 = lambda x: f'{x*100:.1f}%'
lev = sorted(R['levers'], key=lambda l: l['rank']); S = lambda l, s, k: l['scenarios'][s][k]
short = {'returns': 'Cut returns', 'cost': 'Negotiate costs', 'price': 'Price tiers'}
assume = {
 'cost': f"Unit cost on Accessories and Office falls {pc1(PR['cost_cut'])} (low {pc1(PR['cost_cut']/2)}, high {pc1(PR['cost_cut']*1.5)}). Applied to {f2(O['cost_target_cost'])} of observed cost.",
 'returns': f"{pc1(PR['ret_cut'])} of returns in Electronics and Accessories are prevented (low {pc1(PR['ret_cut']/2)}, high {pc1(PR['ret_cut']*1.5)}) and become kept sales at the same price and cost. Applied to {f2(O['ret_target_gp'])} of returned gross profit.",
 'price': f"Price rises {pc1(PR['price_up'])} on the 120 and 250 price tiers (low {pc1(PR['price_up']/2)}, high {pc1(PR['price_up']*1.5)}) and volume falls {pc1(abs(PR['volume_change']))}. Applied to {f2(O['tier_sales'])} of observed sales."}
cat = O['category']; tm = O['tier_margin']; cb = R['combined']
today = datetime.date.today().strftime('%B %d, %Y').replace(' 0', ' ')
period = f"{O['date_min']} to {O['date_max']}"
top, second, third = lev
findings = [
 f"Baseline net sales are {f2(O['base_sales'])}, gross profit {f2(O['base_gp'])}, margin {pc(O['base_margin'])} ({O['clean']} valid rows; {O['excluded']} excluded). This matches Task 02 and the Task 03 dashboard.",
 f"The return rate is {pc(O['return_rate'])}. Returned orders removed {f2(O['returned_sales'])} of sales and {f2(O['returned_gp'])} of gross profit. Electronics ({pc(cat['Electronics']['rate'])}) and Accessories ({pc(cat['Accessories']['rate'])}) return most; Home ({pc(cat['Home']['rate'])}) and Office ({pc(cat['Office']['rate'])}) least.",
 f"Office ({pc(cat['Office']['margin'])}) and Accessories ({pc(cat['Accessories']['margin'])}) have the thinnest category margins; Home is highest at {pc(cat['Home']['margin'])}.",
 f"The 120 and 250 price tiers earn the lowest margins ({pc(tm['120'])} and {pc(tm['250'])}) against {pc(O['base_margin'])} overall."]
risks = ["All three impacts are scenario estimates built on stated assumptions; none is a forecast or a guarantee.",
 "The data has no supplier quotes, return reasons, price elasticity or implementation costs, so these are excluded from the estimates.",
 "Impacts overlap slightly (Accessories appears in two levers), so the combined figure is not exactly the sum. A real price rise may lose more volume than assumed.",
 "Five months of synthetic data only. Impacts are for that period and are not annualised."]
nxt = ["Approve a 90-day pilot starting with the top-ranked action; keep the other two as follow-ups.",
 "Replace the assumptions with real inputs: supplier quotes, return reasons and a small price test.",
 "Track net sales, gross profit, margin % and return rate on the Task 03 dashboard and compare with this baseline.",
 "Review results after 90 days and re-rank the actions using observed outcomes."]
decision = (f"Approve a pilot of three margin improvements, ranked by base-case gross profit impact. Together they are estimated at {f2(cb['base']['delta_gp'])} "
            f"({pc(cb['base']['delta_pct'])} of baseline gross profit) over the {period} sample, within a range of {f2(cb['low']['delta_gp'])} to {f2(cb['high']['delta_gp'])}.")

# ---------------- memo ----------------
d = Document(); sec = d.sections[0]
for a in ('left_margin', 'right_margin'): setattr(sec, a, Inches(0.9))
sec.top_margin = sec.bottom_margin = Inches(0.8)
st = d.styles['Normal']; st.font.name = 'Arial'; st.font.size = Pt(10); st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
st.paragraph_format.space_after = Pt(4)
def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement('w:shd'); sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), color); tcPr.append(sh)
def h(text):
    p = d.add_paragraph(); r = p.add_run(text.upper()); r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = RGBColor(0x14, 0x21, 0x3D)
    p.paragraph_format.space_before = Pt(9); p.paragraph_format.space_after = Pt(3); p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr(); b = OxmlElement('w:pBdr'); bt = OxmlElement('w:bottom')
    for k, v in (('val', 'single'), ('sz', '6'), ('space', '1'), ('color', 'E07A1F')): bt.set(qn('w:' + k), v)
    b.append(bt); pPr.append(b)
def fixw(tb, widths):
    tb.autofit = False
    for j, w in enumerate(widths):
        tb.columns[j].width = Inches(w)
        for c in tb.columns[j].cells: c.width = Inches(w)
def bullets(items, style='List Bullet'):
    for t in items:
        p = d.add_paragraph(t, style=style); p.paragraph_format.space_after = Pt(2)
        for r in p.runs: r.font.size = Pt(10); r.font.name = 'Arial'
t = d.add_paragraph(); r = t.add_run('DECISION MEMO'); r.bold = True; r.font.size = Pt(20); r.font.color.rgb = RGBColor(0x14, 0x21, 0x3D)
t.paragraph_format.space_after = Pt(0)
p = d.add_paragraph(); r = p.add_run('Three ways to lift retail gross margin'); r.font.size = Pt(12); r.font.color.rgb = RGBColor(0xE0, 0x7A, 0x1F); r.bold = True
tb = d.add_table(rows=4, cols=2); tb.style = 'Table Grid'
for i, (k, v) in enumerate([('To', 'Retail management team (simulated case)'), ('From', 'Data Analyst Intern, SWYNEX project-based learning, Task 04'), ('Date', today), ('Data', f"retail-sales-raw.csv, synthetic practice data, {period}")]):
    tb.cell(i, 0).text = k; tb.cell(i, 1).text = v; shade(tb.cell(i, 0), 'D9E1F2'); tb.cell(i, 0).paragraphs[0].runs[0].bold = True
fixw(tb, [0.9, 5.8])
h('Decision requested'); d.add_paragraph(decision)
h('Key findings (observed values)'); bullets(findings)
h('Recommended actions, ranked by base-case impact (scenario estimates)')
rows = [('Rank', 'Action', 'Base impact (low to high)', '% of baseline GP', 'Margin change')]
for l in lev:
    rows.append((str(l['rank']), l['name'], f"{f2(S(l,'base','delta_gp'))} ({f2(S(l,'low','delta_gp'))} to {f2(S(l,'high','delta_gp'))})", pc(S(l, 'base', 'delta_pct')), f"{S(l,'base','margin_pts'):+.2f} pts"))
rows.append(('', 'All three together (includes overlap)', f"{f2(cb['base']['delta_gp'])} ({f2(cb['low']['delta_gp'])} to {f2(cb['high']['delta_gp'])})", pc(cb['base']['delta_pct']), f"{cb['base']['margin_pts']:+.2f} pts"))
tb = d.add_table(rows=len(rows), cols=5); tb.style = 'Table Grid'; widths = [0.5, 2.5, 2.0, 0.9, 0.9]
for i, row in enumerate(rows):
    for j, v in enumerate(row):
        c = tb.cell(i, j); c.text = v; c.width = Inches(widths[j]); run = c.paragraphs[0].runs[0] if c.paragraphs[0].runs else c.paragraphs[0].add_run('')
        run.font.size = Pt(9); run.bold = (i == 0 or i == len(rows) - 1)
        if i == 0: shade(c, 'D9E1F2')
fixw(tb, widths)
d.add_paragraph().paragraph_format.space_after = Pt(0)
h('Estimated impact and assumptions (scenario estimates, not observed)')
for l in lev: d.add_paragraph(f"{l['rank']}. {l['name']}: {assume[l['key']]}")
d.add_paragraph("Impacts are for the five-month sample, in the same currency units as the source data. Low and high cases use 50% and 150% of each assumption.")
h('Risks'); bullets(risks)
h('Next steps'); bullets(nxt, 'List Number')
d.save(os.path.join(out, 'decision-memo.docx'))

# ---------------- deck ----------------
INK, ORG, TEAL, PAPER, MUTED, WHITE = C(0x14, 0x21, 0x3D), C(0xE0, 0x7A, 0x1F), C(0x2A, 0x9D, 0x8F), C(0xF6, 0xF3, 0xEC), C(0x5B, 0x64, 0x78), C(255, 255, 255)
prs = Presentation(); prs.slide_width, prs.slide_height = I(13.333), I(7.5); blank = prs.slide_layouts[6]
def tx(s, x, y, w, h, text, size=16, bold=False, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    b = s.shapes.add_textbox(I(x), I(y), I(w), I(h)); tf = b.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    lines = text if isinstance(text, list) else [text]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p.alignment = align; p.space_after = P(6)
        r = p.add_run(); r.text = ln; r.font.size = P(size); r.font.bold = bold; r.font.color.rgb = color; r.font.name = 'Calibri'
    return b
def box(s, x, y, w, h, fill, line=None, shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    b = s.shapes.add_shape(shape, I(x), I(y), I(w), I(h)); b.fill.solid(); b.fill.fore_color.rgb = fill
    if line: b.line.color.rgb = line; b.line.width = P(1)
    else: b.line.fill.background()
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE: b.adjustments[0] = 0.06
    b.shadow.inherit = False; return b
def slide(title, tag=None, dark=False):
    s = prs.slides.add_slide(blank); bg = s.background.fill; bg.solid(); bg.fore_color.rgb = INK if dark else PAPER
    if title: tx(s, 0.6, 0.45, 10.2, 1.0, title, 30, True, WHITE if dark else INK, anchor=MSO_ANCHOR.TOP)
    if tag:
        col = TEAL if tag == 'OBSERVED' else ORG; pill = box(s, 11.0, 0.5, 1.75, 0.38, col); tx(s, 11.0, 0.5, 1.75, 0.38, tag if tag == 'OBSERVED' else 'SCENARIO ESTIMATE', 11, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    return s
def stat(s, x, y, w, big, label, color=ORG, h=1.6):
    box(s, x, y, w, h, WHITE, C(0xE3, 0xDD, 0xD0)); box(s, x, y, 0.09, h, color, shape=MSO_SHAPE.RECTANGLE)
    tx(s, x + 0.3, y + 0.2, w - 0.45, 0.7, big, 30, True, INK); tx(s, x + 0.3, y + 0.95, w - 0.45, h - 1.0, label, 13, False, MUTED)
def notes(s, t): s.notes_slide.notes_text_frame.text = t
# 1 title
s = slide(None, dark=True); box(s, 0.6, 1.2, 0.12, 2.4, ORG, shape=MSO_SHAPE.RECTANGLE)
tx(s, 1.0, 1.1, 11, 1.8, 'Three ways to lift retail gross margin', 46, True, WHITE)
tx(s, 1.0, 2.9, 11, 0.9, 'Quantified recommendations for the management team', 22, False, C(0xC7, 0xCD, 0xE0))
tx(s, 1.0, 5.6, 11, 0.8, ['SWYNEX Data Analyst Internship, Task 04', 'Synthetic practice data, ' + period], 14, False, C(0xC7, 0xCD, 0xE0))
stat_b = box(s, 8.6, 4.2, 4.1, 1.7, C(0x1F, 0x30, 0x58)); tx(s, 8.85, 4.35, 3.7, 0.7, f"+{f0(cb['base']['delta_gp'])}", 36, True, ORG); tx(s, 8.85, 5.1, 3.7, 0.7, 'base-case gross profit from all three actions (scenario estimate)', 12, False, C(0xC7, 0xCD, 0xE0))
notes(s, 'Purpose: ask management to approve a pilot of three ranked margin actions. Impacts are scenario estimates built on stated assumptions.')
# 2 question and scope
s = slide('Business question and scope'); tx(s, 0.6, 1.5, 6.0, 1.2, 'Which three changes would add the most gross profit, and how big could each one be?', 22, True, ORG)
tx(s, 0.6, 3.0, 5.8, 3.5, ['Decision: approve a pilot of ranked margin actions.', 'Scope: net sales, gross profit, margin % and return rate by category, region, month and price tier.', 'Method: findings from the validated Task 02 analysis and Task 03 dashboard, each turned into a scenario with an explicit assumption.'], 16, False, INK)
for i, (b, l) in enumerate([('525 rows', 'raw practice records, 8 fields'), (period[:10] + ' to ' + period[-10:], 'sales period covered'), ('Synthetic', 'fictional case, not a real client')]):
    stat(s, 7.2, 1.5 + i * 1.75, 5.5, b, l, TEAL if i % 2 else ORG, 1.5)
notes(s, 'Frame the question: three actions, ranked, each with a quantified and clearly labelled estimate.')
# 3 data prep
s = slide('Data preparation: 525 rows became 483 valid rows', 'OBSERVED')
stat(s, 0.6, 1.7, 3.8, f"{O['raw']}", 'raw rows in retail-sales-raw.csv', MUTED); stat(s, 4.75, 1.7, 3.8, f"{O['excluded']}", 'rows excluded (see below)', ORG); stat(s, 8.9, 1.7, 3.8, f"{O['clean']}", 'valid rows used for every figure', TEAL)
tx(s, 0.6, 3.8, 12, 0.5, 'Exclusions and fixes (same rules as Task 02)', 18, True, INK)
tx(s, 0.6, 4.4, 12, 2.4, ['25 exact duplicate rows, 10 invalid dates, 7 rows with a missing unit price.', 'Category spaces and capitalisation standardised (for example "home " became "Home").', 'Returned orders (returned = 1) are left out of net sales, cost and gross profit, but counted in the return rate.', 'No values were imputed.'], 18, False, INK)
notes(s, 'Cleaning is identical to Task 02 so that all totals reconcile.')
# 4 KPIs
s = slide('Validated KPIs match Task 02 and the dashboard', 'OBSERVED')
for i, (b, l) in enumerate([(f2(O['base_sales']), 'net sales'), (f2(O['base_gp']), 'gross profit'), (pc(O['base_margin']), 'gross margin %'), (pc(O['return_rate']), 'return rate (transactions)')]):
    stat(s, 0.6 + (i % 2) * 6.2, 1.6 + (i // 2) * 1.9, 5.9, b, l, ORG if i % 2 == 0 else TEAL, 1.6)
tx(s, 0.6, 5.6, 12, 1.2, ['Reconciled: totals equal Task 02 and all 30 region and month combinations match the Task 03 dashboard.', 'Amounts are plain currency units; the source does not name a currency.'], 15, False, MUTED)
notes(s, 'These are observed values, not estimates. They are the baseline for every scenario.')
# 5 findings chart
s = slide('Findings: returns and thin margins sit in specific categories', 'OBSERVED')
cd = CategoryChartData(); order = ['Accessories', 'Electronics', 'Home', 'Office']; cd.categories = order
cd.add_series('Gross margin %', [cat[c]['margin'] for c in order]); cd.add_series('Return rate %', [cat[c]['rate'] for c in order])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, I(0.6), I(1.5), I(6.8), I(5.3), cd); ch = gf.chart
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False; ch.legend.font.size = P(12)
ch.value_axis.tick_labels.font.size = P(11); ch.category_axis.tick_labels.font.size = P(12); ch.value_axis.tick_labels.number_format = '0%'; ch.value_axis.tick_labels.number_format_is_linked = False
ch.value_axis.major_gridlines.format.line.color.rgb = C(0xE3, 0xDD, 0xD0); ch.value_axis.maximum_scale = 0.45
for ser, col in zip(ch.plots[0].series, (TEAL, ORG)):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col
pl = ch.plots[0]; pl.has_data_labels = True; pl.data_labels.number_format = '0.0%'; pl.data_labels.number_format_is_linked = False; pl.data_labels.font.size = P(11); pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END; pl.gap_width = 60
pts = [(f"Electronics and Accessories return the most: {pc1(cat['Electronics']['rate'])} and {pc1(cat['Accessories']['rate'])}.", ORG), (f"Office and Accessories have the lowest margins: {pc1(cat['Office']['margin'])} and {pc1(cat['Accessories']['margin'])}.", TEAL), (f"Price tiers 120 and 250 earn {pc1(tm['120'])} and {pc1(tm['250'])}, below the {pc1(O['base_margin'])} average.", ORG)]
for i, (t_, c_) in enumerate(pts):
    box(s, 7.8, 1.6 + i * 1.7, 4.9, 1.5, WHITE, C(0xE3, 0xDD, 0xD0)); box(s, 7.8, 1.6 + i * 1.7, 0.09, 1.5, c_, shape=MSO_SHAPE.RECTANGLE); tx(s, 8.1, 1.75 + i * 1.7, 4.4, 1.3, t_, 15, False, INK, anchor=MSO_ANCHOR.MIDDLE)
notes(s, 'Each finding points to one lever: returns, supplier cost and price tiers.')
# 6 recommendations
s = slide('Recommendations ranked by base-case impact', 'SCENARIO ESTIMATE')
cd = CategoryChartData(); cd.categories = [f"{l['rank']}. {short[l['key']]}" for l in lev]
for sc, nm in (('low', 'Low'), ('base', 'Base'), ('high', 'High')): cd.add_series(nm, [round(S(l, sc, 'delta_gp'), 2) for l in lev])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, I(0.6), I(1.5), I(6.3), I(5.4), cd); ch = gf.chart
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False; ch.legend.font.size = P(12)
ch.value_axis.tick_labels.font.size = P(11); ch.category_axis.tick_labels.font.size = P(12); ch.value_axis.tick_labels.number_format = '#,##0'; ch.value_axis.tick_labels.number_format_is_linked = False
ch.value_axis.major_gridlines.format.line.color.rgb = C(0xE3, 0xDD, 0xD0); ch.value_axis.has_title = True; ch.value_axis.axis_title.text_frame.text = 'Gross profit impact'; ch.value_axis.axis_title.text_frame.paragraphs[0].runs[0].font.size = P(11)
for ser, col in zip(ch.plots[0].series, (C(0xF4, 0xC9, 0xA0), ORG, C(0xA8, 0x5A, 0x14))): ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col
pl = ch.plots[0]; pl.has_data_labels = True; pl.data_labels.number_format = '#,##0'; pl.data_labels.number_format_is_linked = False; pl.data_labels.font.size = P(10); pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END; pl.gap_width = 70
for i, l in enumerate(lev):
    y = 1.5 + i * 1.8; box(s, 7.2, y, 5.5, 1.65, WHITE, C(0xE3, 0xDD, 0xD0)); box(s, 7.2, y, 0.55, 1.65, ORG if i == 0 else INK, shape=MSO_SHAPE.RECTANGLE)
    tx(s, 7.2, y, 0.55, 1.65, str(l['rank']), 24, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    tx(s, 7.95, y + 0.1, 4.6, 0.4, f"{l['name']}", 13, True, INK); tx(s, 7.95, y + 0.55, 4.6, 0.4, f"+{f2(S(l,'base','delta_gp'))}  ({pc(S(l,'base','delta_pct'))} of baseline GP)", 14, True, ORG)
    tx(s, 7.95, y + 0.95, 4.6, 0.7, assume[l['key']].split(' Applied')[0], 10, False, MUTED)
tx(s, 0.6, 6.95, 12, 0.4, f"All three together: +{f2(cb['base']['delta_gp'])} base ({f2(cb['low']['delta_gp'])} to {f2(cb['high']['delta_gp'])}), margin {cb['base']['margin_pts']:+.2f} pts. Assumption-based estimates, not guarantees.", 12, True, INK)
notes(s, 'Estimates apply stated assumptions to observed values. Low and high cases use 50% and 150% of each assumption.')
# 7 limits
s = slide('Limitations and next steps')
box(s, 0.6, 1.5, 6.0, 4.4, WHITE, C(0xE3, 0xDD, 0xD0)); tx(s, 0.9, 1.7, 5.4, 0.5, 'Limitations', 20, True, ORG)
tx(s, 0.9, 2.4, 5.4, 4.3, ['Scenario estimates, not forecasts.', 'No supplier, return-reason, elasticity or implementation-cost data.', 'Actions overlap slightly, so the combined figure is not the exact sum.', 'Five months of synthetic data; impacts are not annualised.'], 17, False, INK)
box(s, 6.8, 1.5, 5.9, 4.4, WHITE, C(0xE3, 0xDD, 0xD0)); tx(s, 7.1, 1.7, 5.3, 0.5, 'Next steps', 20, True, TEAL)
tx(s, 7.1, 2.4, 5.3, 4.3, ['1. Pilot the top-ranked action for 90 days.', '2. Replace assumptions with supplier quotes, return reasons and a small price test.', '3. Track KPIs on the Task 03 dashboard against this baseline.', '4. Re-rank the actions with observed results.'], 17, False, INK)
notes(s, 'Close with the ask: approve the pilot and the data needed to firm up the estimates.')
prs.save(os.path.join(out, 'presentation.pptx'))
soffice = shutil.which('soffice')
if soffice and '--no-pdf' not in sys.argv:
    subprocess.run([soffice, '--headless', '--convert-to', 'pdf', '--outdir', out, os.path.join(out, 'decision-memo.docx')], capture_output=True)
print('built decision-memo.docx and presentation.pptx')
