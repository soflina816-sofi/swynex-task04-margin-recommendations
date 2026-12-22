# Quantified Margin Recommendations (SWYNEX Data Analyst, Task 04)
All data is fictional practice data. Builds on Task 02 (analysis) and Task 03 (dashboard).

## Contents
- output/decision-memo.docx and decision-memo.pdf : 2-page decision memo
- output/presentation.pptx : 7-slide deck (outline: question, data prep, KPIs, findings, recommendations, limitations)
- output/recommendations.xlsx : assumptions (editable), observed values, impact formulas, ranking
- output/recommendations.json : all computed numbers used by the memo and deck
- input/ : original CSV (unchanged), data dictionary, Task 02 workbook (baseline check)
- scripts/ : recommend.py, build_docs.py, run_tests.py, task02_analyze.py (cleaning rules)
- evidence/ : validation-results.csv, test logs, synthetic_handcalc.csv, presentation-preview.jpg

## Workflow
raw CSV (525 rows) -> Task 02 cleaning (483 valid) -> baseline KPIs -> three levers x low/base/high scenarios -> ranking -> memo, deck and workbook -> validation tests

## Run
    pip install pandas openpyxl python-docx python-pptx numpy
    python scripts/recommend.py                      # optional: --cost-cut 0.03 --ret-cut 0.3 --price-up 0.02 --volume-change -0.02
    python scripts/build_docs.py
    python scripts/run_tests.py                      # Excel check needs LibreOffice

## The three levers (ranked by base-case gross profit impact)
1. Negotiate unit costs for Accessories and Office (the two lowest-margin categories): 2% lower unit cost.
2. Cut returns in Electronics and Accessories (highest return rates): 25% of returns prevented and kept as sales.
3. Raise price on the 120 and 250 price tiers (lowest-margin tiers): +1% price with 1% lower volume.
Low and high cases use 50% and 150% of each assumption (volume change fixed). Results are in recommendations.json and the memo.

## Observed values vs scenario estimates
Baseline figures (net sales, gross profit, margin %, return rate, category and tier margins) are observed from the data. Impacts are scenario estimates: observed values multiplied by an explicit assumption. They are not forecasts or guarantees.

## Assumptions and constraints
- Cleaning: 25 exact duplicates, 10 invalid dates, 7 missing unit prices excluded; returned orders excluded from sales and cost.
- Prevented returns become kept sales at the same price and cost, with no extra cost of prevention.
- Allowed ranges: cost cut 0-20%, returns prevented 0-100%, price rise 0-10%, volume change -20% to 0%. Values outside are rejected.
- Impacts cover the 5-month sample (Jan-May 2026) and are not annualised. Currency is not stated in the source.

## Limitations
- No supplier, return-reason, elasticity or implementation-cost data.
- Levers overlap slightly (Accessories is in two), so the combined figure is calculated at row level and is not the exact sum.
- The target categories and tiers were chosen from this same data, so results are descriptive, not tested.
