# Phase 3 "Deliver" (18 Dec 2026): Crocs Beyond, APAC personalisation 2027-29

The Deliver pipeline (roadmap, gates, KPIs, risks) and the financial model for the top 4 initiatives: E2 bundles, X1 attachment standard, K1/K2 drops + community voting, and C1 design-your-own (T1/T2/T3 studios, online, AI Charm Studio).

## Files

| File | What it is |
|---|---|
| `01_Financial_Model_Summary.md` | Slide-ready finance view (slide 7 + exec summary). It covers the headline, revenue by initiative × year, costs and investment, P&L and cash, Bear/Base/Bull, sensitivity, unit economics per studio tier, top assumptions with sources, method and caveats. **Start here.** |
| `02_Roadmap_KPIs_Risks.md` | Roadmap (Gantt + by-year table), G1/G2 stage gates with thresholds, KPI tree and risk register (slides 8-9). Every number matches the model. |
| `Crocsultants_Financial_Model.xlsx` | Live Excel model, Base case = the full roadmap. Sheets: Cover (scenario selector `C6`), Assumptions, Rollout, Revenue (N × A × F × V), Costs, PnL_Cash (incl. contribution by initiative), Unit_Economics, Sensitivity (live Data Table). |
| `Crocsultants_Financial_Model_focused.xlsx` | Same model as the "focused plan" variant: the G1 Amber fallback used as the plan, with Shanghai as the only T1 and no company-operated T1 in JP/KR/SG. |
| `assumptions.csv` | Assumptions register: value, low/high, unit, basis (Sourced / Crocsultants estimate), source, URL, confidence. |
| `build_model.py` | Builds both workbooks from the inputs at the top of the script. |

## Headline (Base, US$ M, after the review fixes)

- 3-yr revenue: 45.8. 2029 run-rate: 28.2 (+34% on APAC Jibbitz).
- Investment: 4.73.
- 3-yr EBITDA: -1.8.
- NPV after tax and NWC at 11%: -6.5.
- Peak funding: -7.8. Payback comes after 2029.
- By initiative over 3 years: X1 +4.8 and K1 +1.1 create value; E2 -0.4; C1 studios -1.9; shared costs -5.4.
- Focused plan: NPV -4.7. Bull case: NPV +0.06.

## How to rerun

```
cd crocodilo/Phase3_Deliver_18Dec
py -3.14 build_model.py                  # main model + assumptions.csv
py -3.14 build_model.py --plan=focused   # focused-plan variant workbook
```

The script:
1. writes the workbook with openpyxl;
2. opens it in Excel through COM (PowerShell), inserts the What-If Data Table on `Sensitivity` and runs a full recalculation;
3. reads it back. It fails if any cell shows `#REF!`, `#DIV/0!`, `#NAME?` or `#VALUE!`, or if the Data Table's Base row does not equal the live NPV.

It needs Windows with Excel installed. `--no-excel` builds the file without recalculating it.

To recalculate by hand after editing inputs in Excel, press Ctrl+Alt+F9. Leave `Sensitivity!C4` at 0.

## Rules

- Public sources only. Every figure that is not directly sourced is labelled "Crocsultants estimate".
- No Crocs competition material (anything under a `contents/` folder or "The Next Expression 2027" files) was opened or used.

## Slides
- [Deliver_Slides_7-9.pptx](Deliver_Slides_7-9.pptx): slide 7 financials, slide 8 roadmap + gates, slide 9 KPIs + risk heatmap (16:9, editable). Regenerate with `py -3.14 make_slides.py`.
