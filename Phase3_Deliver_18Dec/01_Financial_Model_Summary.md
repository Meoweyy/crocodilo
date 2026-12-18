# Deliver: financial model summary (slide 7 + exec summary)

*Crocsultants · 18 Dec 2026 · Base case of [`Crocsultants_Financial_Model.xlsx`](Crocsultants_Financial_Model.xlsx) after the integrity and CEO-skeptic review. All numbers are US$ M, APAC, incremental to the 2026 baseline, read from the recalculated workbook. Inputs and sources are in [`assumptions.csv`](assumptions.csv). Any figure that is not directly sourced is a **Crocsultants estimate**.*

---

## 1. Headline (read this first)

**The corrected base case does not pay back within 2027-29.** Earlier today the model showed NPV +11.7 and payback in 2028. The review found understated cannibalisation, missing costs and pre-tax cash flows. With those fixed:

| Metric (Base) | Value |
|---|---|
| 3-yr net incremental revenue | **45.8** (personalisation 42.9 + T1 halo store sales 2.9) |
| 2029 run-rate revenue | 28.2 = **+34% on APAC Jibbitz** (personalisation only), 2.5% of APAC revenue |
| Total investment (capex 4.20 + one-off opex 0.53) | **4.73** |
| 3-yr EBITDA contribution | **-1.8** (2029: +1.2, 4% margin) |
| NPV after tax and working capital @ 11% hurdle, no terminal value | **-6.5** (at WACC 8.5%: -6.8; pre-tax, pre-NWC memo: -5.2) |
| Peak funding need (lowest cumulative free cash flow) | **-7.8** (end-2029, still falling) |
| Payback | **After 2029** |
| Net cash multiple (cumulative FCF / investment) | -1.6x. EBITDA-to-investment multiple (gross) is -0.4x. |
| North star: APAC official personalisation revenue | 69.7 (FY2026) → **105.0 (2029)**, 1.51x in 3 years |

**Which initiatives create value?** This is contribution after directly attributable opex, 3-yr. It reconciles to EBITDA on `PnL_Cash`.

| | 2027 | 2028 | 2029 | 3-yr |
|---|---|---|---|---|
| X1 Universal attachment standard | -0.11 | 1.72 | 3.22 | **+4.82** |
| K1/K2 Drops + voting / Creator Lab | -0.32 | 0.18 | 1.23 | **+1.09** |
| E2 Build-your-own bundles | -0.21 | -0.18 | -0.01 | **-0.40** |
| C1 Design-your-own (custom charms + T1 halo) | -0.19 | -0.92 | -0.84 | **-1.94** |
| Shared: APAC team, platform run, legal/moderation, privacy/AI compliance | -1.15 | -1.80 | -2.43 | **-5.38** |
| **EBITDA contribution** | **-1.98** | **-0.99** | **1.18** | **-1.80** |

**What to say to the CEO (Crocsultants view):**
- X1 and K1 make money. E2 roughly breaks even once you count that half its sales replace full-price charms. C1 studios are a brand-experience cost, not a profit centre.
- The plan is a **gated option**. Before G1 it costs 1.64 of investment and the 2027 FCF is -2.87. Each wave goes ahead only if the gate KPIs are met (see `02_Roadmap_KPIs_Risks.md`).
- **Focused plan** (G1 "Amber" fallback used as the plan: Shanghai is the only T1; no company-operated T1 in JP/KR/SG): NPV **-4.7**, investment 3.63, peak funding -5.5, Bull NPV +1.3. File: `Crocsultants_Financial_Model_focused.xlsx`.
- Only the Bull case breaks even (NPV +0.06, payback 2029). Value per transaction is the biggest lever.

### What changed vs this morning's draft

| | Draft (09:54) | Corrected | Main reasons |
|---|---|---|---|
| 3-yr revenue | 58.1 | 45.8 | E2 cannibalisation at full-price value (about 50% of E2 gross, was 25%); T1 halo scaled by sqm and 35% incremental (was 50%); SEA4/IN at wholesale; K1 repeat cut |
| 3-yr EBITDA | 19.9 | -1.8 | Cost lines that were missing: X1 acquisition 3.3, returns 2.4, T2 space 1.3, legal/moderation 0.85, compliance 0.5. Team 14 FTE at US$120k. Platform 1.25. JP/KR/SG CPM x2. X1 COGS US$1.20 |
| NPV @ 11% | +11.7 (pre-tax) | -6.5 (after tax and NWC) | All of the above, plus tax at 25% and NWC at 10% of revenue |
| Payback / peak funding | 2028 / -0.8 | After 2029 / -7.8 | |

---

## 2. Base case revenue by initiative × year (N × A × F × V, net of cannibalisation)

| US$ M | 2027 Pilot (CN) | 2028 Scale (+JP/KR/SG) | 2029 Platform (+SEA4/IN) | 3-yr |
|---|---|---|---|---|
| E2 Build-your-own bundles + value tier | 0.73 | 3.08 | 5.09 | **8.90** |
| X1 Universal attachment standard | 0.30 | 5.04 | 9.16 | **14.50** |
| K1/K2 Drops + community voting / Creator Lab | 1.11 | 4.20 | 8.35 | **13.66** |
| C1 Design-your-own: custom charms (T1/T2/T3 + online + AI Studio) | 0.20 | 1.58 | 4.04 | **5.81** |
| C1 T1 studio halo store sales (footwear/core, **not** personalisation) | 0.26 | 1.05 | 1.58 | **2.89** |
| **Net incremental revenue** | **2.60** | **14.95** | **28.21** | **45.76** |
| of which personalisation | 2.34 | 13.90 | 26.63 | 42.88 |
| memo: gross sales before cannibalisation | 4.48 | 22.18 | 41.01 | 67.67 |
| memo: baseline Jibbitz cannibalised (incl. E2 price erosion) | 1.87 | 7.23 | 12.80 | 21.90 |
| Personalisation as % of APAC Jibbitz baseline | 3.2% | 18.4% | **34.0%** | 19.0% |
| New non-clog buyers (X1, M) | 0.006 | 0.117 | 0.207 | |

---

## 3. Costs and investment (3-yr, US$ M)

| Line | 2027 | 2028 | 2029 | 3-yr |
|---|---|---|---|---|
| **Capex** | 1.21 | 2.12 | 0.87 | **4.20** |
| of which T1 studios (fit-out + equipment) | 0.26 | 1.00 | 0 | 1.26 |
| T2 charm bars | 0.32 | 0.44 | 0.52 | 1.28 |
| T3 pop-up kits | 0.04 | 0.08 | 0.10 | 0.22 |
| X1 tooling / online print hub | 0.09 | 0.03 + 0.08 | 0 | 0.20 |
| Community & AI platform build | 0.50 | 0.50 | 0.25 | 1.25 |
| **One-off opex** (X1 test programme 0.20, compliance set-up 0.20, T1 pre-opening 0.13) | 0.43 | 0.10 | 0 | **0.53** |
| **Total investment** | **1.64** | **2.22** | **0.87** | **4.73** |
| Opex: studio operations (T1 rent + service charge 2.61, T1 staff 1.85, T2 staff 0.66, T2 space 1.29, T3 0.63, other 0.46) | 0.47 | 2.56 | 4.46 | 7.49 |
| Opex: marketing & channel (social fees 6.84, DTC fulfilment 5.61, X1 acquisition 3.30, returns 2.36, paid media 2.16, KOL 1.17, payment 0.18) | 1.73 | 7.43 | 12.46 | 21.62 |
| Opex: community, platform & compliance (legal/moderation 0.85, platform run 0.55, online fulfilment/labour 0.70, AI 0.30, privacy 0.30, creators 0.23) | 0.42 | 0.90 | 1.59 | 2.92 |
| Opex: product development, one-offs & APAC team (team 3.48) | 1.06 | 1.37 | 1.79 | 4.22 |
| **Total opex** | **3.69** | **12.26** | **20.30** | **36.25** |

COGS, royalties, creator share and lost Jibbitz margin come to 11.32 over 3 years. Licensing minimum guarantees (0.25 / 0.50 / 0.75) are higher than the royalties earned in every year.

---

## 4. P&L and cash (Base)

| US$ M | 2027 | 2028 | 2029 | 3-yr |
|---|---|---|---|---|
| Net incremental revenue | 2.60 | 14.95 | 28.21 | 45.76 |
| Gross profit (margin) | 1.71 (66%) | 11.27 (75%) | 21.47 (76%) | 34.45 (75%) |
| Opex | 3.69 | 12.26 | 20.30 | 36.25 |
| **EBITDA contribution** (margin) | **-1.98** (-76%) | **-0.99** (-7%) | **1.18** (4%) | **-1.80** (-4%) |
| Depreciation | 0.34 | 0.89 | 1.13 | 2.36 |
| EBIT contribution | -2.33 | -1.89 | 0.05 | -4.17 |
| Tax @ 25% (negative = group relief) | -0.58 | -0.47 | 0.01 | -1.04 |
| Change in NWC (10% of revenue) | 0.26 | 1.24 | 1.33 | 2.82 |
| Capex | 1.21 | 2.12 | 0.87 | 4.20 |
| **Free cash flow** | **-2.87** | **-3.88** | **-1.03** | **-7.78** |
| Cumulative FCF | -2.87 | -6.75 | -7.78 | |

The memo terminal value (2029 EBITDA minus tax minus depreciation, 0% growth, PV) is only +0.23, so the 3-year cut-off is not what hides the value. This is a contribution view: no corporate overhead is allocated, so it is **not** comparable with the Crocs Brand segment operating margin.

---

## 5. Bear / Base / Bull (live Data Table, `Sensitivity` sheet)

| | 3-yr revenue | 2029 % of Jibbitz | 3-yr EBITDA | Cum. FCF 2029 | NPV @ 11% | Peak funding | Payback |
|---|---|---|---|---|---|---|---|
| Bear (adoption x0.7, value x0.9, cost x1.1) | 27.8 | 20.6% | -13.1 | -15.5 | **-12.5** | -15.5 | After 2029 |
| **Base** | **45.8** | **34.0%** | **-1.8** | **-7.8** | **-6.5** | **-7.8** | After 2029 |
| Bull (adoption x1.3, value x1.1, cost x0.95) | 67.0 | 49.9% | 11.1 | 0.8 | **+0.06** | -3.5 | 2029 |

Scenario cost multipliers do not change COGS, print cost or royalties (Crocsultants estimate multipliers).

## 6. Sensitivity: one input at a time, NPV @ 11% (Base -6.5)

| Driver | Low case | High case | Swing |
|---|---|---|---|
| Value per transaction (V) -/+20% | -10.7 | -2.3 | **8.4** |
| Adoption (A) -/+20% | -8.1 | -4.9 | 3.2 |
| Marketing & social-channel cost +/-20% | -8.1 | -4.9 | 3.1 |
| Staff cost +/-20% | -7.2 | -5.7 | 1.5 |
| Capex +/-20% | -7.2 | -5.8 | 1.4 |
| APAC baseline (APAC share of International) -/+10% | -7.0 | -6.0 | 1.0 |
| Rent & space cost +/-20% | -7.0 | -6.0 | 1.0 |

No single ±20% move turns the NPV positive. Pricing and value per transaction (V) matter most, so lead the gate KPIs with full-price sell-through and basket value.

---

## 7. Unit economics per studio tier (steady state, mature throughput, US$ k)

| Format | Upfront investment | Net revenue / yr | Contribution / yr | of which custom charms alone | Break-even custom tx/day | Payback |
|---|---|---|---|---|---|---|
| T1 Shanghai (150 sqm) | 290 | 834 | **+4** | -318 | 79 (plan 80) | ~79 years: no real payback |
| T1 Tokyo (80 sqm) | 325 | 589 | **-313** | -484 | 171 | None |
| T1 Seoul (120 sqm) | 375 | 729 | **-281** | -538 | 161 | None |
| T1 Singapore (100 sqm) | 394 | 659 | **-300** | -515 | 167 | None |
| T2 Charm Bar, China (incl. 12 sqm space cost) | 40 | 31 | **-12** | -12 | 11.5 (plan 8) | None |
| T2 Charm Bar, Singapore | 40 | 31 | **-39** | -39 | 19.3 | None |
| T3 pop-up kit, China (40 event days) | 20 | 26 | **-5** | -5 | 72 / event day (plan 60) | None (marketing) |
| T3 pop-up kit, Singapore | 20 | 26 | **-37** | -37 | 156 / event day | None (marketing) |

What this means for the gate:
- Shanghai only breaks even because of its footwear halo.
- No company-operated T1 outside China makes money at the plan's 80 transactions a day.
- T2 bars have to be justified by uplift in the host store's attach rate and basket, not by their own P&L.

---

## 8. Top assumptions, sources and confidence

| # | Assumption | Value | Basis / source | Confidence |
|---|---|---|---|---|
| 1 | APAC share of Crocs Brand International | 49% of US$1,616.2M (FY2025) = US$792M | Crocsultants estimate, anchored on the last disclosed APAC share of 46.7% ([Crocs FY2022 release](https://www.sec.gov/Archives/edgar/data/1334036/000133403623000012/crox123122earningsreleasea.htm)); International revenue from the [FY2025 release](https://investors.crocs.com/news-and-events/press-releases/press-release-details/2026/Crocs-Inc--Reports-Fourth-Quarter-and-Full-Year-2025-Results-Issues-First-Quarter-and-Full-Year-2026-Outlook/) | Medium |
| 2 | Jibbitz share of revenue; baseline growth | 8%; +4%/yr from FY2026 | 8% from the [Q4 2025 call](https://www.fool.com/earnings/call-transcripts/2026/02/12/crocs-crox-q4-2025-earnings-call-transcript/). Growth is a Crocsultants estimate: global Jibbitz is roughly flat, >US$270M in 2024 ([Modern Retail](https://www.modernretail.co/marketing/shoe-tattoos-and-ballet-ribbons-why-crocs-is-embracing-more-elevated-accessories/)) | High / Low |
| 3 | E2 bundle and cannibalisation | S$29.90 for 10 charms; 1.0/1.6/2.0% buy; 25% of bundle charms displace a full-price S$5.99 charm (about 50% of E2 gross); 1% price erosion | Price and A are Crocsultants estimates. The full-price charm is the official 5-pack at S$29.95 ([crocs.com.sg](https://www.crocs.com.sg/c/jibbitz)) | Low |
| 4 | X1 kit | US$19 kit; carrier US$1.20 landed; new buyers 0.2/0.6/0.8% of the base; CAC US$10 | Crocsultants estimate; bag-charm price benchmark from [crocs.com](https://www.crocs.com/p/crafted-bead-phone-chain-mlt/212763.html) | Low |
| 5 | K1 drop charm | US$6.3 per charm; repeat 20/25/30% | Price sourced from crocs.com.sg S$8.95, crocs.co.jp JPY770 and KR KRW7,000. Repeat is a Crocsultants estimate; Pop Mart's 55.7% ([HKEX](https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0325/2026032500285.pdf), [verify]) is used only as a ceiling | High / Low |
| 6 | C1 custom charm and throughput | S$9.90; T1 80 / T2 8 / T3 60 transactions a day | Price derived from [Crocs custom Jibbitz](https://crocs.com/custom-crocs.html) (from US$5). Throughput is a Crocsultants estimate and a gate KPI | Medium / Low |
| 7 | T1 halo store sales | US$10k/sqm/yr × sqm × 35% incremental | Crocsultants estimate; [Build-A-Bear](https://ir.buildabear.com/news-releases/news-release-details/build-bear-workshop-reports-fourth-and-record-fiscal-2025) is the format benchmark | Low |
| 8 | Channel and partner markets | TikTok Shop fee 3.27%; creator commission 15%; marketplace commission 8%; DTC fulfilment 10%; returns 4%; SEA4/IN at 50% wholesale realisation | Fee from [TikTok Shop SG](https://www.influencers-time.com/tiktok-shop-singapore-fees-reset-your-affiliate-commission-c/); commission from [creator guide](https://starngage.pro/blog/how-creators-make-money-on-tiktok-shop-in-singapore-complete-guide). The rest are Crocsultants estimates (Crocs Brand is about 48% wholesale per the FY2025 release) | Medium / Low |
| 9 | Studio costs | Rent: JLL Shanghai, C&W Zone A x0.4, +15% service charge. Fit-out: Knight Frank x1.3-1.4. Wages x1.5 loaded. Mimaki UJF-3042 US$21,995 | [JLL](https://research.jllapsites.com/appd-market-report/q4-2025-retail-shanghai/), [C&W](https://digital.cushmanwakefield.com/mainstreets-11-2025-global-central-en-content-retail/11/), [Knight Frank](https://www.edgeprop.sg/property-news/singapore-tops-asia-pacific-office-fit-out-costs-amid-rising-workplace-investment), [Shanghai wage](https://www.china-briefing.com/news/shanghai-minimum-wage-2025-update/), [SG PWM](https://www.mom.gov.sg/employment-practices/progressive-wage-model/retail-sector), [Mimaki](https://www.mimakiusa.com/?p=1790) | Medium |
| 10 | Licensing and creators | Royalty 12%; creator share 10%; MG US$250k for each active licence (1 new a year) | [Licensing Letter](https://www.thelicensingletter.com/average-industry-wide-royalty-rate-up-0-7-percentage-points-to-reach-8-87-in-2019/), [Threadless](https://support.threadless.com/article/171-how-do-artist-earnings-work). The MG is a Crocsultants estimate | Medium / Low |
| 11 | Finance | WACC 8.5% + 2.5 pt premium = 11%; tax 25%; NWC 10% of revenue | WACC from [valueinvesting.io](https://valueinvesting.io/CROX/valuation/wacc). Premium, tax and NWC are Crocsultants estimates | Medium / Low |
| 12 | Fixed scope | Team 5/10/14 FTE at US$120k; platform build US$1.25M plus 20%/yr run cost; legal/moderation 0.15/0.30/0.40 | Crocsultants estimate | Low |

---

## 9. Method

- **Incremental only.** Every line is new revenue or cost against a no-initiative APAC baseline. Growth in baseline Jibbitz is not counted. Wuhan "Crocs by You" is treated as existing business.
- **N × A × F × V for each initiative** (`Revenue` sheet):
  - N = APAC footwear customers (revenue × 92% / ASP US$25.4 / 1.3 pairs), about 26.5M in 2027, × market coverage from the `Rollout` live factors and market weights.
  - A = adoption, F = purchases a year, V = list price × 0.88 net realisation, converted at 18 Dec 2026 FX. Partner markets get 50% realisation.
- **Cannibalisation.**
  - Each initiative's net figure subtracts the full-price Jibbitz it displaces: E2 50% of gross (valued at the full-price charm), X1 15% of the existing-customer stream, K1 35%, C1 20%.
  - The lost gross profit is charged at a 75% Jibbitz margin. E2 also carries 1% price erosion on baseline Jibbitz.
  - A 5% overlap haircut stops a buyer being counted under two initiatives.
- **T1 halo store sales** are shown as a separate line and left out of the "% of Jibbitz" metric.
- **Cash.**
  - Free cash flow = EBITDA - 25% tax on EBIT - change in NWC - capex.
  - NPV is taken at WACC + 2.5 pt, with no terminal value.
  - Depreciation is straight-line: fit-out over 5 years, equipment/tooling/software over 3.
- **Live workbook.** Every number is an Excel formula. The scenario selector is `Cover!C6`. The sensitivity grid is a live What-If Data Table. On rebuild, the script checks that there are no error values and that the Base row of the Data Table equals the live NPV.

## 10. Caveats

- **The APAC baseline is an estimate. International is not APAC.** Crocs has reported only International (US$1,616.2M FY2025) since FY2022. APAC = 49% of it (range 45-55%). Market weights are low-confidence estimates (CN 42%, KR 18%, JP 12%, SG 4%, SEA4 9%, IN 4%, AU/NZ 11% excluded).
- Crocs does not disclose regional Jibbitz sales, attach rate or charm gross margin. All adoption rates are Crocsultants estimates.
- **Unverified inputs:**
  - The ASP of US$25.4 is derived, not quoted [verify in 10-K].
  - The Tokyo wage of JPY1,280 and the Pop Mart repurchase rate are marked [verify].
  - The CPM multiplier for JP/KR/SG paid social (x2) is a placeholder until agency benchmarks are found.
- FX: wages and prices use the 18 Dec 2026 spot. Research rent and fit-out figures in US$ were converted at planning FX and were not re-converted.
- No corporate overhead is allocated. Losses in 2027-28 are assumed to give group tax relief.
- Public sources only. No Crocs competition material was used.
