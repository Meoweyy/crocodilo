# Deliver: roadmap, stage gates, KPIs and risks (Phase 3.3–3.5)

*Crocsultants · 18 Dec 2026 · input for slides 8–9. Base case of [`Crocsultants_Financial_Model.xlsx`](Crocsultants_Financial_Model.xlsx) after the review fixes. Inputs and sources are in [`assumptions.csv`](assumptions.csv). The finance view is in [`01_Financial_Model_Summary.md`](01_Financial_Model_Summary.md).*

**How numbers are labelled**
- **(M)**: taken from the financial model, Base case. The model is built from public sources, but APAC revenue, adoption rates and market weights are **Crocsultants estimates**, because Crocs does not report APAC on its own.
- **(E)**: Crocsultants estimate that is not in the model. These are targets or judgement calls.
- **(S)**: comes straight from a public source.
- Unless stated otherwise, money is US$ M, incremental to the 2026 baseline. Cash is after tax and working capital.

---

## 0. One-line story for the slide

**2027: prove it in China. 2028: scale to Japan, Korea and Singapore. 2029: run it as a platform across SEA and India.** Each wave has to pass a numeric gate before the next one gets money.

The corrected case is a **gated option, not a sure win** (M):
- Total investment is US$4.7M.
- By 2029 the four initiatives add US$28.2M a year, which is +34% on APAC Jibbitz.
- The 3-year NPV is -6.5 and peak funding is -7.8.
- X1 (+4.8 contribution over 3 years) and K1 (+1.1) carry the value.
- E2 roughly breaks even (-0.4), and the C1 studios cost money (-1.9).

So the gates decide how far the studios go.

| | 2027 Pilot & prove | 2028 Scale | 2029 Platform | 3-yr |
|---|---|---|---|---|
| Markets live | CN | + JP, KR, SG | + MY/TH/ID/PH, IN | 9 markets, 82.5% of APAC customers (M); AU/NZ is outside the plan and counts as upside |
| Net incremental revenue | 2.6 | 15.0 | 28.2 | **45.8** |
| EBITDA contribution (margin) | -2.0 (-76%) | -1.0 (-7%) | 1.2 (4%) | **-1.8 (-4%)** |
| Capex + one-off opex = investment | 1.21 + 0.43 = **1.64** | 2.12 + 0.10 = **2.22** | 0.87 + 0 = **0.87** | **4.73** |
| Cumulative free cash flow | -2.9 | -6.8 | -7.8 | NPV -6.5 @ 11% |

---

## 1. Implementation roadmap

### 1.1 Gantt (quarters)

```
                                   2027            2028            2029
                               Q1  Q2  Q3  Q4  Q1  Q2  Q3  Q4  Q1  Q2  Q3  Q4
GATE                                          G1              G2
CN  E2 bundles (Douyin/Tmall)      ███████████████████████████████████████████
CN  K1/K2 drops + Dongmen vote     ███████████████████████████████████████████
CN  X1 kit (engineering Q1-Q3)  ░░░░░░░░░░░███████████████████████████████████
CN  C1 T2 bars x8 / T1 Shanghai     ░░░████████████████████████████████████████
CN  T3 campus/festival pop-ups        ▓▓  ▓▓▓     ▓▓  ▓▓▓     ▓▓  ▓▓▓
JP/KR/SG  E2 + X1 launch                       ░░░█████████████████████████████
JP/KR/SG  K1 localised drops                           ███████████████████████
JP/KR/SG  T1 Tokyo/Seoul/SG + T2                    ░░░███████████████████████
C1 online custom (all live mkts)                       ███████████████████████
SEA4 + IN  E2/X1/K1 + partner kit                                      ████████
SEA4 + IN  T2 bars, C1 online                                          ████████
AI Charm Studio region-wide       ░pilot CN░░░░░░░░░░░░░░░░░░░░░░░░    ████████
░ = build / test   █ = live   ▓ = event seasons (Sep-Nov campus, Mar-May festivals)
```
Live factors in the model (M):
- E2 and K1 in CN run at 0.75 in 2027 (from Q2).
- X1 in CN runs at 0.25 in 2027: it launches in Q4, after the testing programme.
- In JP/KR/SG, E2 and X1 run at 0.75 in 2028, while K1 and C1 online run at 0.5.
- Every 2029 market runs at 0.5.
- SEA4 and India are partner markets, so Crocs earns the wholesale price there (50% realisation, E).

### 1.2 By year

| | **2027 Pilot & prove (China)** | **2028 Scale (Japan, Korea, Singapore)** | **2029 Platform (SEA + India)** |
|---|---|---|---|
| **Markets** | Mainland China. Wuhan "Crocs by You" (opened 23 Sep 2026) is existing business and is not in the numbers. | + Japan, Korea, Singapore as SEA hub | + Malaysia, Thailand, Indonesia, Philippines, India (distributor/partner markets) |
| **Formats (M)** | T1: 1 new, 1 total. T2: 8 new, 8 total. T3: 2 kits, 60 event days. | T1: 3 new, 4 total. T2: 11 new, 19 total. T3: 4 new kits, 190 event days. | T1: 0 new, 4 total. T2: 13 new, 32 total. T3: 5 new kits, 350 event days. |
| **E2 bundles** | 10-charm build-your-own bundle at S$29.90-equivalent, sold on Douyin, Tmall and in store. 1.0% of live-market customers buy one, about 95k bundles (M). No current full-price hero SKUs go into bundles (E). | Launch in JP/KR/SG on TikTok Shop and Shopee Live (SG). 1.6% buy, 355k bundles (M). | Launch in SEA4 and India through partners. 2.0% buy, 591k bundles (M). |
| **X1 attachment standard** | Engineering and durability programme in Q1–Q3, then launch in Q4 2027: carrier + 3-charm starter kit at US$19. About 13k kits to existing customers. 10 SKUs tested (M). | Launch in JP/KR/SG, led by bag, phone-lanyard and sandal use for dress-code markets. 20 SKUs. 117k new non-clog buyers (M). | Region-wide, plus a partner kit for distributor markets. 30 SKUs. About 0.21M new non-clog buyers (M). |
| **K1/K2 drops + Creator Lab** | 3-stream calendar (Fandom, Identity, Community/city). LEGO stays as the evergreen anchor. First fan-voted drop through the Dongmen mini-program. 20 creators. 1 new IP licence (M). | Localised drops, including city exclusives in Tokyo, Seoul and Singapore. TikTok voting. 25 creators. 1 new licence, 2 active (M). | 30 creators. 1 new licence, 3 active (M). No single IP above 15% of personalisation revenue (E). |
| **C1 design-your-own** | T1 Flagship Studio in Shanghai (150 sqm). T2 Charm Bars in 8 CN stores. AI Charm Studio piloted as the in-studio front door. | T1 studios in Tokyo (80 sqm), Seoul (120 sqm) and Singapore (100 sqm), **only if G1 passes and the site is partner- or landlord-funded** (see gate). 3 more T2 bars in CN; 2 JP, 4 KR, 2 SG. Online custom launches (A = 0.25%) and the online print hub opens (M). | No new T1, so growth stays asset-light: 3 T2 bars in CN, 2 JP, 4 KR, 1 SG, 2 SEA4, 1 India, plus online. AI Charm Studio rolls out region-wide. Online A = 0.4% (M). |
| **Where (proposed cities, E)** | T1 in Shanghai. T2 in Shanghai, Beijing, Shenzhen, Guangzhou, Chengdu, Hangzhou, Chongqing and Wuhan. T3 on university campuses in Shanghai and Beijing, plus music and anime festivals. | T1 in Harajuku/Shibuya, Seoul (Seongsu/Hongdae) and Orchard Road. T2 in Tokyo, Seoul, Busan, plus Jewel and VivoCity in Singapore. | T2 in Kuala Lumpur and Bangkok (2 bars, M), plus Mumbai (1 bar, M). T3 at campuses and festivals in MY/TH/ID/PH (60 event days) and India (30 event days) (M). |
| **How to promote** | Douyin creator "inspiration looks": 150 posts a year (M). Xiaohongshu (XHS) styling notes. Douyin Live drops. 120M paid impressions a year for drops (M). Campus ambassadors. Dongmen voting. | Japan: LINE, Instagram, X, 60 posts (M). Korea: Instagram, KakaoTalk, 60 posts (M). Singapore: TikTok Shop and Shopee Live, 40 posts (M). Paid-social CPMs at 2x Douyin (E). Paid acquisition of non-clog buyers for X1 at about US$10 each (M). | Shopee Live and TikTok Shop across SEA (60 posts, M). India: Instagram Reels, 40 posts (M). Distributor partner kit with ready-made creator content. |
| **Key tasks** | Sign the Shanghai lease. Fit out the print bars (Mimaki UJF + eufyMake E1 + xTool F1). Build the element library (licensed + local artist). X1 tooling (US$90k, M). Privacy, minor-protection and genAI compliance set-up (US$0.2M, M). Run cannibalisation control stores. | Pass G1. Recruit art/design students as T1 staff. Localise the element library and run JP/KR legal checks. Launch the online custom flow and the print hub (US$75k, M). | Pass G2. Onboard distributors (partner kit). Deploy AI Studio region-wide with parental-consent flows. Make the IP portfolio less dependent on any one licence. |
| **People** | GM office: 5 FTE (M). About 9 T1 staff, from 336 staff-hours a week (E, derived from M). About 7 T2 staff (E). | GM office: 10 FTE (M). About 36 T1 staff and 17 T2 staff (E). | GM office: 14 FTE (M). About 36 T1 staff and 28 T2 staff (E). Partners run the stores in distributor markets. |
| **Investment (M)** | Capex 1.21: T1 0.26, T2 0.32, T3 0.04, X1 tooling 0.09, platform 0.50. One-off opex 0.43 (X1 programme 0.20, compliance 0.20, pre-opening 0.03). Opex 3.69. | Capex 2.12: T1 1.00, T2 0.44, T3 0.08, tooling 0.03, print hub 0.08, platform 0.50. One-off opex 0.10. Opex 12.26. | Capex 0.87: T2 0.52, T3 0.10, platform 0.25. Opex 20.30. |
| **Revenue: E2 / X1 / K1 / C1 custom / T1 halo (M)** | 0.7 / 0.3 / 1.1 / 0.2 / 0.3 = **2.6** | 3.1 / 5.0 / 4.2 / 1.6 / 1.1 = **15.0** | 5.1 / 9.2 / 8.3 / 4.0 / 1.6 = **28.2** |

Marketing, social-commerce channel, DTC fulfilment, returns and payment together are the largest cost line: US$21.6M over 3 years, or 1.73 / 7.43 / 12.46 by year (M). Of that, US$13.5M is marketing and social-channel spend (M).

---

## 2. Stage gates

Every threshold below comes from the model's `Unit_Economics`, `Revenue` and `PnL_Cash` sheets.

### G1: end-2027 (China to JP/KR/SG). Sets the 2028 capex of US$2.1M (M).

| # | Gate KPI | Go threshold | Basis |
|---|---|---|---|
| 1 | T1 Shanghai custom-charm transactions a day | ≥48 on average in Q4 2027, which is 60% of the 80/day mature rate. On track for ≥70 by month 12. | Break-even is 79/day including the halo sales, so Shanghai is a brand-experience flagship, not a profit centre (M) |
| 2 | T1 Shanghai economics | Run-rate studio loss ≤US$0.3M a year. Store sales on track for ≥US$1.5M a year (including non-incremental sales). | Contribution at maturity is +US$4k a year; custom charms alone lose US$318k (M) |
| 3 | T2 China Charm Bars | Custom-charm attach ≥4% of host-store transactions **and** a host-store basket uplift that covers the bar's loss of about US$12k a year. ≥5 transactions a day. | Break-even on the bar's own P&L is 11.5/day, against a plan of 8 at maturity (M); attach target from research (E) |
| 4 | Cannibalisation (E2, C1) | Full-price Jibbitz sell-through in pilot stores no more than 5 pts below control stores. E2 cannibalised value ≤50% of E2 gross. | The model already assumes 50% for E2. Across all initiatives, 2027 cannibalisation is 1.87 of 4.48 gross = 42% (M) |
| 5 | K1 drops | Full-price sell-through ≥80%. 4% of personalisers buy at least one drop. Annualised repeat ≥20%. | k1_st, k1_A and k1_repeat (M) |
| 6 | X1 kit | Return/breakage <2%. About 13k kits sold to existing customers in Q4. CAC ≤US$10 per new non-clog buyer. | Gate list and model units (M) |
| 7 | Money | 2027 net incremental revenue ≥US$2.1M (80% of 2.6). EBITDA contribution no worse than -US$2.0M. | (M); 80% floor is (E) |

**Before each high-wage T1 (Tokyo, Seoul, Singapore):** at the plan's 80 transactions a day, each company-operated studio loses about US$0.3M a year (Tokyo -313k, Seoul -281k, Singapore -300k). Break-even is 161–171 transactions a day, about twice Shanghai's mature rate (M). So:
- Do **not** sign a company-operated lease.
- Go ahead only with a partner-operated or landlord-funded model (Build-A-Bear pattern) or a T2-in-flagship.
- The **focused plan** in `Crocsultants_Financial_Model_focused.xlsx` (Shanghai is the only T1) improves NPV from -6.5 to -4.7 and cuts investment from 4.7 to 3.6 (M).
- Singapore T2 breaks even at 19 transactions a day on its own P&L (M), so place bars only where the host-store uplift is proven.

**If G1 is missed**
- **Amber (1–2 KPIs missed):** go to JP/KR/SG with E2, X1 and K1 only. These need no studio capex. Replace T1s with T2 bars inside existing flagships. Delay online custom by 2 quarters.
- **Red (Shanghai below 48 a day in Q4, or cannibalisation worse than −5 pts):** stop all new T1s and T2s. Use a partner-operated model on the Build-A-Bear pattern (36 countries) (S). Cap E2 to online bundles only, and fix the price/pack mix.
- The Bear case is NPV −12.5 (M). That is why the gate exists, and why only US$1.64M is invested before it (M).

### G2: end-2028 (JP/KR/SG to SEA + India platform). Sets the 2029 capex of US$0.87M (M).

| # | Gate KPI | Go threshold | Basis |
|---|---|---|---|
| 1 | Cumulative free cash flow | No worse than -US$6.8M (model: -6.75) | (M) |
| 2 | 2028 net incremental revenue | ≥US$12.0M (80% of 15.0) | (M); 80% floor is (E) |
| 3 | JP/KR/SG studios | Each one contribution-positive on a run-rate basis. Otherwise convert to T2-in-flagship or hand to a partner. | Unit economics (M) |
| 4 | Online custom | ≥0.25% of live-market customers order | c1_onl_A (M) |
| 5 | X1 | 0.6% new non-clog buyers per existing customer, about 117k (M). Breakage <2%. | x1_new (M) |
| 6 | Drops | Repeat ≥25%. No single IP above 15% of personalisation revenue. | k1_repeat (M); IP cap (E) |

**If G2 is missed:** stay in the 4 markets. Enter SEA4 and India only through the distributor partner kit and social commerce (E2, X1, K1), with no T2 capex. Hold the AI Studio rollout until online custom passes its threshold.

---

## 3. KPI tree

```
NORTH STAR: APAC official personalisation revenue
  FY2026 US$69.7M -> 2027 US$74.8M -> 2029 US$105.0M (1.51x)   (baseline Jibbitz 72.5 / 78.4 + personalisation incremental 2.3 / 26.6, M)
  └─ = N (eligible customers) x A (share buying official personalisation) x F (purchases/yr) x V (net US$/purchase)
      ├─ ENGAGEMENT  (A, F)  community votes, Creator Lab, AI Studio sessions, repeat
      ├─ COMMERCIAL  (N, A, V)  incremental revenue by initiative, new non-clog buyers, attach
      └─ OPERATIONAL (A, margin)  studio throughput, sell-through, breakage, cannibalisation, margin
```
For comparison, Crocs China grew +64% (2024) and +30% (2025) (S, team research).

| Group | KPI | Lever | 2027 target | 2029 target | Source |
|---|---|---|---|---|---|
| **North star** | APAC official personalisation revenue | all | US$74.8M | US$105.0M | (M) |
| | Personalisation incremental as % of APAC Jibbitz baseline | all | 3% | 34% | (M) |
| **Commercial** | E2 / X1 / K1 / C1 custom / T1 halo net incremental revenue | V×Q | 0.7 / 0.3 / 1.1 / 0.2 / 0.3 | 5.1 / 9.2 / 8.3 / 4.0 / 1.6 | (M) |
| | New non-clog buyers (X1) | **N** | 6k | 207k | (M) |
| | Customers in live markets | **N** | 8.3M (31.5% coverage) | 25.9M (82.5%) | (M) |
| | Share of live-market customers buying a bundle | **A** | 1.0% | 2.0% | (M) |
| | Share of personalisers buying ≥1 drop | **A** | 4% | 9% | (M) |
| | Online custom order rate | **A** | n/a (2028 launch) | 0.4% | (M) |
| | Net revenue per purchase (DTC): bundle / kit / drop / custom charm | **V** | US$20.2 / 16.7 / 13.9 / 6.7 | held flat | (M) |
| **Engagement** | 12-month repeat rate of drop buyers | **F** | 20% | 30% | (M) |
| | Drop purchases per drop buyer a year | **F** | 1.30 | 1.45 | (M) |
| | Creator Lab creators signed | **F, A** | 20 | 30 | (M) |
| | AI Charm Studio design sessions | **A** | ~0.1M | ~1.7M | (E, derived from M AI inference ÷ US$0.12/session) |
| | Fans voting in drops (Dongmen + TikTok) | **A, F** | 0.3M | 1.5M | (E), not modelled |
| **Operational** | T1 custom transactions a day | **A** | 48 (Shanghai, 60% maturity) | 80 per studio | (M) |
| | T2 custom transactions a day | **A** | 4.8 | 8 | (M) |
| | T3 transactions per event day / event days | **A** | 60 / 60 days | 60 / 350 days | (M) |
| | Drop full-price sell-through | margin | ≥80% | ≥80% | (M) |
| | X1 return/breakage rate | **F** | <2% | <2% | (M gate list) |
| | Cannibalised baseline Jibbitz (incl. E2 erosion) | net V | ≤1.9 (42% of gross) | ≤12.8 (31% of gross) | (M) |
| | EBITDA contribution margin | margin | -76% | 4% | (M) |
| | Total incremental charm units | Q | 1.4M | 11.0M | (M) |

---

## 4. Risks

### 4.1 Heatmap (likelihood × impact, 1–5)

| Impact ↓ / Likelihood → | 1 Rare | 2 Unlikely | 3 Possible | 4 Likely | 5 Almost certain |
|---|---|---|---|---|---|
| **5 Severe** | | R6 | | | |
| **4 Major** | | R5 | R7, R8 | **R1**, **R4** | |
| **3 Moderate** | | | R9 | R2 | **R3** |
| **2 Minor** | | | R10 | | |
| **1 Negligible** | | | | | |

Red (≥15): R1, R3, R4. Amber (9–12): R2, R6, R7, R8, R9. Green (≤8): R5, R10. All scores are Crocsultants judgement (E).

### 4.2 Register

| ID | Risk | L | I | Score | Mitigation | Owner | Early-warning KPI |
|---|---|---|---|---|---|---|---|
| R1 | **IP hype cliff.** Pop Mart's THE MONSTERS was about 38% of 2025 revenue, then Q3 2026 revenue fell 45–50% (S, team research). A licensed drop stream could fade the same way. | 4 | 4 | 16 | The 3-stream calendar keeps licensed IP to about 40% of drop revenue (M). Cap any single IP at 15% (E). LEGO stays as the evergreen anchor. Fans vote before we commit to a run. Minimum guarantees (US$0.25/0.5/0.75M a year for 1/2/3 active licences, M) are higher than the royalties earned, so sign only one new IP a year or push for lower guarantees. | Head of Licensing & Drops | Week-1 sell-through, share of revenue from the top IP, vote-to-buy conversion |
| R2 | **Bundle cannibalisation.** Value bundles replace full-price Jibbitz. | 4 | 3 | 12 | The model already assumes a quarter of bundle charms replace a full-price charm (about 50% of E2 gross) plus 1% price erosion. That leaves E2 roughly break-even (-0.4 contribution, M). Bundles use a separate, curated SKU range with no hero SKUs. Bundles are sold only on social/live channels. Run control stores. Pricing sits between knockoffs (S$1.40–2.70) and the official 5-pack (S$29.95) (S). | GM / Pricing | Full-price Jibbitz sell-through vs control (gate: no more than 5 pts below) |
| R3 | **Knockoffs copy custom and drop designs.** Shopee and TikTok Shop already sell S$1.40 alphabet charms (20k sold) (S). | 5 | 3 | 15 | Compete on speed and story: 10-minute print, official licensed elements, creator authenticity. Register designs. Run platform IP takedown programmes. Use quick drops so copies arrive after the hype. | Legal / E-commerce | Knockoff listings found per drop, price gap |
| R4 | **Studios do not pay back.** No company-operated T1 outside China, and no T2 on its own P&L, is profitable at plan throughput. Shanghai only breaks even (M). | 4 | 4 | 16 | Gate every T1 on Shanghai results (G1). Outside China, use only partner-operated, landlord-funded or T2-in-flagship formats. Treat T2 and T3 as a marketing budget, justified by host-store attach. Studio capex is US$2.76M of the 3-yr total (M). | Studio Ops Lead / Finance | Transactions a day vs break-even (Shanghai 79, T2 CN 11.5, T2 SG 19), month-6 run-rate |
| R5 | **Attachment standard fails or durability is poor.** Charms fall off or break, which is pain point #2. | 2 | 4 | 8 | US$0.2M engineering and durability programme before launch (M). Test each SKU (US$3.5k per SKU, M). Launch the kit in Q4 2027, after testing (M). | Product Engineering | Return/breakage <2%, 1-star reviews mentioning "fell off" |
| R6 | **Minors, data privacy and chance mechanics.** The AI Charm Studio collects prompts and quiz answers. Under-14 data needs parental consent in China (PIPL) and Korea (PIPA); Singapore PDPA has children's-data guidelines; Japan's APPI is tightening [verify]. China's Interim Measures for Generative AI Services (2023) need a filed model and labelled AI content. China's blind-box guideline (SAMR 2023) bans sales to under-8s and requires guardian consent and odds disclosure (S). Japan bans "complete gacha" (2012) (S). | 2 | 5 | 10 | Budgeted: US$0.2M compliance set-up plus US$0.1M a year (M). Zero-party prompts only. No face or body data stored. Parent-owned accounts for under-16s. Use a licensed domestic genAI model in China. Transparent (non-blind) series for minors. Published odds. No completion prizes in JP. Data stays in each market (China). | Legal / DPO | Consent-flow completion rate, regulator or platform notices, share of under-age sign-ups |
| R7 | **Creator IP, quality, and IP infringement in user designs.** Users upload logos or celebrity images. A Creator Lab design copies someone else. | 3 | 4 | 12 | Curated element library. AI and human moderation of prompts and uploads (budget 0.15/0.30/0.40, M). Indemnities in creator contracts. A 10% revenue share (S, Threadless benchmark) keeps the best creators. Two-step review before any drop. | Creator Lab Lead / Legal | Share of designs rejected by moderation, takedown requests, defect rate |
| R8 | **Multi-market execution.** 2028 opens 3 T1s, 11 T2 bars and 3 markets at once (M). | 3 | 4 | 12 | Use the Singapore SEA hub as an operations playbook. Standard studio kit. Scale the GM office from 5 to 14 FTE (M). Stagger launches (JP/KR/SG at 0.75 for E2 and X1, 0.5 for K1) (M). | GM Personalization APAC | Launch slippage (weeks), opening-month transactions vs plan |
| R9 | **Platform fee and algorithm dependence.** About 26% of GMV goes in social-commerce fees on the socially routed share (M). TikTok Shop SG fee is 3.27% plus about 15% creator commission (S). | 3 | 3 | 9 | Diversify across Douyin, XHS, TikTok Shop, Shopee Live and LINE. Move buyers into owned CRM (mini-program, app). Marketing and social-channel cost ±20% moves NPV from -8.1 to -4.9 (M). | E-commerce Lead | Cost of sale on social channels as % of GMV, organic reach per post |
| R10 | **FX.** USD reporting against CNY, JPY, KRW, SGD and INR. Model FX is the 18 Dec 2026 spot for wages and prices; research rent and fit-out are at planning FX (M). | 3 | 2 | 6 | Price locally in tiers. Natural hedge: costs are local too. Use the corporate treasury hedge. | Finance | Moves of ±10% against model FX |

**Which risks move the money most (NPV for ±20% on one input, Base -6.5, M):**
- Value per transaction: -10.7 to -2.3.
- Adoption: -8.1 to -4.9.
- Marketing and social-channel cost: -8.1 to -4.9.

The gate KPIs therefore track the V, A and channel-cost levers.

---

*Guardrails: public sources only. No Crocs competition material was used. Nothing has been committed or pushed.*
