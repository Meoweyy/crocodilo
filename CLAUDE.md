# Crocsultants: handover notes (read this first)

*Last updated 18 Dec 2026. Written for teammates, and for Claude if you open this repo in Claude Code. It explains what's in each folder, how the numbers were built, and the known flaws, so you can fix things without redoing the work.*

**Competition:** Crocs "The Next Expression 2027". As GM of Personalization APAC, grow the business 2027–29, engage the next generation and drive revenue. Deck ≤10 slides + 1-min video, **due 18 Dec 2026, 18:00 SGT**.

---

## Guardrails (don't break these)

1. **Never put Crocs-provided competition material into any AI tool.** That means anything in a `contents/` folder, or any "The Next Expression 2027" PDF/PPTX. The rules can disqualify us. Everything here is built from public sources.
2. **This repo is public.** Anyone can read it before submission. Consider making it private until 18:00.
3. **Cite every number.** Anything not directly sourced is labelled "Crocsultants estimate". Items marked **[verify]** stay off slides until someone checks them.

---

## Folder map

| Folder / file | What it is |
|---|---|
| `Crocs_Phase_1_Expanded_Research_and_Strategic_Diagnosis.docx` | Phase 1 diagnosis: target segments, root causes RC1–RC3, 2×2 benchmark, 2029 ambition *(local only, not yet pushed)* |
| `Crocs APAC Personalization Landscape and Opportunities.docx` | Research memo with numbered sources S1–S76 (URLs in §7) *(local only)* |
| `Direct Competitor Research + Pareto Diagram.md` | Qualitative notes on 14 footwear rivals *(local only)* |
| `Phase2_Solutions_18Dec/` | Checklist, competitor and white-space analysis, solution ranking |
| `Phase3_Deliver_18Dec/` | Financial model, roadmap, KPIs, risk heatmap, slides 7–9 |

---

## Where we are

**Strategy (locked):** "Crocs Beyond" (working title)
- **CREATE:** design-your-own Jibbitz, with an AI Charm Studio as the front door
- **CONNECT:** 3-stream drops plus community voting / Creator Lab
- **EXPAND:** universal attachment standard, with the durability fix folded in
- **Enablers:** build-your-own bundles (including a value tier) and tiered studios, gated on results

**Root causes it fixes:**
- **RC1:** limited creative autonomy
- **RC2:** uneven identity representation
- **RC3a:** cost-to-value vs knockoffs
- **RC3b:** attachment reliability

**Revenue tree:** N × A × F × V (customers × adoption × purchases a year × value per purchase).

**Parked or dropped:**
- Digital Passport / NFC / NFTs
- the 15% single-IP revenue cap
- unverified Pop Mart 2026 figures
- the old H1–H6 and P1–P7 hypotheses

**Done:**
- Phase 2: competitor analysis and white space, solution ranking
- Phase 3: financial model, roadmap, KPIs, risk heatmap, slides 7–9

**Not done:** see **Open issues** at the bottom.

---

## Phase 2: competitor analysis and white space

File: `Phase2_Solutions_18Dec/01_Competitor_and_WhiteSpace.md`

- Among footwear brands, Crocs sits in the leading group with Nike on our 2×2 (Crocs depth 75 / culture 88; Nike 75 / 81).
- The real competition for personalisation spend is **outside footwear**: Pop Mart, gashapon, Uniqlo UTme!, CASETiFY, Nike × BTS in-store studios, and S$1.40 knockoff charms.
- **White space:** nobody combines licensed IP, local creators, custom charms made in minutes, and one charm system that moves across shoe, sandal, bag and phone. Crocs has most of the pieces, but mostly in the US or the single Wuhan store.

### Known flaw: the 2×2 is weaker than the doc's headline says

**Is it worldwide or APAC?** APAC.
- The scores come from the team's R6 benchmark memo.
- Two of the eight criteria depend on geography: market accessibility (full marks only if the service runs in China, Japan *and* Singapore) and localisation (three or more APAC markets).
- The other six were judged on what's available in CN/JP/SG.
- Inconsistency to clean up: Korea counts in one criterion but isn't a target market.

**Why Crocs leads (partly built in):**
- **The axes measure only personalisation.** Crocs' whole model is a swap-in charm system, so it scores well almost by definition, while fixed-shoe brands score near zero.
- **Crocs got more research coverage** than any rival.
- **The lead over Nike isn't solid.** The sensitivity test supports a leading group, not a clear lead.
- **The scoring is ours alone.** One team scored it, the weights are equal and weren't derived from consumers, and two memos disagree on some facts (e.g. Singlish charms).

**Making it CEO-defensible:**
1. Show the method under the chart: "8 criteria, scored 0–4 on public evidence in CN/JP/SG; Crocsultants assessment".
2. Show bands or positions, not 75 vs 81, and treat Crocs + Nike as one leading group.
3. Use it as the setup, not the punchline. Crocs wins among shoe brands, but the spend goes to Pop Mart, UTme!, CASETiFY and knockoffs.
4. Have two people rescore Crocs and Nike independently and compare (about 15 min).
5. Lead with our own data where we can: the Book.xlsx price scan (official S$4.99 vs knockoffs S$1.40–2.70).

**Fix not yet applied:** change the doc's headline from "Crocs already leads" to "in the leading group with Nike", and add the method note.

---

## Phase 2: solution ranking

Files: `Phase2_Solutions_18Dec/02_Solution_Ranking.md` (+ `solution_scores.csv`)

**Weights:** desirability 25%, revenue 25%, strategic fit 20%, feasibility 15%, APAC scalability 15%.

**Top 5:**

| Rank | Idea | Score |
|---|---|---|
| 1 | Build-your-own bundles | 86 |
| 2 | Attachment standard | 85 |
| 3 | 3-stream drops | 80 |
| 4= | Design-your-own | 76 |
| 4= | Voting / Creator Lab | 76 |

**Robustness:** with equal weights the top 5 don't change.

**Low scorers:**
- **AI Style Match (61):** weak as a pure recommender. Reposition it as an AI Charm Studio that *creates* designs (the Swatch AI-DADA model).
- **Crocs Certified (56):** park it.
- **Swap events (52):** a pop-up tactic, not a solution.
- **Passport (43):** parked.

**Caveats:**
- The scores are team judgement, so sanity-check them before locking.
- The August Hair Salon example still needs a source.
- Pandora is a *warning* case (China revenue −16% in 2025), not the success story it's used as in the groupmate's PDF.

---

## Phase 3: financial model (`Phase3_Deliver_18Dec/`)

The model costs and sizes the top 4:
- bundles
- attachment standard
- drops + voting
- design-your-own, including the studios and AI Charm Studio that deliver it

### Base case (US$M, APAC, on top of the 2026 baseline)

| | 2027 | 2028 | 2029 | 3-yr |
|---|---|---|---|---|
| Net new revenue | 2.6 | 15.0 | 28.2 | **45.8** |
| EBITDA | −2.0 | −1.0 | +1.2 | −1.8 |

- **Investment:** US$4.7M (capex 4.2 + one-offs 0.5).
- **NPV:** −US$6.5M after tax and working capital. Payback is after 2029, and only the Bull case breaks even (NPV +0.06).
- **Personalisation revenue:** 1.51× (US$69.7M → US$105M), +34% on the APAC Jibbitz baseline by 2029.
- **Biggest lever:** value per purchase. ±20% moves NPV to between −10.7 and −2.3.

### By initiative (3-year contribution)

| Initiative | US$M | Why |
|---|---|---|
| Attachment standard | **+4.8** | Value engine: adds non-clog buyers |
| Drops + voting | **+1.1** | Value engine |
| Bundles | −0.4 | About half of bundle sales replace full-price charms |
| Design-your-own + studios | −1.9 | Only Shanghai breaks even (~80 transactions/day). Tokyo/Seoul/Singapore studios lose ~US$300k a year each on rent and wages |
| Shared costs | −5.4 | APAC team, platform, legal, compliance |

### Why the result flipped from positive to negative

The first draft showed NPV +11.7. Two reviewer agents then found:
- **Missing costs:** platform fees, returns, the store space charm bars take up, tax and inventory.
- **Bundle cannibalisation was understated.** It was 25% of sales *value*, when the research basis is 25% of *units*. Valued properly at full-price charms, it's about 50% of bundle value.

We checked the largest cost lines by hand and they're applied correctly. For example, platform fees are only charged on the share of sales that goes through social platforms. **So the negative result is real, not over-costing.**

### Files

| File | What it is |
|---|---|
| `Crocsultants_Financial_Model.xlsx` | 8 sheets (Cover, Assumptions, Rollout, Revenue, Costs, PnL_Cash, Unit_Economics, Sensitivity); live formulas; Bear/Base/Bull switch on Cover |
| `Crocsultants_Financial_Model_focused.xlsx` | Variant with Shanghai as the only flagship: NPV −4.7, investment 3.63 |
| `build_model.py` | Generates both workbooks. Rerun with `py -3.14 build_model.py` (needs openpyxl; py -3.14 has it). It recalculates in Excel via PowerShell COM and checks for error cells |
| `assumptions.csv` | Full assumption register: value, range, source URL, confidence |
| `01_Financial_Model_Summary.md` | Slide-ready numbers and top assumptions with sources |
| `02_Roadmap_KPIs_Risks.md` | 2027–29 roadmap, gates G1/G2, KPI tree with targets, 5×5 risk heatmap and register |
| `Deliver_Slides_7-9.pptx` | Slides 7 (business case), 8 (roadmap + gates), 9 (KPIs + risks) in the Phase 1 deck style |
| `make_slides.py` + `deck_template.pptx` | Regenerate the slides with `py -3.14 make_slides.py`. The template is the Phase 1 theme with no slides in it |

### Still estimates (flagged in the files)

- **APAC baseline:** Crocs hasn't reported APAC separately since FY2022, so we use ~49% of International.
- **US$25.4 average price per pair:** derived, not found in the 10-K [verify].
- **FX rates:** taken on mixed dates (wages and prices at spot; rent and fit-out at planning rates).
- **Pop Mart's 55.7% repurchase rate:** [verify]. Used only as a ceiling.
- **Market revenue weights:** CN 42%, KR 18%, JP 12%… (low confidence).
- **Fit-out costs:** derived from office cost guides ×1.3–1.4.

### Review fixes that were skipped

- Re-verifying all FX from one source and date.
- Shrinking charm bars to a 3–4 sqm counter module.
- Sourcing store-manager salaries.

---

## Open issues and how to fix them (priority order)

1. **Decide how to present the negative NPV.** Two options:
   - **A. Present as-is, as a gated investment.** EBITDA turns positive in 2029, attachment standard + drops carry the value, and studios are a brand cost that scales only if gates are met. Judges usually respect this, but a negative NPV is hard to defend in 10 slides. Slides 7–9 currently follow this option. Slide 7's "Honest read" box states the NPV; delete it if the team prefers not to show it.
   - **B. Reshape the plan and re-run it (recommended, ~30–40 min with Claude).** In `build_model.py`, add a new plan (like the existing `--plan=focused` switch) that:
     - leads with the attachment standard and drops (they can launch earlier and wider through existing stores and platforms, e.g. JP/KR/SG for the 2027 25th anniversary)
     - uses a shallower bundle discount, *with* the adoption drop that implies (use the −1.5 elasticity input; don't just change the price)
     - runs design-your-own through charm bars, pop-ups and online only, with Shanghai as the single flagship
     - adds the footwear halo from new personalisers as a **separately labelled upside, not in Base**. Crocs says personalisers have higher lifetime value (2× in a 2021 statement), and the model currently excludes it.

     Rules: log every changed assumption with a source or reason, keep Bear/Bull, and if the result is still negative, report it honestly rather than forcing it. Then rerun `build_model.py`, update `01_…md`, `02_…md` and the slides (`make_slides.py`).
2. **Fix the 2×2 headline** in `Phase2_Solutions_18Dec/01_Competitor_and_WhiteSpace.md` (see the Phase 2 competitor section above).
3. **Clear the [verify] items** before they go on slides: ASP, Pop Mart 55.7%, the children's-data rules (PIPL/PIPA/PDPA/APPI), August Hair Salon, and APAC availability of the bag-charm base and clip-on Jibbitz.
4. **Push the three research files** (Phase 1 docx, Landscape docx, competitor md). The docs cite them, but they're only on Ethan's laptop.
5. **Check the competition rules:** the groupmate's solutions table has a column headed "Concrete Solution from **PDF**". Confirm that PDF wasn't the Crocs competition pack.
6. **Video (1 min) and submission:** team name on slide 1, ≤10 slides, ZIP named with the team name.
