# Solution ranking: weighted evaluation matrix (Phase 2.4)

*Crocsultants · 18 Dec 2026 · scores are our team judgement (1 = very weak, 5 = very strong), backed by the evidence in `01_Competitor_and_WhiteSpace.md` and the Phase 1 diagnosis. Raw numbers are in `solution_scores.csv`.*

**Weights:** Consumer desirability 25% · Revenue potential (within 3 years) 25% · Strategic fit (root causes + Crocs strengths) 20% · Feasibility 15% · APAC scalability 15%
**Score** = weighted average ÷ 5 × 100

## Result

| Rank | ID | Pillar | Idea | Desir. | Rev. | Fit | Feas. | Scale | **Weighted** | Equal-weight (rank) |
|---|---|---|---|---|---|---|---|---|---|---|
| 1 | E2 | ENABLER | Build-your-own starter bundles at fixed price tiers + creator looks | 4 | 4 | 4 | 5 | 5 | **86** | 88 (#1) |
| 2 | X1 | EXPAND | Universal interchangeable attachment standard (shoe/sandal/bag/phone) | 4 | 5 | 4 | 3 | 5 | **85** | 84 (#2) |
| 3 | K1 | CONNECT | 3-stream drop calendar (fandom / personal identity / community & locality) | 4 | 4 | 4 | 4 | 4 | **80** | 80 (#3) |
| 4 | C1 | CREATE | Design-your-own Jibbitz (single-unit print bar + element library; online version) | 4 | 3 | 5 | 3 | 4 | **76** | 76 (#4) |
| 5 | K2 | CONNECT | Community voting + creator submissions (Creator Lab) | 4 | 3 | 5 | 3 | 4 | **76** | 76 (#5) |
| 6 | E3 | ENABLER | Entry-price value tier vs knockoffs | 4 | 3 | 3 | 4 | 4 | **71** | 72 (#6) |
| 7 | N1 | NEW | Jibbitz capsule machines, JP/SG (licensed IP, published odds) | 4 | 3 | 3 | 4 | 3 | **68** | 68 (#7) |
| 8 | E1 | ENABLER | Tiered studios (T1 flagship / T2 charm bar / T3 pop-up) | 4 | 3 | 4 | 2 | 3 | **66** | 64 (#10) |
| 9 | C3 | CREATE | Shoelry composition kit (ribbons, chains, pearls, tattoos) | 3 | 3 | 2 | 5 | 4 | **65** | 68 (#8) |
| 10 | X2 | EXPAND | Attachment durability upgrade | 3 | 2 | 4 | 3 | 5 | **65** | 68 (#9) |
| 11 | C2 | CREATE | AI Style Match (quiz/photo → charm combo suggestions) | 3 | 2 | 3 | 4 | 4 | **61** | 64 (#11) |
| 12 | N2 | NEW | "Crocs Certified" compatible-maker licensing (Apple MFi model) | 2 | 3 | 4 | 2 | 3 | **56** | 56 (#12) |
| 13 | E4 | ENABLER | Charm swap events at pop-ups | 3 | 1 | 2 | 5 | 3 | **52** | 56 (#13) |
| 14 | P1 | PARKED | Digital Collection Passport (NFC/QR), for reference | 2 | 2 | 2 | 2 | 3 | **43** | 44 (#14) |

**Robustness:** with equal weights (20% each), **the top 5 don't change**. Only ranks 8–11 shuffle. The weights are provisional, but the shortlist doesn't depend on them.

## What the ranking says

**Shortlist (the strategy):**

| Role | Idea | Fixes | Lever |
|---|---|---|---|
| **EXPAND** pillar | X1 Universal attachment standard, **with X2 durability folded in** | RC3b | N, F |
| **CONNECT** pillar | K1 3-stream drops **+ K2 community voting / Creator Lab** (K2 decides what K1 releases) | RC2 | F, A, V |
| **CREATE** pillar | C1 Design-your-own Jibbitz, **with an AI front door** (see C2 below) | RC1 | A, V |
| Enabler #1 | E2 Build-your-own bundles, **absorbing E3 value tier** as the entry price point | RC3a | A, Q |
| Enabler #2 | E1 Tiered studios, the channel for C1. **Gate T1 flagships on Wuhan KPIs**; lead with T2/T3 | channel | A |

Coverage: RC1 ✓ · RC2 ✓ · RC3a ✓ · RC3b ✓ · N ✓ · A ✓ · F ✓ · V/Q ✓

**Keep as optional or test:**
- **N1 capsule machines**: quick JP/SG test in 2027 (fits the "Community & locality" stream; low capex).
- **C3 Shoelry kit**: already exists, so fold it in as components inside E2 bundles rather than pitching it as new.

**Drop or park:**
- **C2 AI Style Match (61):** weak as a pure recommender. Evidence says AI tools that judge fit rank last of six sizing methods (US) [S20], and the winning model is AI *creation* (Swatch AI-DADA [S43]). **Fix:** reposition it as an AI Charm Studio inside C1 (prompt or personality quiz → charm design → print at the bar or ship). Keep the August Hair Salon example only if a source is found.
- **N2 Crocs Certified (56):** interesting but legally unverified. Mention as a 2028+ option at most.
- **E4 swap events (52):** a community tactic for T3 pop-ups, not a solution.
- **P1 Digital Passport (43):** parked; confirms the earlier decision.

## Score rationale (one line each)

- **E2 Bundles:** affordability is the #1 pain point in both follow-up studies; it's a pricing/merch change, so it's very feasible and works in every channel. Risk: cannibalising full-price charms. Use price-tier guardrails.
- **X1 Attachment standard:** the biggest revenue lever because it **adds non-clog buyers (N)**. Pop Mart bag plush +560.6% and Coach charms show carry-everywhere demand; dress codes in JP/KR/SG limit clogs. Feasibility 3 because engineering and durability are unproven.
- **K1 3-stream drops:** fandom/guzi/oshikatsu demand is strong, and elevated + licensed lines already lead Jibbitz growth [S3]. It extends what Crocs does (LEGO, Yu-Gi-Oh!, RIIZE), so fit is 4, not 5.
- **C1 Design-your-own:** the most direct fix for RC1 (co-creation 2/4 → 4/4); UTme! and CASETiFY prove the model. Revenue 3 because studio throughput caps volume until the online version scales. Some consumers prefer curated options (42%, UK), so lead with an element library, not a blank canvas.
- **K2 Voting / Creator Lab:** the most differentiated idea (BT21, Croctober, 洞门 design challenges). Revenue is indirect (better drop hit-rate, creator GMV); feasibility depends on creator contracts and 2–4 week supply.
- **E3 Value tier:** our scan shows official S$4.99 vs S$1.40–2.70 knockoffs, but cutting price risks margin and brand. Merge into E2.
- **N1 Capsule machines:** Japan's ≈¥196bn gashapon market; low capex. Regulation of chance sales to minors (China, Japan) limits scale.
- **E1 Tiered studios:** strong experience appeal, but no Wuhan results are disclosed and capex is high (feasibility 2). It's a channel, not a pillar.
- **C3 Shoelry kit / X2 Durability:** both already exist or only protect existing revenue. They're useful inside other ideas, not as standalone solutions.

## Next (checklist §2.5 →)
1. Team sanity-checks scores (10 min). Change a score only with a reason, then re-run the CSV totals.
2. Lock the architecture graphic: CREATE (C1 + AI) · CONNECT (K1 + K2) · EXPAND (X1 + X2) · enablers band (E2, E1).
3. Use this shortlist as the line items for the revenue model (§3.1) and costing (§3.2).
