"""
Crocsultants - Phase 3 "Deliver" financial model builder (Crocs Beyond, APAC Personalisation 2027-2029)

Run:  py -3.14 build_model.py            (builds xlsx, recalculates in Excel via COM, verifies)
      py -3.14 build_model.py --no-excel (build only, no recalculation)

Design:
  * Every calculation in the workbook is a LIVE Excel formula that points at input cells.
  * Inputs = blue font. Formulas = black font.
  * Scenario selector (Cover!C6) and the sensitivity case cell (Sensitivity!C4) drive multipliers
    that sit on the Assumptions sheet. The sensitivity grid is an Excel What-If Data Table that this
    script inserts through Excel COM, so it is live too (it recalculates when inputs change).
  * Public sources only. Anything not directly sourced is tagged "Crocsultants estimate".
"""
import csv
import os
import subprocess
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
PLAN = next((a.split("=", 1)[1] for a in sys.argv if a.startswith("--plan=")), "full")   # full | focused
OUTDIR = next((a.split("=", 1)[1] for a in sys.argv if a.startswith("--outdir=")), HERE)
XLSX = os.path.join(OUTDIR, "Crocsultants_Financial_Model.xlsx" if PLAN == "full" else f"Crocsultants_Financial_Model_{PLAN}.xlsx")
CSV = os.path.join(OUTDIR, "assumptions.csv" if PLAN == "full" else f"assumptions_{PLAN}.csv")

YEARS = [2027, 2028, 2029]
YC = ["E", "F", "G"]          # year columns on every calc sheet
TOT = "H"                      # 3-yr total column
MKTS = ["CN", "JP", "KR", "SG", "SEA4", "IN", "AUNZ"]
MKT_NAMES = {"CN": "China (Mainland)", "JP": "Japan", "KR": "Korea", "SG": "Singapore (SEA hub)",
             "SEA4": "MY / TH / ID / PH", "IN": "India", "AUNZ": "AU / NZ & other (not in roadmap)"}

EST = "Crocsultants estimate"
# ---------------------------------------------------------------- sources
U_FY25 = "https://investors.crocs.com/news-and-events/press-releases/press-release-details/2026/Crocs-Inc--Reports-Fourth-Quarter-and-Full-Year-2025-Results-Issues-First-Quarter-and-Full-Year-2026-Outlook/"
U_10K = "https://www.sec.gov/Archives/edgar/data/1334036/000133403626000006/crox-20251231.htm"
U_FY22 = "https://www.sec.gov/Archives/edgar/data/1334036/000133403623000012/crox123122earningsreleasea.htm"
U_FOOL = "https://www.fool.com/earnings/call-transcripts/2026/02/12/crocs-crox-q4-2025-earnings-call-transcript/"
U_MR = "https://www.modernretail.co/marketing/shoe-tattoos-and-ballet-ribbons-why-crocs-is-embracing-more-elevated-accessories/"
U_Q3 = "https://seekingalpha.com/pr/20705150"
U_YAHOO = "https://sg.finance.yahoo.com/markets/currencies/"
U_WACC = "https://valueinvesting.io/CROX/valuation/wacc"
U_CW = "https://digital.cushmanwakefield.com/mainstreets-11-2025-global-central-en-content-retail/11/"
U_JLL = "https://research.jllapsites.com/appd-market-report/q4-2025-retail-shanghai/"
U_KF = "https://www.edgeprop.sg/property-news/singapore-tops-asia-pacific-office-fit-out-costs-amid-rising-workplace-investment"
U_MUM = "https://www.freepressjournal.in/mumbai/mumbai-emerges-as-premium-retail-hub-mall-rents-touch-777-per-sq-ft-amid-1520-annual-growth"
U_MIMAKI = "https://www.mimakiusa.com/?p=1790"
U_EUFY = "https://www.eufymake.com/eufymake-uv-printer-e1"
U_XTOOL = "https://www.xtool.com/collections/machines-for-comments/products/xtool-f1-ultra-20w-fiber-diode-dual-laser-engraver"
U_SHW = "https://www.china-briefing.com/news/shanghai-minimum-wage-2025-update/"
U_TKW = "https://www.city.inagi.tokyo.jp/en/sangyo/sanngyou/1005428/1005434.html"
U_KRW = "https://news.bloomberglaw.com/daily-tax-report/south-korea-gazettes-notice-setting-hourly-minimum-wage-rate-for-2026"
U_SGW = "https://www.mom.gov.sg/employment-practices/progressive-wage-model/retail-sector"
U_MALL = "https://marketingagency.sg/mall-advertising-singapore/"
U_CSG = "https://www.crocs.com.sg/c/jibbitz"
U_CJP = "https://www.crocs.co.jp/c/jibbitz"
U_CUS = "https://www.crocs.com/p/crafted-bead-phone-chain-mlt/212763.html"
U_ALI = "https://www.alibaba.com/price-comparison/custom-croc-jibbitz-maker"
U_GS = "https://www.globalsources.com/category/shoe-charms-for-sale-price_25912/"
U_LIC = "https://www.thelicensingletter.com/average-industry-wide-royalty-rate-up-0-7-percentage-points-to-reach-8-87-in-2019/"
U_THR = "https://support.threadless.com/article/171-how-do-artist-earnings-work"
U_XOM = "https://www.xometry.com/resources/injection-molding/injection-molding-cost/"
U_CUST = "https://crocs.com/custom-crocs.html"
U_POP = "https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0325/2026032500285.pdf"
U_DKOL = "https://yivadigital-nyke2ygc.manus.space/insights/douyin-advertising-brand-guide"
U_CPM = "https://marketingtochina.com/douyin-advertising-strategies-for-foreign-brands/"
U_TTS = "https://www.influencers-time.com/tiktok-shop-singapore-fees-reset-your-affiliate-commission-c/"
U_TTSC = "https://starngage.pro/blog/how-creators-make-money-on-tiktok-shop-in-singapore-complete-guide"
U_SGKOL = "https://marketingagency.sg/influencer-pricing-rate-card-singapore/"
U_OAI = "https://developers.openai.com/api/docs/models/gpt-image-1"
U_WX = "https://ecommercechinaagency.com/wechat-mini-program-ecommerce-in-2026/"
U_BAB = "https://ir.buildabear.com/news-releases/news-release-details/build-bear-workshop-reports-fourth-and-record-fiscal-2025"
U_PYM = "https://pymnts.com/?p=1154806"
U_GLO = "https://www.glossy.co/fashion/fashion-briefing-sneaker-brands-are-slowing-their-drops-to-combat-sneaker-fatigue/"
U_SMU = "https://www.smu.edu.sg/node/6441"

# ---------------------------------------------------------------- styles
BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14, color="1F4E78")
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
SEC_FILL = PatternFill("solid", fgColor="FCE4D6")
KEY_FILL = PatternFill("solid", fgColor="E2EFDA")
INP_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="999999")
WRAP = Alignment(wrap_text=True, vertical="top")

# ================================================================= ASSUMPTIONS
# (id, parameter, base, low, high, unit, driver_type, basis, source, url, confidence, used_in, note)
SCALARS = [
    # --- baseline
    ("intl_rev", "Crocs Brand International revenue FY2025", 1616.2, 1616.2, 1616.2, "US$ M", "-", "Sourced",
     "Crocs Q4/FY2025 results press release (12 Feb 2026)", U_FY25, "High", "Revenue baseline",
     "+11.9% YoY. Crocs reports International, not APAC."),
    ("apac_share", "APAC share of Crocs Brand International FY2025", 0.49, 0.45, 0.55, "%", "B", EST,
     "Anchor: FY2022 APAC 473.9 / (APAC+EMEALA 1,014.4) = 46.7% (last disclosed segment)", U_FY22, "Medium", "Revenue baseline",
     "46.7% FY2022 anchor + faster China growth (+64% 2024, +30% 2025). Team's 50-55% only as upside."),
    ("jib_share", "Jibbitz share of Crocs Brand revenue", 0.08, 0.07, 0.09, "%", "-", "Sourced",
     "Crocs Q4 2025 earnings call (CEO: Jibbitz 'represented 8% of sales')", U_FOOL, "High", "Revenue baseline",
     "Jibbitz >US$270M in 2024 (Modern Retail, Oct 2026). Regional Jibbitz not disclosed -> APAC Jibbitz is an estimate."),
    ("g_2026", "APAC base revenue growth 2026", 0.10, 0.078, 0.118, "% YoY", "-", "Sourced",
     "Crocs Q2/Q3 2026 results; ~10% International growth guidance", U_Q3, "Medium", "Revenue baseline",
     "Q2 2026 Intl +7.8%, Q3 2026 Intl +11.8%."),
    ("g_base", "APAC base revenue growth 2027-2029 (no initiatives)", 0.09, 0.08, 0.10, "% YoY", "-", EST,
     "Extrapolated from 2025-26 International growth", U_FY25, "Medium", "Revenue baseline",
     "Baseline growth is NOT counted as our impact."),
    ("g_jib", "APAC baseline Jibbitz growth 2027-2029 (no initiatives)", 0.04, 0.03, 0.05, "% YoY", "-", EST,
     "Global Jibbitz roughly flat: >US$270M FY2024 (Modern Retail) vs ~US$266M FY2025 (8% x Crocs Brand US$3,326M, derived); China growth adds a little", U_MR, "Low", "Revenue baseline",
     "Deliberately below footwear growth (9%) so the baseline does not flatter the category."),
    ("asp", "Crocs Brand average footwear selling price FY2025", 25.4, 24.0, 27.0, "US$ per pair", "-", EST,
     "Derived from Crocs FY2025 10-K revenue and unit volumes [verify exact ASP disclosure]", U_10K, "Medium", "Revenue: customers (N)",
     "Blended wholesale+DTC net price, not retail; used only to convert revenue into pairs."),
    ("pairs_per_cust", "Pairs bought per active customer per year", 1.3, 1.1, 1.6, "pairs/customer", "-", EST,
     "Crocsultants estimate", "", "Low", "Revenue: customers (N)",
     "Converts pairs into active customers (household = 1 customer; parents counted once)."),
    ("attach", "Share of active customers who personalise (buy Jibbitz)", 0.30, 0.20, 0.40, "%", "-", EST,
     "Derived: Jibbitz 8% of revenue, ~US$15 charm basket vs ~US$50 footwear basket", U_FOOL, "Low", "Revenue: K1 (N)",
     "Crocs does not disclose attach rate."),
    ("crocs_gm", "Crocs Brand gross margin FY2025", 0.613, 0.60, 0.62, "%", "-", "Sourced",
     "Crocs FY2025 Form 10-K, Crocs Brand segment", U_10K, "High", "Costs: T1 core-store sales GM",
     "Down 30bp on tariffs."),
    ("jib_gm", "Gross margin on full-price Jibbitz (lost when cannibalised)", 0.75, 0.70, 0.88, "%", "-", EST,
     "Derived: landed COGS US$0.3-1.0 vs realised net US$3.2-5.5 per charm", U_ALI, "Low", "Costs: lost GP on cannibalisation",
     "Not disclosed by Crocs. Base 75% per research (range 70-88%)."),
    ("seg_margin", "Crocs Brand segment operating margin FY2025 (benchmark)", 0.334, 0.32, 0.35, "%", "-", "Sourced (derived)",
     "FY2025 10-K: Crocs Brand income from operations 1,111.7 / revenue 3,325.8", U_10K, "High", "P&L benchmark",
     "Business-as-usual contribution benchmark."),
    ("net_real", "Net revenue realisation vs list price (VAT/GST, promos)", 0.88, 0.82, 0.92, "x list price", "-", EST,
     "VAT/GST 9-13% (SG 9%, CN 13%) plus promotions; list prices from crocs.com.sg/.co.jp", U_CSG, "Medium", "Revenue: V for all initiatives",
     "Applied to every SGD/USD list price."),
    ("overlap", "Cross-initiative overlap haircut (same buyer counted by 2 initiatives)", 0.05, 0.0, 0.10, "%", "-", EST,
     "Crocsultants estimate", "", "Low", "Revenue: all initiatives",
     "Prevents double counting across bundle / kit / drop / custom charm purchases."),
    ("fx_sgd", "FX SGD per USD (18 Dec 2026)", 1.30, 1.28, 1.32, "SGD/USD", "-", "Sourced", "Yahoo Finance SG currencies (accessed 18 Dec 2026)", U_YAHOO, "High", "Prices, wages", ""),
    ("fx_cny", "FX CNY per USD (18 Dec 2026)", 6.71, 6.60, 7.00, "CNY/USD", "-", "Sourced", "Yahoo Finance SG currencies (accessed 18 Dec 2026)", U_YAHOO, "High", "Wages, KOL, CPM", ""),
    ("fx_jpy", "FX JPY per USD (18 Dec 2026)", 161.3, 155, 165, "JPY/USD", "-", "Sourced", "Yahoo Finance SG currencies (accessed 18 Dec 2026)", U_YAHOO, "High", "Wages", ""),
    ("fx_krw", "FX KRW per USD (18 Dec 2026)", 1342, 1340, 1495, "KRW/USD", "-", "Sourced", "Yahoo Finance SG currencies (accessed 18 Dec 2026)", U_YAHOO, "Medium", "Wages", "Volatile: earlier snapshot ~1,494."),
    ("fx_inr", "FX INR per USD (18 Dec 2026)", 92.3, 92.0, 95.5, "INR/USD", "-", "Sourced", "Yahoo Finance SG currencies (accessed 18 Dec 2026)", U_YAHOO, "Medium", "Wages", ""),
    ("wacc", "Crocs WACC", 0.085, 0.074, 0.099, "%", "-", "Sourced", "valueinvesting.io CROX WACC (8.5%, range 7.1-9.9%)", U_WACC, "Medium", "NPV", "Third-party, undated."),
    ("hurdle_prem", "Project / emerging-market risk premium over WACC", 0.025, 0.02, 0.03, "%", "-", EST, "Crocsultants estimate", "", "Medium", "NPV hurdle", "Hurdle = WACC + premium = 11%."),
    # --- E2 bundles
    ("e2_price_sgd", "E2 build-your-own 10-charm bundle list price", 29.90, 24.90, 39.90, "SGD per bundle", "V", EST,
     "Positioned between knockoffs (S$1.40-2.70/charm) and official 5-pack S$29.95 / 10 singles S$69.50-89.50", U_CSG, "Medium", "Revenue E2 (V)",
     "~S$3.0/charm. Converted with FX SGD and net realisation."),
    ("e2_charms", "Charms per E2 bundle", 10, 5, 10, "charms", "-", EST, "Crocsultants estimate", "", "Medium", "Costs E2", ""),
    ("e2_F", "E2 bundles bought per bundle buyer per year (F)", 1.2, 1.0, 1.5, "bundles/buyer/yr", "-", EST, "Crocsultants estimate", "", "Low", "Revenue E2 (F)", ""),
    ("e2_cannib", "E2 unit cannibalisation: share of bundle charms that displace a full-price charm", 0.25, 0.20, 0.35, "% of bundle charms", "-", EST,
     "Research estimate 20-30% of bundle units", "", "Low", "Revenue E2 / lost GP",
     "Valued at the FULL-PRICE charm net price (not the bundle price): ~50% of E2 gross sales. Key risk KPI: full-price Jibbitz sell-through."),
    ("fullprice_sgd", "Full-price official charm list price per charm (5-pack S$29.95 / 5)", 5.99, 5.99, 8.95, "SGD per charm", "-", "Sourced",
     "crocs.com.sg official Jibbitz 5-pack S$29.95; singles S$6.95-8.95", U_CSG, "High", "Revenue E2 cannibalisation", "High case = single-charm price."),
    ("e2_erosion", "Price/mix erosion on baseline Jibbitz in E2-live markets (price anchoring)", 0.01, 0.0, 0.02, "% of baseline Jibbitz", "-", EST,
     "Crocsultants estimate", "", "Low", "Revenue E2", "Lost at 100% margin (pure price effect)."),
    ("e2_social", "Share of E2 sales via social/live commerce (TikTok Shop, Douyin, Shopee Live)", 0.50, 0.30, 0.60, "%", "-", EST,
     "e-Conomy SEA 2025: video commerce ~25% of SEA e-commerce GMV; bundles are social-native", "https://blog.google/around-the-globe/google-asia/sea-economy-2025/", "Medium", "Costs: channel", ""),
    ("charm_cogs", "Landed COGS per standard charm (incl. packaging, QC, freight)", 0.50, 0.30, 1.00, "US$ per charm", "-", EST,
     "Alibaba custom PVC charm tiers US$0.08-0.26 ex-factory, roughly doubled", U_ALI, "Low", "Costs E2, X1", ""),
    # --- X1 attachment standard
    ("x1_price", "X1 carrier + 3-charm starter kit list price", 19.0, 15.0, 25.0, "US$ per kit", "V", EST,
     "Carrier at JP/US bag-charm price (US$6.6-14.99) + 3 charms at bundle rates", U_CUS, "Medium", "Revenue X1 (V)", "~S$24.90 / JPY 2,800 / KRW 27,000."),
    ("x1_carrier_cogs", "X1 carrier/adapter landed COGS incl. lanyard, clasp, retail packaging", 1.20, 1.00, 1.50, "US$ per carrier", "-", EST, "Derived from PVC charm costs + engineering resin + lanyard/clasp + packaging", U_ALI, "Low", "Costs X1", ""),
    ("x1_cac", "X1 acquisition cost per NEW non-clog buyer", 10.0, 8.0, 15.0, "US$ per new buyer", "-", EST, "Crocsultants estimate (paid social to non-clog audiences)", "", "Low", "Costs: marketing", ""),
    ("x1_charms_kit", "Charms per X1 starter kit", 3, 3, 3, "charms", "-", EST, "Strategy design", "", "High", "Costs X1", ""),
    ("x1_F_exist", "X1 kits per existing-customer buyer per year (F)", 1.0, 1.0, 1.3, "kits/buyer/yr", "-", EST, "Crocsultants estimate", "", "Low", "Revenue X1", ""),
    ("x1_F_new", "X1 purchases per NEW non-clog buyer per year (kit + add-ons) (F)", 1.3, 1.0, 1.6, "kits/buyer/yr", "-", EST, "Crocsultants estimate", "", "Low", "Revenue X1", ""),
    ("x1_cannib", "X1 cannibalisation of existing bag/sandal charm sales (existing-customer stream only)", 0.15, 0.10, 0.25, "%", "-", EST,
     "Crocs already sells bag charm bases, clip-on Jibbitz, sandal charms", U_CUS, "Low", "Revenue X1", "New non-clog buyers carry no cannibalisation."),
    ("x1_social", "Share of X1 sales via social/live commerce", 0.30, 0.20, 0.50, "%", "-", EST, "Crocsultants estimate", "", "Low", "Costs: channel", ""),
    ("x1_programme", "X1 engineering, durability & safety testing programme (one-off 2027)", 200000, 100000, 350000, "US$", "-", EST,
     "Pull-force/cycle/small-parts testing; EN 71 complex toy EUR 2-5k reference", "", "Low", "Costs X1 (one-off opex)", "Counted as investment in ROI."),
    ("x1_sku_cost", "Regulatory / durability test cost per new X1 SKU", 3500, 2000, 5000, "US$ per SKU", "-", EST, "Crocsultants estimate", "", "Low", "Costs X1", ""),
    # --- K1/K2 drops
    ("k1_price", "K1 drop charm full list price (blended elevated/licensed/creator)", 6.3, 5.1, 6.9, "US$ per charm", "V", "Sourced (blended)",
     "crocs.com.sg singles S$8.95 (~US$6.9); crocs.co.jp JPY 770 (~US$5.1); KR KRW 7,000", U_CSG, "High", "Revenue K1 (V)", "Blend weighted to CN/KR/JP."),
    ("k1_charms", "Charms per drop purchase", 2.5, 1.5, 3.5, "charms/purchase", "-", EST, "Crocsultants estimate", "", "Low", "Revenue K1 (V)", ""),
    ("k1_extra", "Extra drop purchases per repeat buyer per year", 1.5, 1.0, 2.0, "purchases", "-", EST, "Crocsultants estimate", "", "Low", "Revenue K1 (F)", "F = 1 + repeat rate x extra purchases."),
    ("k1_cogs", "Landed COGS per drop charm (short runs, elevated)", 0.80, 0.50, 1.50, "US$ per charm", "-", EST,
     "Alibaba tiers US$0.26-0.95 for runs <3k units, plus packaging/logistics", U_ALI, "Low", "Costs K1", ""),
    ("k1_st", "Full-price sell-through of community-voted drops", 0.80, 0.60, 0.95, "%", "-", EST,
     "No public benchmark; Nike Dunk hype-decay (Glossy) as warning; voting pre-validates demand", U_GLO, "Low", "Costs K1 (COGS / sell-through)", "Unsold units written off in COGS."),
    ("k1_lic", "Share of drop revenue from licensed IP (Fandom stream)", 0.40, 0.30, 0.50, "%", "-", EST, "3-stream calendar design; cap any single IP <=15% of personalisation revenue", "", "Medium", "Costs K1 royalty", ""),
    ("royalty", "Licensed IP royalty rate", 0.12, 0.08, 0.18, "% of licensed net sales", "-", "Sourced (derived)",
     "The Licensing Letter survey: accessories avg 9.05%, toys 10.44%; A-list 21-23%", U_LIC, "Medium", "Costs K1, C1", "18% stress case for hot IP."),
    ("mg", "Licensing minimum guarantee per new APAC IP licence", 250000, 100000, 500000, "US$ per licence per yr", "-", EST,
     "MGs are standard; amounts not public", U_LIC, "Low", "Costs K1 royalty (MAX of royalty vs MG)", "Downside case if a fandom drop flops (Pop Mart Q3 2026 -45-50%)."),
    ("k1_creator", "Share of drop revenue from Creator Lab designs", 0.35, 0.25, 0.50, "%", "-", EST, "Crocsultants estimate", "", "Low", "Costs K1 creator share", ""),
    ("creator_rs", "Creator / artist revenue share", 0.10, 0.08, 0.15, "% of net retail", "-", "Sourced (derived)",
     "Threadless 10% of net retail (2025); Redbubble 10-20%", U_THR, "Medium", "Costs K1, C1", "15% for star creators."),
    ("k1_cannib", "K1 cannibalisation of baseline Jibbitz", 0.35, 0.25, 0.45, "%", "-", EST, "Crocsultants estimate", "", "Low", "Revenue K1", "Drop charms partly replace regular Jibbitz purchases."),
    ("k1_social", "Share of K1 sales via social/live commerce", 0.40, 0.25, 0.60, "%", "-", EST, "Crocsultants estimate", "", "Low", "Costs: channel", ""),
    ("creator_fee", "Creator Lab upfront design fee", 3000, 1500, 8000, "US$ per creator per yr", "-", EST, "Crocsultants estimate", "", "Low", "Costs: creator programme", "On top of revenue share."),
    ("cpm_rmb", "Douyin paid media CPM (in-feed / live room)", 25, 15, 40, "RMB per 1,000 impressions", "-", "Sourced (agency)",
     "Agency benchmarks: in-feed RMB15-30, live room RMB20-40", U_CPM, "Low", "Costs: paid media", "Applied to all markets as a proxy."),
    ("creator_comm", "Creator/affiliate commission on social-commerce sales", 0.15, 0.08, 0.25, "% of GMV", "-", EST,
     "TikTok Shop SG creator commission 5-20%; Douyin ~20%", U_TTSC, "Low", "Costs: channel", ""),
    ("platform_fee", "Platform transaction fee (TikTok Shop SG)", 0.0327, 0.0218, 0.0327, "% of GMV", "-", "Sourced",
     "TikTok Shop SG fee 3.27% from 1 Oct 2025", U_TTS, "Medium", "Costs: channel", ""),
    ("dtc_var", "DTC fulfilment, payment & customer-service cost on E2/X1/K1 sales", 0.10, 0.07, 0.15, "% of gross sales", "-", EST,
     "Crocs adjusted SG&A 36.0% of revenue FY2025 is the fully loaded benchmark (Q4/FY2025 release)", U_FY25, "Low", "Costs: channel",
     "Variable part only; corporate overhead not allocated."),
    ("platform_comm", "Platform category commission (social marketplaces)", 0.08, 0.05, 0.10, "% of GMV", "-", EST,
     "Shopee base commission 'single digits'; pending Seller Center confirmation", U_TTS, "Low", "Costs: channel", ""),
    # --- C1 custom
    ("c1_price_sgd", "C1 single custom printed/engraved charm list price", 9.90, 7.90, 14.90, "SGD per charm", "V", "Sourced (derived)",
     "Crocs US custom Jibbitz from US$5 (6-unit min); single custom charms US$4.95-6.50 on Etsy/eBay; ~10% over S$8.95 official single", U_CUST, "Medium", "Revenue C1 (V)", "Licensed-element charms could carry S$12.90-14.90 (upside)."),
    ("c1_charms_tx", "Custom charms per in-store transaction", 2.0, 1.5, 3.0, "charms/transaction", "-", EST, "Crocsultants estimate", "", "Low", "Revenue C1", ""),
    ("c1_charms_online", "Custom charms per online order (6-unit US minimum dropped)", 3, 2, 6, "charms/order", "-", EST, "Crocsultants estimate", U_CUST, "Low", "Revenue C1", ""),
    ("c1_print_cost", "Variable cost per custom charm (blank + ink + post + packaging + scrap)", 0.60, 0.30, 1.20, "US$ per charm", "-", EST,
     "Blank PVC US$0.08-0.28 (Global Sources/Alibaba) + ink, post, packaging, 10-15% reprints", U_GS, "Low", "Costs C1", ""),
    ("c1_lic", "Share of custom charm revenue using licensed elements", 0.25, 0.15, 0.40, "%", "-", EST, "Crocsultants estimate", "", "Low", "Costs C1", ""),
    ("c1_artist", "Share of custom charm revenue using local-artist elements", 0.15, 0.10, 0.25, "%", "-", EST, "Crocsultants estimate", "", "Low", "Costs C1", ""),
    ("c1_cannib", "C1 cannibalisation of baseline Jibbitz", 0.20, 0.10, 0.30, "%", "-", EST, "Crocsultants estimate", "", "Low", "Revenue C1", ""),
    ("t1_tx_day", "T1 Flagship Studio custom-charm transactions per trading day (mature)", 80, 50, 120, "transactions/day", "A", EST,
     "Uniqlo UTme! 10-20 min print benchmark; capacity 6-8 stations", "", "Low", "Revenue C1, Unit economics", "GATE KPI. Wuhan 'Crocs by You' has disclosed no KPIs."),
    ("t2_tx_day", "T2 Charm Bar custom-charm transactions per trading day (mature)", 8, 4, 15, "transactions/day", "A", EST,
     "~4-12% of store transactions incl. a custom charm (research estimate)", "", "Low", "Revenue C1, Unit economics", "GATE KPI."),
    ("t3_tx_day", "T3 pop-up custom-charm transactions per event day", 60, 30, 100, "transactions/day", "A", EST, "Crocsultants estimate", "", "Low", "Revenue C1, Unit economics", ""),
    ("days", "Trading days per year (T1/T2)", 360, 350, 365, "days", "-", EST, "Crocsultants estimate", "", "High", "Revenue C1", ""),
    ("open_factor", "Operating factor in opening year (opened mid-year)", 0.5, 0.25, 0.75, "x full year", "-", EST, "Crocsultants estimate", "", "Medium", "Rollout", ""),
    ("t1_density", "T1 studio core-store sales density (footwear, standard Jibbitz, kits)", 10000, 7000, 13000, "US$ per sqm per year", "A", EST,
     "Build-A-Bear ~US$0.8M revenue per location FY2025 (smaller boxes); prime-mall rent-to-sales ~20-25%", U_BAB, "Low", "Revenue T1 halo",
     "US$10k/sqm/yr = US$1.5M on Shanghai 150 sqm; scaled by sqm per market (Tokyo 80 sqm = US$0.8M)."),
    ("t1_incr", "Share of T1 core-store sales that is incremental (not shifted from other stores/online)", 0.35, 0.30, 0.50, "%", "-", EST, "Crocsultants estimate", "", "Low", "Revenue T1 halo",
     "Cut from 50%: Shanghai, Tokyo, Seoul and Singapore already have Crocs stores."),
    ("c1_online_F", "Online custom orders per buyer per year", 1.2, 1.0, 1.5, "orders/buyer/yr", "-", EST, "Crocsultants estimate", "", "Low", "Revenue C1 online", ""),
    ("ship_cost", "Fulfilment cost per online custom order", 3.0, 2.0, 5.0, "US$ per order", "-", EST, "Crocsultants estimate", "", "Low", "Costs C1 online", ""),
    ("ai_sessions", "AI Charm Studio design sessions per order (front door, incl. browsers)", 5, 3, 10, "sessions/order", "-", EST, "Crocsultants estimate", "", "Low", "Costs: AI inference", ""),
    ("ai_cost", "AI inference cost per design session (~4 images)", 0.12, 0.09, 0.25, "US$ per session", "-", "Sourced (derived)",
     "OpenAI GPT Image 1 medium US$0.042/image; Alibaba Wanx RMB0.16/image (~US$0.022)", U_OAI, "Medium", "Costs: AI inference", "Immaterial vs a US$5-15 charm."),
    # --- formats / studio cost
    ("t1_cont", "T1 fit-out contingency", 0.12, 0.10, 0.15, "% of fit-out", "-", EST, "Crocsultants estimate", "", "Medium", "Capex T1", ""),
    ("t1_equip", "T1 print-bar equipment kit (Mimaki UJF-3042 MkII e + 3 eufyMake E1 + xTool F1 Ultra + kiosks)", 45000, 35000, 60000, "US$ per T1 studio", "-", "Sourced (derived)",
     "Mimaki USA price list (UJF-3042 MkII e from US$21,995); eufyMake E1 US$1,999-3,299; xTool F1 Ultra US$3,399-3,899", U_MIMAKI, "Medium", "Capex T1", ""),
    ("t2_fitout", "T2 Charm Bar store-in-store fit-out (10-15 sqm module)", 30000, 15000, 50000, "US$ per bar", "-", EST,
     "12 sqm x ~US$2,000/sqm (Knight Frank office fit-out x retail uplift) + joinery", U_KF, "Low", "Capex T2", "Space already leased: rent not incremental."),
    ("t2_equip", "T2 print equipment (2 eufyMake E1 + xTool F1 + tablet/POS + jigs)", 10000, 8000, 13000, "US$ per bar", "-", "Sourced (derived)",
     "eufyMake E1 official store; xTool F1 US$999-1,499", U_EUFY, "Medium", "Capex T2", ""),
    ("t3_kit", "T3 mobile pop-up kit (2 E1 printers, xTool F1, modular booth, POS)", 20000, 12000, 30000, "US$ per kit", "-", EST,
     "Equipment prices sourced (eufyMake, xTool); booth estimate", U_XTOOL, "Low", "Capex T3", "Reusable ~30-50 event days/yr."),
    ("t3_days_kit", "T3 event days per kit per year (capacity)", 40, 30, 50, "days/kit/yr", "-", EST, "Crocsultants estimate", "", "Low", "Rollout check, Unit economics", ""),
    ("preopen", "T1 pre-opening cost (hiring, training, launch)", 0.10, 0.05, 0.15, "% of T1 capex", "-", EST, "Crocsultants estimate", "", "Low", "Costs T1 (one-off opex)", "Counted as investment in ROI."),
    ("t1_hours", "T1 staff hours per week (floor + print staff, art/design students)", 336, 250, 420, "staff-hours/week", "-", EST,
     "Open 84 h/wk x ~4 staff", "", "Low", "Costs T1 staff", ""),
    ("t1_mgr", "T1 studio manager cost as multiple of loaded hourly floor rate (x full-time hours)", 3.5, 3.0, 4.5, "x hourly rate", "-", EST, "Crocsultants estimate (flagship store manager)", "", "Low", "Costs T1 staff", ""),
    ("t1_svc", "T1 mall service/management charge", 0.15, 0.10, 0.25, "% of T1 rent", "-", EST, "Crocsultants estimate", "", "Low", "Costs T1 rent", ""),
    ("t2_sqm", "T2 Charm Bar selling space taken from host store", 12, 8, 15, "sqm per bar", "-", EST, "Matches 10-15 sqm module in t2_fitout", "", "Medium", "Costs T2 space",
     "Charged at the market T1 rent rate as an opportunity cost of displaced selling space."),
    ("weeks", "Weeks per year", 52, 52, 52, "weeks", "-", "Sourced", "Calendar", "", "High", "Costs: staff", ""),
    ("fte_hours", "Full-time hours per year", 2080, 2000, 2200, "hours", "-", EST, "40 h x 52 weeks", "", "High", "Costs: manager", ""),
    ("t2_hours", "T2 dedicated charm-bar staff hours per week (peak hours; rest by store team)", 35, 20, 70, "staff-hours/week", "-", EST, "Crocsultants estimate", "", "Low", "Costs T2 staff", ""),
    ("t3_hours", "T3 staff hours per event day", 30, 20, 40, "staff-hours/day", "-", EST, "3 staff x 10 h", "", "Low", "Costs T3 staff", ""),
    ("t3_log", "T3 logistics / travel per event day", 150, 100, 300, "US$ per event day", "-", EST, "Crocsultants estimate", "", "Low", "Costs T3", ""),
    ("loading", "Loaded labour multiplier on minimum/benchmark wage (skill premium + employer on-costs)", 1.5, 1.3, 1.8, "x wage", "-", EST,
     "CN social insurance 25-30%, SG CPF 17%, JP ~15%, KR ~10% + skill premium 1.2-1.3x", U_SGW, "Low", "Costs: all staff", ""),
    ("t1_other", "T1 other opex (utilities, cleaning, local events, IT)", 40000, 25000, 60000, "US$ per studio-year", "-", EST, "Crocsultants estimate", "", "Low", "Costs T1", ""),
    ("maint", "Equipment maintenance & ink (on installed equipment base)", 0.12, 0.10, 0.15, "% of equipment capex p.a.", "-", EST, "Research: budget 10-15%/yr", U_MIMAKI, "Low", "Costs: studios", ""),
    ("platform_run", "Community/AI platform run & maintain cost", 0.20, 0.15, 0.30, "% of cumulative build p.a.", "-", EST, "Crocsultants estimate", U_WX, "Low", "Costs: platform", ""),
    ("team_cost", "APAC personalisation team loaded cost per FTE", 120000, 110000, 130000, "US$ per FTE-yr", "-", EST,
     "Blended Shanghai/Singapore regional roles", "", "Low", "Costs: team", ""),
    ("whs_real", "Crocs realisation in distributor/partner markets (wholesale price / retail net)", 0.50, 0.45, 0.60, "x retail net", "-", EST,
     "Crocs Brand ~48% wholesale (FY2025: wholesale US$1,599M, DTC US$1,726M)", U_FY25, "Medium", "Revenue E2/X1/K1 in SEA4/IN",
     "No DTC fulfilment or social-commerce cost on partner volume."),
    ("obs", "Obsolescence write-off on E2 bundle and X1 kit inventory", 0.05, 0.03, 0.10, "% of E2/X1 COGS", "-", EST, "Crocsultants estimate", "", "Low", "Costs E2, X1", ""),
    ("returns", "Returns & refunds allowance on online/social sales", 0.04, 0.02, 0.06, "% of DTC gross sales", "-", EST, "Crocsultants estimate", "", "Low", "Costs: channel", ""),
    ("pay_fee", "Payment & customer-service cost on C1 and T1 store sales", 0.025, 0.02, 0.03, "% of sales", "-", EST, "Crocsultants estimate (card/e-wallet fees 2-3%)", "", "Medium", "Costs: channel", ""),
    ("mkt_floor", "Brand marketing floor (KOL + paid + X1 acquisition) in launch years", 0.08, 0.06, 0.10, "% of net incremental revenue", "-", EST,
     "Crocsultants estimate; Crocs does not disclose regional marketing spend", "", "Low", "Costs: marketing", "Top-up line if bottom-up marketing falls below this."),
    ("online_lab", "Online custom print-hub labour per online custom charm", 0.50, 0.30, 0.80, "US$ per charm", "-", EST, "Crocsultants estimate", "", "Low", "Costs C1 online", ""),
    ("priv_oneoff", "Privacy, minor-protection & genAI compliance set-up (DPIAs, China genAI filing via licensed model, localisation)", 200000, 150000, 300000, "US$ one-off 2027", "-", EST,
     "China PIPL (under-14 sensitive data), Korea PIPA, China Interim Measures for Generative AI Services (Aug 2023)", "", "Low", "Costs (one-off opex)", "Counted as investment."),
    ("priv_run", "Privacy & AI compliance run cost", 100000, 75000, 150000, "US$ per year", "-", EST, "Crocsultants estimate", "", "Low", "Costs: platform", ""),
    ("tax_rate", "Blended tax rate on incremental EBIT", 0.25, 0.20, 0.27, "%", "-", EST,
     "China CIT 25% statutory; KR/JP higher, SG 17%; negative EBIT treated as group relief", "", "Medium", "Cash flow / NPV", ""),
    ("nwc_pct", "Net working capital (inventory + platform settlement - payables)", 0.10, 0.05, 0.15, "% of net incremental revenue", "-", EST,
     "Crocsultants estimate (inventory ~120 days of charm COGS + ~10 days platform settlement)", "", "Low", "Cash flow / NPV", "Not released within 2027-29 (conservative)."),
    ("life_fitout", "Depreciation life: fit-out", 5, 5, 5, "years", "-", EST, "Straight-line; lease-term proxy", "", "High", "Depreciation", ""),
    ("life_equip", "Depreciation life: printers/engravers/pop-up kits", 3, 3, 4, "years", "-", EST, "Straight-line", "", "High", "Depreciation", ""),
    ("life_tool", "Depreciation life: X1 tooling", 3, 3, 5, "years", "-", EST, "Straight-line", "", "High", "Depreciation", ""),
    ("life_soft", "Depreciation life: community/AI platform software", 3, 3, 3, "years", "-", EST, "Straight-line", "", "High", "Depreciation", ""),
]

# Per-market parameters: (key, label, unit, driver, {mkt:(value, currency)}, basis, source, url, conf, note)
MKT_PARAMS = [
    ("w", "Share of APAC Crocs Brand revenue", "%", EST,
     {"CN": (0.42, "-"), "JP": (0.12, "-"), "KR": (0.18, "-"), "SG": (0.04, "-"), "SEA4": (0.09, "-"), "IN": (0.04, "-"), "AUNZ": (0.11, "-")},
     "China ~US$335M 2025 (4% of 2023 enterprise rev, +64%, +30%) / US$790M; KR largest store base (95). Others Crocsultants estimate", U_FOOL, "Low",
     "Crocs gives no country revenue. Must sum to 100%."),
    ("sqm", "T1 Flagship Studio size", "sqm", EST,
     {"CN": (150, "-"), "JP": (80, "-"), "KR": (120, "-"), "SG": (100, "-"), "SEA4": (120, "-"), "IN": (100, "-")},
     "Layout: 40% retail wall, 25% print bar, 15% Creator Lab, 20% BOH", "", "Medium", ""),
    ("rent", "T1 effective rent", "US$/sqm/month", "Sourced (derived)",
     {"CN": (179, "-"), "JP": (350, "-"), "KR": (235, "-"), "SG": (250, "-"), "SEA4": (100, "-"), "IN": (75, "-")},
     "JLL Shanghai prime mall RMB41.8/sqm/day; C&W Main Streets 2025 Zone A x 0.40 (calibrated on Shanghai); Mumbai CRE Matrix", U_CW, "Medium",
     "JP uses research low case US$350 (Harajuku/Shibuya mall unit, not Ginza US$450). SEA4 = Suria KLCC Zone A x 0.4; IN = Mumbai mall avg."),
    ("fit", "T1 fit-out cost", "US$/sqm", "Sourced (derived)",
     {"CN": (1300, "-"), "JP": (2800, "-"), "KR": (2200, "-"), "SG": (2800, "-"), "SEA4": (800, "-"), "IN": (700, "-")},
     "Knight Frank APAC fit-out guide 2026 (office) x 1.3-1.4 experiential-retail uplift", U_KF, "Medium", "No public retail fit-out guide found."),
    ("wage", "Hourly wage floor (local currency)", "local / hour", "Sourced",
     {"CN": (25, "fx_cny"), "JP": (1280, "fx_jpy"), "KR": (12384, "fx_krw"), "SG": (12.77, "fx_sgd"), "SEA4": (2.5, "-"), "IN": (125, "fx_inr")},
     "Shanghai RMB25/h part-time (China Briefing); Tokyo JPY1,280 from Oct 2026 [verify]; Korea KRW10,320 x1.2 weekly holiday allowance; SG retail PWM S$12.77 (MOM); SEA4 US$2.5 & IN INR125 = Crocsultants estimate",
     U_SGW, "Medium", "CN/JP/KR/SG/IN converted to USD with FX inputs; SEA4 entered directly in US$. Then x loaded multiplier."),
    ("t3fee", "T3 pop-up space fee (70% campus / 30% mall mix)", "US$/event day", "Sourced (derived)",
     {"CN": (259, "-"), "JP": (1568, "-"), "KR": (784, "-"), "SG": (784, "-"), "SEA4": (392, "-"), "IN": (235, "-")},
     "SG mall atrium S$2,000-10,000/day (marketingagency.sg), SMU campus S$174.40/day; JP = 2x SG, KR = 1x SG, SEA4 0.5x, IN 0.3x (Crocsultants estimate)", U_MALL, "Medium", ""),
    ("kol", "Micro-KOL fee per post/video", "local / post", "Sourced (agency)",
     {"CN": (15000, "fx_cny"), "JP": (850, "-"), "KR": (850, "-"), "SG": (1000, "fx_sgd"), "SEA4": (385, "-"), "IN": (300, "-")},
     "Douyin micro-KOL RMB5-50k (agency guide); SG S$500-2,500 (marketingagency.sg); JP/KR = SG x1.1, SEA4 0.5x, IN est.", U_SGKOL, "Low",
     "JP/KR/SEA4/IN entered directly in US$; CN in CNY and SG in SGD, converted with FX."),
    ("cpmx", "Paid-media CPM multiplier vs Douyin CPM", "x", EST,
     {"CN": (1.0, "-"), "JP": (2.0, "-"), "KR": (2.0, "-"), "SG": (2.0, "-"), "SEA4": (1.0, "-"), "IN": (1.0, "-")},
     "Crocsultants estimate: JP/KR/SG paid-social CPMs higher than Douyin; replace with agency benchmarks", "", "Low", ""),
    ("posts", "Creator 'inspiration looks' posts per live market-year", "posts/yr", EST,
     {"CN": (150, "-"), "JP": (60, "-"), "KR": (60, "-"), "SG": (40, "-"), "SEA4": (60, "-"), "IN": (40, "-")},
     "Crocsultants estimate", "", "Low", "Seeding for E2 bundles and K1 drops."),
    ("impr", "Paid media impressions per live market-year (drop amplification)", "M impressions/yr", EST,
     {"CN": (120, "-"), "JP": (30, "-"), "KR": (30, "-"), "SG": (15, "-"), "SEA4": (30, "-"), "IN": (20, "-")},
     "Crocsultants estimate (12 drops/yr)", "", "Low", ""),
]

# Time series (2027, 2028, 2029)
TSERIES = [
    ("e2_A", "E2 share of active customers (live markets) buying a bundle (A)", [0.010, 0.016, 0.020], "%", "A", EST,
     "Asian consumers willing to switch for better deals 67% (NielsenIQ via Bangkok Post) -> value tier demand", "https://bangkokpost.com/business/general/2864878/thai-gen-z-leads-asia-in-strategic-shopping", "Low", "Revenue E2", "Ramp: pilot CN 2027."),
    ("x1_A", "X1 share of existing customers (live markets) buying a starter kit (A)", [0.005, 0.010, 0.015], "%", "A", EST, "Crocsultants estimate", "", "Low", "Revenue X1", ""),
    ("x1_new", "X1 NEW non-clog buyers per existing customer in live markets (N uplift)", [0.002, 0.006, 0.008], "ratio", "A", EST,
     "China bag-charm boom (plush bag charm +164% H1 2025; MINISO 12M+ charms) [verify]; dress-code markets JP/KR/SG", "https://en.people.cn/n3/2025/0902/c98649-20360900.html", "Low", "Revenue X1 (N)", "0.8% = ~0.25M new buyers by 2029."),
    ("k1_A", "K1 share of personalisers (live markets) buying >=1 drop (A)", [0.04, 0.07, 0.09], "%", "A", EST, "Crocsultants estimate", "", "Low", "Revenue K1", ""),
    ("k1_repeat", "K1 12-month repeat purchase rate", [0.20, 0.25, 0.30], "%", "-", EST,
     "Crocsultants estimate; Pop Mart member repurchase 55.7% FY2025 (HKEX, blind-box category) [verify] used only as a ceiling", U_POP, "Low", "Revenue K1 (F)", ""),
    ("c1_mat", "C1 print-bar maturity (share of mature T1/T2 throughput)", [0.6, 0.85, 1.0], "x", "-", EST, "Crocsultants estimate", "", "Low", "Revenue C1", "Pilot learning curve."),
    ("c1_onl_A", "C1 online custom: share of active customers (live markets) ordering (A)", [0.0, 0.0025, 0.004], "%", "A", EST, "Crocsultants estimate", "", "Low", "Revenue C1 online", "Online from 2028; AI Charm Studio region-wide 2029."),
    ("creators", "Creator Lab creators signed", [20, 25, 30], "creators", "-", EST, "Strategy design (20-30 APAC creators/yr)", "", "Medium", "Costs: creator programme", ""),
    ("licences", "NEW APAC IP licences signed with minimum guarantee (MG runs for the licence term, >=3 yrs)", [1, 1, 1], "licences", "-", EST,
     "Strategy design: one new IP a year (MGs already binding over royalties)", "", "Medium", "Costs K1 royalty", "Active licences paying MG = cumulative (1/2/3)."),
    ("x1_skus", "New X1 SKUs tested", [10, 20, 30], "SKUs", "-", EST, "Crocsultants estimate", "", "Low", "Costs X1", ""),
    ("x1_tool", "X1 injection-mould tooling (4 interfaces + carrier; regional variants)", [90000, 30000, 0], "US$", "-", "Sourced (derived)",
     "Xometry/Protolabs: ~US$3-25k per small part tool", U_XOM, "Medium", "Capex X1", ""),
    ("plat_build", "Community & AI platform build (Dongmen mini-program voting, AI Charm Studio, configurator, order routing, Tmall/Douyin/TikTok Shop/Shopee integrations, 6+ languages)", [500000, 500000, 250000], "US$", "-", EST,
     "Agency quotes: mini-program store RMB80-200k is only the base; integrations and AI scope added (Crocsultants estimate)", U_WX, "Low", "Capex platform", ""),
    ("team_fte", "APAC personalisation team FTE (GM office: product, licensing, creator mgmt, CRM, studio ops, X1 engineering)", [5, 10, 14], "FTE", "-", EST, "Crocsultants estimate", "", "Low", "Costs: team", ""),
    ("legal_mod", "Legal/IP clearance, licensor approvals & content moderation (incl. 1 moderator per language)", [150000, 300000, 400000], "US$", "-", EST, "Crocsultants estimate", "", "Low", "Costs: platform", ""),
    ("hub_capex", "Online custom print hub (equipment)", [0, 75000, 0], "US$", "-", EST, "Crocsultants estimate (Mimaki-class printer + finishing)", U_MIMAKI, "Low", "Capex C1 online", ""),
]

# Rollout inputs (market -> [2027, 2028, 2029])
LIVE = {
    "E2": {"CN": [0.75, 1, 1], "JP": [0, 0.75, 1], "KR": [0, 0.75, 1], "SG": [0, 0.75, 1], "SEA4": [0, 0, 0.5], "IN": [0, 0, 0.5], "AUNZ": [0, 0, 0]},
    "X1": {"CN": [0.25, 1, 1], "JP": [0, 0.75, 1], "KR": [0, 0.75, 1], "SG": [0, 0.75, 1], "SEA4": [0, 0, 0.5], "IN": [0, 0, 0.5], "AUNZ": [0, 0, 0]},
    "K1": {"CN": [0.75, 1, 1], "JP": [0, 0.5, 1], "KR": [0, 0.5, 1], "SG": [0, 0.5, 1], "SEA4": [0, 0, 0.5], "IN": [0, 0, 0.5], "AUNZ": [0, 0, 0]},
    "C1 online": {"CN": [0, 0.5, 1], "JP": [0, 0.5, 1], "KR": [0, 0.5, 1], "SG": [0, 0.5, 1], "SEA4": [0, 0, 0.5], "IN": [0, 0, 0.5], "AUNZ": [0, 0, 0]},
}
T1_NEW = {"CN": [1, 0, 0], "JP": [0, 1, 0], "KR": [0, 1, 0], "SG": [0, 1, 0], "SEA4": [0, 0, 0], "IN": [0, 0, 0], "AUNZ": [0, 0, 0]}
T2_NEW = {"CN": [8, 3, 3], "JP": [0, 2, 2], "KR": [0, 4, 4], "SG": [0, 2, 1], "SEA4": [0, 0, 2], "IN": [0, 0, 1], "AUNZ": [0, 0, 0]}  # halved 2028-29 until CN pilot data
if PLAN == "focused":   # G1 'Amber' fallback as the plan: Shanghai T1 only; JP/KR/SG get T2-in-flagship; T2 roll-out unchanged
    T1_NEW = {"CN": [1, 0, 0], "JP": [0, 0, 0], "KR": [0, 0, 0], "SG": [0, 0, 0], "SEA4": [0, 0, 0], "IN": [0, 0, 0], "AUNZ": [0, 0, 0]}
PARTNER = {"CN": 0, "JP": 0, "KR": 0, "SG": 0, "SEA4": 1, "IN": 1, "AUNZ": 0}  # 1 = distributor/partner market (wholesale realisation)
T3_DAYS = {"CN": [60, 80, 100], "JP": [0, 40, 60], "KR": [0, 40, 60], "SG": [0, 30, 40], "SEA4": [0, 0, 60], "IN": [0, 0, 30], "AUNZ": [0, 0, 0]}
T3_KITS = {"CN": [2, 1, 0], "JP": [0, 1, 1], "KR": [0, 1, 1], "SG": [0, 1, 0], "SEA4": [0, 0, 2], "IN": [0, 0, 1], "AUNZ": [0, 0, 0]}
STORES = {"CN": 56, "JP": 26, "KR": 95, "SG": 18, "SEA4": 5, "IN": 2, "AUNZ": 4}

# ================================================================= helpers
A = {}     # scalar id -> absolute ref of active value
TS = {}    # ts id -> list of 3 refs
REF = {}   # key -> (sheet, row)
MP = {}    # market param key -> column letter on Costs matrix


def q(sheet):
    return f"'{sheet}'"


def r(key, col):
    s, row = REF[key]
    return f"{q(s)}!{col}{row}"


def rng(key_first, key_last, col):
    s, r1 = REF[key_first]
    _, r2 = REF[key_last]
    return f"{q(s)}!{col}{r1}:{col}{r2}"


def mr_roll(key_prefix, col):  # rollout range for a column (all markets)
    return rng(f"{key_prefix}_{MKTS[0]}", f"{key_prefix}_{MKTS[-1]}", col)


def setw(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def hdr(ws, row, values, start_col=1):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=start_col + i, value=v)
        c.font = BOLD
        c.fill = HDR_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")


def fmt_for(unit):
    u = (unit or "").lower()
    if u.startswith("%") or u in ("ratio",):
        return "0.0%" if u.startswith("%") else "0.00%"
    return "#,##0.00"


class Calc:
    """Writes calc rows with E/F/G = 2027-29 and H = 3-yr total."""

    def __init__(self, ws, start=4):
        self.ws = ws
        self.row = start

    def section(self, title):
        self.row += 1
        c = self.ws.cell(row=self.row, column=1, value=title)
        c.font = BOLD
        for col in range(1, 10):
            self.ws.cell(row=self.row, column=col).fill = SEC_FILL
        self.row += 1

    def line(self, key, label, unit, f, total="sum", fmt="#,##0.00", note="", base=None, bold=False, inp=False, key_fill=False):
        ws, rr = self.ws, self.row
        ws.cell(row=rr, column=1, value=label)
        ws.cell(row=rr, column=2, value=unit)
        if base:
            for col, val in base.items():
                c = ws[f"{col}{rr}"]
                c.value = val
                c.number_format = fmt
        for i, col in enumerate(YC):
            v = f(col, i)
            c = ws[f"{col}{rr}"]
            c.value = v
            c.number_format = fmt
            if inp:
                c.font = BLUE
                c.fill = INP_FILL
        if total == "sum":
            ws[f"{TOT}{rr}"] = f"=SUM(E{rr}:G{rr})"
            ws[f"{TOT}{rr}"].number_format = fmt
        elif total:
            ws[f"{TOT}{rr}"] = total
            ws[f"{TOT}{rr}"].number_format = fmt
        ws.cell(row=rr, column=9, value=note).alignment = Alignment(wrap_text=False)
        if bold:
            for col in "ABCDEFGH":
                ws[f"{col}{rr}"].font = Font(bold=True, color=("0000FF" if inp and col in YC else "000000"))
        if key_fill:
            for col in "ABCDEFGH":
                ws[f"{col}{rr}"].fill = KEY_FILL
        if key:
            REF[key] = (ws.title, rr)
        self.row += 1
        return rr

    def cum(self, key, label, src_key, unit="US$ M", fmt="#,##0.000", note=""):
        def f(c, i):
            if i == 0:
                return f"={r(src_key, c)}"
            return f"={YC[i-1]}{self.row}+{r(src_key, c)}"
        return self.line(key, label, unit, f, total=None, fmt=fmt, note=note)


# ================================================================= build
def build():
    wb = Workbook()
    cover = wb.active
    cover.title = "Cover"
    wsA = wb.create_sheet("Assumptions")
    wsR = wb.create_sheet("Rollout")
    wsV = wb.create_sheet("Revenue")
    wsC = wb.create_sheet("Costs")
    wsP = wb.create_sheet("PnL_Cash")
    wsU = wb.create_sheet("Unit_Economics")
    wsS = wb.create_sheet("Sensitivity")

    # ------------------------------------------------------------ Assumptions sheet
    wsA["A1"] = "Assumptions register - Crocs Beyond APAC personalisation model (US$ unless stated)"
    wsA["A1"].font = TITLE
    wsA["A2"] = ("Blue = input (change freely). Column H 'Active value' = Base x scenario/sensitivity multiplier for driver types "
                 "A (adoption) and V (value/price). Cost multipliers are applied on the cost rows themselves. "
                 "Basis 'Crocsultants estimate' = not directly sourced.")
    wsA["A2"].alignment = WRAP
    wsA.merge_cells("A2:N2")
    wsA.row_dimensions[2].height = 45
    hdr(wsA, 4, ["Multiplier", "Bear", "Base", "Bull", "Active (live)", "Type code"])
    mult_rows = [("Adoption drivers (type A)", 0.70, 1.00, 1.30, "A", "=INDEX(B5:D5,Sensitivity!$C$5)*Sensitivity!$C$6"),
                 ("Value / price drivers (type V)", 0.90, 1.00, 1.10, "V", "=INDEX(B6:D6,Sensitivity!$C$5)*Sensitivity!$C$7"),
                 ("Cost scenario (all cost rows)", 1.10, 1.00, 0.95, "C", "=INDEX(B7:D7,Sensitivity!$C$5)"),
                 ("Rent cost rows", None, None, None, "R", "=E7*Sensitivity!$C$8"),
                 ("Staff cost rows", None, None, None, "S", "=E7*Sensitivity!$C$9"),
                 ("Marketing & channel cost rows", None, None, None, "M", "=E7*Sensitivity!$C$10"),
                 ("Capex rows", None, None, None, "K", "=E7*Sensitivity!$C$11"),
                 ("APAC baseline (type B: APAC share of International)", None, None, None, "B", "=Sensitivity!$C$12")]
    for i, (lab, b, m, u, code, f) in enumerate(mult_rows):
        rr = 5 + i
        wsA.cell(row=rr, column=1, value=lab)
        for j, v in enumerate([b, m, u]):
            if v is not None:
                c = wsA.cell(row=rr, column=2 + j, value=v)
                c.font = BLUE
                c.fill = INP_FILL
                c.number_format = "0.00x"
        wsA.cell(row=rr, column=5, value=f).number_format = "0.000x"
        wsA.cell(row=rr, column=6, value=code)
    MULT = {"A": "Assumptions!$E$5", "V": "Assumptions!$E$6", "C": "Assumptions!$E$7", "R": "Assumptions!$E$8",
            "S": "Assumptions!$E$9", "M": "Assumptions!$E$10", "K": "Assumptions!$E$11"}
    wsA["A13"] = ("Scenario multipliers are Crocsultants estimates (Bear = slower adoption, weaker pricing, +10% cost; Bull = the reverse). "
                  "Cost multipliers do not touch COGS, print cost or royalties.")
    wsA["A13"].font = Font(italic=True)

    row = 14
    hdr(wsA, row, ["ID", "Parameter", "Base", "Low", "High", "Unit", "Driver type", "Active value", "Basis", "Source", "URL", "Confidence", "Used in", "Note"])
    row += 1
    csv_rows = []

    def write_scalar(aid, param, base, low, high, unit, dtype, basis, src, url, conf, used, note):
        nonlocal row
        fm = fmt_for(unit)
        vals = [aid, param, base, low, high, unit, dtype, None, basis, src, url, conf, used, note]
        for j, v in enumerate(vals):
            c = wsA.cell(row=row, column=j + 1, value=v)
            if j in (2, 3, 4):
                c.number_format = fm
            if j == 2:
                c.font = BLUE
                c.fill = INP_FILL
        wsA.cell(row=row, column=8, value=f'=C{row}*IFERROR(INDEX($E$5:$E$12,MATCH(G{row},$F$5:$F$12,0)),1)').number_format = fm
        A[aid] = f"Assumptions!$H${row}"
        csv_rows.append([aid, param, base, "", "", low, high, unit, dtype, basis, src, url, conf, used, note])
        row += 1

    for s in SCALARS:
        write_scalar(*s)

    # market params as register rows
    mkt_ref = {}
    for key, label, unit, basis, vals, src, url, conf, note in MKT_PARAMS:
        for m in MKTS:
            if m not in vals:
                continue
            v, cur = vals[m]
            u = unit.replace("local", "US$") if cur == "-" else unit.replace("local", {"fx_cny": "CNY", "fx_jpy": "JPY", "fx_krw": "KRW", "fx_sgd": "SGD", "fx_inr": "INR"}[cur])
            b = basis
            if key == "wage" and m in ("SEA4", "IN"):
                b = EST
            if key in ("t3fee", "kol") and m not in ("SG", "CN"):
                b = EST
            write_scalar(f"{key}_{m}", f"{label} - {MKT_NAMES[m]}", v, v * 0.8 if key not in ("w", "sqm", "cpmx") else v, v * 1.2 if key not in ("w", "sqm", "cpmx") else v,
                         u, "-", b, src, url, conf, "Costs market matrix" if key != "w" else "Rollout coverage", note)
            mkt_ref[(key, m)] = (A[f"{key}_{m}"], cur)

    # time series block
    row += 1
    wsA.cell(row=row, column=1, value="Time-series inputs (vary by year)").font = BOLD
    row += 1
    hdr(wsA, row, ["ID", "Parameter", "2027", "2028", "2029", "Unit", "Driver type", "Active 2027", "Active 2028", "Active 2029", "Basis", "Source", "URL", "Confidence", "Used in", "Note"])
    row += 1
    for tid, param, vals, unit, dtype, basis, src, url, conf, used, note in TSERIES:
        fm = fmt_for(unit) if unit != "US$" else "#,##0"
        for j, v in enumerate([tid, param] + vals + [unit, dtype]):
            c = wsA.cell(row=row, column=j + 1, value=v)
            if 2 <= j <= 4:
                c.font = BLUE
                c.fill = INP_FILL
                c.number_format = fm
        refs = []
        for j, col in enumerate(["H", "I", "J"]):
            src_col = "CDE"[j]
            wsA[f"{col}{row}"] = f'={src_col}{row}*IFERROR(INDEX($E$5:$E$12,MATCH($G{row},$F$5:$F$12,0)),1)'
            wsA[f"{col}{row}"].number_format = fm
            refs.append(f"Assumptions!${col}${row}")
        for j, v in enumerate([basis, src, url, conf, used, note]):
            wsA.cell(row=row, column=11 + j, value=v)
        TS[tid] = refs
        csv_rows.append([tid, param, vals[0], vals[1], vals[2], "", "", unit, dtype, basis, src, url, conf, used, note])
        row += 1
    setw(wsA, {"A": 16, "B": 62, "C": 11, "D": 11, "E": 11, "F": 20, "G": 9, "H": 12, "I": 20, "J": 45, "K": 40, "L": 11, "M": 26, "N": 50, "O": 22, "P": 40})
    wsA.freeze_panes = "C15"

    # ------------------------------------------------------------ Rollout
    ws = wsR
    ws["A1"] = "Rollout - market waves and studio formats (2027 Pilot & prove CN -> gate -> 2028 Scale JP/KR/SG -> 2029 Platform SEA + India)"
    ws["A1"].font = TITLE
    ws["A2"] = ("Blue cells are inputs. Live factor: 0 = not live, 0.5 = launched mid-year, 0.75 = launched Q2, 1 = full year. "
                "Wuhan 'Crocs by You' (opened 23 Sep 2026) is existing business and is excluded from incremental numbers.")
    hdr(ws, 4, ["Market", "Share of APAC revenue", "Company stores end-2025 (10-K)", "Partner market (1 = distributor)", "2027", "2028", "2029", "3-yr", "Notes"])
    for i, m in enumerate(MKTS):
        rr = 5 + i
        ws.cell(row=rr, column=1, value=MKT_NAMES[m])
        ws.cell(row=rr, column=2, value=f"={mkt_ref[('w', m)][0]}").number_format = "0.0%"
        c = ws.cell(row=rr, column=3, value=STORES[m])
        c.font = BLUE
        c.fill = INP_FILL
        c = ws.cell(row=rr, column=4, value=PARTNER[m])
        c.font = BLUE
        c.fill = INP_FILL
        REF[f"mkt_{m}"] = ("Rollout", rr)
    ws["I5"] = "Stores: Crocs FY2025 10-K (KR 95, CN 56, JP 26, SG 18, MY 5, AU 4, IN 2). SEA4 = MY company stores; TH/ID/PH via distributor partner kits."
    ws["A12"] = "Total (must = 100%)"
    ws["B12"] = "=SUM(B5:B11)"
    ws["B12"].number_format = "0.0%"
    ws["A12"].font = BOLD
    W_RANGE = "Rollout!$B$5:$B$11"
    P_RANGE = "Rollout!$D$5:$D$11"

    rr = 14

    def block(title, data, keyprefix, fmt="0.00", inp=True):
        nonlocal rr
        ws.cell(row=rr, column=1, value=title).font = BOLD
        for col in range(1, 10):
            ws.cell(row=rr, column=col).fill = SEC_FILL
        rr += 1
        first = rr
        for m in MKTS:
            ws.cell(row=rr, column=1, value=MKT_NAMES[m])
            for i, col in enumerate(YC):
                v = data[m][i] if isinstance(data, dict) else data(m, i, col, rr)
                c = ws[f"{col}{rr}"]
                c.value = v
                c.number_format = fmt
                if inp:
                    c.font = BLUE
                    c.fill = INP_FILL
            REF[f"{keyprefix}_{m}"] = ("Rollout", rr)
            rr += 1
        return first

    for ini, data in LIVE.items():
        first = block(f"Market live factor - {ini}", data, f"live_{ini}")
        ws.cell(row=rr, column=1, value=f"Coverage: share of APAC customers in live markets - {ini}").font = BOLD
        for col in YC:
            ws[f"{col}{rr}"] = f"=SUMPRODUCT({W_RANGE},{col}{first}:{col}{first+6})"
            ws[f"{col}{rr}"].number_format = "0.0%"
        REF[f"cov_{ini}"] = ("Rollout", rr)
        rr += 1
        ws.cell(row=rr, column=1, value=f"Partner-market share of coverage (wholesale realisation) - {ini}")
        for col in YC:
            ws[f"{col}{rr}"] = f"=IFERROR(SUMPRODUCT({W_RANGE},{P_RANGE},{col}{first}:{col}{first+6})/{col}{rr-1},0)"
            ws[f"{col}{rr}"].number_format = "0.0%"
        REF[f"ps_{ini}"] = ("Rollout", rr)
        rr += 2

    def counts(name, newdata, key):
        nonlocal rr
        f_new = block(f"{name} - NEW openings", newdata, f"{key}new", fmt="0")
        ws.cell(row=rr, column=1, value=f"Total new {name}").font = BOLD
        for col in YC:
            ws[f"{col}{rr}"] = f"=SUM({col}{f_new}:{col}{f_new+6})"
        ws[f"H{rr}"] = f"=SUM(E{rr}:G{rr})"
        REF[f"{key}_new_tot"] = ("Rollout", rr)
        rr += 2

        def cumf(m, i, col, row_):
            nrow = REF[f"{key}new_{m}"][1]
            return f"={col}{nrow}" if i == 0 else f"={YC[i-1]}{row_}+{col}{nrow}"
        f_cum = block(f"{name} - cumulative in operation (end of year)", cumf, f"{key}cum", fmt="0", inp=False)
        ws.cell(row=rr, column=1, value=f"Total cumulative {name}").font = BOLD
        for col in YC:
            ws[f"{col}{rr}"] = f"=SUM({col}{f_cum}:{col}{f_cum+6})"
        REF[f"{key}_cum_tot"] = ("Rollout", rr)
        rr += 2

        def opf(m, i, col, row_):
            nrow = REF[f"{key}new_{m}"][1]
            crow = REF[f"{key}cum_{m}"][1]
            prev = "0" if i == 0 else f"{YC[i-1]}{crow}"
            return f"={prev}+{col}{nrow}*{A['open_factor']}"
        f_op = block(f"{name} - operating unit-years (new units count x opening factor)", opf, f"{key}op", fmt="0.0", inp=False)
        ws.cell(row=rr, column=1, value=f"Total operating {name} unit-years").font = BOLD
        for col in YC:
            ws[f"{col}{rr}"] = f"=SUM({col}{f_op}:{col}{f_op+6})"
            ws[f"{col}{rr}"].number_format = "0.0"
        ws[f"H{rr}"] = f"=SUM(E{rr}:G{rr})"
        REF[f"{key}_op_tot"] = ("Rollout", rr)
        rr += 2
        return f_new, f_cum, f_op

    t1 = counts("T1 Flagship Studios", T1_NEW, "t1")
    t2 = counts("T2 Charm Bars (store-in-store)", T2_NEW, "t2")
    # T2 check vs store base
    ws.cell(row=rr, column=1, value="Check: T2 bars <= company stores in every market (2029)").font = BOLD
    ws[f"G{rr}"] = f"=IF(SUMPRODUCT(--(G{t2[1]}:G{t2[1]+6}>$C$5:$C$11))=0,\"OK\",\"CHECK\")"
    ws[f"I{rr}"] = "SEA4 includes partner-operated stores via distributor kit; store counts are company-operated only."
    rr += 2
    f_days = block("T3 pop-up EVENT DAYS per year (campus / festival / mall)", T3_DAYS, "t3days", fmt="0")
    ws.cell(row=rr, column=1, value="Total T3 event days").font = BOLD
    for col in YC:
        ws[f"{col}{rr}"] = f"=SUM({col}{f_days}:{col}{f_days+6})"
    ws[f"H{rr}"] = f"=SUM(E{rr}:G{rr})"
    REF["t3_days_tot"] = ("Rollout", rr)
    rr += 2
    f_kit = block("T3 pop-up kits - NEW", T3_KITS, "t3kit", fmt="0")
    ws.cell(row=rr, column=1, value="Total new T3 kits").font = BOLD
    for col in YC:
        ws[f"{col}{rr}"] = f"=SUM({col}{f_kit}:{col}{f_kit+6})"
    ws[f"H{rr}"] = f"=SUM(E{rr}:G{rr})"
    REF["t3_kit_tot"] = ("Rollout", rr)
    rr += 1
    ws.cell(row=rr, column=1, value="Check: event days <= kits x days per kit (all years)").font = BOLD
    ws[f"G{rr}"] = (f"=IF(AND(E{REF['t3_days_tot'][1]}<=SUM(E{rr-1}:E{rr-1})*{A['t3_days_kit']},"
                    f"F{REF['t3_days_tot'][1]}<=SUM(E{rr-1}:F{rr-1})*{A['t3_days_kit']},"
                    f"G{REF['t3_days_tot'][1]}<=SUM(E{rr-1}:G{rr-1})*{A['t3_days_kit']}),\"OK\",\"CHECK\")")
    rr += 2
    setw(ws, {"A": 62, "B": 14, "C": 14, "D": 14, "E": 10, "F": 10, "G": 10, "H": 10, "I": 60})
    ws.freeze_panes = "B5"

    # ------------------------------------------------------------ Revenue
    ws = wsV
    ws["A1"] = "Revenue - incremental APAC revenue by initiative, built as N x A x F x V (US$ M unless stated)"
    ws["A1"].font = TITLE
    ws["A2"] = "Net incremental = gross sales of the initiative minus baseline Jibbitz it cannibalises. Baseline growth is NOT counted."
    hdr(ws, 3, ["Line", "Unit", "FY2025", "FY2026", "2027", "2028", "2029", "3-yr total", "Logic / source"])
    c = Calc(ws, start=3)
    c.section("APAC baseline (no initiatives) - Crocsultants estimate: Crocs reports International, not APAC")
    c.line("rev", "APAC Crocs Brand revenue (baseline)", "US$ M",
           lambda col, i: f"={('D' if i == 0 else YC[i-1])}{c.row}*(1+{A['g_base']})", total=None,
           base={"C": f"={A['intl_rev']}*{A['apac_share']}", "D": f"=C{c.row}*(1+{A['g_2026']})"},
           note="FY2025 = International US$1,616.2M x APAC share 49%; grows 10% 2026, 9%/yr after")
    c.line("jib", "APAC Jibbitz revenue (baseline)", "US$ M", lambda col, i: f"={('D' if i == 0 else YC[i-1])}{c.row}*(1+{A['g_jib']})", total=None,
           base={"C": f"=C{REF['rev'][1]}*{A['jib_share']}", "D": f"=D{REF['rev'][1]}*{A['jib_share']}"},
           note="FY2025/26 = revenue x 8% Jibbitz share (sourced global); then +4%/yr (global Jibbitz ~flat), below footwear growth")
    c.line("cust", "APAC active footwear customers (N base)", "M customers",
           lambda col, i: f"={col}{REF['rev'][1]}*(1-{A['jib_share']})/{A['asp']}/{A['pairs_per_cust']}", total=None,
           base={"D": f"=D{REF['rev'][1]}*(1-{A['jib_share']})/{A['asp']}/{A['pairs_per_cust']}"},
           note="Footwear revenue / ASP US$25.4 = pairs; / 1.3 pairs per customer")
    c.line("pers", "of which personalisers (Jibbitz buyers)", "M customers", lambda col, i: f"={col}{REF['cust'][1]}*{A['attach']}", total=None,
           note="x 30% personaliser share (Crocsultants estimate)")
    c.section("Net price per unit (V) - list price x net realisation, converted to USD")
    c.line("v_e2", "E2 net revenue per 10-charm bundle", "US$", lambda col, i: f"={A['e2_price_sgd']}/{A['fx_sgd']}*{A['net_real']}", total=None)
    c.line("v_x1", "X1 net revenue per starter kit", "US$", lambda col, i: f"={A['x1_price']}*{A['net_real']}", total=None)
    c.line("v_k1", "K1 net revenue per drop purchase", "US$", lambda col, i: f"={A['k1_charms']}*{A['k1_price']}*{A['net_real']}", total=None)
    c.line("v_c1", "C1 net revenue per custom charm", "US$", lambda col, i: f"={A['c1_price_sgd']}/{A['fx_sgd']}*{A['net_real']}", total=None)
    c.line("v_fp", "Full-price official charm net revenue per charm (displaced by E2)", "US$", lambda col, i: f"={A['fullprice_sgd']}/{A['fx_sgd']}*{A['net_real']}", total=None)
    c.line("v_e2c", "memo: E2 net revenue per bundle charm", "US$", lambda col, i: f"={col}{REF['v_e2'][1]}/{A['e2_charms']}", total=None)

    c.section("1. E2 Build-your-own bundles + value tier (fixes RC3a; levers A, V)")
    c.line("e2_cov", "Coverage: share of APAC customers in live markets", "%", lambda col, i: f"={r('cov_E2', col)}", total=None, fmt="0.0%")
    c.line("e2_N", "N: customers in live markets", "M", lambda col, i: f"={col}{REF['cust'][1]}*{col}{REF['e2_cov'][1]}", total=None)
    c.line("e2_A", "A: share buying a bundle", "%", lambda col, i: f"={TS['e2_A'][i]}", total=None, fmt="0.00%")
    c.line("e2_F", "F: bundles per buyer per year", "x", lambda col, i: f"={A['e2_F']}", total=None)
    c.line("e2_units", "Bundles sold (after cross-initiative overlap)", "M bundles",
           lambda col, i: f"={col}{REF['e2_N'][1]}*{col}{REF['e2_A'][1]}*{col}{REF['e2_F'][1]}*(1-{A['overlap']})", fmt="#,##0.000")
    c.line("e2_ps", "Partner-market share of coverage", "%", lambda col, i: f"={r('ps_E2', col)}", total=None, fmt="0.0%")
    c.line("e2_rf", "Realisation factor (DTC = 1; partner markets at wholesale)", "x", lambda col, i: f"=1-{col}{REF['e2_ps'][1]}*(1-{A['whs_real']})", total=None, fmt="0.000")
    c.line("e2_gross", "Gross sales (x V x realisation)", "US$ M", lambda col, i: f"={col}{REF['e2_units'][1]}*{col}{REF['v_e2'][1]}*{col}{REF['e2_rf'][1]}")
    c.line("e2_dtc", "memo: DTC gross sales (own stores, Tmall/Douyin, TikTok Shop/Shopee, crocs.com)", "US$ M",
           lambda col, i: f"={col}{REF['e2_units'][1]}*{col}{REF['v_e2'][1]}*(1-{col}{REF['e2_ps'][1]})")
    c.line("e2_can", "Less: cannibalised full-price Jibbitz (bundle charms x unit rate x FULL-PRICE net per charm)", "US$ M",
           lambda col, i: f"={col}{REF['e2_units'][1]}*{A['e2_charms']}*{A['e2_cannib']}*{col}{REF['v_fp'][1]}*{col}{REF['e2_rf'][1]}",
           note="25% of bundle charms each displace a S$5.99 full-price charm = ~50% of E2 gross")
    c.line("e2_ero", "Less: price/mix erosion on baseline Jibbitz in E2-live markets", "US$ M",
           lambda col, i: f"={col}{REF['jib'][1]}*{col}{REF['e2_cov'][1]}*{A['e2_erosion']}")
    c.line("e2_net", "E2 net incremental revenue", "US$ M", lambda col, i: f"={col}{REF['e2_gross'][1]}-{col}{REF['e2_can'][1]}-{col}{REF['e2_ero'][1]}", bold=True)

    c.section("2. X1 Universal attachment standard + durability (fixes RC3b; levers N, F)")
    c.line("x1_cov", "Coverage: share of APAC customers in live markets", "%", lambda col, i: f"={r('cov_X1', col)}", total=None, fmt="0.0%")
    c.line("x1_N", "N: existing customers in live markets", "M", lambda col, i: f"={col}{REF['cust'][1]}*{col}{REF['x1_cov'][1]}", total=None)
    c.line("x1_A", "A: share of existing customers buying a kit", "%", lambda col, i: f"={TS['x1_A'][i]}", total=None, fmt="0.00%")
    c.line("x1_k_ex", "Kits sold to existing customers (x F, after overlap)", "M kits",
           lambda col, i: f"={col}{REF['x1_N'][1]}*{col}{REF['x1_A'][1]}*{A['x1_F_exist']}*(1-{A['overlap']})", fmt="#,##0.000")
    c.line("x1_newb", "N uplift: NEW non-clog buyers (bag/phone/sandal)", "M buyers",
           lambda col, i: f"={col}{REF['x1_N'][1]}*{TS['x1_new'][i]}", fmt="#,##0.000", note="Adds to N - people who do not wear clogs")
    c.line("x1_k_new", "Kits/add-ons sold to new non-clog buyers (x F)", "M kits",
           lambda col, i: f"={col}{REF['x1_newb'][1]}*{A['x1_F_new']}*(1-{A['overlap']})", fmt="#,##0.000")
    c.line("x1_ps", "Partner-market share of coverage", "%", lambda col, i: f"={r('ps_X1', col)}", total=None, fmt="0.0%")
    c.line("x1_rf", "Realisation factor (DTC = 1; partner markets at wholesale)", "x", lambda col, i: f"=1-{col}{REF['x1_ps'][1]}*(1-{A['whs_real']})", total=None, fmt="0.000")
    c.line("x1_gross_ex", "Gross sales - existing customers", "US$ M", lambda col, i: f"={col}{REF['x1_k_ex'][1]}*{col}{REF['v_x1'][1]}*{col}{REF['x1_rf'][1]}")
    c.line("x1_gross_new", "Gross sales - new non-clog buyers", "US$ M", lambda col, i: f"={col}{REF['x1_k_new'][1]}*{col}{REF['v_x1'][1]}*{col}{REF['x1_rf'][1]}")
    c.line("x1_dtc", "memo: DTC gross sales", "US$ M",
           lambda col, i: f"=({col}{REF['x1_k_ex'][1]}+{col}{REF['x1_k_new'][1]})*{col}{REF['v_x1'][1]}*(1-{col}{REF['x1_ps'][1]})")
    c.line("x1_gross", "Gross sales", "US$ M", lambda col, i: f"={col}{REF['x1_gross_ex'][1]}+{col}{REF['x1_gross_new'][1]}")
    c.line("x1_can", "Less: cannibalised existing charm/bag-charm sales (existing stream only)", "US$ M",
           lambda col, i: f"={col}{REF['x1_gross_ex'][1]}*{A['x1_cannib']}")
    c.line("x1_net", "X1 net incremental revenue", "US$ M", lambda col, i: f"={col}{REF['x1_gross'][1]}-{col}{REF['x1_can'][1]}", bold=True)

    c.section("3. K1 3-stream drop calendar + K2 community voting / Creator Lab (fixes RC2; levers F, A, V)")
    c.line("k1_cov", "Coverage: share of APAC customers in live markets", "%", lambda col, i: f"={r('cov_K1', col)}", total=None, fmt="0.0%")
    c.line("k1_N", "N: personalisers in live markets", "M", lambda col, i: f"={col}{REF['pers'][1]}*{col}{REF['k1_cov'][1]}", total=None)
    c.line("k1_A", "A: share buying >=1 drop", "%", lambda col, i: f"={TS['k1_A'][i]}", total=None, fmt="0.00%")
    c.line("k1_F", "F: drop purchases per buyer (1 + repeat rate x extra)", "x", lambda col, i: f"=1+{TS['k1_repeat'][i]}*{A['k1_extra']}", total=None)
    c.line("k1_p", "Drop purchases (after overlap)", "M purchases",
           lambda col, i: f"={col}{REF['k1_N'][1]}*{col}{REF['k1_A'][1]}*{col}{REF['k1_F'][1]}*(1-{A['overlap']})", fmt="#,##0.000")
    c.line("k1_units", "Drop charms sold", "M charms", lambda col, i: f"={col}{REF['k1_p'][1]}*{A['k1_charms']}", fmt="#,##0.000")
    c.line("k1_ps", "Partner-market share of coverage", "%", lambda col, i: f"={r('ps_K1', col)}", total=None, fmt="0.0%")
    c.line("k1_rf", "Realisation factor (DTC = 1; partner markets at wholesale)", "x", lambda col, i: f"=1-{col}{REF['k1_ps'][1]}*(1-{A['whs_real']})", total=None, fmt="0.000")
    c.line("k1_gross", "Gross sales (x V x realisation)", "US$ M", lambda col, i: f"={col}{REF['k1_p'][1]}*{col}{REF['v_k1'][1]}*{col}{REF['k1_rf'][1]}")
    c.line("k1_dtc", "memo: DTC gross sales", "US$ M", lambda col, i: f"={col}{REF['k1_p'][1]}*{col}{REF['v_k1'][1]}*(1-{col}{REF['k1_ps'][1]})")
    c.line("k1_can", "Less: cannibalised baseline Jibbitz", "US$ M", lambda col, i: f"={col}{REF['k1_gross'][1]}*{A['k1_cannib']}")
    c.line("k1_net", "K1/K2 net incremental revenue", "US$ M", lambda col, i: f"={col}{REF['k1_gross'][1]}-{col}{REF['k1_can'][1]}", bold=True)

    c.section("4. C1 Design-your-own Jibbitz: T1 studios / T2 charm bars / T3 pop-ups / online + AI Charm Studio (fixes RC1; levers A, V)")
    c.line("t1_op", "T1 operating studio-years", "units", lambda col, i: f"={r('t1_op_tot', col)}", fmt="0.0")
    c.line("t1_tx", "T1 custom transactions (tx/day x days x maturity)", "M tx",
           lambda col, i: f"={col}{REF['t1_op'][1]}*{A['t1_tx_day']}*{A['days']}*{TS['c1_mat'][i]}/10^6", fmt="#,##0.0000")
    c.line("t2_op", "T2 operating bar-years", "units", lambda col, i: f"={r('t2_op_tot', col)}", fmt="0.0")
    c.line("t2_tx", "T2 custom transactions", "M tx",
           lambda col, i: f"={col}{REF['t2_op'][1]}*{A['t2_tx_day']}*{A['days']}*{TS['c1_mat'][i]}/10^6", fmt="#,##0.0000")
    c.line("t3_d", "T3 event days", "days", lambda col, i: f"={r('t3_days_tot', col)}", fmt="0")
    c.line("t3_tx", "T3 custom transactions", "M tx", lambda col, i: f"={col}{REF['t3_d'][1]}*{A['t3_tx_day']}/10^6", fmt="#,##0.0000")
    c.line("onl_cov", "Online custom coverage (live markets)", "%", lambda col, i: f"={r('cov_C1 online', col)}", total=None, fmt="0.0%")
    c.line("onl_N", "N: customers in online-live markets", "M", lambda col, i: f"={col}{REF['cust'][1]}*{col}{REF['onl_cov'][1]}", total=None)
    c.line("onl_A", "A: share ordering online custom", "%", lambda col, i: f"={TS['c1_onl_A'][i]}", total=None, fmt="0.00%")
    c.line("onl_o", "Online custom orders (x F)", "M orders",
           lambda col, i: f"={col}{REF['onl_N'][1]}*{col}{REF['onl_A'][1]}*{A['c1_online_F']}", fmt="#,##0.0000")
    c.line("c1_charms", "Custom charms sold (after overlap)", "M charms",
           lambda col, i: (f"=(({col}{REF['t1_tx'][1]}+{col}{REF['t2_tx'][1]}+{col}{REF['t3_tx'][1]})*{A['c1_charms_tx']}"
                           f"+{col}{REF['onl_o'][1]}*{A['c1_charms_online']})*(1-{A['overlap']})"), fmt="#,##0.000")
    c.line("c1_gross", "Custom charm gross sales (x V)", "US$ M", lambda col, i: f"={col}{REF['c1_charms'][1]}*{col}{REF['v_c1'][1]}")
    c.line("c1_onl_gross", "  memo: of which online custom", "US$ M",
           lambda col, i: f"={col}{REF['onl_o'][1]}*{A['c1_charms_online']}*(1-{A['overlap']})*{col}{REF['v_c1'][1]}")
    c.line("c1_can", "Less: cannibalised baseline Jibbitz", "US$ M", lambda col, i: f"={col}{REF['c1_gross'][1]}*{A['c1_cannib']}")
    c.line("c1_net", "C1 custom-charm net incremental revenue", "US$ M",
           lambda col, i: f"={col}{REF['c1_gross'][1]}-{col}{REF['c1_can'][1]}", bold=True)
    c.line("c1_store", "T1 studio halo: incremental core-store sales (footwear, standard Jibbitz) = sqm x density x incremental share", "US$ M",
           lambda col, i: f"=SUMPRODUCT({mr_roll('t1op', col)},Costs!$B$5:$B$11)*{A['t1_density']}*{A['t1_incr']}/10^6",
           note="NOT personalisation revenue; reported separately. Scaled by studio sqm.", bold=True)

    c.section("Summary - net incremental revenue and sanity checks")
    c.line("s_e2", "1. E2 Build-your-own bundles", "US$ M", lambda col, i: f"={col}{REF['e2_net'][1]}")
    c.line("s_x1", "2. X1 Universal attachment standard", "US$ M", lambda col, i: f"={col}{REF['x1_net'][1]}")
    c.line("s_k1", "3. K1/K2 Drops + community voting / Creator Lab", "US$ M", lambda col, i: f"={col}{REF['k1_net'][1]}")
    c.line("s_c1", "4a. C1 Design-your-own Jibbitz - custom charms (studios + online)", "US$ M", lambda col, i: f"={col}{REF['c1_net'][1]}")
    c.line("s_halo", "4b. C1 T1 studio halo store sales (footwear/core, not personalisation)", "US$ M", lambda col, i: f"={col}{REF['c1_store'][1]}")
    c.line("s_tot", "Total net incremental revenue", "US$ M",
           lambda col, i: f"=SUM({col}{REF['s_e2'][1]}:{col}{REF['s_halo'][1]})", bold=True, key_fill=True)
    c.line("s_pers", "of which personalisation (charms, kits, bundles; excl. T1 halo)", "US$ M",
           lambda col, i: f"={col}{REF['s_tot'][1]}-{col}{REF['s_halo'][1]}", bold=True)
    c.line("s_gross", "memo: gross sales before cannibalisation", "US$ M",
           lambda col, i: f"={col}{REF['e2_gross'][1]}+{col}{REF['x1_gross'][1]}+{col}{REF['k1_gross'][1]}+{col}{REF['c1_gross'][1]}+{col}{REF['c1_store'][1]}")
    c.line("s_can", "memo: baseline Jibbitz cannibalised (incl. E2 price erosion)", "US$ M",
           lambda col, i: f"={col}{REF['e2_can'][1]}+{col}{REF['e2_ero'][1]}+{col}{REF['x1_can'][1]}+{col}{REF['k1_can'][1]}+{col}{REF['c1_can'][1]}")
    c.line("s_pct_jib", "Personalisation incremental (excl. T1 halo) as % of APAC Jibbitz baseline", "%",
           lambda col, i: f"={col}{REF['s_pers'][1]}/{col}{REF['jib'][1]}", total=f"=H{REF['s_pers'][1]}/SUM(E{REF['jib'][1]}:G{REF['jib'][1]})",
           fmt="0.0%", note="CEO sanity check: stay well below 100%")
    c.line("s_ns", "North star: APAC official personalisation revenue (baseline Jibbitz + personalisation incremental)", "US$ M",
           lambda col, i: f"={col}{REF['jib'][1]}+{col}{REF['s_pers'][1]}", total=None, base={"D": f"=D{REF['jib'][1]}"}, bold=True)
    c.line("s_ns_x", "North star vs FY2026 (category multiple)", "x", lambda col, i: f"={col}{REF['s_ns'][1]}/$D{REF['s_ns'][1]}", total=None, fmt="0.00x",
           note="Benchmark: China Crocs +64% (2024) / +30% (2025); NOT McKinsey personalisation-lift ranges")
    c.line("s_pct_rev", "Incremental as % of APAC Crocs Brand revenue baseline", "%",
           lambda col, i: f"={col}{REF['s_tot'][1]}/{col}{REF['rev'][1]}", total=f"=H{REF['s_tot'][1]}/SUM(E{REF['rev'][1]}:G{REF['rev'][1]})", fmt="0.0%")
    c.line("s_newb", "New non-clog buyers added (X1)", "M buyers", lambda col, i: f"={col}{REF['x1_newb'][1]}", total=None, fmt="#,##0.000")
    c.line("s_charms", "Total incremental charm units (bundles + kits + drops + custom)", "M charms",
           lambda col, i: (f"={col}{REF['e2_units'][1]}*{A['e2_charms']}+({col}{REF['x1_k_ex'][1]}+{col}{REF['x1_k_new'][1]})*{A['x1_charms_kit']}"
                           f"+{col}{REF['k1_units'][1]}+{col}{REF['c1_charms'][1]}"), fmt="#,##0.00")
    setw(ws, {"A": 66, "B": 13, "C": 11, "D": 11, "E": 11, "F": 11, "G": 11, "H": 12, "I": 70})
    ws.freeze_panes = "C4"

    # ------------------------------------------------------------ Costs
    ws = wsC
    ws["A1"] = "Costs - COGS/gross profit, opex, capex, depreciation (US$ M unless stated)"
    ws["A1"].font = TITLE
    ws["A2"] = "Market cost matrix (pulled from the Assumptions register, converted to USD). Calculations below use SUMPRODUCT of rollout counts x this matrix."
    mcols = [("sqm", "B", "T1 sqm"), ("rent", "C", "T1 rent US$/sqm/mo"), ("fit", "D", "T1 fit-out US$/sqm"), ("wage", "E", "Wage floor US$/h"),
             (None, "F", "Loaded wage US$/h"), ("t3fee", "G", "T3 fee US$/day"), ("kol", "H", "KOL fee US$/post"), ("posts", "I", "KOL posts/yr"),
             ("impr", "J", "Paid impressions M/yr"), ("cpmx", "K", "CPM multiplier x")]
    hdr(ws, 4, ["Market"] + [m[2] for m in mcols])
    for i, m in enumerate(MKTS):
        rr = 5 + i
        ws.cell(row=rr, column=1, value=MKT_NAMES[m])
        for key, col, _ in mcols:
            if key is None:
                ws[f"{col}{rr}"] = f"=E{rr}*{A['loading']}"
            elif (key, m) in mkt_ref:
                ref, cur = mkt_ref[(key, m)]
                ws[f"{col}{rr}"] = f"={ref}" if cur == "-" else f"={ref}/{A[cur]}"
            else:
                ws[f"{col}{rr}"] = 0
            ws[f"{col}{rr}"].number_format = "#,##0.00"
    MX = {key: f"Costs!${col}$5:${col}$11" for key, col, _ in mcols if key}
    MX["loaded"] = "Costs!$F$5:$F$11"
    hdr(ws, 13, ["Line", "Unit", "", "", "2027", "2028", "2029", "3-yr total", "Logic / source"])
    c = Calc(ws, start=13)

    def mr(key_prefix, col):  # rollout range for a column
        return rng(f"{key_prefix}_{MKTS[0]}", f"{key_prefix}_{MKTS[-1]}", col)

    MC, MR, MS, MM, MK = MULT["C"], MULT["R"], MULT["S"], MULT["M"], MULT["K"]
    c.section("Gross profit by initiative (COGS incl. licensing royalties & creator revenue share; lost GP on cannibalised Jibbitz)")
    c.line("e2_cogs", "E2 COGS (bundles x charms x landed COGS, + obsolescence)", "US$ M",
           lambda col, i: f"={r('e2_units', col)}*{A['e2_charms']}*{A['charm_cogs']}*(1+{A['obs']})")
    c.line("e2_gp", "E2 gross profit (gross sales - COGS - cannibalised x Jibbitz GM - price erosion)", "US$ M",
           lambda col, i: f"={r('e2_gross', col)}-{col}{REF['e2_cogs'][1]}-{r('e2_can', col)}*{A['jib_gm']}-{r('e2_ero', col)}", bold=True)
    c.line("x1_cogs", "X1 COGS (kits x (carrier + 3 charms))", "US$ M",
           lambda col, i: f"=({r('x1_k_ex', col)}+{r('x1_k_new', col)})*({A['x1_carrier_cogs']}+{A['x1_charms_kit']}*{A['charm_cogs']})*(1+{A['obs']})")
    c.line("x1_gp", "X1 gross profit", "US$ M",
           lambda col, i: f"={r('x1_gross', col)}-{col}{REF['x1_cogs'][1]}-{r('x1_can', col)}*{A['jib_gm']}", bold=True)
    c.line("k1_cogs", "K1 COGS (charms x COGS / sell-through: unsold written off)", "US$ M",
           lambda col, i: f"={r('k1_units', col)}*{A['k1_cogs']}/{A['k1_st']}")
    c.line("k1_roy", "K1 licensing royalty = MAX(royalty on licensed sales, MG x ACTIVE licences (cumulative signings))", "US$ M",
           lambda col, i: f"=MAX({r('k1_gross', col)}*{A['k1_lic']}*{A['royalty']},SUM({TS['licences'][0]}:{TS['licences'][i]})*{A['mg']}/10^6)")
    c.line("k1_cr", "K1 creator revenue share (Creator Lab designs)", "US$ M",
           lambda col, i: f"={r('k1_gross', col)}*{A['k1_creator']}*{A['creator_rs']}")
    c.line("k1_gp", "K1/K2 gross profit", "US$ M",
           lambda col, i: f"={r('k1_gross', col)}-{col}{REF['k1_cogs'][1]}-{col}{REF['k1_roy'][1]}-{col}{REF['k1_cr'][1]}-{r('k1_can', col)}*{A['jib_gm']}", bold=True)
    c.line("c1_cogs", "C1 print variable cost (custom charms x cost per print)", "US$ M",
           lambda col, i: f"={r('c1_charms', col)}*{A['c1_print_cost']}")
    c.line("c1_roy", "C1 royalty on licensed elements", "US$ M", lambda col, i: f"={r('c1_gross', col)}*{A['c1_lic']}*{A['royalty']}")
    c.line("c1_art", "C1 local-artist revenue share", "US$ M", lambda col, i: f"={r('c1_gross', col)}*{A['c1_artist']}*{A['creator_rs']}")
    c.line("c1_gp", "C1 custom-charm gross profit", "US$ M",
           lambda col, i: (f"={r('c1_gross', col)}-{col}{REF['c1_cogs'][1]}-{col}{REF['c1_roy'][1]}"
                           f"-{col}{REF['c1_art'][1]}-{r('c1_can', col)}*{A['jib_gm']}"), bold=True)
    c.line("c1_scogs", "T1 halo COGS on incremental core-store sales (1 - Crocs Brand GM)", "US$ M",
           lambda col, i: f"={r('c1_store', col)}*(1-{A['crocs_gm']})")
    c.line("h_gp", "T1 halo gross profit", "US$ M", lambda col, i: f"={r('c1_store', col)}-{col}{REF['c1_scogs'][1]}", bold=True)
    c.line("gp_tot", "Total gross profit", "US$ M",
           lambda col, i: f"={col}{REF['e2_gp'][1]}+{col}{REF['x1_gp'][1]}+{col}{REF['k1_gp'][1]}+{col}{REF['c1_gp'][1]}+{col}{REF['h_gp'][1]}", bold=True, key_fill=True)

    c.section("Capex (scenario 'capex' multiplier applied)")
    c.line("cx_t1fit", "T1 fit-out (sqm x US$/sqm x (1+contingency))", "US$ M",
           lambda col, i: f"=SUMPRODUCT({mr('t1new', col)},{MX['sqm']},{MX['fit']})*(1+{A['t1_cont']})/10^6*{MK}", fmt="#,##0.000")
    c.line("cx_t1eq", "T1 print-bar equipment", "US$ M", lambda col, i: f"={r('t1_new_tot', col)}*{A['t1_equip']}/10^6*{MK}", fmt="#,##0.000")
    c.line("cx_t2fit", "T2 charm bar fit-out", "US$ M", lambda col, i: f"={r('t2_new_tot', col)}*{A['t2_fitout']}/10^6*{MK}", fmt="#,##0.000")
    c.line("cx_t2eq", "T2 print equipment", "US$ M", lambda col, i: f"={r('t2_new_tot', col)}*{A['t2_equip']}/10^6*{MK}", fmt="#,##0.000")
    c.line("cx_t3", "T3 pop-up kits", "US$ M", lambda col, i: f"={r('t3_kit_tot', col)}*{A['t3_kit']}/10^6*{MK}", fmt="#,##0.000")
    c.line("cx_tool", "X1 injection-mould tooling", "US$ M", lambda col, i: f"={TS['x1_tool'][i]}/10^6*{MK}", fmt="#,##0.000")
    c.line("cx_hub", "Online custom print hub", "US$ M", lambda col, i: f"={TS['hub_capex'][i]}/10^6*{MK}", fmt="#,##0.000")
    c.line("cx_plat", "Community & AI Charm Studio platform build", "US$ M", lambda col, i: f"={TS['plat_build'][i]}/10^6*{MK}", fmt="#,##0.000")
    c.line("cx_tot", "Total capex", "US$ M", lambda col, i: f"=SUM({col}{REF['cx_t1fit'][1]}:{col}{REF['cx_plat'][1]})", bold=True, fmt="#,##0.000", key_fill=True)
    c.line("cx_equip", "memo: equipment capex (T1 + T2 + T3)", "US$ M",
           lambda col, i: f"={col}{REF['cx_t1eq'][1]}+{col}{REF['cx_t2eq'][1]}+{col}{REF['cx_t3'][1]}+{col}{REF['cx_hub'][1]}", fmt="#,##0.000")
    c.cum("cum_equip", "memo: cumulative installed equipment", "cx_equip")
    c.line("cx_fit", "memo: fit-out capex (T1 + T2)", "US$ M", lambda col, i: f"={col}{REF['cx_t1fit'][1]}+{col}{REF['cx_t2fit'][1]}", fmt="#,##0.000")
    c.cum("cum_fit", "memo: cumulative fit-out", "cx_fit")
    c.cum("cum_tool", "memo: cumulative tooling", "cx_tool")
    c.cum("cum_plat", "memo: cumulative platform build", "cx_plat")

    c.section("Opex (scenario cost multipliers applied by category)")
    c.line("o_t1rent", "T1 rent + mall service charge (operating studio-years x sqm x rent x 12 x (1+svc))", "US$ M",
           lambda col, i: f"=SUMPRODUCT({mr('t1op', col)},{MX['sqm']},{MX['rent']})*12*(1+{A['t1_svc']})/10^6*{MR}", fmt="#,##0.000")
    c.line("o_t1staff", "T1 staff incl. art/design-student studio staff + manager", "US$ M",
           lambda col, i: f"=SUMPRODUCT({mr('t1op', col)},{MX['loaded']})*({A['t1_hours']}*{A['weeks']}+{A['fte_hours']}*{A['t1_mgr']})/10^6*{MS}", fmt="#,##0.000")
    c.line("o_t1oth", "T1 other opex (utilities, events, IT)", "US$ M", lambda col, i: f"={r('t1_op_tot', col)}*{A['t1_other']}/10^6*{MC}", fmt="#,##0.000")
    c.line("o_t2staff", "T2 dedicated charm-bar staff", "US$ M",
           lambda col, i: f"=SUMPRODUCT({mr('t2op', col)},{MX['loaded']})*{A['t2_hours']}*{A['weeks']}/10^6*{MS}", fmt="#,##0.000")
    c.line("o_t2space", "T2 host-store space (opportunity cost: sqm x market rent x 12)", "US$ M",
           lambda col, i: f"=SUMPRODUCT({mr('t2op', col)},{MX['rent']})*{A['t2_sqm']}*12/10^6*{MR}", fmt="#,##0.000",
           note="Displaced selling space charged at pro-rata rent")
    c.line("o_t3fee", "T3 pop-up space fees", "US$ M", lambda col, i: f"=SUMPRODUCT({mr('t3days', col)},{MX['t3fee']})/10^6*{MR}", fmt="#,##0.000")
    c.line("o_t3staff", "T3 pop-up staff", "US$ M", lambda col, i: f"=SUMPRODUCT({mr('t3days', col)},{MX['loaded']})*{A['t3_hours']}/10^6*{MS}", fmt="#,##0.000")
    c.line("o_t3log", "T3 logistics / travel", "US$ M", lambda col, i: f"={r('t3_days_tot', col)}*{A['t3_log']}/10^6*{MC}", fmt="#,##0.000")
    c.line("o_maint", "Equipment maintenance & ink", "US$ M", lambda col, i: f"={col}{REF['cum_equip'][1]}*{A['maint']}*{MC}", fmt="#,##0.000")
    c.line("o_studio", "Subtotal studio operations", "US$ M", lambda col, i: f"=SUM({col}{REF['o_t1rent'][1]}:{col}{REF['o_maint'][1]})", bold=True, fmt="#,##0.000")
    c.line("o_kol", "Creator 'inspiration looks' (micro-KOL posts in live markets)", "US$ M",
           lambda col, i: f"=SUMPRODUCT({mr('live_E2', col)},{MX['kol']},{MX['posts']})/10^6*{MM}", fmt="#,##0.000")
    c.line("o_paid", "Paid media for drops (impressions x CPM x market CPM multiplier)", "US$ M",
           lambda col, i: f"=SUMPRODUCT({mr('live_K1', col)},{MX['impr']},{MX['cpmx']})*{A['cpm_rmb']}/{A['fx_cny']}/1000*{MM}", fmt="#,##0.000",
           note="M impressions x 10^6/1000 x CPM / 10^6 = M impr x CPM / 1000")
    c.line("o_cac", "X1 acquisition of new non-clog buyers (new buyers x CAC)", "US$ M",
           lambda col, i: f"={r('x1_newb', col)}*{A['x1_cac']}*{MM}", fmt="#,##0.000")
    c.line("o_floor", "Brand marketing top-up to floor (% of net incremental revenue)", "US$ M",
           lambda col, i: f"=MAX(0,{A['mkt_floor']}*{r('s_tot', col)}*{MM}-({col}{REF['o_kol'][1]}+{col}{REF['o_paid'][1]}+{col}{REF['o_cac'][1]}))", fmt="#,##0.000")
    c.line("o_social", "Social-commerce channel costs on DTC GMV (creator commission + platform fee + commission)", "US$ M",
           lambda col, i: (f"=({r('e2_dtc', col)}*{A['e2_social']}+{r('x1_dtc', col)}*{A['x1_social']}+{r('k1_dtc', col)}*{A['k1_social']})"
                           f"/{A['net_real']}*({A['creator_comm']}+{A['platform_fee']}+{A['platform_comm']})*{MM}"), fmt="#,##0.000",
           note="Fees charged on GMV = net sales / net realisation")
    c.line("o_dtc", "DTC fulfilment, payment & customer service (E2/X1/K1, DTC volume only)", "US$ M",
           lambda col, i: f"=({r('e2_dtc', col)}+{r('x1_dtc', col)}+{r('k1_dtc', col)})*{A['dtc_var']}*{MC}", fmt="#,##0.000")
    c.line("o_returns", "Returns & refunds allowance (DTC E2/X1/K1 + online custom)", "US$ M",
           lambda col, i: f"=({r('e2_dtc', col)}+{r('x1_dtc', col)}+{r('k1_dtc', col)}+{r('c1_onl_gross', col)})*{A['returns']}*{MC}", fmt="#,##0.000")
    c.line("o_pay", "Payment & customer service on C1 in-store custom and T1 store sales", "US$ M",
           lambda col, i: f"=({r('c1_gross', col)}-{r('c1_onl_gross', col)}+{r('c1_store', col)})*{A['pay_fee']}*{MC}", fmt="#,##0.000")
    c.line("o_mkt", "Subtotal marketing, channel & fulfilment", "US$ M", lambda col, i: f"=SUM({col}{REF['o_kol'][1]}:{col}{REF['o_pay'][1]})", bold=True, fmt="#,##0.000")
    c.line("o_creator", "Creator Lab upfront fees", "US$ M", lambda col, i: f"={TS['creators'][i]}*{A['creator_fee']}/10^6*{MC}", fmt="#,##0.000")
    c.line("o_platrun", "Community & AI platform run cost", "US$ M", lambda col, i: f"={col}{REF['cum_plat'][1]}*{A['platform_run']}*{MC}", fmt="#,##0.000")
    c.line("o_ai", "AI Charm Studio inference", "US$ M",
           lambda col, i: (f"=({r('t1_tx', col)}+{r('t2_tx', col)}+{r('t3_tx', col)}+{r('onl_o', col)})*{A['ai_sessions']}*{A['ai_cost']}*{MC}"), fmt="#,##0.000")
    c.line("o_ship", "Online custom fulfilment", "US$ M", lambda col, i: f"={r('onl_o', col)}*{A['ship_cost']}*{MC}", fmt="#,##0.000")
    c.line("o_onlab", "Online custom print-hub labour", "US$ M",
           lambda col, i: f"={r('onl_o', col)}*{A['c1_charms_online']}*(1-{A['overlap']})*{A['online_lab']}*{MS}", fmt="#,##0.000")
    c.line("o_legal", "Legal/IP clearance, licensor approvals & content moderation", "US$ M", lambda col, i: f"={TS['legal_mod'][i]}/10^6*{MC}", fmt="#,##0.000")
    c.line("o_privrun", "Privacy & AI compliance run cost", "US$ M", lambda col, i: f"={A['priv_run']}/10^6*{MC}", fmt="#,##0.000")
    c.line("o_plat", "Subtotal community, creator, platform & compliance", "US$ M", lambda col, i: f"=SUM({col}{REF['o_creator'][1]}:{col}{REF['o_privrun'][1]})", bold=True, fmt="#,##0.000")
    c.line("o_x1prog", "X1 engineering & durability programme (one-off)", "US$ M",
           lambda col, i: (f"={A['x1_programme']}/10^6*{MC}" if i == 0 else "=0"), fmt="#,##0.000")
    c.line("o_priv1", "Privacy, minor-protection & genAI compliance set-up (one-off)", "US$ M",
           lambda col, i: (f"={A['priv_oneoff']}/10^6*{MC}" if i == 0 else "=0"), fmt="#,##0.000")
    c.line("o_x1sku", "X1 per-SKU testing", "US$ M", lambda col, i: f"={TS['x1_skus'][i]}*{A['x1_sku_cost']}/10^6*{MC}", fmt="#,##0.000")
    c.line("o_preopen", "T1 pre-opening (one-off)", "US$ M",
           lambda col, i: f"=({col}{REF['cx_t1fit'][1]}+{col}{REF['cx_t1eq'][1]})*{A['preopen']}", fmt="#,##0.000")
    c.line("o_team", "APAC personalisation team", "US$ M", lambda col, i: f"={TS['team_fte'][i]}*{A['team_cost']}/10^6*{MS}", fmt="#,##0.000")
    c.line("o_other", "Subtotal product development, one-offs & team", "US$ M",
           lambda col, i: f"=SUM({col}{REF['o_x1prog'][1]}:{col}{REF['o_team'][1]})", bold=True, fmt="#,##0.000")
    c.line("o_tot", "Total opex", "US$ M",
           lambda col, i: f"={col}{REF['o_studio'][1]}+{col}{REF['o_mkt'][1]}+{col}{REF['o_plat'][1]}+{col}{REF['o_other'][1]}", bold=True, fmt="#,##0.000", key_fill=True)
    c.line("o_oneoff", "memo: one-off opex counted as investment (X1 programme + compliance set-up + pre-opening)", "US$ M",
           lambda col, i: f"={col}{REF['o_x1prog'][1]}+{col}{REF['o_priv1'][1]}+{col}{REF['o_preopen'][1]}", fmt="#,##0.000")
    c.line("o_rentall", "memo: rent & space (T1 rent + T2 space + T3 fees)", "US$ M",
           lambda col, i: f"={col}{REF['o_t1rent'][1]}+{col}{REF['o_t2space'][1]}+{col}{REF['o_t3fee'][1]}", fmt="#,##0.000")
    c.line("o_mktonly", "memo: marketing & social-channel (KOL, paid, X1 CAC, floor top-up, social fees) - flexed by 'Mkt' multiplier", "US$ M",
           lambda col, i: f"={col}{REF['o_kol'][1]}+{col}{REF['o_paid'][1]}+{col}{REF['o_cac'][1]}+{col}{REF['o_floor'][1]}+{col}{REF['o_social'][1]}", fmt="#,##0.000")
    c.line("o_staffall", "memo: all staff (T1 + T2 + T3 + team)", "US$ M",
           lambda col, i: f"={col}{REF['o_t1staff'][1]}+{col}{REF['o_t2staff'][1]}+{col}{REF['o_t3staff'][1]}+{col}{REF['o_team'][1]}", fmt="#,##0.000")

    c.section("Depreciation (straight-line, full-year convention in year of spend)")
    c.line("d_fit", "Fit-out (life in years per Assumptions)", "US$ M", lambda col, i: f"={col}{REF['cum_fit'][1]}/{A['life_fitout']}", fmt="#,##0.000")
    c.line("d_eq", "Equipment & pop-up kits", "US$ M", lambda col, i: f"={col}{REF['cum_equip'][1]}/{A['life_equip']}", fmt="#,##0.000")
    c.line("d_tool", "X1 tooling", "US$ M", lambda col, i: f"={col}{REF['cum_tool'][1]}/{A['life_tool']}", fmt="#,##0.000")
    c.line("d_plat", "Platform software", "US$ M", lambda col, i: f"={col}{REF['cum_plat'][1]}/{A['life_soft']}", fmt="#,##0.000")
    c.line("d_tot", "Total depreciation", "US$ M", lambda col, i: f"=SUM({col}{REF['d_fit'][1]}:{col}{REF['d_plat'][1]})", bold=True, fmt="#,##0.000")
    setw(ws, {"A": 70, "B": 13, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 50, "J": 14})
    ws.freeze_panes = "B14"

    # ------------------------------------------------------------ P&L & Cash
    ws = wsP
    ws["A1"] = "P&L and cash - incremental contribution of the top 4 initiatives (US$ M, APAC)"
    ws["A1"].font = TITLE
    ws["A2"] = ("Contribution view: incremental to the 2026 baseline; excludes allocation of existing corporate overhead. "
                "Headline cash = after-tax unlevered free cash flow (EBITDA - tax on EBIT - change in NWC - capex), end-of-year, discounted at WACC + premium.")
    hdr(ws, 3, ["Line", "Unit", "", "", "2027", "2028", "2029", "3-yr total", "Notes"])
    c = Calc(ws, start=3)
    c.section("Revenue")
    for k, lab in [("s_e2", "1. E2 Build-your-own bundles"), ("s_x1", "2. X1 Universal attachment standard"),
                   ("s_k1", "3. K1/K2 Drops + community voting"), ("s_c1", "4a. C1 Design-your-own Jibbitz - custom charms"),
                   ("s_halo", "4b. C1 T1 studio halo store sales (footwear/core)")]:
        c.line("p_" + k, lab, "US$ M", lambda col, i, k=k: f"={r(k, col)}")
    c.line("p_rev", "Net incremental revenue", "US$ M", lambda col, i: f"=SUM({col}{REF['p_s_e2'][1]}:{col}{REF['p_s_halo'][1]})", bold=True, key_fill=True)
    c.line("p_pers", "of which personalisation (excl. T1 halo)", "US$ M", lambda col, i: f"={r('s_pers', col)}")
    c.line("p_pct", "Personalisation incremental as % of APAC Jibbitz baseline", "%", lambda col, i: f"={r('s_pct_jib', col)}", total=f"={r('s_pct_jib', 'H')}", fmt="0.0%")
    c.section("Gross profit")
    for k, lab in [("e2_gp", "1. E2"), ("x1_gp", "2. X1"), ("k1_gp", "3. K1/K2"), ("c1_gp", "4a. C1 custom charms"), ("h_gp", "4b. T1 halo store sales")]:
        c.line("p_" + k, lab, "US$ M", lambda col, i, k=k: f"={r(k, col)}")
    c.line("p_gp", "Gross profit", "US$ M", lambda col, i: f"=SUM({col}{REF['p_e2_gp'][1]}:{col}{REF['p_h_gp'][1]})", bold=True)
    c.line("p_gm", "Gross margin", "%", lambda col, i: f"=IFERROR({col}{REF['p_gp'][1]}/{col}{REF['p_rev'][1]},0)",
           total=f"=IFERROR(H{c.row-1}/H{REF['p_rev'][1]},0)", fmt="0.0%")
    c.line("p_cogs", "memo: COGS, royalties, creator share & lost Jibbitz margin", "US$ M", lambda col, i: f"={col}{REF['p_rev'][1]}-{col}{REF['p_gp'][1]}")
    c.section("Operating costs")
    c.line("p_o1", "Studio operations (T1 rent & staff, T2 staff & space, T3 fees & staff, maintenance)", "US$ M", lambda col, i: f"={r('o_studio', col)}")
    c.line("p_o2", "Marketing, social-commerce channel, DTC fulfilment, returns & payment", "US$ M", lambda col, i: f"={r('o_mkt', col)}")
    c.line("p_o3", "Community, Creator Lab, AI, platform, legal/moderation & compliance", "US$ M", lambda col, i: f"={r('o_plat', col)}")
    c.line("p_o4", "Product development, one-offs & APAC team", "US$ M", lambda col, i: f"={r('o_other', col)}")
    c.line("p_opex", "Total opex", "US$ M", lambda col, i: f"=SUM({col}{REF['p_o1'][1]}:{col}{REF['p_o4'][1]})", bold=True)
    c.line("p_ebitda", "EBITDA contribution", "US$ M", lambda col, i: f"={col}{REF['p_gp'][1]}-{col}{REF['p_opex'][1]}", bold=True, key_fill=True)
    c.line("p_em", "EBITDA contribution margin", "%", lambda col, i: f"=IFERROR({col}{REF['p_ebitda'][1]}/{col}{REF['p_rev'][1]},0)",
           total=f"=IFERROR(H{c.row-1}/H{REF['p_rev'][1]},0)", fmt="0.0%",
           note="Contribution before corporate overhead - not comparable with Crocs Brand segment operating margin")
    c.line("p_dep", "Depreciation", "US$ M", lambda col, i: f"={r('d_tot', col)}")
    c.line("p_ebit", "EBIT contribution", "US$ M", lambda col, i: f"={col}{REF['p_ebitda'][1]}-{col}{REF['p_dep'][1]}", bold=True)
    c.section("Cash")
    c.line("p_tax", "Tax on EBIT contribution (negative = group tax relief)", "US$ M", lambda col, i: f"={col}{REF['p_ebit'][1]}*{A['tax_rate']}")
    c.line("p_nwc", "Net working capital (closing)", "US$ M", lambda col, i: f"={col}{REF['p_rev'][1]}*{A['nwc_pct']}", total=None)
    c.line("p_dnwc", "Change in net working capital", "US$ M",
           lambda col, i: f"={col}{REF['p_nwc'][1]}" if i == 0 else f"={col}{REF['p_nwc'][1]}-{YC[i-1]}{REF['p_nwc'][1]}")
    c.line("p_capex", "Capex", "US$ M", lambda col, i: f"={r('cx_tot', col)}")
    c.line("p_pre", "memo: pre-tax, pre-NWC cash flow (EBITDA - capex)", "US$ M", lambda col, i: f"={col}{REF['p_ebitda'][1]}-{col}{REF['p_capex'][1]}")
    c.line("p_ncf", "Free cash flow (after tax, after NWC)", "US$ M",
           lambda col, i: f"={col}{REF['p_ebitda'][1]}-{col}{REF['p_tax'][1]}-{col}{REF['p_dnwc'][1]}-{col}{REF['p_capex'][1]}", bold=True)
    c.cum("p_cum", "Cumulative free cash flow", "p_ncf", fmt="#,##0.00")
    ws[f"A{REF['p_cum'][1]}"].font = BOLD
    for col in "ABCDEFGH":
        ws[f"{col}{REF['p_cum'][1]}"].fill = KEY_FILL
    c.section("Key metrics")
    rr = c.row
    cum = REF["p_cum"][1]
    metrics = [
        ("m_inv", "Total investment (capex + one-off opex), 3-yr", "US$ M", f"=H{REF['p_capex'][1]}+{r('o_oneoff', 'H')}", "#,##0.00"),
        ("m_ebitda", "Cumulative EBITDA contribution, 3-yr", "US$ M", f"=H{REF['p_ebitda'][1]}", "#,##0.00"),
        ("m_roi", "EBITDA-to-investment multiple, 3-yr (gross: cumulative EBITDA / total investment)", "x", f"=IFERROR(H{REF['p_ebitda'][1]}/H{rr},0)", "0.0x"),
        ("m_payback", "Payback year (first year cumulative free cash flow >= 0)", "year",
         f"=IF(E{cum}>=0,2027,IF(F{cum}>=0,2028,IF(G{cum}>=0,2029,\"After 2029\")))", "0"),
        ("m_peak", "Peak funding need (lowest cumulative free cash flow)", "US$ M", f"=MIN(0,E{cum}:G{cum})", "#,##0.00"),
        ("m_hurdle", "Hurdle rate (WACC + project premium)", "%", f"={A['wacc']}+{A['hurdle_prem']}", "0.0%"),
        ("m_npv", "NPV of 2027-29 after-tax free cash flow @ hurdle (no terminal value)", "US$ M", f"=NPV(H{rr+5},E{REF['p_ncf'][1]}:G{REF['p_ncf'][1]})", "#,##0.00"),
        ("m_npvw", "NPV of after-tax free cash flow @ Crocs WACC (no terminal value)", "US$ M", f"=NPV({A['wacc']},E{REF['p_ncf'][1]}:G{REF['p_ncf'][1]})", "#,##0.00"),
        ("m_npvpre", "memo: NPV of pre-tax, pre-NWC cash flow @ hurdle", "US$ M", f"=NPV(H{rr+5},E{REF['p_pre'][1]}:G{REF['p_pre'][1]})", "#,##0.00"),
        ("m_tv", "memo: PV of terminal value (2029 EBITDA - tax - depreciation as maintenance capex, 0% growth) - NOT in NPV", "US$ M",
         f"=(G{REF['p_ebitda'][1]}-G{REF['p_tax'][1]}-G{REF['p_dep'][1]})/H{rr+5}/(1+H{rr+5})^3", "#,##0.00"),
        ("m_cashx", "Net cash multiple (cumulative 2027-29 free cash flow / total investment)", "x", f"=IFERROR(G{cum}/H{rr},0)", "0.0x"),
        ("m_rev29", "2029 net incremental revenue (run-rate)", "US$ M", f"=G{REF['p_rev'][1]}", "#,##0.00"),
        ("m_pct29", "2029 incremental as % of APAC Jibbitz baseline", "%", f"=G{REF['p_pct'][1]}", "0.0%"),
        ("m_pctrev29", "2029 incremental as % of APAC Crocs Brand revenue", "%", f"={r('s_pct_rev', 'G')}", "0.0%"),
        ("m_em29", "2029 EBITDA contribution margin", "%", f"=G{REF['p_em'][1]}", "0.0%"),
        ("m_newb", "New non-clog buyers in 2029 (X1)", "M", f"={r('s_newb', 'G')}", "#,##0.000"),
        ("m_ns26", "North star FY2026: APAC official personalisation revenue", "US$ M", f"={r('s_ns', 'D')}", "#,##0.0"),
        ("m_ns29", "North star 2029: APAC official personalisation revenue", "US$ M", f"={r('s_ns', 'G')}", "#,##0.0"),
        ("m_nsx", "North star 2029 vs FY2026 (category multiple)", "x", f"={r('s_ns_x', 'G')}", "0.00x"),
        ("m_halo3", "T1 halo store sales in 3-yr revenue", "US$ M", f"=H{REF['p_s_halo'][1]}", "#,##0.00"),
    ]
    for key, lab, unit, f, fm in metrics:
        ws.cell(row=rr, column=1, value=lab).font = BOLD
        ws.cell(row=rr, column=2, value=unit)
        ws[f"H{rr}"] = f
        ws[f"H{rr}"].number_format = fm
        ws[f"H{rr}"].fill = KEY_FILL
        REF[key] = ("PnL_Cash", rr)
        rr += 1
    ws[f"I{REF['m_npv'][1]}"] = "Headline. After tax and NWC; 3 years only, no terminal value (see memo TV line)."
    ws[f"I{REF['m_roi'][1]}"] = "Gross multiple: one-off opex sits in both EBITDA and the denominator. Lead with NPV and peak funding instead."
    rr += 1
    # cost drivers ranking memo
    ws.cell(row=rr, column=1, value="3-yr cost drivers (for sensitivity selection)").font = BOLD
    rr += 1
    drivers = [("Staff (T1+T2+T3+team)", "o_staffall"), ("Marketing, channel, fulfilment, returns & payment", "o_mkt"), ("Capex", "cx_tot"), ("Rent & space (T1 rent + T2 space + T3 fees)", "o_rentall"),
               ("COGS, royalties & lost Jibbitz margin", None)]
    REF["drivers_first"] = ("PnL_Cash", rr)
    for lab, k in drivers:
        ws.cell(row=rr, column=1, value=lab)
        ws[f"H{rr}"] = f"={r(k, 'H')}" if k else f"=H{REF['p_cogs'][1]}"
        ws[f"H{rr}"].number_format = "#,##0.00"
        rr += 1
    # contribution by initiative (allocation memo; reconciles to EBITDA)
    c2 = Calc(ws, start=rr)
    c2.section("Contribution by initiative after directly attributable opex (memo; shared costs shown separately; reconciles to EBITDA)")
    FEES = f"({A['creator_comm']}+{A['platform_fee']}+{A['platform_comm']})"
    VAR = f"({A['dtc_var']}+{A['returns']})*{MC}"
    def soc(k, sh, col):
        return f"{r(k, col)}*{A[sh]}/{A['net_real']}*{FEES}*{MM}"
    c2.line("ci_e2", "1. E2 bundles: GP - DTC/returns - social fees - 50% of creator 'looks'", "US$ M",
            lambda col, i: f"={r('e2_gp', col)}-{r('e2_dtc', col)}*{VAR}-{soc('e2_dtc', 'e2_social', col)}-0.5*{r('o_kol', col)}")
    c2.line("ci_x1", "2. X1 attachment: GP - DTC/returns - social fees - acquisition - engineering & SKU tests", "US$ M",
            lambda col, i: f"={r('x1_gp', col)}-{r('x1_dtc', col)}*{VAR}-{soc('x1_dtc', 'x1_social', col)}-{r('o_cac', col)}-{r('o_x1prog', col)}-{r('o_x1sku', col)}")
    c2.line("ci_k1", "3. K1/K2 drops: GP - DTC/returns - social fees - paid media - 50% of creator 'looks' - Creator Lab fees", "US$ M",
            lambda col, i: f"={r('k1_gp', col)}-{r('k1_dtc', col)}*{VAR}-{soc('k1_dtc', 'k1_social', col)}-{r('o_paid', col)}-0.5*{r('o_kol', col)}-{r('o_creator', col)}")
    c2.line("ci_c1", "4. C1 (custom charms + T1 halo): GP - studio ops - payment - online fulfilment/labour/returns - AI - pre-opening", "US$ M",
            lambda col, i: (f"={r('c1_gp', col)}+{r('h_gp', col)}-{r('o_studio', col)}-{r('o_pay', col)}-{r('o_ship', col)}-{r('o_onlab', col)}"
                            f"-{r('o_ai', col)}-{r('o_preopen', col)}-{r('c1_onl_gross', col)}*{A['returns']}*{MC}"))
    c2.line("ci_sh", "Shared: APAC team, platform run, legal/IP & moderation, privacy/AI compliance, marketing floor top-up", "US$ M",
            lambda col, i: f"=-({r('o_team', col)}+{r('o_platrun', col)}+{r('o_legal', col)}+{r('o_privrun', col)}+{r('o_priv1', col)}+{r('o_floor', col)})")
    c2.line("ci_chk", "Check: sum - EBITDA contribution (must be 0)", "US$ M",
            lambda col, i: f"=ROUND(SUM({col}{REF['ci_e2'][1]}:{col}{REF['ci_sh'][1]})-{col}{REF['p_ebitda'][1]},6)")
    rr = c2.row + 1
    # chart
    ch = BarChart()
    ch.type = "col"
    ch.grouping = "stacked"
    ch.overlap = 100
    ch.title = "Net incremental revenue by initiative (US$ M)"
    from openpyxl.chart import Series
    for k, lab in [("p_s_e2", "E2 bundles"), ("p_s_x1", "X1 attachment"), ("p_s_k1", "K1/K2 drops"), ("p_s_c1", "C1 custom charms"), ("p_s_halo", "T1 halo store sales")]:
        s = Series(Reference(ws, min_col=5, max_col=7, min_row=REF[k][1], max_row=REF[k][1]), title=lab)
        ch.series.append(s)
    ch.set_categories(Reference(ws, min_col=5, max_col=7, min_row=3, max_row=3))
    ch.y_axis.title = "US$ M"
    ch.height, ch.width = 8, 16
    ws.add_chart(ch, "K4")
    setw(ws, {"A": 66, "B": 10, "C": 4, "D": 4, "E": 12, "F": 12, "G": 12, "H": 13, "I": 60})
    ws.freeze_panes = "B4"

    # ------------------------------------------------------------ Unit economics
    ws = wsU
    ws["A1"] = "Unit economics per studio format - steady state (mature throughput, full year), US$ k - feeds the stage gates"
    ws["A1"].font = TITLE
    ws["A2"] = "Same assumptions and scenario multipliers as the main model. Payback = upfront investment / annual contribution."
    cols = [("C", "T1", "CN", "T1 Flagship Studio - Shanghai (150 sqm)"), ("D", "T1", "JP", "T1 Flagship Studio - Tokyo (80 sqm)"),
            ("E", "T1", "KR", "T1 Flagship Studio - Seoul (120 sqm)"), ("F", "T1", "SG", "T1 Flagship Studio - Singapore (100 sqm)"),
            ("G", "T2", "CN", "T2 Charm Bar - China"), ("H", "T2", "SG", "T2 Charm Bar - Singapore"),
            ("I", "T3", "CN", "T3 pop-up kit - China (per kit-year)"), ("J", "T3", "SG", "T3 pop-up kit - Singapore (per kit-year)")]
    hdr(ws, 4, ["Line", "Unit"] + [x[3] for x in cols])
    ws.row_dimensions[4].height = 45
    MROW = {m: 5 + i for i, m in enumerate(MKTS)}
    vc1 = f"Revenue!$E${REF['v_c1'][1]}"
    lines = []

    def U(label, unit, fn, fm="#,##0.0", bold=False, key=None):
        rr = 5 + len(lines)
        ws.cell(row=rr, column=1, value=label)
        ws.cell(row=rr, column=2, value=unit)
        for col, fmt_, m, _ in cols:
            v = fn(fmt_, m, col, rr)
            ws[f"{col}{rr}"] = v
            ws[f"{col}{rr}"].number_format = fm
            if bold:
                ws[f"{col}{rr}"].font = BOLD
        if bold:
            ws.cell(row=rr, column=1).font = BOLD
        lines.append(label)
        if key:
            REF[key] = ("Unit_Economics", rr)
        return rr

    mrow = lambda m: MROW[m]
    u_capex = U("Capex (fit-out incl. contingency + equipment / kit)", "US$ k",
                lambda f, m, col, rr: (f"=(Costs!$B${mrow(m)}*Costs!$D${mrow(m)}*(1+{A['t1_cont']})+{A['t1_equip']})/1000*{MK}" if f == "T1" else
                                       f"=({A['t2_fitout']}+{A['t2_equip']})/1000*{MK}" if f == "T2" else f"={A['t3_kit']}/1000*{MK}"))
    u_pre = U("Pre-opening (one-off)", "US$ k", lambda f, m, col, rr: f"={col}{u_capex}*{A['preopen']}" if f == "T1" else "=0")
    u_inv = U("Upfront investment", "US$ k", lambda f, m, col, rr: f"={col}{u_capex}+{col}{u_pre}", bold=True)
    u_tx = U("Custom-charm transactions per year", "tx", lambda f, m, col, rr: (f"={A['t1_tx_day']}*{A['days']}" if f == "T1" else
                                                                                 f"={A['t2_tx_day']}*{A['days']}" if f == "T2" else f"={A['t3_tx_day']}*{A['t3_days_kit']}"), fm="#,##0")
    u_cg = U("Custom charm gross sales", "US$ k", lambda f, m, col, rr: f"={col}{u_tx}*{A['c1_charms_tx']}*{vc1}/1000")
    u_can = U("Less: cannibalised baseline Jibbitz", "US$ k", lambda f, m, col, rr: f"={col}{u_cg}*{A['c1_cannib']}")
    u_st = U("T1 halo: incremental core-store sales (sqm x density x incremental share)", "US$ k",
             lambda f, m, col, rr: f"=Costs!$B${mrow(m)}*{A['t1_density']}*{A['t1_incr']}/1000" if f == "T1" else "=0")
    u_rev = U("Net incremental revenue", "US$ k", lambda f, m, col, rr: f"={col}{u_cg}-{col}{u_can}+{col}{u_st}", bold=True)
    u_gp = U("Gross profit (after print cost, royalty, artist share, lost Jibbitz GM)", "US$ k",
             lambda f, m, col, rr: (f"={col}{u_cg}-{col}{u_tx}*{A['c1_charms_tx']}*{A['c1_print_cost']}/1000-{col}{u_cg}*({A['c1_lic']}*{A['royalty']}+{A['c1_artist']}*{A['creator_rs']})"
                                    f"-{col}{u_can}*{A['jib_gm']}+{col}{u_st}*{A['crocs_gm']}"))
    u_rent = U("Rent + service charge / host-store space cost / event fee", "US$ k",
               lambda f, m, col, rr: (f"=Costs!$B${mrow(m)}*Costs!$C${mrow(m)}*12*(1+{A['t1_svc']})/1000*{MR}" if f == "T1" else
                                      f"={A['t2_sqm']}*Costs!$C${mrow(m)}*12/1000*{MR}" if f == "T2" else f"=Costs!$G${mrow(m)}*{A['t3_days_kit']}/1000*{MR}"))
    u_staff = U("Staff (loaded)", "US$ k", lambda f, m, col, rr: (f"=Costs!$F${mrow(m)}*({A['t1_hours']}*{A['weeks']}+{A['fte_hours']}*{A['t1_mgr']})/1000*{MS}" if f == "T1" else
                                                                  f"=Costs!$F${mrow(m)}*{A['t2_hours']}*{A['weeks']}/1000*{MS}" if f == "T2" else
                                                                  f"=Costs!$F${mrow(m)}*{A['t3_hours']}*{A['t3_days_kit']}/1000*{MS}"))
    u_oth = U("Other opex, maintenance & ink, AI inference, logistics, payment fees", "US$ k",
              lambda f, m, col, rr: (f"={A['t1_other']}/1000*{MC}+{A['t1_equip']}*{A['maint']}/1000*{MC}+{col}{u_tx}*{A['ai_sessions']}*{A['ai_cost']}/1000+({col}{u_cg}+{col}{u_st})*{A['pay_fee']}*{MC}" if f == "T1" else
                                     f"={A['t2_equip']}*{A['maint']}/1000*{MC}+{col}{u_tx}*{A['ai_sessions']}*{A['ai_cost']}/1000+{col}{u_cg}*{A['pay_fee']}*{MC}" if f == "T2" else
                                     f"=({A['t3_log']}*{A['t3_days_kit']}+{A['t3_kit']}*{A['maint']})/1000*{MC}+{col}{u_tx}*{A['ai_sessions']}*{A['ai_cost']}/1000+{col}{u_cg}*{A['pay_fee']}*{MC}"))
    u_con = U("Annual contribution (steady state)", "US$ k", lambda f, m, col, rr: f"={col}{u_gp}-{col}{u_rent}-{col}{u_staff}-{col}{u_oth}", bold=True, key="u_con")
    U("memo: contribution from custom charms alone (excl. T1 halo GP)", "US$ k", lambda f, m, col, rr: f"={col}{u_con}-{col}{u_st}*{A['crocs_gm']}", key="u_con_x")
    U("Contribution margin", "%", lambda f, m, col, rr: f"=IFERROR({col}{u_con}/{col}{u_rev},0)", fm="0.0%")
    U("Payback (months)", "months", lambda f, m, col, rr: f"=IF({col}{u_con}>0,{col}{u_inv}/{col}{u_con}*12,\"No payback\")", fm="0.0", bold=True, key="u_pb")
    U("Break-even custom transactions per day (T1/T2) or per event day (T3)", "tx/day",
      lambda f, m, col, rr: (f"=IFERROR(({col}{u_rent}+{col}{u_staff}+{col}{u_oth}-{col}{u_st}*{A['crocs_gm']})/(({col}{u_gp}-{col}{u_st}*{A['crocs_gm']})/{col}{u_tx})/"
                             + (f"{A['days']}" if f != "T3" else f"{A['t3_days_kit']}") + ",0)"), fm="0.0")
    rr = 5 + len(lines) + 1
    gates = ["Stage-gate KPIs (end-2027 gate, review before each T1):",
             "1. T1 Shanghai: break-even needs ~79 custom tx/day (mature plan 80) -> it is a brand-experience flagship, not a profit centre; gate = >= 48 tx/day in Q4 2027 and >= 70 by month 12.",
             "2. T2 bars: no T2 is P&L-positive once host-store space is costed; approve more bars only on host-store attach/basket uplift (>= 4% of store transactions incl. a custom charm).",
             "3. Cannibalisation: full-price Jibbitz sell-through in pilot stores not more than 5 pts below control stores (E2 & C1).",
             "4. Repeat: 12-month repeat of drop/custom buyers >= 25%; X1 kit return/breakage rate < 2%.",
             "5. JP/KR/SG T1s need ~160-170 tx/day to break even (2x Shanghai's mature rate): do not sign without a partner-operated or landlord-funded model (Build-A-Bear pattern)."]
    for g in gates:
        ws.cell(row=rr, column=1, value=g).font = BOLD if g.startswith("Stage") else Font()
        rr += 1
    setw(ws, {"A": 70, "B": 10, "C": 20, "D": 20, "E": 20, "F": 20, "G": 20, "H": 20, "I": 22, "J": 22})
    ws.freeze_panes = "C5"

    # ------------------------------------------------------------ Sensitivity
    ws = wsS
    ws["A1"] = "Sensitivity - Bear/Base/Bull and one-at-a-time +/-20% (live Excel What-If Data Table)"
    ws["A1"].font = TITLE
    ws["A2"] = ("The grid below is an Excel Data Table {=TABLE(,C4)} inserted by build_model.py through Excel. It recalculates live. "
                "Keep C4 = 0 for normal use (0 = follow the Cover scenario selector).")
    ws["A4"] = "Active sensitivity case (data-table input cell - keep 0)"
    ws["C4"] = 0
    ws["C4"].font = BLUE
    ws["C4"].fill = INP_FILL
    ws["A5"] = "Effective scenario index (1 Bear, 2 Base, 3 Bull)"
    labels = ["Adoption multiplier (A)", "Value/price multiplier (V)", "Rent cost multiplier", "Staff cost multiplier", "Marketing & social-channel multiplier", "Capex multiplier",
              "APAC baseline multiplier (B)"]
    case_first = 15
    ncases = 18
    for i, lab in enumerate(labels):
        ws.cell(row=6 + i, column=1, value=lab)
        colL = "DEFGHIJ"[i]
        ws[f"C{6+i}"] = f"=INDEX({colL}{case_first}:{colL}{case_first+ncases-1},MATCH($C$4,$A${case_first}:$A${case_first+ncases-1},0))"
        ws[f"C{6+i}"].number_format = "0.00x"
    ws["C5"] = f"=IF(INDEX(C{case_first}:C{case_first+ncases-1},MATCH($C$4,$A${case_first}:$A${case_first+ncases-1},0))=0,Cover!$C$7,INDEX(C{case_first}:C{case_first+ncases-1},MATCH($C$4,$A${case_first}:$A${case_first+ncases-1},0)))"
    hdr(ws, 14, ["Case ID", "Case", "Scenario (0=Cover,1 Bear,2 Base,3 Bull)", "A mult", "V mult", "Rent mult", "Staff mult", "Mkt mult", "Capex mult", "APAC base mult"])
    cases = [(0, "Live (follows Cover selector)", 0, 1, 1, 1, 1, 1, 1, 1),
             (1, "Bear scenario", 1, 1, 1, 1, 1, 1, 1, 1), (2, "Base scenario", 2, 1, 1, 1, 1, 1, 1, 1), (3, "Bull scenario", 3, 1, 1, 1, 1, 1, 1, 1),
             (4, "Adoption (A) -20%", 2, 0.8, 1, 1, 1, 1, 1, 1), (5, "Adoption (A) +20%", 2, 1.2, 1, 1, 1, 1, 1, 1),
             (6, "Value per transaction (V) -20%", 2, 1, 0.8, 1, 1, 1, 1, 1), (7, "Value per transaction (V) +20%", 2, 1, 1.2, 1, 1, 1, 1, 1),
             (8, "Staff cost +20%", 2, 1, 1, 1, 1.2, 1, 1, 1), (9, "Staff cost -20%", 2, 1, 1, 1, 0.8, 1, 1, 1),
             (10, "Marketing & social-channel cost +20%", 2, 1, 1, 1, 1, 1.2, 1, 1), (11, "Marketing & social-channel cost -20%", 2, 1, 1, 1, 1, 0.8, 1, 1),
             (12, "Rent & space cost +20%", 2, 1, 1, 1.2, 1, 1, 1, 1), (13, "Rent & space cost -20%", 2, 1, 1, 0.8, 1, 1, 1, 1),
             (14, "Capex +20%", 2, 1, 1, 1, 1, 1, 1.2, 1), (15, "Capex -20%", 2, 1, 1, 1, 1, 1, 0.8, 1),
             (16, "APAC baseline -10%", 2, 1, 1, 1, 1, 1, 1, 0.9), (17, "APAC baseline +10%", 2, 1, 1, 1, 1, 1, 1, 1.1)]
    for i, cs in enumerate(cases):
        for j, v in enumerate(cs):
            cc = ws.cell(row=case_first + i, column=1 + j, value=v)
            if j >= 2:
                cc.font = BLUE
                cc.fill = INP_FILL
    # data table
    dt_top = 36
    outs = [("3-yr net revenue (US$ M)", f"={q('PnL_Cash')}!H{REF['p_rev'][1]}", "#,##0.0"),
            ("2029 net revenue (US$ M)", f"={q('PnL_Cash')}!G{REF['p_rev'][1]}", "#,##0.0"),
            ("2029 personalisation % of APAC Jibbitz", f"={q('PnL_Cash')}!H{REF['m_pct29'][1]}", "0.0%"),
            ("3-yr EBITDA contribution (US$ M)", f"={q('PnL_Cash')}!H{REF['p_ebitda'][1]}", "#,##0.0"),
            ("Cumulative FCF 2029 (US$ M)", f"={q('PnL_Cash')}!G{REF['p_cum'][1]}", "#,##0.0"),
            ("NPV after tax @ hurdle (US$ M)", f"={q('PnL_Cash')}!H{REF['m_npv'][1]}", "#,##0.0"),
            ("EBITDA / investment (x)", f"={q('PnL_Cash')}!H{REF['m_roi'][1]}", "0.0x"),
            ("Payback year", f"={q('PnL_Cash')}!H{REF['m_payback'][1]}", "0"),
            ("Peak funding (US$ M)", f"={q('PnL_Cash')}!H{REF['m_peak'][1]}", "#,##0.0"),
            ("Net cash multiple (x)", f"={q('PnL_Cash')}!H{REF['m_cashx'][1]}", "0.0x")]
    ws.cell(row=dt_top - 1, column=1, value="Outputs by case (Data Table)").font = BOLD
    hdr(ws, dt_top - 1, ["Case", "Case ID"] + [o[0] for o in outs], start_col=1)
    ws.row_dimensions[dt_top - 1].height = 45
    ws.cell(row=dt_top, column=1, value="(live model, current case)")
    for j, (lab, f, fm) in enumerate(outs):
        cc = ws.cell(row=dt_top, column=3 + j, value=f)
        cc.number_format = fm
    for i in range(1, ncases):
        rr = dt_top + i
        ws.cell(row=rr, column=1, value=f"=VLOOKUP(B{rr},$A${case_first}:$B${case_first+ncases-1},2,FALSE)")
        ws.cell(row=rr, column=2, value=i)
        for j, (lab, f, fm) in enumerate(outs):
            ws.cell(row=rr, column=3 + j).number_format = fm
    dt_range = f"B{dt_top}:{get_column_letter(2 + len(outs))}{dt_top + ncases - 1}"
    REF["dt_base_row"] = ("Sensitivity", dt_top + 2)
    REF["dt_top"] = ("Sensitivity", dt_top)
    # tornado
    tt = dt_top + ncases + 2
    ws.cell(row=tt, column=1, value="One-at-a-time +/-20% - impact on NPV @ hurdle and 3-yr EBITDA vs Base (US$ M)").font = BOLD
    hdr(ws, tt + 1, ["Driver", "", "NPV low case", "NPV high case", "NPV swing", "EBITDA low case", "EBITDA high case", "EBITDA swing"])
    pairs = [("Adoption (A) -/+20%", 4, 5), ("Value per transaction (V) -/+20%", 6, 7), ("Staff cost +/-20%", 8, 9),
             ("Marketing & social-channel cost +/-20%", 10, 11), ("Rent & space cost +/-20%", 12, 13), ("Capex +/-20%", 14, 15),
             ("APAC baseline (APAC share of International) -/+10%", 16, 17)]
    npv_col = get_column_letter(3 + 5)
    eb_col = get_column_letter(3 + 3)
    for i, (lab, lo, hi) in enumerate(pairs):
        rr = tt + 2 + i
        ws.cell(row=rr, column=1, value=lab)
        ws[f"C{rr}"] = f"={npv_col}{dt_top + lo}"
        ws[f"D{rr}"] = f"={npv_col}{dt_top + hi}"
        ws[f"E{rr}"] = f"=ABS(D{rr}-C{rr})"
        ws[f"F{rr}"] = f"={eb_col}{dt_top + lo}"
        ws[f"G{rr}"] = f"={eb_col}{dt_top + hi}"
        ws[f"H{rr}"] = f"=ABS(G{rr}-F{rr})"
        for col in "CDEFGH":
            ws[f"{col}{rr}"].number_format = "#,##0.00"
    rr = tt + 2 + len(pairs) + 1
    ws.cell(row=rr, column=1, value="Check: data-table Base row NPV = live model NPV (when Cover = Base)").font = BOLD
    ws[f"C{rr}"] = f"=IF(Cover!$C$6=\"Base\",IF(ABS({npv_col}{dt_top+2}-{npv_col}{dt_top})<0.0001,\"OK\",\"MISMATCH\"),\"n/a (Cover not Base)\")"
    REF["dt_check"] = ("Sensitivity", rr)
    setw(ws, {"A": 46, "B": 30, "C": 18, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14, "J": 14, "K": 14, "L": 14})

    # ------------------------------------------------------------ Cover
    ws = cover
    ws["A1"] = "Crocs Beyond - APAC Personalisation 2027-2029: Phase 3 'Deliver' financial model"
    ws["A1"].font = Font(bold=True, size=16, color="1F4E78")
    ws["A2"] = "Crocsultants | The Next Expression 2027 | built 18 Dec 2026 | US$ | public sources only"
    ws["A4"] = "Purpose"
    ws["A4"].font = BOLD
    ws["B4"] = ("Costs and sizes the top 4 ranked initiatives (E2 bundles, X1 attachment standard, K1/K2 drops + community voting, "
                "C1 design-your-own Jibbitz via T1/T2/T3 studios + online + AI Charm Studio) on the 2027 Pilot -> 2028 Scale -> 2029 Platform roadmap.")
    ws["B4"].alignment = WRAP
    ws.merge_cells("B4:H4")
    ws.row_dimensions[4].height = 45
    ws["A6"] = "Scenario selector"
    ws["A6"].font = BOLD
    ws["C6"] = "Base"
    ws["C6"].font = Font(bold=True, color="0000FF")
    ws["C6"].fill = INP_FILL
    dv = DataValidation(type="list", formula1='"Bear,Base,Bull"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("C6")
    ws["D6"] = "<- choose Bear / Base / Bull (drives adoption, value and cost multipliers on Assumptions!A4:F12)"
    ws["A7"] = "Scenario index"
    ws["C7"] = '=MATCH(C6,{"Bear","Base","Bull"},0)'
    ws["A9"] = "Key outputs (live)"
    ws["A9"].font = BOLD
    hdr(ws, 10, ["Metric", "", "2027", "2028", "2029", "3-yr total"])
    P = q("PnL_Cash")
    key_rows = [("Net incremental revenue (US$ M)", "p_rev", "#,##0.0"), ("  E2 bundles", "p_s_e2", "#,##0.0"), ("  X1 attachment standard", "p_s_x1", "#,##0.0"),
                ("  K1/K2 drops + voting", "p_s_k1", "#,##0.0"), ("  C1 design-your-own: custom charms", "p_s_c1", "#,##0.0"),
                ("  C1 T1 studio halo store sales (footwear/core)", "p_s_halo", "#,##0.0"),
                ("Gross profit (US$ M)", "p_gp", "#,##0.0"), ("Opex (US$ M)", "p_opex", "#,##0.0"), ("EBITDA contribution (US$ M)", "p_ebitda", "#,##0.0"),
                ("Capex (US$ M)", "p_capex", "#,##0.00"), ("Free cash flow after tax & NWC (US$ M)", "p_ncf", "#,##0.0"),
                ("Cumulative free cash flow (US$ M)", "p_cum", "#,##0.0"),
                ("Personalisation incremental as % of APAC Jibbitz baseline", "p_pct", "0.0%")]
    rr = 11
    for lab, k, fm in key_rows:
        ws.cell(row=rr, column=1, value=lab)
        for j, col in enumerate(["C", "D", "E"]):
            ws[f"{col}{rr}"] = f"={P}!{YC[j]}{REF[k][1]}"
            ws[f"{col}{rr}"].number_format = fm
        if k != "p_cum":
            ws[f"F{rr}"] = f"={P}!H{REF[k][1]}"
            ws[f"F{rr}"].number_format = fm
        rr += 1
    rr += 1
    for lab, k, fm in [("NPV after tax & NWC @ hurdle, no terminal value (US$ M)", "m_npv", "#,##0.0"), ("Peak funding need (US$ M)", "m_peak", "#,##0.00"),
                       ("Payback year", "m_payback", "0"), ("Total investment, 3-yr (US$ M)", "m_inv", "#,##0.00"),
                       ("Net cash multiple (cum. FCF / investment)", "m_cashx", "0.0x"), ("EBITDA-to-investment multiple (gross)", "m_roi", "0.0x"),
                       ("Hurdle rate", "m_hurdle", "0.0%"), ("New non-clog buyers 2029 (M)", "m_newb", "#,##0.000"),
                       ("North star 2029: APAC official personalisation revenue (US$ M)", "m_ns29", "#,##0.0"), ("  vs FY2026 (x)", "m_nsx", "0.00x")]:
        ws.cell(row=rr, column=1, value=lab).font = BOLD
        ws[f"F{rr}"] = f"={P}!H{REF[k][1]}"
        ws[f"F{rr}"].number_format = fm
        ws[f"F{rr}"].fill = KEY_FILL
        rr += 1
    REF["cover_end"] = ("Cover", rr)
    rr += 1
    ws.cell(row=rr, column=1, value="APAC baseline (Crocsultants estimate)").font = BOLD
    hdr(ws, rr + 1, ["", "", "FY2025", "FY2026", "2027", "2028", "2029"])
    for j, (lab, k) in enumerate([("APAC Crocs Brand revenue (US$ M)", "rev"), ("APAC Jibbitz revenue (US$ M)", "jib")]):
        r_ = rr + 2 + j
        ws.cell(row=r_, column=1, value=lab)
        for col_src, col_dst in zip("CDEFG", "CDEFG"):
            ws[f"{col_dst}{r_}"] = f"=Revenue!{col_src}{REF[k][1]}"
            ws[f"{col_dst}{r_}"].number_format = "#,##0.0"
    rr += 5
    ws.cell(row=rr, column=1, value="How to use").font = BOLD
    howto = ["1. Change blue inputs only (Assumptions register column C, time-series C:E, Rollout counts/live factors, scenario multipliers). Everything else is a live formula.",
             "2. Pick Bear / Base / Bull in C6. Sensitivity sheet shows all cases side by side (live Data Table).",
             "3. Revenue sheet shows N x A x F x V per initiative; Costs sheet shows COGS/royalties, capex, opex, depreciation; PnL_Cash gives EBITDA, cash, ROI, NPV, payback.",
             "4. Unit_Economics gives capex, revenue, contribution and payback per T1/T2/T3 format = the stage-gate test.",
             "5. If Excel shows stale numbers: Formulas > Calculate Now (Ctrl+Alt+F9)."]
    for h in howto:
        rr += 1
        ws.cell(row=rr, column=1, value=h)
    rr += 2
    ws.cell(row=rr, column=1, value="Colour legend").font = BOLD
    rr += 1
    ws.cell(row=rr, column=1, value="Blue font on yellow = input").font = BLUE
    ws.cell(row=rr, column=1).fill = INP_FILL
    rr += 1
    ws.cell(row=rr, column=1, value="Black font = formula (do not overwrite)")
    rr += 1
    ws.cell(row=rr, column=1, value="Green fill = key output").fill = KEY_FILL
    rr += 2
    ws.cell(row=rr, column=1, value="Caveats").font = BOLD
    cav = ["* Public sources only. Every figure that is not directly sourced is tagged 'Crocsultants estimate' in the Assumptions register (column I) and in assumptions.csv.",
           "* APAC baseline is an ESTIMATE: Crocs has not reported an Asia Pacific segment since FY2022; it reports International (US$1,616.2M FY2025). APAC = 49% of International (range 45-55%), anchored on the last disclosed 46.7% (FY2022).",
           "* APAC Jibbitz baseline = APAC revenue x 8% global Jibbitz share (sourced). Crocs does not disclose regional Jibbitz sales, attach rate or charm gross margin.",
           "* Figures are incremental contribution before allocation of existing corporate overhead. NPV is after tax (25% blended) and working capital, 2027-29 only, no terminal value.",
           "* E2/X1/K1 are DTC-only in CN/JP/KR/SG; SEA4 and India are partner markets at 50% wholesale realisation. T1 halo footwear sales are shown separately from personalisation.",
           "* FX: wages and prices use 18 Dec 2026 spot; research rent and fit-out US$ figures were converted at planning FX and were not re-converted.",
           "* Scenario cost multipliers do not touch COGS, print cost or royalties.",
           "* Wuhan 'Crocs by You' (opened Sep 2026) is treated as existing business; it is the pilot evidence source, not counted as incremental.",
           "* AU/NZ is part of APAC but outside the 2027-29 roadmap; it is excluded from coverage (upside)."]
    for cv in cav:
        rr += 1
        ws.cell(row=rr, column=1, value=cv).alignment = Alignment(wrap_text=False)
    setw(ws, {"A": 48, "B": 4, "C": 12, "D": 12, "E": 12, "F": 14, "G": 12, "H": 12})

    wb.save(XLSX)

    # ------------------------------------------------------------ CSV register (main plan only; variants share the same inputs)
    if PLAN != "full":
        return dt_range
    with open(CSV, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["id", "parameter", "base_or_2027", "2028", "2029", "low", "high", "unit", "driver_type", "basis", "source", "url", "confidence", "used_in", "note"])
        for row_ in csv_rows:
            w.writerow(row_)
        for name, data in [("rollout_T1_new", T1_NEW), ("rollout_T2_new", T2_NEW), ("rollout_T3_event_days", T3_DAYS), ("rollout_T3_kits_new", T3_KITS)] + \
                          [(f"live_factor_{k.replace(' ', '_')}", v) for k, v in LIVE.items()]:
            for m in MKTS:
                v = data[m]
                w.writerow([f"{name}_{m}", f"{name.replace('_', ' ')} - {MKT_NAMES[m]}", v[0], v[1], v[2], "", "", "count / factor", "-", EST,
                            "Roadmap skeleton: 2027 CN pilot, 2028 JP/KR/SG, 2029 SEA + IN", "", "Medium", "Rollout", ""])
        for m in MKTS:
            w.writerow([f"stores_{m}", f"Company-operated Crocs stores end-2025 - {MKT_NAMES[m]}", STORES[m], "", "", "", "", "stores", "-", "Sourced",
                        "Crocs FY2025 Form 10-K store table", U_10K, "High", "Rollout check", ""])
    return dt_range


# ================================================================= Excel COM: data table + recalc
def excel_recalc(dt_range):
    ps = f"""
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
$xl.Visible = $false
try {{
  $wb = $xl.Workbooks.Open('{XLSX}')
  $ws = $wb.Worksheets.Item('Sensitivity')
  $m = [System.Reflection.Missing]::Value
  $null = $ws.Range('{dt_range}').Table($m, $ws.Range('C4'))
  $xl.CalculateFull()
  $wb.Save()
  $wb.Close($false)
  Write-Output 'EXCEL_OK'
}} finally {{
  $xl.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}}
"""
    res = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], capture_output=True, text=True, timeout=300)
    print(res.stdout.strip(), res.stderr.strip()[:2000])
    if "EXCEL_OK" not in res.stdout:
        raise RuntimeError("Excel recalculation failed")


# ================================================================= verify
ERRS = ("#REF!", "#DIV/0!", "#NAME?", "#VALUE!", "#N/A", "#NUM!", "#NULL!")


def verify():
    wb = load_workbook(XLSX, data_only=True)
    bad = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.strip() in ERRS:
                    bad.append(f"{ws.title}!{c.coordinate}={c.value}")
    assert not bad, f"Formula errors: {bad[:30]}"
    P = wb["PnL_Cash"]
    S = wb["Sensitivity"]
    none_cells = [c.coordinate for c in P["H"] if c.value is None and c.row in (REF["p_rev"][1], REF["m_npv"][1])]
    assert not none_cells, f"Missing cached values on PnL_Cash: {none_cells}"
    chk = S[f"C{REF['dt_check'][1]}"].value
    assert chk in ("OK", "n/a (Cover not Base)"), f"Data-table base check failed: {chk}"
    out = {}
    for k in ["p_s_e2", "p_s_x1", "p_s_k1", "p_s_c1", "p_s_halo", "p_rev", "p_pers", "p_e2_gp", "p_x1_gp", "p_k1_gp", "p_c1_gp", "p_h_gp", "p_gp", "p_gm",
              "p_o1", "p_o2", "p_o3", "p_o4", "p_opex", "p_ebitda", "p_dep", "p_ebit", "p_tax", "p_nwc", "p_dnwc", "p_capex", "p_pre", "p_ncf", "p_cum", "p_pct", "p_em"]:
        rr = REF[k][1]
        out[k] = [P[f"{c}{rr}"].value for c in ["E", "F", "G", "H"]]
    for k in ["ci_e2", "ci_x1", "ci_k1", "ci_c1", "ci_sh", "ci_chk"]:
        rr = REF[k][1]
        out[k] = [P[f"{c}{rr}"].value for c in ["E", "F", "G", "H"]]
    for k in ["m_inv", "m_ebitda", "m_roi", "m_payback", "m_peak", "m_hurdle", "m_npv", "m_npvw", "m_npvpre", "m_tv", "m_cashx", "m_rev29", "m_pct29",
              "m_pctrev29", "m_em29", "m_newb", "m_ns26", "m_ns29", "m_nsx", "m_halo3"]:
        out[k] = P[f"H{REF[k][1]}"].value
    V = wb["Revenue"]
    out["baseline_rev"] = [V[f"{c}{REF['rev'][1]}"].value for c in "CDEFG"]
    out["baseline_jib"] = [V[f"{c}{REF['jib'][1]}"].value for c in "CDEFG"]
    out["cust"] = [V[f"{c}{REF['cust'][1]}"].value for c in "DEFG"]
    for k in ["s_can", "e2_can", "e2_ero", "e2_gross", "x1_gross", "k1_gross", "c1_gross", "c1_onl_gross", "c1_store", "s_ns", "s_pct_rev", "e2_units", "x1_k_ex", "x1_newb",
              "k1_p", "cov_dummy"]:
        if k in REF:
            out[k] = [V[f"{c}{REF[k][1]}"].value for c in "DEFGH"]
    R = wb["Rollout"]
    for k in ["cov_E2", "cov_X1", "cov_K1", "cov_C1 online", "t1_cum_tot", "t2_cum_tot", "t2_new_tot", "t1_new_tot", "t3_days_tot", "t3_kit_tot"]:
        out["roll_" + k] = [R[f"{c}{REF[k][1]}"].value for c in "EFGH"]
    dt0 = REF["dt_top"][1]
    out["sens"] = [[S.cell(row=dt0 + i, column=j).value for j in range(1, 13)] for i in range(0, 18)]
    out["tornado"] = [[S.cell(row=dt0 + 20 + i, column=j).value for j in range(1, 9)] for i in range(0, 8)]
    U = wb["Unit_Economics"]
    out["unit"] = [[U.cell(row=rr, column=j).value for j in range(1, 11)] for rr in range(4, 23)]
    pb = REF["drivers_first"][1]
    out["drivers"] = [(P[f"A{pb+i}"].value, P[f"H{pb+i}"].value) for i in range(5)]
    C = wb["Costs"]
    out["costs"] = {k: [C[f"{c}{REF[k][1]}"].value for c in "EFGH"] for k in
                    ["o_t1rent", "o_t1staff", "o_t2staff", "o_t2space", "o_t3fee", "o_t3staff", "o_kol", "o_paid", "o_cac", "o_floor", "o_social", "o_returns", "o_pay",
                     "o_team", "cx_tot", "cx_t1fit", "cx_t1eq", "cx_t2fit", "cx_t2eq", "cx_t3", "cx_tool", "cx_hub", "cx_plat", "k1_roy", "o_studio", "o_mkt", "o_plat",
                     "o_other", "o_dtc", "o_x1prog", "o_priv1", "o_preopen", "o_creator", "o_platrun", "o_ai", "o_ship", "o_onlab", "o_legal", "o_privrun", "o_t1oth",
                     "o_maint", "o_t3log", "o_x1sku", "o_oneoff", "o_mktonly", "o_staffall", "o_rentall", "e2_cogs", "x1_cogs", "k1_cogs", "c1_cogs", "d_tot"]}
    return out


if __name__ == "__main__":
    dt = build()
    print("Built", XLSX)
    if "--no-excel" not in sys.argv:
        excel_recalc(dt)
        import json
        res = verify()
        print(json.dumps(res, indent=1, default=str))
        print("VERIFY OK: no formula errors; data-table base check passed")
