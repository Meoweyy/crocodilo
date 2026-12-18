# Generates Deliver_Slides_7-9.pptx (16:9). Run: py -3.14 make_slides.py
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

INK = RGBColor(0x1F, 0x24, 0x2B); MUTED = RGBColor(0x5F, 0x67, 0x70)
GREEN = RGBColor(0x2E, 0x7D, 0x32); LIGHT = RGBColor(0xF2, 0xF4, 0xF5)
RED = RGBColor(0xC6, 0x28, 0x28); AMBER = RGBColor(0xEF, 0x9F, 0x27); YEL = RGBColor(0xF6, 0xD3, 0x6B)
LGREEN = RGBColor(0xA5, 0xD6, 0xA7); WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SERIES = [RGBColor(0x2E, 0x7D, 0x32), RGBColor(0x1E, 0x88, 0xE5), RGBColor(0x8E, 0x24, 0xAA),
          RGBColor(0xF5, 0x7C, 0x00), RGBColor(0xB0, 0xBE, 0xC5)]

prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def text(slide, x, y, w, h, runs, size=12, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    for i, line in enumerate(runs if isinstance(runs, list) else [runs]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        segs = line if isinstance(line, list) else [(line, bold)]
        for s, b in segs:
            r = p.add_run(); r.text = s; r.font.size = Pt(size); r.font.bold = b
            r.font.color.rgb = color; r.font.name = "Calibri"
    return tb


def box(slide, x, y, w, h, fill=LIGHT, line=None, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = fill
    if line: s.line.color.rgb = line
    else: s.line.fill.background()
    s.shadow.inherit = False
    return s


def header(slide, n, kicker, title):
    text(slide, 0.5, 0.3, 12.3, 0.3, kicker.upper(), 11, GREEN, True)
    text(slide, 0.5, 0.55, 12.3, 0.9, title, 24, INK, True)
    text(slide, 12.3, 7.05, 0.6, 0.3, str(n), 10, MUTED, align=PP_ALIGN.RIGHT)


def footer(slide, s):
    text(slide, 0.5, 6.95, 11.6, 0.45, s, 8, MUTED)


def table(slide, x, y, w, h, rows, colw, size=10, bold_last=False):
    t = slide.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(h)).table
    for j, cw in enumerate(colw): t.columns[j].width = Inches(cw)
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = t.cell(i, j); c.text = str(v)
            c.fill.solid(); c.fill.fore_color.rgb = INK if i == 0 else (LIGHT if i % 2 else WHITE)
            c.margin_left = c.margin_right = Inches(0.06); c.margin_top = c.margin_bottom = Inches(0.03)
            p = c.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT
            f = p.runs[0].font; f.size = Pt(size); f.name = "Calibri"
            f.color.rgb = WHITE if i == 0 else INK
            f.bold = i == 0 or (bold_last and i == len(rows) - 1)
    return t


# ---------------- Slide 7: financials ----------------
s = prs.slides.add_slide(BLANK)
header(s, 7, "Deliver · financial impact",
       "A US$4.7M gated investment adds US$28M a year by 2029; the attachment standard and drops carry the value")
cd = CategoryChartData(); cd.categories = ["2027", "2028", "2029"]
for name, vals in [("X1 Attachment standard", (0.30, 5.04, 9.16)), ("K1 Drops + voting", (1.11, 4.20, 8.35)),
                   ("E2 Build-your-own bundles", (0.73, 3.08, 5.09)), ("C1 Design-your-own", (0.20, 1.58, 4.04)),
                   ("T1 studio halo (footwear)", (0.26, 1.05, 1.58))]:
    cd.add_series(name, vals)
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.5), Inches(1.55), Inches(6.4), Inches(4.3), cd)
ch = gf.chart; ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM
ch.legend.include_in_layout = False; ch.legend.font.size = Pt(9)
ch.value_axis.has_major_gridlines = False; ch.value_axis.tick_labels.font.size = Pt(9)
ch.category_axis.tick_labels.font.size = Pt(11)
ch.value_axis.has_title = True; ch.value_axis.axis_title.text_frame.text = "Net incremental revenue, US$M"
ch.value_axis.axis_title.text_frame.paragraphs[0].runs[0].font.size = Pt(9)
for i, ser in enumerate(ch.series):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = SERIES[i]
text(s, 0.5, 1.35, 6.4, 0.3, "Totals: 2.6 → 15.0 → 28.2 (US$45.8M over 3 years)", 11, INK, True)

tiles = [("US$45.8M", "3-yr net incremental revenue"), ("US$4.7M", "Total investment (capex + one-offs)"),
         ("+34%", "on APAC Jibbitz baseline by 2029"), ("+US$1.2M", "EBITDA in 2029: turns positive in year 3")]
for i, (big, small) in enumerate(tiles):
    x = 7.25 + (i % 2) * 2.95; y = 1.45 + (i // 2) * 1.2
    box(s, x, y, 2.8, 1.05)
    text(s, x + 0.1, y + 0.08, 2.6, 0.5, big, 22, GREEN, True)
    text(s, x + 0.1, y + 0.6, 2.6, 0.4, small, 10, MUTED)
table(s, 7.25, 3.95, 5.75, 1.9, [
    ["3-yr contribution by initiative (US$M)", "Contribution", "Role"],
    ["X1 Attachment standard", "+4.8", "Value engine"],
    ["K1/K2 Drops + voting", "+1.1", "Value engine"],
    ["E2 Bundles (after cannibalisation)", "−0.4", "Acquisition"],
    ["C1 Design-your-own + studios", "−1.9", "Brand experience"],
    ["Shared: team, platform, legal", "−5.4", "Enablers"],
], [3.05, 1.2, 1.5], 10)
box(s, 0.5, 6.05, 12.5, 0.8, LIGHT)
text(s, 0.65, 6.1, 12.2, 0.75, [
    [("Honest read: ", True), ("NPV over 2027–29 is −US$6.5M after tax (Bull +0.1, Bear −12.5) because studios are a brand cost and the platform is front-loaded. ", False),
     ("So we gate it: ", True), ("each wave is funded only if the previous one hits its KPIs (slide 8). Biggest lever: value per transaction (±20% → NPV −10.7 to −2.3).", False)]], 11)
footer(s, "Source: Crocsultants financial model (Base case), N × A × F × V per initiative, incremental to 2026, net of cannibalisation, after platform fees, returns, tax and working capital. "
          "APAC baseline is a Crocsultants estimate (Crocs reports International, not APAC; Crocs Brand International FY2025 US$1,616M, Crocs 8-K). Full assumption register with sources: assumptions.csv.")

# ---------------- Slide 8: roadmap + gates ----------------
s = prs.slides.add_slide(BLANK)
header(s, 8, "Deliver · implementation roadmap",
       "Prove it in China, scale to Japan, Korea and Singapore, then run it as an APAC platform; every wave must pass a gate")
cols = [
    ("2027 · PILOT & PROVE", "China", ["Bundles + first fan-voted drop on Douyin/Tmall (Q2)",
      "Attachment kit after durability testing (Q4)", "T1 Shanghai studio + 8 T2 charm bars + campus/festival pop-ups",
      "Dongmen mini-program voting; AI Charm Studio pilot", "Team 5 FTE; sign 20 creators"],
     "Invest US$1.6M · Revenue US$2.6M"),
    ("2028 · SCALE", "+ Japan, Korea, Singapore (SEA hub)", ["Attachment kit for dress-code markets: bag + phone carriers",
      "Localised drops; city exclusives", "Studios only where Shanghai proves the model; more T2 bars",
      "Online custom charms in all live markets", "TikTok Shop / Shopee Live / LINE creators; team 10 FTE"],
     "Invest US$2.2M · Revenue US$15.0M"),
    ("2029 · PLATFORM", "+ MY, TH, ID, PH, India", ["Partner kit for distributor markets (Build-A-Bear model)",
      "India: value bundles + pop-ups, Mumbai charm bar", "AI Charm Studio region-wide",
      "30 creators; 1.5M fans voting", "Team 14 FTE"],
     "Invest US$0.9M · Revenue US$28.2M"),
]
for i, (yr, mk, items, money) in enumerate(cols):
    x = 0.5 + i * 4.2
    hd = box(s, x, 1.55, 3.95, 0.55, GREEN, shape=MSO_SHAPE.CHEVRON if i else MSO_SHAPE.PENTAGON)
    text(s, x + 0.25, 1.58, 3.5, 0.5, yr, 13, WHITE, True, anchor=MSO_ANCHOR.MIDDLE)
    box(s, x, 2.2, 3.95, 3.0)
    text(s, x + 0.1, 2.25, 3.75, 0.35, mk, 12, GREEN, True)
    text(s, x + 0.1, 2.62, 3.75, 2.2, ["• " + t for t in items], 11)
    text(s, x + 0.1, 4.8, 3.75, 0.35, money, 11, INK, True)
gates = [("G1 · end-2027 → unlocks US$2.1M for 2028",
          ["Shanghai studio ≥48 custom transactions/day (Q4), loss ≤US$0.3M/yr", "T2 bars: ≥4% attach, ≥5 transactions/day",
           "Drops: ≥80% full-price sell-through, ≥20% repeat", "Full-price Jibbitz sell-through ≤5 pts below control stores"]),
         ("G2 · end-2028 → unlocks 2029 platform roll-out",
          ["Studio outside China only if site shows ≥92 transactions/day (36-month payback); else partner-operated",
           "Attachment kit breakage/returns <2%", "Bundles cannibalise ≤50% of their value", "Missed gate → amber: bars only; red: distributor-only"])]
for i, (g, items) in enumerate(gates):
    x = 0.5 + i * 6.3
    box(s, x, 5.35, 6.1, 1.5, WHITE, line=AMBER)
    text(s, x + 0.1, 5.38, 5.9, 0.3, g, 11, AMBER, True)
    text(s, x + 0.1, 5.68, 5.9, 1.15, ["• " + t for t in items], 10)
footer(s, "Source: Crocsultants financial model (Rollout, Unit_Economics). Gate thresholds are set from studio break-even (Shanghai breaks even at ~79 transactions/day incl. halo). Crocsultants estimates.")

# ---------------- Slide 9: KPIs + risk heatmap ----------------
s = prs.slides.add_slide(BLANK)
header(s, 9, "Deliver · KPIs and risks",
       "We track personalisation as customer behaviour, not SKU sales; the red risks are IP fatigue, studio payback and knockoffs")
box(s, 0.5, 1.5, 6.3, 0.75, GREEN)
text(s, 0.6, 1.53, 6.1, 0.7, [[("North star: APAC official personalisation revenue", True)],
                               [("US$69.7M (2026) → US$74.8M (2027) → US$105.0M (2029), 1.51×", False)]], 12, WHITE)
table(s, 0.5, 2.4, 6.3, 3.9, [
    ["KPI", "Lever", "2027", "2029"],
    ["New non-clog buyers (attachment kit)", "N", "6k", "207k"],
    ["Customers buying a bundle", "A", "1.0%", "2.0%"],
    ["Personalisers buying ≥1 drop", "A", "4%", "9%"],
    ["12-month repeat of drop buyers", "F", "20%", "30%"],
    ["Creator Lab creators", "F", "20", "30"],
    ["Fans voting on drops", "A, F", "0.3M", "1.5M"],
    ["Studio custom transactions/day", "A", "48", "80"],
    ["Drop full-price sell-through", "margin", "≥80%", "≥80%"],
    ["Kit breakage / returns", "F", "<2%", "<2%"],
], [3.4, 0.8, 1.05, 1.05], 10)

text(s, 7.2, 1.45, 5.8, 0.3, "Risk heatmap (likelihood × impact)", 12, INK, True)
risks = {"R1": (4, 4), "R2": (4, 3), "R3": (5, 3), "R4": (4, 4), "R5": (2, 4), "R6": (2, 5), "R7": (3, 4),
         "R8": (3, 4), "R9": (3, 3), "R10": (3, 2)}
gx, gy, cs = 7.75, 1.8, 0.52
for L in range(1, 6):
    for I in range(1, 6):
        sc = L * I
        fill = RED if sc >= 15 else AMBER if sc >= 10 else YEL if sc >= 6 else LGREEN
        x = gx + (I - 1) * cs; y = gy + (5 - L) * cs
        box(s, x, y, cs - 0.03, cs - 0.03, fill)
        ids = [k for k, v in risks.items() if v == (L, I)]
        if ids:
            text(s, x, y, cs - 0.03, cs - 0.03, " ".join(ids), 8, INK, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
text(s, gx, gy + 5 * cs, 5 * cs, 0.25, "Impact →", 9, MUTED, align=PP_ALIGN.CENTER)
text(s, 7.15, gy + 2 * cs, 0.6, 0.3, "Likeli-\nhood ↑", 9, MUTED)
text(s, 10.5, 1.8, 2.6, 4.6, [
    [("R1 IP hype cliff (16): ", True), ("3 drop streams, licensed IP ≈40%", False)],
    [("R4 Studios don't pay back (16): ", True), ("gates; partner-operated outside CN", False)],
    [("R3 Knockoffs copy designs (15): ", True), ("speed, licensed elements, register designs", False)],
    [("R2 Bundle cannibalisation (12): ", True), ("price tiers; control-store test", False)],
    [("R7 User-design IP (12): ", True), ("curated library + moderation", False)],
    [("R8 Multi-market execution (12): ", True), ("SG hub playbook, staggered launch", False)],
    [("R6 Minors & data privacy (10): ", True), ("zero-party prompts, parent accounts (PIPL/PDPA/APPI)", False)],
    [("R5 Attachment durability (8) · R9 Platform fees (9) · R10 FX (6)", True)],
], 9)
footer(s, "Source: Crocsultants financial model (Base case); targets are model outputs except fans voting (Crocsultants estimate). Risk scores are team judgement; full register in 02_Roadmap_KPIs_Risks.md.")

prs.save("Deliver_Slides_7-9.pptx")
print("saved")
