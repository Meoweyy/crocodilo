# Generates Deliver_Slides_7-9.pptx in the Phase 1 deck style (deck_template.pptx = Phase 1 theme/layouts, no slides).
# Run: py -3.14 make_slides.py
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# Phase 1 theme palette
TEAL = RGBColor(0x18, 0x85, 0x6E); GREEN = RGBColor(0x97, 0xC2, 0x4E); PALE = RGBColor(0xCC, 0xF3, 0xA9)
GREY = RGBColor(0xD0, 0xCB, 0xCA); ORANGE = RGBColor(0xF6, 0x8E, 0x28); BLUE = RGBColor(0x50, 0x87, 0xC7)
INK = RGBColor(0x1A, 0x1A, 0x1A); MUTED = RGBColor(0x59, 0x59, 0x59); LIGHT = RGBColor(0xEF, 0xEF, 0xEF)
WHITE = RGBColor(0xFF, 0xFF, 0xFF); RED = RGBColor(0xC0, 0x39, 0x2B); YEL = RGBColor(0xF9, 0xD9, 0x8B)

prs = Presentation("deck_template.pptx")
LAYOUT = next(l for l in prs.slide_layouts if l.name == "header only")
TABS = ["1  Business case", "2  Roadmap", "3  KPIs & risks"]


def text(slide, x, y, w, h, lines, size=11, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, line in enumerate(lines if isinstance(lines, list) else [lines]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        segs = line if isinstance(line, list) else [(line, bold)]
        for s, b in segs:
            r = p.add_run(); r.text = s; r.font.size = Pt(size); r.font.bold = b; r.font.italic = italic
            r.font.color.rgb = color
    return tb


def box(slide, x, y, w, h, fill=PALE, line=None, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = fill
    if line: s.line.color.rgb = line; s.line.width = Pt(1)
    else: s.line.fill.background()
    s.shadow.inherit = False
    s.text_frame.text = ""
    return s


def card(slide, x, y, w, h, kicker, title, body, fill=PALE, dark=False):
    box(slide, x, y, w, h, fill)
    c = WHITE if dark else INK
    text(slide, x + 0.12, y + 0.1, w - 0.24, 0.25, kicker.upper(), 8, WHITE if dark else TEAL, True)
    text(slide, x + 0.12, y + 0.32, w - 0.24, 0.35, title, 12, c, True)
    text(slide, x + 0.12, y + 0.68, w - 0.24, h - 0.75, body, 10, c)


def section(slide, x, y, w, s):
    text(slide, x, y, w, 0.3, s, 12, TEAL, True)


def new_slide(n, title, active, sources):
    s = prs.slides.add_slide(LAYOUT)
    s.shapes.title.text = title
    for r in s.shapes.title.text_frame.paragraphs[0].runs:
        r.font.size = Pt(24); r.font.bold = True
    s.shapes.title.text_frame.vertical_anchor = MSO_ANCHOR.TOP
    text(s, 0.37, 6.28, 12.59, 0.4, [[("Sources: ", True), (sources, False)]], 8, MUTED, anchor=MSO_ANCHOR.BOTTOM)
    text(s, 2.0, 7.02, 1.3, 0.28, "DELIVER", 9, MUTED, True, anchor=MSO_ANCHOR.MIDDLE)
    for i, t in enumerate(TABS):
        tab = box(s, 3.0 + i * 2.2, 7.0, 2.12, 0.32, TEAL if i == active else PALE, shape=MSO_SHAPE.PENTAGON)
        tf = tab.text_frame; tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = t; r.font.size = Pt(10); r.font.bold = i == active
        r.font.color.rgb = WHITE if i == active else MUTED
    text(s, 12.6, 7.04, 0.36, 0.24, str(n), 9, MUTED, align=PP_ALIGN.RIGHT)
    return s


def table(slide, x, y, w, h, rows, colw, size=10, highlight=None):
    t = slide.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(h)).table
    for j, cw in enumerate(colw): t.columns[j].width = Inches(cw)
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = t.cell(i, j); c.text = str(v)
            c.fill.solid(); c.fill.fore_color.rgb = TEAL if i == 0 else (PALE if highlight and highlight(i, row) else (LIGHT if i % 2 == 0 else WHITE))
            c.margin_left = c.margin_right = Inches(0.07); c.margin_top = c.margin_bottom = Inches(0.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = c.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
            f = p.runs[0].font; f.size = Pt(size); f.bold = i == 0
            f.color.rgb = WHITE if i == 0 else INK
    return t


# ---------------- Slide 7: business case ----------------
s = new_slide(7, "A US$4.7M gated investment adds US$28M a year by 2029; the attachment standard and drops carry the value", 0,
              "Crocsultants financial model, Base case: N × A × F × V per initiative, incremental to 2026, net of cannibalisation, after platform fees, returns, "
              "tax and working capital. APAC baseline is a Crocsultants estimate (Crocs reports International, not APAC; Crocs Brand International FY2025 US$1,616M, Crocs 8-K). "
              "Assumption register with sources: assumptions.csv")
section(s, 0.37, 1.28, 6.4, "New revenue by initiative, US$M")
text(s, 0.37, 1.58, 6.4, 0.25, "2.6 → 15.0 → 28.2, US$45.8M over 2027–29", 10, MUTED)
cd = CategoryChartData(); cd.categories = ["2027", "2028", "2029"]
SER = [("Attachment standard", (0.30, 5.04, 9.16), TEAL), ("Drops + fan voting", (1.11, 4.20, 8.35), GREEN),
       ("Build-your-own bundles", (0.73, 3.08, 5.09), BLUE), ("Design-your-own", (0.20, 1.58, 4.04), ORANGE),
       ("Studio halo (footwear)", (0.26, 1.05, 1.58), GREY)]
for name, vals, _ in SER: cd.add_series(name, vals)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.3), Inches(1.85), Inches(6.4), Inches(3.75), cd).chart
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
ch.legend.font.size = Pt(9); ch.value_axis.has_major_gridlines = False
ch.value_axis.tick_labels.font.size = Pt(9); ch.category_axis.tick_labels.font.size = Pt(10)
ch.plots[0].gap_width = 60
for i, ser in enumerate(ch.series):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = SER[i][2]

section(s, 6.95, 1.28, 6.0, "The business case")
tiles = [("US$45.8M", "new revenue, 2027–29"), ("US$4.7M", "investment (capex + one-offs)"),
         ("+34%", "on APAC Jibbitz by 2029"), ("+US$1.2M", "EBITDA in 2029, positive in year 3")]
for i, (big, small) in enumerate(tiles):
    x = 6.95 + i * 1.5
    box(s, x, 1.62, 1.42, 1.0, PALE)
    text(s, x + 0.08, 1.7, 1.3, 0.4, big, 16, TEAL, True)
    text(s, x + 0.08, 2.12, 1.3, 0.45, small, 8.5, INK)
section(s, 6.95, 2.8, 6.0, "Where the value comes from, 3-year contribution")
table(s, 6.95, 3.12, 6.0, 1.9, [
    ["Initiative", "US$M", "Role"],
    ["Attachment standard", "+4.8", "Value engine"],
    ["Drops + fan voting", "+1.1", "Value engine"],
    ["Build-your-own bundles", "−0.4", "Acquisition"],
    ["Design-your-own + studios", "−1.9", "Brand experience"],
    ["Shared: team, platform, legal", "−5.4", "Enablers"],
], [2.9, 1.0, 2.1], 10, highlight=lambda i, r: r[1].startswith("+"))
b = box(s, 6.95, 5.2, 6.0, 0.95, WHITE, line=ORANGE)
text(s, 7.07, 5.27, 5.76, 0.85, [
    [("Honest read: ", True), ("3-year NPV is −US$6.5M after tax (Bull +0.1, Bear −12.5). Studios are a brand cost and the platform is front-loaded, ", False),
     ("so every wave is funded only if the last one hits its gate ", True), ("(next slide).", False)]], 9.5)

# ---------------- Slide 8: roadmap ----------------
s = new_slide(8, "Prove it in China, scale to Japan, Korea and Singapore, then run it as an APAC platform", 1,
              "Crocsultants financial model (Rollout, Unit_Economics). Gate thresholds come from studio break-even (Shanghai breaks even at ~79 custom transactions a day, "
              "including halo sales). Crocsultants estimates")
section(s, 0.37, 1.28, 12.5, "Three waves, 2027–29")
cols = [
    ("2027  Pilot & prove", "China", ["Bundles + first fan-voted drop on Douyin and Tmall (Q2)",
      "Attachment kit after durability testing (Q4)", "Shanghai studio, 8 charm bars, campus and festival pop-ups",
      "Dongmen mini-program voting; AI Charm Studio pilot"], "US$1.6M", "US$2.6M", "5 FTE · 20 creators"),
    ("2028  Scale", "+ Japan, Korea, Singapore", ["Attachment kit for dress-code markets: bag and phone carriers",
      "Localised drops and city exclusives", "Studios only where Shanghai proves the model; more charm bars",
      "Online custom charms; TikTok Shop, Shopee Live, LINE"], "US$2.2M", "US$15.0M", "10 FTE"),
    ("2029  Platform", "+ MY, TH, ID, PH, India", ["Partner kit for distributor markets (Build-A-Bear model)",
      "India: value bundles, pop-ups, Mumbai charm bar", "AI Charm Studio across APAC",
      "30 creators; 1.5M fans voting"], "US$0.9M", "US$28.2M", "14 FTE · 30 creators"),
]
for i, (yr, mk, items, inv, rev, team) in enumerate(cols):
    x = 0.37 + i * 4.2
    hd = box(s, x, 1.65, 4.05, 0.42, TEAL if i == 2 else GREEN, shape=MSO_SHAPE.PENTAGON)
    text(s, x + 0.15, 1.65, 3.6, 0.42, yr, 12, WHITE, True, anchor=MSO_ANCHOR.MIDDLE)
    box(s, x, 2.15, 4.05, 2.55, PALE)
    text(s, x + 0.12, 2.22, 3.8, 0.3, mk, 12, TEAL if i == 2 else INK, True)
    text(s, x + 0.12, 2.55, 3.8, 1.6, ["• " + t for t in items], 10)
    box(s, x, 4.12, 4.05, 0.58, WHITE, line=GREY)
    text(s, x + 0.12, 4.15, 1.9, 0.52, [[("Invest ", False), (inv, True)], [("Revenue ", False), (rev, True)]], 10)
    text(s, x + 2.1, 4.15, 1.85, 0.52, team, 10, MUTED, anchor=MSO_ANCHOR.MIDDLE)
gates = [("G1 · end-2027 · unlocks US$2.1M for 2028",
          ["Shanghai studio ≥48 custom transactions a day in Q4; loss ≤US$0.3M a year",
           "Charm bars: ≥4% attach and ≥5 transactions a day",
           "Drops: ≥80% full-price sell-through, ≥20% repeat",
           "Full-price Jibbitz sell-through ≤5 pts below control stores"]),
         ("G2 · end-2028 · unlocks the 2029 platform roll-out",
          ["Studio outside China only if the site shows ≥92 transactions a day (36-month payback); else partner-operated",
           "Attachment kit breakage and returns <2%",
           "Bundles cannibalise ≤50% of their value",
           "Missed gate: amber = charm bars only; red = distributors only"])]
for i, (g, items) in enumerate(gates):
    x = 0.37 + i * 6.35
    box(s, x, 4.85, 6.2, 1.42, WHITE, line=ORANGE)
    text(s, x + 0.12, 4.92, 5.95, 0.28, g, 11, ORANGE, True)
    text(s, x + 0.12, 5.22, 5.95, 1.02, ["• " + t for t in items], 9.5)

# ---------------- Slide 9: KPIs + risks ----------------
s = new_slide(9, "We track personalisation as customer behaviour; the red risks are IP fatigue, studio payback and knockoffs", 2,
              "Crocsultants financial model, Base case; targets are model outputs except fans voting (Crocsultants estimate). "
              "Risk scores are team judgement; full register in 02_Roadmap_KPIs_Risks.md")
section(s, 0.37, 1.28, 6.3, "KPI tree")
box(s, 0.37, 1.62, 6.3, 0.62, TEAL)
text(s, 0.5, 1.66, 6.05, 0.56, [[("North star: APAC official personalisation revenue", True)],
                                 [("US$69.7M (2026) → US$74.8M (2027) → US$105.0M (2029), 1.51×", False)]], 11, WHITE)
table(s, 0.37, 2.36, 6.3, 3.9, [
    ["KPI", "Lever", "2027", "2029"],
    ["New non-clog buyers (attachment kit)", "N", "6k", "207k"],
    ["Customers buying a bundle", "A", "1.0%", "2.0%"],
    ["Personalisers buying ≥1 drop", "A", "4%", "9%"],
    ["12-month repeat of drop buyers", "F", "20%", "30%"],
    ["Creator Lab creators", "F", "20", "30"],
    ["Fans voting on drops", "A, F", "0.3M", "1.5M"],
    ["Studio custom transactions a day", "A", "48", "80"],
    ["Drop full-price sell-through", "Margin", "≥80%", "≥80%"],
    ["Kit breakage and returns", "F", "<2%", "<2%"],
], [3.45, 0.85, 1.0, 1.0], 9.5)

section(s, 6.95, 1.28, 6.0, "Risk heatmap, likelihood × impact")
risks = {"R1": (4, 4), "R2": (4, 3), "R3": (5, 3), "R4": (4, 4), "R5": (2, 4), "R6": (2, 5), "R7": (3, 4),
         "R8": (3, 4), "R9": (3, 3), "R10": (3, 2)}
gx, gy, cs = 7.4, 1.68, 0.5
for L in range(1, 6):
    for I in range(1, 6):
        sc = L * I
        fill = RED if sc >= 15 else ORANGE if sc >= 10 else YEL if sc >= 6 else PALE
        x = gx + (I - 1) * cs; y = gy + (5 - L) * cs
        box(s, x, y, cs - 0.04, cs - 0.04, fill)
        ids = [k for k, v in risks.items() if v == (L, I)]
        if ids:
            text(s, x, y, cs - 0.04, cs - 0.04, " ".join(ids), 7.5, WHITE if sc >= 15 else INK, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
text(s, gx, gy + 5 * cs + 0.02, 5 * cs, 0.22, "Impact →", 8, MUTED, align=PP_ALIGN.CENTER)
text(s, 6.95, gy + 2 * cs, 0.45, 0.45, ["Likeli-", "hood ↑"], 8, MUTED)
text(s, 10.05, 1.68, 2.9, 4.55, [
    [("R1 IP hype cliff (16): ", True), ("three drop streams, licensed IP ≈40%", False)],
    [("R4 Studios don't pay back (16): ", True), ("gates; partner-operated outside China", False)],
    [("R3 Knockoffs copy designs (15): ", True), ("speed, licensed elements, registered designs", False)],
    [("R2 Bundle cannibalisation (12): ", True), ("price tiers; control-store test", False)],
    [("R7 IP in user designs (12): ", True), ("curated library and moderation", False)],
    [("R8 Multi-market execution (12): ", True), ("Singapore hub playbook; staggered launch", False)],
    [("R6 Minors and data privacy (10): ", True), ("zero-party prompts, parent accounts (PIPL, PDPA, APPI)", False)],
    [("Lower: ", True), ("R9 platform fees (9), R5 attachment durability (8), R10 FX (6)", False)],
], 8.5)
box(s, 6.95, 4.45, 3.0, 1.8, LIGHT)
text(s, 7.07, 4.52, 2.78, 1.7, [[("Early warnings we watch", True)],
                                [("Drop sell-through and resale prices (R1)", False)],
                                [("Studio transactions a day vs gate (R4)", False)],
                                [("Marketplace copies within 30 days of a drop (R3)", False)],
                                [("Full-price sell-through vs control stores (R2)", False)]], 9)

prs.save("Deliver_Slides_7-9.pptx")
print("saved")
