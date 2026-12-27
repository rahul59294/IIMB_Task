"""
Build a clean, spacious, executive 5-slide PPTX from outputs/summary.json
and outputs/charts/. Designed for clarity and generous whitespace.
"""

import json
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

with open("outputs/summary.json") as f:
    S = json.load(f)

NAVY   = RGBColor(0x0F, 0x29, 0x42)
TEAL   = RGBColor(0x1B, 0x6B, 0x7A)
GOLD   = RGBColor(0xC8, 0x92, 0x2A)
GOLD_BG = RGBColor(0xFB, 0xF6, 0xEB)
BG     = RGBColor(0xF8, 0xFA, 0xFC)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
BORDER = RGBColor(0xE2, 0xE8, 0xF0)
TEXT   = RGBColor(0x33, 0x41, 0x55)
MUTED  = RGBColor(0x64, 0x74, 0x8B)
FONT   = "Arial"
GH     = "https://github.com/rahul59294/IIMB_Task"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

def box(slide, x, y, w, h, fill=WHITE, line=BORDER, pt=0.8):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(pt)
    sh.shadow.inherit = False
    return sh

def txt(slide, x, y, w, h, text, size=11, color=TEXT, bold=False,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, ls=1.25):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    for i, line in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = ls
        r = p.add_run()
        r.text = line
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    return tb

def bullets(slide, x, y, w, h, items, size=10.8, gap=10, ls=1.25):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, (head, body) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(gap)
        p.line_spacing = ls
        dot = p.add_run()
        dot.text = "●  "
        dot.font.name = FONT; dot.font.size = Pt(size - 2); dot.font.color.rgb = GOLD
        if head:
            r1 = p.add_run()
            r1.text = head + " "
            r1.font.name = FONT; r1.font.size = Pt(size); r1.font.bold = True; r1.font.color.rgb = NAVY
        r2 = p.add_run()
        r2.text = body
        r2.font.name = FONT; r2.font.size = Pt(size); r2.font.color.rgb = TEXT
    return tb

def header(slide, tag, title, num):
    bg = slide.background.fill; bg.solid(); bg.fore_color.rgb = BG
    box(slide, 0, 0, 13.333, 0.08, fill=NAVY, line=None)
    box(slide, 0.60, 0.34, 0.07, 0.62, fill=GOLD, line=None)
    txt(slide, 0.80, 0.30, 10, 0.26, tag.upper(), size=9, color=TEAL, bold=True)
    txt(slide, 0.80, 0.54, 11.8, 0.50, title, size=21.5, color=NAVY, bold=True)
    box(slide, 0.60, 1.15, 12.13, 0.015, fill=BORDER, line=None)
    txt(slide, 0.60, 7.05, 9.5, 0.28,
        "IIM Bangalore  |  Tony James Centre for PE & VC  |  RA Assessment (2019–2021)",
        size=8.2, color=MUTED)
    txt(slide, 11.6, 7.05, 1.13, 0.28, f"{num} / 5",
        size=8.5, color=NAVY, bold=True, align=PP_ALIGN.RIGHT)

# =====================================================================
# SLIDE 1 — METHODOLOGY, TOOLS & AI DISCLOSURE (STEP 1)
# =====================================================================
s1 = prs.slides.add_slide(BLANK)
header(s1, "Step 1  •  Data & Methodology", "314 Unique PE/VC Deals After Auditing & Merging 3 Files", 1)

# 4 simple KPI tiles
kpis = [
    (str(S["n_deals"]), "Unique Deals", "254 companies"),
    (f"US${S['total_usd_b']}B", "Total Disclosed", f"US${S['ex_jio_usd_b']}B ex-Jio"),
    (str(S["n_named_inv"]), "Named Investors", "excl. 'Others'"),
    (str(S["n_rev"]), "Deals w/ Revenue", "183 in log OLS"),
]
for i, (big, lbl, sub) in enumerate(kpis):
    kx = 0.60 + i * 3.08
    box(s1, kx, 1.48, 2.88, 1.25, fill=WHITE, line=BORDER)
    box(s1, kx, 1.48, 2.88, 0.06, fill=NAVY if i % 2 == 0 else TEAL, line=None)
    txt(s1, kx + 0.1, 1.66, 2.68, 0.45, big, size=26, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    txt(s1, kx + 0.1, 2.13, 2.68, 0.25, lbl, size=10.5, color=TEAL, bold=True, align=PP_ALIGN.CENTER)
    txt(s1, kx + 0.1, 2.38, 2.68, 0.24, sub, size=9, color=MUTED, align=PP_ALIGN.CENTER)

# Two clean cards below
box(s1, 0.60, 3.06, 6.25, 3.60, fill=WHITE, line=BORDER)
box(s1, 0.60, 3.06, 6.25, 0.46, fill=NAVY, line=None)
txt(s1, 0.85, 3.16, 5.7, 0.28, "KEY DATA PROCESSING STEPS", size=10, color=WHITE, bold=True)
bullets(s1, 0.85, 3.74, 5.72, 2.70, [
    ("Dropped Duplicate File:", "File 1 & File 2 are identical (54 rows, Jan–Jun 2019). Retained File 1 only."),
    ("Aligned & Deduplicated:", "Merged Stake (%) and Amount (INR Cr) columns; dropped 1 duplicate Shipsy row (Nov 2019)."),
    ("Parsed Investors & Sectors:", "Split comma lists and excluded 172 'Others' entries. Grouped 220 raw sector tags into 58 primary sectors."),
    ("Handled Outliers & Gaps:", "Jio Platforms (US$9.87B) drives skew; addressed via ex-Jio view & log-linear OLS."),
], size=10.8, gap=13, ls=1.24)

box(s1, 7.18, 3.06, 5.55, 2.02, fill=WHITE, line=BORDER)
box(s1, 7.18, 3.06, 5.55, 0.46, fill=TEAL, line=None)
txt(s1, 7.42, 3.16, 5.1, 0.28, "TOOLS & REPRODUCIBLE CODE", size=10, color=WHITE, bold=True)

tb = s1.shapes.add_textbox(Inches(7.42), Inches(3.70), Inches(5.05), Inches(1.22))
tf = tb.text_frame; tf.word_wrap = True
for idx, segs in enumerate([
    [("Stack: ", True, NAVY, None), ("Python (pandas, scipy, statsmodels, matplotlib, python-pptx).", False, TEXT, None)],
    [("Repo: ", True, NAVY, None), ("github.com/rahul59294/IIMB_Task", False, TEAL, GH)],
    [("Scripts: ", True, NAVY, None),
     ("analysis.py", False, TEAL, f"{GH}/blob/main/scripts/analysis.py"),
     ("   •   ", False, MUTED, None),
     ("make_ppt.py", False, TEAL, f"{GH}/blob/main/scripts/make_ppt.py")],
    [("Workbook: ", True, NAVY, None),
     ("IIMB_PE_VC_Analysis_Results.xlsx", False, TEAL, f"{GH}/blob/main/outputs/IIMB_PE_VC_Analysis_Results.xlsx")],
]):
    p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
    p.space_after = Pt(8); p.line_spacing = 1.2
    for text, bld, clr, url in segs:
        r = p.add_run(); r.text = text; r.font.name = FONT; r.font.size = Pt(10.2)
        r.font.bold = bld; r.font.color.rgb = clr
        if url:
            r.font.underline = True; r.hyperlink.address = url

# AI disclosure box
box(s1, 7.18, 5.30, 5.55, 1.36, fill=GOLD_BG, line=GOLD, pt=1.1)
txt(s1, 7.42, 5.46, 5.05, 0.25, "LLM / AI DISCLOSURE", size=9.8, color=NAVY, bold=True)
txt(s1, 7.42, 5.76, 5.05, 0.78,
    "Google Antigravity (Gemini) assisted with Python scripting, charting, and slide formatting. All datasets, outputs, and interpretations were verified against the raw Excel files.",
    size=10, color=TEXT, ls=1.28)

# =====================================================================
# SLIDE 2 — TOP 10 INVESTORS (STEP 2)
# =====================================================================
s2 = prs.slides.add_slide(BLANK)
header(s2, "Step 2  •  Investor Activity", "Info Edge & Peak XV Lead Deal Volume (2019–2021)", 2)

box(s2, 0.60, 1.48, 8.05, 5.15, fill=WHITE, line=BORDER)
s2.shapes.add_picture("outputs/charts/s2_top10.png", Inches(0.76), Inches(1.62), width=Inches(7.72))

box(s2, 8.92, 1.48, 3.81, 5.15, fill=WHITE, line=BORDER)
box(s2, 8.92, 1.48, 3.81, 0.06, fill=GOLD, line=None)
txt(s2, 9.20, 1.76, 3.25, 0.28, "KEY TAKEAWAYS", size=10.5, color=NAVY, bold=True)
bullets(s2, 9.20, 2.24, 3.25, 3.90, [
    ("Volume Leaders:", "Info Edge (41 deals) and Rainmatter (23) lead via smaller early-stage checks (med. $3.4M & $1.3M)."),
    ("Growth Backers:", "Prosus Ventures (23 deals, med. $75M) and Accel India (19 deals, med. $30M) target larger rounds."),
    ("3-Way Tie at #10:", "Unilever, Blume & AET all hold 13 deals; ordered by syndicated value ($475M > $225M > $57M)."),
    ("Sensitivity:", "Merging Accel India + USA lifts Accel from #6 (19) to #5 (21 unique deals)."),
], size=10.8, gap=16, ls=1.28)

txt(s2, 9.20, 6.08, 3.25, 0.40,
    "Note: Excludes 172 'Others' entries.\nQualcomm includes Jio ($9.87B).",
    size=8.6, color=MUTED, ls=1.2)

# =====================================================================
# SLIDE 3 — INDUSTRIES & TOP 10 SECTORS (STEP 3)
# =====================================================================
s3 = prs.slides.add_slide(BLANK)
header(s3, "Step 3  •  Industries & Sectors", "IT & ITES Captures 75.5% of Deals; Top 4 Sectors Dominate", 3)

box(s3, 0.60, 1.48, 6.05, 4.46, fill=WHITE, line=BORDER)
s3.shapes.add_picture("outputs/charts/s3_heatmap.png", Inches(0.72), Inches(1.56), width=Inches(5.80))

box(s3, 6.88, 1.48, 5.85, 4.46, fill=WHITE, line=BORDER)
s3.shapes.add_picture("outputs/charts/s3_top_sectors.png", Inches(7.00), Inches(1.58), width=Inches(5.60))

# Simple clean bottom takeaway strip (2 balanced lines)
box(s3, 0.60, 6.16, 12.13, 0.72, fill=WHITE, line=BORDER)
box(s3, 0.60, 6.16, 0.08, 0.72, fill=TEAL, line=None)
txt(s3, 0.86, 6.28, 5.75, 0.48,
    "Digital Concentration:  Internet (66), B2B Software (65), Mobile App (52) & E-Commerce (30) account for 67.8% of all 314 deals.",
    size=10.2, color=TEXT, ls=1.25)
box(s3, 6.80, 6.28, 0.015, 0.48, fill=BORDER, line=None)
txt(s3, 7.05, 6.28, 5.45, 0.48,
    "Mega-Deal Skew:  By capital, just 2 single deals — Jio Platforms ($9.87B) and BYJUS ($1.40B) — make up 54.9% of total funding.",
    size=10.2, color=TEXT, ls=1.25)

# =====================================================================
# SLIDE 4 — COMPANY AGE & CORRELATION WITH ROUND (STEP 4)
# =====================================================================
s4 = prs.slides.add_slide(BLANK)
header(s4, "Step 4  •  Age & Funding Rounds", "Startups Raise at ~5.6 Yrs; Later Rounds Track Firm Age", 4)

box(s4, 0.60, 1.48, 5.95, 4.22, fill=WHITE, line=BORDER)
s4.shapes.add_picture("outputs/charts/s4_age_round.png", Inches(0.72), Inches(1.62), width=Inches(5.70))

box(s4, 6.78, 1.48, 5.95, 4.22, fill=WHITE, line=BORDER)
s4.shapes.add_picture("outputs/charts/s4_sector_corr.png", Inches(6.90), Inches(1.62), width=Inches(5.70))

# Clean 3-stat bottom strip
stats_strip = [
    ("Average Firm Age", f"{S['mean_age']} yrs  (median {S['median_age']} yrs)", "Range: 0–25 yrs across 314 deals"),
    ("Overall Correlation", f"r = +{S['pearson_r']:.2f}***  |  ρ = +{S['spearman_rho']:.2f}***", "Across 297 sequenced equity rounds"),
    ("By Industry (Median)", "Retail 2y  →  Education 10y", "IT & ITES: 5y  •  FMCG: 6y  •  Energy: 7y"),
]
for i, (lbl, val, sub) in enumerate(stats_strip):
    sx = 0.60 + i * 4.11
    box(s4, sx, 5.94, 3.91, 0.94, fill=WHITE, line=BORDER)
    box(s4, sx, 5.94, 3.91, 0.05, fill=[NAVY, GOLD, TEAL][i], line=None)
    txt(s4, sx + 0.18, 6.06, 3.55, 0.22, lbl.upper(), size=8.2, color=MUTED, bold=True)
    txt(s4, sx + 0.18, 6.28, 3.55, 0.28, val, size=13.2, color=NAVY, bold=True)
    txt(s4, sx + 0.18, 6.57, 3.55, 0.24, sub, size=8.8, color=TEXT)

# =====================================================================
# SLIDE 5 — REGRESSION ANALYSIS: REVENUE (STEP 5)
# =====================================================================
s5 = prs.slides.add_slide(BLANK)
header(s5, "Step 5  •  Revenue Regression", "Age, Round & Sector Explain 70% of Log-Revenue Variance", 5)

box(s5, 0.60, 1.48, 6.72, 4.30, fill=WHITE, line=BORDER)
s5.shapes.add_picture("outputs/charts/s5_drivers.png", Inches(0.72), Inches(1.62), width=Inches(6.48))

# Clean, minimalist 2-model comparison table
box(s5, 7.56, 1.48, 5.17, 4.30, fill=WHITE, line=BORDER)
txt(s5, 7.82, 1.66, 4.65, 0.28, "MODEL COMPARISON (OLS, HC3 SEs)", size=10, color=NAVY, bold=True)

ml, mg = S["m_levels"], S["m_log"]
p_b2b = mg["params"]["C(Sec_Grp, Treatment('Other'))[T.B2B Software]"]
p_ec  = mg["params"]["C(Sec_Grp, Treatment('Other'))[T.E-Commerce]"]

rows = [
    ["Metric / Variable", "Levels (All)", "ln(Rev) ★"],
    ["Age (+1 year)", f"+{ml['age_b']} (ns)", f"+{mg['params']['Age']:.3f}***"],
    ["Funding Round (+1 step)", "—", f"+{mg['params']['Round_Order']:.3f}***"],
    ["ln(Deal Amount US$M)", "—", f"+{mg['params']['ln_Amt']:.3f}*"],
    ["Loss-Making (EBITDA < 0)", "—", f"{mg['params']['Loss_Making']:.3f}***"],
    ["E-Commerce (vs Other)", "—", f"+{p_ec:.3f}*"],
    ["B2B Software (vs Other)", "—", f"{p_b2b:.3f}***"],
    ["Observations (n)", str(ml["n"]), str(mg["n"])],
    ["Adjusted R²", f"{ml['adj_r2']:.3f}", f"{mg['adj_r2']:.3f}"],
]

ts = s5.shapes.add_table(len(rows), 3, Inches(7.80), Inches(2.04), Inches(4.68), Inches(3.16))
tbl = ts.table
for j, cw in enumerate([2.24, 1.18, 1.26]):
    tbl.columns[j].width = Inches(cw)
for i in range(len(rows)):
    tbl.rows[i].height = Inches(0.35)
    for j in range(3):
        cell = tbl.cell(i, j)
        cell.text = ""
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.08); cell.margin_right = Inches(0.06)
        cell.fill.solid()
        if i == 0:
            cell.fill.fore_color.rgb = GOLD if j == 2 else NAVY
            tc, bld = WHITE, True
        elif i == 8:
            cell.fill.fore_color.rgb = GOLD_BG if j == 2 else BG
            tc, bld = NAVY, True
        else:
            cell.fill.fore_color.rgb = WHITE if i % 2 == 1 else BG
            tc, bld = (NAVY if j == 0 else TEXT), (j == 0 or (j == 2 and "***" in rows[i][j]))
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
        r = p.add_run(); r.text = rows[i][j]
        r.font.name = FONT; r.font.size = Pt(9.8); r.font.bold = bld; r.font.color.rgb = tc

txt(s5, 7.80, 5.34, 4.70, 0.30, "★ Preferred model includes Sector & Year FE.   *** p<0.001,  * p<0.05",
    size=8.3, color=MUTED)

# Clean bottom takeaway bar
box(s5, 0.60, 6.00, 12.13, 0.88, fill=WHITE, line=BORDER)
box(s5, 0.60, 6.00, 0.08, 0.88, fill=GOLD, line=None)
bullets(s5, 0.88, 6.10, 11.6, 0.72, [
    ("Why Log-Linear:", "Raw levels fail (Adj. R² = 0.04) due to Jio Platforms. Taking ln(Revenue) lifts Adj. R² to 0.70."),
    ("Headline Effects:", "+1 yr age → +14% rev;  +1 series round → +43% rev;  E-Commerce (+110%) vs B2B SaaS (−73%).  (Cross-sectional — not causal.)"),
], size=10.2, gap=5, ls=1.2)

out = "IIMB_PE_VC_Research_Associate_Assessment.pptx"
prs.save(out)
print(f"Saved clean 5-slide deck: {out} ({os.path.getsize(out):,} bytes)")
