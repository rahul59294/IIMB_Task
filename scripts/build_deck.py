"""
Build an executive 5-slide 16:9 PowerPoint presentation (.pptx) for the
IIM Bangalore — Tony James Centre for Private Equity & Venture Capital
Research Associate Written Assessment.

Slide 1: Data Processing Steps, Assumptions, Software Stack & LLM Disclosure (Step 1)
Slide 2: Top 10 Most Active Investors by Deal Count & Capital Exposure (Step 2)
Slide 3: Industry & Sector Footprint of Top 10 Investors vs. Market (Step 3)
Slide 4: Company Age at Funding & Correlation with Round Series (Step 4)
Slide 5: OLS Regression — Determinants of Firm Revenue (Step 5)
"""

import json
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

# ---------------------------------------------------------------------------
# LOAD EXACT RESULTS
# ---------------------------------------------------------------------------
with open("outputs/results_summary.json") as f:
    res = json.load(f)

audit = res["audit"]

# ---------------------------------------------------------------------------
# DESIGN TOKENS
# ---------------------------------------------------------------------------
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

NAVY     = RGBColor(0x0F, 0x29, 0x42)   # Primary IIMB Navy
NAVY_MID = RGBColor(0x1E, 0x45, 0x6B)
TEAL     = RGBColor(0x1B, 0x6B, 0x7A)
GOLD     = RGBColor(0xC8, 0x92, 0x2A)
GOLD_BG  = RGBColor(0xFB, 0xF5, 0xE8)
CORAL    = RGBColor(0xC2, 0x4D, 0x3A)
BG       = RGBColor(0xF6, 0xF8, 0xFA)
WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
BORDER   = RGBColor(0xDC, 0xE3, 0xEA)
TEXT     = RGBColor(0x2D, 0x37, 0x48)
MUTED    = RGBColor(0x64, 0x74, 0x8B)
SOFT_BL  = RGBColor(0xEE, 0xF3, 0xF8)

FONT = "Arial"

prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H
blank_layout = prs.slide_layouts[6]

# ---------------------------------------------------------------------------
# HELPER FUNCTIONS
# ---------------------------------------------------------------------------
def set_slide_bg(slide, color=BG):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, x, y, w, h, fill=WHITE, line_color=BORDER, line_pt=0.75, rounded=False):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        shp.adjustments[0] = 0.04
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_pt)
    shp.shadow.inherit = False
    return shp

def add_text(slide, x, y, w, h, text, size=10, color=TEXT, bold=False, italic=False,
             align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.18):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    lines = str(text).split("\n")
    for li, ln in enumerate(lines):
        if li > 0:
            p = tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
        run = p.add_run()
        run.text = ln
        run.font.name = FONT
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
    return tb

def add_bullets(slide, x, y, w, h, items, size=8.6, space_after=4, line_spacing=1.16):
    """items: list of (bold_prefix, regular_text)"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, (pref, body) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing
        r0 = p.add_run()
        r0.text = "▪  "
        r0.font.name = FONT
        r0.font.size = Pt(size - 0.5)
        r0.font.bold = True
        r0.font.color.rgb = GOLD
        if pref:
            r1 = p.add_run()
            r1.text = pref + " "
            r1.font.name = FONT
            r1.font.size = Pt(size)
            r1.font.bold = True
            r1.font.color.rgb = NAVY
        r2 = p.add_run()
        r2.text = body
        r2.font.name = FONT
        r2.font.size = Pt(size)
        r2.font.color.rgb = TEXT
    return tb

def add_header(slide, kicker, title, slide_num):
    set_slide_bg(slide, BG)
    # Thin top navy bar
    add_rect(slide, 0, 0, 13.333, 0.08, fill=NAVY, line_color=None)
    # Gold accent bar on left
    add_rect(slide, 0.45, 0.25, 0.07, 0.62, fill=GOLD, line_color=None)
    add_text(slide, 0.62, 0.22, 10.5, 0.25, kicker.upper(),
             size=7.8, color=TEAL, bold=True)
    add_text(slide, 0.62, 0.44, 11.8, 0.46, title,
             size=18.2, color=NAVY, bold=True)
    # Thin divider
    add_rect(slide, 0.45, 0.96, 12.43, 0.018, fill=BORDER, line_color=None)
    # Footer
    add_rect(slide, 0.45, 7.11, 12.43, 0.012, fill=BORDER, line_color=None)
    add_text(slide, 0.45, 7.15, 9.8, 0.24,
             "IIM Bangalore  |  The Tony James Centre for Private Equity & Venture Capital  |  Research Associate Assessment (2019–2021 PE/VC Deals)",
             size=7.0, color=MUTED)
    add_text(slide, 11.8, 7.15, 1.08, 0.24,
             f"Slide {slide_num} of 5", size=7.2, color=NAVY, bold=True, align=PP_ALIGN.RIGHT)

def set_cell_border(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag, spec in [("lnT", top), ("lnB", bottom), ("lnL", left), ("lnR", right)]:
        ln = tcPr.find(qn(f"a:{tag}"))
        if ln is not None:
            tcPr.remove(ln)
        if spec is None:
            el = OxmlElement(f"a:{tag}")
            el.set("w", "0")
            noFill = OxmlElement("a:noFill")
            el.append(noFill)
            tcPr.append(el)
        else:
            color_hex, width_emu = spec
            el = OxmlElement(f"a:{tag}")
            el.set("w", str(width_emu))
            el.set("cap", "flat")
            el.set("cmpd", "sng")
            solidFill = OxmlElement("a:solidFill")
            srgb = OxmlElement("a:srgbClr")
            srgb.set("val", color_hex)
            solidFill.append(srgb)
            el.append(solidFill)
            tcPr.append(el)

def style_cell(cell, text, size=7.6, bold=False, italic=False, color=TEXT,
               bg=None, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE,
               pad_lr=0.06, pad_tb=0.03):
    cell.text = ""
    cell.vertical_anchor = valign
    cell.margin_left = Inches(pad_lr)
    cell.margin_right = Inches(pad_lr)
    cell.margin_top = Inches(pad_tb)
    cell.margin_bottom = Inches(pad_tb)
    if bg is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
    else:
        cell.fill.background()
    p = cell.text_frame.paragraphs[0]
    p.alignment = align
    for li, ln in enumerate(str(text).split("\n")):
        if li > 0:
            p = cell.text_frame.add_paragraph()
            p.alignment = align
        r = p.add_run()
        r.text = ln
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color

# ===========================================================================
# SLIDE 1 — DATA PROCESSING PIPELINE, ASSUMPTIONS, TOOLS & LLM DISCLOSURE
# ===========================================================================
s1 = prs.slides.add_slide(blank_layout)
add_header(
    s1,
    "Step 1  •  Data Processing, Methodology & Tools",
    "Data Harmonization Yields 314 Unique PE/VC Deals Across 254 Firms (2019–2021)",
    1,
)

# Visual 5-step horizontal pipeline
steps_flow = [
    ("1. RAW INPUT", "3 Excel Workbooks", "File 1: 54 rows (Jan–Jun '19)\nFile 2: 54 rows (Jan–Jun '19)\nFile 3: 261 rows (Aug '19–Sep '21)", NAVY),
    ("2. FILE AUDIT", "Drop Identical File 2", "Cell-by-cell & formula check:\nFile 1 ≡ File 2 (0 diffs)\n369 → 315 rows  (−54)", CORAL),
    ("3. SCHEMA MERGE", "Outer Union + Dedup", "Aligned Stake (%) & INR Cr cols\nDropped 1 exact dup (Shipsy,\nNov '19) → 314 rows", TEAL),
    ("4. ENTITY PARSE", "Standardize Fields", "Exploded 1,158 investor links\n(172 'Others' excl.)  •  Primary\nSector: 220 raw → 58 clean", NAVY_MID),
    ("5. MODELING", "Features & Econometrics", "Age = Deal Yr − Founded\nOrdinal Round (0–13)  •  OLS\n(Levels & ln Rev, HC3/Cluster)", GOLD),
]

x_start = 0.45
box_w = 2.26
gap = 0.28
for i, (tag, head, body, clr) in enumerate(steps_flow):
    bx = x_start + i * (box_w + gap)
    card = add_rect(s1, bx, 1.15, box_w, 1.28, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=False)
    add_rect(s1, bx, 1.15, box_w, 0.29, fill=clr, line_color=None)
    add_text(s1, bx + 0.08, 1.18, box_w - 0.16, 0.23, tag, size=7.6, color=WHITE, bold=True)
    add_text(s1, bx + 0.10, 1.49, box_w - 0.20, 0.24, head, size=9.6, color=NAVY, bold=True)
    add_text(s1, bx + 0.10, 1.74, box_w - 0.20, 0.64, body, size=7.6, color=TEXT, line_spacing=1.22)
    if i < 4:
        arr = s1.shapes.add_shape(
            MSO_SHAPE.RIGHT_ARROW,
            Inches(bx + box_w + 0.055), Inches(1.66), Inches(0.17), Inches(0.24)
        )
        arr.fill.solid()
        arr.fill.fore_color.rgb = GOLD
        arr.line.fill.background()

# KPI Strip
kpis = [
    ("314", "Unique Deals Analyzed", "254 unique companies (48 repeat)"),
    ("US$20.5B", "Total Disclosed Capital", "US$10.6B ex-Jio Platforms"),
    ("372", "Unique Named Investors", "986 named / 1,158 total mentions"),
    ("18 / 58", "Industries / Primary Sectors", "Parsed from 220 raw sector tags"),
    ("193 / 314", "Deals w/ Revenue Data", "183 complete cases for OLS M4/M7"),
]
kw = 2.38
kg = 0.13
for i, (num, lbl, sub) in enumerate(kpis):
    kx = 0.45 + i * (kw + kg)
    add_rect(s1, kx, 2.60, kw, 0.85, fill=SOFT_BL, line_color=BORDER, line_pt=0.6, rounded=True)
    add_text(s1, kx + 0.10, 2.66, kw - 0.20, 0.34, num, size=18.5, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    add_text(s1, kx + 0.06, 3.01, kw - 0.12, 0.19, lbl, size=8.0, color=TEAL, bold=True, align=PP_ALIGN.CENTER)
    add_text(s1, kx + 0.06, 3.20, kw - 0.12, 0.19, sub, size=6.9, color=MUTED, align=PP_ALIGN.CENTER)

# Two-column bottom cards
# Left Card: Cleaning Rules, Edge Cases & Assumptions
add_rect(s1, 0.45, 3.63, 6.28, 3.30, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=False)
add_rect(s1, 0.45, 3.63, 6.28, 0.36, fill=NAVY, line_color=None)
add_text(s1, 0.62, 3.69, 5.9, 0.24, "KEY DATA CLEANING RULES & ANALYTICAL ASSUMPTIONS",
         size=8.6, color=WHITE, bold=True)

add_bullets(s1, 0.60, 4.08, 5.98, 2.78, [
    ("Duplicate File Eliminated:", "TestDataFile1.xlsx and TestDataFile2.xlsx are 100% identical (54 rows, Jan–Jun 2019; 0 cell/formula differences). Only File 1 was retained to avoid double-counting H1-2019."),
    ("Schema Harmonization:", "File 1 includes Stake (%) while File 3 includes Amount (INR Cr). Merged via outer union with Source_File provenance; July 2019 has 0 deals in the supplied archive."),
    ("Within-File Deduplication:", "Removed 1 exact duplicate deal row inside File 3 (Shipsy, Nov-2019, Series A, US$0.70M). Retained Furlenco's Jul-2021 pair as distinct tranches (Series D US$21M + Debt US$119M)."),
    ("Investor Segregation:", "Split comma-delimited syndicates (no duplicate names within a single deal). Excluded the catch-all 'Others' label (172 mentions). Distinct legal entities (e.g., Accel India vs. Accel USA) kept separate, with parent-group sensitivity tested."),
    ("Sector & Round Standardization:", "Extracted Primary Sector before '(' or ' - ' (220 raw → 58 clean sectors). Mapped sequential equity rounds to ordinal 0–13 (Seed → Series J); non-sequential Equity/Debt/Other/Secondary (n=17) excluded from ordinal correlations."),
    ("Missingness & Outliers:", "121 deals lack Revenue; 30 lack Amount (US$M). Jio Platforms (US$9.87B; INR 54,316 Cr rev) is 18× the #2 firm — addressed via ex-Jio views and log-linear OLS."),
], size=8.1, space_after=5.0, line_spacing=1.18)

def add_linked_bullets(slide, x, y, w, h, items, size=8.0, space_after=4.5, line_spacing=1.18):
    """items: list of (bold_prefix, segments) where each segment is (text, optional_url)."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, (pref, segs) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing
        r0 = p.add_run()
        r0.text = "▪  "
        r0.font.name = FONT
        r0.font.size = Pt(size - 0.5)
        r0.font.bold = True
        r0.font.color.rgb = GOLD
        if pref:
            r1 = p.add_run()
            r1.text = pref + " "
            r1.font.name = FONT
            r1.font.size = Pt(size)
            r1.font.bold = True
            r1.font.color.rgb = NAVY
        for seg_text, seg_url in segs:
            r = p.add_run()
            r.text = seg_text
            r.font.name = FONT
            r.font.size = Pt(size)
            if seg_url:
                r.font.color.rgb = TEAL
                r.font.underline = True
                r.hyperlink.address = seg_url
            else:
                r.font.color.rgb = TEXT
    return tb

# Right Card: Software Stack, Code Links & LLM Disclosure
add_rect(s1, 6.95, 3.63, 5.93, 2.02, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=False)
add_rect(s1, 6.95, 3.63, 5.93, 0.36, fill=TEAL, line_color=None)
add_text(s1, 7.12, 3.69, 5.6, 0.24, "SOFTWARE TOOLS & REPRODUCIBLE CODE (GITHUB)",
         size=8.6, color=WHITE, bold=True)

GH_BASE = "https://github.com/rahul59294/IIMB_Task"
add_linked_bullets(s1, 7.10, 4.07, 5.63, 1.50, [
    ("Core Stack:", [("Python 3.14 (uv) — pandas, numpy, openpyxl, scipy, statsmodels (OLS, HC3, cluster SEs, VIF), matplotlib & python-pptx.", None)]),
    ("Repository:", [("github.com/rahul59294/IIMB_Task", GH_BASE), (" (README, requirements & full scripts).", None)]),
    ("Code Links:", [
        ("00_explore.py", f"{GH_BASE}/blob/main/scripts/00_explore.py"),
        ("  •  ", None),
        ("run_analysis.py", f"{GH_BASE}/blob/main/scripts/run_analysis.py"),
        ("  •  ", None),
        ("generate_charts.py", f"{GH_BASE}/blob/main/scripts/generate_charts.py"),
        ("  •  ", None),
        ("build_deck.py", f"{GH_BASE}/blob/main/scripts/build_deck.py"),
    ]),
    ("Data Outputs:", [
        ("merged_pe_deals_2019_2021.csv", f"{GH_BASE}/blob/main/outputs/merged_pe_deals_2019_2021.csv"),
        ("  •  ", None),
        ("IIMB_PE_VC_Analysis_Results.xlsx", f"{GH_BASE}/blob/main/outputs/IIMB_PE_VC_Analysis_Results.xlsx"),
        (" (22 sheets).", None),
    ]),
], size=8.0, space_after=5.0, line_spacing=1.20)

# LLM Disclosure Box (explicitly required by IIMB prompt!)
add_rect(s1, 6.95, 5.80, 5.93, 1.13, fill=GOLD_BG, line_color=GOLD, line_pt=1.0, rounded=True)
add_text(s1, 7.12, 5.88, 5.6, 0.22, "DISCLOSURE OF LLM / AI TOOL USAGE (PER SUBMISSION GUIDELINES)",
         size=8.1, color=NAVY, bold=True)
add_text(s1, 7.12, 6.13, 5.60, 0.72,
         "An AI coding assistant (Google Antigravity / Gemini) was used to assist with Python data-pipeline scripting, econometric diagnostics, matplotlib charting, and PPTX formatting. All source files were independently audited, and all quantitative outputs, assumptions, statistical tests, and economic interpretations were verified directly against the raw Excel workbooks.",
         size=7.9, color=TEXT, line_spacing=1.22)

# ===========================================================================
# SLIDE 2 — TOP 10 MOST ACTIVE INVESTORS (STEP 2)
# ===========================================================================
s2 = prs.slides.add_slide(blank_layout)
add_header(
    s2,
    "Step 2  •  Investor Activity & Syndicate Ranking",
    "Info Edge & Peak XV Lead Deal Volume; Capital Exposure Diverges Sharply Across Funds",
    2,
)

# White card behind main dual chart
add_rect(s2, 0.45, 1.14, 12.43, 4.42, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=False)
s2.shapes.add_picture("outputs/charts/s2_top10_investors.png", Inches(0.95), Inches(1.16), width=Inches(11.40))

# Footnote inside chart card
add_text(s2, 0.65, 5.33, 12.0, 0.19,
         "*Note: Total syndicated deal value reflects full round size for deals in which each investor participated (individual check sizes are not disclosed). Qualcomm Ventures includes Jio Platforms (US$9.87B, May-2020).",
         size=6.9, color=MUTED, italic=True)

# 3 Bottom Insight Cards
c_specs = [
    ("EARLY-STAGE VOLUME VS. GROWTH CHECKS",
     "Info Edge (41 deals, 13.1%) & Rainmatter Capital (23 deals, 7.3%) dominate deal frequency via smaller early checks (median US$3.4M & US$1.3M). Conversely, Prosus Ventures (23 deals) backs large growth rounds (median US$75.0M; US$5.0B syndicated) and Accel India averages a US$30.0M median round.",
     NAVY),
    ("TIE-BREAKING & EXCLUSIONS RULE",
     "From 1,158 total mentions across 314 deals, 172 'Others' entries were excluded, leaving 986 named mentions (372 unique funds). Ranks #8–#10 show a 3-way tie at 13 deals each (Unilever Ventures, Blume Ventures, AET Fund), ordered by syndicated value (US$475M > US$225M > US$57M). Next: Kalaari Capital (12 deals).",
     GOLD),
    ("PARENT-GROUP SENSITIVITY CHECK",
     "Keeping distinct fund entities separate matches standard PE/VC databases (e.g., Venture Intelligence). If affiliated funds were consolidated (deduplicating co-investments): Accel (India + USA) rises from #6 (19) → #5 (21 unique deals, US$1.8B), and Wipro (Ventures + Consumer Care) = 15 deals (tied #7 w/ Qualcomm).",
     TEAL),
]
cw = 4.01
cg = 0.20
for i, (head, body, clr) in enumerate(c_specs):
    cx = 0.45 + i * (cw + cg)
    add_rect(s2, cx, 5.72, cw, 1.24, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
    add_rect(s2, cx, 5.72, cw, 0.06, fill=clr, line_color=None)
    add_text(s2, cx + 0.14, 5.84, cw - 0.28, 0.22, head, size=7.8, color=clr, bold=True)
    add_text(s2, cx + 0.14, 6.08, cw - 0.28, 0.80, body, size=7.7, color=TEXT, line_spacing=1.20)

# ===========================================================================
# SLIDE 3 — INDUSTRY & SECTOR FOOTPRINT (STEP 3)
# ===========================================================================
s3 = prs.slides.add_slide(blank_layout)
add_header(
    s3,
    "Step 3  •  Industry & Sector Allocation",
    "IT & ITES Captures 75.5% of Deals; Top 4 Sectors Dominate Volume, Mega-Deals Skew Capital",
    3,
)

# Left Card: Heatmap
add_rect(s3, 0.45, 1.14, 6.72, 4.42, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
add_text(s3, 0.62, 1.22, 6.4, 0.24, "Top 10 Investors × Primary Sector Footprint (Deal Counts)",
         size=9.5, color=NAVY, bold=True)
s3.shapes.add_picture("outputs/charts/s3_investor_heatmap.png", Inches(0.50), Inches(1.48), width=Inches(6.60))

# Right Card: Market Top 10 Sectors (Volume vs Value)
add_rect(s3, 7.34, 1.14, 5.54, 4.42, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
s3.shapes.add_picture("outputs/charts/s3_sector_volume_value.png", Inches(7.41), Inches(1.22), width=Inches(5.40))

# Bottom 3 insight cards
s3_cards = [
    ("CORE DIGITAL CONCENTRATION",
     "Across all 314 deals, IT & ITES leads with 237 deals (75.5%), followed by Healthcare & Life Sciences (13), FMCG (11), Energy (9) & Travel (8). Just 4 Primary Sectors — Internet (66), B2B Software (65), Mobile App (52), and E-Commerce (30) — represent 67.8% of total deal volume.",
     NAVY),
    ("INVESTOR THESIS DIFFERENTIATION",
     "While every Top 10 investor concentrates in IT & ITES (60%–92% of deals), strategic mandates diverge: Blume (92% IT) & AET (85%; 8 Mobile App) are consumer-tech focused; Rainmatter leads Internet (13); Unilever blends Mobile App with Personal Care & Wellness; Qualcomm spans B2B SW & EV Mobility.",
     GOLD),
    ("VOLUME VS. CAPITAL SKEW",
     "Capital totals tell a sharply skewed story: just 2 single mega-deals — Jio Platforms (Mobile Services, US$9.87B, 48.1%) and BYJUS (Test Preparation, US$1.40B, 6.8%) — account for 54.9% of total disclosed funding (US$20.5B). Excluding them, E-Commerce, Mobile App & B2B SW lead.",
     CORAL),
]
for i, (head, body, clr) in enumerate(s3_cards):
    cx = 0.45 + i * (cw + cg)
    add_rect(s3, cx, 5.72, cw, 1.24, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
    add_rect(s3, cx, 5.72, cw, 0.06, fill=clr, line_color=None)
    add_text(s3, cx + 0.14, 5.84, cw - 0.28, 0.22, head, size=7.8, color=clr, bold=True)
    add_text(s3, cx + 0.14, 6.08, cw - 0.28, 0.80, body, size=7.7, color=TEXT, line_spacing=1.20)

# ===========================================================================
# SLIDE 4 — COMPANY AGE & CORRELATION WITH FUNDING ROUND (STEP 4)
# ===========================================================================
s4 = prs.slides.add_slide(blank_layout)
add_header(
    s4,
    "Step 4  •  Firm Maturity & Round Progression",
    "Startups Raise Capital at ~5.6 Yrs on Average; Funding Round Strongly Tracks Age (ρ = +0.57***)",
    4,
)

# Top-Left Card: Age by Industry
add_rect(s4, 0.45, 1.14, 6.12, 2.94, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
s4.shapes.add_picture("outputs/charts/s4_age_industry.png", Inches(0.51), Inches(1.20), width=Inches(6.00))

# Top-Right Card: Age vs Round Curve
add_rect(s4, 6.75, 1.14, 6.13, 2.94, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
s4.shapes.add_picture("outputs/charts/s4_age_round_curve.png", Inches(6.81), Inches(1.20), width=Inches(6.00))

# Bottom-Wide Card: Sector-level Spearman rho lollipop chart
add_rect(s4, 0.45, 4.21, 12.43, 1.97, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
s4.shapes.add_picture("outputs/charts/s4_sector_corr.png", Inches(0.56), Inches(4.26), width=Inches(12.20))

# Bottom compact takeaway bar (single clean ribbon with 3 inline findings)
add_rect(s4, 0.45, 6.30, 12.43, 0.67, fill=SOFT_BL, line_color=BORDER, line_pt=0.7, rounded=True)
s4_notes = [
    ("Overall Profile:", "Mean age 5.65 yrs (SD 4.08, median 5.0, range 0–25 yrs; 12 same-year startups)."),
    ("Round Ladder:", "Median age climbs monotonically from Seed (2y) → Series A (4y) → B (5y) → C (6y) → D (8y) → G+ (10y)."),
    ("Small-N Caveat:", "Full sector table in Excel. Sectors with n=3–4 show noisy extremes (e.g., Packaged Foods r=+0.996; IT Services n=3 r=−1.00 artifact)."),
]
nw = 4.00
for i, (pref, txt) in enumerate(s4_notes):
    nx = 0.60 + i * (nw + 0.12)
    add_text(s4, nx, 6.38, nw, 0.18, pref, size=7.6, color=NAVY, bold=True)
    add_text(s4, nx, 6.56, nw, 0.36, txt, size=7.4, color=TEXT, line_spacing=1.16)
    if i < 2:
        add_rect(s4, nx + nw + 0.04, 6.40, 0.012, 0.46, fill=BORDER, line_color=None)

# ===========================================================================
# SLIDE 5 — OLS REGRESSION ON FIRM REVENUE (STEP 5)
# ===========================================================================
s5 = prs.slides.add_slide(blank_layout)
add_header(
    s5,
    "Step 5  •  Econometric Regression Analysis",
    "Age, Funding Round & Sector Business Model Explain 70% of Log-Revenue Variance (n = 183)",
    5,
)

# Left Card: Forest Plot of M7
add_rect(s5, 0.45, 1.14, 6.66, 4.42, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
s5.shapes.add_picture("outputs/charts/s5_forest_plot.png", Inches(0.51), Inches(1.20), width=Inches(6.54))
add_text(s5, 0.63, 5.33, 6.35, 0.19,
         "Significance: *** p < 0.001, ** p < 0.01, * p < 0.05 (HC3 robust SEs). % impact = exp(β)−1 for dummies/unit steps; elasticity for ln(Amount).",
         size=6.7, color=MUTED, italic=True)

# Right Card: Compact Native PPTX Regression Comparison Table
add_rect(s5, 7.26, 1.14, 5.62, 4.42, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
add_text(s5, 7.42, 1.23, 5.30, 0.24, "Model Comparison Table (OLS  |  HC3 Robust SEs)",
         size=9.3, color=NAVY, bold=True)

# Pull exact numbers for 4 models
m1 = res["step5"]["m1_levels_all"]
m2 = res["step5"]["m2_levels_nojio_ctrl"]
m4 = res["step5"]["m4_ln_seq_ctrl_hc3"]
m7 = res["step5"]["m7_ln_sec_round_ctrl"]
m4c = res["step5"]["m4c_ln_seq_ctrl_cluster"]
mu = res["step5"]["m_uniq_latest"]

def fmt_est(mod, key, dec=3):
    if key not in mod["params"]:
        return "—"
    b = mod["params"][key]
    p = mod["pvalues"][key]
    st = "***" if p < 0.001 else ("**" if p < 0.01 else ("*" if p < 0.05 else ""))
    if abs(b) >= 10:
        return f"{b:+.1f}{st}"
    return f"{b:+.{dec}f}{st}"

def fmt_se(mod, key, dec=3):
    if key not in mod["bse"]:
        return ""
    se = mod["bse"][key]
    if se >= 10:
        return f"({se:.1f})"
    return f"({se:.{dec}f})"

k_amt = "Q('Amount(US$M)')"
k_b2b = "C(Sec_Grp, Treatment('Other Sectors'))[T.B2B Software]"
k_ec  = "C(Sec_Grp, Treatment('Other Sectors'))[T.E-Commerce]"
k_mob = "C(Sec_Grp, Treatment('Other Sectors'))[T.Mobile App]"

tbl_data = [
    ["Variable / Metric", "M1: Rev\n(All)", "M2: Rev\n(ex-Jio)", "M4: ln(Rev)\n(Ind. FE)", "M7: ln(Rev)\n(Sec. FE) ★"],
    ["Age (+1 yr)", f"{fmt_est(m1,'Age',1)}\n{fmt_se(m1,'Age',1)}", f"{fmt_est(m2,'Age',1)}\n{fmt_se(m2,'Age',1)}", f"{fmt_est(m4,'Age')}\n{fmt_se(m4,'Age')}", f"{fmt_est(m7,'Age')}\n{fmt_se(m7,'Age')}"],
    ["Round Order (+1 ser.)", "Cat. FE", "Cat. FE", f"{fmt_est(m4,'Round_Order')}\n{fmt_se(m4,'Round_Order')}", f"{fmt_est(m7,'Round_Order')}\n{fmt_se(m7,'Round_Order')}"],
    ["ln(Amt) / Amt ($M)", "—", f"{fmt_est(m2,k_amt,2)}\n{fmt_se(m2,k_amt,2)}", f"{fmt_est(m4,'ln_Amt')}\n{fmt_se(m4,'ln_Amt')}", f"{fmt_est(m7,'ln_Amt')}\n{fmt_se(m7,'ln_Amt')}"],
    ["Loss-Making / EBITDA", "—", f"{fmt_est(m2,'EBITDA',2)}\n{fmt_se(m2,'EBITDA',2)}", f"{fmt_est(m4,'Loss_Making')}\n{fmt_se(m4,'Loss_Making')}", f"{fmt_est(m7,'Loss_Making')}\n{fmt_se(m7,'Loss_Making')}"],
    ["B2B Software (vs Oth.)", "—", "—", "—", f"{fmt_est(m7,k_b2b)}\n{fmt_se(m7,k_b2b)}"],
    ["E-Commerce (vs Oth.)", "—", "—", "—", f"{fmt_est(m7,k_ec)}\n{fmt_se(m7,k_ec)}"],
    ["Mobile App (vs Oth.)", "—", "—", "—", f"{fmt_est(m7,k_mob)}\n{fmt_se(m7,k_mob)}"],
    ["Ind. / Sec. / Year FE", "Ind.", "Ind.+Yr", "Ind.+Yr", "Sec.+Yr"],
    ["Observations (n)", str(m1["nobs"]), str(m2["nobs"]), str(m4["nobs"]), str(m7["nobs"])],
    ["R²", f"{m1['r2']:.3f}", f"{m2['r2']:.3f}", f"{m4['r2']:.3f}", f"{m7['r2']:.3f}"],
    ["Adjusted R²", f"{m1['adj_r2']:.3f}", f"{m2['adj_r2']:.3f}", f"{m4['adj_r2']:.3f}", f"{m7['adj_r2']:.3f}"],
    ["F-Statistic", f"{m1['f_stat']:.2f}", f"{m2['f_stat']:.2f}", f"{m4['f_stat']:.2f}", f"{m7['f_stat']:.2f}"],
]

n_rows, n_cols = len(tbl_data), len(tbl_data[0])
t_shape = s5.shapes.add_table(n_rows, n_cols, Inches(7.38), Inches(1.48), Inches(5.38), Inches(3.10))
tbl = t_shape.table
col_widths = [1.54, 0.90, 0.94, 0.98, 1.02]
for j, cw_ in enumerate(col_widths):
    tbl.columns[j].width = Inches(cw_)

row_heights = [0.33] + [0.255]*7 + [0.185, 0.185, 0.185, 0.19, 0.185]
for i, rh in enumerate(row_heights):
    tbl.rows[i].height = Inches(rh)

for i in range(n_rows):
    for j in range(n_cols):
        cell = tbl.cell(i, j)
        val = tbl_data[i][j]
        is_hdr = (i == 0)
        is_stat = (i >= 8)
        is_pref = (j == 4)
        if is_hdr:
            bg_c = GOLD if is_pref else NAVY
            style_cell(cell, val, size=7.1, bold=True, color=WHITE, bg=bg_c,
                       align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER, pad_lr=0.04, pad_tb=0.02)
            set_cell_border(cell, bottom=("0F2942", 12700))
        elif is_stat:
            bg_c = GOLD_BG if (i == 11 and is_pref) else (SOFT_BL if i in (8, 11) else WHITE)
            style_cell(cell, val, size=6.9, bold=(i == 11 or j == 0 or (i == 11 and is_pref)),
                       color=NAVY if (i == 11 or j == 0) else TEXT, bg=bg_c,
                       align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER, pad_lr=0.04, pad_tb=0.015)
            bdr = ("0F2942", 9525) if i in (8, 12) else ("DCE3EA", 4762)
            top_b = ("0F2942", 9525) if i == 8 else None
            set_cell_border(cell, top=top_b, bottom=bdr)
        else:
            bg_c = RGBColor(0xFD, 0xFA, 0xF0) if is_pref else (RGBColor(0xFA, 0xFB, 0xFC) if i % 2 == 0 else WHITE)
            style_cell(cell, val, size=6.3, bold=(j == 0 or (is_pref and "***" in val)),
                       color=NAVY if j == 0 else TEXT, bg=bg_c,
                       align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER, pad_lr=0.04, pad_tb=0.01)
            set_cell_border(cell, bottom=("E2E8F0", 4762))

# Diagnostics mini-box under table
add_rect(s5, 7.38, 5.01, 5.38, 0.46, fill=SOFT_BL, line_color=BORDER, line_pt=0.6, rounded=True)
add_text(s5, 7.49, 5.04, 5.16, 0.40,
         f"Diagnostics & Robustness:  All core VIFs = 1.12–2.62 (no multicollinearity). Company-clustered SEs (M4) keep Age (p=0.001), Round (p<0.001), ln(Amt) (p=0.008) & Loss (p=0.001) highly sig. Unique-firm cross-section (n={mu['nobs']}, latest deal): Adj. R² = {mu['adj_r2']:.3f}.",
         size=6.8, color=TEXT, line_spacing=1.20)

# Bottom 3 insight cards
s5_cards = [
    ("WHY LOG-LINEAR BEATS NAIVE LEVELS",
     "In raw INR Cr (M1), Jio Platforms (INR 54,316 Cr, 18× Swiggy) collapses model fit to Adj. R² = 0.031 (F = 0.71, ns). Taking ln(Revenue) stabilizes variance and lifts fit dramatically: M7 explains 72.2% of variance (Adj. R² = 0.701, F = 37.3, p < 10⁻⁴²). M2 (levels ex-Jio) is driven largely by EBITDA mechanically.",
     CORAL),
    ("KEY ECONOMIC MAGNITUDES (M7)",
     "Holding other factors constant: +1 yr firm age → +13.7% revenue (p<0.001); +1 venture series step → +43.0% revenue (p<0.001); +10% deal size → +3.8% revenue (p=0.016). Loss-making firms (EBITDA < 0) show ~70% lower revenue, reflecting early pre-profit scaling. E-Commerce (+110%*) vs B2B SW (−73%***) mirrors GMV vs SaaS revenue recognition.",
     TEAL),
    ("LIMITATIONS & CAUSAL CAUTION",
     "Cross-sectional correlations — not causal effects. Endogeneity & reverse causality exist (higher revenue enables later/larger rounds). Deal-level repeats (48 firms) handled via clustered SEs & unique-firm check. Adding Debt/Cash drops n sharply (108/154); reported missingness (121 firms w/o rev) limits external validity.",
     NAVY),
]
for i, (head, body, clr) in enumerate(s5_cards):
    cx = 0.45 + i * (cw + cg)
    add_rect(s5, cx, 5.72, cw, 1.24, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
    add_rect(s5, cx, 5.72, cw, 0.06, fill=clr, line_color=None)
    add_text(s5, cx + 0.14, 5.84, cw - 0.28, 0.22, head, size=7.8, color=clr, bold=True)
    add_text(s5, cx + 0.14, 6.08, cw - 0.28, 0.80, body, size=7.6, color=TEXT, line_spacing=1.19)

# Save deck
out_path = "IIMB_PE_VC_Research_Associate_Assessment.pptx"
prs.save(out_path)
print(f"Saved presentation to {out_path} ({os.path.getsize(out_path):,} bytes, {len(prs.slides)} slides)")
