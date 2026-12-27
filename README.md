# IIM Bangalore — Tony James Centre for PE & VC
## Research Associate Written Assessment (2019–2021 Indian PE/VC Deals)

This repository contains the reproducible Python pipeline, econometric outputs, publication-grade visualizations, and final 5-slide presentation prepared for the **Research Associate** selection task at **The Tony James Centre for Private Equity and Venture Capital, IIM Bangalore**.

---

### Quick Links for Reviewers
- **Final 5-Slide Deck:** [`IIMB_PE_VC_Research_Associate_Assessment.pptx`](IIMB_PE_VC_Research_Associate_Assessment.pptx)
- **Full Analysis Workbook (22 sheets):** [`outputs/IIMB_PE_VC_Analysis_Results.xlsx`](outputs/IIMB_PE_VC_Analysis_Results.xlsx)
- **Merged & Cleaned Dataset (314 deals):** [`outputs/merged_pe_deals_2019_2021.csv`](outputs/merged_pe_deals_2019_2021.csv)
- **Machine-Readable Summary:** [`outputs/results_summary.json`](outputs/results_summary.json)
- **Source Code:**
  - [`scripts/00_explore.py`](scripts/00_explore.py) — Data audit, duplicate check, and edge-case inspection
  - [`scripts/run_analysis.py`](scripts/run_analysis.py) — End-to-end merge, investor/sector analysis, age correlations, and OLS regressions
  - [`scripts/generate_charts.py`](scripts/generate_charts.py) — 300 DPI matplotlib figure generation
  - [`scripts/build_deck.py`](scripts/build_deck.py) — Automated 5-slide PPTX deck builder

---

### Key Findings Summary

| Step | Focus | Headline Result |
|---|---|---|
| **Step 1** | Merge & Audit | `TestDataFile1.xlsx` ≡ `TestDataFile2.xlsx` (54 identical rows, 0 diffs) — File 2 dropped. Aligned `Stake (%)` vs `Amount(INR Cr)` schema. Dropped 1 exact duplicate (`Shipsy`, Nov-2019). **Final: 314 unique deals, 254 firms, US\$20.5B disclosed (US\$10.6B ex-Jio).** |
| **Step 2** | Top 10 Investors | Excluded 172 `"Others"` catch-all mentions (986 named / 372 unique funds). Leaders: **Info Edge (41 deals)**, **Peak XV Partners (32)**, **Prosus Ventures (23)**, **Rainmatter Capital (23)**, **Chiratae Ventures (20)**, **Accel India (19)**, **Qualcomm Ventures (15)**, and 3-way tie at **13** (**Unilever Ventures, Blume Ventures, AET Fund** — tie-broken by syndicated value). |
| **Step 3** | Industries & Sectors | **IT & ITES = 237/314 deals (75.5%)**. Top 4 Primary Sectors by volume: `Internet` (66), `B2B Software` (65), `Mobile App` (52), `E-Commerce` (30) — **67.8%** of deals. By capital, **Jio Platforms** (`Mobile Services`, US\$9.87B, 48.1%) & **BYJUS** (`Test Preparation`, US\$1.40B, 6.8%) represent **54.9%** of total disclosed funding. |
| **Step 4** | Age & Round Correlation | Overall age: **mean 5.65 yrs, median 5.0 yrs** (range 0–25). Across 297 sequenced equity rounds (`Seed = 0` → `Series J = 13`): **Pearson *r* = +0.497\*\*\***, **Spearman *ρ* = +0.566\*\*\*** (*Stage ρ = +0.741\*\*\**). Median age rises monotonically from Seed (2y) → Series A (4y) → B (5y) → C (6y) → D (8y) → G+ (10y). |
| **Step 5** | Revenue OLS | Naive levels (`M1`, *n*=193) suffer from Jio outlier (`Adj. R² = 0.031`). Preferred **log-linear `M7`** (`ln(Revenue)`, Sector + Year FE, HC3 robust SEs, *n*=183): **`R² = 0.722, Adj. R² = 0.701, F = 37.26`**. Significant drivers: `Age` (**+0.129\*\*\***, ~+13.7%/yr), `Round_Order` (**+0.358\*\*\***, ~+43%/series), `ln(Amount)` (**+0.378\***), `Loss_Making` (**−1.189\*\*\***, ~−70%), `E-Commerce` (**+0.743\***), `B2B Software` (**−1.328\*\*\***), `Mobile App` (**−0.897\***). Core VIFs: **1.12–2.62**. |

---

### Visual Previews

#### Top 10 Named Investors (Step 2)
![Top 10 Investors](outputs/charts/s2_top10_investors.png)

#### Investor × Sector Footprint & Market Allocation (Step 3)
![Investor Heatmap](outputs/charts/s3_investor_heatmap.png)
![Top 10 Sectors Volume vs Capital](outputs/charts/s3_sector_volume_value.png)

#### Firm Age & Round Correlation by Sector (Step 4)
![Sector Correlations](outputs/charts/s4_sector_corr.png)

#### Econometric Model M7 — Forest Plot (Step 5)
![Regression Forest Plot](outputs/charts/s5_forest_plot.png)

---

### Reproducibility Instructions
Raw assessment files (`TestDataFile1.xlsx`, `TestDataFile2.xlsx`, `TestDataFile3.xlsx`) are excluded from version control via `.gitignore`. To reproduce all outputs locally:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

# Place TestDataFile1.xlsx, TestDataFile2.xlsx, and TestDataFile3.xlsx inside data/
python scripts/00_explore.py
python scripts/run_analysis.py
python scripts/generate_charts.py
python scripts/build_deck.py
```

### Software Stack
Python 3.14 (`uv`), `pandas`, `numpy`, `openpyxl`, `scipy`, `statsmodels`, `matplotlib`, `python-pptx`.

### Disclosure of LLM / AI Tool Usage
Per the submission guidelines, an AI coding assistant (Google Antigravity / Gemini) was used to assist with Python data-pipeline scripting, econometric diagnostics, matplotlib charting, and PPTX formatting. All source files were independently audited, and all quantitative outputs, assumptions, statistical tests, and economic interpretations were verified directly against the raw Excel workbooks.
