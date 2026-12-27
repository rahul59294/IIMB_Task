# IIM Bangalore — Tony James Centre for PE & VC
## Research Associate Written Assessment (2019–2021 PE/VC Deals)

Clean, concise Python analysis, charts, Excel workbook, and 5-slide presentation prepared for the **Research Associate** task at **The Tony James Centre for Private Equity and Venture Capital, IIM Bangalore**.

### Files
- **Final Deck (5 slides):** [`iimb.pptx`](iimb.pptx)
- **Analysis & Charts Script:** [`scripts/analysis.py`](scripts/analysis.py) — Steps 1–5, Excel export, and 6 charts
- **Results Workbook (10 sheets, incl. merged data):** [`outputs/IIMB_PE_VC_Analysis_Results.xlsx`](outputs/IIMB_PE_VC_Analysis_Results.xlsx)
- **Charts:** [`outputs/charts/`](outputs/charts/) — 6 PNG figures used in the presentation

### Headline Summary
| Step | Result |
|---|---|
| **1. Merge & Audit** | `TestDataFile1.xlsx` ≡ `TestDataFile2.xlsx` (dropped File 2), aligned `Stake (%)` & `Amount(INR Cr)`, dropped 1 duplicate (`Shipsy`, Nov-2019) → **314 unique deals, 254 firms, US\$20.5B disclosed (US\$10.6B ex-Jio).** |
| **2. Top 10 Investors** | Excluded 172 `"Others"` mentions (986 named / 372 unique). **Info Edge (41)**, **Peak XV (32)**, **Prosus (23)**, **Rainmatter (23)**, **Chiratae (20)**, **Accel India (19)**, **Qualcomm (15)**, and 3-way tie at **13** (**Unilever, Blume, AET** — tie-broken by syndicated round value). |
| **3. Industries & Sectors** | **IT & ITES = 75.5%** of deals. Top 4 sectors: `Internet` (66), `B2B Software` (65), `Mobile App` (52), `E-Commerce` (30) = **67.8%** of deals. By capital, Jio (`$9.87B`) + BYJUS (`$1.40B`) = **54.9%**. |
| **4. Age & Round** | Mean **5.6 yrs** (median **5.0 yrs**, range 0–25). Sequenced rounds (`Seed = 0`, `Pre-A = 0.5`, `A = 1`, …, `J = 10`; *n*=297): **`r = +0.48***`, `ρ = +0.57***`**. Median age climbs from Seed (2y) → Series G+ (10y). |
| **5. Revenue OLS** | Separate **`ln(Revenue)`** models (HC3 SEs, Year FE, *n*=183) to avoid Industry/Sector overlap: **Industry `Adj. R² = 0.632`** (`Age +0.138***`, `Round +0.512***` / +67%) and **Sector `Adj. R² = 0.690`** (`Age +0.142***`, `Round +0.467***` / +60%, `E-Comm +0.801*`, `B2B SW −1.333***`). Apples-to-apples Jio check: dropping Jio swings raw-level `Adj. R²` `0.987 → 0.719`, while `ln(Rev)` stays stable (`0.675 → 0.656`). |

### How to Re-Run
Raw assessment files (`TestDataFile1–3.xlsx`) are excluded via `.gitignore`. Place them in `data/` and run:

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
python scripts/analysis.py
```

### LLM / AI Disclosure
Google Antigravity (Gemini) assisted with Python scripting and chart generation. All datasets, outputs, and interpretations were verified against the raw Excel files.
