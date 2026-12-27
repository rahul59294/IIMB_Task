"""
IIM Bangalore — Tony James Centre for Private Equity and Venture Capital
Research Associate Written Assessment: End-to-End Data Pipeline & Econometric Analysis

Steps covered:
  1. Load, audit, harmonize, merge, and deduplicate TestDataFile1-3.xlsx
  2. Parse investor syndicates & rank Top 10 named investors (+ parent-group sensitivity)
  3. Industry & Primary Sector breakdown for Top 10 investors & overall Top 10 funded sectors
  4. Firm age at funding by Industry/Sector & correlation with funding round (Pearson & Spearman)
  5. OLS Regressions of Revenue (levels & log) on firm characteristics, funding rounds & controls
"""

import json
import os
import warnings
import numpy as np
import pandas as pd
from scipy import stats
import statsmodels.api as sm
import statsmodels.formula.api as smf
from statsmodels.stats.outliers_influence import variance_inflation_factor

warnings.filterwarnings("ignore")

os.makedirs("outputs", exist_ok=True)

# ---------------------------------------------------------------------------
# STEP 1: LOAD, AUDIT, MERGE & CLEAN
# ---------------------------------------------------------------------------
df1 = pd.read_excel("data/TestDataFile1.xlsx")
df2 = pd.read_excel("data/TestDataFile2.xlsx")
df3 = pd.read_excel("data/TestDataFile3.xlsx")

audit = {
    "file1_rows": len(df1),
    "file2_rows": len(df2),
    "file3_rows": len(df3),
    "file1_cols": list(df1.columns),
    "file3_cols": list(df3.columns),
    "file1_eq_file2": bool(df1.equals(df2)),
    "file1_date_range": f"{df1['Date'].min().strftime('%b-%Y')} to {df1['Date'].max().strftime('%b-%Y')}",
    "file3_date_range": f"{df3['Date'].min().strftime('%b-%Y')} to {df3['Date'].max().strftime('%b-%Y')}",
}

df1["Source_File"] = "TestDataFile1.xlsx"
df3["Source_File"] = "TestDataFile3.xlsx"

# Drop exact duplicate file (TestDataFile2 == TestDataFile1)
raw_merged = pd.concat([df1, df3], ignore_index=True, sort=False)
audit["rows_after_dropping_file2"] = len(raw_merged)

# Drop exact duplicate deal row(s) across business columns (excl. Source_File)
biz_cols = [c for c in raw_merged.columns if c != "Source_File"]
dup_mask = raw_merged.duplicated(subset=biz_cols, keep="first")
dup_rows = raw_merged[dup_mask][["Company", "Date", "Round(By Series)", "Amount(US$M)", "Amount(INR Cr)", "Investors"]]
audit["exact_dup_rows_dropped"] = int(dup_mask.sum())
audit["dropped_deals"] = [
    f"{r['Company']} ({r['Date'].strftime('%b-%Y')}, {r['Round(By Series)']}, US${r['Amount(US$M)']}M)"
    for _, r in dup_rows.iterrows()
]

df = raw_merged[~dup_mask].copy().reset_index(drop=True)

# Clean string columns
for col in ["Company", "Industry", "Sector", "Round(By Series)", "Stage", "Investors"]:
    df[col] = df[col].astype(str).str.strip()

# Derive Primary Sector: text before '(' or ' - '
df["Primary_Sector"] = (
    df["Sector"]
    .str.split("(").str[0]
    .str.split(" - ").str[0]
    .str.strip()
)

# Date & Age features
df["Deal_Year"] = df["Date"].dt.year
df["Deal_Month"] = df["Date"].dt.to_period("M").astype(str)
df["Age"] = df["Deal_Year"] - df["Year Founded"]

# Ordinal mapping for venture equity rounds (non-sequential rounds excluded as NaN)
ROUND_ORDER = {
    "Seed": 0,
    "Pre-Series A": 1,
    "Series A": 2,
    "Pre-Series B": 3,
    "Series B": 4,
    "Pre-Series C": 5,
    "Series C": 6,
    "Series D": 7,
    "Series E": 8,
    "Series F": 9,
    "Series G": 10,
    "Series H": 11,
    "Series I": 12,
    "Series J": 13,
}
df["Round_Order"] = df["Round(By Series)"].map(ROUND_ORDER)

# Clean Stage order (Early=1, Growth=2, Late=3; Buyout/Other=NaN)
STAGE_ORDER = {"Early": 1, "Growth": 2, "Late": 3}
df["Stage_Order"] = df["Stage"].map(STAGE_ORDER)

# Standardized Industry & Round group for cleaner regression interpretation
# (Keep exact labels too)
audit["final_rows"] = len(df)
audit["unique_companies"] = int(df["Company"].nunique())
audit["repeat_companies"] = int((df["Company"].value_counts() > 1).sum())
audit["unique_industries"] = int(df["Industry"].nunique())
audit["unique_raw_sectors"] = int(df["Sector"].nunique())
audit["unique_primary_sectors"] = int(df["Primary_Sector"].nunique())
audit["missing_amount_usd"] = int(df["Amount(US$M)"].isna().sum())
audit["missing_amount_inr"] = int(df["Amount(INR Cr)"].isna().sum())
audit["missing_stake"] = int(df["Stake (%)"].isna().sum())
audit["missing_revenue"] = int(df["Revenue (INR Cr)"].isna().sum())
audit["missing_ebitda"] = int(df["EBITDA (INR Cr)"].isna().sum())
audit["missing_pat"] = int(df["PAT (INR Cr)"].isna().sum())
audit["missing_debt"] = int(df["Total Debt (INR Cr)"].isna().sum())
audit["missing_cash"] = int(df["Cash & Cash Equ. (INR Cr)"].isna().sum())
audit["total_funding_usd_m"] = float(df["Amount(US$M)"].sum())
audit["total_funding_usd_m_ex_jio"] = float(df.loc[df["Company"] != "Jio Platforms", "Amount(US$M)"].sum())
audit["missing_months"] = "July 2019 (0 deals between File 1 end Jun-19 and File 3 start Aug-19)"

# Check if any missing USD has INR Cr
audit["missing_usd_but_has_inr"] = int((df["Amount(US$M)"].isna() & df["Amount(INR Cr)"].notna()).sum())

# Save merged dataset
col_order = [
    "Company", "Industry", "Sector", "Primary_Sector",
    "Amount(US$M)", "Amount(INR Cr)", "Stake (%)",
    "Round(By Series)", "Round_Order", "Stage", "Stage_Order",
    "Investors", "Date", "Deal_Year", "Deal_Month", "Year Founded", "Age",
    "Revenue (INR Cr)", "EBITDA (INR Cr)", "PAT (INR Cr)",
    "Total Debt (INR Cr)", "Cash & Cash Equ. (INR Cr)", "Source_File"
]
df = df[col_order]
df.to_csv("outputs/merged_pe_deals_2019_2021.csv", index=False)

# ---------------------------------------------------------------------------
# STEP 2: SEGREGATE INVESTORS & TOP 10 INVESTORS
# ---------------------------------------------------------------------------
inv_records = []
for idx, row in df.iterrows():
    parts = [p.strip() for p in str(row["Investors"]).split(",") if p.strip()]
    # Deduplicate within deal if ever present
    seen = set()
    for p in parts:
        if p in seen:
            continue
        seen.add(p)
        inv_records.append({
            "Deal_ID": idx,
            "Company": row["Company"],
            "Industry": row["Industry"],
            "Primary_Sector": row["Primary_Sector"],
            "Sector": row["Sector"],
            "Amount_USM": row["Amount(US$M)"],
            "Round": row["Round(By Series)"],
            "Stage": row["Stage"],
            "Date": row["Date"],
            "Deal_Year": row["Deal_Year"],
            "Investor": p,
            "N_Syndicate": len(parts),
            "Is_Others": p.lower() in {"others", "other", "undisclosed"},
        })

df_inv_all = pd.DataFrame(inv_records)
df_inv = df_inv_all[~df_inv_all["Is_Others"]].copy()

others_count = int(df_inv_all["Is_Others"].sum())
total_mentions = len(df_inv_all)
named_mentions = len(df_inv)
unique_named_investors = int(df_inv["Investor"].nunique())

inv_summary = (
    df_inv.groupby("Investor")
    .agg(
        Deals=("Deal_ID", "nunique"),
        Unique_Companies=("Company", "nunique"),
        Syndicated_Amount_USM=("Amount_USM", "sum"),
        Disclosed_Amount_Deals=("Amount_USM", "count"),
        Avg_Deal_Size_USM=("Amount_USM", "mean"),
        Median_Deal_Size_USM=("Amount_USM", "median"),
    )
    .sort_values(["Deals", "Syndicated_Amount_USM"], ascending=[False, False])
    .reset_index()
)
inv_summary["Rank"] = np.arange(1, len(inv_summary) + 1)
inv_summary["Deal_Share_Pct"] = inv_summary["Deals"] / len(df) * 100

top10_inv = inv_summary.head(10).copy()
top10_names = list(top10_inv["Investor"])

# Tie check at rank 10
ties_at_10 = inv_summary[inv_summary["Deals"] == top10_inv.iloc[-1]["Deals"]]

# Parent-group consolidation sensitivity (e.g., Accel India+USA, Wipro, TPG, Bain)
GROUP_MAP = {
    "Accel India": "Accel (India + USA)",
    "Accel USA": "Accel (India + USA)",
    "Wipro Ventures": "Wipro (Ventures + Consumer Care)",
    "Wipro Consumer Care Ventures": "Wipro (Ventures + Consumer Care)",
    "TPG Growth": "TPG (Growth + Capital)",
    "TPG Capital": "TPG (Growth + Capital)",
    "Bain Capital": "Bain Capital (PE + Ventures)",
    "Bain Capital Ventures": "Bain Capital (PE + Ventures)",
}
df_inv_grp = df_inv.copy()
df_inv_grp["Investor_Group"] = df_inv_grp["Investor"].map(lambda x: GROUP_MAP.get(x, x))
grp_summary = (
    df_inv_grp.groupby("Investor_Group")
    .agg(Deals=("Deal_ID", "nunique"), Syndicated_Amount_USM=("Amount_USM", "sum"))
    .sort_values(["Deals", "Syndicated_Amount_USM"], ascending=[False, False])
    .reset_index()
    .head(12)
)

# ---------------------------------------------------------------------------
# STEP 3: TOP 10 INVESTORS -> INDUSTRIES & SECTORS; OVERALL TOP 10 SECTORS
# ---------------------------------------------------------------------------
df_top10_deals = df_inv[df_inv["Investor"].isin(top10_names)].copy()

# Matrix: Top 10 investors x Industry
inv_ind_ct = pd.crosstab(df_top10_deals["Investor"], df_top10_deals["Industry"]).loc[top10_names]
# Matrix: Top 10 investors x Primary Sector
inv_sec_ct = pd.crosstab(df_top10_deals["Investor"], df_top10_deals["Primary_Sector"]).loc[top10_names]

# Compact summary per Top 10 investor
top10_profile = []
for inv in top10_names:
    sub = df_top10_deals[df_top10_deals["Investor"] == inv]
    ind_vc = sub["Industry"].value_counts()
    sec_vc = sub["Primary_Sector"].value_counts()
    stage_vc = sub["Stage"].value_counts()
    top10_profile.append({
        "Investor": inv,
        "Deals": int(sub["Deal_ID"].nunique()),
        "Unique_Companies": int(sub["Company"].nunique()),
        "Top_Industry": f"{ind_vc.index[0]} ({ind_vc.iloc[0]})",
        "IT_ITES_Share_Pct": round(ind_vc.get("IT & ITES", 0) / len(sub) * 100, 1),
        "N_Industries": int(len(ind_vc)),
        "Top_3_Sectors": ", ".join([f"{k} ({v})" for k, v in sec_vc.head(3).items()]),
        "N_Sectors": int(len(sec_vc)),
        "Early_Pct": round(stage_vc.get("Early", 0) / len(sub) * 100, 1),
        "Growth_Pct": round(stage_vc.get("Growth", 0) / len(sub) * 100, 1),
        "Late_Pct": round(stage_vc.get("Late", 0) / len(sub) * 100, 1),
        "Syndicated_USM": round(float(sub["Amount_USM"].sum()), 2),
    })
df_top10_profile = pd.DataFrame(top10_profile)

# Overall Primary Sector funding summary (ALL 314 deals)
sec_summary = (
    df.groupby("Primary_Sector")
    .agg(
        Deals=("Company", "count"),
        Unique_Companies=("Company", "nunique"),
        Total_Funding_USM=("Amount(US$M)", "sum"),
        Disclosed_Deals=("Amount(US$M)", "count"),
        Avg_Funding_USM=("Amount(US$M)", "mean"),
        Median_Funding_USM=("Amount(US$M)", "median"),
    )
    .reset_index()
)
sec_summary["Deal_Share_Pct"] = sec_summary["Deals"] / len(df) * 100
sec_summary["Funding_Share_Pct"] = sec_summary["Total_Funding_USM"] / df["Amount(US$M)"].sum() * 100
sec_summary_by_deals = sec_summary.sort_values(["Deals", "Total_Funding_USM"], ascending=[False, False]).reset_index(drop=True)
sec_summary_by_amt = sec_summary.sort_values("Total_Funding_USM", ascending=False).reset_index(drop=True)

# Also Top 10 raw Sector strings for completeness
raw_sec_summary = (
    df.groupby("Sector")
    .agg(Deals=("Company", "count"), Total_Funding_USM=("Amount(US$M)", "sum"))
    .sort_values(["Deals", "Total_Funding_USM"], ascending=[False, False])
    .reset_index()
)

# Overall Industry funding summary
ind_summary = (
    df.groupby("Industry")
    .agg(
        Deals=("Company", "count"),
        Unique_Companies=("Company", "nunique"),
        Total_Funding_USM=("Amount(US$M)", "sum"),
        Median_Funding_USM=("Amount(US$M)", "median"),
    )
    .sort_values(["Deals", "Total_Funding_USM"], ascending=[False, False])
    .reset_index()
)
ind_summary["Deal_Share_Pct"] = ind_summary["Deals"] / len(df) * 100

# Top 10 sectors within Top 10 investors specifically
top10_inv_sec_summary = (
    df_top10_deals.groupby("Primary_Sector")
    .agg(Investor_Deal_Links=("Deal_ID", "count"), Unique_Deals=("Deal_ID", "nunique"))
    .sort_values(["Investor_Deal_Links", "Unique_Deals"], ascending=[False, False])
    .reset_index()
)

# ---------------------------------------------------------------------------
# STEP 4: COMPANY AGE BY INDUSTRY & SECTOR; CORRELATION WITH FUNDING ROUND
# ---------------------------------------------------------------------------
age_by_ind = (
    df.groupby("Industry")
    .agg(
        N_Deals=("Age", "count"),
        Mean_Age=("Age", "mean"),
        Median_Age=("Age", "median"),
        SD_Age=("Age", "std"),
        Min_Age=("Age", "min"),
        Max_Age=("Age", "max"),
    )
    .sort_values("N_Deals", ascending=False)
    .reset_index()
)

age_by_sec = (
    df.groupby("Primary_Sector")
    .agg(
        N_Deals=("Age", "count"),
        Mean_Age=("Age", "mean"),
        Median_Age=("Age", "median"),
        SD_Age=("Age", "std"),
        Min_Age=("Age", "min"),
        Max_Age=("Age", "max"),
    )
    .sort_values("N_Deals", ascending=False)
    .reset_index()
)

# Overall correlations (Age vs Round_Order, sequenced rounds only)
df_seq = df.dropna(subset=["Round_Order"]).copy()
pearson_all = stats.pearsonr(df_seq["Age"], df_seq["Round_Order"])
spearman_all = stats.spearmanr(df_seq["Age"], df_seq["Round_Order"])

# Also Stage correlation (Early=1, Growth=2, Late=3)
df_stg = df.dropna(subset=["Stage_Order"]).copy()
spearman_stg = stats.spearmanr(df_stg["Age"], df_stg["Stage_Order"])

# Correlation by Primary Sector (where n >= 3 sequenced rounds and variance > 0)
corr_sec_rows = []
for sec, grp in df_seq.groupby("Primary_Sector"):
    n = len(grp)
    if n >= 3 and grp["Age"].nunique() > 1 and grp["Round_Order"].nunique() > 1:
        pr, pp = stats.pearsonr(grp["Age"], grp["Round_Order"])
        sr, sp = stats.spearmanr(grp["Age"], grp["Round_Order"])
        corr_sec_rows.append({
            "Primary_Sector": sec,
            "N_Sequenced": n,
            "Mean_Age": round(grp["Age"].mean(), 2),
            "Median_Age": round(grp["Age"].median(), 2),
            "Mean_Round_Order": round(grp["Round_Order"].mean(), 2),
            "Pearson_r": round(float(pr), 4),
            "Pearson_p": round(float(pp), 4),
            "Spearman_rho": round(float(sr), 4),
            "Spearman_p": round(float(sp), 4),
        })
df_corr_sec = pd.DataFrame(corr_sec_rows).sort_values("N_Sequenced", ascending=False).reset_index(drop=True)

# Correlation by Industry (where n >= 3 sequenced rounds and variance > 0)
corr_ind_rows = []
for ind, grp in df_seq.groupby("Industry"):
    n = len(grp)
    if n >= 3 and grp["Age"].nunique() > 1 and grp["Round_Order"].nunique() > 1:
        pr, pp = stats.pearsonr(grp["Age"], grp["Round_Order"])
        sr, sp = stats.spearmanr(grp["Age"], grp["Round_Order"])
        corr_ind_rows.append({
            "Industry": ind,
            "N_Sequenced": n,
            "Mean_Age": round(grp["Age"].mean(), 2),
            "Median_Age": round(grp["Age"].median(), 2),
            "Pearson_r": round(float(pr), 4),
            "Pearson_p": round(float(pp), 4),
            "Spearman_rho": round(float(sr), 4),
            "Spearman_p": round(float(sp), 4),
        })
df_corr_ind = pd.DataFrame(corr_ind_rows).sort_values("N_Sequenced", ascending=False).reset_index(drop=True)

# Mean Age by Round
age_by_round = (
    df_seq.groupby(["Round_Order", "Round(By Series)"])
    .agg(N=("Age", "count"), Mean_Age=("Age", "mean"), Median_Age=("Age", "median"))
    .reset_index()
    .sort_values("Round_Order")
)

# ---------------------------------------------------------------------------
# STEP 5: REGRESSION ANALYSIS — REVENUE (DV)
# ---------------------------------------------------------------------------
# Build clean regression dataset
df_reg = df.copy()
df_reg["Rev"] = df_reg["Revenue (INR Cr)"]
df_reg["ln_Rev"] = np.log(df_reg["Rev"])
df_reg["ln_Amt"] = np.log(df_reg["Amount(US$M)"])
df_reg["EBITDA"] = df_reg["EBITDA (INR Cr)"]
df_reg["PAT"] = df_reg["PAT (INR Cr)"]
df_reg["Cash"] = df_reg["Cash & Cash Equ. (INR Cr)"]
df_reg["Debt"] = df_reg["Total Debt (INR Cr)"]

# Grouped Industry (keep top 5 + Other so df aren't burned by n=1 industries!)
top_ind_list = ["IT & ITES", "Healthcare & Life Sciences", "FMCG", "Travel & Transport", "BFSI"]
# Check non-missing Revenue counts per Industry
rev_ind_counts = df_reg.dropna(subset=["Rev"])["Industry"].value_counts()
top_ind_reg = list(rev_ind_counts[rev_ind_counts >= 5].index)
df_reg["Ind_Grp"] = df_reg["Industry"].where(df_reg["Industry"].isin(top_ind_reg), "Other Industries")

# Grouped Primary Sector (keep top 5 sectors with >=5 rev obs + Other)
rev_sec_counts = df_reg.dropna(subset=["Rev"])["Primary_Sector"].value_counts()
top_sec_reg = list(rev_sec_counts[rev_sec_counts >= 5].index)
df_reg["Sec_Grp"] = df_reg["Primary_Sector"].where(df_reg["Primary_Sector"].isin(top_sec_reg), "Other Sectors")

# Round Group (clean categorical dummies for non-linear round effects)
def map_round_grp(r):
    if r == "Seed":
        return "Seed"
    elif r in ["Pre-Series A", "Series A"]:
        return "Series A / Pre-A"
    elif r in ["Pre-Series B", "Series B"]:
        return "Series B / Pre-B"
    elif r in ["Pre-Series C", "Series C"]:
        return "Series C / Pre-C"
    elif r in ["Series D", "Series E", "Series F", "Series G", "Series H", "Series I", "Series J"]:
        return "Series D+"
    else:
        return "Non-Seq (Equity/Debt/Other)"

df_reg["Round_Grp"] = df_reg["Round(By Series)"].apply(map_round_grp)

# Check control variable coverage on Revenue != NaN
df_r = df_reg.dropna(subset=["Rev"]).copy()
print("=== STEP 5 SAMPLE COVERAGE (Revenue non-missing = {}) ===".format(len(df_r)))
print("Industry counts (Rev non-missing):\n", rev_ind_counts.to_string())
print("\nPrimary Sector counts >=5 (Rev non-missing):\n", rev_sec_counts[rev_sec_counts >= 5].to_string())
print("\nRound_Grp counts (Rev non-missing):\n", df_r["Round_Grp"].value_counts().to_string())
print("\nNon-missing controls when Rev is non-missing:")
for c in ["Age", "Round_Order", "Stage_Order", "Amount(US$M)", "EBITDA", "PAT", "Cash", "Debt"]:
    print(f"  {c}: {df_r[c].notna().sum()} / {len(df_r)}")
print("Complete cases (Rev + Age + Round_Order + Amount_USD + EBITDA):",
      df_r.dropna(subset=["Age", "Round_Order", "Amount(US$M)", "EBITDA"]).shape[0])
print("Complete cases (Rev + Age + Round_Order + Amount_USD + EBITDA + Cash):",
      df_r.dropna(subset=["Age", "Round_Order", "Amount(US$M)", "EBITDA", "Cash"]).shape[0])

# Add derived controls directly on df_reg so all subsets inherit them
df_reg["Deal_Year_str"] = df_reg["Deal_Year"].astype(str)
df_reg["Loss_Making"] = np.where(df_reg["EBITDA"].notna(), (df_reg["EBITDA"] < 0).astype(float), np.nan)
df_reg["Stage_Grp"] = df_reg["Stage"].where(df_reg["Stage"].isin(["Early", "Growth", "Late"]), "Other/Buyout")

# Clean dataset for sequenced rounds + Rev + Amount_USD + EBITDA
d_all = df_reg.dropna(subset=["Rev", "Age"]).copy()
d_seq = df_reg.dropna(subset=["Rev", "Age", "Round_Order"]).copy()
d_seq_nojio = d_seq[d_seq["Company"] != "Jio Platforms"].copy()
d_ctrl = df_reg.dropna(subset=["Rev", "Age", "Round_Order", "Amount(US$M)", "EBITDA"]).copy()
d_ctrl_nojio = d_ctrl[d_ctrl["Company"] != "Jio Platforms"].copy()
d_all_ctrl = df_reg.dropna(subset=["Rev", "Age", "Amount(US$M)", "EBITDA"]).copy()
d_all_nojio_ctrl = d_all_ctrl[d_all_ctrl["Company"] != "Jio Platforms"].copy()

# 1. Model 1: Levels (All firms, n=193) — Revenue ~ Age + Ind_Grp + Round_Grp (HC3)
f1 = "Rev ~ Age + C(Ind_Grp, Treatment('IT & ITES')) + C(Round_Grp, Treatment('Seed'))"
m1 = smf.ols(f1, data=d_all).fit(cov_type="HC3")

# 2. Model 2: Levels (Excl. Jio Platforms, n=189) — Revenue ~ Age + Ind_Grp + Round_Grp + Controls
f2 = "Rev ~ Age + C(Ind_Grp, Treatment('IT & ITES')) + C(Round_Grp, Treatment('Seed')) + Q('Amount(US$M)') + EBITDA + C(Deal_Year_str)"
m2 = smf.ols(f2, data=d_all_nojio_ctrl).fit(cov_type="HC3")

# 3. Model 3: Log-Linear (All firms, n=193) — ln(Revenue) ~ Age + Ind_Grp + Round_Grp
f3 = "ln_Rev ~ Age + C(Ind_Grp, Treatment('IT & ITES')) + C(Round_Grp, Treatment('Seed'))"
m3 = smf.ols(f3, data=d_all).fit(cov_type="HC3")

# 4. Model 4: Log-Linear + Controls (All sequenced + disclosed USD & EBITDA, n=183)
f4 = "ln_Rev ~ Age + Round_Order + ln_Amt + Loss_Making + C(Ind_Grp, Treatment('IT & ITES')) + C(Deal_Year_str)"
m4 = smf.ols(f4, data=d_ctrl).fit(cov_type="HC3")

# 5. Model 5: Log-Linear + Sector Dummies (Excl. Jio) + Round_Grp + Controls
f5 = "ln_Rev ~ Age + C(Sec_Grp, Treatment('Other Sectors')) + C(Round_Grp, Treatment('Seed')) + ln_Amt + Loss_Making + C(Deal_Year_str)"
m5 = smf.ols(f5, data=d_all_nojio_ctrl).fit(cov_type="HC3")

# 6. Model 6: Same as M4 but clustered by Company (robustness check for repeat deals!)
m4_clust = smf.ols(f4, data=d_ctrl).fit(cov_type="cluster", cov_kwds={"groups": d_ctrl["Company"]})

# 7. Model 7: Full Controls with Sec_Grp + Round_Order on sequenced firms
m7 = smf.ols("ln_Rev ~ Age + Round_Order + ln_Amt + Loss_Making + C(Sec_Grp, Treatment('Other Sectors')) + C(Deal_Year_str)",
             data=d_ctrl).fit(cov_type="HC3")

# Print regression summaries cleanly
for name, mod in [
    ("M1: Rev (INR Cr) | All Firms (HC3)", m1),
    ("M2: Rev (INR Cr) | Excl. Jio + Controls (HC3)", m2),
    ("M3: ln(Rev) | All Firms (HC3)", m3),
    ("M4: ln(Rev) | Sequenced + Controls (HC3)", m4),
    ("M4c: ln(Rev) | Sequenced + Controls (Clustered by Company)", m4_clust),
    ("M5: ln(Rev) | Sector Dummies + Controls Excl. Jio (HC3)", m5),
    ("M7: ln(Rev) | Sector Dummies + Round_Order + Controls (HC3)", m7),
]:
    print(f"\n{'='*70}\n{name}\nN={int(mod.nobs)}, R2={mod.rsquared:.4f}, Adj.R2={mod.rsquared_adj:.4f}, F={mod.fvalue:.2f} (p={mod.f_pvalue:.2e})")
    tbl = pd.DataFrame({
        "coef": mod.params,
        "se": mod.bse,
        "t": mod.tvalues,
        "p": mod.pvalues,
    })
    print(tbl.round(4).to_string())

# VIF check on numeric + key dummy predictors in M4
X_vif = sm.add_constant(d_ctrl[["Age", "Round_Order", "ln_Amt", "Loss_Making"]])
vif_df = pd.DataFrame({
    "Variable": X_vif.columns,
    "VIF": [variance_inflation_factor(X_vif.values, i) for i in range(X_vif.shape[1])]
})
print("\n--- VIF Check (Core Predictors in M4) ---")
print(vif_df.round(3).to_string(index=False))

# Check unique-firm cross-section robustness (keep latest deal per company)
d_uniq = df_reg.sort_values("Date").drop_duplicates(subset=["Company"], keep="last").dropna(subset=["Rev", "Age", "Round_Order", "Amount(US$M)", "EBITDA"]).copy()
d_uniq["Deal_Year_str"] = d_uniq["Deal_Year"].astype(str)
m_uniq = smf.ols(f4, data=d_uniq).fit(cov_type="HC3")
print(f"\n--- Unique-Firm Latest-Deal Robustness: N={int(m_uniq.nobs)}, R2={m_uniq.rsquared:.4f}, Adj.R2={m_uniq.rsquared_adj:.4f} ---")
print(pd.DataFrame({"coef": m_uniq.params, "se": m_uniq.bse, "p": m_uniq.pvalues}).round(4).to_string())

# ---------------------------------------------------------------------------
# SAVE STRUCTURED OUTPUTS (EXCEL + JSON)
# ---------------------------------------------------------------------------
def mod_to_dict(mod):
    return {
        "nobs": int(mod.nobs),
        "r2": round(float(mod.rsquared), 4),
        "adj_r2": round(float(mod.rsquared_adj), 4),
        "f_stat": round(float(mod.fvalue), 2) if mod.fvalue is not None else None,
        "f_pval": float(mod.f_pvalue) if mod.f_pvalue is not None else None,
        "params": {k: round(float(v), 4) for k, v in mod.params.items()},
        "bse": {k: round(float(v), 4) for k, v in mod.bse.items()},
        "tvalues": {k: round(float(v), 3) for k, v in mod.tvalues.items()},
        "pvalues": {k: float(v) for k, v in mod.pvalues.items()},
    }

def mod_to_df(mod):
    return pd.DataFrame({
        "Variable": mod.params.index,
        "Coefficient": mod.params.values,
        "Std_Error": mod.bse.values,
        "t_stat": mod.tvalues.values,
        "p_value": mod.pvalues.values,
        "CI_Low_95": mod.conf_int()[0].values,
        "CI_High_95": mod.conf_int()[1].values,
    })

results = {
    "audit": audit,
    "step2": {
        "total_mentions": total_mentions,
        "others_excluded": others_count,
        "named_mentions": named_mentions,
        "unique_named_investors": unique_named_investors,
        "top10": top10_inv.to_dict(orient="records"),
        "ties_at_10": ties_at_10[["Investor", "Deals", "Syndicated_Amount_USM"]].to_dict(orient="records"),
        "parent_group_sensitivity": grp_summary.to_dict(orient="records"),
    },
    "step3": {
        "top10_investor_profiles": df_top10_profile.to_dict(orient="records"),
        "top10_sectors_by_deals": sec_summary_by_deals.head(10).to_dict(orient="records"),
        "top10_sectors_by_funding": sec_summary_by_amt.head(10).to_dict(orient="records"),
        "top10_industries": ind_summary.head(10).to_dict(orient="records"),
        "top10_inv_sectors": top10_inv_sec_summary.head(10).to_dict(orient="records"),
        "inv_industry_matrix": inv_ind_ct.to_dict(),
        "inv_sector_top8_matrix": inv_sec_ct[list(top10_inv_sec_summary["Primary_Sector"].head(8))].to_dict(),
    },
    "step4": {
        "overall_age": {
            "mean": round(float(df["Age"].mean()), 2),
            "median": round(float(df["Age"].median()), 2),
            "std": round(float(df["Age"].std()), 2),
            "min": int(df["Age"].min()),
            "max": int(df["Age"].max()),
        },
        "overall_corr": {
            "n_sequenced": len(df_seq),
            "pearson_r": round(float(pearson_all.statistic), 4),
            "pearson_p": float(pearson_all.pvalue),
            "spearman_rho": round(float(spearman_all.statistic), 4),
            "spearman_p": float(spearman_all.pvalue),
            "stage_spearman_rho": round(float(spearman_stg.statistic), 4),
            "stage_spearman_p": float(spearman_stg.pvalue),
        },
        "age_by_industry": age_by_ind.round(2).to_dict(orient="records"),
        "age_by_sector_top12": age_by_sec.head(12).round(2).to_dict(orient="records"),
        "corr_by_sector": df_corr_sec.to_dict(orient="records"),
        "corr_by_industry": df_corr_ind.to_dict(orient="records"),
        "age_by_round": age_by_round.round(2).to_dict(orient="records"),
    },
    "step5": {
        "m1_levels_all": mod_to_dict(m1),
        "m2_levels_nojio_ctrl": mod_to_dict(m2),
        "m3_ln_all": mod_to_dict(m3),
        "m4_ln_seq_ctrl_hc3": mod_to_dict(m4),
        "m4c_ln_seq_ctrl_cluster": mod_to_dict(m4_clust),
        "m5_ln_sec_ctrl_nojio": mod_to_dict(m5),
        "m7_ln_sec_round_ctrl": mod_to_dict(m7),
        "m_uniq_latest": mod_to_dict(m_uniq),
        "vif": vif_df.round(3).to_dict(orient="records"),
    },
}

with open("outputs/results_summary.json", "w") as f:
    json.dump(results, f, indent=2, default=str)

with pd.ExcelWriter("outputs/IIMB_PE_VC_Analysis_Results.xlsx", engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="1_Merged_Data", index=False)
    inv_summary.to_excel(writer, sheet_name="2_All_Investors", index=False)
    grp_summary.to_excel(writer, sheet_name="2b_ParentGroup_Sens", index=False)
    df_top10_profile.to_excel(writer, sheet_name="3a_Top10Inv_Profile", index=False)
    inv_ind_ct.to_excel(writer, sheet_name="3b_Top10Inv_x_Industry")
    inv_sec_ct.to_excel(writer, sheet_name="3c_Top10Inv_x_Sector")
    sec_summary_by_deals.to_excel(writer, sheet_name="3d_Sectors_All_Deals", index=False)
    ind_summary.to_excel(writer, sheet_name="3e_Industries_All_Deals", index=False)
    age_by_ind.to_excel(writer, sheet_name="4a_Age_by_Industry", index=False)
    age_by_sec.to_excel(writer, sheet_name="4b_Age_by_Sector", index=False)
    df_corr_sec.to_excel(writer, sheet_name="4c_Corr_Age_Round_Sec", index=False)
    df_corr_ind.to_excel(writer, sheet_name="4d_Corr_Age_Round_Ind", index=False)
    age_by_round.to_excel(writer, sheet_name="4e_Age_by_Round", index=False)
    mod_to_df(m1).to_excel(writer, sheet_name="5a_Reg_M1_Lev_All", index=False)
    mod_to_df(m2).to_excel(writer, sheet_name="5b_Reg_M2_Lev_NoJio", index=False)
    mod_to_df(m3).to_excel(writer, sheet_name="5c_Reg_M3_Ln_All", index=False)
    mod_to_df(m4).to_excel(writer, sheet_name="5d_Reg_M4_Ln_Ctrl_HC3", index=False)
    mod_to_df(m4_clust).to_excel(writer, sheet_name="5e_Reg_M4_ClusterSE", index=False)
    mod_to_df(m5).to_excel(writer, sheet_name="5f_Reg_M5_Sec_NoJio", index=False)
    mod_to_df(m7).to_excel(writer, sheet_name="5g_Reg_M7_Sec_Round", index=False)
    mod_to_df(m_uniq).to_excel(writer, sheet_name="5h_Reg_UniqueFirm", index=False)
    vif_df.to_excel(writer, sheet_name="5i_VIF_Check", index=False)

print("\n=== ALL SAVED ===")
print("Merged CSV: outputs/merged_pe_deals_2019_2021.csv")
print("Results Excel: outputs/IIMB_PE_VC_Analysis_Results.xlsx")
print("Summary JSON: outputs/results_summary.json")
