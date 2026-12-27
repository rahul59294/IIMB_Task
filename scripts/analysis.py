"""
IIM Bangalore — Tony James Centre for PE & VC (RA Assessment)
Clean, reproducible script covering Steps 1–5 and chart generation.
"""

import os
import warnings
import numpy as np
import pandas as pd
import matplotlib as mpl
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
from scipy import stats
import statsmodels.formula.api as smf

warnings.filterwarnings("ignore")
os.makedirs("outputs/charts", exist_ok=True)

# Visual style (clean, spacious, big readable fonts)
NAVY, TEAL, GOLD, CORAL = "#0F2942", "#1B6B7A", "#C8922A", "#C24D3A"
MUTED, GRID = "#64748B", "#E2E8F0"

mpl.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E0",
    "axes.linewidth": 0.8,
    "axes.titlecolor": NAVY,
    "axes.titleweight": "bold",
    "xtick.color": MUTED,
    "ytick.color": NAVY,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "text.parse_math": False,
})

# ---------------------------------------------------------------------
# STEP 1: LOAD, AUDIT, MERGE & CLEAN
# ---------------------------------------------------------------------
df1 = pd.read_excel("data/TestDataFile1.xlsx")
df2 = pd.read_excel("data/TestDataFile2.xlsx")
df3 = pd.read_excel("data/TestDataFile3.xlsx")

assert df1.equals(df2), "Expected File 1 and File 2 to be identical"

df1["Source_File"] = "TestDataFile1.xlsx"
df3["Source_File"] = "TestDataFile3.xlsx"

# Drop identical File 2, outer-union File 1 & File 3, remove exact duplicate deal (Shipsy, Nov-19)
raw = pd.concat([df1, df3], ignore_index=True, sort=False)
biz_cols = [c for c in raw.columns if c != "Source_File"]
df = raw.drop_duplicates(subset=biz_cols, keep="first").copy().reset_index(drop=True)

for c in ["Company", "Industry", "Sector", "Round(By Series)", "Stage", "Investors"]:
    df[c] = df[c].astype(str).str.strip()

# Derive clean Primary Sector (text before '(' or ' - '), Age, and ordinal Round
df["Primary_Sector"] = df["Sector"].str.split("(").str[0].str.split(" - ").str[0].str.strip()
df["Deal_Year"] = df["Date"].dt.year
df["Age"] = df["Deal_Year"] - df["Year Founded"]

ROUND_MAP = {
    "Seed": 0, "Pre-Series A": 0.5, "Series A": 1, "Pre-Series B": 1.5, "Series B": 2,
    "Pre-Series C": 2.5, "Series C": 3, "Series D": 4, "Series E": 5, "Series F": 6,
    "Series G": 7, "Series H": 8, "Series I": 9, "Series J": 10,
}
df["Round_Order"] = df["Round(By Series)"].map(ROUND_MAP)

# ---------------------------------------------------------------------
# STEP 2: SEGREGATE INVESTORS & IDENTIFY TOP 10
# ---------------------------------------------------------------------
inv_rows = []
for idx, r in df.iterrows():
    names = list(dict.fromkeys([x.strip() for x in r["Investors"].split(",") if x.strip()]))
    for name in names:
        if name.lower() not in {"others", "other", "undisclosed"}:
            inv_rows.append({
                "Deal_ID": idx, "Company": r["Company"], "Industry": r["Industry"],
                "Primary_Sector": r["Primary_Sector"], "Amount_USM": r["Amount(US$M)"],
                "Investor": name, "Is_Jio": r["Company"] == "Jio Platforms",
            })

df_inv = pd.DataFrame(inv_rows)
inv_rank = (
    df_inv.groupby("Investor")
    .agg(Deals=("Deal_ID", "nunique"),
         Syndicated_USM=("Amount_USM", "sum"),
         Median_USM=("Amount_USM", "median"))
    .sort_values(["Deals", "Syndicated_USM"], ascending=[False, False])
    .reset_index()
)
inv_rank["Rank"] = np.arange(1, len(inv_rank) + 1)
top10_inv = inv_rank.head(10).copy()
top10_names = top10_inv["Investor"].tolist()

# ---------------------------------------------------------------------
# STEP 3: INDUSTRIES & SECTORS (TOP 10 INVESTORS & OVERALL)
# ---------------------------------------------------------------------
top_inv_deals = df_inv[df_inv["Investor"].isin(top10_names)].copy()
top4_sec = ["Internet", "B2B Software", "Mobile App", "E-Commerce"]
top_inv_deals["Sec_Bucket"] = top_inv_deals["Primary_Sector"].where(
    top_inv_deals["Primary_Sector"].isin(top4_sec), "Other Sectors"
)
inv_sec_ct = pd.crosstab(top_inv_deals["Investor"], top_inv_deals["Sec_Bucket"]).reindex(
    index=top10_names, columns=top4_sec + ["Other Sectors"], fill_value=0
)
inv_ind_ct = pd.crosstab(top_inv_deals["Investor"], top_inv_deals["Industry"]).reindex(top10_names)

sec_summary = (
    df.groupby("Primary_Sector")
    .agg(Deals=("Company", "count"), Total_USM=("Amount(US$M)", "sum"))
    .sort_values(["Deals", "Total_USM"], ascending=[False, False])
    .reset_index()
)
top10_sec = sec_summary.head(10).copy()

# ---------------------------------------------------------------------
# STEP 4: FIRM AGE & CORRELATION WITH FUNDING ROUND
# ---------------------------------------------------------------------
age_by_ind = (
    df.groupby("Industry")["Age"]
    .agg(Deals="count", Mean="mean", Median="median", SD="std", Min="min", Max="max")
    .sort_values("Deals", ascending=False).reset_index()
)
df_seq = df.dropna(subset=["Round_Order"]).copy()
pearson_all = stats.pearsonr(df_seq["Age"], df_seq["Round_Order"])
spearman_all = stats.spearmanr(df_seq["Age"], df_seq["Round_Order"])

corr_rows = []
for sec, grp in df_seq.groupby("Primary_Sector"):
    if len(grp) >= 5 and grp["Age"].nunique() > 1 and grp["Round_Order"].nunique() > 1:
        pr, pp = stats.pearsonr(grp["Age"], grp["Round_Order"])
        sr, sp = stats.spearmanr(grp["Age"], grp["Round_Order"])
        corr_rows.append({
            "Sector": sec, "N": len(grp), "Mean_Age": round(grp["Age"].mean(), 1),
            "Pearson_r": round(float(pr), 3), "Spearman_rho": round(float(sr), 3),
            "Spearman_p": float(sp),
        })
corr_sec = pd.DataFrame(corr_rows).sort_values("Spearman_rho", ascending=True).reset_index(drop=True)

# ---------------------------------------------------------------------
# STEP 5: OLS REGRESSIONS (REVENUE IN INR CR)
# ---------------------------------------------------------------------
df_reg = df.copy()
df_reg["Rev"] = df_reg["Revenue (INR Cr)"]
df_reg["Amt"] = df_reg["Amount(US$M)"]
df_reg["ln_Rev"] = np.log(df_reg["Rev"])
df_reg["ln_Amt"] = np.log(df_reg["Amt"])
df_reg["Loss_Making"] = np.where(df_reg["EBITDA (INR Cr)"].notna(),
                                 (df_reg["EBITDA (INR Cr)"] < 0).astype(float), np.nan)
df_reg["Deal_Year_str"] = df_reg["Deal_Year"].astype(str)

top_ind = df_reg.dropna(subset=["Rev"])["Industry"].value_counts()
df_reg["Ind_Grp"] = df_reg["Industry"].where(df_reg["Industry"].isin(top_ind[top_ind >= 5].index), "Other")

top_sec = df_reg.dropna(subset=["Rev"])["Primary_Sector"].value_counts()
df_reg["Sec_Grp"] = df_reg["Primary_Sector"].where(df_reg["Primary_Sector"].isin(top_sec[top_sec >= 5].index), "Other")

d_log = df_reg.dropna(subset=["ln_Rev", "Age", "Round_Order", "ln_Amt", "Loss_Making"]).copy()
d_log_nojio = d_log[d_log["Company"] != "Jio Platforms"].copy()

# Separate Industry and Sector log-linear models (avoids nesting collinearity)
m_log_sec = smf.ols(
    "ln_Rev ~ Age + Round_Order + ln_Amt + Loss_Making + "
    "C(Sec_Grp, Treatment('Other')) + C(Deal_Year_str)",
    data=d_log
).fit(cov_type="HC3")

m_log_ind = smf.ols(
    "ln_Rev ~ Age + Round_Order + ln_Amt + Loss_Making + "
    "C(Ind_Grp, Treatment('IT & ITES')) + C(Deal_Year_str)",
    data=d_log
).fit(cov_type="HC3")

# Apples-to-apples outlier robustness check (identical controls, Levels vs Log, with/without Jio)
f_ctrl_lev = "Rev ~ Age + Round_Order + Amt + Loss_Making + C(Sec_Grp, Treatment('Other')) + C(Deal_Year_str)"
f_ctrl_log = "ln_Rev ~ Age + Round_Order + Amt + Loss_Making + C(Sec_Grp, Treatment('Other')) + C(Deal_Year_str)"
jio_check = pd.DataFrame([
    {"Spec": "Levels (Rev), All",     "Sample": "With Jio", "N": int(len(d_log)),
     "Adj_R2": round(smf.ols(f_ctrl_lev, data=d_log).fit(cov_type="HC3").rsquared_adj, 3)},
    {"Spec": "Levels (Rev), ex-Jio",  "Sample": "No Jio",   "N": int(len(d_log_nojio)),
     "Adj_R2": round(smf.ols(f_ctrl_lev, data=d_log_nojio).fit(cov_type="HC3").rsquared_adj, 3)},
    {"Spec": "Log (ln Rev), All",     "Sample": "With Jio", "N": int(len(d_log)),
     "Adj_R2": round(smf.ols(f_ctrl_log, data=d_log).fit(cov_type="HC3").rsquared_adj, 3)},
    {"Spec": "Log (ln Rev), ex-Jio",  "Sample": "No Jio",   "N": int(len(d_log_nojio)),
     "Adj_R2": round(smf.ols(f_ctrl_log, data=d_log_nojio).fit(cov_type="HC3").rsquared_adj, 3)},
])

# Save clean multi-sheet Excel workbook
with pd.ExcelWriter("outputs/IIMB_PE_VC_Analysis_Results.xlsx", engine="openpyxl") as xw:
    df.to_excel(xw, sheet_name="1_Merged_Data", index=False)
    inv_rank.to_excel(xw, sheet_name="2_Investor_Rank", index=False)
    inv_ind_ct.to_excel(xw, sheet_name="3a_Top10Inv_Industry")
    inv_sec_ct.to_excel(xw, sheet_name="3b_Top10Inv_Sector")
    sec_summary.to_excel(xw, sheet_name="3c_All_Sectors", index=False)
    age_by_ind.to_excel(xw, sheet_name="4a_Age_by_Industry", index=False)
    corr_sec.to_excel(xw, sheet_name="4b_Age_Round_Corr", index=False)
    pd.DataFrame({"Term": m_log_sec.params.index, "Coef": m_log_sec.params.values,
                  "SE_HC3": m_log_sec.bse.values, "p_value": m_log_sec.pvalues.values}
                 ).to_excel(xw, sheet_name="5a_OLS_Log_Sector", index=False)
    pd.DataFrame({"Term": m_log_ind.params.index, "Coef": m_log_ind.params.values,
                  "SE_HC3": m_log_ind.bse.values, "p_value": m_log_ind.pvalues.values}
                 ).to_excel(xw, sheet_name="5b_OLS_Log_Industry", index=False)
    jio_check.to_excel(xw, sheet_name="5c_Levels_vs_Log_Jio", index=False)

# ---------------------------------------------------------------------
# CHARTS (BIG FONTS, GENEROUS AIR, ZERO CLUTTER)
# ---------------------------------------------------------------------
# 1. Slide 2: Top 10 Named Investors by Deal Count
t = top10_inv.iloc[::-1].reset_index(drop=True)
fig, ax = plt.subplots(figsize=(7.8, 4.7))
cols = [GOLD if d == 13 else (NAVY if r <= 2 else TEAL) for r, d in zip(t["Rank"], t["Deals"])]
ax.barh(t["Investor"], t["Deals"], color=cols, height=0.64, zorder=3)
for i, (d, med) in enumerate(zip(t["Deals"], t["Median_USM"])):
    ax.text(d + 0.8, i, f"{int(d)} deals   (med. ${med:.1f}M)", va="center",
            fontsize=10, fontweight="bold", color=NAVY)
ax.set_xlim(0, 66)
ax.xaxis.grid(True, color=GRID, linewidth=0.8, zorder=0)
ax.spines[["top", "right"]].set_visible(False)
ax.tick_params(axis="y", labelsize=11)
ax.tick_params(axis="x", labelsize=10)
ax.set_xlabel("Deals Participated (2019–2021)", fontsize=10.5, fontweight="bold", color=MUTED)
ax.set_title("Top 10 Named Investors  (Gold = 3-Way Tie at 13)", loc="left", fontsize=12.5, pad=12)
fig.subplots_adjust(left=0.28, right=0.96, top=0.90, bottom=0.14)
fig.savefig("outputs/charts/s2_top10.png")
plt.close(fig)

# 2. Slide 3 Left: Compact Heatmap (Top 10 Investors × Top 4 Sectors + Other)
cmap = LinearSegmentedColormap.from_list("clean", ["#F4F7FA", "#9CCCD4", "#0F2942"])
fig, ax = plt.subplots(figsize=(6.1, 4.4))
mat = inv_sec_ct.values
ax.imshow(mat, aspect="auto", cmap=cmap, vmin=0, vmax=13)
x_labels = ["Internet", "B2B\nSoftware", "Mobile\nApp", "E-Comm.", "Other\nSectors"]
ax.set_xticks(range(len(x_labels)))
ax.set_xticklabels(x_labels, fontsize=9.8, fontweight="bold", color=NAVY)
ax.xaxis.tick_top()
ax.set_yticks(range(len(top10_names)))
ax.set_yticklabels(top10_names, fontsize=10, fontweight="bold", color=NAVY)
for i in range(mat.shape[0]):
    for j in range(mat.shape[1]):
        v = mat[i, j]
        ax.text(j, i, str(v) if v else "–", ha="center", va="center",
                fontsize=10.5, fontweight="bold" if v else "normal",
                color="white" if v >= 6 else (NAVY if v else "#CBD5E0"))
ax.set_xticks(np.arange(-0.5, len(x_labels), 1), minor=True)
ax.set_yticks(np.arange(-0.5, len(top10_names), 1), minor=True)
ax.grid(which="minor", color="white", linewidth=1.8)
ax.tick_params(which="minor", bottom=False, left=False, top=False)
for sp in ax.spines.values():
    sp.set_visible(False)
ax.set_title("Top 10 Investors by Sector (Deal Counts)", loc="left", fontsize=11.0, pad=30, x=-0.16)
fig.subplots_adjust(left=0.31, right=0.98, top=0.73, bottom=0.04)
fig.savefig("outputs/charts/s3_heatmap.png")
plt.close(fig)

# 3. Slide 3 Right: Overall Top 10 Sectors by Deal Count (+ US$M label)
ts = top10_sec.iloc[::-1].reset_index(drop=True)
fig, ax = plt.subplots(figsize=(5.9, 4.4))
c_sec = [NAVY if d >= 30 else TEAL for d in ts["Deals"]]
ax.barh(ts["Primary_Sector"], ts["Deals"], color=c_sec, height=0.64, zorder=3)
for i, (d, amt) in enumerate(zip(ts["Deals"], ts["Total_USM"])):
    ax.text(d + 1.2, i, f"{int(d)}  (${amt:,.0f}M)", va="center",
            fontsize=9.3, fontweight="bold", color=NAVY)
ax.set_xlim(0, 94)
ax.xaxis.grid(True, color=GRID, linewidth=0.8, zorder=0)
ax.spines[["top", "right"]].set_visible(False)
ax.tick_params(axis="y", labelsize=10)
ax.set_xlabel("Number of Deals (All 314 Deals)", fontsize=10, fontweight="bold", color=MUTED)
ax.set_title("Top 10 Funded Sectors (Volume & Capital)", loc="left", fontsize=11.5, pad=12)
fig.subplots_adjust(left=0.31, right=0.96, top=0.89, bottom=0.14)
fig.savefig("outputs/charts/s3_top_sectors.png")
plt.close(fig)

# 4. Slide 4 Left: Age Progression by Round Series
rounds = [(0, "Seed"), (1, "Ser A"), (2, "Ser B"), (3, "Ser C"), (4, "Ser D"), (5, "Ser E"), (6, "Ser F"), (7, "G+")]
xs, meds, q25s, q75s, lbls = [], [], [], [], []
for idx, (ro, lbl) in enumerate(rounds):
    vals = df_seq.loc[df_seq["Round_Order"] >= 7, "Age"] if ro == 7 else df_seq.loc[df_seq["Round_Order"] == ro, "Age"]
    xs.append(idx); lbls.append(f"{lbl}\n(n={len(vals)})")
    meds.append(np.median(vals)); q25s.append(np.percentile(vals, 25)); q75s.append(np.percentile(vals, 75))

fig, ax = plt.subplots(figsize=(6.0, 4.1))
ax.fill_between(xs, q25s, q75s, color=TEAL, alpha=0.16, label="IQR (25th–75th)")
ax.plot(xs, meds, color=NAVY, marker="o", linewidth=2.8, markersize=8, label="Median Age", zorder=4)
for x_, m_ in zip(xs, meds):
    ax.text(x_, m_ + 0.6, f"{m_:.0f}y", ha="center", va="bottom", fontsize=9.8, fontweight="bold", color=NAVY)
ax.set_xticks(xs); ax.set_xticklabels(lbls, fontsize=9.2, fontweight="bold", color=NAVY)
ax.set_ylim(0, 14.5)
ax.yaxis.grid(True, color=GRID, linewidth=0.8, zorder=0)
ax.spines[["top", "right"]].set_visible(False)
ax.set_ylabel("Company Age (Years)", fontsize=10, fontweight="bold", color=MUTED)
ax.set_title("Firm Age Climbs with Funding Round", loc="left", fontsize=11.5, pad=12)
ax.legend(loc="upper left", fontsize=9.2, frameon=True, facecolor="#F8FAFC", edgecolor=GRID)
fig.subplots_adjust(left=0.12, right=0.97, top=0.89, bottom=0.16)
fig.savefig("outputs/charts/s4_age_round.png")
plt.close(fig)

# 5. Slide 4 Right: Spearman Correlation by Sector (n >= 5)
fig, ax = plt.subplots(figsize=(5.9, 4.1))
pcols = [GOLD if p < 0.01 else (TEAL if p < 0.05 else "#A0AEC0") for p in corr_sec["Spearman_p"]]
ax.barh(corr_sec["Sector"], corr_sec["Spearman_rho"], color=pcols, height=0.60, zorder=3)
for i, r in corr_sec.iterrows():
    st = "***" if r["Spearman_p"] < 0.001 else ("**" if r["Spearman_p"] < 0.01 else ("*" if r["Spearman_p"] < 0.05 else " ns"))
    ax.text(r["Spearman_rho"] + 0.025, i, f"+{r['Spearman_rho']:.2f}{st}  (n={int(r['N'])})",
            va="center", fontsize=9.6, fontweight="bold", color=NAVY if r["Spearman_p"] < 0.05 else MUTED)
ax.set_xlim(0, 1.30)
ax.xaxis.grid(True, color=GRID, linewidth=0.8, zorder=0)
ax.spines[["top", "right"]].set_visible(False)
ax.tick_params(axis="y", labelsize=10.2)
ax.set_xlabel("Spearman Correlation (ρ): Age vs. Round", fontsize=10, fontweight="bold", color=MUTED)
ax.set_title("Correlation by Sector  (n ≥ 5 Deals)", loc="left", fontsize=11.5, pad=12)
fig.subplots_adjust(left=0.30, right=0.96, top=0.89, bottom=0.16)
fig.savefig("outputs/charts/s4_sector_corr.png")
plt.close(fig)

# 6. Slide 5 Left: Clean Forest Plot (7 Core Drivers Only)
key_terms = [
    ("C(Sec_Grp, Treatment('Other'))[T.E-Commerce]", "E-Commerce (vs Other)"),
    ("ln_Amt", "ln(Deal Amount US$M)"),
    ("Round_Order", "Funding Round (+1 step)"),
    ("Age", "Firm Age (+1 year)"),
    ("C(Sec_Grp, Treatment('Other'))[T.Mobile App]", "Mobile App (vs Other)"),
    ("Loss_Making", "Loss-Making (EBITDA < 0)"),
    ("C(Sec_Grp, Treatment('Other'))[T.B2B Software]", "B2B Software (vs Other)"),
]
fp_rows = []
for k, lbl in key_terms:
    b, se, p = m_log_sec.params[k], m_log_sec.bse[k], m_log_sec.pvalues[k]
    fp_rows.append((lbl, b, b - 1.96 * se, b + 1.96 * se, p))
fp_rows.sort(key=lambda x: x[1])

fig, ax = plt.subplots(figsize=(6.7, 4.15))
ax.axvline(0, color="#64748B", linestyle="--", linewidth=1.2)
for i, (lbl, b, lo, hi, p) in enumerate(fp_rows):
    col = TEAL if b > 0 else CORAL
    ax.plot([lo, hi], [i, i], color=col, linewidth=3.2, zorder=2)
    ax.scatter([b], [i], color=col, s=110, edgecolor=NAVY, linewidth=0.9, zorder=4)
    st = "***" if p < 0.001 else ("**" if p < 0.01 else "*")
    if b >= 0:
        ax.text(hi + 0.08, i, f"{b:+.2f}{st}", va="center", ha="left", fontsize=9.8, fontweight="bold", color=NAVY)
    else:
        ax.text(lo - 0.08, i, f"{b:+.2f}{st}", va="center", ha="right", fontsize=9.8, fontweight="bold", color=NAVY)
ax.set_yticks(range(len(fp_rows)))
ax.set_yticklabels([x[0] for x in fp_rows], fontsize=10.2, fontweight="bold", color=NAVY)
ax.set_xlim(-2.95, 2.35)
ax.xaxis.grid(True, color=GRID, linewidth=0.8, zorder=0)
ax.spines[["top", "right"]].set_visible(False)
ax.set_xlabel("Effect on ln(Revenue)  |  95% CI (HC3 Robust SEs)", fontsize=9.8, fontweight="bold", color=MUTED)
ax.set_title("Key Drivers of Revenue  (Sector Log-Linear OLS, n = 183)", loc="left", x=-0.34, fontsize=10.6, pad=12)
fig.subplots_adjust(left=0.35, right=0.96, top=0.89, bottom=0.16)
fig.savefig("outputs/charts/s5_drivers.png")
plt.close(fig)

print(f"Pearson r={pearson_all.statistic:.3f}, Spearman rho={spearman_all.statistic:.3f}")
print(f"Log-Sector   Adj.R2={m_log_sec.rsquared_adj:.3f} | Age={m_log_sec.params['Age']:+.3f} | Round={m_log_sec.params['Round_Order']:+.3f} ({(np.exp(m_log_sec.params['Round_Order'])-1)*100:+.1f}%)")
print(f"Log-Industry Adj.R2={m_log_ind.rsquared_adj:.3f} | Age={m_log_ind.params['Age']:+.3f} | Round={m_log_ind.params['Round_Order']:+.3f} ({(np.exp(m_log_ind.params['Round_Order'])-1)*100:+.1f}%)")
print(jio_check.to_string(index=False))
print("Done! Saved Excel workbook and 6 clean charts.")
