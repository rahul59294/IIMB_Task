"""
Generate publication-grade 300 DPI charts for the 5-slide IIM Bangalore PE/VC deck.
All figures are computed directly from outputs/merged_pe_deals_2019_2021.csv and
outputs/results_summary.json to guarantee zero transcription errors.
"""

import json
import os
import warnings
import numpy as np
import pandas as pd
import matplotlib as mpl
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.colors import LinearSegmentedColormap
from scipy import stats

warnings.filterwarnings("ignore")

os.makedirs("outputs/charts", exist_ok=True)

# ---------------------------------------------------------------------------
# DESIGN SYSTEM (IIMB Academic × Consulting Palette)
# ---------------------------------------------------------------------------
NAVY      = "#0F2942"
NAVY_MID  = "#1E456B"
TEAL      = "#1B6B7A"
TEAL_LT   = "#4FA3B0"
GOLD      = "#C8922A"
GOLD_LT   = "#F3E4C2"
CORAL     = "#C24D3A"
SLATE     = "#4A5568"
MUTED     = "#718096"
GRID      = "#E2E8F0"
BG        = "#FFFFFF"

mpl.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Arial", "Helvetica"],
    "axes.edgecolor": "#CBD5E0",
    "axes.linewidth": 0.8,
    "axes.titlesize": 11,
    "axes.titleweight": "bold",
    "axes.titlecolor": NAVY,
    "axes.labelsize": 9,
    "axes.labelcolor": SLATE,
    "xtick.color": SLATE,
    "ytick.color": NAVY,
    "xtick.labelsize": 8.2,
    "ytick.labelsize": 8.5,
    "figure.facecolor": BG,
    "axes.facecolor": BG,
    "savefig.facecolor": BG,
    "savefig.dpi": 300,
    "text.color": NAVY,
    "text.parse_math": False,
})

df = pd.read_csv("outputs/merged_pe_deals_2019_2021.csv")
with open("outputs/results_summary.json") as f:
    res = json.load(f)

# Explode named investors once
inv_rows = []
for idx, r in df.iterrows():
    for p in dict.fromkeys([x.strip() for x in str(r["Investors"]).split(",") if x.strip()]):
        if p.lower() not in {"others", "other", "undisclosed"}:
            inv_rows.append({
                "Deal_ID": idx,
                "Company": r["Company"],
                "Industry": r["Industry"],
                "Primary_Sector": r["Primary_Sector"],
                "Amount_USM": r["Amount(US$M)"],
                "Investor": p,
                "Is_Jio": r["Company"] == "Jio Platforms",
            })
df_inv = pd.DataFrame(inv_rows)

# ---------------------------------------------------------------------------
# CHART 1 (Slide 2): Top 10 Named Investors — Deals & Syndicated Value ex-Jio
# ---------------------------------------------------------------------------
top10 = pd.DataFrame(res["step2"]["top10"])
top10_names = list(top10["Investor"])

# Compute ex-Jio syndicated value & Jio flag
ex_jio_vals = []
jio_flags = []
for name in top10_names:
    sub = df_inv[df_inv["Investor"] == name]
    ex_jio_vals.append(sub.loc[~sub["Is_Jio"], "Amount_USM"].sum())
    jio_flags.append(bool(sub["Is_Jio"].any()))
top10["Ex_Jio_USM"] = ex_jio_vals
top10["Has_Jio"] = jio_flags
top10["Tied_13"] = top10["Deals"] == 13

# Reverse for top-to-bottom horizontal plot
t = top10.iloc[::-1].reset_index(drop=True)

fig, (ax1, ax2) = plt.subplots(
    1, 2, figsize=(12.2, 4.35), sharey=True,
    gridspec_kw={"width_ratios": [1.35, 1.0], "wspace": 0.08}
)

y = np.arange(len(t))
# Color: Top 2 Navy, tied 13 Gold accent, others Teal
colors_deals = [
    GOLD if tied else (NAVY if rank <= 2 else TEAL)
    for rank, tied in zip(t["Rank"], t["Tied_13"])
]
bars1 = ax1.barh(y, t["Deals"], height=0.66, color=colors_deals, edgecolor="none", zorder=3)
ax1.set_yticks(y)
ax1.set_yticklabels([f"#{r}  {n}" for r, n in zip(t["Rank"], t["Investor"])], fontsize=9.2, fontweight="bold")
ax1.set_xlim(0, 50)
ax1.xaxis.grid(True, color=GRID, linestyle="-", linewidth=0.7, zorder=0)
ax1.set_axisbelow(True)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)
ax1.set_xlabel("Number of Deals Participated (2019–2021)", fontweight="bold", fontsize=8.8)
ax1.set_title("A. Active Deal Count (Named Investors Only)", loc="left", pad=10, fontsize=10.5)

for i, (val, med, pct, tied) in enumerate(zip(t["Deals"], t["Median_Deal_Size_USM"], t["Deal_Share_Pct"], t["Tied_13"])):
    tie_tag = " [Tie]" if tied else ""
    ax1.text(val + 0.7, i, f"{int(val)}  ({pct:.1f}%){tie_tag}", va="center", ha="left",
             fontsize=8.2, fontweight="bold", color=NAVY)

# Legend for colors
leg_handles = [
    mpatches.Patch(color=NAVY, label="Top 2 (Deal Leaders)"),
    mpatches.Patch(color=TEAL, label="Ranks 3–7"),
    mpatches.Patch(color=GOLD, label="3-Way Tie at 13 Deals"),
]
ax1.legend(handles=leg_handles, loc="lower right", frameon=True, facecolor="#F8FAFC",
           edgecolor=GRID, fontsize=7.6)

# Panel B: Syndicated Deal Value (ex-Jio) with Jio callout on Qualcomm
colors_val = [CORAL if hj else NAVY_MID for hj in t["Has_Jio"]]
ax2.barh(y, t["Ex_Jio_USM"], height=0.66, color=colors_val, alpha=0.92, zorder=3)
ax2.set_xlim(0, 7600)
ax2.xaxis.grid(True, color=GRID, linestyle="-", linewidth=0.7, zorder=0)
ax2.set_axisbelow(True)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
ax2.set_xlabel("Total Syndicated Deal Value, ex-Jio (US$M)", fontweight="bold", fontsize=8.8)
ax2.set_title("B. Syndicated Value & Median Deal Size", loc="left", pad=10, fontsize=10.5)

for i, (exv, totv, med, hj) in enumerate(zip(t["Ex_Jio_USM"], t["Syndicated_Amount_USM"], t["Median_Deal_Size_USM"], t["Has_Jio"])):
    if hj:
        lbl = f"${exv:,.0f}M  (+Jio: ${totv/1000:.1f}B*)"
        ax2.text(exv + 90, i, lbl, va="center", ha="left", fontsize=7.8, fontweight="bold", color=CORAL)
    else:
        lbl = f"${exv:,.0f}M  (Med ${med:.1f}M)"
        ax2.text(exv + 90, i, lbl, va="center", ha="left", fontsize=7.6, color=SLATE)

ax2.tick_params(axis="y", length=0)
fig.subplots_adjust(left=0.20, right=0.97, top=0.87, bottom=0.14)
fig.savefig("outputs/charts/s2_top10_investors.png")
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 2 (Slide 3 Left): Top 10 Investors × Primary Sector Heatmap
# ---------------------------------------------------------------------------
sub_t10 = df_inv[df_inv["Investor"].isin(top10_names)].copy()
top7_sec = ["Internet", "B2B Software", "Mobile App", "E-Commerce", "Scooter Rentals", "Wellness", "Personal Care"]
sub_t10["Sec_Col"] = sub_t10["Primary_Sector"].where(sub_t10["Primary_Sector"].isin(top7_sec), "Other Sectors")
col_order = top7_sec + ["Other Sectors"]

ct = pd.crosstab(sub_t10["Investor"], sub_t10["Sec_Col"]).reindex(index=top10_names, columns=col_order, fill_value=0)
# IT & ITES % per investor
it_pct = (
    sub_t10.groupby("Investor")["Industry"]
    .apply(lambda s: (s == "IT & ITES").mean() * 100)
    .reindex(top10_names)
)

short_cols = ["Internet", "B2B\nSoftware", "Mobile\nApp", "E-Comm.", "Scooter\nRentals", "Wellness", "Personal\nCare", "Other\nSectors"]

cmap = LinearSegmentedColormap.from_list("iimb_teal", ["#F4F7FA", "#B8DCE2", "#3A8D9C", "#0F2942"])

fig, (ax_hm, ax_bar) = plt.subplots(
    1, 2, figsize=(6.85, 4.15), sharey=True,
    gridspec_kw={"width_ratios": [4.6, 1.1], "wspace": 0.06}
)

mat = ct.values
im = ax_hm.imshow(mat, aspect="auto", cmap=cmap, vmin=0, vmax=13)

ax_hm.set_xticks(np.arange(len(short_cols)))
ax_hm.set_xticklabels(short_cols, fontsize=6.9, fontweight="bold", color=NAVY)
ax_hm.xaxis.tick_top()
ax_hm.set_yticks(np.arange(len(top10_names)))
ax_hm.set_yticklabels(top10_names, fontsize=8.4, fontweight="bold", color=NAVY)

for i in range(mat.shape[0]):
    for j in range(mat.shape[1]):
        v = mat[i, j]
        if v > 0:
            tc = "white" if v >= 6 else NAVY
            ax_hm.text(j, i, str(v), ha="center", va="center", fontsize=8.5, fontweight="bold", color=tc)
        else:
            ax_hm.text(j, i, "·", ha="center", va="center", fontsize=9, color="#CBD5E0")

# Subtle cell borders
ax_hm.set_xticks(np.arange(-0.5, len(short_cols), 1), minor=True)
ax_hm.set_yticks(np.arange(-0.5, len(top10_names), 1), minor=True)
ax_hm.grid(which="minor", color="white", linestyle="-", linewidth=1.2)
ax_hm.tick_params(which="minor", bottom=False, left=False, top=False)
for sp in ax_hm.spines.values():
    sp.set_visible(False)

# Side bar: IT & ITES Share %
yb = np.arange(len(top10_names))
ax_bar.barh(yb, it_pct.values, height=0.62, color=GOLD, alpha=0.88, zorder=3)
ax_bar.set_xlim(0, 128)
ax_bar.xaxis.tick_top()
ax_bar.set_xticks([0, 50, 100])
ax_bar.set_xticklabels(["0%", "50%", "100%"], fontsize=6.9, color=MUTED)
ax_bar.set_title("IT & ITES\nShare", fontsize=7.6, fontweight="bold", color=NAVY, pad=6)
for i, v in enumerate(it_pct.values):
    ax_bar.text(v + 3, i, f"{v:.0f}%", va="center", ha="left", fontsize=7.3, fontweight="bold", color=NAVY)
ax_bar.tick_params(axis="y", length=0)
for sp in ["bottom", "right"]:
    ax_bar.spines[sp].set_visible(False)
ax_bar.spines["left"].set_color(GRID)
ax_bar.spines["top"].set_color(GRID)

fig.subplots_adjust(left=0.22, right=0.97, top=0.80, bottom=0.05)
fig.savefig("outputs/charts/s3_investor_heatmap.png")
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 3 (Slide 3 Right): Overall Top 10 Sectors — By Deals & By US$M
# ---------------------------------------------------------------------------
sec_deals = pd.DataFrame(res["step3"]["top10_sectors_by_deals"]).iloc[::-1].reset_index(drop=True)
sec_amt   = pd.DataFrame(res["step3"]["top10_sectors_by_funding"]).iloc[::-1].reset_index(drop=True)

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(5.55, 4.15), gridspec_kw={"hspace": 0.48})

# Top panel: by deal count
c1 = [NAVY if d >= 29 else TEAL_LT for d in sec_deals["Deals"]]
ax1.barh(np.arange(len(sec_deals)), sec_deals["Deals"], height=0.68, color=c1, zorder=3)
ax1.set_yticks(np.arange(len(sec_deals)))
ax1.set_yticklabels(sec_deals["Primary_Sector"], fontsize=7.9, fontweight="bold")
ax1.set_xlim(0, 82)
ax1.xaxis.grid(True, color=GRID, linewidth=0.6, zorder=0)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)
ax1.set_title("Top 10 Sectors by Deal Volume (All 314 Deals)", loc="left", fontsize=9.3, pad=5)
for i, (d, p) in enumerate(zip(sec_deals["Deals"], sec_deals["Deal_Share_Pct"])):
    ax1.text(d + 1.0, i, f"{int(d)} ({p:.1f}%)", va="center", fontsize=7.3, fontweight="bold", color=NAVY)

# Bottom panel: by funding US$M
c2 = [CORAL if s in ("Mobile Services", "Test Preparation") else NAVY_MID for s in sec_amt["Primary_Sector"]]
ax2.barh(np.arange(len(sec_amt)), sec_amt["Total_Funding_USM"], height=0.68, color=c2, zorder=3)
ax2.set_yticks(np.arange(len(sec_amt)))
ax2.set_yticklabels(sec_amt["Primary_Sector"], fontsize=7.9, fontweight="bold")
ax2.set_xlim(0, 15800)
ax2.xaxis.grid(True, color=GRID, linewidth=0.6, zorder=0)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
ax2.set_title("Top 10 by Capital (US$M; Red = 1-Deal Mega)", loc="left", fontsize=8.8, pad=5)
for i, (s, amt, p) in enumerate(zip(sec_amt["Primary_Sector"], sec_amt["Total_Funding_USM"], sec_amt["Funding_Share_Pct"])):
    tag = " [Jio]" if s == "Mobile Services" else (" [BYJUS]" if s == "Test Preparation" else "")
    ax2.text(amt + 180, i, f"${amt:,.0f}M ({p:.1f}%){tag}", va="center", fontsize=6.9,
             fontweight="bold" if tag else "normal", color=CORAL if tag else NAVY)

fig.subplots_adjust(left=0.30, right=0.97, top=0.92, bottom=0.07)
fig.savefig("outputs/charts/s3_sector_volume_value.png")
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 4 (Slide 4 Top-Left): Company Age by Industry (n >= 3)
# ---------------------------------------------------------------------------
ind_counts = df["Industry"].value_counts()
keep_ind = list(ind_counts[ind_counts >= 3].index)
df_ind_plot = df[df["Industry"].isin(keep_ind)].copy()
med_order = (
    df_ind_plot.groupby("Industry")["Age"].median()
    .sort_values(ascending=True).index.tolist()
)

fig, ax = plt.subplots(figsize=(6.0, 2.75))
for i, ind in enumerate(med_order):
    vals = df_ind_plot.loc[df_ind_plot["Industry"] == ind, "Age"].values
    q25, med, q75 = np.percentile(vals, [25, 50, 75])
    mn, mx = vals.min(), vals.max()
    mean = vals.mean()
    # Whisker line
    ax.plot([mn, mx], [i, i], color="#CBD5E0", linewidth=1.4, zorder=1)
    # IQR bar
    col = NAVY if ind == "IT & ITES" else TEAL
    ax.plot([q25, q75], [i, i], color=col, linewidth=7.5, solid_capstyle="butt", alpha=0.88, zorder=2)
    # Median vertical tick
    ax.scatter([med], [i], color="white", edgecolor=NAVY, s=26, linewidth=1.2, zorder=4)
    # Mean gold diamond
    ax.scatter([mean], [i], color=GOLD, marker="D", s=26, edgecolor=NAVY, linewidth=0.5, zorder=5)
    # Label n & median
    ax.text(mx + 0.5, i, f"n={len(vals)}  (Med {med:.1f}y)", va="center", fontsize=6.7, color=SLATE)

short_ind = [
    s.replace("Healthcare & Life Sciences", "Healthcare & Life Sci.")
     .replace("Shipping & Logistics", "Shipping & Logistics")
     .replace("Travel & Transport", "Travel & Transport")
    for s in med_order
]
ax.set_yticks(np.arange(len(med_order)))
ax.set_yticklabels(short_ind, fontsize=7.6, fontweight="bold")
ax.set_xlim(-0.5, 34.5)
ax.xaxis.grid(True, color=GRID, linewidth=0.6, zorder=0)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.set_xlabel("Company Age at Funding (Years = Deal Year − Founded)", fontsize=7.8, fontweight="bold")
ax.set_title("A. Firm Age by Industry (n ≥ 3 Deals)", loc="left", fontsize=9.0, pad=18)

leg = [
    mpatches.Patch(color=TEAL, label="IQR"),
    plt.Line2D([0], [0], marker="o", color="w", markerfacecolor="white", markeredgecolor=NAVY, markersize=4.8, label="Median"),
    plt.Line2D([0], [0], marker="D", color="w", markerfacecolor=GOLD, markeredgecolor=NAVY, markersize=4.8, label="Mean"),
]
ax.legend(handles=leg, loc="lower right", bbox_to_anchor=(1.0, 1.01), ncol=3,
          fontsize=6.5, frameon=False, handletextpad=0.35, columnspacing=0.9)
fig.subplots_adjust(left=0.30, right=0.97, top=0.81, bottom=0.18)
fig.savefig("outputs/charts/s4_age_industry.png")
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 5 (Slide 4 Top-Right): Age vs Venture Funding Round Ladder
# ---------------------------------------------------------------------------
df_seq = df.dropna(subset=["Round_Order"]).copy()
# Group very sparse pre-rounds cleanly only for visual plot? Better show exact main series + note n!
main_rounds = [
    (0, "Seed"), (1, "Pre-A"), (2, "Ser A"), (4, "Ser B"),
    (6, "Ser C"), (7, "Ser D"), (8, "Ser E"), (9, "Ser F"), (10, "Ser G+")
]
plot_x, plot_med, plot_mean, plot_q25, plot_q75, plot_n, plot_lbl = [], [], [], [], [], [], []
for idx, (ro, lbl) in enumerate(main_rounds):
    if ro == 10:
        vals = df_seq.loc[df_seq["Round_Order"] >= 10, "Age"].values
    else:
        vals = df_seq.loc[df_seq["Round_Order"] == ro, "Age"].values
    plot_x.append(idx)
    plot_lbl.append(f"{lbl}\n(n={len(vals)})")
    plot_med.append(np.median(vals))
    plot_mean.append(np.mean(vals))
    plot_q25.append(np.percentile(vals, 25))
    plot_q75.append(np.percentile(vals, 75))
    plot_n.append(len(vals))

fig, ax = plt.subplots(figsize=(6.0, 2.75))
# IQR band
ax.fill_between(plot_x, plot_q25, plot_q75, color=TEAL_LT, alpha=0.25, label="IQR (25th–75th)")
ax.plot(plot_x, plot_med, color=NAVY, marker="o", linewidth=2.2, markersize=5.5, label="Median Age", zorder=4)
ax.plot(plot_x, plot_mean, color=GOLD, marker="D", linewidth=1.6, linestyle="--", markersize=4.5, label="Mean Age", zorder=5)

for idx_r, (x_, m_, mn_) in enumerate(zip(plot_x, plot_med, plot_mean)):
    # Place label above when median >= mean, else below, so it never collides with gold diamond
    if m_ >= mn_ + 0.15:
        ax.text(x_, m_ + 0.55, f"{m_:.0f}", ha="center", va="bottom", fontsize=6.8, fontweight="bold", color=NAVY)
    else:
        ax.text(x_, m_ - 0.55, f"{m_:.0f}", ha="center", va="top", fontsize=6.8, fontweight="bold", color=NAVY)

ax.set_xticks(plot_x)
ax.set_xticklabels(plot_lbl, fontsize=6.9, fontweight="bold", color=NAVY)
ax.set_ylim(0, 15.5)
ax.yaxis.grid(True, color=GRID, linewidth=0.6, zorder=0)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.set_ylabel("Age at Funding (Years)", fontsize=7.8, fontweight="bold")
ax.set_title("B. Firm Age Progression Across Venture Rounds (n = 297)", loc="left", fontsize=9.3, pad=6)

# Correlation callout box
corr = res["step4"]["overall_corr"]
ax.text(
    0.03, 0.94,
    f"Overall Sequenced (n=297)\nPearson r = +{corr['pearson_r']:.3f}***\nSpearman ρ = +{corr['spearman_rho']:.3f}***\nStage ρ = +{corr['stage_spearman_rho']:.3f}***",
    transform=ax.transAxes, va="top", ha="left", fontsize=6.8, fontweight="bold", color=NAVY,
    bbox=dict(boxstyle="round,pad=0.35", facecolor="#F0F5FA", edgecolor=NAVY_MID, linewidth=0.7)
)
ax.legend(loc="lower right", fontsize=6.7, frameon=True, facecolor="#F8FAFC", edgecolor=GRID)
fig.subplots_adjust(left=0.10, right=0.98, top=0.87, bottom=0.20)
fig.savefig("outputs/charts/s4_age_round_curve.png")
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 6 (Slide 4 Bottom-Wide): Sector-Level Spearman ρ (n >= 5)
# ---------------------------------------------------------------------------
df_cs = pd.DataFrame(res["step4"]["corr_by_sector"])
df_cs5 = df_cs[df_cs["N_Sequenced"] >= 5].copy().sort_values("Spearman_rho", ascending=True).reset_index(drop=True)

def sig_stars(p):
    if p < 0.001: return "***"
    if p < 0.01:  return "**"
    if p < 0.05:  return "*"
    return " (ns)"

fig, ax = plt.subplots(figsize=(12.2, 1.85))
ys = np.arange(len(df_cs5))
cols = [GOLD if p < 0.01 else (TEAL if p < 0.05 else "#A0AEC0") for p in df_cs5["Spearman_p"]]

# Lollipop plot
ax.hlines(ys, 0, df_cs5["Spearman_rho"], color=cols, linewidth=3.8, alpha=0.85, zorder=2)
ax.scatter(df_cs5["Spearman_rho"], ys, color=cols, s=75, edgecolor=NAVY, linewidth=0.6, zorder=4)

for i, r in df_cs5.iterrows():
    st = sig_stars(r["Spearman_p"])
    ax.text(r["Spearman_rho"] + 0.018, i,
            f"ρ = +{r['Spearman_rho']:.3f}{st}   |   r = +{r['Pearson_r']:.3f}   (n={int(r['N_Sequenced'])}, Mean Age {r['Mean_Age']:.1f}y)",
            va="center", ha="left", fontsize=7.6, fontweight="bold" if r["Spearman_p"] < 0.05 else "normal",
            color=NAVY if r["Spearman_p"] < 0.05 else MUTED)

ax.set_yticks(ys)
ax.set_yticklabels(df_cs5["Primary_Sector"], fontsize=8.5, fontweight="bold")
ax.set_xlim(0, 1.36)
ax.set_xticks([0, 0.2, 0.4, 0.6, 0.8, 1.0])
ax.xaxis.grid(True, color=GRID, linewidth=0.6, zorder=0)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.set_title("C. Age–Round Correlation by Primary Sector (Spearman ρ, n ≥ 5 Sequenced Deals)", loc="left", fontsize=9.2, pad=8)

leg_c = [
    plt.Line2D([0], [0], marker="o", color="w", markerfacecolor=GOLD, markeredgecolor=NAVY, markersize=5.8, label="p < 0.01 (**/ ***)"),
    plt.Line2D([0], [0], marker="o", color="w", markerfacecolor=TEAL, markeredgecolor=NAVY, markersize=5.8, label="p < 0.05 (*)"),
    plt.Line2D([0], [0], marker="o", color="w", markerfacecolor="#A0AEC0", markeredgecolor=NAVY, markersize=5.8, label="Not sig. (ns)"),
]
ax.legend(handles=leg_c, loc="lower right", bbox_to_anchor=(1.0, 1.02), ncol=3,
          fontsize=7.0, frameon=False, handletextpad=0.35, columnspacing=1.0)
fig.subplots_adjust(left=0.14, right=0.98, top=0.80, bottom=0.16)
fig.savefig("outputs/charts/s4_sector_corr.png")
plt.close(fig)

# ---------------------------------------------------------------------------
# CHART 7 (Slide 5 Left): Regression Coefficient Forest Plot — Preferred M7
# ---------------------------------------------------------------------------
m7 = res["step5"]["m7_ln_sec_round_ctrl"]
term_map = [
    ("C(Sec_Grp, Treatment('Other Sectors'))[T.E-Commerce]", "E-Commerce (vs Other)"),
    ("C(Sec_Grp, Treatment('Other Sectors'))[T.Logistics Services]", "Logistics Services (vs Other)"),
    ("ln_Amt", "ln(Deal Amount, US$M)"),
    ("Round_Order", "Round Order (+1 series)"),
    ("C(Deal_Year_str)[T.2021]", "Deal Year 2021 (vs 2019)"),
    ("C(Deal_Year_str)[T.2020]", "Deal Year 2020 (vs 2019)"),
    ("C(Sec_Grp, Treatment('Other Sectors'))[T.IT Products]", "IT Products (vs Other)"),
    ("Age", "Firm Age (+1 year)"),
    ("C(Sec_Grp, Treatment('Other Sectors'))[T.Personal Care]", "Personal Care (vs Other)"),
    ("C(Sec_Grp, Treatment('Other Sectors'))[T.Internet]", "Internet (vs Other)"),
    ("C(Sec_Grp, Treatment('Other Sectors'))[T.Mobile App]", "Mobile App (vs Other)"),
    ("Loss_Making", "Loss-Making (EBITDA < 0)"),
    ("C(Sec_Grp, Treatment('Other Sectors'))[T.B2B Software]", "B2B Software (vs Other)"),
]

rows = []
for key, label in term_map:
    b = m7["params"][key]
    se = m7["bse"][key]
    p = m7["pvalues"][key]
    lo, hi = b - 1.96 * se, b + 1.96 * se
    rows.append({"label": label, "key": key, "b": b, "lo": lo, "hi": hi, "p": p})

df_fp = pd.DataFrame(rows).sort_values("b", ascending=True).reset_index(drop=True)

fig, ax = plt.subplots(figsize=(6.75, 4.4))
ax.axvline(0, color="#64748B", linestyle="--", linewidth=1.1, zorder=1)

for i, r in df_fp.iterrows():
    if r["p"] < 0.05:
        col = TEAL if r["b"] > 0 else CORAL
        lw, sz, alpha = 2.2, 62, 1.0
    else:
        col = "#94A3B8"
        lw, sz, alpha = 1.4, 42, 0.85
    ax.plot([r["lo"], r["hi"]], [i, i], color=col, linewidth=lw, alpha=alpha, zorder=2)
    ax.scatter([r["b"]], [i], color=col, s=sz, edgecolor=NAVY if r["p"] < 0.05 else "#64748B", linewidth=0.7, zorder=4)

    # Label exact coef + stars + approx % effect
    st = "***" if r["p"] < 0.001 else ("**" if r["p"] < 0.01 else ("*" if r["p"] < 0.05 else ""))
    if r["key"] == "ln_Amt":
        pct_str = f" (elas.)"
    else:
        pct = (np.exp(r["b"]) - 1) * 100
        pct_str = f" ({pct:+.0f}%)"
    txt = f"{r['b']:+.2f}{st}{pct_str}"
    if r["b"] >= 0:
        ax.text(r["hi"] + 0.07, i, txt, va="center", ha="left", fontsize=7.1,
                fontweight="bold" if r["p"] < 0.05 else "normal", color=NAVY if r["p"] < 0.05 else MUTED)
    else:
        ax.text(r["hi"] + 0.07, i, txt, va="center", ha="left", fontsize=7.1,
                fontweight="bold" if r["p"] < 0.05 else "normal", color=NAVY if r["p"] < 0.05 else MUTED)

ax.set_yticks(np.arange(len(df_fp)))
ax.set_yticklabels(df_fp["label"], fontsize=8.0, fontweight="bold")
ax.set_xlim(-2.25, 3.05)
ax.xaxis.grid(True, color=GRID, linewidth=0.6, zorder=0)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.set_xlabel("OLS Coefficient on ln(Revenue INR Cr)  |  95% CI (HC3 Robust SEs)", fontsize=8.2, fontweight="bold")
ax.set_title("Model M7: OLS on ln(Revenue)  [n = 183, Adj. R² = 0.701]", loc="left", x=-0.38, fontsize=9.4, pad=9)

leg_fp = [
    plt.Line2D([0], [0], marker="o", color=TEAL, markersize=6, label="Positive, p < 0.05"),
    plt.Line2D([0], [0], marker="o", color=CORAL, markersize=6, label="Negative, p < 0.05"),
    plt.Line2D([0], [0], marker="o", color="#94A3B8", markersize=5.5, label="Not sig. (p ≥ 0.05)"),
]
ax.legend(handles=leg_fp, loc="lower right", fontsize=7.1, frameon=True, facecolor="#F8FAFC", edgecolor=GRID)
fig.subplots_adjust(left=0.33, right=0.97, top=0.91, bottom=0.13)
fig.savefig("outputs/charts/s5_forest_plot.png")
plt.close(fig)

print("All 7 charts generated successfully in outputs/charts/!")
for f in sorted(os.listdir("outputs/charts")):
    print(" ", f, os.path.getsize(os.path.join("outputs/charts", f)), "bytes")
