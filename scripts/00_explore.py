import pandas as pd
import numpy as np
import openpyxl

f1, f2, f3 = "data/TestDataFile1.xlsx", "data/TestDataFile2.xlsx", "data/TestDataFile3.xlsx"
df1 = pd.read_excel(f1)
df2 = pd.read_excel(f2)
df3 = pd.read_excel(f3)

# Verify df1 vs df2 cell-by-cell including formulas
wb1 = openpyxl.load_workbook(f1, data_only=False)
wb2 = openpyxl.load_workbook(f2, data_only=False)
ws1, ws2 = wb1.active, wb2.active
cell_diffs = 0
for r in range(1, max(ws1.max_row, ws2.max_row) + 1):
    for c in range(1, max(ws1.max_column, ws2.max_column) + 1):
        if ws1.cell(r, c).value != ws2.cell(r, c).value:
            cell_diffs += 1
print(f"Workbook cell-by-cell diffs (df1 vs df2, formulas included): {cell_diffs}")

print("\n--- Exact duplicates within df1 ---")
print(len(df1[df1.duplicated(keep=False)]))

print("\n--- Exact duplicates within df3 ---")
print(df3[df3.duplicated(keep=False)][["Company", "Date", "Amount(US$M)", "Amount(INR Cr)", "Round(By Series)", "Investors"]].to_string())

df1_src = df1.copy()
df1_src["Source"] = "TestDataFile1"
df3_src = df3.copy()
df3_src["Source"] = "TestDataFile3"
df = pd.concat([df1_src, df3_src], ignore_index=True)

print("\n--- Same Company + Date in df1+df3 ---")
dup_cd = df[df.duplicated(subset=["Company", "Date"], keep=False)].sort_values(["Company", "Date"])
print(dup_cd[["Company", "Date", "Amount(US$M)", "Amount(INR Cr)", "Round(By Series)", "Stage", "Investors", "Source"]].to_string())

print("\n--- Same Company (multiple deals across period) count ---")
print("Unique companies:", df["Company"].nunique())
print("Companies with >1 deal:", (df["Company"].value_counts() > 1).sum())

print("\n--- Industries ---")
print(df["Industry"].value_counts(dropna=False).to_string())

print("\n--- Sectors (top 25 + total unique) ---")
print("Total unique raw Sector strings:", df["Sector"].nunique())
print(df["Sector"].value_counts(dropna=False).head(30).to_string())

print("\n--- Primary Sector (text before first '(' or ' - ') ---")
prim_paren = df["Sector"].str.split("(").str[0].str.strip()
print("Unique primary sectors (split on '('):", prim_paren.nunique())
print(prim_paren.value_counts().head(30).to_string())

print("\n--- Round(By Series) ---")
print(df["Round(By Series)"].value_counts(dropna=False).to_string())

print("\n--- Stage ---")
print(df["Stage"].value_counts(dropna=False).to_string())

print("\n--- Year Founded ---")
print(sorted(df["Year Founded"].unique()))

print("\n--- Month distribution ---")
print(df["Date"].dt.to_period("M").value_counts().sort_index().to_string())

print("\n--- Whitespace check ---")
for c in ["Company", "Industry", "Sector", "Round(By Series)", "Stage"]:
    stripped = df[c].astype(str).str.strip()
    diffs = (df[c].astype(str) != stripped).sum()
    print(f"{c}: leading/trailing ws={diffs}, nunique={df[c].nunique()}")

print("\n--- Investors inspection ---")
# Drop exact dup row in df3 first for inspection
df_dedup = df.drop_duplicates(subset=[c for c in df.columns if c != "Source"])
print(f"Rows after dropping exact dup(s): {len(df_dedup)}")

raw_inv = []
for s in df_dedup["Investors"].dropna():
    parts = [p.strip() for p in str(s).split(",")]
    raw_inv.extend(parts)

s_inv = pd.Series(raw_inv)
print(f"Total investor mentions (incl. Others): {len(s_inv)}")
print(f"Unique investor strings: {s_inv.nunique()}")
print("\nTop 25 raw investor strings:")
print(s_inv.value_counts().head(25).to_string())

# Check near-duplicate investor names (case-insensitive, punctuation, etc.)
uniq = sorted(s_inv.unique())
print("\nCheck case-insensitive collisions:")
lc_map = {}
for u in uniq:
    lc_map.setdefault(u.lower(), []).append(u)
for k, v in lc_map.items():
    if len(v) > 1:
        print(" ", k, "->", v)

print("\nCheck for 'Others' / 'Other' / empty:")
for u in uniq:
    if u == "" or "other" in u.lower() or "accel" in u.lower() or "peak" in u.lower() or "sequoia" in u.lower() or "tiger" in u.lower() or "info" in u.lower() or "chiratae" in u.lower() or "rainmatter" in u.lower() or "blume" in u.lower() or "wipro" in u.lower() or "bain" in u.lower() or "tpg" in u.lower() or "qualcomm" in u.lower():
        print(f"  '{u}': {(s_inv == u).sum()}")

print("\n--- Financial outliers (Revenue, Amount USD) ---")
print(df_dedup.nlargest(10, "Revenue (INR Cr)")[["Company", "Industry", "Date", "Round(By Series)", "Amount(US$M)", "Revenue (INR Cr)", "EBITDA (INR Cr)"]].to_string())
print("\nMissing values summary (deduped):")
print(df_dedup.isna().sum().to_string())
print("\nDeals with Revenue <= 0 or NaN:")
print("Revenue == 0:", (df_dedup["Revenue (INR Cr)"] == 0).sum())
print("Revenue < 0:", (df_dedup["Revenue (INR Cr)"] < 0).sum())
print("Revenue NaN:", df_dedup["Revenue (INR Cr)"].isna().sum())
print("Revenue > 0:", (df_dedup["Revenue (INR Cr)"] > 0).sum())
