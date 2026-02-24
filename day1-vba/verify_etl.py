#!/usr/bin/env python3
"""
verify_etl.py — Day 1 ETL Verification Script

Replicates the VBA ETL logic using pandas so the user can verify
expected output before running the VBA macro in Excel.

ETL pipeline: Ingest → Clean → Filter → Transform → Aggregate → Output

Output: prints summary + saves expected_cleaned.csv and expected_output.csv
"""

import os
import pandas as pd

script_dir = os.path.dirname(os.path.abspath(__file__))
csv_path = os.path.join(script_dir, "..", "data", "20100008.csv")

# ============================================================
# STEP 1: INGEST — Read CSV
# VBA equivalent: wsRaw.Range(...).Value (array read from sheet)
# ============================================================
df = pd.read_csv(csv_path, encoding="utf-8-sig")  # utf-8-sig strips the BOM
print(f"Step 1 - Ingest: {len(df):,} rows, {len(df.columns)} columns")

# ============================================================
# STEP 2: CLEAN — Drop nulls and remove unnecessary columns
# VBA equivalent: If valStr = "" Then GoTo NextRow
# ============================================================
df = df[df["VALUE"].notna() & (df["VALUE"].astype(str).str.strip() != "")]
print(f"Step 2a - Drop empty VALUE: {len(df):,} rows remain")

columns_to_drop = [
    "DGUID", "UOM", "UOM_ID", "SCALAR_FACTOR", "SCALAR_ID",
    "VECTOR", "COORDINATE", "STATUS", "SYMBOL", "TERMINATED", "DECIMALS",
]
df = df.drop(columns=[c for c in columns_to_drop if c in df.columns])
print(f"Step 2b - Drop columns: {list(df.columns)}")

# ============================================================
# STEP 3: FILTER — Keep 4 provinces + NAICS "44-45" + Unadjusted
# VBA equivalent: InStr(allowedProvinces, geo), InStr(naics, "44-45")
# ============================================================
target_provinces = ["Ontario", "Quebec", "British Columbia", "Alberta"]
naics_col = [c for c in df.columns if "NAICS" in c.upper()][0]

df = df[df["GEO"].isin(target_provinces)]
df = df[df[naics_col].str.contains("44-45", na=False)]
df = df[df["Adjustments"] == "Unadjusted"]
print(f"Step 3 - Filter (4 provinces, NAICS 44-45, Unadjusted): {len(df):,} rows")

# ============================================================
# STEP 4: TRANSFORM — Parse YEAR/MONTH from REF_DATE, cast VALUE
# VBA equivalent: Left(dateStr, 4), Mid(dateStr, 6, 2), CDbl(valStr)
# ============================================================
df["YEAR"] = df["REF_DATE"].str[:4].astype(int)
df["MONTH"] = df["REF_DATE"].str[5:7].astype(int)
df["VALUE"] = pd.to_numeric(df["VALUE"], errors="coerce")
print(f"Step 4 - Transform: YEAR range {df['YEAR'].min()}-{df['YEAR'].max()}")

# Save intermediate cleaned data (matches the VBA "Cleaned" sheet)
# Columns: REF_DATE, GEO, NAICS, VALUE, YEAR, MONTH
cleaned_output = df[["REF_DATE", "GEO", naics_col, "VALUE", "YEAR", "MONTH"]].copy()
cleaned_output.columns = ["REF_DATE", "GEO", "NAICS", "VALUE", "YEAR", "MONTH"]
cleaned_path = os.path.join(script_dir, "expected_cleaned.csv")
cleaned_output.to_csv(cleaned_path, index=False)
print(f"Step 4b - Saved {len(cleaned_output)} cleaned rows to: {cleaned_path}")

# ============================================================
# STEP 5: AGGREGATE — Group by GEO + YEAR
# VBA equivalent: parallel arrays (keys/sums/counts) with linear search
# ============================================================
summary = (
    df.groupby(["GEO", "YEAR"])["VALUE"]
    .agg(
        Annual_Total="sum",
        Monthly_Average="mean",
        Months_Reported="count",
    )
    .reset_index()
)

# Round to match VBA output formatting
summary["Annual_Total"] = summary["Annual_Total"].round(2)
summary["Monthly_Average"] = summary["Monthly_Average"].round(2)

print(f"Step 5 - Aggregate: {len(summary)} groups")

# ============================================================
# STEP 6: OUTPUT — Sort and save
# VBA equivalent: Range.Sort (YEAR desc, GEO asc) + formatted sheet
# ============================================================
summary = summary.sort_values(
    ["YEAR", "GEO"], ascending=[False, True]
).reset_index(drop=True)

# Rename columns to match VBA output sheet headers
summary.columns = ["Province", "Year", "Annual Total ($000s)",
                    "Monthly Average ($000s)", "Months Reported"]

print(f"\n{'='*70}")
print(f"RESULTS: {len(summary)} rows")
print(f"Years: {summary['Year'].min()} - {summary['Year'].max()}")
print(f"Provinces: {sorted(summary['Province'].unique())}")
print(f"{'='*70}")
print(summary.head(20).to_string(index=False))
print(f"{'='*70}")

output_path = os.path.join(script_dir, "expected_output.csv")
summary.to_csv(output_path, index=False)
print(f"\nSaved {len(summary)} rows to: {output_path}")
