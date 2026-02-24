# ETL Migration Demo — Platform Comparison Guide

**Project:** Retail Trade ETL Pipeline — Statistics Canada Monthly Data
**Author:** Louis Chuk
**Date:** February 2026

---

## About This Document

This guide demonstrates the same ETL pipeline implemented across **four platforms** — Python (pandas), VBA (Excel), Alteryx Designer Cloud, and PySpark (Databricks). It showcases data engineering fluency, platform migration capability, and the ability to evaluate trade-offs between legacy and modern tools.

All four implementations process the same source data and produce **identical output** (128 rows), proving that the business logic was migrated correctly.

---

## Table of Contents

1. [Raw Data](#1-raw-data)
2. [Project Goal and Expected Output](#2-project-goal-and-expected-output)
3. [Output Data](#3-output-data)
4. [Four Approaches](#4-four-approaches)
   - [4.1 Python (pandas)](#41-python-pandas)
   - [4.2 VBA (Excel Macro)](#42-vba-excel-macro)
   - [4.3 Alteryx Designer Cloud](#43-alteryx-designer-cloud)
   - [4.4 PySpark on Databricks](#44-pyspark-on-databricks)
5. [Platform Comparison](#5-platform-comparison)
   - [5.1 Syntax Comparison Table](#51-syntax-comparison-table)
   - [5.2 Platform Characteristics](#52-platform-characteristics)
   - [5.3 Why Alteryx and Databricks Are Better](#53-why-alteryx-and-databricks-are-better)
   - [5.4 Key Concepts Demonstrated](#54-key-concepts-demonstrated)
   - [5.5 Common Mistakes and Debugging Tips](#55-common-mistakes-and-debugging-tips)
---

## 1. Raw Data

### Source

- **Dataset:** Statistics Canada, Table 20-10-0008-01 — Monthly Retail Trade by Province and Territory
- **File:** `data/20100008.csv`
- **Size:** 142,014 rows + 1 header row, 16 columns
- **Encoding:** UTF-8 with BOM (byte-order mark)
- **Date Range:** January 1991 through December 2022

### Column Schema

| # | Column Name | Example Value | Role in ETL |
|---|-------------|---------------|-------------|
| 1 | `REF_DATE` | `1991-01` | **Kept** — source for YEAR and MONTH parsing |
| 2 | `GEO` | `Ontario` | **Kept** — province filter key |
| 3 | `DGUID` | `2016A000011124` | Dropped (geographic identifier) |
| 4 | `North American Industry Classification System (NAICS)` | `Retail trade [44-45]` | **Kept** — NAICS filter key |
| 5 | `Adjustments` | `Unadjusted` | **Kept** — filter to avoid double-counting |
| 6 | `UOM` | `Dollars` | Dropped (unit of measure) |
| 7 | `UOM_ID` | `81` | Dropped (unit ID) |
| 8 | `SCALAR_FACTOR` | `thousands` | Dropped (scale factor) |
| 9 | `SCALAR_ID` | `3` | Dropped (scale ID) |
| 10 | `VECTOR` | `v52367096` | Dropped (StatCan vector) |
| 11 | `COORDINATE` | `1.1.1` | Dropped (StatCan coordinate) |
| 12 | `VALUE` | `12588862` | **Kept** — retail sales in $000s |
| 13 | `STATUS` | *(empty)* | Dropped (data quality flag) |
| 14 | `SYMBOL` | *(empty)* | Dropped (suppression symbol) |
| 15 | `TERMINATED` | *(empty)* | Dropped (series termination flag) |
| 16 | `DECIMALS` | `0` | Dropped (decimal precision) |

Of the 16 columns, **5 are kept** and **11 are dropped** as metadata not needed for the analysis.

### Key Data Characteristics

1. **Dual adjustment records:** Each province-month-NAICS combination appears twice — once as "Unadjusted" and once as "Seasonally adjusted." Failing to filter to "Unadjusted" doubles the annual totals.

2. **Empty VALUE fields:** Some rows have empty strings `""` instead of numeric values. These must be removed before aggregation, as they cause type-casting errors or inflated counts.

3. **Multiple NAICS categories:** The dataset includes 16+ industry subcategories (e.g., Motor vehicle dealers [441], Food and beverage stores [445]). Only the aggregate code `"44-45"` (all retail trade) is needed.

4. **UTF-8 BOM encoding:** The file starts with a byte-order mark (`\ufeff`), which can cause the first column name to read as `\ufeffREF_DATE` instead of `REF_DATE` in some parsers.

---

## 2. Project Goal and Expected Output

### Business Requirement

Given monthly retail trade data for all Canadian provinces and multiple NAICS industry categories, produce an **annual summary** for the four largest retail provinces showing:
- Yearly sales totals
- Monthly averages
- Data completeness (months reported per year)

### ETL Pipeline Specification

All four platforms implement the same 6-step pipeline:

| Step | Operation | Description | Input Rows | Output Rows |
|------|-----------|-------------|------------|-------------|
| 1 | **Ingest** | Read CSV into memory | — | 142,014 |
| 2 | **Clean** | Drop 11 metadata columns, remove null/empty VALUE | 142,014 | ~110,720 |
| 3 | **Filter** | Keep 4 provinces + NAICS "44-45" + Unadjusted only | ~110,720 | 1,536 |
| 4 | **Transform** | Parse YEAR and MONTH from REF_DATE, cast VALUE to number | 1,536 | 1,536 |
| 5 | **Aggregate** | GROUP BY Province + Year → SUM, AVG, COUNT | 1,536 | 128 |
| 6 | **Output** | Save/display results | 128 | 128 |

### Filter Criteria

- **Provinces:** Ontario, Quebec, British Columbia, Alberta
- **NAICS:** Contains `"44-45"` (aggregate retail trade)
- **Adjustments:** Exactly `"Unadjusted"` (prevents double-counting)

### Expected Output Schema

| Column | Type | Description |
|--------|------|-------------|
| Province | String | One of: Alberta, British Columbia, Ontario, Quebec |
| Year | Integer | 1991 through 2022 (32 years) |
| Annual Total ($000s) | Numeric | Sum of 12 monthly VALUE entries |
| Monthly Average ($000s) | Numeric | Annual Total / 12, rounded to 2 decimals |
| Months Reported | Integer | Always 12 — serves as a data completeness check |

**Total rows:** 128 (4 provinces × 32 years)

---

## 3. Output Data

### Final Summary — Sample (Most Recent 3 Years)

| Province | Year | Annual Total ($000s) | Monthly Average ($000s) | Months Reported |
|----------|------|---------------------|------------------------|-----------------|
| Alberta | 2022 | 95,095,569 | 7,924,631 | 12 |
| British Columbia | 2022 | 101,187,977 | 8,432,331 | 12 |
| Ontario | 2022 | 271,033,538 | 22,586,128 | 12 |
| Quebec | 2022 | 164,883,518 | 13,740,293 | 12 |
| Alberta | 2021 | 89,124,181 | 7,427,015 | 12 |
| British Columbia | 2021 | 98,567,129 | 8,213,927 | 12 |
| Ontario | 2021 | 244,687,420 | 20,390,618 | 12 |
| Quebec | 2021 | 152,011,304 | 12,667,609 | 12 |
| Alberta | 2020 | 79,911,433 | 6,659,286 | 12 |
| British Columbia | 2020 | 87,504,058 | 7,292,005 | 12 |
| Ontario | 2020 | 223,901,093 | 18,658,424 | 12 |
| Quebec | 2020 | 132,870,136 | 11,072,511 | 12 |

The complete 128-row output is available at `day1-vba/expected_output.csv`.

### Intermediate Cleaned Data — Sample

After filtering but before aggregation, the data looks like this (1,536 rows total):

| REF_DATE | GEO | NAICS | VALUE | YEAR | MONTH |
|----------|-----|-------|-------|------|-------|
| 1991-01 | Quebec | Retail trade [44-45] | 2,930,916 | 1991 | 1 |
| 1991-01 | Ontario | Retail trade [44-45] | 4,798,996 | 1991 | 1 |
| 1991-01 | Alberta | Retail trade [44-45] | 1,297,521 | 1991 | 1 |
| 1991-01 | British Columbia | Retail trade [44-45] | 1,700,778 | 1991 | 1 |

### Cross-Platform Validation

All four implementations produce **identical output**: 128 rows with matching values to the penny. The Python script (`verify_etl.py`) generates the expected output file, which is then compared against VBA, Alteryx, and PySpark results.

---

## 4. Four Approaches

### 4.1 Python (pandas)

**File:** `day1-vba/verify_etl.py`
**Purpose:** Independent verification script that replicates the ETL logic to produce expected output files for cross-platform validation.

#### Key Code

```python
# INGEST — Read CSV with BOM handling
df = pd.read_csv(csv_path, encoding="utf-8-sig")

# CLEAN — Remove empty VALUE rows and drop metadata columns
df = df[df["VALUE"].notna() & (df["VALUE"].astype(str).str.strip() != "")]
df = df.drop(columns=[c for c in columns_to_drop if c in df.columns])

# FILTER — 4 provinces + NAICS "44-45" + Unadjusted
target_provinces = ["Ontario", "Quebec", "British Columbia", "Alberta"]
naics_col = [c for c in df.columns if "NAICS" in c.upper()][0]
df = df[df["GEO"].isin(target_provinces)]
df = df[df[naics_col].str.contains("44-45", na=False)]
df = df[df["Adjustments"] == "Unadjusted"]

# TRANSFORM — Parse YEAR/MONTH, cast VALUE
df["YEAR"] = df["REF_DATE"].str[:4].astype(int)
df["MONTH"] = df["REF_DATE"].str[5:7].astype(int)
df["VALUE"] = pd.to_numeric(df["VALUE"], errors="coerce")

# AGGREGATE — Group by Province + Year
summary = df.groupby(["GEO", "YEAR"])["VALUE"].agg(
    Annual_Total="sum",
    Monthly_Average="mean",
    Months_Reported="count"
).reset_index()

# OUTPUT — Sort and save
summary = summary.sort_values(["YEAR", "GEO"], ascending=[False, True])
summary.to_csv(output_path, index=False)
```

**Output files:** `expected_cleaned.csv` (1,536 rows) and `expected_output.csv` (128 rows)

---

### 4.2 VBA (Excel Macro)

**File:** `day1-vba/Module1.bas` (inside `RetailTrade_VBA.xlsm`)
**Purpose:** Production-style Excel macro demonstrating legacy enterprise ETL. Mac-compatible — no external dependencies.

#### Key Code

```vba
' INGEST — Bulk read entire sheet into memory (one COM call)
rawData = wsRaw.Range(wsRaw.Cells(1, 1), wsRaw.Cells(lastRow, lastCol)).Value

' CLEAN + FILTER — Single-pass loop through all rows
If valStr = "" Or Not IsNumeric(valStr) Then GoTo NextRow          ' Clean
If InStr(allowedProvinces, "|" & geoVal & "|") = 0 Then GoTo NextRow  ' Province
If InStr(naicsVal, "44-45") = 0 Then GoTo NextRow                 ' NAICS
If UCase(adjVal) <> "UNADJUSTED" Then GoTo NextRow                ' Adjustments

' TRANSFORM — Extract year from date string
yearVal = Left(dateStr, 4)
numVal = CDbl(valStr)

' AGGREGATE — Parallel arrays (Mac-compatible, no Scripting.Dictionary)
key = geoClean & "|" & yearVal
For j = 1 To groupCount
    If keys(j) = key Then
        sums(j) = sums(j) + numVal
        counts(j) = counts(j) + 1
        found = True
        Exit For
    End If
Next j

' OUTPUT — Bulk write results in one operation
wsSummary.Range("A2").Resize(groupCount, 5).Value = results
```

**Output:** Formatted "Cleaned" sheet (1,536 rows) and "Summary" sheet (128 rows) in the Excel workbook.

**Mac compatibility notes:**
- Uses parallel arrays instead of `Scripting.Dictionary` (not available on Mac)
- Uses Long color values (`3506260`) instead of `RGB()` function (crashes on Mac)
- Uses `.SortFields.Add` instead of `.Add2` (Mac-only method)

---

### 4.3 Alteryx Designer Cloud

**File:** `day2-alteryx/RetailTrade_ETL.json` (exported workflow definition)
**Instructions:** `day2-alteryx/INSTRUCTIONS.md`
**Purpose:** Visual drag-and-drop ETL demonstrating no-code/low-code capability.

> **Note:** Alteryx Designer Cloud workflows are built via the browser UI — there is no file import.
> The `.yxmd` format is only supported by Alteryx Designer Desktop (Windows).

#### Workflow Diagram

```
[Input Data] → [Select] → [Data Cleansing] → [Filter: Province] → [Filter: NAICS] → [Filter: Adjustments]
                                                                                            |
                                                  [Output Data] ← [Sort] ← [Summarize] ← [Formula]
```

**10 tools, 0 lines of code.**

#### Key Expressions

| Tool | Configuration |
|------|--------------|
| **Filter: Province** | `[GEO] = "Ontario" OR [GEO] = "Quebec" OR [GEO] = "British Columbia" OR [GEO] = "Alberta"` |
| **Filter: NAICS** | `Contains([NAICS], "44-45")` |
| **Filter: Adjustments** | `[Adjustments] = "Unadjusted"` |
| **Formula: YEAR** | `ToNumber(Left([REF_DATE], 4))` |
| **Formula: MONTH** | `ToNumber(Substring([REF_DATE], 5, 2))` |
| **Formula: VALUE_NUM** | `ToNumber([VALUE])` |
| **Summarize** | Group By: GEO, YEAR. Sum: VALUE_NUM. Avg: VALUE_NUM. Count: VALUE_NUM |

#### Screenshots

![Alteryx Canvas — 4-stage ETL workflow with labeled containers](../docs/screenshots/alteryx-workflow.png)

![Province Filter configuration — Advanced Filter expression](../docs/screenshots/alteryx-output-summary.png)

![Filter results — row counts at each stage from 142,014 down to 128](../docs/screenshots/alteryx-filters.png)

![Summarize tool output — 128 rows, 5 columns, all Months_Reported = 12](../docs/screenshots/alteryx-summarize-128rows.png)

---

### 4.4 PySpark on Databricks

**File:** `day3-databricks/RetailTrade_PySpark.ipynb`
**Purpose:** Cloud-scale implementation demonstrating Spark and Databricks proficiency.

#### Key Code

```python
# INGEST — Distributed read from Unity Catalog Volume
file_path = "/Volumes/workspace/default/retail_data/20100008.csv"
df_raw = spark.read.csv(file_path, header=True, inferSchema=True)

# CLEAN — Drop columns + remove nulls
df_clean = df_raw.drop(*existing_cols_to_drop)
df_clean = df_clean.filter(col("VALUE").isNotNull() & (col("VALUE") != ""))
df_clean = df_clean.withColumn("GEO", trim(col("GEO")))

# FILTER — 4 provinces + NAICS + Unadjusted (lazy evaluation)
df_filtered = df_clean.filter(col("GEO").isin(target_provinces))
df_filtered = df_filtered.filter(col(naics_col_name).contains("44-45"))
df_filtered = df_filtered.filter(col("Adjustments") == "Unadjusted")

# TRANSFORM — Parse YEAR/MONTH (1-indexed substring)
df_transformed = df_filtered \
    .withColumn("YEAR", substring(col("REF_DATE"), 1, 4).cast("int")) \
    .withColumn("MONTH", substring(col("REF_DATE"), 6, 2).cast("int")) \
    .withColumn("VALUE", col("VALUE").cast("double"))

# AGGREGATE — GroupBy with multiple aggregations
df_summary = df_transformed \
    .groupBy("GEO", "YEAR") \
    .agg(
        spark_round(spark_sum("VALUE"), 2).alias("Annual_Total"),
        spark_round(spark_avg("VALUE"), 2).alias("Monthly_Average"),
        spark_count("VALUE").alias("Months_Reported")
    ) \
    .orderBy(col("YEAR").desc(), col("GEO").asc())

# OUTPUT — Delta table (ACID) + CSV
df_summary.write.format("delta").mode("overwrite").saveAsTable("retail_trade_summary")
df_summary.coalesce(1).write.mode("overwrite").option("header", True).csv(output_path)
```

**Output:** Delta table `retail_trade_summary` (128 rows) + CSV file in Unity Catalog Volume.

#### Screenshots

![Databricks notebook — Cell 1 output showing 142,014 rows x 16 columns](../docs/screenshots/databricks-df-raw.png)

![Bar chart — Annual Retail Trade Sales by Province (2018+)](../docs/screenshots/databricks-chart-annual-sales.png)

![Delta table verification — 128 rows read back successfully](../docs/screenshots/databricks-delta-128rows.png)

![Unity Catalog — workspace > default > retail_data volume with CSV file](../docs/screenshots/databricks-catalog.png)

![Databricks compute — Serverless Starter Warehouse configuration](../docs/screenshots/databricks-warehouse.png)

---

## 5. Platform Comparison

### 5.1 Syntax Comparison Table

| ETL Step | Python (pandas) | VBA (Excel) | Alteryx Designer | PySpark (Databricks) |
|----------|-----------------|-------------|-------------------|---------------------|
| **Ingest** | `pd.read_csv(path, encoding="utf-8-sig")` | `wsRaw.Range(...).Value` | Input Data tool | `spark.read.csv(path, header=True, inferSchema=True)` |
| **Drop Columns** | `df.drop(columns=[...])` | Skip in loop (never read) | Select tool (uncheck columns) | `df.drop(*cols)` |
| **Remove Nulls** | `df[df["VALUE"].notna()]` | `If valStr = "" Then GoTo NextRow` | Data Cleansing + Filter `[VALUE] != ""` | `.filter(col("VALUE").isNotNull())` |
| **Filter Province** | `df[df["GEO"].isin([...])]` | `InStr("|ONTARIO|...", "\|" & geo & "\|")` | Filter: `[GEO] = "Ontario" OR ...` | `.filter(col("GEO").isin(provinces))` |
| **Filter NAICS** | `df[col].str.contains("44-45")` | `InStr(naicsVal, "44-45")` | Filter: `Contains([NAICS], "44-45")` | `.filter(col(naics).contains("44-45"))` |
| **Filter Adjustments** | `df["Adjustments"] == "Unadjusted"` | `UCase(adjVal) <> "UNADJUSTED"` | Filter: `[Adjustments] = "Unadjusted"` | `.filter(col("Adjustments") == "Unadjusted")` |
| **Parse YEAR** | `df["REF_DATE"].str[:4].astype(int)` | `Left(dateStr, 4)` | Formula: `ToNumber(Left([REF_DATE], 4))` | `substring(col("REF_DATE"), 1, 4).cast("int")` |
| **Cast VALUE** | `pd.to_numeric(df["VALUE"])` | `CDbl(valStr)` | Formula: `ToNumber([VALUE])` | `col("VALUE").cast("double")` |
| **Aggregate** | `.groupby([...]).agg(sum, mean, count)` | Parallel arrays + linear search | Summarize tool (GroupBy + Sum/Avg/Count) | `.groupBy(...).agg(spark_sum, spark_avg, spark_count)` |
| **Sort** | `.sort_values([...], ascending=[F,T])` | `wsSummary.Sort.SortFields.Add` | Sort tool (Year desc, Province asc) | `.orderBy(col("YEAR").desc(), col("GEO").asc())` |
| **Output** | `.to_csv(path)` | `Range.Resize(n,5).Value = results` | Output Data tool (CSV) | `.write.format("delta").saveAsTable(...)` |

---

### 5.2 Platform Characteristics

| Dimension | Python (pandas) | VBA (Excel) | Alteryx Designer | PySpark (Databricks) |
|-----------|-----------------|-------------|-------------------|---------------------|
| **Paradigm** | Scripting (imperative) | Macro (procedural) | Visual (drag-and-drop) | Distributed (declarative) |
| **Lines of Code** | ~40 | ~200 | 0 (10 visual tools) | ~35 |
| **Learning Curve** | Moderate | Moderate | Low | High |
| **Data Size Limit** | RAM-bound (~millions) | 1,048,576 rows (Excel limit) | Server-dependent | Unlimited (cluster scales) |
| **Execution Model** | Single-threaded, eager | Single-threaded, procedural | Server-side, tool-by-tool | Distributed, lazy evaluation |
| **Debugging** | Print + debugger | VBA Editor step-through | Click any tool to preview data | Cell-by-cell notebook + Spark UI |
| **Output Format** | CSV, Parquet, database | Formatted Excel sheet | CSV, database, many connectors | Delta Lake, CSV, Parquet, database |
| **Cost** | Free (open-source) | Included with Excel | Commercial license | Cloud compute (pay-per-use) |
| **Version Control** | Git-friendly (.py files) | Difficult (.xlsm is binary) | JSON export (Cloud); XML .yxmd (Desktop only) | Git via Databricks Repos (.ipynb) |
| **Best For** | Quick analysis, prototyping | Legacy enterprise workflows | Business analyst self-service ETL | Big data, production pipelines |

---

### 5.3 Why Alteryx and Databricks Are Better

This project demonstrates why organizations migrate from Python/VBA to modern platforms:

**1. Scalability**
VBA is hard-limited to 1,048,576 rows (Excel's maximum). pandas is bounded by single-machine RAM. PySpark distributes processing across a cluster — the same code handles 142K rows or 142 billion rows by adding more nodes.

**2. Maintainability**
The VBA aggregation logic alone is 50+ lines of parallel array code with `GoTo NextRow` branching. In PySpark, the equivalent is 5 lines: `.groupBy().agg()`. In Alteryx, it is a single Summarize tool with no code at all. A new team member can understand the Alteryx workflow visually in minutes.

**3. Collaboration and Version Control**
VBA macros live inside binary `.xlsm` files that are difficult to diff, merge, or code-review. Databricks provides Git integration, shared workspaces, and notebook versioning. Teams can review PySpark code in pull requests like any other software.

**4. Data Governance and Audit**
Databricks Unity Catalog tracks data lineage, access permissions, and versioning. Delta Lake provides ACID transactions — if a write fails halfway, it rolls back automatically. VBA and CSV offer none of these guarantees, which matters for regulatory compliance in financial services.

**5. Scheduling and Automation**
VBA requires someone to open Excel and click "Run." Databricks Jobs can schedule notebooks on a cron, with email alerts on failure, retry logic, and dependency chains. Alteryx Server similarly supports scheduled workflow execution.

**6. When Python/VBA Are Still Appropriate**
Python remains ideal for quick one-off analysis, data exploration, and prototyping. VBA is appropriate when users are already in Excel and need lightweight automation. The key is knowing which tool fits each situation.

---

### 5.4 Key Concepts Demonstrated

| Concept | How It Applies | Platform Comparison |
|---------|---------------|---------------------|
| **ETL (Extract-Transform-Load)** | All 4 platforms follow the same Ingest → Clean → Filter → Transform → Aggregate → Output pipeline | Identical logic, different syntax |
| **Lazy vs. Eager Evaluation** | PySpark builds an execution plan and optimizes before running. pandas and VBA execute each line immediately. | PySpark's Catalyst optimizer merges 3 separate `.filter()` calls into 1 scan |
| **Schema-on-Read** | Spark infers column types at read time (`inferSchema=True`). VBA has no schema — everything is a Variant. | Spark catches type issues early; VBA discovers them at runtime |
| **Idempotent Pipelines** | Running any implementation multiple times produces the same 128 rows every time | Critical for production reliability |
| **Data Quality Checks** | `Months_Reported = 12` acts as a completeness check — any value less than 12 signals missing source data | Built into all 4 platforms' aggregation step |
| **ACID Transactions** | Delta Lake ensures writes are atomic — no partial files on failure | Only available in PySpark/Databricks |

---

### 5.5 Common Mistakes and Debugging Tips

These are real issues encountered during development. Documenting them demonstrates practical debugging experience.

| Issue | Symptom | Platform | Root Cause | Fix |
|-------|---------|----------|------------|-----|
| **UTF-8 BOM** | First column reads as `\ufeffREF_DATE` | Python | CSV has byte-order mark | Use `encoding="utf-8-sig"` in `pd.read_csv()` |
| **Double-counting** | Annual totals are ~2x expected | All | Forgot to filter `Adjustments = "Unadjusted"` | Add filter — each month has both Unadjusted and Seasonally adjusted rows |
| **Empty strings not null** | Data Cleansing tool doesn't reduce row count | Alteryx | `""` is not null — Cleansing only removes true nulls | Add Filter tool: `[VALUE] != ""` after Data Cleansing |
| **`RGB()` runtime error** | Runtime Error 5 on Mac | VBA | `RGB()` function not available in Mac Excel VBA | Use pre-calculated Long values (e.g., `3506260` for green) |
| **No `Scripting.Dictionary`** | Runtime Error 429 on Mac | VBA | COM object not available on macOS | Use parallel arrays with linear search |
| **`.Add2` not found** | Method error on Mac | VBA | `.SortFields.Add2` is Windows-only | Use `.SortFields.Add` (without "2") |
| **`and` vs `&` in PySpark** | `ValueError: Cannot convert column into bool` | PySpark | Python `and` doesn't work on Column objects | Use `&` operator with parentheses around each condition |
| **`substring()` indexing** | Off-by-one in YEAR/MONTH | PySpark | `substring()` is 1-indexed (like SQL), not 0-indexed | `substring(col, 1, 4)` for first 4 chars |
| **Multiple CSV part-files** | Output directory has `part-00000.csv`, `part-00001.csv` | PySpark | Spark writes one file per partition | Use `.coalesce(1)` before `.write.csv()` |
| **Long NAICS column name** | Hardcoded column name breaks if dataset changes | All | Column name is 50+ characters | Detect dynamically: find column containing "NAICS" |

---

*Built as part of the ETL Migration Demo project. Source code and data available in this repository.*
