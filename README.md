# ETL Migration Demo — VBA to Databricks

A comparative ETL pipeline project that implements the **same business logic** across four platforms, demonstrating data engineering fluency and platform migration capability.

**Dataset:** Statistics Canada, Table 20-10-0008-01 — Monthly Retail Trade by Province (142,014 rows)

**Output:** 128-row annual summary (4 provinces x 32 years) — identical results across all platforms.

---

The Databricks notebook (`day3-databricks/RetailTrade_PySpark.ipynb`) includes an animated bar chart race showing how provincial retail trade rankings evolved from 1991 to 2022. Run the notebook to view it.

---

## Screenshots

### Alteryx

| Workflow overview | Output summary |
|-------------------|----------------|
| ![Alteryx workflow](docs/screenshots/alteryx-workflow.png) | ![Alteryx output summary](docs/screenshots/alteryx-output-summary.png) |

| Filters (record counts) | Summarize output (128 rows) |
|-------------------------|-----------------------------|
| ![Alteryx filters](docs/screenshots/alteryx-filters.png) | ![Alteryx summarize output](docs/screenshots/alteryx-summarize-128rows.png) |

### Databricks

| Serverless warehouse | Catalog & source data |
|----------------------|------------------------|
| ![Databricks warehouse](docs/screenshots/databricks-warehouse.png) | ![Databricks catalog](docs/screenshots/databricks-catalog.png) |

| Raw DataFrame (142K rows) | Delta table 128 rows |
|--------------------------|------------------------|
| ![PySpark df_raw](docs/screenshots/databricks-df-raw.png) | ![Delta 128 rows](docs/screenshots/databricks-delta-128rows.png) |

| Annual sales by province (chart) | Dashboard (retail_trade_summary) |
|-----------------------------------|-----------------------------------|
| ![Annual retail trade chart](docs/screenshots/databricks-chart-annual-sales.png) | ![Databricks dashboard](docs/screenshots/databricks-dashboard.png) |

---

## Project Structure

```
ETL-Migration-Demo/
├── README.md                          ← You are here
├── data/
│   └── 20100008.csv                   ← Source data (142K rows, ~23MB)
├── day1-vba/
│   ├── Module1.bas                    ← VBA macro source code
│   ├── RetailTrade_VBA.xlsm           ← Excel workbook with macros
│   ├── verify_etl.py                  ← Python verification script
│   ├── expected_output.csv            ← 128-row expected output
│   └── expected_cleaned.csv           ← 1,536-row intermediate data
├── day2-alteryx/
│   ├── INSTRUCTIONS.md                ← Step-by-step Alteryx walkthrough
│   └── RetailTrade_ETL.json           ← Workflow definition (exported from Alteryx Cloud)
├── day3-databricks/
│   └── RetailTrade_PySpark.ipynb      ← PySpark notebook (ETL + visualization)
├── docs/
│   └── screenshots/                   ← Alteryx & Databricks demo screenshots
└── day4-documentation/
    └── Platform_Comparison.md         ← Full comparison guide with screenshots
```

---

## Pipeline Overview

All four implementations follow the same 6-step ETL pipeline:

| Step | Operation | Input Rows | Output Rows |
|------|-----------|------------|-------------|
| 1 | **Ingest** — Read CSV | — | 142,014 |
| 2 | **Clean** — Drop 11 columns, remove null VALUE | 142,014 | ~110,720 |
| 3 | **Filter** — 4 provinces + NAICS "44-45" + Unadjusted | ~110,720 | 1,536 |
| 4 | **Transform** — Parse YEAR/MONTH, cast VALUE to numeric | 1,536 | 1,536 |
| 5 | **Aggregate** — GROUP BY Province + Year | 1,536 | 128 |
| 6 | **Output** — Save results | 128 | 128 |

### Filter Criteria
- **Provinces:** Ontario, Quebec, British Columbia, Alberta
- **NAICS:** Contains `"44-45"` (aggregate retail trade)
- **Adjustments:** `"Unadjusted"` only (prevents double-counting with seasonally adjusted rows)

---

## Four Platforms

### Day 1 — Excel/VBA (`day1-vba/`)

Production-style Excel macro with Mac compatibility. Uses parallel arrays for aggregation (no `Scripting.Dictionary`), bulk array reads/writes, and pre-calculated color values instead of `RGB()`.

- **~200 lines of VBA** in `Module1.bas`
- Produces formatted "Cleaned" and "Summary" sheets
- Includes `verify_etl.py` — an independent Python script that validates the expected output

### Day 2 — Alteryx Designer Cloud (`day2-alteryx/`)

Visual drag-and-drop workflow using 10 tools connected left-to-right. Zero lines of code.

- `INSTRUCTIONS.md` — detailed step-by-step build guide
- `RetailTrade_ETL.json` — workflow definition exported from Alteryx Cloud (for reference)

> **Note:** Alteryx Designer Cloud workflows are built and run entirely in the browser UI.
> The `.yxmd` file format is only supported by Alteryx Designer Desktop (Windows).

### Day 3 — PySpark on Databricks (`day3-databricks/`)

Cloud-scale implementation using Spark DataFrames, Unity Catalog Volumes, and Delta Lake.

- Lazy evaluation with Catalyst optimizer
- Outputs to both Delta table (ACID transactions) and CSV
- Includes animated bar chart race visualization (matplotlib)

### Day 4 — Documentation (`day4-documentation/`)

Comprehensive platform comparison with:
- Syntax comparison table (11 ETL steps across 4 platforms)
- Platform characteristics and trade-offs
- Migration argument (scalability, governance, automation)
- Common mistakes and debugging tips from real development

---

## Sample Output

| Province | Year | Annual Total ($000s) | Monthly Average ($000s) | Months Reported |
|----------|------|---------------------|------------------------|-----------------|
| Alberta | 2022 | 95,095,569 | 7,924,631 | 12 |
| British Columbia | 2022 | 101,187,977 | 8,432,331 | 12 |
| Ontario | 2022 | 271,033,538 | 22,586,128 | 12 |
| Quebec | 2022 | 164,883,518 | 13,740,293 | 12 |

Full output: [`day1-vba/expected_output.csv`](day1-vba/expected_output.csv) (128 rows)

---

## Quick Syntax Comparison

| Operation | Python (pandas) | VBA | Alteryx | PySpark |
|-----------|----------------|-----|---------|---------|
| **Read CSV** | `pd.read_csv()` | `Range.Value` | Input Data tool | `spark.read.csv()` |
| **Filter** | `df[df["GEO"].isin([...])]` | `InStr()` + `GoTo` | Filter tool | `.filter(col.isin())` |
| **Aggregate** | `.groupby().agg()` | Parallel arrays | Summarize tool | `.groupBy().agg()` |
| **Output** | `.to_csv()` | `Range.Value = results` | Output Data tool | `.write.format("delta")` |

See [`day4-documentation/Platform_Comparison.md`](day4-documentation/Platform_Comparison.md) for the complete 11-step comparison.

---

## Tech Stack

- **Excel/VBA** — Mac-compatible macros, no external dependencies
- **Python 3** — pandas for verification
- **Alteryx Designer Cloud** — Browser-based visual ETL
- **Databricks** — PySpark, Delta Lake, Unity Catalog, matplotlib
- **Statistics Canada Open Data** — Table 20-10-0008-01

---

## How to Run

### Python Verification
```bash
cd day1-vba
pip install pandas
python verify_etl.py
```

### VBA Macro
1. Open `day1-vba/RetailTrade_VBA.xlsm` in Excel
2. Import `data/20100008.csv` into a sheet named "RawData"
3. Create sheets "Cleaned" and "Summary"
4. Run macro: `Alt+F8` → `RunRetailTradeETL`

### Alteryx
Follow the step-by-step guide in `day2-alteryx/INSTRUCTIONS.md`

### Databricks
1. Upload `data/20100008.csv` to a Unity Catalog Volume
2. Import `day3-databricks/RetailTrade_PySpark.ipynb`
3. Run all cells

---

*Built by Louis Chuk*
