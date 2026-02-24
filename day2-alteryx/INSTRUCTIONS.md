# Day 2 — Alteryx Designer Cloud: Step-by-Step Walkthrough

## Overview

Build the same ETL pipeline from Day 1 (VBA) using Alteryx Designer Cloud.
The workflow uses 10 tools connected left-to-right, producing 128 summary rows
identical to the VBA output.

**Pipeline flow:**
```
[Input] → [Select] → [Cleansing] → [Filter:Province] → [Filter:NAICS] → [Filter:Adj]
                                                                              |
                                          [Output] ← [Sort] ← [Summarize] ← [Formula]
```

**Expected row counts at each stage:**

| After tool | Rows |
|-----------|------|
| Input Data | 142,014 |
| Select | 142,014 (same — only columns change) |
| Data Cleansing | ~110,720 (null VALUE rows removed) |
| Filter: Province | ~19,200 (4 of ~23 geographies) |
| Filter: NAICS | ~3,072 (1 of ~16 NAICS categories) |
| Filter: Unadjusted | ~1,536 (1 of 2 adjustment types) |
| Formula | ~1,536 (same — adds YEAR, MONTH columns) |
| Summarize | 128 (4 provinces x 32 years) |
| Sort | 128 (reordered) |
| Output | 128 (written to CSV) |

---

## Prerequisites

1. Alteryx Designer Cloud account (free trial available)
2. Upload `20100008.csv` to your Alteryx Cloud data sources

---

## Step 1: Create a New Workflow

1. Log in to Alteryx Designer Cloud
2. Click **New Workflow** (or **Create** > **Workflow**)
3. Name it: `RetailTrade_ETL`

---

## Step 2: Upload Data

1. Go to **Data** or **Files** section
2. Upload `20100008.csv` from `data/` folder
3. Note the file location — you'll reference it in the Input tool

---

## Step 3: Build the Workflow (10 Tools)

### Tool 1: Input Data

**Category:** In/Out (or Connectors)

1. Drag **Input Data** tool onto the canvas
2. Click the tool to open configuration
3. Select your uploaded `20100008.csv`
4. Verify settings:
   - File format: CSV
   - Delimiter: Comma
   - First row contains headers: Yes
   - Code page: UTF-8 (65001)
5. Click **Run** (or the preview button) to verify data loads
6. You should see 142,014 rows with 16 columns

### Tool 2: Select

**Category:** Preparation (or Transform)

1. Drag **Select** tool onto the canvas
2. Connect: Input Data output → Select input
3. In configuration, **uncheck** these columns to remove them:
   - DGUID
   - UOM
   - UOM_ID
   - SCALAR_FACTOR
   - SCALAR_ID
   - VECTOR
   - COORDINATE
   - STATUS
   - SYMBOL
   - TERMINATED
   - DECIMALS
4. **Keep checked:** REF_DATE, GEO, North American Industry Classification System (NAICS), Adjustments, VALUE
5. Optional: Rename the long NAICS column to just `NAICS`

### Tool 3: Data Cleansing

**Category:** Preparation (or Transform)

1. Drag **Data Cleansing** tool onto the canvas
2. Connect: Select output → Data Cleansing input
3. In configuration:
   - **Select Column(s) to Cleanse:** check only **VALUE** (1 of 5 columns selected)
   - **Remove Null Data:** check **Remove null rows**
   - **Remove Unwanted Characters:** check **Leading and Trailing Whitespace (String)**
   - Leave everything else unchecked (Replace Nulls, other character options, Modify Case)
4. After running, rows with empty/null VALUE will be removed (~110,720 remaining)

### Tool 4: Filter — Province Filter

**Category:** Preparation (or Transform)

1. Drag **Filter** tool onto the canvas
2. Connect: Data Cleansing output → Filter input
3. Select **Custom Filter** mode
4. Enter this expression:

```
[GEO] = "Ontario" OR [GEO] = "Quebec" OR [GEO] = "British Columbia" OR [GEO] = "Alberta"
```

5. **IMPORTANT:** The Filter tool has TWO outputs:
   - **T** (True) — rows that match (these continue the pipeline)
   - **F** (False) — rows that don't match (leave disconnected)
6. Connect the **T (True)** output to the next tool

### Tool 5: Filter — NAICS Filter

**Category:** Preparation (or Transform)

1. Drag another **Filter** tool onto the canvas
2. Connect: Province Filter **T output** → NAICS Filter input
3. Custom Filter expression:

```
Contains([NAICS], "44-45")
```

Note: If you didn't rename the column in the Select tool, use the full name:
```
Contains([North American Industry Classification System (NAICS)], "44-45")
```

4. Connect the **T (True)** output to the next tool

### Tool 6: Filter — Adjustments Filter

**Category:** Preparation (or Transform)

1. Drag another **Filter** tool onto the canvas
2. Connect: NAICS Filter **T output** → Adjustments Filter input
3. Custom Filter expression:

```
[Adjustments] = "Unadjusted"
```

4. Connect the **T (True)** output to the next tool
5. After this filter: ~1,536 rows remain

**Why this filter matters:** The raw data has every month twice — once "Unadjusted" and once "Seasonally adjusted". Without this filter, annual totals would be inflated by ~2x.

### Tool 7: Formula — Parse YEAR and MONTH

**Category:** Preparation (or Transform)

1. Drag **Formula** tool onto the canvas
2. Connect: Adjustments Filter **T output** → Formula input
3. Add 3 new columns:

**Column 1:**
- Output Column: `YEAR`
- Type: Int32 (or Integer)
- Expression: `ToNumber(Left([REF_DATE], 4))`

**Column 2:**
- Output Column: `MONTH`
- Type: Int32 (or Integer)
- Expression: `ToNumber(Substring([REF_DATE], 5, 2))`

**Column 3:**
- Output Column: `VALUE_NUM`
- Type: Double (or Decimal)
- Expression: `ToNumber([VALUE])`

Note: We create VALUE_NUM because the original VALUE may be a string from the CSV. The Summarize tool needs a numeric field.

### Tool 8: Summarize — Aggregate by Province + Year

**Category:** Transform

1. Drag **Summarize** tool onto the canvas
2. Connect: Formula output → Summarize input
3. Configure 5 field actions:

| Field | Action | Output Name |
|-------|--------|-------------|
| GEO | Group By | Province |
| YEAR | Group By | Year |
| VALUE_NUM | Sum | Annual_Total |
| VALUE_NUM | Avg | Monthly_Average |
| VALUE_NUM | Count | Months_Reported |

4. After running: 128 rows (4 provinces x 32 years)
5. Every row should show Months_Reported = 12

### Tool 9: Sort

**Category:** Preparation (or Transform)

1. Drag **Sort** tool onto the canvas
2. Connect: Summarize output → Sort input
3. Configure sort order:
   - **Year** — Descending (newest first)
   - **Province** — Ascending (alphabetical)

### Tool 10: Output Data

**Category:** In/Out (or Connectors)

1. Drag **Output Data** tool onto the canvas
2. Connect: Sort output → Output Data input
3. Configure:
   - File format: CSV
   - File name: `RetailTrade_Output.csv`
   - Header row: Yes

---

## Step 4: Run the Workflow

1. Click **Run** (green play arrow)
2. Each tool should show a green checkmark when complete
3. Click on the **Summarize** tool to preview results
4. Verify: 128 rows, all Months_Reported = 12

---

## Step 5: Verify Output

Compare `RetailTrade_Output.csv` against `day1-vba/expected_output.csv`:

| Province | Year | Expected Annual Total |
|----------|------|-----------------------|
| Alberta | 2022 | 95,095,569 |
| British Columbia | 2022 | 101,187,977 |
| Ontario | 2022 | 271,033,538 |
| Quebec | 2022 | 164,883,518 |

All values should match the VBA output exactly.

---

## Step 6: Screenshots for Documentation

Screenshots included in this project’s documentation:

1. **Full canvas** — complete 10-tool workflow with connections
2. **Summarize output** — results panel from the Summarize tool (128-row summary)
3. **Filter configuration** — Filter tool with expression visible
4. **Run results** — workflow after run, all tools showing green checkmarks

---

## Troubleshooting

| Problem | Solution |
|---------|----------|
| Filter shows 0 rows | Check for leading/trailing spaces in province names. The Data Cleansing tool should handle this, but verify. |
| NAICS column name too long | Either rename it in the Select tool, or use the full name in expressions with square brackets. |
| Formula syntax error | Alteryx uses `[FieldName]` with square brackets, NOT quotes. Use `Contains()` not `CONTAINS()`. |
| VALUE not numeric | Make sure to create VALUE_NUM in the Formula tool and use that field (not VALUE) in the Summarize tool. |
| Cloud UI looks different | Tool names and categories may differ slightly from Desktop. Look for equivalent functionality — e.g., "Transform" instead of "Preparation". |

---

## Alteryx vs. VBA Comparison

| Aspect | VBA (Day 1) | Alteryx (Day 2) |
|--------|-------------|-----------------|
| Lines of code | ~200 lines | 0 (visual, 10 tools) |
| Filter logic | `InStr()` + `GoTo NextRow` | Drag Filter tool, type expression |
| Aggregation | Manual parallel arrays + linear search | Drag Summarize tool, select fields |
| Debugging | Step through code line by line | Click any tool to see its output |
| Maintainability | Must read code to understand logic | Visual canvas is self-documenting |
| Mac support | Partial (no Dictionary, RGB issues) | Cloud = browser-based, any OS |
