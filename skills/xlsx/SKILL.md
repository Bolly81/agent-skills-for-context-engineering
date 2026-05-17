---
name: xlsx
description: This skill should be used when the user asks to "read an Excel file", "parse xlsx data", "extract spreadsheet data", "write to Excel", "generate Excel reports", "process workbook sheets", or mentions openpyxl, xlrd, pandas Excel I/O, merged cells, named ranges, or structured tabular data extraction from .xlsx/.xls files.
---

# XLSX Processing for Agents

Excel workbooks are structured-but-irregular data containers. Unlike flat CSVs, an XLSX file can contain multiple sheets, merged cells, embedded formulas, named ranges, and mixed data types — all of which require deliberate handling before data reaches agent reasoning. The core challenge is bridging a rich, visual format designed for human readers into the minimal, high-signal token representation agents need.

## When to Activate

Activate this skill when:
- Reading, parsing, or extracting data from .xlsx or .xls files
- Generating or writing Excel workbooks programmatically
- Building ETL pipelines that source data from spreadsheets
- Debugging extraction errors caused by merged cells, date formats, or formula dependencies
- Designing agents that process user-uploaded spreadsheets
- Converting between Excel and structured formats (JSON, CSV, Parquet)
- Creating Excel reports or formatted output for human consumption

## Core Concepts

### Spreadsheets as Context Budget Problems

Large workbooks destroy context budgets. A 10,000-row sheet rendered as text overwhelms any context window. Treat XLSX reading as a *retrieval* problem: extract only what reasoning requires, never dump full sheets. The filesystem-context skill's offload-to-file pattern applies directly here — write parsed data to intermediate files, reference them by path, and stream only relevant slices into context.

### The Irregularity Problem

Excel files violate the assumption that tabular data is regular. Common irregularities:
- **Merged cells** span rows/columns but hold value only in the top-left cell
- **Header rows** may be at row 3, not row 1
- **Mixed types** in a column (numbers, strings, None, dates)
- **Hidden rows and columns** still appear in the parsed output
- **Multiple header levels** (grouped column headers across two rows)

Every extraction strategy must account for irregularity before treating data as structured.

### Formula vs Value Distinction

Formulas compute values at save-time but are stored as expressions. openpyxl in default mode reads cached (last-computed) values. If the source workbook was saved without recalculating, cached values may be stale. For write operations, set cell values directly rather than writing formula strings unless the downstream consumer is Excel itself.

## Detailed Topics

### Reading Strategies by File Size

**Small files (< 1000 rows per sheet):** Load fully into memory, convert to records, inject relevant subset into context.

**Medium files (1,000–50,000 rows):** Use `read_only=True` mode in openpyxl for streaming, or use pandas chunked reads. Extract column metadata first; then retrieve specific row ranges on demand.

**Large files (> 50,000 rows):** Never load fully into agent context. Write to Parquet/SQLite via pandas, then query with SQL or pandas filters. This converts the XLSX from a context problem to a retrieval problem.

```python
import pandas as pd

# Discover structure without loading data
xl = pd.ExcelFile("workbook.xlsx")
sheet_names = xl.sheet_names

# Sample first sheet without full load
sample = pd.read_excel("workbook.xlsx", sheet_name=0, nrows=5)
print(sample.dtypes)  # infer column types before committing

# Chunked processing
for chunk in pd.read_excel("workbook.xlsx", chunksize=1000):
    process(chunk)
```

### Sheet Navigation

Enumerate sheets before reading any data. Agent tasks often target one sheet by name, not position.

```python
import openpyxl

wb = openpyxl.load_workbook("workbook.xlsx", read_only=True, data_only=True)
print(wb.sheetnames)  # ['Summary', 'Raw Data', 'Config']

ws = wb['Raw Data']
print(f"Dimensions: {ws.dimensions}")  # 'A1:Z1043'
```

Pass `data_only=True` to read cached formula results rather than formula strings.

### Handling Merged Cells

openpyxl does not auto-unmerge. Merged cells return `None` for all cells except the top-left anchor. Unmerge before extraction or fill forward:

```python
from copy import copy

def unmerge_and_fill(ws):
    merged_ranges = list(ws.merged_cells.ranges)
    for merge_range in merged_ranges:
        anchor_value = ws.cell(merge_range.min_row, merge_range.min_col).value
        ws.unmerge_cells(str(merge_range))
        for row in ws.iter_rows(
            min_row=merge_range.min_row, max_row=merge_range.max_row,
            min_col=merge_range.min_col, max_col=merge_range.max_col
        ):
            for cell in row:
                if cell.value is None:
                    cell.value = anchor_value
```

Mutating the worksheet requires loading with `read_only=False`.

### Date and Type Handling

Excel stores dates as floats (days since 1900-01-01). openpyxl automatically converts these to Python `datetime` objects when cell number format indicates a date. Pandas infers datetime with `parse_dates=True`. Silent failures occur when:
- A column contains mixed strings and Excel-dates
- The file uses the 1904 date system (Mac-origin files)
- Timezone-aware datetimes are needed but the file has no timezone info

Always inspect dtype after loading: `df.dtypes` should show `datetime64[ns]`, not `object`, for date columns.

### Writing and Formatting Excel Output

Use openpyxl for fine-grained formatting; use pandas `ExcelWriter` for data-only output.

```python
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

wb = Workbook()
ws = wb.active
ws.title = "Report"

# Write header with formatting
headers = ["Name", "Revenue", "Date"]
for col_idx, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col_idx, value=header)
    cell.font = Font(bold=True)
    cell.fill = PatternFill(fill_type="solid", fgColor="4472C4")

# Auto-fit column widths (approximate)
for col in ws.columns:
    max_len = max(len(str(cell.value or "")) for cell in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 2, 50)

wb.save("output.xlsx")
```

For pandas-first workflows:

```python
with pd.ExcelWriter("output.xlsx", engine="openpyxl") as writer:
    df_summary.to_excel(writer, sheet_name="Summary", index=False)
    df_raw.to_excel(writer, sheet_name="Raw Data", index=False)
```

### Named Ranges and Structured Tables

Named ranges and Excel Tables (`ListObject`) are first-class constructs. Prefer them over raw cell ranges when reading structured data:

```python
# Read a named range
named_range = wb.defined_names.get("SalesData")
if named_range:
    for title, coord in named_range.destinations:
        ws = wb[title]
        data = ws[coord]

# Detect and read Excel Tables
from openpyxl.worksheet.table import Table
for table in ws.tables.values():
    print(table.displayName, table.ref)  # e.g., "SalesTable", "A1:D1043"
    df = pd.read_excel("workbook.xlsx", sheet_name=ws.title,
                       usecols=table.ref, header=0)
```

### Multi-Sheet Aggregation Pattern

Workbooks often use one-sheet-per-entity (one sheet per month, region, or product). Aggregate across sheets with a consistent schema:

```python
def read_all_sheets(path: str, schema_columns: list[str]) -> pd.DataFrame:
    xl = pd.ExcelFile(path)
    frames = []
    for sheet in xl.sheet_names:
        df = xl.parse(sheet, usecols=schema_columns)
        df["_sheet"] = sheet
        frames.append(df)
    return pd.concat(frames, ignore_index=True)
```

Validate schema consistency before concatenating — sheet schemas drift over time.

## Practical Guidance

### Extraction Decision Tree

1. Does the task need all rows or a filtered subset? → Use chunked read or SQL query on parsed Parquet.
2. Does the workbook have merged cells in the data region? → Unmerge before extraction.
3. Are formulas involved? → Load with `data_only=True`; validate cached values are fresh.
4. Is output destined for human Excel users? → Use openpyxl formatting; do not use CSV intermediary.
5. Is output destined for another pipeline stage? → Prefer Parquet or JSON Lines over XLSX for interchange.

### Library Selection

| Task | Library | Notes |
|------|---------|-------|
| Read large files | `openpyxl` (read_only) or `pandas` | pandas wraps openpyxl |
| Write formatted output | `openpyxl` | Full formatting control |
| Data analysis | `pandas` | Best dtype inference |
| Old .xls format | `xlrd` (v1.x only) | xlrd 2.x dropped .xlsx support |
| Chart creation | `openpyxl` or `xlsxwriter` | xlsxwriter write-only |

Never mix xlrd and openpyxl for the same file — xlrd reads .xls, openpyxl reads .xlsx.

## Examples

**Example 1: Extract a summary table from a multi-sheet workbook**

```python
import pandas as pd

def extract_sales_summary(path: str) -> dict:
    xl = pd.ExcelFile(path)
    summary_sheet = next(s for s in xl.sheet_names if "summary" in s.lower())
    df = xl.parse(summary_sheet, header=0)
    df = df.dropna(how="all").dropna(axis=1, how="all")
    return {
        "columns": list(df.columns),
        "row_count": len(df),
        "sample": df.head(3).to_dict(orient="records")
    }
```

**Example 2: Write a formatted report**

```python
def write_report(data: list[dict], output_path: str):
    df = pd.DataFrame(data)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Results", index=False)
        ws = writer.sheets["Results"]
        for cell in ws[1]:   # bold header row
            cell.font = __import__("openpyxl").styles.Font(bold=True)
```

## Guidelines

1. Load with `data_only=True` when reading formula-containing workbooks — formula strings are not useful in most agent contexts
2. Never inject more than 100–200 rows into agent context; offload remainder to filesystem
3. Inspect sheet names and dimensions before reading data — avoid loading sheets irrelevant to the task
4. Unmerge cells explicitly before treating a region as a rectangular table
5. Validate column dtypes after loading; do not assume string columns contain only strings
6. Use `usecols` parameter to limit column reads to only what the task requires
7. Prefer pandas for data extraction and openpyxl for output formatting — use both together via `ExcelWriter`
8. For .xls files (legacy Excel 97–2003), use xlrd 1.x; do not attempt openpyxl on .xls
9. When generating Excel output for end users, apply column width auto-fit and freeze the header row
10. Write intermediate data to Parquet or SQLite rather than accumulating in-memory DataFrames across sheets

## Gotchas

1. **Merged cells return None silently**: Reading a merged region returns the anchor cell value and `None` for all others. No error is raised. Always call `unmerge_and_fill` or check `ws.merged_cells` before treating a region as dense.

2. **`data_only=True` returns None for uncached formulas**: If a formula cell has never been evaluated and saved by Excel, its cached value is `None`. openpyxl cannot compute formulas. Validate that cells expected to have values are not `None` before trusting the read.

3. **xlrd 2.x broke .xls support**: xlrd 2.0 removed .xlsx support intentionally to separate concerns. Code that previously worked with xlrd on .xlsx will silently fall back to failing or using the wrong engine. Explicitly pin `xlrd==1.2.0` for .xls files and use openpyxl for .xlsx.

4. **Hidden rows and columns appear in iteration**: `ws.iter_rows()` and `ws.values` include hidden rows. Filter with `row_dimension.hidden` if the file uses row hiding for grouping or filtering.

5. **Date system mismatch (1900 vs 1904)**: Excel for Mac historically used a 1904 epoch. Files created on Mac and read on Windows (or vice versa) can have dates shifted by 4 years and 1 day. Check `wb.epoch` in openpyxl (`CALENDAR_WINDOWS_1900` vs `CALENDAR_MAC_1904`).

6. **Large file memory explosion with `read_only=False`**: The default openpyxl load mode caches the entire workbook DOM in memory. A 50MB xlsx file may consume 500MB+ RAM. Always use `read_only=True` for files over a few thousand rows unless mutation is required.

7. **Column header deduplication by pandas**: When two Excel columns share the same header text, pandas auto-renames them `Name`, `Name.1`, `Name.2`. Code that hard-codes column names will break silently if the file has duplicate headers. Check `df.columns.duplicated()` after loading.

8. **Empty rows between header and data**: Many Excel templates place a blank row between the header and data rows for visual spacing. `header=0` will produce a row of NaN values as the first data row. Use `skiprows` or `header=N` to target the actual header row.

9. **Password-protected files raise opaque errors**: openpyxl raises `InvalidFileException` or a zipfile error on encrypted workbooks — not an authentication error. Check for encryption with `msoffcrypto-tool` before attempting a read.

10. **Formula interdependency on write**: Writing a formula that references another cell does not guarantee correct evaluation in the output file if the referenced cell value changes later. For programmatically generated reports, prefer writing computed values directly rather than Excel formulas unless the file is intended for interactive use.

## Integration

This skill connects to:
- filesystem-context — offloading large parsed datasets to disk before injecting summaries into agent context
- tool-design — wrapping xlsx extraction in well-described tools so agents invoke the right extraction mode
- context-compression — summarizing wide/long tabular data before adding to context
- project-development — integrating xlsx processing into batch pipelines and ETL workflows
- evaluation — validating data extraction correctness against expected schemas

## References

Internal references:
- [XLSX Library Reference](./references/library-reference.md) — Read when: selecting a library, debugging engine-specific behavior, or migrating between xlsx libraries

External resources:
- openpyxl documentation — Read when: implementing cell-level formatting, navigating named ranges, or working with charts
- pandas ExcelFile API — Read when: optimizing read performance for large files or multi-sheet aggregation
- xlsxwriter documentation — Read when: generating Excel files with complex charts or conditional formatting without needing read capability
- msoffcrypto-tool — Read when: handling password-protected or encrypted Excel files

---

## Skill Metadata

**Created**: 2026-05-17
**Last Updated**: 2026-05-17
**Author**: Agent Skills for Context Engineering Contributors
**Version**: 1.0.0
