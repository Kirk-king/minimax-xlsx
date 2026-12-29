# Data Reading & Analysis Guide

> Reference for the READ path. Use `xlsx_reader.py` for structure discovery and data quality auditing,
> then pandas for custom analysis. **Never modify the source file.**

---

## When to Use This Path

The user asks to read, analyze, view, summarize, extract, or answer questions about an Excel/CSV file's contents,
without requiring file modification. If modification is needed, hand off to `edit.md`.

---

## Workflow

### Step 1 — Lightweight preflight

For `.xlsx` and `.xlsm`, inspect the ZIP/package structure before loading cell data:

```bash
python3 SKILL_DIR/scripts/xlsx_reader.py input.xlsx --metadata --json
```

The preflight is metadata-only: it reads `xl/workbook.xml`, workbook relationships, and the ZIP central directory. It reports sheet names, compressed/uncompressed size, largest worksheet XML, embedded objects, external links, pivots, and connections.

Treat the workbook as high risk if any threshold is met:

- compressed file size ≥ 50 MiB
- total uncompressed OOXML size ≥ 200 MiB
- any worksheet XML ≥ 20 MiB
- embedded objects, external links, pivots, or connections are present

For high-risk workbooks, choose a specific sheet and then constrain the range or columns. Do not recursively inspect embedded workbooks. A full load requires the explicit `--allow-full-load` flag and must run in a monitored subprocess with a timeout and process-tree cleanup.

### Step 2 — Structure discovery and targeted loading

After preflight, use the narrowest read that answers the question:

```bash
python3 SKILL_DIR/scripts/xlsx_reader.py input.xlsx                 # full report, normal-risk only
python3 SKILL_DIR/scripts/xlsx_reader.py input.xlsx --sheet Sales   # single sheet
python3 SKILL_DIR/scripts/xlsx_reader.py input.xlsx --quality       # quality audit only
python3 SKILL_DIR/scripts/xlsx_reader.py input.xlsx --json          # machine-readable
```

Supported formats: `.xlsx`, `.xlsm`, `.csv`, `.tsv`. The script tries multiple encodings for CSV (utf-8-sig, gbk, utf-8, latin-1).

### Step 3 — Custom analysis with pandas

Load data and perform the analysis the user requests:

```python
import pandas as pd
df = pd.read_excel(
    "input.xlsx",
    sheet_name="Sales",
    usecols=["Date", "Revenue"],
)  # targeted sheet and columns
# For CSV: pd.read_csv("input.csv")
```

Use `sheet_name=None` only after preflight confirms a normal-risk workbook and the task genuinely needs every sheet. For metadata questions such as sheet names, relationships, or package complexity, stay on the OOXML preflight path and do not invoke pandas.

Markdown is an output representation, not a shortcut around workbook parsing. For AI reading, first extract the relevant sheet/range and then convert that bounded table to Markdown or CSV. Whole-workbook converters that load every sheet can still consume one CPU core and substantial memory, and their output may exceed the useful model context.

**Header handling** (when the default `header=0` doesn't work):

| Situation | Code |
|-----------|------|
| Header on row 3 | `pd.read_excel(path, header=2)` |
| Multi-level merged header | `pd.read_excel(path, header=[0, 1])` |
| No header | `pd.read_excel(path, header=None)` |

**Analysis quick reference:**

| Scenario | Pattern |
|----------|---------|
| Descriptive stats | `df.describe()` or `df['Col'].agg(['sum', 'mean', 'min', 'max'])` |
| Group aggregation | `df.groupby('Region')['Revenue'].agg(Total='sum', Avg='mean')` |
| Top N | `df.groupby('Region')['Revenue'].sum().sort_values(ascending=False).head(5)` |
| Pivot table | `df.pivot_table(values='Revenue', index='Region', columns='Quarter', aggfunc='sum', margins=True)` |
| Time series | `df.set_index(pd.to_datetime(df['Date'])).resample('ME')['Revenue'].sum()` |
| Cross-sheet merge | `pd.merge(sales, customers, on='CustomerID', how='left', validate='m:1')` |
| Stack sheets | `pd.concat([df.assign(Source=name) for name, df in sheets.items()], ignore_index=True)` |
| Large files (>50MB) | `pd.read_excel(path, usecols=['Date', 'Revenue'])` or `pd.read_csv(path, chunksize=10000)` |

### Step 4 — Output

If the user specifies an output file path, write results to it (highest priority).
For an inline chat explanation, the following organization may be used when useful:

```
## Analysis Report: {filename}
### File Overview     — format, sheets, row counts
### Data Quality      — nulls, duplicates, mixed types (or "no issues")
### Key Findings      — direct answer to the user's question
### Additional Notes  — formula NaN, encoding issues, caveats
```

For Excel deliverables, follow `format.md`. Use D5 headers and D6 records for the detail body, with gray exterior, white margins, top navigation and nearby right-side explanations. Default to zero legacy notes. Put units in headers and preserve business
remarks as a normal filterable field. Use a brief input message on the relevant header only when the full definition fits. Write complex definitions or text that may be clipped in editable cells in the gray area beside their table. Leave ordinary fields and all record cells free of pop-ups. Confirm each definition against the data and formulas. Keep source and period by the relevant block. Include layer, layout ranges, field types, `header_prompts`, `side_definitions`, `required_definitions` and `required_prompts` in the
spec before writing (omit `notes` or use `{}` by default). Run `xlsx_add_prompts.py` on the unpacked draft and use
`style_audit.py --spec ... --strict-delivery --json` after packaging.

**Numeric display**: general numbers `1,234,567.89`; percentages `12.35%`; explicitly
integer counts `1,234`; years/ordinals without grouping; dates and identifiers in
their own formats. Quantity defaults to two decimals unless the business field is
explicitly integer. Preserve stored precision and distinguish missing from zero.

---

## Common Pitfalls

| Pitfall | Cause | Fix |
|---------|-------|-----|
| Formula cells read as NaN | `<v>` cache empty in freshly generated files | Inform user; suggest opening in Excel and re-saving; or use `libreoffice_recalc.py` |
| CSV encoding errors | Chinese Windows exports use GBK | `xlsx_reader.py` auto-tries multiple encodings; manually specify if all fail |
| Mixed types in column | Column has both numbers and text (e.g., "N/A") | `pd.to_numeric(df['Col'], errors='coerce')` — report unconvertible rows |
| Year shows as 2,024 | Thousands separator format applied to year | `df['Year'].astype(int).astype(str)` |
| Multi-level headers | Two-row header merged | `pd.read_excel(path, header=[0, 1])`, then flatten with `' - '.join()` |
| Row number mismatch | pandas 0-indexed vs Excel 1-indexed | `excel_row = pandas_index + 2` (+1 for 1-index, +1 for header) |

**Critical**: Never open with `data_only=True` then `save()` — this permanently destroys all formulas.

---

## Prohibitions

- Never modify the source file (no `save()`, no XML edits)
- Never report formula NaN as "data is zero" — explain it's a formula cache issue
- Never report pandas indices as Excel row numbers
- Never make speculative conclusions unsupported by the data
