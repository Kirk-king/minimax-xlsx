# Build New xlsx from Scratch

Create new, production-quality xlsx files using the XML approach. NEVER use openpyxl
for writing. NEVER hardcode Python-computed values — every derived number must be a
live Excel formula.

---

## When to Use This Path

Use this document when the user wants:
- A brand-new Excel file that does not yet exist
- A generated report, financial model, or data table
- Any "create / build / generate / make" request

If the user provides an existing file to modify, switch to `edit.md` instead.

---

## The Non-Negotiable Rules

Before touching any file, internalize these rules:

1. **Formula-First**: Every calculated value (`SUM`, growth rate, ratio, subtotal, etc.)
   MUST be written as `<f>SUM(B2:B9)</f>`, not as a hardcoded `<v>5000</v>`. Hardcoded
   numbers go stale when source data changes. Only raw inputs and assumption parameters
   may be hardcoded values.

2. **XML creation path**: Build the package by editing its XML parts. Python may
   generate/edit XML with XML libraries and run the bundled helpers. Use
   `xlsx_pack.py` for final packaging. Do not replace this path with an openpyxl
   workbook save unless the user's task or applicable project rules select a
   library-based workflow.

3. **Style and output contract**: Apply `format.md` section 1.5. Center ordinary field headers, left-align table names and business groups, and choose page alignment by layer and visible body width.
   Every effective cell is vertically centered. Detail
   body cells have four pale borders, white or no fill and no stripes. Use field-specific numeric formats and
   default to zero legacy notes. Put units in headers and business remarks in a normal
   field. Choose a short header message or editable side text for each ambiguous field per `format.md` section 4.1. Keep cells unmerged.
   Blue marks adjustable model assumptions, dark gray identifies raw source values, black marks calculations, and green marks direct references.

4. **Validate before delivery**: Run `xlsx_fit_widths.py` on the packed draft. Check its output with `ooxml_check.py`,
   `style_audit.py --spec ... --strict-delivery --json` using the matching output spec, and `formula_check.py`. Resolve errors
   and required review items before handing the file to the user.
   `formula_check.py` does not catch worksheet child-order/package errors that
   make Excel show a repair prompt.

5. **Default font family for new workbooks**: Unless the user explicitly requests
   another font, all fonts defined in a newly created workbook MUST use `楷体`.
   If you append new `<font>` entries during CREATE, keep the same default font family.

6. **Chinese text encoding**: Do not pipe Python scripts containing Chinese
   literals through PowerShell/stdin. Use a UTF-8 source file, command-line
   arguments for paths, or Unicode escapes/code points for Chinese labels. A
   workbook that shows `??` in sheet names, labels, or `<font><name>` failed
   generation and must not be delivered.

---

## Complete Creation Workflow

### Step 1 — Plan Before Writing

Define the full structure on paper before touching any XML:

- Plan layers, matching tab and in-sheet colors, directory threshold, opening tab and names using `format.md` section 1.1. Write `layer` for each sheet in the spec. Declare all field headers, report totals in `key_total_ranges` and editable data in `input_ranges`. For 参数 and 填报 declare an empty array only when read-only.
- Plan the D5 body, two gray columns A:B, white column C, white row 4, two white columns on the right, ten white rows below, frozen links from D3, right-side notes, block spacing and print area. D5 holds detail headers and D6 begins data. Follow `format.md` sections 1.2–1.5 for heights and borders.
- Give each in-sheet title one subject. Split independent subjects into separate cells and use field headers for metrics. Place data status, period and source in the gray area beside the block. Never append them to a title with separators, spaces or line breaks. Keep the tab naming convention in `format.md` section 1.1.
- Plan column widths per `format.md` sections 1.6 and 4. Use `width_roles` for unit prices or large amounts, `width_groups` for comparable columns such as monthly amounts, and `width_padding` for a per-sheet reserve of 2 or 3 characters. Keep percentage columns and exceptional amounts outside ordinary amount groups.

- **String inventory**: collect all text labels you will need in sharedStrings
- **Style choices**: each field's business type and format (number, percent,
  explicit integer, year/index, date/datetime, text/identifier)
- **Cross-sheet links**: which sheets pull data from other sheets
- **Field definitions**. Review each block independently. Omit messages for clear labels. List the header addresses that need definitions in `required_definitions`. Assign each to exactly one of `header_prompts` or `side_definitions`. Reserve `required_prompts` for mandatory short messages. Write complex definitions or any text at risk of clipping in editable gray cells beside the block. Declare `side_ranges` and side titles as in `format.md` section 4.1. Preserve denominators, exceptions, units and parameter effects. Avoid duplicate pop-ups, corner markers and links. Keep data, formulas, totals and inputs free of messages. Preserve validation criteria, drop-downs and error alerts.

Write the temporary UTF-8 generation spec described in `format.md`, covering every
sheet and every detail column. This spec drives output checks; omit `notes` or
use `{}` unless the user requested legacy notes. Put units in headers, e.g.
`金额（元）`, and preserve source business remarks in a filterable remarks field.
Keep the detail body to its table; do not add titles, source/explanation rows,
decorative blanks, or unsolicited summaries.

This planning step prevents the costly cycle of adding strings to sharedStrings
mid-way and recomputing all indices.

---

### Step 2 — Copy Minimal Template

```bash
cp -r SKILL_DIR/templates/minimal_xlsx/ /tmp/xlsx_work/
```

The template gives you a complete, valid 7-file xlsx skeleton:

```
/tmp/xlsx_work/
├── [Content_Types].xml        ← MIME type registry
├── _rels/
│   └── .rels                  ← root relationship (points to workbook.xml)
└── xl/
    ├── workbook.xml            ← sheet list and calc settings
    ├── styles.xml              ← 23 pre-built style slots (0–22)
    ├── sharedStrings.xml       ← text string table (starts empty)
    ├── _rels/
    │   └── workbook.xml.rels  ← maps rId → file paths
    └── worksheets/
        └── sheet1.xml          ← one empty sheet
```

After copying, rename sheets and add content. Do not create files from scratch —
always start from the template.

The bundled template for this skill uses `楷体` as the default workbook font.
When extending the template, keep new `<font>` entries aligned with that default
unless the user explicitly asks for a different font system.

---

### Step 3 — Configure Sheet Structure

#### Single-Sheet Workbook

The template includes a header-only sheet named "Sheet1". Change its `name` attribute
in `xl/workbook.xml`:

```xml
<sheets>
  <sheet name="Revenue Model" sheetId="1" r:id="rId1"/>
</sheets>
```

Update the quoted name and actual bounds of `_xlnm.Print_Area` in the same file. Replace the sample fields and adjust `sheet1.xml` for the real table, tab color and view.

#### Multi-Sheet Workbook

Four files must be kept in sync. Work through them in this order:

**IMPORTANT — rId collision rule**: In the template's `workbook.xml.rels`, the IDs
`rId1`, `rId2`, and `rId3` are already taken:
- `rId1` → `worksheets/sheet1.xml`
- `rId2` → `styles.xml`
- `rId3` → `sharedStrings.xml`

New worksheet entries MUST start at `rId4` and count upward.

**File 1 of 4 — `xl/workbook.xml`** (sheet list):

```xml
<sheets>
  <sheet name="主表 - 经营汇总" sheetId="1" r:id="rId1"/>
  <sheet name="参数 - 计费标准" sheetId="2" r:id="rId4"/>
  <sheet name="测算 - 费用计算" sheetId="3" r:id="rId5"/>
</sheets>
```

Special characters in sheet names:
- `&` → `&amp;` in XML: `<sheet name="P&amp;L" .../>`
- Max 31 characters
- Forbidden: `/ \ ? * [ ] :`
- Sheet names with spaces need single quotes in formula references: `'Q1 Data'!B5`

**File 2 of 4 — `xl/_rels/workbook.xml.rels`** (ID → file mapping):

```xml
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
    Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
    Target="styles.xml"/>
  <Relationship Id="rId3"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
    Target="sharedStrings.xml"/>
  <Relationship Id="rId4"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
    Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId5"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
    Target="worksheets/sheet3.xml"/>
</Relationships>
```

**File 3 of 4 — `[Content_Types].xml`** (MIME type declarations):

```xml
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml"  ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>
```

**File 4 of 4 — Create new worksheet XML files**

Copy the bundled `sheet1.xml` for each new sheet. Replace its example headers, row contents, tab color, column extents, filter, margins and frozen panes to match the planned body. Update the per-sheet print name in `workbook.xml` (zero-based `localSheetId` and quoted name), active tab and all references. Clear `tabSelected` on other sheets. Never ship sample labels or unused template ranges.

**Sync checklist** — every time you add a sheet, verify all four are consistent:

| Check | What to verify |
|-------|---------------|
| `workbook.xml` | New `<sheet name="..." sheetId="N" r:id="rIdX"/>` exists |
| `workbook.xml.rels` | New `<Relationship Id="rIdX" ... Target="worksheets/sheetN.xml"/>` exists |
| `[Content_Types].xml` | New `<Override PartName="/xl/worksheets/sheetN.xml" .../>` exists |
| Filesystem | `xl/worksheets/sheetN.xml` file actually exists |

---

### Step 4 — Populate sharedStrings

Prefer `xl/sharedStrings.xml` for repeated text values such as headers and labels;
cells reference them by 0-based index. Valid `inlineStr` cells are also supported,
including identifier fields. Keep business remarks in filterable fields. Use a short header message or editable cells in the gray area beside the block. Keep explanatory rows outside the data.

**Recommended workflow**: collect ALL text you need first, write the complete table once,
then fill in indices while writing worksheet XML. This avoids re-counting indices mid-way.

```xml
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
     count="10" uniqueCount="10">
  <si><t>Item</t></si>                  <!-- index 0 -->
  <si><t>FY2023A</t></si>               <!-- index 1 -->
  <si><t>FY2024E</t></si>               <!-- index 2 -->
  <si><t>FY2025E</t></si>               <!-- index 3 -->
  <si><t>YoY Growth</t></si>            <!-- index 4 -->
  <si><t>Revenue</t></si>               <!-- index 5 -->
  <si><t>Cost of Goods Sold</t></si>    <!-- index 6 -->
  <si><t>Gross Profit</t></si>          <!-- index 7 -->
  <si><t>EBITDA</t></si>                <!-- index 8 -->
  <si><t>Net Income</t></si>            <!-- index 9 -->
</sst>
```

**Attribute rules**:
- `uniqueCount` = number of `<si>` elements (unique strings in the table)
- `count` = total number of cell references to strings across the entire workbook
  (if "Revenue" appears in 3 sheets, count is `uniqueCount + 2`)
- For new files where each string appears once, `count == uniqueCount`
- Both attributes MUST be accurate — wrong values trigger warnings in some Excel versions

**Special character escaping**:

```xml
<si><t>R&amp;D Expenses</t></si>          <!-- & must be &amp; -->
<si><t>Revenue &lt; Target</t></si>        <!-- < must be &lt; -->
<si><t xml:space="preserve">  label  </t></si>  <!-- preserve leading/trailing spaces -->
```

**Helper script**: use `shared_strings_builder.py` to generate the complete
`sharedStrings.xml` from a plain list of strings:

```bash
python3 SKILL_DIR/scripts/shared_strings_builder.py \
  "Item" "FY2024" "FY2025" "Revenue" "Gross Profit" \
  > /tmp/xlsx_work/xl/sharedStrings.xml
```

Or interactively from a file listing one string per line:

```bash
python3 SKILL_DIR/scripts/shared_strings_builder.py --file strings.txt \
  > /tmp/xlsx_work/xl/sharedStrings.xml
```

---

### Step 5 — Write Worksheet Data

Edit each `xl/worksheets/sheetN.xml`. Replace the example header and write the actual data and white frame in `<sheetData>`.

**Worksheet child-order rule**: SpreadsheetML worksheet children must be in
schema order. Common order for generated sheets:

```xml
<dimension .../>
<sheetViews>...</sheetViews>
<sheetFormatPr .../>
<cols>...</cols>              <!-- optional; before sheetData -->
<sheetData>...</sheetData>
<autoFilter ref="D5:K104"/>   <!-- optional; after sheetData -->
<dataValidations>...</dataValidations> <!-- input messages and existing validation rules -->
<hyperlinks>...</hyperlinks> <!-- optional; after dataValidations -->
<pageMargins .../>
<legacyDrawing r:id="..."/>  <!-- if notes exist; helper maintains this -->
```

Never place `<autoFilter>` before `<sheetData>`. The XML is well-formed, but
Excel will repair the workbook.

**Gridline rule**: every worksheet's `<sheetView>` carries `showGridLines="0"`
(the Excel/WPS 视图 → 网格线 checkbox is cleared). The bundled template already
has it; keep it on every copied or newly written worksheet. After the sheet set
is complete, run `xlsx_hide_gridlines.py <unpacked_dir>` before packing —
`ooxml_check.py` and `xlsx_pack.py` reject a workbook that leaves gridlines
visible. Gridlines stay visible only on an explicit user request
(`--allow-gridlines`).

Do not create `<mergeCells>`. Declare the role, range and alignment of each heading in `titles`.
Use 13/37 for centered/left directory pages and 20/38 for green result pages. Blue, gold and gray page styles are 48–50. Use 39–41 for table, group and side headings. Grouped fields use 42 for the directory and 43/51/52/53 by layer. Style every cell of page and grouped field spans to keep a continuous thin bottom rule. Only the first cell contains text.

#### Cell XML Anatomy

```
<c r="B5" t="s" s="44">
      ↑     ↑    ↑
   address  type  style index (from cellXfs in styles.xml)

  <v>3</v>
     ↑
  value (for t="s": sharedStrings index; for numbers: the number itself)
```

#### Data Type Reference

| Data | `t` attr | XML Example | Notes |
|------|---------|-------------|-------|
| Shared string (text) | `s` | `<c r="A1" t="s" s="44"><v>0</v></c>` | `<v>` = sharedStrings index |
| Number | omit | `<c r="B2" s="5"><v>1000000</v></c>` | default type, `t` omitted |
| Percentage (as decimal) | omit | `<c r="C2" s="8"><v>0.125</v></c>` | 12.50% stored as 0.125 |
| Identifier | `inlineStr` | `<c r="A2" s="16" t="inlineStr"><is><t>000123</t></is></c>` | Store as text before numeric precision can be lost |
| Boolean | `b` | `<c r="D1" t="b"><v>1</v></c>` | 1=TRUE, 0=FALSE |
| Formula | omit | `<c r="B4" s="2"><f>SUM(B2:B3)</f><v></v></c>` | `<v>` left empty |
| Cross-sheet text formula | `str` | `<c r="C2" s="3" t="str"><f>Assumptions!A2</f><v></v></c>` | green General; numeric references need a green typed style |

#### Body, borders and navigation

Use the working skeleton at `templates/minimal_xlsx/xl/worksheets/sheet1.xml`. Move all ten bottom rows below the last record and update their row and cell addresses. With D:F as the detail table, keep A:B gray, C white, G:H white and I onward gray. Example record in row 6:

```xml
<row r="6">
  <c r="C6" s="24"/>
  <c r="D6" s="26" t="inlineStr"><is><t>00001</t></is></c>
  <c r="E6" s="26" t="inlineStr"><is><t>仓储</t></is></c>
  <c r="F6" s="27"><v>125</v></c>
  <c r="G6" s="24"/><c r="H6" s="24"/>
</row>
```

Leave `ht` and `customHeight` off ordinary records. Keep styled empty cells. Place real navigation labels in row 3 using style 25 and link them via `hyperlinks` after the filter. Extend `autoFilter` and the print area with the data. Keep row 4 and the ten rows below the body white from C through H. Exclude all margins from filters, table ranges and print areas.

### Step 6 — Apply Styles

Choose styles by `layer` before writing any worksheet. The supplied sheet is a gray source example. When copying it, change the tab and every header, even on filterable detail sheets. Use the 73 slots in `format.md` section 3.1.

| Layer | Field style | Total styles in label, amount, integer, percent order |
|---|---|---|
| 目录 | 18 | omit |
| 主表、分表 | 44 | 54–57 |
| 填报、参数 | 45 | 58–61 |
| 测算、校验 | 46 | 62–65 |
| 附表、口径 | 47 | 66–69 |

Use 23–25 for the exterior, margin and links, 26–32 for raw data, 33–34 for calculations, 35–36 for direct references and 70–72 for editable amount, integer and percent inputs. Clone the appropriate bordered style for other field types.

The following reference snippets illustrate cell syntax in isolation. Translate coordinates to the actual body and use bordered variants in data rectangles.

### Step 7 — Formula Cookbook

#### XML Formula Syntax Reminder

Formulas in XML have **no leading `=`**:

```xml
<!-- Excel UI: =SUM(B2:B9)   →   XML: -->
<c r="B10" s="6"><f>SUM(B2:B9)</f><v></v></c>
```

#### Basic Aggregations

```xml
<c r="B10" s="6"><f>SUM(B2:B9)</f><v></v></c>
<c r="B11" s="6"><f>AVERAGE(B2:B9)</f><v></v></c>
<c r="B12" s="10"><f>COUNT(B2:B9)</f><v></v></c>
<c r="B13" s="10"><f>COUNTA(A2:A100)</f><v></v></c>
<c r="B14" s="6"><f>MAX(B2:B9)</f><v></v></c>
<c r="B15" s="6"><f>MIN(B2:B9)</f><v></v></c>
```

#### Financial Calculations

```xml
<!-- YoY growth rate: current / prior - 1 -->
<c r="E5" s="8"><f>D5/C5-1</f><v></v></c>

<!-- Gross profit: revenue × gross margin -->
<c r="B6" s="6"><f>B4*B3</f><v></v></c>

<!-- EBITDA margin: EBITDA / Revenue -->
<c r="B9" s="8"><f>B8/B4</f><v></v></c>

<!-- Suppress #DIV/0! when denominator may be zero -->
<c r="E5" s="8"><f>IF(C5=0,0,D5/C5-1)</f><v></v></c>

<!-- NPV and IRR (cash flows in B2:B7, discount rate in B1) -->
<c r="C1" s="6"><f>NPV(B1,B3:B7)+B2</f><v></v></c>
<c r="C2" s="8"><f>IRR(B2:B7)</f><v></v></c>
```

#### Cross-Sheet References

```xml
<!-- No spaces in name: no quotes needed -->
<c r="B3" s="35"><f>Assumptions!B5</f><v></v></c>

<!-- Space in sheet name: single quotes required -->
<c r="B3" s="35"><f>'Q1 Data'!B5</f><v></v></c>

<!-- Ampersand in sheet name (XML-escaped in workbook.xml, but in formula: literal &) -->
<c r="B3" s="35"><f>'R&amp;D'!B5</f><v></v></c>

<!-- Cross-sheet range: SUM of a range in another sheet -->
<c r="B10" s="6"><f>SUM(Data!C2:C1000)</f><v></v></c>

<!-- 3D reference: sum same cell across multiple sheets -->
<c r="B5" s="6"><f>SUM(Jan:Dec!B5)</f><v></v></c>
```

These examples assume general numeric outputs and use style 35 for direct references.
Use a green style with the field's correct number format for each cross-sheet
formula; General style 3 alone is insufficient for numeric data.

#### Shared Formulas (Same Pattern Repeated Down a Column)

When many consecutive cells share the same formula structure with only the row number
changing, use shared formulas to keep the XML compact:

```xml
<!-- D2: defines the shared group (si="0", ref="D2:D11") -->
<c r="D2" s="8"><f t="shared" ref="D2:D11" si="0">C2/B2-1</f><v></v></c>

<!-- D3 through D11: reference the same group, no formula text needed -->
<c r="D3" s="8"><f t="shared" si="0"/><v></v></c>
<c r="D4" s="8"><f t="shared" si="0"/><v></v></c>
<c r="D5" s="8"><f t="shared" si="0"/><v></v></c>
<c r="D6" s="8"><f t="shared" si="0"/><v></v></c>
<c r="D7" s="8"><f t="shared" si="0"/><v></v></c>
<c r="D8" s="8"><f t="shared" si="0"/><v></v></c>
<c r="D9" s="8"><f t="shared" si="0"/><v></v></c>
<c r="D10" s="8"><f t="shared" si="0"/><v></v></c>
<c r="D11" s="8"><f t="shared" si="0"/><v></v></c>
```

Excel adjusts relative references automatically (D3 computes `C3/B3-1`, etc.).
If you have multiple shared formula groups, assign sequential `si` values (0, 1, 2, …).

#### Absolute References

```xml
<!-- $B$2 locks to that cell when the formula is copied -->
<c r="C5" s="8"><f>B5/$B$2</f><v></v></c>
```

The `$` character needs no XML escaping — write it literally.

#### Lookup Formulas

```xml
<!-- VLOOKUP: exact match (last arg 0) -->
<c r="C5" s="6"><f>VLOOKUP(A5,Assumptions!A:C,2,0)</f><v></v></c>

<!-- INDEX/MATCH: more flexible -->
<c r="C5" s="6"><f>INDEX(B:B,MATCH(A5,A:A,0))</f><v></v></c>

<!-- XLOOKUP (Excel 2019+) -->
<c r="C5" s="6"><f>XLOOKUP(A5,A:A,B:B)</f><v></v></c>
```

---

### Step 8 — Pack and Validate

**Short header messages**

Write the side title and every body line from `side_definitions` into separate editable text cells. For short prompts, put only the definition in `header_prompts`. Start with the explanation itself. Omit `promptTitle`, repeated field labels, leading or trailing whitespace and blank lines. Use one short sentence where possible.

After writing the headers and input restrictions, run the helper on the unpacked draft. It writes short messages only. Use a single address for each field within `header_ranges` or the first row of `table_range`. Preserve unrelated messages, filters and validation rules. Inspect conflicts before changing a shared validation range.

```bash
python3 SKILL_DIR/scripts/xlsx_add_prompts.py /tmp/xlsx_work/ --spec /tmp/work/output-spec.json
```

**Optional legacy notes**

Skip this step when the spec omits `notes` or all note mappings are empty. Avoid empty comments/VML parts. Write explicitly requested legacy notes after cells exist and before packing.

```bash
python3 SKILL_DIR/scripts/xlsx_add_notes.py /tmp/xlsx_work/ --spec /tmp/work/output-spec.json
```

Write a shared explanation once per table. Routine numeric formats, simple
sums/averages/arithmetic, operation steps, and validation results need no notes.
Place necessary context beside the corresponding block on the right. Per-record cell notes
require an explicit request; preserve normal business remarks as a field.
Do not automatically remove existing notes. Conflicting note text requires
inspection, not silent overwrite.

**Pack**:

```bash
python3 SKILL_DIR/scripts/xlsx_hide_gridlines.py /tmp/xlsx_work/
python3 SKILL_DIR/scripts/xlsx_pack.py /tmp/xlsx_work/ /tmp/work/draft.xlsx
```

`xlsx_pack.py` will:
1. Check that `[Content_Types].xml` exists at the root
2. Parse every `.xml` and `.rels` file for well-formedness — abort if any fail
3. Reject any worksheet whose `<sheetView>` does not set `showGridLines="0"`
   (`--allow-gridlines` skips this only on an explicit user request)
4. Create the ZIP archive with correct compression

**Fit widths and validate**

Use new temporary output paths for both the workbook and the spec. Omit both output options for a read-only check. The default engine uses desktop Excel on supported Windows installations to recalculate and check numeric displays, then verifies the repacked output. Record any static-only fallback. Width changes can move a page title past the 1,200-pixel threshold, so use the matching output spec for final validation.

```bash
python3 SKILL_DIR/scripts/xlsx_fit_widths.py /tmp/work/draft.xlsx --spec /tmp/work/output-spec.json --output /tmp/work/fitted.xlsx --out-spec /tmp/work/fitted.json --json
python3 SKILL_DIR/scripts/ooxml_check.py /tmp/work/fitted.xlsx --strict-fonts
python3 SKILL_DIR/scripts/style_audit.py /tmp/work/fitted.xlsx --spec /tmp/work/fitted.json --strict-delivery --json
python3 SKILL_DIR/scripts/formula_check.py /tmp/work/fitted.xlsx
```

`ooxml_check.py` will:
1. Verify all XML parts are well-formed
2. Verify worksheet child order for common generated elements
3. Verify workbook sheet relationships point to existing worksheet files
4. Verify `[Content_Types].xml` has required overrides
5. Verify every worksheet hides gridlines (`showGridLines="0"`)
6. Verify all font names are `楷体` and not `?` / `??`
7. Flag obvious `??` mojibake in sheet names, shared strings, inline strings,
   and worksheet text attributes

`formula_check.py` will:
1. Scan every cell for `<c t="e">` entries (cached error values) — all 7 error types
2. Extract sheet name references from every `<f>` formula
3. Verify each referenced sheet exists in `workbook.xml`

Resolve every reported error and review item before delivery. A zero exit covers
only the checks actually performed. Recalculate formulas when evaluated results
are needed and inspect actual Excel output when available; see `validate.md`.

---

## Pre-Delivery Checklist

Run through this list before handing the file to the user:

- [ ] `ooxml_check.py` reports 0 errors
- [ ] Every worksheet hides gridlines (`showGridLines="0"`; 视图 → 网格线 off)
- [ ] `formula_check.py` reports 0 errors
- [ ] Check negative values, recalculated amounts, bold totals and filter buttons. Investigate any remaining numeric `####` by sheet and cell. Disclose if only a static estimate was possible.
- [ ] `style_audit.py --spec ... --strict-delivery --json` reports no unresolved errors/review items;
  read its coverage, including `number_formats_scope`
- [ ] Detail headers start at D5 and records at D6. Verify all layout checks in `format.md` section 5, including every data block, its spacing, navigation and right-side explanations
- [ ] Verify `titles_inspected` against the actual headings, check title placement per `format.md` section 1.5 and center ordinary field headers. All effective cells
  are vertically centered; units are in headers and source remarks remain fields
- [ ] Compare `prompt_sheets`, `prompts_expected` and `prompts_verified` to the sheet and short definition inventory. Compare `side_definitions_expected` and `side_definitions_verified` to the number of fields with side definitions. Check completeness and line fit. Test header selection in Excel, including repeated blocks. Move to records, formula results, totals and editable inputs. Confirm the definition closes without another message. Verify filters, drop-down lists, input limits and invalid-entry alerts. If Excel is unavailable, describe which checks were static.
- [ ] Default output has no legacy notes. Any requested notes match the
  spec. Review duplicate explanations or data-column-wide notes without automatic
  deletion. Empty note specs create no comments/VML parts
- [ ] All `<font><name val="...">` values in `styles.xml` are `楷体`
- [ ] No sheet names, headers, labels, or summary text display as `?` or `??`
- [ ] Every calculated cell has `<f>` — not just `<v>` with a number
- [ ] `sharedStrings.xml` `count` and `uniqueCount` match actual `<si>` count
- [ ] Every cell `s` attribute value is in range `0` to `cellXfs count - 1`
- [ ] Every sheet in `workbook.xml` has a matching entry in `workbook.xml.rels`
- [ ] Every `worksheets/sheetN.xml` file has a matching `<Override>` in `[Content_Types].xml`
- [ ] Worksheet XML child order is schema-compliant (`sheetData` before `autoFilter`)
- [ ] Raw year/index cells use `s="32"` (format `0`); header years use a black
  centered header style, never blue assumption style 11
- [ ] Cross-sheet reference formulas use green plus the correct field format
- [ ] Assumption inputs use blue font with the correct field type and borders

---

## Common Mistakes and Fixes

| Mistake | Symptom | Fix |
|---------|---------|-----|
| Formula has leading `=` | Cell shows `=SUM(...)` as text | Remove `=` from `<f>` content |
| sharedStrings `count` not updated | Excel warning or blank cells | Count `<si>` elements, update both `count` and `uniqueCount` |
| Style index out of range | File corruption / Excel repair | Ensure `s` < `cellXfs count`; append new `<xf>` if needed |
| New sheet rId conflicts with styles/sharedStrings rId | Sheet missing or styles lost | New sheets use rId4, rId5, … (rId1-3 are reserved in template) |
| Sheet name has `&` unescaped in XML | XML parse error | Use `&amp;` in `workbook.xml` name attribute |
| Cross-sheet ref to sheet with space, no quotes | `#REF!` error | Wrap sheet name in single quotes: `'Sheet Name'!B5` |
| Cross-sheet ref to non-existent sheet | `#REF!` error | Check `workbook.xml` sheet list vs formula |
| Number stored as text (`t="s"`) | Left-aligned, can't sum | Remove `t` attribute from number cells |
| Year displayed as `2,024` | Readability issue | Use `s="17"` (numFmtId=1, format `0`) for data; a black centered year style for headers |
| Hardcoded Python result instead of formula | "Dead table" — won't update | Replace `<v>N</v>` with `<f>formula</f><v></v>` |

---

## Column Letter Reference

| Col # | Letter | Col # | Letter | Col # | Letter |
|-------|--------|-------|--------|-------|--------|
| 1 | A | 26 | Z | 27 | AA |
| 28 | AB | 52 | AZ | 53 | BA |
| 54 | BB | 78 | BZ | 79 | CA |

Python conversion (use when building formulas programmatically):

```python
def col_letter(n: int) -> str:
    """Convert 1-based column number to Excel letter (A, B, ..., Z, AA, AB, ...)."""
    result = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result

def col_number(s: str) -> int:
    """Convert Excel column letter to 1-based number."""
    n = 0
    for c in s.upper():
        n = n * 26 + (ord(c) - 64)
    return n
```

---

## Typical scenarios

- 单表明细用主题命名，选附表灰色标签，按模板 D5 起表头，D6 起数据，只有存在跳转目标时才放链接。
- 汇总与来源两表可用 `主表 - 金额汇总`、`附表 - 订单明细`，导航互链，主表聚合引用实际明细表列，例如 `SUM(tbl_订单明细[金额（元）])`。参照 `format.md` 第 4 节的完整 spec。
- 多部门填报按实际需要使用目录、主表、分表、填报、参数和附表。只为独立目的拆页，核对每张填报页所属主表与返回链接。

## What You Must NOT Do

- On this XML path, generate/edit parts with XML tools and package through
  `xlsx_pack.py`; do not bypass its checks with a separate workbook writer
- Do NOT hardcode any calculated value — use `<f>` formulas for every derived number
- Do NOT deliver without structural, formula, and spec-driven style checks
- Do NOT add merged titles, colored detail-body fills/stripes, or explanation rows;
  respect each title's block boundaries and default to zero legacy notes
- Do NOT put `<autoFilter>` before `<sheetData>` in worksheet XML
- Do NOT generate Chinese labels from Python code piped through PowerShell/stdin
- Do NOT deliver a workbook with `??` font names or mojibake text
- Do NOT set a cell's `s` attribute to a value >= `cellXfs count`
- Do NOT modify an existing `<xf>` entry in `styles.xml` — only append new ones
- Do NOT add a new sheet without updating all four sync points (workbook.xml,
  workbook.xml.rels, [Content_Types].xml, actual .xml file)
- Do NOT assign new worksheet rIds that overlap with rId1, rId2, or rId3 (reserved
  for sheet1, styles, sharedStrings in the template)
