# OOXML SpreadsheetML Cheat Sheet

Quick reference for XML manipulation of xlsx files.

---

## Package Structure

```
my_file.xlsx  (ZIP archive)
├── [Content_Types].xml          ← declares MIME types for all files
├── _rels/
│   └── .rels                    ← root relationship: points to xl/workbook.xml
└── xl/
    ├── workbook.xml             ← sheet list, calc settings
    ├── styles.xml               ← ALL style definitions
    ├── sharedStrings.xml        ← ALL text strings (referenced by index)
    ├── _rels/
    │   └── workbook.xml.rels    ← maps r:id → worksheet/styles/sharedStrings files
    ├── worksheets/
    │   ├── sheet1.xml           ← Sheet 1 data
    │   ├── sheet2.xml           ← Sheet 2 data
    │   └── ...
    ├── charts/                  ← chart XML (if any)
    ├── pivotTables/             ← pivot table XML (if any)
    └── theme/
        └── theme1.xml           ← color/font theme
```

---

## Cell Reference Format

```
A1  → column A (1), row 1
B5  → column B (2), row 5
AA1 → column 27, row 1
```

Column letter ↔ number conversion:
```python
def col_letter(n):  # 1-based → letter
    r = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        r = chr(65 + rem) + r
    return r

def col_number(s):  # letter → 1-based
    n = 0
    for c in s.upper():
        n = n * 26 + (ord(c) - 64)
    return n
```

---

## Cell XML Reference

### Data Types

| Type | `t` attr | XML Example | Value |
|------|---------|-------------|-------|
| Number | omit | `<c r="B2"><v>1000</v></c>` | 1000 |
| String (shared) | `s` | `<c r="A1" t="s"><v>0</v></c>` | sharedStrings[0] |
| String (inline) | `inlineStr` | `<c r="A1" t="inlineStr"><is><t>Hi</t></is></c>` | "Hi" |
| Boolean | `b` | `<c r="D1" t="b"><v>1</v></c>` | TRUE |
| Error | `e` | `<c r="E1" t="e"><v>#REF!</v></c>` | #REF! |
| Formula | omit | `<c r="B4"><f>SUM(B2:B3)</f><v></v></c>` | computed |

### Formula Types

```xml
<!-- Basic formula (no leading = in XML!) -->
<c r="B4"><f>SUM(B2:B3)</f><v></v></c>

<!-- Cross-sheet -->
<c r="C1"><f>Assumptions!B5</f><v></v></c>
<c r="C1"><f>'Sheet With Spaces'!B5</f><v></v></c>

<!-- Shared formula: D2:D100 all use B*C with relative row offset -->
<c r="D2"><f t="shared" ref="D2:D100" si="0">B2*C2</f><v></v></c>
<c r="D3"><f t="shared" si="0"/><v></v></c>

<!-- Array formula -->
<c r="E1"><f t="array" ref="E1:E5">SORT(A1:A5)</f><v></v></c>
```

---

## styles.xml Reference

### Indirect Reference Chain

```
Cell s="8"
  ↓
cellXfs[8] → fontId="2", fillId="0", borderId="0", numFmtId="165"
  ↓              ↓             ↓            ↓              ↓
fonts[2]      fills[0]    borders[0]    numFmts: id=165
black color   no fill      no border    "0.00%"
```

### Adding a New Style (step-by-step)

1. Reuse an existing format (template 165 is `0.00%`); otherwise add the format
   using the actual next free custom ID and update `count` (template 164–169 exist)
2. In `<fonts>`: add font entry, note its index
3. In `<cellXfs>`: append an `<xf>` using that format and font; include
   `applyAlignment="1"` and `<alignment vertical="center"/>`, then update `count`
4. New style index = old `cellXfs count` value (before incrementing)
5. Apply to cells: `<c r="B5" s="NEW_INDEX">...</c>`

### Color Format

`AARRGGBB` — Alpha + Red + Green + Blue. Use `FF` as the conventional opaque prefix.

```
FF0000FF → Blue (adjustable model assumptions)
FF000000 → Black (headers/titles and general values)
FF00B050 → Green (cross-sheet references)
FFEEF2EF → 主表、分表表头和合计，线与页签 FF526E63
FFEDF2F7 → 填报、参数表头和合计，线与页签 FF456EA4
FFF5F2E9 → 测算、校验表头和合计，线与页签 FF938155
FFF0EFEC → 附表、口径表头和合计，线 FFB8B4AD，页签 FF999999
FFFCE8E6 → Pale red (check differences only)
```

### Built-in numFmtIds (no declaration needed)

| ID | Format | Display |
|----|--------|---------|
| 0 | General | as-is |
| 1 | 0 | 2024 (use for years!) |
| 2 | 0.00 | 1000.00 |
| 3 | #,##0 | 1,000 |
| 4 | #,##0.00 | 1,000.00 |
| 9 | 0% | 15% |
| 10 | 0.00% | 15.25% |
| 14 | m/d/yyyy | 3/21/2026 |

The built-in date above is a format reference, not the output default. Use
template custom 168 `yyyy-mm-dd`, custom 169 `yyyy-mm-dd hh:mm:ss`, and built-in
49 `@` for text/identifiers. General numbers use `#,##0.00`; percentage defaults
are `0.00%`. See `format.md` for the template index table.

### Alignment, Detail Layout, and Notes

- New/unified headers: black, `horizontal="center"`; all effective cells:
  `vertical="center"`. Use white or unfilled data cells with four thin #E6E8E9 borders and no banding.
- Use `horizontal="left"` for table names, groups, side headings and left-aligned page titles.
  Use `horizontal="centerContinuous"` across eligible page titles and grouped field spans only
  (`format.md` section 1.5). Write text in the first cell only. Do not create `<mergeCells>`.
- Detail body starts at D5 with data from D6. Follow `format.md` for layer, white margins, gray exterior, third-row navigation, right-side context and row heights. Inherit `defaultRowHeight="14.2"` for detail.
- Units go in headers. Business remarks stay in filterable fields. Omit messages on self-explanatory fields. Write complex definitions as editable text in the gray area beyond the two white margin columns. Apply short definitions with
  `xlsx_add_prompts.py UNPACKED --spec SPEC.json` using `header_prompts` after writing headers and validation rules. List required definitions in `required_definitions`. Assign each to `header_prompts` or `side_definitions` once. Reserve `required_prompts` for mandatory short messages.
- For the header 毛利, write `<dataValidation type="none" sqref="F5" allowBlank="1" showInputMessage="1" showErrorMessage="0" prompt="收入减去成本。"/>` when no validation exists. Omit `promptTitle`. Start directly with the definition and omit label prefixes, padding and blank lines. Add the rule to the sheet's `dataValidations` container after conditional formatting and before hyperlinks. Keep the count accurate. Preserve existing validation criteria, error alerts and unrelated messages.
- Default to zero legacy notes. Skip `xlsx_add_notes.py` when `notes` is absent or empty. Avoid empty comments/VML parts. Check prompts and selected legacy notes with `style_audit.py FILE.xlsx --spec SPEC.json --strict-delivery --json`. Preserve existing notes.

---

## sharedStrings.xml Reference

```xml
<sst count="3" uniqueCount="3">
  <si><t>Revenue</t></si>      <!-- index 0 -->
  <si><t>Cost</t></si>         <!-- index 1 -->
  <si><t>Margin</t></si>       <!-- index 2 -->
</sst>
```

Text with leading/trailing spaces:
```xml
<si><t xml:space="preserve">  indented  </t></si>
```

Special characters:
```xml
<si><t>R&amp;D Expenses</t></si>   <!-- & must be &amp; -->
```

---

## workbook.xml / .rels Sync

Every `<sheet>` in workbook.xml needs a matching `<Relationship>` in workbook.xml.rels:

```xml
<!-- workbook.xml -->
<!-- NOTE: rId numbering depends on what rIds are already in workbook.xml.rels.
     The minimal template reserves rId1=sheet1, rId2=styles, rId3=sharedStrings.
     When ADDING sheets to the template, start from rId4 to avoid conflicts.
     The rId3 here is just a generic illustration — use the next available rId. -->
<sheet name="Summary" sheetId="3" r:id="rId3"/>

<!-- workbook.xml.rels -->
<Relationship Id="rId3"
  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
  Target="worksheets/sheet3.xml"/>
```

And a matching `<Override>` in `[Content_Types].xml`:
```xml
<Override PartName="/xl/worksheets/sheet3.xml"
  ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
```

---

## Column / Row Dimensions

```xml
<!-- Before <sheetData> -->
<cols>
  <col min="1" max="1" width="28" customWidth="1"/>   <!-- A: 28 chars -->
  <col min="2" max="6" width="14" customWidth="1"/>   <!-- B-F: 14 chars -->
</cols>

<!-- Row height on individual rows -->
<row r="1" ht="20" customHeight="1">
  ...
</row>
```

---

## Sheet View — Gridlines Off

Every delivered worksheet hides gridlines (视图 → 网格线 unchecked):

```xml
<sheetViews>
  <sheetView tabSelected="1" showGridLines="0" workbookViewId="0"/>
</sheetViews>
```

The attribute is per worksheet view, so every sheet needs it. Fix an unpacked
workbook with `xlsx_hide_gridlines.py <unpacked_dir>`; `ooxml_check.py` fails a
workbook whose `<sheetView>` does not set `showGridLines="0"`.

---

## Freeze Panes

Inside `<sheetView>`:
```xml
<!-- New detail sheets: freeze navigation, fields and the first two identifiers -->
<pane xSplit="5" ySplit="5" topLeftCell="F6" activePane="bottomRight" state="frozen"/>

<!-- Other views for existing templates: freeze only the top row -->
<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>

<!-- Freeze column A -->
<pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozen"/>

<!-- Freeze both row 1 and column A -->
<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>
```

---

## 7 Excel Error Types (All Must Be Absent at Delivery)

| Error | Meaning | Detect in XML |
|-------|---------|---------------|
| `#REF!` | Invalid cell reference | `<c t="e"><v>#REF!</v></c>` |
| `#DIV/0!` | Divide by zero | `<c t="e"><v>#DIV/0!</v></c>` |
| `#VALUE!` | Wrong data type | `<c t="e"><v>#VALUE!</v></c>` |
| `#NAME?` | Unknown function/name | `<c t="e"><v>#NAME?</v></c>` |
| `#NULL!` | Empty intersection | `<c t="e"><v>#NULL!</v></c>` |
| `#NUM!` | Number out of range | `<c t="e"><v>#NUM!</v></c>` |
| `#N/A` | Value not found | `<c t="e"><v>#N/A</v></c>` |
