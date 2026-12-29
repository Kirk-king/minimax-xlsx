---
name: minimax-xlsx
description: 用于实际 Excel 或电子表格文件的读取、分析、生成、编辑、修复和验收，包括 XLSX、XLSM、CSV 和 TSV。仅讨论公式或在对话中展示 Markdown 表格时无需加载。
license: MIT
metadata:
  version: "1.9"
  category: productivity
  sources:
    - ECMA-376 Office Open XML File Formats
    - Microsoft Open XML SDK documentation
---

# MiniMax XLSX Skill

Match the requested operation. Read-only questions need no output file. For CSV/TSV use text parsing and verify encoding, delimiters, headers and row counts as applicable. ZIP preflight, XML packing and workbook audits apply to OOXML files.

## Default Output Contract

新建工作簿、明确重构或统一格式时，先读 `references/format.md` 第 1、4 节，按实际用途规划分层和工作表范围。用户明确要求和指定模板优先。局部修改保留原有布局、手改、批注、数据和未涉及的样式，禁止自动迁移整本或重命名。

- 目录无色，主表/分表绿，填报/参数蓝，测算/校验灰金，附表/口径灰。同类多张用阿拉伯数字，如 `分表1 - 账单与毛利核对`，单张省略序号。可见业务表达到 6 张默认加目录。
- **先按 `layer` 选色，再按 `kind` 排版。** 字段表头和合计必须带同层浅底及强调线。主表/分表用 `EEF2EF / 526E63`，填报/参数用 `EDF2F7 / 456EA4`，测算/校验用 `F5F2E9 / 938155`，附表/口径用 `F0EFEC / B8B4AD`。目录白底灰线。单表明细、筛选表、Excel Table 都沿用业务层级色，禁止统一套用暖灰表头。普通数据保留白底。
- 模板字段表头依次用 44、45、46、47，目录用 18。整页标题及多级字段分类白底，整段同色细底线。合计行同色上边线，含空白格。标题对齐、合计和输入的样式编号见 `references/format.md` 第 3.1 节。
- 主体从 D5 开始，明细 D5 表头、D6 起记录。左侧 A、B 两列灰底，C 列和第 4 行为白边。主体右侧留 2 列白边，下方留 10 行白边，外围统一灰。第 3 行从 D3 放冻结导航，保留左侧标识列。来源、期间和区块说明放在右侧两列白边之外的灰底。逐笔备注保留为可筛选字段。
- **按字段选择说明位置。** 基础字段含义明确时不加提示。歧义字段、衍生指标、特殊口径、可调参数和同名异义字段逐区块核实含义。复杂口径或无法保证完整显示的定义，全文放在对应表格右侧灰区，以字段名为标题，分行写入可直接编辑的普通单元格。保留适用范围、计算条件、合计与例外，不删减，不同时弹窗。见 `references/format.md` 第 4 节。
- **表头短提示只显示正文。** 选中表头时原地显示。输入信息的“标题”留空，省略 `promptTitle`。正文直接写定义，不重复字段名作前缀，不留首尾空白或空行。尽量用一个短句，最多 60 个半角显示单位（约 30 个汉字），不超过两行。例如，“毛利”的提示正文为 `收入减去成本。`。
- 数据格四边极浅细框，独立表各自收口，白色空列或单行隔开。楷体 11 磅，明细行继承工作表默认行高（本机 14.2 磅），禁止连续超短数据行。全表垂直居中，无合并、自动换行或缩字。
- **数值完整显示优先。** 按 `references/format.md` 第 1.6 节确定列宽，纳入筛选按钮、负数、公式重算值和加粗合计，普通表预留 2 个字符，测算模型预留 3 个。不得缩字、减少小数位、改用科学计数法或更换单位来消除 `####`。扩宽后重新判断整页标题对齐。
- **表内标题只写一个主题。** 不用长句、间隔号、竖线、斜线、空格、换行等拼接多个层次或附加说明。独立主题分格，指标各用字段表头，数据性质、来源和期间移到右侧灰底说明区。工作表页签仍按层级命名。
- 标题按用途对齐，见 `references/format.md` 第 1.5 节。每页最多一个 15 磅整页标题。目录、主表和分表默认居中，主体可见宽度超过 1,200 像素时左对齐。填报、参数、测算、校验、口径左对齐。附表和单表明细省略整页标题。
- 独立表名 12 磅、业务分组和右侧说明标题 11 磅，各从自己的左边界开始。字段表头 11 磅单元格居中，多级表头的上层分类可在所属字段内居中。标题和字段均黑色加粗，仅需跨列居中时用 `centerContinuous`。
- 每张表在临时 spec 写 `layer`，明细列逐列列出，报表写 `body_range` 和 `data_ranges`，按 `titles` 逐项声明标题用途、范围和对齐。用 `header_ranges` 或 `table_range` 覆盖字段、`key_total_ranges` 覆盖报表合计、`input_ranges` 覆盖可编辑输入。导航和右侧辅助范围按需声明。
- **表头无角标，内容格不弹提示。** 不为字段说明添加批注、标记、跳转或集中说明页。明细、公式、合计、填报和参数输入格不弹备注，保留筛选、下拉、取值限制和错误提醒。局部编辑保留无关的提示和批注。工作簿内的说明、备注字段和按要求新建的传统批注用楷体 11 磅。Excel 控制输入信息浮窗的字体与尺寸。
- 各页 `required_definitions` 列出必需说明的表头地址，每项只选 `header_prompts` 或 `side_definitions` 之一。仅强制短提示的地址另列入 `required_prompts`。先按 `references/format.md` 第 4.1 节逐格写好侧栏全文与录入规则，打包前运行 `xlsx_add_prompts.py UNPACKED --spec SPEC` 写短提示。核对 `prompt_sheets=sheets_expected`，分别比对 `prompts_expected`、`prompts_verified` 和 `side_definitions_expected`、`side_definitions_verified` 与两类字段清单。在 Excel 中检查弹窗最后一行、侧栏全文和可编辑性。切换到内容格确认提示收起，复查筛选、下拉及录入限制。未实测时说明范围。
- 新建、明确重构和统一格式时，按需声明 `width_roles`、`width_groups`、`width_padding`，打包后运行 `xlsx_fit_widths.py` 生成新的临时工作簿和配套规格。Excel 可用时重算、检查并复验各页数值显示。高风险文件或 Excel 不可用时明确说明仅做静态估算。局部编辑只核对和调整授权列。
- 新建和统一格式默认用 `style_audit.py FILE --spec SPEC --strict-delivery --json`。检查 `mode=delivery`、`layout_sheets=palette_sheets=width_sheets=sheets_expected`，按实际清单复核标题、字段、列宽、合计和输入覆盖量。另查列宽工具的 `excel_verified` 和 `overflow`，静态验收不能证明 Excel 实际显示。漏检、溢出、灰色回退或错色应修正后重验。历史检查和指定样式例外须标明适用范围，禁止用例外绕过失败项。

- General numbers: `#,##0.00`; percentages: `0.00%`; explicit integers: `#,##0`;
  years/ordinals: `0`; dates: `yyyy-mm-dd`; timestamps: `yyyy-mm-dd hh:mm:ss`;
  identifiers: text. Determine types from business definitions, not sampled values.
- Prefer named Excel Tables for regular, growing or filterable detail. Disable banding, use structured references downstream and name key model inputs.

- **Gridlines off**: every worksheet's `<sheetView>` sets `showGridLines="0"`, i.e.
  the Excel/WPS 视图 → 网格线 checkbox is cleared. Apply this to every delivered
  workbook (new, globally reformatted, and edited); keep gridlines visible only
  when the user explicitly asks for them.

For a local edit to an existing workbook, preserve unrelated formatting/layout.
Hiding gridlines remains in force for edited workbooks; it is a view-level
delivery setting, not a layout change. Create a temporary generation spec for
every new or globally reformatted workbook
(every sheet, and every detail column's type/header); use it for the delivery style
audit. Omit `notes` or use `{}` by default. Skip the notes helper when no notes are
needed; do not create empty comments/VML parts. See `references/format.md`.

## Task Routing

| Task | Method | Guide |
|------|--------|-------|
| **READ** — analyze existing data | `xlsx_reader.py` + pandas | `references/read-analyze.md` |
| **CREATE** — new xlsx from scratch | XML template | `references/create.md` + `references/format.md` |
| **EDIT** — modify existing xlsx | XML unpack→edit→pack | `references/edit.md` (+ `format.md` if styling needed) |
| **FIX** — repair broken formulas in existing xlsx | XML unpack→fix `<f>` nodes→pack | `references/fix.md` |
| **VALIDATE** — check formulas | `formula_check.py` | `references/validate.md` |

## READ — Analyze data (read `references/read-analyze.md` first)

For XLSX/XLSM start with the lightweight OOXML preflight. Stop after the requested metadata is available for metadata-only tasks:

```bash
python3 SKILL_DIR/scripts/xlsx_reader.py input.xlsx --metadata --json
```

This reads ZIP/package metadata and sheet names without materializing cell data. The reader flags a workbook as high risk when the compressed file is at least 50 MiB, OOXML expands to at least 200 MiB, any worksheet XML is at least 20 MiB, or the package contains embedded objects, external links, pivots, or connections.

For a high-risk workbook, read only the relevant sheet/range/columns. The default all-sheet pandas load is blocked; `--allow-full-load` is an explicit escape hatch and may be used only inside a monitored subprocess with a timeout and process-tree cleanup. Never use a whole-workbook Markdown conversion as the first inspection step. Convert only the targeted extract after it has been bounded.

For a normal workbook, continue with `xlsx_reader.py` for structure discovery, then pandas for custom analysis. Never modify the source file.

**Formatting rule**: Use the field-type mapping above. Two decimals with thousands
separators is the default for general numeric values, including quantities without
an explicit integer convention; it does not override percentages, dates, years,
ordinals, or identifiers. Preserve underlying precision and percentage units.

**Aggregation rule**: Aggregate source fields directly when they match the requested definition. For derived metrics, verify units, grain, filters and the formula before computing. Check source totals and missing values. Use bounded or streaming reads for large inputs.

## CREATE — XML template (read `references/create.md` + `references/format.md`)

Copy `templates/minimal_xlsx/` → edit XML directly → pack with `xlsx_pack.py`. Every derived value MUST be an Excel formula (`<f>SUM(B2:B9)</f>`), never a hardcoded number. Apply font colors per `format.md`.

**Default font rule**: For newly created workbooks, the default font family MUST be `楷体` unless the user explicitly requests another font or the task is editing an existing workbook that already uses a different font system.

**Structural validation rule**: After creating or editing any xlsx, run `ooxml_check.py` before delivery. `formula_check.py` only validates formulas; it does not catch schema-order/package errors that can make Excel show a repair prompt. `ooxml_check.py` also rejects any worksheet whose `<sheetView>` does not set `showGridLines="0"`.

**Gridline rule (new sheets)**: The bundled template already ships with `showGridLines="0"`. Every sheet you add by copying worksheet XML must keep it; run `xlsx_hide_gridlines.py <unpacked_dir>` after building the sheet set, then pack.

**Encoding rule for Chinese text**: Do not embed Chinese literals in Python code that is piped through PowerShell/stdin. Pass paths as command-line arguments and construct required Chinese labels with UTF-8 source files or Unicode escapes/code points. Before delivery, confirm `ooxml_check.py` reports no mojibake font/text errors.

## EDIT — XML direct-edit (read `references/edit.md` first, plus `references/format.md` for restructuring or unified styling)

**CRITICAL — EDIT INTEGRITY RULES:**
1. **NEVER create a new `Workbook()`** for edit tasks. Always load the original file.
2. Preserve all sheets, data, formulas, styles and objects outside the authorized change. Add, rename, reorder or remove sheets only as requested. Update affected relationships, content types and references when required.
3. Restrict changes to the requested scope, the required package updates and the workbook view rules below. Honor explicit requests to keep gridlines.
4. Verify the expected sheet list and order against the original plus authorized changes. Recheck edited data and unaffected samples using targeted reads for large workbooks. If verification fails, check the path, package, read method and edited cells before correcting the cause and rechecking.

Never use openpyxl round-trip on existing files (corrupts VBA, pivots, sparklines). Instead: unpack → use helper scripts → repack.

**No manual ZIP fallback**: Do not bypass `xlsx_pack.py` by manually zipping the unpacked directory. If packing fails, fix the validator or the OOXML error and rerun `xlsx_pack.py`. Manual ZIP output can pass formula checks while still triggering Excel repair prompts.

**Existing-font rule**: Existing workbooks may use fonts other than `楷体`; `ooxml_check.py` treats those as warnings by default. Do not change an existing workbook's font family just to satisfy validation unless the user asked for formatting changes.

**Gridline rule (existing workbooks)**: Before packing, run `xlsx_hide_gridlines.py /tmp/xlsx_work/` so every worksheet's `<sheetView>` gets `showGridLines="0"` while its other view attributes (tab selection, zoom, freeze panes) are preserved. This is a view-only delivery setting, not a data/style change. `xlsx_pack.py` refuses to pack a workbook that still leaves gridlines visible unless you pass `--allow-gridlines`; the packing examples below omit this helper line for brevity.

**Excel-open validation rule**: For edited existing `.xlsx` files on Windows when Excel COM is available, perform a final real open check with Excel before delivery. At minimum, open the output workbook read-only, read representative edited cells, and close it. If Excel repairs or fails to open the workbook, treat the task as incomplete and fix the OOXML package.

**"Fill cells" / "Add formulas to existing cells" = EDIT task.** If the input file already exists and you are told to fill, update, or add formulas to specific cells, you MUST use the XML edit path. Never create a new `Workbook()`. Example — fill B3 with a cross-sheet SUM formula:
```bash
python3 SKILL_DIR/scripts/xlsx_unpack.py input.xlsx /tmp/xlsx_work/
# Find the target sheet's XML via xl/workbook.xml → xl/_rels/workbook.xml.rels
# Then use the Edit tool to add <f> inside the target <c> element:
#   <c r="B3"><f>SUM('Sales Data'!D2:D13)</f><v></v></c>
python3 SKILL_DIR/scripts/xlsx_pack.py /tmp/xlsx_work/ output.xlsx
```

**Add a column** (formulas, numfmt, styles auto-copied from adjacent column):
```bash
python3 SKILL_DIR/scripts/xlsx_unpack.py input.xlsx /tmp/xlsx_work/
python3 SKILL_DIR/scripts/xlsx_add_column.py /tmp/xlsx_work/ --col G \
    --sheet "Sheet1" --header "% of Total" \
    --formula '=F{row}/$F$10' --formula-rows 2:9 \
    --total-row 10 --total-formula '=SUM(G2:G9)' --numfmt '0.00%' \
    --border-row 10 --border-style medium
python3 SKILL_DIR/scripts/xlsx_pack.py /tmp/xlsx_work/ output.xlsx
```
The `--border-row` flag applies a top border to ALL cells in that row (not just the new column). Use it when the task requires accounting-style borders on total rows.

**Insert a row** (shifts existing rows, updates SUM formulas, fixes circular refs):
```bash
python3 SKILL_DIR/scripts/xlsx_unpack.py input.xlsx /tmp/xlsx_work/
# IMPORTANT: Find the correct --at row by searching for the label text
# in the worksheet XML, NOT by using the row number from the prompt.
# The prompt may say "row 5 (Office Rent)" but Office Rent might actually
# be at row 4. Always locate the row by its text label first.
python3 SKILL_DIR/scripts/xlsx_insert_row.py /tmp/xlsx_work/ --at 5 \
    --sheet "Budget FY2025" --text A=Utilities \
    --values B=3000 C=3000 D=3500 E=3500 \
    --formula 'F=SUM(B{row}:E{row})' --copy-style-from 4
python3 SKILL_DIR/scripts/xlsx_pack.py /tmp/xlsx_work/ output.xlsx
```
**Row lookup rule**: When the task says "after row N (Label)", always find the row by searching for "Label" in the worksheet XML (`grep -n "Label" /tmp/xlsx_work/xl/worksheets/sheet*.xml` or check sharedStrings.xml). Use the actual row number + 1 for `--at`. Do NOT call `xlsx_shift_rows.py` separately — `xlsx_insert_row.py` calls it internally.

**Apply row-wide borders** (e.g. accounting line on a TOTAL row):
After running helper scripts, apply borders to ALL cells in the target row, not just newly added cells. In `xl/styles.xml`, append a new `<border>` with the desired style, then append a new `<xf>` in `<cellXfs>` that clones each cell's existing `<xf>` but sets the new `borderId`. Apply the new style index to every `<c>` in the row via the `s` attribute:
```xml
<!-- In xl/styles.xml, append to <borders>: -->
<border>
  <left/><right/><top style="medium"/><bottom/><diagonal/>
</border>
<!-- Then append to <cellXfs> an xf clone with the new borderId for each existing style -->
```
**Key rule**: When a task says "add a border to row N", iterate from the actual first through last column of the target block, excluding margins and adjacent blocks, not just newly added cells.

**Manual XML edit** (for anything the helper scripts don't cover):
```bash
python3 SKILL_DIR/scripts/xlsx_unpack.py input.xlsx /tmp/xlsx_work/
# ... edit XML with the Edit tool ...
python3 SKILL_DIR/scripts/xlsx_pack.py /tmp/xlsx_work/ output.xlsx
```

## FIX — Repair broken formulas (read `references/fix.md` first)

This is an EDIT task. Unpack → fix broken `<f>` nodes → pack. Preserve all original sheets and data.

## VALIDATE — Check formulas (read `references/validate.md` first)

Run `formula_check.py` for static validation. Use `libreoffice_recalc.py` for dynamic recalculation when available.

## Financial Color Standard

| Cell Role | Font Color | Hex Code |
|-----------|-----------|----------|
| User-adjustable model input / assumption | Blue | `0000FF` |
| Raw source value | Dark gray | `404040` |
| Formula / computed result | Black | `000000` |
| Direct cross-sheet/structured/defined-name reference | Green | `00B050` |

Headers/titles are black. Aggregation and arithmetic remain black even when their inputs come from another sheet. Do not treat raw values as adjustable assumptions.

## Key Rules

1. **Formula-First**: Every calculated cell MUST use an Excel formula, not a hardcoded number
2. **CREATE → XML template**: Copy minimal template, edit XML directly, pack with `xlsx_pack.py`
3. **EDIT → XML**: Never openpyxl round-trip. Use unpack/edit/pack scripts
4. **Always produce the output file** — this is the #1 priority
5. **Validate before delivery**: Run `ooxml_check.py` and `formula_check.py` on the final workbook. For new or restyled outputs, run `style_audit.py fitted.xlsx --spec fitted.json --strict-delivery --json` with the matching post-fit spec. Review coverage, warnings and the separate Excel display result. For new workbooks, use `ooxml_check.py --strict-fonts` when enforcing the default `楷体` font rule.
6. **Default font for new files**: Use `楷体` as the workbook default font unless the user explicitly specifies otherwise
7. **No automatic cell wrapping by default**: Do NOT set `wrap_text=True` / `wrapText="1"` for generated spreadsheets unless the user explicitly asks for in-cell wrapping. Prefer suitable column widths and row heights instead. Before delivery, inspect generated files and confirm ordinary non-empty cells do not have automatic wrapping enabled.
8. **Alignment and layout**: Center field headers, align titles by purpose (section 1.5 of `format.md`) and center all effective cells vertically. New/unified outputs use no merged ranges. Keep detail records together inside the body. Reserve header input messages for short definitions. Put complex definitions in editable cells beside the table. Keep units in headers and business remarks in fields. Local edits preserve unrelated layout, input messages, validation rules and notes.
9. **Single selected sheet**: After adding or reordering sheets, set the intended sheet's `tabSelected="1"`, clear `tabSelected` from all other worksheets for that workbook view, and set `workbookView activeTab` to its zero-based position. Grouped selections can make edits apply to multiple sheets. `ooxml_check.py` rejects multiple selections and active-tab mismatches.
10. **Gridlines off**: Every delivered workbook hides gridlines on all worksheets (`<sheetView showGridLines="0">`; Excel/WPS 视图 → 网格线 unchecked). Run `xlsx_hide_gridlines.py` before packing; `ooxml_check.py` and `xlsx_pack.py` reject workbooks that leave gridlines visible. Keep gridlines only on an explicit user request (`--allow-gridlines`).

## Utility Scripts

```bash
python3 SKILL_DIR/scripts/xlsx_reader.py input.xlsx --metadata --json # lightweight preflight
python3 SKILL_DIR/scripts/xlsx_reader.py input.xlsx                 # structure discovery
python3 SKILL_DIR/scripts/xlsx_reader.py input.xlsx --sheet Sales   # targeted read
python3 SKILL_DIR/scripts/ooxml_check.py file.xlsx                  # structural OOXML validation
python3 SKILL_DIR/scripts/ooxml_check.py file.xlsx --allow-gridlines # skip the gridline rule (explicit user request only)
python3 SKILL_DIR/scripts/xlsx_hide_gridlines.py /tmp/work/         # set showGridLines="0" on every worksheet
python3 SKILL_DIR/scripts/formula_check.py file.xlsx --json         # formula validation
python3 SKILL_DIR/scripts/formula_check.py file.xlsx --report      # standardized report
python3 SKILL_DIR/scripts/xlsx_fit_widths.py draft.xlsx --spec spec.json --output fitted.xlsx --out-spec fitted.json --json
python3 SKILL_DIR/scripts/style_audit.py fitted.xlsx --spec fitted.json --strict-delivery --json # includes static width checks
python3 SKILL_DIR/scripts/xlsx_add_prompts.py /tmp/work/ --spec spec.json # input messages on field headers, before packing
python3 SKILL_DIR/scripts/xlsx_add_notes.py /tmp/work/ --spec spec.json # legacy notes only
python3 SKILL_DIR/scripts/xlsx_unpack.py in.xlsx /tmp/work/         # unpack for XML editing
python3 SKILL_DIR/scripts/xlsx_pack.py /tmp/work/ out.xlsx          # repack after editing
python3 SKILL_DIR/scripts/xlsx_shift_rows.py /tmp/work/ insert 5 1  # shift rows for insertion
python3 SKILL_DIR/scripts/xlsx_add_column.py /tmp/work/ --col G ... # add column with formulas
python3 SKILL_DIR/scripts/xlsx_insert_row.py /tmp/work/ --at 6 ...  # insert row with data
```
