# Workbook Formatting & Output Standards

This is the single source of truth for output layout, styles, field formats,
header input messages and cell notes. Apply it to newly generated workbooks and to explicitly requested redesigns or formatting unification. For a local data/formula
edit, preserve unrelated formatting, existing titles, and layout. Hiding gridlines
is a view-level delivery setting, so it applies to every delivered workbook,
including local edits.

## 1. Output Contract

| Item | Required behavior |
|------|-------------------|
| Font | Use `楷体` across all sheets, including body, headers, and totals. Default to 11 pt unless specified below or overridden by the user. |
| Titles and headers | Bold black (`#000000`). Align titles by purpose and body width (section 1.5). Center individual field headers at 11 pt. |
| Vertical alignment | All effective cells are vertically centered, including headers, text, numbers, formulas, and totals. Apply this to default and appended styles as well. |
| Worksheet-layer colors | Follow the fixed palette below. Explicit user style overrides take priority. |
| Detail body | White or no fill with four thin `#E6E8E9` edges. Do not alternate row/column colors, add review-highlighting backgrounds, or introduce stripes through table styles or conditional formatting. |
| Wrapping | No automatic wrapping unless requested. Use suitable column widths and row heights. |
| Field definitions | Use short Excel input messages on field headers. Put complex definitions in editable gray cells beside the table. Review each table independently (section 4). Default to zero legacy notes. Keep explanatory rows out of the data. |
| Gridlines | Hidden on every worksheet: `<sheetView showGridLines="0" .../>`, so Excel/WPS 视图 → 网格线 is unchecked. Applies to new, reformatted, and edited deliverables; keep gridlines visible only on an explicit user request. |
| Merging | Keep cells unmerged. Reserve cross-column centering for eligible page titles and grouped fields. |

### 表内配色

`layer` 决定页签和表内色。每一层的明细结构、报表结构、筛选表和 Excel Table 均使用同一色板。普通数据行只用白色或无填充，四边使用 `thin`、`#E6E8E9`。整页标题与多级字段分类保持白底，底线覆盖声明的完整范围。独立表名和业务分组靠左，右侧说明沿用灰色外围。

| 业务层级 | 字段表头和合计填充 | 分隔线 | 模板字段表头编号 |
|---|---|---|---|
| 目录 | 白色或无填充 | `#A6A6A6` | 18 |
| 主表、分表 | `#EEF2EF` | `#526E63` | 44 |
| 填报、参数 | `#EDF2F7` | `#456EA4` | 45 |
| 测算、校验 | `#F5F2E9` | `#938155` | 46 |
| 附表、口径 | `#F0EFEC` | `#B8B4AD` | 47 |

- 字段表头用 `medium` 底线，目录用 `thin`。整页标题与多级字段分类用 `thin` 底线。合计使用 `medium` 上边线和 11 磅黑色粗体，标签、数字与中间的空单元格保持连续。
- 单表明细只省略整页标题。分表的明细表头使用绿色，参数的明细表头使用蓝色，逐笔测算和逐笔校验使用灰金色。复制附表模板后必须同步替换表头样式和页签色。
- 实际校验差异可配合“有差异”等文字使用浅红 `#FCE8E6` 提示。涉及条件格式时核对 Excel 实际显示。

### 1.1 工作簿分层、顺序和标签色

按阅读和操作目的选用需要的类型。业务层级 `layer` 同时决定页签色与表内配色，`kind` 负责布局，`role` 保留用途说明。结果表按用途为主表或分表，核对本身就是交付目标时也可用主表。计算过程是测算，逐笔底数是附表，不能把所有明细型结果都归入附表。

| 顺序和类型 | 主要内容 | 标签色 |
|---|---|---|
| 目录 | 工作簿索引、跳转 | 无色，省略 `tabColor` |
| 主表、分表 | 核心交付结果、可直接阅读的分项或维度结果 | 绿 `#526E63` |
| 填报、参数 | 业务录入、共同假设及控制项 | 蓝 `#456EA4` |
| 测算、校验 | 计算过程、辅助勾稽和异常检查 | 灰金 `#938155` |
| 附表、口径 | 来源明细、跨表共用的指标定义 | 灰 `#999999` |

- 多表按 `类型序号 - 业务主题` 命名。各类型各自从 1 连续编号，序号紧跟类型，短横线两侧各一个半角空格。例 `测算1 - 出库核算`、`测算2 - 仓储核算`、`附表2 - 客户账单`。同类只有一张时省略序号，如 `分表 - 账单与毛利核对`。单表文件可以直接用业务主题。目录固定名 `目录`。保持名称唯一、合法、最多 31 个字符。
- 先数可见业务表，不含目录和隐藏辅助表。1–5 张通常直接进主表，达到 6 张默认加目录。多组主分表或多部门协同可提前加。目录在首位，至少列层级、可点击的工作表、用途、所属主表、填写内容。主表和所属分表就近排列，随后放录入、测算和来源。默认打开首个主表，协同填报优先打开目录，无主表时打开主要操作页。只选中一个工作表，`activeTab` 与 `tabSelected` 一致。
- 标签色写在 `sheetPr/tabColor`，例如 `<sheetPr><tabColor rgb="FF526E63"/></sheetPr>`。目录和说明各有用途，口径页只承载共用字典。避免为了凑层级新建空表。

### 1.2 页面、导航和说明

- 主体左上角默认 D5，明细表头在第 5 行，记录从第 6 行开始。第 1、2 行和 A、B 两列始终留空，使用与外围相同的中性灰 `#E3E3E3`。主体白底，关闭视图网格线。
- 主体左侧保留 C 列白边，上方保留第 4 行白边。主体末列右侧紧接 2 列白边，末行下方紧接 10 行白边。白边连续、可见、无内容、无边框，四角相接，上下白边横跨 C 列至右侧第 2 列白边。右侧第 3 列起及下方第 11 行起恢复灰底。说明和临时测算从右侧第 3 列起按需放置。
- 例如主体为 `D5:H34`，左侧灰底为 A、B 列，白边为 `C4:J4`、`C5:C34`、`I5:J34` 和 `C35:J44`。K 列起和第 45 行起为灰底。采用灰色列默认样式覆盖到 XFD，仅在主体和白边显式写样式，包括空值。打印区域、数据范围、筛选和 Excel Table 均不含白边。增减记录后按实际末行重建底部 10 行白边，不能把留白算进记录数。
- 第 3 行按需放链接，优先 D3、E3，安排返回目录、所属主表、参数或本页说明。没有目标留空。内部跳转用 `<hyperlink ref="D3" location="'目录'!D5"/>` 并写清可读的链接文字。目录条目、说明区的返回入口可在对应位置。转义表名中的单引号和 XML 特殊字符。确保主要链接都在左上冻结交叉区，纵横滚动可见。
- 同时冻结顶部和左侧关键标识列。单表明细冻结字段行，常用 F6（前五列、前五行）。多个区块字段不一致时只固定导航和总标题，避免滚动后上一区块的字段指向下一区块。依列宽、标识列数和可见空间调节。向右或向下滚动时仍能读到关键内容。
- 横排独立表之间留白色空列（参考宽度 5.5 字符），纵排独立表间留一个白色空行。字段、边框、筛选、表名各自止于该表边界。多表独立筛选用各自的 Excel Table。保留真实业务分组，去掉冗余空行和灰色分隔带。数据区域内包括空值、末列、折叠及隐藏块都需显式保留四边 `thin`、`#E6E8E9`，检查末行和末列。
- 来源、期间、业务背景及整体假设对齐相关区块，在右侧两列白边之外的灰底显示。使用正常 11 磅，长说明拆成短句分行，预留足够列宽。禁止小字脚注、主体内插说明行或集中注释页。原始逐笔备注仍保留在原字段。临时试算可放右侧，共用或影响主表的假设纳入参数，紧邻单项结果的输入可就地保留。
- 字段定义按第 4 节分级，单位直接写进表头。共用口径表可存放跨表字典，每个区块的必要条件仍须就近呈现。不要把读者引向集中注释页。局部编辑保留无关提示、批注和原有备注。

### 1.3 行高与字体

| 行用途 | 行高（磅） |
|---|---|
| 普通明细、连续数据 | 继承工作表默认值，本机 Excel 楷体 11 磅实测 14.2 |
| 整页标题 | 24 |
| 独立表名、带筛选按钮的字段行 | 19 |
| 普通字段行、顶部导航 | 18 |
| 目录记录 | 17 |
| 业务分组、合计、重点输入 | 16 |
| 单独留白及底部 10 行白边 | 每行 12 |

用 `<sheetFormatPr defaultRowHeight="14.2"/>`。普通数据行省略 `ht` 和 `customHeight`，避免为每行固定高度。指定字体或模板另有默认值时按实际默认行高。数据行禁止连续超短，禁止用压低行高模拟隐藏。先调列宽、简化标题或拆分右侧说明，禁止缩字、自动换行、过低缩放和截断。数值、日期、筛选按钮要完整可读。

### Named tables and parameters

- Prefer an actual Excel Table for regular large, filterable or appendable source
  details. Give it a workbook-unique business name, e.g. `tbl_仓储明细`. Keep the
  header at D5, disable banding and verify the table style does not override the
  worksheet palette. Verify table/filter range, relationship, content type and
  Excel rendering. Use structured references such as `tbl_仓储明细[订单量]` so
  downstream totals cover appended records; test append and recalculate.
- Put key adjustable inputs in a clearly labeled parameter area and create
  meaningfully named workbook-scoped cells, e.g. `参数_月度固定成本`. Use absolute
  targets and reference names in formulas. Verify name targets and change an
  input in a read-only Excel session to confirm the expected recalculation.
- These rules do not authorize restructuring a workbook during a local edit.

### 1.4 Detail sheets

- Start the single detail table at D5, with records from D6. Only the table belongs inside the body. Keep navigation and contextual explanations outside its white margin. Omit extra title, source and summary rows.

- Put units directly in headers, such as `金额（元）` and `重量（kg）`.
- Preserve original business remarks in a normal remarks field for filtering.
  Per-record information also belongs in that field; use individual cell notes
  only when explicitly requested. Do not move a source remarks column into notes.
- Put necessary source/period/scope information next to the relevant block on the right. Use dark gray for raw exports and blue only for editable assumptions.

### 1.5 标题层级及对齐边界

表内每个标题只写一个主题。整页标题、独立表名、业务分组、多级字段分类和侧栏标题均适用。禁止用长句、间隔号、竖线、斜线、破折号、空格或换行拼接多个主题、层级或附注。独立主题分格，层级由行列体现，指标各用字段表头。数据性质、来源和期间在对应区块右侧灰底另列，单位写入字段表头。

例如，整页标题写“订单毛利测算”，右侧说明写“模拟数据”。英文名称内必要的空格、日期范围、复合单位按原义书写。工作表页签仍遵循第 1.1 节，如 `分表1 - 账单与毛利核对`。

先判断名称描述的范围。同一页只有一个表格时，按用途保留一个名称即可。无需为凑层级重复页签名、添加标题或自动编号。说明、日期、单位分别放在对应位置。各级标题和字段均为黑色加粗，垂直居中。

| 用途与 `titles[].role` | 默认水平对齐与范围 | 字号 / 行高（磅） |
|---|---|---|
| 整页标题 `page` | 描述整张工作表，最多一个，起点 D5。目录、主表和分表在主体内居中，超宽时靠左。填报、参数、测算、校验、口径靠左。附表及 `kind: detail` 省略 | 15 / 24 |
| 独立表名 `table` | 只描述一张表格，左对齐。即使位于主表、处在第 5 行或横向只有一张表，也从本表首列开始 | 12 / 19 |
| 业务分组 `group` | 如“按服务类别汇总”，左对齐，从所属区块首列开始 | 11 / 16 |
| 侧栏标题 `side` | 在两列白边之外的灰底说明区左对齐，不延伸进主体 | 11 / 沿用主体同行高度 |
| 多级字段分类 `field_group` | 如“上半年”对应 1–6 月，仅在所属连续字段上方居中，可有多组。仅标一列时用普通字段表头 | 11 / 18 |
| 普通字段表头 | 每格水平居中，仍通过 `header_ranges` 或 `columns` 声明 | 11 / 18，带筛选为 19 |

- 超宽判断按 100% 缩放下主体的可见列宽估算。默认审计逐列取 XML 的 `width × 7` 四舍五入到整像素后相加，隐藏列、外围灰底、白边及右侧说明不计。合计不超过 1,200 像素时目录、主表和分表居中，超过时左对齐。字体和设备会影响实际宽度，接近边界时用 Excel 复核。明确指定的模板或对齐优先，局部编辑保留原样。
- 页标题可统领多个区块，居中时仅占主体首行全宽。横排、纵排的独立表名、业务分组和上层字段分类分别止于所属区块，不跨其他表、间隔、白边或说明区。并排表名之间留一空列。左右区块同一行的标题行高取较大值，右侧说明不抬高明细行。
- 左对齐用 `horizontal="left"`，文字写在首格，右边可预留连续的空白单元格让长标题自然延伸。不要用空格定位、强行加宽第一列、合并、缩字或换行。核对实际显示，避免截断或延伸至相邻区块。居中时单格用 `center`，多格对整段应用 `centerContinuous`，只有最左格写文字，其余格不写值或公式。

例如主表整页标题在 D5:F5 居中，独立表名在 D6:F6 靠左。样式 24 用于白底空单元格。

```xml
<row r="5" ht="24" customHeight="1">
  <c r="D5" s="20" t="inlineStr"><is><t>季度汇总</t></is></c>
  <c r="E5" s="20"/>
  <c r="F5" s="20"/>
</row>
<row r="6" ht="19" customHeight="1">
  <c r="D6" s="39" t="inlineStr"><is><t>订单收入</t></is></c>
  <c r="E6" s="24"/>
  <c r="F6" s="24"/>
</row>
```

Do not add `<mergeCells>`. For a formatting-unification task, convert existing
single-row merged titles only after verifying their contents; never discard
values in a merge range. Existing vertical merges need a content-preserving
layout decision. A local edit must not restructure existing merges.

### 1.6 列宽与数值完整显示

先保证数值完整显示，再依次考虑同类列等宽、页面紧凑和单屏展示。允许横向滚动。下表单位为 Excel 列宽字符，基础宽度是下限。

| 字段 | 基础宽度 | 说明 |
|---|---:|---|
| 年份、序号 | 8 | `year`、`index` |
| 百分比 | 12 | `percent`，含百分号 |
| 日期 | 14 | `date` |
| 日期时间 | 20 | `datetime` |
| 整数、单量 | 14 | `integer`，按业务定义使用 |
| 单价、单均成本 | 14 | `number`，列用途为 `unit_price` |
| 常规金额及一般数值 | 16 | `number`，默认列用途为 `amount` |
| 大额金额 | 20 | `large_amount`，金额绝对值达到 10 亿时也采用大额下限 |

1. 每列取原有列宽、基础宽度、表头所需宽度和数据所需宽度中的最大值。内容宽度包含余量，普通表留 2 个字符，含测算、参数或填报页的工作簿默认留 3 个。留量以内容为基准，重复执行不累加。
2. 表头计入筛选按钮。数据按格式化后的显示内容计算，覆盖所有数据行、公式重算结果、加粗合计和负数，考虑千分位、小数位、负号、括号和货币符号。跨列标题、导航和右侧说明单独核对，不用它们撑宽主体数据列。
3. 连续月份的金额列按组等宽，数量级相近的收入、成本、毛利也可同组。金额和百分比分开，个别超大金额列单独扩宽。组内取最大所需宽度。完成后按第 1.5 节复核整页标题，主体可见宽度超过 1,200 像素时改为左对齐并同步规格。
4. 不缩小已有列宽，不人为设置金额列宽上限。禁止缩小字号、启用 `shrinkToFit`、减少小数位、改用科学计数法或改成万元等单位来消除溢出。无法通过加宽解决时，记录工作表和单元格地址，核对日期时间是否为负值及格式是否适用。

## 2. Field Types and Number Formats

Choose formats from the field's business definition, source schema, and units.
Do not guess from observed magnitude, integer-looking samples, or a column name
alone. Preserve raw precision: display formatting does not round stored values or
formula results.

| Spec `type` | Default Excel format | Example | Use |
|-------------|----------------------|---------|-----|
| `number` | `#,##0.00` | 12,345.60 | General numbers: amount, cost, unit price, weight, volume; quantity unless an integer convention is explicit |
| `percent` | `0.00%` | 12.35% | Share, margin, growth rate, interest rate |
| `integer` | `#,##0` | 12,345 | Counts explicitly defined as whole numbers |
| `year` / `index` | `0` | 2026 / 1 | Years and ordinal sequence numbers |
| `date` | `yyyy-mm-dd` | 2026-09-19 | Dates |
| `datetime` | `yyyy-mm-dd hh:mm:ss` | 2026-09-19 14:30:00 | Date and time |
| `text` | `@` | 0000123456 | SKU, order ID, customer code, other identifiers; ordinary text fields |

Percentages use ratios as the numeric value: `0.123456` displays as `12.35%`.
Verify whether the source stores a ratio or percentage points before converting;
do not mechanically divide every percentage-named field by 100. Dates should be
valid Excel dates with the matching date system, not arbitrary strings disguised
by formatting. Store identifiers as text at ingestion to preserve leading zeros
and precision beyond Excel's numeric limit.

Do not impose a dollar sign, parentheses for negatives, a dash for zero, K/M
scaling, or a multiple suffix as a default. Use those only when explicitly
required. Missing values remain distinct from zeros. Template custom format 166
(`0.0"x"`) is retained for explicitly requested multiples; it is not a default
for general numbers. Explicit nonstandard formats require direct verification
in addition to the default spec audit.

### 2.1 Model font roles

| Role | Font RGB |
|------|----------|
| Title, header, label | `FF000000` |
| Raw source value | `FF404040` |
| User-adjustable assumption/input | `FF0000FF` |
| Same-sheet formula/calculation | `FF000000` |
| Direct cross-sheet, structured, or defined-name reference | `FF00B050` |

Title/header black takes precedence over model input colors. Formulas must not
use blue input styling. Arithmetic and aggregation remain black, including when they use external sheet inputs within the workbook. Append a green style combined with the correct number
format for a cross-sheet numeric reference. Do not create review notes automatically
or introduce a yellow fill. Preserve external-link behavior in existing
files; creating external links or assigning extra colors requires task scope.

## 3. Template Styles and Safe XML Operations

### 3.1 Template index map (73 cellXfs entries, indices 0–72)

| Index | Role | Font | Fill | Number format |
|-------|------|------|------|---------------|
| 0 | Default | Black | None | General |
| 1 | General assumption/input | Blue | None | General |
| 2 | General formula/text result | Black | None | General |
| 3 | General cross-sheet reference | Green | None | General |
| 4 | Legacy detail header | Bold black, 11 pt, horizontal center | Warm gray `FFF0EFEC` | General |
| 5 | General numeric assumption | Blue | None | `#,##0.00` (164) |
| 6 | General numeric value/formula | Black | None | `#,##0.00` (164) |
| 7 | Percentage assumption | Blue | None | `0.00%` (165) |
| 8 | Percentage value/formula | Black | None | `0.00%` (165) |
| 9 | Explicit integer assumption | Blue | None | `#,##0` (167) |
| 10 | Explicit integer value/formula | Black | None | `#,##0` (167) |
| 11 | Year assumption | Blue | None | `0` (built-in 1) |
| 12 | General assumption (retained style slot) | Blue | None | General |
| 13 | Cross-column report title | Bold black, 15 pt, `centerContinuous` | None | General |
| 14 | Date | Black | None | `yyyy-mm-dd` (168) |
| 15 | Date and time | Black | None | `yyyy-mm-dd hh:mm:ss` (169) |
| 16 | Text/identifier | Black | None | `@` (built-in 49) |
| 17 | Year/ordinal value | Black | None | `0` (built-in 1) |
| 18 | Directory header | Bold black, centered; gray bottom rule | None | General |
| 19 | Legacy white header | Bold black, centered; green bottom rule | None | General |
| 20 | Summary title | Bold black, 15 pt, `centerContinuous`; green bottom rule | None | General |
| 21 | Legacy summary key total (label) | Bold black; green top rule | Pale gray-green `FFEEF2EF` | General |
| 22 | Legacy summary key total (amount) | Bold black; green top rule | Pale gray-green `FFEEF2EF` | `#,##0.00` |
| 23 / 24 | 外围及右侧说明 / 空白过渡 | 深灰 / 黑 | `#E3E3E3` / 白 | General |
| 25 | 顶部及右侧链接 | 蓝灰下划线 | `#E3E3E3` | General |
| 26–32 | 原始数据，四边浅框 | 深灰 | 白 | 依次为文本、数值、百分比、整数、日期、日期时间、年或序号 |
| 33 / 34 | 计算结果，四边浅框 | 黑 | 白 | 数值 / 百分比 |
| 35 / 36 | 直接引用，四边浅框 | 绿 | 白 | 数值 / 整数 |
| 37 / 38 | 左对齐整页标题，灰 / 绿底线 | 黑色加粗，15 磅 | 无 | General |
| 39 | 左对齐独立表名 | 黑色加粗，12 磅 | 无 | General |
| 40 | 左对齐业务分组 | 黑色加粗，11 磅 | 无 | General |
| 41 | 左对齐说明标题 | 黑色加粗，11 磅 | 灰 `#E3E3E3` | General |
| 42 / 43 | 多级字段分类，灰 / 绿底线 | 黑色加粗，11 磅，`centerContinuous` | 无 | General |
| 44–47 | 主分表、填报参数、测算校验、附表口径的字段表头 | 黑粗居中，11 磅 | 同层浅底与中等底线 | General |
| 48–50 | 蓝、灰金、暖灰整页标题 | 左对齐，黑粗 15 磅 | 白底同色细底线 | General |
| 51–53 | 蓝、灰金、暖灰多级字段分类 | 黑粗 11 磅，`centerContinuous` | 白底同色细底线 | General |
| 54–57 / 58–61 / 62–65 / 66–69 | 绿 / 蓝 / 灰金 / 暖灰合计 | 黑粗 11 磅 | 同层浅底与中等上边线 | 每组依次为标签、金额、整数、百分比 |
| 70–72 | 可编辑输入，四边浅框 | 蓝字 11 磅 | 白 | 金额、整数、百分比 |

整页标题覆盖整个主体宽度，预留空格也沿用该标题样式。目录整页用 13，超宽时用 37，字段分类用 42。主表和分表整页用 20，超宽时用 38，字段分类用 43。附表省略整页标题。独立表名、业务分组和侧栏使用 39–41。样式 4、19、21、22 为历史编号。新建时按上表选字段和合计样式。

Every style above uses `vertical="center"`; no style enables automatic wrapping.
Use a black centered header style for header years, not blue style 11. Ordinary
numeric source data use style 27. Clone typed styles for other combinations.

This index map only applies to the bundled template. For an existing workbook,
read `styles.xml` and build the actual index map; never assume template indices.
The template declares custom formats 164–169. Determine the next free custom
format ID from the actual file; do not overwrite an existing ID.

### 3.2 Append styles without affecting unrelated cells

For an existing file, append a new `<xf>` and apply it only to intended cells.
Do not mutate a shared style entry when its users fall outside the edit scope.

1. Resolve the cell's style through `cellXfs`, including row/column/base-style
   defaults where applicable.
2. Reuse the required number format, font, fill, and border if already defined;
   otherwise append definitions. Built-in format IDs do not need declarations.
3. Append the new `<xf>` with `applyAlignment="1"` and vertical centering;
   preserve intended protection/borders/number format and set horizontal
   alignment by purpose as defined in section 1.5.
4. Update collection `count` values and set each target cell's `s` to the new
   zero-based index. Ensure every referenced index exists.
5. Preserve the reserved first two fills: `none` and `gray125`.

Example: append a green general-number style, using the actual next `cellXfs`
index (73 for the unchanged template):

```xml
<xf numFmtId="164" fontId="3" fillId="5" borderId="5" applyBorder="1" xfId="0"
    applyFont="1" applyNumberFormat="1" applyAlignment="1">
  <alignment vertical="center"/>
</xf>
```

Use eight-digit ARGB literals consistently (`FF000000` black, `FF0000FF` blue,
`FF00B050` green, `FFF0EFEC` warm gray). `FF` is the conventional opaque alpha
prefix; do not describe it as transparent. Audit the effective color when an
existing file uses theme/indexed colors instead of literal RGB.

## 4. 生成规格、字段定义与批注

新建、明确重构或统一格式时，逐个区块核对字段名称、业务口径和公式。对歧义字段、衍生指标、自定义口径、可调参数及同名异义字段逐项判断。定义只放在一个位置，按阅读需要选择，无固定覆盖比例。未核实的条件不得编造。

| 场景 | 处理方式 | 示例 |
|---|---|---|
| 含义明确的基础字段 | 直接写清字段名称及必要单位，无提示 | 仓库、订单号 |
| 可用短句完整说明的字段 | 选中字段表头时原地弹出 Excel 数据验证输入信息 | 在库件数可写“包含尚未定价的库存。” |
| 涉及多步计算、例外、特殊合计等复杂口径，或弹窗无法保证完整显示 | 在对应表格右侧灰区完整展示，表头不设置弹窗 | 占比的分子分母、合计方法及分母为零时的处理 |
| 明细、公式、合计、填报和参数输入格 | 不设置选中提示或说明链接，保留原有录入功能 | 开关仍可下拉选择，非法值仍触发报错 |
| 每条记录自带的业务备注 | 保留为可编辑、可筛选的普通字段 | 退款原因、库存匹配情况 |

表头沿用层级配色。禁止为说明添加批注角标、问号、星号或跳转链接。相同名称出现在不同区块时按实际公式分别判断。独立表格各自说明，禁止把各表的说明集中堆放。

Create a UTF-8 JSON spec in the task's temporary `work/` area before generating
or unifying a workbook. It is an implementation aid, not an extra user-facing
deliverable. Include every worksheet for a newly created or globally reformatted
workbook. Use unique worksheet names matching the workbook exactly. The default
spec has no `notes` property (an empty `notes` object is also allowed).

```json
{
  "sheets": [
    {
      "name": "主表 - 金额汇总", "layer": "主表", "kind": "report", "role": "summary",
      "body_range": "D5:F9",
      "titles": [
        {"role": "page", "range": "D5:F5", "align": "center"},
        {"role": "table", "range": "D6:F6", "align": "left"},
        {"role": "side", "range": "I5", "align": "left"}
      ],
      "header_ranges": ["D7:F7"], "data_ranges": ["D8:F8"], "navigation_ranges": ["D3"],
      "key_total_ranges": ["D9:F9"],
      "header_prompts": {}, "required_prompts": [],
      "side_ranges": ["I5:I8"], "required_definitions": ["F7"],
      "side_definitions": {
        "F7": {
          "range": "I5:I8",
          "lines": ["金额占比", "项目金额除以全部项目金额。", "合计按总额重新计算占比。", "全部项目金额为零时留空。"]
        }
      },
      "cell_types": {"E8": "number", "F8": "percent", "E9": "number", "F9": "percent"}
    },
    {
      "name": "参数 - 单价", "layer": "参数", "kind": "detail",
      "table_range": "D5:E7", "input_ranges": ["E6:E7"],
      "width_roles": {"E": "unit_price"},
      "header_prompts": {"E5": "每件的结算价，用于计算项目金额。"},
      "side_definitions": {}, "required_definitions": ["E5"], "required_prompts": ["E5"],
      "columns": {
        "D": {"type": "text", "header": "项目"},
        "E": {"type": "number", "header": "单价（元）"}
      }
    },
    {
      "name": "附表 - 订单明细", "layer": "附表", "kind": "detail",
      "table_range": "D5:F7", "navigation_ranges": ["D3:E3"], "side_ranges": ["I5:I7"],
      "titles": [{"role": "side", "range": "I5", "align": "left"}],
      "required_definitions": ["F5"],
      "side_definitions": {
        "F5": {
          "range": "I5:I7",
          "lines": ["及时率", "按期完成件数除以应履约件数。", "客户确认改约后按新约定时间判断。"]
        }
      },
      "header_prompts": {}, "required_prompts": [],
      "columns": {
        "D": {"type": "text", "header": "订单号"},
        "E": {"type": "number", "header": "金额（元）"},
        "F": {"type": "percent", "header": "及时率"}
      }
    }
  ]
}
```

- 新建、重构和全表统一时每张工作表声明 `layer`，取第 1.1 节的中文类型。新建交付加 `--strict-delivery`，核对 `mode=delivery` 且 `layout_sheets` 和 `palette_sheets` 均等于实际表数。未声明层级的历史 spec 可按原范围复核类型和内容，带层级的旧布局用对应发布的脚本复核，指定模板保留原有坐标并单独验证其例外。不要靠省略层级绕开新建检查。
- `kind: detail` 仅用 `table_range` 定义主体，范围从 D5 表头至末行末列。没有记录时只含表头。`columns` 逐列覆盖，`header` 与实际文字完全一致，`type` 按业务定义。普通明细不用改成 report 来容纳导航或说明。
- `kind: report` 用 `body_range` 声明完整主体，`header_ranges` 声明普通字段。`data_ranges` 逐块写普通数据矩形，排除标题、表头、分隔、特殊合计。统一字段的报表也可加 `table_range` 和 `columns`，自动覆盖该表数据区。混合模型逐格写 `cell_types`。按业务结构确定数据范围，禁止从已画好的边框反推范围，以免漏检缺线的末列。覆盖每个数值和公式，处理 `number_formats_scope` 中的遗漏。
- 新建时用 `titles` 逐项列出第 1.5 节的用途、单行范围及 `left` 或 `center`。范围含为标题预留的空格，标题与普通表头、数据和合计分开声明。明细仅可声明 `side`，须在 `side_ranges` 内。无标题可省略。历史 `title_ranges` 保留原 15 磅居中检查，仅供复核，不与 `titles` 混用。仅在用户指定样式例外时单独使用 `--allow-style-overrides`，按实际声明对齐并核验跳过的布局和样式。它与 `--strict-delivery` 互斥。
- `role` 可省略。明细固定为 `detail`，报表可用 `model`、`check`、`summary`。它不改变层级色。每张表声明实际字段范围。报表主体内所有非空格须由标题、表头、数据或合计覆盖。
- `key_total_ranges` 按行声明报表合计，含标签和中间空格，与数据矩形分开。测算、校验等报表的合计同样声明。逐笔附表保持明细结构，汇总放在报表中。
- `input_ranges` 声明普通数据区的可编辑格，使用蓝字 `#0000FF`，不能包含公式。参数和填报页必须显式声明，只读页可写 `[]`。其他页有可编辑输入也声明。数据区跨页单格直引、结构化直引和名称直引用绿字，计算和汇总公式用黑字。标题和合计保留黑色粗体。

- `navigation_ranges` 只声明第 3 行实际导航，`side_ranges` 只声明右侧两列白边外的实际辅助区。按需省略。辅助区的数字和公式也要列入 `cell_types`，明细页的该字段只允许用于辅助区。

每张工作表可选用以下列宽设置，列标使用 Excel 字母。

- `width_roles` 指定 `number` 列的用途，例如 `{"E":"unit_price","F":"amount","G":"large_amount"}`。此项仅调整基础宽度，保留原有字段类型、精度和单位。
- `width_groups` 列出同类等宽组，例如 `[["F","G","H"],["J","K"]]`。个别超大金额列留在组外。不要把空白间隔、不同单位或右侧说明编入同组。省略时在同一表头范围内识别连续的数字月份（如 1月、2月或 2026-01、2026-02），仅对相同指标的普通金额列自动等宽。超过组内宽度中位数 35% 且多出 6 个字符以上的列单独扩宽。传入空数组可关闭自动分组。
- `width_padding` 按页指定 `2` 或 `3` 个字符的内容余量。省略时按第 1.6 节处理。

- `notes` 仅用于需保留或用户明确要求的传统批注，默认省略或用 `{}`。保留逐笔备注、源数据及公式所在的单元格。
- Do not invent unsupported spec options such as a per-column `format` override.
  Explicit user exceptions need a separately documented and verified check.

### 4.1 表头短定义与右侧完整说明

- 按实际表头地址列出每页的 `required_definitions`。每个必需说明的地址恰好出现在 `header_prompts` 或 `side_definitions` 其中一处。地址取自 `table_range` 首行或 `header_ranges`，字段名称为实际表头中的固定文字。没有说明的页写 `"header_prompts": {}, "side_definitions": {}, "required_definitions": [], "required_prompts": []`。
- `header_prompts` 只写可完整显示的短定义。字段名保留在表头，Excel 输入信息的“标题”留空，OOXML 省略 `promptTitle`。正文从第一个字直接开始，尽量用一个短句，不将字段名写成前缀，不留首尾空白或空行。例如，表头为“毛利”时，写 `"header_prompts": {"F5": "收入减去成本。"}`。右侧完整说明仍保留字段标题。
- `required_prompts` 仅列出强制使用短提示的表头，兼容已有规格。改为右侧说明时同步调整短提示清单。
- 选中短定义表头时原地显示，编辑时从 Excel“数据 → 数据验证 → 输入信息”进入。不要把短提示重复写到右侧。保留原有顶部导航。若已有链接与选中操作冲突，保留原状并报告地址。
- 选中明细、计算结果、合计、填报或参数输入格时，表头提示收起，内容格不弹备注。即使只涉及一个格，也不要为它设置选中提示或跳转到说明区。下拉、筛选、取值条件和非法输入后的报错独立保留。逐笔业务备注仍作为可筛选字段。
- 生成时将表头提示和内容格验证分开。例如，E6 是参数表头，E7 是输入格。定义只绑定 `sqref="E6"`。E7 的验证保留原条件和报错，设 `showInputMessage="0"`。禁止将定义写到 `E6:E7` 或整列。局部编辑保留授权范围外的原有消息和批注。
- 短提示正文不得超过 60 个半角显示单位（约 30 个汉字）或两行。超限时停止写入短提示，严格验收不通过，应完整改放右侧。字符数和文本回读仅用于预检，核对实际浮窗首行和末行。若未目视核对，交付时说明。Excel 控制浮窗字体和大小。禁止截断、用省略号代替条件或更改用户系统字体。
- 完成表头、筛选及原有录入限制后，在临时解包目录运行第 5 节的 `xlsx_add_prompts.py`。工具只为指定表头设置输入信息，新增验证允许任何值。选中时仅显示正文，切换单元格即可收起，无需宏、传统批注或额外的批注图形。
- 已有单格验证且没有输入提示时，工具只补提示，保留取值条件、下拉列表和报错规则。若指定表头的原提示已启用、正文与计划逐字相同且原提示标题与字段名完全一致，只移除重复的提示标题。符合规则的提示重复运行不改写。遇到其他提示冲突、覆盖目标格的多格规则、重叠规则或扩展验证时，保留原设置，按脚本给出的工作表和地址核对影响。局部修改不自动为整本文件补提示。

**完整说明写入右侧灰区**

- 只要需要多步说明或无法保证显示完整，即使字数短，也将整条定义放在该表右侧两列白边之外。正文分行，每行一个普通可编辑文本格。标题沿用字段名称，左对齐、黑色加粗。标题与正文均用楷体 11 磅。列宽按实际文字预留余量，不合并、缩字或自动换行。
- 按 `side_ranges` 划出右侧说明区。每个 `side_definitions` 条目以对应表头地址为键。`range` 是位于说明区内的单列连续范围，首格在 `titles` 中声明为 `side`。`lines` 按顺序包含字段标题和至少一句正文，标题可省略单位。逐行写明涉及的分子、分母、纳入与排除条件、合计方法、零值及并列处理。保留读者理解所需的全部信息，不把来源或日期当作字段定义。
- 生成脚本将 `lines` 按顺序逐格写入，内容须与规格逐字相同。`xlsx_add_prompts.py` 不代写侧栏。各格可直接编辑，禁止公式、超链接、隐藏、遮挡和缩字。逐行按 11 磅和实际粗细计算半角显示单位，列宽至少为该列最大值加 2。在 Excel 中核对末字，受保护的工作表须将这些说明格解锁。
- 上例中，主表 F7 为“金额占比”，I5 为侧栏标题，I6:I8 分别写单项算法、合计算法和零值处理。参数表 E5 有短提示。附表 F5 的完整定义写入 I5:I7。主表 F7 和附表 F5 均无弹窗、无跳转。

### 4.2 传统批注

字段说明按第 4.1 节分级。传统批注单独处理，默认不新增。

When the spec has no notes or all note mappings are empty, skip the notes helper
and do not create empty comments/VML parts. Only when notes have been selected,
run the helper after writing worksheet cells:

```bash
python3 SKILL_DIR/scripts/xlsx_add_notes.py /tmp/xlsx_work/ --spec /tmp/work/output-spec.json
```

The helper writes legacy comments/notes and their package relationships. Repeating
the same text is a no-op. A different note already on the same cell is not silently
overwritten: inspect and retain the existing information; use `--replace` only
when the intended complete replacement text has been determined within the task.
Do not automatically delete existing notes or convert/discard threaded comments
as an incidental formatting change. Preserve them unless their modification is
within the user's request.

In Microsoft 365 the traditional single-cell annotation is called a Note;
threaded Comments are a separate feature.

Review repeated legacy notes and notes covering an entire data column. These
checks raise `REVIEW` only. They preserve existing notes and impose no quota.

## 5. Pack and Verify

以下命令用于新建、明确重构或全表统一格式。先写入右侧说明和表头短提示并打包到临时文件，再用新的工作簿路径和规格路径接收调整结果。实际交付前，对这两个配套文件执行检查。

```bash
python3 SKILL_DIR/scripts/xlsx_add_prompts.py /tmp/xlsx_work/ --spec /tmp/work/output-spec.json
python3 SKILL_DIR/scripts/xlsx_hide_gridlines.py /tmp/xlsx_work/
python3 SKILL_DIR/scripts/xlsx_pack.py /tmp/xlsx_work/ /tmp/work/draft.xlsx
python3 SKILL_DIR/scripts/xlsx_fit_widths.py /tmp/work/draft.xlsx --spec /tmp/work/output-spec.json --output /tmp/work/fitted.xlsx --out-spec /tmp/work/fitted.json --json
python3 SKILL_DIR/scripts/ooxml_check.py /tmp/work/fitted.xlsx
python3 SKILL_DIR/scripts/style_audit.py /tmp/work/fitted.xlsx --spec /tmp/work/fitted.json --strict-delivery --json
python3 SKILL_DIR/scripts/formula_check.py /tmp/work/fitted.xlsx
```

- `--output` 和 `--out-spec` 必须成对指定，均不得覆盖原件。两者都省略时只检查。局部修改按 `edit.md` 保留无关布局。
- `--engine auto` 为默认模式。Windows 配备桌面 Excel 和 `pywin32` 时，使用独立只读实例重算，逐表检查实际数值显示。对显示为一串井号的数值试扩列宽，在临时 OOXML 中更新相应列宽和整页标题对齐，重新打包并打开复验。保留原始数据、公式、格式和业务单位。
- `--engine excel` 要求 Excel 实测，`--engine static` 只做静态估算。自动模式下 Excel 不可用或命中高风险保护时说明未实测。缺失或过期的公式缓存不能证明重算后的显示结果。`style_audit.py --strict-delivery` 中的列宽检查只覆盖静态规则。

- 检查报告中的 `summary.engine`、`excel_verified`、`status` 和每轮各表的 `changes`、`overflow`、`errors`。静态宽度不足与 Excel 实际显示井号分开记录。未缓存公式无法重算、实测中断或高风险文件需要改宽时返回 `REVIEW`，先核对原因。高风险文件按流式结果在生成阶段应用建议宽度并重验，避免自动整表解包重写。`FAIL` 时按工作表与单元格定位问题，修正后重验。

Use `ooxml_check.py --strict-fonts` for a new file enforcing the default font.
`ooxml_check.py` also enforces the gridline rule (every worksheet sets
`showGridLines="0"`); `xlsx_hide_gridlines.py` fixes an unpacked workbook, and
`--allow-gridlines` disables the rule only when the user explicitly wants
visible gridlines. Do not bypass a failed `xlsx_pack.py` by manually creating a
ZIP; fix the reported package error and rerun it. Read style audit errors, warnings, and coverage, not
just the exit status. `--spec` warnings return exit 2 / `REVIEW`, requiring the
listed checks. Conditional formatting or named table styles may require actual
Excel inspection to establish effective fills. Without a spec, a style scan
cannot establish intended field types, table boundaries, headers, required input messages, editable side definitions or selected notes.

Pre-delivery checks:

- [ ] Every intended worksheet is represented in the spec; every detail column
  has a declared type and the table range covers the complete output; report
  numeric values/formulas are covered by `columns` or per-cell `cell_types`.
- [ ] 核对 `palette_headers`、`palette_totals`、`palette_inputs` 与实际字段、合计和可编辑单元格数量。逐页复核表头、页签、标题底线与合计上边线。默认验收要求 `mode=delivery`。历史规格、未提供规格及个人指定样式分别标为 `legacy`、`scan`、`override`，仅检查已覆盖范围。带层级但未开启严格交付的复核标为 `layered`。
- [ ] 核对 `titles_inspected` 与实际标题清单，确保新建时 `legacy_titles_inspected` 为 0。脚本以 `segmented_title` 报告常见拼接形式。逐项回读标题，复核单一主题和移出的信息，禁止直接截断。按第 1.5 节检查范围、对齐、字号、行高和字段居中。全表垂直居中，无自动换行。
- [ ] General numbers, percentages, explicit integers, dates, timestamps, years,
  ordinals, and identifiers use the respective formats and underlying types.
- [ ] Detail records use white or no fill with no alternating banding or conditional
  background coloring. Header fills are pale and low saturation.
- [ ] No new merged ranges exist. Only the first cell in a title span contains text. Check independent table names and gaps in both directions.
- [ ] Every worksheet hides gridlines (`showGridLines="0"`); `ooxml_check.py`
  reports no `gridlines_visible` errors.
- [ ] 复核可见业务表数、目录五项、命名编号、页签色、默认打开页和单选。逐个核对链接目标和返回路径。横向、纵向滚动后导航、标识列和字段仍匹配。
- [ ] 检查实际内容的字号及 `shrinkToFit`，包括合计、长文本和隐藏列。
- [ ] 复核各页长金额、负数、合计、筛选按钮、同组列宽及最终标题对齐。确认可见数值无列宽导致的 `####`。记录实测范围，未实测时说明原因。
- [ ] 复核 D5、A 和 B 两列灰底、左 1 列和上 1 行白边、右 2 列和下 10 行白边及其四角。检查白边外恢复灰底，打印范围只含主体。独立表之间留白，右侧说明与行对应。核对每区块四边框、末列、空值、隐藏块及筛选范围。
- [ ] 核对普通数据行继承默认高度，无连续过矮数据行。实际打开检查字号、按钮、长字段和数字显示。静态审计仅覆盖声明区域，不能代替这些检查。

- [ ] 核对 `prompt_sheets` 与工作表数，`prompts_expected` 和 `prompts_verified` 与计划的短提示格数一致。按各区块的实际字段复核必备项，确认输入信息标题为空、正文无重复字段名前缀或空行。逐字比对正文并核对提示位置、显示开关及原有验证。脚本无法替代业务口径复核。
- [ ] 严格交付检查核对实际验证范围，包括跨格、多段和扩展验证。即使 `header_prompts` 为空或省略，表头外启用的非空选中提示仍会触发 `non_header_prompt`。基础字段或已在右侧说明的表头如出现计划外输入信息，触发 `unexpected_header_prompt`。按地址核对提示范围，保留验证条件、下拉和报错。
- [ ] 对照右侧定义字段清单核实 `side_definitions_expected` 和 `side_definitions_verified`，按字段计数。检查有无未计划弹窗、重复说明、缺失、文字不符、遮挡或列宽不足。
- [ ] 对照每个区块核实基础表头无提示、短定义在表头、复杂口径就近完整展示。确认无新增批注角标、跳转或重复弹窗。核对侧栏列宽、字号、分行、可见性和可编辑性。在不保存的副本中试改一格。
- [ ] 在桌面 Excel 中选中代表性表头，再移到明细、公式、合计和输入格，确认定义收起且没有新的备注弹出。逐块核对同名字段的含义，并复核筛选、下拉、录入限制和报错。仅做静态检查时说明未验证的交互行为。
- [ ] No legacy notes were added by default. Any selected notes are necessary, match the
  spec's text/position, and do not repeat the same explanation across the table.
  Review duplicate explanations or notes covering an entire data column; do not
  automatically delete existing notes. Empty note specs create no comments/VML parts.
- [ ] Structure and formula checks are completed within their actual coverage;
  formulas requiring evaluated results are recalculated with an available engine.
- [ ] Inspect a representative actual Excel open/render when available to verify
  title placement and visibility, percentage display, body backgrounds, and any selected notes.

Static checks do not prove business correctness or guarantee every Excel renderer
behaves identically. State any unverified items without treating them as passed.
