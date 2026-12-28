# minimax-xlsx

用于 Codex 的 Excel 技能，提供表格读取、财务测算、局部编辑与交付检查。基于 [MiniMax-AI/skills](https://github.com/MiniMax-AI/skills/tree/main/skills/minimax-xlsx) 定制，当前发布为 **v1.7**。

[下载 v1.7 安装包](https://github.com/Kirk-king/minimax-xlsx/releases/download/v1.7/minimax-xlsx-v1.7.zip) · [查看排版规则](references/format.md) · [查看技能入口](SKILL.md)

## 安装到 Codex

1. 下载并解压安装包，将其中的 `minimax-xlsx` 文件夹放入用户技能目录。Windows 路径为 `%USERPROFILE%\.agents\skills\`，macOS 和 Linux 路径为 `~/.agents/skills/`。如果已有同名技能，请先将它备份到该目录之外。
2. 确认最终路径是 `~/.agents/skills/minimax-xlsx/SKILL.md`。在该文件所在目录打开终端，使用 Codex 可用的 Python 环境执行下面的安装命令。本次发布使用 Python 3.13 测试。
3. 重新打开 Codex，在新对话中输入 `$minimax-xlsx` 和任务要求。

```sh
python -m pip install -r requirements.txt
```

也可以用 Git 安装到同一目录。首次安装时在 PowerShell 或常用 Unix shell 执行以下命令，然后按上面的步骤安装依赖。

```sh
git clone https://github.com/Kirk-king/minimax-xlsx.git "$HOME/.agents/skills/minimax-xlsx"
```

## 试用

> $minimax-xlsx 生成一份订单毛利测算表。用 3 笔示例订单，分别列出订单号、收入、成本、毛利和毛利率。主表汇总结果，附表保留明细，用公式计算，添加返回主表和查看明细的链接。

新建或明确要求统一格式时，主体默认从 D5 开始。A、B 两列为灰底，C 列和第 4 行各留一道白边。主体右侧留 2 列白边，下方留 10 行白边。第 3 行从 D3 放导航，冻结顶部和左侧标识列。说明放在两列白边外的灰底，打印范围仅含主体。普通明细行继承默认行高，数据格使用极浅细框。局部修改已有文件时保留无关的内容和布局。

## 选中表头查看定义

字段解释在原位置弹出，表头不添加跳转链接。工作簿里的说明和新建传统批注采用楷体 11 磅。Excel 自己绘制输入信息浮窗，其字体和尺寸由客户端决定。正文尽量控制在 30 个汉字以内，验收时核对最后一行。

在桌面 Excel 中单击有定义的表头文字，或用方向键选中该单元格，即可查看“数据验证”中的输入信息。移到明细、公式、合计或参数输入格时，定义收起，内容格不再弹出备注。筛选、下拉选项、取值限制和无效输入报错照常使用。提示无需宏，沿用原来的表头配色，不加问号、星号或批注角标。

例如，上述订单表的“毛利率”可以显示“毛利÷收入。合计按毛利总额÷收入总额计算，收入为零时留空。”生成时应核实计算和空值处理与定义一致。订单号等含义明确的字段通常无需提示。

特殊口径、自定义指标、可调参数及同名异义字段在各自表头解释。数据来源和区块说明放在右侧灰底，跨表共用的复杂规则可收入口径表，逐笔备注保留为可筛选字段。详见[字段定义与生成规格](references/format.md)。

生成时，在工作表规格的 `header_prompts` 中按表头地址填写正文，把必备地址列入 `required_prompts`。完成单元格和录入规则后，在打包前对临时工作目录执行以下命令。

```sh
python scripts/xlsx_add_prompts.py unpacked --spec spec.json
```

写入前核对已有输入提示、下拉列表和取值限制。遇到冲突时保留原设置并检查对应单元格。局部编辑只处理授权范围。

## 工作表配色

每张表按业务用途选择一套颜色。页签、标题底线、表头和合计使用同一套配色。可筛选的分表保留绿色，逐行测算保留灰金色。数据行用白底，批量录入和参数区的可编辑输入用蓝字。

| 工作表 | 表头与合计底色 | 标题与表头底线、合计顶线 | 页签 |
| --- | --- | --- | --- |
| 目录 | 白色 | `#A6A6A6` | 无色 |
| 主表、分表 | 浅灰绿 `#EEF2EF` | `#526E63` | 绿 |
| 填报、参数 | 浅灰蓝 `#EDF2F7` | `#456EA4` | 蓝 |
| 测算、校验 | 浅灰金 `#F5F2E9` | `#938155` | 灰金 |
| 附表、口径 | 暖灰 `#F0EFEC` | `#B8B4AD` | 灰 `#999999` |

可见业务表达到 6 张时默认添加目录。

每种类型单独编号，例如 `分表1 - 区域毛利`、`分表2 - 产品毛利`。同类只有一张时省略序号，例如 `主表 - 经营汇总`。

## 标题内容与对齐

表内每个标题只写一个主题。例如，标题写“订单毛利测算”，在右侧灰底说明区另写“模拟数据”。不使用间隔号、竖线、斜线、空格或换行拼接标题和说明。页签仍按上面的规则命名。

每张工作表最多放一个整页标题。目录、主表和分表默认居中，主体可见宽度估算超过 1,200 像素时改为左对齐。填报、参数、测算、校验和口径页的整页标题左对齐。附表和单表明细直接从字段行开始。

| 用途 | 对齐 | 字号 / 行高（磅） |
| --- | --- | --- |
| 整页标题 | 按工作表类型和主体宽度确定 | 15 / 24 |
| 独立表名 | 从各自表格的首列左对齐 | 12 / 19 |
| 业务分组 | 从所属区块的首列左对齐 | 11 / 16 |
| 右侧说明标题 | 在灰底说明区左对齐 | 11 / 随正文同行 |
| 字段表头 | 单元格居中，上层分类可在所属字段内居中 | 11 / 18，带筛选时 19 |

例如，主表的“年度订单汇总”可以跨主体居中，下方并排的“订单收入”和“订单成本与毛利”各自靠左。标题不合并单元格。具体范围和校验示例见[格式说明第 1.5、4 节](references/format.md)。

## 列宽与长金额

新建、明确重构或统一格式时，按字段类型、带筛选按钮的表头和格式化后的数据确定列宽，覆盖公式和加粗合计。普通表预留 2 个字符，测算模型预留 3 个。金额列可继续扩宽，保留原有字号、小数位和单位。相邻月份等同类列可以设为等宽。调整后重新判断整页标题是否需要左对齐。

在临时工作区用已打包的工作簿和对应的[生成规格](references/format.md)执行列宽调整。两个输出路径均使用新文件名。省略 `--output` 和 `--out-spec` 可只检查。

```sh
python scripts/xlsx_fit_widths.py draft.xlsx --spec spec.json --output fitted.xlsx --out-spec fitted.json --json
```

Windows 上安装桌面 Excel 和 `pywin32` 后，工具可调用独立的 Excel 实例重算，检查数值是否显示为 `####`，并重新打开调整后的文件核对。没有可用的 Excel 或工作簿触发高风险保护时，默认执行静态估算，报告中注明未实测显示。

## 文件与验证

- [生成](references/create.md)使用 [OOXML 模板](templates/minimal_xlsx) 构建 XLSX。[编辑](references/edit.md)通过解包、局部修改和重新打包处理已有工作簿。
- [读取与分析](references/read-analyze.md)支持 XLSX、XLSM、CSV 和 TSV。大型工作簿先读取元数据，再按范围提取。
- [交付检查](references/validate.md)分别核对文件结构、公式和样式。格式审计使用随任务生成的 JSON 规格，字段和示例见[格式说明第 4 节](references/format.md)。静态检查无法确认业务口径或实际重算结果。

在调整后的文件上执行 `python scripts/style_audit.py fitted.xlsx --spec fitted.json --strict-delivery --json`，同时检查表头提示和静态列宽。核对 `mode` 为 `delivery`，`layout_sheets`、`palette_sheets`、`width_sheets` 和 `prompt_sheets` 均等于工作表数。对照字段清单核实 `prompts_expected` 和 `prompts_verified`。仅有页签色、表头退回灰色或缺少对应分隔线都会报错。历史文件可按原规则单独复核，局部编辑只处理授权范围内的列。

在技能目录中运行以下命令可检查安装。第一条运行自动化测试，第二条检查当前环境是否支持 LibreOffice 重算。

```sh
python -B -m unittest discover -s tests
python scripts/libreoffice_recalc.py --check
```

实际显示受系统字体和电子表格软件影响。默认字体为楷体 11 磅。Windows 安装桌面 Excel 后可通过 COM 验证显示和交互，LibreOffice 可用于可选的公式重算。

## 来源与许可

本仓库基于 MiniMax 的 minimax-xlsx，包含中文排版规范、样式审计、模板及相关测试。使用 [MIT 许可](LICENSE)，保留上游版权声明。
