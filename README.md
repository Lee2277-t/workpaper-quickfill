# Workpaper QuickFill

**中文** · [English](README.en.md) · [Release v0.2.0](https://github.com/Lee2277-t/workpaper-quickfill/releases/tag/v0.2.0)

![Workpaper QuickFill workflow](assets/workflow.svg)

用 Excel 数据快速填写 Word 模板与 Excel 底稿模板，并在填写**之后**自动运行确定性审核，配合 [workpaper-verifier](https://github.com/Lee2277-t/workpaper-verifier) 使用。当前版本 `0.2.0`。

> 本项目首版以“填得对、不破坏模板、错误早拦”为目标，不做 AI 填表，也不拿退出码 0 当成功。

## Agent 接到模板和资料时

1. 核对主体、期间、金额单位、正负方向、清单范围及模板版本。先确认每个目标字段的来源，再生成本次 profile。涉及跨表取数，按使用者当次给出的对应关系处理。缺资料、同名多列或口径冲突时列明待确认的字段和位置，不能猜数、用 0 补缺或套用上一家的规则。
2. 用 `fill --dry-run` 看 Word 可见行、分组数及启用规则，或 Excel 目标格数、归属和计划核对。已知份数传 `--expected-count`。核实计划后在新的交付目录执行填写，默认保留审核。涉及公式结果时，cells 使用 `--recalc`，费用底稿自动完整重算。需要勾稽的项目按本次资料设置 `--tieout`。默认检查不会自动推断跨表口径。
3. 核实进程退出码、顶层 `passed`、`fill.succeeded` 及审核明细。Excel 的 `plannedCells`、`writtenCells`、`verifiedCells` 应相等。Word 要核对正文份数和每份的 `sourceCheck`。向使用者列出已签认的模板旧错、原样占位符、跳过的检查和仍需判断的事项。不能把预演、关闭审核或仅完成写入视为审核通过。
4. 未通过审核的临时副本自动清理，依据 JSON 中的源行、目标格或失败类别排查。失败时同名旧件可能仍在目录中，不能当作本次交付。Word 主文档整批审核后再逐个安装，安装时如遇锁定、磁盘故障等，可能仅有部分已审核文件落盘。

**金额为零时默认留空。** Excel 跳过金额为 0 的输入格，保留明细行和其他字段。合计与勾稽仍按实际金额核对。编号、数量、比例中的 0 正常保留。不要清除模板公式或隐藏公式算出的 0。内置 Word 引擎会把零金额占位及该规则附带的货币符号、单位一并留空，模板固定文字保留。

> 使用前请阅读 [实操流程](docs/practical-workflows.md)。原始底稿、客户数据和独立费用引擎不随仓库分发。请将快速审核仓库放在相邻目录，或配置 `WORKPAPER_VERIFIER_HOME`。
>
> **底稿工具链分工**：本仓库负责批量填写与填后编排；独立的离线审核引擎见 [workpaper-verifier](https://github.com/Lee2277-t/workpaper-verifier)；浏览器端费用/损益底稿工具（`expense-core.js`）见 [workpaper-filler](https://github.com/Lee2277-t/workpaper-filler)。

## 当前支持

| 模板 | 数据源 | 首版能力 |
|---|---|---|
| Word `.docx` | Excel 清单 | 按审定 profile / 手动规则批量生成；默认只处理**可见行**；支持一对多合并列、合并打印版、发函控制清单；自动做填后审核 |
| Excel `.xlsx` | Excel 数据表 | 按 `kind: "cells"` profile 写固定单元格、既有空行；不插行、不删行；公式、样式、合并、VBA 由 `xlsx_fast.py` 保留；自动调用 `audit_verify.py` |
| Excel `.xlsx`（2024 全科目） | 余额表、序时账、专项资料 | `kind: "subject"` 识别 130 个版本，按指定来源填写登记行；验收分级为 full-passed 23 / blocked 107 / sample-written 0 / registered 0，见[分级验收清单](docs/subject-acceptance.md)与[逐份范围](docs/subject-coverage.md) |
| Excel `.xlsx`（HC、HD、HE、HF、HI、HJ、HK） | 本期 / 上期序时账 | 按 `kind: "expense"` 生成七类损益科目计划；通过 Excel COM 一次写入并重算；自动调用 `audit_verify.py`；可按 profile 明确接受列明的模板既有错误格 |

首版暂不支持：

- Word `.doc`（请先另存为 `.docx`）；
- 复杂长报告（如清产核资报告，121 表、55 处语义高亮、53 处【…】说明）的通用适配；
- Word 模板固定示例文字的全自动识别（需要换干净模板，或用 `--forbid-text` 强制拦截）；
- Excel `.xlsm` 填写、插行/删行、往来明细六列模板、上述七科目之外的 `expense` 配方、A/B 类全套往来、TB/合并类；
- Word 导出 PDF 的内容或页数独立审核。内置引擎只核对导出成功的份数。

## 安装与环境

- Windows（Excel COM 重算、Word PDF 导出需要本机 Office/WPS；不需要时不影响其余功能）；
- Python 3.11（已测试），代码兼容 3.10+；
- 项目为源码运行形态，首版未提供 wheel/安装器。

```powershell
cd D:\Projects\workpaper-quickfill
pip install -r requirements.txt
# 开发与测试
pip install -r requirements-dev.txt
```

Word 分支使用仓库内自带的 `vendor/word_batch_generator`（上游 MIT 项目 `Lee2277-t/word-batch-generator`，v1.0.0，commit `b7565be`），无需单独安装。

Excel 分支依赖已经发布的 `workpaper-verifier` 仓库中的 `xlsx_fast.py` 与 `audit_verify.py`。可放成相邻目录（例如 `D:\Projects\workpaper-verifier`），或通过参数/环境变量指定：

```powershell
# 参数优先
python quickfill.py fill ... --verifier "D:\Projects\workpaper-verifier"

# 或环境变量
$env:WORKPAPER_VERIFIER_HOME = "D:\Projects\workpaper-verifier"
```

损益科目（`kind: "expense"`）还需要：

- Node.js（本机以 v24.22.3 测试；Windows 上通过 `node.cmd` 垫片暴露时，本工具会解析其指向的 `node.exe`；找不到时用 `--node` 或 `WORKPAPER_NODE` 指定）；
- 本机“底稿填充助手”目录（至少含 `expense-core.js` 和 `vendor/xlsx.full.min.js`）。它**不随本项目打包**，可放在 `D:\Projects\审计程序\底稿填充助手` 等相邻位置，或用 `--expense-home` / `WORKPAPER_FILL_ASSISTANT_HOME` 指定（也识别 `WORKPAPER_EXPENSE_HOME`）；
- Windows + 本机桌面 Excel（`excel_batch.ps1` 通过 Excel COM 写入并重算）以及 `workpaper-verifier` 仓库中的 `excel_batch.ps1`。`--dry-run` 只调用 Node 适配器，不要求 Excel、PowerShell 或 verifier 工具。

可选：`--export-pdf` 和 Excel COM 相关重算需要 `pywin32` 与本机 Office/WPS（`pip install pywin32`）。项目自身不修改模板、数据源或本机既有工具。

## 快速开始

所有命令都输出一份 JSON 到 stdout；建议先 `--dry-run` 看预检结果。自动化/Agent 调用 `fill` 时可加 `--compact`：仍返回进程状态、计划、覆盖、审核、失败项和 `assessment` 的 `exceptions`/`notEvaluated`/`counts`，只移除 `assessment.steps` 并压缩 JSON 空白；需要逐步明细排障时去掉该参数。查询科目时也可用 `subjects --compact`，保留全部字段，仅压缩 JSON 空白。

Agent 批量处理 Excel 时，可把同一批任务合在一份清单，用 `python -B quickfill.py fill-batch --manifest "jobs.json" --dry-run --summary` 先查失败项、计划提醒和未核对范围。共用余额表或序时账的科目任务会自动复用本批次已读完的数据。核对映射、来源与金额时请保留完整计划，详见[批量用法](docs/practical-workflows.md)。

核实科目编码和目标行后，用 [`draft-subject`](docs/practical-workflows.md#从余额表生成科目配置草稿) 从余额表或序时账生成配置草稿。多科目可用 [`draft-batch`](docs/practical-workflows.md#批量生成科目配置) 一次生成全部草稿和 `fill-batch` 清单。两个命令都只读工作簿，不启动 Excel，不代填签认。

已有 EQ 固定资产底稿、卡片台账和财报时，可用 [`check-eq` 只读核对](docs/eq-learning.md) 按资产编号勾稽原值、折旧、增减和报表净值。此步骤不执行填表或交付验收。

附件已按 EQ 索引编号时，可用 [`draft-eq-evidence`](docs/eq-learning.md#扫描件索引草稿与独立审核) 盘点目录或 RAR，按已确认的明细行生成索引草稿，并用快速审核检查附件缺失、双证配对和重复内容。

### Word：用清单批量生成

Word 填写不允许“直接自动识别然后祈祷”。至少要提供下面三者之一：

1. 审定过的 `--profile`（推荐）；
2. 清晰的 `--mode manual` + 至少一条 `--rule`；
3. `--accept-detected`（只适合黄色高亮或 `{{列名}}` 这类显式槽位，且仍会经过 inspect 门禁）。

先用手动规则做一次预检，并把有效 profile 存下来：

```powershell
python quickfill.py fill `
  --template "模板.docx" `
  --data "清单.xlsx" `
  --out "out" `
  --mode manual `
  --rule "模板中的旧文字=单位名称" `
  --rule "1,000.00=余额:number_2" `
  --dry-run --save-profile "word-profile.json"
```

`--rule` 的写法是 `旧文字=列名[:格式]`（格式由上游引擎支持，例如 `number_2`、`rmb_upper`、`date_cn`；示例里的“旧文字”请换成模板中实际出现的字面文字）。预检会先跑上游 `--inspect`，解析有效 mappings/text_rules，然后才生成：

```powershell
python quickfill.py fill `
  --template "模板.docx" `
  --data "清单.xlsx" `
  --out "out" `
  --profile "word-profile.json" `
  --forbid-text "示例" `
  --stale-year 2024
```

生成前的门禁会拦截：有效规则为 0、启用规则命中 0 次、存在未启用/未映射字段（除非 `--allow-unmapped`）、以及样本反推中的短/纯数值锚点（如 `0.00`，除非明确用 `--allow-weak-anchors` 放行或改用审定 profile）。

内置引擎直接加载审定配置并生成文件。指定外部 CLI 仍走子进程。新增检查包括以下几项。

- 预检拒绝重复文本锚点、已调序的高亮槽位、缺失的分组列、启用字段的空值或 Excel 错误，以及格式不符的金额或日期。确需将空值填写成“无”的列，使用 `text_or_wu`。指定 `--expected-count` 时，清单分组数不符立即停止。
- 内置引擎核对源行分组和实际替换次数。一组只有一行且全用文本规则时，按清单格式化每个字段，独立替换模板可见文字，再和生成的全文比对（`sourceCheck: fullText`）。高亮或多行合并时，检查预期字段值是否出现（`valuePresence`），仍需核对字段位置、重复值及每条明细的对应关系。外部 CLI 继续执行通用扫描，不提供这两项来源比对。

生成时：

- **默认只处理可见行**；需要连隐藏行一起生成时传 `--include-hidden`。生成与验收使用同一口径。
- 默认 `--merge-print`、`--export-ledger` 等选项由 profile / 参数决定；工具会另行计算可见行按合并列分组的期望组数，并检查生成的正文 `.docx` 数量。
- `全部合并打印版.docx` 是辅助文件，不计入正文数量和正文审核。
- 生成失败、门禁失败或目标已存在且未传 `--overwrite` 时，不会把半成品覆盖到目标位置。
- 每个文件生成后会检查：与模板是否完全相同（`--allow-unchanged` 可关闭）、`{{...}}` 残留、黄色高亮残留、旧年份残留（`--stale-year`）、指定示例文字残留（`--forbid-text`）以及文件可读性。

Word 的 profile 使用上游保存的有效方案（由本工具的 `--save-profile` 或上游 GUI/CLI 生成）。`--profile` 与 `--rule` 可以同时使用；profile 中的表名和表头行会被本工具显式传给引擎，避免上游“找不到工作表时静默回退到活动表”的问题。

如需单独复验已生成的 Word 文件：

```powershell
python quickfill.py verify-word --template "模板.docx" --output-dir "out" --stale-year 2024
```

### Excel：按 cells profile 填底稿

```powershell
python quickfill.py fill `
  --template "底稿模板.xlsx" `
  --data "数据源.xlsx" `
  --out "交付底稿.xlsx" `
  --profile "excel-profile.json" `
  --verifier "D:\Projects\workpaper-verifier" `
  --stale-year 2024
```

先看预检计划，不写文件：

```powershell
python quickfill.py fill ... --dry-run
```

Excel 分支的行为：

- 用 openpyxl **只读**读取模板/源数据，绝不保存模板；实际写入只通过 `xlsx_fast.py patch`，在临时文件完成审核及逐格回读，再按 `--overwrite` 规则移动到 `--out`；
- 目标为公式格、合并区域、已有内容时拒绝写入；`fixed` 可用 `previous` 声明“当前值确实是我预期的旧值”后再写；
- `rows` 只在已存在的空行中写，不插行；源数据行数超过可写空行数时在写入前拒绝；
- 源表缺表头、必需表头重复、源单元格为空（`fixed.source`）都会在写入前报错；
- 字符串（含 `001`）按文本写入，保留前导零；数值按数字写入；完全为空的映射源单元格保持目标为空；
- 固定来源按工作表一次读取。映射到的 Excel 错误、无可用缓存的公式、千分位错位或超过 15 位有效数字的数值将被拦截。长编号应在源文件中保存为文本。工具不能还原源工作簿已经丢失的精度，也无法证明已有公式缓存是最新的。
- 目标模板/数据/输出路径相同会被拒绝；输出已存在且未传 `--overwrite` 会被拒绝；
- 填写成功后自动调用 `audit_verify.py verify --delivered ... --template ...`，可用 `--stale-year`、`--cutoff`、`--tieout`、`--cache-dir`、`--allow-placeholders`、`--recalc` 透传；`verification.passed` 与填写成功共同决定结果。

完整字段示例见 [docs/excel-profile-example.json](docs/excel-profile-example.json)。

#### Excel profile（`kind: "cells"`）

```json
{
  "version": 1,
  "kind": "cells",
  "source": {"sheet": "源数据", "headerRow": 1},
  "fixed": [
    {"sheet": "封面", "cell": "C3", "value": "示例项目"},
    {"sheet": "封面", "cell": "C4", "source": "源数据!B2", "text": true},
    {"sheet": "封面", "cell": "C5", "previous": "旧底稿编号", "value": "新编号"}
  ],
  "rows": [
    {
      "sheet": "明细表",
      "firstDataRow": 4,
      "lastDataRow": 10,
      "columns": {"name": "名称", "amount": "金额"},
      "map": [
        {"target": "B", "from": "name", "type": "text"},
        {"target": "C", "from": "amount", "type": "number"}
      ]
    }
  ],
  "verify": {
    "staleYears": [2024],
    "cutoff": "2026-12-31",
    "tieout": "",
    "cacheDir": "",
    "allowPlaceholders": false,
    "recalc": false
  }
}
```

说明：

- `source` 可省略，默认取活动工作表、表头第 1 行；每个 `rows` 项还可用自己的 `"source": {"sheet": "...", "headerRow": ...}` 覆盖。
- `fixed[]` 每项必须有 `sheet`、`cell`，以及 `value` **或** `source` 二者之一。`source` 支持 `A1`（用默认源表）或 `Sheet!A1`。`text: true` 强制文本；字符串总是按文本写入。`previous` 表示“目标当前值必须等于该值才允许写”，可防止覆盖错行。
- `rows[]` 中 `firstDataRow` 必填；目标可写行数按以下三种方式之一确定：只给 `lastDataRow`、只给 `stopLabel` + `keyColumn`、或两者都不给时从 `firstDataRow` 向下扫描连续空行。`lastDataRow` 与 `stopLabel` 不能同时给。`stopLabel` 在 `keyColumn` 中查找，取标签行以上、`firstDataRow` 以下的行数。
- `columns` 是“语义键 → 源表头文字”；`map[]` 是“目标列 → 语义键 + type”。`type` 为 `auto`（数字保持数字、字符串保持文本）、`text`、`number`、`amount` 或 `date`。源表头按去掉首尾空白后的文字精确匹配；缺失或重复都拒绝。
- `rows[].map` 按源表头识别金额。`fixed[]` 依次参考源表头、目标首行、左侧标签。表头含义不明确时，两处都可指定 `"type": "amount"` 按金额处理，编号可指定 `"type": "text"`。通用表格和登记科目有跳过的零金额时，计划摘要中的 `skippedZeroAmounts` 记录跳过格数。
- 一行源数据只要任一映射语义列有值就会被计入，全空行跳过；空源单元格对应的目标保持空白，但该目标格仍必须为空、非公式、非合并。
- `verify` 可提供填后审核默认值；`tieout`、`cacheDir` 相对 profile 文件所在目录解析。命令行显式给的值优先；布尔项在 profile 开启时无法用命令行关闭（需要关闭时请改 profile）。

cells 分支目前只交付 `.xlsx` 输出，源数据可以是 `.xlsx` 或 `.xlsm`（只读）。

### Excel 全科目取数（subject）

适用于本机 2024 原版的 119 份实质性底稿、1 份现金流量表及 10 份其他项目表。覆盖 109 个编号、130 个文件、188 张登记表。新旧版独立识别，使用文件内容指纹匹配，文件改名仍可用，另存或改版后需要重新核实。每个模板登记了部分主要输入区域，未登记区域、审计结论、抽样和跨表判断需要单独处理。详见 [逐份实测表](docs/subject-coverage.md)。

当前分级以 [分级验收清单](docs/subject-acceptance.md) 和 `python -B quickfill.py subjects --compact` 为准。130 份登记模板中，23 份通过合成样本完整交付，107 份受阻。完整流程共尝试 26 份，EI3、HN、JE 仍被拦截。**通过仅覆盖已测试的样本和版本**。签认旧错、修复副本和真实业务的适用范围见 [实操流程](docs/practical-workflows.md)。

```powershell
python quickfill.py subjects
python quickfill.py subjects --compact
python quickfill.py subjects --template "ED 应收账款（新准则）.xlsx"
python quickfill.py fill --template "ED 应收账款（新准则）.xlsx" --data "余额表.xlsx" --profile "docs/subject-ed-example.json" --out "交付/ED.xlsx" --dry-run
```

单份模板查询会在版本指纹通过后只读扫描工作表。Agent 可从 `formulaPreflight.ifCurlyQuoteLocations` 直接获得 IF 末项疑似使用弯引号 `””` 的位置，例如 `["样本量!E30"]`。遇到提示时应复核该处的判断条件及模板版本。不得为消除错误代填风险等级或修改底稿公式。空列表仅表示本项未命中，查询成功不表示可以交付。批量目录查询不打开模板，不受此检查影响。

同一次扫描还会返回 `formulaPreflight.brokenReferenceLocations`。它列出公式中含 `#REF!` 的位置，包含条件公式未执行的分支和共享公式的跟随格，排除双引号文本、带引号的工作表名和单独的缓存值。2024 原版中 34 份模板的 77 个位置命中，JE 程序表 H35 至 H38 是其中 4 处。即使空白重算结果为 `{}`，仍应核实引用来源。此项只定位，无法判断本次条件是否触发，也不修改交付分级。

2024 库 130 份原版中，101 份有 137 处命中。其中 135 处原版缓存为 `#NAME?`。另两处分别是新旧版 HA 的“发函样本量确定及结果评估底稿”E30，因当前条件已匹配而显示 3。[49 份空白副本的独立重算报告](docs/quote-review.md)列出其中 57 处错误。2026-12-20 本机单轮测试中，增加失效引用预检后，总目录与 130 份模板的 `describe` 查询累计约 4.48 秒（在同一进程内连续查询，131 份结果的原有字段逐项一致），含指纹、分级、空白副本错误和外接函数查询，不含 Excel 重算及填写。诊断不改变验收分级。

`subjects --template` 还会读取 `blankRecalcErrors`，按完整 SHA-256 匹配原版空白副本的重算记录。返回 `null` 表示没有该版本的空白复算证据，`{}` 表示已测且未发现 Excel 错误值，非空对象按原表名和地址列出错误类型。表名原样保留，需按最后一个 `!` 拆分地址。查询只读取本地证据，当前填入的数据仍要重新审核，不能直接把这些地址作为既有错误签认。

[114 份受阻模板的空白副本报告](docs/blank-review.md)共列出 1,174 格错误。该报告保留当时的 114 份样本范围。后续 EY 和 KA 已通过完整交付，HN 和 JE 仍受阻。使用 `python -B scripts/blank_report.py` 可从 `workpaper_quickfill/blank_errors.json` 重新输出报告。

`subjects --template` 还返回只读的 `externalFunctionPreflight`：从工作表关系读取实际公式，识别 `_xll.*` 调用（2024 库实测均为 `_xll.cw_*`）；`calls` 列出原表名 `sheet`、`cell`、`functions`、`callCount` 和 `blankRecalcError`，`functionCellCounts` 按格统计函数，`errorClassification` 把现有空白重算错误分为 `directCall`（自身直接调用）、`possibleUpstream`（静态引用链可到达一个自身有已知错误的直接调用格，`rootDirectCalls` 给出依据）和 `unknownCause`（未能静态追溯，不等于排除外接函数）。分类输入是该版本的完整 `blankRecalcErrors`；原版已有的旧错误若未被静态链归入，会出现在 `unknownCause`，复核新增错误时应先减去原版缓存错误。`blankRecalcErrors` 为 `null` 时 `errorClassification` 也为 `null`；静态引用不解析定义名称、`INDIRECT`/`OFFSET`、外部工作簿链接、图表页/宏表或 VBA。共享公式、合并区域非锚点格、双引号字符串和含空格或感叹号的表名均按工作表 XML 处理。此预检只读，不安装或启用加载项，不修改公式或缓存，不改变验收分级；`possibleUpstream` 不证明因果，加载项状态需另行核实。[17 个版本、85 个新增错误的逐格证据](docs/external-function-review.md)（含 130 个已登记版本内 43 个直接调用格）可用 `python -B scripts/external_function_report.py --write` 重建。

登记版本直接调用的六个函数与 CaseWare Connector 的 Excel UDF 同名；模板根目录共 213 个 `.xlsx`，全目录扫描为 24 个文件、4,756 个直接调用格，其中 7 个未登记工作簿占 4,713 格，且还使用 `cw_entdesc`、`cw_field`、`cw_sdate_field` 等同族函数。本机未发现 CaseWare Working Papers/Connector，无法在加载项可用环境下复算；来源线索、只读核查和复验前置条件见[外接函数加载项来源与可用性核查](docs/external-function-addin.md)。未登记工作簿未纳入 17 个版本的 85 个新增错误或验收范围。

如需复核批量诊断结果，运行 `python -B scripts/quote_report.py INPUT.json`。输入为记录数组，每条包含 `templateId`、`name`、`locations` 和 `errors`。前两项来自已核实的版本，后两项分别为原始预检地址列表和空白副本重算得到的完整地址到错误类型映射。只有每个目标都在原址报 `#NAME?` 且没有其他错误时才算吻合。

Agent 先看 `subjects --template` 返回的 `code`、`templateId`、`guidance`、`toc`、`tables` 和 `acceptance` 分级记录（状态不是 `full-passed` 时不得直接交付）。配置中的 `subject` 必须填模板编号，例如 ED。根据本次业务选择表名与行，核对 `labels`、`columns` 和原表多层表头。`labels` 和 `balanceBasis` 是人工/Agent 核对的提示，当前运行时不会自动将来源科目名称与项目标签或金额口径做语义匹配。各表的 `ranges` 按起始行、结束行、允许写入的列、余额核对方式排列，首尾行均包含。最后一项为空表示该行无余额快捷规则。`HIJK借` 表示 H、I、J 对应期初、借方发生和贷方发生，K 为借方口径期末公式。成本和公允价值变动、金额和数量不可混用。EJ 和 FK 的“企业重分类后的未审报表数”按金额读取，含千分位的文本数值转换成数字后写入。

| 规则 | 范围 | 做法 |
|---|---|---|
| [balance 示例](docs/subject-ed-example.json) | 83 个版本有可用行 | 指定完整编码、科目名称和必要的辅助项。按余额表核对期初、借方、贷方与期末。再按模板公式方向写入三格，独立核对 Excel 期末结果 |
| [journal 示例](docs/subject-hr-example.json) | 21 个版本有可用行 | 按本期完整编码归集本币净额。确认本次列报方向，借为借减贷，贷为贷减借。核对未调整的本期审定行。需月度或上期联填时优先使用下文已支持的七科目 expense 配方 |
| [fields 示例](docs/subject-ex-example.json) | 130 个版本均可用此规则。其中 26 份目前只有此规则；规则可用不等于已通过验收 | 明确每个目标列的来源格，例如 `"B":"A2"`、`"C":"明细!B2"`。从工作簿读取已核实的值，拒绝空值、错误和公式。复杂拆分、专项台账或定性事项必须先取得依据 |

- 使用 `.xlsx` 或 `.xlsm` 作为数据源。多表工作簿须明确指定 `source.sheet`。余额表识别 A/B 编码和名称、C 辅助核算、D 币种、E 至 J 期初借贷、本期借贷、期末借贷的双行表头。序时账识别 F 列科目编码、K/M 列本币借贷，支持原始双行和标准单行表头。其他格式先归一化或明确指定来源格。
- 序时账规则要求目录 `periodEnd`（profile.toc 或 `--set periodEnd=...`），缺失或日期格式错误会在预检拒绝。选定编码行的月/日不得晚于该截止日；当前按截止日所在年份解释月/日，源表格式没有年份列，非自然年或跨年期间仍需人工核对导出期间。金额类列（如期初余额、审定金额、期初调整金额、账面余额、审计调整、重分类调整、本期增加/减少）会按分转换为数值；数量、比例、分类、计量层次，以及可能混含股数/系数的“本年数/上年数”列不做金额强转。
- 同一目标行的规则合并在一个 `entries` 条目中。ED 示例第 8 行位于关联方板块，C9 是模拟来源的辅助核算格。实际项目须同时核实关联关系、行号与分类。余额取数同时指定同一来源表的字段时，来源行必须相同。余额项目按人民币或本币计算，空白借贷侧按零处理，整行金额缺失时拒绝。序时账按完整编码匹配，不能把上级编码当作下级编码的前缀。含义不清的结转须先核实。工具不会自动判断应选哪家企业、期间和哪些下级科目。
- 配置示例使用合成数据。先复制配置并核实每项来源，再按 `toc` 支持的目录字段补充公司和期间。预演通过后去掉 `--dry-run` 正式运行。subject 直接读取工作簿，无需 Node 或填充助手。正式写入复用后台 Excel COM、完整重算、独立审核及逐格回读。仅支持原模板副本，拒绝 `--no-verify`、忽略全部占位符及 `--prior-data`。样例只允许同位置、同全文的原有占位符，没有默认签认任何公式错误。
- 结果中的 `plan.totalChecks` 和 `fill.verifiedTotals` 适用于余额和损益行。指定来源格时核对的是实际保存的值，额外业务勾稽按本次资料配置 `--tieout`。完整交付仍需通过独立审核，预演或局部取数成功无法证明整张底稿正确。
- 计划的 `plan.coverage` 显式列出当前阶段已核验和未判定的事项。模板指纹、输入区、余额行勾稽、序时账编码范围、期间月/日上限和明确来源格的有效性可标为 `passed`；项目标签语义、未选中的行、来源期间/年份（含明确来源格模式）以及填后重算/公式保真标为 `not_evaluated`。`not_evaluated` 不等于通过，最终交付仍需独立审核。`profile.version: 2` 的 `confirm` 可对来源期间/年份作具名接受（见下）；它只把人工确认记在 `assessment` 中，不会把 `plan.coverage` 的对应项改成 `passed`。

#### subject profile v2 的 `confirm`

`version` 省略或为 `1` 时保持原样，不能出现 `confirm`；`version: 2` 必须提供 `confirm`，且 v2 顶层目前只额外支持这一个键。设计中的 `templateSha256`、`layoutHash`、`acceptedUnresolved` 本轮尚未实现，出现时会按未支持字段以 `subject_invalid` 拒绝。下面只列新增的两个顶层键：

```json
{
  "version": 2,
  "confirm": {
    "confirmed": true,
    "mode": "balance",
    "year": 2025,
    "periodEnd": "2025-12-31",
    "currency": "CNY",
    "unit": "yuan",
    "balanceLayout": "split",
    "blankZero": true
  }
}
```

- `confirmed` 必须为 `true`；`mode` 必须等于由 `entries` 推导出的模式（`balance`、`journal` 或 `fields`）。
- `year` 为 1900–9999 的整数；`periodEnd` 使用现有日期解析（支持 5 种格式），其年份必须等于 `year`；若 profile 的 `toc.periodEnd` 存在，必须与 `confirm.periodEnd` 解析为同一天。
- `currency` 只接受 `CNY` 或 `人民币`；`unit` 只接受 `yuan`；`balanceLayout` 只接受 `split`；`blankZero` 必须为 `true`。
- 有效确认会在 `plan.confirmation` 输出不含金额的声明摘要；当前运行的 `assessment` 把 `period_scope`（`balance`/`fields`）或 `period_year`（`journal`）保留为 `not_evaluated`，并附 `accepted: true` 与 `acceptedBy: "confirm.periodEnd"` 或 `"confirm.year"`。这是人工确认，不是机器核出的期间。
- 缺失、字段不全、期间不一致或 v1 带 `confirm` 都以 `subject_invalid`、退出码 2 拒绝；错误消息不回显来源金额或客户名称。现有 v1 示例（`docs/subject-*-example.json`）继续有效。

### Excel 损益科目（expense）

七个科目都通过本机“底稿填充助手”的 `expense-core.js` 识别模板和读取序时账。HD、HE 复用其归集与写入计划。其余五个科目由本项目按标准空白模板的行列和公式生成计划。配置中的科目代码须与识别结果一致。

| 配置示例 | 科目 | 归集和填写范围 |
|---|---|---|
| [HC](docs/expense-hc-profile-example.json) | 6403 税金及附加 | 借减贷，审定表本期 C、上期 H，缺少的标准项目仅使用 B14、B15 预留位 |
| [HD](docs/expense-hd-profile-example.json) | 6601 销售费用 | 审定表和月度明细表，限制见下文 |
| [HE](docs/expense-profile-example.json) | 6602 管理费用 | 审定表和管理费用月明细表，使用前核实示例里的既有错误签认 |
| [HF](docs/expense-hf-profile-example.json) | 6603 财务费用 | 借减贷，利息收入和汇兑收益按减项反向列示，审定表和月表同步，保留冲回方向 |
| [HI](docs/expense-hi-profile-example.json) | 6111 投资收益 | 贷减借，审定表本期 D、上期 J，预留位 B8 至 B11 |
| [HJ](docs/expense-hj-profile-example.json) | 6301 营业外收入 | 贷减借，审定表本期 D、上期 I，明细表按月填写并列上年各月合计 |
| [HK](docs/expense-hk-profile-example.json) | 6711 营业外支出 | 借减贷，审定表本期 D、上期 I，月度明细表按月填写并列上年各月合计 |

**HC、HF、HI、HJ、HK 的使用边界**

- 按科目代码前缀和明确的项目名称归集。按分计算，只排除明确的损益或利润结转。无法判断的结转、未知项目、异常金额、需填月表但缺月份时，预演提示源行。不能用 `--allow-expense-warnings` 跳过这些问题。
- 核实来源后才填写 `overrides`。例如确认“捐赠款”均属于“接受捐赠”时使用 `{"6301|捐赠款|": "接受捐赠"}`。同名项目跨两期共用映射，需拆分的业务先整理来源。不要把“政府补助”笼统归到营业外收入。
- 本期和上期须分文件提供。事先核对账期及上期调整，确认上期净额可以作为上期审定数。仅有本期时移除 `source.prior`。序时账无年份信息时无法自动判断账期。
- 不自动补公式或修复外链。预演检查可用行、输入及调整区、必要公式和月份布局。写入后按分核对选中项目的本期审定数、两期合计及适用的月表合计，检查 `plan.totalChecks` 与 `fill.verifiedTotals` 是否一致。核对失败不会覆盖交付件。仍须核实项目归属及用户给出的跨表关系。
- 营业收入、营业成本、研发费用、其他收益等可用 `subject` 按指定编码填写已登记的审定行。上述七个 expense 配方另外保留原有项目归集功能。

本期序时账用 `--data` 传入，上期可选（可用 `--prior-data`，也可用 profile 的 `source.prior`，后者相对 profile 文件所在目录解析）。序时账支持 `.xlsx`、`.xlsm`、`.xls`。

```powershell
# 先看计划：只跑 Node 适配器，不写输出，也不需要 Excel COM
python quickfill.py fill `
  --template "HE 管理费用.xlsx" `
  --data "2026序时账.xlsx" `
  --prior-data "2025序时账.xlsx" `
  --out "交付\HE 管理费用.xlsx" `
  --profile "expense-profile.json" `
  --expense-home "D:\Projects\审计程序\底稿填充助手" `
  --dry-run

# 写入、重算并自动审核
python quickfill.py fill `
  --template "HE 管理费用.xlsx" `
  --data "2026序时账.xlsx" `
  --prior-data "2025序时账.xlsx" `
  --out "交付\HE 管理费用.xlsx" `
  --profile "expense-profile.json" `
  --verifier "D:\Projects\workpaper-verifier" `
  --expense-home "D:\Projects\审计程序\底稿填充助手"
```

`--set KEY=VALUE` 可重复，用于覆盖目录字段：`company`、`periodEnd`、`preparer`、`reviewer`、`preparedDate`、`reviewedDate`。示例：`--set company=甲公司 --set periodEnd=2026/12/31`。

#### 销售费用预演

```powershell
python quickfill.py fill `
  --template "HD 销售费用.xlsx" `
  --data "2026序时账.xlsx" `
  --prior-data "2025序时账.xlsx" `
  --profile "docs/expense-hd-profile-example.json" `
  --out "交付\HD 销售费用.xlsx" --dry-run
```

复制并修改 [HD 配置示例](docs/expense-hd-profile-example.json) 后再去掉 `--dry-run`。仅有本期时删除 `source.prior`，并省略 `--prior-data`。HD 示例未预签认任何错误。

- 仅支持标准空白 HD。审定表第 7 至 30 行的 C、D、E、I 列及月度明细表第 5 至 14 行和第 17 行的 C 至 N 列须为空。按 6601 前缀归集借方减贷方，跳过摘要含“结转”的分录。运费归入运输装卸费。
- 按项目核实审定表本期 C 列、上期 I 列与本期各月计划，再检查上年各月汇总。漏写跨月冲回、缺少月表、输入区已填等问题不能用 `--allow-expense-warnings` 绕过。月表 P 列按固定行引用审定表，后续录入调整前必须核对项目对应关系。
- 通用 HD 的样本量底稿 E30 有 `#NAME?`。另有 `销售费用截止测试!A16` 依赖 Excel 外接函数 `cw_clp`，本机重算报 `#NAME?`。请在加载项可用的环境核实截止日期。审核失败时不会安装交付文件。

#### 两科目共用规则

额外的跨表链接、取数来源和对应关系在实操时由使用者向 AI 说明。工具保留模板自带公式，不推断外部表格的取数规则。

- **计划门禁**：plan 中 `低置信度归属数 > 0` 或任一自检项 `ok=false` 时，默认不写入，退出码 2；请先看 `plan.warnings` / `plan.checks`，用 `profile.overrides` 修正归属或检查数据。只有显式传 `--allow-expense-warnings` 才放行，并在结果 `warnings` 中留下记录。
- **行编辑**：plan 的任一 job 含 `insertCount`、`insertRow` 或 `deleteRows` 时，预检直接以退出码 2 拒绝，不写任何输出（本工具不做插行/删除行；模板预留项目行不足时请先人工调整模板）。
- **写入**：适配器生成的 jobs 交给 `excel_batch.ps1 -Action fill-batch`；Excel COM 在隐藏会话中复制模板、写入、完整重算、保存，以免未变更的外接函数沿用过期缓存。`writtenCells` 必须等于计划写入格数，否则拒绝交付。原模板、序时账、profile 不被修改。
- **既有错误**：`excel_batch` 因模板原有错误格导致的 `ok=false` 不直接当作写入失败；只要实际写入完成、格数一致，仍交给独立审核判断。
- **不使用独立审核时**：传 `--no-verify` 而 `excel_batch` 已在写入/重算中发现公式错误格时，本工具不会把填写当作成功（退出码 1）——已知错误必须有独立审核或显式接受，不能靠关闭审核隐藏。
- **审核**：写入成功后调用 `audit_verify.py verify --delivered ... --template ...`（支持 `--stale-year`、`--cutoff`、`--tieout`、`--cache-dir`、`--allow-placeholders`）。`--recalc` 对 expense 无额外作用：写入阶段已经重算，结果中会记一条忽略提示，不再把 `--recalc` 传给 verifier。
- **审核结论与退出码**：审核以 `audit_verify.py` 的 JSON 与其进程退出码一致为准（`rc=0` 对应原始 `passed=true`，`rc=1` 对应原始 `passed=false`）。退出码与 JSON 不一致时不采信本次审核；原始失败保留在脱敏后的 `verification` 与 `verificationEffective` 中。
- **脱敏输出**：expense 分支的 `plan`/`warnings` 会隐藏 `「…」`内的文字、待写值和低置信度提示中 `待确认归属：… →` 的源项目名；当前/上期只报告记录数与跳过数，不报告源工作表名。结果里的 `verification` 只保留类型、`sheet!cell` 位置、错误值和模式（或检查计数），不含单元格内容、金额、公式文本或长消息，并带 `"redacted": true`。`verification` 被脱敏前的原报告仍用于验收判断；如需诊断模板既有问题，请直接核对模板副本。
- **既有错误**。启用审核且配置了 `verify.acceptedExistingErrors` 时，Excel 在同一批处理中先对一份零写入的模板副本完整重算，再在另一份副本填写并完整重算。仅当签认清单、空白副本重算后的错误单元格、填后审核的 `excel_error` 三者位置和错误值一致时才接受。模板缓存过期时以本机重算为准。未命中的签认列在 `unusedAcceptedExistingErrors`。原始结果保留在 `verification`，结合签认后的结论见 `verificationEffective`。预演不运行 Excel，不能证明实际审核会通过。
- **占位符**。默认拦截。若已确认模板内的固定文字可以保留，可设 `verify.allowExistingPlaceholders: true`，系统按同一工作表、同一格、完整文本逐一比对。新增、移位或改写后仍命中占位符规则的内容会被拦截。原样保留的数量见 `verificationEffective.unchangedPlaceholderCount`。旧配置 `allowPlaceholders: true` 和 `--allow-placeholders` 会跳过全部扫描，并在审核时产生警告，不能与原文比对同时启用。
- 两期均无可填发生额时预检失败。存在跨月冲回时仍需核对各月明细，不能仅凭全年净额为零跳过。

profile 示例见 [docs/expense-profile-example.json](docs/expense-profile-example.json)：

```json
{
  "kind": "expense",
  "subject": "6602",
  "source": {"prior": "2025序时账.xlsx"},
  "toc": {
    "company": "甲公司",
    "periodEnd": "2026/12/31",
    "preparer": "编制人",
    "reviewer": "复核人",
    "preparedDate": "2026/12/31",
    "reviewedDate": "2027/01/10"
  },
  "overrides": {"6602|法律服务费|": "法律费用"},
  "verify": {
    "allowExistingPlaceholders": true,
    "acceptedExistingErrors": [
      {
        "location": "细节性测试样本量确定及结果评估底稿!E30",
        "errorValue": "#NAME?"
      }
    ]
  }
}
```

说明：

- `source.prior` 可选；`--prior-data` 显式给出时优先。本期序时账由命令行 `--data` 给出。
- `toc` 是目录字段默认值，`--set` 可覆盖；未填 `company` / `periodEnd` 会在结果中给出提示。HD、HE 沿用 `expense-core.js` 的目录布局。其他五个科目按标准目录 C2、F3、C4、F4、C5、F5 写入。
- HD、HE 的 `overrides` 键形如 `6602|费用项目|辅助项`（辅助项为空时为 `6602|费用项目|`），值为目标底稿项目名。key 的组成与 `expense-core.js` 的 `mappingKey` 一致；值的名称必须能被模板审定表/月明细识别。由于默认输出的低置信度提示会把源项目名脱敏，本工具只提示待确认数量；需要确定具体键时，请在底稿填充助手现有的“归属核对”界面查看源项目、辅助项和目标标签，按上述键格式写入 profile 后再重跑本工具。
- `acceptedExistingErrors` 的每一项是 `{location, errorValue}`，`location` 与 `errorValue` 必须同时精确匹配才会豁免；重复位置、缺少 `errorValue` 或错填错误值都会在预检或审核中被拒绝/提示，不会默默放过。系统不会自动签认任何错误。当前 HE 通用指引模板的 `细节性测试样本量确定及结果评估底稿!E30` 存在既有 `#NAME?`，仅当你确认该格可接受时才保留这一项；模板修复后它不会命中，并会出现在未命中提示里。
- `verify` 还支持 `staleYears`、`cutoff`、`tieout`、`cacheDir`、`allowPlaceholders`（布尔项在 profile 开启时命令行不能关闭）；`recalc` 在 expense 分支被忽略。

expense 使用七类标准 `.xlsx` 模板，不接受含插入或删除行的计划。

## 输出与退出码

stdout 是一份 UTF-8 JSON；失败详情在 `failures` 数组，Word/Excel 引擎的尾部输出在对应 `engine`/`fill` 字段。expense 分支的 `verification` 已按上节规则脱敏，并带 `"redacted": true`；本工具自己的 `plan`/`warnings`/`fill` 也不输出计划值或审核报告中的单元格内容。常见结果：

```json
{
  "command": "fill",
  "kind": "word",
  "passed": true,
  "exitCode": 0,
  "failures": [],
  "verification": {"passed": true}
}
```

| 退出码 | 含义 |
|---|---|
| 0 | 预检/生成/填后审核均通过；`--dry-run` 时为预检通过 |
| 1 | 写入阶段、引擎执行或填后审核失败。审核未通过的文件不会安装到交付位置 |
| 2 | 参数、profile、门禁、预检或环境错误；通常没有写任何输出 |

### `assessment` 与严格门禁 `--require-tie`

`subject` 与 `expense` 两类 Excel 填写结果新增顶层 `assessment`（`schema: "wqf.assessment.v1"`）。它是只读聚合报告，不移动或改写已有的 `plan`、`verification`、`passed`、`exitCode` 等字段。Word 与 cells 分支不返回该对象，`--require-tie` 也不适用于它们。

- `phase` 为 `plan`（预演或写入前失败）或 `complete`。`tied` 仅在 `phase="complete"`、`status="clean"`、`consistent=true`、`passed=true` 且 `exitCode=0` 时为 `true`；预演永远是 `false`，不会把“预演通过”读成可交付。
- `status`：任一步骤 `error` → `degraded`；存在未接受的 `failed` → `attention_required`；存在必需但未接受的 `not_evaluated`/`skipped` → `partial`；没有任何已评估步骤 → `not_evaluated`；否则 `clean`。未知覆盖状态、缺失或结构异常的审核证据一律不按通过处理。
- `steps` 汇集计划自检、subject 的覆盖检查、独立审核检查项和顶层失败类型。每步带 `id`、`status`、`required`、`accepted`、`severity` 和 `source`；`exceptions` 和 `notEvaluated` 给出需复核的步骤编号。
- `verify.formulaPreservation`、`verify.excelErrors`、`verify.sumRanges`、`verify.placeholders` 是必需的审核项；`complete` 阶段若没有独立审核记录、必需检查未执行或审核报告结构异常，不会得到 `clean`。`--no-verify` 与严格门禁合用会因为没有独立审核而被拦截。
- `accepted` 表示有具名依据的人工接受，不等于 `passed`：v2 `confirm` 只按 `confirm.periodEnd`/`confirm.year` 接受 `period_scope`/`period_year`（缺少或来源不匹配不生效）；`verify.allowExistingPlaceholders` 或 `verify.acceptedExistingErrors` 接受相应审核失败；`--allow-expense-warnings` 把放行的计划自检和待确认归属记为 `failed` 且 `acceptedBy: "--allow-expense-warnings"`。已接受项不阻断 `clean`，但仍出现在 `exceptions`/`notEvaluated` 中；这些开关是显式人工决定，使用前应核对原因。`counts.accepted`、`counts.requiredUnresolved` 可用于快速筛查。
- `consistent` 校核 `passed`、`exitCode`、`failures` 与聚合结论是否自相矛盾：`passed=true` 必须配 `exitCode=0`，`passed=false` 必须配 `exitCode` 1 或 2；`verification` 存在时还要求可读的 `verification.passed` 与 `verificationEffective`，后者的布尔值/数组/非负整数类型均须正确。缺失或结构异常按失败处理。不一致时给出 `consistencyFinding`，必要时追加 `assessment.consistency` 步骤。`assessment` 本身不改 `passed`/`exitCode`，只有下列严格门禁会在原本通过时升级。

`--require-tie`（命令行）或 `verify.requireTie: true`（布尔值，subject/expense profile）启用严格门禁，默认关闭。原有 0/1/2 的失败语义不变，也不新增退出码：

- 只对原本 `passed=true` 且 `exitCode=0` 的结果生效；并将结果升为 `passed=false`、`exitCode=1`，追加 `subject_not_tied` 或 `excel_not_tied`。已有 1/2 失败不会被改写。
- 预演只检查计划阶段 required 项（v1 的 B 类期间/年份项没有确认依据时会拦；v2 缺少有效 `confirm` 则会在进入该检查前以 `subject_invalid` 拒绝）；正式运行在写入前检查计划、安装前再检查完整审核，未通过时不会安装或覆盖 `--out`。
- Word 与 cells profile 不能使用该参数：命令行返回 `require_tie_unsupported`、退出码 2；cells profile 内的 `verify.requireTie` 也会被拒绝。`verify.requireTie` 必须是布尔值，否则 profile 校验失败。

例如，不带确认块的 v1 subject profile 预演会给出 `clean` 但 `strict=false`；同时传 `--require-tie` 时则变为 `attention_required`、退出码 1，并仍保留逐项 `notEvaluated` 供定位。完整示例可从任意 `fill --dry-run` 的 JSON 中查看 `assessment.steps`。

## 安全与验证原则

- 不改 `--template`、`--data` 原件，不把客户数据写进测试/仓库；`--out` 与任一输入同路径会被拒绝；
- Word 只将**黄色**高亮视为模板填充槽位，其他颜色高亮不误报；
- 自动识别模式不能绕过生成前门禁；没有任何有效规则时拒绝生成；
- Excel 只做“只写值”的外科式补丁，公式保真、结构保留由 `xlsx_fast.py` 负责，`audit_verify.py` 再做独立验收；
- HD 和 HE 使用本机 `expense-core.js` 的写入计划，其余五科目使用 `profit_plan.cjs`。Excel COM 在副本上写入并完整重算，原模板和序时账保持不变。写入格数或回读值与计划不一致时拒绝交付。
- expense 只按填前重算结果和明确签认接受既有错误。公式改写、SUM 范围和勾稽失败均阻断审核。保留模板占位符前需核实其用途。
- expense 分支不把计划值、引擎尾部或 verifier 的单元格内容输出到 stdout；真实试跑输出放在 `D:\Temp` 并在验证后清理，不进入仓库或本说明；
- 自动化无法判断“模板固定示例文字在语义上是否应删除”，也无法代替人工复核最终业务内容。

两个 Excel 分支都在临时副本上审核，核对公式保真、错误格、SUM 范围和已配置的检查确实执行。审核后重新打开最终工作簿，按写入计划比对每个目标的值和类型，再安装到目标位置。即使指定 `--no-verify`，逐格回读仍执行。回读一致只能证明实际写入与计划相符，无法代替对计划来源和业务口径的核对。

## 测试与复核

```powershell
cd D:\Projects\workpaper-quickfill
python -B -m unittest discover -s tests -p test_*.py -v
```

测试使用合成数据及登记模板，运行结果与跳过项以本机全量 CI 为准。批量回归覆盖报告错序、文件和模板错配、审核进程异常、布尔开关误填及失败时保留旧件。以下列出部分专项测试。

- 交付证据校验 7 项，批次一致性 3 项。核对模板版本、独立回读、合计数、失败时未生成交付件，以及批次是否重复或缺失。

- Word 分支 8 项，包含金额篡改、槽位顺序和合并明细。Word 文档扫描 7 项。Excel cells 12 项，包含源数据错误、数值精度、伪造写入格数、缺失审核证据等场景。交付保护 3 项，覆盖 Word、cells、expense 在审核失败时不安装新件、不覆盖旧件。
- 空白副本查询 12 项，汇总报告 6 项，涉及精确版本匹配、重复键、地址、错误分类以及未测和零错的区别。
- 交付复验选取 5 项，覆盖完整批次、选取范围、证据隔离和非法参数。
- 失效引用 5 项，弯引号预检 4 项，诊断报告 16 项，覆盖错误错位、类型不符、额外错误以及工作表名末尾的合法空格。
- CLI 紧凑输出 4 项，覆盖科目查询保留全部字段、去掉 `assessment.steps` 并压缩 JSON、默认保留全量明细，以及保持退出码且不修改原 payload。
- 外接函数定位 12 项，覆盖共用工作表读取、直接调用、共享公式跟随格、合并区域非锚点公式、公式内字符串、表名空格/感叹号/撇号、关系映射、空证据与零错区分、单份查询与目录查询隔离、证据与报告的一致性，以及模板根目录 213 个工作簿的直接调用扫描。
- Excel subject 分支 31 项，覆盖查询结果隔离、版本与清单一致性、辅助项唯一性、来源错行、借贷不平、缺值与精度、金额列标题的数值转换、序时账期间缺失/越界、计划覆盖状态、结转、禁用审核拒绝、重复目标、真实 Excel 回读，以及分级验收清单与模板目录、`docs/subject-coverage.md`、`docs/subject-acceptance.md` 的映射和计数，`subjects` 的状态与汇总，缺清单、未知状态与超出证据的通过声明的拒绝；新增 v2 `confirm` 字段、期间/年份一致性、B 类接受及 `--require-tie` 计划门禁（含非 dry-run 在写入前拦截）。
- assessment 聚合与严格门禁 24 项，覆盖错误内容及顺序、计划/完成状态、必需覆盖与审核检查、缺失或未知状态、接受项与 acceptedBy 限制、审核有效结论及原始 verdict 缺失/类型异常、失败类型与脱敏、`--require-tie` 升级条件、v2 接受、`--allow-expense-warnings` 记入 accepted、passed/exitCode 配对一致性，以及 CLI、Word、cells profile 对不支持参数的处理。
- 金标准基准 4 项，覆盖 11 个用例的目录与层、金额按分比较/空值/容差/多余键的严格性、全部用例的评测器自证，以及人为改错期望值必须报红。
- Excel expense 分支 29 项，覆盖求和范围诊断和脱敏、七科目计划、两期同一文件拒绝、减项方向、缺失审定公式、合计差一分拒绝、CLI 分流、Excel COM 实写、跨月冲回、上年汇总、模板结构和调整区保护、既有错误比对、新增错误拒绝、占位符全文比对、脱敏及审核退出码；新增计划阶段 assessment、complete 阶段缺少独立审核时安装前拦截，以及 `verify.requireTie` 覆盖。缺少 Node、桌面 Excel 或外部工具时相关测试会跳过。

本地 CI：`python -B scripts/ci.py --quick` 运行语法、JSON、`subjects` CLI 与状态清单自检，由 `.githooks/pre-commit` 调用；`--full` 再运行全量 unittest 和基准评测器自证，由 `.githooks/pre-push` 调用。命令与边界见 [docs/ci.md](docs/ci.md)。

金标准基准 v0 位于 `benchmarks/`，共 11 题，入口与分层口径见 [基准说明](benchmarks/README.md)，本机 2026-12-20 全层原始报告见[基线报告](benchmarks/reports/2026-12-20-baseline.md)。本机 `--layer all` 的真实读数：评测器 selftest 11/11 校准通过；plan 7/7 有效题通过 + 3/3 故障拦截；excel 3/3 + 1/1（EI3 按预期拦截）；oracle 7/7 + 1/1，另有 1 个 not_run（EI3 已被拦截、无 L1 交付可盲核）。没有非预期失败或误放过；ET/HC/JA 的完整交付配置显式允许保留原模板占位符 5/5/2 处。E1（FinancialAuditBench AP）仅作外部 oracle 校准，不计入中文模板通过率；该数字也不是 130 份模板的支持率。

本机性能对照（2026-12-19）。同一 Python 进程内调用填写函数，每个场景各 3 次取中位数，单位为秒。Excel 使用 2,000 行合成源表末段的 60 个固定来源，Word 使用 2 份可见正文、1 条隐藏行和 1 份合并版。完整填写包含审核，不含 Python 本身的启动时间、Office 导出 PDF 或费用底稿 COM 重算。

| 场景 | 优化前 | 优化后 |
|---|---:|---:|
| Excel 固定格预演 | 2.041 | 0.084 |
| Excel 固定格完整填写 | 2.455 | 0.790 |
| Word 预演 | 0.542 | 0.026 |
| Word 完整填写 | 1.350 | 0.088 |



通用模板复验（2026-12-19）使用合成序时账和随附配置，Excel 只在临时副本上写入，原件逐字节不变。两份模板的公式保真和 SUM 范围检查均通过。

| 模板 | 实写 / 计划 | 保留公式 | 原样占位符 | 审核结果 |
|---|---:|---:|---:|---|
| HE 管理费用 | 8 / 8 | 1,548 | 14 | 原始审核有 E30 错误和占位符，按示例签认及原文比对后通过 |
| HD 销售费用 | 14 / 14 | 487 | 9 | 本期、上期合计及月表一致，E30 与 A16 均报 `#NAME?`，审核未通过 |

全科目复验（2026-12-20）。按原始 XML 复查 17,232 个候选输入格，均为空且不在合并区域或隐藏行列中。核对 706 个余额行和 177 个序时账行的公式位置。每份模板实际选一条合成记录写入临时副本，130 份共回读 296 格，123,963 个原始公式均保留。111 份重算报错。首批 4 份另走完整交付流程，ET、HC、JA 通过，EI3 因求和范围及 Excel 错误被拦截。[样本与复验记录](docs/subject-coverage.md)与[当前分级](docs/subject-acceptance.md)分别保留。本机一次进程内生成这 130 条合成计划约 0.93 秒，未计 Excel 启动、写入、重算和独立审核。

追加的 17 份使用独立指定的工作表、地址和合成值。13 份通过，逐格核对 29 个输入值，另核对应付股利和递延所得税负债的期末余额，以及 FK 的 I6 合计。FK 复验样本已更新，原来的 1 格样本有 12 处重算错误，缺少逐格记录，无法确认其根因。最新样本共回读 297 格，有 110 份重算报错。只允许保留原样占位符，未签认 Excel 错误。以下记录为早期 4 份未交付样本的只读复查结果。当前状态见[分级验收清单](docs/subject-acceptance.md)。

| 模板 | 拦截项 | 复核位置 |
|---|---|---|
| EY 商誉 | 求和范围 | 商誉审定表第 9 行的 15 处提醒涉及第 12 行账面价值，后者依赖第 9 行，直接扩大求和范围会引入循环引用。 |
| HN 非经常性损益、每股收益 | 求和范围 | 基本每股收益 C29、D29 计算股份数。被提示的第 28 行单位是月。 |
| KA 递延所得税资产 | 求和范围 | 期初与期末测算表的 E、H、J、K 列第 24、25 行。第 25 行为薪酬小计，第 24 行为组计，第 39 行另汇总各组。 |
| JE 持续经营 | Excel 错误 | JE 程序表 H35 至 H38 的条件公式含 `#REF!`，当前显示空白也需核实失效引用。 |

复跑时指定全新目录，需本机 2024 模板、Excel 和独立审核工具。只复查部分模板可使用以下命令。

```powershell
python -B scripts/run_delivery_batch.py --codes EY HN KA JE FK --out D:\Temp\wqf-delivery-selected
```

`--codes` 从该脚本的 17 份合成样本中按完整编号选取。指定编号时只输出各编号记录及 `delivery-selection.json`，不得用它更新整批验收清单。重复或未知编号在创建目录前报错。退出码 0 表示证据已采集，每份结论看 `passed` 和 `outputExists`。

选取复验受阻时，`diagnostics` 列出求和与 Excel 错误位置。费用或科目填写还可直接查看 `verification.failures`。求和提醒中的 `sumRange` 是审核器报告的区间，复合公式还可能单独引用其他行。`missedRows` 仅供定位疑似漏计行。先核对单位、小计边界和引用关系，禁止据此自动扩大范围或豁免审核。

2026-12-20 本机复验中，FK 通过并回读 2 格，按配置保留 4 个原有占位符。EY、HN、KA 分别有 15、2、16 处求和提醒，JE 有 4 处 Excel 错误。四份均未生成交付件，五份均通过公式保留检查。

不指定编号时运行完整 17 份。

```powershell
python -B scripts/run_delivery_batch.py --out D:\Temp\wqf-delivery-17
```

脚本在临时副本运行，输出逐份记录和汇总 `delivery-batch.json`。退出码 0 表示完整采集到 17 份证据，每份是否通过看 `passed`。复核[本批证据](docs/delivery-batch.json)及失败原因后才可更新分级。运行 `scripts/render_subject_status.py` 的 `build`、`render`、`check` 依次重建并核对状态，缺项、重复、指纹或公式数量不符时拒绝生成。

新增五科目复验（2026-12-20）。使用合成两期序时账及各自的示例配置，修改上期文件路径，在通用模板的临时副本上完整重算。逐一核对写入金额、项目名称及 68 项公式结果。六份原件逐字节不变，1,772 个原模板公式均保留。未签认任何错误。未通过审核的五份副本没有安装到交付路径。

| 模板 | 实写 / 计划 | 核对结果数 | 保留公式 | 审核结果 |
|---|---:|---:|---:|---|
| HC 税金及附加 | 9 / 9 | 4 | 180 | 通过，含地方教育附加预留行 |
| HF 财务费用 | 17 / 17 | 20 | 268 | 拒绝，样本量底稿 E30 为 `#NAME?` |
| HI 投资收益（新） | 8 / 8 | 4 | 404 | 拒绝，分析表 J2 为 `#REF!` |
| HI 投资收益（旧） | 8 / 8 | 4 | 384 | 拒绝，分析表 J2 为 `#REF!` |
| HJ 营业外收入 | 12 / 12 | 18 | 299 | 拒绝，审定表 A6 为 `#N/A`、C6 为 `#NAME?` 等 31 处 |
| HK 营业外支出 | 12 / 12 | 18 | 237 | 拒绝，审定表 A6 为 `#REF!`、C6 为 `#NAME?` 等 8 处 |

复验只覆盖选取的合成业务和本机模板版本。使用时应核实外接函数、引用来源及上期调整。更换模板后重新预演与审核。



## 目录

[开发导航](docs/architecture.md) 按改动类型列出代码入口、对应测试和扩充科目的验证步骤。

```text
workpaper-quickfill/
  quickfill.py                     根目录 CLI 入口
  workpaper_quickfill/
    cli.py                         统一命令行
    word_fill.py                   Word 填前门禁/填后审核调度
    docx_scan.py                   Word XML 扫描与验收
    excel_fill.py                  Excel cells profile 预检/写入/审核
    excel_common.py                Excel 共用参数、转换、审核命令与回读
    batch_fill.py                  批量参数检查、计划、临时副本和分批写入
    batch_verification.py          分组调用独立审核，核对文件和报告后逐份交付
    expense_fill.py                费用与科目计划、写入和重算调度
    expense_verification.py        费用与科目审核、旧错签认和脱敏
    assessment.py                  assessment 聚合与严格门禁判定
    js/expense_adapter.cjs         Node 适配器（调用 expense-core.js）
    subjects.py                    全科目查询、来源定位和计划生成
    external_functions.py          外接函数只读定位与静态引用分类
    subject_layouts.json           版本指纹、登记行列与核对公式位置
    js/profit_plan.cjs             HC、HF、HI、HJ、HK 写入与合计核对计划
    runner.py                      子进程封装、年度参数与文件发布
  vendor/word_batch_generator/     上游 Word 引擎（MIT，见 UPSTREAM.md/LICENSE）
  docs/excel-profile-example.json  去敏 profile 示例
  docs/expense-profile-example.json HE 管理费用去敏 profile 示例
  docs/expense-hd-profile-example.json HD 销售费用去敏 profile 示例
  docs/expense-{hc,hf,hi,hj,hk}-profile-example.json 新增五科目配置示例
  tests/                           合成夹具测试
```

## 许可与致谢

本项目采用 MIT License。Word 引擎来源与版本见 `vendor/word_batch_generator/UPSTREAM.md`，其原始 MIT LICENSE 保留在 vendor 目录内。Excel 写入与验收复用 [workpaper-verifier](https://github.com/Lee2277-t/workpaper-verifier) 的 `xlsx_fast.py`、`excel_batch.ps1` 与 `audit_verify.py`；expense 分支复用本机“底稿填充助手”的 `expense-core.js` 及其 SheetJS 依赖。本仓库不重复打包这些外部文件，使用时需在本机可用。
