# 实战操作手册：底稿填写、签认与批量交付路线

> 适用范围：本仓库 `quickfill.py` 的 Excel 底稿填写路线。示例只使用合成占位名称与相对路径；请按本次项目替换模板、数据、profile 和输出路径。原模板、原始单据与 profile 均只读，所有产物写入独立工作副本。  
> 约定：命令均在仓库根目录执行；`python` 指当前环境的 Python 3.11+。所有命令向 stdout 输出 JSON：`exitCode=0` 表示通过，`1` 表示写入或填后审核失败，`2` 表示参数、计划门禁、预检或环境错误。自动化调用可加 `--compact` 输出单行 JSON（`fill-batch` 同时去掉逐任务 `assessment.steps`；排障时移除该参数）。

## 从余额表生成科目配置草稿

Agent 已从本次资料核实目标行和完整科目编码时，可用 `draft-subject` 生成 `kind: "subject"` 的余额表配置。下例中的编码为合成示例，目标行从 1 开始计数。

```powershell
python -B quickfill.py draft-subject --template "templates/FI 应付股利.xlsx" --data "data/余额表.xlsx" --balance "应付股利审定表!6=9001" --profile-out "fi-draft.json" --compact
if ($LASTEXITCODE -eq 0) {
    python -B quickfill.py fill --template "templates/FI 应付股利.xlsx" --data "data/余额表.xlsx" --profile "fi-draft.json" --out "交付/FI.xlsx" --dry-run --compact
}
```

- 每行使用一个 `--balance "工作表!行号=编码"`。程序按登记模板的指纹和可填行校验，识别双行表头并核对所选科目的名称、币种、金额精度及余额滚动关系。若多个工作表都像余额表，请用 `--source-sheet "本期余额表"` 指定。缺失、重复或需要拆分的编码请先核实，涉及辅助核算的复杂映射可手工填写 profile。
- 默认只返回 JSON。指定 `--profile-out` 时只新建配置文件，已有文件保持原状。输出的 `sourceRows` 按 `profile.entries` 的顺序列出来源行号。请复核科目名称、目标行含义、主体和期间。草稿包含科目编码及名称，按项目资料保管。
- 草稿通过只说明所选映射通过计划检查。命令不自动分配目标行，不推断跨表关系，不代签既有错误。失败时请勿沿用同名旧配置。

## 从序时账生成科目配置草稿

```powershell
python -B quickfill.py draft-subject --template "templates/HR 研发费用.xlsx" --data "data/序时账.xlsx" --journal "研发费用审定表!6=借:660401" --period-end 2026-12-31 --profile-out "hr-draft.json" --compact
```

- 每个目标行使用一个 `--journal`。同一行需要汇总多个完整编码时用英文逗号分隔，如 `借:660401,660402`。借方列报取本币借方减贷方，贷方列报相反。请先确认方向和编码范围。一个任务只选余额表或序时账之一。
- 支持月、日分列的序时账，摘要、科目编码和名称在 E 至 G 列，借贷本币金额分别在 K、M 列。多个候选表时用 `--source-sheet` 指定。程序按必填截止日所在年份校验所选编码的月日，晚于截止日会失败。账簿实际年份、币种和单位仍需复核。
- `journalStats` 给出计入行数、跳过的损益结转行数和日期核对行数。无法确定范围的结转摘要会阻止生成。草稿不复制凭证摘要或逐笔金额。

## 批量生成科目配置

将已核实的映射保存为 `request.json`。同一清单可混合两类任务，工作簿和交付路径相对该清单解析。需要指定工作表时，在对应任务中增加 `sourceSheet`。

```json
{
  "jobs": [
    {
      "template": "templates/FI 应付股利.xlsx", "data": "data/余额表.xlsx",
      "out": "交付/FI.xlsx", "balance": ["应付股利审定表!6=9001"]
    },
    {
      "template": "templates/HR 研发费用.xlsx", "data": "data/序时账.xlsx",
      "out": "交付/HR.xlsx", "journal": ["研发费用审定表!6=借:660401"],
      "periodEnd": "2026-12-31"
    }
  ]
}
```

```powershell
python -B quickfill.py draft-batch --manifest "request.json" --out-dir "草稿01" --compact
if ($LASTEXITCODE -eq 0) {
    python -B quickfill.py fill-batch --manifest "草稿01/jobs.json" --dry-run --summary
}
```

全部任务通过计划检查后，程序在新目录中保存每个科目的 JSON 和 `jobs.json`。已有目录、已存在或重复的交付路径、输入路径冲突、无效映射都会阻止整批生成。清单内的配置路径相对 `jobs.json`，工作簿路径为本机绝对路径，请将整个目录按项目资料保管。

以上两步均不写入 Excel，也不会自动添加 `confirm` 或 `verify`。逐项复核时去掉 `--summary` 查看完整预演，核实主体、期间、目标行和金额，再按下文流程完成签认、填写和填后审核。

## 0. 总览矩阵：先判断走哪条路线

| 场景 | 规模与依据 | 触发条件 | 标准路线 | 原模板公式 | 既有错误签认 |
| --- | --- | --- | --- | --- | --- |
| 直接零错交付 | 23 份（分级验收 `full-passed`） | 该模板已有完整交付证据，且本次数据/profile 的预演与填后审核通过 | `fill --dry-run --compact` → `fill` 或 `fill-batch` | 不改 | 不需要 |
| 不改公式、显式签认 | 54 份（只读扫描 `canClearWithSignoffOnly=true`） | 空白副本仅有已证实根因的 `#NAME?`（弯引号或 `_xll.*` 外接函数直接/上游传播），无 `#REF!` 等阻断项 | `preflight-signoff`（原模板或受控修复副本）→ 人工核对 → 写入 `verifySnippet` → `fill` | 不改 | 需要，仅限建议清单 |
| 副本外科修弯引号 | 45/49 份 P2 真机一次通过（详见第 3 节） | 原模板公式含未加引号的中文弯引号 `“` `”`，命中 `quote_preflight`；可接受“受控修复副本”作为输入 | `repair-quotes --template ... --out-dir ...` →（可选 `preflight-signoff` 只列剩余 `_xll.*`）→ `fill-batch --manifest ... --compact` | 原模板不改；副本仅替换命中格的 `<f>` 文本 | 实证通过的 45 份不需要；需签认时只用协同输出清单 |
| P6 分层处理 | 49 份 / 1,073 个空白重算错误格：Tier 1 14 份、Tier 2 HJ 1 份、Tier 3 34 份 | 空白副本重算仍报错，需按根因分层（详见第 4 节） | Tier 1：`repair-quotes` + 填已登记分母/目录日期；Tier 2：`repair-quotes` + `preflight-signoff`；Tier 3：回模板维护方修 `#REF!` | Tier 3 不得用删公式/杀错误值绕过 | 仅 Tier 2 外接函数等已证实项可签认 |

> 这四行来自不同证据维度（验收分级、只读签认扫描、P2 真机批次、P6 空白重算拆解），彼此存在交叠，不能相加当作 130 份模板的互斥分区。  
> 先查模板再动手：`python -B quickfill.py subjects --template "templates/EQ 固定资产.xlsx" --compact`，核对指纹、`code`、`tables`/`labels`、验收状态与预检提示。默认缩进输出与 `--compact` 的差别只在 JSON 排版与 `assessment.steps` 明细。
> `repair-quotes → preflight-signoff` 协同：对受控修复副本运行 `preflight-signoff` 会透出 `quoteRepairedCopy: true` 与 `resolvedByQuoteRepair`。已由弯引号修复消除的 `#NAME?` 归入 `resolvedByQuoteRepair`，不再误报进 `manualReviewRequired`，也不会生成多余未用签认；P5 只输出剩余 `_xll.*` 签认项，纯弯引号 P2 输出 `acceptedExistingErrors: []` 且 `manualReviewRequired: []`（无需签认）。
> R13 真机闭环后，P5 5 份与 R12 P2 49 份合计 54/54 份只读可签认模板均已完成真实 Excel 验真；Tier 1 14/14 份同样收官（详见第 3、4 节）。以上均属于受控副本/签认实证，不等同于未改原模板的 `full-passed`。

## 1. 前置约定与安全底线

- **不覆盖原件**：`--out` 不得与 `--template`/`--data` 同路径；`fill-batch` 会在写入前拦截重复输出路径。需要替换旧产物时显式传 `--overwrite`，并先确认旧产物可丢弃。
- **不放宽门禁**：`subject` 不接受 `--no-verify`、忽略占位符与 `--prior-data`；`--allow-expense-warnings`、`--allow-placeholders` 不是常规开关，只应在逐项核实后作为具名例外使用。审核未通过时不会把产物安装到交付位置。
- **不猜公式**：`#REF!`、`#DIV/0!`/`#VALUE!`/`#NUM!`、未知根因 `#NAME?` 或求和范围截断，不得通过删除公式、改公式或手工预签认来“清零”。
- **受控副本可识别**：`repair-quotes` 生成的修复副本会按精确 SHA-256 在 `repaired_quote_aliases.json` 中登记来源；任意改动 1 个字节都会被 `subjects.identify` 拒绝为“与登记的 2024 原版不一致”。
- **真日期 opt-in**：只有 `cells` profile 的固定格或映射列显式写 `"type": "date"` 才写真正的 Excel 日期序列号并保留单元格格式；`subject`/`expense` 的 `toc.periodEnd` 等目录日期默认仍写文本，不要全局替换。

## 2. 四套标准命令流水线

### (A) 单份 / 批量标准交付

单份（以 subject 余额口径为例）：

```powershell
python -B quickfill.py fill --template "templates/EQ 固定资产.xlsx" --data "data/余额表.xlsx" --profile "profiles/subject-eq.json" --out "交付/EQ 固定资产.xlsx" --dry-run --compact
```

预演返回 `passed=true`、`exitCode=0` 且 `assessment` 无阻断后再正式写入：

```powershell
python -B quickfill.py fill --template "templates/EQ 固定资产.xlsx" --data "data/余额表.xlsx" --profile "profiles/subject-eq.json" --out "交付/EQ 固定资产.xlsx" --compact
```

批量（多个模板、同一种或混合 profile，共用一次 Excel 写入与审核）：

```powershell
python -B quickfill.py fill-batch --manifest "jobs.json" --dry-run --summary
python -B quickfill.py fill-batch --manifest "jobs.json" --compact
```

Agent 可一次提交多个任务，按清单顺序读取 `results`。预演只生成计划。正式执行也可以使用 `--summary`。若需要留存完整报告，正式执行时去掉摘要选项，把完整 JSON 保存在本地，避免为查看详情重复写入。

- `--summary` 输出单行 JSON，保留退出码、从 0 开始的任务序号、写入数量、计划提醒、失败、例外和未核对项。核对 `verification` 原始结果与 `verificationEffective` 应用既有签认后的结果，留意 `planWarnings` 和 `uncertainMappings`。若各项未核对清单和计数相同且清单非空，按 `assessment.detailsRef` 读取顶层 `commonAssessment` 里的 `notEvaluated` 和 `counts`。每项单独保留审核状态和例外。
- 摘要省略逐项计划、执行命令和详细检查步骤，仍含模板与输出路径。需查看计划用 `--compact`，需逐步排查时去掉两个选项。同时指定两个选项时按摘要输出。
- 同一批次的 `subject` 任务重复使用同一路径的余额表或序时账时，仅复用文件内容、工作表和读取列数相同且已完整读取的行。每项仍独立核对科目、金额和适用期间。只对不超过 16 MiB 的 xlsx/xlsm 文件启用复用，缓存行的估算预算为 48 MiB。超过预算仍可按原方式读取，计划阶段结束即释放缓存。

`jobs.json` 的每个任务至少包含 `template`、`data`、`out`、`profile`，可选 `verify`、`requireTie`、`cacheDir`、`priorData` 等：

```json
{
  "jobs": [
    {
      "template": "templates/EQ 固定资产.xlsx",
      "data": "data/余额表.xlsx",
      "profile": "profiles/subject-eq.json",
      "out": "交付/EQ 固定资产.xlsx"
    }
  ]
}
```

- manifest 内相对路径相对 **manifest 文件所在目录** 解析。
- subject 模板先 `subjects --template` 核实登记行与标签，再按 `balance` / `journal` / `fields` 选择来源规则；规则示例见 [subject-ed-example.json](subject-ed-example.json) 等。登记行可写不等于可交付，最终以独立审核为准。
- 需要严格勾稽时才加 `--require-tie`（或 profile `verify.requireTie: true`）；它只把原本通过但未达到严格结论的 `subject`/`expense` 结果升级为失败，不适用于 Word 与 `cells`。
- `fill-batch` 顶层返回 `total`、`passedCount`、`failedCount` 与按输入顺序的 `results`；逐项失败互不连累，重复 `out` 的任务会以 `excel_batch_duplicate_output` 在写入前被拦截。
- `fill-batch` 支持 `--excel-chunk-size`（默认 `25`）：单次 Excel COM 批处理超过上限时自动拆成串行分块执行，避免大批量任务持续占用 COM 导致内存膨胀；分块只改变执行批次，不改变任务顺序、逐项失败隔离或任何审核门禁。
- 同一 manifest 内多个任务引用同一模板时，空白基线重算与模板审核指纹会自动去重（同模板只计算一次并复用结果），不重复启动 Excel 或重复计算；每个任务仍独立执行自身的数据写入与填后审核。

**批量填写与审核的对应关系**

- JSON 开关必须使用布尔值，例如 `"overwrite": false`。字符串 `"false"`、数字和空值会触发输入错误。任务开关错误只拒绝该任务，顶层 `excelDaemon` 错误会拒绝整批。
- 填写器按审核工具分组，调用 `verify-batch --full-results`。每条报告须按清单原序返回，`delivered` 和 `template` 分别匹配本次暂存工作簿与实际使用的模板副本。`exitCode` 必须是整数 0 或 1，且与布尔值 `passed` 一致。身份缺失或错序的任务不安装交付件。
- 进程退出码 1 可以是部分任务审核失败，其他匹配的报告仍逐份判定。返回数量、进程状态与整组结论不匹配时，整组停止交付。排障先核对两个工具版本、输出顺序和清单路径。

### (B) 严格不改原模板公式：显式签认既有错误

适用于只有已证实 `#NAME?` 根因、且模板不属于 Tier 3 硬伤的场景（当前只读扫描 54 份满足纯签认可清）。

- 若输入是 `repair-quotes` 生成的受控修复副本，同一命令会返回 `quoteRepairedCopy: true` 与 `resolvedByQuoteRepair`：已由弯引号修复消除的 `#NAME?` 移入 `resolvedByQuoteRepair`，不再出现在 `recommendedSignoff` / `acceptedExistingErrors` / `manualReviewRequired`。P5 只保留剩余 `_xll.*` 签认项，`verifySnippet` 也只含这些格；纯弯引号 P2 输出 `acceptedExistingErrors: []` 且 `manualReviewRequired: []`，可直接填写、无需写入 `verifySnippet`。

```powershell
python -B quickfill.py preflight-signoff --template "templates/HE 管理费用.xlsx" --compact
```

批量（同一进程复用模板目录加载，按模板返回 `verifySnippet` 与汇总计数）：

```powershell
python -B quickfill.py preflight-signoff --template "templates/EQ 固定资产.xlsx" --template "templates/HE 管理费用.xlsx" --compact
python -B quickfill.py preflight-signoff --manifest "signoff-jobs.json" --compact
```

`signoff-jobs.json` 支持 `{"templates": ["templates/EQ 固定资产.xlsx", "templates/HE 管理费用.xlsx"]}`、`{"jobs": [{"template": "templates/EQ 固定资产.xlsx"}, ...]}` 或顶层数组（元素可为路径字符串或含 `template` 的对象）；相对路径相对清单文件所在目录解析。批量返回 `command="preflight-signoff-batch"`、`total`、`passedCount`、`failedCount`、`canClearWithSignoffOnlyCount`、`repairedAlreadyClearCount`、`fullPassedCount`、`manualReviewCount` 以及按输入顺序排列的 `results`（每项保留各自的 `verifySnippet`、签认清单与失败信息）；某份模板失败只标记该项，不中断其余模板。仅传单个 `--template`（字符串或单元素列表）且未传 `--manifest` 时保持原单份返回（`command="preflight-signoff"`）；同时传 `--template` 与 `--manifest` 时按 `--template` 在前、清单在后的顺序合并检查。`--manifest` 缺失、内容无效或为空均返回 `exitCode=2`。

1. 读取返回 JSON，逐项人工核对：
   - `canClearWithSignoffOnly` 必须为 `true`；
   - `manualReviewRequired` 必须为空数组（若出现任何 `#REF!`、`#DIV/0!`、`#VALUE!`、`#NUM!`、未知 `#NAME?`、求和范围拦截或 `fullDeliveryBlocked`，**停止并人工处理**，不要继续签认）；
   - 逐条确认 `recommendedSignoff` / `acceptedExistingErrors` 的 `location` 与 `errorValue`（只允许 `#NAME?`），核实其根因确实是弯引号或 `_xll.*` 外接函数（受控修复副本上已被修复的弯引号格不再出现在该清单）。
2. 把返回的 `verifySnippet` 合并进 profile 的 `verify`（不要整份覆盖已有 `verify` 配置）：

```json
{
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

3. 用带签认的 profile 先预演再填写：

```powershell
python -B quickfill.py fill --template "templates/HE 管理费用.xlsx" --data "data/本期序时账.xlsx" --prior-data "data/上期序时账.xlsx" --profile "profiles/he-signoff.json" --expense-home "底稿填充助手目录" --out "交付/HE 管理费用.xlsx" --dry-run --compact
python -B quickfill.py fill --template "templates/HE 管理费用.xlsx" --data "data/本期序时账.xlsx" --prior-data "data/上期序时账.xlsx" --profile "profiles/he-signoff.json" --expense-home "底稿填充助手目录" --out "交付/HE 管理费用.xlsx" --compact
```

- `acceptedExistingErrors` 只在位置与错误值同时精确匹配时生效；填后新增的公式错误 100% 被拦截。未命中的签认会显示为未使用提示，不能当作“已签认通过”。
- `verifySnippet` 里的 `allowExistingPlaceholders: true` 只接受同位置、同全文的模板原有占位符，并不跳过占位符检查。
- `preflight-signoff` 是只读的，不写任何文件、不启动 Excel；正式 `fill` 仍会由桌面 Excel 对空白基线副本重算并逐格比对。  
- 同一份 `verify` 配置也可放进 `fill-batch` 各任务的 profile 中复用；批量不会放松任何单任务门禁。

### (C) 副本外科修弯引号并批量填写

只处理“公式中未加引号的中文弯引号”，其余 ZIP 条目、样式、合并格与公式保持原样；原模板不修改。

- 修完弯引号后可先跑 `preflight-signoff`，把“已消除的 `#NAME?`”与“仍需签认的 `_xll.*` / 下游 `#N/A`”分开：返回 `quoteRepairedCopy: true` 与 `resolvedByQuoteRepair`（已修复格）；P5 的 `acceptedExistingErrors` 只列剩余 `_xll.*`，纯弯引号 P2 的 `acceptedExistingErrors: []`、`manualReviewRequired: []`，无需签认即可进入填写；已修复的格不会变成多余未用签认。

先预演，确认待修复格清单：

```powershell
python -B quickfill.py repair-quotes --template "templates/EA 货币资金（新准则）.xlsx" --template "templates/HE 管理费用.xlsx" --out-dir "work/repaired" --dry-run --compact
```

确认输出为 `command="repair-quotes-batch"` 且每项 `passed=true` 后正式生成受控副本：

```powershell
python -B quickfill.py repair-quotes --template "templates/EA 货币资金（新准则）.xlsx" --template "templates/HE 管理费用.xlsx" --out-dir "work/repaired" --compact
```

- `--out-dir` 保持原文件名写入该目录；同名模板碰撞会在写盘前把碰撞项全部标为 `quote_repair_duplicate_output`（`exitCode=2`），同批非碰撞任务继续执行。
- 输出与模板同路径会被拒绝（`quote_repair_output_same_as_template`）；输出已存在且未传 `--overwrite` 会被拒绝；`--out` 与 `--out-dir` 同传、或既没有 `--template` 也没有 `--manifest` 均返回 `exitCode=2`。
- 也支持 `--manifest repair-jobs.json`（顶层可为 `{"jobs":[...]}` 或数组；相对路径相对清单所在目录解析）：

```json
{
  "jobs": [
    {
      "template": "../templates/EA 货币资金（新准则）.xlsx",
      "out": "../work/repaired/EA 货币资金（新准则）.xlsx"
    },
    {
      "template": "../templates/HE 管理费用.xlsx",
      "out": "../work/repaired/HE 管理费用.xlsx"
    }
  ]
}
```

接着把 **修复副本** 作为 `fill-batch` 的 `template`，数据/profile 仍指向原始资料：

```json
{
  "jobs": [
    {
      "template": "work/repaired/EA 货币资金（新准则）.xlsx",
      "data": "data/余额表.xlsx",
      "profile": "profiles/subject-ea.json",
      "out": "交付/EA 货币资金（新准则）.xlsx"
    },
    {
      "template": "work/repaired/HE 管理费用.xlsx",
      "data": "data/本期序时账.xlsx",
      "priorData": "data/上期序时账.xlsx",
      "profile": "profiles/expense-he.json",
      "out": "交付/HE 管理费用.xlsx"
    }
  ]
}
```

```powershell
python -B quickfill.py fill-batch --manifest "jobs.json" --dry-run --compact
python -B quickfill.py fill-batch --manifest "jobs.json" --compact
```

- 修复副本由仓库的精确 SHA-256 别名表识别为对应原版；不要手工再编辑副本，否则会被指纹校验拒绝。
- 单文件旧用法保持兼容：仅传 1 份 `--template` 且不传 `--out-dir`/`--manifest` 时，`repair-quotes` 返回原来的 `command="repair-quotes"` 结构。
- 第 3 节 P2 批次证明该路线可批量获得零 Excel 错误与 100% 公式保真，但 4 份仍被求和范围门禁保留。

### (D) 混合 `cells` + `subject` + `expense` 的统一 `fill-batch` manifest

`fill-batch` 按每个任务的 `profile.kind` 自动路由，可在同一清单中混合三类任务。`cells` 的真日期必须显式声明 `"type": "date"`：

`profiles/cells-date.json`：

```json
{
  "kind": "cells",
  "source": {"sheet": "源", "headerRow": 1},
  "fixed": [
    {
      "sheet": "目录",
      "cell": "F3",
      "value": "2026-12-31",
      "type": "date"
    }
  ],
  "rows": [
    {
      "sheet": "日期明细",
      "firstDataRow": 2,
      "lastDataRow": 3,
      "columns": {"when": "日期"},
      "map": [
        {"target": "B", "from": "when", "type": "date"}
      ]
    }
  ],
  "verify": {"recalc": true}
}
```

- `type` 只支持 `auto`/`text`/`number`/`date`；`type: "date"` 与 `text: true` 互斥。日期写法支持 `YYYY-MM-DD`、`YYYY/M/D` 等可解析文本或 Excel 日期对象，范围限定 `1900-03-01` 至 `9999-12-31`；写入后回读要求是真正的日期序列号，不接受文本冒充。
- 只在确实需要日期运算或日期序列号的模板/区域使用；`subject` 的目录日期默认文本行为不要改。
- `cells` 不依赖桌面 Excel 的纯数值批处理可以省略 `"verify": {"recalc": true}`；只要模板公式需要重算，就保留它，写入与审核会被合并到同一批进程中。

统一 `jobs.json`（相对路径相对 manifest 所在目录）：

```json
{
  "jobs": [
    {
      "template": "templates/日期核对表.xlsx",
      "data": "data/日期源.xlsx",
      "profile": "profiles/cells-date.json",
      "out": "交付/日期核对表.xlsx"
    },
    {
      "template": "templates/EQ 固定资产.xlsx",
      "data": "data/余额表.xlsx",
      "profile": "profiles/subject-eq.json",
      "out": "交付/EQ 固定资产.xlsx"
    },
    {
      "template": "templates/HE 管理费用.xlsx",
      "data": "data/本期序时账.xlsx",
      "priorData": "data/上期序时账.xlsx",
      "profile": "profiles/expense-he.json",
      "out": "交付/HE 管理费用.xlsx"
    }
  ]
}
```

```powershell
python -B quickfill.py fill-batch --manifest "jobs.json" --dry-run --compact --expense-home "底稿填充助手目录" --verifier "workpaper-verifier"
python -B quickfill.py fill-batch --manifest "jobs.json" --compact --expense-home "底稿填充助手目录" --verifier "workpaper-verifier"
```

- 大批量统一清单同样可用 `--excel-chunk-size`（默认 `25`）控制单次 COM 批处理规模，超出上限自动串行分块；同模板的空白基线重算与模板审核指纹在同批内自动去重，重复引用不会重复计算。
- `<底稿填充助手目录>`、`workpaper-verifier` 替换为实际工具目录；`expense` 任务需要 `--expense-home`，审核依赖 `--verifier`（或相应环境变量/默认定位）。
- 跨类型重复 `out` 会在 Stage 0 被统一拦截为 `excel_batch_duplicate_output`；某任务失败不回滚其他任务，但整批 `passed=false`、退出码非零。
- 结果中 `subject`/`expense` 任务带 `assessment` 聚合报告；`--dry-run` 的 `assessment` 永远不是可交付证明，正式写入后以 `phase="complete"`、`tied=true` 且 `exitCode=0` 为准。

### (E) 只读项目预检与路线分流规划（`triage`）

正式填写前，先用 `triage` 对一批模板做只读预检，为每份模板输出 5 条互斥路线之一。该命令不写任何文件、不创建 `--repaired-out-dir`、不启动 Excel，也不自动修复模板或自动签认。

```powershell
python -B quickfill.py triage --dir "templates" --policy strict --compact
python -B quickfill.py triage --dir "templates" --policy repair-quotes --repaired-out-dir "work/repaired" --compact
```

- 输入源可混用：`--template`（可重复）、`--dir`（递归扫描 `.xlsx`/`.xlsm`，跳过以 `~$` 开头的 Excel 临时锁文件）、`--manifest`（支持 `{"templates":[...]}`、`{"jobs":[{"template":...}]}` 或顶层数组，相对路径相对清单文件所在目录）；同时提供时按 `--template` → `--dir` → `--manifest` 顺序合并，并按规范化路径去重保序。三者都未提供返回 `triage_input_missing`（`exitCode=2`）；`--dir` 不存在/不是目录、`--manifest` 缺失或非法同样返回 `exitCode=2`。
- 每份模板只做一次只读识别；结果条目包含 `route`、`inputCapabilities`（`balance`/`journal`/`fields`/`tocFields`/`tableCount`）、`summary`、`verifySnippet` 与 `manualReviewRequired`，顶层给出 `routeCounts`（固定 5 键）、`repairManifest`、`results` 与 `failures`。某项识别失败只标记该项为 `passed=false`、`exitCode=2`，不中断其他模板。
- 五条路线（互斥闭合）：

| `route` | 含义 | 下一步 |
| --- | --- | --- |
| `direct_fill` | 验收已 `full-passed`，或已是受控修复副本且无剩余签认/人工项 | 直接 `fill` / `fill-batch` |
| `repair_quotes_then_fill` | 仅 `repair-quotes` 口径；原模板仅有纯弯引号类 `#NAME?` | 生成受控修复副本后直接填写，无需签认 |
| `repair_quotes_and_signoff_then_fill` | 仅 `repair-quotes` 口径；原模板既有纯弯引号格又有仍需 `_xll.*` 签认的格 | 修弯引号 → 对副本跑 `preflight-signoff` 核实 SHA-256 与实际签认项 → `fill` / `fill-batch` |
| `signoff_then_fill` | 可直接按精确签认清单填写（含 `strict` 口径的纯弯引号/外接函数模板，及已修复副本的剩余 `_xll.*`） | 将 `verifySnippet` 合并进 profile 后填写 |
| `manual_review_required` | 真实/潜在 `#REF!`、运行期公式错误、未知根因、完整交付拦截或识别失败等 | 人工处理；`repair-quotes` 口径下仅额外提示 `repairQuotesHelpful`，绝不放行 |

- 边界：`triage` 只是只读规划和分流，不生成修复副本、不改原模板、不自动写入或自动签认。`repairManifest` 仅给出计划（传 `--repaired-out-dir` 时为 `jobs`，否则为 `templates`）；同名碰撞写入 `repairManifestWarnings` 而不静默覆盖。`repair-quotes` 口径下 `repair_quotes_and_signoff_then_fill` 的 `projectedVerifySnippet` 只保留修完弯引号后仍需签认的 `_xll.*` 项，执行前仍须对实际修复副本重跑 `preflight-signoff` 核实 SHA-256 与签认项。原模板始终只读，任何门禁不因 `triage` 而降低。

### (F) 可选：按需常驻 Excel COM 守护进程（默认关闭）

连续填写多份底稿时，可显式复用本机串行的 Excel COM 守护进程，避免每批都重新启动和退出 Excel。默认不开启，未开启时所有命令、退出码与 JSON 结构保持不变。

```powershell
python -B quickfill.py excel-daemon start --idle-timeout 600 --compact
python -B quickfill.py excel-daemon status --compact
python -B quickfill.py excel-daemon ping --compact
python -B quickfill.py fill --template "templates/EQ 固定资产.xlsx" --data "data/余额表.xlsx" --profile "profiles/subject-eq.json" --out "交付/EQ 固定资产.xlsx" --excel-daemon --compact
python -B quickfill.py fill-batch --manifest "jobs.json" --excel-daemon --compact
python -B quickfill.py excel-daemon stop --compact
```

- `--excel-daemon` 是 `fill`（Excel 分支）与 `fill-batch` 的 opt-in 开关；也可用环境变量 `WORKPAPER_EXCEL_DAEMON=1` 启用。`fill-batch` 还接受 manifest 顶层 `"excelDaemon": true`。守护进程客户端 `excel_daemon_client.py` 位于 `workpaper-verifier` 的 `audit_verify.py` / `excel_batch.ps1` 同目录。
- 空闲超时由 `--idle-timeout`（秒）或 `WORKPAPER_EXCEL_DAEMON_IDLE_TIMEOUT` 控制，管道名可用 `--pipe-name` 或 `WORKPAPER_EXCEL_DAEMON_PIPE` 指定；守护进程会在空闲后自动回收，`stop` 可立即停止。
- 守护进程不可用、未安装客户端、启动或传输失败（客户端退出码 `2`）时，命令自动回退到一次性 `excel_batch.ps1`，并在结果 warnings 中记录 `excel_daemon_fallback`，不会中断填写。客户端退出码 `1` 表示 Excel 已执行完且工作簿含错格，属于有效审核结果，不会回退重跑。
- `excel-daemon status`/`ping` 仅查询状态；`fill --recalc --excel-daemon` 在调用 `audit_verify.py` 时会传递 `WORKPAPER_EXCEL_DAEMON=1`，让填后重算也按需复用同一守护进程。

## 3. P2 49 份与 R13 真机闭环实证摘要

对 49 份曲引号模板执行“`repair-quotes` 生成副本 → `fill-batch` 真实桌面 Excel 写入/重算/独立审核”，原模板 SHA-256 全部保持不变：

- **49/49** 达到 0 Excel 错误（`engineErrorCount=0`）与 100% 公式保真（`formulaPreservation=true`、`excelErrors=true`）；
- **45/49** 以 `passed=true`、`exitCode=0` 一次通过，且未使用 `acceptedExistingErrors` 签认既有错误；
- 49 份共机械修复 **57** 个弯引号公式（其中通过的 45 份为 **52** 个）；整批实测耗时 **297,956 ms**；
- 49 份覆盖 `balance` 34 份、`journal` 9 份、`fields` 6 份；
- **4/49** 被 `sum_range_truncated` 保留拦截（`checks.sumRanges=false`，`exitCode=1`），其余 3 项检查仍为 `formulaPreservation=true`、`excelErrors=true`：

| 模板 | 被拦截的求和区（节选） | 问题 | 为什么不能放宽门禁 |
| --- | --- | --- | --- |
| `FB 交易性金融负债（新准则）.xlsx` | 交易性金融负债审定表 `C6:L6` 等 9 格；求和区 `C7:C9` | 漏计第 10–14 行明细 | 放宽会把少计明细的合计当作通过交付 |
| `FG 应交税费.xlsx` | 土地增值税复核 `C9`、`G9`；求和区 `C10:C11` | 土地增值税合计存在重复叠加/范围不全风险，漏计第 12–16 行 | 合计口径错误会直接影响税额结论，必须核实模板范围 |
| `HL 所得税费用.xlsx` | 所得税费用审定表 `H11`、`J11`、`K11`、`M11`；求和区 `H6:H7` 等 | 跨列结构比/求和范围截断，漏计第 8–10 行 | 结构性范围错误不能靠人工接受绕过 |
| `KK 应收款项融资（新准则）.xlsx` | 明细表 `L15`、`M15`、`P15`、`Q15`、`T15`、`U15`、`X15`、`Y15`、`AB15`、`AC15`；求和区 `L16:L16` 等 | 漏计 r17 明细行 | 漏行会少计报表金额；应由模板维护方修正求和区后重跑 |

上述 4 份不是弯引号修复失败（修复本身已 0 错误、公式保真通过），而是独立审核对原模板求和范围的硬拦截。**不得删除公式、手工改求和区或把 `sum_range_truncated` 加入签认清单**；应先回模板维护方确认原始求和范围，再重新执行本流程。

### 3.1 R13 真机闭环：P5 5 份、Tier 2 HJ 与只读可签认 54/54

以下结果均为“受控修复副本 / 签认实证”，不等同于未改原模板的 `full-passed` 验收分级：

- **P5 全部 5 份（`EU`/`FU`/`HD`/`HG 新`/`HG 旧`）**：与 R12 P2 49 份合起来，全部 **54/54** 份只读可签认模板均已完成真实 Excel 验真。其中 **4/5**（`FU`/`HD`/`HG 新`/`HG 旧`）在“原模板纯签认”与“副本修弯引号 + 仅签 `_xll.*`”两条路线均 100% 通过且 0 未用签认。
- **`EU 生产性生物资产.xlsx`**：`#NAME?` 全部消除/签认，并如实触发 2 处 `sum_range_truncated`（`明细表（公允价值模式）!AJ10`、`AL10`，求和区 `AJ11:AJ12`、`AL11:AL12`，漏计第 13 行）；不签 `_xll` 的负例 100% 被拦截。
- **Tier 2 `HJ 营业外收入.xlsx`**：修复弯引号 1 处 + 签认 25 处 `_xll` 后 `sumRanges=true`，仅剩 5 处 `_xll.cw_mapdesc` 下游 `VLOOKUP` `#N/A`（`审定表!A6:A10`）如实留在 `manualReviewRequired`；安装加载项即可整组消除。
- **Tier 1 全部 14/14 份真机闭环收官**：新增补登记 6 份 65 格后（`EL`/`KJ`/`KF`/`EI3`/`FY`/`EI5`，41.5 s 一次合批，6/6 达到 0 Excel 错误），全部 14 份均完成真机实证——**8/14** 完整零错零签认通过（`GA`/`EW`/`FT 旧`/`EI2`/`EI4`/`EL`/`FY`/`EI5`），**12/14** 达到 0 Excel 错误（`HQ`/`KJ`/`KF`/`EI3` 仅被原模板真实 `sum_range_truncated` 拦截），另 2 份（`EH 新`/`EQ`）同时暴露 `sum_range_truncated` 与次级分母表（详见第 4 节）。

> 11 份实测 `sum_range_truncated`（R12 7 份 36 处 + R13 4 份 26 处）与 Tier 3 共享 `#REF!`、VLOOKUP 越界已统一登记在 [maintainer-defect-pack.md](maintainer-defect-pack.md)，请交模板维护方从源头修复；本手册的路线实证不替代原模板修复，也不降低任何门禁。

## 4. P6 49 份三档路线摘要

P6 以空白副本重算的 49 份模板、1,073 个错误格为口径，分为三档：

| 层级 | 模板数 | 错格数 | 判定与动作 |
| --- | ---: | ---: | --- |
| Tier 1 | 14 | 266 | 零 `#REF!`、零 `_xll`；弯引号 + 目录日期/空白分母登记即可快通 |
| Tier 2 | 1 | 31 | `HJ 营业外收入.xlsx`：零 `#REF!`、含 `_xll.cw_mapdesc`/`cw_actdesc` 直接调用 11 格；走 `repair-quotes` + `preflight-signoff`（或安装加载项）+ 填已登记表；另有 5 个 `VLOOKUP` `#N/A` 实为上游 `_xll.cw_mapdesc` 引发，安装加载项可整组消除 |
| Tier 3 | 34 | 776 | 存在真实 `#REF!` 源头（公式文本坏引用、VLOOKUP 列序号越界或级联）；必须由模板维护方从源头修复 |

### 4.1 本次已补登记输入格的 6 份 Tier 1（共 22 格）

以下 22 格均经只读核验为“空白、非公式、非合并”，已登记进 `subject_layouts.json` 的对应表；数据库/登记布局的单元测试与 `subjects --compact` 惰性导入不变量保持绿灯。

| 模板 | 新增/补充的表与列 | 格数 | 后续动作 |
| --- | --- | ---: | --- |
| `FT 递延收益（旧准则）.xlsx` | `递延收益－奖励积分审核记录`：C14、C21（“发生额”） | 2 | 修复弯引号 1 处 + 填充分母 |
| `HQ 净敞口套期损益（新准则）.xlsx` | 审定表新增 I、K 列与第 4 行（本期/上期利润总额） | 2 | 修复弯引号 1 处 + 填充分母 |
| `EH 其他应收款（新准则）.xlsx` | `期后交易检查`：D28（期后回款金额） | 1 | 修复弯引号 2 处 + 填目录日期 3 格 + 填充分母 |
| `EI2 原材料.xlsx` | 关联方未使用原材料 D9:D11（数量）及两张采购细节测试表 C24 | 5 | 修复弯引号 1 处 + 填充分母 |
| `EI4 库存商品.xlsx` | 关联方未使用库存商品 D9:D11（数量）及两张外购细节测试表 C24 | 5 | 修复弯引号 1 处 + 填充分母 |
| `EQ 固定资产.xlsx` | `固定资产审定表`：N7:N13（审定数，驱动比例分析表 C9） | 7 | 修复弯引号 2 处 + 填充分母/审定数 |

同时：

- `GA 实收资本.xlsx` 与 `EW 无形资产.xlsx` 本次 **零新增登记**：GA 只差 1 处弯引号（`repair-quotes` 一次）；EW 只需 `repair-quotes` + 填目录日期 3 格（`目录!C5`、`目录!F3`、`目录!F5`）。
- Tier 1 其余 6 份（`EL`、`KJ`、`KF`、`EI3`、`FY`、`EI5`）的 65 个登记格已在 R13 只读核验并补登记（`EL` 9、`KJ` 9、`KF` 10、`EI3` 12、`FY` 12、`EI5` 13）；R13 以 41.5 s 一次合批真机复验，6/6 达到 0 Excel 错误：`EL`/`FY`/`EI5` 完整通过，`KJ`/`KF`/`EI3` 仅被原模板真实 `sum_range_truncated` 拦截。至此 Tier 1 14/14 全部完成真机闭环（汇总见第 3.1 节）。
- **首批 8 份 Tier 1 高频模板真机闭环验真结果**（`repair-quotes --out-dir` + 统一 `fill-batch`，单次 Excel 批次 + 单次 `verify-batch`，总耗时 **67.1 s**，原模板 SHA-256 零改动，0 签认错）：
  - **5/8 完整零错通过**：`GA 实收资本.xlsx`、`EW 无形资产.xlsx`、`FT 递延收益（旧准则）.xlsx`、`EI2 原材料.xlsx`、`EI4 库存商品.xlsx` 均以 `passed=true`、`engineErrorCount=0`、`formulaPreservation=true`、`sumRanges=true` 通过。
  - **1/8 实现 0 Excel 错误但触发求和截断拦截**：`HQ 净敞口套期损益（新准则）.xlsx` 空白 22 处错误全部清零（`engineErrorCount=0`、`formulaPreservation=true`），独立审核如实暴露原模板 `审定表!N12 = SUM(N6:N10)` 漏计第 11 行（`sum_range_truncated`），按门禁保留拦截。
  - **2/8 暴露次级业务表分母与原模板求和截断**：`EH 其他应收款（新准则）.xlsx`（`其他应收明细表!F49:L49` 求和漏计 44–48 行 + `其他应收账龄分析表（1）` 14 处 `#DIV/0!`）与 `EQ 固定资产.xlsx`（空白 32 错降至仅 `比例分析表!B12/D12/B14/D14` 4 处 `#DIV/0!` + `固定资产审定表!C30/F30/M30/N30` 求和漏计 38–40 行）均保持 `formulaPreservation=true`，按门禁如实保留拦截。
  - 以上结果属于“受控修复副本 + 登记输入”的真机实证，不等同于未修改原模板的 `full-passed` 验收分级。

### 4.2 Tier 3 源头 `#REF!`：回模板维护方

34 份 Tier 3 共 776 个错格、82 个 `#REF!` 错误格。典型共享模式包括：

- `函证程序实施过程控制检查表!D38 = 目录!#REF!`：涉及 **19 份**模板（`=目录!#REF!` 模式全库共 24 份/24 格）；修一处即可让这 19 份脱离该源头。
- `应收账款函证替代（或重点）测试（1）!C28 = C5+#REF!-#REF!` 等替代测试 C28 模式：涉及 7 份。
- `EC 应收票据（旧准则）` 的 `坏账准备本期转回(核销)金额检查表!D18:D23 = #REF!`：6 格。
- `FF 应付职工薪酬`、`HK 营业外支出`、`HO 资产处置收益` 的 `VLOOKUP(...,2,FALSE)` 列序号越界（表区只有 1 列）：共 26 格，需维护方确认扩表区还是改列序号。
- 其余如 `HA 营业收入`、`GG 其他综合收益`、`EI1 存货监盘` 等含多处公式级坏引用或潜在断链；未来若要改公式，必须由模板维护方从源头恢复原引用目标，不能靠填数、删公式或猜目标消错。

处理顺序建议：先按共享模式批量修 Tier 3 源头 → 重跑空白重算拿到新证据 → 再按 Tier 1/2 的 `repair-quotes` + `preflight-signoff` + 布局填充分支复验 → 最后才更新验收分级。任何阶段都不要为了“清零”降低 `sum_range_truncated`、占位符、公式保真或 Excel 错误门禁。  

> R13 新增的 4 份求和截断（`EU`、`KJ`、`KF`、`EI3`）与 R12 的 7 份（共 11 份 / 62 处），以及本节 Tier 3 共享 `#REF!`、VLOOKUP 越界（26 格），已统一登记在 [maintainer-defect-pack.md](maintainer-defect-pack.md)，请一并发模板维护方从源头修复。
