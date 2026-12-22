# 金标准基准 v0

这组基准回答两个问题：填写结果是否与独立计算一致，错误输入是否会被拦截。
它不是 130 份模板的支持率，也不是审计正确率。当前共 11 题；本地真实模板只
引用路径和 SHA-256，不复制进仓库，另两套是公开合成数据，FAB 题只做外部
oracle 校准。

## 运行

在仓库根目录运行：

```powershell
python -B -m benchmarks --layer selftest   # L3：评测器自证，只需 openpyxl
python -B -m benchmarks --layer plan       # L0：模板轨迹的计划/公开账簿解析
python -B -m benchmarks --layer excel      # L1：真实模板 + Excel + workpaper-verifier
python -B -m benchmarks --layer oracle     # L2：独立复算；模板题需同一轮 L1 输出
python -B -m benchmarks --layer all        # 全部层级
python -B -m benchmarks --layer all --json # 机器可读
```

每次运行都在 `D:\Temp\wqf-bench\<时间戳>/`（非 Windows 为系统临时目录）生成
`results.json` 与 `summary.md`，不覆盖历史结果。仓库中可保留不含真实模板内容的
摘要，例如 [reports/2026-12-20-baseline.md](reports/2026-12-20-baseline.md)。

本地真实模板路径由 `WQF_TEMPLATE_ROOT` 指定，默认是：

```text
../templates-2024
```

公开材料根目录由 `WQF_MATERIALS_ROOT` 指定，默认是
`../audit-practice-materials`；独立审核器由
`WORKPAPER_VERIFIER_HOME` 指定，默认是 `../workpaper-verifier`。
模板题要求模板文件存在且 SHA-256 与 `case.json` 一致；缺失时该层记
`not_run`，绝不记 pass。

## 层的含义

| 层 | 做什么 | 依赖 |
|---|---|---|
| `selftest` (L3) | 用已知答案校验评分器：gold 过、blank 挂、单处变异挂、期望值改错报红 | openpyxl |
| `plan` | `fill --dry-run` 的计划层；公开账簿（audit-flow/ZeraBooks）独立解析 | openpyxl；模板题需真实模板 |
| `excel` | 完整写临时模板副本、Excel 重算、独立审核、逐格回读、公式/结构保真 | Windows 桌面 Excel、Node、workpaper-verifier、真实模板 |
| `oracle` | 不用 QuickFill 的计算结果复核 gold；模板题必须同一轮有 L1 交付 | 公开材料；模板题需同轮 L1 |

`E1`（FinancialAuditBench AP）只跑 `selftest` 与 `oracle`，且只核对 rubric 中
唯一纯数值 `row_value`（61174.68，±0.01）。它不套用中文模板，不计入中文
模板的通过率；FAB 的 LLM 项不在本基准范围。

## 用例

| ID | 来源 | 层 | 期望 | 说明 |
|---|---|---|---|---|
| ET | 本地 2024 模板 ET 固定资产清理 | plan/excel/oracle/selftest | 通过 | 余额表路径；合成来源 5 格 |
| HC | 本地 2024 模板 HC 税金及附加 | plan/excel/oracle/selftest | 通过 | 序时账路径，需 `periodEnd` |
| JA | 本地 2024 模板 JA 舞弊风险评估及应对 | plan/excel/oracle/selftest | 通过 | 明确来源格路径 |
| EI3 | 本地 2024 模板 EI3 生产成本 | plan/excel/oracle/selftest | plan 通过；excel 被拦截 | 历史已知缺陷，拦截原因是模板求和范围/Excel 错误；L2 因此 not_run |
| P1 | audit-flow mock TB 1002 | plan/oracle/selftest | 通过 | 银行存款；与 mock GL 互相独立复核 |
| P4 | audit-flow mock GL 6001 | plan/oracle/selftest | 通过 | 序时账两科目 |
| N1 | audit-flow mock TB 期初 +0.01 | plan/selftest | 预期拦截 | rollforward 差 1 分 |
| N2 | audit-flow mock GL 加一行超期 | plan/selftest | 预期拦截 | period upper bound |
| P5 | ZeraBooks brightwater 1100 | plan/oracle/selftest | 通过 | 6–7 月应收 rollforward |
| N4 | ZeraBooks 坏样本 GL-014 | plan/oracle/selftest | 预期拦截 | 期初+借方-贷方≠期末 |
| E1 | FinancialAuditBench AP | oracle/selftest | oracle 通过 | 外部校准；不计入中文模板率 |

11 个用例符合 8–12 题的最小范围；四道本地模板题覆盖余额、序时账、明确来源格
和已知被拦截。未覆盖：其他 126 个模板版本、非自然年期间、跨表口径、附注/
合并、LLM 判断。不要用本表推算 130 份模板的支持率；那是
`workpaper_quickfill/subject_acceptance.json` 的职责。

## 读数规则

- **有效题通过**：期望通过的题中，实际运行且通过的比例。分母排除 `not_run`。
- **故障拦截**：期望拦截的题中，运行且被预期规则拦截的比例。
- **not_run**：缺少模板/Excel/审核器，或因预期拦截无法做盲核。它单列，不算
  pass，也不算 fail；`--layer all` 在存在 not_run 时退出码为 3。
- 报告里的 `pass / run` 会把预期拦截计作 fail；它是更保守的原始读数。判断
  基准质量时，应同时看“有效题通过”和“故障拦截”，不能只报这个数。
- 金额按分精确比较，FAB 的 0.01 是 rubric 明示的唯一例外。空值不当作 0。

## 状态与报告口径

本基准只统计 `benchmarks/cases/` 的 11 道金标准题。`Word`、`cells`、`expense`
的端到端回归由 `tests/test_e2e_regression_matrix.py` 提供契约证据，不计入这 11
题，也不折算成 130 份模板的支持率；测试通过数不是基准通过题数。

### 三种产品状态

- **预演通过**：`dry_run` 且 `fill.attempted=false`，没有写出交付文件；
  subject/expense 的 `assessment` 为 `phase="plan"`、`tied=false`。它只证明计划
  和门禁，不证明交付，不进入“完整通过”的分母。
- **批次部分通过 / partial**：同一批题中只有部分题 pass，其余
  fail/blocked/not_run，或单题 `assessment.status="partial"`（必需证据未评估）。
  报告必须列出具体题号、分母和未评估项（`notEvaluated`/`requiredUnresolved`），
  不得写成总体 pass 或 clean。
- **完整通过**：同一轮里 L1 写入与 L2 oracle 均通过，交付文件存在，独立审核的
  有效结论为通过，逐格回读和公式保真通过；subject/expense 还必须满足
  `assessment.phase="complete"`、`assessment.status="clean"`、
  `assessment.tied=true`。只有同时满足这些条件才记为完整通过。

### 失败词表与一致性

- `assessment` 没有 `failed` 字面状态。`attention_required` 表示存在未被接受的
  失败项；`degraded` 表示审核/结果结构异常（例如退出码与 JSON 结论不一致、
  审核报告无法解析）。`partial` 专指必需证据未评估，不能当作“部分交付成功”。
- `consistent=false` 表示结果字段自相矛盾（例如 `passed=true` 但
  `status="partial"`，或 `passed=true` 但退出码不是 0）。它必须单列，不能被
  `status=clean` 或 `passed=true` 覆盖。
- `tied=true` 只在完整阶段、clean、consistent、passed 且退出码为 0 时成立；
  预演阶段的 clean 永远不是 tied。

### EI3 与占位符签认

- `EI3` 是“计划通过、交付按预期拦截”的典型反例：plan 通过，excel 被拦截，
  oracle 因没有同轮 L1 交付而 `not_run`。它只能说明计划层有证据、完整交付未通过，
  不能写成 partially passed 或完整通过；历史基线的“有效题通过 7/7”与“完整通过”
  不是同一指标。
- ET/HC/JA 的 `verify.allowExistingPlaceholders` 是显式签认：模板中分别保留了
  5/5/2 处占位符，`unchangedPlaceholderCount` 和 accepted 依据应一并列出。
  `clean` 可以包含被接受的异常，但不能改写为“无占位符”或“无失败”。

### 分母与报告字段

- “有效题通过”的分母排除 `not_run`，只取期望成功的题；“pass / run”的 run 包含
  预期拦截题，是更保守的原始读数。
- 建议报告同时给出 `previewPass / previewRun`（预演）和 `fullPass / fullRun`
  （完整通过）两组分母，并单列 `partial`、`blocked`、`not_run`、`unexpectedFail`。
  `--layer all` 的退出码 3 只表示存在 `not_run`，不等于失败，也不等于部分通过。
- 单题 `result` 应保留 `assessmentPhase`、`assessmentStatus`、`assessmentTied`
  （即使值为 null），避免只记 `status=clean` 而丢失预演/完整信息。
- 基准若记录交付 SHA-256，应区分“本轮交付哈希”和“失败时旧件仍保留”；旧件完整性
  以失败前后同一路径 SHA 不变为准，不能只看输出文件是否存在。

### 与 R5 契约单测的界线

`tests/test_e2e_regression_matrix.py` 的 16 个用例（W1–W4、C1–C4、E1–E4、
S1–S4）只做契约回归，不是新增金标准题，不计入 11 题，也不折算成模板支持率。
若要进入基准，必须补 `case.json`、来源/许可、独立 oracle 和层定义。2026-12-20
基线没有 Word/cells/expense 覆盖；后续重跑只更新同一日期/环境下的层结果，不覆盖
历史报告目录。

## 2026-12-20 本机基线

Windows 10、Python 3.11.9、openpyxl 3.1.5、Office 16.0.20625.20206：

| 层 | 有效题通过 | 故障拦截 | not_run | 备注 |
|---|---|---|---|---|
| selftest | 11/11 校准通过（gold/blank/mutation/red 各 11/11） | — | 0 | 含 E1 |
| plan | 7/7 | 3/3 | 0 | 模板题 4 道 + 公开账簿题 3 道 |
| excel | 3/3 | 1/1 | 0 | ET/HC/JA；EI3 按预期被拦截 |
| oracle | 7/7 | 1/1 | 1 | ET/HC/JA + P1/P4/P5 + E1（含 FAB 1 题）；N4 拦截；EI3 因无 L1 交付不可盲核 |

本机 `--layer all` 的原始报告见 [reports/2026-12-20-baseline.md](reports/2026-12-20-baseline.md)。
`--layer all` 退出码 3 的唯一原因是 EI3 在 L1 已被预期拦截，导致 L2 无法盲核；
没有非预期失败或误放过。

本机 ET、HC、JA 的 `profile.verify.allowExistingPlaceholders` 均为显式开启；模板中
原样保留的可识别占位符分别为 5、5、2 处。该选项是既有交付配置的一部分，基准
没有把这些占位符清掉，也不把“允许保留”说成“无占位符”。如果要评估更严格的
无占位符交付，应另加题目并单独报告。

## 来源、许可与隐私

- ET/HC/JA/EI3：本机 2024 模板仅以路径+SHA-256 引用；实际模板、工作簿输出和
  模板副本不进入仓库。输入为基准自造合成数据，没有真实客户数据。
- audit-flow：MIT；上游 `Luciusl66/audit-flow`，版本及源文件哈希记在各
  `case.json` 的 `provenance` 中。`benchmarks/inputs/af-*.json` 只保留科目、
  日期、金额和摘要，不含真实客户信息。
- ZeraBooks：代码 MIT，样本数据 CC BY 4.0；来源
  `ZeraBooks/general-ledger-csv-spec`，版本与源文件哈希见 case；
  `benchmarks/inputs/zera-*.json` 由这些样本抽取。
- FinancialAuditBench：MIT；`E1` 仅取 AP 任务的 rubric `row_value` 与
  `AP Aging` 汇总，`benchmarks/inputs/fab-aging.json` 是派生输入，不包含完整
  FAB 工作簿。其他 FAB 任务未下载或未纳入。

## 添加用例

1. 在 `benchmarks/cases/<ID>/case.json` 写元数据、来源、层、期望和断言；
   输入放在 `benchmarks/inputs/`，哈希写入 `source.sha256`。
2. 同一 `ID` 加进 `benchmarks/runner.py` 的 `IDS`；如属外部来源，在
   `build_inputs.py` 加抽取并以源文件哈希重跑，绝不手抄答案。
3. 为新增来源保留许可证、版本、文件路径和 SHA-256；真实模板只存路径。
4. 先跑 `--layer selftest`，再跑 `--layer plan`；涉及 Excel 的跑 `--layer all`。
5. 若某题长期全过或全挂，按 SB2 Verified 的难度规则标注，不要拿它证明
   模板整体支持率。
