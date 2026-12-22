# QuickFill 开发导航

从项目根目录运行命令。正常填写流程和 profile 示例见 [README](../README.md)。下面的 Python 模块均在 `workpaper_quickfill/` 下。

## 按任务找代码

| 要改的行为 | 入口及职责 | 主要测试文件（位于 tests/） |
| --- | --- | --- |
| 命令参数和输出 | `cli.py` 按扩展名分流，序列化时处理 `--compact` | `test_cli_compact.py` |
| Word | `word_fill.py` 负责预演、生成和审核调度，`docx_scan.py` 核对文档与来源 | `test_word_fill.py`、`test_docx_scan.py` |
| Excel 普通单元格 | `excel_fill.py` 的 `fill_excel_from_args` 先看 profile 的 kind，普通单元格由 `_plan_cells` 制订计划 | `test_excel_fill.py` |
| Excel 科目及费用 | `expense_fill.py` 调度 subject 和 expense。`subjects.py` 生成登记科目计划，七类损益费用使用 `js/expense_adapter.cjs` | `test_subjects.py`、`test_expense_fill.py`、`test_profit_fill.py` |
| Excel 共用规则 | `excel_common.py` 统一数值转换、审核参数和落盘前回读。`expense_verification.py` 处理费用及科目的旧错签认、脱敏和审核结果 | 上述 Excel 测试 |
| 模板只读查询 | `subjects.describe` 查询版本与分级，`blank_diagnostics.py` 匹配重算记录，`external_functions.scan_preflights` 共用工作表读取，`quote_preflight.py` 识别弯引号 | `test_blank_diagnostics.py`、`test_external_functions.py`、`test_quote_preflight.py`、`test_broken_refs.py` |
| 选取交付复验 | `scripts/run_delivery_batch.py --codes EY HN KA JE` 选取合成样本，搭配 `--out` 指定新目录 | `test_delivery_selection.py` |
| 交付条件 | `assessment.py` 汇总检查和严格模式判定，`runner.publish_staged_file` 在发布单个文件时再次防止覆盖 | `test_assessment.py` 和相关填写分支 |

## 扩充科目时的核对顺序

1. 先用 `python quickfill.py subjects --template "模板路径.xlsx" --compact` 确认版本。只看目录时省略 `--template`。目录查询不会扫描模板。
2. 对照 `subject_layouts.json` 的指纹与目标区域，核实 `docs/subject_sources.json` 的来源定义。跨表关系由使用者在本次任务中说明。资料不足时列出待确认项。
3. 在合成夹具上验证预演计划、实际写入与回读。覆盖一条成功路径及一条应拦截的路径。分支执行出错应直接失败，禁止退回 cells 重试。
4. 分级依据见 [分级验收清单](subject-acceptance.md)。空白重算结果只供定位。更新 `subject_acceptance.json` 前重新取得对应版本的交付证据，保留审核失败信息。不得把预演或 `partial` 报成完整通过。

## 本地回归

```powershell
python -B scripts/ci.py --quick
python -B -m unittest discover -s tests -p test_subjects.py
python -B scripts/ci.py --full
node tests/test_workpaper_route_hook.mjs
python -B -m benchmarks --layer excel
```

第二条可替换为上表中的单个测试文件。全量测试与 Excel 基准依次执行，记录跳过项。基准需核对成功和预期拦截两类结果，具体用例见 [基准说明](../benchmarks/README.md)。
