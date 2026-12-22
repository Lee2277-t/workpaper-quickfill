# 本地 Git 与最小 CI

发布仓库只含可分发的项目文件。本地检查需要自行安装项目依赖。

## 日常命令

```powershell
# 快速检查：Python 语法、JSON 可解析性、subjects CLI、状态清单自检
python -B scripts/ci.py --quick

# 完整检查：quick + 全量 unittest + 基准 selftest（缺 Excel/Node 时相关用例计为 skipped）
python -B scripts/ci.py --full

# 启用本地钩子（一次即可）
git config core.hooksPath .githooks
```

`.githooks/pre-commit` 执行 `--quick`；它只拦截明显坏掉的提交，不替代完整检查。完整
`--full` 会运行全量 unittest 和基准的评测器自证；`.githooks/pre-push` 也调用它。
unittest 的 skipped 数量会原样显示，不会写成通过；基准完整分层需要本机模板与
桌面 Excel，单独用 `python -B -m benchmarks --layer all` 运行，并按
`run/pass/fail/not_run` 报告真实通过率。

## 范围与边界

- 已纳入：模板/状态清单的一致性测试、金额与期间守卫测试、现有 Word/Excel 填写
  回归测试、基准的评测器自证（`--layer selftest`）和状态清单自检。
- 不属于 CI 的保证：真实 2024 模板完整交付、外部引擎版本、桌面 Excel 环境、
  模板库定版和真实客户数据。缺失这些依赖时只能记 not_run。
- 仓库不包含真实模板或真实客户资料；模板副本、工作簿输出和基准原始结果放在
  `D:\Temp`，仓库只保留不含真实模板内容的基准汇总报告。
