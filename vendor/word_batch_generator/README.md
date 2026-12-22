# Word 模板批量生成工具（离线全功能版）

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Latest release](https://img.shields.io/github/v/release/Lee2277-t/word-batch-generator)](https://github.com/Lee2277-t/word-batch-generator/releases/latest)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11-0078D6)](https://github.com/Lee2277-t/word-batch-generator/releases/latest)
[![Offline](https://img.shields.io/badge/offline-100%25-2ea44f)](#隐私与说明)

一款 **100% 本地离线运行** 的 Windows 桌面与命令行工具，可根据 Excel 清单批量替换 Word（`.docx`）模板内容，输出**原格式完全不变**且**自动清除黄色高亮**的独立 Word 文件，并提供面向审计与高频办公的一系列按需勾选增强功能。

> 仓库只包含程序源码、合成测试数据与公开文档，不包含任何真实客户资料或真实模板。

---

## 核心特性

### 1. 自动识别 + 手动兜底双模式（有高亮、无高亮都能用）
- **智能自动（默认）**：按 `黄色高亮 → {{占位符}} → 无高亮样本反推` 三级自动识别；即便是完全没涂黄、没写占位符的普通 Word 成品，也能自动匹配 Excel 基准行反推出全部待替换字段。
- **手动指定兜底**：随时点击「+ 新增手动替换规则」，内置「从模板选词」可直接点选模板文字免手打，实时显示命中次数，既可叠加补漏，也可纯手动独立运行。
- **原版式 100% 保留**：直接操作 `.docx` 底层 XML，支持跨 `<w:r>` 精准替换与碎片高亮合并，未改动页眉/页脚/样式逐字节原样保留。

### 2. 实用交互与财审格式
- **窗口原生拖拽导入**：直接把 Word 模板、Excel 清单或输出文件夹拖进窗口即可自动加载。
- **直观文件命名**：`主名称列 + 连接符 + 附加列` 下拉选择，实时展示 `命名效果示例`（复杂格式可勾选「自定义命名规则」）。
- **9 种专业字段格式**：文本原样（保留前导零）、空值自动填“无”、金额千分位（`#,##0.00`）、普通两位小数、千分位整数、**人民币财务大写**（如 `叁万叁仟零叁拾柒元叁角壹分`）、**中文日期**（`2026年12月15日`）、标准日期（`2026-12-15`）、原始值不修剪。

### 3. 高阶审计增强（全部默认关闭，按需勾选开启）
- **一对多多行合并表格**：勾选「同一对象多行合并进同份Word表格」并选择分组依据列（如 `单位名称-最新名称` + `函证抬头`），同一家公司/同一家银行的多条账户明细自动克隆并填入明细表格的多行中。
- **导出合并打印总档（`.docx`）**：纯 XML 离线将本批所有生成结果按页拼接为一份《全部合并打印版.docx》，一次打开即可一键全量打印。
- **同步批量转 PDF**：调用本机已安装的 Microsoft Word 或 WPS Office 自动将生成结果批量转为 PDF（保存至 `PDF导出/` 目录）；未安装时友好提示不影响 Word 生成。
- **导出发函控制清单（`.xlsx`）**：自动在输出目录生成带样式、冻结表头与自动筛选的《发函控制清单.xlsx》，记录每份文档的生成状态、文件名、合并明细行数、Excel 来源行号与关键业务字段，可直接用于审计回函追踪底稿。

---

## 快速开始

### 使用现成 EXE（Windows 10/11）

1. 打开 [Releases](https://github.com/Lee2277-t/word-batch-generator/releases/latest)，下载 Windows x64 发布包 `word-batch-generator-v1.0.0-windows-x64.zip`（如后续版本更新，以下载页最新的 `word-batch-generator-v*-windows-x64.zip` 为准）。
2. 解压后双击 `Word模板批量生成工具.exe`，无需安装 Python。
3. 将 Word 模板与 Excel 清单拖入窗口（或手动选择），核对自动识别结果后选择输出目录，点击「开始批量生成」。
4. 勾选「同步转 PDF」时，本机需安装 Microsoft Word 或 WPS；未安装不影响 Word 生成。

> 首次运行如出现 Windows「已保护你的电脑」提示，这是本地独立打包、未购买商业代码签名证书所致，可点「更多信息 → 仍要运行」。请只从本仓库 Releases 下载。
>
> - **本机源码运行**：双击 `启动工具.bat` 即可无黑框打开图形界面（需 Python 3.11+ 并安装依赖）。

### 从源码运行

环境：Windows + Python 3.11 及以上（python.org 安装包自带 tkinter）。

```powershell
python -m pip install -r requirements.txt
python gui.py
```

---

## 命令行用法（CLI）

```powershell
# 1. 智能自动识别并批量生成
python cli.py -t "模板.docx" -e "清单.xlsx" -o "输出目录"

# 2. 按公司+银行一对多合并明细行 + 合并打印总档 + 导出控制清单 + 批量导PDF
python cli.py -t "模板.docx" -e "清单.xlsx" -o "输出目录" --merge-by "单位名称-最新名称,函证抬头" --merge-print --export-ledger --export-pdf

# 3. 追加手动兜底规则（支持 rmb_upper / date_cn / text_or_wu 等全部 9 种格式）
python cli.py -t "模板.docx" -e "清单.xlsx" -o "输出目录" --rule "金额大写示例=25/12/31余额:rmb_upper"

# 4. 保存与复用 JSON 配置方案（完整保存自动/手动规则、命名方式及各项开关）
python cli.py -t "模板.docx" -e "清单.xlsx" -o "输出目录" --save-profile "方案.json"
python cli.py -t "模板.docx" -e "新清单.xlsx" -o "新输出目录" --profile "方案.json"
```

---

## 自动化测试

```powershell
python -m unittest discover -s tests -v
```

公开测试使用临时生成的合成 Word 模板与 Excel 工作簿，不依赖任何真实客户数据。GitHub Actions 在 `windows-latest` 上运行同一套测试（见 `.github/workflows/tests.yml`）。真实数据回归测试（如有）仅保存在本机并被 `.gitignore` 排除，不会进入仓库。

---

## 隐私与说明

- 工具完全离线运行，不上传数据；仓库内的测试模板与清单均为临时合成的虚构占位内容。
- 工具只负责按清单批量替换与导出文档，不替代审计判断；发函前请由项目组复核关键字段与格式，并以适用准则、事务所模板和监管要求为准。
- 发布包为本地独立打包，未进行商业代码签名，首次运行可能被 Windows SmartScreen 提示。

---

## 许可证

[MIT](LICENSE)

---

## English

A 100% offline Windows desktop/CLI tool that batch-generates Word documents from an Excel list by replacing fields in a `.docx` template while preserving the original formatting. Download the standalone executable from [Releases](https://github.com/Lee2277-t/word-batch-generator/releases/latest); source code and synthetic tests are in this repository. All data stays on your machine. MIT licensed.
