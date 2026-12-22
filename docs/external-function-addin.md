# 外接函数加载项来源与可用性核查

日期：2026-12-20

本文件记录对 `_xll.cw_*` 函数来源的只读识别结果，以及当前机器上能否进行加载项复验的核查。原模板、原版缓存和验收分级均未改变。

## 结论

- 17 个登记版本直接调用的六种函数 `cw_act`、`cw_actdesc`、`cw_clp`、`cw_lsdesc`、`cw_map`、`cw_mapdesc`，与 [Caseware UDF functions](https://www.caseware.com/docs/en/desktop/working-papers/practice/caseware-connector/udf-functions) 中 Caseware Connector 的 Excel UDF 列表逐项同名。
- 未登记工作簿中还出现 `cw_entdesc`、`cw_field`、`cw_sdate_field`，也在该官方 UDF 列表中。
- 受影响的 17 个版本全部含 veryHidden 的“闻孚参数”工作表（模板根目录 213 个 `.xlsx` 中 184 个含该表）；[CaseWare 中国联系我们](http://www.caseware.com.cn/contactUs.html) 列无锡闻孚信息科技有限公司为中国区指定经销商和服务支持。两项线索共同指向 CaseWare Working Papers + Connector / 闻孚的底稿环境。模板文件本身没有可核验的加载项名称、版本或许可证信息，具体版本仍需向模板来源或闻孚确认。
- 本机没有发现 CaseWare Working Papers、CaseWare Connector、对应 XLL 或 Excel COM 加载项登记。当前无法在加载项可用的环境中复算这 17 个版本，仍不能对 43 个直接调用格和 42 个可能上游错误格作加载项验证。

## 官方行为与本机现象的对应关系

按 Caseware Connector 当前官方文档：

- UDF 函数只在 Excel 中适用；Connector 安装文件需从 MyCaseware 下载，组织必须有有效 Connector 许可证；安装后出现在 Word/Excel 的 Add-ins 选项卡。[Install Connector](https://www.caseware.com/docs/en/desktop/working-papers/practice/caseware-connector/install-connector)
- UDF 链接要取得数据，需要同时安装 Working Papers 和 Connector；只安装其中一个时链接不会连接。[Connect to Working Papers](https://www.caseware.com/docs/en/desktop/working-papers/practice/caseware-connector/connect-working-papers)
- 单元格显示 `#NAME?` 的文档说明是 Excel 找不到 Connector UDFs；显示 `#N/A` 的文档说明是 Excel 无法连接到 Working Papers 客户文件。[Common issues in Excel](https://www.caseware.com/docs/en/desktop/working-papers/practice/caseware-connector/common-issues-excel)
- 文件是否位于 Working Papers 客户文件目录、客户文件是否打开、是否启用“Use Client File opened in Working Papers for UDFs”，都会影响 UDF 是否能连接；从工作底稿文件结构之外单独复制的模板不保证能得到结果。
- 这些是官方通用说明和本次现象的对应关系，不证明模板错误一定由环境缺失引起，也不证明在具备 CaseWare 环境后所有格都会恢复。

## 本机只读核查

核查目的仅是确认当前机器是否具备复验条件；没有安装、启用、禁用、替换或注册任何加载项，也没有打开或修改工作簿。

| 检查 | 结果 |
| --- | --- |
| Windows 卸载登记（HKLM/HKCU，含 WOW6432Node） | 未发现名称匹配 CaseWare、Working Papers、Connector、闻孚、快思维或 CaseView 的条目。 |
| 程序目录、用户配置目录、开始菜单 | 未发现 CaseWare、Working Papers、Connector、闻孚、快思维或 CaseView。 |
| 本机 XLL 文件 | D 盘未找到 `.xll`；Office/AppData 下仅见 Office 自带的 `ANALYS32.XLL`。 |
| Excel 加载项注册表 | 未发现 CaseWare/Connector 登记；无 OPEN 启动项，XLSTART 为空。 |
| 后台 Excel 16.0 COM 枚举 | `AddIns`/`AddIns2` 仅列出 Euro Currency Tools、分析工具库、分析工具库 - VBA、规划求解；`COMAddIns` 仅见 Data Streamer、OfficePLUS、Power Pivot、中文简繁转换、百度网盘。没有 CaseWare/Connector。此次只启动了一个隐藏的后台 Excel 实例并枚举，随后退出，没有打开工作簿。 |

限制：核查只覆盖当前机器和当前用户的可见范围；没有检查其他工作站、网络共享、云桌面或未登记的便携 XLL，也没有在 Excel 界面中逐项查看“禁用项目”。因此结论是“当前机器未发现可用于复验的 CaseWare 环境”，不是“模板永远无法运行”。根目录全量扫描对象是 213 个 `.xlsx`，另有 1 个 `.xls` 目录表未纳入。

## 与 43 格、85 格的关系

- 登记版本仍是 17 个文件、43 个直接调用格；这 43 格全部在 85 个新增错误内。
- 其余 42 格仍为 `possibleUpstream`，`unknownCause` 为 0；加载项不可用不改变静态分类。
- 模板根目录全量扫描发现未登记工作簿也使用同一族 UDF。详见[外接函数复核报告](external-function-review.md)的“模板根目录全量扫描”一节。未登记工作簿没有本次空白重算证据，不在 85 个新增错误或验收范围内。
- 本次之前把“全库 130 版只有 17 版有直接调用”作为全量结论，该结论只适用于 130 个已登记科目版本；根目录另有 83 个未登记 `.xlsx`，其中 7 个有直接调用。此处按实际根目录范围更正口径。

## 下一步需要的外部条件

1. 确认是否能取得已授权的 CaseWare Working Papers + Connector 环境，以及模板来源要求的 Connector 版本。模板属 2024 年版（部分文档属性显示 2021 年修改），当前在线文档可能对应较新的 Connector；版本兼容性需向闻孚或模板发行方确认。
2. 准备一个**合成测试客户文件**，包含模板引用的 CLP 参数、Document ID、科目/映射数据等；不要用真实客户资料测试，也不要把测试客户文件写入仓库。
3. 在 Working Papers 客户文件结构中打开模板副本，或按官方说明启用当前客户文件连接，确认 Connector 已在 Excel 中加载，然后重算副本。
4. 逐格复核 43 个直接调用格和 42 个可能上游格，重点包括 HD 销售费用截止测试 A16，以及 HJ 的 5 个 `#N/A`。记录每格结果，不以 `#NAME?` 消失或某格有值代替独立审核。
5. 若无法取得授权环境，这 17 个版本继续按 `blocked` 处理；不得通过删除/替换 UDF、解除链接、硬编码缓存值或修改验收标准绕过。

## 相关文件

- [外接函数复核报告](external-function-review.md)
- [机器可读证据](external-function-evidence.json)
- [空白副本重算报告](blank-review.md)
