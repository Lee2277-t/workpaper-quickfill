"""Keep delivery, ledger, external calibration and evaluator results separate."""

from statistics import median


def counts(rows):
    ran = [r for r in rows if r["status"] != "not_run"]
    positive = [r for r in ran if not r["expectedBlock"]]
    passed = sum(r["status"] == "pass" for r in ran)
    blocked = sum(r["blocked"] for r in ran)
    stats = dict(run=len(ran), passed=passed, fail=len(ran) - passed, not_run=len(rows) - len(ran),
                 blocked=blocked, unexpected=len(ran) - passed - blocked,
                 valid=[passed, len(positive)], fault=[blocked, len(ran) - len(positive)])
    if ran:
        stats["medianMs"] = median(r["ms"] for r in ran)
        stats["maxMs"] = max(r["ms"] for r in ran)
    if rows[0]["layer"] in ("plan", "excel"):
        stats["falseReject"] = [sum(bool(r.get("rejected")) for r in positive), len(positive)]
    for key in ("cells", "totals", "formula", "const", "struct"):
        pairs = [r[key] for r in positive if key in r and r["layer"] != "excel"]
        if pairs:
            stats[key] = [sum(col) for col in zip(*pairs)]
    if rows[0]["layer"] == "selftest":
        for key in ("gold", "blank", "mutation", "red"):
            stats[key] = [sum(r.get("calibration", {}).get(key, False) for r in ran), len(ran)]
    stats["pass"] = stats.pop("passed")
    return stats


def summarize(results):
    groups = {}
    for r in results:
        name = r["layer"]
        if r["group"] == "FAB":
            name += "/FAB"
        elif name != "selftest":
            groups.setdefault(name + "/" + r["group"], []).append(r)
        groups.setdefault(name, []).append(r)
    return {k: counts(v) for k, v in groups.items()}


def ratio(pair):
    n, d = pair
    return f"{n}/{d} ({n/d:.1%})" if d else "—"


def markdown(report):
    env = report["environment"]
    lines = [
        "# Workpaper QuickFill 金标准基准 v0", "",
        f"运行于 {report['timestamp']}，层级 `{report['layer']}`，退出码 {report['exitCode']}。",
        f"{env['os']}，{env['locale']}，Python {env['python']}，openpyxl {env['openpyxl']}，"
        f"Office 安装版本 {env['excel']}。L1 请求 Excel 完整重算，实际执行情况见逐题记录。",
        "", "## 各层结果", "",
        "同层总行含其子组，FAB 独立。fail 包含预期拦截，分母 run 排除 not_run。"
        "有效题仅计预期成功且已运行的样本。空分母显示 —。", "",
        "|层 / 组|run|pass|fail|其中预期拦截|not_run|pass / run|有效题通过|故障拦截|",
        "|---|---:|---:|---:|---:|---:|---|---|---|",
    ]
    for name, s in report["summary"].items():
        lines.append(f"|{name}|{s['run']}|{s['pass']}|{s['fail']}|{s['blocked']}|{s['not_run']}|"
                     f"{ratio((s['pass'], s['run']))}|{ratio(s['valid'])}|{ratio(s['fault'])}|")
    lines.extend(["", "## 指标", ""])
    for name, s in report["summary"].items():
        metrics = [f"{k} {ratio(s[k])}" for k in
                   ("cells", "totals", "formula", "const", "struct", "falseReject",
                    "gold", "blank", "mutation", "red") if k in s and s[k][1]]
        if s["run"]:
            metrics.append(f"耗时中位 / 最大 {s['medianMs']} / {s['maxMs']} ms")
        if metrics:
            lines.append(f"- {name}  " + "，".join(metrics))
    lines.extend(["", "## 逐题记录", "", "|题号|层|状态|步骤|说明|", "|---|---|---|---|---|"])
    for r in report["results"]:
        note = r.get("reason", "")
        if r["blocked"]:
            note = f"预期拦截 {r['expectedBlock']} · " + note
        elif r.get("control"):
            note = "负例变异及对照 " + r["control"]
        elif r["layer"] != "excel" and r.get("cells"):
            note = "目标 " + ratio(r["cells"])
        elif r.get("outputSha256"):
            note = "交付 SHA-256 " + r["outputSha256"]
        note = note.replace("|", "/").replace("\n", " ")
        lines.append(f"|{r['id']}|{r['layer']}|{r['status']}|{r['step']}|{note}|")
    lines.extend(["", "## 解读范围", "",
                  "本地模板仅 ET、HC、JA、EI3 四个版本，来源均为合成数据。"
                  "L0 包含模板计划与公开账簿解析。L2 的 ledger 行只复核外部源数据，"
                  "template 行须有本轮交付文件。L3 仅校准评分器，负例复用有效对照。", "",
                  "audit-flow mock 与 FinancialAuditBench AP 采用 MIT 许可。"
                  "[ZeraBooks](https://www.zerabooks.com) 的[样本](https://github.com/ZeraBooks/general-ledger-csv-spec)"
                  "按 [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/) 选科目并汇总。"
                  "FAB 仅评 row_value。未测真实客户、语义映射、上年、GL-012、GL-016，"
                  "不推算模板支持率。", ""])
    return "\n".join(lines)
