"""Small CLI reports for agents. Never recompute an audit decision here."""

from .expense_fill import _sanitize_text


_IDENTITY = ("kind", "passed", "exitCode", "dryRun", "template", "out", "subject")
_FILL = (
    "attempted", "succeeded", "engine", "plannedCells", "writtenCells",
    "verifiedCells", "verifiedTotals", "sheetCounts", "engineExitCode",
    "engineReportedErrorCount", "engineFormulaCount", "baselineErrorCount",
)
_EFFECTIVE = (
    "passed", "rawPassed", "acceptedExistingErrors", "unchangedPlaceholderCount",
    "unusedAcceptedExistingErrors", "remainingFailureCount", "malformedFailureCount",
    "hardCheckFailures", "formulaModifiedWarningCount", "verifierExitCode",
    "exitCodeConsistent",
)
_CHECK = ("checked", "passed", "errorCount", "hitCount", "failureCount",
          "rowsChecked", "checkedCount")
_ASSESSMENT = (
    "scope", "phase", "status", "tied", "strict", "consistent",
    "consistencyFinding", "exceptions", "notEvaluated", "counts",
)


def _pick(source, keys):
    if not isinstance(source, dict):
        return source
    return {key: source[key] for key in keys if key in source}


def _verification(report, *, failed):
    result = _pick(report, ("passed", "parseError", "exitCode", "redacted"))
    if isinstance(report, dict) and isinstance(report.get("checks"), dict):
        checks = report["checks"]
        result["checks"] = {k: _pick(v, _CHECK) for k, v in checks.items()}
        unchecked = [k for k, v in checks.items()
                     if not isinstance(v, dict) or v.get("checked") is not True]
        if unchecked:
            result["unchecked"] = unchecked
    if failed and isinstance(report, dict):
        # A blocked job should be diagnosable without repeating the Excel write.
        for key in ("failures", "warnings"):
            if isinstance(report.get(key), list):
                result[key] = [
                    _pick(v, ("type", "location", "sheet", "cell", "errorValue"))
                    for v in report[key] if isinstance(v, dict)
                ]
    return result


def _note(item):
    if isinstance(item, str):
        return _sanitize_text(item)
    note = _pick(item, ("type", "message", "location", "errorValue"))
    if isinstance(note, dict) and isinstance(note.get("message"), str):
        note["message"] = _sanitize_text(note["message"])
    return note


def _result(item, index):
    if not isinstance(item, dict):
        return {"index": index, "result": item}
    result = {"index": index, **_pick(item, _IDENTITY)}
    plan = item.get("plan")
    if isinstance(plan, dict):
        if plan.get("subjectCode"):
            result.setdefault("subject", plan["subjectCode"])
        if plan.get("warnings"):
            result["planWarnings"] = [_note(v) for v in plan["warnings"]]
        if plan.get("uncertainMappings"):
            result["uncertainMappings"] = plan["uncertainMappings"]
    for key, fields in (("fill", _FILL), ("verificationEffective", _EFFECTIVE),
                        ("assessment", _ASSESSMENT)):
        if key in item:
            result[key] = _pick(item[key], fields)
    if "verification" in item:
        result["verification"] = _verification(item["verification"], failed=item.get("passed") is False)
    for key in ("failures", "warnings"):
        if key in item:
            result[key] = [_note(v) for v in item[key]] if isinstance(item[key], list) else item[key]
    return result


def summarize_batch(payload):
    """Keep results in manifest order, including failures and missing checks."""
    if not isinstance(payload, dict) or not isinstance(payload.get("results"), list):
        return payload
    results = [_result(item, i) for i, item in enumerate(payload["results"])]
    summary = dict(payload, results=results)
    # Share only identical details. Keep decisions and exceptions on every job.
    assessments = [r.get("assessment") for r in results]
    if len(results) > 1 and all(isinstance(a, dict) for a in assessments):
        details = _pick(assessments[0], ("notEvaluated", "counts"))
        if details.get("notEvaluated") and all(
            _pick(a, details) == details for a in assessments[1:]
        ):
            summary["commonAssessment"] = details
            for assessment in assessments:
                for key in details:
                    del assessment[key]
                assessment["detailsRef"] = "commonAssessment"
    return summary
