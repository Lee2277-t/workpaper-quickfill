"""Run the fixed v0 cases. No network, signing overrides or template writes."""

import argparse
import json
import locale
import os
import platform
import sys
import tempfile
import time
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import openpyxl

from . import oracle
from .build_inputs import HERE, digest
from .evaluator import calibrate, delivery, evaluate, require
from .report import markdown, summarize

LAYERS = ("selftest", "plan", "excel", "oracle")
IDS = ("ET", "HC", "JA", "EI3", "P1", "P4", "P5", "N1", "N2", "N4", "E1")


def load_case(name):
    case = json.loads((HERE / "cases" / name / "case.json").read_text("utf8"), parse_float=Decimal)
    require(case["id"] == name, "case ID mismatch")
    return case


def inputs(case):
    source = case["source"]
    path = HERE / "inputs" / (source["input"] + ".json")
    require(digest(path) == source["sha256"], f"fixture hash mismatch: {path.name}")
    rows = json.loads(path.read_text("utf8"))
    if source.get("mutation") == "opening+0.01":
        rows[0][2] = str(Decimal(rows[0][2]) + Decimal("0.01"))
    return rows


def selftest(result, case, rows):
    if "control" in case:
        fault = "period_upper_bound" if case["id"] == "N2" else "rollforward"
        try:
            oracle.recompute(case, rows)
        except ValueError as exc:
            require(str(exc) == fault, "wrong fault")
        else:
            raise ValueError("negative fixture is valid")
        result["fault"] = fault
        case = load_case(case["control"])
        rows = inputs(case)
        result["control"] = case["id"]
    values, totals = oracle.recompute(case, rows)
    expected = case["expected"]
    result["calibration"] = calibrate({**expected["values"], **expected.get("totals", {})},
                                      {**values, **totals}, expected.get("tolerance", 0))
    require(all(result["calibration"].values()), "evaluator calibration")


def blind(result, case, rows, folder):
    expected, source = case["expected"], case["source"]
    if "template" in case:
        from .subject import TEMPLATES

        output = folder / "out.xlsx"
        if not output.is_file():
            raise FileNotFoundError("本轮无 L1 交付文件，无法盲核")
        template = TEMPLATES / case["template"]["file"]
        require(digest(template) == case["template"]["sha256"], "template hash")
        values, totals = oracle.recompute(case, rows)
        require(values == expected["values"] and totals == expected["totals"], "source vs key")
        delivery(result, template, output, values, totals)
        return
    files = oracle.originals(case)
    if source["kind"] == "fab":
        actual = oracle.fab(files, expected)
    elif source["input"].startswith("af-"):
        actual = oracle.audit_flow(files, source)
    else:
        actual, difference = oracle.zera(files, source["code"])
        if result["expectedBlock"] == "GL-014":
            require(difference == expected["difference"], "wrong GL-014 difference")
            result["blocked"] = True
            raise ValueError("GL-014: opening + debits - credits != closing")
        require(difference == 0, "rollforward")
    evaluate(result, expected["values"], actual, expected.get("tolerance", 0))


def run_case(case, layer, folder):
    start = time.perf_counter()
    block = case["expected"].get("block", {}).get(layer)
    result = dict(id=case["id"], layer=layer, step="input", status="fail",
                  expectedBlock=block, blocked=False,
                  group="template" if "template" in case else
                        "FAB" if case["source"]["kind"] == "fab" else "ledger")
    try:
        rows = inputs(case)
        result["step"] = layer
        if layer == "selftest":
            selftest(result, case, rows)
        elif layer == "oracle":
            blind(result, case, rows, folder)
        else:
            from . import subject

            if "template" in case:
                folder.mkdir(exist_ok=True)
                subject.local(result, case, rows, folder)
            else:
                subject.ledger(result, case, rows)
        require(not block, "expected rejection missing")
        result["status"] = "pass"
    except (FileNotFoundError, ModuleNotFoundError, PermissionError) as exc:
        result.update(status="not_run", reason=str(exc))
    except Exception as exc:
        result["reason"] = f"{type(exc).__name__}: {exc}"
    result["ms"] = round((time.perf_counter() - start) * 1000)
    return result


def environment():
    env = dict(os=platform.platform(), python=platform.python_version(),
               locale=locale.getlocale()[0], openpyxl=openpyxl.__version__, excel="unknown")
    if os.name == "nt":
        import winreg

        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                               r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration") as key:
                env["excel"] = winreg.QueryValueEx(key, "VersionToReport")[0]
        except OSError:
            pass
    return env


def exit_code(results):
    if any(r["status"] == "fail" and not r["blocked"] for r in results):
        return 1
    return 3 if any(r["status"] == "not_run" for r in results) else 0


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--layer", choices=(*LAYERS, "all"), default="all")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    layers = LAYERS if args.layer == "all" else [args.layer]
    root = Path("D:/Temp") if os.name == "nt" and Path("D:/Temp").is_dir() else Path(tempfile.gettempdir())
    root = root / "wqf-bench"
    root.mkdir(parents=True, exist_ok=True)
    now = datetime.now().astimezone()
    run = Path(tempfile.mkdtemp(dir=root, prefix=now.strftime("%Y%m%d-%H%M%S-")))
    cases = [load_case(name) for name in IDS]
    results = []
    for layer in layers:
        for case in cases:
            if layer not in case["layers"]:
                continue
            folder = run / case["id"]
            record = run_case(case, layer, folder)
            results.append(record)
    for case in cases:
        if "template" in case:
            (run / case["id"] / "out.xlsx").unlink(missing_ok=True)
    report = dict(timestamp=now.isoformat(timespec="seconds"), directory=str(run), layer=args.layer,
                  environment=environment(), results=results, summary=summarize(results),
                  exitCode=exit_code(results))
    content = json.dumps(report, ensure_ascii=False, indent=2, default=str)
    summary = markdown(report)
    (run / "results.json").write_text(content + "\n", "utf8")
    (run / "summary.md").write_text(summary, "utf8")
    print(content if args.json else summary)
    return report["exitCode"]
