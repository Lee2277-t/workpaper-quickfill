"""Prepare a complete set of reviewed mappings for a later fill-batch run."""

import json
import tempfile
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from .batch_fill import _resolve_manifest_item_paths
from .batch_source import BatchLedgers
from .draft_subject import draft_profile, write_profile
from .errors import _FillError
from .subjects import require


_PATHS = ("template", "data", "out")
_KEYS = {*_PATHS, "balance", "journal", "sourceSheet", "periodEnd"}


def _jobs(path, dest):
    raw = json.loads(path.read_text("utf-8-sig"))
    require(isinstance(raw, dict) and set(raw) == {"jobs"} and
            isinstance(raw["jobs"], list) and raw["jobs"], "清单应只包含非空 jobs 数组。")
    jobs = []
    inputs, outputs = set(), set()
    for index, item in enumerate(raw["jobs"]):
        require(isinstance(item, dict) and not item.keys() - _KEYS and
                all(isinstance(item.get(k), str) and item[k].strip() for k in _PATHS),
                f"jobs[{index}] 需要 template、data、out，不能包含未支持字段。")
        require(len(item.keys() & {"balance", "journal"}) == 1 and
                all(isinstance(item[k], str) and item[k].strip()
                    for k in ("periodEnd", "sourceSheet") if k in item),
                f"jobs[{index}] 请选择一种账簿，来源表和截止日如有提供须为非空字符串。")
        job = _resolve_manifest_item_paths(item, path.parent)
        template, data, out = (Path(job[k]) for k in _PATHS)
        require(template.suffix.lower() == out.suffix.lower() == ".xlsx",
                f"jobs[{index}] 的模板和交付路径须为 xlsx。")
        require(not out.exists() and out != dest and out not in dest.parents,
                f"jobs[{index}] 交付路径已存在或与配置目录冲突。")
        require(out not in outputs, f"jobs[{index}] 交付路径重复。")
        inputs.update((template, data))
        outputs.add(out)
        jobs.append(job)
    require(not inputs & outputs, "交付路径与本批次的模板或来源文件冲突。")
    return jobs


def _generate(jobs, dest):
    # Each data file is used for discovery and plan validation.
    ledgers = BatchLedgers([Path(job["data"]) for job in jobs] * 2)
    ready, results, failures = [], [], []
    with tempfile.TemporaryDirectory(dir=dest.parent) as tmp:
        package = Path(tmp) / "profiles"
        package.mkdir()
        for index, job in enumerate(jobs):
            try:
                draft = draft_profile(
                    Path(job["template"]), Path(job["data"]), ledgers=ledgers,
                    balance=job.get("balance"), journal=job.get("journal"),
                    source_sheet=job.get("sourceSheet"), period_end=job.get("periodEnd"),
                )
            except _FillError as exc:
                failures.append({"index": index, "type": exc.failure_type, "message": exc.message})
                continue
            except (OSError, ValueError, BadZipFile, ParseError, KeyError) as exc:
                failures.append({"index": index, "type": "draft_input_invalid",
                                 "message": f"无法读取模板或账簿（{type(exc).__name__}）。"})
                continue
            profile = draft.pop("profile")
            name = f"profile-{index + 1:04d}.json"
            write_profile(package / name, profile)
            ready.append({**{k: job[k] for k in _PATHS}, "profile": name})
            results.append({"index": index, "subject": profile["subject"],
                            "mode": "journal" if "journal" in job else "balance", **draft})
        if failures:
            return {"failures": failures}
        write_profile(package / "jobs.json", {"jobs": ready})
        package.rename(dest)
    return {"manifest": str(dest / "jobs.json"), "results": results, "failures": []}


def draft_batch_from_args(args):
    try:
        dest = Path(args.out_dir).expanduser().absolute()
        require(not dest.exists() and not dest.is_symlink(), "配置目录已存在，未覆盖。")
        jobs = _jobs(Path(args.manifest).expanduser().resolve(), dest.resolve())
        dest.parent.mkdir(parents=True, exist_ok=True)
        payload = _generate(jobs, dest)
    except _FillError as exc:
        payload = {"failures": [{"type": exc.failure_type, "message": exc.message}]}
    except (OSError, ValueError) as exc:
        payload = {"failures": [{"type": "draft_batch_invalid",
                                 "message": f"请检查清单、输入和配置目录（{type(exc).__name__}）。"}]}
    passed = not payload["failures"]
    return {"command": "draft-batch", "passed": passed, "exitCode": 0 if passed else 2, **payload}
