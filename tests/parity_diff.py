"""Compare v2.20 to the CI-built Rust CLI offline. Never log workbook values."""
from __future__ import annotations

import argparse
from collections import Counter
from dataclasses import fields, is_dataclass
from datetime import date
import json
import math
import os
from pathlib import Path
import subprocess
import shutil
import tempfile
import sys
import types

ROOT = Path(__file__).resolve().parents[1]
PERIODS = [
    ("2026-12-01", "2026-12-28"),
    ("2026-11-01", "2026-11-30"),
    ("2026-10-01", "2026-10-31"),
    ("2026-01-01", "2026-12-31"),
]


def reference():
    src = subprocess.check_output(["git", "show", "371ed608e0629173f23b7f8bdffd846a87545719:data_engine.py"], cwd=ROOT)
    module = types.ModuleType("v220_reference")
    sys.modules[module.__name__] = module
    module.__file__ = str(ROOT / "data_engine.py")
    exec(compile(src, module.__file__, "exec"), module.__dict__)
    return module


def compare(left, right, path, diffs):
    if is_dataclass(left):
        left = {f.name: getattr(left, f.name) for f in fields(left)}
    if isinstance(left, date):
        left = left.isoformat()
    if isinstance(left, dict) and isinstance(right, dict):
        for key in left.keys() | right.keys():
            name = path + (".<key>" if path.endswith(".annotators") else "." + key)
            if key in left and key in right:
                compare(left[key], right[key], name, diffs)
            else:
                diffs[name + ".missing"] += 1
    elif isinstance(left, (list, tuple)) and isinstance(right, list):
        if len(left) != len(right):
            diffs[path + ".length"] += abs(len(left) - len(right))
        for i, (a, b) in enumerate(zip(left, right)):
            compare(a, b, f"{path}[{i}]", diffs)
    elif type(left) in (float, int) and type(right) in (float, int):
        if not math.isclose(left, right, rel_tol=0, abs_tol=1e-9):
            diffs[path] += 1
    elif type(left) is not type(right) or left != right:
        diffs[path] += 1


def check(want, got, label):
    diffs = Counter()
    compare(want, got, label, diffs)
    print(f"{label}: {diffs.total()} differences", flush=True)
    for key, count in diffs.most_common(12):
        print(f"  {key} ({count})")
    return diffs.total()


def main():
    if os.environ.get("CI"):
        sys.exit("Local comparison only")
    ap = argparse.ArgumentParser()
    ap.add_argument("--exe", type=Path, default=ROOT / "target/parity/dump_report.exe")
    ap.add_argument("--files", nargs=3, metavar=("WORKLOG", "REWORK", "DISTRIBUTION"))
    ap.add_argument("--dataset-only", action="store_true")
    args = ap.parse_args()
    if args.files:
        paths = args.files
    else:
        cfg = Path(os.environ["APPDATA"]) / "WorklogReportPro/worklog_report_settings.json"
        settings = json.loads(cfg.read_text(encoding="utf-8-sig"))
        paths = [settings[k] for k in ("worklog_path", "rework_path", "dist_path")]
    if not args.exe.is_file() or not all(Path(p).is_file() for p in paths):
        sys.exit("Missing parity binary or input workbook")
    # Use identical snapshots when OneDrive is updating an open workbook.
    with tempfile.TemporaryDirectory(prefix="report-parity-") as folder:
        copies = [shutil.copyfile(p, Path(folder) / f"input{i}.xlsx") for i, p in enumerate(paths)]
        return run(args, [str(p) for p in copies])


def run(args, paths):
    engine = reference()
    ds = engine.load_dataset(*paths[:2], distribution_path=paths[2], use_cache=False)
    if ds.warnings or not (ds.worklog_blocks and ds.rework_records and ds.distribution_jobs):
        sys.exit("Reference inputs incomplete")
    periods = [] if args.dataset_only else PERIODS
    command = [str(args.exe.resolve()), *paths, *(d for pair in periods for d in pair)]
    with subprocess.Popen(command, stdout=subprocess.PIPE) as rust:
        assert rust.stdout
        diff = check(ds, json.loads(rust.stdout.readline()), "dataset")
        for start, end in periods:
            for mode in ("rework", "worklog"):
                result = engine.build_report(ds, date.fromisoformat(start), date.fromisoformat(end), source_mode=mode)
                if not result.all_rows:
                    sys.exit(f"No data for {start}..{end}")
                diff += check(result, json.loads(rust.stdout.readline()), f"{start}..{end}/{mode}")
        if rust.stdout.read().strip() or rust.wait():
            sys.exit("Rust CLI output incomplete or unexpected")
    return int(diff != 0)


if __name__ == "__main__":
    sys.exit(main())
