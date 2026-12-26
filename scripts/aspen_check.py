#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Read-only Aspen Plus convergence checker (COM) with a pure-Python testable core.

Why this script exists:
  - Naive scripts count `BLKSTAT == 1` and declare "0 errors" when the model never
    actually ran (all statuses are None and CVSTAT is None).
  - `CSSTAT=2`, `PPSTAT=2` are normal, and `UOSSTAT=1` / `PER_ERROR=1` appear even on
    fully converged models. Hard errors are `CVSTAT != 0` or `BLKSTAT == 1`.
  - Container nodes in Aspen's COM tree return `.Value == 1` (sometimes even with a
    unit string like 'bar'); always skip nodes with Elements.Count > 0.

Usage:
  python scripts/aspen_check.py --self-test
  python scripts/aspen_check.py --file "D:\\models\\plant.bkp" --run --json out.json
  python scripts/aspen_check.py --attach "D:\\models\\plant.apw"

Exit codes: 0 = ok/warning (results usable), 2 = error/empty (not usable), 1 = script error.
`pywin32` is imported lazily inside live functions so --self-test runs on Linux CI.
"""

from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path
from typing import Any

RUN_STATUS_CODES = ("RSTAT", "CVSTAT", "CSSTAT", "UOSSTAT", "PPSTAT", "SENSSTAT", "ITSTAT", "PER_ERROR")
STREAM_CHECK_LEAVES = ("RES_TEMP", "RES_PRES", "RES_MASSFLOW")

# International Table calorie conversion (Aspen MET / METCBAR cal is IT cal, NOT 4.184 J).
UNIT_TO_KW = {
    "kw": 1.0,
    "mw": 1000.0,
    "w": 0.001,
    "j/sec": 0.001,
    "j/s": 0.001,
    "kj/sec": 1.0,
    "kj/s": 1.0,
    "cal/sec": 0.0041868,
    "cal/s": 0.0041868,
    "kcal/sec": 4.1868,
    "kcal/s": 4.1868,
    "kcal/hr": 0.001163,
    "kcal/h": 0.001163,
    "gcal/hr": 1163.0,
    "gcal/h": 1163.0,
    "btu/hr": 0.00029307107,
    "btu/h": 0.00029307107,
}


def duty_to_kw(value: float | None, unit: str | None) -> float | None:
    """Convert a heat/power duty reading to kW using Aspen IT-calorie units (4.1868 J)."""
    if value is None:
        return None
    try:
        v = float(value)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(v):
        return None
    key = str(unit or "").strip().lower().replace(" ", "")
    factor = UNIT_TO_KW.get(key)
    if factor is None:
        return None  # Unknown unit: return None rather than silently assuming kW.
    return v * factor


def evaluate_run(
    codes: dict[str, int | None],
    block_statuses: dict[str, int | None],
    stream_coverage: float = 1.0,
    run_return: bool | None = None,
) -> dict[str, Any]:
    """Classify a model run purely from status codes and block/stream coverage.

    Rules verified against real Aspen outputs:
      - empty/unrun: all block statuses None and CVSTAT None (or stream_coverage < 0.5 with CVSTAT None).
      - run_return False: Run2() explicitly returned False (failed to start/solve) -> error.
        NOTE: run_return None means "Run2() returned None / was not called"; on Aspen Plus 41.x a
        successful Run2() returns None, so None must NOT be treated as failure.
      - hard error: CVSTAT not in (0, None), or any BLKSTAT == 1.
      - warning: CVSTAT == 0 and at least one BLKSTAT == 2 (or non-1 nonzero block status).
        UOSSTAT / PER_ERROR / CSSTAT / PPSTAT do NOT turn this into an error.
      - ok: CVSTAT == 0 and all blocks 0 (or None for blocks without BLKSTAT leaf, when coverage is healthy).
    """
    present_statuses = [v for v in block_statuses.values() if v is not None]
    cvstat = codes.get("CVSTAT")

    if run_return is False:
        return {
            "severity": "error",
            "converged": False,
            "reasons": ["Run2() 返回 False：求解未正常启动或未完成"],
            "error_blocks": [],
            "warning_blocks": [],
        }

    if cvstat is None and not present_statuses:
        return {
            "severity": "empty",
            "converged": False,
            "reasons": ["CVSTAT 与全部模块 BLKSTAT 均为 None：模型未运行或引擎未产出结果（注意不是 0 报错！）"],
            "error_blocks": [],
            "warning_blocks": [],
        }

    hard_reasons = []
    error_blocks = sorted(name for name, st in block_statuses.items() if st == 1)
    if cvstat not in (0, None):
        hard_reasons.append(f"CVSTAT={cvstat}（全局收敛块报错）")
    if error_blocks:
        hard_reasons.append(f"{len(error_blocks)} 个模块 BLKSTAT=1（硬错误）：{', '.join(error_blocks[:10])}")

    if hard_reasons:
        return {
            "severity": "error",
            "converged": False,
            "reasons": hard_reasons,
            "error_blocks": error_blocks,
            "warning_blocks": sorted(name for name, st in block_statuses.items() if st not in (0, 1, None)),
        }

    if cvstat is None:
        return {
            "severity": "empty",
            "converged": False,
            "reasons": [f"CVSTAT 为 None 且流股数值可读率仅 {stream_coverage:.0%}，不能视为正常收敛"],
            "error_blocks": [],
            "warning_blocks": [],
        }

    warning_blocks = sorted(name for name, st in block_statuses.items() if st is not None and st != 0)
    if warning_blocks:
        return {
            "severity": "warning",
            "converged": True,
            "reasons": [f"全局 CVSTAT=0 无硬错误，{len(warning_blocks)} 个模块有软告警（如相稳定性提示）：{', '.join(warning_blocks[:10])}"],
            "error_blocks": [],
            "warning_blocks": warning_blocks,
        }

    return {
        "severity": "ok",
        "converged": True,
        "reasons": ["CVSTAT=0 且全部模块 BLKSTAT=0"],
        "error_blocks": [],
        "warning_blocks": [],
    }


def self_test() -> None:
    # 1. IT calorie conversion: 1 cal/sec = 0.0041868 kW (not 0.004184), gcal/hr = 1163 kW.
    assert abs(duty_to_kw(1.0, "cal/sec") - 0.0041868) < 1e-12
    assert abs(duty_to_kw(1.0, "gcal/hr") - 1163.0) < 1e-9
    assert duty_to_kw(100.0, "kW") == 100.0
    assert duty_to_kw(100.0, "unknown-unit") is None, "unknown unit must never silently pass through"

    # 2. All converged clean, even with UOSSTAT=1 / PER_ERROR=1 (observed real Aspen sample).
    r = evaluate_run({"CVSTAT": 0, "UOSSTAT": 1, "PER_ERROR": 1, "CSSTAT": 2, "PPSTAT": 2}, {"A": 0, "B": 0})
    assert r["converged"] and r["severity"] == "ok", r

    # 3. Phase stability warnings on 3 columns, CVSTAT=0 -> warning, usable.
    r = evaluate_run({"CVSTAT": 0}, {"T1": 2, "T2": 2, "T3": 2, "P1": 0})
    assert r["converged"] and r["severity"] == "warning" and r["warning_blocks"] == ["T1", "T2", "T3"], r

    # 4. One tower BLKSTAT=1 despite tiny tear error -> hard error.
    r = evaluate_run({"CVSTAT": 0}, {"T1": 1, "T2": 0}, stream_coverage=1.0)
    assert not r["converged"] and r["severity"] == "error" and r["error_blocks"] == ["T1"], r

    # 5. CVSTAT=1 hard error even when block statuses are 0.
    r = evaluate_run({"CVSTAT": 1}, {"A": 0})
    assert not r["converged"] and r["severity"] == "error", r

    # 6. Run2 returned False or all statuses None -> NEVER a false "0 error" pass.
    r = evaluate_run({"CVSTAT": None}, {f"B{i}": None for i in range(77)}, stream_coverage=0.0)
    assert not r["converged"] and r["severity"] == "empty", r
    r = evaluate_run({"CVSTAT": None}, {"A": None}, run_return=False)
    assert not r["converged"] and r["severity"] == "error", r

    print("SELF-TEST PASSED: aspen_check.py (unit conversions + 6 convergence classification cases)")


# ---------------------------------------------------------------------------
# Live COM layer (Windows + Aspen Plus only, imported lazily)
# ---------------------------------------------------------------------------

def _tree_root(doc):
    """The Apwn.Document (IHapp) object has no FindNode(); the data tree root is doc.Tree."""
    try:
        tree = doc.Tree
        if tree is not None:
            return tree
    except Exception:
        pass
    return doc


def _read_scalar(doc, path: str):
    """Read a leaf value from the tree root; skip containers/arrays (their .Value is a dummy 1).

    NOTE: pass the TREE ROOT (doc.Tree), not the Apwn.Document object: IHapp exposes
    `.Tree`, and `FindNode` lives on the tree node (calling doc.FindNode raises
    AttributeError: Apwn.Document.FindNode).
    """
    try:
        node = _tree_root(doc).FindNode(path)
        if node is None:
            return None
        try:
            els = node.Elements
            if els is not None and int(els.Count) > 0:
                return None
        except Exception:
            pass
        return node.Value
    except Exception:
        return None


def _unit_of(doc, path: str) -> str:
    try:
        node = _tree_root(doc).FindNode(path)
        if node is None:
            return ""
        u = node.UnitString
        return str(u() if callable(u) else u or "")
    except Exception:
        return ""


def _child_names(node) -> list[str]:
    out = []
    try:
        els = node.Elements
        count = int(els.Count)
    except Exception:
        return out
    for i in range(count):
        try:
            out.append(str(els.Item(i).Name))
        except Exception:
            continue
    return out


def _open_doc_by_path(doc, path: str) -> None:
    suffix = Path(path).suffix.lower()
    if suffix in (".bkp", ".bkpz"):
        doc.InitFromArchive2(str(path))
    else:
        doc.Open(str(path))


def run_live_check(file_path: str | None, attach_path: str | None, run_model: bool) -> dict[str, Any]:
    try:
        import pythoncom
        import win32com.client as win32
    except ImportError as exc:
        raise SystemExit("Live COM check requires Windows + Microsoft Aspen Plus + pywin32 (pip install pywin32).") from exc

    pythoncom.CoInitialize()
    doc = None
    own_instance = False
    try:
        if attach_path:
            doc = win32.GetObject(str(Path(attach_path).resolve()))
            own_instance = False
        else:
            doc = win32.DispatchEx("Apwn.Document")
            own_instance = True
            try:
                doc.SuppressDialogs = True  # OK before InitFromArchive2; Visible is NOT (raises 2002 before open)
            except Exception:
                pass
            _open_doc_by_path(doc, str(Path(file_path).resolve()))

        run_return = None
        if run_model:
            if not own_instance:
                raise SystemExit("--attach is read-only and refuses --run. Open/run in Aspen yourself, or use --file with an owned instance.")
            doc.Reinit()
            ret = doc.Run2()
            # Observed live (Aspen Plus 41.0 OLE service): a SUCCESSFUL Run2() returns None
            # (no return value), not True. Never write `if not doc.Run2(): fail` — that turns a
            # successful solve into a false failure. Only an explicit False counts as a failure;
            # None means "no return value" and is judged by CVSTAT / block statuses / coverage.
            run_return = None if ret is None else bool(ret)

        codes = {}
        for code in RUN_STATUS_CODES:
            v = _read_scalar(doc, rf"\Data\Results Summary\Run-Status\Output\{code}")
            try:
                codes[code] = int(v) if v is not None else None
            except (TypeError, ValueError):
                codes[code] = None

        blocks_root = _tree_root(doc).FindNode(r"\Data\Blocks")
        block_names = _child_names(blocks_root)
        block_statuses = {}
        block_messages = {}
        for name in block_names:
            st = _read_scalar(doc, rf"\Data\Blocks\{name}\Output\BLKSTAT")
            try:
                st_i = int(st) if st is not None else None
            except (TypeError, ValueError):
                st_i = None
            block_statuses[name] = st_i
            if st_i not in (0, None):
                msg = _read_scalar(doc, rf"\Data\Blocks\{name}\Output\BLKMSG")
                block_messages[name] = str(msg) if msg is not None else ""

        streams_root = _tree_root(doc).FindNode(r"\Data\Streams")
        stream_names = _child_names(streams_root)
        total_cells = len(stream_names) * len(STREAM_CHECK_LEAVES)
        filled_cells = 0
        for s in stream_names:
            for leaf in STREAM_CHECK_LEAVES:
                if _read_scalar(doc, rf"\Data\Streams\{s}\Output\{leaf}") is not None:
                    filled_cells += 1
        coverage = (filled_cells / total_cells) if total_cells else 1.0

        verdict = evaluate_run(codes, block_statuses, stream_coverage=coverage, run_return=run_return)
        return {
            **verdict,
            "run2_return": run_return,
            "codes": codes,
            "stream_value_coverage": round(coverage, 4),
            "block_count": len(block_statuses),
            "block_messages": block_messages,
            "model_path": file_path or attach_path,
        }
    finally:
        if own_instance and doc is not None:
            try:
                doc.SuppressDialogs = True
            except Exception:
                pass
            try:
                doc.Saved = True  # Prevent invisible "Save changes?" modal from hanging Quit()
            except Exception:
                pass
            try:
                doc.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def main() -> int:
    parser = argparse.ArgumentParser(description="Read-only Aspen Plus convergence checker (avoids None/empty false-green traps).")
    parser.add_argument("--file", help="Model path (.bkp/.bkpz via InitFromArchive2; .apw/.apwz via Open) opened in a fresh instance")
    parser.add_argument("--attach", help="Attach to an already-open Aspen model by full file path (read-only, never Quit)")
    parser.add_argument("--run", action="store_true", help="Reinit and Run2 once before checking (only valid with --file)")
    parser.add_argument("--json", help="Write full JSON report to this path")
    parser.add_argument("--self-test", action="store_true", help="Run pure-Python self-tests (no Aspen needed)")
    args = parser.parse_args()

    if args.self_test:
        self_test()
        return 0
    if bool(args.file) == bool(args.attach):
        parser.error("specify exactly one of --file or --attach (or use --self-test)")
    if args.run and not args.file:
        parser.error("--run requires --file with an owned instance (refuses to run a user's attached model)")

    report = run_live_check(args.file, args.attach, args.run)
    if args.json:
        Path(args.json).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[{report['severity'].upper()}] converged={report['converged']} CVSTAT={report['codes'].get('CVSTAT')} stream_coverage={report['stream_value_coverage']:.1%}")
    for reason in report["reasons"]:
        print(f"  - {reason}")
    for name, msg in list(report["block_messages"].items())[:20]:
        print(f"    {name}: {msg}")
    if args.json:
        print(f"JSON report saved to {args.json}")

    if report["converged"]:
        return 0
    return 2


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)
