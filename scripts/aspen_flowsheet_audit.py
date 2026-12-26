#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Aspen Plus run-status & data-read integrity checker (no selection/design calculations).

For developers building software that reads Aspen Plus snapshots (COM or parsed `.bkp`):
checks whether a snapshot is safe to pass downstream, focusing on:
  * run/result validity (delegates convergence & false-green / empty-model guard to aspen_check)
  * stream scalar completeness, numeric typing (rejects booleans/non-finite numbers),
    positive pressure and 0..1 vap_frac sanity on MATERIAL streams
  * stream_type handling: HEAT/WORK energy streams are not judged by material scalars
  * topology integrity: dangling stream references, unknown block references,
    invalid direction, duplicate edges, and missing hot/cold `side` on HeatX connections

Pure-Python core (`run_audit`) works on a plain dict snapshot, so `--self-test` runs on
any platform (Linux CI included). The live layer imports `pywin32` lazily and builds:

  data = {
    "codes": {"CVSTAT": 0, ...},
    "run2_return": True | False | None,
    "blocks":  {"B1": {"block_type": "HeatX", "status": 0, "message": ""}, ...},
    "streams": {"S1": {"stream_type": "MATERIAL", "temp_c": 25.0, "pres_bar": 2.0,
                       "mass_flow_kgh": 1000.0, "mole_flow_kmolh": ..., "vap_frac": 0.0,
                       "volume_flow_m3h": ..., "pv_bar": ...,
                       "source": "...", "destination": "..."}, ...},
    "connections": [{"block": "B1", "stream": "S1", "direction": "in", "side": "hot"}, ...],
  }

Usage:
  python scripts/aspen_flowsheet_audit.py --self-test
  python scripts/aspen_flowsheet_audit.py --file plant.bkp --run --dump data.json --out report.json
  python scripts/aspen_flowsheet_audit.py --attach plant.apw            (read-only, never Quit)
  python scripts/aspen_flowsheet_audit.py --json data.json              (offline re-check)

Exit codes: 0 = no error-level findings, 2 = at least one error finding, 1 = script error.
"""

from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path
from typing import Any

try:
    from aspen_check import evaluate_run
except ImportError:  # executed from another working directory
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    from aspen_check import evaluate_run

RUN_STATUS_CODES = ("RSTAT", "CVSTAT", "CSSTAT", "UOSSTAT", "PPSTAT", "SENSSTAT", "ITSTAT", "PER_ERROR")

PRESSURE_TO_BAR = {
    "bar": 1.0,
    "kpa": 0.01,
    "mpa": 10.0,
    "pa": 1e-5,
    "n/sqm": 1e-5,
    "atm": 1.01325,
    "psi": 0.0689476,
    "psia": 0.0689476,
    "psig": 0.0689476,
    "mmhg": 0.00133322,
    "torr": 0.00133322,
    "kg/cm2": 0.980665,
}
MASSFLOW_TO_KGH = {
    "kg/hr": 1.0,
    "kg/h": 1.0,
    "kg/sec": 3600.0,
    "kg/s": 3600.0,
    "g/hr": 0.001,
    "g/sec": 3.6,
    "g/s": 3.6,
    "ton/hr": 907.18474,  # US short ton in Aspen ENG units (NOT metric tonne)
    "tonne/hr": 1000.0,
    "t/hr": 1000.0,
    "lb/hr": 0.45359237,
    "lb/sec": 1632.931332,
}
MOLEFLOW_TO_KMOLH = {
    "kmol/hr": 1.0,
    "kmol/h": 1.0,
    "kmol/sec": 3600.0,
    "kmol/s": 3600.0,
    "mol/hr": 0.001,
    "mol/sec": 3.6,
    "mol/s": 3.6,
    "lbmol/hr": 0.45359237,
}
VOLFLOW_TO_M3H = {
    "m3/hr": 1.0,
    "m3/h": 1.0,
    "cum/hr": 1.0,
    "cum/h": 1.0,
    "l/min": 0.06,
    "l/hr": 0.001,
    "l/sec": 3.6,
    "m3/sec": 3600.0,
    "cuft/hr": 0.0283168466,
}


def _unit_key(unit: Any) -> str:
    return str(unit or "").strip().lower().replace(" ", "")


def _is_num(value: Any) -> bool:
    """True only for real finite numbers (Python bool is an int subclass, must exclude)."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return False
    try:
        return math.isfinite(float(value))
    except (TypeError, ValueError):
        return False


def _convert(value: Any, unit: Any, table: dict[str, float]) -> float | None:
    if not _is_num(value):
        return None
    factor = table.get(_unit_key(unit))
    return None if factor is None else float(value) * factor


def temp_to_c(value: Any, unit: Any) -> float | None:
    if not _is_num(value):
        return None
    k = _unit_key(unit)
    if k in ("c", "degc", "℃"):
        return float(value)
    if k in ("k", "degk", "kelvin"):
        return float(value) - 273.15
    if k in ("f", "degf", "°f"):
        return (float(value) - 32.0) * 5.0 / 9.0
    return None


def pressure_to_bar(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, PRESSURE_TO_BAR)


def massflow_to_kgh(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, MASSFLOW_TO_KGH)


def moleflow_to_kmolh(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, MOLEFLOW_TO_KMOLH)


def volflow_to_m3h(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, VOLFLOW_TO_M3H)


def _stream_is_material(stream: dict[str, Any] | None) -> bool:
    if not isinstance(stream, dict):
        return False
    stype = str(stream.get("stream_type") or "MATERIAL").strip().upper()
    return stype not in ("HEAT", "WORK")


# ---------------------------------------------------------------------------
# Pure-Python integrity core
# ---------------------------------------------------------------------------


def run_audit(data: dict[str, Any]) -> dict[str, Any]:
    """Check run state, field completeness/type sanity, and topology link integrity."""
    blocks = data.get("blocks") or {}
    streams = data.get("streams") or {}
    raw_conns = data.get("connections") or []
    codes = data.get("codes") or {}
    run2_return = data.get("run2_return")

    findings: list[dict[str, Any]] = []

    def add(code: str, severity: str, target: str, message: str) -> None:
        findings.append({"code": code, "severity": severity, "target": target, "message": message})

    block_statuses: dict[str, int | None] = {}
    for name, blk in blocks.items():
        st = blk.get("status") if isinstance(blk, dict) else None
        try:
            block_statuses[name] = int(st) if st is not None and not isinstance(st, bool) else None
        except (TypeError, ValueError):
            block_statuses[name] = None

    material_names = [n for n, s in streams.items() if _stream_is_material(s)]
    energy_names = [n for n in streams if n not in material_names]
    core_keys = ("temp_c", "pres_bar", "mass_flow_kgh")
    total_cells = len(material_names) * len(core_keys)
    filled = sum(1 for n in material_names for k in core_keys if _is_num(streams[n].get(k)))
    stream_coverage = (filled / total_cells) if total_cells else 1.0

    verdict = evaluate_run(
        codes, block_statuses, stream_coverage=stream_coverage, run_return=run2_return
    )
    conv_sev = verdict["severity"]
    if conv_sev in ("error", "empty"):
        add("convergence", "error", "model", "；".join(verdict["reasons"]))
    elif conv_sev == "warning":
        add("convergence", "warning", "model", "；".join(verdict["reasons"]))

    if len(material_names) == 0:
        add(
            "no_material_streams",
            "warning",
            "model",
            "快照中没有物料流股（streams 为空或全是 HEAT/WORK 能流股）。",
        )

    # Per-field checks only when model is NOT empty (avoid hundreds of spam rows on never-run models)
    if conv_sev != "empty":
        for name in material_names:
            s = streams[name]
            bad_type_keys = [
                k
                for k in ("temp_c", "pres_bar", "mass_flow_kgh", "mole_flow_kmolh", "vap_frac")
                if s.get(k) is not None and not _is_num(s.get(k))
            ]
            if bad_type_keys:
                add(
                    "non_numeric_stream_field",
                    "warning",
                    name,
                    f"流股字段 {', '.join(bad_type_keys)} 不是有限数值（可能是字符串、布尔 True/False 或未解析的 '*' 溢出标记）。",
                )
            missing = [k for k in core_keys if s.get(k) is None]
            if missing and conv_sev != "error":
                add(
                    "material_scalar_missing",
                    "warning",
                    name,
                    f"物料流股缺少核心标量 {', '.join(missing)}（读取路径/单位换算失败或向量字段缺失；不可静默补 0）。",
                )
            p = s.get("pres_bar")
            if _is_num(p) and float(p) <= 0:
                add(
                    "pressure_nonpositive",
                    "warning",
                    name,
                    "物料流股压力换算后 <= 0 bar：检查是否误读了压降 DP 而非绝压 PRES，或单位换算出错。",
                )
            vf = s.get("vap_frac")
            if _is_num(vf) and not (-1e-6 <= float(vf) <= 1.0 + 1e-6):
                add(
                    "vap_frac_out_of_range",
                    "warning",
                    name,
                    "汽化率 vap_frac 超出 [0, 1] 范围：检查是否把百分数 0~100 或开关位当汽化率读取。",
                )

        for bname, blk in blocks.items():
            st = blk.get("status") if isinstance(blk, dict) else None
            if st is None or isinstance(st, bool) or not isinstance(st, int) or st not in (0, 1, 2):
                add(
                    "block_status_unreadable",
                    "warning",
                    str(bname),
                    f"模块状态 BLKSTAT 不是 0/1/2 整数（读到 {st!r}）：检查是否把容器目录当标量读了。",
                )

    # Topology integrity
    seen_edges: set[tuple[str, str, str]] = set()
    dup_count = 0
    conn_by_block: dict[str, list[dict[str, Any]]] = {}

    for c in raw_conns:
        if not isinstance(c, dict):
            add(
                "connection_not_dict",
                "warning",
                "connections",
                f"连接项不是对象而是 {type(c).__name__}（常见于遍历字典时只取到了键名字符串）。",
            )
            continue
        bname = str(c.get("block") or "").strip()
        sname = str(c.get("stream") or "").strip()
        direction = str(c.get("direction") or "").strip().lower()

        if sname not in streams:
            add(
                "dangling_stream_ref",
                "error",
                bname or "<empty>",
                f"连接引用了不存在的流股 {sname!r}（拓扑图遍历会 KeyError；离线解析 BLKIN/BLKOUT 时须过滤端口号/UUID/* 杂质）。",
            )
        if bname not in blocks:
            add(
                "unknown_block_ref",
                "warning",
                bname or "<empty>",
                f"连接指向未出现在 blocks 中的模块名 {bname!r}（可能是能流股虚拟连接点，或拓扑解析混入了非模块 token）。",
            )
        if direction not in ("in", "out"):
            add("invalid_direction", "warning", bname, f"连接 direction={direction!r} 非法，只应为 'in' 或 'out'。")
            continue

        key = (bname, sname, direction)
        if key in seen_edges:
            dup_count += 1
        seen_edges.add(key)
        conn_by_block.setdefault(bname, []).append(c)

    if dup_count:
        add(
            "duplicate_connections",
            "info",
            "connections",
            f"发现 {dup_count} 条重复的 (block, stream, direction) 连接边，下游按边统计会重复计数，建议先去重。",
        )

    for bname, blk in blocks.items():
        btype = str((blk or {}).get("block_type") or "").strip().lower()
        b_conns = conn_by_block.get(bname, [])
        if btype in ("heatx", "mheatx") and any(c.get("direction") == "in" for c in b_conns):
            valid_sides = {
                str(c.get("side") or "").strip().lower()
                for c in b_conns
                if str(c.get("side") or "").strip().lower() in ("hot", "cold")
            }
            if not valid_sides:
                add(
                    "heatx_side_missing",
                    "warning",
                    str(bname),
                    "换热器连接缺少冷/热侧 side（'hot'/'cold'）标签：任何分侧展示或分侧计算都会混在一起。"
                    "COM 读 Output\\COLDIN/COLDOUT/HOTIN/HOTOUT，离线 .bkp 读 HTX_STRM 记录补全。",
                )

    summary = {
        "errors": sum(1 for f in findings if f["severity"] == "error"),
        "warnings": sum(1 for f in findings if f["severity"] == "warning"),
        "infos": sum(1 for f in findings if f["severity"] == "info"),
        "blocks": len(blocks),
        "streams": len(streams),
        "material_streams": len(material_names),
        "energy_streams": len(energy_names),
        "stream_value_coverage": round(stream_coverage, 4),
    }
    return {"summary": summary, "convergence": verdict, "findings": findings}


# ---------------------------------------------------------------------------
# Self-test (pure Python, no Aspen / pywin32 needed)
# ---------------------------------------------------------------------------


def _base_snapshot() -> dict[str, Any]:
    return {
        "codes": {"CVSTAT": 0, "RSTAT": 0, "UOSSTAT": 0, "PPSTAT": 2, "CSSTAT": 2},
        "run2_return": None,
        "blocks": {
            "B_OK": {"block_type": "Heater", "status": 0},
            "B_P": {"block_type": "Pump", "status": 0},
        },
        "streams": {
            "S_IN": {
                "stream_type": "MATERIAL", "temp_c": 20.0, "pres_bar": 2.0, "mass_flow_kgh": 1000.0,
                "vap_frac": 0.0, "source": "", "destination": "B_OK",
            },
            "S_OUT": {
                "stream_type": "MATERIAL", "temp_c": 50.0, "pres_bar": 1.8, "mass_flow_kgh": 1000.0,
                "vap_frac": 0.0, "source": "B_OK", "destination": "B_P",
            },
            "S_Q": {"stream_type": "HEAT", "temp_c": None, "pres_bar": None, "mass_flow_kgh": None, "vap_frac": None},
        },
        "connections": [
            {"block": "B_OK", "stream": "S_IN", "direction": "in"},
            {"block": "B_OK", "stream": "S_OUT", "direction": "out"},
            {"block": "B_P", "stream": "S_OUT", "direction": "in"},
        ],
    }


def self_test() -> None:
    # unit conversions (IT calorie / pressure / flow / temperature)
    assert abs((pressure_to_bar(101.325, "kPa") or 0) - 1.01325) < 1e-9
    assert pressure_to_bar(1.0, "MMscmh") is None  # non-pure unit without basis -> None, never guess
    assert abs((massflow_to_kgh(1.0, "ton/hr") or 0) - 907.18474) < 1e-6
    assert abs((massflow_to_kgh(1.0, "kg/sec") or 0) - 3600.0) < 1e-9
    assert abs((moleflow_to_kmolh(1.0, "mol/sec") or 0) - 3.6) < 1e-9
    t0 = temp_to_c(273.15, "K")
    assert t0 is not None and abs(t0 - 0.0) < 1e-9
    assert temp_to_c(25.0, "unknown-unit") is None
    assert abs((volflow_to_m3h(100.0, "l/min") or 0) - 6.0) < 1e-9
    assert _is_num(1.5) and not _is_num(True) and not _is_num("1.5") and not _is_num(float("nan"))

    # clean snapshot passes without error; HEAT stream excluded from material coverage checks
    r = run_audit(_base_snapshot())
    assert r["summary"]["errors"] == 0, r["findings"]
    assert r["summary"]["stream_value_coverage"] == 1.0
    assert r["summary"]["energy_streams"] == 1
    assert not any(f["code"] == "material_scalar_missing" for f in r["findings"])

    # container flag / wrong value detection
    d = _base_snapshot()
    d["streams"]["S_IN"]["pres_bar"] = 0.0
    d["streams"]["S_OUT"]["vap_frac"] = 35.0
    codes_found = {f["code"] for f in run_audit(d)["findings"]}
    assert "pressure_nonpositive" in codes_found and "vap_frac_out_of_range" in codes_found

    # string/bool numeric values flagged instead of silently accepted
    d = _base_snapshot()
    d["streams"]["S_IN"]["mass_flow_kgh"] = True
    d["streams"]["S_IN"]["temp_c"] = "25.0"
    assert any(f["code"] == "non_numeric_stream_field" for f in run_audit(d)["findings"])

    # missing material scalar on a converged model -> warning, None not coerced to 0
    d = _base_snapshot()
    d["streams"]["S_IN"]["mass_flow_kgh"] = None
    r = run_audit(d)
    assert r["summary"]["stream_value_coverage"] < 1.0
    assert any(f["code"] == "material_scalar_missing" and f["severity"] == "warning" for f in r["findings"])

    # topology traps: dangling stream (UUID/port number pollution) is error; unknown block is warning
    d = _base_snapshot()
    d["connections"].append({"block": "B_OK", "stream": "2", "direction": "in"})
    r = run_audit(d)
    assert r["summary"]["errors"] >= 1 and any(f["code"] == "dangling_stream_ref" for f in r["findings"])

    d = _base_snapshot()
    d["connections"].append({"block": "VIRT_SUB_1", "stream": "S_IN", "direction": "out"})
    assert any(f["code"] == "unknown_block_ref" and f["severity"] == "warning" for f in run_audit(d)["findings"])

    d = _base_snapshot()
    d["connections"][0]["direction"] = "INPUT"
    assert any(f["code"] == "invalid_direction" for f in run_audit(d)["findings"])

    d = _base_snapshot()
    d["connections"] = d["connections"] + [dict(c) for c in d["connections"]]
    assert any(f["code"] == "duplicate_connections" for f in run_audit(d)["findings"])

    # HeatX missing side detection
    d = _base_snapshot()
    d["blocks"]["HX"] = {"block_type": "HeatX", "status": 0}
    d["connections"] += [
        {"block": "HX", "stream": "S_IN", "direction": "in"},
        {"block": "HX", "stream": "S_OUT", "direction": "out"},
    ]
    assert any(f["code"] == "heatx_side_missing" for f in run_audit(d)["findings"])
    for c in d["connections"]:
        if c["block"] == "HX":
            c["side"] = "hot" if c["direction"] == "in" else "cold"
    assert not any(f["code"] == "heatx_side_missing" for f in run_audit(d)["findings"])

    # never-run / empty model does not spam per-stream missing warnings
    empty_snap = {
        "codes": {}, "run2_return": False,
        "blocks": {"B1": {"status": None}}, "streams": {"S1": {"temp_c": None}}, "connections": [],
    }
    r = run_audit(empty_snap)
    assert r["convergence"]["severity"] in ("empty", "error")
    assert r["summary"]["errors"] >= 1
    assert not any(f["code"] == "material_scalar_missing" for f in r["findings"])

    print("SELF-TEST PASSED: aspen_flowsheet_audit.py (unit conversion, convergence guard, field typing/completeness, topology & HeatX side integrity)")


# ---------------------------------------------------------------------------
# Live COM extraction (pywin32 imported lazily)
# ---------------------------------------------------------------------------


def _to_float(v: Any) -> float | None:
    if isinstance(v, bool):
        return None
    try:
        f = float(v)
        return f if math.isfinite(f) else None
    except (TypeError, ValueError):
        return None


def _to_int(v: Any) -> int | None:
    f = _to_float(v)
    return int(f) if f is not None else None


def _tree_root(doc):
    return doc.Tree


def _val_unit(root, path: str) -> tuple[Any, str]:
    try:
        node = root.FindNode(path)
        if node is None:
            return None, ""
        try:
            els = node.Elements
            if els is not None and int(els.Count) > 0:
                return None, ""  # container node: never take .Value (often flag 1)
        except Exception:
            pass
        u = node.UnitString
        return node.Value, str(u() if callable(u) else (u or ""))
    except Exception:
        return None, ""


def _str_val(root, path: str) -> str | None:
    v, _ = _val_unit(root, path)
    if v is None:
        return None
    s = str(v).strip()
    return s or None


def extract_from_aspen(file_path: str | None, attach_path: str | None, run_model: bool) -> dict[str, Any]:
    """Open / attach an Aspen Plus model and extract the integrity snapshot dict (never saves model)."""
    try:
        import pythoncom
        import win32com.client as win32
    except ImportError as exc:  # pragma: no cover - Windows only
        raise SystemExit("Live check requires Windows + Microsoft Aspen Plus + pywin32 (pip install pywin32).") from exc

    from aspen_check import _child_names, _open_doc_by_path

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
                doc.SuppressDialogs = True
            except Exception:
                pass
            _open_doc_by_path(doc, str(Path(file_path).resolve()))

        root = _tree_root(doc)
        run2_return = None
        if run_model:
            if not own_instance:
                raise SystemExit("--attach is read-only and refuses --run.")
            doc.Reinit()
            ret = doc.Run2()
            run2_return = None if ret is None else bool(ret)

        codes: dict[str, int | None] = {}
        for code in RUN_STATUS_CODES:
            codes[code] = _to_int(_val_unit(root, rf"\Data\Results Summary\Run-Status\Output\{code}")[0])

        streams: dict[str, dict[str, Any]] = {}
        for s in _child_names(root.FindNode(r"\Data\Streams")):
            base = rf"\Data\Streams\{s}"
            out = base + r"\Output"
            stype = "MATERIAL"
            try:
                snode = root.FindNode(base)
                if snode is not None and snode.HasAttribute(6):
                    stype = str(snode.AttributeValue(6)).strip().upper() or "MATERIAL"
            except Exception:
                pass

            v, u = _val_unit(root, out + r"\RES_TEMP")
            temp_c = temp_to_c(_to_float(v), u)
            v, u = _val_unit(root, out + r"\RES_PRES")
            pres_bar = pressure_to_bar(_to_float(v), u)
            v, u = _val_unit(root, out + r"\RES_MASSFLOW")
            mass_kgh = massflow_to_kgh(_to_float(v), u)
            v, u = _val_unit(root, out + r"\RES_MOLEFLOW")
            mole_kmolh = moleflow_to_kmolh(_to_float(v), u)
            v, u = _val_unit(root, out + r"\RES_VFRAC")
            vfrac = _to_float(v)
            if vfrac is not None and "%" in u:
                vfrac = vfrac / 100.0
            v, u = _val_unit(root, out + r"\RES_VOLFLOW")
            vol_m3h = volflow_to_m3h(_to_float(v), u)

            pv_bar = None
            if stype == "MATERIAL":
                for leaf in ("TOTAL", "LIQUID"):
                    v, u = _val_unit(root, base + rf"\STRM_UPP\PBUB\MIXED\{leaf}")
                    if v is not None:
                        pv_bar = pressure_to_bar(_to_float(v), u)
                        if pv_bar is not None:
                            break

            streams[s] = {
                "stream_type": stype,
                "temp_c": temp_c,
                "pres_bar": pres_bar,
                "mass_flow_kgh": mass_kgh,
                "mole_flow_kmolh": mole_kmolh,
                "vap_frac": vfrac,
                "volume_flow_m3h": vol_m3h,
                "pv_bar": pv_bar,
                "source": _str_val(root, out + r"\SOURCE"),
                "destination": _str_val(root, out + r"\DESTINATION"),
            }

        blocks: dict[str, dict[str, Any]] = {}
        for b in _child_names(root.FindNode(r"\Data\Blocks")):
            base = rf"\Data\Blocks\{b}"
            out = base + r"\Output"
            node = root.FindNode(base)
            btype = ""
            try:
                if node is not None and node.HasAttribute(6):
                    btype = str(node.AttributeValue(6)).strip()
            except Exception:
                btype = ""
            entry: dict[str, Any] = {
                "block_type": btype,
                "status": _to_int(_val_unit(root, out + r"\BLKSTAT")[0]),
            }
            if entry["status"] not in (0, None):
                entry["message"] = _str_val(root, out + r"\BLKMSG") or ""
            if btype.lower() == "heatx":
                for k, leaf in (
                    ("hot_in", "HOTIN"), ("hot_out", "HOTOUT"),
                    ("cold_in", "COLDIN"), ("cold_out", "COLDOUT"),
                ):
                    entry[k] = _str_val(root, out + rf"\{leaf}")
            blocks[b] = entry

        conns: list[dict[str, Any]] = []
        index: dict[tuple[str, str, str], dict[str, Any]] = {}

        def add_conn(block: str, sid: str, direction: str, side: str | None = None) -> None:
            if not sid:
                return
            key = (block, sid, direction)
            if key in index:
                if side and not index[key].get("side"):
                    index[key]["side"] = side
                return
            c: dict[str, Any] = {"block": block, "stream": sid, "direction": direction}
            if side:
                c["side"] = side
            index[key] = c
            conns.append(c)

        for s, st in streams.items():
            if st.get("source"):
                add_conn(st["source"], s, "out")
            if st.get("destination"):
                add_conn(st["destination"], s, "in")

        for b, blk in blocks.items():
            if str(blk.get("block_type") or "").lower() != "heatx":
                continue
            for key, direction, side in (
                ("hot_in", "in", "hot"), ("hot_out", "out", "hot"),
                ("cold_in", "in", "cold"), ("cold_out", "out", "cold"),
            ):
                if blk.get(key):
                    add_conn(b, blk[key], direction, side)

        return {
            "model_path": file_path or attach_path,
            "codes": codes,
            "run2_return": run2_return,
            "blocks": blocks,
            "streams": streams,
            "connections": conns,
        }
    finally:
        if own_instance and doc is not None:
            for action in ("suppress", "saved", "quit"):
                try:
                    if action == "suppress":
                        doc.SuppressDialogs = True
                    elif action == "saved":
                        doc.Saved = True
                    else:
                        doc.Quit()
                except Exception:
                    pass
        pythoncom.CoUninitialize()


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Aspen Plus run & data-read integrity check: convergence guard, scalar completeness/typing, topology & HeatX side links (no selection calculations)."
    )
    parser.add_argument("--file", help="Model path (.bkp/.bkpz via InitFromArchive2; .apw/.apwz via Open) in a fresh instance")
    parser.add_argument("--attach", help="Attach to an already-open Aspen model by full path (read-only, never Quit, refuses --run)")
    parser.add_argument("--run", action="store_true", help="Reinit and Run2 once before extraction (only with --file)")
    parser.add_argument("--json", "--input-json", dest="json_in", help="Offline re-check: read data JSON previously saved with --dump")
    parser.add_argument("--dump", help="With --file/--attach: save the extracted snapshot JSON to this path")
    parser.add_argument("--out", help="Write the integrity report JSON to this path")
    parser.add_argument("--self-test", action="store_true", help="Run pure-Python self-tests (no Aspen needed)")
    args = parser.parse_args()

    if args.self_test:
        self_test()
        return 0

    if bool(args.file) == bool(args.attach) == bool(args.json_in):
        parser.error("specify exactly one of --file, --attach or --json (or use --self-test)")
    if args.run and not args.file:
        parser.error("--run requires --file with an owned instance")

    if args.json_in:
        data = json.loads(Path(args.json_in).read_text(encoding="utf-8"))
    else:
        data = extract_from_aspen(args.file, args.attach, args.run)
        if args.dump:
            Path(args.dump).write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    report = run_audit(data)
    report["model_path"] = data.get("model_path")

    if args.out:
        Path(args.out).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    s = report["summary"]
    print(
        f"SUMMARY: errors={s['errors']} warnings={s['warnings']} infos={s['infos']} "
        f"blocks={s['blocks']} material_streams={s['material_streams']} energy_streams={s['energy_streams']} "
        f"coverage={s['stream_value_coverage']:.1%}"
    )
    for f in report["findings"]:
        print(f"[{f['severity'].upper():7s}] {f['code']} @ {f['target']}: {f['message']}")
    if args.out:
        print(f"Integrity report saved to {args.out}")

    return 2 if s["errors"] > 0 else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)
