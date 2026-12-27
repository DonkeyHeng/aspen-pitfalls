#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Read-only Aspen Plus data-tree / stream-property node probe with a pure-Python testable core.

Why this script exists:
  - When a reader gets None, a suspicious value of 1 (container flag), or a mismatched unit,
    developers need to see WHERE a field actually lives in the COM data tree, at what depth,
    and with which `UnitString` — without running or modifying the model.
  - Never auto-runs Reinit/Run2. `--attach` never calls Quit() on a user's open instance.

Usage:
  python scripts/aspen_node_probe.py --self-test
  python scripts/aspen_node_probe.py --attach --stream S1 --stream S2
  python scripts/aspen_node_probe.py --attach --model plant --block P101
  python scripts/aspen_node_probe.py --attach --inspect "\\Data\\Utilities" --depth 1
  python scripts/aspen_node_probe.py --attach --under "\\Data\\Streams\\S1\\Output" --find MUMX
  python scripts/aspen_node_probe.py --file "D:\\models\\plant.bkp" --stream S1 --json probe.json --no-values

Exit codes: 0 = probe ran, 1 = script/connection error, 2 = argument usage error (argparse).
`pywin32` is imported lazily inside live functions so --self-test and --help run on Linux CI.
"""

from __future__ import annotations

import argparse
from collections.abc import Callable
from dataclasses import dataclass
import json
from pathlib import Path, PureWindowsPath
import sys
from typing import Any

MODEL_SUFFIXES = (".apw", ".bkp", ".apwz", ".bkpz", ".apt")
DESCEND_NAMES = ("total", "mixed", "liquid", "liq", "vapor", "vap", "gas")
MAX_DESCEND_DEPTH = 5

STREAM_SCALARS = (
    ("temperature_c", "RES_TEMP"),
    ("pressure_bar", "RES_PRES"),
    ("mass_flow_kgh", "RES_MASSFLOW"),
    ("mole_flow_kmolh", "RES_MOLEFLOW"),
    ("vap_frac", "RES_VFRAC"),
    ("vol_flow_m3h", "RES_VOLFLOW"),
)
ENTHALPY_CONTAINERS = ("HMX_MASS", "HMX", "HMX_FLOW")

# Candidate paths relative to \Data\Streams\<S>\Output (verified on V15 with V11/V12.1 branches).
PROP_CANDIDATES: dict[str, tuple[str, ...]] = {
    "PBUB": (
        r"STRM_UPP\PBUB\MIXED\TOTAL",
        r"PBUB\MIXED\TOTAL",
        r"STRM_UPP\PBUB\MIXED\LIQUID",
        r"PBUB\MIXED\LIQUID",
        r"STRM_UPP\PBUB",
        r"PBUB",
    ),
    "MUMX": (
        r"STRM_UPP\MUMX\MIXED\TOTAL",
        r"STRM_UPP\MUMX\MIXED\VAPOR",
        r"STRM_UPP\MUMX\MIXED\LIQUID",
        r"STRM_UPP\MUMX\MIXED",
        r"STRM_UPP\MUMX",
        r"STRM_UPP\VISC\MIXED",
        r"STRM_UPP\VISC\MIXED\TOTAL",
    ),
    "CPMX": (
        r"STRM_UPP\CPMX\MIXED\VAPOR",
        r"STRM_UPP\CPMX\MIXED\LIQUID",
        r"STRM_UPP\CPMX\MIXED\TOTAL",
        r"STRM_UPP\CPMX\MIXED",
        r"STRM_UPP\CPMX",
        r"STRM_UPP\CPMASS\MIXED\TOTAL",
    ),
    "KMX": (
        r"STRM_UPP\KMX\MIXED\VAPOR",
        r"STRM_UPP\KMX\MIXED\LIQUID",
        r"STRM_UPP\KMX\MIXED\TOTAL",
        r"STRM_UPP\KMX\MIXED",
        r"STRM_UPP\KMX",
        r"STRM_UPP\KTH\MIXED\TOTAL",
    ),
}

BLOCK_OUTPUT_SCALARS = (
    "QCALC", "QNET", "HX_DUTY", "BRAKE_POWER", "ELEC_POWER",
    "HX_AREAC", "HX_AREAC2", "HX_AREAP", "HX_UA", "HX_DTLM", "HX_FMTD", "HX_UAVD",
    "HEAD_CAL", "VFLOW", "IN_PRES", "CEFF", "RHO_LIQ", "MW_LIQ",
    "COND_DUTY", "REB_DUTY", "BLKSTAT", "BLKMSG",
)
BLOCK_INPUT_SCALARS = ("UTILITY_ID", "NSTAGE")


@dataclass
class TreeAccess:
    """Abstract read-only access to a data tree (injected so pure-Python tests need no COM)."""

    find: Callable[[str], Any]
    children: Callable[[Any], list[str]]
    value: Callable[[Any], Any]
    unit: Callable[[Any], str]
    attr: Callable[[Any, int], Any] | None = None


def _relative_depth(base: str, full: str) -> int:
    b = base.rstrip("\\").lower()
    f = full.lower()
    if f.startswith(b + "\\"):
        return f[len(b) + 1 :].count("\\") + 1
    return full.count("\\")


def lower_leaf(acc: TreeAccess, path: str, depth: int = MAX_DESCEND_DEPTH) -> dict[str, Any] | None:
    """Descend by whitelist names until a non-None leaf is read.

    - Never returns a container's flag value (e.g. .Value == 1 with children).
    - Tries EVERY whitelisted branch (e.g. empty LIQUID branch on a vapor stream falls back to VAPOR).
    - Stops at children outside DESCEND_NAMES (e.g. component names under PL\\MIXED\\LIQUID).
    """
    if depth <= 0:
        return None
    node = acc.find(path)
    if node is None:
        return None
    kids = acc.children(node)
    if not kids:
        val = acc.value(node)
        if val is None:
            return None
        return {"path": path, "value": val, "unit": acc.unit(node), "leaf_depth": path.count("\\")}
    lowered = {str(k).lower(): k for k in kids}
    for want in DESCEND_NAMES:
        real = lowered.get(want)
        if real is not None:
            hit = lower_leaf(acc, rf"{path}\{real}", depth - 1)
            if hit is not None:
                return hit
    return None


def probe_stream(acc: TreeAccess, stream_id: str) -> dict[str, Any]:
    """Probe one stream's Output scalars, enthalpies and STRM_UPP property locations."""
    base = rf"\Data\Streams\{stream_id}\Output"
    out: dict[str, Any] = {"stream": stream_id, "stream_type": None, "scalars": {}, "enthalpy": {}, "properties": {}, "missing_properties": []}

    snode = acc.find(rf"\Data\Streams\{stream_id}")
    if snode is None:
        out["error"] = f"Stream node not found: \\Data\\Streams\\{stream_id}"
        return out
    if acc.attr is not None:
        try:
            out["stream_type"] = str(acc.attr(snode, 6) or "").upper()
        except Exception:
            out["stream_type"] = ""

    for key, field in STREAM_SCALARS:
        node = acc.find(rf"{base}\{field}")
        if node is None:
            out["scalars"][field] = None
            continue
        kids = acc.children(node)
        out["scalars"][field] = {
            "is_container": bool(kids),
            "unit": acc.unit(node),
            "value": None if kids else acc.value(node),
            "path": rf"{base}\{field}",
        }

    for hf in ENTHALPY_CONTAINERS:
        hit = lower_leaf(acc, rf"{base}\{hf}", depth=3)
        # Enthalpy whitelisting only allows MIXED / TOTAL containers, not LIQUID/VAPOR-only splits.
        if hit is not None and ("MIXED" in hit["path"] or hit["path"].endswith(hf)):
            out["enthalpy"][hf] = hit
        else:
            out["enthalpy"][hf] = None

    for prop, candidates in PROP_CANDIDATES.items():
        found = None
        for rel in candidates:
            candidate_path = rf"{base}\{rel}"
            hit = lower_leaf(acc, candidate_path)
            if hit is not None:
                found = {
                    "hit_candidate": candidate_path,
                    "leaf_path": hit["path"],
                    "relative_to_output": hit["path"][len(base) + 1 :] if hit["path"].lower().startswith(base.lower() + "\\") else hit["path"],
                    "layers_under_output": _relative_depth(base, hit["path"]),
                    "unit": hit["unit"],
                    "value": hit["value"],
                }
                break
        if found is None:
            out["missing_properties"].append(prop)
        out["properties"][prop] = found

    if out["missing_properties"]:
        out["hint"] = (
            "Missing properties are not output by the model's active Property Set (or model never ran). "
            "Check Report Options -> Stream -> Property Sets (STRM_UPP), explicit Vapor + Liquid qualifiers, and run once."
        )
    return out


def probe_block(acc: TreeAccess, block_id: str) -> dict[str, Any]:
    """Probe one block's scalar Output/Input fields and block type."""
    bnode = acc.find(rf"\Data\Blocks\{block_id}")
    if bnode is None:
        return {"block": block_id, "error": f"Block node not found: \\Data\\Blocks\\{block_id}"}
    btype = ""
    if acc.attr is not None:
        try:
            btype = str(acc.attr(bnode, 6) or "")
        except Exception:
            btype = ""
    out: dict[str, Any] = {"block": block_id, "block_type": btype, "output": {}, "input": {}}
    for field in BLOCK_OUTPUT_SCALARS:
        path = rf"\Data\Blocks\{block_id}\Output\{field}"
        node = acc.find(path)
        if node is None:
            continue
        kids = acc.children(node)
        out["output"][field] = {
            "path": path,
            "is_container": bool(kids),
            "unit": acc.unit(node),
            "value": None if kids else acc.value(node),
        }
    for field in BLOCK_INPUT_SCALARS:
        path = rf"\Data\Blocks\{block_id}\Input\{field}"
        node = acc.find(path)
        if node is None:
            continue
        kids = acc.children(node)
        out["input"][field] = {
            "path": path,
            "is_container": bool(kids),
            "unit": acc.unit(node),
            "value": None if kids else acc.value(node),
        }
    return out


def inspect_tree(acc: TreeAccess, path: str, max_depth: int = 1, max_nodes: int = 200) -> dict[str, Any]:
    """List children of a node (1..3 levels hard-capped) under a strict node visit budget."""
    budget = {"visited": 0, "max": max(1, min(int(max_nodes), 2000)), "truncated": False}
    safe_depth = max(0, min(int(max_depth), 3))

    def walk(p: str, d: int) -> dict[str, Any]:
        node = acc.find(p)
        if node is None:
            return {"path": p, "exists": False}
        budget["visited"] += 1
        kids = acc.children(node)
        is_container = bool(kids)
        val = None if is_container else acc.value(node)
        entry: dict[str, Any] = {
            "path": p,
            "name": p.rsplit("\\", 1)[-1],
            "is_container": is_container,
            "child_count": len(kids),
            "unit": acc.unit(node),
            "value": val,
        }
        if is_container and isinstance(val, (int, float)) and float(val) == 1.0:
            # Value read via raw node (rarely reached here because val=None for containers), kept for clarity.
            entry["warning"] = "Container node returns flag 1"
        if is_container and d < safe_depth:
            children_out = []
            for k in kids:
                if budget["visited"] >= budget["max"]:
                    budget["truncated"] = True
                    break
                child_entry = walk(rf"{p}\{k}", d + 1)
                children_out.append(child_entry)
            entry["children"] = children_out
        elif is_container and d == safe_depth:
            entry["child_preview"] = kids[:20]
        return entry

    root_result = walk(path, 0)
    return {"root": root_result, "visited_nodes": budget["visited"], "truncated": budget["truncated"]}


def find_by_keyword(acc: TreeAccess, root_path: str, keyword: str, max_visits: int = 300, max_hits: int = 50) -> dict[str, Any]:
    """Search node names under root_path containing keyword (case-insensitive), bounded by budgets."""
    kw = str(keyword or "").strip().lower()
    state = {"visits": 0, "truncated": False}
    hits: list[dict[str, Any]] = []

    def dfs(p: str) -> None:
        if state["truncated"]:
            return
        if state["visits"] >= max(1, max_visits) or len(hits) >= max(1, max_hits):
            state["truncated"] = True
            return
        node = acc.find(p)
        if node is None:
            return
        state["visits"] += 1
        kids = acc.children(node)
        if kw and kw in p.rsplit("\\", 1)[-1].lower():
            val = None if kids else acc.value(node)
            hit = {
                "path": p,
                "is_container": bool(kids),
                "unit": acc.unit(node),
                "value": val,
            }
            if isinstance(val, (int, float)) and val == 1 and not kids:
                hit["note"] = "Scalar value is 1 (check UnitString / leaf level)"
            hits.append(hit)
        for k in kids:
            if state["truncated"]:
                break
            dfs(rf"{p}\{k}")

    dfs(root_path.rstrip("\\"))
    return {
        "under": root_path,
        "keyword": keyword,
        "hits": hits,
        "visits": state["visits"],
        "truncated": state["truncated"],
        "note": "Hit value of 1 without children may be a flag; verify against known physics or unit string.",
    }


def strip_values(payload: Any) -> Any:
    """Recursively replace all 'value' entries (for --no-values safe sharing)."""
    if isinstance(payload, dict):
        return {k: ("<omitted>" if k == "value" else strip_values(v)) for k, v in payload.items()}
    if isinstance(payload, list):
        return [strip_values(v) for v in payload]
    return payload


def sanitize_model_label(path: str | None) -> str | None:
    """Keep only the file/moniker basename so personal directories never leak into JSON reports."""
    if not path:
        return None
    clean = str(path).split("!")[0].strip().rstrip("\\")
    base = PureWindowsPath(clean).name
    return base or "<model>"


def run_probes(
    acc: TreeAccess,
    *,
    model_label: str | None,
    streams: list[str],
    blocks: list[str],
    inspects: list[str],
    find_query: tuple[str, str] | None,
    inspect_depth: int,
    no_values: bool,
) -> dict[str, Any]:
    report: dict[str, Any] = {
        "mode": "read-only (never calls Reinit/Run2/Run/Quit on user instances)",
        "model": sanitize_model_label(model_label),
        "streams": [probe_stream(acc, s) for s in streams],
        "blocks": [probe_block(acc, b) for b in blocks],
        "inspections": [inspect_tree(acc, p, max_depth=inspect_depth) for p in inspects],
        "find": find_by_keyword(acc, find_query[1], find_query[0]) if find_query else None,
    }
    if no_values:
        report = strip_values(report)
    return report


# ---------------------------------------------------------------------------
# Pure-Python self-test (no Aspen or pywin32 required)
# ---------------------------------------------------------------------------

def self_test() -> None:
    # Build a dict-backed fake tree covering V15 TOTAL layout, V11 LIQUID layout, vapor-only CPMX/MUMX.
    dirs: dict[str, list[str]] = {}
    leaves: dict[str, tuple[Any, str]] = {}

    def add_dir(p: str) -> None:
        parts = [x for x in p.split("\\") if x]
        cur = ""
        for part in parts:
            nxt = cur + "\\" + part
            if nxt not in dirs:
                dirs[nxt] = []
                if cur:
                    dirs[cur].append(part)
            cur = nxt

    def add_leaf(p: str, val: Any, unit: str = "") -> None:
        parent, name = p.rsplit("\\", 1)
        add_dir(parent)
        if name not in dirs[parent]:
            dirs[parent].append(name)
        leaves[p] = (val, unit)

    for s in ("S_V15", "S_V11", "S_VAP", "S_PL"):
        add_dir(rf"\Data\Streams\{s}")
        add_dir(rf"\Data\Streams\{s}\Output")
        add_leaf(rf"\Data\Streams\{s}\Output\RES_TEMP", 70.0, "C")
        add_leaf(rf"\Data\Streams\{s}\Output\HMX_MASS\MIXED", 1.5e6, "J/kg")
        add_leaf(rf"\Data\Streams\{s}\Output\X\ETHANOL", 0.9, "frac")
        add_leaf(rf"\Data\Streams\{s}\Output\MASSFLOW3\ETHANOL", 900.0, "kg/hr")

    add_leaf(r"\Data\Streams\S_V15\Output\STRM_UPP\PBUB\MIXED\TOTAL", 1.095, "bar")
    add_leaf(r"\Data\Streams\S_V11\Output\STRM_UPP\PBUB\MIXED\LIQUID", 1.2, "bar")

    # Vapor stream: LIQUID dir exists but has NO value; VAPOR has the real value.
    add_dir(r"\Data\Streams\S_VAP\Output\STRM_UPP\CPMX\MIXED\LIQUID")
    add_leaf(r"\Data\Streams\S_VAP\Output\STRM_UPP\CPMX\MIXED\VAPOR", 10.5, "cal/mol-K")
    add_leaf(r"\Data\Streams\S_VAP\Output\STRM_UPP\MUMX\MIXED\VAPOR", 0.018, "cP")

    # PL decoy: container returns 1 with bar unit; below it only component names (not whitelisted).
    add_dir(r"\Data\Streams\S_PL\Output\STRM_UPP\PL\MIXED\LIQUID\ETHANOL")
    add_leaf(r"\Data\Streams\S_PL\Output\STRM_UPP\PL\MIXED\LIQUID\ETHANOL", 0.8, "bar")

    add_dir(r"\Data\Blocks\P1")
    add_leaf(r"\Data\Blocks\P1\Output\HEAD_CAL", 23.25, "meter")
    add_leaf(r"\Data\Blocks\P1\Output\IN_PRES", 2.105, "bar")
    add_leaf(r"\Data\Blocks\P1\Output\VFLOW", 281.41, "cum/hr")
    add_leaf(r"\Data\Blocks\P1\Output\BLKSTAT", 0, "")
    add_leaf(r"\Data\Blocks\P1\Output\BLKMSG", "", "")

    # Wide decoy node to test visit budget.
    add_dir(r"\Wide")
    for i in range(1000):
        add_leaf(rf"\Wide\C{i}\Sub", 1234.0, "bar")

    attrs = {r"\Data\Streams\S_V15": "MATERIAL", r"\Data\Blocks\P1": "Pump"}

    acc = TreeAccess(
        find=lambda p: object() if (p in dirs or p in leaves) else None,
        children=lambda n: [],  # replaced below by path-aware closures
        value=lambda n: None,
        unit=lambda n: "",
        attr=lambda n, k: attrs.get(n) if n in attrs else None,
    )

    class Handle:
        __slots__ = ("path",)

        def __init__(self, p: str):
            self.path = p

    node_map = {p: Handle(p) for p in list(dirs) + list(leaves)}
    acc.find = lambda p: node_map.get(p)
    acc.children = lambda h: dirs.get(h.path, [])
    acc.value = lambda h: leaves[h.path][0] if h.path in leaves else None  # empty unassigned branch leaf -> None
    acc.unit = lambda h: leaves[h.path][1] if h.path in leaves else ("bar" if "PL" in h.path else "")
    acc.attr = lambda h, k: attrs.get(h.path, "")

    # 1. Container flag 1 skipped, real leaf returned.
    hit = lower_leaf(acc, r"\Data\Streams\S_V15\Output\HMX_MASS")
    assert hit is not None and hit["value"] == 1.5e6 and hit["path"].endswith("MIXED"), hit

    # 2. Empty LIQUID branch falls back to VAPOR branch.
    hit_v = lower_leaf(acc, r"\Data\Streams\S_VAP\Output\STRM_UPP\CPMX\MIXED")
    assert hit_v is not None and hit_v["path"].endswith("VAPOR") and hit_v["value"] == 10.5, hit_v

    # 3. Non-whitelisted component child stops PL descent (never returns container flag 1).
    assert lower_leaf(acc, r"\Data\Streams\S_PL\Output\STRM_UPP\PL") is None

    # 4/5. Stream probe finds exact paths in V15, V11 and vapor-only MUMX.
    p15 = probe_stream(acc, "S_V15")
    assert p15["properties"]["PBUB"]["leaf_path"].endswith(r"MIXED\TOTAL"), p15["properties"]["PBUB"]
    p11 = probe_stream(acc, "S_V11")
    assert p11["properties"]["PBUB"]["leaf_path"].endswith(r"MIXED\LIQUID"), p11["properties"]["PBUB"]
    pvap = probe_stream(acc, "S_VAP")
    assert pvap["properties"]["MUMX"]["unit"] == "cP"
    assert "PBUB" in pvap["missing_properties"] and "hint" in pvap
    assert p15["enthalpy"]["HMX_MASS"]["value"] == 1.5e6
    assert p15["scalars"]["RES_TEMP"]["value"] == 70.0

    # 6. Block probe reads type via AttributeValue(6) and scalar units.
    b = probe_block(acc, "P1")
    assert b["block_type"] == "Pump" and b["output"]["IN_PRES"]["value"] == 2.105 and b["output"]["IN_PRES"]["unit"] == "bar", b

    # 7. Visit budget strictly respected on a 1000+ node tree.
    ins = inspect_tree(acc, r"\Wide", max_depth=2, max_nodes=50)
    assert ins["truncated"] is True and ins["visited_nodes"] <= 50, (ins["visited_nodes"], ins["truncated"])

    # 8. find_by_keyword budgets and hit listing.
    f = find_by_keyword(acc, r"\Data\Streams\S_V15\Output", "PBUB", max_visits=100)
    assert any(h["path"].endswith(r"STRM_UPP\PBUB") for h in f["hits"]), f
    f_leaf = find_by_keyword(acc, r"\Data\Streams\S_V15\Output", "TOTAL", max_visits=100)
    assert any(h["path"].endswith(r"PBUB\MIXED\TOTAL") and h["value"] == 1.095 for h in f_leaf["hits"]), f_leaf
    f_cap = find_by_keyword(acc, r"\Wide", "C", max_visits=10)
    assert f_cap["truncated"] is True and f_cap["visits"] <= 10, f_cap

    # 9. --no-values strips every value and sanitize_model_label drops user directories.
    rep = run_probes(
        acc, model_label=r"D:\Users\SecretPerson\models\plant.bkp",
        streams=["S_V15"], blocks=["P1"], inspects=[r"\Wide"], find_query=("PBUB", r"\Data\Streams\S_V15\Output"),
        inspect_depth=1, no_values=True,
    )
    blob = json.dumps(rep, ensure_ascii=False)
    assert "987" not in blob and "1.5e+06" not in blob and "1.095" not in blob and "SecretPerson" not in blob, blob[:500]
    assert rep["model"] == "plant.bkp" and rep["streams"][0]["scalars"]["RES_TEMP"]["value"] == "<omitted>", rep["model"]

    # 10. Missing stream returns clean error without raising.
    miss = probe_stream(acc, "NO_SUCH")
    assert "error" in miss

    print("SELF-TEST PASSED: aspen_node_probe.py (white-list descend, phase fallback, V11/V15 paths, budgets, no-values & path sanitization)")


# ---------------------------------------------------------------------------
# Live COM layer (Windows + Aspen Plus only, imported lazily)
# ---------------------------------------------------------------------------

def _tree_root(doc):
    try:
        tree = doc.Tree
        if tree is not None:
            return tree
    except Exception:
        pass
    return doc


def _com_tree_access(doc) -> TreeAccess:
    root = _tree_root(doc)

    def find(path: str):
        try:
            return root.FindNode(path)
        except Exception:
            return None

    def children(node) -> list[str]:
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

    def value(node):
        try:
            return node.Value
        except Exception:
            return None

    def unit(node) -> str:
        try:
            u = node.UnitString
            return str(u() if callable(u) else u or "")
        except Exception:
            return ""

    def attr(node, aid: int):
        try:
            return node.AttributeValue(aid)
        except Exception:
            return None

    return TreeAccess(find=find, children=children, value=value, unit=unit, attr=attr)


def _list_rot_monikers() -> list[str]:
    """Enumerate ROT display names for open Aspen model files/templates (including .apt)."""
    import pythoncom

    names: list[str] = []
    try:
        rot = pythoncom.GetRunningObjectTable(0)
        enum = rot.EnumRunning()
        while True:
            monikers = enum.Next(1)
            if not monikers:
                break
            for m in monikers:
                try:
                    ctx = pythoncom.CreateBindCtx(0)
                    disp = m.GetDisplayName(ctx, None)
                except Exception:
                    continue
                clean = str(disp or "").split("!")[0].strip()
                if clean.lower().endswith(MODEL_SUFFIXES):
                    names.append(clean)
    except Exception as exc:
        raise RuntimeError(f"Cannot enumerate ROT (session/permission isolation?): {exc}") from exc
    return names


def _resolve_attach_doc(model_kw: str | None):
    """Attach to an open Aspen document via ROT/GetObject. Never Run, never Quit."""
    import win32com.client as win32

    open_models = _list_rot_monikers()
    chosen: str | None = None
    if model_kw:
        kw = model_kw.lower().strip()
        matches = [m for m in open_models if kw in m.lower()]
        if len(matches) == 1:
            chosen = matches[0]
        elif len(matches) > 1:
            raise SystemExit(f"--model '{model_kw}' matches {len(matches)} open models; be more specific:\n  " + "\n  ".join(matches))
        else:
            # Fallback: treat --model as an exact file path for GetObject when ROT enumeration misses it.
            p = Path(model_kw)
            if p.exists():
                doc = win32.GetObject(str(p.resolve()))
                return doc, str(p.resolve()), open_models
            raise SystemExit(
                f"--model '{model_kw}' not found among {len(open_models)} ROT entries. "
                f"Check Aspen is open, model loaded, and same elevation (non-admin vs admin).\nOpen ROT entries:\n  "
                + ("\n  ".join(open_models) if open_models else "(none)")
            )
    else:
        if len(open_models) == 1:
            chosen = open_models[0]
        elif len(open_models) == 0:
            raise SystemExit("No open Aspen model found in ROT. Open a model in Aspen first (check admin elevation / desktop session).")
        else:
            raise SystemExit(
                f"{len(open_models)} Aspen models are open; specify --model <keyword> to choose one:\n  "
                + "\n  ".join(open_models)
            )
    doc = win32.GetObject(chosen)
    return doc, chosen, open_models


def run_live_probe(args) -> dict[str, Any]:
    try:
        import pythoncom
        import win32com.client as win32  # noqa: F401 - ensures pywin32 availability checked before attach
    except ImportError as exc:
        raise SystemExit("Live COM probe requires Windows + Aspen Plus + pywin32 (pip install pywin32).") from exc

    pythoncom.CoInitialize()
    doc = None
    own_instance = False
    model_label = None
    try:
        if args.attach:
            doc, model_label, _ = _resolve_attach_doc(args.model)
            own_instance = False
        else:
            doc = win32.DispatchEx("Apwn.Document")
            own_instance = True
            try:
                doc.SuppressDialogs = True
            except Exception:
                pass
            full = str(Path(args.file).resolve())
            suffix = Path(full).suffix.lower()
            if suffix in (".bkp", ".bkpz"):
                doc.InitFromArchive2(full)
            else:
                doc.Open(full)
            model_label = full
            # Never call Reinit/Run2 here: probe reads whatever data currently lives in the model.

        acc = _com_tree_access(doc)
        find_q = (args.find, args.under) if args.find and args.under else None
        return run_probes(
            acc,
            model_label=model_label,
            streams=list(args.stream or []),
            blocks=list(args.block or []),
            inspects=list(args.inspect or []),
            find_query=find_q,
            inspect_depth=args.depth,
            no_values=args.no_values,
        )
    finally:
        if own_instance and doc is not None:
            try:
                doc.SuppressDialogs = True
            except Exception:
                pass
            try:
                doc.Saved = True
            except Exception:
                pass
            try:
                doc.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def main() -> int:
    parser = argparse.ArgumentParser(description="Read-only Aspen Plus data-tree & STRM_UPP property location probe (never Run/Reinit).")
    conn = parser.add_mutually_exclusive_group()
    conn.add_argument("--file", help="Open .bkp/.bkpz (InitFromArchive2) or .apw/.apwz (Open) in a fresh instance WITHOUT running, probe, then close it")
    conn.add_argument("--attach", action="store_true", help="Attach read-only to an already open Aspen model (never Run, never Quit)")
    parser.add_argument("--model", help="With --attach: keyword or full path to select one model when multiple are open (ROT entries ending .apw/.bkp/.apwz/.bkpz/.apt)")
    parser.add_argument("--stream", action="append", default=[], help="Stream ID to probe (Output scalars, enthalpies and PBUB/MUMX/CPMX/KMX hit paths); repeatable")
    parser.add_argument("--block", action="append", default=[], help="Block ID to probe (Output/Input common fields + AttributeValue(6) type); repeatable")
    parser.add_argument("--inspect", action="append", default=[], help="Data-tree path to list child names/units/values (depth capped at 3); repeatable")
    parser.add_argument("--depth", type=int, default=1, help="Max child depth for --inspect (default 1, hard cap 3)")
    parser.add_argument("--find", help="Search node names containing this keyword under --under (both required together)")
    parser.add_argument("--under", help="Root data-tree path to limit --find search to (avoid searching whole \\Data tree)")
    parser.add_argument("--json", help="Save full JSON report to this path (model path reduced to filename)")
    parser.add_argument("--no-values", action="store_true", help="Omit numeric/string values and output only paths/structure/units (safe to share)")
    parser.add_argument("--self-test", action="store_true", help="Run pure-Python self-tests (no Aspen or pywin32 required)")
    args = parser.parse_args()

    if args.self_test:
        self_test()
        return 0
    if bool(args.find) != bool(args.under):
        parser.error("--find and --under must be used together (limit keyword search to a subtree)")
    if not (args.stream or args.block or args.inspect or args.find):
        parser.error("specify at least one target: --stream / --block / --inspect / --find (or --self-test)")
    if not (args.file or args.attach):
        parser.error("specify --attach (open Aspen) or --file (model path)")

    report = run_live_probe(args)
    if args.json:
        Path(args.json).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    for st in report["streams"]:
        if "error" in st:
            print(f"[STREAM ERROR] {st['error']}")
            continue
        print(f"[STREAM] {st['stream']} type={st['stream_type']}")
        for prop in ("PBUB", "MUMX", "CPMX", "KMX"):
            hit = st["properties"].get(prop)
            if hit:
                print(f"  {prop}: OK -> ...\\Output\\{hit['relative_to_output']} (unit={hit['unit']!r}, value={hit['value']!r}, {hit['layers_under_output']} layers under Output)")
            else:
                print(f"  {prop}: MISSING (not in active STRM_UPP output)")
    for b in report["blocks"]:
        if "error" in b:
            print(f"[BLOCK ERROR] {b['error']}")
        else:
            print(f"[BLOCK] {b['block']} type={b['block_type']} fields={len(b['output']) + len(b['input'])}")
            for k, v in b["output"].items():
                if v["value"] is not None or k in ("IN_PRES", "VFLOW", "HEAD_CAL"):
                    print(f"  {k}: value={v['value']!r} unit={v['unit']!r} container={v['is_container']}")
    for ins in report["inspections"]:
        r = ins["root"]
        kids = r.get("children") or []
        print(f"[INSPECT] {r['path']} children={len(kids)} visited={ins['visited_nodes']} truncated={ins['truncated']}")
        for c in kids[:40]:
            print(f"  {c['name']}  {'[DIR]' if c['is_container'] else 'value=' + repr(c['value'])}  unit={c['unit']!r}")
    if report["find"]:
        f = report["find"]
        print(f"[FIND] {f['keyword']!r} under {f['under']}: {len(f['hits'])} hits, visits={f['visits']}, truncated={f['truncated']}")
        for h in f["hits"][:30]:
            print(f"  {h['path']}  unit={h['unit']!r} value={h['value']!r}")
    if args.json:
        print(f"JSON report saved to {args.json}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)
