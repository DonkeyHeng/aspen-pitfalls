#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Offline audit of Casebook snapshots (JSON) or its SQLite cases.db (read-only).

Catches real traps observed in chemical-design deliverables:
  1. False-green convergence snapshots (cvstat None / 0% stream value coverage).
  2. Block-level material imbalance on MATERIAL streams (heat/work streams excluded).
  3. Pump selection blind spots:
     - negative head / negative power (reverse flow -> formulas do not apply);
     - pump_vap_frac is None (silently estimated as liquid downstream) vs >1e-4 (two-phase);
     - missing pv_bar -> NPSHa unknown; bubble-point feed -> NPSHa ~ 0 m warning.
  4. Heat exchanger selection blind spots:
     - "circular area": area_m2 matches Q/(U_design*LMTD*F), proving it echoes Aspen's
       Shortcut area computed from user-input U rather than independent selection;
     - `unit_gaps == []` even though cp_jkgk / k_wmk / mu_cp are ALL missing (nodes absent);
     - LMTD correction factor F_t < 0.75.

Pure standard library; runs `--self-test` on Linux CI without Aspen or Casebook.
"""

from __future__ import annotations

import argparse
import json
import sqlite3
import sys
from pathlib import Path
from typing import Any

TWO_PHASE_VAP_EPS = 1e-4
G_CONST = 9.80665
MASS_BALANCE_REL_TOL = 1e-3  # 0.1%


def _safe_float(x):
    try:
        return float(x) if x is not None else None
    except (TypeError, ValueError):
        return None


def audit_convergence(snap: dict) -> dict:
    conv = snap.get("convergence") or {}
    codes = conv.get("codes") or {}
    blocks = snap.get("blocks") or []
    statuses = [_safe_float(b.get("status")) for b in blocks]
    non_none_st = sum(1 for s in statuses if s is not None)

    # Stream value coverage on core result fields (MATERIAL streams).
    mat_streams = [s for s in (snap.get("streams") or []) if s.get("stream_type") in (None, "MATERIAL")]
    keys = ("temperature_c", "pressure_bar", "mass_flow_kgh")
    tot = len(mat_streams) * len(keys)
    filled = sum(1 for s in mat_streams for k in keys if s.get(k) is not None)
    coverage = (filled / tot) if tot else 1.0

    hard_issues = []
    cv = codes.get("CVSTAT")
    if cv is not None and cv != 0:
        hard_issues.append(f"CVSTAT={cv} 非 0")
    st_err = [b.get("name") for b in blocks if b.get("status") == 1]
    if st_err:
        hard_issues.append(f"模块 BLKSTAT=1：{st_err}")

    if not hard_issues and (cv is None or non_none_st < max(1, len(blocks) // 2)) and coverage < 0.5:
        return {
            "usable": False,
            "level": "empty",
            "message": f"疑似未运行/空快照：流股结果填充率仅 {coverage:.1%}，模块状态非空 {non_none_st}/{len(blocks)}。",
        }
    if hard_issues:
        return {"usable": False, "level": "error", "message": "；".join(hard_issues)}
    warn_blocks = conv.get("block_warnings") or [b.get("name") for b in blocks if b.get("status") not in (0, None)]
    return {
        "usable": True,
        "level": "warning" if warn_blocks else "ok",
        "message": f"可用（无硬错误），软告警模块 {len(warn_blocks)} 个：{warn_blocks[:10]}，流股结果填充率 {coverage:.1%}",
    }


def audit_mass_balance(snap: dict) -> list[dict]:
    streams = {s["name"]: s for s in (snap.get("streams") or []) if s.get("name")}
    in_sum: dict[str, float] = {}
    out_sum: dict[str, float] = {}
    for c in snap.get("connections") or []:
        blk, sname, direction = c.get("block"), c.get("stream"), c.get("direction")
        s = streams.get(sname)
        if not s or direction not in ("in", "out"):
            continue
        if s.get("stream_type") not in (None, "MATERIAL"):
            continue  # Exclude HEAT / WORK streams from material balance.
        mf = _safe_float(s.get("mass_flow_kgh"))
        if mf is None:
            continue
        target = in_sum if direction == "in" else out_sum
        target[blk] = target.get(blk, 0.0) + mf

    issues = []
    names = sorted(set(in_sum) | set(out_sum))
    for bname in names:
        mi = in_sum.get(bname, 0.0)
        mo = out_sum.get(bname, 0.0)
        denom = max(abs(mi), abs(mo), 1.0)
        rel = abs(mi - mo) / denom
        if rel > MASS_BALANCE_REL_TOL and (mi > 1.0 or mo > 1.0):
            issues.append({"block": bname, "mass_in_kgh": round(mi, 3), "mass_out_kgh": round(mo, 3), "rel_diff": round(rel, 5)})
    return issues


def audit_pumps(snap: dict) -> list[dict]:
    pumps = []
    for b in snap.get("blocks") or []:
        if str(b.get("type") or "").lower() != "pump":
            continue
        head = _safe_float(b.get("head_m"))
        power = _safe_float(b.get("power_kw"))
        p_in = _safe_float(b.get("p_in_bar"))
        rho = _safe_float(b.get("rho_kgm3"))
        pv = _safe_float(b.get("pv_bar"))
        vap = _safe_float(b.get("pump_vap_frac") if b.get("pump_vap_frac") is not None else b.get("outlet_vap_frac"))
        # Prefer inlet vap_frac from suction stream if attached on block; snapshot has pump_vap_frac.
        eff = _safe_float(b.get("pump_eff"))

        flags = []
        two_phase = vap is not None and vap > TWO_PHASE_VAP_EPS
        reverse = (head is not None and head <= 0) or (power is not None and power < 0)

        if reverse:
            flags.append("reverse_flow_or_negative_power：扬程<=0 或功率<0，泵压升功率公式不适用，检查是否应使用阀件")
        if vap is None:
            flags.append("vap_frac_missing：下游将按液相估算并生成 warning（批量导出勿漏 warnings）")
        elif two_phase:
            flags.append("two_phase_inlet：汽化率>1e-4 为两相进口，NPSHa 与单相轴功率公式不适用")

        npsh_a = None
        npsh_state = "unknown"
        if not two_phase and p_in is not None and pv is not None and rho is not None and p_in > 0 and pv > 0 and rho > 0:
            npsh_a = (p_in - pv) * 1e5 / (rho * G_CONST)
            if abs(npsh_a) < 0.005:
                npsh_a = 0.0
            if npsh_a < 0.5:
                flags.append(f"bubble_point_or_low_npsh：NPSHa≈{npsh_a:.2f} m，接近泡点/过冷度不足，核查塔釜液位静压或是否需过冷器")
        else:
            missing = []
            if pv is None:
                missing.append("p_v")
            if p_in is None:
                missing.append("p_in")
            if rho is None:
                missing.append("rho")
            if two_phase:
                missing.append("两相进口")
            flags.append(f"npsh_unknown：缺 {', '.join(missing)}，无法判定汽蚀（必须导出 PBUB 物性集）")

        if eff is not None:
            flags.append(f"pump_eff_basis：效率 {eff:.3f} 为 Aspen 输入常数（非样本曲线插值）；选型扬程 = 块压升+外管路dz/hf，若 dz=hf=0 仅为压升×1.1（Casebook 向上取整到整数米）")

        pumps.append({
            "name": b.get("name"),
            "head_m": head,
            "power_kw": power,
            "npsh_a_m": round(npsh_a, 3) if npsh_a is not None else None,
            "npsh_state": "not_applicable_two_phase" if two_phase else ("ok_estimate" if npsh_a is not None else "unknown"),
            "warnings": flags,
        })
    return pumps


def _normalize_hx_props(hx_props) -> dict:
    """Accept list of dicts, dict keyed by stream, or rows with unit_gaps JSON text."""
    out = {}
    if not hx_props:
        return out
    items = hx_props.items() if isinstance(hx_props, dict) else ((r.get("stream"), r) for r in hx_props)
    for sname, rec in items:
        if not sname or not isinstance(rec, dict):
            continue
        ug = rec.get("unit_gaps")
        if isinstance(ug, str):
            try:
                ug = json.loads(ug)
            except Exception:
                ug = []
        out[sname] = {
            "cp_jkgk": _safe_float(rec.get("cp_jkgk")),
            "k_wmk": _safe_float(rec.get("k_wmk")),
            "mu_cp": _safe_float(rec.get("mu_cp")),  # viscosity in cP, NOT mu*cp!
            "unit_gaps": ug or [],
        }
    return out


def audit_heat_exchangers(snap: dict, hx_props=None) -> list[dict]:
    props_map = _normalize_hx_props(hx_props)
    streams_by_name = {s["name"]: s for s in (snap.get("streams") or [])}
    conns_by_block: dict[str, list[dict]] = {}
    for c in snap.get("connections") or []:
        conns_by_block.setdefault(c.get("block"), []).append(c)

    results = []
    for b in snap.get("blocks") or []:
        btype = str(b.get("type") or "").lower()
        if btype not in ("heatx", "heater"):
            continue
        name = b.get("name")
        cons = conns_by_block.get(name, [])
        side_streams = {"hot": [], "cold": [], "process": []}
        for c in cons:
            if c.get("direction") != "in":
                continue
            st = streams_by_name.get(c.get("stream"))
            if st and st.get("stream_type") not in (None, "MATERIAL"):
                continue
            side = c.get("side") or ""
            key = side if side in ("hot", "cold") else "process"
            if c.get("stream") and c["stream"] not in side_streams[key]:
                side_streams[key].append(c["stream"])

        relevant_streams = side_streams["hot"] + side_streams["cold"] + side_streams["process"]
        stream_prop_details = {}
        missing_prop_streams = []
        all_three_present = True
        for sname in relevant_streams:
            rec = props_map.get(sname, {"cp_jkgk": None, "k_wmk": None, "mu_cp": None, "unit_gaps": []})
            complete = all(rec[k] is not None for k in ("cp_jkgk", "k_wmk", "mu_cp"))
            stream_prop_details[sname] = {"complete": complete, "unit_gaps": rec["unit_gaps"]}
            if not complete:
                all_three_present = False
                missing_prop_streams.append(sname)

        flags = []
        if missing_prop_streams:
            flags.append(
                f"transport_props_incomplete：{len(missing_prop_streams)}/{len(relevant_streams)} 个工艺侧流股缺 cp/λ/μ"
                f"（注意：这些流股的 unit_gaps 可能仍是空列表 []，因为节点根本不存在而未触发单位报错）"
            )
        else:
            flags.append("transport_props_complete：工艺侧流股 cp/λ/μ 已齐全（仍需核对粘度单位是否为 cP）")

        area = _safe_float(b.get("area_m2"))
        u_des = _safe_float(b.get("hx_u_design_wm2k"))
        dtlm = _safe_float(b.get("hx_dtlm_c"))
        f_val = _safe_float(b.get("hx_f_factor"))
        duty = _safe_float(b.get("duty_kw"))
        is_circular = False
        if btype == "heatx" and area and u_des and dtlm and f_val and duty is not None and abs(area * u_des * dtlm * f_val) > 1e-6:
            q_from_area = area * u_des * dtlm * f_val / 1000.0  # kW
            if abs(q_from_area - abs(duty)) / max(abs(duty), 1e-6) < 0.01:
                is_circular = True
        if is_circular:
            flags.append(
                "circular_shortcut_area：面积与 Q/(U_design·LMTD·F) 完全吻合，说明该面积来自 Aspen 简捷换热器按用户输入 U 反算的面积（循环引用），不是独立换热器选型结果"
            )
        if f_val is not None and f_val < 0.75:
            flags.append(f"low_f_factor：温差校正因子 F={f_val:.3f}<0.75，多管程壳管布置需核查壳程串联数")
        if btype == "heater":
            flags.append("heater_utility_side：Heater 一侧为公用工程（连接 side 为空字符串），面积估算受公用工程 Nusselt 估算与 cap 结论封顶影响")

        results.append({
            "name": name,
            "type": b.get("type"),
            "area_m2": area,
            "side_streams": side_streams,
            "area_is_aspen_shortcut_echo": is_circular,
            "all_connected_props_complete": all_three_present if relevant_streams else False,
            "warnings": flags,
        })
    return results


def run_audit(snap: dict, hx_props=None) -> dict:
    conv = audit_convergence(snap)
    mass_issues = audit_mass_balance(snap)
    pumps = audit_pumps(snap)
    hxs = audit_heat_exchangers(snap, hx_props=hx_props)
    return {
        "model": (snap.get("model") or {}).get("name") or (snap.get("model") or {}).get("path"),
        "convergence_audit": conv,
        "mass_balance_issues": mass_issues,
        "pump_audit": pumps,
        "heat_exchanger_audit": hxs,
        "summary": {
            "pump_count": len(pumps),
            "hx_count": len(hxs),
            "mass_imbalance_blocks": len(mass_issues),
            "hx_circular_area_count": sum(1 for x in hxs if x["area_is_aspen_shortcut_echo"]),
            "hx_missing_props_count": sum(1 for x in hxs if not x["all_connected_props_complete"]),
        },
    }


# ---------------------------------------------------------------------------
# Input loaders: Casebook snapshot JSON or read-only SQLite cases.db
# ---------------------------------------------------------------------------

def load_snapshot_json(json_path: str, hx_props_path: str | None = None) -> tuple[dict, Any]:
    snap = json.loads(Path(json_path).read_text(encoding="utf-8"))
    hx_props = json.loads(Path(hx_props_path).read_text(encoding="utf-8")) if hx_props_path else None
    return snap, hx_props


def _rows_to_dicts(conn: sqlite3.Connection, query: str, params: tuple) -> list[dict]:
    cur = conn.execute(query, params)
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


def load_from_db(db_path: str, case_id: int | None = None, latest: bool = False) -> tuple[dict, Any]:
    uri = f"file:{Path(db_path).resolve().as_posix()}?mode=ro"
    conn = sqlite3.connect(uri, uri=True)
    try:
        return _load_from_db_conn(conn, case_id=case_id, latest=latest)
    finally:
        conn.close()


def _load_from_db_conn(conn: sqlite3.Connection, case_id: int | None = None, latest: bool = False) -> tuple[dict, Any]:
    if case_id is None and not latest:
        raise ValueError("specify --case-id N or --latest when reading --db")
    if latest and case_id is None:
        row = conn.execute("SELECT id FROM cases ORDER BY id DESC LIMIT 1").fetchone()
        if row is None:
            raise ValueError("cases table is empty")
        case_id = int(row[0])

    cases = _rows_to_dicts(conn, "SELECT * FROM cases WHERE id=?", (case_id,))
    if not cases:
        raise ValueError(f"case_id={case_id} not found in database")
    crow = cases[0]
    codes = {}
    if crow.get("status_json"):
        try:
            codes = json.loads(crow["status_json"])
        except Exception:
            codes = {}

    raw_blocks = _rows_to_dicts(conn, "SELECT * FROM blocks WHERE case_id=?", (case_id,))
    blocks = []
    for r in raw_blocks:
        r = dict(r)
        r["balance"] = {
            "dh_kw": r.get("dh_kw"),
            "ref_kw": r.get("ref_kw"),
            "ref_kind": r.get("ref_kind"),
            "balance_state": r.get("balance_state"),
            "balance_note": r.get("balance_note"),
        }
        blocks.append(r)

    streams = _rows_to_dicts(conn, "SELECT * FROM streams WHERE case_id=?", (case_id,))
    connections = _rows_to_dicts(conn, "SELECT * FROM connections WHERE case_id=?", (case_id,))
    snap = {
        "model": {"path": crow.get("model_path"), "name": crow.get("model_name")},
        "convergence": {"codes": codes, "severity": crow.get("severity"), "converged": bool(crow.get("converged")), "block_warnings": []},
        "blocks": blocks,
        "streams": streams,
        "connections": connections,
    }

    hx_props = []
    tnames = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    if "hx_props" in tnames:
        hx_props = _rows_to_dicts(conn, "SELECT * FROM hx_props WHERE case_id=?", (case_id,))
    return snap, hx_props


def self_test() -> None:
    snap = {
        "model": {"name": "synthetic"},
        "convergence": {"codes": {"CVSTAT": 0}, "block_warnings": ["T1"]},
        "streams": [
            {"name": "S_IN", "stream_type": "MATERIAL", "mass_flow_kgh": 1000.0, "temperature_c": 30.0, "pressure_bar": 2.0},
            {"name": "S_OK_OUT", "stream_type": "MATERIAL", "mass_flow_kgh": 1000.0, "temperature_c": 50.0, "pressure_bar": 1.0},
            {"name": "S_BAD_IN", "stream_type": "MATERIAL", "mass_flow_kgh": 800.0, "temperature_c": 20.0, "pressure_bar": 1.0},
            {"name": "S_BAD_OUT", "stream_type": "MATERIAL", "mass_flow_kgh": 700.0, "temperature_c": 25.0, "pressure_bar": 1.0},
            # Heat stream has non-None mass_flow_kgh to verify stream_type filter (not just None filtering).
            {"name": "Q_HEAT", "stream_type": "HEAT", "mass_flow_kgh": 9999.0, "temperature_c": 200.0, "pressure_bar": 5.0},
            {"name": "H1_IN", "stream_type": "MATERIAL", "mass_flow_kgh": 600.0, "temperature_c": 140.0, "pressure_bar": 2.0},
            {"name": "H1_OUT", "stream_type": "MATERIAL", "mass_flow_kgh": 600.0, "temperature_c": 80.0, "pressure_bar": 1.8},
            {"name": "C1_IN", "stream_type": "MATERIAL", "mass_flow_kgh": 400.0, "temperature_c": 30.0, "pressure_bar": 2.0},
            {"name": "C1_OUT", "stream_type": "MATERIAL", "mass_flow_kgh": 400.0, "temperature_c": 85.0, "pressure_bar": 1.9},
        ],
        "connections": [
            {"block": "M_OK", "stream": "S_IN", "direction": "in"},
            {"block": "M_OK", "stream": "S_OK_OUT", "direction": "out"},
            {"block": "M_BAD", "stream": "S_BAD_IN", "direction": "in"},
            {"block": "M_BAD", "stream": "S_BAD_OUT", "direction": "out"},
            {"block": "M_BAD", "stream": "Q_HEAT", "direction": "in"},
            {"block": "HX1", "stream": "H1_IN", "direction": "in", "side": "hot"},
            {"block": "HX1", "stream": "H1_OUT", "direction": "out", "side": "hot"},
            {"block": "HX1", "stream": "C1_IN", "direction": "in", "side": "cold"},
            {"block": "HX1", "stream": "C1_OUT", "direction": "out", "side": "cold"},
        ],
        "blocks": [
            # 1. Normal pump with pv -> computable NPSH.
            {"name": "P_NORM", "type": "Pump", "head_m": 20.0, "power_kw": 10.0, "p_in_bar": 3.0, "pv_bar": 1.0, "rho_kgm3": 1000.0, "pump_vap_frac": 0.0, "pump_eff": 0.6},
            # 2. Reverse pump (head < 0, power < 0).
            {"name": "P_REV", "type": "Pump", "head_m": -85.8, "power_kw": -3.41, "p_in_bar": 9.0, "pv_bar": 0.3, "rho_kgm3": 900.0, "pump_vap_frac": 0.0, "pump_eff": 0.5},
            # 3. Two-phase pump -> NPSH not applicable; plus bubble-point pump -> NPSH=0.
            {"name": "P_TWO", "type": "Pump", "head_m": 15.0, "power_kw": 12.0, "p_in_bar": 2.0, "pv_bar": 1.2, "rho_kgm3": 700.0, "pump_vap_frac": 0.08, "pump_eff": 0.55},
            {"name": "P_BUB", "type": "Pump", "head_m": 10.0, "power_kw": 4.0, "p_in_bar": 1.0, "pv_bar": 1.0, "rho_kgm3": 950.0, "pump_vap_frac": 0.0, "pump_eff": 0.5},
            # 4. HeatX with circular shortcut area and unit_gaps=[] missing props.
            {"name": "HX1", "type": "HeatX", "area_m2": 25.0, "hx_u_design_wm2k": 800.0, "hx_dtlm_c": 50.0, "hx_f_factor": 1.0, "duty_kw": 1000.0},
        ],
    }
    # Attach transport props for HX1 streams as EMPTY values with unit_gaps=[] (the exact trap).
    hx_props = {
        sname: {"cp_jkgk": None, "k_wmk": None, "mu_cp": None, "unit_gaps": []}
        for sname in ("H1_IN", "H1_OUT", "C1_IN", "C1_OUT")
    }
    rep = run_audit(snap, hx_props=hx_props)

    assert rep["convergence_audit"]["usable"] is True and rep["convergence_audit"]["level"] == "warning"
    assert len(rep["mass_balance_issues"]) == 1 and rep["mass_balance_issues"][0]["block"] == "M_BAD"
    assert abs(rep["mass_balance_issues"][0]["rel_diff"] - 0.125) < 1e-9

    pmap = {p["name"]: p for p in rep["pump_audit"]}
    assert pmap["P_NORM"]["npsh_a_m"] > 20 and not any("two_phase_inlet" in w for w in pmap["P_NORM"]["warnings"])
    assert any("reverse_flow" in w for w in pmap["P_REV"]["warnings"])
    assert pmap["P_TWO"]["npsh_state"] == "not_applicable_two_phase" and pmap["P_TWO"]["npsh_a_m"] is None
    assert pmap["P_BUB"]["npsh_a_m"] == 0.0 and any("bubble_point" in w for w in pmap["P_BUB"]["warnings"])

    hx1 = rep["heat_exchanger_audit"][0]
    assert hx1["area_is_aspen_shortcut_echo"] is True
    assert hx1["all_connected_props_complete"] is False
    assert any("unit_gaps" in w and "[]" in w for w in hx1["warnings"])

    # Empty convergence detection.
    empty_snap = {
        "convergence": {"codes": {"CVSTAT": None}},
        "streams": [{"name": "S1", "stream_type": "MATERIAL", "temperature_c": None, "pressure_bar": None, "mass_flow_kgh": None}],
        "blocks": [{"name": "B1", "status": None}],
        "connections": [],
    }
    assert audit_convergence(empty_snap)["level"] == "empty"
    assert audit_convergence(empty_snap)["usable"] is False

    # In-memory SQLite loader roundtrip matching real Casebook schema columns used.
    conn = sqlite3.connect(":memory:")
    conn.executescript(
        """
        CREATE TABLE cases (id INTEGER PRIMARY KEY, model_path TEXT, model_name TEXT, severity TEXT, converged INTEGER, status_json TEXT);
        CREATE TABLE blocks (case_id INTEGER, name TEXT, type TEXT, status INTEGER, head_m REAL, power_kw REAL, p_in_bar REAL, pv_bar REAL, rho_kgm3 REAL, pump_vap_frac REAL, pump_eff REAL,
                             dh_kw REAL, ref_kw REAL, ref_kind TEXT, balance_state TEXT, balance_note TEXT);
        CREATE TABLE streams (case_id INTEGER, name TEXT, temperature_c REAL, pressure_bar REAL, mass_flow_kgh REAL, stream_type TEXT);
        CREATE TABLE connections (case_id INTEGER, block TEXT, direction TEXT, stream TEXT, side TEXT);
        CREATE TABLE hx_props (case_id INTEGER, stream TEXT, mu_cp REAL, cp_jkgk REAL, k_wmk REAL, source TEXT, unit_gaps TEXT);
        """
    )
    conn.execute("INSERT INTO cases VALUES (7, '/m/demo.bkp', 'demo', 'ok', 1, '{\"CVSTAT\": 0}')")
    conn.execute("INSERT INTO blocks (case_id, name, type, status, head_m, power_kw, p_in_bar, pv_bar, rho_kgm3, pump_vap_frac, pump_eff) VALUES (7,'P1','Pump',0,10,5,2,0.5,1000,0,0.6)")
    conn.execute("INSERT INTO streams VALUES (7, 'S1', 40, 2, 500, 'MATERIAL')")
    conn.execute("INSERT INTO connections VALUES (7, 'P1', 'in', 'S1', '')")
    conn.execute("INSERT INTO hx_props (case_id, stream, mu_cp, unit_gaps) VALUES (7, 'S1', NULL, '[]')")
    conn.commit()
    db_snap, db_hx = _load_from_db_conn(conn, case_id=7)
    db_rep = run_audit(db_snap, hx_props=db_hx)
    assert db_rep["convergence_audit"]["usable"] is True
    assert db_rep["summary"]["pump_count"] == 1
    # Streams exist in DB: mass balance 500 in and 0 out -> P1 also has no out stream -> imbalance reported (expected).
    assert "dh_kw" in db_snap["blocks"][0]["balance"]
    conn.close()

    print("SELF-TEST PASSED: casebook_audit.py (mass balance, pump NPSH/phase/reverse, HX circular area & unit_gaps=[], empty guard, SQLite loader)")


def main() -> int:
    parser = argparse.ArgumentParser(description="Offline Casebook snapshot / cases.db audit (pump, HX, mass balance, convergence).")
    parser.add_argument("snapshot", nargs="?", help="Casebook snapshot JSON file path")
    parser.add_argument("--hx-props", help="Optional hx_props JSON (dict keyed by stream or list of rows) for snapshot JSON mode")
    parser.add_argument("--db", help="Casebook SQLite cases.db path (opened read-only mode=ro)")
    parser.add_argument("--case-id", type=int, help="case_id to audit in --db mode")
    parser.add_argument("--latest", action="store_true", help="Audit latest case_id in --db mode")
    parser.add_argument("--out", help="Write full audit report JSON to this path")
    parser.add_argument("--self-test", action="store_true", help="Run self-tests and exit")
    args = parser.parse_args()

    if args.self_test:
        self_test()
        return 0

    if args.db:
        snap, hx_props = load_from_db(args.db, case_id=args.case_id, latest=args.latest)
    elif args.snapshot:
        snap, hx_props = load_snapshot_json(args.snapshot, hx_props_path=args.hx_props)
    else:
        parser.error("provide a snapshot JSON path or --db with (--case-id or --latest), or --self-test")

    rep = run_audit(snap, hx_props=hx_props)
    print(f"CASEBOOK AUDIT — model={rep['model']} — summary={rep['summary']}")
    conv = rep["convergence_audit"]
    print(f"[{conv['level'].upper()}] {conv['message']}")
    if rep["mass_balance_issues"]:
        print(f"物料不平衡模块（相对误差>0.1%）: {len(rep['mass_balance_issues'])} 个")
        for x in rep["mass_balance_issues"][:15]:
            print(f"  - {x['block']}: in={x['mass_in_kgh']} kg/h, out={x['mass_out_kgh']} kg/h (相对差 {x['rel_diff']:.2%})")
    for p in rep["pump_audit"]:
        print(f"泵 {p['name']}: head={p['head_m']} m, NPSHa={p['npsh_a_m']} m ({p['npsh_state']})")
        for w in p["warnings"]:
            print(f"    ⚠ {w}")
    for h in rep["heat_exchanger_audit"]:
        print(f"换热器 {h['name']} ({h['type']}): area={h['area_m2']} m², 循环面积={h['area_is_aspen_shortcut_echo']}, 物性齐全={h['all_connected_props_complete']}")
        for w in h["warnings"]:
            print(f"    ⚠ {w}")

    if args.out:
        Path(args.out).write_text(json.dumps(rep, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"JSON audit report saved to {args.out}")
    return 0 if conv["usable"] else 2


if __name__ == "__main__":
    sys.exit(main())
