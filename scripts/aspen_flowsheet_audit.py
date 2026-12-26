#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Aspen Plus flowsheet health audit: convergence, material closure, pump & HeatX sanity.

Pure-Python core (`run_audit`) works on a plain dict snapshot, so `--self-test` and
offline re-audits run on any platform (Linux CI included). The live layer talks to
Aspen Plus over COM (`pywin32`, imported lazily) and builds the same dict:

  data = {
    "codes": {"CVSTAT": 0, ...},            # Run-Status codes
    "run2_return": True | False | None,
    "blocks":  {"P0101": {"block_type": "Pump", "status": 0, ...}, ...},
    "streams": {"S0101": {"stream_type": "MATERIAL", "temp_c": ..., "pres_bar": ...,
                          "mass_flow_kgh": ..., "mole_flow_kmolh": ..., "vap_frac": ...,
                          "volume_flow_lmin": ..., "pv_bar": ...,
                          "source": ..., "destination": ...}, ...},
    "connections": [{"block": "P0101", "stream": "S0101", "direction": "in"}, ...],
  }

Audit points (all field-verified against real Aspen COM trees):
  * convergence false-green / empty-model guard (delegates to aspen_check.evaluate_run)
  * per-block material mass balance on MATERIAL streams only (HEAT/WORK excluded even if
    a mass flow number is present); global boundary feed vs product mass closure
  * pumps: negative head / negative power (reversed pressure direction or should be a
    Valve), two-phase suction (vap_frac > 1e-4 -> single-phase NPSHa formula invalid),
    missing PBUB, low NPSHa alarm, plus caveats: Aspen stream pressures omit gravity
    (liquid-head) static pressure by default, HEAD_CAL excludes external pipe dH/friction,
    CEFF is a constant input, Aspen never selects a pump model
  * HeatX: shortcut circular-area detection (area == Q / (U_input * LMTD * F)), F_t < 0.75,
    temperature cross, missing cp / k / viscosity in stream_props; Heater utility-side note
  * optional stream_props: {"S0101": {"cp_jkgk": ..., "k_wmk": ..., "viscosity_cp": ...}}

Usage:
  python scripts/aspen_flowsheet_audit.py --self-test
  python scripts/aspen_flowsheet_audit.py --file plant.bkp --run --dump data.json --out report.json
  python scripts/aspen_flowsheet_audit.py --file plant.bkp --run --static-head-m 8 --suction-loss-m 1.5
  python scripts/aspen_flowsheet_audit.py --attach plant.apw            (read-only, never Quit)
  python scripts/aspen_flowsheet_audit.py --json data.json              (offline re-audit)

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
    from aspen_check import duty_to_kw, evaluate_run
except ImportError:  # executed from another working directory
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    from aspen_check import duty_to_kw, evaluate_run

RUN_STATUS_CODES = ("RSTAT", "CVSTAT", "CSSTAT", "UOSSTAT", "PPSTAT", "SENSSTAT", "ITSTAT", "PER_ERROR")
MASS_TOL = 1e-3
MIN_NPSHA_M = 0.5
MIN_FT = 0.75
VAP_FRAC_TOL = 1e-4
NPSHA_NOTE = (
    "注意：Aspen 流股压力默认不含重力位差液柱静压（除非流程中建了带位差的管段模块）；"
    "若上游塔釜/罐最低液位到泵中心有高度差或吸入管阻力未体现，请用 --static-head-m / --suction-loss-m 补入后复核；"
    "若流股压力已含位差管段，请勿重复加。"
)

# ---------------------------------------------------------------------------
# Unit conversion helpers (Aspen IT calorie = 4.1868 J; see references/03)
# ---------------------------------------------------------------------------

PRESSURE_TO_BAR = {
    "bar": 1.0,
    "kpa": 0.01,
    "mpa": 10.0,
    "pa": 1e-5,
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
    "lb/hr": 0.45359237,
    "lb/sec": 1632.93,
    "lb/s": 1632.93,
    "ton/hr": 907.18474,  # US short ton in Aspen ENG unit set (NOT metric tonne)
    "tonne/hr": 1000.0,
    "t/hr": 1000.0,
}

MOLEFLOW_TO_KMOLH = {
    "kmol/hr": 1.0,
    "kmol/h": 1.0,
    "mol/hr": 0.001,
    "mol/sec": 3.6,
    "mol/s": 3.6,
    "lbmol/hr": 0.45359237,
    "lbmol/sec": 1632.93,
    "lbmol/s": 1632.93,
}

VOLFLOW_TO_LMIN = {
    "l/min": 1.0,
    "l/hr": 1.0 / 60.0,
    "l/sec": 60.0,
    "l/s": 60.0,
    "cum/hr": 1000.0 / 60.0,
    "cum/h": 1000.0 / 60.0,
    "m3/hr": 1000.0 / 60.0,
    "m3/h": 1000.0 / 60.0,
    "m3/sec": 60000.0,
    "m3/s": 60000.0,
    "cuft/hr": 0.47194744,
    "gal/min": 3.785411784,
    "gpm": 3.785411784,
}

HEAD_TO_M = {
    "m-kgf/kg": 1.0,
    "m": 1.0,
    "m-kgf/kgf": 1.0,
    "ft-lbf/lb": 0.3048,
    "ft-lbf/lbm": 0.3048,
    "ft": 0.3048,
    "j/kg": 1.0 / 9.80665,
    "kj/kg": 1000.0 / 9.80665,
}

U_TO_WM2K = {
    "cal/sec-sqcm-k": 41868.0,  # 4.1868 W/(cal/s) * 1e4 cm2/m2
    "cal/sec-cm2-k": 41868.0,
    "cal/s-cm2-k": 41868.0,
    "kcal/hr-sqm-k": 1.163,
    "kcal/hr-m2-k": 1.163,
    "kcal/hr-sqm-c": 1.163,
    "kcal/hr-m2-c": 1.163,
    "kcal/h-sqm-k": 1.163,
    "w/m2-k": 1.0,
    "w/sqm-k": 1.0,
    "watt/m2-k": 1.0,
    "watt/sqm-k": 1.0,
    "w/m2/c": 1.0,
    "btu/hr-sqft-f": 5.678263,
    "btu/hr-ft2-f": 5.678263,
}

AREA_TO_M2 = {
    "sqm": 1.0,
    "m2": 1.0,
    "sqft": 0.09290304,
    "ft2": 0.09290304,
    "sqcm": 1e-4,
    "cm2": 1e-4,
}

MOL_DENSITY_TO_KMOL_M3 = {
    "kmol/cum": 1.0,
    "kmol/m3": 1.0,
    "mol/cc": 1000.0,
    "mol/cm3": 1000.0,
    "mol/l": 1.0,
    "mol/liter": 1.0,
    "lbmol/cuft": 16.01846,
    "lbmol/ft3": 16.01846,
}


def _unit_key(unit: Any) -> str:
    return str(unit or "").strip().lower().replace(" ", "")


def _convert(value: Any, unit: Any, table: dict[str, float]) -> float | None:
    if value is None:
        return None
    try:
        v = float(value)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(v):
        return None
    factor = table.get(_unit_key(unit))
    if factor is None:
        return None
    return v * factor


def pressure_to_bar(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, PRESSURE_TO_BAR)


def massflow_to_kgh(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, MASSFLOW_TO_KGH)


def moleflow_to_kmolh(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, MOLEFLOW_TO_KMOLH)


def volflow_to_lmin(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, VOLFLOW_TO_LMIN)


def volflow_to_m3h(value: Any, unit: Any) -> float | None:
    lmin = volflow_to_lmin(value, unit)
    return None if lmin is None else lmin * 0.06


def head_to_m(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, HEAD_TO_M)


def u_to_wm2k(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, U_TO_WM2K)


def area_to_m2(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, AREA_TO_M2)


def mol_density_to_kmol_m3(value: Any, unit: Any) -> float | None:
    return _convert(value, unit, MOL_DENSITY_TO_KMOL_M3)


def temp_to_c(value: Any, unit: Any) -> float | None:
    if value is None:
        return None
    try:
        v = float(value)
    except (TypeError, ValueError):
        return None
    key = _unit_key(unit)
    if key in ("k", "kelvin", "degk"):
        return v - 273.15
    if key in ("f", "degf", "°f"):
        return (v - 32.0) * 5.0 / 9.0
    return v  # "C", "degc", "c" or unknown -> assume Celsius


# ---------------------------------------------------------------------------
# Pure-Python audit core
# ---------------------------------------------------------------------------

def _rel_err(a: float, b: float) -> float:
    denom = max(abs(a), abs(b))
    if denom < 1e-12:
        return 0.0
    return abs(a - b) / denom


def _stream_is_material(stream: dict[str, Any] | None) -> bool:
    if not stream:
        return False
    stype = str(stream.get("stream_type") or "MATERIAL").strip().upper()
    return stype not in ("HEAT", "WORK")


def _is_feed(stream: dict[str, Any]) -> bool:
    if stream.get("is_feed") is not None:
        return bool(stream["is_feed"])
    if "source" in stream:
        return not str(stream.get("source") or "").strip()
    return False


def _is_product(stream: dict[str, Any]) -> bool:
    if stream.get("is_product") is not None:
        return bool(stream["is_product"])
    if "destination" in stream:
        return not str(stream.get("destination") or "").strip()
    return False


def run_audit(
    data: dict[str, Any],
    stream_props: dict[str, dict[str, Any]] | None = None,
    liquid_head_m: float = 0.0,
    suction_loss_m: float = 0.0,
) -> dict[str, Any]:
    """Audit a flowsheet snapshot. Returns {"summary": ..., "findings": [...], "convergence": ...}."""
    blocks: dict[str, dict[str, Any]] = dict(data.get("blocks") or {})
    streams: dict[str, dict[str, Any]] = dict(data.get("streams") or {})
    raw_conns = data.get("connections") or []
    codes: dict[str, Any] = dict(data.get("codes") or {})
    run2_return = data.get("run2_return")

    findings: list[dict[str, Any]] = []

    def add(code: str, severity: str, target: str, message: str) -> None:
        findings.append({"code": code, "severity": severity, "target": target, "message": message})

    # ---- 1. Convergence (false-green / empty-model guard) -------------------
    block_statuses = {}
    for name, blk in blocks.items():
        st = blk.get("status") if isinstance(blk, dict) else None
        try:
            block_statuses[name] = int(st) if st is not None else None
        except (TypeError, ValueError):
            block_statuses[name] = None

    material_names = [n for n, s in streams.items() if _stream_is_material(s)]
    total_cells = len(material_names) * 3
    filled = 0
    for n in material_names:
        s = streams[n]
        for leaf in ("temp_c", "pres_bar", "mass_flow_kgh"):
            if s.get(leaf) is not None:
                filled += 1
    stream_coverage = (filled / total_cells) if total_cells else 1.0

    verdict = evaluate_run(codes, block_statuses, stream_coverage=stream_coverage, run_return=run2_return)
    if verdict["severity"] == "error":
        add("convergence", "error", "model", "；".join(verdict["reasons"]))
    elif verdict["severity"] == "empty":
        add("convergence", "error", "model", "；".join(verdict["reasons"]))
    elif verdict["severity"] == "warning":
        add("convergence", "warning", "model", "；".join(verdict["reasons"]))
    if len(material_names) == 0:
        add("no_material_streams", "warning", "model", "快照中没有物料流股（streams 为空或全是 HEAT/WORK）")

    # ---- 2. Material mass balance ------------------------------------------
    seen_conn: set[tuple[str, str, str]] = set()
    conns: list[dict[str, Any]] = []
    for c in raw_conns:
        blk = str(c.get("block") or "").strip()
        sid = str(c.get("stream") or "").strip()
        direction = str(c.get("direction") or "").strip().lower()
        if not blk or not sid or direction not in ("in", "out"):
            continue
        key = (blk, sid, direction)
        if key in seen_conn:
            continue
        seen_conn.add(key)
        conns.append({"block": blk, "stream": sid, "direction": direction, "side": c.get("side")})

    block_in: dict[str, list[tuple[str, float]]] = {}
    block_out: dict[str, list[tuple[str, float]]] = {}
    for c in conns:
        sid = c["stream"]
        st = streams.get(sid)
        if not _stream_is_material(st):
            continue  # HEAT / WORK streams carry no material mass
        m = st.get("mass_flow_kgh")
        if m is None:
            continue
        try:
            m_val = float(m)
        except (TypeError, ValueError):
            continue
        bucket = block_in if c["direction"] == "in" else block_out
        bucket.setdefault(c["block"], []).append((sid, m_val))

    for blk in sorted(set(block_in) | set(block_out)):
        ins = block_in.get(blk, [])
        outs = block_out.get(blk, [])
        if not ins or not outs:
            continue  # only judge blocks with at least one in and one out stream
        m_in = sum(v for _, v in ins)
        m_out = sum(v for _, v in outs)
        err = _rel_err(m_in, m_out)
        if err > MASS_TOL:
            add(
                "mass_balance",
                "error",
                blk,
                f"物料不闭合：进料 {m_in:.3f} kg/h vs 出料 {m_out:.3f} kg/h（相对误差 {err:.3%} > {MASS_TOL:.0%}）",
            )

    feed_streams = [n for n, s in streams.items() if _stream_is_material(s) and _is_feed(s)]
    product_streams = [n for n, s in streams.items() if _stream_is_material(s) and _is_product(s)]
    feed_vals = [float(streams[n]["mass_flow_kgh"]) for n in feed_streams if streams[n].get("mass_flow_kgh") is not None]
    product_vals = [float(streams[n]["mass_flow_kgh"]) for n in product_streams if streams[n].get("mass_flow_kgh") is not None]
    if feed_vals and product_vals:
        tot_in = sum(feed_vals)
        tot_out = sum(product_vals)
        err = _rel_err(tot_in, tot_out)
        if err > MASS_TOL:
            add(
                "global_mass_closure",
                "error",
                "flowsheet",
                f"全厂边界质量不闭合：{len(feed_vals)} 股进料合计 {tot_in:.3f} kg/h vs {len(product_vals)} 股产品合计 {tot_out:.3f} kg/h（相对误差 {err:.3%}）",
            )

    # ---- 3. Pump checks -----------------------------------------------------
    for name in sorted(blocks):
        blk = blocks[name]
        if not isinstance(blk, dict):
            continue
        btype = str(blk.get("block_type") or "").strip().lower()

        if btype == "pump":
            head_m = blk.get("head_m")
            power_kw = blk.get("power_kw")
            dp_bar = blk.get("delta_p_bar")
            neg = []
            if head_m is not None and float(head_m) < 0:
                neg.append(f"扬程 {float(head_m):.2f} m")
            if power_kw is not None and float(power_kw) < 0:
                neg.append(f"轴功率 {float(power_kw):.2f} kW")
            if dp_bar is not None and float(dp_bar) < 0:
                neg.append(f"压升 {float(dp_bar):.3f} bar")
            if neg:
                add(
                    "pump_reverse",
                    "error",
                    name,
                    "泵出现负值（" + "、".join(neg) + "）：很可能出口压力设得低于进口压力（压流向写反/小数点笔误），"
                    "或工艺上本应降压却误用了 Pump 块而不是 Valve（阀指定 P-OUT）。",
                )

            inlet = next(
                (c["stream"] for c in conns if c["block"] == name and c["direction"] == "in" and _stream_is_material(streams.get(c["stream"]))),
                None,
            )
            inlet_st = streams.get(inlet) if inlet else None

            eff = blk.get("eff")
            caveats = ["HEAD_CAL 仅块压升扬程，不含外管路 ΔZ 与 Σhf；选型总扬程应为 ΔZ+Δp/(ρg)+Σhf 并留裕量"]
            if blk.get("flow_m3h") is not None:
                caveats.append(f"块 VFLOW 流量 {float(blk['flow_m3h']):.2f} m³/h（Aspen 常以 l/min 存储，×0.06 换算）")
            if eff is not None:
                caveats.append(f"CEFF={float(eff):.3f} 为指定常数效率而非样本曲线效率，轴功率只是粗估")
            caveats.append("Aspen 不会替你选具体泵型号：须拿设计 Q/H 对照厂家样本 H-Q、效率、NPSHr 曲线并保证 NPSHa > NPSHr + 余量")
            add("pump_selection_caveats", "info", name, "；".join(caveats))

            if inlet_st is None:
                add("pump_no_inlet", "warning", name, "未找到泵进口物料流股连接（connections 缺失或不完整），无法做汽蚀与相态检查")
                continue

            vap = inlet_st.get("vap_frac")
            two_phase = False
            if vap is None:
                add(
                    "pump_vap_frac_unknown",
                    "warning",
                    name,
                    f"泵进口流股 {inlet} 未取得汽化率 vap_frac：若按液相继续估算功率/NPSHa，必须在报告中注明“相态未确认，按液相估算”。",
                )
            else:
                try:
                    vap_f = float(vap)
                except (TypeError, ValueError):
                    vap_f = None
                if vap_f is not None and vap_f > VAP_FRAC_TOL:
                    two_phase = True
                    add(
                        "pump_two_phase",
                        "warning",
                        name,
                        f"泵进口流股 {inlet} 汽化率 {vap_f:.5f} > {VAP_FRAC_TOL}：两相进口，不能用单相离心泵扬程/功率/NPSHa 公式（混合密度不是液相密度），"
                        "先解决进泵前闪蒸（提高吸入压力、降低进料温度、减少泵前节流）。",
                    )

            if two_phase:
                continue

            p_in = inlet_st.get("pres_bar")
            pv = blk.get("pv_bar")
            if pv is None:
                pv = inlet_st.get("pv_bar")
            rho = blk.get("rho_liq_kgm3")
            if rho is None:
                m = inlet_st.get("mass_flow_kgh")
                vlmin = inlet_st.get("volume_flow_lmin")
                if m is not None and vlmin is not None and float(vlmin) > 0:
                    rho = float(m) / (float(vlmin) * 0.06)  # kg/h / (m3/h) = kg/m3
            if p_in is None or pv is None or rho is None:
                missing = []
                if p_in is None:
                    missing.append("进口压力 pres_bar")
                if pv is None:
                    missing.append("入口温度下的饱和蒸气压 PBUB（需在 Property Sets 中添加 PBUB 并重跑模型）")
                if rho is None:
                    missing.append("液相密度（rho_liq_kgm3 或 流股 mass_flow_kgh/volume_flow_lmin）")
                add("pump_npsha_unknown", "warning", name, "NPSHa 无法计算，缺少：" + "、".join(missing))
                continue

            try:
                npsha = (float(p_in) - float(pv)) * 1e5 / (float(rho) * 9.80665) + float(liquid_head_m) - float(suction_loss_m)
            except (TypeError, ValueError):
                add("pump_npsha_unknown", "warning", name, "NPSHa 输入数值非法，无法计算")
                continue

            basis = (
                f"NPSHa ≈ {npsha:.2f} m（ρ={float(rho):.1f} kg/m³, p_in={float(p_in):.3f} bar, p_v={float(pv):.3f} bar, "
                f"补入液柱 {float(liquid_head_m):.2f} m, 扣吸入损失 {float(suction_loss_m):.2f} m）"
            )
            if npsha < MIN_NPSHA_M:
                add(
                    "pump_low_npsha",
                    "warning",
                    name,
                    f"{basis} < {MIN_NPSHA_M} m：低 NPSHa / 泡点进料物理警报（易汽蚀），或尚未补入重力位差液柱。{NPSHA_NOTE}",
                )
            else:
                add(
                    "pump_npsha",
                    "info",
                    name,
                    f"{basis} ≥ {MIN_NPSHA_M} m（按当前输入估算）。{NPSHA_NOTE}",
                )

        elif btype == "heatx":
            duty_kw = blk.get("duty_kw")
            area = blk.get("area_m2")
            u = blk.get("u_design_wm2k")
            lmted = blk.get("lmted_c")
            f_factor = blk.get("f_factor")
            f_eff = 1.0 if f_factor is None else float(f_factor)

            if duty_kw is not None and area is not None and u is not None and lmted is not None:
                implied_kw = float(area) * float(u) * float(lmted) * f_eff / 1000.0
                denom = max(abs(float(duty_kw)), 1e-6)
                if abs(implied_kw - abs(float(duty_kw))) / denom < 0.01:
                    add(
                        "hx_circular_area",
                        "warning",
                        name,
                        f"简捷 HeatX 面积 {float(area):.2f} m² 正好等于 Q/(U输入·LMTD·F)（{implied_kw:.2f} kW vs 热负荷 {abs(float(duty_kw)):.2f} kW，"
                        f"U输入={float(u):.1f} W/(m²·K)）：属于循环论证，不能把 HX_AREAC2 直接当换热器设计/选型结果；"
                        "应自算 K（管壳侧膜系数+污垢热阻+壁厚热阻）求需求面积并校核允许压降。",
                    )

            if f_factor is not None and float(f_factor) < MIN_FT:
                add(
                    "hx_low_ft",
                    "warning",
                    name,
                    f"温差校正因子 F_t={float(f_factor):.3f} < {MIN_FT}：工程上一般要求 ≥0.75，应增加壳程串联数或调整流道布置。",
                )
            elif f_factor is not None and abs(float(f_factor) - 1.0) < 1e-9:
                add(
                    "hx_ft_one",
                    "info",
                    name,
                    "F_t=1.0 是纯逆流/简捷模型默认值；实际多管程管壳式换热器手算面积须乘 F_t(<1)，F_t=0.85 就会比 Aspen 面积大约 18%。",
                )

            hot_in_c = blk.get("hot_in_c")
            cold_out_c = blk.get("cold_out_c")
            if hot_in_c is not None and cold_out_c is not None and float(cold_out_c) >= float(hot_in_c):
                add(
                    "hx_temp_cross",
                    "warning",
                    name,
                    f"温度交叉：冷流出口 {float(cold_out_c):.2f} ℃ ≥ 热流进口 {float(hot_in_c):.2f} ℃（无相变显热换热不成立，应检查温度规格或流量分配）。",
                )
            cold_in_c = blk.get("cold_in_c")
            hot_out_c = blk.get("hot_out_c")
            if cold_in_c is not None and hot_out_c is not None and float(hot_out_c) <= float(cold_in_c):
                add(
                    "hx_temp_cross",
                    "warning",
                    name,
                    f"温度交叉：热流出口 {float(hot_out_c):.2f} ℃ ≤ 冷流进口 {float(cold_in_c):.2f} ℃（无相变显热换热不成立，应检查温度规格或流量分配）。",
                )

            if stream_props:
                side_streams = []
                for key in ("hot_in", "cold_in"):
                    sid = blk.get(key)
                    if sid is None:
                        # fall back to inlet connections
                        continue
                    side_streams.append(sid)
                if not side_streams:
                    side_streams = [c["stream"] for c in conns if c["block"] == name and c["direction"] == "in"]
                for sid in side_streams:
                    props = stream_props.get(sid)
                    if not props:
                        add(
                            "hx_props_missing",
                            "warning",
                            name,
                            f"流股 {sid} 没有物性记录：默认数据树不导出 cp/导热/粘度，需在 Property Sets 添加 CPMX/VISC/导热属性并重跑模型（结果摘要表加列无效）。",
                        )
                        continue
                    missing = [k for k in ("cp_jkgk", "k_wmk", "viscosity_cp") if props.get(k) is None]
                    if missing:
                        add(
                            "hx_props_missing",
                            "warning",
                            name,
                            f"流股 {sid} 缺少物性字段 {', '.join(missing)}（不允许用默认值静默替代；需在 Property Sets 补充并重跑）。",
                        )

        elif btype == "heater":
            add(
                "heater_utility_side",
                "info",
                name,
                "Heater 只有一股工艺物料进出，另一侧为公用工程（HEAT 热流股不计入物料质量平衡）；"
                "蒸汽/冷却水用量按 |Q|/Δh 焓差估算，不能用工艺流体流量代替。",
            )

    summary = {
        "errors": sum(1 for f in findings if f["severity"] == "error"),
        "warnings": sum(1 for f in findings if f["severity"] == "warning"),
        "infos": sum(1 for f in findings if f["severity"] == "info"),
        "blocks": len(blocks),
        "material_streams": len(material_names),
        "stream_value_coverage": round(stream_coverage, 4),
    }
    return {"summary": summary, "convergence": verdict, "findings": findings}


# ---------------------------------------------------------------------------
# Self-test (pure Python, no Aspen / pywin32 needed)
# ---------------------------------------------------------------------------

def self_test() -> None:
    # -- unit conversions -----------------------------------------------------
    assert abs((pressure_to_bar(101.325, "kPa") or 0) - 1.01325) < 1e-9
    assert pressure_to_bar(1.0, "unknown") is None
    assert abs((massflow_to_kgh(1.0, "ton/hr") or 0) - 907.18474) < 1e-6, "Eng ton/hr is a US short ton"
    assert abs((massflow_to_kgh(1.0, "lb/hr") or 0) - 0.45359237) < 1e-9
    assert abs((volflow_to_lmin(1.0, "cum/hr") or 0) - 1000 / 60) < 1e-9
    assert abs((volflow_to_m3h(465.04, "l/min") or 0) - 27.9024) < 1e-4
    assert abs((head_to_m(1.0, "ft-lbf/lb") or 0) - 0.3048) < 1e-12
    assert abs((u_to_wm2k(0.0203019, "cal/sec-sqcm-K") or 0) - 850.0) < 0.05
    assert abs((u_to_wm2k(1.0, "kcal/hr-sqm-K") or 0) - 1.163) < 1e-12
    assert abs((area_to_m2(1.0, "sqft") or 0) - 0.09290304) < 1e-12
    assert abs((mol_density_to_kmol_m3(0.0085, "mol/cc") or 0) - 8.5) < 1e-12
    assert abs((temp_to_c(298.15, "K") or 0) - 25.0) < 1e-9
    assert abs((temp_to_c(52.29, "C") or 0) - 52.29) < 1e-12
    assert abs((duty_to_kw(1.0, "cal/sec") or 0) - 0.0041868) < 1e-12

    def base_data():
        return {
            "codes": {"CVSTAT": 0, "CSSTAT": 2, "PPSTAT": 2},
            "run2_return": True,
            "blocks": {
                "P0101": {
                    "block_type": "Pump", "status": 0, "head_m": 12.7, "power_kw": 1.5, "delta_p_bar": 0.5,
                    "flow_m3h": 28.0, "eff": 0.56, "rho_liq_kgm3": 850.0,
                },
                "EX0101": {
                    "block_type": "HeatX", "status": 0, "duty_kw": 1183.95, "area_m2": 26.64,
                    "u_design_wm2k": 850.0, "lmted_c": 52.29, "f_factor": 1.0,
                    "hot_in": "S0102", "hot_out": "S0103", "cold_in": "S0104", "cold_out": "S0105",
                    "hot_in_c": 140.0, "hot_out_c": 90.0, "cold_in_c": 30.0, "cold_out_c": 70.0,
                },
                "H0101": {"block_type": "Heater", "status": 0, "duty_kw": 500.0},
                "T0201": {"block_type": "RadFrac", "status": 2, "message": "PHASE STABILITY CHECK"},
            },
            "streams": {
                "S0101": {"stream_type": "MATERIAL", "temp_c": 35.0, "pres_bar": 2.0, "mass_flow_kgh": 100000.0,
                          "vap_frac": 0.0, "volume_flow_lmin": 2000.0, "pv_bar": 0.06, "source": None, "destination": "P0101"},
                "S0102": {"stream_type": "MATERIAL", "temp_c": 80.0, "pres_bar": 2.5, "mass_flow_kgh": 100000.0,
                          "vap_frac": 0.0, "source": "P0101", "destination": "EX0101"},
                "S0103": {"stream_type": "MATERIAL", "temp_c": 90.0, "pres_bar": 2.4, "mass_flow_kgh": 100000.0,
                          "source": "EX0101", "destination": "T0201"},
                "S0104": {"stream_type": "MATERIAL", "temp_c": 30.0, "pres_bar": 3.0, "mass_flow_kgh": 50000.0,
                          "source": None, "destination": "EX0101"},
                "S0105": {"stream_type": "MATERIAL", "temp_c": 70.0, "pres_bar": 2.9, "mass_flow_kgh": 50000.0,
                          "source": "EX0101", "destination": "H0101"},
                "S0106": {"stream_type": "MATERIAL", "temp_c": 75.0, "pres_bar": 2.8, "mass_flow_kgh": 50000.0,
                          "source": "H0101", "destination": "T0201"},
                "S0107": {"stream_type": "MATERIAL", "temp_c": 110.0, "pres_bar": 2.0, "mass_flow_kgh": 100000.0,
                          "source": "T0201", "destination": None},
                "S0108": {"stream_type": "MATERIAL", "temp_c": 115.0, "pres_bar": 2.1, "mass_flow_kgh": 50000.0,
                          "source": "T0201", "destination": None},
                "QH0101": {"stream_type": "HEAT", "temp_c": 150.0, "pres_bar": 5.0, "mass_flow_kgh": 1234.5,
                           "source": "H0101", "destination": None},
            },
            "connections": [
                {"block": "P0101", "stream": "S0101", "direction": "in"},
                {"block": "P0101", "stream": "S0102", "direction": "out"},
                {"block": "EX0101", "stream": "S0102", "direction": "in", "side": "hot"},
                {"block": "EX0101", "stream": "S0103", "direction": "out", "side": "hot"},
                {"block": "EX0101", "stream": "S0104", "direction": "in", "side": "cold"},
                {"block": "EX0101", "stream": "S0105", "direction": "out", "side": "cold"},
                {"block": "H0101", "stream": "S0105", "direction": "in"},
                {"block": "H0101", "stream": "S0106", "direction": "out"},
                {"block": "T0201", "stream": "S0103", "direction": "in"},
                {"block": "T0201", "stream": "S0106", "direction": "in"},
                {"block": "T0201", "stream": "S0107", "direction": "out"},
                {"block": "T0201", "stream": "S0108", "direction": "out"},
            ],
        }

    def codes_of(report):
        return [f["code"] for f in report["findings"]]

    # -- 1. Clean-ish baseline: convergence warning (T0201 status 2), no mass errors, circular HX flagged
    rep = run_audit(base_data())
    assert rep["summary"]["errors"] == 0, rep["findings"]
    assert "convergence" in codes_of(rep) and rep["convergence"]["severity"] == "warning"
    assert "hx_circular_area" in codes_of(rep), codes_of(rep)
    assert "pump_selection_caveats" in codes_of(rep)
    assert "heater_utility_side" in codes_of(rep)
    # HEAT stream QH0101 has a mass_flow_kgh number but MUST NOT be counted in any balance
    assert "global_mass_closure" not in codes_of(rep), codes_of(rep)

    # -- 2. Empty / unrun model must never be "0 errors"
    d = base_data()
    d["codes"] = {k: None for k in d["codes"]}
    d["run2_return"] = None
    for b in d["blocks"].values():
        b["status"] = None
    for s in d["streams"].values():
        for f in ("temp_c", "pres_bar", "mass_flow_kgh"):
            s[f] = None
    rep = run_audit(d)
    assert rep["convergence"]["severity"] == "empty" and rep["summary"]["errors"] >= 1, rep["convergence"]

    # -- 3. Run2 returned False
    d = base_data()
    d["run2_return"] = False
    d["blocks"]["P0101"]["status"] = None
    rep = run_audit(d)
    assert any(f["code"] == "convergence" and f["severity"] == "error" for f in rep["findings"])

    # -- 4. Block mass imbalance caught; small round-off tolerated
    d = base_data()
    d["streams"]["S0107"]["mass_flow_kgh"] = 95000.0
    d["streams"]["S0103"]["mass_flow_kgh"] = 100000.0
    d["streams"]["S0106"]["mass_flow_kgh"] = 50000.0
    rep = run_audit(d)
    assert any(f["code"] == "mass_balance" and f["target"] == "T0201" for f in rep["findings"]), codes_of(rep)
    assert any(f["code"] == "global_mass_closure" for f in rep["findings"]), codes_of(rep)

    d = base_data()
    d["streams"]["S0107"]["mass_flow_kgh"] = 99950.0  # 0.05% within 1e-3
    rep = run_audit(d)
    assert not any(f["code"] == "mass_balance" for f in rep["findings"])
    assert not any(f["code"] == "global_mass_closure" for f in rep["findings"])

    # -- 5. Pump: reversed head / negative power
    d = base_data()
    d["blocks"]["P0101"].update({"head_m": -85.8, "power_kw": -3.41, "delta_p_bar": -0.70})
    rep = run_audit(d)
    assert any(f["code"] == "pump_reverse" and f["severity"] == "error" for f in rep["findings"]), codes_of(rep)

    # -- 6. Pump: two-phase inlet -> refuse NPSHa (no pump_npsha / pump_low_npsha finding)
    d = base_data()
    d["streams"]["S0101"]["vap_frac"] = 0.02
    rep = run_audit(d)
    assert any(f["code"] == "pump_two_phase" for f in rep["findings"])
    assert not any(f["code"] in ("pump_npsha", "pump_low_npsha") for f in rep["findings"]), codes_of(rep)

    # -- 7. Pump: unknown vap_frac warns but still notes liquid assumption
    d = base_data()
    d["streams"]["S0101"]["vap_frac"] = None
    rep = run_audit(d)
    assert any(f["code"] == "pump_vap_frac_unknown" for f in rep["findings"])

    # -- 8. Pump: missing PBUB -> unknown
    d = base_data()
    d["streams"]["S0101"]["pv_bar"] = None
    rep = run_audit(d)
    assert any(f["code"] == "pump_npsha_unknown" and "PBUB" in f["message"] for f in rep["findings"]), codes_of(rep)

    # -- 9. Pump NPSHa formula & low-NPSHa alarm + static head supplement
    d = base_data()
    d["streams"]["S0101"].update({"pres_bar": 0.80, "pv_bar": 0.80, "mass_flow_kgh": 100000.0, "volume_flow_lmin": 2000.0})
    d["blocks"]["P0101"]["rho_liq_kgm3"] = 800.0
    rep = run_audit(d)
    low = [f for f in rep["findings"] if f["code"] == "pump_low_npsha"]
    assert low and low[0]["target"] == "P0101", codes_of(rep)
    rep = run_audit(d, liquid_head_m=8.0, suction_loss_m=1.5)
    assert not any(f["code"] == "pump_low_npsha" for f in rep["findings"]), codes_of(rep)
    info = [f for f in rep["findings"] if f["code"] == "pump_npsha"]
    assert info and "6.50 m" in info[0]["message"], info

    d = base_data()
    d["streams"]["S0101"].update({"pres_bar": 2.0, "pv_bar": 1.0, "mass_flow_kgh": 100000.0, "volume_flow_lmin": 1666.6667})
    d["blocks"]["P0101"]["rho_liq_kgm3"] = None  # derive rho from m/V: 100000 / (1666.6667*0.06) = 1000 kg/m3
    rep = run_audit(d, liquid_head_m=2.0, suction_loss_m=0.5)
    info = [f for f in rep["findings"] if f["code"] == "pump_npsha"]
    assert info and "11.70 m" in info[0]["message"], info  # 10.197 + 2 - 0.5

    # -- 10. HeatX: non-circular area not flagged; low F_t; temperature cross
    d = base_data()
    d["blocks"]["EX0101"]["area_m2"] = 50.0  # implied 50*850*52.29/1000 = 2222 kW != 1183.95
    rep = run_audit(d)
    assert not any(f["code"] == "hx_circular_area" for f in rep["findings"])
    d["blocks"]["EX0101"]["f_factor"] = 0.6
    rep = run_audit(d)
    assert any(f["code"] == "hx_low_ft" for f in rep["findings"])
    d = base_data()
    d["blocks"]["EX0101"]["cold_out_c"] = 145.0
    rep = run_audit(d)
    assert any(f["code"] == "hx_temp_cross" for f in rep["findings"])
    d = base_data()
    d["blocks"]["EX0101"]["hot_out_c"] = 28.0  # hot_out <= cold_in (30)
    rep = run_audit(d)
    assert any(f["code"] == "hx_temp_cross" for f in rep["findings"])

    # -- 11. HeatX stream_props completeness (cp / k / viscosity)
    d = base_data()
    props = {
        "S0102": {"cp_jkgk": 2200.0, "k_wmk": 0.12, "viscosity_cp": 0.45},
        "S0104": {"cp_jkgk": 4180.0, "k_wmk": 0.60, "viscosity_cp": None},
    }
    rep = run_audit(d, stream_props=props)
    miss = [f for f in rep["findings"] if f["code"] == "hx_props_missing"]
    assert len(miss) == 1 and "S0104" in miss[0]["message"] and "viscosity_cp" in miss[0]["message"], miss
    props["S0104"]["viscosity_cp"] = 0.8
    rep = run_audit(d, stream_props=props)
    assert not any(f["code"] == "hx_props_missing" for f in rep["findings"])

    # -- 12. Connection dedupe: duplicated connection rows must not double-count flow
    d = base_data()
    d["connections"] = d["connections"] + [dict(c) for c in d["connections"]]
    rep = run_audit(d)
    assert not any(f["code"] == "mass_balance" for f in rep["findings"]), codes_of(rep)

    print("SELF-TEST PASSED: aspen_flowsheet_audit.py (unit conversions, convergence guard, mass balance, pump NPSHa, HeatX checks)")


# ---------------------------------------------------------------------------
# Live COM extraction layer (Windows + Aspen Plus, imported lazily)
# ---------------------------------------------------------------------------

def _tree_root(doc):
    """Apwn.Document (IHapp) has no FindNode(); the data tree root is doc.Tree."""
    try:
        tree = doc.Tree
        if tree is not None:
            return tree
    except Exception:
        pass
    return doc


def _val_unit(root, path: str) -> tuple[Any, str]:
    """Return (leaf value, unit string) from the tree root. Containers (Elements.Count>0) -> (None, '')."""
    try:
        node = root.FindNode(path)
        if node is None:
            return None, ""
        try:
            els = node.Elements
            if els is not None and int(els.Count) > 0:
                return None, ""
        except Exception:
            pass  # leaf node: .Elements raises 2010 "leaf node operation on a list node"
        v = node.Value
        try:
            u = node.UnitString
            u = u() if callable(u) else u
        except Exception:
            u = ""
        return v, str(u or "")
    except Exception:
        return None, ""


def _str_val(root, path: str) -> str | None:
    v, _ = _val_unit(root, path)
    if v is None:
        return None
    s = str(v).strip()
    return s or None


def _to_float(v: Any) -> float | None:
    try:
        if v is None:
            return None
        f = float(v)
        return f if math.isfinite(f) else None
    except (TypeError, ValueError):
        return None


def _to_int(v: Any) -> int | None:
    try:
        return int(v) if v is not None else None
    except (TypeError, ValueError):
        return None


def extract_from_aspen(file_path: str | None, attach_path: str | None, run_model: bool) -> dict[str, Any]:
    """Open / attach an Aspen Plus model and extract the audit snapshot dict."""
    try:
        import pythoncom
        import win32com.client as win32
    except ImportError as exc:  # pragma: no cover - Windows only
        raise SystemExit("Live audit requires Windows + Microsoft Aspen Plus + pywin32 (pip install pywin32).") from exc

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
                doc.SuppressDialogs = True  # OK before InitFromArchive2 (Visible is NOT: raises 2002 before open)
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
            # Aspen Plus 41.x returns None on a successful Run2(); only explicit False is a failure.
            run2_return = None if ret is None else bool(ret)

        codes: dict[str, int | None] = {}
        for code in RUN_STATUS_CODES:
            codes[code] = _to_int(_val_unit(root, rf"\Data\Results Summary\Run-Status\Output\{code}")[0])

        # ---- streams ---------------------------------------------------------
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
            vol_lmin = volflow_to_lmin(_to_float(v), u)

            pv_bar = None
            if stype == "MATERIAL":
                # PBUB path differs by version: V12+ ...\MIXED\TOTAL, V11 ...\MIXED\LIQUID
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
                "volume_flow_lmin": vol_lmin,
                "pv_bar": pv_bar,
                "source": _str_val(root, out + r"\SOURCE"),
                "destination": _str_val(root, out + r"\DESTINATION"),
            }

        # ---- blocks ----------------------------------------------------------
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
            entry: dict[str, Any] = {"block_type": btype, "status": _to_int(_val_unit(root, out + r"\BLKSTAT")[0])}
            if entry["status"] not in (0, None):
                msg = _str_val(root, out + r"\BLKMSG")
                entry["message"] = msg or ""
            bt = btype.lower()

            if bt == "pump":
                v, u = _val_unit(root, out + r"\HEAD_CAL")
                entry["head_m"] = head_to_m(_to_float(v), u)
                v, u = _val_unit(root, out + r"\BRAKE_POWER")
                entry["power_kw"] = duty_to_kw(_to_float(v), u)
                v, u = _val_unit(root, out + r"\VFLOW")
                entry["flow_m3h"] = volflow_to_m3h(_to_float(v), u)
                v, u = _val_unit(root, out + r"\IN_PRES")
                entry["delta_p_bar"] = pressure_to_bar(_to_float(v), u)  # IN_PRES is dP, not inlet pressure
                entry["eff"] = _to_float(_val_unit(root, out + r"\CEFF")[0])
                v, u = _val_unit(root, out + r"\RHO_LIQ")
                rho_mol = mol_density_to_kmol_m3(_to_float(v), u)
                mw = _to_float(_val_unit(root, out + r"\MW_LIQ")[0])
                entry["rho_liq_kgm3"] = rho_mol * mw if (rho_mol is not None and mw is not None) else None

            elif bt == "heatx":
                v, u = _val_unit(root, out + r"\HX_DUTY")
                entry["duty_kw"] = duty_to_kw(_to_float(v), u)
                v, u = _val_unit(root, out + r"\HX_AREAC2")
                entry["area_m2"] = area_to_m2(_to_float(v), u)
                v, u = _val_unit(root, out + r"\HX_DTLM")
                entry["lmted_c"] = _to_float(v)
                entry["f_factor"] = _to_float(_val_unit(root, out + r"\HX_FMTD")[0])
                v, u = _val_unit(root, out + r"\HX_UAVD")
                entry["u_design_wm2k"] = u_to_wm2k(_to_float(v), u)
                hot_in = _str_val(root, out + r"\HOTIN")
                hot_out = _str_val(root, out + r"\HOTOUT")
                cold_in = _str_val(root, out + r"\COLDIN")
                cold_out = _str_val(root, out + r"\COLDOUT")
                entry.update({"hot_in": hot_in, "hot_out": hot_out, "cold_in": cold_in, "cold_out": cold_out})
                for field, sid in (("hot_in_c", hot_in), ("hot_out_c", hot_out), ("cold_in_c", cold_in), ("cold_out_c", cold_out)):
                    st = streams.get(sid) if sid else None
                    entry[field] = st.get("temp_c") if st else None

            elif bt == "heater":
                v, u = _val_unit(root, out + r"\QCALC")
                entry["duty_kw"] = duty_to_kw(_to_float(v), u)

            blocks[b] = entry

        # ---- connections (dedupe by block, stream, direction) ----------------
        conns: list[dict[str, Any]] = []
        index: dict[tuple[str, str, str], dict[str, Any]] = {}

        def add_conn(block: str, sid: str, direction: str, side: str | None = None) -> None:
            key = (block, sid, direction)
            if key in index:
                if side and not index[key].get("side"):
                    index[key]["side"] = side
                return
            c = {"block": block, "stream": sid, "direction": direction}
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
                ("hot_in", "in", "hot"),
                ("hot_out", "out", "hot"),
                ("cold_in", "in", "cold"),
                ("cold_out", "out", "cold"),
            ):
                sid = blk.get(key)
                if sid:
                    add_conn(b, sid, direction, side)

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
            try:
                doc.SuppressDialogs = True
            except Exception:
                pass
            try:
                doc.Saved = True  # avoid invisible "Save changes?" modal hanging Quit()
            except Exception:
                pass
            try:
                doc.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Aspen Plus flowsheet audit: convergence, mass closure, pump NPSHa/phase sanity, HeatX circular-area & temperature cross."
    )
    parser.add_argument("--file", help="Model path (.bkp/.bkpz via InitFromArchive2; .apw/.apwz via Open) in a fresh instance")
    parser.add_argument("--attach", help="Attach to an already-open Aspen model by full path (read-only, never Quit, refuses --run)")
    parser.add_argument("--run", action="store_true", help="Reinit and Run2 once before extraction (only with --file)")
    parser.add_argument("--json", "--input-json", dest="json_in", help="Offline audit: read data JSON previously saved with --dump")
    parser.add_argument("--dump", help="With --file/--attach: save the extracted snapshot JSON to this path")
    parser.add_argument("--out", help="Write the audit report JSON to this path")
    parser.add_argument("--static-head-m", type=float, default=0.0, help="Liquid column height from upstream lowest level to pump center (m)")
    parser.add_argument("--suction-loss-m", type=float, default=0.0, help="Suction pipe friction loss expressed in metres of liquid")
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

    report = run_audit(
        data,
        stream_props=data.get("stream_props"),
        liquid_head_m=args.static_head_m,
        suction_loss_m=args.suction_loss_m,
    )
    report["model_path"] = data.get("model_path")

    if args.out:
        Path(args.out).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    s = report["summary"]
    print(
        f"SUMMARY: errors={s['errors']} warnings={s['warnings']} infos={s['infos']} "
        f"blocks={s['blocks']} material_streams={s['material_streams']} coverage={s['stream_value_coverage']:.1%}"
    )
    for f in report["findings"]:
        print(f"[{f['severity'].upper():7s}] {f['code']} @ {f['target']}: {f['message']}")
    if args.out:
        print(f"Audit report saved to {args.out}")

    return 2 if s["errors"] > 0 else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)