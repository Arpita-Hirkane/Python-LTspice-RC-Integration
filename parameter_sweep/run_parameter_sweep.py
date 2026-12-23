"""Automated RC Parameter Sweep & Sensitivity Analysis using PyLTSpice 6.0.1.

Strictly operates on ONE existing RC schematic (RC_Step_Lowpass_Clean.asc):
- Copies the original schematic into a temporary directory.
- Generates a base SPICE netlist using LTspice.create_netlist().
- Uses SpiceEditor(), set_component_value(), set_component_parameters() (when
  configured), and SimRunner() to sweep R1, C1, or R1 x C1 combinations.
- Never modifies or overwrites the original schematic or previous run outputs.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import itertools
import json
import math
import re
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PyLTSpice import LTspice, RawRead, SimRunner, SpiceEditor
from spicelib.utils.float_unit import format_eng, scan_eng


HERE = Path(__file__).resolve().parent
DEFAULT_CONFIG_PATH = HERE / "parameter_sweep_config.json"


# ---------------------------------------------------------------------------
# Utility helpers
# ---------------------------------------------------------------------------

def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def parse_eng_value(value: str | float | int) -> float:
    """Parse engineering-notation component values (including 'u' and 'µ')."""
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace("µ", "u").replace("μ", "u")
    return float(scan_eng(text))


def format_component_str(value: float | str) -> str:
    """Return a clean SPICE-safe ASCII engineering string for a component value."""
    if isinstance(value, str):
        cleaned = value.strip().replace("µ", "u").replace("μ", "u")
        # Validate parseability without changing user's preferred notation.
        parse_eng_value(cleaned)
        return cleaned
    return format_eng(float(value)).replace("µ", "u").replace("μ", "u")


def sanitize_token(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", text.replace("µ", "u").replace("μ", "u"))


def safe_pct_deviation(new_value: float | None, baseline_value: float | None) -> float | None:
    """Compute ((new - baseline) / baseline) * 100 safely."""
    if new_value is None or baseline_value is None:
        return None
    if not (math.isfinite(new_value) and math.isfinite(baseline_value)):
        return None
    if baseline_value == 0.0:
        return None
    return ((new_value - baseline_value) / baseline_value) * 100.0


def safe_sensitivity(metric_dev_pct: float | None, param_dev_pct: float | None) -> float | None:
    """Finite-difference normalized sensitivity: (% change metric) / (% change param)."""
    if metric_dev_pct is None or param_dev_pct is None:
        return None
    if not (math.isfinite(metric_dev_pct) and math.isfinite(param_dev_pct)):
        return None
    if param_dev_pct == 0.0:
        return None
    return metric_dev_pct / param_dev_pct


def safe_float(val: Any) -> float | None:
    if val is None:
        return None
    try:
        f = float(val)
    except (TypeError, ValueError):
        return None
    return f if math.isfinite(f) else None


def resolve_sweep_values(section: dict[str, Any], key_values: str = "values", key_range: str = "range") -> list[str]:
    """Resolve a sweep list from either an explicit list or a start/stop/count/scale range."""
    if key_values in section and section[key_values]:
        return [format_component_str(v) for v in section[key_values]]

    if key_range in section and section[key_range]:
        spec = section[key_range]
        start = parse_eng_value(spec["start"])
        stop = parse_eng_value(spec["stop"])
        count = int(spec["count"])
        scale = str(spec.get("scale", "linear")).lower()
        if count < 1:
            raise ValueError(f"Range count must be >= 1, got {count}")
        if count == 1:
            return [format_component_str(start)]
        if scale == "log":
            if start <= 0 or stop <= 0:
                raise ValueError("Log scale range requires positive start and stop values.")
            pts = np.geomspace(start, stop, count)
        elif scale == "linear":
            pts = np.linspace(start, stop, count)
        else:
            raise ValueError(f"Unsupported range scale: {scale!r} (expected 'linear' or 'log')")
        return [format_component_str(float(p)) for p in pts]

    raise ValueError(f"Sweep section missing {key_values!r} or {key_range!r}: {section}")


def build_sweep_plan(config: dict[str, Any], mode: str) -> tuple[list[dict[str, Any]], bool]:
    """Return list of (R, C) sweep configurations and whether an extra baseline run is needed."""
    comps = config["components"]
    r_base_str = format_component_str(comps["resistor"]["baseline"])
    c_base_str = format_component_str(comps["capacitor"]["baseline"])
    r_base_ohm = parse_eng_value(r_base_str)
    c_base_f = parse_eng_value(c_base_str)

    sweeps = config["sweeps"]
    max_sims = int(config.get("max_simulations", 25))
    pairs: list[tuple[str, str]] = []

    if mode == "resistor":
        r_vals = resolve_sweep_values(sweeps["resistor"])
        pairs = [(r_val, c_base_str) for r_val in r_vals]
    elif mode == "capacitor":
        c_vals = resolve_sweep_values(sweeps["capacitor"])
        pairs = [(r_base_str, c_val) for c_val in c_vals]
    elif mode == "combined":
        comb = sweeps.get("combined", {})
        if comb.get("resistor_values") or comb.get("resistor_range"):
            r_vals = resolve_sweep_values(comb, "resistor_values", "resistor_range")
        else:
            r_vals = resolve_sweep_values(sweeps["resistor"])
        if comb.get("capacitor_values") or comb.get("capacitor_range"):
            c_vals = resolve_sweep_values(comb, "capacitor_values", "capacitor_range")
        else:
            c_vals = resolve_sweep_values(sweeps["capacitor"])
        pairs = list(itertools.product(r_vals, c_vals))
    else:
        raise ValueError(f"Unsupported sweep mode: {mode!r}")

    if len(pairs) > max_sims:
        raise ValueError(
            f"Sweep mode {mode!r} generates {len(pairs)} simulations, exceeding max_simulations={max_sims}. "
            f"Reduce sweep points or increase max_simulations in config."
        )

    plan: list[dict[str, Any]] = []
    has_baseline = False
    for idx, (r_str, c_str) in enumerate(pairs, start=1):
        r_val = parse_eng_value(r_str)
        c_val = parse_eng_value(c_str)
        is_base = math.isclose(r_val, r_base_ohm, rel_tol=1e-9, abs_tol=1e-18) and math.isclose(
            c_val, c_base_f, rel_tol=1e-9, abs_tol=1e-24
        )
        if is_base:
            has_baseline = True
        plan.append(
            {
                "index": idx,
                "sim_id": f"sim_{idx:03d}_{comps['resistor']['name']}_{sanitize_token(r_str)}_{comps['capacitor']['name']}_{sanitize_token(c_str)}",
                "r_str": r_str,
                "c_str": c_str,
                "r_ohm": r_val,
                "c_farad": c_val,
                "is_baseline": is_base,
                "is_extra_baseline": False,
            }
        )

    need_extra_baseline = not has_baseline
    if need_extra_baseline:
        if len(plan) + 1 > max_sims:
            raise ValueError(
                f"Adding baseline reference simulation would reach {len(plan) + 1} > max_simulations={max_sims}."
            )
        plan.insert(
            0,
            {
                "index": 0,
                "sim_id": f"sim_000_BASELINE_{comps['resistor']['name']}_{sanitize_token(r_base_str)}_{comps['capacitor']['name']}_{sanitize_token(c_base_str)}",
                "r_str": r_base_str,
                "c_str": c_base_str,
                "r_ohm": r_base_ohm,
                "c_farad": c_base_f,
                "is_baseline": True,
                "is_extra_baseline": True,
            },
        )

    return plan, need_extra_baseline


# ---------------------------------------------------------------------------
# Netlist / log verification
# ---------------------------------------------------------------------------

def verify_generated_netlist(
    net_path: Path,
    r_name: str,
    c_name: str,
    expected_r_ohm: float,
    expected_c_farad: float,
    expected_components: list[str],
    expected_nodes: list[str],
) -> dict[str, Any]:
    """Verify the generated netlist keeps the single-RC topology and exact new values."""
    if not net_path.exists():
        return {"exists": False, "passed": False, "issues": [f"Netlist missing: {net_path}"]}

    text = net_path.read_text(encoding="utf-8", errors="replace")
    editor = SpiceEditor(net_path)
    present_components = editor.get_components()
    issues: list[str] = []

    if set(c.upper() for c in present_components) != set(c.upper() for c in expected_components):
        issues.append(
            f"Component set mismatch: expected {expected_components}, got {present_components}"
        )

    actual_r_str = editor.get_component_value(r_name)
    actual_c_str = editor.get_component_value(c_name)
    actual_r_ohm = parse_eng_value(actual_r_str)
    actual_c_farad = parse_eng_value(actual_c_str)

    if not math.isclose(actual_r_ohm, expected_r_ohm, rel_tol=1e-6, abs_tol=1e-12):
        issues.append(f"{r_name} mismatch: expected {expected_r_ohm}, netlist has {actual_r_str!r} ({actual_r_ohm})")
    if not math.isclose(actual_c_farad, expected_c_farad, rel_tol=1e-6, abs_tol=1e-18):
        issues.append(f"{c_name} mismatch: expected {expected_c_farad}, netlist has {actual_c_str!r} ({actual_c_farad})")

    tokens = set(text.lower().replace("(", " ").replace(")", " ").split())
    for node in expected_nodes:
        if node.lower() not in tokens:
            issues.append(f"Missing expected node {node!r}")
    if ".tran" not in text.lower():
        issues.append("Missing .tran directive")

    return {
        "exists": True,
        "passed": len(issues) == 0,
        "issues": issues,
        "components": present_components,
        "actual_r_str": actual_r_str,
        "actual_c_str": actual_c_str,
        "actual_r_ohm": actual_r_ohm,
        "actual_c_farad": actual_c_farad,
    }


def verify_ltspice_log(log_path: Path | None) -> dict[str, Any]:
    """Check LTspice .log completed without fatal errors."""
    if log_path is None or not log_path.exists():
        return {"exists": False, "passed": False, "fatal_errors": ["Log file missing"], "elapsed_s": None}

    text = log_path.read_text(encoding="utf-8", errors="replace")
    fatal_tokens = (
        "fatal error",
        "aborting",
        "singular matrix",
        "could not open",
        "convergence failure",
        "simulation failed",
        "time step too small",
    )
    fatal = [line.strip() for line in text.splitlines() if any(tok in line.lower() for tok in fatal_tokens)]
    completed = "total elapsed time" in text.lower()
    elapsed_match = re.search(r"total elapsed time:\s*([0-9.]+)\s*seconds", text, flags=re.IGNORECASE)
    elapsed_s = float(elapsed_match.group(1)) if elapsed_match else None
    return {
        "exists": True,
        "passed": completed and len(fatal) == 0,
        "fatal_errors": fatal,
        "completed": completed,
        "elapsed_s": elapsed_s,
    }


# ---------------------------------------------------------------------------
# Waveform extraction & measurement
# ---------------------------------------------------------------------------

def _get_trace_optional(raw: RawRead, trace_name: str) -> np.ndarray | None:
    lookup = {name.lower(): name for name in raw.get_trace_names()}
    actual = lookup.get(trace_name.lower())
    if actual is None:
        return None
    return np.asarray(raw.get_trace(actual).get_wave(0), dtype=float)


def first_rising_crossing(time_s: np.ndarray, signal: np.ndarray, threshold: float, start_time_s: float = 0.0) -> float | None:
    """Linearly interpolate the first upward crossing of `threshold` at or after `start_time_s`."""
    mask = time_s >= start_time_s
    t = time_s[mask]
    y = signal[mask]
    if len(t) < 2:
        return None
    if y[0] >= threshold:
        return float(t[0])
    above = np.nonzero(y >= threshold)[0]
    if len(above) == 0:
        return None
    idx = int(above[0])
    if idx == 0:
        return float(t[0])
    y0, y1 = float(y[idx - 1]), float(y[idx])
    t0, t1 = float(t[idx - 1]), float(t[idx])
    if y1 == y0:
        return t1
    frac = (threshold - y0) / (y1 - y0)
    return t0 + frac * (t1 - t0)


def measure_settling_time(
    time_s: np.ndarray,
    signal: np.ndarray,
    target_v: float,
    tolerance_fraction: float,
    start_time_s: float = 0.0,
) -> float | None:
    """Return settling time into target_v +/- (tolerance_fraction * |target_v|).

    Returns None if the waveform has not settled within the simulated span.
    """
    mask = time_s >= start_time_s
    t = time_s[mask]
    y = signal[mask]
    if len(t) < 2:
        return None
    band = tolerance_fraction * abs(target_v)
    err = np.abs(y - target_v)
    if float(err[-1]) > band:
        return None
    outside = np.nonzero(err > band)[0]
    if len(outside) == 0:
        return float(t[0])
    last_out = int(outside[-1])
    if last_out >= len(t) - 1:
        return None
    e0, e1 = float(err[last_out]), float(err[last_out + 1])
    t0, t1 = float(t[last_out]), float(t[last_out + 1])
    if e0 == e1:
        return t1
    frac = (e0 - band) / (e0 - e1)
    return t0 + frac * (t1 - t0)


def extract_and_measure(
    raw_path: Path,
    r_name: str,
    c_name: str,
    v_source_name: str,
    r_ohm: float,
    c_farad: float,
    v_step: float,
    step_start_s: float,
    rise_low_frac: float,
    rise_high_frac: float,
    settling_tol_frac: float,
    ref_time_s: float,
    final_time_s: float,
) -> tuple[dict[str, np.ndarray], dict[str, Any]]:
    """Read actual LTspice traces and compute both measured and theoretical metrics."""
    raw = RawRead(str(raw_path))
    time_s = _get_trace_optional(raw, "time")
    v_in = _get_trace_optional(raw, "V(in)")
    v_out = _get_trace_optional(raw, "V(out)")
    if time_s is None or v_in is None or v_out is None:
        raise KeyError(f"Missing required traces in {raw_path}; available: {raw.get_trace_names()}")

    i_c = _get_trace_optional(raw, f"I({c_name})")
    i_r = _get_trace_optional(raw, f"I({r_name})")
    i_v = _get_trace_optional(raw, f"I({v_source_name})")

    # Sort and deduplicate time stamps cleanly.
    order = np.argsort(time_s)
    time_s = time_s[order]
    unique = np.concatenate(([True], np.diff(time_s) > 0))
    time_s = time_s[unique]
    v_in = v_in[order][unique]
    v_out = v_out[order][unique]
    waveforms: dict[str, np.ndarray] = {"time_s": time_s, "V(in)": v_in, "V(out)": v_out}
    if i_c is not None:
        i_c = i_c[order][unique]
        waveforms[f"I({c_name})"] = i_c
    if i_r is not None:
        i_r = i_r[order][unique]
        waveforms[f"I({r_name})"] = i_r
    if i_v is not None:
        i_v = i_v[order][unique]
        waveforms[f"I({v_source_name})"] = i_v

    t_end = float(time_s[-1])
    t_ref_actual = ref_time_s if time_s[0] <= ref_time_s <= t_end else None
    t_fin_actual = final_time_s if time_s[0] <= final_time_s <= t_end else t_end

    # --- Actual LTspice waveform measurements ---
    vout_min = float(np.min(v_out))
    vout_max = float(np.max(v_out))
    vout_final = float(v_out[-1])
    vout_at_ref = float(np.interp(t_ref_actual, time_s, v_out)) if t_ref_actual is not None else None
    vout_at_final_query = float(np.interp(t_fin_actual, time_s, v_out))

    tau_threshold_v = v_step * (1.0 - math.exp(-1.0))
    t_tau = first_rising_crossing(time_s, v_out, tau_threshold_v, step_start_s)
    measured_tau_s = (t_tau - step_start_s) if t_tau is not None else None

    t_10 = first_rising_crossing(time_s, v_out, rise_low_frac * v_step, step_start_s)
    t_90 = first_rising_crossing(time_s, v_out, rise_high_frac * v_step, step_start_s)
    measured_rise_s = (t_90 - t_10) if (t_10 is not None and t_90 is not None) else None

    t_settle = measure_settling_time(time_s, v_out, v_step, settling_tol_frac, step_start_s)
    measured_settling_s = (t_settle - step_start_s) if t_settle is not None else None

    # --- Theoretical calculations (kept strictly separate) ---
    theo_tau_s = r_ohm * c_farad
    theo_vout_at_ref = (
        v_step * (1.0 - math.exp(-(t_ref_actual - step_start_s) / theo_tau_s))
        if (t_ref_actual is not None and t_ref_actual >= step_start_s and theo_tau_s > 0)
        else None
    )
    theo_vout_final = (
        v_step * (1.0 - math.exp(-(t_end - step_start_s) / theo_tau_s))
        if (t_end >= step_start_s and theo_tau_s > 0)
        else None
    )
    theo_rise_s = (
        theo_tau_s * math.log((1.0 - rise_low_frac) / (1.0 - rise_high_frac))
        if theo_tau_s > 0
        else None
    )
    theo_settling_s = (
        -theo_tau_s * math.log(settling_tol_frac)
        if theo_tau_s > 0 and settling_tol_frac > 0
        else None
    )
    theo_i_peak_a = (v_step / r_ohm) if r_ohm > 0 else None
    theo_i_final_a = (
        (v_step / r_ohm) * math.exp(-(t_end - step_start_s) / theo_tau_s)
        if (r_ohm > 0 and theo_tau_s > 0 and t_end >= step_start_s)
        else None
    )

    metrics: dict[str, Any] = {
        "trace_names": raw.get_trace_names(),
        "measured_point_count": int(len(time_s)),
        "measured_t_end_s": t_end,
        "measured_vin_min_v": float(np.min(v_in)),
        "measured_vin_max_v": float(np.max(v_in)),
        "measured_vout_min_v": vout_min,
        "measured_vout_max_v": vout_max,
        "measured_vout_final_v": vout_final,
        "measured_vout_at_ref_v": vout_at_ref,
        "measured_vout_at_final_s_v": vout_at_final_query,
        "measured_rc_tau_s": measured_tau_s,
        "measured_rise_time_s": measured_rise_s,
        "measured_settling_time_s": measured_settling_s,
        "measured_ic_min_a": float(np.min(i_c)) if i_c is not None else None,
        "measured_ic_max_a": float(np.max(i_c)) if i_c is not None else None,
        "measured_ic_final_a": float(i_c[-1]) if i_c is not None else None,
        "measured_ir_min_a": float(np.min(i_r)) if i_r is not None else None,
        "measured_ir_max_a": float(np.max(i_r)) if i_r is not None else None,
        "measured_ir_final_a": float(i_r[-1]) if i_r is not None else None,
        "measured_ir_peak_mag_a": float(np.max(np.abs(i_r))) if i_r is not None else None,
        "measured_iv_min_a": float(np.min(i_v)) if i_v is not None else None,
        "measured_iv_max_a": float(np.max(i_v)) if i_v is not None else None,
        "measured_iv_final_a": float(i_v[-1]) if i_v is not None else None,
        "theoretical_rc_tau_s": theo_tau_s,
        "theoretical_vout_at_ref_v": theo_vout_at_ref,
        "theoretical_vout_final_v": theo_vout_final,
        "theoretical_rise_time_s": theo_rise_s,
        "theoretical_settling_time_s": theo_settling_s,
        "theoretical_i_peak_a": theo_i_peak_a,
        "theoretical_i_final_a": theo_i_final_a,
        "error_vout_at_ref_v": (
            (vout_at_ref - theo_vout_at_ref)
            if (vout_at_ref is not None and theo_vout_at_ref is not None)
            else None
        ),
        "error_vout_final_v": (
            (vout_final - theo_vout_final) if theo_vout_final is not None else None
        ),
        "error_rc_tau_s": (
            (measured_tau_s - theo_tau_s) if measured_tau_s is not None else None
        ),
        "error_rise_time_s": (
            (measured_rise_s - theo_rise_s)
            if (measured_rise_s is not None and theo_rise_s is not None)
            else None
        ),
        "error_settling_time_s": (
            (measured_settling_s - theo_settling_s)
            if (measured_settling_s is not None and theo_settling_s is not None)
            else None
        ),
        "error_ic_max_a": (
            (float(np.max(i_c)) - theo_i_peak_a)
            if (i_c is not None and theo_i_peak_a is not None)
            else None
        ),
        "error_ic_final_a": (
            (float(i_c[-1]) - theo_i_final_a)
            if (i_c is not None and theo_i_final_a is not None)
            else None
        ),
    }
    return waveforms, metrics


# ---------------------------------------------------------------------------
# Deviation & sensitivity computation
# ---------------------------------------------------------------------------

DEVIATION_METRICS = [
    ("vout_max_v", "measured_vout_max_v"),
    ("vout_min_v", "measured_vout_min_v"),
    ("vout_final_v", "measured_vout_final_v"),
    ("vout_at_ref_v", "measured_vout_at_ref_v"),
    ("ic_max_a", "measured_ic_max_a"),
    ("ic_final_a", "measured_ic_final_a"),
    ("ir_peak_mag_a", "measured_ir_peak_mag_a"),
    ("ir_final_a", "measured_ir_final_a"),
    ("measured_rc_tau_s", "measured_rc_tau_s"),
    ("measured_rise_time_s", "measured_rise_time_s"),
    ("measured_settling_time_s", "measured_settling_time_s"),
    ("theoretical_rc_tau_s", "theoretical_rc_tau_s"),
]


def apply_deviations_and_sensitivity(rows: list[dict[str, Any]], mode: str) -> dict[str, Any] | None:
    """Attach percentage deviation and normalized sensitivity metrics relative to baseline.

    If no valid (passed) baseline row exists, safely populates deviation/sensitivity
    fields with None instead of aborting the sweep report.
    """
    baseline_rows = [r for r in rows if r.get("is_baseline") and r.get("passed")]
    if not baseline_rows:
        fallback = [r for r in rows if r.get("is_baseline")]
        base = fallback[0] if fallback else None
        for row in rows:
            row["dev_pct_r"] = None
            row["dev_pct_c"] = None
            row["dev_pct_tau_theo"] = None
            row["primary_param_dev_pct"] = None
            for short_name, _field_name in DEVIATION_METRICS:
                row[f"dev_pct_{short_name}"] = None
                if short_name in ("vout_final_v", "vout_at_ref_v", "ic_max_a", "measured_rc_tau_s", "measured_rise_time_s", "measured_settling_time_s"):
                    row[f"sens_{short_name}_vs_param"] = None
        return base
    base = baseline_rows[0]

    for row in rows:
        r_dev = safe_pct_deviation(safe_float(row.get("r_ohm")), safe_float(base.get("r_ohm")))
        c_dev = safe_pct_deviation(safe_float(row.get("c_farad")), safe_float(base.get("c_farad")))
        tau_dev = safe_pct_deviation(safe_float(row.get("theoretical_rc_tau_s")), safe_float(base.get("theoretical_rc_tau_s")))
        row["dev_pct_r"] = r_dev
        row["dev_pct_c"] = c_dev
        row["dev_pct_tau_theo"] = tau_dev

        primary_param_dev = r_dev if mode == "resistor" else (c_dev if mode == "capacitor" else tau_dev)
        row["primary_param_dev_pct"] = primary_param_dev

        for short_name, field_name in DEVIATION_METRICS:
            dev = safe_pct_deviation(safe_float(row.get(field_name)), safe_float(base.get(field_name)))
            row[f"dev_pct_{short_name}"] = dev
            if short_name in ("vout_final_v", "vout_at_ref_v", "ic_max_a", "measured_rc_tau_s", "measured_rise_time_s", "measured_settling_time_s"):
                row[f"sens_{short_name}_vs_param"] = safe_sensitivity(dev, primary_param_dev)

    return base


# ---------------------------------------------------------------------------
# Plotting
# ---------------------------------------------------------------------------

def _plot_label(row: dict[str, Any], mode: str, r_name: str, c_name: str) -> str:
    tag = " [BASE]" if row["is_baseline"] else ""
    tau_ms = row["theoretical_rc_tau_s"] * 1e3
    if mode == "resistor":
        return f"{r_name}={row['r_str']} (τ={tau_ms:.2f} ms){tag}"
    if mode == "capacitor":
        return f"{c_name}={row['c_str']} (τ={tau_ms:.2f} ms){tag}"
    return f"{r_name}={row['r_str']}, {c_name}={row['c_str']} (τ={tau_ms:.2f} ms){tag}"


def _fmt_time_ms(time_s: float) -> str:
    return f"{time_s * 1e3:g} ms"


def generate_waveform_plot(
    records: list[tuple[dict[str, Any], dict[str, np.ndarray]]],
    mode: str,
    r_name: str,
    c_name: str,
    v_step: float,
    rise_high_frac: float,
    dest: Path,
) -> None:
    fig, (ax_v, ax_i) = plt.subplots(2, 1, figsize=(10.5, 7.2), dpi=130, sharex=True)
    if not records:
        ax_v.text(0.5, 0.5, "No successful simulations available to plot.", ha="center", va="center", transform=ax_v.transAxes, color="#aa0000")
        ax_i.text(0.5, 0.5, "No successful simulations available to plot.", ha="center", va="center", transform=ax_i.transAxes, color="#aa0000")
        ax_v.set_title(f"RC Low-Pass {mode.capitalize()} Sweep — LTspice Waveform Comparison")
        ax_i.set_xlabel("Time [ms]")
        fig.tight_layout()
        fig.savefig(dest)
        plt.close(fig)
        return

    cmap = plt.get_cmap("tab10" if len(records) <= 10 else "viridis")

    # Plot V(in) once from baseline (or first available simulation).
    base_wave = records[0][1]
    for row, wf in records:
        if row["is_baseline"]:
            base_wave = wf
            break
    ax_v.plot(
        base_wave["time_s"] * 1e3,
        base_wave["V(in)"],
        label="V(in) step",
        color="#222222",
        linestyle=":",
        linewidth=1.2,
    )

    for idx, (row, wf) in enumerate(records):
        color = cmap(idx % 10 if len(records) <= 10 else idx / max(1, len(records) - 1))
        lw = 2.4 if row["is_baseline"] else 1.4
        lbl = _plot_label(row, mode, r_name, c_name)
        ax_v.plot(wf["time_s"] * 1e3, wf["V(out)"], label=lbl, color=color, linewidth=lw, linestyle="-")
        i_key = f"I({c_name})"
        if i_key in wf:
            ax_i.plot(wf["time_s"] * 1e3, wf[i_key] * 1e3, label=lbl, color=color, linewidth=lw, linestyle="-")

    tau_ref_v = v_step * (1.0 - math.exp(-1.0))
    rise_high_v = v_step * rise_high_frac
    ax_v.axhline(tau_ref_v, color="#666666", linestyle="--", linewidth=0.8, alpha=0.7, label=f"63.21% of {v_step:g} V (1τ)")
    ax_v.axhline(rise_high_v, color="#999999", linestyle="-.", linewidth=0.8, alpha=0.6, label=f"{rise_high_frac*100:g}% of {v_step:g} V")
    ax_v.set_ylabel("Output Voltage V(out) [V]")
    ax_v.set_title(f"RC Low-Pass {mode.capitalize()} Sweep — LTspice Waveform Comparison")
    ax_v.grid(True, alpha=0.3)
    ax_v.legend(loc="center left", bbox_to_anchor=(1.01, 0.5), fontsize=8)

    ax_i.set_xlabel("Time [ms]")
    ax_i.set_ylabel(f"Capacitor Current I({c_name}) [mA]")
    ax_i.set_title(f"Charging Current I({c_name}) from LTspice RAW")
    ax_i.grid(True, alpha=0.3)
    ax_i.legend(loc="center left", bbox_to_anchor=(1.01, 0.5), fontsize=8)

    fig.tight_layout(rect=[0, 0, 0.79, 1])
    fig.savefig(dest)
    plt.close(fig)


def _safe_padded_ylim(arrays: list[np.ndarray]) -> tuple[float, float]:
    """Compute clean y-limits with comfortable padding directly from actual trace data."""
    combined_min = min(float(np.min(a)) for a in arrays)
    combined_max = max(float(np.max(a)) for a in arrays)
    span = combined_max - combined_min
    if span <= 0.0:
        pad = max(0.1 * abs(combined_max), 0.1)
    else:
        pad = 0.08 * span
    return combined_min - pad, combined_max + pad


def _save_single_waveform_png(
    time_ms: np.ndarray,
    traces: list[tuple[np.ndarray, str, str, float, str]],
    title: str,
    y_label: str,
    dest: Path,
) -> None:
    """Save a publication-clean Matplotlib PNG from actual LTspice traces only."""
    fig, ax = plt.subplots(figsize=(9.0, 5.0), dpi=150)
    arrays_for_lim: list[np.ndarray] = []
    for values, label, color, linewidth, linestyle in traces:
        ax.plot(time_ms, values, label=label, color=color, linewidth=linewidth, linestyle=linestyle)
        arrays_for_lim.append(values)

    ax.set_title(title, fontsize=11.5, fontweight="bold", pad=10)
    ax.set_xlabel("Time (ms)", fontsize=10)
    ax.set_ylabel(y_label, fontsize=10)
    ax.set_xlim(float(time_ms[0]), float(time_ms[-1]))
    y_lo, y_hi = _safe_padded_ylim(arrays_for_lim)
    ax.set_ylim(y_lo, y_hi)
    ax.grid(True, linestyle="-", alpha=0.35)
    ax.tick_params(axis="both", labelsize=9)
    ax.legend(loc="best", fontsize=9, frameon=True, framealpha=0.92)
    fig.tight_layout()
    fig.savefig(dest, dpi=150)
    plt.close(fig)


def generate_individual_waveform_plots(
    raw_path: Path | None,
    sim_id: str,
    mode: str,
    r_name: str,
    r_str: str,
    c_name: str,
    c_str: str,
    dest_dir: Path,
    input_node_trace: str = "V(in)",
    output_node_trace: str = "V(out)",
) -> dict[str, Any]:
    """Generate three individual waveform PNGs directly from an actual LTspice .raw file.

    Graphs produced under `dest_dir`:
      1. `<sim_id>_input.png`    - Actual input voltage vs time
      2. `<sim_id>_output.png`   - Actual output voltage vs time
      3. `<sim_id>_combined.png` - Both actual input and output voltages vs time

    Never uses theoretical curves, synthetic data, or zero-substitution.
    If the RAW file or any required trace is missing/invalid, reports the error,
    marks the affected graph(s) as FAILED, and does not write a substitute PNG.
    """
    result: dict[str, Any] = {
        "input_waveform_png": None,
        "output_waveform_png": None,
        "combined_waveform_png": None,
        "input_png_status": "FAILED",
        "output_png_status": "FAILED",
        "combined_png_status": "FAILED",
        "waveform_pngs_passed": False,
        "waveform_png_errors": [],
    }
    errors: list[str] = result["waveform_png_errors"]

    if raw_path is None or not Path(raw_path).exists():
        msg = f"RAW file missing for {sim_id}: {raw_path}"
        errors.append(msg)
        return result

    try:
        raw = RawRead(str(raw_path))
        available = raw.get_trace_names()
    except Exception as exc:
        errors.append(f"Failed to read RAW file {raw_path}: {exc}")
        return result

    def _validate_trace(name: str, expected_len: int | None = None) -> tuple[np.ndarray | None, str | None]:
        arr = _get_trace_optional(raw, name)
        if arr is None:
            return None, f"Missing required trace {name!r} in {raw_path} (available: {available})"
        if arr.size == 0:
            return None, f"Trace {name!r} is empty in {raw_path}"
        if expected_len is not None and arr.size != expected_len:
            return None, f"Trace {name!r} length ({arr.size}) does not match time length ({expected_len}) in {raw_path}"
        if not np.all(np.isfinite(arr)):
            return None, f"Trace {name!r} contains non-finite values (NaN/Inf) in {raw_path}"
        return arr, None

    time_s, time_err = _validate_trace("time")
    if time_err is not None or time_s is None:
        errors.append(time_err or f"Invalid time trace in {raw_path}")
        return result

    v_in, vin_err = _validate_trace(input_node_trace, expected_len=time_s.size)
    v_out, vout_err = _validate_trace(output_node_trace, expected_len=time_s.size)

    order = np.argsort(time_s)
    time_sorted = time_s[order]
    unique_mask = np.concatenate(([True], np.diff(time_sorted) > 0))
    time_ms = time_sorted[unique_mask] * 1e3
    if time_ms.size < 2:
        errors.append(f"Insufficient unique time points ({time_ms.size}) in {raw_path}")
        return result

    dest_dir.mkdir(parents=True, exist_ok=True)
    subtitle = f"{sim_id}  |  {r_name} = {r_str} Ω, {c_name} = {c_str}F  |  Actual LTspice RAW"
    mode_label = mode.capitalize()

    # Graph 1: Input Voltage vs Time
    if vin_err is not None or v_in is None:
        errors.append(f"[input PNG] {vin_err}")
    else:
        try:
            in_path = dest_dir / f"{sim_id}_input.png"
            v_in_clean = v_in[order][unique_mask]
            _save_single_waveform_png(
                time_ms=time_ms,
                traces=[(v_in_clean, f"Actual LTspice {input_node_trace}", "#1f4e79", 1.8, "-")],
                title=f"RC {mode_label} Sweep — Input Voltage vs Time\n{subtitle}",
                y_label="Input Voltage (V)",
                dest=in_path,
            )
            result["input_waveform_png"] = str(in_path)
            result["input_png_status"] = "PASS"
        except Exception as exc:
            errors.append(f"[input PNG] Failed to generate: {exc}")

    # Graph 2: Output Voltage vs Time
    if vout_err is not None or v_out is None:
        errors.append(f"[output PNG] {vout_err}")
    else:
        try:
            out_path = dest_dir / f"{sim_id}_output.png"
            v_out_clean = v_out[order][unique_mask]
            _save_single_waveform_png(
                time_ms=time_ms,
                traces=[(v_out_clean, f"Actual LTspice {output_node_trace}", "#c45911", 1.9, "-")],
                title=f"RC {mode_label} Sweep — Output Voltage vs Time\n{subtitle}",
                y_label="Output Voltage (V)",
                dest=out_path,
            )
            result["output_waveform_png"] = str(out_path)
            result["output_png_status"] = "PASS"
        except Exception as exc:
            errors.append(f"[output PNG] Failed to generate: {exc}")

    # Graph 3: Combined Input and Output Voltage vs Time
    if vin_err is not None or v_in is None or vout_err is not None or v_out is None:
        missing_parts = []
        if vin_err is not None or v_in is None:
            missing_parts.append(input_node_trace)
        if vout_err is not None or v_out is None:
            missing_parts.append(output_node_trace)
        errors.append(f"[combined PNG] Cannot plot without required trace(s): {', '.join(missing_parts)}")
    else:
        try:
            comb_path = dest_dir / f"{sim_id}_combined.png"
            v_in_clean = v_in[order][unique_mask]
            v_out_clean = v_out[order][unique_mask]
            _save_single_waveform_png(
                time_ms=time_ms,
                traces=[
                    (v_in_clean, f"Input Voltage {input_node_trace} (LTspice)", "#1f4e79", 1.6, "--"),
                    (v_out_clean, f"Output Voltage {output_node_trace} (LTspice)", "#c45911", 1.9, "-"),
                ],
                title=f"RC {mode_label} Sweep — Combined Input & Output Voltage\n{subtitle}",
                y_label="Voltage (V)",
                dest=comb_path,
            )
            result["combined_waveform_png"] = str(comb_path)
            result["combined_png_status"] = "PASS"
        except Exception as exc:
            errors.append(f"[combined PNG] Failed to generate: {exc}")

    result["waveform_pngs_passed"] = (
        result["input_png_status"] == "PASS"
        and result["output_png_status"] == "PASS"
        and result["combined_png_status"] == "PASS"
    )
    return result


def generate_value_vs_measurements_plot(
    rows: list[dict[str, Any]],
    mode: str,
    r_name: str,
    c_name: str,
    ref_time_s: float,
    rise_low_frac: float,
    rise_high_frac: float,
    settling_tol_frac: float,
    dest: Path,
) -> None:
    if mode == "resistor":
        x_vals = np.array([r["r_ohm"] / 1e3 for r in rows], dtype=float)
        x_label = f"{r_name} [kΩ]"
    elif mode == "capacitor":
        x_vals = np.array([r["c_farad"] * 1e6 for r in rows], dtype=float)
        x_label = f"{c_name} [µF]"
    else:
        x_vals = np.array([r["r_ohm"] * r["c_farad"] * 1e3 for r in rows], dtype=float)
        x_label = f"RC Time Constant τ = {r_name}·{c_name} [ms]"

    order = np.argsort(x_vals)
    x = x_vals[order]
    srows = [rows[i] for i in order]
    ref_lbl = _fmt_time_ms(ref_time_s)
    rise_factor = math.log((1.0 - rise_low_frac) / (1.0 - rise_high_frac))
    settle_factor = -math.log(settling_tol_frac)

    def _arr(key: str, scale: float = 1.0) -> np.ndarray:
        return np.array([np.nan if r.get(key) is None else float(r[key]) * scale for r in srows], dtype=float)

    fig, axes = plt.subplots(2, 2, figsize=(11.2, 8.0), dpi=130)

    # 1. Voltage at ref & final
    ax = axes[0, 0]
    ax.plot(x, _arr("measured_vout_final_v"), "o-", label="Measured V(out) final", color="#1f77b4")
    ax.plot(x, _arr("theoretical_vout_final_v"), "--", label="Theory V(out) final", color="#1f77b4", alpha=0.65)
    ax.plot(x, _arr("measured_vout_at_ref_v"), "s-", label=f"Measured V(out) @{ref_lbl}", color="#d62728")
    ax.plot(x, _arr("theoretical_vout_at_ref_v"), "--", label=f"Theory V(out) @{ref_lbl}", color="#d62728", alpha=0.65)
    ax.set_xlabel(x_label)
    ax.set_ylabel("Voltage [V]")
    ax.set_title("Output Voltage: Measured vs Theoretical")
    ax.grid(True, alpha=0.3)
    ax.legend(fontsize=8)

    # 2. RC Time Constant
    ax = axes[0, 1]
    ax.plot(x, _arr("measured_rc_tau_s", 1e3), "o-", label="Measured τ (63.21%)", color="#2ca02c")
    ax.plot(x, _arr("theoretical_rc_tau_s", 1e3), "--", label="Theory τ = R·C", color="#145214", alpha=0.75)
    ax.set_xlabel(x_label)
    ax.set_ylabel("Time Constant τ [ms]")
    ax.set_title("RC Time Constant: Measured vs Theoretical")
    ax.grid(True, alpha=0.3)
    ax.legend(fontsize=8)

    # 3. Rise time & settling time
    ax = axes[1, 0]
    ax.plot(x, _arr("measured_rise_time_s", 1e3), "o-", label=f"Measured rise ({rise_low_frac*100:g}–{rise_high_frac*100:g}%)", color="#ff7f0e")
    ax.plot(x, _arr("theoretical_rise_time_s", 1e3), "--", label=f"Theory rise ({rise_factor:.3f}τ)", color="#ff7f0e", alpha=0.6)
    ax.plot(x, _arr("measured_settling_time_s", 1e3), "s-", label=f"Measured settling (±{settling_tol_frac*100:g}%)", color="#9467bd")
    ax.plot(x, _arr("theoretical_settling_time_s", 1e3), "--", label=f"Theory settling ({settle_factor:.3f}τ)", color="#9467bd", alpha=0.6)
    ax.set_xlabel(x_label)
    ax.set_ylabel("Time [ms]")
    ax.set_title("Rise & Settling Time (missing = not reached in span)")
    ax.grid(True, alpha=0.3)
    ax.legend(fontsize=8)

    # 4. Peak & final capacitor current
    ax = axes[1, 1]
    ax.plot(x, _arr("measured_ic_max_a", 1e3), "o-", label=f"Measured I({c_name}) peak", color="#8c564b")
    ax.plot(x, _arr("theoretical_i_peak_a", 1e3), "--", label="Theory Vstep/R peak", color="#4a2c26", alpha=0.7)
    ax.plot(x, _arr("measured_ic_final_a", 1e3), "s-", label=f"Measured I({c_name}) final", color="#17becf")
    ax.plot(x, _arr("theoretical_i_final_a", 1e3), "--", label="Theory I final", color="#0c646e", alpha=0.7)
    ax.set_xlabel(x_label)
    ax.set_ylabel("Current [mA]")
    ax.set_title(f"Output Capacitor Current I({c_name})")
    ax.grid(True, alpha=0.3)
    ax.legend(fontsize=8)

    fig.suptitle(f"RC Low-Pass {mode.capitalize()} Sweep — Component Value vs Measurements", fontsize=13, fontweight="bold")
    fig.tight_layout(rect=[0, 0, 1, 0.96])
    fig.savefig(dest)
    plt.close(fig)


def generate_deviation_plot(
    rows: list[dict[str, Any]],
    mode: str,
    r_name: str,
    c_name: str,
    ref_time_s: float,
    dest: Path,
) -> None:
    if mode == "resistor":
        labels = [f"{r['r_str']}" + ("*" if r["is_baseline"] else "") for r in rows]
        x_title = f"{r_name} Value (* = baseline)"
    elif mode == "capacitor":
        labels = [f"{r['c_str']}" + ("*" if r["is_baseline"] else "") for r in rows]
        x_title = f"{c_name} Value (* = baseline)"
    else:
        labels = [f"{r['r_str']}/{r['c_str']}" + ("*" if r["is_baseline"] else "") for r in rows]
        x_title = f"{r_name}/{c_name} Pair (* = baseline)"

    ref_lbl = _fmt_time_ms(ref_time_s)
    x = np.arange(len(rows))
    metrics = [
        ("dev_pct_vout_final_v", "V(out) Final [%]", "#1f77b4"),
        ("dev_pct_vout_at_ref_v", f"V(out) @{ref_lbl} [%]", "#d62728"),
        ("dev_pct_measured_rc_tau_s", "Measured τ [%]", "#2ca02c"),
        ("dev_pct_ic_max_a", f"Peak I({c_name}) [%]", "#8c564b"),
        ("dev_pct_measured_rise_time_s", "Measured Rise Time [%]", "#ff7f0e"),
        ("dev_pct_measured_settling_time_s", "Measured Settling Time [%]", "#9467bd"),
    ]

    fig, axes = plt.subplots(2, 3, figsize=(13.5, 7.6), dpi=130)
    for ax, (key, title, color) in zip(axes.flat, metrics):
        vals = [np.nan if r.get(key) is None else float(r[key]) for r in rows]
        plot_vals = [0.0 if math.isnan(v) else v for v in vals]
        bars = ax.bar(x, plot_vals, color=color, alpha=0.85, edgecolor="#222222", linewidth=0.5)
        ax.axhline(0.0, color="#222222", linewidth=0.8)
        for i, v in enumerate(vals):
            if math.isnan(v):
                bars[i].set_alpha(0.15)
        ax.set_xticks(x)
        ax.set_xticklabels(labels, rotation=35, ha="right", fontsize=8)
        ax.set_ylabel("% Deviation from Baseline")
        ax.set_title(title, fontsize=10)
        ax.grid(True, axis="y", alpha=0.3)
        y_lo, y_hi = ax.get_ylim()
        span = max(abs(y_hi - y_lo), 1.0)
        if any(math.isnan(v) for v in vals):
            if y_hi <= 0.05 * span:
                ax.set_ylim(y_lo, y_hi + 0.14 * span)
            va = "top" if y_hi <= 0 else "bottom"
            y_txt = -0.02 * span if va == "top" else 0.02 * span
            for i, v in enumerate(vals):
                if math.isnan(v):
                    ax.text(i, y_txt, "N/A", ha="center", va=va, fontsize=7.5, color="#aa0000", fontweight="bold")

    fig.suptitle(
        f"RC Low-Pass {mode.capitalize()} Sweep — Percentage Deviation vs Baseline  [((New−Base)/Base)×100]",
        fontsize=12.5,
        fontweight="bold",
    )
    fig.supxlabel(x_title, fontsize=10)
    fig.tight_layout(rect=[0, 0.03, 1, 0.95])
    fig.savefig(dest)
    plt.close(fig)


def generate_combined_heatmap(
    rows: list[dict[str, Any]],
    r_name: str,
    c_name: str,
    ref_time_s: float,
    dest: Path,
) -> None:
    sweep_rows = [r for r in rows if not r.get("is_extra_baseline", False)]
    r_unique = sorted({r["r_ohm"]: r["r_str"] for r in sweep_rows}.items())
    c_unique = sorted({r["c_farad"]: r["c_str"] for r in sweep_rows}.items())
    r_idx = {val: i for i, (val, _) in enumerate(r_unique)}
    c_idx = {val: j for j, (val, _) in enumerate(c_unique)}
    ref_lbl = _fmt_time_ms(ref_time_s)

    panels = [
        ("measured_vout_final_v", "Measured V(out) Final [V]", 1.0, "{:.3f}", "viridis"),
        ("measured_vout_at_ref_v", f"Measured V(out) @{ref_lbl} [V]", 1.0, "{:.3f}", "plasma"),
        ("measured_rc_tau_s", "Measured τ [ms]", 1e3, "{:.2f}", "YlGnBu"),
        ("measured_ic_max_a", f"Peak I({c_name}) [mA]", 1e3, "{:.2f}", "OrRd"),
    ]

    fig, axes = plt.subplots(2, 2, figsize=(10.5, 8.0), dpi=130)
    for ax, (key, title, scale, fmt, cmap) in zip(axes.flat, panels):
        grid = np.full((len(r_unique), len(c_unique)), np.nan)
        for row in sweep_rows:
            val = row.get(key)
            if val is not None:
                grid[r_idx[row["r_ohm"]], c_idx[row["c_farad"]]] = float(val) * scale
        im = ax.imshow(grid, cmap=cmap, aspect="auto")
        ax.set_xticks(range(len(c_unique)))
        ax.set_xticklabels([s for _, s in c_unique])
        ax.set_yticks(range(len(r_unique)))
        ax.set_yticklabels([s for _, s in r_unique])
        ax.set_xlabel(f"{c_name}")
        ax.set_ylabel(f"{r_name}")
        ax.set_title(title)
        vmin = np.nanmin(grid) if not np.all(np.isnan(grid)) else 0.0
        vmax = np.nanmax(grid) if not np.all(np.isnan(grid)) else 1.0
        mid = 0.5 * (vmin + vmax)
        for i in range(grid.shape[0]):
            for j in range(grid.shape[1]):
                v = grid[i, j]
                txt = "N/R" if math.isnan(v) else fmt.format(v)
                dark_at_high = cmap in ("YlGnBu", "OrRd")
                if math.isnan(v):
                    txt_color = "#aa0000"
                elif dark_at_high:
                    txt_color = "white" if v > mid else "black"
                else:
                    txt_color = "black" if v > mid else "white"
                ax.text(j, i, txt, ha="center", va="center", color=txt_color, fontsize=9, fontweight="bold")
        fig.colorbar(im, ax=ax, shrink=0.85)

    fig.suptitle(f"Combined {r_name} × {c_name} Sweep — Measured Response Heatmaps (N/R = Not Reached)", fontsize=12, fontweight="bold")
    fig.tight_layout(rect=[0, 0, 1, 0.96])
    fig.savefig(dest)
    plt.close(fig)


# ---------------------------------------------------------------------------
# CSV, Excel, JSON, and Markdown reporting
# ---------------------------------------------------------------------------

def _autosize_and_style_sheet(ws: Any, header_fill_hex: str = "1F4E79") -> None:
    header_fill = PatternFill(start_color=header_fill_hex, end_color=header_fill_hex, fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col_idx in range(1, ws.max_column + 1):
        max_len = 10
        col_letter = get_column_letter(col_idx)
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, min(42, len(str(val)) + 2))
        ws.column_dimensions[col_letter].width = max_len


def write_reports(
    mode: str,
    run_id: str,
    rows: list[dict[str, Any]],
    base_row: dict[str, Any],
    meta: dict[str, Any],
    reports_dir: Path,
    summary_dir: Path,
) -> dict[str, Path]:
    reports_dir.mkdir(parents=True, exist_ok=True)
    summary_dir.mkdir(parents=True, exist_ok=True)

    # Flatten list fields for tabular output.
    flat_rows: list[dict[str, Any]] = []
    for r in rows:
        item = {k: ("; ".join(v) if isinstance(v, list) else v) for k, v in r.items()}
        flat_rows.append(item)

    df = pd.DataFrame(flat_rows)
    csv_path = reports_dir / f"{mode}_sweep_results.csv"
    df.to_csv(csv_path, index=False)

    # Excel workbook with clearly separated sheets
    xlsx_path = reports_dir / f"{mode}_sweep_report.xlsx"
    wb = openpyxl.Workbook()

    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.append(["Field", "Value"])
    summary_pairs = [
        ("Run ID", run_id),
        ("Sweep Mode", mode),
        ("Source Schematic", meta["source_schematic"]),
        ("Source SHA256 Before", meta["source_sha256_before"]),
        ("Source SHA256 After", meta["source_sha256_after"]),
        ("Original Schematic Preserved", meta["source_preserved"]),
        ("Total Simulations Executed", len(rows)),
        ("Passed Simulations", sum(1 for r in rows if r["passed"])),
        ("Failed Simulations", sum(1 for r in rows if not r["passed"])),
        ("Waveform PNGs Expected", meta.get("waveform_png_expected_count", 0)),
        ("Waveform PNGs Passed", meta.get("waveform_png_passed_count", 0)),
        ("Waveform PNGs Failed", meta.get("waveform_png_failed_count", 0)),
        ("Baseline Resistor", f"{base_row['r_str']} ({base_row['r_ohm']} Ohm)" if base_row else "N/A"),
        ("Baseline Capacitor", f"{base_row['c_str']} ({base_row['c_farad']} F)" if base_row else "N/A"),
        ("Baseline Theoretical tau (ms)", base_row["theoretical_rc_tau_s"] * 1e3 if (base_row and base_row.get("theoretical_rc_tau_s") is not None) else None),
        ("Baseline Measured tau (ms)", base_row["measured_rc_tau_s"] * 1e3 if (base_row and base_row.get("measured_rc_tau_s") is not None) else None),
        ("Baseline Measured V(out) Final (V)", base_row.get("measured_vout_final_v") if base_row else None),
        ("Baseline Measured I(C1) Peak (mA)", base_row["measured_ic_max_a"] * 1e3 if (base_row and base_row.get("measured_ic_max_a") is not None) else None),
        ("Python Executable", meta["python_executable"]),
        ("LTspice Executable", meta["ltspice_exe"]),
        ("PyLTSpice Version", meta["pyltspice_version"]),
        ("Notes", "All measured_* values are extracted from actual LTspice RAW waveforms. All theoretical_* values are analytical formulas."),
    ]
    for k, v in summary_pairs:
        ws_sum.append([k, v])
    _autosize_and_style_sheet(ws_sum)

    def _add_df_sheet(title: str, cols: list[str], fill_hex: str) -> None:
        existing = [c for c in cols if c in df.columns]
        ws = wb.create_sheet(title=title)
        ws.append(existing)
        for rec in df[existing].to_dict(orient="records"):
            row_vals = []
            for c in existing:
                v = rec[c]
                if isinstance(v, float) and math.isnan(v):
                    row_vals.append(None)
                else:
                    row_vals.append(v)
            ws.append(row_vals)
        _autosize_and_style_sheet(ws, fill_hex)

    meas_cols = [
        "sim_id", "is_baseline", "passed", "retcode", "r_str", "r_ohm", "c_str", "c_farad",
        "measured_point_count", "measured_t_end_s", "measured_vin_min_v", "measured_vin_max_v",
        "measured_vout_min_v", "measured_vout_max_v", "measured_vout_final_v", "measured_vout_at_ref_v",
        "measured_rc_tau_s", "measured_rise_time_s", "measured_settling_time_s",
        "measured_ic_min_a", "measured_ic_max_a", "measured_ic_final_a",
        "measured_ir_min_a", "measured_ir_max_a", "measured_ir_final_a", "measured_ir_peak_mag_a",
        "log_elapsed_s", "netlist_passed", "log_passed", "error_message",
        "waveform_pngs_passed", "input_png_status", "output_png_status", "combined_png_status",
        "input_waveform_png", "output_waveform_png", "combined_waveform_png",
    ]
    _add_df_sheet("Measurements", meas_cols, "2F5597")

    cmp_cols = [
        "sim_id", "r_str", "c_str",
        "measured_rc_tau_s", "theoretical_rc_tau_s", "error_rc_tau_s",
        "measured_vout_at_ref_v", "theoretical_vout_at_ref_v", "error_vout_at_ref_v",
        "measured_vout_final_v", "theoretical_vout_final_v", "error_vout_final_v",
        "measured_rise_time_s", "theoretical_rise_time_s", "error_rise_time_s",
        "measured_settling_time_s", "theoretical_settling_time_s", "error_settling_time_s",
        "measured_ic_max_a", "theoretical_i_peak_a", "error_ic_max_a",
        "measured_ic_final_a", "theoretical_i_final_a", "error_ic_final_a",
    ]
    _add_df_sheet("Theory_vs_Measured", cmp_cols, "385723")

    dev_cols = [
        "sim_id", "is_baseline", "r_str", "c_str",
        "dev_pct_r", "dev_pct_c", "dev_pct_tau_theo",
        "dev_pct_vout_max_v", "dev_pct_vout_min_v", "dev_pct_vout_final_v", "dev_pct_vout_at_ref_v",
        "dev_pct_ic_max_a", "dev_pct_ic_final_a", "dev_pct_ir_peak_mag_a", "dev_pct_ir_final_a",
        "dev_pct_measured_rc_tau_s", "dev_pct_measured_rise_time_s", "dev_pct_measured_settling_time_s",
    ]
    _add_df_sheet("Deviation_Pct", dev_cols, "833C0C")

    sens_cols = [
        "sim_id", "r_str", "c_str", "primary_param_dev_pct",
        "sens_vout_final_v_vs_param", "sens_vout_at_ref_v_vs_param",
        "sens_ic_max_a_vs_param", "sens_measured_rc_tau_s_vs_param",
        "sens_measured_rise_time_s_vs_param", "sens_measured_settling_time_s_vs_param",
    ]
    _add_df_sheet("Sensitivity", sens_cols, "5B2C6F")

    wb.save(xlsx_path)

    # JSON summary
    json_path = summary_dir / f"{mode}_summary.json"
    summary_payload = {
        "meta": meta,
        "baseline_sim_id": base_row["sim_id"] if base_row else None,
        "simulations": rows,
    }
    json_path.write_text(json.dumps(summary_payload, indent=2), encoding="utf-8")

    ref_lbl = _fmt_time_ms(float(meta.get("reference_time_s", 0.001)))
    rise_low_pct = float(meta.get("rise_low_fraction", 0.1)) * 100
    rise_high_pct = float(meta.get("rise_high_fraction", 0.9)) * 100
    settle_pct = float(meta.get("settling_tolerance_fraction", 0.02)) * 100
    base_summary_txt = (
        f"`{meta['r_name']}={base_row['r_str']}`, `{meta['c_name']}={base_row['c_str']}`, τ_theory = `{base_row['theoretical_rc_tau_s']*1e3:.4f} ms`"
        if (base_row and base_row.get("theoretical_rc_tau_s") is not None)
        else "Unavailable (baseline simulation failed)"
    )

    # Markdown summary & sensitivity report
    md_path = summary_dir / f"{mode}_sensitivity_report.md"
    lines = [
        f"# RC Low-Pass {mode.capitalize()} Sweep — Sensitivity Report",
        "",
        f"- **Run ID:** `{run_id}`",
        f"- **Sweep mode:** `{mode}`",
        f"- **Source schematic (single circuit):** `{meta['source_schematic']}`",
        f"- **Original schematic SHA256 preserved:** `{meta['source_preserved']}` (`{meta['source_sha256_before']}`)",
        f"- **Simulations executed:** {len(rows)} ({sum(1 for r in rows if r['passed'])} passed, {sum(1 for r in rows if not r['passed'])} failed)",
        f"- **Individual waveform PNGs (actual RAW data):** {meta.get('waveform_png_passed_count', 0)}/{meta.get('waveform_png_expected_count', 0)} generated ({meta.get('waveform_png_failed_count', 0)} failed)",
        f"- **Baseline:** {base_summary_txt}",
        f"- **set_component_parameters() invoked:** `{meta['component_parameters_applied']}`",
        "",
        "## LTspice Measured vs Theoretical Results",
        "",
        f"| Sim | R | C | V(out) Final Meas (V) | V(out) Final Theo (V) | τ Meas (ms) | τ Theo (ms) | Rise {rise_low_pct:g}-{rise_high_pct:g}% Meas (ms) | Settling ±{settle_pct:g}% Meas (ms) | Peak I(C) Meas (mA) | Status |",
        "|---|---|---|---|---|---|---|---|---|---|---|",
    ]

    def _fmt(v: float | None, scale: float = 1.0, digits: int = 4) -> str:
        if v is None:
            return "N/R"
        val = v * scale
        if abs(val) < 0.5 * (10 ** -digits):
            val = 0.0
        return f"{val:.{digits}f}"

    for r in rows:
        b = " *" if r["is_baseline"] else ""
        lines.append(
            f"| `{r['sim_id']}`{b} | {r['r_str']} | {r['c_str']} | "
            f"{_fmt(r['measured_vout_final_v'], 1, 5)} | {_fmt(r['theoretical_vout_final_v'], 1, 5)} | "
            f"{_fmt(r['measured_rc_tau_s'], 1e3, 4)} | {_fmt(r['theoretical_rc_tau_s'], 1e3, 4)} | "
            f"{_fmt(r['measured_rise_time_s'], 1e3, 4)} | {_fmt(r['measured_settling_time_s'], 1e3, 4)} | "
            f"{_fmt(r['measured_ic_max_a'], 1e3, 4)} | {'PASS' if r['passed'] else 'FAIL'} |"
        )

    lines.extend([
        "",
        "> `N/R` = threshold not reached within the simulated transient window (not fabricated or extrapolated).",
        "> `*` = baseline simulation used for percentage deviation.",
        "",
        "## Percentage Deviation from Baseline",
        "",
        "Formula: `((New Value - Baseline Value) / Baseline Value) × 100` (returns `N/A` if baseline is 0 or either value is undefined).",
        "",
        f"| Sim | ΔR (%) | ΔC (%) | ΔV(out) Final (%) | ΔV(out) @{ref_lbl} (%) | Δτ Meas (%) | ΔPeak I(C) (%) |",
        "|---|---|---|---|---|---|---|",
    ])
    for r in rows:
        lines.append(
            f"| `{r['sim_id']}` | {_fmt(r['dev_pct_r'], 1, 2)} | {_fmt(r['dev_pct_c'], 1, 2)} | "
            f"{_fmt(r['dev_pct_vout_final_v'], 1, 2)} | {_fmt(r['dev_pct_vout_at_ref_v'], 1, 2)} | "
            f"{_fmt(r['dev_pct_measured_rc_tau_s'], 1, 2)} | {_fmt(r['dev_pct_ic_max_a'], 1, 2)} |"
        )

    # Brief automated sensitivity insights
    non_base = [r for r in rows if not r["is_baseline"]]
    if non_base:
        lines.extend(["", "## Key Sensitivity Observations", ""])
        tau_sens = [abs(r["sens_measured_rc_tau_s_vs_param"]) for r in non_base if r.get("sens_measured_rc_tau_s_vs_param") is not None]
        if tau_sens:
            lines.append(f"- Measured RC time constant sensitivity |%Δτ / %Δparam|: range **{min(tau_sens):.3f} – {max(tau_sens):.3f}** (linear RC theory expects **1.000**).")
        vfin_devs = [(r["sim_id"], r["dev_pct_vout_final_v"]) for r in non_base if r.get("dev_pct_vout_final_v") is not None]
        if vfin_devs:
            lo = min(vfin_devs, key=lambda t: t[1])
            hi = max(vfin_devs, key=lambda t: t[1])
            lines.append(f"- Final V(out) deviation range: **{lo[1]:+.2f}%** (`{lo[0]}`) to **{hi[1]:+.2f}%** (`{hi[0]}`).")
        ic_devs = [(r["sim_id"], r["dev_pct_ic_max_a"]) for r in non_base if r.get("dev_pct_ic_max_a") is not None]
        if ic_devs:
            lo = min(ic_devs, key=lambda t: t[1])
            hi = max(ic_devs, key=lambda t: t[1])
            lines.append(f"- Peak capacitor current I(C1) deviation range: **{lo[1]:+.2f}%** (`{lo[0]}`) to **{hi[1]:+.2f}%** (`{hi[0]}`).")
        if mode == "capacitor":
            lines.append("- Notice: changing C1 leaves peak charging current nearly constant (`Vstep / R1`), whereas τ, rise time, and settling time scale linearly with C1.")
        elif mode == "resistor":
            lines.append("- Notice: increasing R1 inversely reduces peak charging current (`Vstep / R1`) and linearly increases τ, rise time, and settling time.")
        elif mode == "combined":
            lines.append("- Notice: diagonal pairs with equal `R1·C1` yield identical normalized V(out)(t) curves (same τ) but different charging currents (`I_peak = Vstep / R1`).")

    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return {"csv": csv_path, "xlsx": xlsx_path, "json": json_path, "md": md_path}


def append_run_history(history_csv: Path, entry: dict[str, Any]) -> None:
    history_csv.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "timestamp", "run_id", "mode", "sim_count", "passed_count", "failed_count",
        "waveform_png_expected", "waveform_png_passed", "waveform_png_failed",
        "source_preserved", "run_dir", "csv_report", "xlsx_report", "summary_md",
    ]
    if history_csv.exists():
        # Preserve all prior rows verbatim when upgrading an older header (no fabricated counts).
        with history_csv.open("r", newline="", encoding="utf-8") as fh:
            reader = csv.DictReader(fh)
            existing_fields = list(reader.fieldnames or [])
            if existing_fields != fieldnames:
                prior_rows = list(reader)
                with history_csv.open("w", newline="", encoding="utf-8") as wfh:
                    writer = csv.DictWriter(wfh, fieldnames=fieldnames)
                    writer.writeheader()
                    for prow in prior_rows:
                        writer.writerow({col: prow.get(col, "") for col in fieldnames})
    write_header = not history_csv.exists()
    with history_csv.open("a", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames)
        if write_header:
            writer.writeheader()
        writer.writerow({col: entry.get(col, "") for col in fieldnames})


def _empty_failed_metrics(r_ohm: float, c_farad: float) -> dict[str, Any]:
    """Return None-filled measurement fields for a failed simulation (never zeros)."""
    return {
        "trace_names": [],
        "measured_point_count": None,
        "measured_t_end_s": None,
        "measured_vin_min_v": None,
        "measured_vin_max_v": None,
        "measured_vout_min_v": None,
        "measured_vout_max_v": None,
        "measured_vout_final_v": None,
        "measured_vout_at_ref_v": None,
        "measured_vout_at_final_s_v": None,
        "measured_rc_tau_s": None,
        "measured_rise_time_s": None,
        "measured_settling_time_s": None,
        "measured_ic_min_a": None,
        "measured_ic_max_a": None,
        "measured_ic_final_a": None,
        "measured_ir_min_a": None,
        "measured_ir_max_a": None,
        "measured_ir_final_a": None,
        "measured_ir_peak_mag_a": None,
        "measured_iv_min_a": None,
        "measured_iv_max_a": None,
        "measured_iv_final_a": None,
        "theoretical_rc_tau_s": r_ohm * c_farad,
        "theoretical_vout_at_ref_v": None,
        "theoretical_vout_final_v": None,
        "theoretical_rise_time_s": None,
        "theoretical_settling_time_s": None,
        "theoretical_i_peak_a": None,
        "theoretical_i_final_a": None,
        "error_vout_at_ref_v": None,
        "error_vout_final_v": None,
        "error_rc_tau_s": None,
        "error_rise_time_s": None,
        "error_settling_time_s": None,
        "error_ic_max_a": None,
        "error_ic_final_a": None,
    }


# ---------------------------------------------------------------------------
# Sweep execution
# ---------------------------------------------------------------------------

def run_single_mode(config: dict[str, Any], config_path: Path, mode: str) -> dict[str, Any]:
    config_dir = config_path.resolve().parent
    schematic_path = (config_dir / config["schematic_path"]).resolve()
    output_root = (config_dir / config.get("output_root", "results")).resolve()

    if not schematic_path.exists():
        raise FileNotFoundError(f"Source RC schematic not found: {schematic_path}")
    if not LTspice.is_available():
        raise RuntimeError(f"LTspice not available: {LTspice.spice_exe}")

    comps = config["components"]
    r_name = comps["resistor"]["name"]
    c_name = comps["capacitor"]["name"]
    v_name = comps["source"]["name"]
    v_step = float(comps["source"].get("step_voltage_v", 1.0))
    step_start_s = float(comps["source"].get("step_start_s", 0.0))
    r_params: dict[str, Any] = dict(comps["resistor"].get("parameters") or {})
    c_params: dict[str, Any] = dict(comps["capacitor"].get("parameters") or {})
    v_params: dict[str, Any] = dict(comps["source"].get("parameters") or {})

    sim_cfg = config.get("simulation", {})
    expected_components = list(sim_cfg.get("expected_components", [v_name, r_name, c_name]))
    expected_nodes = list(sim_cfg.get("expected_nodes", ["in", "out"]))
    preserve_tran = bool(sim_cfg.get("preserve_tran_directive", True))
    tran_override = sim_cfg.get("tran_directive_override")

    analysis_cfg = config.get("analysis", {})
    rise_low_frac = float(analysis_cfg.get("rise_low_fraction", 0.1))
    rise_high_frac = float(analysis_cfg.get("rise_high_fraction", 0.9))
    settling_tol_frac = float(analysis_cfg.get("settling_tolerance_fraction", 0.02))
    ref_time_s = float(analysis_cfg.get("reference_time_s", 0.001))
    final_time_s = float(analysis_cfg.get("final_time_s", 0.005))
    save_waveform_csvs = bool(analysis_cfg.get("save_waveform_csvs", True))
    save_waveform_pngs = bool(analysis_cfg.get("save_waveform_pngs", True))

    parallel_sims = int(config.get("parallel_sims", 1))
    timeout_s = float(config.get("timeout_s", 120))

    plan, added_extra_baseline = build_sweep_plan(config, mode)

    # Unique run directory — never overwrites previous results.
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    run_dir = output_root / mode / run_id
    sim_dir = run_dir / "simulations"
    waveform_dir = run_dir / "waveforms"
    graphs_dir = run_dir / "graphs"
    reports_dir = run_dir / "reports"
    summary_dir = run_dir / "summary"
    for d in (sim_dir, graphs_dir, reports_dir, summary_dir):
        d.mkdir(parents=True, exist_ok=True)
    if save_waveform_csvs or save_waveform_pngs:
        waveform_dir.mkdir(parents=True, exist_ok=True)

    sha_before = sha256_file(schematic_path)
    print(f"\n=== [{mode.upper()}] Run ID: {run_id} ===")
    print(f"Source schematic : {schematic_path}")
    print(f"Source SHA256    : {sha_before}")
    print(f"Planned sims     : {len(plan)} (extra baseline added: {added_extra_baseline})")
    print(f"Output directory : {run_dir}")

    rows: list[dict[str, Any]] = []
    waveform_records: list[tuple[dict[str, Any], dict[str, np.ndarray]]] = []
    params_applied_any = False

    with tempfile.TemporaryDirectory(prefix=f"rc_sweep_{mode}_") as tmp_str:
        tmp_dir = Path(tmp_str)
        # Copy the single original schematic into a temp working directory.
        temp_asc = tmp_dir / schematic_path.name
        shutil.copy2(schematic_path, temp_asc)

        # Generate base SPICE netlist from the temp copy using LTspice.
        base_net_path = LTspice.create_netlist(temp_asc, timeout=timeout_s, cwd=tmp_dir)
        base_net_audit = sim_dir / f"base_{base_net_path.name}"
        shutil.copy2(base_net_path, base_net_audit)

        # Quick sanity check on the base netlist topology.
        base_editor = SpiceEditor(base_net_path)
        base_comps = base_editor.get_components()
        if set(c.upper() for c in base_comps) != set(c.upper() for c in expected_components):
            raise RuntimeError(f"Unexpected base netlist components: {base_comps} (expected {expected_components})")

        runner = SimRunner(simulator=LTspice, output_folder=str(sim_dir), parallel_sims=parallel_sims)

        for entry in plan:
            sim_id = entry["sim_id"]
            r_str = entry["r_str"]
            c_str = entry["c_str"]
            r_ohm = entry["r_ohm"]
            c_farad = entry["c_farad"]

            # Fresh SpiceEditor from the untouched base netlist for complete isolation.
            editor = SpiceEditor(base_net_path)
            editor.set_component_value(r_name, r_str)
            editor.set_component_value(c_name, c_str)

            # Use set_component_parameters() when extra parameters are configured.
            if r_params:
                editor.set_component_parameters(r_name, **r_params)
                params_applied_any = True
            if c_params:
                editor.set_component_parameters(c_name, **c_params)
                params_applied_any = True
            if v_params:
                editor.set_component_parameters(v_name, **v_params)
                params_applied_any = True

            if (not preserve_tran) and tran_override:
                editor.remove_instruction(".tran")
                editor.add_instructions(str(tran_override))

            raw_file: Path | str | None = None
            log_file: Path | str | None = None
            retcode = -1
            run_net_path = sim_dir / f"{sim_id}.net"
            net_check: dict[str, Any] = {"passed": False, "issues": []}
            log_check: dict[str, Any] = {"passed": False, "elapsed_s": None, "fatal_errors": []}
            waveforms: dict[str, np.ndarray] | None = None
            metrics: dict[str, Any] = _empty_failed_metrics(r_ohm, c_farad)
            wf_csv_path: str | None = None
            error_messages: list[str] = []

            try:
                # Save isolated input netlist into temp dir, then let SimRunner copy & run into sim_dir.
                staged_net = tmp_dir / f"{sim_id}.net"
                editor.save_netlist(staged_net)

                raw_file, log_file = runner.run_now(staged_net, run_filename=f"{sim_id}.net", timeout=timeout_s)
                retcode = runner.completed_tasks[-1].retcode if runner.completed_tasks else -1
                net_check = verify_generated_netlist(
                    run_net_path if run_net_path.exists() else staged_net,
                    r_name=r_name,
                    c_name=c_name,
                    expected_r_ohm=r_ohm,
                    expected_c_farad=c_farad,
                    expected_components=expected_components,
                    expected_nodes=expected_nodes,
                )
                log_check = verify_ltspice_log(Path(log_file) if log_file else None)

                raw_exists = raw_file is not None and Path(raw_file).exists()
                if not raw_exists:
                    error_messages.append(f"LTspice did not produce a .raw file (retcode={retcode}, raw_file={raw_file})")
                else:
                    waveforms, metrics = extract_and_measure(
                        raw_path=Path(raw_file),
                        r_name=r_name,
                        c_name=c_name,
                        v_source_name=v_name,
                        r_ohm=r_ohm,
                        c_farad=c_farad,
                        v_step=v_step,
                        step_start_s=step_start_s,
                        rise_low_frac=rise_low_frac,
                        rise_high_frac=rise_high_frac,
                        settling_tol_frac=settling_tol_frac,
                        ref_time_s=ref_time_s,
                        final_time_s=final_time_s,
                    )
                    if save_waveform_csvs:
                        wf_csv = waveform_dir / f"{sim_id}.csv"
                        cols = list(waveforms.keys())
                        stacked = np.column_stack([waveforms[col] for col in cols])
                        np.savetxt(wf_csv, stacked, delimiter=",", header=",".join(cols), comments="")
                        wf_csv_path = str(wf_csv)
            except Exception as exc:
                error_messages.append(f"{type(exc).__name__}: {exc}")
                print(f"    [ERROR] {sim_id} failed during execution/extraction: {exc}", file=sys.stderr)

            raw_exists = raw_file is not None and Path(raw_file).exists()
            passed = bool(
                retcode == 0
                and net_check["passed"]
                and log_check["passed"]
                and raw_exists
                and waveforms is not None
                and len(error_messages) == 0
            )

            # Generate 3 individual waveform PNGs directly from the actual LTspice .raw file.
            wf_png_info: dict[str, Any] = {
                "input_waveform_png": None,
                "output_waveform_png": None,
                "combined_waveform_png": None,
                "input_png_status": "SKIPPED",
                "output_png_status": "SKIPPED",
                "combined_png_status": "SKIPPED",
                "waveform_pngs_passed": True,
                "waveform_png_errors": [],
            }
            if save_waveform_pngs:
                if passed and raw_exists:
                    wf_png_info = generate_individual_waveform_plots(
                        raw_path=Path(raw_file),
                        sim_id=sim_id,
                        mode=mode,
                        r_name=r_name,
                        r_str=r_str,
                        c_name=c_name,
                        c_str=c_str,
                        dest_dir=waveform_dir,
                    )
                    if not wf_png_info["waveform_pngs_passed"]:
                        print(f"    [WARN] Waveform PNG errors for {sim_id}: {wf_png_info['waveform_png_errors']}", file=sys.stderr)
                else:
                    wf_png_info = {
                        "input_waveform_png": None,
                        "output_waveform_png": None,
                        "combined_waveform_png": None,
                        "input_png_status": "FAILED",
                        "output_png_status": "FAILED",
                        "combined_png_status": "FAILED",
                        "waveform_pngs_passed": False,
                        "waveform_png_errors": error_messages or [f"Simulation failed or RAW missing for {sim_id}; waveform PNGs not generated."],
                    }

            row: dict[str, Any] = {
                **entry,
                "mode": mode,
                "retcode": retcode,
                "passed": passed,
                "error_message": "; ".join(error_messages) if error_messages else None,
                "netlist_passed": net_check["passed"],
                "netlist_issues": net_check["issues"],
                "netlist_r_readback": net_check.get("actual_r_str"),
                "netlist_c_readback": net_check.get("actual_c_str"),
                "log_passed": log_check["passed"],
                "log_elapsed_s": log_check.get("elapsed_s"),
                "log_fatal_errors": log_check.get("fatal_errors"),
                "raw_path": str(raw_file) if raw_file else None,
                "log_path": str(log_file) if log_file else None,
                "net_path": str(run_net_path),
                "waveform_csv_path": wf_csv_path,
                **wf_png_info,
                **metrics,
            }
            rows.append(row)
            if waveforms is not None and passed:
                waveform_records.append((row, waveforms))

            tau_meas_txt = f"{row['measured_rc_tau_s']*1e3:.3f} ms" if row["measured_rc_tau_s"] is not None else "N/R"
            vout_txt = f"{row['measured_vout_final_v']:.5f} V" if row["measured_vout_final_v"] is not None else "N/A"
            ic_txt = f"{row['measured_ic_max_a']*1e3:.3f} mA" if row["measured_ic_max_a"] is not None else "N/A"
            status_txt = "PASS" if passed else "FAIL"
            png_txt = (
                f" | PNGs={'3/3' if wf_png_info['waveform_pngs_passed'] else 'FAIL'}"
                if save_waveform_pngs
                else ""
            )
            print(
                f"  [{status_txt}] {sim_id}: {r_name}={r_str}, {c_name}={c_str} | "
                f"Vout_final={vout_txt} | "
                f"tau_meas={tau_meas_txt} (theo={row['theoretical_rc_tau_s']*1e3:.3f} ms) | "
                f"Ic_peak={ic_txt}{png_txt}"
            )

    sha_after = sha256_file(schematic_path)
    source_preserved = (sha_before == sha_after)
    if not source_preserved:
        raise RuntimeError(f"CRITICAL: Source schematic hash changed! Before={sha_before}, After={sha_after}")

    base_row = apply_deviations_and_sensitivity(rows, mode)

    # Generate required graphs
    wf_plot_path = graphs_dir / f"{mode}_waveform_comparison.png"
    val_plot_path = graphs_dir / f"{mode}_value_vs_measurements.png"
    dev_plot_path = graphs_dir / f"{mode}_percentage_deviation.png"
    generate_waveform_plot(waveform_records, mode, r_name, c_name, v_step, rise_high_frac, wf_plot_path)
    generate_value_vs_measurements_plot(
        rows, mode, r_name, c_name, ref_time_s, rise_low_frac, rise_high_frac, settling_tol_frac, val_plot_path
    )
    generate_deviation_plot(rows, mode, r_name, c_name, ref_time_s, dev_plot_path)
    graph_paths = [str(wf_plot_path), str(val_plot_path), str(dev_plot_path)]

    if mode == "combined":
        hm_path = graphs_dir / "combined_sensitivity_heatmaps.png"
        generate_combined_heatmap(rows, r_name, c_name, ref_time_s, hm_path)
        graph_paths.append(str(hm_path))

    try:
        import importlib.metadata

        pyltspice_ver = importlib.metadata.version("PyLTSpice")
    except Exception:
        pyltspice_ver = "unknown"

    wf_png_expected = (len(rows) * 3) if save_waveform_pngs else 0
    wf_png_passed_count = (
        sum(
            sum(1 for key in ("input_png_status", "output_png_status", "combined_png_status") if r.get(key) == "PASS")
            for r in rows
        )
        if save_waveform_pngs
        else 0
    )
    wf_png_failed_count = wf_png_expected - wf_png_passed_count

    meta = {
        "run_id": run_id,
        "mode": mode,
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "config_path": str(config_path.resolve()),
        "source_schematic": str(schematic_path),
        "source_sha256_before": sha_before,
        "source_sha256_after": sha_after,
        "source_preserved": source_preserved,
        "r_name": r_name,
        "c_name": c_name,
        "v_source_name": v_name,
        "v_step_v": v_step,
        "reference_time_s": ref_time_s,
        "final_time_s": final_time_s,
        "rise_low_fraction": rise_low_frac,
        "rise_high_fraction": rise_high_frac,
        "settling_tolerance_fraction": settling_tol_frac,
        "added_extra_baseline": added_extra_baseline,
        "component_parameters_applied": params_applied_any,
        "component_parameters_configured": {r_name: r_params, c_name: c_params, v_name: v_params},
        "python_executable": sys.executable,
        "ltspice_exe": str(LTspice.spice_exe),
        "pyltspice_version": pyltspice_ver,
        "graph_paths": graph_paths,
        "waveform_png_expected_count": wf_png_expected,
        "waveform_png_passed_count": wf_png_passed_count,
        "waveform_png_failed_count": wf_png_failed_count,
        "run_dir": str(run_dir),
    }

    report_paths = write_reports(mode, run_id, rows, base_row, meta, reports_dir, summary_dir)

    passed_count = sum(1 for r in rows if r["passed"])
    failed_count = len(rows) - passed_count
    append_run_history(
        output_root / "run_history.csv",
        {
            "timestamp": meta["timestamp"],
            "run_id": run_id,
            "mode": mode,
            "sim_count": len(rows),
            "passed_count": passed_count,
            "failed_count": failed_count,
            "waveform_png_expected": wf_png_expected,
            "waveform_png_passed": wf_png_passed_count,
            "waveform_png_failed": wf_png_failed_count,
            "source_preserved": source_preserved,
            "run_dir": str(run_dir),
            "csv_report": str(report_paths["csv"]),
            "xlsx_report": str(report_paths["xlsx"]),
            "summary_md": str(report_paths["md"]),
        },
    )

    print(f"  Graphs   : {len(graph_paths)} saved under {graphs_dir}")
    if save_waveform_pngs:
        print(f"  WF PNGs  : {wf_png_passed_count}/{wf_png_expected} saved under {waveform_dir}")
    print(f"  CSV      : {report_paths['csv']}")
    print(f"  Excel    : {report_paths['xlsx']}")
    print(f"  Summary  : {report_paths['md']}")
    print(f"  Preserved: original SHA256 identical = {source_preserved}")
    print(f"  Result   : {passed_count}/{len(rows)} PASSED")

    return {
        "mode": mode,
        "run_id": run_id,
        "passed": failed_count == 0 and source_preserved and wf_png_failed_count == 0,
        "sim_count": len(rows),
        "passed_count": passed_count,
        "failed_count": failed_count,
        "waveform_png_expected_count": wf_png_expected,
        "waveform_png_passed_count": wf_png_passed_count,
        "waveform_png_failed_count": wf_png_failed_count,
        "run_dir": str(run_dir),
        "reports": {k: str(v) for k, v in report_paths.items()},
        "graphs": graph_paths,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="RC Low-Pass Parameter Sweep & Sensitivity Analysis (PyLTSpice 6.0.1)")
    parser.add_argument(
        "--config",
        type=Path,
        default=DEFAULT_CONFIG_PATH,
        help="Path to parameter_sweep_config.json",
    )
    parser.add_argument(
        "--mode",
        choices=("resistor", "capacitor", "combined", "all"),
        default=None,
        help="Override sweep mode from JSON config",
    )
    args = parser.parse_args(argv)

    config_path = args.config.resolve()
    config = json.loads(config_path.read_text(encoding="utf-8"))
    requested_mode = (args.mode or config.get("mode", "all")).lower()
    modes = ["resistor", "capacitor", "combined"] if requested_mode == "all" else [requested_mode]

    results = []
    for mode in modes:
        res = run_single_mode(config, config_path, mode)
        results.append(res)

    all_passed = all(r["passed"] for r in results)
    print("\n=== OVERALL SWEEP SUMMARY ===")
    for r in results:
        print(f"  {r['mode']:10s}: {'PASS' if r['passed'] else 'FAIL'} ({r['passed_count']}/{r['sim_count']}) -> {r['run_dir']}")
    return 0 if all_passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
