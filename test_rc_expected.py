"""Theoretical RC step response and checks against an actual LTspice waveform.

V(out) = Vstep * (1 - exp(-t / (R*C)))
R = 1 kOhm, C = 1 uF, Vstep = 1 V, tau = 1 ms.
"""

from __future__ import annotations

import math
from pathlib import Path

import numpy as np
from PyLTSpice import RawRead


R_OHM = 1000.0
C_FARAD = 1.0e-6
V_STEP = 1.0
TAU_S = R_OHM * C_FARAD
CHECK_TIMES_S = (1.0e-3, 5.0e-3)
ABS_TOL_V = 0.020
REL_TOL = 0.02


def theoretical_vout(time_s: float, r_ohm: float = R_OHM, c_farad: float = C_FARAD, v_step: float = V_STEP) -> float:
    """Ideal series-R, shunt-C response to a unit step applied at t=0."""
    tau = r_ohm * c_farad
    if time_s < 0:
        return 0.0
    return v_step * (1.0 - math.exp(-time_s / tau))


def tolerance_v(expected_v: float) -> float:
    """Allow 2% of the expected value or 20 mV, whichever is larger."""
    return max(ABS_TOL_V, REL_TOL * abs(expected_v))


def _trace(raw: RawRead, name: str) -> np.ndarray:
    lookup = {trace.lower(): trace for trace in raw.get_trace_names()}
    actual = lookup.get(name.lower())
    if actual is None:
        raise KeyError(f"Trace {name!r} not in {raw.get_trace_names()}")
    return np.asarray(raw.get_trace(actual).get_wave(0), dtype=float)


def load_waveforms(raw_path: Path) -> tuple[np.ndarray, np.ndarray, np.ndarray]:
    """Return time, V(in), and V(out) arrays read from an LTspice .raw file."""
    raw = RawRead(str(raw_path))
    time_s = _trace(raw, "time")
    v_in = _trace(raw, "V(in)")
    v_out = _trace(raw, "V(out)")
    order = np.argsort(time_s)
    time_s = time_s[order]
    v_in = v_in[order]
    v_out = v_out[order]
    # Drop a duplicated time stamp if LTspice stored one.
    unique = np.concatenate(([True], np.diff(time_s) > 0))
    return time_s[unique], v_in[unique], v_out[unique]


def sample_at(time_s: np.ndarray, values: np.ndarray, query_s: float) -> float:
    """Linearly interpolate an actual waveform. Refuses queries outside the simulated span."""
    if query_s < float(time_s[0]) or query_s > float(time_s[-1]):
        raise ValueError(
            f"Requested t={query_s} s is outside simulated span "
            f"[{float(time_s[0])}, {float(time_s[-1])}] s"
        )
    return float(np.interp(query_s, time_s, values))


def compare_step_response(time_s: np.ndarray, v_out: np.ndarray) -> list[dict]:
    """Compare simulated V(out) with the ideal RC curve at the required instants."""
    rows: list[dict] = []
    for query_s in CHECK_TIMES_S:
        expected = theoretical_vout(query_s)
        measured = sample_at(time_s, v_out, query_s)
        allowed = tolerance_v(expected)
        error = measured - expected
        rows.append(
            {
                "time_s": query_s,
                "expected_v": expected,
                "measured_v": measured,
                "error_v": error,
                "tolerance_v": allowed,
                "passed": abs(error) <= allowed,
            }
        )
    return rows


# pytest entry points for a reproducible RC integration milestone.
# These checks use the live schematic and the most recent LTspice .raw output;
# they do not synthesize waveform values.
def test_rc_schematic_contract():
    here = Path(__file__).resolve().parent
    asc_path = here / "circuits" / "RC_Step_Lowpass_Clean.asc"
    text = asc_path.read_text(encoding="latin-1")

    assert "SYMATTR InstName R1" in text
    assert "SYMATTR Value 1k" in text
    assert "SYMATTR InstName C1" in text
    assert "SYMATTR Value 1u" in text
    assert "SYMBOL res 256 144 R90" in text
    assert "SYMBOL cap 336 224 R0" in text
    assert "FLAG 128 160 in" in text
    assert "FLAG 304 160 out" in text
    assert "!." + "tran 5m" in text


def test_rc_netlist_and_output_artifacts():
    here = Path(__file__).resolve().parent
    output = here / "output"

    for name in ("RC_Step_Lowpass_Clean.net", "RC_Step_Lowpass_Clean.log", "RC_Step_Lowpass_Clean.raw",
                 "waveform_time_vout.csv", "rc_step_response.png", "verification_result.json"):
        assert (output / name).exists(), f"Missing {name}; run run_rc_test.py first"

    result = __import__("json").loads((output / "verification_result.json").read_text(encoding="utf-8"))
    assert result["passed"] is True
    assert result["retcode"] == 0
    assert result["okSim"] == 1
    assert result["failSim"] == 0
    assert result["netlist_passed"] is True
    assert result["log_passed"] is True


def test_rc_raw_comparison_values():
    here = Path(__file__).resolve().parent
    raw_path = here / "output" / "RC_Step_Lowpass_Clean.raw"
    time_s, _v_in, v_out = load_waveforms(raw_path)
    rows = compare_step_response(time_s, v_out)

    assert len(rows) == 2
    assert all(row["passed"] for row in rows)
