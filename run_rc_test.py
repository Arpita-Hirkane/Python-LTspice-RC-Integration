"""Run the RC step-response schematic in LTspice and check V(out).

Uses the Python 3.11 install of PyLTSpice 6.0.1. Simulation products are written
only under rc_integration_test/output.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from PyLTSpice import LTspice, RawRead, SimRunner

from test_rc_expected import compare_step_response, load_waveforms, theoretical_vout


HERE = Path(__file__).resolve().parent
ASC_PATH = HERE / "circuits" / "RC_Step_Lowpass_Clean.asc"
OUTPUT_DIR = HERE / "output"
RUN_NAME = "RC_Step_Lowpass_Clean.asc"


def verify_netlist(net_path: Path) -> dict:
    """Confirm LTspice produced a netlist for V1, R1=1k, and C1=1u."""
    if not net_path.exists():
        return {"exists": False, "passed": False, "issues": [f"Missing netlist: {net_path}"]}

    text = net_path.read_text(encoding="latin-1", errors="replace")
    issues: list[str] = []
    lowered = text.lower()
    tokens = lowered.replace("(", " ").replace(")", " ").split()
    if not any(line.strip().upper().startswith("V1 ") for line in text.splitlines()):
        issues.append("Netlist has no V1 source")
    if not any(line.strip().upper().startswith("R1 ") for line in text.splitlines()):
        issues.append("Netlist has no R1")
    if not any(line.strip().upper().startswith("C1 ") for line in text.splitlines()):
        issues.append("Netlist has no C1")
    if "in" not in tokens:
        issues.append("Netlist is missing node 'in'")
    if "out" not in tokens:
        issues.append("Netlist is missing node 'out'")
    if "1k" not in lowered and "1000" not in lowered:
        issues.append("Netlist does not show R1 = 1k")
    if "1u" not in lowered and "1µ" not in lowered and "1e-6" not in lowered:
        issues.append("Netlist does not show C1 = 1u")
    if ".tran" not in lowered:
        issues.append("Netlist has no .tran directive")
    return {"exists": True, "passed": len(issues) == 0, "issues": issues, "text": text}


def verify_log(log_path: Path | None) -> dict:
    """Require a completed LTspice log with no fatal error."""
    if log_path is None or not log_path.exists():
        return {"exists": False, "passed": False, "fatal_errors": ["Log file missing"]}
    text = log_path.read_text(encoding="utf-8", errors="replace")
    fatal = [
        line
        for line in text.splitlines()
        if any(
            token in line.lower()
            for token in (
                "fatal error",
                "aborting",
                "singular matrix",
                "could not open",
                "convergence failure",
                "simulation failed",
                "time step too small",
            )
        )
    ]
    completed = "total elapsed time" in text.lower()
    return {
        "exists": True,
        "passed": completed and len(fatal) == 0,
        "fatal_errors": fatal,
        "completed": completed,
        "text": text,
    }


def save_plot(time_s: np.ndarray, v_in: np.ndarray, v_out: np.ndarray, dest: Path) -> None:
    theory = np.array([theoretical_vout(float(t)) for t in time_s])
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=120)
    ax.plot(time_s * 1e3, v_in, label="Simulated V(in)", color="#1f4e79", linewidth=1.2)
    ax.plot(time_s * 1e3, v_out, label="Simulated V(out)", color="#c45911", linewidth=1.6)
    ax.plot(time_s * 1e3, theory, label="Theory 1-exp(-t/RC)", color="#548235", linestyle="--", linewidth=1.2)
    for t_s, marker in ((1e-3, "o"), (5e-3, "s")):
        ax.scatter([t_s * 1e3], [theoretical_vout(t_s)], marker=marker, color="#548235", zorder=4)
    ax.set_xlabel("Time (ms)")
    ax.set_ylabel("Voltage (V)")
    ax.set_title("RC step response: R = 1 kΩ, C = 1 µF, 0–1 V")
    ax.set_xlim(0, 5)
    ax.set_ylim(-0.05, 1.15)
    ax.grid(True, alpha=0.35)
    ax.legend(loc="lower right")
    fig.tight_layout()
    fig.savefig(dest)
    plt.close(fig)


def main() -> int:
    if not ASC_PATH.exists():
        print(f"ERROR: schematic not found: {ASC_PATH}", file=sys.stderr)
        return 1
    if not LTspice.is_available():
        print(f"ERROR: LTspice not available: {LTspice.spice_exe}", file=sys.stderr)
        return 1

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"Python executable : {sys.executable}")
    print(f"LTspice executable: {LTspice.spice_exe}")
    print(f"Schematic         : {ASC_PATH}")
    print(f"Output folder     : {OUTPUT_DIR}")

    runner = SimRunner(simulator=LTspice, output_folder=str(OUTPUT_DIR), parallel_sims=1)
    raw_file, log_file = runner.run_now(ASC_PATH, run_filename=RUN_NAME, timeout=120)
    retcode = runner.completed_tasks[-1].retcode if runner.completed_tasks else -1
    print(f"SimRunner okSim   : {runner.okSim}")
    print(f"SimRunner failSim : {runner.failSim}")
    print(f"LTspice retcode   : {retcode}")
    print(f"Raw file          : {raw_file}")
    print(f"Log file          : {log_file}")

    net_path = Path(raw_file).with_suffix(".net") if raw_file else OUTPUT_DIR / "RC_Step_Lowpass.net"
    net_check = verify_netlist(net_path)
    log_check = verify_log(Path(log_file) if log_file else None)
    if not net_check["passed"]:
        print("NETLIST CHECK FAILED:", net_check["issues"])
    if not log_check["passed"]:
        print("LOG CHECK FAILED:", log_check.get("fatal_errors"))
        if log_check.get("text"):
            print(log_check["text"])

    if raw_file is None or not Path(raw_file).exists():
        print("ERROR: LTspice did not produce a .raw file.")
        return 1

    raw_path = Path(raw_file)
    # Touch RawRead here so a bad file fails before the comparison helper.
    raw = RawRead(str(raw_path))
    print(f"Raw plot name     : {raw.raw_params.get('Plotname')}")
    print(f"Raw trace count   : {len(raw.get_trace_names())}")

    time_s, v_in, v_out = load_waveforms(raw_path)
    comparisons = compare_step_response(time_s, v_out)
    for row in comparisons:
        status = "PASS" if row["passed"] else "FAIL"
        print(
            f"{status} t={row['time_s']*1e3:.0f} ms  "
            f"measured={row['measured_v']:.6f} V  "
            f"expected={row['expected_v']:.6f} V  "
            f"error={row['error_v']*1e3:.3f} mV  "
            f"tol={row['tolerance_v']*1e3:.1f} mV"
        )

    csv_path = OUTPUT_DIR / "waveform_time_vout.csv"
    stacked = np.column_stack((time_s, v_in, v_out))
    np.savetxt(
        csv_path,
        stacked,
        delimiter=",",
        header="time_s,V(in),V(out)",
        comments="",
    )

    plot_path = OUTPUT_DIR / "rc_step_response.png"
    save_plot(time_s, v_in, v_out, plot_path)

    passed = (
        retcode == 0
        and runner.okSim == 1
        and runner.failSim == 0
        and net_check["passed"]
        and log_check["passed"]
        and all(row["passed"] for row in comparisons)
        and plot_path.exists()
        and plot_path.stat().st_size > 1000
    )
    result = {
        "passed": passed,
        "python": sys.version,
        "python_executable": sys.executable,
        "ltspice_exe": LTspice.spice_exe,
        "retcode": retcode,
        "okSim": runner.okSim,
        "failSim": runner.failSim,
        "raw_path": str(raw_path),
        "log_path": str(log_file) if log_file else None,
        "net_path": str(net_path),
        "plot_path": str(plot_path),
        "csv_path": str(csv_path),
        "point_count": int(len(time_s)),
        "t_end_s": float(time_s[-1]),
        "netlist_passed": net_check["passed"],
        "netlist_issues": net_check["issues"],
        "log_passed": log_check["passed"],
        "comparisons": comparisons,
    }
    (OUTPUT_DIR / "verification_result.json").write_text(json.dumps(result, indent=2), encoding="utf-8")
    print(f"Plot              : {plot_path}")
    print(f"Waveform CSV      : {csv_path}")
    print("RESULT:", "PASS" if passed else "FAIL")
    return 0 if passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
