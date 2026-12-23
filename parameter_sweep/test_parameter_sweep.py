"""Focused pytest checks for RC Parameter Sweep error handling, config, and outputs.

All tests run in isolated temporary directories using mocked SimRunner failures or
real archived LTspice RAW files — never fabricating waveform data or touching
original schematics / historical sweep results.
"""

from __future__ import annotations

import csv
import json
import shutil
import sys
from pathlib import Path
from unittest.mock import MagicMock, patch

import numpy as np
import openpyxl
import pandas as pd
import pytest

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import run_parameter_sweep as rps  # noqa: E402


REAL_RC_RAW = HERE.parent / "output" / "RC_Step_Lowpass_Clean.raw"
REAL_RC_LOG = HERE.parent / "output" / "RC_Step_Lowpass_Clean.log"
REAL_RC_NET = HERE.parent / "output" / "RC_Step_Lowpass_Clean.net"
REAL_RC_ASC = HERE.parent / "circuits" / "RC_Step_Lowpass_Clean.asc"


def test_config_has_no_unused_placeholder_keys():
    cfg = json.loads((HERE / "parameter_sweep_config.json").read_text(encoding="utf-8"))
    assert "range_example_unused" not in cfg["sweeps"]["resistor"]
    assert "range_example_unused" not in cfg["sweeps"]["capacitor"]
    assert cfg["analysis"]["save_waveform_pngs"] is True
    assert cfg["analysis"]["save_waveform_csvs"] is True
    assert cfg["components"]["source"]["step_voltage_v"] > 0


def test_safe_math_helpers():
    assert rps.safe_pct_deviation(5.0, 0.0) is None
    assert rps.safe_pct_deviation(None, 1.0) is None
    assert rps.safe_pct_deviation(1.0, None) is None
    assert rps.safe_pct_deviation(float("nan"), 1.0) is None
    assert rps.safe_pct_deviation(float("inf"), 1.0) is None
    assert rps.safe_pct_deviation(1.5, 1.0) == pytest.approx(50.0)
    assert rps.safe_sensitivity(50.0, 0.0) is None
    assert rps.safe_sensitivity(None, 10.0) is None
    assert rps.safe_sensitivity(50.0, 25.0) == pytest.approx(2.0)


def test_individual_waveform_plots_error_handling(tmp_path: Path):
    dest = tmp_path / "wf"

    # Case 1: missing RAW file
    res_missing = rps.generate_individual_waveform_plots(
        raw_path=tmp_path / "nonexistent.raw",
        sim_id="sim_missing",
        mode="resistor",
        r_name="R1",
        r_str="1k",
        c_name="C1",
        c_str="1u",
        dest_dir=dest,
    )
    assert res_missing["waveform_pngs_passed"] is False
    assert res_missing["input_png_status"] == "FAILED"
    assert res_missing["output_png_status"] == "FAILED"
    assert res_missing["combined_png_status"] == "FAILED"
    assert not list(dest.glob("*.png")) if dest.exists() else True

    # Case 2: missing V(out) trace
    fake_raw = tmp_path / "partial.raw"
    fake_raw.write_bytes(b"placeholder")
    mock_raw = MagicMock()
    mock_raw.get_trace_names.return_value = ["time", "V(in)"]

    def _get_trace_partial(name: str):
        t = MagicMock()
        t.get_wave.return_value = np.array([0.0, 1e-3, 2e-3]) if name == "time" else np.array([0.0, 1.0, 1.0])
        return t

    mock_raw.get_trace.side_effect = _get_trace_partial
    with patch.object(rps, "RawRead", return_value=mock_raw):
        res_partial = rps.generate_individual_waveform_plots(
            raw_path=fake_raw,
            sim_id="sim_no_vout",
            mode="capacitor",
            r_name="R1",
            r_str="1k",
            c_name="C1",
            c_str="1u",
            dest_dir=dest,
        )
    assert res_partial["input_png_status"] == "PASS"
    assert res_partial["output_png_status"] == "FAILED"
    assert res_partial["combined_png_status"] == "FAILED"
    assert res_partial["waveform_pngs_passed"] is False
    assert (dest / "sim_no_vout_input.png").exists()
    assert not (dest / "sim_no_vout_output.png").exists()
    assert not (dest / "sim_no_vout_combined.png").exists()

    # Case 3: NaN inside V(in)
    mock_raw_nan = MagicMock()
    mock_raw_nan.get_trace_names.return_value = ["time", "V(in)", "V(out)"]

    def _get_trace_nan(name: str):
        t = MagicMock()
        if name == "time":
            t.get_wave.return_value = np.array([0.0, 1e-3, 2e-3])
        elif name == "V(in)":
            t.get_wave.return_value = np.array([0.0, np.nan, 1.0])
        else:
            t.get_wave.return_value = np.array([0.0, 0.6, 0.8])
        return t

    mock_raw_nan.get_trace.side_effect = _get_trace_nan
    with patch.object(rps, "RawRead", return_value=mock_raw_nan):
        res_nan = rps.generate_individual_waveform_plots(
            raw_path=fake_raw,
            sim_id="sim_nan",
            mode="combined",
            r_name="R1",
            r_str="1k",
            c_name="C1",
            c_str="1u",
            dest_dir=dest,
        )
    assert res_nan["input_png_status"] == "FAILED"
    assert res_nan["output_png_status"] == "PASS"
    assert res_nan["combined_png_status"] == "FAILED"
    assert res_nan["waveform_pngs_passed"] is False
    assert not (dest / "sim_nan_input.png").exists()
    assert (dest / "sim_nan_output.png").exists()
    assert not (dest / "sim_nan_combined.png").exists()


def test_run_single_mode_continues_after_missing_raw_and_writes_png_counts(tmp_path: Path):
    """If sim #1 returns (None, None), sweep must NOT crash and must complete sim #2."""
    assert REAL_RC_RAW.exists() and REAL_RC_LOG.exists() and REAL_RC_NET.exists()

    cfg = json.loads((HERE / "parameter_sweep_config.json").read_text(encoding="utf-8"))
    cfg["schematic_path"] = str(REAL_RC_ASC)
    cfg["output_root"] = str(tmp_path / "results")
    cfg["components"]["source"]["step_voltage_v"] = 1.0
    cfg["analysis"]["reference_time_s"] = 0.0025  # non-default ref time to exercise dynamic labels
    cfg["sweeps"]["resistor"]["values"] = ["470", "1k"]  # 1st fails, 2nd succeeds (baseline)
    cfg_path = tmp_path / "cfg.json"
    cfg_path.write_text(json.dumps(cfg), encoding="utf-8")

    call_counter = {"n": 0}

    def _fake_create_netlist(temp_asc: Path, timeout=None, cwd=None):
        dest = Path(temp_asc).with_suffix(".net")
        shutil.copy2(REAL_RC_NET, dest)
        return dest

    class _FakeTask:
        def __init__(self, retcode: int):
            self.retcode = retcode

    class _FakeRunner:
        def __init__(self, simulator=None, output_folder=None, parallel_sims=1):
            self.output_folder = Path(output_folder)
            self.completed_tasks = []

        def run_now(self, staged_net: Path, run_filename: str, timeout=None):
            call_counter["n"] += 1
            sim_stem = Path(run_filename).stem
            run_net = self.output_folder / run_filename
            shutil.copy2(staged_net, run_net)
            if call_counter["n"] == 1:
                # Simulate missing RAW failure
                self.completed_tasks.append(_FakeTask(-1))
                return None, None
            # Reuse actual LTspice RAW/LOG from baseline test for the passing baseline sim
            raw_dest = self.output_folder / f"{sim_stem}.raw"
            log_dest = self.output_folder / f"{sim_stem}.log"
            shutil.copy2(REAL_RC_RAW, raw_dest)
            shutil.copy2(REAL_RC_LOG, log_dest)
            self.completed_tasks.append(_FakeTask(0))
            return raw_dest, log_dest

    with (
        patch.object(rps.LTspice, "is_available", return_value=True),
        patch.object(rps.LTspice, "create_netlist", side_effect=_fake_create_netlist),
        patch.object(rps, "SimRunner", _FakeRunner),
    ):
        summary = rps.run_single_mode(cfg, cfg_path, "resistor")

    assert summary["sim_count"] == 2
    assert summary["passed_count"] == 1
    assert summary["failed_count"] == 1
    assert summary["waveform_png_expected_count"] == 6
    assert summary["waveform_png_passed_count"] == 3
    assert summary["waveform_png_failed_count"] == 3
    assert summary["passed"] is False

    run_dir = Path(summary["run_dir"])
    wf_dir = run_dir / "waveforms"
    assert len(list(wf_dir.glob("*.png"))) == 3
    assert not list(wf_dir.glob("sim_001_*.png"))
    assert len(list(wf_dir.glob("sim_002_*.png"))) == 3

    # Excel Summary must include Waveform PNG counts
    wb = openpyxl.load_workbook(run_dir / "reports" / "resistor_sweep_report.xlsx")
    summary_dict = {row[0]: row[1] for row in wb["Summary"].iter_rows(min_row=2, values_only=True)}
    assert summary_dict["Waveform PNGs Expected"] == 6
    assert summary_dict["Waveform PNGs Passed"] == 3
    assert summary_dict["Waveform PNGs Failed"] == 3

    # Markdown report must reflect dynamic reference time (@2.5 ms, not @1ms)
    md_text = (run_dir / "summary" / "resistor_sensitivity_report.md").read_text(encoding="utf-8")
    assert "@2.5 ms" in md_text
    assert "@1ms" not in md_text

    # run_history.csv must record PNG counts
    hist_df = pd.read_csv(tmp_path / "results" / "run_history.csv")
    assert len(hist_df) == 1
    assert int(hist_df.loc[0, "waveform_png_expected"]) == 6
    assert int(hist_df.loc[0, "waveform_png_passed"]) == 3
    assert int(hist_df.loc[0, "waveform_png_failed"]) == 3


def test_failed_baseline_and_empty_plots_do_not_crash(tmp_path: Path):
    rows = [
        {"sim_id": "s1", "is_baseline": True, "passed": False, "r_str": "1k", "r_ohm": 1000.0, "c_str": "1u", "c_farad": 1e-6, **rps._empty_failed_metrics(1000.0, 1e-6)},
    ]
    base = rps.apply_deviations_and_sensitivity(rows, "resistor")
    assert base is not None
    assert rows[0]["dev_pct_vout_final_v"] is None
    assert rows[0]["sens_measured_rc_tau_s_vs_param"] is None

    wf_png = tmp_path / "empty_wf.png"
    rps.generate_waveform_plot([], "resistor", "R1", "C1", v_step=5.0, rise_high_frac=0.8, dest=wf_png)
    assert wf_png.exists() and wf_png.stat().st_size > 1000


def test_append_run_history_upgrades_old_header_without_data_loss(tmp_path: Path):
    hist = tmp_path / "run_history.csv"
    old_fields = [
        "timestamp", "run_id", "mode", "sim_count", "passed_count", "failed_count",
        "source_preserved", "run_dir", "csv_report", "xlsx_report", "summary_md",
    ]
    with hist.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=old_fields)
        w.writeheader()
        w.writerow({
            "timestamp": "2026-12-22T13:28:20",
            "run_id": "old_run_001",
            "mode": "resistor",
            "sim_count": 5,
            "passed_count": 5,
            "failed_count": 0,
            "source_preserved": True,
            "run_dir": "old_dir",
            "csv_report": "old.csv",
            "xlsx_report": "old.xlsx",
            "summary_md": "old.md",
        })

    rps.append_run_history(hist, {
        "timestamp": "2026-12-22T14:00:00",
        "run_id": "new_run_002",
        "mode": "resistor",
        "sim_count": 5,
        "passed_count": 5,
        "failed_count": 0,
        "waveform_png_expected": 15,
        "waveform_png_passed": 15,
        "waveform_png_failed": 0,
        "source_preserved": True,
        "run_dir": "new_dir",
        "csv_report": "new.csv",
        "xlsx_report": "new.xlsx",
        "summary_md": "new.md",
    })

    with hist.open("r", newline="", encoding="utf-8") as fh:
        rows = list(csv.DictReader(fh))
    assert len(rows) == 2
    assert rows[0]["run_id"] == "old_run_001"
    assert rows[0]["waveform_png_expected"] == ""  # not fabricated!
    assert rows[1]["run_id"] == "new_run_002"
    assert rows[1]["waveform_png_passed"] == "15"
