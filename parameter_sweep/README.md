# RC Parameter Sweep & Sensitivity Analysis

Automated resistor, capacitor, and combined R × C parameter sweeping using **PyLTSpice 6.0.1** and **LTspice 26.1.1.0** against the **single original** schematic `..\circuits\RC_Step_Lowpass_Clean.asc`.

## Workflow

1. Copies `RC_Step_Lowpass_Clean.asc` to a temporary directory (the original schematic is never edited; SHA256 is verified before and after every run).
2. Generates a base SPICE netlist with `LTspice.create_netlist()` (`AscEditor` is avoided because it cannot locate LTspice 26 `voltage.asy`).
3. For each configured `(R1, C1)` point, creates an isolated `SpiceEditor(base_net_path)` instance, updates component values with `set_component_value()`, invokes `set_component_parameters()` when extra parameters are configured, and executes LTspice via `SimRunner`.
4. Reads actual waveform traces (`time`, `V(in)`, `V(out)`, `I(C1)`, `I(R1)`, `I(V1)`) via `RawRead`. Missing `.raw` files or simulation exceptions are caught per iteration, recorded as `FAILED` with `None` metrics (never zeros or fabricated curves), and processing continues for remaining simulations.
5. Writes non-overwriting timestamped outputs under `results\<mode>\<YYYYMMDD_HHMMSS_ffffff>\` and appends a summary row to `results\run_history.csv`.

## Files

- `parameter_sweep_config.json` — External configuration for component names (`R1`, `C1`, `V1`), baseline values (`1k`, `1u`), optional `parameters` dicts, sweep lists/ranges, `mode`, `max_simulations`, and analysis thresholds (`rise_low_fraction`, `rise_high_fraction`, `settling_tolerance_fraction`, `reference_time_s`, `final_time_s`, `save_waveform_csvs`, `save_waveform_pngs`).
- `run_parameter_sweep.py` — Sweep execution, netlist/log verification, measurement extraction, deviation/sensitivity math, plotting, and CSV/Excel/JSON/Markdown report generation.
- `test_parameter_sweep.py` — 6 focused pytest checks verifying error handling (missing `.raw`, missing trace, `NaN`), safe deviation/sensitivity math, failed baseline/empty plot safety, dynamic config labels, config hygiene, and non-destructive `run_history.csv` header upgrades.
- `results\` — Timestamped archives grouped by sweep mode (`resistor\`, `capacitor\`, `combined\`) plus append-only `run_history.csv`.

## Sweep Modes

| Mode | Default Values | Sims | Purpose |
|---|---|---:|---|
| `resistor` | `R1` ∈ `["220", "470", "1k", "2.2k", "4.7k"]`, `C1 = 1u` | 5 | Vary R1 while holding C1 constant; shows inverse peak current (`Vstep/R1`) and linear `tau` scaling. |
| `capacitor` | `C1` ∈ `["220n", "470n", "1u", "2.2u", "4.7u"]`, `R1 = 1k` | 5 | Vary C1 while holding R1 constant; peak current remains ~constant while `tau` scales linearly. |
| `combined` | `R1` ∈ `["470", "1k", "2.2k"]` × `C1` ∈ `["470n", "1u", "2.2u"]` | 9 | Cartesian product R × C grid; includes response heatmaps and equal-`tau` diagonal comparisons. |

Custom ranges can also be configured using `"range": {"start": "...", "stop": "...", "count": N, "scale": "linear"|"log"}`.

## Output Folder Layout (Per Timestamped Run)

- `simulations\` — Unique per-simulation `.net`, `.raw`, `.op.raw`, `.log` files plus `base_RC_Step_Lowpass_Clean.net`.
- `waveforms\` — Per-simulation actual-RAW CSV (`<sim_id>.csv`) plus **3 individual waveform PNGs** (pure LTspice data, no theory overlays, `9.0×5.0 in` @ `150 dpi`):
  - `<sim_id>_input.png` — Input voltage `V(in)` vs Time (ms)
  - `<sim_id>_output.png` — Output voltage `V(out)` vs Time (ms)
  - `<sim_id>_combined.png` — Input & output voltages vs Time (ms) with legends
- `graphs\` — Sweep-level comparison PNGs (`<mode>_waveform_comparison.png`, `<mode>_value_vs_measurements.png`, `<mode>_percentage_deviation.png`, plus `combined_sensitivity_heatmaps.png` in combined mode).
- `reports\` — `<mode>_sweep_results.csv` (all measured, theoretical, error, deviation, sensitivity, and PNG status columns) and `<mode>_sweep_report.xlsx` (styled sheets: `Summary` with waveform PNG pass/fail counts, `Measurements`, `Theory_vs_Measured`, `Deviation_Pct`, `Sensitivity`).
- `summary\` — `<mode>_summary.json` (metadata, SHA256 before/after, full per-sim data) and `<mode>_sensitivity_report.md` (tables and key sensitivity observations).

## File Type Reference

- **`.raw` / `.op.raw`**: Actual LTspice binary waveform and operating-point outputs parsed by `RawRead`.
- **`.log`**: LTspice execution log verified for `Total elapsed time` and absence of fatal errors.
- **`.csv`**: Per-sim waveforms, consolidated sweep table, and append-only `results\run_history.csv` (14 columns).
- **`.xlsx`**: Multi-sheet styled Excel workbook generated via `openpyxl` (`Summary` includes PNG expected/passed/failed counts).
- **`.png`**: Matplotlib Agg-backend plots; individual waveform PNGs plot only actual LTspice traces.

## Commands

```powershell
Set-Location C:\BLDC_Python_Automation

# All three modes
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" rc_integration_test\parameter_sweep\run_parameter_sweep.py --mode all

# Individual modes
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" rc_integration_test\parameter_sweep\run_parameter_sweep.py --mode resistor
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" rc_integration_test\parameter_sweep\run_parameter_sweep.py --mode capacitor
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" rc_integration_test\parameter_sweep\run_parameter_sweep.py --mode combined

# Automated unit/integration tests (6 tests)
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" -m pytest rc_integration_test\parameter_sweep\test_parameter_sweep.py -v
```

## Latest Verified Results (2026-12-22)

- **Pytest (`test_parameter_sweep.py`):** **6/6 PASSED**.
- **Latest post-fix live run (`resistor`):** `results\resistor\20261222_135900_402180` — **5/5 sims PASS**, **15/15 waveform PNGs PASS**, Excel `Summary` PNG counts `15/15/0`, `run_history.csv` row 13 verified.
- **Latest full 3-mode run set (pre-P1/P2 fixes):** `resistor\20261222_134405_084823` (5/5, 15/15 PNGs), `capacitor\20261222_134413_465034` (5/5, 15/15 PNGs), `combined\20261222_134421_326536` (9/9, 27/27 PNGs).

## Known Limitations

- For `tau >= 2.2 ms` within `.tran 5m`, 90% rise time and ±2% settling time are not reached and are reported as `N/R` / `N/A` (never extrapolated).
- Branch current sign convention: `I(C1)` is positive during charging; `I(R1)` and `I(V1)` are negative (`R1 out in ...`).
- `run_parameter_sweep.py` parses each `.raw` twice (once for metrics, once for individual PNGs).
- `capacitor` and `combined` have not yet been re-executed live after the Priority 1 & 2 fixes.
- LTspice 26.1.1 can silently exit `0` without writing outputs inside restricted sandboxes.
