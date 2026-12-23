# RC LTspice–Python Integration Test

This folder contains the verified RC low-pass step-response integration and the automated parameter sweep & sensitivity analysis module. Both workflows use the **single original schematic** `circuits\RC_Step_Lowpass_Clean.asc` without modifying it.

## Folder Structure

- `circuits\`
  - `RC_Step_Lowpass.asc` — Preserved original 1 kΩ / 1 µF schematic.
  - `RC_Step_Lowpass_Clean.asc` — Single source schematic executed by both `run_rc_test.py` and `parameter_sweep\run_parameter_sweep.py`.
- `run_rc_test.py` — Runs a single baseline simulation via `SimRunner`, reads `.raw` via `RawRead`, compares against theory (`1 - exp(-t/RC)`), and writes CSV/PNG/JSON outputs.
- `test_rc_expected.py` — Theory helpers and 3 pytest checks verifying the schematic contract, output artifacts, and live RAW comparison values.
- `output\` — Generated artifacts from `run_rc_test.py` (`.net`, `.log`, `.raw`, `.op.raw`, `waveform_time_vout.csv`, `rc_step_response.png`, `verification_result.json`).
- `parameter_sweep\` — Automated resistor, capacitor, and combined R × C sweep module. See [`parameter_sweep\README.md`](parameter_sweep/README.md) for full details.

## Required Environment

- Python `3.11.0` (`C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe`) — do not use `py`.
- LTspice `26.1.1.0` (`C:\Users\inspi\AppData\Local\Programs\ADI\LTspice\LTspice.exe`).
- Python packages: `PyLTSpice 6.0.1`, `spicelib 1.6.4`, `matplotlib 3.10.7`, `numpy 2.2.6`, `pandas 2.3.2`, `openpyxl 3.1.5`, `pytest 9.0.3`.

## Commands

```powershell
Set-Location C:\BLDC_Python_Automation

# Run basic RC step-response test
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" rc_integration_test\run_rc_test.py

# Run all RC & parameter sweep pytest checks (9 tests)
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" -m pytest rc_integration_test\test_rc_expected.py rc_integration_test\parameter_sweep\test_parameter_sweep.py -v

# Run parameter sweeps (all modes or individual)
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" rc_integration_test\parameter_sweep\run_parameter_sweep.py --mode all
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" rc_integration_test\parameter_sweep\run_parameter_sweep.py --mode resistor
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" rc_integration_test\parameter_sweep\run_parameter_sweep.py --mode capacitor
& "C:\Users\inspi\AppData\Local\Programs\Python\Python311\python.exe" rc_integration_test\parameter_sweep\run_parameter_sweep.py --mode combined
```

## Latest Verified Results (2026-12-22)

- `run_rc_test.py`: **PASS** (`2026-12-22 13:58:45`, `okSim=1`, `failSim=0`, `retcode=0`; `t=1 ms`: `0.632120 V`, error `-0.001 mV`; `t=5 ms`: `0.993262 V`, error `0.000 mV`).
- `pytest rc_integration_test\test_rc_expected.py`: **3/3 PASSED**.
- `pytest rc_integration_test\parameter_sweep\test_parameter_sweep.py`: **6/6 PASSED**.
- `run_parameter_sweep.py` uses only actual LTspice `.raw` data; no waveform values are fabricated.

## Note on Existing Extra Files

`circuits\` currently retains historical `RC_Step_Lowpass_Clean - Copy.asc` and earlier `.log`/`.raw` files; `output\` retains legacy `RC_Step_Lowpass.*` files. Cleanup is pending user approval (Priority 3) and has not been performed.
