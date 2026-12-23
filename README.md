# ⚡ RC LTspice–Python Integration Test

A verified **RC Low-Pass Step-Response Simulation** integrated with Python and LTspice, featuring automated parameter sweeps and sensitivity analysis.

This project uses the **single original schematic** `circuits/RC_Step_Lowpass_Clean.asc` for both workflows without modifying the source schematic.

## 🚀 Project Features

- ⚡ Automated RC low-pass step-response simulation.
- 🐍 Python–LTspice integration using `PyLTSpice` and `spicelib`.
- 📈 Waveform generation and visualization.
- 📊 Theoretical vs. simulated output comparison.
- 🔄 Automated resistor, capacitor, and combined R × C parameter sweeps.
- 🧪 Automated testing using `pytest`.
- 📁 CSV, PNG, JSON, RAW, and LOG output generation.

## 📂 Folder Structure

```text
rc_integration_test/
│
├── circuits/
│   ├── RC_Step_Lowpass.asc
│   └── RC_Step_Lowpass_Clean.asc
│
├── output/
│   ├── RC_Step_Lowpass.asc
│   ├── RC_Step_Lowpass.log
│   ├── RC_Step_Lowpass.raw
│   ├── rc_step_response.png
│   ├── waveform_time_vout.csv
│   └── verification_result.json
│
├── parameter_sweep/
│   ├── README.md
│   ├── parameter_sweep_config.json
│   ├── run_parameter_sweep.py
│   ├── test_parameter_sweep.py
│   └── results/
│
├── run_rc_test.py
├── test_rc_expected.py
└── README.md
```

### 📌 Main Files

| File | Description |
|---|---|
| `run_rc_test.py` | Runs baseline simulation using `SimRunner`, reads RAW data using `RawRead`, and generates verification outputs. |
| `test_rc_expected.py` | Contains theoretical helpers and 3 pytest checks. |
| `parameter_sweep/run_parameter_sweep.py` | Executes resistor, capacitor, and combined R × C sweeps. |
| `parameter_sweep/test_parameter_sweep.py` | Contains 6 automated parameter-sweep tests. |
| `output/` | Stores generated simulation results and plots. |

For detailed parameter sweep documentation, see [`parameter_sweep/README.md`](parameter_sweep/README.md).

## 🛠️ Required Environment

- **Python:** 3.11.0
- **LTspice:** 26.1.1.0
- **PyLTSpice:** 6.0.1
- **spicelib:** 1.6.4
- **Matplotlib:** 3.10.7
- **NumPy:** 2.2.6
- **Pandas:** 2.3.2
- **Openpyxl:** 3.1.5
-
