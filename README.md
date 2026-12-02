# Gradeability Application

A Windows desktop tool for reviewing vehicle gradeability test data. It calculates achieved gradient from test inputs, detects candidate climb events in vehicle signal logs, classifies runs, and exports an Excel report.

## Features

- Calculate achieved gradient from predicted and tested gradients and vehicle weights.
- Load CSV and Excel (.xlsx) signal logs.
- Detect and map common signal names for time, accelerator pedal, engine speed, vehicle speed, gear, and engine torque.
- Identify climb events and classify runs as successful, unsuccessful, or warmup.
- Export an Excel workbook with event summaries and supporting data.

The event detector thresholds and timing rules are defined near the top of [Appfinal.py](Appfinal.py). Check these values against your vehicle and test procedure before use.

## Requirements

- Windows
- Python 3.10 or newer
- Tkinter (included with most Windows Python installations)

Install the Python packages:

```powershell
py -m pip install -r requirements.txt
```

## Run

From the project directory:

```powershell
py Appfinal.py
```

## Try the sample data

1. Start the application with `py Appfinal.py`.
2. Load [sample_data/synthetic_climb_log.csv](sample_data/synthetic_climb_log.csv).
3. Review the detected signal mapping, run climb detection, and choose where to save the Excel report.

The sample contains synthetic demonstration data sampled at 2 Hz. It includes a sustained high-load segment, an approach, and a cooldown. Its columns are `Time (s)`, `APP_r`, `Epm_nEng`, `VehV_v`, `Tra_numGear`, and `ActMod_trqCrS_f`, which match aliases recognized by the application.

## Input signals

The application uses time, accelerator pedal position, engine speed, vehicle speed, transmission gear, and engine torque. Common header aliases are mapped in `map_signals()`. For Excel workbooks, the app also searches the first 120 rows of each worksheet for a likely signal header.

## Output

The app writes an Excel workbook (.xlsx) with event summaries and supporting report sheets. Choose an output location in the save dialog.

## Notes

- The sample CSV is synthetic and contains no measured vehicle, customer, or personal data.
- This project is a data-review aid. Confirm classifications and calculations against your test protocol before using them for engineering decisions.
- The embedded Python runtime is not included; install dependencies with pip as shown above.
