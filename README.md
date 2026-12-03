# Report-App (RF GLOBAL REPORT)

Desktop app (Python + PyQt5) that turns EMVCo PICC analog test reports into a PowerPoint.

- **Inputs**: FIME reports (`.docx`), Keolabs reports (`.pdf`, read with `pdftotext`), Combination test
  reports from the internal bench (`.xlsx` / `.txt`).
- **Outputs**: two kinds of PowerPoint:
  - **FIME / Keolabs correlation**: samples compared with each other, then the two benches compared for each sample.
  - **Project evaluation** (Thales template): summary, conclusion, 3D position views, FDT, LMA, Combination tests.

Start the app with `python main.py`.

## How the code is organised

The data goes through the files in this order: **read → compute → draw → write**.

| File | Role |
|------|------|
| `parsers.py` | **Read** one report file (FIME / Keolabs) → `Report` object (verdicts, LMA, FDT, CAB111). |
| `combination.py` | **Read** one Combination report (`.xlsx` / `.txt`) → `CombiReport` object with its scores. |
| `analysis.py` | **Compute**: one sample FIME vs Keolabs (`analyse_sample`), several samples together (`compare_samples`). |
| `charts.py` | **Draw** every chart (matplotlib → PNG). |
| `pptx_writer.py` | **Write** the `.pptx` file (small home-made writer: text, shapes, images, tables). |
| `report.py` | Slides of the **correlation** report (`build_report`). |
| `report_eval.py` | Slides of the **evaluation** report (`evaluate`, `build_eval_report`). |
| `excel_view.py` + `excel_view.ps1` | Optional 3D view drawn by Excel (Windows only, falls back to `charts.py`). |
| `ui.py` | Look of the app: light / dark theme, style sheet, icons, small widgets. |
| `main.py` | The window: the 3 steps (Samples, Settings, Generate) and the background generation. |

## Words used in the code

- **position**: 3 digits `zrp` (z = height in cm, r = radius, p = angle), e.g. `'013'`.
- **point**: a `(test, position)` pair, e.g. `('CA131', '013')`.
- **run**: one report file; a sample can have several runs on each bench.
- **majority verdict**: when a bench has several runs, a point is PASS if more than half of the runs are PASS,
  otherwise it takes the most severe verdict (FAIL > INC > ENV > NA). See `analysis.combine_verdicts`.
- **LMA (CA131)**: load modulation amplitude, Vpp min per position (mV).
- **FDT (CA144)**: frame delay time, compared as a margin vs the nominal FDT, in 1/fc.
- **CAB111**: influence on the field, ratio R = card / reference.

## Where to change things

- Thresholds (FDT range, excluded tests, test names): top of `analysis.py`.
- Text or layout of a slide: `report.py` or `report_eval.py` (one function per slide or group of slides).
- Look of a chart: `charts.py`.
- Colors of the app: `LIGHT` / `DARK` in `ui.py`.
