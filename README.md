# Water injection planner

Shows where water injection capacity is in excess or in deficit, and which planned activity sits beside it. The slides on the screen can be downloaded as an editable PowerPoint file.

## Run on your computer

1. Install Python 3.10 or newer.
2. Open a terminal in this folder and type:

```
pip install -r requirements.txt
streamlit run app.py
```

The app opens in the browser.

## Files in this folder

| File | What it is |
|---|---|
| `app.py` | The tool |
| `requirements.txt` | Python packages |
| `template.pptx` | Empty PowerPoint file with the fonts. Keep it beside `app.py` |
| `.streamlit/config.toml` | Colours of the app (optional) |

## Input files

Add them in the app, together or one by one. They are not part of this repository.

| File | Sheet or layer | Columns needed |
|---|---|---|
| `1_Injectors.xlsx` | Injectors | Well, Reservoir, Status, Target (bbl/d), Well constrained rate (bbl/d), X, Y. Panel and CPS are optional |
| | CPS | Name, X, Y |
| `2_Activities_2027.xlsx` | Activities | Well, Reservoir, Activity, X, Y. Well type (Producer or Injector) and Start date are optional |
| `3_Map_shapes.zip` | Panels shapefile | Panel |
| | Patterns shapefiles | Reservoir |
| `4_Action_plan.xlsx` (optional) | Action plan | Team, Action, Detail, Water from, Wells, Date 1, Date 2, Label |

All coordinates must be in the same system, in metres.

## How it works

- Excess = well constrained rate minus target. Deficit = target minus well constrained rate.
- Beside = in the same pattern. A well within 100 m of a pattern edge counts for that pattern too. Where a reservoir has no patterns, it means within 1 km.
- Both distances can be changed under Settings.
- Pump station, line and water supply limits are not checked.
- Titles, areas, maps and totals are made from the input files. Nothing is typed into the code.

## Company data

`.gitignore` keeps Excel, CSV, shapefile and zip files out of the repository. Do not put company data in a public repository or on a public server.
