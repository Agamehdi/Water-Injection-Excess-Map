# Rumaila Water Injection Capacity Intelligence

## Run
```bash
pip install -r requirements.txt
streamlit run app.py
```

The supplied integrated workbook is bundled. Upload a replacement workbook from the sidebar if required.

## Method
Excess = max(Well Constrained Rate - Monthly Reservoir Target, 0).
Deficit = max(Monthly Reservoir Target - Well Constrained Rate, 0).
Activity coverage is a same-reservoir distance screen using a KD-tree; it is not proof of technical effectiveness.

GIS boundaries must be in the same local coordinate reference system as well locations. No automatic WGS84 conversion is applied. Only polygon boundaries are rendered. Default status is Online only.

## Source limitations
The integrated workbook contains only part of the original capacity-rate columns; the app uses the available monthly target and well-constrained rate. Some activities have no unambiguous reservoir assignment. IDW contours are spatial illustrations, not reservoir model forecasts. Rate units are as supplied.
