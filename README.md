# Rumaila Water Injection Capacity and Activity Map

No Excel file is bundled or automatically loaded. Upload your own integrated Excel workbook using the sidebar **Browse files** control.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

For Streamlit Community Cloud, upload `app.py` and `requirements.txt` to the root of your GitHub repository, and set the main file path to `app.py`.

The app uses a local projected XY map without inventing a CRS. GeoJSON polygon boundaries are optional and must use the same coordinates as the wells. Capacity difference = well constrained rate - monthly reservoir target. Activity alignment uses same-reservoir spatial proximity, not technical effectiveness.
