# Rumaila Injection Alignment GIS

A Streamlit app that tests whether planned 2027 activities (RWO, Rigless, NWD, Drilling) sit where injection capacity is short or spare, for Main Pay, Mishrif and Upper Shale separately. No data is included in this repository or preloaded by the app.

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository. Make it private if the code or data is confidential.
2. Upload `app.py`, `requirements.txt` and `README.md`.
3. For the matching colours, use **Add file → Create new file**, type `.streamlit/config.toml` as the name and paste the contents of `config.toml`. The app also runs without it.
4. On share.streamlit.io choose **Create app**, select the repository and set the main file to `app.py`.

Uploaded workbooks are sent to the Streamlit server that runs the app. Check that company policy allows this before using a public cloud with field data.

Run locally (Python 3.11 to 3.13):

    pip install -r requirements.txt
    streamlit run app.py

## Input files

Tables are recognised by column headings, not by sheet name or position.

| Table | Required headings | Also used |
|---|---|---|
| WI capacity | Well Name, Reservoir, Well X, Well Y | Well Status, CPS, Station / Field Manifold, Monthly Reservoir Target, Well Constrained Rate, Injection Capacity Excess, Injection Capacity Deficit |
| Activity register | Well, Surface X, Surface Y, Activity | Date |
| New wells | Target Name, Target X, Target Y | Reservoir, Well Type, Surface X/Y, Spud Date |
| Well coordinates | UNIQUE_ID (`R-001_MP`), X, Y | Panel |
| Facilities | Name, X, Y, Category | CPS |

Shapefiles are uploaded as `.zip` (at least `.shp`; include `.prj` when available). GeoJSON is also accepted. Layers are drawn on the maps, and a polygon layer can clip the surface.

## Method

- **Excess and deficit** come from the workbook. If those columns are absent they are calculated as well constrained rate minus monthly reservoir target.
- **Reservoir of an activity** is taken, in this order, from your setting on *Data check*, the source sheet, the name suffix (`_MP`, `_MI`, `_US`), or the well coordinate register. Wells listed in several reservoirs are matched in each and flagged. Wells with no reservoir are listed and never matched.
- **Matching** uses straight-line distance between the injector and the nearest activity in the same reservoir (250 to 5,000 m).
- **Four groups**: deficit or excess wells, each with or without an activity inside that distance.
- **Injector activity**: NWD targets stated as injectors, or activity wells found in the WI capacity table. Other activities can be near a deficit without restoring injection.
- **Surface**: inverse distance weighting between injectors of one reservoir. It is shown only within the chosen distance of a well. Smoothing of 0 honours every well value exactly.

## Coordinates

Coordinates are drawn exactly as supplied, on an equal-scale grid. The app does not assume WGS 84. Until you declare an EPSG code, distances use the coordinate unit chosen in the sidebar (metre by default).

Declare the project EPSG only when your survey team has confirmed it. It enables layers in other coordinate systems, latitude/longitude in the well card and WGS 84 GeoJSON export. A layer that states another system is held back, with a message, until then.

There is no satellite or street background, because that needs a confirmed coordinate system.

## Exports

PNG (up to 600 dpi), PDF and SVG maps; interactive HTML; Excel results; GeoJSON; CSV from every ranking table.
