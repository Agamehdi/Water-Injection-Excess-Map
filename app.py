"""Rumaila Injection Alignment GIS.

Tests whether planned 2027 activities sit where the reservoir has injection capacity
excess or deficit. Nothing is preloaded: every number and coordinate comes from the
files uploaded in the sidebar.
"""
from __future__ import annotations

import base64
import html
import io
import json
import re
import tempfile
import zipfile
from pathlib import Path

import contourpy
import geopandas as gpd
import matplotlib

matplotlib.use("Agg")
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import shapely
import streamlit as st
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.colors import LinearSegmentedColormap, to_hex
from matplotlib.figure import Figure
from matplotlib.lines import Line2D
from matplotlib.patches import PathPatch
from matplotlib.path import Path as MplPath
from matplotlib.ticker import FuncFormatter, MaxNLocator
from PIL import Image
from plotly.subplots import make_subplots
from pyproj import CRS, Transformer
from scipy.ndimage import zoom as nd_zoom
from scipy.spatial import cKDTree
from shapely.geometry import MultiPolygon, Polygon
from shapely.geometry.polygon import orient
from shapely.ops import unary_union

st.set_page_config(page_title="Rumaila Injection Alignment GIS", page_icon="💧",
                   layout="wide", initial_sidebar_state="expanded")

# ───────────────────────────── constants ─────────────────────────────
RESERVOIRS = ["Main Pay", "Mishrif", "Upper Shale"]
RES_ALIASES = {"mainpay": "Main Pay", "mp": "Main Pay",
               "mishrif": "Mishrif", "mish": "Mishrif", "mi": "Mishrif",
               "uppershale": "Upper Shale", "us": "Upper Shale"}
ACT_TYPES = ["RWO", "Rigless", "NWD", "Drilling"]
ACT_SYMBOL = {"RWO": "diamond", "Rigless": "triangle-up", "NWD": "star", "Drilling": "square"}
ACT_MPL = {"RWO": "D", "Rigless": "^", "NWD": "*", "Drilling": "s"}
CATS = ["Deficit – with activity", "Deficit – no activity",
        "Excess – with activity", "Excess – no activity"]
CAT_SYMBOL = {CATS[0]: "circle", CATS[1]: "x", CATS[2]: "diamond", CATS[3]: "circle-open"}
CAT_MPL = {CATS[0]: "o", CATS[1]: "X", CATS[2]: "D", CATS[3]: "o"}
BAL = "Balanced"
FT = {"metre": 1.0, "foot (international)": 0.3048, "foot (US survey)": 1200 / 3937}
EXPORT_CFG = {"scrollZoom": True, "displaylogo": False,
              "modeBarButtonsToRemove": ["select2d", "lasso2d", "autoScale2d"],
              "toImageButtonOptions": {"format": "png", "scale": 4, "filename": "rumaila_map"}}

TOKENS = {
    "light": dict(ink="#12212e", ink2="#506373", line="#d8e1e8", card="#ffffff", canvas="#f5f8fa",
                  grid="#dfe7ed", accent="#0b6e99", ring="#ffffff", zero="#9aa9b5",
                  exc="#1a73a7", dfc="#d9502c",
                  act={"RWO": "#6a35e0", "Rigless": "#0a9a70", "NWD": "#b3126b", "Drilling": "#b07800"},
                  cat=dict(zip(CATS, ["#0b8f7a", "#d63a2f", "#c98500", "#4a7fd0"]))),
    "dark": dict(ink="#e8eff5", ink2="#9db0bf", line="#263a4b", card="#132231", canvas="#0f1a26",
                 grid="#1f3040", accent="#46b1cd", ring="#0f1a26", zero="#5f7484",
                 exc="#46b1cd", dfc="#e77a3c",
                 act={"RWO": "#8a6bff", "Rigless": "#19b08a", "NWD": "#c23a80", "Drilling": "#c49518"},
                 cat=dict(zip(CATS, ["#1aa890", "#d63a4a", "#c4971c", "#4f80dd"]))),
}
RAMPS = {
    "Aquifer blue": {"light": ["#eef7fb", "#bfe3ee", "#7cc4dc", "#3a9cc4", "#1a73a7", "#0e4c7f", "#0a2f57"],
                     "dark": ["#12263a", "#14425f", "#15648a", "#1f8ab0", "#46b1cd", "#8ad4e3", "#d6f3f7"]},
    "Ember": {"light": ["#fff5ea", "#fdd9b0", "#fbb074", "#f07f45", "#d9502c", "#ab2a22", "#6f1419"],
              "dark": ["#2a1c1c", "#552420", "#8a3222", "#c04a28", "#e77a3c", "#f8b068", "#fde3b5"]},
    "Teal": {"light": ["#eefaf6", "#c0e9dd", "#86d0bf", "#45ad9b", "#1c857a", "#0c5f5a", "#073d3c"],
             "dark": ["#10282a", "#0f4644", "#11685f", "#1d8c7c", "#4db39d", "#93d6c3", "#dcf5ec"]},
    "Magenta": {"light": ["#fdf1f7", "#f7cfe1", "#eda0c4", "#db69a0", "#bd3a7d", "#8d1f5c", "#58123b"],
                "dark": ["#2a1723", "#51203e", "#7e2a5d", "#ae3f80", "#d56ba4", "#eca3c8", "#fae0ee"]},
}
for _n in ("viridis", "cividis", "magma", "YlGnBu", "YlOrRd"):
    _c = [to_hex(matplotlib.colormaps[_n](i)) for i in np.linspace(0, 1, 9)]
    RAMPS[_n] = {"light": _c, "dark": _c[::-1] if _n.startswith("Yl") else _c}


# ───────────────────────────── helpers ─────────────────────────────
def norm(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def esc(s) -> str:
    return html.escape(str(s))


def canon_res(v) -> str:
    return RES_ALIASES.get(norm(v), str(v).strip())


def key_name(v) -> str:
    return re.sub(r"\s+", "", str(v)).upper()


def fmt(v, d=0) -> str:
    return "–" if v is None or pd.isna(v) else f"{v:,.{d}f}"


def short(v) -> str:
    a = abs(v)
    if a >= 1e6:
        return f"{v / 1e6:,.2f}M"
    return f"{v / 1e3:,.1f}k" if a >= 1e4 else f"{v:,.0f}"


def pct(a, b) -> str:
    return "–" if not b else f"{100 * a / b:.0f}%"


# ───────────────────────────── file readers ─────────────────────────────
SPECS = {
    "wells": (["wellname", "reservoir", "wellx", "welly"], {
        "Well": ["wellname"], "Status": ["wellstatus", "status"], "Reservoir": ["reservoir"], "CPS": ["cps"],
        "Station": ["stationfieldmanifold", "manifold", "fieldmanifold", "station"],
        "Target": ["monthlyreservoirtarget", "reservoirtarget"], "Rate": ["wellconstrainedrate"],
        "SSTarget": ["consolidatedsstarget"], "Diff": ["capacitydifferencewelltarget", "capacitydifference"],
        "Excess": ["injectioncapacityexcess", "capacityexcess"],
        "Deficit": ["injectioncapacitydeficit", "capacitydeficit"],
        "X": ["wellx"], "Y": ["welly"], "Panel": ["panel"], "ManifoldMatch": ["manifoldmatch"]}),
    "register": (["well", "activity", "surfacex", "surfacey"], {
        "Date": ["date"], "Name": ["well"], "SX": ["surfacex"], "SY": ["surfacey"], "Type": ["activity"]}),
    "nwd": (["targetname", "targetx", "targety"], {
        "Reservoir": ["reservoir"], "Name": ["targetname"], "WellType": ["welltype"], "X": ["targetx"],
        "Y": ["targety"], "SX": ["surfacex"], "SY": ["surfacey"], "Date": ["spuddate"],
        "EndDate": ["rigreleasedate"]}),
    "coords": (["uniqueid", "x", "y"], {"UID": ["uniqueid"], "Panel": ["panel"], "X": ["x"], "Y": ["y"]}),
    "facilities": (["name", "x", "y", "category"], {
        "Name": ["name"], "X": ["x"], "Y": ["y"], "Category": ["category"], "CPS": ["cps"]}),
}


@st.cache_data(show_spinner="Reading workbook…")
def read_workbook(data: bytes, fname: str) -> dict:
    """Recognise tables by their column headings, wherever the header row sits."""
    out, meta, log = {k: [] for k in SPECS}, {}, []
    with pd.ExcelFile(io.BytesIO(data)) as book:
        sheets = {s: book.parse(s, header=None) for s in book.sheet_names}
    for sheet, raw in sheets.items():
        found = None
        for i in range(min(30, len(raw))):
            heads = [norm(v) if pd.notna(v) else "" for v in raw.iloc[i]]
            for kind, (need, cols) in SPECS.items():
                if all(n in heads for n in need):
                    found = (i, kind, heads, cols)
                    break
            if found:
                break
        if not found:
            for row in raw.itertuples(index=False):
                vals = [v for v in row if pd.notna(v)]
                if len(vals) == 2 and norm(vals[0]) in ("coordinatesystem", "units", "dataqualityalert"):
                    meta[str(vals[0]).strip()] = str(vals[1]).strip()
                elif len(vals) == 1 and str(vals[0]).startswith("DATA QUALITY ALERT"):
                    meta["DATA QUALITY ALERT"] = str(vals[0])[18:].strip()
            log.append(dict(File=fname, Sheet=sheet, Recognised="not a data table", Rows=0))
            continue
        i, kind, heads, cols = found
        body = raw.iloc[i + 1:]
        df = pd.DataFrame({k: body.iloc[:, next(heads.index(a) for a in al if a in heads)].to_numpy()
                           for k, al in cols.items() if any(a in heads for a in al)})
        df = df.dropna(how="all")
        idc = next(c for c in ("Well", "Name", "UID") if c in df)
        df = df[df[idc].notna()].copy()
        df[idc] = df[idc].astype(str).str.strip()
        for c in ("X", "Y", "SX", "SY", "Target", "Rate", "SSTarget", "Diff", "Excess", "Deficit"):
            if c in df:
                df[c] = pd.to_numeric(df[c], errors="coerce")
        for c in ("Date", "EndDate"):
            if c in df:
                df[c] = pd.to_datetime(df[c], errors="coerce")
        df["Source"] = sheet
        out[kind].append(df)
        log.append(dict(File=fname, Sheet=sheet, Recognised=kind, Rows=len(df)))
    return dict(tables=out, meta=meta, log=log)


@st.cache_data(show_spinner=False)
def merge_books(books: list[dict]) -> dict:
    t = {k: pd.concat(p, ignore_index=True) if (p := [d for b in books for d in b["tables"][k]])
         else pd.DataFrame() for k in SPECS}
    meta = {k: v for b in books for k, v in b["meta"].items()}
    issues = []
    w = t["wells"]
    if not w.empty:
        for c in ("Status", "CPS", "Station"):
            w[c] = w[c].fillna("Not stated").astype(str).str.strip() if c in w else "Not stated"
        w["Reservoir"] = w["Reservoir"].map(canon_res)
        if "Diff" not in w and {"Rate", "Target"} <= set(w):
            w["Diff"] = w.Rate - w.Target
        if "Excess" not in w and "Diff" in w:
            w["Excess"] = w.Diff.clip(lower=0)
        if "Deficit" not in w and "Diff" in w:
            w["Deficit"] = w.Diff.clip(upper=0)
        for c in ("Target", "Rate", "Diff", "Excess", "Deficit"):
            if c not in w:
                w[c] = np.nan
        w["Deficit"] = w.Deficit.abs()
        w["Manifold"] = np.where(w.Station.str.upper().str.startswith("CPS"), w.Station, w.CPS + "-" + w.Station)
        n = w.duplicated(["Well", "Reservoir"]).sum()
        if n:
            issues.append(("Check", f"{n} repeated well + reservoir rows; the first of each is used."))
            w = w.drop_duplicates(["Well", "Reservoir"])
        bad = w[w[["X", "Y", "Excess", "Deficit"]].isna().any(axis=1)]
        if len(bad):
            issues.append(("Check", f"{len(bad)} injector rows lack a coordinate or capacity value and are left out: "
                           + ", ".join(bad.Well.head(12))))
            w = w.drop(bad.index)
        mism = ((w.Excess - w.Deficit) - (w.Rate - w.Target)).abs() > 1
        issues.append(("Check", f"{int(mism.sum())} wells where excess/deficit does not equal rate − target: "
                       + ", ".join(w.Well[mism].head(12))) if mism.any() else
                      ("OK", "Excess and deficit equal well constrained rate − monthly target on every row."))
        t["wells"] = w.reset_index(drop=True)
    if not t["facilities"].empty:
        f = t["facilities"].dropna(subset=["X", "Y"])
        t["facilities"] = f.drop_duplicates(["Name", "Category", "X", "Y"]).reset_index(drop=True)
    c = t["coords"]
    if not c.empty:
        ex = c.UID.str.extract(r"^(.*)_([^_]+)$")
        c["Base"], c["Code"] = ex[0].fillna(c.UID).map(key_name), ex[1].fillna("")
        miss = c[c[["X", "Y"]].isna().any(axis=1)]
        if len(miss):
            issues.append(("Check", "Coordinate register rows with a missing X or Y: " + ", ".join(miss.UID.head(8))))
    return dict(t=t, meta=meta, issues=issues, log=[r for b in books for r in b["log"]])


@st.cache_data(show_spinner=False)
def build_activities(register, nwd, coords, wells, overrides: dict, position: str):
    """One row per activity entry and reservoir. Reservoirs are never guessed: each row says how it was set."""
    rows = []
    wi = set(wells.Well.map(key_name)) if len(wells) else set()
    # The I/P letter in target names is used only if it agrees with every stated well type.
    code_ok = False
    if len(nwd) and "WellType" in nwd:
        let = nwd.Name.str.extract(r"^[NS]([IP])_")[0]
        code_ok = bool((let.map({"I": "injector", "P": "producer"}) == nwd.WellType.astype(str).str.lower()).all())

    def role_of(name, stated=None):
        if stated is not None and pd.notna(stated):
            return str(stated).strip().title()
        if key_name(name) in wi:
            return "WI injector"
        m = re.match(r"^[NS]([IP])_", str(name))
        if m and code_ok:
            return {"I": "Injector", "P": "Producer"}[m[1]]
        return "Not in WI register"

    for i, r in enumerate(nwd.itertuples(index=False) if len(nwd) else []):
        rows.append(dict(Entry=f"N{i}", Name=r.Name, Type="NWD", Reservoir=canon_res(getattr(r, "Reservoir", "")),
                         Basis="Stated in source", X=r.X, Y=r.Y, SX=getattr(r, "SX", np.nan),
                         SY=getattr(r, "SY", np.nan), Date=getattr(r, "Date", pd.NaT),
                         Role=role_of(r.Name, getattr(r, "WellType", None)), Location="Target"))
    groups = {k: g for k, g in coords.groupby("Base")} if len(coords) else {}
    for i, r in enumerate(register.itertuples(index=False) if len(register) else []):
        typ = next((a for a in ACT_TYPES if norm(a) == norm(r.Type)), str(r.Type).strip())
        base = dict(Entry=f"R{i}", Name=r.Name, Type=typ, SX=r.SX, SY=r.SY, Date=getattr(r, "Date", pd.NaT),
                    Role=role_of(r.Name))
        g, k = groups.get(key_name(r.Name)), key_name(r.Name)
        suffix = re.search(r"_([A-Za-z0-9]+)$", r.Name)
        opts = []
        if k in overrides:
            opts, basis = [(v, None) for v in overrides[k]], "Set by user"
        elif suffix and norm(suffix[1]) in RES_ALIASES:
            opts, basis = [(RES_ALIASES[norm(suffix[1])], None)], "Name suffix"
        elif g is not None:
            opts = [(RES_ALIASES.get(norm(q.Code), q.Code), (q.X, q.Y)) for q in g.itertuples()]
            basis = "Coordinate register" if len(opts) == 1 else "Coordinate register, several reservoirs"
        if not opts:
            opts, basis = [("Unresolved", None)], "No reservoir found"
        for res, xy in opts:
            if xy is None and g is not None:
                hit = [(q.X, q.Y) for q in g.itertuples() if RES_ALIASES.get(norm(q.Code), q.Code) == res]
                xy = hit[0] if hit else None
            use = position == "Reservoir location" and xy is not None and not pd.isna(xy[0]) and not pd.isna(xy[1])
            rows.append({**base, "Reservoir": res, "Basis": basis, "X": xy[0] if use else r.SX,
                         "Y": xy[1] if use else r.SY, "Location": "Reservoir location" if use else "Surface"})
    cols = ["Entry", "Name", "Type", "Reservoir", "Basis", "Role", "Date", "X", "Y", "SX", "SY", "Location"]
    a = pd.DataFrame(rows, columns=cols)
    a["Date"] = pd.to_datetime(a["Date"], errors="coerce")
    a["InjectorSide"] = a.Role.isin(["WI injector", "Injector"])
    a["Ambiguous"] = a.Basis.eq("Coordinate register, several reservoirs")
    return a


def to_sites(a: pd.DataFrame) -> pd.DataFrame:
    """Repeat visits to one well by one activity type are one site on the map."""
    cols = ["Site", "Name", "Type", "Reservoir", "Role", "InjectorSide", "Basis", "Ambiguous", "Location",
            "X", "Y", "SX", "SY", "Entries", "First", "Last"]
    a = a.dropna(subset=["X", "Y"])
    if a.empty:
        return pd.DataFrame(columns=cols)
    g = a.groupby(["Reservoir", "Type", "Name"], sort=False)
    s = g.agg(Role=("Role", "first"), InjectorSide=("InjectorSide", "first"), Basis=("Basis", "first"),
              Ambiguous=("Ambiguous", "first"), Location=("Location", "first"), X=("X", "first"), Y=("Y", "first"),
              SX=("SX", "first"), SY=("SY", "first"), Entries=("Entry", "nunique"), First=("Date", "min"),
              Last=("Date", "max")).reset_index()
    s["Site"] = s.Type + " | " + s.Name + " | " + s.Reservoir
    return s[cols]


@st.cache_data(show_spinner="Reading map layer…")
def read_layer(data: bytes, fname: str):
    """Return (GeoDataFrame, crs_wkt or None, stated?) without assuming a CRS the file does not state."""
    if fname.lower().endswith(".zip"):
        with zipfile.ZipFile(io.BytesIO(data)) as z, tempfile.TemporaryDirectory() as tmp:
            keep = [i for i in z.infolist() if not i.is_dir() and
                    Path(i.filename).suffix.lower() in (".shp", ".shx", ".dbf", ".prj", ".cpg")
                    and "__MACOSX" not in i.filename]
            if sum(i.file_size for i in keep) > 800e6:
                raise ValueError("the unzipped layer is larger than 800 MB")
            parts = {}
            for i in keep:
                p = Path(i.filename)
                parts.setdefault(str(p.with_suffix("")), []).append((p.suffix.lower(), i))
            frames = []
            for n, items in enumerate(parts.values()):
                if ".shp" not in [e for e, _ in items]:
                    continue
                for ext, i in items:
                    (Path(tmp) / f"layer{n}{ext}").write_bytes(z.read(i))
                with_shx = {"SHAPE_RESTORE_SHX": "YES"}
                import pyogrio
                pyogrio.set_gdal_config_options(with_shx)
                frames.append(gpd.read_file(Path(tmp) / f"layer{n}.shp"))
            if not frames:
                raise ValueError("no .shp file inside the zip")
            crss = {f.crs.to_wkt() if f.crs else None for f in frames}
            if len(crss) > 1:
                raise ValueError("the zip mixes layers with different coordinate systems; upload them separately")
            g, crs = pd.concat([f[["geometry"]] for f in frames], ignore_index=True), crss.pop()
        g = gpd.GeoDataFrame(g, geometry="geometry")
        return g[["geometry"]].set_crs(None, allow_override=True), crs
    doc = json.loads(data.decode("utf-8-sig"))
    if doc.get("type") == "FeatureCollection":
        geoms = [f.get("geometry") for f in doc.get("features", [])]
    elif doc.get("type") == "Feature":
        geoms = [doc.get("geometry")]
    else:
        geoms = [doc]
    geoms = [shapely.from_geojson(json.dumps(x)) for x in geoms if x]
    if not geoms:
        raise ValueError("no geometry found")
    g = gpd.GeoDataFrame(geometry=geoms)
    crs = None
    name = ((doc.get("crs") or {}).get("properties") or {}).get("name")
    b = g.total_bounds
    if name:
        crs = CRS.from_user_input(name).to_wkt()
    elif abs(b).max() <= 180 and max(abs(b[1]), abs(b[3])) <= 90:
        crs = CRS.from_epsg(4326).to_wkt()  # GeoJSON standard (RFC 7946) when values are degrees
    return g, crs


def place_layer(g, crs_wkt, project_crs, data_box):
    """Bring a layer into the project grid, or explain why it cannot be placed."""
    if crs_wkt and project_crs:
        out = gpd.GeoDataFrame(geometry=g.geometry.values, crs=CRS.from_wkt(crs_wkt)).to_crs(project_crs)
        return out.set_crs(None, allow_override=True), "Reprojected to the declared grid"
    b = g.total_bounds
    x0, y0, x1, y1 = data_box
    pad = max(x1 - x0, y1 - y0)
    near = b[0] < x1 + pad and b[2] > x0 - pad and b[1] < y1 + pad and b[3] > y0 - pad
    if near:
        return g, "Drawn with raw coordinates; same grid as the wells is assumed, not verified"
    why = ("The layer states its own coordinate system. Declare the project grid (EPSG) in the sidebar to place it."
           if crs_wkt else "The layer has no coordinate system and its coordinates do not fall near the wells.")
    return None, why


# ───────────────────────────── spatial engine ─────────────────────────────
@st.cache_data(show_spinner=False)
def align(wells: pd.DataFrame, sites: pd.DataFrame, radius_m: float, unit_m: float, threshold: float):
    """Distance matching inside each reservoir only."""
    w, s = wells.copy(), sites.copy()
    w["NearestM"], w["Nearest"], w["NearestType"] = np.nan, "", ""
    w["SitesInRadius"], w["ExcessNearby"] = 0, 0.0
    s["DeficitNear"], s["ExcessNear"], s["WellsNear"] = 0.0, 0.0, 0
    s["NearestWell"], s["NearestWellM"] = "", np.nan
    r = radius_m / unit_m
    for res in w.Reservoir.unique():
        wi = w.index[w.Reservoir == res]
        si = s.index[s.Reservoir == res]
        wxy = w.loc[wi, ["X", "Y"]].to_numpy(float)
        wt = cKDTree(wxy)
        on = w.loc[wi, "Status"].str.lower().eq("online").to_numpy()
        exc, dfc = w.loc[wi, "Excess"].to_numpy(float), w.loc[wi, "Deficit"].to_numpy(float)
        w.loc[wi, "ExcessNearby"] = [sum(exc[j] for j in n if on[j] and j != k)
                                     for k, n in enumerate(wt.query_ball_point(wxy, r))]
        if not len(si):
            continue
        sxy = s.loc[si, ["X", "Y"]].to_numpy(float)
        tree = cKDTree(sxy)
        d, j = tree.query(wxy)
        w.loc[wi, "NearestM"] = d * unit_m
        w.loc[wi, "Nearest"] = s.loc[si, "Name"].to_numpy()[j]
        w.loc[wi, "NearestType"] = s.loc[si, "Type"].to_numpy()[j]
        w.loc[wi, "SitesInRadius"] = [len(n) for n in tree.query_ball_point(wxy, r)]
        hits = wt.query_ball_point(sxy, r)
        s.loc[si, "DeficitNear"] = [dfc[n].sum() if n else 0.0 for n in hits]
        s.loc[si, "ExcessNear"] = [exc[n].sum() if n else 0.0 for n in hits]
        s.loc[si, "WellsNear"] = [len(n) for n in hits]
        d2, j2 = wt.query(sxy)
        s.loc[si, "NearestWell"] = w.loc[wi, "Well"].to_numpy()[j2]
        s.loc[si, "NearestWellM"] = d2 * unit_m
    covered = w.NearestM <= radius_m
    isd, ise = w.Deficit > threshold, w.Excess > threshold
    w["Category"] = np.select([isd & covered, isd, ise & covered, ise], CATS, BAL)
    dn, en = s.DeficitNear > threshold, s.ExcessNear > threshold
    s["Context"] = np.select([dn & en, dn, en], ["Deficit and excess", "Deficit only", "Excess only"],
                             "No excess or deficit within distance")
    return w, s


@st.cache_data(show_spinner="Interpolating…", max_entries=40)
def idw_surface(x, y, v, power, k, smooth, radius, n, clip_wkb):
    """Inverse distance weighting, shown only within `radius` of a control well."""
    pts = np.column_stack([x, y])
    mask = unary_union(shapely.buffer(shapely.points(pts), radius, quad_segs=24))
    mask = mask.buffer(radius * .45).buffer(-radius * .45)
    if clip_wkb:
        mask = mask.intersection(shapely.from_wkb(clip_wkb))
    if mask.is_empty:
        return None
    x0, y0, x1, y1 = mask.bounds
    step = max(x1 - x0, y1 - y0) / n
    gx, gy = np.arange(x0 - step, x1 + 2 * step, step), np.arange(y0 - step, y1 + 2 * step, step)
    X, Y = np.meshgrid(gx, gy)
    k = min(k, len(pts))
    d, j = cKDTree(pts).query(np.column_stack([X.ravel(), Y.ravel()]), k=k)
    d, j = d.reshape(-1, k), j.reshape(-1, k)
    wgt = 1 / np.maximum(np.sqrt(d ** 2 + smooth ** 2), 1e-6) ** power
    z = (wgt * np.asarray(v)[j]).sum(1) / wgt.sum(1)
    return dict(gx=gx, gy=gy, z=z.reshape(X.shape), mask=shapely.to_wkb(mask))


def polys(g):
    if g.is_empty:
        return []
    if g.geom_type == "Polygon":
        return [g]
    return [p for q in getattr(g, "geoms", []) for p in polys(q)]


def lines_of(g):
    if g.is_empty:
        return []
    if g.geom_type in ("LineString", "LinearRing"):
        return [g]
    return [p for q in getattr(g, "geoms", []) for p in lines_of(q)]


@st.cache_data(show_spinner=False, max_entries=40)
def contour_geometry(surf, levels: tuple):
    mask = shapely.from_wkb(surf["mask"])
    shapely.prepare(mask)
    z = np.clip(surf["z"], levels[0], levels[-1] - 1e-9 * (levels[-1] - levels[0] + 1))
    gen = contourpy.contour_generator(surf["gx"], surf["gy"], z, fill_type="OuterOffset")
    bands, isolines = [], []
    for a, b in zip(levels[:-1], levels[1:]):
        ps = []
        for pt, off in zip(*gen.filled(a - 1 if a == levels[0] else a, b)):  # include exact zeros
            rings = [pt[off[i]:off[i + 1]] for i in range(len(off) - 1)]
            p = Polygon(rings[0], [r for r in rings[1:] if len(r) > 3]) if len(rings[0]) > 3 else None
            if p is not None:
                ps.append(p if p.is_valid else p.buffer(0))
        g = unary_union(ps).intersection(mask) if ps else MultiPolygon()
        bands.append(shapely.to_wkb(MultiPolygon([orient(p) for p in polys(g)])))
    for lv in levels[1:-1]:
        ls = [shapely.LineString(p) for p in gen.lines(lv) if len(p) > 1]
        g = shapely.MultiLineString(ls).intersection(mask) if ls else MultiPolygon()
        isolines.append((lv, shapely.to_wkb(g)))
    return bands, isolines


@st.cache_data(show_spinner=False, max_entries=20)
def heat_image(surf, vmin, vmax, ramp: tuple, up=4):
    z = nd_zoom(surf["z"], up, order=1)
    gx = np.linspace(surf["gx"][0], surf["gx"][-1], z.shape[1])
    gy = np.linspace(surf["gy"][0], surf["gy"][-1], z.shape[0])
    cm = LinearSegmentedColormap.from_list("r", list(ramp), 256)
    rgba = (cm(np.clip((z - vmin) / max(vmax - vmin, 1e-9), 0, 1)) * 255).astype(np.uint8)
    mask = shapely.from_wkb(surf["mask"])
    shapely.prepare(mask)
    X, Y = np.meshgrid(gx, gy)
    rgba[..., 3] = np.where(shapely.contains_xy(mask, X, Y), 255, 0)
    buf = io.BytesIO()
    Image.fromarray(rgba[::-1]).save(buf, "PNG", compress_level=3)
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode(), rgba[::-1], (gx[0], gx[-1], gy[0], gy[-1])


def make_levels(values, n, manual_max):
    pos = values[values > 0]
    top = manual_max if manual_max else (float(np.percentile(pos, 98)) if len(pos) else 1.0)
    lv = MaxNLocator(nbins=n, steps=[1, 2, 2.5, 5, 10]).tick_values(0, top)
    lv = lv[lv >= 0]
    if manual_max:
        lv = np.append(lv[lv < top * .999], top)
    return tuple(float(a) for a in lv)


def ring_xy(ps):
    xs, ys = [], []
    for p in ps:
        for r in [p.exterior, *p.interiors]:
            c = np.asarray(r.coords)
            xs += [*c[:, 0], None]
            ys += [*c[:, 1], None]
    return xs, ys


def nice_step(span):
    raw = span / 5
    m = 10 ** np.floor(np.log10(raw))
    return next(s * m for s in (1, 2, 5, 10) if s * m >= raw * .7)


# ───────────────────────────── interactive map ─────────────────────────────
def well_hover(w, unit):
    u = f" {esc(unit)}" if unit else ""
    return [f"<b>{esc(r.Well)}</b> · {esc(r.Status)}<br>{esc(r.Reservoir)} · {esc(r.Manifold)}<br>"
            f"Target {fmt(r.Target)}{u}<br>Well constrained rate {fmt(r.Rate)}{u}<br>"
            f"Excess <b>{fmt(r.Excess)}</b> · Deficit <b>{fmt(r.Deficit)}</b><br>"
            f"Nearest activity: {esc(r.Nearest) + ' ' + esc(r.NearestType) + ', ' + fmt(r.NearestM) + ' m' if r.Nearest else 'none in this reservoir'}"
            f"<br>X {r.X:,.0f} · Y {r.Y:,.0f}" for r in w.itertuples()]


def site_dates(r):
    if pd.isna(r.First):
        return "date not supplied"
    a, b = r.First.strftime("%d %b %Y"), r.Last.strftime("%d %b %Y")
    return a if a == b else f"{a} → {b}"


def site_hover(s):
    return [f"<b>{esc(r.Name)}</b> · {esc(r.Type)}<br>{esc(r.Reservoir)} · {esc(r.Role)}<br>{site_dates(r)}"
            f" · {r.Entries} entr{'y' if r.Entries == 1 else 'ies'}<br>Within distance: deficit {fmt(r.DeficitNear)}, "
            f"excess {fmt(r.ExcessNear)}<br>Reservoir set by: {esc(r.Basis)}<br>Position: {esc(r.Location)}"
            for r in s.itertuples()]


def halo_css(T):
    return ", ".join(f"0 0 {b}px {T['card']}" for b in (2, 2, 3, 4))


def pick_labels(q, F, bbox, cfg):
    """Largest first; a label that would sit on another one is left out until the user zooms in."""
    if cfg["labels"] != "Largest":
        return q
    h = bbox[3] - bbox[1]
    dx, dy = .06 * h, (.03 if cfg["label_values"] else .017) * h
    taken = [(x + .035 * h, y - .008 * h) for x, y in F.loc[F.Category.eq("CPS"), ["X", "Y"]].to_numpy(float)] if cfg["facilities"] and len(F) else []
    keep = []
    for i, x, y in q.nlargest(cfg["label_n"], "_v")[["X", "Y"]].itertuples():
        if bbox[0] <= x <= bbox[2] and bbox[1] <= y <= bbox[3] and all(abs(x - a) > dx or abs(y - b) > dy for a, b in taken):
            keep.append(i)
            taken.append((x, y))
    return q.loc[keep]


def contour_label_points(iso, W, kind, F, bbox, cfg):
    """Contour values go only where they do not cover a labelled well, a CPS or each other."""
    h = bbox[3] - bbox[1]
    q = W[W[kind] > 0]
    q = pick_labels(q.assign(_v=q[kind]), F, bbox, cfg) if cfg["labels"] != "None" else q.iloc[0:0]
    taken = [(a, b + .008 * h) for a, b in q[["X", "Y"]].to_numpy(float)]
    if cfg["facilities"] and len(F):
        taken += [(a + .03 * h, b) for a, b in F.loc[F.Category.eq("CPS"), ["X", "Y"]].to_numpy(float)]
    out = []
    for val, g in iso:
        n = 0
        for ln in sorted(lines_of(shapely.from_wkb(g)), key=lambda c: -c.length)[:5]:
            if ln.length < .06 * h or n == 3:
                break
            for f in (.5, .25, .75, .38, .62, .12, .88):
                p = ln.interpolate(f, normalized=True)
                if all(abs(p.x - a) > .055 * h or abs(p.y - b) > .02 * h for a, b in taken):
                    a, b = ln.interpolate(max(f - .01, 0), normalized=True), ln.interpolate(f + .01, normalized=True)
                    out.append((p.x, p.y, short(val), (np.degrees(np.arctan2(b.y - a.y, b.x - a.x)) + 90) % 180 - 90))
                    taken.append((p.x, p.y))
                    n += 1
                    break
    return out


def build_map(kinds, W, S, F, layers, surf, T, cfg, bbox, selected):
    n = len(kinds)
    fig = make_subplots(rows=1, cols=n, horizontal_spacing=.035,
                        subplot_titles=[{"Excess": "Injection capacity excess", "Deficit": "Injection capacity deficit",
                                         "Alignment": "Alignment of activities"}[k] for k in kinds])
    images = []
    legend_done = set()

    def leg(name):
        first = name not in legend_done
        legend_done.add(name)
        return dict(name=name, legendgroup=name, showlegend=first)

    for ci, kind in enumerate(kinds, 1):
        def add(tr):
            fig.add_trace(tr, row=1, col=ci)
        ax = "" if ci == 1 else str(ci)
        dom = fig.layout["xaxis" + ax].domain
        if kind != "Alignment" and surf.get(kind):
            sf = surf[kind]
            lv, ramp = sf["levels"], sf["ramp"]
            cm = LinearSegmentedColormap.from_list("r", list(ramp), 256)
            nb = len(lv) - 1
            cols = [to_hex(cm((i + .5) / nb)) for i in range(nb)]
            bands, iso = contour_geometry(sf["surface"], lv)
            if cfg["style"] == "Filled contours":
                for b, c in zip(bands, cols):
                    xs, ys = ring_xy(polys(shapely.from_wkb(b)))
                    if xs:
                        add(go.Scatter(x=xs, y=ys, mode="lines", fill="toself", fillcolor=c, opacity=cfg["opacity"],
                                       line=dict(color=c, width=.6), hoverinfo="skip", showlegend=False))
                scale = [[(i + e) / nb, cols[i]] for i in range(nb) for e in (0, 1)]
            else:
                src, _, (a, b, c, d) = heat_image(sf["surface"], lv[0], lv[-1], tuple(ramp))
                images.append(dict(source=src, xref="x" + ax, yref="y" + ax, x=a, y=d, sizex=b - a, sizey=d - c,
                                   sizing="stretch", layer="below", opacity=cfg["opacity"]))
                scale = [[i / (len(ramp) - 1), c_] for i, c_ in enumerate(ramp)]
            if cfg["lines"]:
                lx, ly, lt = [], [], []
                for val, g in iso:
                    ls = sorted(lines_of(shapely.from_wkb(g)), key=lambda q: -q.length)
                    if not ls:
                        continue
                    xs, ys = [], []
                    for q in ls:
                        c = np.asarray(q.coords)
                        xs += [*c[:, 0], None]
                        ys += [*c[:, 1], None]
                    add(go.Scatter(x=xs, y=ys, mode="lines", hoverinfo="skip", showlegend=False,
                                   line=dict(color=T["ink"], width=.7), opacity=.42))
                if cfg["line_labels"]:
                    lx, ly, lt, _ = map(list, zip(*pts_)) if (pts_ := contour_label_points(iso, W, kind, F, bbox, cfg)) else ([], [], [], [])
                if lt:
                    add(go.Scatter(x=lx, y=ly, text=lt, mode="text", hoverinfo="skip", showlegend=False,
                                   textfont=dict(size=9, color=T["ink2"], shadow=halo_css(T))))
            tick = lv if nb <= 6 else lv[::-1][::2][::-1]
            clipped = sf["clipped"]
            txt = [short(v) for v in tick]
            if clipped and tick[-1] == lv[-1]:
                txt[-1] = "≥" + txt[-1]
            add(go.Scatter(x=[None], y=[None], mode="markers", hoverinfo="skip", showlegend=False, marker=dict(
                color=[lv[0]], cmin=lv[0], cmax=lv[-1], colorscale=scale, showscale=True,
                colorbar=dict(orientation="h", x=(dom[0] + dom[1]) / 2, xanchor="center", y=-.055, yanchor="top",
                              len=(dom[1] - dom[0]) * .94, thickness=11, outlinewidth=0, tickvals=list(tick), ticktext=txt,
                              tickfont=dict(size=10, color=T["ink2"]),
                              title=dict(text=f"{kind}{' (' + esc(cfg['unit']) + ')' if cfg['unit'] else ''}",
                                         side="top", font=dict(size=11, color=T["ink2"]))))))
        if kind == "Alignment" and cfg["halo"]:
            r = cfg["radius"] / cfg["unit_m"]
            for cat in CATS[::-1]:
                q = W[W.Category == cat]
                if len(q):
                    g = unary_union(shapely.buffer(shapely.points(q[["X", "Y"]].to_numpy(float)), r))
                    xs, ys = ring_xy([orient(p) for p in polys(g)])
                    add(go.Scatter(x=xs, y=ys, mode="lines", fill="toself", hoverinfo="skip", showlegend=False,
                                   fillcolor=T["cat"][cat], opacity=.17, line=dict(color=T["cat"][cat], width=1)))
        for i, (nm, g) in enumerate(layers):
            col = ["#6b7c8a", "#8a6d5a", "#5a7a6b", "#7a6a8a"][i % 4]
            ex = g.geometry.explode()
            ln = [np.asarray(r.coords) for q in ex if q is not None and "Point" not in q.geom_type
                  for r in ([q.exterior, *q.interiors] if q.geom_type == "Polygon" else [q])]
            pt = [(q.x, q.y) for q in ex if q is not None and q.geom_type == "Point" and not q.is_empty]
            if ln:
                xs = [v for c in ln for v in [*c[:, 0], None]]
                ys = [v for c in ln for v in [*c[:, 1], None]]
                add(go.Scatter(x=xs, y=ys, mode="lines", line=dict(color=col, width=1.6), hoverinfo="skip", **leg(nm)))
            if pt:
                add(go.Scatter(x=[p[0] for p in pt], y=[p[1] for p in pt], mode="markers", hoverinfo="skip",
                               marker=dict(size=6, color=col, symbol="cross-thin", line=dict(width=1.5, color=col)), **leg(nm)))
        if cfg["facilities"] and len(F):
            for cat, sym, sz in (("Manifold", "hexagon", 8), ("DGS", "pentagon", 8), ("CPS", "square", 13)):
                q = F[F.Category.astype(str).str.upper() == cat.upper()]
                if len(q):
                    add(go.Scatter(x=q.X, y=q.Y, mode="markers+text" if cat == "CPS" else "markers",
                                   text=q.Name.map(esc), textposition="middle right",
                                   textfont=dict(size=11, color=T["ink"], weight=700),
                                   hovertemplate="<b>%{text}</b><br>" + cat + "<extra></extra>",
                                   marker=dict(symbol=sym, size=sz, color=T["ink"] if cat == "CPS" else T["ink2"],
                                               line=dict(color=T["ring"], width=1.5)), **leg(cat)))
        # wells
        hov = dict(zip(W.index, well_hover(W, cfg["unit"])))

        def wells_trace(q, name, marker):
            add(go.Scatter(x=q.X, y=q.Y, mode="markers", customdata=[["well", a, b] for a, b in zip(q.Well, q.Reservoir)],
                           hovertext=[hov[i] for i in q.index], hoverinfo="text", marker=marker,
                           unselected=dict(marker=dict(opacity=1)), selected=dict(marker=dict(opacity=1)), **leg(name)))
        if kind == "Alignment":
            q = W[W.Category == BAL]
            if len(q):
                wells_trace(q, BAL, dict(size=5, color=T["zero"]))
            for cat in CATS:
                q = W[W.Category == cat]
                if len(q):
                    wells_trace(q, cat, dict(size=10, symbol=CAT_SYMBOL[cat], color=T["cat"][cat],
                                             line=dict(width=2 if "open" in CAT_SYMBOL[cat] else 1,
                                                       color=T["cat"][cat] if "open" in CAT_SYMBOL[cat] else T["ring"])))
        else:
            on = W.Status.str.lower().eq("online")
            q = W[W[kind] <= 0]
            if len(q):
                wells_trace(q, "No excess / deficit", dict(size=4.5, color=T["zero"], opacity=.9))
            vmax = max(W[kind].max(), 1)
            for flag, nm in ((True, "Online injector"), (False, "Other status")):
                q = W[(W[kind] > 0) & (on == flag)]
                if len(q):
                    size = 6 + 11 * np.sqrt(q[kind] / vmax)
                    wells_trace(q, nm, dict(size=size, color=T["ink"] if flag else T["card"],
                                            line=dict(color=T["ring"] if flag else T["ink"], width=1.4 if flag else 2)))
        # activities
        for typ in ACT_TYPES + sorted(set(S.Type) - set(ACT_TYPES)):
            q = S[S.Type == typ]
            if not len(q):
                continue
            col = T["act"].get(typ, T["ink2"])
            dv = q[(q.Type == "NWD") & q.SX.notna()]
            if len(dv):
                add(go.Scatter(x=[v for r in dv.itertuples() for v in (r.SX, r.X, None)],
                               y=[v for r in dv.itertuples() for v in (r.SY, r.Y, None)], mode="lines",
                               line=dict(color=col, width=1.4, dash="dot"), hoverinfo="skip", showlegend=False, legendgroup=typ))
            for inj in (False, True):
                p = q[q.InjectorSide == inj]
                if len(p):
                    sym = ACT_SYMBOL.get(typ, "cross")
                    base = {"NWD": 17, "RWO": 12, "Rigless": 13}.get(typ, 12)
                    add(go.Scatter(x=p.X, y=p.Y, mode="markers", hovertext=[h for h in site_hover(p)], hoverinfo="text",
                                   customdata=[["site", a, ""] for a in p.Site],
                                   unselected=dict(marker=dict(opacity=1)), selected=dict(marker=dict(opacity=1)),
                                   marker=dict(symbol=sym, size=base + (4 if inj else 0), color=col,
                                               line=dict(color=T["ink"] if inj else T["ring"], width=2.2 if inj else 1.5)),
                                   **leg(typ + (" (injector)" if inj else ""))))
        # labels
        if cfg["labels"] != "None":
            q = W if kind == "Alignment" else W[W[kind] > 0]
            q = q.assign(_v=q[["Excess", "Deficit"]].max(axis=1) if kind == "Alignment" else q[kind])
            q = pick_labels(q, F, bbox, cfg)
            txt = q.Well.map(esc) + ("<br>" + q._v.map(short) if cfg["label_values"] else "")
            add(go.Scatter(x=q.X, y=q.Y, mode="text", text=txt, textposition="top center", hoverinfo="skip",
                           showlegend=False, textfont=dict(size=10, color=T["ink"], shadow=halo_css(T))))
        if selected is not None:
            add(go.Scatter(x=[selected[0]], y=[selected[1]], mode="markers", hoverinfo="skip", showlegend=False,
                           marker=dict(symbol="circle-open", size=30, color=T["accent"], line=dict(width=3))))
    # frame, scale bar and grid north
    x0, y0, x1, y1 = bbox
    span_x = max(x1 - x0, (y1 - y0) * cfg["aspect"])
    cx = (x0 + x1) / 2
    x0, x1 = cx - span_x / 2, cx + span_x / 2
    bar = nice_step(span_x * cfg["unit_m"])
    bu = bar / cfg["unit_m"]
    for ci in range(1, n + 1):
        ax = "" if ci == 1 else str(ci)
        bx, by = x0 + span_x * .05, y0 + (y1 - y0) * .018
        fig.add_shape(type="line", x0=bx, x1=bx + bu, y0=by, y1=by, line=dict(color=T["ink"], width=4), row=1, col=ci)
        fig.add_annotation(x=bx + bu / 2, y=by, text=f"{bar / 1000:g} km" if bar >= 1000 else f"{bar:g} m", yshift=11,
                           showarrow=False, font=dict(size=10, color=T["ink"]), row=1, col=ci)
        fig.add_annotation(xref=f"x{ax} domain", yref=f"y{ax} domain", x=.965, y=.985, text="▲<br><b>N</b>", align="center",
                           showarrow=False, font=dict(size=12, color=T["ink"]), bgcolor=T["card"], opacity=.9, borderpad=3)
        fig.update_xaxes(range=[x0, x1], row=1, col=ci)
        fig.update_yaxes(range=[y0, y1], scaleanchor="x" + ax, scaleratio=1, showticklabels=ci == 1, row=1, col=ci)
        if ci > 1:
            fig.update_xaxes(matches="x", row=1, col=ci)
            fig.update_yaxes(matches="y", row=1, col=ci)
    fig.update_xaxes(showgrid=True, gridcolor=T["grid"], zeroline=False, tickformat=",d", nticks=5,
                     tickfont=dict(size=10, color=T["ink2"]), showline=True, linecolor=T["line"], mirror=True)
    fig.update_yaxes(showgrid=True, gridcolor=T["grid"], zeroline=False, tickformat=",d",
                     tickfont=dict(size=10, color=T["ink2"]), showline=True, linecolor=T["line"], mirror=True)
    for a in fig.layout.annotations[:n]:
        a.font = dict(size=15, color=T["ink"], weight=600)
    fig.update_layout(images=images, height=cfg["height"], margin=dict(l=72, r=8, t=112, b=78), paper_bgcolor="rgba(0,0,0,0)",
                      plot_bgcolor=T["canvas"], dragmode="pan", clickmode="event+select", uirevision=cfg["rev"],
                      font=dict(color=T["ink"]), hoverlabel=dict(bgcolor=T["card"], font=dict(color=T["ink"], size=12),
                                                                 bordercolor=T["line"], align="left"),
                      legend=dict(orientation="h", y=1.035, yanchor="bottom", x=0, font=dict(size=11, color=T["ink"]),
                                  itemsizing="trace", bgcolor="rgba(0,0,0,0)"))
    return fig


# ───────────────────────────── print map (matplotlib) ─────────────────────────────
def mpl_patch(g, **kw):
    verts, codes = [], []
    for p in polys(g):
        for r in [p.exterior, *p.interiors]:
            c = np.asarray(r.coords)
            verts.append(c)
            codes += [MplPath.MOVETO] + [MplPath.LINETO] * (len(c) - 2) + [MplPath.CLOSEPOLY]
    return PathPatch(MplPath(np.vstack(verts), codes), **kw) if verts else None


def print_map(kinds, W, S, F, layers, surf, cfg, bbox, title, notes, fmt_, dpi):
    T = TOKENS["light"]
    n = len(kinds)
    x0, y0, x1, y1 = bbox
    H = 16.5
    span = max(x1 - x0, (y1 - y0) * .42)
    cx = (x0 + x1) / 2
    x0, x1 = cx - span / 2, cx + span / 2
    pw = min(9.0, max(5.4, 12.4 * span / (y1 - y0)))
    fig = Figure(figsize=(pw * n + 1.6, H), facecolor="white")
    FigureCanvasAgg(fig)
    fw = fig.get_figwidth()
    fig.text(.8 / fw, 1 - .42 / H, title, fontsize=min(19, (fw - 1.4) * 72 / (.58 * max(len(title), 1))), weight="bold", color=T["ink"], va="top")
    fig.text(.8 / fw, 1 - .82 / H, notes[0], fontsize=10, color=T["ink2"], va="top")
    handles = {}
    for i, kind in enumerate(kinds):
        ax = fig.add_axes([(.95 + i * pw) / fw, 2.95 / H, (pw - .45) / fw, 12.1 / H])
        ax.set_facecolor(T["canvas"])
        ax.set_xlim(x0, x1)
        ax.set_ylim(y0, y1)
        ax.set_aspect("equal", adjustable="datalim")
        ax.grid(color=T["grid"], lw=.6)
        ax.set_axisbelow(True)
        for s in ax.spines.values():
            s.set_color(T["ink2"])
        for a in (ax.xaxis, ax.yaxis):
            a.set_major_formatter(FuncFormatter(lambda v, _: f"{v:,.0f}"))
        ax.xaxis.set_major_locator(MaxNLocator(4))
        ax.tick_params(labelsize=8, colors=T["ink2"], labelleft=i == 0)
        ax.set_title({"Excess": "Injection capacity excess", "Deficit": "Injection capacity deficit",
                      "Alignment": "Alignment of activities"}[kind], fontsize=13, weight="bold", color=T["ink"], loc="left")
        if kind != "Alignment" and surf.get(kind):
            sf = surf[kind]
            lv, ramp = sf["levels"], RAMPS[sf["palette"]]["light"]
            if sf["reverse"]:
                ramp = ramp[::-1]
            cm = LinearSegmentedColormap.from_list("r", ramp, 256)
            nb = len(lv) - 1
            cols = [cm((j + .5) / nb) for j in range(nb)]
            bands, iso = contour_geometry(sf["surface"], lv)
            smooth = cfg["style"] != "Filled contours"
            if smooth:
                _, arr, ext = heat_image(sf["surface"], lv[0], lv[-1], tuple(ramp))
                ax.imshow(arr, extent=ext, zorder=1, interpolation="bilinear", aspect="equal", alpha=cfg["opacity"])
                ax.set_xlim(x0, x1)
                ax.set_ylim(y0, y1)
                ax.set_aspect("equal", adjustable="datalim")
            else:
                for b, c in zip(bands, cols):
                    p = mpl_patch(shapely.from_wkb(b), facecolor=c, edgecolor=c, lw=.2, zorder=1, alpha=cfg["opacity"])
                    if p is not None:
                        ax.add_patch(p)
            if cfg["lines"]:
                for val, g in iso:
                    ls = sorted(lines_of(shapely.from_wkb(g)), key=lambda q: -q.length)
                    for q in ls:
                        c = np.asarray(q.coords)
                        ax.plot(c[:, 0], c[:, 1], color=T["ink"], lw=.4, alpha=.5, zorder=2)
                for px, py, txt, ang in contour_label_points(iso, W, kind, F, bbox, cfg) if cfg["line_labels"] else []:
                    ax.text(px, py, txt, fontsize=6, rotation=ang, ha="center", va="center", zorder=3, clip_on=True,
                            color=T["ink"], bbox=dict(fc="white", ec="none", alpha=.75, pad=.6))
            cax = fig.add_axes([(.95 + i * pw + .3) / fw, 2.35 / H, (pw - 1.05) / fw, .16 / H])
            for j in range(nb if not smooth else 200):
                m = nb if not smooth else 200
                cax.axvspan(j / m, (j + 1) / m, color=cols[j] if not smooth else cm(j / 199), lw=0)
            tick = lv if nb <= 7 else lv[::-1][::2][::-1]
            cax.set_xlim(0, 1)
            cax.set_yticks([])
            cax.set_xticks([(v - lv[0]) / (lv[-1] - lv[0]) for v in tick],
                           [("≥" if sf["clipped"] and v == lv[-1] else "") + short(v) for v in tick], fontsize=8)
            cax.set_title(kind + (f" ({cfg['unit']})" if cfg["unit"] else ""), fontsize=9, color=T["ink2"], loc="left")
        if kind == "Alignment":
            for cat in CATS[::-1]:
                q = W[W.Category == cat]
                if len(q) and cfg["halo"]:
                    g = unary_union(shapely.buffer(shapely.points(q[["X", "Y"]].to_numpy(float)), cfg["radius"] / cfg["unit_m"]))
                    p = mpl_patch(g, facecolor=T["cat"][cat], edgecolor=T["cat"][cat], alpha=.17, lw=.8, zorder=1)
                    if p is not None:
                        ax.add_patch(p)
        for nm, g in layers:
            for q in g.geometry.explode():
                if q is None or q.is_empty:
                    continue
                if q.geom_type == "Point":
                    ax.plot(q.x, q.y, "+", color="#6b7c8a", ms=4, zorder=4)
                else:
                    for r in [q.exterior, *q.interiors] if q.geom_type == "Polygon" else [q]:
                        c = np.asarray(r.coords)
                        ax.plot(c[:, 0], c[:, 1], color="#6b7c8a", lw=1.1, zorder=4)
            handles[nm] = Line2D([], [], color="#6b7c8a", lw=1.5)

        def pts(q, name, marker, size, fc, ec, lw, z):
            ax.scatter(q.X, q.Y, s=size, marker=marker, facecolor=fc, edgecolor=ec, linewidth=lw, zorder=z, clip_on=True)
            handles.setdefault(name, Line2D([], [], ls="", marker=marker, ms=8, mfc=fc, mec=ec, mew=lw))
        if cfg["facilities"] and len(F):
            for cat, m, sz in (("Manifold", "h", 28), ("DGS", "p", 28), ("CPS", "s", 60)):
                q = F[(F.Category.astype(str).str.upper() == cat.upper()) & F.X.between(x0, x1) & F.Y.between(y0, y1)]
                if len(q):
                    pts(q, cat, m, sz, T["ink"] if cat == "CPS" else T["ink2"], "white", .8, 5)
                    for r in q.itertuples() if cat == "CPS" else []:
                        ax.annotate(r.Name, (r.X, r.Y), xytext=(6, 0), textcoords="offset points", fontsize=8,
                                    weight="bold", va="center", color=T["ink"], zorder=9)
        if kind == "Alignment":
            pts(W[W.Category == BAL], BAL, "o", 8, T["zero"], "none", 0, 6)
            for cat in CATS:
                q = W[W.Category == cat]
                if len(q):
                    op = cat == CATS[3]
                    pts(q, cat, CAT_MPL[cat], 42, "white" if op else T["cat"][cat], T["cat"][cat] if op else "white", 1.4 if op else .7, 6)
        else:
            on = W.Status.str.lower().eq("online")
            pts(W[W[kind] <= 0], "No excess / deficit", "o", 8, T["zero"], "none", 0, 6)
            vm = max(W[kind].max(), 1)
            for flag, nm in ((True, "Online injector"), (False, "Other status")):
                q = W[(W[kind] > 0) & (on == flag)]
                if len(q):
                    pts(q, nm, "o", 14 + 90 * q[kind] / vm, T["ink"] if flag else "white", "white" if flag else T["ink"], .7 if flag else 1.3, 6)
        for typ in ACT_TYPES + sorted(set(S.Type) - set(ACT_TYPES)):
            q = S[S.Type == typ]
            col = T["act"].get(typ, T["ink2"])
            for r in q[(q.Type == "NWD") & q.SX.notna()].itertuples():
                ax.plot([r.SX, r.X], [r.SY, r.Y], color=col, lw=.9, ls=":", zorder=7)
            for inj in (False, True):
                p = q[q.InjectorSide == inj]
                if len(p):
                    pts(p, typ + (" (injector)" if inj else ""), ACT_MPL.get(typ, "P"), {"NWD": 170}.get(typ, 62) * (1.4 if inj else 1),
                        col, T["ink"] if inj else "white", 1.2 if inj else .8, 8)
        if cfg["labels"] != "None":
            q = W if kind == "Alignment" else W[W[kind] > 0]
            q = q.assign(_v=q[["Excess", "Deficit"]].max(axis=1) if kind == "Alignment" else q[kind])
            q = pick_labels(q, F, bbox, cfg)
            from matplotlib.patheffects import withStroke
            for r in q[q.X.between(x0, x1) & q.Y.between(y0, y1)].itertuples():
                ax.annotate(r.Well + (f"\n{short(r[-1])}" if cfg["label_values"] else ""), (r.X, r.Y), xytext=(0, 5),
                            textcoords="offset points", ha="center", fontsize=6.5, zorder=10, color=T["ink"],
                            path_effects=[withStroke(linewidth=2, foreground="white")])
        bar = nice_step(span * cfg["unit_m"])
        bu = bar / cfg["unit_m"]
        bx, by = x0 + span * .05, y0 + (y1 - y0) * .02
        ax.plot([bx, bx + bu], [by, by], color=T["ink"], lw=3.5, solid_capstyle="butt", zorder=11)
        ax.text(bx + bu / 2, by + (y1 - y0) * .005, f"{bar / 1000:g} km" if bar >= 1000 else f"{bar:g} m", ha="center",
                fontsize=8, zorder=11, color=T["ink"])
        ax.annotate("N", xy=(.94, .985), xytext=(.94, .945), xycoords="axes fraction", ha="center", va="center", fontsize=11,
                    weight="bold", color=T["ink"], arrowprops=dict(arrowstyle="-|>", color=T["ink"], lw=1.6), zorder=11)
    fig.legend(list(handles.values()), list(handles), loc="upper left", bbox_to_anchor=(.8 / fw, 1.95 / H), frameon=False,
               ncol=4 if n == 1 else 6, fontsize=8.5, columnspacing=1.4)
    fig.text(.8 / fw, .28 / H, "\n".join(notes[1:]), fontsize=7.5, color=T["ink2"], va="bottom", linespacing=1.5)
    buf = io.BytesIO()
    fig.savefig(buf, format=fmt_, dpi=dpi, facecolor="white")
    return buf.getvalue()


# ───────────────────────────── charts ─────────────────────────────
def style(fig, T, h=340, legend=True):
    fig.update_layout(height=h, margin=dict(l=8, r=16, t=16, b=8), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                      font=dict(color=T["ink"], size=12), showlegend=legend, barcornerradius=4,
                      legend=dict(orientation="h", y=1.02, yanchor="bottom", x=0, title=None),
                      hoverlabel=dict(bgcolor=T["card"], font_color=T["ink"], bordercolor=T["line"]))
    fig.update_xaxes(gridcolor=T["grid"], zeroline=False, tickfont=dict(color=T["ink2"]), title_font=dict(color=T["ink2"], size=11), automargin=True)
    fig.update_yaxes(gridcolor=T["grid"], zeroline=False, tickfont=dict(color=T["ink2"]), title_font=dict(color=T["ink2"], size=11), automargin=True)
    return fig


def show(fig, key):
    st.plotly_chart(fig, key=key, width="stretch", theme=None, config={"displaylogo": False, "displayModeBar": False})


def tiles(items):
    st.markdown("<div class='kpis'>" + "".join(
        f"<div class='kpi'><div class='k'>{esc(a)}</div><div class='v'>{esc(b)}</div><div class='s'>{esc(c)}</div></div>"
        for a, b, c in items) + "</div>", unsafe_allow_html=True)


def css(T):
    st.markdown(f"""<style>
.block-container{{padding-top:3.4rem;padding-bottom:2rem;max-width:1900px}}
.hero{{display:flex;justify-content:space-between;align-items:flex-end;gap:24px;flex-wrap:wrap;background:#0b2233;color:#fff;
  border-radius:12px;padding:18px 24px 16px;margin-bottom:14px;border-bottom:4px solid #2f9cc0}}
.hero .t{{font-size:25px;font-weight:650;letter-spacing:-.01em;line-height:1.2}}
.hero .d{{color:#b9ccd9;font-size:14px;margin-top:4px}}
.hero .m{{font-size:12.5px;color:#b9ccd9;text-align:right;line-height:1.6}} .hero .m b{{color:#fff;font-weight:600}}
.kpis{{display:grid;grid-template-columns:repeat(auto-fit,minmax(165px,1fr));gap:10px;margin:4px 0 14px}}
.kpi{{background:{T['card']};border:1px solid {T['line']};border-radius:10px;padding:12px 14px}}
.kpi .k{{font-size:12.5px;color:{T['ink2']}}} .kpi .v{{font-size:25px;font-weight:640;color:{T['ink']};line-height:1.25}}
.kpi .s{{font-size:12px;color:{T['ink2']}}}
.note{{background:{T['card']};border:1px solid {T['line']};border-left:4px solid {T['accent']};border-radius:8px;
  padding:11px 16px;margin:0 0 14px;color:{T['ink']};font-size:14.5px;line-height:1.55}}
.det{{background:{T['card']};border:1px solid {T['line']};border-radius:10px;padding:14px 16px;color:{T['ink']}}}
.det h4{{margin:0;padding:0;font-size:19px;color:{T['ink']}}} .det .sub{{color:{T['ink2']};font-size:13px;margin-bottom:8px}}
.det table{{width:100%;border-collapse:collapse;font-size:13px}} .det td{{padding:5px 0;border:0;border-top:1px solid {T['line']};vertical-align:top}}
.det td:last-child{{text-align:right;font-weight:560;font-variant-numeric:tabular-nums}} .det td:first-child{{color:{T['ink2']};padding-right:10px}}
.chip{{display:inline-block;border-radius:5px;padding:2px 8px;font-size:12px;font-weight:600;margin:2px 0 8px;border:1px solid {T['line']}}}
.chip i{{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px}}
.steps{{display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:12px;margin-top:8px}}
.steps div{{background:{T['card']};border:1px solid {T['line']};border-radius:10px;padding:16px;color:{T['ink']};font-size:14px;line-height:1.5}}
.steps b{{display:block;margin-bottom:4px;font-size:15.5px}}
</style>""", unsafe_allow_html=True)


def detail_card(sel, W, S, T, unit, tf):
    u = f" {unit}" if unit else ""
    if sel and sel[0] == "well":
        q = W[(W.Well == sel[1]) & (W.Reservoir == sel[2])]
        if len(q):
            r = q.iloc[0]
            rows = [("Monthly reservoir target", fmt(r.Target) + u), ("Well constrained rate", fmt(r.Rate) + u),
                    ("Capacity excess", fmt(r.Excess) + u), ("Capacity deficit", fmt(r.Deficit) + u),
                    ("Nearest activity", f"{r.Nearest} ({r.NearestType}), {fmt(r.NearestM)} m" if r.Nearest else "None in this reservoir"),
                    ("Activity sites within distance", fmt(r.SitesInRadius)),
                    ("Online excess within distance", fmt(r.ExcessNearby) + u),
                    ("X, Y", f"{r.X:,.1f}, {r.Y:,.1f}")]
            head, sub, chip, col = r.Well, f"{r.Status} · {r.Reservoir} · {r.Manifold}", r.Category, T["cat"].get(r.Category, T["zero"])
        else:
            sel = None
    elif sel and sel[0] == "site":
        q = S[S.Site == sel[1]]
        if len(q):
            r = q.iloc[0]
            rows = [("Role", r.Role), ("Dates", site_dates(r)), ("Register entries", fmt(r.Entries)),
                    ("Reservoir set by", r.Basis), ("Position used", r.Location),
                    ("Deficit within distance", fmt(r.DeficitNear) + u), ("Excess within distance", fmt(r.ExcessNear) + u),
                    ("Nearest injector", f"{r.NearestWell}, {fmt(r.NearestWellM)} m" if r.NearestWell else "–"),
                    ("X, Y", f"{r.X:,.1f}, {r.Y:,.1f}")]
            head, sub, chip, col = r.Name, f"{r.Type} · {r.Reservoir}", r.Context, T["act"].get(r.Type, T["zero"])
        else:
            sel = None
    if not sel:
        st.markdown("<div class='det'><h4>Well information</h4><div class='sub'>Click a well or activity on the map, "
                    "or use Find a well.</div></div>", unsafe_allow_html=True)
        return
    if tf:
        lon, lat = tf.transform(r.X, r.Y)
        rows.append(("Lat, lon (WGS 84)", f"{lat:.5f}, {lon:.5f}"))
    st.markdown(f"<div class='det'><h4>{esc(head)}</h4><div class='sub'>{esc(sub)}</div><span class='chip'><i style='background:{col}'></i>{esc(chip)}</span><table>"
                + "".join(f"<tr><td>{esc(a)}</td><td>{esc(b)}</td></tr>" for a, b in rows) + "</table></div>", unsafe_allow_html=True)


# ───────────────────────────── tables and exports ─────────────────────────────
WCOLS = {"Well": "Well", "Reservoir": "Reservoir", "Status": "Status", "Manifold": "Manifold", "Target": "Target", "Rate": "Constrained rate",
         "Excess": "Excess", "Deficit": "Deficit", "Category": "Category", "Nearest": "Nearest activity", "NearestType": "Type",
         "NearestM": "Distance (m)", "SitesInRadius": "Sites within distance", "ExcessNearby": "Online excess nearby"}
SCOLS = {"Name": "Activity well", "Type": "Type", "Reservoir": "Reservoir", "Role": "Role", "Entries": "Entries", "First": "First date", "Last": "Last date",
         "DeficitNear": "Deficit within distance", "ExcessNear": "Excess within distance", "Context": "Context", "NearestWell": "Nearest injector",
         "NearestWellM": "Distance (m)", "Basis": "Reservoir set by"}


def table(df, cols, key, bar=None, height=430):
    d = df[list(cols)].rename(columns=cols)
    conf = {c: st.column_config.NumberColumn(format="localized", step=1) for c in d.select_dtypes("number")}
    for c in d.select_dtypes("number"):
        d[c] = d[c].round(0)
    for c in ("First date", "Last date"):
        if c in d:
            conf[c] = st.column_config.DateColumn(format="DD MMM YYYY")
    if bar and len(d) and d[bar].max() > 0:
        conf[bar] = st.column_config.ProgressColumn(format="localized", min_value=0, max_value=float(d[bar].max()))
    st.dataframe(d, key=key, hide_index=True, width="stretch", height=min(height, 38 + 35 * max(len(d), 1)), column_config=conf)
    st.download_button("Download CSV", d.to_csv(index=False).encode("utf-8-sig"), f"{key}.csv", "text/csv", key="dl_" + key)


def rollup(W, by):
    def f(g):
        d, e = g.Deficit, g.Excess
        cov = g.Category.isin([CATS[0]])
        return pd.Series(dict(Wells=len(g), Target=g.Target.sum(), Rate=g.Rate.sum(), Excess=e.sum(), Deficit=d.sum(), Net=e.sum() - d.sum(),
                              Covered=d[cov].sum(), Uncovered=d[g.Category == CATS[1]].sum()))
    r = W.groupby(by)[["Target", "Rate", "Excess", "Deficit", "Category"]].apply(f).reset_index()
    tot = r.Covered + r.Uncovered
    r["CoveredPct"] = np.where(tot > 0, 100 * r.Covered / tot.where(tot > 0, 1), np.nan)
    return r


def results_xlsx(W, S, settings, acts):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as x:
        pd.DataFrame(settings, columns=["Setting", "Value"]).to_excel(x, sheet_name="Settings", index=False)
        for res in [r for r in RESERVOIRS if r in set(W.Reservoir)]:
            W[W.Reservoir == res][[*WCOLS, "X", "Y"]].rename(columns=WCOLS).sort_values("Deficit", ascending=False).to_excel(x, sheet_name=f"{res} wells", index=False)
        S[[*SCOLS, "X", "Y"]].rename(columns=SCOLS).to_excel(x, sheet_name="Activity sites", index=False)
        rollup(W, ["Reservoir", "Manifold"]).rename(columns={"CoveredPct": "Deficit covered %"}).to_excel(x, sheet_name="Manifold rollup", index=False)
        acts[["Date", "Name", "Type", "Reservoir", "Basis", "Role", "SX", "SY"]].to_excel(x, sheet_name="Activity audit", index=False)
        for ws in x.book.worksheets:
            ws.freeze_panes = "A2"
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(38, max(len(str(c.value or "")) for c in col[:60]) + 2)
                for c in col[1:]:
                    if isinstance(c.value, float):
                        c.number_format = "#,##0"
                    elif hasattr(c.value, "year"):
                        c.number_format = "dd-mmm-yyyy"
    return buf.getvalue()


def results_geojson(W, S, crs, tf):
    feats = []
    for df, cols, what in ((W, WCOLS, "injector"), (S, SCOLS, "activity")):
        for rec in df[[*cols, "X", "Y"]].to_dict("records"):
            x, y = rec.pop("X"), rec.pop("Y")
            if tf:
                x, y = tf.transform(x, y)
            p = {cols[k]: (None if pd.isna(v) else v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else v.item() if hasattr(v, "item") else v)
                 for k, v in rec.items()}
            feats.append(dict(type="Feature", properties=dict(feature=what, **p), geometry=dict(type="Point", coordinates=[x, y])))
    doc = dict(type="FeatureCollection", features=feats)
    if not tf:
        doc["coordinate_note"] = "Native grid as supplied; coordinate system not declared"
    return json.dumps(doc, ensure_ascii=False).encode()


# ───────────────────────────── app ─────────────────────────────
def main():
    ss = st.session_state
    ss.setdefault("overrides", {})
    ss.setdefault("selected", None)
    mode = "dark" if getattr(st.context.theme, "type", None) == "dark" else "light"
    T = TOKENS[mode]
    css(T)

    with st.sidebar:
        st.markdown("### Data")
        xls = st.file_uploader("Excel workbook", type=["xlsx", "xlsm"], accept_multiple_files=True, key="up_xls",
                               help="WI capacity, activities, coordinates and facilities are recognised by their column headings.")
        shp = st.file_uploader("Shapefile (.zip)", type=["zip"], accept_multiple_files=True, key="up_shp")
        gjs = st.file_uploader("GeoJSON", type=["geojson", "json"], accept_multiple_files=True, key="up_gjs")

    def hero(right=""):
        st.markdown("<div class='hero'><div><div class='t'>Rumaila Injection Alignment</div><div class='d'>Do the 2027 activities sit where "
                    f"injection capacity is short or spare?</div></div><div class='m'>{right}</div></div>", unsafe_allow_html=True)

    books = []
    for f in xls or []:
        try:
            books.append(read_workbook(f.getvalue(), f.name))
        except Exception as e:
            st.error(f"{f.name} could not be read: {e}")
    if not books:
        hero("No data loaded")
        st.markdown("""<div class='steps'><div><b>1. Browse for the Excel workbook</b>It needs one sheet with Well Name, Reservoir, Well X, Well Y and the
capacity columns. Activity, NWD, coordinate and facility sheets are picked up when present.</div><div><b>2. Add map layers (optional)</b>Zipped shapefiles and GeoJSON are drawn over the
maps: field boundary, faults, pipelines, contacts.</div><div><b>3. Confirm the coordinate grid</b>Coordinates stay exactly as supplied. Declare an EPSG code only if you know
the grid; it is needed to place layers that use another system.</div></div>""", unsafe_allow_html=True)
        st.stop()
    D = merge_books(books)
    t, meta, issues = D["t"], D["meta"], list(D["issues"])
    wells = t["wells"]
    if wells.empty:
        hero("Capacity table not found")
        st.error("No sheet has the required headings: Well Name, Reservoir, Well X, Well Y, with excess/deficit or target and constrained rate.")
        st.dataframe(pd.DataFrame(D["log"]), hide_index=True)
        st.stop()

    with st.sidebar:
        st.markdown("### Reservoir and wells")
        avail = [r for r in RESERVOIRS if r in set(wells.Reservoir)] + sorted(set(wells.Reservoir) - set(RESERVOIRS))
        res = st.radio("Reservoir", avail, key="res", horizontal=True)
        rw = wells[wells.Reservoir == res]
        cps = st.multiselect("CPS", sorted(rw.CPS.unique()), key="f_cps", placeholder="All")
        mw = rw[rw.CPS.isin(cps)] if cps else rw
        man = st.multiselect("Manifold", sorted(mw.Manifold.unique()), key="f_man", placeholder="All")
        sts = st.multiselect("Well status", sorted(wells.Status.unique()), key="f_sts", placeholder="All")

        st.markdown("### 2027 activities")
        types = st.multiselect("Activity type", ACT_TYPES, default=ACT_TYPES, key="f_typ")
        side = st.selectbox("Activity wells", ["All", "Injectors only", "Other wells only"], key="f_side",
                            help="Injectors are NWD targets stated as injectors, plus activity wells that appear in the WI capacity table.")
        months = st.slider("Months", 1, 12, (1, 12), key="f_mon")
        undated = st.checkbox("Include activities without a date", True, key="f_und")
        amb = st.checkbox("Include wells listed in several reservoirs", True, key="f_amb",
                          help="The register does not say which reservoir is worked on. These wells are matched in each one they are listed in.")

        st.markdown("### Alignment")
        radius = st.slider("Matching distance (m)", 250, 5000, 1000, 50, key="radius")
        thr = st.number_input("Ignore excess or deficit up to", 0.0, value=0.0, step=100.0, key="thr")

        with st.expander("Map surface"):
            surf_style = st.radio("Style", ["Filled contours", "Smooth heatmap"], key="style")
            power = st.slider("IDW power", 1.0, 5.0, 2.0, .5, key="power")
            knn = st.slider("Neighbouring wells used", 3, 30, 12, key="knn")
            reach = st.slider("Show surface within (m) of a well", 500, 5000, 2000, 100, key="reach")
            smooth = st.slider("Smoothing (m)", 0, 1000, 200, 50, key="smooth",
                               help="0 passes exactly through every well value. Higher values soften peaks around single wells.")
            grid_n = st.select_slider("Grid detail", [150, 250, 350, 500], 350, key="grid")
            opacity = st.slider("Surface opacity", .2, 1.0, .9, .05, key="op")
            c_lines = st.checkbox("Contour lines", True, key="clines")
            c_lab = st.checkbox("Contour values", True, key="clab")
        with st.expander("Colour scales"):
            pal_e = st.selectbox("Excess palette", list(RAMPS), 0, key="pal_e")
            pal_d = st.selectbox("Deficit palette", list(RAMPS), 1, key="pal_d")
            rev = st.checkbox("Reverse palettes", key="rev")
            nlev = st.slider("Contour levels", 4, 16, 8, key="nlev")
            max_e = st.number_input("Excess upper limit (0 = automatic)", 0.0, step=1000.0, key="max_e", help="Automatic uses the 98th percentile so one large well does not flatten the map.")
            max_d = st.number_input("Deficit upper limit (0 = automatic)", 0.0, step=1000.0, key="max_d")
            same = st.checkbox("Same range on both maps", key="same")
        with st.expander("Labels and layers"):
            labels = st.radio("Well labels", ["Largest", "All", "None"], key="labels", horizontal=True)
            label_n = st.slider("Number of largest wells labelled", 5, 60, 20, key="label_n")
            label_v = st.checkbox("Show value in label", key="label_v")
            show_a = st.checkbox("Activities", True, key="show_a")
            show_f = st.checkbox("CPS, manifolds and DGS", True, key="show_f")
            halo = st.checkbox("Matching distance around wells (alignment map)", True, key="halo")
            height = st.slider("Map height", 600, 1600, 1000, 50, key="height")
        with st.expander("Coordinates and units", expanded=False):
            st.caption(f"Workbook says: coordinate system “{meta.get('Coordinate system', 'not stated')}”, units “{meta.get('Units', 'not stated')}”.")
            code = st.text_input("Project grid EPSG (leave blank if unknown)", key="epsg", placeholder="e.g. 32638",
                                 help="Common Iraq zone 38N grids: 32638 WGS 84, 3392 Karbala 1979, 27038 Nahrwan 1967. They differ by hundreds of metres, so confirm with your survey team.")
            unit_name = st.selectbox("Coordinate unit", list(FT), key="cunit", help="Used for distances when no EPSG is declared.")
            position = st.radio("Position of workover wells", ["Reservoir location", "Surface"], key="pos",
                                help="Reservoir location uses the X/Y listed for that reservoir in the well coordinate sheet.")
            unit = st.text_input("Rate unit label", key="runit", placeholder="not stated in workbook").strip()

    # coordinate system
    pcrs, tf, unit_m = None, None, FT[unit_name]
    crs_label = f"Native grid as supplied, {unit_name} assumed"
    box = (wells.X.min(), wells.Y.min(), wells.X.max(), wells.Y.max())
    if code.strip():
        try:
            c = CRS.from_user_input(int(m[0]) if (m := re.search(r"\d{4,6}", code)) else code)
            if not c.is_projected:
                raise ValueError("it is not a projected grid, and these are easting/northing values")
            f = Transformer.from_crs(c, 4326, always_xy=True)
            lon, lat = f.transform((box[0] + box[2]) / 2, (box[1] + box[3]) / 2)
            a = c.area_of_use
            if a and not (a.west - 1 <= lon <= a.east + 1 and a.south - 1 <= lat <= a.north + 1):
                raise ValueError(f"the wells would fall outside its area of use ({a.name})")
            if not (46.3 <= lon <= 48.3 and 29.3 <= lat <= 31.7):
                raise ValueError(f"it would put the field centre at {lat:.2f}, {lon:.2f}, which is not at Rumaila")
            pcrs, tf, unit_m = c, f, c.axis_info[0].unit_conversion_factor
            crs_label = f"{c.name} (declared by user)"
        except Exception as e:
            st.sidebar.error(f"EPSG not applied: {e}. Native grid kept.")

    # layers
    layers, layer_log, clip_opts = [], [], {}
    for f in [*(shp or []), *(gjs or [])]:
        try:
            g, cw = read_layer(f.getvalue(), f.name)
            placed, msg = place_layer(g, cw, pcrs, box)
        except Exception as e:
            g, placed, cw, msg = None, None, None, f"Not read: {e}"
        nm = Path(f.name).stem
        layer_log.append(dict(Layer=f.name, Features=0 if g is None else len(g), System=CRS.from_wkt(cw).name if cw else "not stated",
                              Drawn="Yes" if placed is not None else "No", Note=msg))
        if placed is None:
            st.warning(f"**{f.name}** is not on the map. {msg}")
        else:
            layers.append((nm, placed))
            pg = unary_union([shapely.make_valid(q) for q in placed.geometry if q is not None and "Polygon" in q.geom_type])
            if not pg.is_empty:
                clip_opts[nm] = shapely.to_wkb(pg)
    clip = None
    if clip_opts:
        pick = st.sidebar.selectbox("Clip surface to layer", ["No clipping", *clip_opts], key="clip")
        clip = clip_opts.get(pick)

    # activities
    acts_all = build_activities(t["register"], t["nwd"], t["coords"], wells, ss.overrides, position)
    a = acts_all[acts_all.Type.isin(types)]
    a = a[np.where(a.Date.isna(), undated, a.Date.dt.month.between(*months))]
    if not amb:
        a = a[~a.Ambiguous]
    if side != "All":
        a = a[a.InjectorSide == (side == "Injectors only")]
    wf = wells
    if sts:
        wf = wf[wf.Status.isin(sts)]
    if cps:
        wf = wf[wf.CPS.isin(cps)]
    if man:
        wf = wf[wf.Manifold.isin(man)]
    sites_all = to_sites(a)
    W3, S3 = align(wf.reset_index(drop=True), sites_all, radius, unit_m, thr)
    W, S = W3[W3.Reservoir == res], S3[S3.Reservoir == res]

    hero(f"<b>{esc(res)}</b> · {len(W)} injectors · {len(S)} activity sites<br>{esc(crs_label)}<br>Matching distance <b>{radius:,} m</b>")
    if W.empty:
        st.warning("No injectors match these filters. Clear one of the CPS, manifold or status filters.")
        st.stop()

    tot_d, tot_e = W.Deficit.sum(), W.Excess.sum()
    dv = W[W.Category.isin(CATS[:2])]
    cov = W.Deficit[W.Category == CATS[0]].sum()
    on = W.Status.str.lower().eq("online")
    inj_sites = S[S.InjectorSide]
    inj_near = 0.0
    if len(inj_sites):
        d = cKDTree(inj_sites[["X", "Y"]].to_numpy(float)).query(W[["X", "Y"]].to_numpy(float))[0] * unit_m
        inj_near = W.Deficit[(d <= radius) & W.Category.isin(CATS[:2])].sum()
    ul = f" {unit}" if unit else ""
    tiles([("Monthly reservoir target", short(W.Target.sum()), f"{len(W)} wells{ul and ',' + ul}"),
           ("Well constrained rate", short(W.Rate.sum()), f"{pct(W.Rate.sum(), W.Target.sum())} of target"),
           ("Capacity deficit", short(tot_d), f"{int((W.Deficit > thr).sum())} wells"),
           ("Capacity excess", short(tot_e), f"{short(W.Excess[on].sum())} on online wells"),
           ("Deficit near an activity", pct(cov, dv.Deficit.sum()), f"{short(cov)} within {radius:,} m"),
           ("Deficit near an injector activity", pct(inj_near, dv.Deficit.sum()), f"{len(inj_sites)} of {len(S)} sites are injectors")])
    msg = (f"In {esc(res)}, <b>{pct(cov, dv.Deficit.sum())}</b> of the deficit lies within {radius:,} m of a planned activity, and "
           f"<b>{int((W.Category == CATS[1]).sum())}</b> deficit wells have none." if len(dv) else f"{esc(res)} has no deficit under these filters.")
    if len(S) and len(inj_sites) < len(S):
        msg += (f" <b>{len(S) - len(inj_sites)} of {len(S)}</b> activity sites are not injectors in the uploaded data, so being close to a deficit "
                "does not mean the activity restores injection.")
    st.markdown(f"<div class='note'>{msg}</div>", unsafe_allow_html=True)

    page = st.segmented_control("View", ["Maps", "Alignment", "Dashboard", "Rankings", "Export", "Data check"], default="Maps",
                                key="page", label_visibility="collapsed") or "Maps"

    # shared map preparation
    def prepare():
        out = {}
        tops = {k: make_levels(W[k].to_numpy(float), nlev, m) for k, m in (("Excess", max_e), ("Deficit", max_d))}
        if same:
            hi = max(tops.values(), key=lambda v: v[-1])
            tops = dict.fromkeys(tops, hi)
        for k, pal in (("Excess", pal_e), ("Deficit", pal_d)):
            if W[k].max() <= 0 or len(W) < 3:
                continue
            sf = idw_surface(W.X.to_numpy(float), W.Y.to_numpy(float), W[k].to_numpy(float), power, knn, smooth / unit_m, reach / unit_m, grid_n, clip)
            if sf is None:
                continue
            ramp = RAMPS[pal][mode]
            out[k] = dict(surface=sf, levels=tops[k], ramp=tuple(ramp[::-1] if rev else ramp), palette=pal, reverse=rev,
                          clipped=bool(W[k].max() > tops[k][-1]))
        return out

    Sm = S if show_a else S.iloc[0:0]
    F = t["facilities"]
    pad = 1.2 * max(reach, 1500) / unit_m
    xs, ys = [*W.X, *Sm.X], [*W.Y, *Sm.Y]
    full = (min(W.X), min(W.Y), max(W.X), max(W.Y)) if (cps or man) else (min(xs), min(ys), max(xs), max(ys))
    full = (full[0] - pad, full[1] - pad, full[2] + pad, full[3] + pad)

    def cfg_for(rev_key, aspect, h=height):
        return dict(style=surf_style, opacity=opacity, lines=c_lines, line_labels=c_lab, labels=labels, label_n=label_n, label_values=label_v,
                    facilities=show_f, halo=halo, radius=radius, unit_m=unit_m, unit=unit, height=h, rev=rev_key, aspect=aspect)

    def on_pick(k):
        p = (ss.get(k) or {}).get("selection", {}).get("points", [])
        p = [q for q in p if q.get("customdata")]
        if p:
            c = p[0]["customdata"]
            c = [c[str(i)] for i in range(3)] if isinstance(c, dict) else c
            ss.selected = tuple(c)

    def on_find():
        if ss.find:
            ss.selected = ("well", ss.find, res)

    def map_page(kinds, key):
        c0, c1, c2, c3 = st.columns([1.25, 1, 1.1, 1.75] if key != "map_align" else [.01, 1, 1.1, 2.4], vertical_alignment="bottom")
        if key != "map_align":
            v = c0.segmented_control("Show", ["Both maps", "Excess", "Deficit"], default="Both maps", key="mview") or "Both maps"
            kinds = ["Excess", "Deficit"] if v == "Both maps" else [v]
            key = "map_" + norm(v)
        zoom = c1.selectbox("Zoom to", ["Full reservoir", *sorted(W.CPS.unique()), "Selected item"], key="zoom")
        c2.selectbox("Find a well", sorted(W.Well), index=None, key="find", on_change=on_find, placeholder="Type a well name")
        c3.caption("Scroll to zoom, drag to move, double-click to reset. Click a marker for its details."
                   + (" Both maps move together." if len(kinds) > 1 else ""))
        sel, xy = ss.selected, None
        if sel:
            q = W[W.Well == sel[1]] if sel[0] == "well" else S[S.Site == sel[1]]
            if len(q):
                xy = (float(q.X.iloc[0]), float(q.Y.iloc[0]))
        box_ = full
        if zoom == "Selected item" and xy:
            h_ = max(3 * radius, 3000) / unit_m
            box_ = (xy[0] - h_, xy[1] - h_, xy[0] + h_, xy[1] + h_)
        elif zoom in set(W.CPS):
            q = W[W.CPS == zoom]
            box_ = (q.X.min() - pad, q.Y.min() - pad, q.X.max() + pad, q.Y.max() + pad)
        left, right = st.columns([4.2, 1.25])
        with left:
            srf = prepare() if kinds != ["Alignment"] else {}
            for k in kinds:
                if k != "Alignment" and k not in srf:
                    st.info(f"No {k.lower()} surface: these wells have no {k.lower()}, or fewer than three wells are selected.")
            rk = f"{key}|{res}|{zoom}|{cps}|{man}|{xy if zoom == 'Selected item' else ''}"
            fig = build_map(kinds, W, Sm, F, layers, srf, T, cfg_for(rk, .5 if len(kinds) > 1 else .95), box_, xy)
            st.plotly_chart(fig, key=key, width="stretch", theme=None, config=EXPORT_CFG, on_select=lambda: on_pick(key), selection_mode="points")
        with right:
            detail_card(ss.selected, W, S, T, unit, tf)
            if kinds == ["Alignment"]:
                st.markdown("##### Capacity by category")
                for c in CATS:
                    q = W[W.Category == c]
                    v = q.Deficit.sum() if c.startswith("Def") else q.Excess.sum()
                    st.markdown(f"<span class='chip'><i style='background:{T['cat'][c]}'></i>{esc(c)}</span><br><b>{short(v)}{esc(ul)}</b> in {len(q)} wells", unsafe_allow_html=True)
            else:
                k = kinds[-1] if len(kinds) == 1 else "Deficit"
                q = W[W[k] > 0].nlargest(8, k)
                st.markdown(f"##### Largest {k.lower()}")
                st.dataframe(q[["Well", k, "NearestM"]].round(0).rename(columns={"NearestM": "Activity (m)"}), hide_index=True, width="stretch",
                             column_config={k: st.column_config.NumberColumn(format="localized"), "Activity (m)": st.column_config.NumberColumn(format="localized")})
        return fig

    if page == "Maps":
        map_page(["Excess", "Deficit"], "map")
        st.caption("The surface is an interpolation between injectors of this reservoir only; it shows no value beyond the set distance from a well.")

    elif page == "Alignment":
        map_page(["Alignment"], "map_align")
        tabs = st.tabs([f"{c} ({int((W.Category == c).sum())})" for c in CATS])
        for tab, c in zip(tabs, CATS):
            with tab:
                m = "Deficit" if c.startswith("Def") else "Excess"
                q = W[W.Category == c].sort_values(m, ascending=False)
                cols = {k: v for k, v in WCOLS.items() if k not in ("Reservoir", "Category")}
                table(q, cols, f"{norm(res)}_{norm(c)}", m) if len(q) else st.caption("No wells in this group.")

    elif page == "Dashboard":
        l, r = st.columns(2)
        with l:
            st.markdown("##### Excess and deficit by CPS")
            g = W.groupby("CPS")[["Excess", "Deficit"]].sum().sort_index(ascending=False)
            fig = go.Figure([go.Bar(y=g.index, x=-g.Deficit, orientation="h", name="Deficit", marker_color=T["dfc"], text=g.Deficit.map(short), customdata=g.Deficit,
                                    hovertemplate="%{y}: deficit %{customdata:,.0f}<extra></extra>"),
                             go.Bar(y=g.index, x=g.Excess, orientation="h", name="Excess", marker_color=T["exc"], text=g.Excess.map(short),
                                    hovertemplate="%{y}: excess %{x:,.0f}<extra></extra>")])
            fig.update_traces(textposition="outside", cliponaxis=False, textfont_color=T["ink"], width=.55)
            m = max(g.Excess.max(), g.Deficit.max(), 1)
            style(fig, T).update_layout(barmode="overlay")
            fig.update_xaxes(range=[-1.22 * m, 1.22 * m], showticklabels=False)
            show(fig, "c_cps")
        with r:
            st.markdown("##### Deficit reached as matching distance grows")
            fig, xs_ = go.Figure(), np.arange(250, 5001, 50)
            for rr, dash in zip(avail, ("solid", "dash", "dot", "dashdot")):
                q = W3[(W3.Reservoir == rr) & (W3.Deficit > thr)]
                if len(q):
                    yv = [100 * q.Deficit[q.NearestM <= x].sum() / q.Deficit.sum() for x in xs_]
                    hot = rr == res
                    fig.add_scatter(x=xs_, y=yv, mode="lines", name=rr, line=dict(color=T["accent"] if hot else T["zero"], width=3 if hot else 2, dash=dash),
                                    hovertemplate=rr + ": %{y:.0f}%<extra></extra>")
            fig.add_vline(x=radius, line=dict(color=T["ink2"], width=1, dash="dot"))
            style(fig, T).update_layout(hovermode="x unified")
            fig.update_yaxes(range=[0, 102], ticksuffix="%")
            fig.update_xaxes(title="Matching distance (m)", tickformat=",d")
            show(fig, "c_dist")
        l, r = st.columns(2)
        with l:
            st.markdown("##### Activity entries by month")
            q = a[a.Reservoir == res].drop_duplicates("Entry")
            fig = go.Figure()
            mon = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
            for ty in types:
                p = q[(q.Type == ty) & q.Date.notna()]
                if len(p):
                    n = p.Date.dt.month.value_counts().reindex(range(1, 13), fill_value=0)
                    fig.add_bar(x=mon, y=n.values, name=ty, marker=dict(color=T["act"][ty], line=dict(color=T["card"], width=1.5)), hovertemplate=ty + " %{x}: %{y}<extra></extra>")
            style(fig, T).update_layout(barmode="stack", bargap=.35)
            show(fig, "c_mon")
            nd = int(q.Date.isna().sum())
            st.caption(f"{len(q)} entries in {res}, repeat visits included." + (f" {nd} have no date and are not plotted." if nd else ""))
        with r:
            st.markdown("##### Where activities sit")
            order = ["Deficit only", "Deficit and excess", "Excess only", "No excess or deficit within distance"]
            g = S.groupby(["Type", "Context"]).size().unstack(fill_value=0).reindex(columns=order, fill_value=0) if len(S) else pd.DataFrame()
            fig = go.Figure()
            for o, col in zip(order, (T["dfc"], T["cat"][CATS[2]], T["exc"], T["zero"])):
                if len(g) and g[o].sum():
                    fig.add_bar(y=g.index, x=g[o], orientation="h", name=o, marker=dict(color=col, line=dict(color=T["card"], width=1.5)),
                                text=g[o].where(g[o] > 0).map(lambda v: "" if pd.isna(v) else f"{v:.0f}"), textposition="inside", insidetextanchor="middle", insidetextfont_color="#fff" if col in (T["dfc"], T["exc"]) and mode == "light" else "#0b1620",
                                hovertemplate="%{y}, " + o.lower() + ": %{x} sites<extra></extra>")
            style(fig, T).update_layout(barmode="stack", bargap=.4)
            fig.update_xaxes(title=f"Activity sites, by what lies within {radius:,} m")
            show(fig, "c_ctx")
        st.markdown("##### All reservoirs under the same filters")
        g = rollup(W3, "Reservoir")
        g["Sites"] = g.Reservoir.map(S3.groupby("Reservoir").size()).fillna(0)
        g["Inj"] = g.Reservoir.map(S3[S3.InjectorSide.astype(bool)].groupby("Reservoir").size()).fillna(0)
        table(g, dict(Reservoir="Reservoir", Wells="Wells", Target="Target", Rate="Constrained rate", Excess="Excess", Deficit="Deficit", Net="Net", CoveredPct="Deficit near activity %",
                      Sites="Activity sites", Inj="Injector sites"), "reservoir_comparison")

    elif page == "Rankings":
        t1, t2, t3, t4 = st.tabs(["Deficit wells without activity", "Excess wells", "Activities", "Manifolds"])
        base = {k: v for k, v in WCOLS.items() if k not in ("Reservoir",)}
        with t1:
            st.caption("Largest deficits with no planned activity inside the matching distance. Online excess nearby shows spare capacity on online wells within the same distance.")
            table(W[W.Category == CATS[1]].sort_values("Deficit", ascending=False), base, "deficit_without_activity", "Deficit")
        with t2:
            table(W[W.Category.isin(CATS[2:])].sort_values("Excess", ascending=False), base, "excess_wells", "Excess")
        with t3:
            st.caption("Ranked by the deficit found within the matching distance. A deficit can be counted for more than one activity.")
            table(S.sort_values("DeficitNear", ascending=False), {k: v for k, v in SCOLS.items() if k != "Reservoir"}, "activities", SCOLS["DeficitNear"])
        with t4:
            table(rollup(W, "Manifold").sort_values("Deficit", ascending=False), dict(Manifold="Manifold", Wells="Wells", Target="Target", Rate="Constrained rate", Excess="Excess", Deficit="Deficit",
                  Net="Net", Covered="Deficit near activity", Uncovered="Deficit without activity", CoveredPct="Near activity %"), "manifolds", "Deficit")

    elif page == "Export":
        settings = [("Reservoir on screen", res), ("CPS filter", ", ".join(cps) or "All"), ("Manifold filter", ", ".join(man) or "All"), ("Status filter", ", ".join(sts) or "All"),
                    ("Activity types", ", ".join(types)), ("Activity wells", side), ("Months", f"{months[0]}–{months[1]}"), ("Matching distance (m)", radius), ("Ignored up to", thr),
                    ("IDW power / neighbours / smoothing (m)", f"{power} / {knn} / {smooth}"), ("Coordinates", crs_label), ("Rate unit", unit or "not stated in workbook"),
                    ("Files", ", ".join(f.name for f in xls))]
        l, r = st.columns(2, gap="large")
        with l:
            st.markdown("##### Print-quality map")
            what = st.selectbox("Map", ["Excess and deficit", "Excess", "Deficit", "Alignment"], key="x_what")
            f1, f2 = st.columns(2)
            ff = f1.selectbox("Format", ["PNG", "PDF", "SVG"], key="x_fmt")
            dpi = f2.select_slider("Resolution (dpi)", [150, 300, 450, 600], 300, key="x_dpi", disabled=ff == "SVG")
            title = st.text_input("Title", f"Rumaila {res}: 2027 activities and injection capacity", key=f"x_title_{res}")
            kinds = ["Excess", "Deficit"] if what == "Excess and deficit" else [what]
            sig = repr((what, ff, dpi, title, settings, surf_style, opacity, c_lines, c_lab, pal_e, pal_d, rev, nlev, max_e, max_d, same, labels, label_n, label_v, show_a, show_f, halo, reach, grid_n,
                        bool(clip), len(layers), position, undated, amb, sorted(ss.overrides.items())))
            if st.button("Create map", type="primary", key="x_go"):
                with st.spinner("Drawing…"):
                    srf = prepare() if what != "Alignment" else {}
                    flt = "; ".join(f"{k} {', '.join(v)}" for k, v in (("CPS", cps), ("manifold", man), ("status", sts)) if v)
                    notes = [f"{len(W)} injectors, {len(S)} activity sites. Matching distance {radius:,} m." + (f" Filters: {flt}." if flt else ""),
                             f"Coordinates: {crs_label}." + ("" if unit else " Rate unit not stated in the workbook."),
                             f"Surface: IDW power {power:g}, {knn} wells, {smooth} m smoothing, shown within {reach:,} m of a well." if srf else "Shaded areas show the matching distance around each well.",
                             "Outlined activity markers are injectors; dotted lines join NWD surface and target positions."]
                    ss.x_out = (sig, print_map(kinds, W, Sm, F if show_f else F.iloc[0:0], layers, srf, cfg_for("", 1), full, title, notes, ff.lower(), dpi), ff)
            if ss.get("x_out"):
                if ss.x_out[0] == sig:
                    data = ss.x_out[1]
                    if ff == "PNG":
                        st.image(data, width=460)
                    st.download_button(f"Download {ff} ({len(data) / 1e6:.1f} MB)", data, f"rumaila_{norm(res)}_{norm(what)}.{ff.lower()}", key="x_dl")
                else:
                    st.caption("Settings changed since the last map. Create it again.")
        with r:
            st.markdown("##### Interactive map and data")
            st.caption("Every file uses the filters and settings now in the sidebar.")
            if st.button("Prepare files", key="x_prep"):
                fig = build_map(["Excess", "Deficit"], W, Sm, F, layers, prepare(), T, cfg_for("x", .5), full, None)
                fig.update_layout(paper_bgcolor=T["card"])
                ss.x_files = (repr((settings, mode, position, undated, amb, sorted(ss.overrides.items()))), fig.to_html(include_plotlyjs="cdn", config=EXPORT_CFG).encode(), results_xlsx(W3, S3, settings, acts_all),
                              results_geojson(W3, S3, pcrs, None), results_geojson(W3, S3, pcrs, tf) if tf else None)
            if ss.get("x_files"):
                if ss.x_files[0] == repr((settings, mode, position, undated, amb, sorted(ss.overrides.items()))):
                    _, h_, x_, gj, gw = ss.x_files
                    st.download_button("Interactive map (HTML)", h_, f"rumaila_{norm(res)}_map.html", "text/html", key="d1")
                    st.download_button("Results, all reservoirs (Excel)", x_, "rumaila_alignment_results.xlsx", key="d2")
                    st.download_button("GeoJSON, native grid", gj, "rumaila_alignment_native.geojson", "application/geo+json", key="d3")
                    if gw:
                        st.download_button("GeoJSON, WGS 84", gw, "rumaila_alignment_wgs84.geojson", "application/geo+json", key="d4")
                    else:
                        st.caption("Declare the project EPSG to also get a WGS 84 GeoJSON.")
                else:
                    st.caption("Settings changed. Prepare the files again.")

    else:
        amb_n, un = acts_all[acts_all.Ambiguous], acts_all[acts_all.Reservoir.eq("Unresolved")]
        other = acts_all[~acts_all.Reservoir.isin([*avail, "Unresolved"]) & ~acts_all.Ambiguous]
        if len(un):
            issues.append(("Check", f"{un.Entry.nunique()} activity entries have no reservoir in the data and are not matched: " + ", ".join(sorted(un.Name.unique()))))
        if len(other):
            issues.append(("Check", f"{other.Entry.nunique()} activity entries belong to a reservoir without capacity data and are not matched: " + ", ".join(sorted((other.Name + " (" + other.Reservoir + ")").unique()))))
        if len(amb_n):
            issues.append(("Check", f"{amb_n.Entry.nunique()} activity entries are on wells listed in several reservoirs: " + ", ".join(sorted(amb_n.Name.unique()))))
        wo = acts_all[acts_all.Type.isin(["RWO", "Rigless"])]
        if len(wo):
            hit = wo[wo.Role == "WI injector"].Name.nunique()
            issues.append(("OK" if hit else "Check", f"{hit} of {wo.Name.nunique()} RWO and Rigless wells appear in the WI capacity table."))
        nm = acts_all[acts_all.Date.isna()].Entry.nunique()
        if nm:
            issues.append(("Check", f"{nm} activities have no date."))
        if "DATA QUALITY ALERT" in meta:
            issues.append(("Note", "Workbook note: " + meta["DATA QUALITY ALERT"]))
        if not pcrs:
            issues.append(("Check", f"No coordinate system is declared. Distances assume the coordinates are in {unit_name}."))
        st.markdown("##### Findings")
        st.dataframe(pd.DataFrame(issues, columns=["Result", "Finding"]), hide_index=True, width="stretch", column_config={"Result": st.column_config.TextColumn(width="small")})
        st.markdown("##### Set the reservoir for unclear activity wells")
        st.caption("Choose a reservoir only where you know it. The rest stay as they are.")
        need = acts_all[(acts_all.Reservoir.eq("Unresolved") | acts_all.Ambiguous | acts_all.Basis.eq("Set by user") | acts_all.index.isin(other.index)) & acts_all.Type.ne("NWD")]
        if len(need):
            g = need.groupby("Name").agg(Activities=("Type", lambda s: ", ".join(sorted(set(s)))), Listed=("Reservoir", lambda s: ", ".join(sorted(set(s))))).reset_index()
            g["Set to"] = [ss.overrides.get(key_name(n), [None])[0] for n in g.Name]
            ed = st.data_editor(g, hide_index=True, key="ov_edit", disabled=["Name", "Activities", "Listed"], column_config={"Set to": st.column_config.SelectboxColumn(options=avail)})
            if st.button("Apply reservoirs", key="ov_go"):
                ss.overrides = {key_name(n): [v] for n, v in zip(ed.Name, ed["Set to"]) if isinstance(v, str) and v}
                del ss["ov_edit"]
                st.rerun()
        if layer_log:
            st.markdown("##### Map layers")
            st.dataframe(pd.DataFrame(layer_log), hide_index=True, width="stretch")
        st.markdown("##### Sheets recognised")
        st.dataframe(pd.DataFrame(D["log"]), hide_index=True, width="stretch")
        st.markdown("##### Activity audit")
        st.dataframe(acts_all.drop(columns=["Entry", "InjectorSide", "Ambiguous"]).rename(columns=dict(Basis="Reservoir set by", SX="Surface X", SY="Surface Y")), hide_index=True, width="stretch",
                     column_config={"Date": st.column_config.DateColumn(format="DD MMM YYYY")})


main()
