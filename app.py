"""Water injection planner.

Shows where water injection capacity is in excess or in deficit, and which planned
activity (new wells, RWO, Rigless, ...) sits beside it. The same drawing is used on the
screen and in the PowerPoint file, so both always show the same numbers.

Run:  streamlit run app.py
"""
from __future__ import annotations

import datetime as dt
import io
import re
import zipfile
from html import escape
from pathlib import Path

import numpy as np
import pandas as pd
import shapely
import streamlit as st
from lxml import etree
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu
from shapely.geometry import MultiPolygon, Point, Polygon, box

try:
    import shapefile  # pyshp
except ImportError:  # shown to the user in the app
    shapefile = None

HERE = Path(__file__).resolve().parent

# =====================================================================================
# 1. LOOK
# =====================================================================================
NAVY, SLATE, GREEN, RED, BLUE = "12324A", "4A5B6A", "14784F", "C93A30", "1F5F8B"
DARK_RED, DARK_BLUE, GREY = "8D1F1A", "0F3A5C", "75838F"
MAG, YEL, GOLD = "B3126B", "F2B400", "8F6000"
PAPER, RULE, PANEL_LINE, EMPTY, PAT_LINE = "F5F6F1", "D5DBDD", "8B9AA8", "F4F6F5", "B4BEC5"
HEAD, BODY = "Space Grotesk", "Inter"

# pill fill, pill text, mark colour, mark shape
STYLE = {
    "producer": ("F8E3EE", MAG, MAG, "star"),
    "injector": ("FDEFC3", "6B4B00", YEL, "star"),
    "NWD": ("F8E3EE", MAG, MAG, "star"),
    "Rigless": ("DDF1EA", "0B6B4F", "0A9A70", "tri"),
    "RWO": ("E9E2FB", "4F22B8", "6A35E0", "diamond"),
    "Drilling": ("FBE7D0", "8A4B00", "E08A1E", "rect"),
    "RESP": ("DCEFF5", "0B5E75", "1793B3", "oval"),
    "NESP": ("F6E6CF", "7A4A00", "A8660F", "oval"),
    "PIC": ("DCE8F7", "1C4A86", "2F6FC4", "rect"),
    "Acid stimulation": ("E6F0D2", "4B6410", "7FA31B", "diamond"),
    "Frac": ("FBE0DC", "8D1F1A", "D1493C", "tri"),
}
OTHER_STYLE = ("E8ECEF", "3D4C59", "6B7A87", "oval")
TYPE_ORDER = ["NWD", "Rigless", "RWO", "Drilling", "RESP", "NESP", "PIC", "Acid stimulation", "Frac"]
TEAM = {"Reservoir": ("E1F1E9", GREEN), "BMT": ("FBEFE0", "8A4B00"), "NWD": ("F8E3EE", MAG),
        "Operations": ("E3EDF6", BLUE)}

SIDE = {
    "Deficit": dict(col=RED, txt=DARK_RED, sign="−", noun="deficit",
                    ramp=[(0, "FDEAE5"), (.5, "F3A797"), (1, "DD6150")],
                    full=[(0, "FDEAE5"), (.25, "F7BBAD"), (.5, "E97F6B"), (.75, "CE4034"), (1, "8D1F1A")]),
    "Excess": dict(col=BLUE, txt=DARK_BLUE, sign="+", noun="excess",
                   ramp=[(0, "E6F2FB"), (.5, "A5CFEE"), (1, "5B9FD3")],
                   full=[(0, "E6F2FB"), (.25, "A5CFEE"), (.5, "4F95CB"), (.75, "1F5F8B"), (1, "0F3A5C")]),
}


def style_of(kind: str):
    return STYLE.get(kind, OTHER_STYLE)


def mix(stops, v: float) -> str:
    """Colour at position v (0 to 1) on a list of (position, hex) stops."""
    v = min(1.0, max(0.0, float(v)))
    for (a, ca), (b, cb) in zip(stops, stops[1:]):
        if v <= b:
            f = 0.0 if b == a else (v - a) / (b - a)
            pa, pb = (tuple(int(c[i:i + 2], 16) for i in (0, 2, 4)) for c in (ca, cb))
            return "".join(f"{round(x + (y - x) * f):02X}" for x, y in zip(pa, pb))
    return stops[-1][1]


def is_dark(hex_: str) -> bool:
    r, g, b = (int(hex_[i:i + 2], 16) for i in (0, 2, 4))
    return .299 * r + .587 * g + .114 * b < 150


# Letter widths (1/1000 of the font size) for wrapping and for keeping labels apart.
_CH = [chr(c) for c in range(32, 127)] + ["−", "·", "–", "’", "\u00a0"]
_W = {
    "r": "281 288 466 633 642 982 644 300 365 365 501 662 288 460 288 360 631 407 610 618 646 608 620 566 619 620 288 302 662 662 662 511 966 690 654 730 722 601 590 746 743 269 571 672 565 903 753 765 639 765 644 642 646 744 690 985 682 679 629 365 360 365 471 456 323 562 612 571 612 583 370 613 591 242 242 549 242 876 591 600 612 612 376 528 327 591 562 818 546 562 552 426 333 426 662 662 288 500 261 281",
    "b": "237 338 552 649 655 1016 672 339 377 377 559 679 334 468 334 388 674 431 630 646 676 639 649 582 651 649 334 343 679 679 679 560 1016 747 662 740 722 607 587 750 747 281 584 719 565 932 762 771 648 777 657 655 667 732 747 1038 738 731 664 377 388 377 487 476 365 581 630 588 630 596 398 632 623 271 271 580 271 913 623 613 630 630 407 560 366 623 600 850 580 602 573 469 372 469 679 679 334 500 311 237",
    "h": "254 298 514 636 606 758 591 294 398 390 540 620 294 432 298 388 648 452 594 608 636 600 618 554 600 618 298 298 620 620 620 578 1014 634 664 644 666 554 534 662 656 264 610 626 542 882 670 676 604 676 632 606 588 672 618 898 644 624 576 358 388 358 620 620 296 578 638 586 638 577 436 638 616 266 268 564 266 854 616 612 638 638 396 524 456 616 548 784 592 616 518 466 258 466 620 620 218 584 294 254",
}
_W = {k: dict(zip(_CH, map(int, v.split()))) for k, v in _W.items()}


def width(s: str, size: float, bold=False, font=BODY) -> float:
    t = _W["h" if font == HEAD else "b" if bold else "r"]
    return sum(t.get(c, 640) for c in str(s)) * size / 1000


def fit(s: str, size: float, w: float, bold=False, font=BODY) -> str:
    """Shorten a text with an ellipsis if it is wider than w."""
    s = str(s)
    if width(s, size, bold, font) <= w:
        return s
    while s and width(s + "…", size, bold, font) > w:
        s = s[:-1]
    return s.rstrip(" ,") + "…"


def f1(v: float) -> str:
    return f"{v:,.1f}"


# =====================================================================================
# 2. DRAWING: one scene, two outputs (SVG for the screen, native shapes for PowerPoint)
# =====================================================================================
class Layer:
    def __init__(self, name="", descr=""):
        self.items, self.name, self.descr = [], name, descr

    def group(self, name, descr=""):
        g = Layer(name, descr)
        self.items.append(("group", g))
        return g

    def geom(self, kind, x, y, w, h, fill=None, line=None, lw=.75, r=0.0, name="", tip="", shadow=False):
        self.items.append(("geom", dict(kind=kind, x=x, y=y, w=w, h=h, fill=fill, line=line, lw=lw, r=r,
                                        name=name, tip=tip, shadow=shadow)))

    def rect(self, x, y, w, h, fill=None, line=None, lw=.75, **k):
        self.geom("rect", x, y, w, h, fill, line, lw, **k)

    def round(self, x, y, w, h, fill=None, line=None, lw=.75, r=6, **k):
        self.geom("round", x, y, w, h, fill, line, lw, r=r, **k)

    def dot(self, x, y, r, fill, line="FFFFFF", lw=.75, **k):
        self.geom("oval", x - r, y - r, 2 * r, 2 * r, fill, line, lw, **k)

    def poly(self, pts, fill=None, line=None, lw=.75, name="", tip=""):
        self.items.append(("poly", dict(pts=pts, fill=fill, line=line, lw=lw, name=name, tip=tip)))

    def line(self, x1, y1, x2, y2, color=RULE, lw=.75):
        self.items.append(("line", dict(x1=x1, y1=y1, x2=x2, y2=y2, color=color, lw=lw)))

    def text(self, x, y, w, h, runs, size=10, color=SLATE, bold=False, font=BODY, al="l", lh=1.2,
             anchor="t", wrap=False, spc=0.0, ph=None, name=""):
        """runs: text, or [(text, {bold, color, size})...], or a list of such lists (one per paragraph)."""
        if isinstance(runs, str):
            paras = [[(runs, {})]]
        elif runs and isinstance(runs[0], list):
            paras = runs
        else:
            paras = [runs]
        self.items.append(("text", dict(x=x, y=y, w=w, h=h, paras=paras, size=size, color=color, bold=bold,
                                        font=font, al=al, lh=lh, anchor=anchor, wrap=wrap, spc=spc, ph=ph,
                                        name=name)))

    def star(self, x, y, r, injector, name="", tip=""):
        pts = [(0, -13), (3.8, -4), (13, -3.6), (5.8, 2.4), (8.2, 12), (0, 6.8), (-8.2, 12), (-5.8, 2.4),
               (-13, -3.6), (-3.8, -4)]
        self.poly([(x + a * r / 13, y + b * r / 13) for a, b in pts], YEL if injector else MAG,
                  NAVY if injector else "FFFFFF", .75, name, tip)

    def mark(self, kind, x, y, r, name="", tip="", lw=.3):
        """Small map mark of an activity type."""
        _, _, col, shape = style_of(kind)
        if shape == "star":
            self.star(x, y, r * 1.25, kind == "injector", name, tip)
        else:
            self.geom(shape, x - r, y - r, 2 * r, 2 * r, col, "FFFFFF", lw, name=name, tip=tip)

    def card(self, x, y, w, h):
        self.round(x, y, w, h, "FFFFFF", r=9, name="Card", shadow=True)

    def badge(self, x, y, n, z=17):
        self.dot(x, y, z / 2, NAVY, None, name=f"Area {n}")
        self.text(x - z / 2, y - z / 2, z, z, str(n), 11 if z < 20 else 13, "FFFFFF", True, al="ctr",
                  anchor="ctr", lh=1.1)

    def big(self, x, y, v, col, size=22, w=130, al="l", unit=" mbd"):
        self.text(x, y, w, size * 1.27, [(v, {"size": size}), (unit, {"size": 12})], size, col, True, HEAD,
                  al=al, lh=1.2)


class Slide(Layer):
    def __init__(self, key, eye, title, note="", notes=""):
        super().__init__(title)
        self.key, self.title, self.notes, self.number = key, title, notes, 0
        if eye is not None:
            self.text(32, 12, 520, 15.8, eye, 12.5, GREEN, True, HEAD, lh=1.1, spc=1.5)
            self.text(488, 12, 440, 17.6, note, 13, SLATE, al="r")
            size = 28.0
            while width(title, size, True, HEAD) > 905 and size > 18:
                size -= .5
            self.text(32, 31, 896, 33, title, size, NAVY, True, HEAD, lh=1.1, spc=-.3, ph="title")


def _lines(t):
    """Break paragraphs into lines of runs (only wraps when asked)."""
    out = []
    for p in t["paras"]:
        runs = [(str(s), {**{"size": t["size"], "color": t["color"], "bold": t["bold"], "font": t["font"]}, **o})
                for s, o in p]
        if not t["wrap"]:
            out.append(runs)
            continue
        line, used = [], 0.0
        for s, o in runs:
            for word in re.findall(r"[ \n\t]+|[^ \n\t]+", s):
                ww = width(word, o["size"], o["bold"], o["font"])
                if used + ww > t["w"] + .5 and line and word.strip():
                    out.append(line)
                    line, used = [], 0.0
                if not line and not word.strip():
                    continue
                if line and line[-1][1] == o:
                    line[-1] = (line[-1][0] + word, o)
                else:
                    line.append((word, o))
                used += ww
        out.append(line)
    return out


# ---------------------------------------------------------------------------- SVG
def _svg_fill(fill, defs):
    if fill is None:
        return "none"
    if fill == "hatch":
        return "url(#hatch@)"
    if isinstance(fill, list):
        gid = "g" + "".join(c for _, c in fill) + "@"
        defs[gid] = f'<linearGradient id="{gid}">' + "".join(
            f'<stop offset="{p}" stop-color="#{c}"/>' for p, c in fill) + "</linearGradient>"
        return f"url(#{gid})"
    return "#" + fill


def _svg_items(items, defs, out):
    for kind, o in items:
        if kind == "group":
            out.append(f'<g role="img" aria-label="{escape(o.descr or o.name)}">')
            _svg_items(o.items, defs, out)
            out.append("</g>")
            continue
        tip = f' data-t="{escape(o["tip"])}"' if o.get("tip") else ""
        if kind in ("geom", "poly"):
            st_ = f'fill="{_svg_fill(o["fill"], defs)}"'
            if o["line"]:
                st_ += f' stroke="#{o["line"]}" stroke-width="{o["lw"]}" stroke-linejoin="round"'
        if kind == "geom":
            x, y, w, h, k = o["x"], o["y"], o["w"], o["h"], o["kind"]
            if o["shadow"]:
                st_ += ' filter="url(#sh@)"'
            if k in ("rect", "round"):
                r = f' rx="{o["r"]:.1f}"' if k == "round" else ""
                out.append(f'<rect x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}"{r} {st_}{tip}/>')
            elif k == "oval":
                out.append(f'<ellipse cx="{x + w / 2:.2f}" cy="{y + h / 2:.2f}" rx="{w / 2:.2f}" ry="{h / 2:.2f}" {st_}{tip}/>')
            else:
                p = ([(x + w / 2, y), (x + w, y + h / 2), (x + w / 2, y + h), (x, y + h / 2)] if k == "diamond"
                     else [(x + w / 2, y), (x + w, y + h), (x, y + h)])
                out.append(f'<polygon points="{" ".join(f"{a:.2f},{b:.2f}" for a, b in p)}" {st_}{tip}/>')
        elif kind == "poly":
            out.append(f'<polygon points="{" ".join(f"{a:.2f},{b:.2f}" for a, b in o["pts"])}" {st_}{tip}/>')
        elif kind == "line":
            out.append(f'<line x1="{o["x1"]:.2f}" y1="{o["y1"]:.2f}" x2="{o["x2"]:.2f}" y2="{o["y2"]:.2f}" '
                       f'stroke="#{o["color"]}" stroke-width="{o["lw"]}"/>')
        elif kind == "text":
            ls = _lines(o)
            step = o["size"] * o["lh"]
            y = o["y"] + ((o["h"] - step * len(ls)) / 2 if o["anchor"] == "ctr" else 0)
            ax = {"l": o["x"], "ctr": o["x"] + o["w"] / 2, "r": o["x"] + o["w"]}[o["al"]]
            an = {"l": "start", "ctr": "middle", "r": "end"}[o["al"]]
            sp = f' letter-spacing="{o["spc"]}"' if o["spc"] else ""
            for i, runs in enumerate(ls):
                body = "".join(
                    f'<tspan font-family="\'{r["font"]}\',\'Segoe UI\',Arial,sans-serif" font-size="{r["size"]}" '
                    f'font-weight="{700 if r["bold"] else 400}" fill="#{r["color"]}">{escape(s)}</tspan>'
                    for s, r in runs)
                out.append(f'<text x="{ax:.2f}" y="{y + step * i + step * .8:.2f}" text-anchor="{an}"{sp} '
                           f'xml:space="preserve">{body}</text>')


def slide_svg(s: Slide, uid=0) -> str:
    """The slide as SVG. "@" in the ids is replaced by the slide number, so that no two slides share an id."""
    defs, out = {}, []
    _svg_items(s.items, defs, out)
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 540" role="group" '
            f'aria-label="{escape(s.title)}"><defs>'
            '<filter id="sh@" x="-5%" y="-5%" width="110%" height="112%"><feDropShadow dx="0" dy="2" '
            'stdDeviation="4.5" flood-color="#12324A" flood-opacity=".09"/></filter>'
            '<pattern id="hatch@" width="5" height="5" patternUnits="userSpaceOnUse" patternTransform="rotate(-45)">'
            '<rect width="5" height="5" fill="#fff"/><rect width="2.1" height="5" fill="#C3CCD2"/></pattern>'
            + "".join(defs.values()) + f'</defs><rect width="960" height="540" fill="#{PAPER}"/>' + "".join(out) + "</svg>")
    return re.sub(r'(id="|url\(#)(sh|hatch|g[0-9A-F]+)@', rf"\g<1>\g<2>_{uid}", svg)


# ---------------------------------------------------------------------------- PowerPoint
_NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
       'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
       'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')


def _e(v):
    return int(round(v * 12700))


def _x(s):
    return escape(re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(s)), quote=True)


def _px_fill(fill):
    if fill is None:
        return "<a:noFill/>"
    if fill == "hatch":
        return ('<a:pattFill prst="wdUpDiag"><a:fgClr><a:srgbClr val="A9B5BE"/></a:fgClr>'
                '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>')
    if isinstance(fill, list):
        gs = "".join(f'<a:gs pos="{int(p * 100000)}"><a:srgbClr val="{c}"/></a:gs>' for p, c in fill)
        return f'<a:gradFill rotWithShape="1"><a:gsLst>{gs}</a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>'
    return f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'


def _px_line(line, lw):
    if not line:
        return "<a:ln><a:noFill/></a:ln>"
    return f'<a:ln w="{_e(lw)}"><a:solidFill><a:srgbClr val="{line}"/></a:solidFill><a:round/></a:ln>'


def _bounds(items):
    xs, ys = [], []
    for k, o in items:
        if k == "group":
            b = _bounds(o.items)
            if b:
                xs += [b[0], b[2]]
                ys += [b[1], b[3]]
        elif k == "poly":
            xs += [p[0] for p in o["pts"]]
            ys += [p[1] for p in o["pts"]]
        elif k == "line":
            xs += [o["x1"], o["x2"]]
            ys += [o["y1"], o["y2"]]
        else:
            xs += [o["x"], o["x"] + o["w"]]
            ys += [o["y"], o["y"] + o["h"]]
    return (min(xs), min(ys), max(xs), max(ys)) if xs else None


def _px_items(items, out, ids):
    for kind, o in items:
        ids[0] += 1
        i = ids[0]
        if kind == "group":
            b = _bounds(o.items)
            if not b:
                continue
            xf = (f'<a:off x="{_e(b[0])}" y="{_e(b[1])}"/><a:ext cx="{_e(b[2] - b[0])}" cy="{_e(b[3] - b[1])}"/>'
                  f'<a:chOff x="{_e(b[0])}" y="{_e(b[1])}"/><a:chExt cx="{_e(b[2] - b[0])}" cy="{_e(b[3] - b[1])}"/>')
            out.append(f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{i}" name="{_x(o.name)}" descr="{_x(o.descr)}"/>'
                       f'<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>{xf}</a:xfrm></p:grpSpPr>')
            _px_items(o.items, out, ids)
            out.append("</p:grpSp>")
            continue
        nm = _x(o.get("name") or kind.title())
        if kind == "line":
            x, y = min(o["x1"], o["x2"]), min(o["y1"], o["y2"])
            fl = (' flipH="1"' if o["x2"] < o["x1"] else "") + (' flipV="1"' if o["y2"] < o["y1"] else "")
            out.append(f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{i}" name="Line {i}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
                       f'<p:spPr><a:xfrm{fl}><a:off x="{_e(x)}" y="{_e(y)}"/><a:ext cx="{_e(abs(o["x2"] - o["x1"]))}" '
                       f'cy="{_e(abs(o["y2"] - o["y1"]))}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
                       f'{_px_line(o["color"], o["lw"])}</p:spPr></p:cxnSp>')
            continue
        if kind == "geom":
            x, y, w, h = o["x"], o["y"], o["w"], o["h"]
            prst = {"rect": "rect", "round": "roundRect", "oval": "ellipse", "diamond": "diamond", "tri": "triangle"}[o["kind"]]
            av = (f'<a:avLst><a:gd name="adj" fmla="val {int(min(50000, 100000 * o["r"] / max(min(w, h), .01)))}"/></a:avLst>'
                  if o["kind"] == "round" else "<a:avLst/>")
            geo = f'<a:prstGeom prst="{prst}">{av}</a:prstGeom>'
        elif kind == "poly":
            xs, ys = [p[0] for p in o["pts"]], [p[1] for p in o["pts"]]
            x, y, w, h = min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)
            pt = [f'<a:pt x="{_e(a - x)}" y="{_e(b - y)}"/>' for a, b in o["pts"]]
            geo = (f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>'
                   f'<a:path w="{max(1, _e(w))}" h="{max(1, _e(h))}"><a:moveTo>{pt[0]}</a:moveTo>'
                   + "".join(f"<a:lnTo>{q}</a:lnTo>" for q in pt[1:]) + "<a:close/></a:path></a:pathLst></a:custGeom>")
        if kind in ("geom", "poly"):
            sh = ""
            if o.get("shadow"):
                sh = ('<a:effectLst><a:outerShdw blurRad="114300" dist="25400" dir="5400000" algn="bl" rotWithShape="0">'
                      '<a:srgbClr val="12324A"><a:alpha val="9000"/></a:srgbClr></a:outerShdw></a:effectLst>')
            out.append(f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{nm}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>'
                       f'<a:off x="{_e(x)}" y="{_e(y)}"/><a:ext cx="{_e(w)}" cy="{_e(h)}"/></a:xfrm>{geo}'
                       f'{_px_fill(o["fill"])}{_px_line(o["line"], o["lw"])}{sh}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>'
                       f'<a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>')
            continue
        # text
        ps = ""
        for p in o["paras"]:
            rs = ""
            for s, q in p:
                q = {**{"size": o["size"], "color": o["color"], "bold": o["bold"], "font": o["font"]}, **q}
                sp = f' spc="{int(o["spc"] * 100)}"' if o["spc"] else ""
                pr = (f'lang="en-US" sz="{int(round(q["size"] * 100))}" b="{int(q["bold"])}"{sp} dirty="0"><a:solidFill>'
                      f'<a:srgbClr val="{q["color"]}"/></a:solidFill><a:latin typeface="{q["font"]}"/>'
                      f'<a:ea typeface="{q["font"]}"/><a:cs typeface="{q["font"]}"/></a:rPr>')
                if s == "#PAGE":
                    rs += (f'<a:fld id="{{F7021451-1387-4CA6-816F-3879F97B5CBC}}" type="slidenum"><a:rPr {pr}'
                           f'<a:t>{o.get("page", "")}</a:t></a:fld>')
                else:
                    rs += f'<a:r><a:rPr {pr}<a:t>{_x(s)}</a:t></a:r>'
            ps += (f'<a:p><a:pPr marL="0" indent="0" algn="{o["al"]}"><a:lnSpc><a:spcPts val="{int(o["size"] * o["lh"] * 100)}"/>'
                   f'</a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/></a:pPr>{rs}</a:p>')
        nv = ('<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr>' if o["ph"] == "title"
              else '<p:cNvSpPr txBox="1"/><p:nvPr/>')
        nm = "Title" if o["ph"] else _x(o["name"] or "Text")
        out.append(f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{nm} {i}"/>{nv}</p:nvSpPr><p:spPr><a:xfrm>'
                   f'<a:off x="{_e(o["x"])}" y="{_e(o["y"])}"/><a:ext cx="{_e(o["w"])}" cy="{_e(o["h"])}"/></a:xfrm>'
                   f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody>'
                   f'<a:bodyPr wrap="{"square" if o["wrap"] else "none"}" lIns="0" tIns="0" rIns="0" bIns="0" '
                   f'anchor="{o["anchor"]}"><a:noAutofit/></a:bodyPr><a:lstStyle/>{ps}</p:txBody></p:sp>')


def build_pptx(slides: list[Slide], title: str) -> bytes:
    tpl = HERE / "template.pptx"
    prs = Presentation(str(tpl)) if tpl.exists() else Presentation()
    prs.slide_width, prs.slide_height = Emu(_e(960)), Emu(_e(540))
    lay = next((l for l in prs.slide_layouts if l.name.lower().startswith("title only")), None) or prs.slide_layouts[-1]
    if tpl.exists():
        lay = next((l for l in prs.slide_layouts if any(p.placeholder_format.type == 1 for p in l.placeholders)), lay)
    for s in slides:
        sl = prs.slides.add_slide(lay)
        tree = sl.shapes._spTree
        for q in list(tree)[2:]:
            tree.remove(q)
        bg = sl.background.fill
        bg.solid()
        bg.fore_color.rgb = RGBColor.from_string(PAPER)
        out, ids = [], [1]
        _px_items(s.items, out, ids)
        root = etree.fromstring(f"<p:x {_NS}>{''.join(out)}</p:x>".encode("utf-8"))
        for q in root:
            tree.append(q)
        if s.notes:
            ns = sl.notes_slide
            if ns.notes_text_frame is None:  # the template has no notes text box
                ns.shapes._spTree.append(etree.fromstring((
                    f'<p:sp {_NS}><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>'
                    '<p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/>'
                    '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>').encode()))
            ns.notes_text_frame.text = s.notes
    prs.core_properties.title = title
    prs.core_properties.author = ""
    b = io.BytesIO()
    prs.save(b)
    return b.getvalue()


# =====================================================================================
# 3. INPUT FILES
# =====================================================================================
class InputError(Exception):
    """A problem the user can fix in a file. The message is shown in the app."""


def norm(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


RES = {"mi": "Mishrif", "mish": "Mishrif", "mishrif": "Mishrif", "mp": "Main Pay", "mainpay": "Main Pay",
       "us": "Upper Shale", "uppershale": "Upper Shale"}
ACT = {"nwd": "NWD", "newwell": "NWD", "newwells": "NWD", "rwo": "RWO", "workover": "RWO", "rigless": "Rigless",
       "drilling": "Drilling", "resp": "RESP", "nesp": "NESP", "pic": "PIC", "frac": "Frac", "frack": "Frac",
       "fracturing": "Frac", "acid": "Acid stimulation", "acidstimulation": "Acid stimulation", "stimulation": "Acid stimulation"}


def canon(v, table):
    if v is None or (isinstance(v, float) and np.isnan(v)) or str(v).strip() == "":
        return ""
    return table.get(norm(v), str(v).strip())


COLS = {
    "inj": {"Well": ["well", "wellname"], "Reservoir": ["reservoir"], "Panel": ["panel"], "CPS": ["cps"],
            "Status": ["status", "wellstatus"], "Target": ["targetbbld", "target", "monthlyreservoirtarget"],
            "Rate": ["wellconstrainedratebbld", "wellconstrainedrate", "constrainedrate", "rate"],
            "X": ["x", "wellx"], "Y": ["y", "welly"]},
    "cps": {"Name": ["name", "cps"], "X": ["x"], "Y": ["y"]},
    "act": {"Well": ["well", "wellname", "targetname"], "Reservoir": ["reservoir"], "Activity": ["activity", "type"],
            "Role": ["welltype", "role"], "Date": ["startdate", "date", "start"], "X": ["x"], "Y": ["y"],
            "Source": ["reservoirsource", "note", "source"]},
    "plan": {"Team": ["team"], "Action": ["action"], "Detail": ["detail", "details"], "From": ["waterfrom"],
             "Wells": ["wells"], "Date1": ["date1"], "Date2": ["date2"], "Label": ["label"]},
}
NEED = {"inj": ["Well", "Reservoir", "Status", "Target", "Rate", "X", "Y"], "cps": ["Name", "X", "Y"],
        "act": ["Well", "Reservoir", "Activity", "X", "Y"], "plan": ["Team", "Action"]}
OUT_COLS = {
    "inj": ["Well", "Reservoir", "Panel", "CPS", "Status", "Target (bbl/d)", "Well constrained rate (bbl/d)", "X", "Y"],
    "cps": ["Name", "X", "Y"],
    "act": ["Well", "Reservoir", "Activity", "Well type", "Start date", "X", "Y", "Reservoir source"],
    "plan": ["Team", "Action", "Detail", "Water from", "Wells", "Date 1", "Date 2", "Label"],
}
SHEET = {"inj": "Injectors", "cps": "CPS", "act": "Activities", "plan": "Action plan"}
FILES = {"inj": "1_Injectors.xlsx", "act": "2_Activities_2027.xlsx", "map": "3_Map_shapes.zip", "plan": "4_Action_plan.xlsx"}
LABEL = {"inj": "Injectors", "cps": "CPS locations", "act": "Activities", "panels": "Panel map",
         "patterns": "Pattern map", "plan": "Action plan"}


def _match(cells, kind):
    """Column index for each field, if this row is the header row of that table."""
    n = [norm(c) if c is not None else "" for c in cells]
    m = {f: next((n.index(a) for a in al if a in n), None) for f, al in COLS[kind].items()}
    return m if all(m[f] is not None for f in NEED[kind]) else None


def _sheet_kind(title):
    t = norm(title)
    if t.startswith("activit") and "register" not in t:
        return "act"
    if t.startswith("actionplan") or t == "actions":
        return "plan"
    if t in ("cps", "cpscoordinates"):
        return "cps"
    if t.startswith("injector") or t.startswith("wicapacity"):
        return "inj"
    return None


def read_table(rows, kind):
    for i, r in enumerate(rows[:12]):
        m = _match(r, kind)
        if m:
            d = pd.DataFrame([[q[j] if j is not None and j < len(q) else None for j in m.values()] for q in rows[i + 1:]],
                             columns=list(m))
            key = NEED[kind][0]
            d = d[d[key].notna() & (d[key].astype(str).str.strip() != "")].reset_index(drop=True)
            return d
    return None


def read_shape(shp, dbf, name):
    r = shapefile.Reader(shp=io.BytesIO(shp), dbf=io.BytesIO(dbf) if dbf else None)
    fields = [f[0] for f in r.fields if f[0] != "DeletionFlag"] if dbf else []
    out = []
    for k, s in enumerate(r.shapes()):
        rec = dict(zip(fields, r.record(k))) if dbf else {}
        parts = list(s.parts) + [len(s.points)]
        rings = [Polygon([p[:2] for p in s.points[a:b]]) for a, b in zip(parts, parts[1:]) if b - a >= 4]
        for g in rings:
            g = g if g.is_valid else g.buffer(0)
            for q in (g.geoms if isinstance(g, MultiPolygon) else [g]):
                if not q.is_empty:
                    out.append((q, rec))
    if not out:
        raise InputError(f"{name}: no closed shapes found.")
    return out


@st.cache_data(show_spinner=False, max_entries=20)
def read_files(files: tuple) -> dict:
    """files: ((name, bytes), ...). Finds out what each file is from its sheets and columns."""
    d, msgs = {}, []
    loose = {}
    files = list(files)
    for name, raw in list(files):  # a zip may hold the Excel files and the map zip as well
        if name.lower().endswith(".zip") and zipfile.is_zipfile(io.BytesIO(raw)):
            with zipfile.ZipFile(io.BytesIO(raw)) as z:
                files += [(Path(n).name, z.read(n)) for n in z.namelist()
                          if n.lower().endswith((".xlsx", ".xlsm", ".csv", ".zip")) and not Path(n).name.startswith((".", "~", "_"))]
    for name, raw in files:
        low = name.lower()
        try:
            if low.endswith((".xlsx", ".xlsm")):
                wb = load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
                found = False
                for ws in wb.worksheets:
                    kind = _sheet_kind(ws.title)
                    if not kind:
                        continue
                    t = read_table([list(r) for r in ws.iter_rows(values_only=True)], kind)
                    if t is None:
                        msgs.append(("error", f"{name}, sheet \"{ws.title}\": these columns are needed: {', '.join(NEED[kind])}."))
                    else:
                        d[kind], found = t, True
                if not found:
                    msgs.append(("error", f"{name}: no sheet named Injectors, Activities, CPS or Action plan was found."))
            elif low.endswith(".csv"):
                t0 = pd.read_csv(io.BytesIO(raw), header=None, dtype=object, sep=None, engine="python")
                rows = t0.where(t0.notna(), None).values.tolist()
                for kind in ("act", "inj", "plan", "cps"):
                    t = read_table(rows, kind)
                    if t is not None:
                        d[kind] = t
                        break
                else:
                    msgs.append(("error", f"{name}: the columns do not match any of the input tables."))
            elif low.endswith(".zip"):
                with zipfile.ZipFile(io.BytesIO(raw)) as z:
                    for n in z.namelist():
                        if n.lower().endswith((".shp", ".dbf")) and not Path(n).name.startswith("."):
                            loose[Path(n).name.lower()] = (Path(n).stem, z.read(n))
            elif low.endswith((".shp", ".dbf")):
                loose[low] = (Path(name).stem, raw)
            elif low.endswith((".shx", ".prj", ".cpg", ".sbn", ".sbx")):
                pass
            else:
                msgs.append(("error", f"{name}: this file type is not used."))
        except InputError as e:
            msgs.append(("error", str(e)))
        except Exception as e:  # a broken file must not stop the others
            msgs.append(("error", f"{name}: the file could not be read ({type(e).__name__})."))
    pats = {}
    for k, (stem, raw) in loose.items():
        if not k.endswith(".shp"):
            continue
        try:
            if shapefile is None:
                raise InputError("The package pyshp is missing. Install the packages in requirements.txt.")
            geo = read_shape(raw, loose.get(k[:-4] + ".dbf", ("", None))[1], stem)
            if "panel" in stem.lower():
                keys = [q for q in geo[0][1] if norm(q) in ("panel", "name", "panels")]
                if not keys:
                    raise InputError(f"{stem}.shp: a column named Panel is needed, with the panel letter.")
                d["panels"] = [(str(r[keys[0]]).strip(), g) for g, r in geo]
            else:
                key = next((q for q in geo[0][1] if norm(q) == "reservoir"), None)
                guess = next((v for a, v in (("mishrif", "Mishrif"), ("upper", "Upper Shale"), ("us_", "Upper Shale"),
                                             ("main", "Main Pay")) if a in stem.lower()), None)
                for g, r in geo:
                    res = canon(r[key], RES) if key else guess
                    if not res:
                        raise InputError(f"{stem}.shp: a column named Reservoir is needed.")
                    pats.setdefault(res, []).append(g)
        except InputError as e:
            msgs.append(("error", str(e)))
        except Exception as e:
            msgs.append(("error", f"{stem}.shp: the shapes could not be read ({type(e).__name__})."))
    if pats:
        d["patterns"] = pats
    d["msgs"] = msgs
    return d


def clean(kind, t: pd.DataFrame, msgs: list) -> pd.DataFrame:
    """Same types and names in every table, and a clear message for each row that cannot be used."""
    t = t.copy()
    for c in COLS[kind]:
        if c not in t:
            t[c] = None
    txt = {"inj": ["Well", "Reservoir", "Panel", "CPS", "Status"], "cps": ["Name"],
           "act": ["Well", "Reservoir", "Activity", "Role", "Source"], "plan": ["Team", "Action", "Detail", "From", "Wells", "Label"]}[kind]
    for c in txt:
        t[c] = [("" if v is None or v is pd.NaT or (isinstance(v, float) and np.isnan(v)) or str(v) in ("nan", "None", "<NA>") else str(v).strip()) for v in t[c]]
    for c in {"inj": ["Target", "Rate", "X", "Y"], "cps": ["X", "Y"], "act": ["X", "Y"], "plan": []}[kind]:
        t[c] = pd.to_numeric(t[c], errors="coerce")
    for c in {"act": ["Date"], "plan": ["Date1", "Date2"]}.get(kind, []):
        t[c] = pd.to_datetime(t[c], errors="coerce").dt.normalize()
    key = NEED[kind][0]
    t = t[t[key] != ""]
    if kind in ("inj", "act"):
        t["Reservoir"] = [canon(v, RES) for v in t.Reservoir]
    if kind == "inj":
        t["Status"] = t.Status.str.title()
        bad = t[["Target", "Rate", "X", "Y"]].isna().any(axis=1) | (t.Reservoir == "")
        if bad.any():
            msgs.append(("warn", f"Injectors: {bad.sum()} row(s) left out, a number or the reservoir is missing: {', '.join(t.Well[bad].head(8))}."))
        t = t[~bad]
        dup = t.duplicated(["Well", "Reservoir"], keep="last")
        if dup.any():
            msgs.append(("warn", f"Injectors: listed twice, the last row is used: {', '.join(t.Well[dup].head(8))}."))
        t = t[~dup]
    if kind == "act":
        t["Activity"] = [canon(v, ACT) for v in t.Activity]
        t["Role"] = t.Role.str.title()
        bad = t[["X", "Y"]].isna().any(axis=1) | (t.Activity == "")
        if bad.any():
            msgs.append(("warn", f"Activities: {bad.sum()} row(s) left out, X, Y or the activity is missing: {', '.join(t.Well[bad].head(8))}."))
        t = t[~bad]
        who = t[(t.Activity == "NWD") & ~t.Role.isin(["Producer", "Injector"])]
        if len(who):
            msgs.append(("info", f"Activities: {who.Well.nunique()} new well(s) have no well type and count as producers: {', '.join(who.Well.unique()[:8])}."))
    if kind == "cps":
        t = t[t[["X", "Y"]].notna().all(axis=1)]
    return t.reset_index(drop=True)


def to_xlsx(tables: list[tuple[str, pd.DataFrame]]) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)
    for name, t in tables:
        ws = wb.create_sheet(name[:31])
        ws.append(list(t.columns))
        for r in t.itertuples(index=False):
            ws.append([None if (not isinstance(v, str) and pd.isna(v)) else v.to_pydatetime() if isinstance(v, pd.Timestamp)
                       else v.item() if hasattr(v, "item") else v for v in r])
        for i, c in enumerate(t.columns, 1):
            q = ws.cell(1, i)
            q.font, q.fill = Font(name="Arial", size=10, bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY)
            q.alignment = Alignment(wrap_text=True, vertical="center")
            longest = max([len(str(c)) * .8] + [len(str(v)) for v in t[c].head(300)]) if len(t) else len(str(c))
            ws.column_dimensions[get_column_letter(i)].width = min(60, max(10, longest + 3))
            is_date, is_num = pd.api.types.is_datetime64_any_dtype(t[c]), pd.api.types.is_float_dtype(t[c])
            for k in range(2, ws.max_row + 1):
                cell = ws.cell(k, i)
                cell.font = Font(name="Arial", size=10)
                if is_date:
                    cell.number_format = "dd mmm yyyy"
                elif is_num:
                    cell.number_format = "0.00" if c in ("X", "Y") else "#,##0.0"
        ws.freeze_panes = "B2"
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def external(kind, t):
    """Internal column names back to the names used in the input files."""
    return t[list(COLS[kind])].set_axis(OUT_COLS[kind], axis=1)


# =====================================================================================
# 4. CALCULATION
# =====================================================================================
class Model:
    """Excess, deficit and the activity beside each injector."""

    def __init__(self, inj, cps, act, plan, panels, patterns, tol=100.0, dist=1000.0, field="Rumaila", year=None):
        self.field, self.tol, self.dist, self.cps, self.plan = field, tol, dist, cps, plan
        self.panels = sorted(((n, g) for n, g in panels), key=lambda q: -q[1].centroid.y)
        self.prank = {n: i for i, (n, _) in enumerate(self.panels)}
        self.pt = {r: g for r, g in (patterns or {}).items()}
        # injectors
        w = inj.copy()
        d = w.Rate - w.Target
        w["Excess"], w["Deficit"] = d.clip(lower=0), (-d).clip(lower=0)
        w["Online"] = w.Status.eq("Online")
        w["P"] = [p if p in self.prank else self.panel_of(x, y) for p, x, y in zip(w.Panel, w.X, w.Y)]
        # activities: one site for each well, activity type and reservoir, with the first date
        a = act.copy()
        a["Injector"] = a.Activity.eq("NWD") & a.Role.eq("Injector")
        if len(a):
            s = a.groupby(["Reservoir", "Activity", "Well"], sort=False).agg(
                X=("X", "first"), Y=("Y", "first"), Injector=("Injector", "first"), First=("Date", "min"), Rows=("Date", "size")).reset_index()
        else:
            s = pd.DataFrame(columns=["Reservoir", "Activity", "Well", "X", "Y", "Injector", "First", "Rows"])
        s["First"] = pd.to_datetime(s["First"])
        s["Kind"] = np.where(s.Activity == "NWD", np.where(s.Injector.astype(bool), "injector", "producer"), s.Activity)
        s["P"] = [self.panel_of(x, y) for x, y in zip(s.X, s.Y)]
        w["pat"], s["pat"] = self.pattern_sets(w), self.pattern_sets(s)
        self.w, self.s = w, s
        yrs = s.First.dropna().dt.year
        self.year = int(year) if year else int(yrs.mode().iloc[0]) if len(yrs) else dt.date.today().year
        # link injectors and sites
        self.sites_of, self.inj_of = {i: [] for i in w.index}, {i: [] for i in s.index}
        for res in w.Reservoir.unique():
            wi, si = w[w.Reservoir == res], s[s.Reservoir == res]
            for i, wx, wy, wp in zip(wi.index, wi.X, wi.Y, wi.pat):
                for j, sx, sy, sp in zip(si.index, si.X, si.Y, si.pat):
                    ok = bool(wp & sp) if res in self.pt and wp else np.hypot(wx - sx, wy - sy) <= dist
                    if ok:
                        self.sites_of[i].append(j)
                        self.inj_of[j].append(i)
        w["Near"] = [len(self.sites_of[i]) > 0 for i in w.index]
        s["ByDeficit"] = [any(w.Deficit[i] > 0 for i in self.inj_of[j]) for j in s.index]
        s["ByExcess"] = [any(w.Excess[i] > 0 for i in self.inj_of[j]) for j in s.index]
        # reservoirs, biggest first
        self.reservoirs = list(w.Reservoir.value_counts().index)
        self.zoomed = [r for r in self.reservoirs if len(self.pt.get(r, [])) > 40]
        self.others = [r for r in self.reservoirs if r not in self.zoomed]
        self.others.sort(key=lambda r: r not in self.pt)
        self.areas = self.make_areas()

    # -- helpers
    def panel_of(self, x, y):
        q = Point(x, y)
        return next((n for n, g in self.panels if g.covers(q)), "")

    def pattern_sets(self, d):
        out, trees = [], {r: shapely.STRtree(g) for r, g in self.pt.items()}
        for r, x, y in zip(d.Reservoir, d.X, d.Y):
            out.append(frozenset(int(i) for i in trees[r].query(Point(x, y).buffer(self.tol), predicate="intersects"))
                       if r in trees else frozenset())
        return pd.Series(out, index=d.index, dtype=object)

    def pick(self, k, res=None, near=None):
        m = self.w[k] > 0
        if res is not None:
            m &= self.w.Reservoir.isin([res] if isinstance(res, str) else res)
        if near is not None:
            m &= self.w.Near == near
        return self.w[m]

    def total(self, k, res=None, near=None):
        return self.pick(k, res, near)[k].sum() / 1e3

    def sites_beside(self, idx):
        ids = sorted({j for i in idx for j in self.sites_of[i]})
        d = self.s.loc[ids].drop_duplicates(["Well", "Activity"])
        o = {"producer": 0, "injector": 1}
        return d.assign(_o=[o.get(t, 2) for t in d.Kind]).sort_values(["_o", "First"], na_position="last", kind="stable")

    def pattern_value(self, k, res, n, strict=False):
        w = self.w[(self.w.Reservoir == res) & (self.w[k] > 0)]
        if strict:
            return sum(v for i, v in zip(w.index, w[k]) if self.home(i) == n) / 1e3
        return sum(v for p, v in zip(w.pat, w[k]) if n in p) / 1e3

    def home(self, i):
        """The one pattern an injector is in (the closest one if it sits on an edge)."""
        r = self.w.loc[i]
        q = Point(r.X, r.Y)
        c = [n for n, g in enumerate(self.pt[r.Reservoir]) if g.covers(q)]
        return c[0] if c else min(r.pat, key=lambda n: self.pt[r.Reservoir][n].centroid.distance(q), default=None)

    def make_areas(self):
        near = self.w[self.w.Near & ((self.w.Excess > 0) | (self.w.Deficit > 0))]
        out = []
        for res in self.reservoirs:
            q = near[near.Reservoir == res]
            if q.empty:
                continue
            if res not in self.zoomed:
                groups = [list(q.index)]
            else:  # wells in one panel, or beside the same new well, are one area
                parent = {i: i for i in q.index}

                def root(i):
                    while parent[i] != i:
                        i = parent[i]
                    return i
                first = {}
                for i in q.index:
                    for key in [("p", q.P[i])] + [("s", j) for j in self.sites_of[i]]:
                        if key in first:
                            parent[root(i)] = root(first[key])
                        else:
                            first[key] = i
                g = {}
                for i in q.index:
                    g.setdefault(root(i), []).append(i)
                groups = list(g.values())
            for g in groups:
                out.append(dict(res=res, idx=g, rank=(min(self.prank.get(p, 99) for p in self.w.P[g]), self.reservoirs.index(res))))
        out.sort(key=lambda a: a["rank"])
        for n, a in enumerate(out, 1):
            a["n"] = n
        return out

    def area_wells(self, a, k):
        w = self.w.loc[a["idx"]]
        return w[w[k] > 0]

    def panel_label(self, ps):
        ps = sorted({p for p in ps if p}, key=lambda p: self.prank.get(p, 99))
        if not ps:
            return "No panel"
        if len(ps) == 1:
            return f"Panel {ps[0]}"
        r = [self.prank.get(p, 99) for p in ps]
        if len(ps) > 2 and r[-1] - r[0] == len(ps) - 1:
            return f"Panels {ps[0]} to {ps[-1]}"
        return "Panels " + ", ".join(ps[:-1]) + " and " + ps[-1]


def short(n: str) -> str:
    """Leaves out the prefix (NP_, SP_, ...) and the reservoir ending (_MI, _US, _MP) of a well name."""
    return re.sub(r"_(MI|US|MP)$", "", re.sub(r"^[NS][PI]_", "", str(n)))


def words(xs):
    xs = list(xs)
    return xs[0] if len(xs) == 1 else ", ".join(xs[:-1]) + " and " + xs[-1] if xs else ""


def plural(n, one, many=None):
    return f"{n} {one if n == 1 else many or one + 's'}"


# =====================================================================================
# 5. PLACING LABELS
# =====================================================================================
def spread(ys, gap, lo=None, hi=None):
    """Move values apart to at least `gap`, as little as possible. Input must be sorted."""
    if not len(ys):
        return []
    blocks = []
    for i, y in enumerate(ys):
        blocks.append([y - i * gap, 1])
        while len(blocks) > 1 and blocks[-2][0] > blocks[-1][0]:
            b, a = blocks.pop(), blocks.pop()
            blocks.append([(a[0] * a[1] + b[0] * b[1]) / (a[1] + b[1]), a[1] + b[1]])
    out, i = [], 0
    for v, n in blocks:
        for _ in range(n):
            out.append(v + i * gap)
            i += 1
    if hi is not None and out[-1] > hi:
        for i in range(len(out) - 1, -1, -1):
            out[i] = min(out[i], hi - (len(out) - 1 - i) * gap)
    if lo is not None and out[0] < lo:
        for i in range(len(out)):
            out[i] = max(out[i], lo + i * gap)
    return out


def place(labels, blocks, frame):
    """labels: dict(w, h, opts=[(x, y, al, cost)...]). Chooses one option for each, with the least overlap."""
    def hit(a, b):
        return max(0, min(a[2], b[2]) - max(a[0], b[0])) * max(0, min(a[3], b[3]) - max(a[1], b[1]))

    def rect(l, o):
        return o[0], o[1], o[0] + l["w"], o[1] + l["h"]

    base = []
    for l in labels:
        c = []
        for o in l["opts"]:
            r = rect(l, o)
            out = max(0, frame[0] - r[0]) + max(0, frame[1] - r[1]) + max(0, r[2] - frame[2]) + max(0, r[3] - frame[3])
            c.append(o[3] + 6 * out + sum(1.2 * hit(r, b) for b in blocks))
        base.append(c)
    pick = [int(np.argmin(c)) for c in base]
    for _ in range(8):
        moved = False
        for i, l in enumerate(labels):
            others = [rect(m, m["opts"][pick[j]]) for j, m in enumerate(labels) if j != i]
            cost = [c + 1.6 * sum(hit(rect(l, o), r) for r in others) for c, o in zip(base[i], l["opts"])]
            b = int(np.argmin(cost))
            if cost[b] < cost[pick[i]] - 1e-6:
                pick[i], moved = b, True
        if not moved:
            break
    return [l["opts"][k] for l, k in zip(labels, pick)]


def nice_top(v, parts):
    """A round upper limit for a colour scale, and its step."""
    if v <= 0:
        return 1.0, 1.0
    raw = v / parts
    p = 10 ** np.floor(np.log10(raw))
    step = min((1, 2, 5, 10), key=lambda m: abs(m - raw / p)) * p
    return float(np.ceil(v / step - 1e-9) * step), float(step)


# =====================================================================================
# 6. SLIDES
# =====================================================================================
def _cover_break(t, size=27, w=430):
    """Break the cover title into lines, one paragraph for each line."""
    lines, cur = [], ""
    for word in t.split():
        if cur and width(cur + " " + word, size, True, HEAD) - .3 * len(cur) > w:
            lines.append(cur)
            cur = word
        else:
            cur = (cur + " " + word).strip()
    return [[(x, {})] for x in lines + [cur]]


class Deck:
    def __init__(self, m: Model, cover_date: str):
        self.m, self.cover_date = m, cover_date
        self.cap = {}
        for k in SIDE:
            v = [m.pattern_value(k, r, n, strict=r not in m.zoomed) for r in m.pt for n in range(len(m.pt[r])) if r in m.reservoirs]
            self.cap[k] = nice_top(max(v, default=0), 10)[0]
        self.slides: list[Slide] = []
        self.thing = "new well"  # or "activity", if a pattern reservoir has other jobs too

    # ---- shared parts
    def foot(self, s: Slide):
        s.text(32, 500, 420, 17, f"{self.m.field.upper()}  |  WATER INJECTION  |  {self.m.year} ACTIVITIES", 12.5, "5B6C7A")
        s.text(503.5, 500, 424.5, 17, [("Water injection rates in mbd  |  ", {}), ("#PAGE", {})], 12.5, "5B6C7A", al="r")

    def legend(self, s, items, gap=20):
        s.round(32, 446, 896, 31, "E0EDE5", r=6, name="Legend")
        need = sum(i[1] + 6 + self._lw(i[2]) for i in items)
        gap = min(gap, max(6, (866 - need) / max(1, len(items) - 1)))
        x = 47
        for draw, iw, tx in items:
            draw(x, 461.5)
            s.text(x + iw + 6, 454.2, self._lw(tx) + 2, 16, tx, 11.5)
            x += iw + 6 + self._lw(tx) + gap

    @staticmethod
    def _lw(tx):
        return width(tx, 11.5) if isinstance(tx, str) else sum(width(a, 11.5, o.get("bold")) for a, o in tx)

    def lg(self, s, key, k=None):
        cap = self.cap.get(k, 0)
        d = {
            "ramp": lambda: (lambda x, y: s.rect(x, y - 6, 60, 12, SIDE[k]["ramp"], name="Colour scale"), 60,
                             f"{'Pattern deficit' if k == 'Deficit' else 'Excess'}, 0 to {cap:g} mbd"),
            "none": lambda: (lambda x, y: s.rect(x, y - 6, 14, 12, EMPTY, PAT_LINE), 14, f"No {SIDE[k]['noun']}"),
            "short": lambda: (lambda x, y: s.dot(x + 5, y, 5, RED), 10, "Short injector"),
            "short_far": lambda: (lambda x, y: s.dot(x + 5, y, 4.2, "FFFFFF", RED, 1.2), 10, f"Short, no {self.thing} beside"),
            "on": lambda: (lambda x, y: s.dot(x + 5, y, 5, BLUE), 10, "Online injector"),
            "off": lambda: (lambda x, y: s.dot(x + 5, y, 4.5, "FFFFFF", BLUE, 1.5), 10, "Offline"),
            "grey": lambda: (lambda x, y: None, -6, [("Grey", {"bold": True, "color": GREY}), (f" = no {self.thing} beside", {})]),
            "size_d": lambda: (lambda x, y: s.dot(x + 5, y, 5, RED), 10, "Short injector, bigger dot = bigger deficit"),
            "size_e": lambda: (lambda x, y: s.dot(x + 5, y, 5, BLUE), 10, "Online injector, bigger dot = more excess"),
            "cps": lambda: (lambda x, y: s.rect(x, y - 4.5, 9, 9, NAVY), 9, "CPS"),
            "prod": lambda: (lambda x, y: s.star(x + 7, y, 7, False), 14, "New producer"),
            "inj": lambda: (lambda x, y: s.star(x + 7, y, 7, True), 14, "New injector"),
        }
        return d[key]()

    def lg_kind(self, s, kind, pill=False):
        name = {"producer": "New producer", "injector": "New injector", "NWD": "New well"}.get(kind, kind)
        if pill:
            f, t = style_of(kind)[:2]
            return (lambda x, y: s.round(x, y - 6, 18, 12, f, t, .75, r=3.6), 18, name)
        return (lambda x, y: s.mark(kind, x + 5.5, y, 5, lw=.5), 11, name)

    def chips(self, s, sites, x, y, w, per, h=21, gap=5, size=10.5, rows=9, date=True):
        """Pills with well name and start month. Returns the y below the last row."""
        n = len(sites)
        if not n:
            return y
        rowh = h + 5
        cw = (w - gap * (per - 1)) / per
        show = min(n, per * rows)
        if n > show:
            show -= 1
        cells = []
        for q in sites.head(show).itertuples():
            f, t = style_of(q.Kind)[:2]
            m = "" if not date else ", no date" if pd.isna(q.First) else f" {q.First:%b}"
            cells.append((short(q.Well), m, f, t, f"{q.Well}, {q.Reservoir}, {q.Activity}" + ("" if pd.isna(q.First) else f", {q.First:%d %b %Y}")))
        if n > show:
            cells.append((f"+{n - show} more", "", "E8ECEF", "3D4C59", ""))
        for i, (nm, mo, f, t, tip) in enumerate(cells):
            X, Y = x + (i % per) * (cw + gap), y + (i // per) * rowh
            z = size
            while width(nm, z, True) + width(mo, z) > cw - 5 and z > 7:
                z -= .25
            s.round(X, Y, cw, h, f, r=h * .3, name=nm + mo, tip=tip)
            s.text(X, Y, cw, h, [(nm, {"bold": True}), (mo, {})], z, t, al="ctr", anchor="ctr")
        return y + ((len(cells) - 1) // per + 1) * rowh - 5

    def outline(self, s, title, x, y, w, h, fill="F3F5F4", letters=True, cps=2.75, size=10.5, side="in", avoid=()):
        """Field map with panels. Returns the drawing layer and the two coordinate functions."""
        b = shapely.total_bounds([g for _, g in self.m.panels])
        sc = min(w / (b[2] - b[0]), h / (b[3] - b[1]))
        lx, ly = (lambda v: x + (v - b[0]) * sc), (lambda v: y + (b[3] - v) * sc)
        g = s.group("Map: " + title, f"{self.m.field} outline with its panels. {title}.")
        for n, p in self.m.panels:
            g.poly([(lx(a), ly(c)) for a, c in list(p.exterior.coords)[:-1]], fill, PANEL_LINE, .75, f"Panel {n}")
        for n, p in self.m.panels:
            if len(n) > 2 or not letters:
                continue
            my = (p.bounds[1] + p.bounds[3]) / 2
            cut = p.intersection(shapely.LineString([(b[0] - 1e4, my), (b[2] + 1e4, my)])).bounds
            if side == "in" or any(abs(ly(my) - ly(a)) < 11 for a in avoid):
                g.text(lx(cut[0]) + 3, ly(my) - 6.5, 14, 13, n, size, "5C7186", True)
            else:
                g.text(lx(cut[2]) + 3, ly(my) - 6.5, 14, 13, n, size, "5C7186", True)
        self.draw_cps(g, lx, ly, cps)
        return g, lx, ly, sc

    def draw_cps(self, g, lx, ly, r):
        for q in self.m.cps.itertuples():
            g.rect(lx(q.X) - r, ly(q.Y) - r, 2 * r, 2 * r, NAVY, "FFFFFF", .5, name=q.Name, tip=q.Name)

    def inj_tip(self, q):
        v = (f"excess {f1(q.Excess / 1e3)} mbd" if q.Excess > 0 else f"deficit {f1(q.Deficit / 1e3)} mbd" if q.Deficit > 0 else "on target")
        return f"{q.Well}, {q.Reservoir}, {q.Status.lower()}: {v} (target {f1(q.Target / 1e3)}, can take {f1(q.Rate / 1e3)})"

    def site_tip(self, q):
        kind = {"producer": "new producer", "injector": "new injector"}.get(q.Kind, q.Activity)
        return f"{q.Well}, {q.Reservoir}, {kind}, " + ("no date" if pd.isna(q.First) else f"{q.First:%d %b %Y}")

    # ---- 1 cover
    def cover(self):
        m = self.m
        kinds = [t for t in ["RWO", "Rigless", "NWD", "Drilling", "RESP", "NESP"] if (m.s.Activity == t).any()]
        kinds += [t for t in m.s.Activity.unique() if t not in kinds]
        title = f"Will {m.year} activity be where water injection is in excess or short?"
        s = Slide("Cover", None, title, notes=(
            f"Two questions: where we have water injection capacity to spare, is there activity in {m.year}? And where we are short, is there activity? "
            "The colour shows total excess and deficit by panel in mbd, thousand barrels of water per day. Each map has its own colour scale. "
            "Hatched panels have no injectors in the capacity table."))
        s.text(32, 48, 420, 15.8, f"{m.field.upper()} · WATER INJECTION · {m.year}", 12.5, GREEN, True, HEAD, lh=1.1, spc=1.5)
        s.text(32, 103, 432, 140, _cover_break(title), 27, NAVY, True, HEAD, lh=1.6, spc=-.3, ph="title")
        s.text(32, 245, 408, 70, f"Water injection capacity excess and deficit against the {m.year} {words(kinds)} plan, for {words(sorted(m.reservoirs))}",
               11.5, SLATE, lh=2.0, wrap=True)
        s.text(32, 500, 300, 17, self.cover_date, 12.5, "5B6C7A")
        s.round(468, 24, 460, 482, "FFFFFF", r=9, name="Card", shadow=True)
        b = shapely.total_bounds([g for _, g in m.panels])
        sc = min(152 / (b[2] - b[0]), 362 / (b[3] - b[1]))
        for k, x0 in (("Excess", 510), ("Deficit", 733)):
            sd = SIDE[k]
            v = {n: m.w[k][m.w.P == n].sum() / 1e3 for n, _ in m.panels}
            has = {n: bool((m.w.P == n).any()) for n, _ in m.panels}
            top, step = nice_top(max(v.values(), default=0), 5)
            s.text(x0, 40, 200, 18, f"{k}, {f1(m.total(k))} mbd", 12.5, sd["col"], True, HEAD, lh=1.25)
            lx, ly = (lambda q, x0=x0: x0 + (q - b[0]) * sc), (lambda q: 66 + (b[3] - q) * sc)
            g = s.group(f"Map: {k} by panel", f"Water injection {k.lower()} by panel in mbd: " + ", ".join(f"{n} {f1(q)}" for n, q in v.items() if has[n]))
            col = {}
            for n, p in m.panels:
                col[n] = mix(sd["full"], v[n] / top) if has[n] else "hatch"
                g.poly([(lx(a), ly(c)) for a, c in list(p.exterior.coords)[:-1]], col[n], "FFFFFF" if has[n] else "C3CCD2", 1.5 if has[n] else .5, f"Panel {n}",
                       f"Panel {n}: {f1(v[n])} mbd {k.lower()}" if has[n] else f"Panel {n}: no injectors listed")
            for n, p in m.panels:
                if not has[n]:
                    continue
                my = (p.bounds[1] + p.bounds[3]) / 2
                cut = p.intersection(shapely.LineString([(b[0] - 1e4, my), (b[2] + 1e4, my)])).bounds
                g.text(x0 - 17, ly(my) - 7.5, 14, 15, n, 11.5, "5C7186", True)
                g.text(lx(cut[2]) + 6, ly(my) - 7.5, 44, 15, f1(v[n]), 11.5, sd["col"], True)
            for q in m.cps.itertuples():
                n = m.panel_of(q.X, q.Y)
                dark = n in col and col[n] != "hatch" and is_dark(col[n])
                g.rect(lx(q.X) - 3.6, ly(q.Y) - 3.6, 7.2, 7.2, NAVY, "FFFFFF", 1.2, name=q.Name, tip=q.Name)
                g.text(lx(q.X) + 6, ly(q.Y) - 6.5, 16, 13, re.sub(r"\D", "", q.Name) or q.Name, 10.5, "FFFFFF" if dark else NAVY, True)
            s.rect(x0, 436, 165, 12, sd["full"], name="Colour scale")
            for i in range(int(round(top / step)) + 1):
                s.text(x0 + 165 * i * step / top - 17, 451.5, 34, 13, f"{i * step:g}", 10, SLATE, al="ctr")
        s.rect(493, 486, 15, 11, "hatch", "AEB8BF", .75)
        s.text(515, 484, 110, 15, "No injectors listed", 10.5)
        s.rect(625, 486.3, 10.5, 10.5, NAVY)
        s.text(644, 484, 270, 15, "CPS, with its number. Rates by panel in mbd", 10.5)
        return s

    # ---- 2 and 5 overview
    def overview(self, k):
        m, sd = self.m, SIDE[k]
        areas = [(a, m.area_wells(a, k)) for a in m.areas]
        areas = [(a, w) for a, w in areas if len(w)]
        near = m.pick(k, near=True)
        beside = m.sites_beside(near.index)
        prods = beside[beside.Kind == "producer"].Well.nunique()
        tot, all_ = near[k].sum() / 1e3, m.total(k)
        on = near[k][near.Online].sum() / 1e3
        if k == "Deficit":
            title = (f"{plural(prods, 'new producer')} {'is' if prods == 1 else 'are'} planned where water is already short" if prods
                     else "No new producer is planned where water is short")
            note = "Deficit = injection target minus what the well can take"
        else:
            title = (f"{plural(prods, 'new producer')} {'has' if prods == 1 else 'have'} excess injection capacity beside {'it' if prods == 1 else 'them'}" if prods
                     else "No new producer has excess injection capacity beside it")
            note = "Excess = what the well can take minus injection target"
        notes = (f"Dots are the {len(near)} injectors with a {sd['noun']} and a {m.year} activity beside them, {f1(tot)} mbd in total. "
                 f"Beside means in the same pattern (within {m.tol:g} m of its edge), or within {m.dist / 1000:g} km where there are no patterns. "
                 f"The whole field has {f1(all_)} mbd of {sd['noun']}; the rest has no {m.year} activity beside it and is not shown here. "
                 + ("Hollow dots are offline wells. Pump station and line limits are not checked, so some excess may not be usable. " if k == "Excess" else
                    "New producers take more fluid from the reservoir, so more water is needed there. ")
                 + "The month is the start month in the activity file. Area numbers are rounded, so their sum can differ a little from the total.")
        s = Slide(f"{k} overview", f"{k.upper()} ONLY · SIMPLE VIEW", title, note, notes)
        s.card(32, 78, 226, 357)
        s.text(48, 91, 200, 18, f"{k} near {m.year} activity", 14, NAVY, True, HEAD)
        g, lx, ly, _ = self.outline(s, f"{k} near {m.year} activity", 48.4, 118, 136, 310)
        for q in near.sort_values(k, ascending=False).itertuples():
            v = getattr(q, k) / 1e3
            r = max(2.2, (1.65 if k == "Deficit" else 1.15) * v ** .5)
            solid = q.Online or k == "Deficit"
            g.dot(lx(q.X), ly(q.Y), r, sd["col"] if solid else "FFFFFF", "FFFFFF" if solid else sd["col"], .6 if solid else 1.5,
                  name=q.Well, tip=self.inj_tip(q))
        pts = []
        for a, w in areas:
            q = w.sort_values("Y", ascending=False)
            cl = [[q.index[0]]]
            for i, j in zip(q.index, q.index[1:]):
                if a["res"] not in m.zoomed and q.Y[i] - q.Y[j] > 4500:
                    cl.append([])
                cl[-1].append(j)
            pts += [(ly(w.Y[c].mean()), lx(w.X[c].max()) + 6, a["n"]) for c in cl]
        pts.sort()
        for (y0, x0, n), y1 in zip(pts, spread([p[0] for p in pts], 18, 126, 426)):
            g.line(x0, y0, 190, y1, PANEL_LINE, .75)
            g.badge(199, y1, n)
        # list
        s.card(270, 78, 658, 357)
        for x, t in ((314, "Area"), (436, f"{k} nearby"), (540, f"{m.year} activity, with start month")):
            s.text(x, 90, 250, 14, t, 11.5, SLATE, True)
        rows, extra = areas, 0
        if len(areas) > 7:
            rows = sorted(sorted(areas, key=lambda q: -q[1][k].sum())[:7], key=lambda q: q[0]["n"])
            extra = len(areas) - 7
        info = []
        for a, w in rows:
            b = m.sites_beside(w.index)
            info.append((a, w, b, 2 if len(b) > 10 else (len(b) + 4) // 5))
        raw = [66 if len(i[2]) <= 10 and i[3] > 1 else 64 if len(i[2]) > 10 else 53 for i in info]
        f = min(1.25, 290 / max(1, sum(raw)))
        y = 111.0
        for (a, w, b, _), h0 in zip(info, raw):
            h = h0 * f
            ym = y + h / 2
            s.line(286, y, 912, y)
            s.badge(297, ym, a["n"], 22)
            s.text(314, ym - 16.5, 118, 18, a["res"], 14, NAVY, True, HEAD, lh=1.15)
            s.text(314, ym + 1.5, 118, 15, fit(m.panel_label(w.P), 11.5, 116), 11.5, SLATE)
            s.big(436, ym - 14.9, f1(w[k].sum() / 1e3), sd["col"], 24, 100)
            if len(b) > 10:
                c = b.Kind.value_counts()
                X = 540
                for t in sorted(c.index, key=lambda t: (["producer", "injector"] + TYPE_ORDER).index(t) if t in ["producer", "injector"] + TYPE_ORDER else 99):
                    nm = {"producer": "New producer", "injector": "New injector"}.get(t, t)
                    cw = max(70, width(nm, 10.5, True) + width(f" {c[t]}", 10.5) + 14)
                    if X + cw > 914:
                        break
                    s.round(X, ym - 19.5, cw, 21, style_of(t)[0], r=6.3, name=nm)
                    s.text(X, ym - 19.5, cw, 21, [(nm, {"bold": True}), (f" {c[t]}", {})], 10.5, style_of(t)[1], al="ctr", anchor="ctr")
                    X += cw + 5
                s.text(540, ym + 6, 370, 15, f"Number of wells and jobs. Names are on the {a['res']} slide.", 11, SLATE)
            else:
                ln = max(1, (len(b) + 4) // 5)
                nd = b.First.isna().any()
                per = 5 if len(b) > 5 else 4 if nd and len(b) > 3 else max(3, len(b)) if nd else 5
                ln = max(1, -(-len(b) // per))
                self.chips(s, b, 540, ym - (ln * 26 - 5) / 2, 372 if per == 5 else per * 97 - 5 if per < 4 else 372, per)
            y += h
        s.line(286, y, 912, y)
        ty = max(y + 5, 406)
        tail = f"The list shows the 7 largest areas, {plural(extra, 'smaller area')} not shown."
        if not areas:
            s.text(286, 230, 626, 20, f"No {m.year} activity sits beside {'a deficit' if k == 'Deficit' else 'an excess'}.", 14, NAVY, True, al="ctr")
        elif k == "Deficit":
            s.text(286, ty, 630, 18, [(f"{f1(tot)} mbd short near these wells. ", {"bold": True, "color": RED}),
                                      (tail if extra else "New producers need more water, so it will grow unless we inject more." if prods else "It will stay unless we inject more.", {"color": NAVY})], 12, NAVY)
        else:
            s.text(286, ty, 630, 18, [(f"{f1(tot)} mbd of excess near these wells. ", {"bold": True, "color": BLUE}),
                                      (f"Only {f1(on)} mbd of it is in online wells." if on < tot - .05 else "All of it is in online wells.", {"color": NAVY}),
                                      (" " + tail if extra else "", {"color": NAVY})], 12, NAVY)
        kinds = [t for t in ["producer", "injector"] + TYPE_ORDER if (beside.Kind == t).any()] + [t for t in beside.Kind.unique() if t not in ["producer", "injector"] + TYPE_ORDER]
        self.legend(s, ([self.lg(s, "size_d", k)] if k == "Deficit" else [self.lg(s, "size_e", k), self.lg(s, "off", k)])
                    + [self.lg(s, "cps")] + [self.lg_kind(s, t, True) for t in kinds], 22)
        return s

    # ---- pattern colours
    def patterns(self, g, lx, ly, k, res, only=None, lw=.6, strict=False):
        for n, p in enumerate(self.m.pt[res]):
            if only is not None and n not in only:
                continue
            v = self.m.pattern_value(k, res, n, strict)
            g.poly([(lx(a), ly(c)) for a, c in list(p.exterior.coords)[:-1]],
                   mix(SIDE[k]["ramp"], v / self.cap[k]) if v > 0 else EMPTY, PAT_LINE, lw, "Pattern",
                   f"Pattern {k.lower()} {f1(v)} mbd" if v > 0 else f"Pattern without {k.lower()}")

    def inj_label(self, q, k, size=9.0):
        v = SIDE[k]["sign"] + f1(getattr(q, k) / 1e3)
        w_ = max(width(q.Well, size, True), width(v, size, True)) + 1
        soft = k == "Excess" and not q.Near
        runs = [[(q.Well, {"bold": True, "color": GREY if soft else NAVY})], [(v, {"bold": True, "color": GREY if soft else SIDE[k]["txt"]})]]
        return runs, w_, size * 2.3

    def zoom(self, s, k, res, win, bx, by, bw, bh, shown):
        """Patterns of one area with its injectors and new wells."""
        m, sd = self.m, SIDE[k]
        x0, y0, x1, y1 = win
        sc = min(bw / (x1 - x0), bh / (y1 - y0))
        ox = bx + (bw - (x1 - x0) * sc) / 2
        lx, ly = (lambda v: ox + (v - x0) * sc), (lambda v: by + (y1 - v) * sc)
        vb = box(*win)
        g = s.group(f"Map: {res} zoom", f"{res} patterns coloured by {k.lower()}, with injectors and new wells")
        only = {n for n, p in enumerate(m.pt[res]) if p.intersection(vb).area > .5 * p.area}
        self.patterns(g, lx, ly, k, res, only, .75)
        labels, draw, blocks = [], [], []
        for q in m.cps.itertuples():
            if vb.covers(Point(q.X, q.Y)):
                X, Y = lx(q.X), ly(q.Y)
                g.rect(X - 3.5, Y - 3.5, 7, 7, NAVY, "FFFFFF", .5, name=q.Name, tip=q.Name)
                blocks.append((X - 4, Y - 4, X + 4, Y + 4))
                w_ = width(q.Name, 9, True) + 1
                labels.append(dict(w=w_, h=11, opts=[(X + 6, Y - 5.5, "l", 0), (X - 6 - w_, Y - 5.5, "r", 1), (X - w_ / 2, Y + 5, "ctr", 2), (X - w_ / 2, Y - 16, "ctr", 2)]))
                draw.append(([(q.Name, {"bold": True, "color": NAVY})], 9, 11))
        for q in m.pick(k, res).itertuples():
            if not vb.buffer(m.tol + 50).covers(Point(q.X, q.Y)) or not (q.Near or m.home(q.Index) in only):
                continue
            X, Y = lx(q.X), ly(q.Y)
            solid = q.Near if k == "Deficit" else q.Online
            g.dot(X, Y, 3.4, sd["col"] if solid else "FFFFFF", "FFFFFF" if solid else sd["col"], .75 if solid else 1.3, name=q.Well, tip=self.inj_tip(q))
            blocks.append((X - 4, Y - 4, X + 4, Y + 4))
            runs, w_, h_ = self.inj_label(q, k)
            c = X - w_ / 2
            o = [(c, Y - 5 - h_, "ctr", 0), (c, Y + 5, "ctr", 4), (X + 6, Y - h_ / 2, "l", 8), (X - 6 - w_, Y - h_ / 2, "r", 8)]
            o += [(c + d, Y - 5 - h_, "ctr", 5 + abs(d) / 3) for d in (-8, 8, -15, 15)] + [(c + d, Y + 5, "ctr", 8 + abs(d) / 3) for d in (-8, 8, -15, 15)]
            labels.append(dict(w=w_, h=h_, opts=o))
            draw.append((runs, 9, h_))
        for q in m.s[(m.s.Reservoir == res) & (m.s.Activity != "NWD") & m.s.Well.isin(shown)].itertuples():
            if not vb.buffer(m.tol + 50).covers(Point(q.X, q.Y)):
                continue
            X, Y = lx(q.X), ly(q.Y)
            if any(abs(X - (c[0] + c[2]) / 2) < 5 and abs(Y - (c[1] + c[3]) / 2) < 5 for c in blocks):
                X += 7.5  # a job on the injector itself: draw it beside the dot
            g.mark(q.Kind, X, Y, 3.3, q.Well, self.site_tip(q), .5)
            blocks.append((X - 3.5, Y - 3.5, X + 3.5, Y + 3.5))
        new = m.s[(m.s.Reservoir == res) & (m.s.Activity == "NWD") & m.s.Well.isin(shown)]
        for q in new.itertuples():
            X, Y = lx(q.X), ly(q.Y)
            g.star(X, Y, 7.5, q.Injector, q.Well, self.site_tip(q))
            blocks.append((X - 7, Y - 7, X + 7, Y + 7))
            t = short(q.Well)
            w_ = width(t, 10, True) + 1
            labels.append(dict(w=w_, h=11.5, opts=[(X + 9.5, Y - 6, "l", 0), (X - 9.5 - w_, Y - 6, "r", .5), (X - w_ / 2, Y + 7, "ctr", 3), (X - w_ / 2, Y - 19.5, "ctr", 3),
                                                   (X + 7, Y - 14, "l", 6), (X + 7, Y + 3, "l", 6), (X - 7 - w_, Y - 14, "r", 6), (X - 7 - w_, Y + 3, "r", 6)]))
            draw.append(([(t, {"bold": True, "color": GOLD if q.Injector else MAG})], 10, 11.5))
        fr = (lx(x0) - 8, ly(y1) - 4, lx(x1) + 8, ly(y0) + 6)
        for l, o, (runs, z, h_) in zip(labels, place(labels, blocks, fr), draw):
            g.text(o[0], o[1], l["w"], h_, runs, z, NAVY, al=o[2], lh=1.15)
        return ly(y0)

    def window(self, a):
        """Bounds of all patterns touched by the activity beside this area."""
        m, res = self.m, a["res"]
        sites = sorted({j for i in a["idx"] for j in m.sites_of[i]})
        ids = set().union(*[m.s.pat[j] for j in sites]) or set().union(*m.w.pat[a["idx"]])
        one = float(np.median([g.area for g in m.pt[res]])) ** .5
        if ids:
            b = [float(v) for v in shapely.total_bounds([m.pt[res][n] for n in ids])]
        else:  # wells outside every pattern: a box around them
            q = m.w.loc[a["idx"]]
            b = [float(q.X.min() - one), float(q.Y.min() - one), float(q.X.max() + one), float(q.Y.max() + one)]
        mid = m.s.loc[sites, ["X", "Y"]].mean() if sites else m.w.loc[a["idx"], ["X", "Y"]].mean()
        for ax, c in ((0, mid.X), (1, mid.Y)):
            if b[ax + 2] - b[ax] < 1.5 * one:
                low = abs(c - b[ax]) <= abs(c - b[ax + 2])
                grow = list(b)
                grow[ax if low else ax + 2] += -.5 * one if low else .5 * one
                more = [g for g in m.pt[res] if g.intersection(box(*grow)).area > .3 * g.area]
                nb = shapely.total_bounds(more) if more else grow
                b[ax if low else ax + 2] = float(nb[ax if low else ax + 2])
        return tuple(b), len(ids)

    # ---- 3 and 6 reservoir with many patterns
    def zoomed(self, k, res):
        m, sd = self.m, SIDE[k]
        jobs = [t for t in m.s.Kind[(m.s.Reservoir == res) & np.array([bool(m.inj_of[j]) for j in m.s.index], dtype=bool)].unique() if t not in ("producer", "injector")]
        self.thing = "activity" if jobs else "new well"
        areas = []
        for a in m.areas:
            if a["res"] == res:
                w = m.area_wells(a, k)
                if len(w):
                    win, n = self.window(a)
                    areas.append((a, w, win, n))
        areas.sort(key=lambda q: (-q[3], q[0]["n"]))
        new = m.s[(m.s.Reservoir == res) & (m.s.Activity == "NWD")]
        prods = new[new.Kind == "producer"]
        col = "ByDeficit" if k == "Deficit" else "ByExcess"
        hit, n = int(prods[col].sum()), len(prods)
        cnt = f"all {n}" if hit == n and n > 1 else f"{hit} of {n}"
        if not n:
            title = f"{res}: no new producers in the plan"
        elif k == "Deficit":
            title = f"{res}: {cnt} new producer{'s' if n > 1 else ''} land{'s' if hit == 1 and n > 1 else ''} beside a deficit" if hit else f"{res}: no new producer lands beside a deficit"
        else:
            title = f"{res}: {cnt} new producer{'s' if n > 1 else ''} {'has' if hit == 1 else 'have'} excess beside them" if hit else f"{res}: no new producer has excess beside it"
        tot, near = m.total(k, res), m.total(k, res, True)
        off = m.pick(k, res)
        off = off[~off.Online & off.Near]
        notes = (f"Only patterns with a {sd['noun']} are coloured. An injector on the edge of a pattern colours both patterns. {res} has {f1(tot)} mbd of {sd['noun']} in total; "
                 f"{f1(near)} mbd ({len(m.pick(k, res, True))} injectors) is beside a {m.year} activity and {f1(tot - near)} mbd is not. "
                 + (f"Offline wells beside new wells: {words(off.Well)}. " if k == "Excess" and len(off) else "")
                 + "Months are start months." + next((f" Short names: {short(q)} is {q}." for q in new.sort_values("First").Well if short(q) != q), ""))
        out = []
        # one large map on a slide, and up to two small ones beside it; a very large area gets its own slide
        pages, left_ = [], list(areas)
        while left_:
            group = [left_.pop(0)]
            if group[0][3] <= 20:
                for q in [q for q in left_ if q[3] <= 12][:2]:
                    group.append(q)
                    left_.remove(q)
            pages.append(group)
        pages = pages or [[]]
        for pg, group in enumerate(pages, 1):
            s = Slide(f"{k} {res}" + (f" {pg}" if pg > 1 else ""), f"{res.upper()} · {k.upper()} AND ACTIVITY", title + (f" ({pg})" if pg > 1 else ""),
                      "Circle numbers match the previous slide" if k == "Excess" else "", notes)
            s.card(32, 78, 150, 357)
            s.text(46, 88, 126, 18, "All patterns", 14, NAVY, True, HEAD, lh=1.15)
            s.text(46, 106, 132, 15, [(f1(tot) + " mbd", {"bold": True, "color": sd["col"]}), (" short in total" if k == "Deficit" else " excess in total", {})], 10.5, SLATE)
            s.text(46, 120, 132, 15, [(f1(near) + " mbd", {"bold": True, "color": sd["col"]}), (" near activity" if jobs else " near new wells", {})], 10.5, SLATE)
            lone = [q for q in new.itertuples() if q.P and not m.inj_of[q.Index] and not any(b[0] <= q.X <= b[2] and b[1] <= q.Y <= b[3] for _, _, b, _ in areas)]
            g, lx, ly, sc = self.outline(s, f"all {res} patterns", 46, 145, 114, 283, "FFFFFF", cps=0, size=10, side="out",
                                         avoid=[q.Y for q in lone] + [(b[1] + b[3]) / 2 for _, _, b, _ in group])
            self.patterns(g, lx, ly, k, res, None, .3)
            self.draw_cps(g, lx, ly, 2.5)
            for q in lone:  # new wells in patterns that have no listed injector
                g.star(lx(q.X), ly(q.Y), 5, q.Injector, q.Well, self.site_tip(q))
                t = short(q.Well) + ("" if pd.isna(q.First) else f" {q.First:%b}")
                g.text(lx(q.X) + 8, ly(q.Y) - 6, 60, 12, t, 9.5, GOLD if q.Injector else MAG, True)
            tags = sorted(((ly((b[1] + b[3]) / 2), lx(b[2]), a["n"], b) for (a, _, b, _) in group), key=lambda q: q[0])
            for (y0_, x_, n_, b), y_ in zip(tags, spread([q[0] for q in tags], 18, 150, 424)):
                g.rect(lx(b[0]), ly(b[3]), (b[2] - b[0]) * sc, (b[3] - b[1]) * sc, None, NAVY, 1.5, name=f"Area {n_}")
                g.line(x_, y0_, 157, y_, NAVY, .75)
                g.badge(164, y_, n_, 16)
            if not group:
                s.card(194, 78, 734, 357)
                s.text(194, 240, 734, 20, f"No {m.year} activity sits beside {'a deficit' if k == 'Deficit' else 'an excess'} in {res}.", 14, NAVY, True, al="ctr")
            else:
                if len(group) == 1:
                    self.zoom_full(s, k, res, group[0])
                else:
                    self.zoom_card(s, k, res, group[0], 194, 432, True)
                    s.card(638, 78, 290, 357)
                    if len(group) == 2:
                        self.zoom_card(s, k, res, group[1], 638, 290, False)
                    else:
                        s.line(783, 92, 783, 421)
                        self.zoom_card(s, k, res, group[1], 638, 145, False)
                        self.zoom_card(s, k, res, group[2], 783, 145, False)
            L = [self.lg(s, "ramp", k), self.lg(s, "none", k)]
            L += [self.lg(s, "short", k), self.lg(s, "short_far", k)] if k == "Deficit" else [self.lg(s, "on", k), self.lg(s, "off", k), self.lg(s, "grey", k)]
            self.legend(s, L + [self.lg(s, "prod"), self.lg(s, "inj")] + [self.lg_kind(s, t) for t in jobs] + [self.lg(s, "cps")], 14)
            out.append(s)
        self.thing = "new well"
        return out

    def zoom_full(self, s, k, res, item):
        """One area on the whole width: map on the left, activity on the right."""
        m, sd = self.m, SIDE[k]
        a, wells, win, _ = item
        sites = m.sites_beside(wells.index)
        v = wells[k].sum() / 1e3
        s.card(194, 78, 734, 357)
        s.badge(219, 103, a["n"], 22)
        s.text(237, 88, 300, 18, m.panel_label(wells.P), 14, NAVY, True, HEAD, lh=1.15)
        s.text(237, 106, 300, 15, plural(len(wells), "short injector") if k == "Deficit" else plural(len(wells), "injector") + " with excess", 11.5, SLATE)
        self.zoom(s, k, res, win, 208, 136, 446, 286, set(sites.Well))
        s.line(668, 92, 668, 421)
        s.big(784, 90, f1(v), sd["col"], al="r")
        new = sites[sites.Activity == "NWD"]
        s.text(682, 96, 110, 15, plural(len(new), "new well") if len(new) == len(sites) else plural(len(sites), "well") + " and jobs", 11.5, SLATE)
        s.text(682, 124, 230, 15, "Activity, with start month", 11.5, SLATE, True)
        self.chips(s, sites, 682, 146, 232, 3, rows=11, h=20, size=10)

    def zoom_card(self, s, k, res, item, x, w, main):
        m, sd = self.m, SIDE[k]
        a, wells, win, _ = item
        sites = m.sites_beside(wells.index)
        new = sites[sites.Activity == "NWD"]
        v = wells[k].sum() / 1e3
        n = len(wells)
        if main:
            s.card(x, 78, w, 357)
        pad = 14 if main or w > 200 else 12
        s.badge(x + pad + 11, 103, a["n"], 22)
        s.text(x + pad + 29, 88, w - 60, 18, m.panel_label(wells.P), 14, NAVY, True, HEAD, lh=1.15)
        if k == "Deficit":
            sub = plural(n, "short injector")
        elif not wells.Online.any():
            sub = plural(n, "offline injector")
        else:
            sub = plural(n, "injector") + (" with excess" if w > 200 else "")
        if w > 200:
            sub += f", {plural(len(new), 'new well')}" if len(new) else f", {plural(len(sites), 'job')}"
            s.text(x + pad + 29, 106, w - 170, 15, sub, 11.5, SLATE)
            s.big(x + w - pad - 130, 90, f1(v), sd["col"], al="r")
            top, per = 130, 5 if w > 400 else 3
        else:
            s.text(x + pad + 28, 106, w - 40, 15, sub, 11.5, SLATE)
            s.big(x + pad, 125, f1(v), sd["col"])
            top, per = 162, 2
        rows = min(2 if w > 200 else 3, -(-len(sites) // per))
        chips_h = rows * 26 - 5
        base = 421 - max(47, chips_h) if w > 200 else 350
        self.zoom(s, k, res, win, x + pad, top, w - 2 * pad, base - 24 - top, set(sites.Well))
        s.text(x + pad, base - 17, w - 2 * pad, 15, ("Activity" if len(new) < len(sites) else "New well" if len(new) == 1 else "New wells") + (", with start month" if w > 200 else ""), 11.5, SLATE, True)
        self.chips(s, sites, x + pad, base + 2, w - 2 * pad, per, rows=rows if rows else 1)

    # ---- 4 and 7 the other reservoirs, two on a slide
    def others(self, k):
        m, sd = self.m, SIDE[k]
        rs = [r for r in m.others if len(m.pick(k, r))]
        out = []
        for i in range(0, len(rs), 2):
            pair = rs[i:i + 2]
            tot, near = m.total(k, pair), m.total(k, pair, True)
            share = near / tot if tot else 0
            if k == "Deficit":
                t = "little activity beside the deficit" if share < .25 else "most deficit has no activity beside it" if share < .5 else "most deficit has activity beside it"
            else:
                t = "little activity beside the excess" if share < .1 else "most excess has no activity beside it" if share < .5 else "most excess has activity beside it"
            pats = [r for r in pair if r in m.pt]
            note = f"Beside = same pattern, or within {m.dist / 1000:g} km in {words([r for r in pair if r not in m.pt])}" if pats and len(pats) < len(pair) else \
                "Beside = same pattern" if pats else f"Beside = within {m.dist / 1000:g} km"
            notes = " ".join(f"{r}: {f1(m.total(k, r))} mbd of {sd['noun']} in {plural(len(m.pick(k, r)), 'injector')}; {f1(m.total(k, r, True))} mbd has {m.year} activity beside it." for r in pair)
            notes += " Reservoirs without patterns are line drives, so distance is used there. Excess is well capacity against target; pump station and line limits are not checked."
            s = Slide(f"{k} {words(pair)}", f"{words(pair).upper()} · {k.upper()} AND ACTIVITY", f"{words(pair)}: {t}", note, notes)
            grid = len(pair) == 2 and any(r not in m.pt and len(m.pick(k, r, True)) > 2 for r in pair)
            x, wd = 32, [412, 472] if grid else [442, 442]
            kinds = []
            for r, w in zip(pair, wd):
                kinds += self.pattern_card(s, k, r, x, w) if r in m.pt else self.line_card(s, k, r, x, w)
                x += w + 12
            L = [self.lg(s, "ramp", k)] if pats else []
            L += [self.lg(s, "short", k)] if k == "Deficit" else [self.lg(s, "on", k), self.lg(s, "off", k)]
            seen = [q for q in ["producer", "injector"] + TYPE_ORDER if q in kinds] + sorted(set(kinds) - set(["producer", "injector"] + TYPE_ORDER))
            self.legend(s, L + [self.lg(s, {"producer": "prod", "injector": "inj"}[q]) if q in ("producer", "injector") else self.lg_kind(s, q) for q in seen] + [self.lg(s, "cps")], 14)
            out.append(s)
        return out

    def card_head(self, s, k, r, x, w, sub):
        s.card(x, 78, w, 357)
        s.text(x + 16, 88, 170, 20, r, 16, NAVY, True, HEAD, lh=1.15)
        s.text(x + 16, 108, 240, 15, sub, 11.5, SLATE)
        s.big(x + w - 166, 86, f1(self.m.total(k, r)), SIDE[k]["col"], w=150, al="r", unit=" mbd short" if k == "Deficit" else " mbd excess")

    def pattern_card(self, s, k, res, x, w):
        m, sd = self.m, SIDE[k]
        wells = m.pick(k, res)
        ps = {p for p in wells.P if p}
        sub = (f"Panel {next(iter(ps))}, " if len(ps) == 1 else "") + (plural(len(wells), "short injector") if k == "Deficit" else plural(len(wells), "injector") + " with excess")
        self.card_head(s, k, res, x, w, sub)
        new = m.s[(m.s.Reservoir == res) & (m.s.Activity == "NWD")]
        near = wells[wells.Near]
        beside = m.sites_beside(near.index)
        side_w = 162
        X = x + w - 16 - side_w
        # map
        bx, by, bw, bh = x + 16, 132, w - side_w - 46, 288
        b = shapely.total_bounds(m.pt[res])
        nw = new[(new.X > b[0] - 4000) & (new.X < b[2] + 4000) & (new.Y > b[1] - 4000) & (new.Y < b[3] + 4000)]
        if len(nw):
            b = (min(b[0], nw.X.min()), min(b[1], nw.Y.min()), max(b[2], nw.X.max()), max(b[3], nw.Y.max()))
        room = 30
        sc = min((bw - room) / (b[2] - b[0]), bh / (b[3] - b[1]))
        ox, oy = bx + room + (bw - room - (b[2] - b[0]) * sc) / 2, by + (bh - (b[3] - b[1]) * sc) / 2
        lx, ly = (lambda v: ox + (v - b[0]) * sc), (lambda v: oy + (b[3] - v) * sc)
        g = s.group(f"Map: {res} patterns", f"{res} patterns coloured by {k.lower()} in mbd, with the new wells")
        self.patterns(g, lx, ly, k, res, None, .75, strict=True)
        for q in m.cps.itertuples():
            if b[0] <= q.X <= b[2] and b[1] <= q.Y <= b[3]:
                g.rect(lx(q.X) - 3, ly(q.Y) - 3, 6, 6, NAVY, "FFFFFF", .5, name=q.Name, tip=q.Name)
        labels, draw, blocks, used = [], [], [], {}
        for q in nw.itertuples():
            X_, Y_ = lx(q.X), ly(q.Y)
            blocks.append((X_ - 7, Y_ - 7, X_ + 7, Y_ + 7))
        for q in wells.itertuples():
            h = m.home(q.Index)
            if h is None:
                continue
            c = m.pt[res][h].centroid
            cx, cy = lx(c.x), ly(c.y) + 23 * used.get(h, 0)
            used[h] = used.get(h, 0) + 1
            runs, w_, h_ = self.inj_label(q, k)
            o = [(cx - w_ / 2 + dx, cy - h_ / 2 + dy, "ctr", (abs(dx) + abs(dy)) / 1.5) for dx in (0, 5, -5, 9, -9) for dy in (0, 5, -5, 10, -10)]
            labels.append(dict(w=w_, h=h_, opts=o))
            draw.append((runs, 9, h_, None))
        for q in nw.itertuples():
            X_, Y_ = lx(q.X), ly(q.Y)
            g.star(X_, Y_, 7, q.Injector, q.Well, self.site_tip(q))
            t = short(q.Well)
            w_ = width(t, 9.5, True) + 1
            labels.append(dict(w=w_, h=11, opts=[(X_ + 9, Y_ - 6, "l", 1), (X_ - 9 - w_, Y_ - 6, "r", 0), (X_ - w_ / 2, Y_ + 7, "ctr", 2), (X_ - w_ / 2, Y_ - 18.5, "ctr", 2)]))
            draw.append(([(t, {"bold": True, "color": GOLD if q.Injector else MAG})], 9.5, 11, None))
        for l, o, (runs, z, h_, _) in zip(labels, place(labels, blocks, (x + 6, 126, X - 8, 432)), draw):
            g.text(o[0], o[1], l["w"], h_, runs, z, NAVY, al=o[2], lh=1.15)
        # side text
        y = 150
        no = "a deficit" if k == "Deficit" else "an excess"
        s.text(X, y, side_w - 24, 16, f"Beside {no}", 12.5, NAVY, True)
        for j, a in enumerate(a for a in m.areas if a["res"] == res and len(near)):
            s.badge(x + w - 25 - j * 20, y + 8, a["n"], 18)
        if len(near) == 0:
            t = [("No new well", {})]
        elif len(near) == 1:
            t = [(near.Well.iloc[0], {"bold": True, "color": NAVY}), (f", {'short by' if k == 'Deficit' else 'can take'} {f1(near[k].iloc[0] / 1e3)} mbd" + ("" if k == "Deficit" else " more"), {})]
        elif len(near) <= 3:
            q = near.sort_values(k, ascending=False)
            t = [(words([f"{a} ({f1(b / 1e3)})" for a, b in zip(q.Well, q[k])]), {})]
        else:
            t = [(f"{len(near)} injectors, {f1(near[k].sum() / 1e3)} mbd", {})]
        z = 11.5
        while sum(width(a, z, o.get("bold")) for a, o in t) > side_w + 2 and z > 9:
            z -= .25
        s.text(X, y + 18, side_w, 15, t, z, SLATE)
        dated = bool(new.First.notna().any() or beside.First.notna().any())
        per = 2 if dated else 3
        rest = new[~new.Well.isin(beside.Well)]
        need_a, need_b = -(-len(beside) // per), -(-len(rest) // per)  # rows of pills; there is room for four
        rows_a = min(need_a, max(4 - need_b, 2 if need_b else 6))
        rows_b = min(need_b, 4 - rows_a)
        y = self.chips(s, beside, X, y + 41, side_w, per, rows=rows_a, date=dated) if len(beside) else y + 36
        if len(rest):
            y += 14
            s.line(X, y, x + w - 16, y)
            s.text(X, y + 11, side_w, 16, "Other new wells", 12.5, NAVY, True)
            s.text(X, y + 29, side_w, 15, f"No {k.lower()} in their patterns", 11.5, SLATE)
            y = self.chips(s, rest.sort_values(["Injector", "First", "Well"]), X, y + 50, side_w, per, rows=rows_b, date=dated)
        y = min(y + 14, 372)
        s.line(X, y, x + w - 16, y)
        far = m.total(k, res, False)
        thing = "activity" if (beside.Activity != "NWD").any() else "new well"
        if far < .05:
            msg = [(f"All of it has {m.year} activity beside it.", {"color": NAVY})]
        else:
            msg = [(f1(far) + " mbd", {"bold": True, "color": sd["col"]}), (f" has no {thing} beside it" + (" (grey names)" if k == "Excess" else "") + ".", {"color": NAVY})]
        if len(new) and new.First.isna().all():
            msg.append((" New wells have no dates.", {"color": NAVY}))
        s.text(X, y + 9, side_w + 2, 60, msg, 11.5, NAVY, wrap=True, lh=1.35)
        return list(nw.Kind.unique())

    def line_card(self, s, k, res, x, w):
        m, sd = self.m, SIDE[k]
        wells = m.pick(k, res).sort_values("Y", ascending=False)
        near = wells[wells.Near]
        self.card_head(s, k, res, x, w, ("Line drive, " if m.pt else "") + (plural(len(wells), "short injector") if k == "Deficit" else plural(len(wells), "injector") + " with excess"))
        ps = [(n, g) for n, g in m.panels if n in set(m.w.P[m.w.Reservoir == res])] or m.panels
        r0, r1 = min(m.prank[n] for n, _ in ps), max(m.prank[n] for n, _ in ps)
        ps = [(n, g) for n, g in m.panels if r0 <= m.prank[n] <= r1]
        b = shapely.total_bounds([g for _, g in ps])
        # crop the empty side of the map when only a few panels are shown
        sc = min(186 / (b[2] - b[0]), 298 / (b[3] - b[1]))
        lx, ly = (lambda v: x + 12 + (v - b[0]) * sc), (lambda v: 130 + (b[3] - v) * sc)
        g = s.group(f"Map: {res}", f"{res} injectors with a {k.lower()} and the {m.year} jobs")
        for n, p in ps:
            g.poly([(lx(a), ly(c)) for a, c in list(p.exterior.coords)[:-1]], "F7F8F7", PANEL_LINE, .75, f"Panel {n}")
            if len(n) <= 2:
                g.text(lx(p.bounds[0]) + 4, ly(p.bounds[3]) + 3, 14, 13, n, 10.5, "5C7186", True)
        right = lx(b[2])
        all_lab = len(wells) <= 16
        lab = wells if all_lab else near.nlargest(22, k).sort_values("Y", ascending=False)
        win = box(*b)
        jobs = m.s[m.s.Reservoir == res]
        jobs = jobs[[win.covers(Point(a, c)) for a, c in zip(jobs.X, jobs.Y)]] if len(jobs) else jobs
        beside = m.sites_beside(near.index)
        marks = jobs if all_lab else beside
        rad = (lambda v: max(3, 2.2 * (v / 1e3) ** .5)) if k == "Deficit" else (lambda v: max(2.8, 1.2 * (v / 1e3) ** .5))
        if not all_lab:
            for q in wells[~wells.Near].itertuples():
                g.dot(lx(q.X), ly(q.Y), max(2, 1.2 * (getattr(q, k) / 1e3) ** .5), "C3D8E8" if k == "Excess" else "F3C9C3", "FFFFFF", .4, name=q.Well, tip=self.inj_tip(q))
        ys = spread([ly(v) for v in lab.Y], min(13, 298 / max(1, len(lab))), 134, 426)
        lxx = min(right + 8, x + 12 + 186)
        def wires():
            for q, yy in zip(lab.itertuples(), ys):
                g.line(lx(q.X) + rad(getattr(q, k)), ly(q.Y), lxx, yy, "9AA8B4", .5)

        def dots():
            for q in lab.itertuples():
                solid = q.Online or k == "Deficit"
                g.dot(lx(q.X), ly(q.Y), rad(getattr(q, k)), sd["col"] if solid else "FFFFFF", "FFFFFF" if solid else sd["col"], .75 if solid else 1.5, name=q.Well, tip=self.inj_tip(q))
        wires()
        if k == "Excess":
            dots()
        for q in marks.itertuples():
            g.mark(q.Kind, lx(q.X), ly(q.Y), 2.7, q.Well, self.site_tip(q))
        if k == "Deficit":
            dots()
        for q in m.cps.itertuples():
            if win.covers(Point(q.X, q.Y)):
                g.rect(lx(q.X) - 3, ly(q.Y) - 3, 6, 6, NAVY, "FFFFFF", .5, name=q.Name, tip=q.Name)
        for q, yy in zip(lab.itertuples(), ys):
            g.text(lxx + 3, yy - 6.5, 70, 13, [(q.Well + " ", {"bold": bool(q.Near), "color": NAVY if q.Near else SLATE}),
                                              (sd["sign"] + f1(getattr(q, k) / 1e3), {"bold": True, "color": sd["txt"] if k == "Deficit" else BLUE})], 9.5, NAVY, lh=1.15)
        # side text
        X = lxx + 78
        sw = x + w - 16 - X
        far = m.total(k, res, False)
        num = next((a["n"] for a in m.areas if a["res"] == res), None)
        if len(near) == 0:
            s.text(X, 150, sw, 32, f"No {m.year} job within {m.dist / 1000:g} km of these injectors", 12.5, NAVY, True, wrap=True, lh=1.3)
            y = 200
        elif len(near) <= 2:
            y = 150
            for q in near.sort_values(k, ascending=False).itertuples():
                J = m.sites_beside([q.Index])
                s.text(X, y, sw - 20, 16, f"Beside {q.Well}", 12.5, NAVY, True)
                s.badge(x + w - 25, y + 5, num, 18)
                s.text(X, y + 18, sw, 15, f"Panel {q.P}, {'short by' if k == 'Deficit' else 'excess'} {f1(getattr(q, k) / 1e3)} mbd", 11.5, SLATE)
                y = self.chips(s, J, X, y + 42, sw, 2, rows=3) + 13
                s.line(X, y, x + w - 16, y)
                y += 13
            y -= 13
        else:
            s.text(X, 140, sw - 20, 16, f"Beside {len(near)} injectors", 12.5, NAVY, True)
            s.badge(x + w - 25, 146, num, 18)
            s.text(X, 158, sw, 15, f"{f1(near[k].sum() / 1e3)} mbd, {plural(len(beside), 'job')}", 11.5, SLATE)
            o = beside.assign(_t=[(["producer", "injector"] + TYPE_ORDER).index(t) if t in ["producer", "injector"] + TYPE_ORDER else 99 for t in beside.Kind])
            y = self.chips(s, o.sort_values(["_t", "First"], na_position="last", kind="stable"), X, 181, sw, 3, h=18.5, gap=4, size=9.5, rows=8) + 8
            s.line(X, y, x + w - 16, y)
        extra = ""
        if all_lab:
            lbl = m.panel_label([n for n, _ in ps if len(n) <= 2])
            extra = f" Small marks show all {m.year} {res} jobs in {(lbl[0].lower() + lbl[1:]).replace(chr(32), chr(160))}."
        msg = [(f1(far) + " mbd", {"bold": True, "color": sd["col"]}), (" has no job beside it" + ("." if all_lab else " (pale dots).") + extra, {"color": NAVY})]
        if far < .05:
            msg = [(f"All of it has a {m.year} job beside it." + extra, {"color": NAVY})]
        s.text(X, min(y + 9, 374), sw + 2, 64, msg, 11.5, NAVY, wrap=True, lh=1.35)
        return list(marks.Kind.unique())

    # ---- all activity
    def activity(self):
        m = self.m
        u = m.s.assign(D=m.s.ByDeficit, E=m.s.ByExcess, In=m.s.P != "")
        u = u.groupby(["Well", "Activity"], sort=False).agg(Kind=("Kind", "first"), First=("First", "min"), X=("X", "first"), Y=("Y", "first"),
                                                            Reservoir=("Reservoir", "first"), D=("D", "any"), E=("E", "any"), In=("In", "first"), Injector=("Injector", "first")).reset_index()
        n, nd = len(u), int(u.First.isna().sum())
        s = Slide("All activity", f"ALL {m.year} ACTIVITY", f"{n} wells and jobs are in the {m.year} plan" + (f", {nd} have no date" if nd > 1 else ", 1 has no date" if nd else ""),
                  "Number of wells and jobs by start month",
                  f"One count for each well and activity type, at its first date. A well with two dates for the same activity counts once. Beside means in the same pattern, or within {m.dist / 1000:g} km "
                  "where there are no patterns. One job can be beside a deficit and beside an excess at the same time, so the two columns do not add up to the total.")
        s.card(32, 78, 226, 357)
        s.text(48, 91, 200, 18, f"Where the {m.year} activity is", 14, NAVY, True, HEAD)
        g, lx, ly, _ = self.outline(s, f"all {m.year} activity", 48.4, 118, 190, 310)
        order = ["producer", "injector"] + TYPE_ORDER[1:]
        kinds = [t for t in order if (u.Kind == t).any()] + sorted(t for t in u.Kind.unique() if t not in order)
        for t in reversed(kinds):
            for q in u[(u.Kind == t) & u.In].itertuples():
                g.mark(t, lx(q.X), ly(q.Y), 2.7 if t not in ("producer", "injector") else 3.4, q.Well, self.site_tip(q))
        s.card(270, 78, 658, 357)
        x0, cw = 432, 25.4
        for x, w, t, al in [(286, 100, "Activity", "l"), (384, 36, "Total", "ctr")] + [(x0 + i * cw, cw, dt.date(2027, i + 1, 1).strftime("%b"), "ctr") for i in range(12)]:
            s.text(x, 98, w, 14, t, 11 if al == "ctr" else 11.5, SLATE, True, al=al)
        for x, a, b in ((738, "No", "date"), (784, "Beside", "deficit"), (850, "Beside", "excess")):
            s.text(x, 88, 56, 26, [[(a, {})], [(b, {})]], 10.5, SLATE, True, al="ctr", lh=1.2)
        top = 117
        rh = min(34.0, 252 / max(1, len(kinds)))
        for j, t in enumerate(kinds):
            q = u[u.Kind == t]
            y, f, c = top + j * rh, style_of(t)[0], style_of(t)[1]
            ym = y + rh / 2
            s.line(286, y, 912, y)
            nm = {"producer": "New producer", "injector": "New injector"}.get(t, t)
            s.round(286, ym - 10.5, 92, 21, f, r=6.3, name=nm)
            s.text(286, ym - 10.5, 92, 21, fit(nm, 11, 86, True), 11, c, True, al="ctr", anchor="ctr")
            s.text(384, ym - 11, 36, 22, str(len(q)), 16, NAVY, True, HEAD, al="ctr", anchor="ctr")
            mon = q.First.dt.month.value_counts()
            for i in range(12):
                v = int(mon.get(i + 1, 0))
                if v:
                    s.round(x0 + i * cw + 1.5, ym - 10.5, cw - 3, 21, f, r=4, name=f"{nm} {i + 1}", tip=f"{nm}, {dt.date(2027, i + 1, 1):%B}: {v}")
                    s.text(x0 + i * cw, ym - 10.5, cw, 21, str(v), 11.5, c, True, al="ctr", anchor="ctr")
                else:
                    s.dot(x0 + (i + .5) * cw, ym, 1, "CBD3D8", None)
            for x, v, col in ((738, int(q.First.isna().sum()), SLATE), (784, int(q.D.sum()), RED), (850, int(q.E.sum()), BLUE)):
                s.text(x, ym - 10, 56, 20, str(v) if v else "–", 13, col if v else PANEL_LINE, True, al="ctr", anchor="ctr")
        y = top + len(kinds) * rh
        s.line(286, y, 912, y, PANEL_LINE, 1)
        ym = y + 13
        s.text(286, ym - 9, 90, 18, "All", 12.5, NAVY, True, anchor="ctr")
        s.text(384, ym - 9, 36, 18, str(n), 14, NAVY, True, HEAD, al="ctr", anchor="ctr")
        mon = u.First.dt.month.value_counts()
        for i in range(12):
            s.text(x0 + i * cw, ym - 9, cw, 18, str(int(mon.get(i + 1, 0))), 11.5, NAVY, True, al="ctr", anchor="ctr")
        for x, v, col in ((738, nd, SLATE), (784, int(u.D.sum()), RED), (850, int(u.E.sum()), BLUE)):
            s.text(x, ym - 9, 56, 18, str(v), 13, col, True, al="ctr", anchor="ctr")
        s.text(286, 407, 630, 18, [(f"{int(u.D.sum())} are beside a deficit", {"bold": True, "color": RED}), (" and ", {"color": NAVY}), (f"{int(u.E.sum())} beside an excess", {"bold": True, "color": BLUE}),
                                   (f", {int((u.D & u.E).sum())} of them beside both. {int((~u.D & ~u.E).sum())} have neither beside them.", {"color": NAVY})], 12, NAVY)
        self.legend(s, [self.lg_kind(s, t) for t in kinds] + [self.lg(s, "cps")], 22)
        return s

    # ---- action plan
    def action_plan(self):
        m = self.m
        out = []
        P = m.plan[m.plan.Team.map(norm) != "next"]
        closing = " ".join(m.plan.Action[m.plan.Team.map(norm) == "next"])
        w = m.w.drop_duplicates("Well").set_index("Well")
        self.plan_missing = []
        near_new = 0.0
        for i, q in m.w[m.w.Deficit > 0].iterrows():
            if any(m.s.Activity[j] == "NWD" for j in m.sites_of[i]):
                near_new += q.Deficit / 1e3
        start = pd.Timestamp(m.year, 1, 1)
        days = 366 if start.is_leap_year else 365
        for pg in range(0, max(len(P), 1), 8):
            part = P.iloc[pg:pg + 8]
            s = Slide("Action plan" + (f" {pg // 8 + 1}" if pg else ""), "ACTION PLAN", "Action plan: secure the water, then start the new producers", "A proposal to discuss",
                      "All actions are proposals to discuss. The water numbers are worked out from the injectors file. Excess is well capacity only; pump station and line limits are not checked. "
                      "The numbers can overlap, so do not add them up.")
            s.card(32, 78, 896, 357)
            tx, tw, top = 562, 350, 112
            rh = min(40.4, 292 / max(1, len(part)))
            for x, t in ((48, "Team"), (136, "Action"), (480, "Water, mbd")):
                s.text(x, 89, 120, 14, t, 11.5, SLATE, True)
            day = lambda d: tx + min(max((d - start).days, 0), days) / days * tw
            for i in range(12):
                a = day(pd.Timestamp(m.year, i + 1, 1))
                b = day(pd.Timestamp(m.year, i + 2, 1)) if i < 11 else tx + tw
                if i % 2 == 0:
                    s.rect(a, top, b - a, rh * len(part), "F6F8F7", name="Month")
                s.text(a, 89, b - a, 14, dt.date(2027, i + 1, 1).strftime("%b"), 11, SLATE, True, al="ctr")
            seen = {}
            for j, q in enumerate(part.itertuples()):
                y = top + j * rh
                ym = y + rh / 2
                s.line(48, y, 912, y)
                pf, pc = TEAM.get(q.Team, ("E8ECEF", "3D4C59"))
                s.round(48, ym - 11, 76, 22, pf, r=6.6, name=q.Team)
                s.text(48, ym - 11, 76, 22, fit(q.Team, 11.5, 72, True), 11.5, pc, True, al="ctr", anchor="ctr")
                s.text(136, ym - 16, 340, 17, fit(q.Action, 12.5, 338, True), 12.5, NAVY, True)
                s.text(136, ym + 2, 340, 15, fit(q.Detail, 10.5, 338), 10.5, SLATE)
                src = norm(q.From)
                v, col = None, RED
                if src.startswith("deficitbeside"):
                    v = near_new
                elif src in ("deficit", "excess"):
                    k = src.title()
                    names = [a.strip() for a in re.split(r"[,;\n]", q.Wells) if a.strip()]
                    self.plan_missing += [a for a in names if a not in w.index]
                    v, col = sum(w[k][a] for a in names if a in w.index) / 1e3, SIDE[k]["col"]
                if v is None:
                    s.text(480, ym - 8, 60, 16, "–", 13, PANEL_LINE, True)
                else:
                    s.text(480, ym - 12.5, 76, 25, f1(v), 19, col, True, HEAD)
                    seen.setdefault(col, f1(v))
                ds = sorted(d for d in (q.Date1, q.Date2) if pd.notna(d))
                if ds:
                    x2 = day(ds[-1])
                    s.round(tx, ym - 6, max(12, x2 - tx), 12, "BFE0D0", r=3.6, name="Time for the action")
                    for d in ds:
                        s.geom("diamond", day(d) - 6, ym - 6, 12, 12, GREEN, "FFFFFF", .75, name=f"{d:%d %b}", tip=f"{d:%d %b %Y}")
                    lw_ = width(q.Label, 11, True)
                    if x2 + 10 + lw_ < tx + tw:
                        s.text(x2 + 10, ym - 7, lw_ + 6, 14, q.Label, 11, NAVY, True)
                    else:
                        s.text(day(ds[0]) - 10 - lw_ - 6, ym - 7, lw_ + 6, 14, q.Label, 11, NAVY, True, al="r")
                else:
                    s.round(tx, ym - 9, tw, 18, "E6EBEE", r=5.4, name="No date")
                    s.text(tx, ym - 9, tw, 18, fit(q.Label, 11, tw - 10, True), 11, NAVY, True, al="ctr", anchor="ctr")
            s.line(48, top + rh * len(part), 912, top + rh * len(part))
            if closing and pg + 8 >= len(P):
                s.text(48, min(top + rh * len(part) + 8, 414), 860, 18, [("Next: ", {"bold": True, "color": GREEN}), (fit(closing, 12.5, 820), {"color": NAVY})], 12.5, NAVY)
            L = [(lambda x, y: s.round(x, y - 5, 20, 10, "BFE0D0", r=3), 20, "Time to do it"),
                 (lambda x, y: s.geom("diamond", x, y - 6, 12, 12, GREEN, "FFFFFF", .75), 12, "Do it before this date")]
            for col, t in ((BLUE, "Excess to use, if limits allow"), (RED, "Deficit to fix")):
                if col in seen:
                    L.append((lambda x, y, col=col: s.text(x, y - 8, 40, 16, seen[col], 12, col, True, HEAD), width(seen[col], 12, True, HEAD), t))
            self.legend(s, L, 26)
            out.append(s)
        return out

    def build(self):
        m = self.m
        L = [self.cover()]
        for k in ("Deficit", "Excess"):
            L.append(self.overview(k))
            for r in m.zoomed:
                L += self.zoomed(k, r)
            L += self.others(k)
        if len(m.s):
            L.append(self.activity())
        self.plan_missing = []
        if len(m.plan):
            L += self.action_plan()
        self.slides = L
        return L


def number_pages(slides):
    """Footers and page numbers for the slides that were chosen."""
    for n, s in enumerate(slides, 1):
        for kind, o in s.items:
            if kind == "text" and any(r[0] == "#PAGE" or r[1].get("page") for p in o["paras"] for r in p):
                o["page"] = n
    return slides


# =====================================================================================
# 7. APP
# =====================================================================================
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&family=Space+Grotesk:wght@500;700&display=swap');
.stApp{background:#F5F6F1}
html,body,[class*="st-"]{font-family:Inter,'Segoe UI',Arial,sans-serif}
[data-testid="stIconMaterial"],.material-symbols-rounded{font-family:'Material Symbols Rounded'!important}
.block-container{padding-top:2.6rem;padding-bottom:3rem;max-width:1320px}
[data-testid="stHeader"]{background:transparent}
[data-testid="stSidebar"]{background:#fff;border-right:1px solid #E3E8E6}
h1,h2,h3{font-family:'Space Grotesk','Segoe UI',sans-serif!important;color:#12324A;letter-spacing:-.01em}
.eye{font:700 13px 'Space Grotesk';letter-spacing:.12em;color:#14784F;margin-bottom:2px}
.ttl{font:700 32px/1.15 'Space Grotesk';color:#12324A;margin:0 0 14px}
.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:0 0 16px}
.kpi{background:#fff;border-radius:12px;padding:14px 18px;box-shadow:0 2px 9px rgba(18,50,74,.07)}
.kpi b{display:block;font:700 28px/1.1 'Space Grotesk';color:#12324A}.kpi b small{font-size:14px}
.kpi span{font-size:13.5px;color:#4A5B6A}
.kpi .r{color:#C93A30}.kpi .b{color:#1F5F8B}
.st{display:flex;justify-content:space-between;gap:10px;font-size:14px;padding:6px 0;border-bottom:1px solid #EDF0EF;color:#12324A}
.st i{font-style:normal;color:#75838F}.st .ok{color:#14784F;font-weight:600}
.how{background:#fff;border-radius:12px;padding:22px 26px;box-shadow:0 2px 9px rgba(18,50,74,.07);max-width:820px}
.how li{margin:7px 0;color:#12324A}.how code{background:#E0EDE5;color:#0B4F35;padding:1px 6px;border-radius:5px}
.stButton button,.stDownloadButton button{border-radius:8px;font-weight:600}
.stDownloadButton button[kind="primary"]{background:#14784F;border-color:#14784F}
@media(max-width:900px){.kpis{grid-template-columns:repeat(2,1fr)}}
</style>
"""

VIEWER = """<!doctype html><html><head><meta charset="utf-8">
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;700&family=Space+Grotesk:wght@700&display=swap');
*{box-sizing:border-box}html,body{margin:0;background:transparent;font-family:Inter,'Segoe UI',Arial,sans-serif;color:#12324A;overflow:hidden}
#v{position:relative;background:#F5F6F1}
#stage{position:relative;width:100%;aspect-ratio:16/9;background:#F5F6F1;border-radius:12px;overflow:hidden;box-shadow:0 1px 0 #E3E8E6,0 0 0 1px #E3E8E6}
.s{position:absolute;inset:0;display:none}.s.on{display:block}.s svg{width:100%;height:100%;display:block}
[data-t]{cursor:pointer}[data-t]:hover{stroke:#12324A;stroke-width:1.4}
#bar{display:flex;align-items:center;gap:8px;padding:10px 2px 4px;flex-wrap:wrap}
button{font:600 14px Inter,'Segoe UI',sans-serif;color:#12324A;background:#fff;border:1px solid #D5DBDD;border-radius:8px;padding:7px 13px;cursor:pointer}
button:hover{border-color:#14784F;color:#14784F}button:focus-visible{outline:2px solid #14784F;outline-offset:2px}
button.on{background:#12324A;color:#fff;border-color:#12324A}
#tabs{display:flex;gap:6px;flex-wrap:wrap;flex:1}#tabs button{padding:7px 11px;font-weight:500}
#tip{position:fixed;z-index:9;pointer-events:none;background:#12324A;color:#fff;font-size:13px;line-height:1.35;padding:7px 10px;border-radius:7px;max-width:280px;display:none}
#v:fullscreen{display:flex;flex-direction:column;justify-content:center;background:#F5F6F1}
#v:fullscreen #stage{height:min(100vh,56.25vw);width:auto;margin:auto;border-radius:0;box-shadow:none}
#v:fullscreen #bar{display:none}
</style></head><body><div id="v"><div id="stage">__SLIDES__</div>
<div id="bar"><button id="p" aria-label="Previous slide">‹</button><button id="n" aria-label="Next slide">›</button><div id="tabs">__TABS__</div><button id="f">Full screen</button></div></div>
<div id="tip" role="tooltip"></div>
<script>
const S=[...document.querySelectorAll('.s')],T=[...document.querySelectorAll('#tabs button')],v=document.getElementById('v'),tip=document.getElementById('tip');
let i=0;const KEY='wi-slide';try{i=Math.min(+sessionStorage.getItem(KEY)||0,S.length-1)}catch(e){}
function go(k){i=Math.max(0,Math.min(S.length-1,k));S.forEach((s,j)=>s.classList.toggle('on',j===i));T.forEach((t,j)=>t.classList.toggle('on',j===i));try{sessionStorage.setItem(KEY,i)}catch(e){}size()}
function size(){if(document.fullscreenElement)return;const h=Math.ceil(v.getBoundingClientRect().height)+6;try{const f=window.frameElement;if(f){f.style.height=h+'px';f.height=h}}catch(e){}}
T.forEach((t,j)=>t.onclick=()=>go(j));p.onclick=()=>go(i-1);n.onclick=()=>go(i+1);
f.onclick=()=>v.requestFullscreen&&v.requestFullscreen();
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&document.fullscreenElement)document.exitFullscreen();if(['ArrowRight','PageDown',' '].includes(e.key)){go(i+1);e.preventDefault()}if(['ArrowLeft','PageUp'].includes(e.key)){go(i-1);e.preventDefault()}});
document.getElementById('stage').addEventListener('click',e=>{if(document.fullscreenElement)go(i+(e.clientX<innerWidth/4?-1:1))});
document.addEventListener('mousemove',e=>{const t=e.target.closest&&e.target.closest('[data-t]');if(!t){tip.style.display='none';return}
tip.textContent=t.dataset.t;tip.style.display='block';const r=tip.getBoundingClientRect();tip.style.left=Math.min(e.clientX+14,innerWidth-r.width-6)+'px';tip.style.top=Math.max(4,Math.min(e.clientY+16,innerHeight-r.height-6))+'px'});
document.addEventListener('fullscreenchange',()=>{(document.fullscreenElement||document.body).appendChild(tip);size()});
new ResizeObserver(size).observe(v);go(i);document.fonts&&document.fonts.ready.then(size);
</script></body></html>"""


def viewer(slides):
    body = "".join(f'<div class="s">{slide_svg(s, n).replace("#PAGE", str(n))}</div>' for n, s in enumerate(slides, 1))
    tabs = "".join(f'<button title="{escape(s.title)}">{n} {escape(s.key)}</button>' for n, s in enumerate(slides, 1))
    html = VIEWER.replace("__SLIDES__", body).replace("__TABS__", tabs)
    if hasattr(st, "iframe"):
        st.iframe(html, height=760)
    else:
        st.components.v1.html(html, height=760)


def blank_files() -> bytes:
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as z:
        for kinds, name in ((["inj", "cps"], FILES["inj"]), (["act"], FILES["act"]), (["plan"], FILES["plan"])):
            z.writestr(name, to_xlsx([(SHEET[k], pd.DataFrame(columns=OUT_COLS[k])) for k in kinds]))
    return b.getvalue()


def frames_key(*frames) -> str:
    import hashlib
    h = hashlib.sha1()
    for t in frames:
        h.update(repr(list(t.columns)).encode())
        h.update(pd.util.hash_pandas_object(t.astype(str), index=False).values.tobytes())
    return h.hexdigest()


@st.cache_resource(show_spinner=False, max_entries=6)
def make_deck(key, _inj, _cps, _act, _plan, _panels, _patterns, tol, dist, field, cover_date):
    m = Model(_inj, _cps, _act, _plan, _panels, _patterns, tol, dist, field)
    d = Deck(m, cover_date)
    d.build()
    for s in d.slides:
        if s.key != "Cover":
            d.foot(s)
    return d


@st.cache_data(show_spinner="Making the PowerPoint file…", max_entries=6)
def make_pptx(key, names, _slides, title):
    return build_pptx(_slides, title)


def status_panel(d):
    rows = []
    for k, need in (("inj", True), ("cps", False), ("act", True), ("panels", True), ("patterns", False), ("plan", False)):
        v = d.get(k)
        if v is None:
            t = "<i>needed</i>" if need else "<i>optional</i>"
        elif k == "patterns":
            t = f'<span class="ok">{sum(map(len, v.values()))} patterns</span>'
        else:
            t = f'<span class="ok">{len(v)} rows</span>' if k != "panels" else f'<span class="ok">{len(v)} panels</span>'
        rows.append(f'<div class="st"><span>{LABEL[k]}</span>{t}</div>')
    st.markdown("".join(rows), unsafe_allow_html=True)


def edited(kind, base: pd.DataFrame, src: str) -> pd.DataFrame:
    """The table with the changes made in the app. A new file starts again from the file."""
    k = f"edit_{kind}"
    if st.session_state.get(k + "_src") != src:
        st.session_state[k + "_src"], st.session_state[k] = src, base
        st.session_state[k + "_v"] = st.session_state.get(k + "_v", 0) + 1
    return st.session_state[k]


def editor(kind, cfg):
    k = f"edit_{kind}"
    t = st.session_state[k]
    new = st.data_editor(t, num_rows="dynamic", key=f"{k}_w{st.session_state[k + '_v']}", column_config=cfg, hide_index=True, height=460)
    a, b, c, _ = st.columns([1.3, 1.6, 1.6, 2.4])
    if a.button("Apply changes", key=k + "_go", type="primary"):
        st.session_state[k] = new.reset_index(drop=True)
        st.session_state[k + "_v"] += 1
        st.rerun()
    if c.button("Undo all changes", key=k + "_undo"):
        st.session_state.pop(k + "_src", None)
        st.rerun()
    out = external(kind, clean(kind, new, []))
    tables = [(SHEET[kind], out)]
    if kind == "inj" and "edit_cps" in st.session_state:
        tables.append((SHEET["cps"], external("cps", st.session_state["edit_cps"])))
    b.download_button("Save table as Excel", to_xlsx(tables), FILES.get(kind, SHEET[kind] + ".xlsx"), key=k + "_dl")


def main():
    st.set_page_config(page_title="Water injection planner", page_icon="💧", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    with st.sidebar:
        st.markdown("### Input files")
        ups = st.file_uploader("Add all files together or one by one", accept_multiple_files=True,
                               type=["xlsx", "xlsm", "csv", "zip", "shp", "dbf", "shx"])
        files = tuple((u.name, u.getvalue()) for u in ups or [])
        d = read_files(files) if files else {"msgs": []}
        status_panel(d)
        with st.expander("Settings"):
            field = st.text_input("Field name", "Rumaila").strip() or "Field"
            cover_date = st.text_input("Date on the cover", f"{dt.date.today():%B %Y}")
            tol = st.number_input("Pattern edge tolerance, m", 0, 500, 100, 10, help="An injector or a new well this close to a pattern edge counts as inside that pattern.")
            dist = st.number_input("Beside, where there are no patterns, m", 100, 10000, 1000, 100)
        st.download_button("Blank input files", blank_files(), "blank_input_files.zip", "application/zip")
    msgs = list(d["msgs"])
    ready = all(d.get(k) is not None for k in ("inj", "act", "panels"))
    if not ready:
        st.markdown('<div class="eye">WATER INJECTION PLANNER</div><div class="ttl">Where is injection in excess or short, and what is planned beside it?</div>', unsafe_allow_html=True)
        for lv, t in msgs:
            (st.error if lv == "error" else st.warning)(t)
        st.markdown(f"""<div class="how"><b>Add the input files on the left</b><ol>
<li><code>{FILES['inj']}</code> injectors with target and rate, and the CPS locations</li>
<li><code>{FILES['act']}</code> new wells, RWO, Rigless and other jobs</li>
<li><code>{FILES['map']}</code> panels and patterns, as shapefiles</li>
<li><code>{FILES['plan']}</code> the action plan (optional)</li></ol>
The slides are drawn as soon as the first three are in. You can then change the numbers in the app and download the PowerPoint file.</div>""", unsafe_allow_html=True)
        return
    # tables, with the changes made in the app
    empty = {k: pd.DataFrame(columns=list(COLS[k])) for k in COLS}
    src = {k: frames_key(d[k]) if k in d else "none" for k in COLS}
    tabs = {}
    for k in COLS:
        first = clean(k, d.get(k, empty[k]), [])
        tabs[k] = clean(k, edited(k, first, src[k]), msgs) if k != "inj" and k != "act" else None
        if tabs[k] is None:
            clean(k, d[k], msgs)
            tabs[k] = clean(k, edited(k, first, src[k]), [])
    if tabs["inj"].empty:
        st.error("The injectors table has no usable rows.")
        return
    key = frames_key(*tabs.values()) + str(hash(tuple((n, g.wkb) for n, g in d["panels"]))) + str(hash(tuple((r, tuple(g.wkb for g in q)) for r, q in d.get("patterns", {}).items())))
    deck = make_deck(key, tabs["inj"], tabs["cps"], tabs["act"], tabs["plan"], d["panels"], d.get("patterns", {}), float(tol), float(dist), field, cover_date)
    m = deck.m
    if deck.plan_missing:
        msgs.append(("warn", f"Action plan: these wells are not in the injectors table: {', '.join(sorted(set(deck.plan_missing)))}."))
    lost = tabs["act"][~tabs["act"].Reservoir.isin(m.reservoirs)]
    if len(lost):
        msgs.append(("info", f"Activities: {lost.Well.nunique()} well(s) are in a reservoir with no injectors, so they show only on the All activity slide: {', '.join(lost.Well.unique()[:10])}."))
    out_a, out_i = m.s[m.s.P == ""], m.w[m.w.P == ""]
    if len(out_a):
        msgs.append(("warn", f"Activities: outside the panel map, check X and Y: {', '.join(out_a.Well.unique()[:10])}."))
    if len(out_i):
        msgs.append(("warn", f"Injectors: outside the panel map, check X and Y: {', '.join(out_i.Well.unique()[:10])}."))
    if "patterns" not in d:
        msgs.append(("info", "No pattern map: distance is used in every reservoir."))

    st.markdown(f'<div class="eye">{escape(field.upper())} · WATER INJECTION · {m.year}</div><div class="ttl">Injection excess, deficit and {m.year} activity</div>', unsafe_allow_html=True)
    near = {k: m.total(k, near=True) for k in SIDE}
    prod = m.sites_beside(m.pick("Deficit", near=True).index)
    prod = prod[prod.Kind == "producer"].Well.nunique()
    st.markdown(f"""<div class="kpis">
<div class="kpi"><b class="r">{f1(m.total('Deficit'))} <small>mbd</small></b><span>deficit, {f1(near['Deficit'])} beside activity</span></div>
<div class="kpi"><b class="b">{f1(m.total('Excess'))} <small>mbd</small></b><span>excess, {f1(near['Excess'])} beside activity</span></div>
<div class="kpi"><b>{prod}</b><span>new producers beside a deficit</span></div>
<div class="kpi"><b>{len(m.s.drop_duplicates(['Well', 'Activity']))}</b><span>wells and jobs in the {m.year} plan</span></div></div>""", unsafe_allow_html=True)
    for lv, t in msgs:
        if lv == "error":
            st.error(t)

    a, b, c, e = st.tabs(["Slides", "Edit data", "Results", f"Checks ({sum(l != 'error' for l, _ in msgs)})"])
    with a:
        keys = [s.key for s in deck.slides]
        try:
            left = right = st.container(horizontal=True)
        except TypeError:  # older Streamlit
            left, right, _ = st.columns([1.3, 1.2, 2.5])
        spot = left.empty()  # keeps the download button on the left
        with right.popover("Choose slides"):
            chosen = [q for q in keys if st.checkbox(q, True, key="slide_" + q)]
        slides = number_pages([s for s in deck.slides if s.key in chosen])
        if slides:
            name = re.sub(r"[^A-Za-z0-9]+", "_", f"{field}_{m.year}_deficit_and_excess").strip("_") + ".pptx"
            spot.download_button("Download PowerPoint", make_pptx(key + f"{tol}{dist}{field}{cover_date}", tuple(chosen), slides, f"{field} {m.year}: deficit, excess and activity"), name,
                                  "application/vnd.openxmlformats-officedocument.presentationml.presentation", type="primary")
            viewer(slides)
        else:
            st.info("Choose at least one slide.")
    with b:
        st.caption("Change a number, or add a row at the bottom, then press Apply changes. The slides follow. Your original file is not changed.")
        t1, t2, t3 = st.tabs(["Injectors", "Activities", "Action plan"])
        num = st.column_config.NumberColumn
        res_opts = sorted(set(m.reservoirs) | {"Mishrif", "Main Pay", "Upper Shale"} | set(tabs["act"].Reservoir))
        with t1:
            editor("inj", {"Status": st.column_config.SelectboxColumn(options=sorted({"Online", "Offline"} | set(tabs["inj"].Status))), "Reservoir": st.column_config.SelectboxColumn(options=res_opts),
                           "Target": num("Target, bbl/d", format="localized"), "Rate": num("Constrained rate, bbl/d", format="localized"), "X": num(format="%.1f"), "Y": num(format="%.1f")})
        with t2:
            editor("act", {"Reservoir": st.column_config.SelectboxColumn(options=res_opts), "Activity": st.column_config.SelectboxColumn(options=sorted(set(TYPE_ORDER) | set(tabs["act"].Activity))),
                           "Role": st.column_config.SelectboxColumn("Well type", options=["", "Producer", "Injector"]), "Date": st.column_config.DateColumn("Start date", format="DD MMM YYYY"),
                           "X": num(format="%.1f"), "Y": num(format="%.1f"), "Source": st.column_config.TextColumn("Reservoir source")})
        with t3:
            editor("plan", {"From": st.column_config.SelectboxColumn("Water from", options=["", "Deficit", "Excess", "Deficit beside new wells"]),
                            "Date1": st.column_config.DateColumn("Date 1", format="DD MMM YYYY"), "Date2": st.column_config.DateColumn("Date 2", format="DD MMM YYYY")})
    with c:
        w = m.w.copy()
        w["Activity beside"] = [", ".join(f"{short(m.s.Well[j])} {m.s.Activity[j]}" for j in m.sites_of[i]) for i in w.index]
        ar = [dict(Area=x["n"], Reservoir=x["res"], Panels=m.panel_label(m.w.P[x["idx"]]), **{f"{k}, mbd": round(m.area_wells(x, k)[k].sum() / 1e3, 2) for k in ("Deficit", "Excess")}) for x in m.areas]
        ar = pd.DataFrame(ar, columns=["Area", "Reservoir", "Panels", "Deficit, mbd", "Excess, mbd"])
        ws = w.assign(**{"Target, mbd": w.Target / 1e3, "Can take, mbd": w.Rate / 1e3, "Excess, mbd": w.Excess / 1e3, "Deficit, mbd": w.Deficit / 1e3})[
            ["Well", "Reservoir", "P", "Status", "Target, mbd", "Can take, mbd", "Excess, mbd", "Deficit, mbd", "Activity beside"]].rename(columns={"P": "Panel"})
        ss = m.s.assign(**{"Beside deficit": np.where(m.s.ByDeficit, "Yes", ""), "Beside excess": np.where(m.s.ByExcess, "Yes", ""),
                           "Injectors beside": [", ".join(m.w.Well[i] for i in m.inj_of[j]) for j in m.s.index]})[
            ["Well", "Reservoir", "P", "Activity", "First", "Beside deficit", "Beside excess", "Injectors beside"]].rename(columns={"P": "Panel", "First": "Start date"})
        st.download_button("Download all results as Excel", to_xlsx([("Areas", ar), ("Injectors", ws), ("Activities", ss)]), "injection_results.xlsx")
        st.markdown("**Areas with activity beside an excess or a deficit**")
        st.dataframe(ar, hide_index=True)
        st.markdown("**Injectors**")
        pick = st.segmented_control("Show", ["All", "Deficit", "Excess"], default="All", label_visibility="collapsed") or "All"
        q = ws if pick == "All" else ws[ws[f"{pick}, mbd"] > 0].sort_values(f"{pick}, mbd", ascending=False)
        st.dataframe(q, hide_index=True, height=380, column_config={c_: num(format="%.1f") for c_ in ws.columns if c_.endswith("mbd")})
        st.markdown("**Activities**")
        st.dataframe(ss, hide_index=True, height=380, column_config={"Start date": st.column_config.DateColumn(format="DD MMM YYYY")})
    with e:
        if not any(l != "error" for l, _ in msgs):
            st.success("No problems found in the input files.")
        for lv, t in msgs:
            if lv != "error":
                (st.warning if lv == "warn" else st.info)(t)
        st.markdown(f"""**How it is worked out**
- Excess is the well constrained rate minus the target. Deficit is the target minus the rate. Rates on the slides are in mbd, thousand barrels of water per day.
- "Beside" means in the same pattern. A well within {tol:g} m of a pattern edge counts for that pattern too. Where there are no patterns, it means within {dist:g} m in the same reservoir.
- Pump station, line and water supply limits are not in the input files, so they are not checked.""")


if __name__ == "__main__":
    main()
