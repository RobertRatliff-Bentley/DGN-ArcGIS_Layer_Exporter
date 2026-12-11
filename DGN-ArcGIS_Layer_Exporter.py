"""
MicroStation -> ArcGIS Pro Layer (.lyrx) Exporter
=================================================

Converts the elements selected in MicroStation into shapefiles plus ArcGIS
Pro layer files (.lyrx) that carry MicroStation level / color / weight /
line-style symbology.

Run inside MicroStation:  Utilities > Python Manager > load this file, then Run
Run outside (demo):       python DGN-ArcGIS_Layer_Exporter.py
Headless demo export:     python DGN-ArcGIS_Layer_Exporter.py --headless-demo <out_dir>

Single-file edition: everything (GIS writers, MicroStation reader, GUI and the VDOT logo)
is contained in this one script.
"""
from __future__ import annotations

import base64
import datetime
import json
import math
import os
import re
import struct
import sys
import tempfile
import traceback
from collections import Counter, OrderedDict
from dataclasses import dataclass, field


# ===========================================================================
#  GIS WRITERS (shapefile + ArcGIS .lyrx)
# Pure-Python writers for Esri shapefiles and ArcGIS Pro layer files (.lyrx).
#
# No arcpy / GDAL required. Shapefiles are written with UTF-8 attributes (.cpg)
# and an optional .prj. Layer files use the CIM JSON format understood by
# ArcGIS Pro 2.9+ (and 3.x).
# ===========================================================================
# --------------------------------------------------------------------------- #
#  Data model
# --------------------------------------------------------------------------- #
KIND_POINT, KIND_TEXT, KIND_LINE, KIND_POLYGON = "POINT", "TEXT", "LINE", "POLYGON"
KIND_LABEL = {KIND_POINT: "Points", KIND_TEXT: "Text", KIND_LINE: "Lines", KIND_POLYGON: "Polygons"}
# Drawing order inside a group layer (first = top of the table of contents).
KIND_ORDER = [KIND_TEXT, KIND_POINT, KIND_LINE, KIND_POLYGON]

# (name, type, size, decimals) - names must be <= 10 chars for dBase.
FIELDS = [
    ("ELEM_ID", "N", 20, 0),
    ("PARENT_ID", "N", 20, 0),
    ("ELEM_TYPE", "N", 4, 0),
    ("TYPE_NAME", "C", 40, 0),
    ("LEVEL", "C", 100, 0),
    ("COLOR", "N", 11, 0),
    ("RGB_HEX", "C", 7, 0),
    ("WEIGHT", "N", 4, 0),
    ("STYLE", "N", 11, 0),
    ("STYLE_NAME", "C", 64, 0),
    ("CELL_NAME", "C", 64, 0),
    ("TEXT", "C", 254, 0),
    ("ANGLE", "N", 12, 4),          # text rotation, degrees counter-clockwise from east
    ("TXT_HT", "N", 18, 6),         # text height in master units
    ("JUST", "C", 6, 0),            # Left / Center / Right
    ("MODEL", "C", 100, 0),
]
LINE_SEP = " | "                    # multi-line text separator inside the TEXT field
PT_PER_METER = 72 / 0.0254
CAP_TO_EM = 1.4                     # MicroStation text height ~ cap height; Pro font size = em size


@dataclass
class Feature:
    kind: str                       # POINT / TEXT / LINE / POLYGON
    parts: list                     # list of parts; each part = list of (x, y, z)
    attrs: dict = field(default_factory=dict)
    rgb: tuple = (128, 128, 128)


@dataclass
class ExportOptions:
    out_dir: str = ""
    base_name: str = "MicroStation"
    organize: str = "geometry"      # "geometry" | "level"
    output_files: str = "group"     # "group" | "separate" | "both"
    symbology: str = "microstation" # "microstation" | "level" | "single"
    single_rgb: tuple = (0, 112, 255)
    fill_opacity: int = 40          # percent
    label_size: float = 9.0
    show_text_anchors: bool = False
    with_z: bool = False
    white_to_black: bool = True     # draw MicroStation white as black (Pro has a white background)
    text_size_mode: str = "refscale"  # "refscale" (any Pro) | "view" ($view.scale, Pro 3.4+) | "fixed"
    ref_scale: float = 600.0        # map reference scale (1:600 = 1"=50') used by "refscale"
    meters_per_unit: float | None = None  # size of one master unit in meters (set by the source)
    relative_paths: bool = True     # store data paths relative to the .lyrx so the folder can be copied
    prj_wkt: str | None = None


# --------------------------------------------------------------------------- #
#  Helpers
# --------------------------------------------------------------------------- #
def safe_name(text: str, maxlen: int = 60) -> str:
    s = re.sub(r"[^A-Za-z0-9_]+", "_", str(text)).strip("_")
    if not s:
        s = "layer"
    if s[0].isdigit():
        s = "L_" + s
    return s[:maxlen]


def rgb_hex(rgb) -> str:
    return "#{:02X}{:02X}{:02X}".format(*[max(0, min(255, int(c))) for c in rgb[:3]])


def _signed_area(ring) -> float:
    a = 0.0
    for (x1, y1, *_), (x2, y2, *_) in zip(ring, ring[1:]):
        a += x1 * y2 - x2 * y1
    return a / 2.0


def orient_ring(ring, clockwise: bool):
    """Close a ring and orient it (shapefile: outer = clockwise, holes = CCW)."""
    ring = list(ring)
    if len(ring) < 3:
        return None
    if ring[0][:2] != ring[-1][:2]:
        ring.append(ring[0])
    if len(ring) < 4:
        return None
    a = _signed_area(ring)
    if a == 0:
        return None
    if (a > 0) == clockwise:   # positive area = CCW
        ring.reverse()
    return ring


def dedupe(points, tol: float = 1e-9):
    out = []
    for p in points:
        if not out or abs(p[0] - out[-1][0]) > tol or abs(p[1] - out[-1][1]) > tol or abs(p[2] - out[-1][2]) > tol:
            out.append(p)
    return out


# --------------------------------------------------------------------------- #
#  Shapefile writer
# --------------------------------------------------------------------------- #
_SHP_TYPE = {(KIND_POINT, False): 1, (KIND_POINT, True): 11,
             (KIND_LINE, False): 3, (KIND_LINE, True): 13,
             (KIND_POLYGON, False): 5, (KIND_POLYGON, True): 15}


def _geom_kind(kind):
    return KIND_POINT if kind in (KIND_POINT, KIND_TEXT) else kind


def _record_content(stype, gkind, parts, with_z):
    if gkind == KIND_POINT:
        x, y, z = parts[0][0]
        c = struct.pack("<idd", stype, x, y)
        if with_z:
            c += struct.pack("<dd", z, 0.0)
        return c, (x, y, x, y, z, z)
    pts = [p for part in parts for p in part]
    xs, ys, zs = [p[0] for p in pts], [p[1] for p in pts], [p[2] for p in pts]
    box = (min(xs), min(ys), max(xs), max(ys))
    idx, n = [], 0
    for part in parts:
        idx.append(n)
        n += len(part)
    c = struct.pack("<i4d2i", stype, *box, len(parts), len(pts))
    c += struct.pack("<%di" % len(idx), *idx)
    c += b"".join(struct.pack("<2d", p[0], p[1]) for p in pts)
    if with_z:
        c += struct.pack("<2d", min(zs), max(zs)) + struct.pack("<%dd" % len(zs), *zs)
        c += struct.pack("<2d", 0.0, 0.0) + struct.pack("<%dd" % len(zs), *([0.0] * len(zs)))
    return c, box + (min(zs), max(zs))


def _shp_header(stype, length_bytes, bbox):
    return (struct.pack(">7i", 9994, 0, 0, 0, 0, 0, length_bytes // 2)
            + struct.pack("<2i", 1000, stype)
            + struct.pack("<8d", bbox[0], bbox[1], bbox[2], bbox[3], bbox[4], bbox[5], 0.0, 0.0))


def _dbf_value(value, ftype, size, dec=0):
    if ftype == "N":
        try:
            v = float(value)
            s = ("{:.%df}" % dec).format(v) if dec else str(int(v))
            if not math.isfinite(v):
                s = ""
        except (TypeError, ValueError):
            s = ""
        if len(s) > size:
            s = s[:size]
        return s.rjust(size).encode("ascii")
    s = "" if value is None else re.sub(r"[\x00-\x1f]+", " ", str(value))
    b = s.encode("utf-8")[:size]
    b = b.decode("utf-8", "ignore").encode("utf-8")   # never split a multibyte char
    return b.ljust(size, b" ")


def write_dbf(path, attr_rows):
    today = datetime.date.today()
    header_len = 32 + 32 * len(FIELDS) + 1
    record_len = 1 + sum(f[2] for f in FIELDS)
    with open(path, "wb") as fh:
        fh.write(struct.pack("<4BIHH20x", 3, today.year - 1900, today.month, today.day,
                             len(attr_rows), header_len, record_len))
        for name, ftype, size, dec in FIELDS:
            fh.write(struct.pack("<11sc4xBB14x", name.encode("ascii"), ftype.encode("ascii"), size, dec))
        fh.write(b"\r")
        for row in attr_rows:
            fh.write(b" " + b"".join(_dbf_value(row.get(n), t, s, d) for n, t, s, d in FIELDS))
        fh.write(b"\x1a")


def write_shapefile(base_path, kind, features, with_z=False, prj_wkt=None):
    """Write <base_path>.shp/.shx/.dbf/.cpg(/.prj). Returns number of records."""
    gkind = _geom_kind(kind)
    stype = _SHP_TYPE[(gkind, with_z)]
    contents, boxes = [], []
    for f in features:
        c, b = _record_content(stype, gkind, f.parts, with_z)
        contents.append(c)
        boxes.append(b)
    bbox = (min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes),
            max(b[3] for b in boxes), min(b[4] for b in boxes), max(b[5] for b in boxes))

    shp_len = 100 + sum(8 + len(c) for c in contents)
    shx_len = 100 + 8 * len(contents)
    with open(base_path + ".shp", "wb") as shp, open(base_path + ".shx", "wb") as shx:
        shp.write(_shp_header(stype, shp_len, bbox))
        shx.write(_shp_header(stype, shx_len, bbox))
        offset = 100
        for i, c in enumerate(contents, 1):
            shp.write(struct.pack(">2i", i, len(c) // 2) + c)
            shx.write(struct.pack(">2i", offset // 2, len(c) // 2))
            offset += 8 + len(c)
    write_dbf(base_path + ".dbf", [f.attrs for f in features])
    with open(base_path + ".cpg", "w", encoding="ascii") as fh:
        fh.write("UTF-8")
    prj = base_path + ".prj"
    if prj_wkt:
        with open(prj, "w", encoding="utf-8") as fh:
            fh.write(prj_wkt.strip())
    elif os.path.exists(prj):
        os.remove(prj)
    return len(contents)


# --------------------------------------------------------------------------- #
#  CIM (lyrx) builders
# --------------------------------------------------------------------------- #
# MicroStation standard line styles 1-7 (dash, gap, ... in points).
_DASHES = {1: [1.5, 3], 2: [6, 4], 3: [12, 4], 4: [12, 4, 1.5, 4], 5: [3, 3],
           6: [12, 4, 1.5, 4, 1.5, 4], 7: [18, 4, 6, 4]}
_GENERIC_DASH = [8, 4]   # custom style whose definition could not be read


_SWAP_WHITE = False   # set per export from ExportOptions.white_to_black


def _color(rgb, alpha=100):
    if _SWAP_WHITE and min(int(rgb[0]), int(rgb[1]), int(rgb[2])) >= 235:
        rgb = (0, 0, 0)   # MicroStation white (black background) -> black on GIS white background
    return {"type": "CIMRGBColor", "values": [int(rgb[0]), int(rgb[1]), int(rgb[2]), alpha]}


def _stroke(rgb, width, dash=None, alpha=100, offset=0.0):
    # Dashed lines need flat (butt) ends: round caps grow each dash by the line width and close the gaps.
    cap = "Butt" if dash else "Round"
    s = {"type": "CIMSolidStroke", "enable": True, "capStyle": cap, "joinStyle": "Round",
         "lineStyle3D": "Strip", "miterLimit": 10, "width": round(width, 2), "color": _color(rgb, alpha)}
    effects = []
    if abs(offset) >= 0.01:
        effects.append({"type": "CIMGeometricEffectOffset", "method": "Square", "offset": round(offset, 3),
                        "option": "Fast"})
    if dash:
        effects.append({"type": "CIMGeometricEffectDashes", "dashTemplate": [round(v, 3) for v in dash],
                        "lineDashEnding": "NoConstraint", "controlPointEnding": "NoConstraint"})
    if effects:
        s["effects"] = effects
    return s


def dash_template(strokes):
    """[(is_dash, length_pt), ...] -> Pro dash template, None for solid, or "hidden" for all gaps."""
    strokes = [(bool(d), v) for d, v in strokes if v > 0]
    if not any(d for d, _ in strokes):
        return "hidden" if strokes else None
    if all(d for d, _ in strokes):
        return None
    while not strokes[0][0]:                  # Pro templates start with a dash
        strokes.append(strokes.pop(0))
    merged = []
    for is_dash, length in strokes:
        if merged and merged[-1][0] == is_dash:
            merged[-1][1] += length
        else:
            merged.append([is_dash, length])
    if len(merged) % 2:                       # dash ... dash: join the ends into one dash
        merged[0][1] += merged.pop()[1]
    return [max(v, 0.3) for _, v in merged]


def _marker_layer(rgb, ls_marker, conv, alpha=100):
    """Vector marker placed like a MicroStation line-style point symbol."""
    where = ls_marker.get("where")
    offset = round(conv(ls_marker.get("offset", 0.0)), 3)
    if where == "stroke":
        period = conv(ls_marker.get("period", 0.0))
        pos = ls_marker.get("positions") or [0.0]
        if period < 0.5:
            return None
        placement = {"type": "CIMMarkerPlacementAlongLineSameSize", "angleToLine": True,
                     "controlPointPlacement": "NoConstraint", "endings": "Unconstrained",
                     "offsetAlongLine": round(conv(pos[0]), 3),
                     "placementTemplate": [round(period, 3)], "placePerPart": True, "offset": offset}
    elif where == "vertex":
        placement = {"type": "CIMMarkerPlacementOnVertices", "angleToLine": True, "offset": offset,
                     "placeOnControlPoints": False, "placeOnEndPoints": True, "placeOnRegularVertices": True}
    else:
        placement = {"type": "CIMMarkerPlacementAtExtremities", "angleToLine": True, "offset": offset,
                     "extremityPlacement": "JustEnd" if where == "end" else "JustBegin", "offsetAlongLine": 0}
    ring = [[round(5 * math.cos(t * math.pi / 8), 4), round(5 * math.sin(t * math.pi / 8), 4)] for t in range(17)]
    return {"type": "CIMVectorMarker", "enable": True, "anchorPointUnits": "Relative",
            "dominantSizeAxis3D": "Y", "size": 4, "billboardMode3D": "FaceNearPlane",
            "frame": {"xmin": -5, "ymin": -5, "xmax": 5, "ymax": 5},
            "markerGraphics": [{"type": "CIMMarkerGraphic", "geometry": {"rings": [ring]},
                                "symbol": {"type": "CIMPolygonSymbol", "symbolLayers": [_fill(rgb, alpha)]}}],
            "scaleSymbolsProportionally": True, "respectFrame": True, "markerPlacement": placement}


def _line_layers(rgb, width, style, ls, opts, alpha=100):
    """Symbol layers that reproduce a MicroStation line style (strokes, widths and point symbols)."""
    if ls is not None:
        if ls.get("device"):
            conv = lambda v: v * 0.75                                     # noqa: E731 - pixels -> pt
        else:
            conv = lambda v: v * PT_PER_METER / max(float(opts.ref_scale), 1.0)  # noqa: E731
        markers = [m for m in (_marker_layer(rgb, mk, conv, alpha) for mk in ls.get("markers") or []) if m]
        layers = []
        for entry in ls.get("layers") or []:
            offset, pattern = entry[0], entry[1]
            ls_width = entry[2] if len(entry) > 2 else None
            w = max(width, min(conv(ls_width), 72.0)) if ls_width else width
            if isinstance(pattern, int):
                dash = _DASHES.get(pattern)
            else:
                dash = dash_template([(d, conv(v)) for d, v in pattern])
            if dash == "hidden":
                continue
            layers.append(_stroke(rgb, w, dash, alpha, conv(offset)))
        if layers or markers:
            return markers + layers
        return [_stroke(rgb, width, _GENERIC_DASH, alpha)]
    try:
        dash = _DASHES.get(int(style))
    except (TypeError, ValueError):
        dash = None
    return [_stroke(rgb, width, dash, alpha)]


def _fill(rgb, alpha=100):
    return {"type": "CIMSolidFill", "enable": True, "color": _color(rgb, alpha)}


def weight_to_points(weight) -> float:
    try:
        w = int(weight)
    except (TypeError, ValueError):
        w = 0
    w = max(0, min(31, w))
    return 0.6 + 0.6 * w


def make_symbol(kind, rgb, weight=0, style=0, opts: ExportOptions | None = None, ls=None):
    opts = opts or ExportOptions()
    if kind == KIND_LINE:
        sym = {"type": "CIMLineSymbol", "symbolLayers": _line_layers(rgb, weight_to_points(weight), style, ls, opts)}
    elif kind == KIND_POLYGON:
        sym = {"type": "CIMPolygonSymbol",
               "symbolLayers": _line_layers(rgb, weight_to_points(weight), style, ls, opts)
               + [_fill(rgb, max(0, min(100, int(opts.fill_opacity))))]}
    else:
        alpha = 100 if (kind == KIND_POINT or opts.show_text_anchors) else 0
        size = 6 if kind == KIND_POINT else 3
        ring = [[round(5 * math.cos(t * math.pi / 12), 4), round(5 * math.sin(t * math.pi / 12), 4)]
                for t in range(25)]
        sym = {"type": "CIMPointSymbol", "haloSize": 1, "scaleX": 1, "angleAlignment": "Display",
               "symbolLayers": [{
                   "type": "CIMVectorMarker", "enable": True, "anchorPointUnits": "Relative",
                   "dominantSizeAxis3D": "Y", "size": size, "billboardMode3D": "FaceNearPlane",
                   "frame": {"xmin": -5, "ymin": -5, "xmax": 5, "ymax": 5},
                   "markerGraphics": [{
                       "type": "CIMMarkerGraphic", "geometry": {"rings": [ring]},
                       "symbol": {"type": "CIMPolygonSymbol",
                                  "symbolLayers": [_stroke((40, 40, 40), 0.7, None, alpha), _fill(rgb, alpha)]}}],
                   "scaleSymbolsProportionally": True, "respectFrame": True}]}
    return {"type": "CIMSymbolReference", "symbol": sym}


def build_renderer(kind, features, opts: ExportOptions):
    if opts.symbology == "single":
        return {"type": "CIMSimpleRenderer", "patch": "Default",
                "symbol": make_symbol(kind, opts.single_rgb, 1, 0, opts)}

    fields = ["LEVEL"] if opts.symbology == "level" else ["LEVEL", "COLOR", "WEIGHT", "STYLE"]
    classes = OrderedDict()
    for f in features:
        key = tuple(str(f.attrs.get(n, "")) for n in fields)
        if key not in classes:
            classes[key] = f
    cim_classes = []
    for key, f in sorted(classes.items(), key=lambda kv: kv[0]):
        a = f.attrs
        if len(key) == 1:
            label = key[0]
        else:
            label = "{} | color {} | wt {} | style {}".format(key[0], key[1], key[2],
                                                              a.get("STYLE_NAME") or key[3])
        cim_classes.append({
            "type": "CIMUniqueValueClass", "label": label, "patch": "Default", "visible": True,
            "symbol": make_symbol(kind, f.rgb, a.get("WEIGHT", 0), a.get("STYLE", 0), opts, a.get("_ls")),
            "values": [{"type": "CIMUniqueValue", "fieldValues": list(key)}]})
    return {"type": "CIMUniqueValueRenderer", "fields": fields, "fieldDelimiter": ",",
            "defaultLabel": "<all other values>", "useDefaultSymbol": True,
            "defaultSymbol": make_symbol(kind, (130, 130, 130), 0, 0, opts),
            "defaultSymbolPatch": "Default", "polygonSymbolColorTarget": "Fill",
            "groups": [{"type": "CIMUniqueValueGroup", "heading": ", ".join(fields), "classes": cim_classes}]}


def _text_symbol(rgb, size, halign="Left"):
    return {"type": "CIMSymbolReference", "symbol": {
        "type": "CIMTextSymbol", "blockProgression": "TTB", "depth3D": 1, "extrapolateBaselines": True,
        "fontEffects": "Normal", "fontEncoding": "Unicode", "fontFamilyName": "Arial",
        "fontStyleName": "Regular", "fontType": "Unspecified", "haloSize": 1, "height": size,
        "hinting": "Default", "horizontalAlignment": halign, "kerning": True, "letterWidth": 100,
        "ligatures": True, "lineGapType": "ExtraLeading", "textCase": "Normal", "textDirection": "LTR",
        "verticalAlignment": "Center", "verticalGlyphOrientation": "Right", "wordSpacing": 100,
        "billboardMode3D": "FaceNearPlane",
        "symbol": {"type": "CIMPolygonSymbol", "symbolLayers": [_fill(rgb, 100)]}}}


def label_expression(opts: ExportOptions):
    """Arcade label expression: restores line breaks and (optionally) sizes text like MicroStation.

    Only Arcade 1.x functions are used so the expression also runs in ArcGIS Pro 2.x;
    the "view" mode needs $view.scale (ArcGIS Pro 3.4+).
    """
    lines = ["var t = IIf(IsEmpty($feature.TEXT), '', $feature.TEXT);"]
    k = (opts.meters_per_unit or 0) * PT_PER_METER * CAP_TO_EM
    mode = opts.text_size_mode
    if mode in ("view", "refscale") and k > 0:
        lines += [
            "t = Replace(Replace(t, '&', '&amp;'), '<', '&lt;');",
            "t = Replace(t, '{}', TextFormatting.NewLine);".format(LINE_SEP),
            "var h = IIf(IsEmpty($feature.TXT_HT), 0, $feature.TXT_HT);",
        ]
        if mode == "view":
            lines += ["var s = $view.scale;",
                      "if (h <= 0 || IsEmpty(s) || s <= 0) { return t; }",
                      "var pt = h * {:.6f} / s;".format(k),
                      "if (pt < 0.5) { return ''; }"]
        else:
            lines += ["if (h <= 0) { return t; }",
                      "var pt = Max(h * {:.6f}, 0.5);".format(k / max(float(opts.ref_scale), 1.0))]
        lines += ["return \"<FNT size='\" + Text(Min(pt, 1000), '0.##') + \"'>\" + t + '</FNT>';"]
    else:
        lines += ["return Replace(t, '{}', TextFormatting.NewLine);".format(LINE_SEP)]
    return "\n".join(lines)


def build_label_classes(features, opts: ExportOptions):
    """One label class per text color/justification so MicroStation text looks the same."""
    keys = OrderedDict()
    for f in features:
        hexval = f.attrs.get("RGB_HEX") or rgb_hex(f.rgb)
        keys.setdefault((hexval, f.attrs.get("JUST") or "Left"), f.rgb)
    if opts.symbology == "single" or len(keys) > 60:
        rgb = opts.single_rgb if opts.symbology == "single" else (0, 0, 0)
        keys = OrderedDict([((None, None), rgb)])
    expression = label_expression(opts)
    out = []
    for (hexval, just), rgb in keys.items():
        lc = {"type": "CIMLabelClass", "name": "Text {} {}".format(hexval or "default", just or "").strip(),
              "expressionTitle": "Custom", "expression": expression, "expressionEngine": "Arcade",
              "featuresToLabel": "AllVisibleFeatures", "priority": -1, "useCodedValue": True,
              "visibility": True, "iD": -1, "textSymbol": _text_symbol(rgb, opts.label_size, just or "Left"),
              "maplexLabelPlacementProperties": {
                  "type": "CIMMaplexLabelPlacementProperties", "featureType": "Point",
                  "pointPlacementMethod": "CenteredOnPoint", "neverRemoveLabel": True,
                  "canRemoveOverlappingLabel": False, "canStackLabel": False,
                  "canReduceFontSize": False, "canAbbreviateLabel": False, "canTruncateLabel": False,
                  "rotationProperties": {
                      "type": "CIMMaplexRotationProperties", "enable": True, "rotationField": "ANGLE",
                      "rotationType": "Arithmetic", "alignLabelToAngle": True,
                      "alignmentType": "Straight", "perpendicularToAngle": False}},
              "standardLabelPlacementProperties": {
                  "type": "CIMStandardLabelPlacementProperties", "featureType": "Point",
                  "featureWeight": "None", "labelWeight": "High", "numLabelsOption": "OneLabelPerFeature",
                  "pointPlacementMethod": "RotationField", "rotationField": "ANGLE",
                  "rotationType": "Arithmetic", "allowOverlappingLabels": True}}
        clauses = []
        if hexval:
            clauses.append("RGB_HEX = '{}'".format(hexval))
        if just:
            clauses.append("JUST = '{}'".format(just))
        if clauses:
            lc["whereClause"] = " AND ".join(clauses)
        out.append(lc)
    return out


def _base_layer(name, uri):
    return {"name": name, "uRI": uri, "sourceModifiedTime": {"type": "TimeInstant"},
            "expanded": True, "layerType": "Operational", "showLegends": True, "visibility": True,
            "displayCacheType": "Permanent", "maxDisplayCacheAge": 5, "showPopups": True,
            "serviceLayerID": -1, "refreshRate": -1, "refreshRateUnit": "esriTimeUnitsSeconds",
            "blendingMode": "Alpha"}


def build_feature_layer(name, uri, shp_dir, shp_name, kind, features, opts: ExportOptions):
    layer = {"type": "CIMFeatureLayer"}
    layer.update(_base_layer(name, uri))
    layer.update({
        "useSourceMetadata": True,
        "description": "Exported from MicroStation ({} {})".format(len(features), KIND_LABEL[kind].lower()),
        "autoGenerateFeatureTemplates": True, "featureElevationExpression": "0",
        "featureTable": {
            "type": "CIMFeatureTable", "displayField": "TEXT" if kind == KIND_TEXT else "LEVEL",
            "editable": True,
            "dataConnection": {
                "type": "CIMStandardDataConnection",
                "workspaceConnectionString": "DATABASE=" + (
                    ".\\" + os.path.basename(os.path.normpath(shp_dir)) if opts.relative_paths
                    else os.path.realpath(shp_dir)),
                "workspaceFactory": "Shapefile",
                "dataset": shp_name + ".shp",
                "datasetType": "esriDTFeatureClass"},
            "studyAreaSpatialRel": "esriSpatialRelUndefined",
            "searchOrder": "esriSearchOrderSpatial"},
        "htmlPopupEnabled": True, "selectable": True, "featureCacheType": "Session",
        "renderer": build_renderer(kind, features, opts),
        "scaleSymbols": True, "snappable": True,
        "labelVisibility": kind == KIND_TEXT,
    })
    if kind == KIND_TEXT:
        layer["labelClasses"] = build_label_classes(features, opts)
    return layer


def build_group_layer(name, uri, child_uris):
    layer = {"type": "CIMGroupLayer"}
    layer.update(_base_layer(name, uri))
    layer["layers"] = list(child_uris)
    return layer


def write_layer_document(path, top_uris, layer_defs):
    doc = {"type": "CIMLayerDocument", "version": "2.9.0", "build": 32739,
           "layers": list(top_uris), "layerDefinitions": list(layer_defs)}
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(doc, fh, indent=2, ensure_ascii=False)
    return path


# --------------------------------------------------------------------------- #
#  Orchestration
# --------------------------------------------------------------------------- #
def export_features(features, opts: ExportOptions, log=print, progress=None):
    """Group features, write shapefiles + .lyrx files. Returns list of .lyrx paths."""
    if not features:
        raise ValueError("Nothing to export - no convertible geometry was found.")
    global _SWAP_WHITE
    _SWAP_WHITE = bool(opts.white_to_black)
    os.makedirs(opts.out_dir, exist_ok=True)
    data_dir = os.path.join(opts.out_dir, safe_name(opts.base_name) + "_data")
    os.makedirs(data_dir, exist_ok=True)

    groups = OrderedDict()
    for f in features:
        level = f.attrs.get("LEVEL", "") if opts.organize == "level" else ""
        groups.setdefault((f.kind, level), []).append(f)
    ordered = sorted(groups.items(), key=lambda kv: (kv[0][1].lower(), KIND_ORDER.index(kv[0][0])))

    base = safe_name(opts.base_name)
    used, layers = set(), []   # (uri, layer_def, kind)
    for i, ((kind, level), feats) in enumerate(ordered, 1):
        if level:
            display = "{} - {}".format(level, KIND_LABEL[kind])
            shp_name = safe_name("{}_{}_{}".format(base, level, KIND_LABEL[kind]))
        else:
            display = "{} {}".format(opts.base_name, KIND_LABEL[kind])
            shp_name = safe_name("{}_{}".format(base, KIND_LABEL[kind]))
        stem, n = shp_name, 2
        while shp_name.lower() in used:
            shp_name, n = "{}_{}".format(stem, n), n + 1
        used.add(shp_name.lower())
        count = write_shapefile(os.path.join(data_dir, shp_name), kind, feats, opts.with_z, opts.prj_wkt)
        uri = "CIMPATH=map/{}.xml".format(shp_name.lower())
        layers.append((uri, build_feature_layer(display, uri, data_dir, shp_name, kind, feats, opts), kind, shp_name))
        log("  wrote {}.shp  ({} {})".format(shp_name, count, KIND_LABEL[kind].lower()))
        if progress:
            progress(i, len(ordered))

    # Within each level keep text, points, lines, polygons (top -> bottom).
    layers.sort(key=lambda t: KIND_ORDER.index(t[2]))
    written = []
    if opts.output_files in ("group", "both"):
        g_uri = "CIMPATH=map/{}_group.xml".format(base.lower())
        group = build_group_layer(opts.base_name, g_uri, [t[0] for t in layers])
        path = os.path.join(opts.out_dir, base + ".lyrx")
        written.append(write_layer_document(path, [g_uri], [group] + [t[1] for t in layers]))
    if opts.output_files in ("separate", "both"):
        for uri, layer_def, _, shp_name in layers:
            path = os.path.join(opts.out_dir, shp_name + ".lyrx")
            written.append(write_layer_document(path, [uri], [layer_def]))
    for p in written:
        log("  wrote " + os.path.basename(p))
    return written


# ===========================================================================
#  MICROSTATION READER
# Reads the active MicroStation selection set and converts elements into
# GIS features (points, text, lines, polygons) with symbology attributes.
#
# Only usable inside MicroStation's embedded Python. `DemoSource` provides
# sample data so the GUI and writers can be tested outside MicroStation.
# ===========================================================================
IMPORT_ERROR = ""
try:
    # Import order matters: MSPyMstnPlatform types derive from MSPyECObjects types (e.g.
    # XCommandPayloadContext -> IAUIDataContext). Importing it first fails part-way, and every later
    # attempt in the same session then reports "type ... is already registered".
    import MSPyECObjects  # noqa: F401
    from MSPyBentley import WString
    from MSPyBentleyGeom import DPoint3d, DPoint3dArray, DRange3d, IFacetOptions
    from MSPyDgnPlatform import (BaseGCS, ChildElemIter, DgnColorMap, DgnGCS, ElementHandle,
                                 ElementPropertiesGetter, ExposeChildrenReason, ICurvePathQuery,
                                 ITextQueryOptions)
    from MSPyDgnView import SelectionSetManager
    from MSPyMstnPlatform import ISessionMgr, ModelRef, PyCadInputQueue
    try:    # MicroStation 2025+/2026
        from MSPyDgnPlatform import TextPartIdPtrVector
    except ImportError:     # OpenRoads Designer 2025 / MicroStation 2024 platform
        from MSPyDgnPlatform import TextPartIdVector as TextPartIdPtrVector
    IN_MICROSTATION = True
except Exception as _exc:   # noqa: BLE001 - any import failure means "not inside MicroStation"
    IN_MICROSTATION = False
    IMPORT_ERROR = repr(_exc)
    PyCadInputQueue = None

try:
    from MSPyMstnPlatform import PyCommandState
except Exception:   # noqa: BLE001
    PyCommandState = None

try:
    from MSPyDgnPlatform import LineStyleHandle, LineStyleManager, LineStyleParams
except Exception:   # noqa: BLE001 - custom line styles then fall back to a generic dash
    LineStyleHandle = LineStyleManager = LineStyleParams = None


def _const(name, default):
    try:
        import MSPyDgnPlatform as _p
        return int(getattr(_p, name))
    except Exception:  # noqa: BLE001
        return default


STYLEMOD_SCALE = _const("STYLEMOD_SCALE", 0x01)
STYLEMOD_DSCALE = _const("STYLEMOD_DSCALE", 0x02)
STYLEMOD_GSCALE = _const("STYLEMOD_GSCALE", 0x04)
STYLEMOD_SWIDTH = _const("STYLEMOD_SWIDTH", 0x08)
STYLEMOD_EWIDTH = _const("STYLEMOD_EWIDTH", 0x10)
STYLE_BYCELL = 0x7FFFFFFE
PT_PER_PIXEL = 0.75

TYPE_NAMES = {2: "Cell", 3: "Line", 4: "Line String", 6: "Shape", 7: "Text Node", 11: "Curve",
              12: "Complex Chain", 14: "Complex Shape", 15: "Ellipse", 16: "Arc", 17: "Text",
              19: "Solid", 27: "B-spline Curve", 33: "Dimension", 35: "Shared Cell", 37: "Tag",
              105: "Mesh", 106: "Extended"}
TEXT_TYPES = (7, 17)
CELL_TYPES = (2, 35)
BYLEVEL = 0xFFFFFFFF
STYLE_BYLEVEL = 0x7FFFFFFF


class ReadOptions:
    def __init__(self, tolerance=0.01, angle_deg=10.0, global_origin=True, explode_cells=True,
                 closed_as_polygons=True, include_text=True, unsupported_as_points=True, use_gcs=False):
        self.use_gcs = use_gcs          # write coordinates in the DGN GCS units/origin
        self.tolerance = tolerance
        self.angle_deg = angle_deg
        self.global_origin = global_origin
        self.explode_cells = explode_cells
        self.closed_as_polygons = closed_as_polygons
        self.include_text = include_text
        self.unsupported_as_points = unsupported_as_points


def _s(value) -> str:
    try:
        return value.GetWCharCP()
    except Exception:  # noqa: BLE001
        return "" if value is None else str(value)


# --------------------------------------------------------------------------- #
#  MicroStation source
# --------------------------------------------------------------------------- #
class MicroStationSource:
    is_demo = False

    def __init__(self):
        if not IN_MICROSTATION:
            raise RuntimeError("MicroStation Python modules are not available.")
        self._level_cache = {}
        self._color_cache = {}
        self._ls_cache = {}
        self._gcs = None
        self._go = (0.0, 0.0, 0.0)
        self._uor = 1.0
        self._len_scale = 1.0

    # -- context ----------------------------------------------------------- #
    @property
    def model_ref(self):
        try:
            return ISessionMgr.GetActiveDgnModelRef()
        except Exception:  # noqa: BLE001
            return ISessionMgr.ActiveDgnModelRef

    def describe(self):
        mr = self.model_ref
        try:
            fname = _s(mr.GetDgnFile().GetFileName())
        except Exception:  # noqa: BLE001
            fname = "Active design file"
        try:
            mname = _s(mr.GetDgnModel().GetModelName())
        except Exception:  # noqa: BLE001
            mname = "Default"
        return fname, mname

    def _dgn_gcs(self):
        mr = self.model_ref
        for primary in (True, False):
            try:
                g = DgnGCS.FromModel(mr, primary)
            except Exception:  # noqa: BLE001
                g = None
            if g is not None:
                return g
        return None

    def gcs_info(self):
        """Describe the active model's geographic coordinate system.

        Returns a dict: name, wkt (ESRI flavor or None), epsg (int or 0), units, error (str or None).
        """
        info = {"name": None, "wkt": None, "epsg": 0, "units": "", "error": None}
        try:
            gcs = self._dgn_gcs()
            if gcs is None:
                return info
            info["name"] = _s(gcs.GetName()) or "(unnamed)"
            if not gcs.IsValid():
                try:
                    info["error"] = _s(gcs.GetErrorMessage(WString())) or "invalid definition"
                except Exception:  # noqa: BLE001
                    info["error"] = "invalid definition"
                return info
            try:
                disp = _s(gcs.GetDisplayName(WString()))
                if disp:
                    info["name"] = disp
            except Exception:  # noqa: BLE001
                pass
            try:
                info["units"] = _s(gcs.GetUnits(WString()))
            except Exception:  # noqa: BLE001
                pass
            for getter in (lambda: gcs.GetEPSGCode(False), lambda: gcs.GetStoredEPSGCode()):
                try:
                    code = int(getter() or 0)
                    if code > 0:
                        info["epsg"] = code
                        break
                except Exception:  # noqa: BLE001
                    pass
            for flavor in ("ewktFlavorESRI", "ewktFlavorOGC", "ewktFlavorUnknown"):
                try:
                    res = gcs.GetWellKnownText(getattr(BaseGCS.WktFlavor, flavor), False)
                    status, wkt = res if isinstance(res, tuple) else (0, res)
                    wkt = _s(wkt).strip()
                    if status == 0 and wkt.upper().startswith(("PROJCS", "GEOGCS")):
                        info["wkt"] = wkt
                        break
                except Exception as exc:  # noqa: BLE001
                    info["error"] = "WKT: {}".format(exc)
        except Exception as exc:  # noqa: BLE001
            info["error"] = str(exc)
        return info

    def gcs_wkt(self):
        """Return (name, ESRI WKT) of the active model's geographic coordinate system, or (None, None)."""
        i = self.gcs_info()
        return i["name"], i["wkt"]

    def selection_count(self):
        return SelectionSetManager.GetManager().NumSelected()

    # -- selection commands (queued; MicroStation runs them on its next input cycle) -- #
    def start_pick(self):
        # The default command is MicroStation's Element Selection tool; starting it never
        # changes the selection, unlike sending key-ins through the input queue.
        if PyCommandState is not None:
            PyCommandState.StartDefaultCommand()

    def select_all(self):
        PyCadInputQueue.SendKeyin("CHOOSE ALL")

    def clear_selection(self):
        SelectionSetManager.GetManager().EmptyAll()

    def _selected(self):
        mgr = SelectionSetManager.GetManager()
        for i in range(mgr.NumSelected()):
            eh = ElementHandle()
            if mgr.GetElement(i, eh) == 0 and eh.IsValid():
                yield eh

    def selection_summary(self):
        counts = Counter()
        for eh in self._selected():
            counts[(self._type_name(eh), self._level_name(eh, ElementPropertiesGetter(eh).GetLevel()))] += 1
        return [(t, lvl, n) for (t, lvl), n in sorted(counts.items())]

    # -- attribute helpers ------------------------------------------------- #
    def _type_name(self, eh):
        try:
            ws = WString()
            eh.GetHandler().GetTypeName(ws, 100)
            name = _s(ws)
            if name:
                return name
        except Exception:  # noqa: BLE001
            pass
        t = eh.GetElementType()
        return TYPE_NAMES.get(t, "Type {}".format(t))

    def _level(self, eh, level_id):
        mr = eh.GetModelRef() or self.model_ref
        key = (id(mr.GetDgnFile()), level_id)
        if key not in self._level_cache:
            handle = None
            try:
                handle = mr.GetFileLevelCache().GetLevel(level_id)
                if not handle.IsValid():
                    handle = None
            except Exception:  # noqa: BLE001
                pass
            self._level_cache[key] = handle
        return self._level_cache[key]

    def _level_name(self, eh, level_id):
        h = self._level(eh, level_id)
        return h.GetName() if h is not None else "Level {}".format(level_id)

    def _rgb(self, eh, color):
        if color in self._color_cache:
            return self._color_cache[color]
        rgb = None
        try:
            status, icd, _idx, _tc, _book, _name = DgnColorMap.ExtractElementColorInfo(color, eh.GetDgnFile())
            if status == 0:
                rgb = (icd.m_rgb.red, icd.m_rgb.green, icd.m_rgb.blue)
        except Exception:  # noqa: BLE001
            pass
        if rgb is None:
            try:
                c = DgnColorMap.GetForDisplay(self.model_ref).GetColor(int(color) & 0xFF).m_rgb
                rgb = (c.red, c.green, c.blue)
            except Exception:  # noqa: BLE001
                rgb = (128, 128, 128)
        self._color_cache[color] = rgb
        return rgb

    def _attributes(self, eh, parent):
        props = ElementPropertiesGetter(eh)
        level_id = props.GetLevel()
        level = self._level(eh, level_id)
        color, weight = props.GetColor(), props.GetWeight()
        ls_params = None
        try:
            ls_params = LineStyleParams()
            style = props.GetLineStyle(ls_params)
        except Exception:  # noqa: BLE001
            style = props.GetLineStyle()
        by_cell = color == BYLEVEL - 1
        ls_dgn = None
        if level is not None:   # resolve ByLevel symbology
            try:
                if color == BYLEVEL:
                    color = level.GetByLevelColor().GetColor()
                if weight == BYLEVEL:
                    weight = level.GetByLevelWeight()
                if style == STYLE_BYLEVEL:
                    ldef = level.GetByLevelLineStyle()
                    style = ldef.GetStyle()
                    try:
                        if ldef.HasStyleParams():
                            ls_params = ldef.GetStyleParams()
                        ls_dgn = ldef.GetDefinitionFile()
                    except Exception:  # noqa: BLE001
                        pass
            except Exception:  # noqa: BLE001
                pass
        rgb = self._rgb(eh, color)
        if parent and by_cell:
            rgb = parent["_rgb"]
        try:
            model = _s(eh.GetModelRef().GetDgnModel().GetModelName())
        except Exception:  # noqa: BLE001
            model = ""
        if style == STYLE_BYCELL and parent:
            style, style_name, ls = parent["STYLE"], parent["STYLE_NAME"], parent["_ls"]
        else:
            style_name, ls = self._line_style(eh, style, ls_params, ls_dgn)
        return {
            "ELEM_ID": eh.GetElementId(),
            "PARENT_ID": parent["ELEM_ID"] if parent else 0,
            "ELEM_TYPE": eh.GetElementType(),
            "TYPE_NAME": self._type_name(eh),
            "LEVEL": self._level_name(eh, level_id),
            "COLOR": color, "RGB_HEX": rgb_hex(rgb), "WEIGHT": weight if weight != BYLEVEL else 0,
            "STYLE": style, "STYLE_NAME": style_name,
            "CELL_NAME": parent.get("CELL_NAME", "") if parent else "",
            "TEXT": "", "MODEL": model, "_rgb": rgb, "_ls": ls,
        }

    # -- line styles ------------------------------------------------------- #
    def _line_style(self, eh, style, params, ls_dgn=None):
        """Return (name, pattern) for a line style.

        pattern is None for standard styles 0-7, otherwise
        {"device": bool, "layers": [(offset, [(is_dash, length), ...], width), ...],
         "markers": [{"offset", "period", "positions", "where"}, ...]} with
        lengths/offsets/widths in meters (or pixels when device is True). An empty
        layer and marker list means the custom style could not be read.
        """
        try:
            style = int(style)
        except (TypeError, ValueError):
            return "", None
        if 0 <= style <= 7:
            return str(style), None
        if style in (STYLE_BYLEVEL, STYLE_BYCELL):
            return "0", None
        scale = dscale = gscale = 1.0
        width = None
        try:
            mods = int(params.modifiers) if params is not None else 0
            if mods & STYLEMOD_SCALE and params.scale > 0:
                scale = float(params.scale)
            if mods & STYLEMOD_DSCALE and params.dashScale > 0:
                dscale = float(params.dashScale)
            if mods & STYLEMOD_GSCALE and params.gapScale > 0:
                gscale = float(params.gapScale)
            if mods & (STYLEMOD_SWIDTH | STYLEMOD_EWIDTH):
                width = max(float(params.startWidth) if mods & STYLEMOD_SWIDTH else 0.0,
                            float(params.endWidth) if mods & STYLEMOD_EWIDTH else 0.0)
        except Exception:  # noqa: BLE001
            pass
        mr = self.model_ref
        try:
            mr = eh.GetModelRef() or mr
        except Exception:  # noqa: BLE001
            pass
        try:
            dgn = mr.GetDgnFile()
        except Exception:  # noqa: BLE001
            dgn = self.model_ref.GetDgnFile()
        try:
            per_m = float(mr.GetDgnModel().GetModelInfo().GetUorPerMeter()) or 1.0
        except Exception:  # noqa: BLE001
            per_m = 1.0
        try:
            uor_master = float(ModelRef.GetUorPerMaster(mr)) or self._uor
        except Exception:  # noqa: BLE001
            uor_master = self._uor
        key = (id(dgn), id(ls_dgn) if ls_dgn is not None else 0, style, round(scale, 9),
               round(dscale, 9), round(gscale, 9), width, round(per_m, 6))
        if key not in self._ls_cache:
            self._ls_cache[key] = self._read_line_style(dgn, ls_dgn, style, scale, dscale, gscale,
                                                        width, per_m, uor_master)
        return self._ls_cache[key]

    def _read_line_style(self, dgn, ls_dgn, style, scale, dscale, gscale, width, per_m, uor_master):
        name = "Style {}".format(style)
        empty = {"device": False, "layers": [], "markers": []}
        if LineStyleManager is None:
            return name, empty
        handle = None
        for src in [f for f in (ls_dgn, dgn) if f is not None]:
            try:
                name = _s(LineStyleManager.GetNameFromNumber(style, src)) or name
            except Exception:  # noqa: BLE001
                continue
            try:
                handle = LineStyleHandle.GetStyleHandle(name, src)
            except Exception:  # noqa: BLE001
                handle = None
            if handle is not None:
                break
        if handle is None:
            self._ls_log("Line style '{}' ({}): definition not found - using a generic dash".format(name, style))
            return name, empty
        layers, markers, device = [], [], False
        try:
            comp = handle.GetComponent()
            units = int(handle.GetUnitsType())        # 0 master, 1 UOR, 2 device
            device = units == 2
            if device:
                factor = 1.0
            else:
                unit_m = (uor_master if units == 0 else 1.0) / per_m
                factor = unit_m * (handle.GetStyleScale() or 1.0) * scale
            ctx = {"factor": factor, "dscale": dscale, "gscale": gscale, "unknown": set(),
                   "width": None if width is None else width / (1.0 if device else per_m)}
            self._ls_components(comp, 0.0, ctx, layers, markers, 0)
            if ctx["unknown"]:
                self._ls_log("Line style '{}': unsupported component(s) {} skipped".format(
                    name, ", ".join(sorted(ctx["unknown"]))))
        except Exception as ex:  # noqa: BLE001
            self._ls_log("Line style '{}' could not be read ({}) - using a generic dash".format(name, ex))
            layers, markers = [], []
        return name, {"device": device, "layers": layers, "markers": markers}

    def _ls_log(self, msg):
        try:
            getattr(self, "_logf", print)("  ! " + msg)
        except Exception:  # noqa: BLE001
            pass

    @staticmethod
    def _ls_kind(comp):
        for attr, kind in (("GetNumComponents", "compound"), ("GetHardwareStyle", "internal"),
                           ("GetNumSymbols", "linepoint"), ("GetNumStrokes", "linecode"),
                           ("GetUnitScale", "symbol")):
            if hasattr(comp, attr):
                return kind
        try:
            t = str(comp.GetType()).rsplit(".", 1)[-1].lower()
        except Exception:  # noqa: BLE001
            return "unknown"
        return {"ecompound": "compound", "einternal": "internal", "elinepoint": "linepoint",
                "elinecode": "linecode", "epointsymbol": "symbol"}.get(t, t)

    def _strokes(self, comp, ctx):
        f, out, widest = ctx["factor"], [], 0.0
        for i in range(comp.GetNumStrokes()):
            s = comp.GetStroke(i)
            dash = bool(s.IsDash())
            length = float(s.GetLength()) * f * (ctx["dscale"] if dash else ctx["gscale"])
            out.append((dash, length))
            if dash:
                try:
                    if s.HasWidth():
                        w = max(float(s.GetStartWidth()), float(s.GetEndWidth())) * f
                        widest = max(widest, w)
                except Exception:  # noqa: BLE001
                    pass
        return out, widest

    def _ls_components(self, comp, offset, ctx, out, markers, depth):
        if comp is None or depth > 8:
            return
        kind = self._ls_kind(comp)
        if kind == "compound":                                # parallel offset parts
            for i in range(comp.GetNumComponents()):
                self._ls_components(comp.GetComponent(i), offset + comp.GetComponentOffset(i) * ctx["factor"],
                                    ctx, out, markers, depth + 1)
        elif kind == "internal":                              # standard style 0-7
            try:
                out.append((offset, int(comp.GetHardwareStyle()), ctx["width"]))
            except Exception:  # noqa: BLE001
                out.append((offset, 0, ctx["width"]))
        elif kind == "linecode":                              # stroke pattern (dash/gap)
            strokes, widest = self._strokes(comp, ctx)
            w = ctx["width"] if ctx["width"] is not None else (widest or None)
            out.append((offset, strokes, w))
        elif kind == "linepoint":                             # symbols placed along a stroke pattern
            self._ls_symbols(comp, offset, ctx, markers)
        else:
            ctx["unknown"].add(kind)

    def _ls_symbols(self, comp, offset, ctx, markers):
        code = comp.GetLineCode()
        strokes = []
        if code is not None and hasattr(code, "GetNumStrokes"):
            strokes, _ = self._strokes(code, ctx)
        period = sum(v for _, v in strokes)
        starts, pos = [], 0.0
        for _, v in strokes:
            starts.append(pos)
            pos += v
        f = ctx["factor"]
        for i in range(comp.GetNumSymbols()):
            info = comp.GetSymbolInfo(i)
            if info is None or info.GetSymbol() is None:
                continue
            where = str(info.GetSymbolLocation()).rsplit(".", 1)[-1].lower()
            if "unknown" in where:
                continue
            y = offset + float(info.GetYOffset()) * f
            x = float(info.GetXOffset()) * f
            if "stroke" in where or info.IsOnStroke():
                n = int(info.GetStrokeNumber())
                if not strokes or n >= len(strokes) or period <= 0:
                    continue
                at = str(info.GetSymbolStrokeLocation()).rsplit(".", 1)[-1].lower()
                p = starts[n] + (strokes[n][1] if "end" in at else
                                 strokes[n][1] / 2 if "center" in at else 0.0)
                markers.append({"where": "stroke", "offset": y, "period": period,
                                "positions": [(p + x) % period]})
            else:
                markers.append({"where": "vertex" if "vert" in where else
                                "end" if "end" in where else "origin", "offset": y})

    # -- geometry helpers -------------------------------------------------- #
    def _xyz(self, p):
        if self._gcs is not None:
            out = DPoint3d()
            self._gcs.CartesianFromUors(out, p)
            return (out.x, out.y, out.z)
        return ((p.x - self._go[0]) / self._uor, (p.y - self._go[1]) / self._uor, (p.z - self._go[2]) / self._uor)

    def _origin(self, eh):
        p = DPoint3d()
        for fn in ("GetTransformOrigin", "GetSnapOrigin"):
            try:
                getattr(eh.GetDisplayHandler(), fn)(eh, p)
                return self._xyz(p)
            except Exception:  # noqa: BLE001
                continue
        return None

    def _stroke_prim(self, prim):
        pts = DPoint3dArray()
        try:
            prim.AddStrokes(pts, self._facet, True, 0.0, 1.0)
        except Exception:  # noqa: BLE001
            pts = DPoint3dArray()
        if len(pts) == 0:   # last resort: sample by fraction
            for i in range(65):
                p = DPoint3d()
                if prim.FractionToPoint(i / 64.0, p):
                    pts.append(p)
        return [self._xyz(p) for p in pts]

    def _chain(self, cv):
        pts = []
        for i in range(len(cv)):
            prim = cv[i]
            child = prim.GetChildCurveVector()
            pts.extend(self._chain(child) if child is not None else self._stroke_prim(prim))
        return dedupe(pts)

    def _cv_geoms(self, cv, polygons=True):
        """CurveVector -> list of (kind, parts)."""
        out = []
        if cv.IsParityRegion() or cv.IsUnionRegion():
            children = [cv[i].GetChildCurveVector() for i in range(len(cv))]
            children = [c for c in children if c is not None]
            if polygons and cv.IsParityRegion():   # first loop = outer, rest = holes
                rings = []
                for child in children:
                    r = orient_ring(self._chain(child), clockwise=not rings)
                    if r:
                        rings.append(r)
                if rings:
                    out.append((KIND_POLYGON, rings))
            else:
                for child in children:
                    out.extend(self._cv_geoms(child, polygons))
        elif cv.IsClosedPath():
            chain = self._chain(cv)
            ring = orient_ring(chain, clockwise=True) if polygons else None
            out.append((KIND_POLYGON, [ring]) if ring else (KIND_LINE, [chain]))
        elif cv.IsOpenPath():
            out.append((KIND_LINE, [self._chain(cv)]))
        else:   # boundary type "none": independent primitives
            for i in range(len(cv)):
                prim = cv[i]
                child = prim.GetChildCurveVector()
                if child is not None:
                    out.extend(self._cv_geoms(child, polygons))
                else:
                    out.append((KIND_LINE, [dedupe(self._stroke_prim(prim))]))
        return out

    @staticmethod
    def _merge(attrs, geoms):
        """Merge geometry pieces of one element into multipart features."""
        lines = [p for k, parts in geoms if k == KIND_LINE for p in parts if len(p) >= 2]
        points = [p[0] for k, parts in geoms if k == KIND_LINE for p in parts if len(p) == 1]
        rings = [r for k, parts in geoms if k == KIND_POLYGON for r in parts]
        feats = []
        if rings:
            feats.append(Feature(KIND_POLYGON, rings, dict(attrs), attrs["_rgb"]))
        if lines:
            feats.append(Feature(KIND_LINE, lines, dict(attrs), attrs["_rgb"]))
        for pt in points:   # zero-length lines are MicroStation "points"
            feats.append(Feature(KIND_POINT, [[pt]], dict(attrs), attrs["_rgb"]))
        return feats

    def _text_center(self, eh):
        """Center of the element's range = center of the (possibly rotated) text box."""
        try:
            r = DRange3d()
            eh.GetDisplayHandler().CalcElementRange(eh, r, None)
            if not r.IsNull():
                c = [(getattr(r.low, k) + getattr(r.high, k)) / 2 for k in "xyz"]
                return self._xyz(DPoint3d(c[0], c[1], c[2]))
        except Exception:  # noqa: BLE001
            pass
        return None

    @staticmethod
    def _text_props(tb):
        props = {}
        try:
            rm = tb.GetOrientation()
            props["ANGLE"] = round(math.degrees(math.atan2(rm.GetComponentByRowAndColumn(1, 0),
                                                           rm.GetComponentByRowAndColumn(0, 0))), 4)
        except Exception:  # noqa: BLE001
            props["ANGLE"] = 0.0
        try:
            props["_ht_uor"] = abs(tb.GetRunPropertiesForAdd().GetFontSize().y)
        except Exception:  # noqa: BLE001
            props["_ht_uor"] = 0.0
        try:
            j = str(tb.GetParagraphPropertiesForAdd().GetJustification()).split(".")[-1]
            props["JUST"] = "Center" if "Center" in j else "Right" if "Right" in j else "Left"
        except Exception:  # noqa: BLE001
            props["JUST"] = "Left"
        return props

    def _text_features(self, eh, attrs):
        feats = []
        try:
            tq = eh.GetITextQuery()
            ids = TextPartIdPtrVector()
            tq.GetTextPartIds(eh, ITextQueryOptions(), ids)
            center = self._text_center(eh) if len(ids) == 1 else None
            for i in range(len(ids)):
                tb = tq.GetTextPart(eh, ids[i])
                if tb is None:
                    continue
                lines = [" ".join(ln.split()) for ln in re.split(r"[\r\n\u2028\u2029\v]+", _s(tb.ToString()))]
                text = LINE_SEP.join(ln for ln in lines if ln)
                if not text:
                    continue
                props = self._text_props(tb)
                ht = props.pop("_ht_uor") * self._len_scale
                a = dict(attrs, TEXT=text, TXT_HT=round(ht, 6), **props)
                pos = center or self._xyz(tb.GetUserOrigin())
                feats.append(Feature(KIND_TEXT, [[pos]], a, attrs["_rgb"]))
        except Exception:  # noqa: BLE001
            pass
        if not feats:
            o = self._origin(eh)
            if o:
                feats.append(Feature(KIND_TEXT, [[o]], dict(attrs), attrs["_rgb"]))
        return feats
        if not feats:
            o = self._origin(eh)
            if o:
                feats.append(Feature(KIND_TEXT, [[o]], dict(attrs), attrs["_rgb"]))
        return feats

    def _process(self, eh, opts, out, parent=None, depth=0):
        etype = eh.GetElementType()
        attrs = self._attributes(eh, parent)

        if etype in TEXT_TYPES:
            if opts.include_text:
                out.extend(self._text_features(eh, attrs))
            return

        if etype in CELL_TYPES:
            try:
                status, name = eh.GetICellQuery().ExtractName(eh)
                attrs["CELL_NAME"] = _s(name) if int(status) == 0 else ""
            except Exception:  # noqa: BLE001
                pass

        cv = None
        if etype not in CELL_TYPES:
            try:
                cv = ICurvePathQuery.ElementToCurveVector(eh)
            except Exception:  # noqa: BLE001
                cv = None
        if cv is not None and len(cv) > 0:
            feats = self._merge(attrs, self._cv_geoms(cv, opts.closed_as_polygons))
            if feats:
                out.extend(feats)
                return

        if etype in CELL_TYPES and opts.explode_cells and depth < 32:
            before = len(out)
            child = ChildElemIter(eh, ExposeChildrenReason.eQuery)
            while child.IsValid():
                self._process(child, opts, out, attrs, depth + 1)
                child = child.ToNext()
            if len(out) > before:
                return

        if opts.unsupported_as_points or etype in CELL_TYPES:
            o = self._origin(eh)
            if o:
                out.append(Feature(KIND_POINT, [[o]], attrs, attrs["_rgb"]))

    # -- public ------------------------------------------------------------ #
    def read(self, opts: ReadOptions, progress=None, log=print):
        self._logf = log
        self._ls_cache = {}
        mr = self.model_ref
        try:
            self._uor = ModelRef.GetUorPerMaster(mr) or 1.0
        except Exception:  # noqa: BLE001
            self._uor = 1.0
            log("  ! could not read units; coordinates are in UORs")
        self.meters_per_unit = None
        try:
            per_m = mr.GetDgnModel().GetModelInfo().GetUorPerMeter()
            if per_m:
                self.meters_per_unit = self._uor / per_m
        except Exception:  # noqa: BLE001
            log("  ! could not read the master unit size; text will use a fixed label size")
        self._go = (0.0, 0.0, 0.0)
        if opts.global_origin:
            try:
                go = mr.GetDgnModel().GetModelInfo().GetGlobalOrigin()
                self._go = (go.x, go.y, go.z)
            except Exception:  # noqa: BLE001
                log("  ! could not read the global origin")
        self._gcs = None
        self._len_scale = 1.0 / self._uor
        if opts.use_gcs:
            gcs = self._dgn_gcs()
            if gcs is not None and gcs.IsValid():
                try:
                    probe = DPoint3d()
                    gcs.CartesianFromUors(probe, DPoint3d(0, 0, 0))
                    upm = gcs.UnitsFromMeters()             # GCS units per meter
                    per_m = mr.GetDgnModel().GetModelInfo().GetUorPerMeter()
                    self._gcs = gcs
                    if upm and per_m:
                        self._len_scale = upm / per_m
                        self.meters_per_unit = 1.0 / upm
                    log("  Coordinates converted to the DGN coordinate system ({})".format(_s(gcs.GetName())))
                except Exception as exc:  # noqa: BLE001
                    log("  ! could not convert to the DGN coordinate system: {}".format(exc))
        self._facet = IFacetOptions.CreateForCurves()
        self._facet.SetChordTolerance(max(opts.tolerance, 1e-6) * self._uor)
        self._facet.SetAngleTolerance(math.radians(max(opts.angle_deg, 0.5)))

        handles = list(self._selected())
        features, failed = [], 0
        for i, eh in enumerate(handles, 1):
            try:
                self._process(eh, opts, features)
            except Exception as exc:  # noqa: BLE001
                failed += 1
                log("  ! element {} skipped: {}".format(eh.GetElementId(), exc))
            if progress and (i % 25 == 0 or i == len(handles)):
                progress(i, len(handles))
        if failed:
            log("  {} element(s) could not be converted".format(failed))
        for f in features:
            f.attrs.pop("_rgb", None)
        return features


# --------------------------------------------------------------------------- #
#  Demo source (outside MicroStation)
# --------------------------------------------------------------------------- #
class DemoSource:
    """Synthetic drawing so the tool can be tried and tested without MicroStation."""
    is_demo = True

    def describe(self):
        return "Demo drawing (MicroStation not detected)", "Default"

    def gcs_wkt(self):
        return None, None

    def gcs_info(self):
        return {"name": None, "wkt": None, "epsg": 0, "units": "", "error": None}

    _selected_all = True

    def selection_count(self):
        return 9 if self._selected_all else 0

    def selection_summary(self):
        if not self._selected_all:
            return []
        return [("Arc", "Utilities", 1), ("Line String", "Roads", 2), ("Shape", "Parcels", 2),
                ("Cell", "Utilities", 2), ("Text", "Annotation", 2)]

    def start_pick(self):
        pass

    def select_all(self):
        self._selected_all = True

    def clear_selection(self):
        self._selected_all = False

    def read(self, opts: ReadOptions, progress=None, log=print):
        x0, y0 = 2_100_000.0, 650_000.0

        def a(eid, tname, etype, level, color, rgb, weight=0, style=0, **kw):
            d = {"ELEM_ID": eid, "PARENT_ID": 0, "ELEM_TYPE": etype, "TYPE_NAME": tname, "LEVEL": level,
                 "COLOR": color, "RGB_HEX": rgb_hex(rgb), "WEIGHT": weight, "STYLE": style,
                 "STYLE_NAME": str(style),
                 "CELL_NAME": "", "TEXT": "", "ANGLE": 0.0, "TXT_HT": 0.0, "JUST": "", "MODEL": "Default"}
            d.update(kw)
            return d

        P = lambda x, y, z=0.0: (x0 + x, y0 + y, z)  # noqa: E731
        arc = [P(300 + 40 * math.cos(t / 16 * math.pi), 200 + 40 * math.sin(t / 16 * math.pi)) for t in range(17)]
        outer = orient_ring([P(0, 0), P(120, 0), P(120, 80), P(0, 80)], True)
        hole = orient_ring([P(40, 20), P(80, 20), P(80, 50), P(40, 50)], False)
        feats = [
            Feature(KIND_LINE, [[P(-50, 100, 10), P(400, 110, 12), P(600, 180, 15)]],
                    a(1001, "Line String", 4, "Roads", 3, (255, 0, 0), 4), (255, 0, 0)),
            Feature(KIND_LINE, [[P(-50, 130), P(400, 140), P(600, 210)]],
                    a(1002, "Line String", 4, "Roads", 4, (255, 255, 0), 1, 2), (255, 255, 0)),
            Feature(KIND_LINE, [[P(-50, 60), P(600, 60)]],
                    a(1010, "Line String", 4, "Roads", 0, (255, 255, 255), 1, 1006, STYLE_NAME="{ Edge of Pavement }",
                      _ls={"device": False, "layers": [(0.0, [(True, 3.048), (False, 1.524)], 0.15),
                                                       (0.6096, [(False, 0.762), (True, 1.524), (False, 2.286)])],
                           "markers": [{"where": "stroke", "offset": 0.0, "period": 4.572, "positions": [3.81]}]}),
                    (255, 255, 255)),
            Feature(KIND_LINE, [arc], a(1003, "Arc", 16, "Utilities", 2, (0, 255, 0), 2, 4), (0, 255, 0)),
            Feature(KIND_POLYGON, [outer, hole], a(1004, "Shape", 6, "Parcels", 1, (0, 0, 255), 1), (0, 0, 255)),
            Feature(KIND_POLYGON, [orient_ring([P(150, 0), P(260, 0), P(260, 80), P(150, 80)], True)],
                    a(1005, "Shape", 6, "Parcels", 5, (255, 0, 255), 2), (255, 0, 255)),
            Feature(KIND_POINT, [[P(200, 120)]], a(1006, "Cell", 2, "Utilities", 2, (0, 255, 0), CELL_NAME="MH"), (0, 255, 0)),
            Feature(KIND_POINT, [[P(350, 125)]], a(1007, "Cell", 2, "Utilities", 2, (0, 255, 0), CELL_NAME="MH"), (0, 255, 0)),
            Feature(KIND_TEXT, [[P(20, 90)]], a(1008, "Text", 17, "Annotation", 0, (255, 255, 255), TEXT="PARCEL 12A",
                                                 TXT_HT=5.0, JUST="Center"), (255, 255, 255)),
            Feature(KIND_TEXT, [[P(100, 150)]], a(1009, "Text", 17, "Annotation", 3, (255, 0, 0),
                                                  TEXT="MAIN STREET" + LINE_SEP + "ROUTE 29", ANGLE=8.5,
                                                  TXT_HT=8.0, JUST="Left"), (255, 0, 0)),
        ]
        self.meters_per_unit = 1200 / 3937
        if not opts.include_text:
            feats = [f for f in feats if f.kind != KIND_TEXT]
        if progress:
            progress(1, 1)
        return feats


# ===========================================================================
#  APPLICATION / GUI
#
# ===========================================================================
APP_TITLE = "DGN → ArcGIS Layer Exporter"
APP_AUTHOR = "Robert Ratliff"
BUILD_DATE = "2026-12-11"
APP_CREDIT = "Created by {}  ·  Build {}".format(APP_AUTHOR, BUILD_DATE)


def _wkt_from_epsg(code: str):
    from pyproj import CRS
    return CRS.from_epsg(int(code)).to_wkt("WKT1_ESRI")


def run_export(source, read_opts: ReadOptions, exp_opts: ExportOptions, log=print, progress=None):
    log("Reading selection...")
    feats = source.read(read_opts, progress=lambda i, n: progress and progress(i, n, "Reading"), log=log)
    counts = {}
    for f in feats:
        counts[f.kind] = counts.get(f.kind, 0) + 1
    log("  " + (", ".join("{} {}".format(n, KIND_LABEL[k].lower()) for k, n in counts.items()) or "no features"))
    log("Writing GIS files...")
    exp_opts.meters_per_unit = getattr(source, "meters_per_unit", None)
    return export_features(feats, exp_opts, log=log,
                              progress=lambda i, n: progress and progress(i, n, "Writing"))


# =========================================================================== #
#  GUI
# =========================================================================== #
# PySide6 isn't part of every Bentley Python install (e.g. OpenRoads Designer). Besides the Bentley
# site-packages, look in a per-user library folder that Install.cmd or the prompt below fills.
QT_PACKAGES = ["PySide6-Essentials==6.10.2", "pyproj==3.8.0"]
PYLIB = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "MstnToLyrx", "pylib")


def _bentley_python_exe():
    for p in (os.path.join(sys.base_prefix, "python.exe"), os.path.join(sys.exec_prefix, "python.exe"),
              r"C:\ProgramData\Bentley\PowerPlatformPython\python\python.exe"):
        if os.path.isfile(p) and "python" in os.path.basename(p).lower():
            return p
    return None


def _msgbox(text, title, flags):
    import ctypes
    return ctypes.windll.user32.MessageBoxW(None, text, title, flags | 0x40000)   # MB_TOPMOST


def _pip_install_qt():
    """Install PySide6 + pyproj into PYLIB with Bentley's pip. Returns (ok, message)."""
    import subprocess
    exe = _bentley_python_exe()
    if not exe:
        return False, "Bentley Python (python.exe) was not found."
    os.makedirs(PYLIB, exist_ok=True)
    cmd = [exe, "-m", "pip", "install", "--disable-pip-version-check", "--upgrade",
           "--target", PYLIB] + QT_PACKAGES
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=900,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception as exc:  # noqa: BLE001
        return False, repr(exc)
    return r.returncode == 0, (r.stdout + r.stderr)[-1500:]


def _try_pyside():
    try:
        from PySide6 import QtCore, QtGui, QtWidgets
        return (QtCore, QtGui, QtWidgets), None
    except ImportError as exc:
        for m in [m for m in sys.modules if m.split(".")[0] in ("PySide6", "shiboken6")]:
            sys.modules.pop(m, None)        # drop a half-imported package before retrying
        return None, exc


def _import_qt():
    qt, exc = _try_pyside()
    if qt:
        return qt
    errors = ["PySide6: {}".format(exc)]
    missing = isinstance(exc, ModuleNotFoundError) and (exc.name or "").split(".")[0] in ("PySide6", "shiboken6")
    if missing and sys.platform == "win32" and _msgbox(
            "PySide6 (the Qt library this tool's window uses) is not installed in this computer's "
            "Bentley Python.\n\nInstall it now for your Windows user? No administrator rights are "
            "needed. About 80 MB is downloaded from pypi.org into:\n{}\n\nOpenRoads / MicroStation "
            "may stop responding for a minute or two while it installs.\n\n"
            "(No internet access? Run Install.cmd from the setup package instead; it installs "
            "PySide6 offline.)".format(PYLIB), APP_TITLE, 0x04 | 0x20) == 6:     # Yes/No, IDYES
        ok, out = _pip_install_qt()
        if ok:
            if PYLIB not in sys.path:
                sys.path.append(PYLIB)
            import importlib
            importlib.invalidate_caches()
            qt, exc = _try_pyside()
            if qt:
                return qt
            errors.append("PySide6 after install: {}".format(exc))
        else:
            _msgbox("PySide6 could not be installed:\n\n" + out, APP_TITLE, 0x10)
            errors.append("pip: " + out.strip().splitlines()[-1] if out.strip() else "pip failed")
    try:
        from PyQt6 import QtCore, QtGui, QtWidgets
        return QtCore, QtGui, QtWidgets
    except ImportError as exc2:
        errors.append("PyQt6: {}".format(exc2))
    raise ImportError("This tool needs PySide6. Run Install.cmd from the setup package, or run:\n"
                      '  "{}" -m pip install --target "{}" {}\n\nDetails:\n  {}'.format(
                          _bentley_python_exe() or "python.exe", PYLIB, " ".join(QT_PACKAGES),
                          "\n  ".join(errors)))


if os.path.isdir(PYLIB) and PYLIB not in sys.path:
    sys.path.append(PYLIB)      # after Bentley's site-packages, so an existing PySide6 there wins
QtCore, QtGui, QtWidgets = _import_qt()
Qt = QtCore.Qt

# VDOT brand colors (Graphic Standards Manual): VDOT Blue PMS 286 #005DAA, VDOT Orange PMS 172 #F47735.
VDOT_BLUE, VDOT_ORANGE = "#005DAA", "#F47735"
_VDOT_LOGO_PNG = (
    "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"
)

THEMES = {
    "dark": dict(bg="#08162a", card="#0f2340", border="#1d3a63", text="#e8eef7", muted="#8ea4c2",
                 input="#132b4d", accent="#2f86d6", accent2=VDOT_BLUE, orange=VDOT_ORANGE, orange2="#d9601f",
                 head1=VDOT_BLUE, head2="#003a6e", hover="#1a3760", ok="#3ecf8e", err="#ff6b6b"),
    "light": dict(bg="#f1f5fa", card="#ffffff", border="#d3dfec", text="#0f2a46", muted="#5d728d",
                  input="#f5f8fc", accent=VDOT_BLUE, accent2="#00467f", orange=VDOT_ORANGE, orange2="#d9601f",
                  head1=VDOT_BLUE, head2="#003a6e", hover="#e5eef8", ok="#16a36a", err="#d64545"),
}


_CHEVRON = ('<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 12 12">'
            '<path d="{d}" fill="none" stroke="{c}" stroke-width="1.8" stroke-linecap="round" '
            'stroke-linejoin="round"/></svg>')


def _arrow_files(t):
    """Write themed chevron SVGs (QSS can only load images from files) and return their paths."""
    folder = os.path.join(tempfile.gettempdir(), "mstn_to_lyrx_ui")
    os.makedirs(folder, exist_ok=True)
    paths = []
    for name, d, color in (("down", "M2.5 4.5 6 8l3.5-3.5", t["muted"]), ("up", "M2.5 7.5 6 4l3.5 3.5", t["accent"]),
                           ("off", "M2.5 4.5 6 8l3.5-3.5", t["border"])):
        p = os.path.join(folder, "{}_{}.svg".format(name, color.lstrip("#")))
        if not os.path.exists(p):
            with open(p, "w", encoding="utf-8") as fh:
                fh.write(_CHEVRON.format(d=d, c=color))
        paths.append(p.replace("\\", "/"))
    return paths


COLOR_PALETTE = [
    ("Blue", (0, 112, 255)), ("Red", (230, 0, 0)), ("Green", (56, 168, 0)),
    ("Yellow", (255, 255, 0)), ("Orange", (255, 128, 0)), ("Purple", (132, 0, 168)),
    ("Magenta", (255, 0, 197)), ("Cyan", (0, 197, 255)), ("Brown", (137, 90, 68)),
    ("Dark green", (38, 115, 0)), ("Navy", (0, 38, 115)), ("Gray", (130, 130, 130)),
    ("Black", (0, 0, 0)), ("White", (255, 255, 255)),
]

REF_SCALES = [
    ("1\" = 10'  (1:120)", 120), ("1\" = 20'  (1:240)", 240), ("1\" = 30'  (1:360)", 360),
    ("1\" = 40'  (1:480)", 480), ("1\" = 50'  (1:600)", 600), ("1\" = 60'  (1:720)", 720),
    ("1\" = 100'  (1:1,200)", 1200), ("1\" = 200'  (1:2,400)", 2400), ("1\" = 400'  (1:4,800)", 4800),
    ("1\" = 500'  (1:6,000)", 6000), ("1\" = 1000'  (1:12,000)", 12000), ("1\" = 2000'  (1:24,000)", 24000),
    ("1:500", 500), ("1:1,000", 1000), ("1:2,500", 2500), ("1:5,000", 5000), ("1:10,000", 10000),
]


LABEL_SIZES = [6, 7, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72]

EPSG_PRESETS = [
    (2283, "NAD83 / Virginia North (ftUS)"), (2284, "NAD83 / Virginia South (ftUS)"),
    (2924, "NAD83(HARN) / Virginia North (ftUS)"), (2925, "NAD83(HARN) / Virginia South (ftUS)"),
    (6593, "NAD83(2011) / Virginia North (ftUS)"), (6595, "NAD83(2011) / Virginia South (ftUS)"),
    (3968, "NAD83 / Virginia Lambert (m)"), (32147, "NAD83 / Virginia South (m)"),
    (32146, "NAD83 / Virginia North (m)"), (26917, "NAD83 / UTM zone 17N"),
    (26918, "NAD83 / UTM zone 18N"), (4269, "NAD83 geographic"), (4326, "WGS 84 geographic"),
    (3857, "WGS 84 / Web Mercator"),
]

TOLERANCES = [
    ("Very fine  (0.001)", 0.001), ("Fine  (0.005)", 0.005), ("Standard  (0.01)", 0.01),
    ("Medium  (0.05)", 0.05), ("Coarse  (0.1)", 0.1), ("Very coarse  (0.5)", 0.5), ("Rough  (1.0)", 1.0),
]


def _swatch_icon(rgb, size=18):
    pm = QtGui.QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    p = QtGui.QPainter(pm)
    p.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing)
    p.setPen(QtGui.QPen(QtGui.QColor(128, 128, 128), 1))
    p.setBrush(QtGui.QColor(*rgb))
    p.drawRoundedRect(QtCore.QRectF(1.5, 1.5, size - 3, size - 3), 4, 4)
    p.end()
    return QtGui.QIcon(pm)


class ModernCombo(QtWidgets.QComboBox):
    """Combo box whose popup is a frameless, rounded list with padded items."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setView(QtWidgets.QListView())
        self.setItemDelegate(QtWidgets.QStyledItemDelegate(self))   # lets QSS ::item rules apply
        self.setMaxVisibleItems(12)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setSizeAdjustPolicy(QtWidgets.QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        popup = self.view().window()
        popup.setWindowFlags(Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint
                             | Qt.WindowType.NoDropShadowWindowHint)
        popup.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)

    def showPopup(self):
        super().showPopup()
        popup = self.view().window()
        below = self.mapToGlobal(QtCore.QPoint(0, self.height() + 4))
        popup.setGeometry(below.x(), below.y(), max(self.width(), popup.width()), popup.height())

    def wheelEvent(self, event):   # don't change values while scrolling the settings panel
        if self.hasFocus():
            super().wheelEvent(event)
        else:
            event.ignore()


def stylesheet(t, arrows):
    return f"""
    QWidget {{ background:{t['bg']}; color:{t['text']}; font-family:'Segoe UI'; font-size:10pt; }}
    QFrame#card {{ background:{t['card']}; border:1px solid {t['border']}; border-radius:14px; }}
    QFrame#card QLabel, QFrame#card QCheckBox, QFrame#card QRadioButton {{ background:transparent; }}
    QFrame#header {{ border-radius:14px; border-bottom:4px solid {t['orange']};
                     background:qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 {t['head1']}, stop:1 {t['head2']}); }}
    QFrame#header QLabel {{ background:transparent; color:white; }}
    QFrame#header QLabel#logo {{ background:white; border-radius:10px; padding:8px 12px; }}
    QLabel#title {{ font-size:17pt; font-weight:600; }}
    QLabel#subtitle {{ color:rgba(255,255,255,0.85); }}
    QLabel#credit {{ color:rgba(255,255,255,0.75); font-size:8.5pt; font-style:italic; }}
    QLabel#badge {{ background:rgba(255,255,255,0.18); border-radius:10px; padding:3px 10px; font-weight:600; }}
    QLabel#cardTitle {{ font-size:11pt; font-weight:600; }}
    QLabel#muted {{ color:{t['muted']}; }}
    QLabel#bigNumber {{ font-size:30pt; font-weight:700; color:{t['accent']}; }}
    QLabel#bigNumber:disabled {{ color:{t['muted']}; }}
    QLabel#pickCount {{ font-size:13pt; font-weight:700; color:{t['accent']}; padding:0 6px; }}
    QLabel#hint {{ background:{t['input']}; border:1px dashed {t['accent']}; border-radius:10px;
        padding:10px 12px; color:{t['text']}; }}
    QPushButton:disabled {{ color:{t['muted']}; background:{t['bg']}; }}
    QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox {{ background:{t['input']}; border:1px solid {t['border']};
        border-radius:8px; padding:6px 8px; selection-background-color:{t['accent']}; }}
    QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus {{ border:1px solid {t['accent']}; }}
    QAbstractSpinBox::up-button, QAbstractSpinBox::down-button {{ width:0; border:none; }}
    QComboBox {{ padding:7px 34px 7px 12px; min-height:20px; combobox-popup:0; }}
    QComboBox:hover {{ background:{t['hover']}; border:1px solid {t['accent']}; }}
    QComboBox:on {{ border:1px solid {t['accent']}; border-bottom-left-radius:8px; }}
    QComboBox:disabled {{ color:{t['muted']}; background:{t['bg']}; }}
    QComboBox::drop-down {{ subcontrol-origin:padding; subcontrol-position:center right; width:30px;
        border:none; border-left:1px solid {t['border']}; margin:6px 0; }}
    QComboBox::down-arrow {{ image:url({arrows[0]}); width:12px; height:12px; }}
    QComboBox::down-arrow:on {{ image:url({arrows[1]}); }}
    QComboBox::down-arrow:disabled {{ image:url({arrows[2]}); }}
    QComboBox QAbstractItemView {{ background:{t['card']}; color:{t['text']}; border:1px solid {t['border']};
        border-radius:10px; padding:6px; outline:0; }}
    QComboBox QAbstractItemView::item {{ min-height:32px; padding:0 12px; border-radius:7px; margin:1px 0; }}
    QComboBox QAbstractItemView::item:hover {{ background:{t['hover']}; color:{t['text']}; }}
    QComboBox QAbstractItemView::item:selected {{ background:{t['accent']}; color:white; }}
    QPushButton, QToolButton {{ background:{t['input']}; border:1px solid {t['border']}; border-radius:8px;
        padding:7px 14px; }}
    QPushButton:hover, QToolButton:hover {{ background:{t['hover']}; }}
    QPushButton#accent {{ background:qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 {t['orange']}, stop:1 {t['orange2']});
        color:white; border:none; font-weight:600; font-size:11pt; padding:10px 26px; }}
    QPushButton#accent:hover {{ background:{t['orange']}; }}
    QPushButton#select {{ background:qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 {t['accent']}, stop:1 {t['accent2']});
        color:white; border:none; font-weight:600; padding:8px 18px; }}
    QPushButton#select:hover {{ background:{t['accent']}; }}
    QPushButton#accent:disabled {{ background:{t['border']}; color:{t['muted']}; }}
    QPushButton#ghost {{ background:rgba(255,255,255,0.15); color:white; border:none; }}
    QTableWidget {{ background:{t['card']}; border:none; gridline-color:transparent;
        alternate-background-color:{t['input']}; }}
    QHeaderView::section {{ background:{t['card']}; color:{t['muted']}; border:none;
        border-bottom:1px solid {t['border']}; padding:6px; font-weight:600; }}
    QTableWidget::item:selected {{ background:{t['accent']}; color:white; }}
    QCheckBox::indicator {{ width:16px; height:16px; border-radius:4px; border:1px solid {t['border']};
        background:{t['input']}; }}
    QCheckBox::indicator:checked {{ background:{t['accent']}; border:1px solid {t['accent']}; }}
    QSlider::groove:horizontal {{ height:6px; background:{t['border']}; border-radius:3px; }}
    QSlider::sub-page:horizontal {{ background:{t['accent']}; border-radius:3px; }}
    QSlider::handle:horizontal {{ background:white; border:2px solid {t['accent']}; width:14px; margin:-6px 0;
        border-radius:9px; }}
    QProgressBar {{ background:{t['input']}; border:none; border-radius:5px; height:10px; text-align:center;
        color:transparent; }}
    QProgressBar::chunk {{ border-radius:5px; background:qlineargradient(x1:0,y1:0,x2:1,y2:0,
        stop:0 {t['accent']}, stop:1 {t['orange']}); }}
    QPlainTextEdit {{ background:{t['input']}; border:1px solid {t['border']}; border-radius:10px;
        font-family:'Cascadia Mono','Consolas'; font-size:9pt; padding:6px; }}
    QScrollArea {{ border:none; }}
    QScrollBar:vertical {{ background:transparent; width:10px; }}
    QScrollBar::handle:vertical {{ background:{t['border']}; border-radius:5px; min-height:30px; }}
    QScrollBar::add-line, QScrollBar::sub-line {{ height:0; }}
    QToolTip {{ background:{t['card']}; color:{t['text']}; border:1px solid {t['border']}; padding:4px; }}
    """


class Card(QtWidgets.QFrame):
    def __init__(self, title, subtitle=None):
        super().__init__()
        self.setObjectName("card")
        shadow = QtWidgets.QGraphicsDropShadowEffect(self, blurRadius=24, xOffset=0, yOffset=4)
        shadow.setColor(QtGui.QColor(0, 0, 0, 50))
        self.setGraphicsEffect(shadow)
        self.lay = QtWidgets.QVBoxLayout(self)
        self.lay.setContentsMargins(18, 16, 18, 18)
        self.lay.setSpacing(10)
        t = QtWidgets.QLabel(title)
        t.setObjectName("cardTitle")
        self.lay.addWidget(t)
        if subtitle:
            s = QtWidgets.QLabel(subtitle)
            s.setObjectName("muted")
            s.setWordWrap(True)
            self.lay.addWidget(s)

    def form(self):
        f = QtWidgets.QFormLayout()
        f.setLabelAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        f.setHorizontalSpacing(14)
        f.setVerticalSpacing(10)
        self.lay.addLayout(f)
        return f


class SelectBar(QtWidgets.QWidget):
    """Small always-on-top bar shown while the main window is hidden for picking in the drawing."""

    def __init__(self, on_done):
        flags = (Qt.WindowType.Tool | Qt.WindowType.FramelessWindowHint | Qt.WindowType.WindowStaysOnTopHint)
        super().__init__(None, flags)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        frame = QtWidgets.QFrame(objectName="card")
        outer = QtWidgets.QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(frame)
        lay = QtWidgets.QHBoxLayout(frame)
        lay.setContentsMargins(16, 10, 10, 10)
        lay.setSpacing(12)
        tv = QtWidgets.QVBoxLayout()
        tv.setSpacing(0)
        tv.addWidget(QtWidgets.QLabel("Select elements in the drawing", objectName="cardTitle"))
        tv.addWidget(QtWidgets.QLabel("Click, Ctrl+click to add/remove, or drag a box", objectName="muted"))
        lay.addLayout(tv)
        self.count = QtWidgets.QLabel("0 selected", objectName="pickCount")
        lay.addWidget(self.count)
        done = QtWidgets.QPushButton("Done", objectName="select", clicked=on_done)
        done.setCursor(Qt.CursorShape.PointingHandCursor)
        done.setDefault(True)
        lay.addWidget(done)
        QtGui.QShortcut(QtGui.QKeySequence("Esc"), self, activated=on_done)
        self._drag = None

    def set_count(self, n):
        self.count.setText("{:,} selected".format(n))

    def place(self, screen):
        self.adjustSize()
        g = screen.availableGeometry()
        self.move(g.center().x() - self.width() // 2, g.top() + 12)

    # let the frameless bar be dragged out of the way
    def mousePressEvent(self, e):
        self._drag = e.globalPosition().toPoint() - self.frameGeometry().topLeft()

    def mouseMoveEvent(self, e):
        if self._drag is not None:
            self.move(e.globalPosition().toPoint() - self._drag)

    def mouseReleaseEvent(self, e):
        self._drag = None


class ExporterWindow(QtWidgets.QMainWindow):
    def __init__(self, source):
        super().__init__()
        self.source = source
        self.pump = None                      # MicroStation message pump timer
        self.settings = QtCore.QSettings("MstnToLyrx", "Exporter")
        self.theme = self.settings.value("theme", "dark")
        self.single_rgb = (0, 112, 255)
        self._last_count = -1
        self._last_outputs = []
        self._busy = False
        self.pick_bar = None

        self.setWindowTitle("{}  —  {}".format(APP_TITLE, APP_CREDIT))
        self.resize(1120, 780)
        self.setMinimumSize(940, 640)
        self._build_ui()
        self._load_settings()
        self._apply_theme()
        self.refresh_selection()

        self.poll = QtCore.QTimer(self, interval=1000, timeout=self._poll_selection)
        self.poll.start()

    # ---------------------------------------------------------------- UI --
    def _build_ui(self):
        root = QtWidgets.QWidget()
        self.setCentralWidget(root)
        outer = QtWidgets.QVBoxLayout(root)
        outer.setContentsMargins(18, 18, 18, 14)
        outer.setSpacing(14)

        # Header
        header = QtWidgets.QFrame(objectName="header")
        hl = QtWidgets.QHBoxLayout(header)
        hl.setContentsMargins(18, 14, 18, 14)
        hl.setSpacing(16)
        logo_pm = QtGui.QPixmap()
        logo_pm.loadFromData(base64.b64decode(_VDOT_LOGO_PNG), "PNG")
        if not logo_pm.isNull():
            logo = QtWidgets.QLabel(objectName="logo")
            logo.setPixmap(logo_pm.scaledToHeight(42, Qt.TransformationMode.SmoothTransformation))
            logo.setToolTip("Virginia Department of Transportation")
            hl.addWidget(logo, 0, Qt.AlignmentFlag.AlignVCenter)
            icon = QtGui.QPixmap(64, 64)
            icon.fill(Qt.GlobalColor.transparent)
            p = QtGui.QPainter(icon)
            p.setRenderHint(QtGui.QPainter.RenderHint.SmoothPixmapTransform)
            p.setBrush(QtGui.QColor("white"))
            p.setPen(Qt.PenStyle.NoPen)
            p.drawRoundedRect(0, 0, 64, 64, 12, 12)
            small = logo_pm.scaledToWidth(58, Qt.TransformationMode.SmoothTransformation)
            p.drawPixmap(3, (64 - small.height()) // 2, small)
            p.end()
            self.setWindowIcon(QtGui.QIcon(icon))
        tv = QtWidgets.QVBoxLayout()
        title = QtWidgets.QLabel(APP_TITLE, objectName="title")
        fname, model = self.source.describe()
        self.subtitle = QtWidgets.QLabel("{}  ·  model: {}".format(os.path.basename(fname) or fname, model),
                                         objectName="subtitle")
        credit = QtWidgets.QLabel(APP_CREDIT, objectName="credit")
        tv.addWidget(title)
        tv.addWidget(credit)
        tv.addWidget(self.subtitle)
        hl.addLayout(tv, 1)
        badge = QtWidgets.QLabel("● Demo mode" if self.source.is_demo else "● Connected to MicroStation",
                                 objectName="badge")
        hl.addWidget(badge)
        self.theme_btn = QtWidgets.QPushButton(objectName="ghost", clicked=self._toggle_theme)
        self.theme_btn.setToolTip("Toggle light / dark theme")
        hl.addWidget(self.theme_btn)
        outer.addWidget(header)

        # Body
        body = QtWidgets.QHBoxLayout()
        body.setSpacing(14)
        outer.addLayout(body, 1)
        body.addWidget(self._selection_card(), 4)

        scroll = QtWidgets.QScrollArea(widgetResizable=True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        holder = QtWidgets.QWidget()
        col = QtWidgets.QVBoxLayout(holder)
        col.setContentsMargins(4, 0, 8, 4)
        col.setSpacing(14)
        for card in (self._output_card(), self._symbology_card(), self._geometry_card(), self._crs_card()):
            col.addWidget(card)
        col.addStretch(1)
        scroll.setWidget(holder)
        body.addWidget(scroll, 5)
        self.options_panel = scroll
        self._dim = QtWidgets.QGraphicsOpacityEffect(scroll, opacity=0.4)
        scroll.setGraphicsEffect(self._dim)

        # Log (collapsible)
        self.log_box = QtWidgets.QPlainTextEdit(readOnly=True)
        self.log_box.setMaximumHeight(150)
        self.log_box.setVisible(False)
        outer.addWidget(self.log_box)

        # Footer
        foot = QtWidgets.QHBoxLayout()
        self.log_btn = QtWidgets.QPushButton("Show log", clicked=self._toggle_log)
        foot.addWidget(self.log_btn)
        sv = QtWidgets.QVBoxLayout()
        sv.setSpacing(4)
        self.status = QtWidgets.QLabel("Ready", objectName="muted")
        self.progress = QtWidgets.QProgressBar(maximum=100, value=0)
        sv.addWidget(self.status)
        sv.addWidget(self.progress)
        foot.addLayout(sv, 1)
        self.open_btn = QtWidgets.QPushButton("Open output folder", clicked=self._open_folder)
        foot.addWidget(self.open_btn)
        self.export_btn = QtWidgets.QPushButton("Export to .lyrx", objectName="accent", clicked=self.export)
        self.export_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        foot.addWidget(self.export_btn)
        outer.addLayout(foot)

        QtGui.QShortcut(QtGui.QKeySequence("Ctrl+E"), self, activated=self.export)
        QtGui.QShortcut(QtGui.QKeySequence("F5"), self, activated=lambda: self.refresh_selection(True))

    def _selection_card(self):
        c = Card("Selection", "Click Select elements, then pick in MicroStation – this panel updates live.")
        btns = QtWidgets.QHBoxLayout()
        pick = QtWidgets.QPushButton("Select elements", objectName="select", clicked=self._start_pick)
        pick.setToolTip("Start MicroStation's Element Selection tool.\n"
                        "Click elements, Ctrl+click to add/remove, or drag a box.")
        btns.addWidget(pick)
        sel_all = QtWidgets.QPushButton("Select all", clicked=lambda: self._selection_cmd("select_all"))
        sel_all.setToolTip("Select every element in the active model")
        btns.addWidget(sel_all)
        self.clear_btn = QtWidgets.QPushButton("Clear", clicked=lambda: self._selection_cmd("clear_selection"))
        self.clear_btn.setToolTip("Clear the MicroStation selection")
        btns.addWidget(self.clear_btn)
        btns.addStretch(1)
        c.lay.addLayout(btns)
        row = QtWidgets.QHBoxLayout()
        self.count_lbl = QtWidgets.QLabel("0", objectName="bigNumber")
        row.addWidget(self.count_lbl)
        lv = QtWidgets.QVBoxLayout()
        lv.addStretch(1)
        lv.addWidget(QtWidgets.QLabel("elements selected", objectName="muted"))
        row.addLayout(lv)
        row.addStretch(1)
        self.live_chk = QtWidgets.QCheckBox("Live update", checked=True)
        row.addWidget(self.live_chk)
        row.addWidget(QtWidgets.QPushButton("Refresh", clicked=lambda: self.refresh_selection(True)))
        c.lay.addLayout(row)

        self.hint = QtWidgets.QLabel("Nothing is selected. Click <b>Select elements</b> – this window hides so "
                                     "you can pick in the drawing, then click <b>Done</b>.", objectName="hint")
        self.hint.setWordWrap(True)
        c.lay.addWidget(self.hint)

        self.table = QtWidgets.QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Element type", "Level", "Count"])
        self.table.verticalHeader().setVisible(False)
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectionBehavior.SelectRows)
        hh = self.table.horizontalHeader()
        hh.setSectionResizeMode(0, QtWidgets.QHeaderView.ResizeMode.Stretch)
        hh.setSectionResizeMode(1, QtWidgets.QHeaderView.ResizeMode.Stretch)
        hh.setSectionResizeMode(2, QtWidgets.QHeaderView.ResizeMode.ResizeToContents)
        c.lay.addWidget(self.table, 1)
        return c

    def _output_card(self):
        c = Card("Output")
        f = c.form()
        self.out_dir = QtWidgets.QLineEdit(placeholderText="Folder for .lyrx and shapefiles")
        browse = QtWidgets.QToolButton(text="Browse…", clicked=self._browse_out)
        row = QtWidgets.QHBoxLayout()
        row.addWidget(self.out_dir, 1)
        row.addWidget(browse)
        f.addRow("Folder", row)
        self.base_name = QtWidgets.QLineEdit("MicroStation_Export")
        f.addRow("Layer name", self.base_name)
        self.organize = ModernCombo()
        self.organize.addItem("One layer per geometry type", "geometry")
        self.organize.addItem("One layer per level & geometry type", "level")
        f.addRow("Organize", self.organize)
        self.output_files = ModernCombo()
        self.output_files.addItem("Single group layer (.lyrx)", "group")
        self.output_files.addItem("Separate .lyrx per layer", "separate")
        self.output_files.addItem("Both", "both")
        f.addRow("Layer files", self.output_files)
        return c

    def _symbology_card(self):
        c = Card("Symbology")
        f = c.form()
        self.symbology = ModernCombo()
        self.symbology.addItem("Match MicroStation (level · color · weight · style)", "microstation")
        self.symbology.addItem("Unique values by level", "level")
        self.symbology.addItem("Single symbol", "single")
        self.symbology.currentIndexChanged.connect(self._sync_enabled)
        f.addRow("Renderer", self.symbology)
        self.color_combo = ModernCombo()
        self.color_combo.setIconSize(QtCore.QSize(18, 18))
        self.color_combo.setMaxVisibleItems(20)
        for name, rgb in COLOR_PALETTE:
            self.color_combo.addItem(_swatch_icon(rgb), "{}   {}".format(name, rgb_hex(rgb)), rgb)
        self.color_combo.insertSeparator(self.color_combo.count())
        self.color_combo.addItem("Custom color…", "custom")
        self.color_combo.activated.connect(self._color_chosen)
        f.addRow("Single color", self.color_combo)
        orow = QtWidgets.QHBoxLayout()
        self.opacity = QtWidgets.QSlider(Qt.Orientation.Horizontal, minimum=0, maximum=100, value=40)
        self.opacity_lbl = QtWidgets.QLabel("40 %")
        self.opacity_lbl.setFixedWidth(44)
        self.opacity.valueChanged.connect(lambda v: self.opacity_lbl.setText("{} %".format(v)))
        orow.addWidget(self.opacity, 1)
        orow.addWidget(self.opacity_lbl)
        f.addRow("Polygon fill", orow)
        self.text_mode = ModernCombo()
        self.text_mode.addItem("True size at reference scale (any ArcGIS Pro)", "refscale")
        self.text_mode.addItem("Scale with map automatically (ArcGIS Pro 3.4+)", "view")
        self.text_mode.addItem("Fixed point size", "fixed")
        self.text_mode.setToolTip(
            "True size: labels are sized from the MicroStation text height at the reference scale.\n"
            "In ArcGIS Pro set Map Properties > General > Reference scale to the same value\n"
            "and the text grows/shrinks with zoom exactly like MicroStation.\n"
            "Scale with map: same result without a reference scale, but needs ArcGIS Pro 3.4+.")
        self.text_mode.currentIndexChanged.connect(self._sync_text_mode)
        f.addRow("Text size", self.text_mode)
        self.ref_scale_combo = ModernCombo()
        self.ref_scale_combo.setMaxVisibleItems(20)
        for label, value in REF_SCALES:
            self.ref_scale_combo.addItem(label, value)
        self.ref_scale_combo.addItem("Custom", 0)
        self.ref_scale = QtWidgets.QSpinBox(minimum=1, maximum=10000000, value=600, prefix="1 : ",
                                            singleStep=60)
        self.ref_scale.setFixedWidth(130)
        tip = ("Scale used to size text and custom line style dashes.\n"
               "Set the ArcGIS Pro map reference scale to the same value\n"
               "(Map Properties > General > Reference scale).")
        self.ref_scale_combo.setToolTip(tip)
        self.ref_scale.setToolTip(tip)
        self.ref_scale_combo.currentIndexChanged.connect(self._ref_preset_chosen)
        self.ref_scale.valueChanged.connect(self._ref_value_changed)
        rrow = QtWidgets.QHBoxLayout()
        rrow.addWidget(self.ref_scale_combo, 1)
        rrow.addWidget(self.ref_scale)
        f.addRow("Reference scale", rrow)
        self._ref_value_changed(self.ref_scale.value())
        self.label_size_combo = ModernCombo()
        self.label_size_combo.setMaxVisibleItems(20)
        for pt in LABEL_SIZES:
            self.label_size_combo.addItem("{:g} pt".format(pt), float(pt))
        self.label_size_combo.addItem("Custom", 0.0)
        self.label_size = QtWidgets.QDoubleSpinBox(minimum=4, maximum=200, value=9, suffix=" pt", decimals=1)
        self.label_size.setFixedWidth(130)
        tip = "Fixed label size in points. Choosing a size switches Text size to \"Fixed point size\"."
        self.label_size_combo.setToolTip(tip)
        self.label_size.setToolTip(tip)
        self.label_size_combo.activated.connect(self._label_preset_chosen)
        self.label_size.valueChanged.connect(self._label_value_changed)
        lrow = QtWidgets.QHBoxLayout()
        lrow.addWidget(self.label_size_combo, 1)
        lrow.addWidget(self.label_size)
        f.addRow("Text label size", lrow)
        self._label_value_changed(self.label_size.value())
        self._sync_text_mode()
        self.show_anchors = QtWidgets.QCheckBox("Show text anchor points")
        f.addRow("", self.show_anchors)
        self.white_black = QtWidgets.QCheckBox("Draw white elements as black (for white map backgrounds)",
                                               checked=True)
        f.addRow("", self.white_black)
        return c

    def _geometry_card(self):
        c = Card("Geometry")
        f = c.form()
        self.tol_combo = ModernCombo()
        self.tol_combo.setMaxVisibleItems(20)
        for label, value in TOLERANCES:
            self.tol_combo.addItem(label, value)
        self.tol_combo.addItem("Custom", 0.0)
        self.tolerance = QtWidgets.QDoubleSpinBox(minimum=0.0001, maximum=1000, value=0.01, decimals=4,
                                                  singleStep=0.01, suffix=" MU")
        self.tolerance.setFixedWidth(130)
        tip = ("Maximum chord deviation used when densifying arcs, curves and B-splines\n"
               "(in master units). Smaller = smoother curves but larger files.")
        self.tol_combo.setToolTip(tip)
        self.tolerance.setToolTip(tip)
        self.tol_combo.activated.connect(
            lambda i: self.tol_combo.itemData(i) and self.tolerance.setValue(float(self.tol_combo.itemData(i))))
        self.tolerance.valueChanged.connect(self._tol_value_changed)
        trow = QtWidgets.QHBoxLayout()
        trow.addWidget(self.tol_combo, 1)
        trow.addWidget(self.tolerance)
        f.addRow("Curve tolerance", trow)
        self._tol_value_changed(self.tolerance.value())
        grid = QtWidgets.QGridLayout()
        grid.setHorizontalSpacing(18)
        self.chk_polygons = QtWidgets.QCheckBox("Closed elements → polygons", checked=True)
        self.chk_text = QtWidgets.QCheckBox("Include text as labels", checked=True)
        self.chk_cells = QtWidgets.QCheckBox("Explode cells into parts", checked=True)
        self.chk_z = QtWidgets.QCheckBox("Keep Z values (3D)")
        self.chk_go = QtWidgets.QCheckBox("Apply global origin", checked=True)
        self.chk_unsup = QtWidgets.QCheckBox("Unsupported → points", checked=True)
        self.chk_relative = QtWidgets.QCheckBox("Relative data paths (portable folder)", checked=True)
        self.chk_relative.setToolTip("The .lyrx finds its shapefiles relative to its own folder, so the export\n"
                                     "folder can be copied to another PC or network drive. Uncheck to store\n"
                                     "full C:\\... paths.")
        for i, w in enumerate((self.chk_polygons, self.chk_text, self.chk_cells,
                               self.chk_z, self.chk_go, self.chk_unsup, self.chk_relative)):
            grid.addWidget(w, i // 2, i % 2)
        c.lay.addLayout(grid)
        return c

    def _crs_card(self):
        c = Card("Coordinate system")
        f = c.form()
        self.crs_mode = ModernCombo()
        self.crs_mode.addItem("From DGN geographic coordinate system", "dgn")
        self.crs_mode.addItem("EPSG code", "epsg")
        self.crs_mode.addItem("Existing .prj file", "prj")
        self.crs_mode.addItem("None (undefined)", "none")
        self.crs_mode.currentIndexChanged.connect(self._sync_enabled)
        f.addRow("Source", self.crs_mode)
        self.epsg_combo = ModernCombo()
        self.epsg_combo.setMaxVisibleItems(20)
        for code, label in EPSG_PRESETS:
            self.epsg_combo.addItem("{}  –  {}".format(code, label), str(code))
        self.epsg_combo.addItem("Custom code", "")
        self.epsg_combo.activated.connect(self._epsg_preset_chosen)
        self.epsg = QtWidgets.QLineEdit(placeholderText="EPSG code")
        self.epsg.setValidator(QtGui.QIntValidator(1000, 999999))
        self.epsg.setFixedWidth(130)
        self.epsg.textEdited.connect(lambda _t: self._set_crs_mode("epsg"))
        self.epsg.textChanged.connect(self._epsg_text_changed)
        erow = QtWidgets.QHBoxLayout()
        erow.addWidget(self.epsg_combo, 1)
        erow.addWidget(self.epsg)
        f.addRow("EPSG", erow)
        self._epsg_text_changed(self.epsg.text())
        self.prj_path = QtWidgets.QLineEdit(placeholderText="Path to .prj")
        self.prj_path.textEdited.connect(lambda _t: self._set_crs_mode("prj"))
        prow = QtWidgets.QHBoxLayout()
        prow.addWidget(self.prj_path, 1)
        prow.addWidget(QtWidgets.QToolButton(text="Browse…", clicked=self._browse_prj))
        f.addRow(".prj file", prow)
        gi = self._gcs_info()
        self.gcs_lbl = QtWidgets.QLabel(objectName="muted", wordWrap=True)
        txt = "DGN coordinate system: " + (gi["name"] or "none assigned")
        if gi["epsg"]:
            txt += "  (EPSG {})".format(gi["epsg"])
        if gi["error"] and not gi["wkt"]:
            txt += "\n⚠ " + gi["error"]
        elif gi["name"] and not gi["wkt"] and not gi["epsg"]:
            txt += "  (WKT unavailable)"
        self.gcs_lbl.setText(txt)
        c.lay.addWidget(self.gcs_lbl)
        return c

    # ------------------------------------------------------------ helpers --
    def _gcs_info(self):
        fn = getattr(self.source, "gcs_info", None)
        if fn:
            return fn()
        name, wkt = self.source.gcs_wkt()
        return {"name": name, "wkt": wkt, "epsg": 0, "units": "", "error": None}

    def _apply_theme(self):
        self.setStyleSheet(stylesheet(THEMES[self.theme], _arrow_files(THEMES[self.theme])))
        self.theme_btn.setText("Light theme" if self.theme == "dark" else "Dark theme")
        self._update_swatch()

    def _toggle_theme(self):
        self.theme = "light" if self.theme == "dark" else "dark"
        self._apply_theme()

    def _toggle_log(self):
        self.log_box.setVisible(not self.log_box.isVisible())
        self.log_btn.setText("Hide log" if self.log_box.isVisible() else "Show log")

    def _update_swatch(self):
        """Select the palette entry matching single_rgb, adding a 'Custom' entry if needed."""
        combo, rgb = self.color_combo, tuple(self.single_rgb)
        for i in range(combo.count()):
            data = combo.itemData(i)
            if isinstance(data, (tuple, list)) and tuple(data) == rgb:
                combo.setCurrentIndex(i)
                return
        label = "Custom   " + rgb_hex(rgb)
        sep = combo.count() - 2                      # separator sits before "Custom color…"
        prev = combo.itemText(sep - 1)
        if prev.startswith("Custom   "):             # replace the previous custom color
            combo.removeItem(sep - 1)
            sep -= 1
        combo.insertItem(sep, _swatch_icon(rgb), label, rgb)
        combo.setCurrentIndex(sep)

    def _color_chosen(self, index):
        data = self.color_combo.itemData(index)
        if data == "custom":
            col = QtWidgets.QColorDialog.getColor(QtGui.QColor(*self.single_rgb), self, "Layer color")
            if col.isValid():
                self.single_rgb = (col.red(), col.green(), col.blue())
        elif isinstance(data, (tuple, list)):
            self.single_rgb = tuple(data)
        self._update_swatch()
        # Picking a color means the user wants one color for everything.
        self.symbology.setCurrentIndex(self.symbology.findData("single"))

    def _tol_value_changed(self, value):
        i = -1
        for j in range(self.tol_combo.count()):
            d = self.tol_combo.itemData(j)
            if d and abs(float(d) - value) < 1e-9:
                i = j
        if i < 0:
            i = self.tol_combo.findData(0.0)
        self.tol_combo.blockSignals(True)
        self.tol_combo.setCurrentIndex(i)
        self.tol_combo.blockSignals(False)

    def _label_preset_chosen(self, index):
        value = self.label_size_combo.itemData(index)
        if value:
            self.label_size.setValue(float(value))
        self.text_mode.setCurrentIndex(self.text_mode.findData("fixed"))

    def _label_value_changed(self, value):
        i = self.label_size_combo.findData(float(round(value, 1)))
        if i < 0:
            i = self.label_size_combo.findData(0.0)
        self.label_size_combo.blockSignals(True)
        self.label_size_combo.setCurrentIndex(i)
        self.label_size_combo.blockSignals(False)

    def _ref_preset_chosen(self, index):
        value = self.ref_scale_combo.itemData(index)
        if value:
            self.ref_scale.setValue(int(value))

    def _ref_value_changed(self, value):
        i = self.ref_scale_combo.findData(int(value))
        if i < 0:
            i = self.ref_scale_combo.findData(0)
        self.ref_scale_combo.blockSignals(True)
        self.ref_scale_combo.setCurrentIndex(i)
        self.ref_scale_combo.blockSignals(False)

    def _sync_enabled(self):
        single = self.symbology.currentData() == "single"
        self.color_combo.setToolTip("Color used for every feature and label." if single else
                                    "Choosing a color switches Renderer to \"Single symbol\".")
        mode = self.crs_mode.currentData()
        self.epsg_combo.setToolTip("" if mode == "epsg" else "Choosing a code switches Source to \"EPSG code\".")
        self.epsg.setToolTip("" if mode == "epsg" else "Typing a code switches Source to \"EPSG code\".")
        self.prj_path.setToolTip("" if mode == "prj" else "Choosing a .prj switches Source to \"Existing .prj file\".")

    def _set_crs_mode(self, mode):
        self.crs_mode.setCurrentIndex(self.crs_mode.findData(mode))

    def _epsg_preset_chosen(self, index):
        code = self.epsg_combo.itemData(index)
        if code:
            self.epsg.setText(code)
        else:
            self.epsg.setFocus()
        self._set_crs_mode("epsg")

    def _epsg_text_changed(self, text):
        i = self.epsg_combo.findData(text.strip())
        if i < 0 or not text.strip():
            i = self.epsg_combo.findData("")
        self.epsg_combo.blockSignals(True)
        self.epsg_combo.setCurrentIndex(i)
        self.epsg_combo.blockSignals(False)

    def _browse_out(self):
        d = QtWidgets.QFileDialog.getExistingDirectory(self, "Output folder", self.out_dir.text() or os.path.expanduser("~"))
        if d:
            self.out_dir.setText(os.path.normpath(d))

    def _browse_prj(self):
        p, _ = QtWidgets.QFileDialog.getOpenFileName(self, "Projection file", "", "Projection (*.prj)")
        if p:
            self.prj_path.setText(os.path.normpath(p))
            self._set_crs_mode("prj")

    def _open_folder(self):
        d = self.out_dir.text().strip()
        if d and os.path.isdir(d):
            os.startfile(d)

    def log(self, msg):
        self.log_box.appendPlainText(msg)
        QtWidgets.QApplication.processEvents()

    def _set_progress(self, i, n, phase):
        base, span = (0, 60) if phase == "Reading" else (60, 40)
        self.progress.setValue(int(base + span * i / max(n, 1)))
        self.status.setText("{}… {}/{}".format(phase, i, n))
        QtWidgets.QApplication.processEvents()

    # --------------------------------------------------------- selection --
    def _start_pick(self):
        if not self._selection_cmd("start_pick"):
            return
        if self.pick_bar is None:
            self.pick_bar = SelectBar(self._end_pick)
        self.pick_bar.setStyleSheet(self.styleSheet())
        self.pick_bar.set_count(max(self._last_count, 0))
        self.pick_bar.place(self.screen())
        self.hide()
        self.pick_bar.show()
        self.pick_bar.raise_()

    def _end_pick(self):
        if self.pick_bar is not None:
            self.pick_bar.hide()
        self.show()
        self.raise_()
        self.activateWindow()
        self.refresh_selection(True)

    def _picking(self):
        return self.pick_bar is not None and self.pick_bar.isVisible()

    def _selection_cmd(self, name):
        try:
            getattr(self.source, name)()
        except Exception as exc:  # noqa: BLE001
            self.status.setText("Selection command failed: {}".format(exc))
            return False
        # Keyins are queued, so re-read the selection once MicroStation has run them.
        QtCore.QTimer.singleShot(400, lambda: self.refresh_selection(True))
        return True

    def _poll_selection(self):
        if self._busy or not (self.live_chk.isChecked() or self._picking()):
            return
        try:
            if self.source.selection_count() != self._last_count:
                self.refresh_selection()
        except Exception:  # noqa: BLE001
            pass

    def _update_enabled(self):
        has = self._last_count > 0
        self.options_panel.setEnabled(has)
        self._dim.setEnabled(not has)
        self.table.setEnabled(has)
        self.count_lbl.setEnabled(has)
        self.clear_btn.setEnabled(has)
        self.hint.setVisible(not has)
        self.export_btn.setEnabled(has and not self._busy)
        self.export_btn.setToolTip("" if has else "Select elements first")

    def refresh_selection(self, force=False):
        try:
            self._last_count = self.source.selection_count()
            rows = self.source.selection_summary() if (force or self._last_count < 5000) else []
        except Exception as exc:  # noqa: BLE001
            self.status.setText("Could not read selection: {}".format(exc))
            return
        self.count_lbl.setText("{:,}".format(self._last_count))
        if self.pick_bar is not None:
            self.pick_bar.set_count(self._last_count)
        self.table.setRowCount(len(rows))
        for r, (tname, level, n) in enumerate(rows):
            for col, val in enumerate((tname, level, str(n))):
                item = QtWidgets.QTableWidgetItem(val)
                if col == 2:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                self.table.setItem(r, col, item)
        self._update_enabled()

    # ------------------------------------------------------------ export --
    def _collect(self):
        out_dir = self.out_dir.text().strip()
        if not out_dir:
            raise ValueError("Choose an output folder.")
        prj = None
        use_gcs = False
        mode = self.crs_mode.currentData()
        if mode == "dgn":
            gi = self._gcs_info()
            prj = gi["wkt"]
            if not prj and gi["epsg"]:
                try:
                    prj = _wkt_from_epsg(str(gi["epsg"]))
                except Exception as exc:  # noqa: BLE001
                    self.log("  ! EPSG {} lookup failed: {}".format(gi["epsg"], exc))
            if prj:
                use_gcs = True
                self.log("  Coordinate system: {}{}".format(
                    gi["name"], "  (EPSG {})".format(gi["epsg"]) if gi["epsg"] else ""))
            elif gi["name"]:
                self.log("  ! DGN coordinate system '{}' could not be converted{} – .prj not written."
                         .format(gi["name"], ": " + gi["error"] if gi["error"] else ""))
            else:
                self.log("  ! No geographic coordinate system in the DGN – .prj not written. "
                         "Assign one (File ▸ Settings ▸ Geographic) or choose EPSG code.")
        elif mode == "epsg":
            if not self.epsg.text().strip():
                raise ValueError("Enter an EPSG code.")
            prj = _wkt_from_epsg(self.epsg.text().strip())
        elif mode == "prj":
            with open(self.prj_path.text().strip(), encoding="utf-8", errors="ignore") as fh:
                prj = fh.read()
        read_opts = ReadOptions(tolerance=self.tolerance.value(), global_origin=self.chk_go.isChecked(),
                                explode_cells=self.chk_cells.isChecked(),
                                closed_as_polygons=self.chk_polygons.isChecked(),
                                include_text=self.chk_text.isChecked(),
                                unsupported_as_points=self.chk_unsup.isChecked(), use_gcs=use_gcs)
        exp_opts = ExportOptions(out_dir=out_dir, base_name=self.base_name.text().strip() or "MicroStation",
                                    organize=self.organize.currentData(),
                                    output_files=self.output_files.currentData(),
                                    symbology=self.symbology.currentData(), single_rgb=self.single_rgb,
                                    fill_opacity=self.opacity.value(), label_size=self.label_size.value(),
                                    show_text_anchors=self.show_anchors.isChecked(),
                                    with_z=self.chk_z.isChecked(), white_to_black=self.white_black.isChecked(),
                                    text_size_mode=self.text_mode.currentData(),
                                    ref_scale=float(self.ref_scale.value()),
                                    relative_paths=self.chk_relative.isChecked(), prj_wkt=prj)
        return read_opts, exp_opts

    def export(self):
        if self._busy:
            return
        if self.source.selection_count() == 0:
            self.refresh_selection(True)
            QtWidgets.QMessageBox.information(self, APP_TITLE, "Select one or more elements in MicroStation first.")
            return
        self._busy = True
        self.export_btn.setEnabled(False)
        if self.pump:
            self.pump.stop()      # keep MicroStation from changing the selection mid-export
        self.progress.setValue(0)
        self.log_box.clear()
        try:
            read_opts, exp_opts = self._collect()
            outputs = run_export(self.source, read_opts, exp_opts, log=self.log, progress=self._set_progress)
            self._last_outputs = outputs
            self.progress.setValue(100)
            self.status.setText("✔ Exported {} layer file(s) to {}".format(len(outputs), exp_opts.out_dir))
            self._save_settings()
            box = QtWidgets.QMessageBox(self)
            box.setWindowTitle(APP_TITLE)
            box.setIcon(QtWidgets.QMessageBox.Icon.Information)
            box.setText("Export complete")
            box.setInformativeText("\n".join(os.path.basename(p) for p in outputs)
                                   + "\n\nAdd the .lyrx to an ArcGIS Pro map (Add Data / drag & drop).")
            open_btn = box.addButton("Open folder", QtWidgets.QMessageBox.ButtonRole.ActionRole)
            box.addButton(QtWidgets.QMessageBox.StandardButton.Close)
            box.exec()
            if box.clickedButton() is open_btn:
                self._open_folder()
        except Exception as exc:  # noqa: BLE001
            self.log(traceback.format_exc())
            self.status.setText("✖ " + str(exc))
            self.progress.setValue(0)
            if not self.log_box.isVisible():
                self._toggle_log()
            QtWidgets.QMessageBox.critical(self, APP_TITLE, str(exc))
        finally:
            self._busy = False
            self._update_enabled()
            if self.pump:
                self.pump.start()

    # ---------------------------------------------------------- settings --
    def _load_settings(self):
        s = self.settings
        self.out_dir.setText(s.value("out_dir", os.path.join(os.path.expanduser("~"), "Documents", "MicroStation_GIS")))
        self.base_name.setText(s.value("base_name", "MicroStation_Export"))
        for combo, key in ((self.organize, "organize"), (self.output_files, "output_files"),
                           (self.symbology, "symbology"), (self.crs_mode, "crs_mode"),
                           (self.text_mode, "text_mode")):
            i = combo.findData(s.value(key, combo.currentData()))
            combo.setCurrentIndex(max(i, 0))
        self.ref_scale.setValue(int(float(s.value("ref_scale", 600))))
        try:
            self.label_size.setValue(float(s.value("label_size", 9)))
        except (TypeError, ValueError):
            pass
        self.epsg.setText(s.value("epsg", ""))
        self.prj_path.setText(s.value("prj_path", ""))
        self.tolerance.setValue(float(s.value("tolerance", 0.01)))
        self.opacity.setValue(int(s.value("opacity", 40)))
        rgb = s.value("single_rgb", "0,112,255")
        try:
            self.single_rgb = tuple(int(v) for v in str(rgb).split(","))[:3]
        except ValueError:
            pass
        self._update_swatch()
        for chk, key in ((self.chk_polygons, "polygons"), (self.chk_text, "text"), (self.chk_cells, "cells"),
                         (self.chk_z, "z"), (self.chk_go, "go"), (self.chk_unsup, "unsup"),
                         (self.show_anchors, "anchors"), (self.white_black, "white_black"),
                         (self.chk_relative, "relative")):
            chk.setChecked(str(s.value(key, chk.isChecked())).lower() == "true")
        self._sync_enabled()
        self._sync_text_mode()

    def _sync_text_mode(self):
        mode = self.text_mode.currentData()
        self.label_size.setEnabled(mode == "fixed")
        self.label_size_combo.setToolTip(
            "Fixed label size in points." if mode == "fixed" else
            "Text is currently sized from the MicroStation text height.\n"
            "Choosing a size here switches Text size to \"Fixed point size\".")

    def _save_settings(self):
        s = self.settings
        s.setValue("theme", self.theme)
        s.setValue("out_dir", self.out_dir.text())
        s.setValue("base_name", self.base_name.text())
        for combo, key in ((self.organize, "organize"), (self.output_files, "output_files"),
                           (self.symbology, "symbology"), (self.crs_mode, "crs_mode"),
                           (self.text_mode, "text_mode")):
            s.setValue(key, combo.currentData())
        s.setValue("ref_scale", self.ref_scale.value())
        s.setValue("label_size", self.label_size.value())
        s.setValue("epsg", self.epsg.text())
        s.setValue("prj_path", self.prj_path.text())
        s.setValue("tolerance", self.tolerance.value())
        s.setValue("opacity", self.opacity.value())
        s.setValue("single_rgb", ",".join(str(v) for v in self.single_rgb))
        for chk, key in ((self.chk_polygons, "polygons"), (self.chk_text, "text"), (self.chk_cells, "cells"),
                         (self.chk_z, "z"), (self.chk_go, "go"), (self.chk_unsup, "unsup"),
                         (self.show_anchors, "anchors"), (self.white_black, "white_black"),
                         (self.chk_relative, "relative")):
            s.setValue(key, chk.isChecked())

    def closeEvent(self, event):
        self._save_settings()
        self.poll.stop()
        if self.pick_bar is not None:
            self.pick_bar.close()
        super().closeEvent(event)


# =========================================================================== #
#  Entry points
# =========================================================================== #
def _in_bentley_host():
    exe = os.path.basename(sys.executable or "").lower()
    return exe.startswith(("microstation", "openroads", "openbridge", "openrail", "ustation")) \
        or any(m.startswith("MSPy") for m in sys.modules)


def main():
    source = MicroStationSource() if IN_MICROSTATION else DemoSource()
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(sys.argv or ["DGN-ArcGIS_Layer_Exporter"])
    app.setStyle("Fusion")
    if not IN_MICROSTATION:
        if _in_bentley_host():
            # Never run demo mode (app.exec) inside the host; report why the MSPy API failed.
            msg = "This product's Python API could not be loaded:\n\n" + IMPORT_ERROR
            if "already registered" in IMPORT_ERROR:
                msg += ("\n\nAn earlier attempt to load MicroStation's Python API failed part-way in this "
                        "session (for example from an older version of this tool). It cannot be repaired "
                        "until MicroStation is restarted.\n\n"
                        "Fix: exit and restart MicroStation, then run the key-in:\n  python load \"{}\"".format(
                            os.path.abspath(__file__)))
            QtWidgets.QMessageBox.critical(None, APP_TITLE, msg)
            return
        win = ExporterWindow(source)
        win.show()
        app.exec()
        return

    # Inside MicroStation, don't call app.exec(): it would take over MicroStation's main loop,
    # and view input (element selection) then misbehaves. Show the window and return, as in
    # Bentley's Qt samples; MicroStation's own message loop keeps dispatching Qt events.
    old = getattr(sys, "_mstn_to_lyrx_window", None)
    if old is not None:
        try:
            old.close()
        except Exception:  # noqa: BLE001 - window from a previous run may already be gone
            pass
    win = ExporterWindow(source)
    win.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint, True)
    win.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
    win.pump = QtCore.QTimer(win, interval=50, timeout=PyCadInputQueue.PythonMainLoop)
    win.pump.start()
    sys._mstn_to_lyrx_app = app          # keep references alive after this script returns
    sys._mstn_to_lyrx_window = win
    win.show()
    win.raise_()
    win.activateWindow()


def headless_demo(out_dir):
    opts = ExportOptions(out_dir=out_dir, base_name="Demo", organize="level", output_files="both")
    outputs = run_export(DemoSource(), ReadOptions(), opts)
    print("\n".join(outputs))


if __name__ == "__main__":
    if len(sys.argv) > 2 and sys.argv[1] == "--headless-demo":
        headless_demo(sys.argv[2])
    else:
        main()
