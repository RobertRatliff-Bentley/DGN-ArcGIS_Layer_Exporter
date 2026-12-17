# MicroStation â†’ ArcGIS Pro Layer (.lyrx) Exporter

Exports the elements **selected in MicroStation** to shapefiles plus ArcGIS Pro
layer files (`.lyrx`) that reproduce the MicroStation level, color, weight and
line-style symbology. Text becomes labeled points. The app has a modern PySide6
window with dark and light themes, and its selection panel updates live.

**Website:** https://robertratliff-bentley.github.io/DGN-ArcGIS_Layer_Exporter/

![App screenshot](docs/images/app.png)

## Demo

https://github.com/user-attachments/assets/cc3fbb6a-704f-4e1c-95ed-60f27ad2d9be

## Files
| File | Purpose |
|---|---|
| `DGN-ArcGIS_Layer_Exporter.py` | The whole tool in one script: GUI, MicroStation reader, pure-Python shapefile + CIM `.lyrx` writers (no arcpy) and the embedded VDOT logo |

## Install
Download `DGN-ArcGIS_Layer_Exporter_Setup_<date>.zip` from the
[latest release](https://github.com/RobertRatliff-Bentley/DGN-ArcGIS_Layer_Exporter/releases/latest)
(it bundles the PySide6/pyproj wheels, which are not stored in this repository).

1. Unzip `DGN-ArcGIS_Layer_Exporter_Setup_<date>.zip`.
2. Double-click **Install.cmd** (or **Install_MicroStation2026.cmd** for MicroStation 2026, **Install_OpenRoads2025.cmd** for OpenRoads Designer 2025), pick the product and Macros folder (auto-detected), click **Install**.
   If access is denied, right-click Install.cmd â†’ *Run as administrator*.
3. The run key-in is copied to the clipboard and saved in `RUN_KEYIN.txt`:
   `python load "<Macros>\DGN-ArcGIS_Layer_Exporter\DGN-ArcGIS_Layer_Exporter.py"`

PySide6/pyproj: if the product's Python lacks them, the installer extracts the bundled `wheels\` (offline, no admin)
into `%LOCALAPPDATA%\MstnToLyrx\pylib`, which the tool adds to `sys.path`. Run the installer as the user who runs
MicroStation. If still missing, the tool offers a pip install on first run, or run:
`"C:\ProgramData\Bentley\PowerPlatformPython\python\python.exe" -m pip install --target "%LOCALAPPDATA%\MstnToLyrx\pylib" PySide6-Essentials==6.10.2 pyproj==3.8.0`

Silent install: `Install.cmd -Target "<Macros folder>" -Quiet` or `Install.cmd -Product "OpenRoads Designer 2025" -Quiet`.
Uninstall: double-click `Uninstall.cmd` in the installed `DGN-ArcGIS_Layer_Exporter` folder.
Rebuild the package (put the wheels in `installer\wheels\` first): `powershell -File installer\build_package.ps1` â†’ `dist\`.

## Use in MicroStation 2024+ / OpenRoads Designer 2025+
The same scripts run in both. OpenRoads Designer 2025 (MicroStation 2024 platform) names the
text-part vector `TextPartIdVector` instead of `TextPartIdPtrVector`; the script handles both.
If the product's Python API can't load, the tool shows the import error instead of starting demo mode.
1. Copy `DGN-ArcGIS_Layer_Exporter.py` anywhere (it is a single, self-contained script).
2. **Utilities â–¸ Python Manager**: load `DGN-ArcGIS_Layer_Exporter.py` and click **Run**.
3. Click **Select elements**. The window hides and a small bar appears at the top of the screen. Pick elements in the drawing (click, Ctrl+click, or drag a box), then click **Done** (or press Esc). **Select all** and **Clear** work without hiding the window. Until something is selected, the options and the Export button are grayed out.
4. Choose the output folder, organization, symbology and coordinate system, then click **Export to .lyrx** (Ctrl+E).
5. In ArcGIS Pro, drag the `.lyrx` file onto a map. The shapefiles are in `<name>_data\`.

## VBA edition (no Python needed)
`vba\DGN-ArcGIS_Layer_Exporter.mvba` is a pure MicroStation VBA port of the same tool. It has the same VDOT-themed window and options and writes the same shapefiles and `.lyrx` files.
1. Copy `DGN-ArcGIS_Layer_Exporter.mvba` into a `Standards\Macros` folder (or anywhere).
2. Key-in: `vba load DGN-ArcGIS_Layer_Exporter.mvba`, then `vba run [DGN_ArcGIS_Layer_Exporter]modExporter.Main`.
3. The sources (`.bas`, `.cls`, `.frm`) are in `vba\`. To rebuild them into a loaded project, run `Build-Mvba.ps1`.

The VBA version has some limits:
- Custom (resource) line styles export as a generic dash.
- EPSG/WKT lookup covers the 14 built-in presets plus CS-MAP names that map to them. For any other system, use a `.prj` file.

## What gets converted
| MicroStation | ArcGIS |
|---|---|
| Lines, line strings, arcs, curves, B-splines, complex chains | Polyline (curves densified to the chosen tolerance) |
| Shapes, ellipses, complex shapes, grouped holes | Polygon (or polyline if "closed â†’ polygons" is off) |
| Text / text nodes (including inside cells) | Point + `TEXT` attribute, labeled in the layer |
| Cells / shared cells | Exploded into their parts (`CELL_NAME`, `PARENT_ID` kept) |
| Zero-length lines / other elements | Points at the element origin |

Attributes: `ELEM_ID, PARENT_ID, ELEM_TYPE, TYPE_NAME, LEVEL, COLOR, RGB_HEX, WEIGHT, STYLE, STYLE_NAME, CELL_NAME, TEXT, ANGLE, TXT_HT, JUST, MODEL`.

With **Renderer â†’ Single symbol**, every feature and label uses one color. Choose it from the **Single color** swatch palette (choosing a color switches the renderer to Single symbol automatically), or pick **Custom colorâ€¦** for any color.

**Text label size** has a dropdown of common point sizes (6â€“72 pt) plus a box for any other value. Choosing a size switches **Text size** to *Fixed point size*.

Text keeps its rotation (`ANGLE`, degrees), true height (`TXT_HT`, master units), justification (`JUST`) and line breaks (stored as ` | `, restored in the label).
**Text size** options:
- **True size at reference scale (any ArcGIS Pro)**, the default. Labels are sized from the MicroStation text height at the **Reference scale** (1:600 means 1"=50'). Pick a common scale from the dropdown (1"=10' to 1"=2000', or metric 1:500 to 1:10,000), or type any value in the box beside it. In ArcGIS Pro, open *Map Properties â†’ General â†’ Reference scale* and enter the same value. Text then grows and shrinks with zoom like MicroStation.
- **Scale with map automatically (ArcGIS Pro 3.4+)** does the same without a reference scale. It uses `$view.scale`, so on Pro 2.x/3.0â€“3.3 no labels draw.
- **Fixed point size** uses the same point size at every zoom.

**Line styles**: ByLevel styles are resolved through the level.
- Standard styles 0â€“7 become ArcGIS dash patterns with square (butt) ends, so the gaps stay visible.
- Custom styles are read from the MicroStation line style definition, including multi-stroke and parallel-offset components. They are sized at the **Reference scale** above.
- Point or symbol components are not converted.
- A custom style that can't be read falls back to a generic dash.
- The class label shows the style name (`STYLE_NAME`).

The coordinate system can come from the DGN's geographic coordinate system (ESRI WKT), an EPSG code (via pyproj), or an existing `.prj` file. The **EPSG** dropdown lists common Virginia State Plane, UTM and WGS 84 codes, or type any code in the box. Choosing an EPSG code or a `.prj` file switches **Source** automatically.
Use **From DGN** when the DGN has a GCS assigned. A wrong EPSG (for example Virginia North on Virginia South data) puts the data in the wrong place.

**Relative data paths** (on by default) make the `.lyrx` look for its shapefiles in `.\<name>_data` next to itself. To open the export on another PC, copy the `.lyrx` **and** its `_data` folder together. A red **!** on layers in ArcGIS means it can't find that folder.

## Test outside MicroStation
```
python DGN-ArcGIS_Layer_Exporter.py                       # GUI with demo data (needs PySide6 or PyQt6)
python DGN-ArcGIS_Layer_Exporter.py --headless-demo C:\temp\out
```
