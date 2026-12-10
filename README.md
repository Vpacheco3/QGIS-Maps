# QGIS Map Generator

**Batch figure generation for QGIS using an Excel configuration workbook and a prepared GHD-style print layout.**

`QGIS_mapgenerator.py` automates the production of consistent maps/figures from an existing QGIS project. It reads one row per figure from Excel, selects layers, updates layout labels and legends, adjusts the main map extent/scale, and exports images or PDFs. When exporting PDFs, it can optionally merge the successful exports into a single document.

> **Important:** This is a PyQGIS script intended to run **inside QGIS**, against an already configured project. It is not a standalone Python application. It has been checked for Python syntax, but its complete behavior has **not** been validated in every QGIS version or project configuration. Test on a copy of your project before batch production.

## 1. What the script can do

- Generate multiple figures from an Excel workbook (one figure per row).
- Set figure title, figure number, and a common user-entered date.
- Select different layers for each figure and, where the layout contains multiple maps, assign layers to particular map items.
- Keep a background layer (default: `Google Satellite`) on maps but exclude it from the legend.
- Center the **first map item** on a named layer and optionally set a specified scale.
- Build a legend in the order defined by Excel, with custom labels, hidden entries, and legend-only layers.
- Attempt to carry over custom legend symbols and patch shapes from the template legend.
- Export PNG or PDF figures; set image export resolution in DPI.
- Optionally merge individually exported PDFs in workbook order.
- Report missing layers, export failures, and a final export summary.
- Duplicate the layout for each figure and remove the temporary layout afterward, rather than directly editing the template layout.

## 2. Requirements

### Software

- **QGIS** with its built-in Python console and PyQGIS modules.
- Python package **`openpyxl`** available in the Python environment used by QGIS.
- For PDF merging only: **`pypdf`** (preferred) or **`PyPDF2`** in that same environment.
- A valid QGIS project with the required map layers loaded and a configured print layout.
- An Excel workbook (`.xlsx`) following the structure below.

The code imports `qgis.core` and `qgis.PyQt`, so running it with a separate system Python installation generally will not work unless that installation is configured for PyQGIS.

Check dependencies in the **QGIS Python Console**:

```python
import openpyxl
from qgis.core import QgsProject
print(QgsProject.instance().fileName())
```

If a package is missing, install it into **QGIS's Python environment**, not an unrelated Python installation. On Windows, the QGIS/OSGeo4W Python environment is typically the appropriate place. For PDF merging, for example:

```bash
python -m pip install pypdf
```

Installation commands and permissions depend on your QGIS installation and IT policies.

## 3. GHD template / QGIS layout prerequisites

**The script does not create a GHD template or construct the layout from scratch.** Start from an approved GHD figure template or a QGIS print layout prepared to the same requirements. The GHD template itself is **not included** in this repository.

The QGIS project must have a print layout whose **name** matches `layout_name` in the script (currently `template_hor`). Its items must be assigned the following **Item IDs** in the QGIS Layout editor:

| Layout element | Default Item ID | Required behavior |
|---|---|---|
| Figure title label | `txbTitle1` | Updated from Excel column A. |
| Figure number label | `txbFigureNo` | Updated from Excel column B. |
| Date label | `txbDate` | Updated from the date entered when the script starts. |
| Legend | `Legend` | Rebuilt using Excel layer/legend configuration. |
| Map item(s) | Any unique map Item IDs | At least one `QgsLayoutItemMap` must exist. |

To check/change IDs, open **Project → Layout Manager**, open the layout, select each item, and inspect its **Item ID** in Item Properties. The label IDs must point to actual label items. The legend ID should point to the intended legend. If it cannot find the specified legend ID, the script will use the only legend in the layout; if multiple legends exist, it stops to avoid ambiguity.

**Template preparation checklist**

1. Use the approved GHD sheet size, title block, branding, fonts, north arrow, scale bar, and any other required elements.
2. Confirm the layout name and the four Item IDs above.
3. Include at least one map item and a legend item.
4. Set the desired default map extent, scale, and CRS. These defaults matter when Excel leaves extent and scale blank.
5. Load and style all map layers in the QGIS project **before** running the script. The script does not create data layers or apply their normal QGIS symbology.
6. If using a satellite/background layer, ensure its QGIS layer name matches `nombre_capa_ocultar_leyenda` (default `Google Satellite`).
7. Configure any special legend symbols/patch shapes in the template legend before running the script.
8. Save a backup of the QGIS project and test with one figure first.

> The map items are sorted by their **Item IDs** and treated as Map 1, Map 2, etc. Set IDs so that alphabetical sorting corresponds to the order you intend. The **first** map item is also used for the legend and is the **only** map whose extent/scale is adjusted from Excel. Other map items retain their template extent/scale.

## Optional HTML Excel Builder

To create the required Excel configuration without manually entering all columns, open **`QGIS_Map_Excel_Builder_EN.html`** in Microsoft Edge or Chrome. This browser-based tool lets you define common layers, generate figures automatically from dam-break scenarios and result variables, or add and edit figures manually. You can configure figure titles, numbering, export folders, filenames, map extents, scales, legend labels, layer order, and map assignments. Use the **Preview and Excel** tab to validate the configuration and download the `.xlsx` workbook, then set `ruta_excel` in `QGIS_mapgenerator.py` to that downloaded file's location. The builder can also import an existing workbook in the expected format and save or load a JSON configuration. It runs locally in the browser and does not require QGIS to prepare the Excel file; QGIS is required later to generate the maps. **Review the exported workbook before running the Python script**, particularly layer names, map assignments, and output paths.

## 4. Excel workbook format

The script reads the **active worksheet**, starting at **row 2**. Row 1 should contain headers. Each subsequent row represents one figure. Processing **stops at the first blank Title cell**.

| Column | Header (recommended) | Meaning |
|---|---|---|
| A | `Title` | Figure title; required. |
| B | `Figure number` | Text/number inserted in the figure number label; optional. |
| C | `Export folder` | Destination directory; required. |
| D | `Output filename` | Filename **without** extension; required. |
| E | `Extent layer name` | Optional layer whose extent is used for the first map. |
| F | `Scale` | Optional scale denominator, e.g. `25000` for 1:25,000. |
| G | `Layer` | First QGIS layer name. |
| H | `Legend` | Display label or control keyword for that layer. |
| I | `Maps` | Map/legend assignment for that layer. |
| J–L | `Layer / Legend / Maps` | Second layer configuration. |
| M–O, etc. | Repeating triplets | Additional layer configurations. |

**Example (illustrative, not project data):**

| Title | Figure number | Export folder | Output filename | Extent layer name | Scale | Layer | Legend | Maps | Layer | Legend | Maps |
|---|---|---|---|---|---:|---|---|---|---|---|---|
| Maximum Inundation Depth | Figure 1 | `C:\Maps\Output` | `Fig_01_Depth` | `Study Area` | 25000 | `Max Depth` | `Maximum depth (m)` | `0,1` | `Study Boundary` | `Study area` | `1,2` |
| Inundation Extent | Figure 2 | `C:\Maps\Output` | `Fig_02_Extent` | `Study Area` |  | `Inundation Extent` | `Inundation extent` | `0,1` | `Reference Points` | `-` | `0` |

**Excel rules and cautions**

- Layer names must match names already loaded in QGIS (case-insensitive comparison).
- The script reads values, not formulas; if formulas are used, save the workbook in Excel so cached calculated values are available (`data_only=True`).
- Do not leave blank rows between figures: the first blank Title ends processing.
- Use valid existing destination paths or paths for which you have write permission. Missing output folders are created automatically.
- Do not include the `.png` or `.pdf` extension in `Output filename`; the script adds the selected extension.
- `Scale` is the **denominator** only, not a string such as `1:25000`.
- The first row of the workbook is skipped regardless of its contents.
- Each layer requires a complete three-column position, even when the Legend or Maps cell is blank.

### `Maps` values

The `Maps` cell uses comma-separated integers:

| Value | Intended behavior |
|---|---|
| Blank | Layer on all maps and eligible for the legend. |
| `0` | Legend only, not displayed on any map. |
| `1` | Map 1; also eligible for the legend under the current implementation. |
| `2` | Map 2; not normally included in the legend unless `0` is also specified. |
| `1,2` | Maps 1 and 2; also eligible for the legend. |
| `0,1` | Map 1 and legend. |
| `0,2` | Map 2 and legend. |
| `0,1,2` | Maps 1 and 2 and legend. |

**Important implementation detail:** The legend list is built from layers with a blank assignment, `0`, or `1`, not exclusively from `0`. Therefore `1` and `0,1` have the same practical legend inclusion behavior. A layer assigned only to Map 2 can be omitted from the legend unless `0` is included.

### `Legend` values

- Blank: use the original QGIS layer name.
- Custom text: use that text as the legend title/label where supported by the QGIS legend node.
- `HIDE`: omit the layer from the legend (the layer can still appear on a map).
- `-`: hide the legend layer heading, while retaining any visible symbol entries.

Some raster legend entries containing `Band` are filtered out. Check final raster legends carefully.

## 5. Configure the script

Open `QGIS_mapgenerator.py` and edit the configuration block near the top:

```python
ruta_excel = r"C:\Maps\map_configuration.xlsx"
layout_name = "template_hor"
temp_layout_name = "_TEMP_EXPORT"
titulo_id = "txbTitle1"
legend_id = "Legend"
date_id = "txbDate"
figno_id = "txbFigureNo"
nombre_capa_ocultar_leyenda = "Google Satellite"
EXPORT_DPI = 300
EXPORTAR_COMO = "png"  # "png" or "pdf"

CREAR_PDF_COMBINADO = True
NOMBRE_PDF_COMBINADO = "All_Maps_Combined.pdf"
CARPETA_PDF_COMBINADO = ""  # Empty = first successful PDF's folder
```

The repository script originally contains an **HSM project-specific Excel path**. **Change `ruta_excel` before running it on another project.** The GHD template is also not automatically detected: set `layout_name` and the Item IDs to match the QGIS layout you actually use.

`EXPORTAR_COMO` controls the output type for **all** figures in that run. Set it to `"pdf"` if you want combined-PDF functionality. `CREAR_PDF_COMBINADO = True` does nothing for PNG exports. Image DPI is set by `EXPORT_DPI`; the script does not explicitly set PDF DPI.

## 6. Run the generator

1. Open QGIS and load the project containing the prepared layout and all required layers.
2. Confirm that the Excel workbook is complete and **closed or saved** so the latest values are available.
3. Open **Plugins → Python Console** in QGIS.
4. Open the console editor, load `QGIS_mapgenerator.py`, and run it. Alternatively, execute the file from the console using a suitable `exec` command.
5. Enter the map date when prompted (for example, `April 2026`). The same date is applied to every generated figure.
6. Watch the Python Console for configuration details, missing layers, and export results.
7. Open the exported files and inspect them visually before issuing them.

The script duplicates the template layout as `_TEMP_EXPORT` for each figure and removes the copy after export. If an existing layout already uses that temporary name, the script **deletes it** at startup. Do not use `_TEMP_EXPORT` as the name of a layout you need to keep.

## 7. How extent and scale work

| Extent layer | Scale | First map behavior |
|---|---|---|
| Blank | Blank | Keep the template extent and scale. |
| Blank | Provided | Keep the map center and apply the specified scale. |
| Provided | Blank | Zoom to the layer extent (automatic fit). |
| Provided | Provided | Zoom to the layer extent, then apply the specified scale. |

If the extent layer uses a different CRS from the map, the script transforms its bounding box into the map CRS before zooming. If the named extent layer cannot be found, it keeps the template extent and may still apply the requested scale.

**Caution:** The code uses `zoomToExtent`, which fits the layer bounding box within the map frame. The result can include margins due to the map frame aspect ratio. For a precise final scale, provide the scale denominator explicitly.

## 8. PDF merging

When `EXPORTAR_COMO = "pdf"` and `CREAR_PDF_COMBINADO = True`:

1. The script exports each figure as an individual PDF.
2. Only successful PDF exports are added to the merge list.
3. The PDFs are merged in the same order as the Excel rows.
4. The individual PDF files are retained.
5. The merged file is saved to `CARPETA_PDF_COMBINADO`, or, if that setting is blank, to the folder of the first successfully exported PDF.

If neither `pypdf` nor `PyPDF2` is installed, individual PDF export can still proceed, but the merge is skipped. If the output merged PDF already exists, the script replaces it after writing a temporary file. **Back up an existing combined file if it must be retained.**

## 9. Troubleshooting

| Symptom | Likely cause / action |
|---|---|
| `Excel file not found` | Update `ruta_excel` to the actual workbook location; check access to network drives. |
| `Template layout ... was not found` | Check the exact QGIS layout name against `layout_name`. |
| `No QgsLayoutItemMap was found` | Add at least one map item to the template layout. |
| Legend missing or ambiguous | Assign the correct `legend_id` Item ID; multiple legends require an unambiguous ID. |
| Label not updated | Confirm the item's ID and that it is a `QgsLayoutItemLabel`. Missing labels produce warnings rather than stopping. |
| Layer not found | Check spelling, layer name, and whether it is loaded in the current project. |
| Wrong layers on a map | Check `Maps` assignments, map Item ID sort order, and the layer triplets in Excel. |
| Wrong extent or scale | Check extent layer name, layer geometry, CRS, and scale denominator. |
| Unexpected legend order or appearance | Check Excel layer order, `HIDE` / `-`, template symbols, and QGIS version-specific legend behavior. |
| No combined PDF | Use `EXPORTAR_COMO = "pdf"`; enable merging; install `pypdf` or `PyPDF2`. |
| Output not written | Check directory permissions, file locks, and the export result printed in the console. |

## 10. Known limitations and operational cautions

- **QGIS version compatibility:** The script uses QGIS legend APIs that can vary between versions. Test with your installed version, especially custom symbols, patch shapes, and legend node ordering.
- **Project visibility changes:** `set_visibilidad_capas()` changes layer-tree visibility in the live QGIS project. The script restores the project title, **but does not restore the original layer visibility state**. Avoid saving the project afterward unless the resulting visibility is intentional.
- **Map item behavior:** Only the first map item's extent and scale are updated. Layer assignment is performed for every map item.
- **Legend behavior:** The legend is rebuilt, and template customizations are reapplied where possible; always check the exported legend. The legend is based on the first map and the script's layer-selection rules, including legend-only layers.
- **No full validation gate:** Missing layer names are reported, but the script continues; a figure may still be exported with incomplete content.
- **No guaranteed cleanup after unexpected exceptions:** A failure during figure generation may leave `_TEMP_EXPORT` in the project or leave visibility altered. Reopen an unsaved backup if necessary.
- **Outputs may be overwritten:** The same output filename is reused without a confirmation prompt. Keep backups of approved figures.
- **Project-specific paths:** The script is not plug-and-play until you update the workbook path and layout settings.
- **Data security:** Before publishing or sharing, remove project-specific network paths and do not commit confidential GIS data, client material, proprietary GHD templates, or other restricted information to a public repository. Follow your organization's sharing and intellectual property policies.
- **No automated visual QA:** Successful export does not guarantee that maps, legends, labels, or symbology are correct.

## 11. Recommended first-time test

Before running a large batch:

1. Make a copy of the QGIS project and approved layout.
2. Create an Excel workbook with **one** test figure and **two** layers.
3. Confirm the title, figure number, date, extent, scale, and legend.
4. Test `Maps` assignments if the layout contains multiple maps.
5. Export a PNG and inspect resolution and readability.
6. Switch to PDF, export, and test merging if needed.
7. Confirm that no required project visibility settings or layout elements were unintentionally changed.
8. Only then populate the workbook with the full figure list.

## 12. Suggested repository contents

```text
QGIS-map-generator/
├── QGIS_mapgenerator.py
├── README.md
├── QGIS_Map_Excel_Builder_EN.html
└── examples/
    └── map_configuration_example.xlsx  (optional, sanitized example)
```

The HTML builder can generate the required Excel workbook; a pre-filled sample workbook and the approved GHD layout are **not provided** with the script. If your team shares them separately, use the appropriate internal storage location and access controls.

## 13. Typical workflow summary

**Prepare QGIS project and GHD layout → Configure Excel → Update script settings → Run in QGIS Python Console → Review exported figures → Issue approved outputs.**

This tool is intended to reduce repetitive figure production, not replace technical review or GHD document quality checks.
