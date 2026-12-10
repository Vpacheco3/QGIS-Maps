from qgis.core import (
    QgsProject, QgsLayoutExporter, QgsLayoutItemLabel, QgsLayoutItemLegend,
    QgsLayoutItemMap, QgsLegendStyle, QgsSymbolLegendNode, QgsRasterLayer,
    QgsMapLayerLegendUtils, QgsLegendModel
)
from qgis.PyQt.QtWidgets import QApplication, QInputDialog, QLineEdit
from openpyxl import load_workbook
import os
import time

# ============================================================
# PDF MERGING LIBRARY
# ============================================================
# Try pypdf first and fall back to PyPDF2 if it is not installed.
try:
    from pypdf import PdfReader, PdfWriter
    PDF_LIBRARY = "pypdf"
except ImportError:
    try:
        from PyPDF2 import PdfReader, PdfWriter
        PDF_LIBRARY = "PyPDF2"
    except ImportError:
        PdfReader = None
        PdfWriter = None
        PDF_LIBRARY = None

# ============================================================
# CONFIGURATION
# ============================================================
ruta_excel = (
    r"G:\85\0101202\18 - Workshare\Proyectos"
    r"\12655231 HSM Dam Breach Analysis"
    r"\02_GIS\00_Figures\maps2.xlsx"
)
layout_name = "template_hor"
temp_layout_name = "_TEMP_EXPORT"
titulo_id = "txbTitle1"
legend_id = "Legend"
date_id = "txbDate"
figno_id = "txbFigureNo"
nombre_capa_ocultar_leyenda = "Google Satellite"
EXPORT_DPI = 300
EXPORTAR_COMO = "png"

# ============================================================
# COMBINED PDF CONFIGURATION
# ============================================================
# Enable or disable combined PDF creation.
CREAR_PDF_COMBINADO = True
# Combined PDF filename.
NOMBRE_PDF_COMBINADO = "HSM_All_Maps_Combined.pdf"
# If empty, save the combined PDF in the folder containing the
# first successfully exported PDF.
CARPETA_PDF_COMBINADO = ""

# ============================================================
# REQUEST DATE
# ============================================================
fecha, ok = QInputDialog.getText(
    None, "Map Date", "Enter the map date (e.g. April 2026):",
    QLineEdit.Normal, "April 2026"
)
if not ok or not fecha.strip():
    raise Exception("No date entered. Script cancelled.")
fecha = fecha.strip()
print(f" -> Date set to: '{fecha}'\n")

# ============================================================
# GENERAL FUNCTIONS
# ============================================================
def obtener_capas_por_nombre(nombres_capas):
    """Find layers anywhere in the project layer tree (case-insensitive)."""
    project = QgsProject.instance()
    root = project.layerTreeRoot()
    nombres_objetivo = {nombre.lower() for nombre in nombres_capas}
    capas_seleccionadas = []
    encontradas = set()

    def buscar_layers(nodo):
        if nodo.nodeType() == nodo.NodeLayer:
            layer = nodo.layer()
            if layer and layer.name().lower() in nombres_objetivo:
                capas_seleccionadas.append(layer)
                encontradas.add(layer.name().lower())
        elif nodo.nodeType() == nodo.NodeGroup:
            for child in nodo.children():
                buscar_layers(child)

    buscar_layers(root)
    for nombre in nombres_capas:
        if nombre.lower() not in encontradas:
            print(f" NOT FOUND in layer tree: '{nombre}'")
    return capas_seleccionadas


def buscar_capa_por_nombre(nombre_capa):
    """Find a layer by exact name, ignoring case."""
    nombre_capa = nombre_capa.lower()
    root = QgsProject.instance().layerTreeRoot()
    for node in root.findLayers():
        layer = node.layer()
        if layer and layer.name().lower() == nombre_capa:
            return layer
    return None


def set_visibilidad_capas(capas_activas):
    """Enable only the supplied layers."""
    root = QgsProject.instance().layerTreeRoot()
    activas_ids = {capa.id() for capa in capas_activas}
    for node in root.findLayers():
        node.setItemVisibilityChecked(node.layerId() in activas_ids)


def actualizar_label(layout, item_id, nuevo_texto):
    """Update a QgsLayoutItemLabel using its Item ID."""
    item = layout.itemById(item_id)
    if item is None:
        print(f" WARNING: Item '{item_id}' not found in layout. Skipping.")
        return
    if not isinstance(item, QgsLayoutItemLabel):
        print(f" WARNING: Item '{item_id}' is not a label. Skipping.")
        return
    item.setText(nuevo_texto)
    item.refresh()


def ajustar_extent_mapa(mapa, extent_layer_name, escala=None):
    """Map extent and scale behavior:
    - No extent or scale: retain the layout template map settings.
    - Scale only: retain the center and apply the scale.
    - Extent only: center on the layer and auto-fit.
    - Extent and scale: center on the layer, then apply the scale.
    """
    if not extent_layer_name:
        if escala:
            mapa.setScale(escala)
            print(f" Scale set to 1:{int(escala)}")
        else:
            print(" Extent and scale empty. Keeping template map settings.")
        return
    layer = buscar_capa_por_nombre(extent_layer_name)
    if layer is None:
        print(f" WARNING: Extent layer '{extent_layer_name}' not found. Keeping template extent.")
        if escala:
            mapa.setScale(escala)
            print(f" Scale set to 1:{int(escala)}")
        return
    extent = layer.extent()
    from qgis.core import QgsCoordinateTransform
    if layer.crs() != mapa.crs():
        transform = QgsCoordinateTransform(layer.crs(), mapa.crs(), QgsProject.instance())
        extent = transform.transformBoundingBox(extent)
    mapa.zoomToExtent(extent)
    print(f" Map centered on layer '{extent_layer_name}'")
    if escala:
        mapa.setScale(escala)
        print(f" Scale set to 1:{int(escala)}")
    else:
        print(f" Scale auto-fit: 1:{int(mapa.scale())}")

# ============================================================
# MAPS AND LEGEND
# ============================================================
def _parse_mapas(valor):
    """Interpret the Excel Maps column.
    Empty: all maps and legend.
    0: legend only.
    1: Map 1.
    2: Map 2.
    1,2: Maps 1 and 2.
    0,1: Map 1 and legend.
    0,2: Map 2 and legend.
    0,1,2: Maps 1 and 2 and legend.
    """
    if valor is None:
        return None
    s = str(valor).strip()
    if not s:
        return None
    try:
        return {int(x.strip()) for x in s.split(",") if x.strip()}
    except ValueError:
        print(f" WARNING: Invalid Maps value '{valor}'. It will be treated as empty.")
        return None


def _save_legend_fonts(legend):
    """Save the legend's original fonts."""
    return {
        style: legend.styleFont(style)
        for style in [
            QgsLegendStyle.Style.Title, QgsLegendStyle.Style.Group,
            QgsLegendStyle.Style.Subgroup, QgsLegendStyle.Style.SymbolLabel,
            QgsLegendStyle.Style.Hidden
        ]
    }


def buscar_leyenda_layout(layout, legend_item_id=None):
    """Find a legend safely.
    1. Try the specified Item ID.
    2. If it is absent and there is only one legend, use that legend.
    3. If multiple legends exist, stop to avoid editing the wrong one.
    """
    if layout is None:
        raise Exception("No valid layout was provided.")
    if legend_item_id:
        item = layout.itemById(legend_item_id)
        if isinstance(item, QgsLayoutItemLegend):
            return item
        if item is not None:
            print(f" WARNING: Item ID '{legend_item_id}' exists, but it is not a legend. Type: {type(item).__name__}")
    leyendas_encontradas = [item for item in layout.items() if isinstance(item, QgsLayoutItemLegend)]
    if len(leyendas_encontradas) == 1:
        legend = leyendas_encontradas[0]
        id_detectado = legend.id().strip() if legend.id() else "(no Item ID)"
        print(f" WARNING: Legend ID '{legend_item_id}' not found. Using the only legend in '{layout.name()}': '{id_detectado}'.")
        return legend
    if len(leyendas_encontradas) == 0:
        raise Exception(f"No legend was found in layout '{layout.name()}'.")
    ids = [legend.id().strip() if legend.id() else "(no Item ID)" for legend in leyendas_encontradas]
    raise Exception(
        f"No legend with Item ID '{legend_item_id}' was found. "
        f"The layout contains multiple legends: {ids}. Assign a unique Item ID."
    )


def _get_template_legend_customs(layout_template, legend_item_id):
    """Read custom symbols and patch shapes from the template layout legend."""
    legend = buscar_leyenda_layout(layout_template, legend_item_id)
    customs = {}
    model = legend.model()
    root = model.rootGroup()
    for node in root.findLayers():
        layer = node.layer()
        if layer is None:
            continue
        subnodes = model.layerLegendNodes(node)
        for sub in subnodes:
            if isinstance(sub, QgsSymbolLegendNode):
                custom_sym = sub.customSymbol()
                patch = sub.patchShape()
                if custom_sym or patch:
                    customs[layer.name().lower()] = {
                        "symbol": custom_sym.clone() if custom_sym else None,
                        "patch": patch
                    }
                    print(
                        f" Template custom found: '{layer.name()}'"
                        f" | symbol: {'YES' if custom_sym else '-'}"
                        f" | patch: {'YES' if patch else '-'}"
                    )
    return customs


def actualizar_leyenda(layout, legend_item_id, mapa, leyendas=None,
                       capa_ocultar=None, customs=None, orden_capas=None):
    """Rebuild the legend while preserving:
    - Excel layer order.
    - Custom labels.
    - HIDE layers.
    - Legend-only layers.
    - Custom symbols from the template.
    """
    legend = buscar_leyenda_layout(layout, legend_item_id)
    rect_original = legend.rect()
    pos_original = legend.pos()
    fonts_guardadas = _save_legend_fonts(legend)
    legend.setLegendFilterByMapEnabled(False)
    legend.setAutoUpdateModel(False)
    model: QgsLegendModel = legend.model()
    model.rootGroup().clear()
    mapa_layers = {layer.name().lower(): layer for layer in mapa.layers()}
    if orden_capas:
        capas_ordenadas = []
        usadas = set()
        project = QgsProject.instance()
        for nombre in orden_capas:
            nombre_lower = nombre.lower()
            if nombre_lower in usadas:
                continue
            if nombre_lower in mapa_layers:
                capas_ordenadas.append(mapa_layers[nombre_lower])
                usadas.add(nombre_lower)
            else:
                # Find layers used only in the legend.
                for lyr in project.mapLayers().values():
                    if lyr.name().lower() == nombre_lower:
                        capas_ordenadas.append(lyr)
                        usadas.add(nombre_lower)
                        print(f" Legend-only layer inserted at Excel position: '{lyr.name()}'")
                        break
        # Append remaining map layers.
        for layer in mapa.layers():
            if layer.name().lower() not in usadas:
                capas_ordenadas.append(layer)
                usadas.add(layer.name().lower())
    else:
        capas_ordenadas = list(mapa.layers())
    nodos_para_refrescar = []
    for contador, layer in enumerate(capas_ordenadas, start=1):
        if contador % 3 == 0:
            QApplication.processEvents()
        if capa_ocultar and layer == capa_ocultar:
            continue
        if leyendas and leyendas.get(layer.name().lower(), "").upper() == "HIDE":
            continue
        model.rootGroup().addLayer(layer)
        nuevo_nombre = leyendas.get(layer.name().lower()) if leyendas else None
        legend_node = model.rootGroup().findLayer(layer)
        if not legend_node:
            continue
        if nuevo_nombre == "-":
            legend_node.setCustomProperty("legend/title-style", "hidden")
        elif nuevo_nombre:
            legend_node.removeCustomProperty("legend/title-style")
            legend_node.setCustomProperty("legend/title-label", nuevo_nombre)
        subnodos = model.layerLegendNodes(legend_node)
        indices_visibles = []
        for i, subnode in enumerate(subnodos):
            texto = str(subnode.data(0)) if subnode.data(0) else ""
            if texto.strip() in ("", "-"):
                continue
            if nuevo_nombre and nuevo_nombre != "-" and texto.lower() == layer.name().lower():
                subnode.setUserLabel(nuevo_nombre)
            indices_visibles.append(i)
        if isinstance(layer, QgsRasterLayer):
            indices_visibles = [
                i for i in indices_visibles
                if subnodos[i].data(0) and "Band" not in str(subnodos[i].data(0))
            ]
        QgsMapLayerLegendUtils.setLegendNodeOrder(legend_node, indices_visibles)
        nodos_para_refrescar.append(legend_node)
    for legend_node in nodos_para_refrescar:
        model.refreshLayerLegend(legend_node)
    if customs:
        for layer in capas_ordenadas:
            if layer.name().lower() not in customs:
                continue
            legend_node = model.rootGroup().findLayer(layer)
            if not legend_node:
                continue
            info = customs[layer.name().lower()]
            subnodos_post = model.layerLegendNodes(legend_node)
            for sub in subnodos_post:
                if isinstance(sub, QgsSymbolLegendNode):
                    if info["symbol"]:
                        sub.setCustomSymbol(info["symbol"].clone())
                    if info["patch"]:
                        sub.setPatchShape(info["patch"])
    # Restore visual formatting.
    legend.setRect(rect_original)
    legend.setPos(pos_original)
    for style, font in fonts_guardadas.items():
        legend.setStyleFont(style, font)
    legend.refresh()
    QApplication.processEvents()

# ============================================================
# READ CONFIGURATION FROM EXCEL
# ============================================================
def leer_config_excel(ruta):
    """Expected spreadsheet structure:
    A: Title
    B: Figure number
    C: Export folder
    D: Output filename
    E: Extent layer name
    F: Scale
    From G onward: Layer / Legend / Maps
    """
    if not os.path.isfile(ruta):
        raise FileNotFoundError(f"Excel file not found:\n{ruta}")
    wb = None
    try:
        wb = load_workbook(ruta, read_only=True, data_only=True)
        ws = wb.active
        configs = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None or str(row[0]).strip() == "":
                break
            titulo = str(row[0]).strip()
            fig_no = str(row[1]).strip() if row[1] else ""
            carpeta_export = str(row[2]).strip() if row[2] else ""
            nombre_archivo = str(row[3]).strip() if row[3] else ""
            if not carpeta_export:
                raise ValueError(f"Figure '{titulo}' has no Export folder.")
            if not nombre_archivo:
                raise ValueError(f"Figure '{titulo}' has no Output filename.")
            ruta_export = os.path.join(carpeta_export, f"{nombre_archivo}.{EXPORTAR_COMO}")
            extent_layer = (
                str(row[4]).strip()
                if len(row) > 4 and row[4] and str(row[4]).strip() else ""
            )
            escala_raw = row[5] if len(row) > 5 else None
            escala = None
            if escala_raw not in (None, ""):
                try:
                    escala = float(str(escala_raw).strip())
                except ValueError:
                    print(f" WARNING: Invalid scale '{escala_raw}' for '{titulo}'. Scale will be ignored.")
            resto = [str(c).strip() if c is not None else "" for c in row[6:]]
            capas_on = []
            leyendas = {}
            mapas_por_capa = {}
            i = 0
            while i < len(resto):
                nombre_capa = resto[i] if i < len(resto) else ""
                nombre_leyenda = resto[i + 1] if i + 1 < len(resto) else ""
                mapas_str = resto[i + 2] if i + 2 < len(resto) else ""
                if nombre_capa:
                    capas_on.append(nombre_capa)
                    leyendas[nombre_capa.lower()] = nombre_leyenda if nombre_leyenda else nombre_capa
                    mapas_por_capa[nombre_capa.lower()] = _parse_mapas(mapas_str)
                i += 3
            extent_info = f" | Extent: {extent_layer}" if extent_layer else ""
            escala_info = f" | Scale: 1:{int(escala)}" if escala else ""
            print(f" Config read: {titulo} | Fig: {fig_no}{extent_info}{escala_info}")
            print(f" Layers: {capas_on}")
            for capa in capas_on:
                asig = mapas_por_capa.get(capa.lower())
                if asig is None:
                    asig_str = "All maps + legend"
                elif asig == {0}:
                    asig_str = "Legend only"
                else:
                    real_maps = sorted(asig - {0})
                    legend_flag = " + legend" if 0 in asig else ""
                    asig_str = f"Maps {real_maps}{legend_flag}"
                print(f" {capa} -> {asig_str}")
            configs.append({
                "titulo": titulo, "fig_no": fig_no, "ruta": ruta_export,
                "extent_layer": extent_layer, "escala": escala,
                "capas_on": capas_on, "leyendas": leyendas,
                "mapas_por_capa": mapas_por_capa, "formato": EXPORTAR_COMO.lower()
            })
        return configs
    finally:
        if wb:
            wb.close()


def validar_capas(configs):
    """Check that the layers listed in Excel exist in the QGIS project."""
    all_layer_names = {layer.name().lower() for layer in QgsProject.instance().mapLayers().values()}
    hay_errores = False
    for config in configs:
        for capa in config["capas_on"]:
            if capa.lower() not in all_layer_names:
                print(f" WARNING: Layer '{capa}' not found (map: '{config['titulo']}')")
                hay_errores = True
    if not hay_errores:
        print("All layer names validated successfully.")
    return not hay_errores

# ============================================================
# EXPORT FIGURE
# ============================================================
def exportar_figura(exporter, config):
    """Export each figure individually."""
    carpeta = os.path.dirname(config["ruta"])
    if carpeta and not os.path.exists(carpeta):
        os.makedirs(carpeta)
        print(f" Folder created: {carpeta}")
    print(f" Exporting as {config['formato'].upper()} -> {config['ruta']}")
    if config["formato"] == "pdf":
        pdf_settings = QgsLayoutExporter.PdfExportSettings()
        pdf_settings.exportMetadata = True
        result = exporter.exportToPdf(config["ruta"], pdf_settings)
    else:
        img_settings = QgsLayoutExporter.ImageExportSettings()
        img_settings.dpi = EXPORT_DPI
        result = exporter.exportToImage(config["ruta"], img_settings)
    print(f" Export result code: {result}")
    return result

# ============================================================
# MERGE PDF FILES
# ============================================================
def combinar_pdfs(rutas_pdf, ruta_salida):
    """Merge individual PDFs in Excel order without deleting the originals."""
    if PdfReader is None or PdfWriter is None:
        print("PDF merge skipped because neither 'pypdf' nor 'PyPDF2' is installed.")
        print("Install pypdf from the QGIS/OSGeo4W Python terminal with:")
        print("python -m pip install pypdf")
        return False
    if not rutas_pdf:
        print("No successfully exported PDFs are available to combine.")
        return False
    ruta_salida_abs = os.path.normcase(os.path.abspath(ruta_salida))
    rutas_validas = []
    for ruta_pdf in rutas_pdf:
        ruta_abs = os.path.normcase(os.path.abspath(ruta_pdf))
        # Avoid including an earlier combined PDF.
        if ruta_abs == ruta_salida_abs:
            continue
        if os.path.isfile(ruta_pdf):
            rutas_validas.append(ruta_pdf)
        else:
            print(f" Missing PDF omitted from combined file: {ruta_pdf}")
    if not rutas_validas:
        print("No valid PDFs were found to combine.")
        return False
    carpeta_salida = os.path.dirname(ruta_salida)
    if carpeta_salida and not os.path.exists(carpeta_salida):
        os.makedirs(carpeta_salida)
    writer = PdfWriter()
    archivos_abiertos = []
    ruta_temporal = ruta_salida + ".tmp"
    try:
        for numero, ruta_pdf in enumerate(rutas_validas, start=1):
            print(f" Adding PDF [{numero}/{len(rutas_validas)}]: {os.path.basename(ruta_pdf)}")
            archivo_pdf = open(ruta_pdf, "rb")
            archivos_abiertos.append(archivo_pdf)
            reader = PdfReader(archivo_pdf)
            if len(reader.pages) == 0:
                print(f" PDF has no pages and was omitted: {ruta_pdf}")
                continue
            for page in reader.pages:
                writer.add_page(page)
        if len(writer.pages) == 0:
            print("The individual PDFs contain no valid pages.")
            return False
        # Write to a temporary file first.
        with open(ruta_temporal, "wb") as archivo_salida:
            writer.write(archivo_salida)
        # Replace the previous combined PDF.
        if os.path.exists(ruta_salida):
            os.remove(ruta_salida)
        os.replace(ruta_temporal, ruta_salida)
        print("\nCombined PDF created successfully:")
        print(f" {ruta_salida}")
        print(f" Individual PDFs included: {len(rutas_validas)}")
        print(f" Total pages: {len(writer.pages)}")
        print(f" Library used: {PDF_LIBRARY}")
        return True
    except Exception as error:
        print("\nError while combining PDFs:")
        print(f" {error}")
        if os.path.exists(ruta_temporal):
            try:
                os.remove(ruta_temporal)
            except Exception:
                pass
        return False
    finally:
        for archivo_pdf in archivos_abiertos:
            try:
                archivo_pdf.close()
            except Exception:
                pass

# ============================================================
# EXECUTION
# ============================================================
print("Reading configuration from Excel...")
configs = leer_config_excel(ruta_excel)
print(f"\n -> {len(configs)} figure(s) found in Excel.\n")
print("Validating layer names...")
validar_capas(configs)
project = QgsProject.instance()
layout_manager = project.layoutManager()
layout_template = layout_manager.layoutByName(layout_name)
if layout_template is None:
    raise Exception(f"Template layout '{layout_name}' was not found.")
print(f"\nTemplate layout found: '{layout_name}'")
print("\nReading custom symbols from template legend...")
customs = _get_template_legend_customs(layout_template, legend_id)
print(f" -> {len(customs)} custom symbol(s) found: {list(customs.keys())}")
layout_viejo = layout_manager.layoutByName(temp_layout_name)
if layout_viejo:
    layout_manager.removeLayout(layout_viejo)
    print(f"\nPrevious temporary layout deleted: '{temp_layout_name}'")
capa_fondo = buscar_capa_por_nombre(nombre_capa_ocultar_leyenda)
if capa_fondo:
    print(f"\nBackground layer found: '{capa_fondo.name()}'")
else:
    print(f"\nWARNING: Background layer '{nombre_capa_ocultar_leyenda}' not found. It will be ignored.")
titulo_original = QgsProject.instance().title()
print(f"\nProject title saved: '{titulo_original}'")
errores = []
# Store only individual PDFs that were exported successfully.
pdfs_exportados = []

# ============================================================
# GENERATE FIGURES
# ============================================================
for idx, config in enumerate(configs):
    print(f"\n[{idx + 1}/{len(configs)}] Generating: {config['titulo']} | Fig: {config['fig_no']}")
    layout_copia = layout_manager.duplicateLayout(layout_template, temp_layout_name)
    if layout_copia is None:
        print(" Could not duplicate template layout. Skipping.")
        errores.append(config["titulo"])
        continue
    print(f" Working copy created: '{temp_layout_name}'")
    exporter = QgsLayoutExporter(layout_copia)
    mapas = sorted(
        [item for item in layout_copia.items() if isinstance(item, QgsLayoutItemMap)],
        key=lambda mapa: mapa.id()
    )
    if not mapas:
        layout_manager.removeLayout(layout_copia)
        raise Exception("No QgsLayoutItemMap was found in the layout.")
    print(f" {len(mapas)} map(s) found: {[mapa.id() for mapa in mapas]}")
    mapa_principal = mapas[0]
    todas_capas_obj = obtener_capas_por_nombre(config["capas_on"])
    capas_dict = {capa.name().lower(): capa for capa in todas_capas_obj}
    if not todas_capas_obj:
        print(" No layers found. Skipping.")
        errores.append(config["titulo"])
        layout_manager.removeLayout(layout_copia)
        continue
    # Configure the layers for each map.
    for i, mapa in enumerate(mapas):
        map_num = i + 1
        capas_este_mapa = []
        for nombre in config["capas_on"]:
            asignacion = config["mapas_por_capa"].get(nombre.lower())
            if asignacion is not None:
                # Zero represents the legend.
                map_nums = asignacion - {0}
                # If the set contains only zero, the layer is not shown on any map.
                if not map_nums:
                    continue
                if map_num not in map_nums:
                    continue
            # None means all maps.
            if nombre.lower() in capas_dict:
                capas_este_mapa.append(capas_dict[nombre.lower()])
        # Always include the background layer.
        if capa_fondo and capa_fondo not in capas_este_mapa:
            capas_este_mapa.append(capa_fondo)
        mapa.setLayers(capas_este_mapa)
        layer_names = [capa.name() for capa in capas_este_mapa if capa != capa_fondo]
        print(f" Map {map_num} ('{mapa.id()}') -> {layer_names}")
    ajustar_extent_mapa(mapa_principal, config["extent_layer"], config["escala"])
    todas_con_fondo = list(todas_capas_obj)
    if capa_fondo and capa_fondo not in todas_con_fondo:
        todas_con_fondo.append(capa_fondo)
    set_visibilidad_capas(todas_con_fondo)
    layout_copia.refresh()
    QApplication.processEvents()
    actualizar_label(layout_copia, titulo_id, config["titulo"])
    actualizar_label(layout_copia, date_id, fecha)
    actualizar_label(layout_copia, figno_id, config["fig_no"])
    # Preserve the original logic:
    # - Empty assignment: include in legend.
    # - Map 1 assignment: include in legend.
    # - Zero assignment: include in legend.
    orden_map1 = [
        nombre for nombre in config["capas_on"]
        if config["mapas_por_capa"].get(nombre.lower()) is None
        or 1 in config["mapas_por_capa"].get(nombre.lower(), set())
        or 0 in config["mapas_por_capa"].get(nombre.lower(), set())
    ]
    actualizar_leyenda(
        layout_copia, legend_id, mapa_principal,
        leyendas=config["leyendas"], capa_ocultar=capa_fondo,
        customs=customs, orden_capas=orden_map1
    )
    layout_copia.refresh()
    QApplication.processEvents()
    time.sleep(0.3)
    result = exportar_figura(exporter, config)
    if result != QgsLayoutExporter.Success:
        print(f" Export error (code: {result})")
        errores.append(config["titulo"])
    else:
        print(f" Exported successfully -> {config['ruta']}")
        # Record only successfully exported PDFs.
        if config["formato"] == "pdf" and os.path.isfile(config["ruta"]):
            pdfs_exportados.append(config["ruta"])
    layout_manager.removeLayout(layout_copia)
    print(f" Working copy deleted: '{temp_layout_name}'")

# ============================================================
# RESTORE PROJECT
# ============================================================
QgsProject.instance().setTitle(titulo_original)
print(f"\nProject title restored to: '{titulo_original}'")

# ============================================================
# CREATE COMBINED PDF
# ============================================================
ruta_pdf_combinado = None
pdf_combinado_creado = False
if CREAR_PDF_COMBINADO and EXPORTAR_COMO.lower() == "pdf":
    print("\n" + "=" * 50)
    print("CREATING COMBINED PDF")
    print("=" * 50)
    if pdfs_exportados:
        if CARPETA_PDF_COMBINADO.strip():
            carpeta_combinado = CARPETA_PDF_COMBINADO.strip()
        else:
            carpeta_combinado = os.path.dirname(pdfs_exportados[0])
        ruta_pdf_combinado = os.path.join(carpeta_combinado, NOMBRE_PDF_COMBINADO)
        pdf_combinado_creado = combinar_pdfs(pdfs_exportados, ruta_pdf_combinado)
    else:
        print("Combined PDF was not created because no PDFs were exported successfully.")
elif EXPORTAR_COMO.lower() != "pdf":
    print(f"\nCombined PDF skipped because the selected format is '{EXPORTAR_COMO}'.")

# ============================================================
# FINAL SUMMARY
# ============================================================
print("\n" + "=" * 50)
print("PROCESS COMPLETED")
print(f" Exported: {len(configs) - len(errores)}/{len(configs)}")
if errores:
    print(f" With errors ({len(errores)}):")
    for error_titulo in errores:
        print(f" - {error_titulo}")
if EXPORTAR_COMO.lower() == "pdf" and CREAR_PDF_COMBINADO:
    if pdf_combinado_creado:
        print(" Combined PDF: created")
        print(f" {ruta_pdf_combinado}")
    else:
        print(" Combined PDF: not created")
print("=" * 50)
