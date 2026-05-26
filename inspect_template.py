"""Paso 0: inspección de la hoja 'Diálisis' del libro maestro."""
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter

PLANTILLA = Path("plantilla/Nuevo_Reporte_a_modificar_con_nuevo_protocolo_equipos_criticos_2025.xlsm")
OUT = Path("inspeccion.md")

wb = openpyxl.load_workbook(PLANTILLA, keep_vba=True, data_only=False)

lines = []
lines.append("# Inspección de la plantilla maestra\n")
lines.append(f"Archivo: `{PLANTILLA.name}`\n")
lines.append(f"\n## Hojas del libro ({len(wb.sheetnames)})\n")
for s in wb.sheetnames:
    lines.append(f"- `{s}`")
lines.append("")

HOJA = "Diálisis"
if HOJA not in wb.sheetnames:
    lines.append(f"\n**ERROR**: hoja `{HOJA}` no encontrada.\n")
else:
    ws = wb[HOJA]
    lines.append(f"\n## Hoja `{HOJA}`\n")
    lines.append(f"- `max_row` = {ws.max_row}")
    lines.append(f"- `max_column` = {ws.max_column} ({get_column_letter(ws.max_column)})")
    lines.append(f"- `dimensions` = `{ws.dimensions}`")
    lines.append(f"- `sheet_state` = `{ws.sheet_state}`")

    # print_area
    lines.append(f"- `print_area` = `{ws.print_area}`")

    # page_setup
    ps = ws.page_setup
    lines.append("\n### PageSetup")
    lines.append(f"- `paperSize` = `{ps.paperSize}`  (1=Letter, 9=A4)")
    lines.append(f"- `orientation` = `{ps.orientation}`")
    lines.append(f"- `fitToWidth` = `{ps.fitToWidth}`")
    lines.append(f"- `fitToHeight` = `{ps.fitToHeight}`")
    lines.append(f"- `scale` = `{ps.scale}`")
    lines.append(f"- `horizontalCentered` = `{ws.print_options.horizontalCentered}`")
    lines.append(f"- `verticalCentered` = `{ws.print_options.verticalCentered}`")

    pm = ws.page_margins
    lines.append("\n### PageMargins (pulgadas)")
    lines.append(f"- left={pm.left}, right={pm.right}")
    lines.append(f"- top={pm.top}, bottom={pm.bottom}")
    lines.append(f"- header={pm.header}, footer={pm.footer}")

    # merged cells
    lines.append(f"\n### Celdas combinadas ({len(ws.merged_cells.ranges)})")
    for mr in sorted(str(r) for r in ws.merged_cells.ranges):
        lines.append(f"- `{mr}`")

    # column widths
    lines.append("\n### Anchos de columna (no-default)")
    for col_letter, dim in ws.column_dimensions.items():
        if dim.width is not None:
            lines.append(f"- {col_letter}: width={dim.width}")

    # row heights
    lines.append("\n### Altos de fila (no-default)")
    for idx, dim in sorted(ws.row_dimensions.items()):
        if dim.height is not None:
            lines.append(f"- fila {idx}: height={dim.height}")

    # celdas con valor (no vacías)
    lines.append("\n### Celdas con valor / fórmula")
    lines.append("| Coord | Valor | Fórmula | Fuente | Alineación |")
    lines.append("|-------|-------|---------|--------|------------|")
    for row in ws.iter_rows():
        for c in row:
            if c.value is None:
                continue
            val = str(c.value).replace("\n", " ⏎ ").replace("|", "\\|")
            if len(val) > 60:
                val = val[:57] + "..."
            is_formula = isinstance(c.value, str) and c.value.startswith("=")
            formula = "sí" if is_formula else ""
            font = c.font
            font_desc = f"{font.name} {font.size}{'B' if font.bold else ''}{'I' if font.italic else ''}"
            align = c.alignment
            align_desc = f"h={align.horizontal} v={align.vertical} wrap={align.wrap_text}"
            lines.append(f"| `{c.coordinate}` | {val} | {formula} | {font_desc} | {align_desc} |")

    # mapeo esperado vs realidad
    lines.append("\n### Mapeo de campos del formulario")
    mapeo = {
        "Carpeta N°": "K2",
        "Servicio": "C6",
        "Equipo": "C7",
        "Marca": "C8",
        "Modelo": "G8",
        "N° Serie": "J6",
        "N° Inventario": "J7",
        "Fecha": "J8",
    }
    lines.append("| Campo | Celda esperada | Valor actual | Comentario |")
    lines.append("|-------|----------------|--------------|------------|")
    for campo, coord in mapeo.items():
        cell = ws[coord]
        v = cell.value
        v_str = (str(v).replace("|", "\\|").replace("\n", " ⏎ ")) if v is not None else "_(vacía)_"
        if len(v_str) > 80:
            v_str = v_str[:77] + "..."
        is_vlookup = isinstance(v, str) and "VLOOKUP" in v.upper()
        comentario = "VLOOKUP a libro externo (sobrescribir)" if is_vlookup else ""
        lines.append(f"| {campo} | `{coord}` | {v_str} | {comentario} |")

    # rango impreso aproximado (para zoom debug)
    lines.append("\n### Resumen")
    nonempty = [(c.coordinate, c.value) for row in ws.iter_rows() for c in row if c.value is not None]
    lines.append(f"- Total de celdas con valor: {len(nonempty)}")
    lines.append(f"- Primera celda no vacía: `{nonempty[0][0]}`" if nonempty else "- ninguna")
    lines.append(f"- Última celda no vacía: `{nonempty[-1][0]}`" if nonempty else "")

OUT.write_text("\n".join(lines), encoding="utf-8")
print(f"Escrito {OUT} ({OUT.stat().st_size} bytes)")
