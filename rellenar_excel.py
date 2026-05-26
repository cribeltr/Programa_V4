"""Rellena la hoja 'Diálisis' de la plantilla maestra y exporta a PDF
usando Excel via COM (pywin32).  Solo funciona en Windows con Microsoft
Excel instalado.
"""
from __future__ import annotations

import re
import shutil
import sys
import threading
from datetime import datetime
from pathlib import Path
from typing import Dict

import openpyxl

ROOT = Path(__file__).parent.resolve()
PLANTILLA = ROOT / "plantilla" / "Nuevo_Reporte_a_modificar_con_nuevo_protocolo_equipos_criticos_2025.xlsm"
REPORTES_DIR = ROOT / "reportes"

HOJA = "Diálisis"

CELDAS: Dict[str, str] = {
    "carpeta": "K2",
    "servicio": "C6",
    "equipo": "C7",
    "marca": "C8",
    "modelo": "G8",
    "serie": "J6",
    "inventario": "J7",
    "fecha": "J8",
}

CAMPOS_OBLIGATORIOS = list(CELDAS.keys())

# Solo se permite 1 instancia de Excel a la vez para evitar carreras COM.
_excel_lock = threading.Lock()


class GeneradorError(RuntimeError):
    pass


def _normalizar_carpeta(valor: str) -> str:
    """Solo alfanuméricos, '-' y '_' para el nombre de archivo."""
    limpio = re.sub(r"[^A-Za-z0-9_-]+", "_", valor.strip())
    return limpio.strip("_") or "sincarpeta"


def _formatear_fecha(valor: str) -> str:
    """De 'YYYY-MM-DD' (HTML date) a 'dd/mm/aaaa'.  Si ya viene en
    formato chileno, se conserva tal cual."""
    valor = (valor or "").strip()
    if not valor:
        return ""
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(valor, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return valor


def validar_datos(datos: dict) -> Dict[str, str]:
    """Verifica campos obligatorios y devuelve un dict limpio."""
    limpio: Dict[str, str] = {}
    for campo in CAMPOS_OBLIGATORIOS:
        valor = (datos.get(campo) or "").strip() if isinstance(datos.get(campo), str) else datos.get(campo)
        if not valor:
            raise GeneradorError(f"Campo obligatorio faltante: '{campo}'")
        limpio[campo] = str(valor).strip()
    limpio["fecha"] = _formatear_fecha(limpio["fecha"])
    return limpio


def _prelimpiar_hojas(xlsm: Path) -> None:
    """Elimina con openpyxl todas las hojas distintas de 'Diálisis' para
    que el libro abierto en Excel sea liviano y no contenga otras hojas
    que puedan exportarse por error."""
    wb = openpyxl.load_workbook(xlsm, keep_vba=True, data_only=False)
    if HOJA not in wb.sheetnames:
        wb.close()
        raise GeneradorError(f"La plantilla no contiene la hoja '{HOJA}'.")
    for nombre in list(wb.sheetnames):
        if nombre != HOJA:
            del wb[nombre]
    wb.active = wb.sheetnames.index(HOJA)
    wb.save(xlsm)
    wb.close()


def generar_pdf(datos: dict, *, salida_dir: Path | None = None) -> Path:
    """Genera el PDF del reporte de mantención de diálisis.

    Devuelve la ruta absoluta al PDF generado.
    """
    if sys.platform != "win32":
        raise GeneradorError(
            "Esta aplicación requiere Microsoft Excel + pywin32 en Windows. "
            f"Plataforma detectada: {sys.platform}."
        )

    if not PLANTILLA.exists():
        raise GeneradorError(f"No se encontró la plantilla: {PLANTILLA}")

    datos = validar_datos(datos)
    salida_dir = (salida_dir or REPORTES_DIR).resolve()
    salida_dir.mkdir(parents=True, exist_ok=True)

    carpeta_limpio = _normalizar_carpeta(datos["carpeta"])
    stamp = datetime.now().strftime("%Y%m%d")
    pdf_out = (salida_dir / f"Reporte_Dialisis_{carpeta_limpio}_{stamp}.pdf").resolve()

    # Copia trabajable de la plantilla
    tmp_xlsm = (salida_dir / f".tmp_{carpeta_limpio}_{datetime.now().strftime('%H%M%S%f')}.xlsm").resolve()
    shutil.copy(PLANTILLA, tmp_xlsm)

    try:
        _prelimpiar_hojas(tmp_xlsm)
    except Exception:
        tmp_xlsm.unlink(missing_ok=True)
        raise

    # Imports diferidos: pywin32 solo carga en Windows.
    import pythoncom
    import win32com.client as win32

    with _excel_lock:
        pythoncom.CoInitialize()
        excel = None
        wb = None
        try:
            excel = win32.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.AskToUpdateLinks = False
            # msoAutomationSecurityForceDisable: deshabilita macros
            excel.AutomationSecurity = 3
            try:
                excel.EnableEvents = False
            except Exception:
                pass

            wb = excel.Workbooks.Open(
                str(tmp_xlsm),
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
            )

            try:
                ws = wb.Worksheets(HOJA)
            except Exception as exc:
                raise GeneradorError(f"No se pudo abrir la hoja '{HOJA}': {exc}") from exc

            for campo, coord in CELDAS.items():
                ws.Range(coord).Value = datos[campo]

            ws.PageSetup.PaperSize = 1            # xlPaperLetter
            ws.PageSetup.Orientation = 1          # xlPortrait
            ws.PageSetup.Zoom = False
            ws.PageSetup.FitToPagesWide = 1
            ws.PageSetup.FitToPagesTall = 1

            ws.ExportAsFixedFormat(
                Type=0,                            # xlTypePDF
                Filename=str(pdf_out),
                Quality=0,                         # xlQualityStandard
                IncludeDocProperties=False,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )

            wb.Close(SaveChanges=False)
            wb = None
        except GeneradorError:
            raise
        except Exception as exc:
            raise GeneradorError(f"Error generando PDF con Excel: {exc}") from exc
        finally:
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if excel is not None:
                    excel.Quit()
            except Exception:
                pass
            del excel
            pythoncom.CoUninitialize()
            tmp_xlsm.unlink(missing_ok=True)

    if not pdf_out.exists():
        raise GeneradorError("Excel no produjo el PDF esperado.")

    return pdf_out
