# Reporte de Mantención · Diálisis

Aplicación web local que genera el **Reporte Técnico de Mantención de Máquina
de Diálisis** del Hospital Hernán Henríquez Aravena (Temuco) a partir de la
plantilla oficial `.xlsm`, exportando un PDF tamaño Carta **pixel-perfect**
respecto al export manual desde Excel en Windows.

## Requisitos

- **Windows 10/11** (no funciona en Linux ni macOS).
- **Microsoft Excel** instalado (cualquier versión 2016+).
- **Python 3.10+**
- **Poppler** (para `pdf2image`, solo necesario para el validador de fidelidad).

> Sin Excel real no hay fidelidad pixel-perfect. LibreOffice **no** califica.

## Instalación

```powershell
# 1. Clonar el repo y entrar
git clone <repo>
cd Programa_V4

# 2. Crear entorno virtual (opcional pero recomendado)
python -m venv .venv
.\.venv\Scripts\activate

# 3. Instalar dependencias
pip install -r requirements.txt

# 4. Post-install de pywin32
python -m pywin32_postinstall -install
```

### Poppler para pdf2image (solo Windows)

`pdf2image` necesita los binarios de Poppler.
Descargar de https://github.com/oschwartz10612/poppler-windows/releases ,
descomprimir y agregar `poppler-XX/Library/bin` al `PATH`.

## Arranque

```powershell
python app.py
```

Abrir `http://127.0.0.1:5000` en el navegador. El servidor solo escucha
en `127.0.0.1`; no se expone a la red.

## Uso

1. Completar los 8 campos del formulario (todos obligatorios).
2. Pulsar **Generar PDF**. El archivo se descarga automáticamente y queda
   guardado en `reportes/` con nombre
   `Reporte_Dialisis_<carpeta>_<YYYYMMDD>.pdf`.
3. Los últimos 10 reportes aparecen al pie con link de descarga.

Atajos: `Enter` envía el formulario, `Ctrl+L` lo limpia.

## Validación de fidelidad

```powershell
python validar_fidelidad.py reportes/Reporte_Dialisis_145_20251007.pdf referencia/Reporte_referencia_original.pdf
```

Compara ambos PDFs rasterizándolos a 300 DPI y reporta el porcentaje de
píxeles distintos (tolerancia ±10/255 por aliasing). Si supera el 1%,
genera `diff.png` con las diferencias resaltadas en rojo y devuelve
exit code 1.

### Estado de la validación

> El archivo `referencia/Reporte_referencia_original.pdf` no estaba adjunto al
> momento de generar este proyecto.
> Ejecutar la validación con los datos de prueba estándar (Carpeta 145,
> Servicio "Hemodiálisis - Sala 3", etc.) cuando el PDF de referencia esté
> disponible.
> Si la diferencia supera el 1%, iterar sobre los parámetros de `PageSetup` y
> `ExportAsFixedFormat` en `rellenar_excel.py` documentando cada ajuste aquí.

## Arquitectura

```
proyecto/
├── app.py                # Flask server (127.0.0.1:5000)
├── rellenar_excel.py     # COM Excel: rellena Diálisis y exporta PDF
├── validar_fidelidad.py  # Comparación visual de PDFs
├── inspect_template.py   # Paso 0: genera inspeccion.md
├── inspeccion.md         # Output del Paso 0 (auditoría de la plantilla)
├── plantilla/            # Plantilla maestra .xlsm (NO modificar)
├── referencia/           # PDF de referencia para validación
├── templates/
│   └── index.html        # Formulario
├── static/
│   ├── style.css
│   └── app.js
├── reportes/             # PDFs generados (runtime)
├── requirements.txt
└── README.md
```

### Mapeo de celdas (hoja "Diálisis")

Verificado contra la inspección con `openpyxl` en `inspeccion.md`:

| Campo            | Celda |
|------------------|-------|
| Carpeta N°       | K2    |
| Servicio         | C6    |
| Equipo           | C7    |
| Marca            | C8    |
| Modelo           | G8    |
| N° Serie         | J6    |
| N° Inventario    | J7    |
| Fecha            | J8    |

C6, C7, C8, G8, J6, J7 traen fórmulas `VLOOKUP` que referencian un libro
externo (`[1]PMP_2025!`) que no resuelve. Al asignar valores directamente
con `Range(...).Value = ...`, Excel sobrescribe la fórmula con el valor
proporcionado.

### Flujo de `/generar`

1. Validar los 8 campos.
2. Copiar la plantilla a un `.xlsm` temporal en `reportes/`.
3. Pre-limpieza con `openpyxl`: eliminar las 17 hojas distintas de
   "Diálisis" para acelerar el ciclo de Excel.
4. Abrir con `win32com.client.DispatchEx("Excel.Application")` en modo
   invisible, con macros deshabilitadas y `UpdateLinks=0` (no resuelve
   el VLOOKUP al libro externo).
5. Escribir los 8 valores en sus celdas.
6. Forzar `PageSetup`: papel Carta, vertical, ajustar a 1 página.
7. `ExportAsFixedFormat(Type=0, ...)` → PDF.
8. Cerrar el libro, `excel.Quit()`, eliminar el `.xlsm` temporal.
9. Devolver el PDF al cliente.

Todo el bloque COM está protegido por un `threading.Lock` global y por
`pythoncom.CoInitialize/CoUninitialize` para tolerar requests Flask
concurrentes sin carreras COM.

## Troubleshooting

- **Procesos `EXCEL.EXE` colgados**: `taskkill /f /im EXCEL.EXE`.
- **Error de permisos COM (`CoInitialize has not been called` o similar)**:
  ejecutar Python como el mismo usuario que abre Excel manualmente.  No
  ejecutar como SYSTEM ni como servicio.
- **Plantilla en ruta de red con caracteres especiales**: mapear la carpeta
  a una unidad local (`net use Z: \\servidor\carpeta`) o usar rutas UNC con
  prefijo `\\?\`.
- **PDF se exporta vacío o con otras hojas**: confirmar que la pre-limpieza
  con `openpyxl` corrió (debería dejar 1 sola hoja). Revisar el `.tmp_*.xlsm`
  comentando el `unlink()` final.
- **Diferencia >1% en validación**: ver `diff.png`, identificar zona afectada
  y ajustar `PageSetup` (márgenes, escala, FitToPages) o las opciones de
  `ExportAsFixedFormat`. Documentar cada cambio en este README.

## Restricciones duras (no transgredir)

- **No** modificar `plantilla/Nuevo_Reporte_*.xlsm` (la maestra).
- **No** recrear el reporte en HTML/CSS para impresión.
- **No** post-procesar el PDF con `pikepdf`, `pdfplumber`, etc.
- **No** usar LibreOffice como fallback.
- **No** exponer el servidor a la red (mantener bind a `127.0.0.1`).

## Adaptación futura a otras familias

La plantilla maestra tiene 18 hojas (Monitores, Ventiladores, Desfibriladores,
MAnestesia, Incubadoras, etc.). Para agregar una familia:

1. Correr `python inspect_template.py` apuntando a la nueva hoja (modificar
   la constante `HOJA`) para regenerar `inspeccion.md` con el mapeo real.
2. En `rellenar_excel.py`, parametrizar `HOJA` y el dict `CELDAS` por
   familia (puede vivir en un módulo `familias/<nombre>.py`).
3. Agregar una plantilla HTML adicional con los campos correspondientes
   y enrutarla en `app.py`.
