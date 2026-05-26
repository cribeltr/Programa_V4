"""Servidor Flask local para generar reportes de mantención de diálisis."""
from __future__ import annotations

import sys
from pathlib import Path

from flask import (
    Flask,
    abort,
    jsonify,
    render_template,
    request,
    send_file,
    send_from_directory,
)

from rellenar_excel import (
    CAMPOS_OBLIGATORIOS,
    GeneradorError,
    REPORTES_DIR,
    generar_pdf,
)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 1 * 1024 * 1024  # 1 MB

REPORTES_DIR.mkdir(parents=True, exist_ok=True)


@app.get("/")
def index():
    return render_template("index.html", campos=CAMPOS_OBLIGATORIOS)


@app.post("/generar")
def generar():
    datos = request.get_json(silent=True) or request.form.to_dict()
    if not datos:
        return jsonify({"error": "No se recibieron datos del formulario."}), 400

    try:
        pdf_path = generar_pdf(datos)
    except GeneradorError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": f"Error interno: {exc}"}), 500

    return send_file(
        pdf_path,
        mimetype="application/pdf",
        as_attachment=True,
        download_name=pdf_path.name,
    )


@app.get("/reportes")
def listar_reportes():
    archivos = []
    for p in sorted(REPORTES_DIR.glob("Reporte_Dialisis_*.pdf"), key=lambda x: x.stat().st_mtime, reverse=True):
        archivos.append({
            "nombre": p.name,
            "tamano": p.stat().st_size,
            "modificado": p.stat().st_mtime,
            "url": f"/reportes/{p.name}",
        })
    return jsonify(archivos[:10])


@app.get("/reportes/<path:nombre>")
def descargar_reporte(nombre: str):
    # send_from_directory ya valida que el path no escape del directorio
    archivo = (REPORTES_DIR / nombre).resolve()
    if not str(archivo).startswith(str(REPORTES_DIR.resolve())):
        abort(404)
    if not archivo.exists():
        abort(404)
    return send_from_directory(
        REPORTES_DIR,
        nombre,
        mimetype="application/pdf",
        as_attachment=True,
    )


def main():
    if sys.platform != "win32":
        print(
            "ADVERTENCIA: Esta aplicación requiere Windows + Microsoft Excel "
            "para generar PDFs.  La generación fallará en esta plataforma "
            f"({sys.platform}), pero el servidor arrancará para inspección.",
            file=sys.stderr,
        )
    # Bind solo a localhost - nunca exponer a la red.
    app.run(host="127.0.0.1", port=5000, debug=False)


if __name__ == "__main__":
    main()
