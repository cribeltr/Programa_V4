"""Compara visualmente el PDF generado contra el PDF de referencia.

Uso:
    python validar_fidelidad.py reportes/<generado>.pdf referencia/Reporte_referencia_original.pdf

Exit code:
    0  → diferencia < 1% de píxeles (validación OK)
    1  → diferencia ≥ 1%
    2  → error (archivo faltante, etc.)
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import numpy as np
from PIL import Image, ImageChops
from pdf2image import convert_from_path

DPI = 300
UMBRAL_PIXEL = 10   # tolerancia por aliasing (0-255)
UMBRAL_FAIL = 0.01  # 1% de píxeles distintos como máximo


def _pdf_to_images(pdf: Path) -> list[Image.Image]:
    if not pdf.exists():
        print(f"ERROR: no existe el archivo {pdf}", file=sys.stderr)
        sys.exit(2)
    return convert_from_path(str(pdf.resolve()), dpi=DPI)


def _normalizar_par(a: Image.Image, b: Image.Image) -> tuple[Image.Image, Image.Image]:
    if a.size != b.size:
        w = min(a.size[0], b.size[0])
        h = min(a.size[1], b.size[1])
        a = a.resize((w, h), Image.LANCZOS)
        b = b.resize((w, h), Image.LANCZOS)
    a = a.convert("RGB")
    b = b.convert("RGB")
    return a, b


def _comparar(a: Image.Image, b: Image.Image, *, diff_out: Path) -> float:
    a, b = _normalizar_par(a, b)
    diff = ImageChops.difference(a, b)
    arr = np.asarray(diff, dtype=np.uint8)
    max_per_pixel = arr.max(axis=2)
    distintos = (max_per_pixel > UMBRAL_PIXEL)
    pct = distintos.sum() / distintos.size

    if pct >= UMBRAL_FAIL:
        # Marca en rojo los píxeles distintos sobre el PDF generado.
        rojo = np.array(a)
        rojo[distintos] = [255, 0, 0]
        Image.fromarray(rojo).save(diff_out)
        print(f"diff.png generado: {diff_out}")
    return pct


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("generado", type=Path, help="PDF generado por la app")
    parser.add_argument("referencia", type=Path, help="PDF de referencia (Windows + Excel manual)")
    parser.add_argument(
        "--diff-out",
        type=Path,
        default=Path("diff.png"),
        help="Ruta para escribir diff.png si la validación falla",
    )
    args = parser.parse_args()

    if not args.referencia.exists():
        print(
            f"ADVERTENCIA: no se encontró {args.referencia}.\n"
            "Adjuntar el PDF de referencia (export manual desde Excel en Windows) "
            "y volver a ejecutar este script para validar la fidelidad.",
            file=sys.stderr,
        )
        return 2

    paginas_a = _pdf_to_images(args.generado)
    paginas_b = _pdf_to_images(args.referencia)

    if len(paginas_a) != len(paginas_b):
        print(
            f"ATENCIÓN: distinto número de páginas — generado={len(paginas_a)}, "
            f"referencia={len(paginas_b)}.",
            file=sys.stderr,
        )

    n = min(len(paginas_a), len(paginas_b))
    peor = 0.0
    for i in range(n):
        diff_path = args.diff_out if n == 1 else args.diff_out.with_stem(f"{args.diff_out.stem}_p{i+1}")
        pct = _comparar(paginas_a[i], paginas_b[i], diff_out=diff_path)
        print(f"Página {i+1}: {pct*100:.3f}% píxeles distintos")
        peor = max(peor, pct)

    print()
    print(f"Diferencia máxima: {peor*100:.3f}%   (umbral: {UMBRAL_FAIL*100:.1f}%)")
    if peor < UMBRAL_FAIL:
        print("OK — validación pasada.")
        return 0
    print("FAIL — validación fallida. Revisar diff.png.")
    return 1


if __name__ == "__main__":
    sys.exit(main())
