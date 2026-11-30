"""
Extractor Masivo de Rangos Excel (.xlsx) a Base de Datos Consolidada.

Recorre carpetas con cientos o miles de archivos .xlsx en modo streaming
(read_only=True, data_only=True), detiene la lectura en la fila 24 para
minimizar el uso de memoria RAM, extrae únicamente el bloque B16:J24 en
valores puros y audita cualquier archivo con fallos en log_errores.csv.
"""

from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path
import time
from typing import Any

import openpyxl
import pandas as pd

# Configuración de la matriz objetivo: B16:J24 (9 filas x 9 columnas)
MIN_ROW = 16
MAX_ROW = 24
MIN_COL = 2   # Columna B
MAX_COL = 10  # Columna J
EXPECTED_COLS = MAX_COL - MIN_COL + 1

COLUMNAS_MATRIZ = [
    "id_segmento",
    "km_inicio",
    "km_fin",
    "carril",
    "indicador_a",
    "indicador_b",
    "temperatura_c",
    "clasificacion",
    "estatus",
]


def listar_archivos_excel(
    carpeta_entrada: Path,
    archivo_salida: Path,
    recursivo: bool = False,
) -> list[Path]:
    """Obtiene los archivos .xlsx válidos ignorando temporales (~\$) y archivos de salida."""
    patron = "**/*.xlsx" if recursivo else "*.xlsx"
    archivos_validos: list[Path] = []

    for ruta in sorted(carpeta_entrada.glob(patron)):
        nombre = ruta.name
        if not ruta.is_file():
            continue
        if nombre.startswith("~\$"):
            continue
        if ruta.resolve() == archivo_salida.resolve():
            continue
        if nombre.startswith(f"{archivo_salida.stem}_") and nombre.endswith(".xlsx"):
            continue
        archivos_validos.append(ruta)

    return archivos_validos


def normalizar_fila(fila: tuple[Any, ...], ancho_esperado: int = EXPECTED_COLS) -> list[Any]:
    """Garantiza que cada registro tenga exactamente el ancho esperado de columnas."""
    valores = list(fila[:ancho_esperado])
    if len(valores) < ancho_esperado:
        valores.extend([None] * (ancho_esperado - len(valores)))
    return valores


def extraer_bloque_archivo(
    ruta_archivo: Path,
    nombre_hoja: str | None = None,
) -> list[list[Any]]:
    """Extrae el rango B16:J24 en modo streaming liberando la memoria al finalizar."""
    wb = None
    registros: list[list[Any]] = []

    try:
        wb = openpyxl.load_workbook(
            filename=ruta_archivo,
            read_only=True,
            data_only=True,
        )

        if nombre_hoja:
            if nombre_hoja not in wb.sheetnames:
                raise ValueError(f"La hoja '{nombre_hoja}' no existe en el libro.")
            ws = wb[nombre_hoja]
        else:
            ws = wb.active

        for idx_fila, fila in enumerate(
            ws.iter_rows(
                min_row=MIN_ROW,
                max_row=MAX_ROW,
                min_col=MIN_COL,
                max_col=MAX_COL,
                values_only=True,
            ),
            start=MIN_ROW,
        ):
            valores = normalizar_fila(fila, EXPECTED_COLS)
            # Descartar filas completamente vacías dentro del bloque
            if all(v is None or (isinstance(v, str) and not v.strip()) for v in valores):
                continue
            registros.append([ruta_archivo.name, idx_fila, *valores])

    finally:
        if wb is not None:
            wb.close()

    return registros


def guardar_excel_seguro(df: pd.DataFrame, ruta_salida: Path) -> Path:
    """Guarda el consolidado y genera un nombre con timestamp si el archivo está abierto."""
    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    try:
        df.to_excel(ruta_salida, index=False)
        return ruta_salida
    except PermissionError:
        sello_tiempo = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta_alternativa = ruta_salida.with_name(
            f"{ruta_salida.stem}_{sello_tiempo}{ruta_salida.suffix}"
        )
        df.to_excel(ruta_alternativa, index=False)
        print(
            f"[AVISO] '{ruta_salida.name}' estaba abierto. "
            f"Resultado guardado en '{ruta_alternativa.name}'."
        )
        return ruta_alternativa


def ejecutar_pipeline(
    carpeta_entrada: Path,
    archivo_salida: Path,
    recursivo: bool = False,
    nombre_hoja: str | None = None,
) -> None:
    """Orquesta la lectura masiva, consolidación y auditoría de errores."""
    inicio = time.perf_counter()

    if not carpeta_entrada.exists():
        raise FileNotFoundError(f"La carpeta de entrada no existe: {carpeta_entrada}")

    archivos = listar_archivos_excel(carpeta_entrada, archivo_salida, recursivo)
    if not archivos:
        print(f"No se encontraron archivos .xlsx válidos en: {carpeta_entrada}")
        return

    registros_totales: list[list[Any]] = []
    errores: list[dict[str, str]] = []
    exitosos = 0

    for ruta in archivos:
        try:
            filas = extraer_bloque_archivo(ruta, nombre_hoja=nombre_hoja)
            registros_totales.extend(filas)
            exitosos += 1
        except Exception as exc:  # noqa: BLE001
            errores.append(
                {
                    "archivo": ruta.name,
                    "ruta": str(ruta),
                    "error": f"{type(exc).__name__}: {exc}",
                }
            )

    columnas_finales = ["archivo_origen", "fila_excel", *COLUMNAS_MATRIZ]
    df_consolidado = pd.DataFrame(registros_totales, columns=columnas_finales)
    ruta_guardada = guardar_excel_seguro(df_consolidado, archivo_salida)

    ruta_log = archivo_salida.parent / "log_errores.csv"
    if errores:
        pd.DataFrame(errores).to_csv(ruta_log, index=False, encoding="utf-8-sig")

    duracion = time.perf_counter() - inicio

    print("=" * 60)
    print("RESUMEN DE EJECUCIÓN - EXTRACTOR ETL")
    print("=" * 60)
    print(f"Archivos detectados : {len(archivos)}")
    print(f"Archivos procesados : {exitosos}")
    print(f"Archivos con error  : {len(errores)}")
    print(f"Filas consolidadas  : {len(df_consolidado)}")
    print(f"Tiempo total        : {duracion:.2f} segundos")
    print(f"Base consolidada    : {ruta_guardada}")
    if errores:
        print(f"Bitácora de errores : {ruta_log}")
    print("=" * 60)


def parse_args() -> argparse.Namespace:
    base_dir = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(
        description="Extrae el rango B16:J24 de múltiples archivos .xlsx en una base consolidada."
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=base_dir / "sample_data",
        help="Carpeta con los archivos .xlsx de entrada (por defecto: ./sample_data).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=base_dir / "output" / "base_consolidada.xlsx",
        help="Ruta del archivo Excel consolidado (por defecto: ./output/base_consolidada.xlsx).",
    )
    parser.add_argument(
        "--recursivo",
        action="store_true",
        help="Si se activa, busca archivos .xlsx también dentro de subcarpetas.",
    )
    parser.add_argument(
        "--hoja",
        type=str,
        default=None,
        help="Nombre específico de la hoja a leer (por defecto usa la hoja activa).",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    ejecutar_pipeline(
        carpeta_entrada=args.input,
        archivo_salida=args.output,
        recursivo=args.recursivo,
        nombre_hoja=args.hoja,
    )