"""Generador de archivos Excel (.xlsx) sintéticos para pruebas locales del pipeline ETL."""

from pathlib import Path
import random
from openpyxl import Workbook

BASE_DIR = Path(__file__).resolve().parent.parent
SAMPLE_DIR = BASE_DIR / "sample_data"

CARRILES = ["Izquierdo", "Derecho", "Central"]
CLASIFICACIONES = ["Óptimo", "Regular", "Atención"]
ESTATUS = ["Validado", "Revisión"]


def crear_archivo_sintetico(ruta_archivo: Path, indice: int) -> None:
    """Crea un libro .xlsx simulando encabezados, matriz objetivo B16:J24 y filas basura."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen_Evaluacion"

    # Filas 1-14: Encabezados administrativos y metadatos simulados (ruido superior)
    ws["B2"] = "REPORTE TÉCNICO DE EVALUACIÓN - DATOS SINTÉTICOS"
    ws["B4"] = f"Código de Tramo: TRAMO-DEMO-{indice:03d}"
    ws["B5"] = "Entidad: Región Ejemplo"
    ws["B6"] = "Nota: Valores generados aleatoriamente para demostración de portafolio."

    # Fila 15: Encabezados de la tabla objetivo
    encabezados = [
        "ID_Segmento",
        "Km_Inicio",
        "Km_Fin",
        "Carril",
        "Indicador_A",
        "Indicador_B",
        "Temperatura_C",
        "Clasificacion",
        "Estatus",
    ]
    for col_idx, titulo in enumerate(encabezados, start=2):
        ws.cell(row=15, column=col_idx, value=titulo)

    # Filas 16-24 (B16:J24): Matriz útil de 9 filas x 9 columnas
    for fila_offset in range(9):
        fila_excel = 16 + fila_offset
        km_ini = round(fila_offset * 0.5, 2)
        km_fin = round(km_ini + 0.5, 2)
        ind_a = round(random.uniform(0.25, 0.95), 3)
        ind_b = round(random.uniform(10.0, 85.0), 2)
        temp = round(random.uniform(18.0, 38.0), 1)

        valores = [
            f"SEG-{indice:03d}-{fila_offset + 1:02d}",
            km_ini,
            km_fin,
            random.choice(CARRILES),
            ind_a,
            ind_b,
            temp,
            random.choice(CLASIFICACIONES),
            random.choice(ESTATUS),
        ]
        for col_idx, valor in enumerate(valores, start=2):
            ws.cell(row=fila_excel, column=col_idx, value=valor)

    # Filas 25-120: Registros crudos extra para validar el corte temprano en la fila 24
    ws["B26"] = "REGISTROS CRUDOS ADICIONALES (DEBEN IGNORARSE)"
    for fila_extra in range(27, 121):
        ws.cell(row=fila_extra, column=2, value=f"RAW-{fila_extra}")
        ws.cell(row=fila_extra, column=3, value=round(random.uniform(0, 100), 2))

    wb.save(ruta_archivo)
    wb.close()


def main() -> None:
    random.seed(42)
    SAMPLE_DIR.mkdir(parents=True, exist_ok=True)

    # 1. Crear 12 libros válidos
    for i in range(1, 13):
        archivo = SAMPLE_DIR / f"TRAMO_DEMO_{i:03d}.xlsx"
        crear_archivo_sintetico(archivo, i)

    # 2. Crear 1 archivo corrupto intencional para validar auditoría en log_errores.csv
    archivo_corrupto = SAMPLE_DIR / "TRAMO_CORRUPTO_DEMO.xlsx"
    archivo_corrupto.write_text("Contenido inválido simulando un archivo dañado.", encoding="utf-8")

    # 3. Crear 1 archivo temporal simulado (~$) para validar exclusión automática
    archivo_temporal = SAMPLE_DIR / "~$TRAMO_DEMO_001.xlsx"
    archivo_temporal.write_text("Bloqueo temporal de Excel.", encoding="utf-8")

    print(f"Datos sintéticos generados en: {SAMPLE_DIR}")
    print("- 12 archivos .xlsx válidos")
    print("- 1 archivo .xlsx dañado (para probar log_errores.csv)")
    print("- 1 archivo temporal ~$ (para probar exclusión)")


if __name__ == "__main__":
    main()