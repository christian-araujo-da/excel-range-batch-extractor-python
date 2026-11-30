# Extractor Masivo de Rangos Excel (.xlsx) a Base de Datos Consolidada

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-ETL-150458?logo=pandas&logoColor=white)
![Openpyxl](https://img.shields.io/badge/Openpyxl-Streaming-217346)

Pipeline ETL ligero en Python diseñado para consolidar cientos o miles de reportes de Microsoft Excel (`.xlsx`) extrayendo únicamente un bloque específico (`B16:J24`) en valores puros, sin abrir Excel, optimizando el consumo de memoria RAM y generando auditoría automática de incidencias.

---

## El Problema Operativo

En flujos de ingeniería y análisis de datos es frecuente recibir cientos o miles de reportes estandarizados en Excel donde cada libro contiene encabezados administrativos, fórmulas pesadas y miles de filas crudas de ruido fuera de la tabla resumen.

Consolidar manualmente estos archivos —o importarlos completos en Excel— genera tres cuellos de botella críticos:
* **Saturación de memoria RAM** al cargar libros completos en memoria.
* **Límite físico de filas de Excel** (`1,048,576` filas), fácilmente rebasado al apilar archivos crudos.
* **Interrupciones silenciosas** provocadas por archivos corruptos, temporales (`~$`) o archivos de salida bloqueados por permisos de escritura.

---

## Antes vs. Después

| Criterio | Flujo Manual / Excel Tradicional | Pipeline `extractor_bd.py` |
| :--- | :--- | :--- |
| **Lectura de archivos** | Carga el libro completo (estilos, fórmulas y filas basura) | Modo *streaming* (`read_only=True`, `data_only=True`) con corte temprano en la fila 24 |
| **Consumo de RAM** | Crece linealmente hasta congelar el equipo | Constante: libera cada archivo en bloque `finally: wb.close()` |
| **Escalabilidad** | Colapsa antes de consolidar miles de reportes | 10,000 archivos generan como máximo 90,000 filas limpias |
| **Tolerancia a fallos** | Un archivo dañado o abierto detiene el proceso | Ignora temporales (`~$`), audita fallos en `log_errores.csv` y usa respaldo con *timestamp* |
| **Trazabilidad** | Sin registro de qué archivo falló | Reporte de consola + columna `archivo_origen` + bitácora CSV |

---

## Decisiones Técnicas Clave

1. **Lectura en streaming con corte temprano:** `openpyxl.load_workbook(..., read_only=True, data_only=True)` junto con `iter_rows(min_row=16, max_row=24, min_col=2, max_col=10)` impide que Python recorra las miles de filas posteriores a la fila 24.
2. **Normalización estructural:** Cada fila extraída se ajusta a un ancho exacto de 9 columnas y se descartan filas completamente vacías para asegurar un esquema tabular consistente antes de construir el `DataFrame`.
3. **Gestión determinística de memoria:** Cada libro se cierra explícitamente dentro de un bloque `finally`, evitando fugas de memoria en corridas largas.
4. **Resiliencia en escritura:** Si `base_consolidada.xlsx` está abierto por el usuario (`PermissionError`), el script guarda automáticamente la salida con sello de tiempo (`base_consolidada_YYYYMMDD_HHMMSS.xlsx`) para no perder el procesamiento.

---

## Resultados Validados

* **Lote real validado:** 97 archivos `.xlsx` procesados y consolidados en segundos sin abrir Microsoft Excel ni saturar la memoria RAM.
* **Arquitectura escalable:** Diseñada para procesar hasta **10,000 libros** generando un máximo de **90,000 registros consolidados** (menos del 9% del límite de filas de Excel).
* *Nota de confidencialidad:* Los archivos de `sample_data/` son 100% sintéticos y generados aleatoriamente mediante `src/generar_datos_prueba.py` para permitir pruebas reproducibles sin exponer información empresarial.

---

## Estructura del Repositorio

```text
excel-range-batch-extractor-python/
├── src/
│   ├── extractor_bd.py           # Pipeline ETL principal
│   └── generar_datos_prueba.py   # Generador de libros .xlsx sintéticos
├── sample_data/                  # Carpeta de entrada con datos de prueba
├── requirements.txt              # Dependencias del proyecto
├── .gitignore                    # Exclusión de temporales (~\$), caché y salidas
└── README.md                     # Documentación técnica
```

---

## Cómo Ejecutarlo en Local

1. **Clonar el repositorio e instalar dependencias:**
   ```bash
   git clone https://github.com/christian-araujo-da/excel-range-batch-extractor-python.git
   cd excel-range-batch-extractor-python
   pip install -r requirements.txt
   ```

2. **Generar el lote de archivos de prueba (opcional si `sample_data/` ya tiene archivos):**
   ```bash
   python src/generador_de_archivos.py
   ```

3. **Ejecutar el extractor ETL:**
   ```bash
   python src/extractor_bd.py
   ```

4. **Uso con carpetas personalizadas o subcarpetas:**
   ```bash
   python src/extractor_bd.py --input "ruta/a/mis_excels" --output "ruta/salida/consolidado.xlsx" --recursivo
   ```

Al finalizar, encontrarás el consolidado en `output/base_consolidada.xlsx` y, si se detectaron archivos corruptos, su detalle en `output/log_errores.csv`.

---

## Autor

**Christian Alberto Araujo Barragán**  
Ingeniero Industrial | Analista de Datos (Python, SQL, Excel/VBA, Power BI)  
[LinkedIn](https://www.linkedin.com/in/christian-alberto-araujo-barrag%C3%A1n-613474349/?lipi=urn%3Ali%3Apage%3Ad_flagship3_profile_view_base_contact_details%3B1BYlg%2F6wTKyiBoPnbZqVLw%3D%3D)