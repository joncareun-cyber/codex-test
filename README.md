# CSV Quality Reporter

Script en Python 3.11 para leer todos los archivos CSV de una carpeta `input/`, aplicar validaciones básicas de calidad de datos y generar un informe Excel en `output/`.

## Validaciones incluidas

- Columnas obligatorias ausentes.
- Valores en blanco en columnas obligatorias.
- Filas completamente vacías.
- Filas duplicadas dentro de cada archivo CSV.
- Formatos inválidos en columnas configuradas.

Los formatos soportados son:

- `email`
- `date`
- `integer`
- `decimal`

## Instalación

```bash
python3.11 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Estructura esperada

```text
input/   # coloca aquí los archivos .csv
output/  # aquí se genera csv_quality_report.xlsx
src/     # código fuente del validador
```

## Uso

Coloca uno o más archivos `.csv` en `input/` y ejecuta:

```bash
PYTHONPATH=src python -m csv_quality_reporter \
  --required-column id \
  --required-column email \
  --format email:email \
  --format birth_date:date
```

También puedes pasar listas separadas por comas:

```bash
PYTHONPATH=src python -m csv_quality_reporter \
  --required-column id,email,birth_date \
  --format email:email,birth_date:date,amount:decimal
```

Por defecto, el informe se escribe en:

```text
output/csv_quality_report.xlsx
```

Puedes cambiar rutas y nombre del informe:

```bash
PYTHONPATH=src python -m csv_quality_reporter \
  --input-dir input \
  --output-dir output \
  --report-name informe.xlsx
```

## Informe Excel

El archivo Excel contiene dos hojas:

- `summary`: resumen por archivo con estado, número de filas, columnas y hallazgos.
- `findings`: detalle de cada error detectado con archivo, fila, columna, regla, valor y mensaje.

## Ejecutar tests

```bash
PYTHONPATH=src pytest
```
