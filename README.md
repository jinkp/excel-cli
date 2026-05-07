# excel-cli

CLI en Python para inspeccionar workbooks Excel y extraer un contexto compacto del MVP: resumen estructural, inventario de formulas, dependencias entre hojas y un paquete de salida reutilizable para documentacion o analisis posterior.

## Que hace hoy el MVP

- `summary`: resume el workbook y cada hoja.
- `formulas`: lista las formulas detectadas con funciones, referencias y complejidad.
- `graph`: construye dependencias entre hojas a partir de referencias explicitas en formulas.
- `build`: genera el context pack en disco y devuelve un resumen del resultado.

Formatos soportados verificados: `.xlsx` y `.xlsm`.

## Instalacion

Requiere Python `>=3.12`.

```bash
python -m pip install -e .
```

Para trabajar tambien con herramientas de desarrollo:

```bash
python -m pip install -e .[dev]
```

## Uso recomendado en este entorno

En este workspace, la forma mas confiable de ejecutar el CLI es:

```bash
python -m excel_context --help
```

El script `excel-context` esta declarado en `pyproject.toml`, pero puede no quedar disponible en `PATH` hasta instalar el proyecto en un entorno activo o reabrir la terminal. Si `excel-context` no se reconoce, usa `python -m excel_context`.

## Comandos

### `summary`

Devuelve metadata general del workbook: nombre, cantidad de hojas, tamano, presencia de formulas y una tabla por hoja con rango usado, dimensiones, formulas y headers detectados.

```bash
python -m excel_context summary archivo.xlsx
python -m excel_context summary archivo.xlsx --json
```

### `formulas`

Extrae todas las formulas encontradas y reporta hoja, celda, formula original, funciones detectadas, referencias entre hojas y nivel de complejidad.

```bash
python -m excel_context formulas archivo.xlsx
python -m excel_context formulas archivo.xlsx --json
```

### `graph`

Construye el grafo de dependencias entre hojas usando referencias explicitas del tipo `Hoja!A1` dentro de las formulas.

```bash
python -m excel_context graph archivo.xlsx
python -m excel_context graph archivo.xlsx --json
```

### `build`

Ejecuta el flujo completo y exporta el context pack al directorio de salida, incluyendo resumen del workbook, inventario de formulas, dependencias, documentos por hoja y samples CSV.

```bash
python -m excel_context build archivo.xlsx
python -m excel_context build archivo.xlsx --output-dir salida
python -m excel_context build archivo.xlsx --output-dir salida --json
```

## Opciones comunes

- `--json`: imprime la salida estructurada en JSON en vez del formato legible para consola.
- `--output-dir`: solo aplica a `build`. Por defecto usa `.context`.

## Estructura de salida de `.context/`

`build` exporta hoy estos artefactos:

```text
.context/
├── workbook_structure.json
├── formulas_index.json
├── dependency_graph.json
├── workbook_summary.md
├── dependency_graph.mmd
├── sheets/
│   ├── Ventas.md
│   └── Reporte.md
└── samples/
    ├── Ventas.csv
    └── Reporte.csv
```

Resumen de cada archivo:

- `workbook_structure.json`: perfil del workbook y de sus hojas.
- `formulas_index.json`: formulas extraidas con metadata.
- `dependency_graph.json`: aristas entre hojas y cantidad de ocurrencias.
- `workbook_summary.md`: resumen markdown del workbook.
- `dependency_graph.mmd`: grafo Mermaid listo para renderizar fuera del CLI.
- `sheets/*.md`: una ficha markdown por hoja con rol inferido, rango, dimensiones, headers y relaciones detectadas.
- `samples/*.csv`: muestras acotadas con las primeras filas no vacias de cada hoja exportable.

## Limitaciones conocidas del MVP

- Solo soporta `.xlsx` y `.xlsm`; `.xls` y `.csv` se rechazan.
- El parser de dependencias detecta referencias explicitas con nombre de hoja, por ejemplo `Ventas!C2` o `'Mi Hoja'!A1:B2`.
- Las referencias dentro de la misma hoja no generan aristas en `graph`.
- `graph` y `build` generan JSON y Mermaid, pero NO exportan PNG ni diagramas renderizados.
- `build` exporta documentos por hoja y samples CSV, pero NO genera carpetas `graphs/` separadas ni muestras avanzadas (ultimas filas, aleatorias o filas filtradas por formulas).
- La deteccion de headers toma la primera fila no vacia dentro de las primeras 5 filas de cada hoja.
- La clasificacion de rol de hoja (`catalog`, `transaction`, `dashboard`, `unknown`) es heuristica.
- Se analiza la formula como texto; el CLI no recalcula formulas de Excel.
- La sanitizacion de nombres de artefactos por hoja es minima; nombres distintos podrian colisionar si terminan en el mismo nombre de archivo normalizado.

## Tests

La forma robusta de correr tests en este entorno es con modulo de Python:

```bash
python -m pytest
```

Para validar solo el comportamiento del CLI:

```bash
python -m pytest tests/test_summary_cli.py tests/test_formulas_cli.py tests/test_graph_cli.py tests/test_build_cli.py
```

Estado verificado al actualizar este README: los 11 tests del CLI pasan en este entorno.
