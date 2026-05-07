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

Para preparar la generacion de un ejecutable standalone con PyInstaller:

```bash
python -m pip install -e .[dist]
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
python -m excel_context build archivo.xlsx --fast
python -m excel_context build archivo.xlsx --max-formulas 5000 --max-formulas-per-sheet 300
python -m excel_context build archivo.xlsx --output-dir salida --json
```

Para workbooks gigantes, `--fast` aplica un limite pragmatico al inventario exportado de formulas y activa un **sampleo inteligente** por hoja: en vez de tomar siempre las primeras N formulas encontradas, el CLI puntua cada candidato y selecciona la muestra mas representativa dentro del presupuesto disponible. Los criterios de prioridad son, en orden descendente:

1. Referencias cruzadas entre hojas (maximo valor estructural para el contexto).
2. Funciones criticas: `SUMIFS`, `VLOOKUP`, `XLOOKUP`, `INDEX`, `MATCH`, `INDIRECT`, `OFFSET`, `COUNTIFS`, `IFERROR`.
3. Zona de ultima columna (20 % derecho del rango usado), donde suelen estar los totales y reglas derivadas.
4. Primera ocurrencia de un patron de formula unico (diversidad de logica).

Las formulas con igual puntaje mantienen el orden de descubrimiento original para que la salida sea determinista. El CLI sigue recorriendo el workbook completo para contar formulas reales por hoja; solo la exportacion al context pack queda limitada. Si necesitas ajustar los topes, usa `--max-formulas` y `--max-formulas-per-sheet`.

## Opciones comunes

- `--json`: imprime la salida estructurada en JSON en vez del formato legible para consola.
- `--output-dir`: solo aplica a `build`. Por defecto usa `.context`.
- `--fast`: solo aplica a `build`. Activa topes por defecto para exportacion de formulas (`2000` global, `200` por hoja).
- `--max-formulas`: solo aplica a `build`. Limita cuantas formulas se exportan al context pack.
- `--max-formulas-per-sheet`: solo aplica a `build`. Limita cuantas formulas se exportan por hoja.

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
- Cuando `build` corre con limites de formulas, `formulas_index.json` y el grafo reflejan solo las formulas exportadas, no necesariamente el total real del workbook.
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
- `build` ahora evita pasadas redundantes del workbook, pero en workbooks enormes el tiempo base sigue dependiendo del streaming completo de celdas con `openpyxl`.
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

Estado verificado al actualizar este README: los 32 tests pasan en este entorno (21 existentes + 11 nuevos tests del sampleo inteligente en `tests/test_formula_sampler.py`).

## Generar `excel-context.exe` con PyInstaller

El proyecto ya queda preparado para empaquetar un binario standalone de Windows.

### Opcion rapida

```powershell
pwsh -File .\scripts\build-exe.ps1 -Clean
```

Esto:
- instala la dependencia de distribucion (`pyinstaller`),
- limpia `build/` y `dist/` si lo pides con `-Clean`,
- genera `dist\excel-context.exe`.

### Opcion manual

```bash
python -m pip install -e .[dist]
python -m PyInstaller --noconfirm --clean excel-context.spec
```

### Notas de distribucion

- El binario generado es para la plataforma donde lo construyes. Si quieres un `.exe`, debes construirlo en Windows.
- El ejecutable empaqueta el CLI, pero sigue leyendo y escribiendo archivos en el filesystem normal del usuario.
- Antes de distribuirlo, conviene validar con workbooks reales y revisar que `build` pueda crear `.context/` donde el usuario tenga permisos.
