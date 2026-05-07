# MVP — Excel Context Extractor

## Objetivo

Construir una herramienta CLI en Python capaz de analizar archivos Excel grandes (`.xlsx`, `.xlsm`) y generar un **contexto estructurado y entendible por humanos y LLMs**.

La herramienta debe permitir responder preguntas como:

- ¿Qué hace este Excel?
- ¿Cómo funciona?
- ¿Cuáles son las hojas principales?
- ¿Qué hojas dependen de otras?
- ¿Dónde está la lógica de negocio?
- ¿Qué fórmulas son críticas?
- ¿Qué hojas parecen catálogos, transacciones o dashboards?
- ¿Cómo convertir esto a SQL/API/.NET?

---

# Problema Actual

Los archivos Excel grandes:

- son difíciles de entender,
- contienen lógica oculta,
- tienen relaciones implícitas,
- mezclan datos, reglas y visualización,
- y no pueden ser consumidos eficientemente por Codex/LLMs directamente.

Un archivo de 129 MB:

- excede contextos razonables,
- tiene demasiadas fórmulas,
- puede contener millones de celdas,
- y muchas dependencias cruzadas.

---

# Solución

Crear un CLI llamado:

```bash
excel-context
```

que:

1. Analice el workbook.
2. Extraiga metadata.
3. Detecte relaciones entre hojas.
4. Detecte fórmulas y dependencias.
5. Genere documentación automática.
6. Cree un “context pack” optimizado para LLMs.

---

# Objetivo Principal

Transformar:

```text
Excel gigante
```

en:

```text
Conocimiento estructurado
```

---

# Resultado Esperado

## Entrada

```bash
excel-context build financiero.xlsx
```

## Salida

```text
.context/
├── workbook_summary.md
├── dependency_graph.json
├── workbook_structure.json
├── formulas_index.json
├── sheets/
│   ├── ventas.md
│   ├── clientes.md
│   ├── dashboard.md
│   └── inventario.md
├── graphs/
│   ├── sheet_dependencies.png
│   └── formula_flow.png
└── samples/
    ├── ventas_sample.csv
    └── clientes_sample.csv
```

---

# Funcionalidades MVP

# 1. Lectura del Workbook

## Objetivo

Leer el archivo Excel sin cargar todo en memoria.

## Requerimientos

- Soportar:
  - `.xlsx`
  - `.xlsm`
- Modo streaming/read-only.
- Detectar:
  - hojas,
  - filas,
  - columnas,
  - nombres,
  - tablas.

## Librería

```python
openpyxl
```

---

# 2. Resumen General del Workbook

## Generar

```md
# Workbook Summary

## Hojas

| Hoja | Filas | Columnas | Fórmulas |
|------|------|------|------|
| Ventas | 1,200,000 | 18 | Sí |
| Dashboard | 120 | 12 | Sí |

## Observaciones

- "Ventas" parece ser la hoja transaccional principal.
- "Dashboard" consume KPIs agregados.
```

---

# 3. Detección de Fórmulas

## Objetivo

Extraer:

- fórmulas,
- referencias,
- dependencias,
- complejidad.

## Detectar

- SUM
- SUMIFS
- VLOOKUP
- XLOOKUP
- INDEX/MATCH
- IF
- IFERROR
- INDIRECT
- OFFSET

## Salida

```json
{
  "sheet": "Dashboard",
  "cell": "B5",
  "formula": "=SUMIFS(Ventas!H:H, Ventas!A:A, \">2026\")",
  "references": [
    "Ventas"
  ]
}
```

---

# 4. Grafo de Dependencias

## Objetivo

Detectar:

```text
Dashboard
   ↓
KPIs
   ↓
Ventas
   ↓
Clientes
```

## Generar

- JSON
- Mermaid
- PNG

## Ejemplo

```mermaid
graph TD
    Dashboard --> KPIs
    KPIs --> Ventas
    Ventas --> Clientes
```

---

# 5. Detección Semántica

## Objetivo

Inferir el propósito de las hojas.

## Ejemplos

### Hoja tipo catálogo

```text
Clientes
Productos
Usuarios
```

### Hoja transaccional

```text
Ventas
Pedidos
Facturación
```

### Hoja dashboard

```text
Dashboard
KPIs
Resumen
```

---

# 6. Exportación de Contexto para LLMs

## Objetivo

Crear archivos pequeños y optimizados para IA.

## Generar

```md
# Hoja: Ventas

## Descripción Inferida

La hoja parece almacenar transacciones de ventas.

## Columnas

- Fecha
- ClienteId
- ProductoId
- Total
- IVA

## Relaciones Detectadas

- ClienteId -> Clientes.Id
- ProductoId -> Productos.Id
```

---

# 7. Samples Inteligentes

## Objetivo

No exportar millones de filas.

## Estrategia

Extraer:

- primeras filas,
- últimas filas,
- filas aleatorias,
- filas con fórmulas.

---

# CLI Commands

# Build completo

```bash
excel-context build archivo.xlsx
```

# Resumen

```bash
excel-context summary archivo.xlsx
```

# Fórmulas

```bash
excel-context formulas archivo.xlsx
```

# Dependencias

```bash
excel-context graph archivo.xlsx
```

# Exportación LLM

```bash
excel-context export archivo.xlsx --format llm
```

---

# Stack Tecnológico

## Backend

- Python 3.12+

## Librerías

### Excel

```python
openpyxl
pandas
```

### CLI

```python
typer
rich
```

### Graphs

```python
networkx
graphviz
```

### Opcional

```python
duckdb
polars
```

---

# Arquitectura

```text
excel-context/
├── cli.py
├── analyzers/
│   ├── workbook.py
│   ├── formulas.py
│   ├── relations.py
│   ├── semantic.py
│   └── graph.py
├── exporters/
│   ├── markdown.py
│   ├── json.py
│   ├── mermaid.py
│   └── graphviz.py
├── models/
└── utils/
```

---

# Integración con Codex

## Flujo

```text
Excel
   ↓
excel-context build
   ↓
.context/
   ↓
Codex consume contexto
```

## Ejemplo

```bash
codex "Analiza la lógica del workbook usando .context/"
```

---

# Objetivos Futuros

# Fase 2

- MCP Server
- API REST
- UI Web
- Search semántico
- Embeddings
- Chat sobre Excel

# Fase 3

- Excel → SQL
- Excel → entidades C#
- Excel → documentación técnica
- Excel → migración ERP
- Excel → microservicios

---

# Casos de Uso

## Ingeniería inversa

Entender Excel legacy sin documentación.

## Migraciones

Convertir lógica Excel a backend/API.

## Auditoría

Detectar fórmulas críticas o riesgosas.

## IA

Dar contexto estructurado a Codex/LLMs.

## Data Lineage

Entender flujo de datos entre hojas.

---

# Riesgos Técnicos

## Archivos enormes

Mitigación:

- read_only mode,
- streaming,
- procesamiento incremental.

## Fórmulas complejas

Mitigación:

- parser parcial,
- fallback raw formula.

## Macros VBA

Fuera del MVP inicial.

---

# Éxito del MVP

El MVP será exitoso si:

- puede procesar un Excel de 129 MB,
- genera contexto entendible,
- detecta relaciones principales,
- genera documentación útil,
- y permite que Codex comprenda el workbook sin abrir el Excel directamente.
