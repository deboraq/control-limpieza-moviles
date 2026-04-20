# Formato esperado del Excel de control

El archivo debe ser **`.xlsx`** (Excel moderno). El panel lee **todas las hojas** del libro.

## 1. Solapas (pestañas)

- Cada **solapa = un día** en el que se hizo el control.
- El **nombre de la solapa** se usa como referencia de fecha (p. ej. `06 ABRIL`, `09 ABRIL`, `13-ABRIL`).
- A medida que hay más controles, se **añaden hojas nuevas**; no hace falta renombrar las antiguas.

## 2. Tabla dentro de cada hoja

En alguna fila debe aparecer el encabezado con (como mínimo) las ideas de:

| FECHA | MOVIL | ESTADO |
|-------|-------|--------|
| *(opcional en cada fila)* | Identificador del móvil | L, S, MS u otros según leyenda |

- **MOVIL:** identificador (ej. `UB-568`, `UL-22`).
- **ESTADO:** según la leyenda del libro, por ejemplo:
  - **L** — Limpio  
  - **S** — Sucio  
  - **MS** — Muy sucio  
  - Otros textos (p. ej. ubicación) se agrupan como categorías adicionales en los gráficos.

La primera fila de datos puede llevar la fecha en la columna FECHA; las siguientes filas suelen repetir movil/estado con la misma fecha de control del día (la fecha “oficial” del informe se alinea con el **día de la solapa**).

## 3. Ejemplo mínimo (conceptual)

**Hoja `06 ABRIL`**

| FECHA     | MOVIL  | ESTADO |
|-----------|--------|--------|
| 2026-04-06 | UB-568 | L      |
|           | UB-569 | S      |
|           | UB-567 | MS     |

*(Las filas sin FECHA repetida heredan el mismo día de control según la lógica del lector.)*

## 4. Qué no hace falta subir a GitHub

- Este documento describe el formato; **no** incluyas aquí un Excel con datos reales de tu operación si el repositorio es público.
- Cada usuario del panel abre **su propio** `.xlsx` desde su ordenador.
