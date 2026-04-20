# -*- coding: utf-8 -*-
"""
Lee CONTROL LIMPIEZA MOVILES.xlsx y genera:
  - informe_limpieza.html  (gráficos en el navegador)
  - resumen_limpieza.xlsx  (tabla limpia + hoja para gráfico en Excel)
"""
from __future__ import annotations

import json
import re
import sys
import unicodedata
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter

EXCEL_ENTRADA = Path(__file__).resolve().parent / "CONTROL LIMPIEZA MOVILES.xlsx"
SALIDA_HTML = Path(__file__).resolve().parent / "informe_limpieza.html"
SALIDA_XLSX = Path(__file__).resolve().parent / "resumen_limpieza.xlsx"


def _norm_cell(s: str) -> str:
    s = unicodedata.normalize("NFD", s.strip().upper())
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def _es_fila_nota(movil, estado) -> bool:
    if movil is None or (isinstance(movil, float) and pd.isna(movil)):
        return False
    s = str(movil).strip().upper()
    return s.startswith("NOTA")


def _mes_desde_token(tok: str) -> int | None:
    t = _norm_cell(tok)
    abrev = {
        "ENE": 1,
        "FEB": 2,
        "MAR": 3,
        "ABR": 4,
        "MAY": 5,
        "JUN": 6,
        "JUL": 7,
        "AGO": 8,
        "SEP": 9,
        "SET": 9,
        "OCT": 10,
        "NOV": 11,
        "DIC": 12,
    }
    largos = {
        "ENERO": 1,
        "FEBRERO": 2,
        "MARZO": 3,
        "ABRIL": 4,
        "MAYO": 5,
        "JUNIO": 6,
        "JULIO": 7,
        "AGOSTO": 8,
        "SEPTIEMBRE": 9,
        "OCTUBRE": 10,
        "NOVIEMBRE": 11,
        "DICIEMBRE": 12,
    }
    if t in largos:
        return largos[t]
    p3 = t[:3]
    if p3 in abrev:
        return abrev[p3]
    for nombre, num in largos.items():
        if t.startswith(_norm_cell(nombre)[:4]):
            return num
    return None


def _fecha_desde_nombre_solapa(nombre_hoja: str, año: int) -> str | None:
    """Día del control = nombre de la solapa (p. ej. '06 ABRIL', '13-ABRIL')."""
    m = re.search(r"(\d{1,2})[\s.\-_]+([A-Za-zÁÉÍÓÚÑáéíóúñ]{3,})", nombre_hoja.strip())
    if not m:
        return None
    dia = int(m.group(1))
    mes = _mes_desde_token(m.group(2))
    if not mes or not (1 <= dia <= 31):
        return None
    try:
        d = pd.Timestamp(year=año, month=mes, day=dia).date()
    except (ValueError, TypeError):
        return None
    if d.day != dia or d.month != mes:
        return None
    return d.isoformat()


def _inferir_año_columna_fecha(df: pd.DataFrame, col_fecha: int | None, start_row: int) -> int:
    from datetime import datetime

    y = datetime.now().year
    if col_fecha is None:
        return y
    for i in range(start_row, min(len(df), start_row + 50)):
        val = df.iloc[i, col_fecha]
        if pd.isna(val):
            continue
        try:
            dt = pd.to_datetime(val, errors="coerce")
            if pd.notna(dt) and 2000 <= int(dt.year) <= 2100:
                return int(dt.year)
        except (ValueError, TypeError):
            continue
    return y


def _primera_fecha_columna(df: pd.DataFrame, col_fecha: int | None, start_row: int) -> str | None:
    if col_fecha is None:
        return None
    for i in range(start_row, min(len(df), start_row + 50)):
        val = df.iloc[i, col_fecha]
        if pd.isna(val):
            continue
        try:
            dt = pd.to_datetime(val, errors="coerce")
            if pd.notna(dt):
                return dt.date().isoformat()
        except (ValueError, TypeError):
            continue
    return None


def _detectar_encabezado_tabla(df: pd.DataFrame) -> dict | None:
    """Localiza fila FECHA / MOVIL / ESTADO aunque la tabla empiece más abajo."""
    max_r = min(len(df), 35)
    for i in range(max_r):
        row = df.iloc[i]
        idx_fecha = idx_movil = idx_estado = None
        for j, val in enumerate(row):
            if pd.isna(val):
                continue
            n = _norm_cell(str(val))
            if n == "FECHA":
                idx_fecha = j
            elif n == "MOVIL":
                idx_movil = j
            elif n == "ESTADO":
                idx_estado = j
        if idx_movil is not None and idx_estado is not None:
            return {"row": i, "fecha": idx_fecha, "movil": idx_movil, "estado": idx_estado}
    return None


def parse_hoja(df: pd.DataFrame, nombre_hoja: str) -> list[dict]:
    """
    Cada solapa = un día de control. La fecha del informe es la del nombre de la hoja
    (coincide con el día del control). MOVIL y ESTADO se leen de la tabla (columnas del encabezado).
    """
    meta = _detectar_encabezado_tabla(df)
    if not meta:
        return []
    hrow = meta["row"]
    ic_fecha = meta["fecha"]
    ic_movil = meta["movil"]
    ic_estado = meta["estado"]
    start = hrow + 1
    año = _inferir_año_columna_fecha(df, ic_fecha, start)
    fecha_control = _fecha_desde_nombre_solapa(nombre_hoja, año)
    if not fecha_control:
        fecha_control = _primera_fecha_columna(df, ic_fecha, start)

    filas: list[dict] = []
    for i in range(start, len(df)):
        r = df.iloc[i]
        movil = r.iloc[ic_movil]
        estado = r.iloc[ic_estado]
        if _es_fila_nota(movil, estado):
            break
        if movil is None or (isinstance(movil, float) and pd.isna(movil)):
            continue
        movil_str = str(movil).strip()
        if not movil_str:
            continue
        est = ""
        if estado is not None and not (isinstance(estado, float) and pd.isna(estado)):
            est = str(estado).strip()
        filas.append(
            {
                "fecha": fecha_control,
                "movil": movil_str,
                "estado": est,
                "hoja": nombre_hoja,
            }
        )
    return filas


def normalizar_estado(est: str) -> str:
    e = est.strip().upper()
    if e in ("L", "S", "MS"):
        return e
    if "PLAYA" in e or "OLMOS" in e:
        return "PLAYA OLMOS"
    if not e:
        return "SIN DATO"
    return e


def agregar_por_fecha(registros: list[dict]) -> dict[str, dict[str, int]]:
    por_fecha: dict[str, dict[str, int]] = {}
    for row in registros:
        f = row["fecha"] or "sin_fecha"
        cat = normalizar_estado(row["estado"])
        por_fecha.setdefault(f, {})
        por_fecha[f][cat] = por_fecha[f].get(cat, 0) + 1
    return por_fecha


def totales_globales(registros: list[dict]) -> dict[str, int]:
    t: dict[str, int] = {}
    for row in registros:
        cat = normalizar_estado(row["estado"])
        t[cat] = t.get(cat, 0) + 1
    return t


def etiqueta_estado(codigo: str) -> str:
    m = {
        "L": "Limpio",
        "S": "Sucio",
        "MS": "Muy sucio",
        "PLAYA OLMOS": "Playa Olmos",
        "SIN DATO": "Sin dato",
    }
    return m.get(codigo, codigo)


def generar_html(registros: list[dict], por_fecha: dict[str, dict[str, int]], totales: dict[str, int]) -> str:
    fechas_orden = sorted([k for k in por_fecha if k != "sin_fecha"])
    categorias = sorted(set(totales.keys()), key=lambda x: (x not in ("L", "S", "MS"), x))

    datasets_por_fecha = []
    for cat in categorias:
        datasets_por_fecha.append(
            {
                "label": etiqueta_estado(cat),
                "data": [por_fecha.get(f, {}).get(cat, 0) for f in fechas_orden],
            }
        )

    pie_labels = [etiqueta_estado(c) for c in categorias]
    pie_data = [totales[c] for c in categorias]

    payload = {
        "fechas": fechas_orden,
        "datasetsPorFecha": datasets_por_fecha,
        "pieLabels": pie_labels,
        "pieData": pie_data,
        "tabla": registros,
    }
    json_str = json.dumps(payload, ensure_ascii=False)

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Estadísticas — Control limpieza móviles</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
  <style>
    :root {{
      --bg: #0f1419;
      --card: #1a2332;
      --text: #e7ecf3;
      --muted: #8b9bb4;
      --accent: #3b82f6;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0; font-family: "Segoe UI", system-ui, sans-serif;
      background: linear-gradient(160deg, #0b0f14 0%, var(--bg) 40%);
      color: var(--text); min-height: 100vh; padding: 1.5rem;
    }}
    h1 {{ font-size: 1.35rem; font-weight: 600; margin: 0 0 0.25rem; }}
    .sub {{ color: var(--muted); font-size: 0.9rem; margin-bottom: 1.5rem; }}
    .grid {{
      display: grid; gap: 1rem;
      grid-template-columns: 1fr; max-width: 1100px; margin: 0 auto;
    }}
    @media (min-width: 900px) {{
      .grid {{ grid-template-columns: 1.2fr 1fr; }}
    }}
    .card {{
      background: var(--card); border-radius: 12px; padding: 1rem 1.1rem;
      border: 1px solid rgba(255,255,255,.06);
    }}
    .card h2 {{ font-size: 1rem; margin: 0 0 0.75rem; color: var(--muted); font-weight: 500; }}
    canvas {{ max-height: 320px; }}
    table {{
      width: 100%; border-collapse: collapse; font-size: 0.85rem;
      margin-top: 0.5rem;
    }}
    th, td {{ padding: 0.45rem 0.5rem; text-align: left; border-bottom: 1px solid rgba(255,255,255,.08); }}
    th {{ color: var(--muted); font-weight: 500; }}
    .wrap {{ max-width: 1100px; margin: 0 auto; }}
    .kpis {{
      display: flex; flex-wrap: wrap; gap: 0.75rem; margin-bottom: 1rem;
    }}
    .kpi {{
      background: var(--card); border-radius: 10px; padding: 0.65rem 1rem;
      border: 1px solid rgba(255,255,255,.06); min-width: 120px;
    }}
    .kpi span {{ display: block; font-size: 1.4rem; font-weight: 600; }}
    .kpi small {{ color: var(--muted); }}
  </style>
</head>
<body>
  <div class="wrap">
    <h1>Control de limpieza — móviles</h1>
    <p class="sub">Generado desde el Excel de control. Abre este archivo tras ejecutar <code>python generar_dashboard.py</code> para actualizar datos.</p>
    <div class="kpis" id="kpis"></div>
    <div class="grid">
      <div class="card">
        <h2>Por fecha de control</h2>
        <canvas id="chartFechas"></canvas>
      </div>
      <div class="card">
        <h2>Distribución total</h2>
        <canvas id="chartPie"></canvas>
      </div>
    </div>
    <div class="card" style="margin-top:1rem; max-width:1100px; margin-left:auto; margin-right:auto;">
      <h2>Detalle de registros</h2>
      <div style="overflow-x:auto; max-height:280px;">
        <table id="tbl"><thead><tr><th>Fecha</th><th>Móvil</th><th>Estado</th><th>Hoja</th></tr></thead><tbody></tbody></table>
      </div>
    </div>
  </div>
  <script>
    const DATA = {json_str};

    const colores = [
      "#22c55e", "#eab308", "#ef4444", "#a855f7", "#64748b", "#06b6d4", "#f97316"
    ];

    function renderKpis() {{
      const n = DATA.tabla.length;
      const iL = DATA.pieLabels.indexOf("Limpio");
      const limpios = iL >= 0 ? DATA.pieData[iL] : 0;
      document.getElementById("kpis").innerHTML = `
        <div class="kpi"><small>Registros</small><span>${{n}}</span></div>
        <div class="kpi"><small>Fechas de control</small><span>${{DATA.fechas.length}}</span></div>
        <div class="kpi"><small>Limpios (L)</small><span>${{limpios}}</span></div>
      `;
    }}

    const ctxBar = document.getElementById("chartFechas");
    new Chart(ctxBar, {{
      type: "bar",
      data: {{
        labels: DATA.fechas,
        datasets: DATA.datasetsPorFecha.map((ds, i) => ({{
          label: ds.label,
          data: ds.data,
          backgroundColor: colores[i % colores.length],
          borderRadius: 4,
        }}))
      }},
      options: {{
        responsive: true,
        plugins: {{
          legend: {{ position: "bottom", labels: {{ color: "#cbd5e1" }} }}
        }},
        scales: {{
          x: {{ stacked: true, ticks: {{ color: "#94a3b8" }} }},
          y: {{ stacked: true, beginAtZero: true, ticks: {{ color: "#94a3b8", stepSize: 1 }} }}
        }}
      }}
    }});

    new Chart(document.getElementById("chartPie"), {{
      type: "doughnut",
      data: {{
        labels: DATA.pieLabels,
        datasets: [{{
          data: DATA.pieData,
          backgroundColor: colores,
          borderWidth: 0
        }}]
      }},
      options: {{
        responsive: true,
        plugins: {{
          legend: {{ position: "bottom", labels: {{ color: "#cbd5e1", boxWidth: 12 }} }}
        }}
      }}
    }});

    const tb = document.querySelector("#tbl tbody");
    DATA.tabla.forEach(r => {{
      const tr = document.createElement("tr");
      tr.innerHTML = `<td>${{r.fecha||""}}</td><td>${{r.movil}}</td><td>${{r.estado}}</td><td>${{r.hoja}}</td>`;
      tb.appendChild(tr);
    }});
    renderKpis();
  </script>
</body>
</html>
"""


def escribir_excel_resumen(registros: list[dict], por_fecha: dict[str, dict[str, int]], totales: dict[str, int]) -> None:
    wb = Workbook()
    ws_datos = wb.active
    ws_datos.title = "Detalle"
    ws_datos.append(["Fecha", "Móvil", "Estado", "Estado_norm", "Hoja"])
    for r in registros:
        ws_datos.append(
            [
                r["fecha"],
                r["movil"],
                r["estado"],
                normalizar_estado(r["estado"]),
                r["hoja"],
            ]
        )

    ws_agg = wb.create_sheet("Por_fecha")
    fechas = sorted([k for k in por_fecha if k != "sin_fecha"])
    cats = sorted(set(totales.keys()), key=lambda x: (x not in ("L", "S", "MS"), x))
    ws_agg.append(["Fecha"] + [etiqueta_estado(c) for c in cats])
    for f in fechas:
        row = [f] + [por_fecha.get(f, {}).get(c, 0) for c in cats]
        ws_agg.append(row)

    # Gráfico de barras apiladas en la hoja Por_fecha
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Estados por fecha"
    chart.y_axis.title = "Cantidad"
    chart.x_axis.title = "Fecha"
    chart.grouping = "stacked"
    chart.overlap = 100
    data_ref = Reference(ws_agg, min_col=2, min_row=1, max_col=1 + len(cats), max_row=1 + len(fechas))
    cats_ref = Reference(ws_agg, min_col=1, min_row=2, max_row=1 + len(fechas))
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws_agg.add_chart(chart, f"{get_column_letter(len(cats) + 3)}2")

    pie = PieChart()
    pie.title = "Total por estado"
    ws_tot = wb.create_sheet("Totales")
    ws_tot.append(["Estado", "Cantidad"])
    for c in cats:
        ws_tot.append([etiqueta_estado(c), totales[c]])
    pie_data_ref = Reference(ws_tot, min_col=2, min_row=2, max_row=1 + len(cats))
    pie_labels_ref = Reference(ws_tot, min_col=1, min_row=2, max_row=1 + len(cats))
    pie.add_data(pie_data_ref, titles_from_data=False)
    pie.set_categories(pie_labels_ref)
    ws_tot.add_chart(pie, "D2")

    wb.save(SALIDA_XLSX)


def main() -> int:
    if not EXCEL_ENTRADA.is_file():
        print(f"No se encuentra el archivo: {EXCEL_ENTRADA}", file=sys.stderr)
        return 1

    todos: list[dict] = []
    xl = pd.ExcelFile(EXCEL_ENTRADA)
    for nombre in xl.sheet_names:
        df = pd.read_excel(EXCEL_ENTRADA, sheet_name=nombre, header=None)
        todos.extend(parse_hoja(df, nombre))

    por_fecha = agregar_por_fecha(todos)
    totales = totales_globales(todos)

    SALIDA_HTML.write_text(generar_html(todos, por_fecha, totales), encoding="utf-8")
    escribir_excel_resumen(todos, por_fecha, totales)

    print(f"Registros leídos: {len(todos)}")
    print(f"HTML:  {SALIDA_HTML}")
    print(f"Excel: {SALIDA_XLSX}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
