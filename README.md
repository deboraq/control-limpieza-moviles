# Control de limpieza — móviles

Panel web para cargar un libro Excel de control, ver **gráficos**, **filtrar** la tabla y **exportar** a Excel o PDF para supervisores. Todo el procesamiento es **local en el navegador** (los datos no se suben a ningún servidor).

**Repositorio:** [github.com/deboraq/control-limpieza-moviles](https://github.com/deboraq/control-limpieza-moviles)

---

## Qué hay en este proyecto

| Archivo | Descripción |
|--------|-------------|
| **`ver_graficos_control.html`** | **Principal.** Abre este archivo en el navegador (o úsalo con GitHub Pages). No requiere instalación. |
| **`index.html`** | Redirige al panel; sirve para que la URL corta de GitHub Pages abra el panel directamente. |
| `.github/workflows/pages.yml` | Publica el sitio en GitHub Pages cuando haces `push` a `main`. |
| `generar_dashboard.py` | Opcional. Si tienes Python, genera `informe_limpieza.html` y `resumen_limpieza.xlsx` desde el mismo Excel. |
| `requirements.txt` | Dependencias Python solo si usas el script anterior. |
| `docs/ejemplo-excel-esperado.md` | Cómo debe organizarse el Excel de control (solapas, columnas). |

No hace falta subir el Excel real del trabajo a GitHub: cada usuario abre el HTML y elige su propio `.xlsx` en el PC.

---

## Cómo usarlo (usuarios finales)

1. Descarga o clona el repositorio (o solo el archivo `ver_graficos_control.html`).
2. Haz **doble clic** en `ver_graficos_control.html` o ábrelo con Chrome / Edge / Firefox.
3. Pulsa **Seleccionar Excel** y elige tu archivo `CONTROL LIMPIEZA MOVILES.xlsx` (o el nombre que uses).
4. Revisa **Resumen** (gráficos) y **Tabla** (filtros, búsqueda, exportaciones).

**Internet:** la primera vez (o si vacías la caché) hace falta conexión para cargar librerías desde CDN (lectura de Excel, gráficos, PDF).

---

## GitHub Pages (enlace web)

El repositorio incluye un **workflow** que despliega el panel al hacer `push` a `main`.

### Activación única (en tu cuenta GitHub)

1. Entra al repo → **Settings** → **Pages** (menú izquierdo).
2. En **Build and deployment** → **Source**, elige **GitHub Actions** (no “Deploy from a branch”).
3. Guarda si hace falta. El primer `push` después de esto ejecutará el workflow.

Si GitHub pide permisos para Actions: **Settings** → **Actions** → **General** → *Workflow permissions* → marca **Read and write** y guarda (solo si el despliegue falla por permisos).

### URL del sitio

Tras un despliegue correcto (pestaña **Actions** con ✓ verde):

- **Inicio:** `https://deboraq.github.io/control-limpieza-moviles/` → redirige al panel.
- **Directo:** `https://deboraq.github.io/control-limpieza-moviles/ver_graficos_control.html`

*(Sustituye `deboraq` si tu usuario de GitHub es otro.)*

---

## Qué subir a este repositorio (mantenimiento)

**Sí conviene incluir en el commit:**

- `ver_graficos_control.html`, `index.html`
- `.github/workflows/pages.yml` (Pages)
- `README.md` (este archivo)
- `.gitignore`
- `docs/ejemplo-excel-esperado.md`
- Opcional: `generar_dashboard.py` y `requirements.txt` si quieres documentar el flujo con Python

**No es obligatorio ni recomendable (datos sensibles):**

- Hojas de cálculo con datos reales de operación (`*.xlsx` de producción).
- Archivos generados localmente como `informe_limpieza.html` o `resumen_limpieza.xlsx` (se pueden regenerar).

El `.gitignore` ignora por defecto los Excel y salidas generadas para no subirlos por accidente.

---

## Formato del Excel de control (resumen)

- **Una solapa por cada día** de inspección (el nombre suele incluir día y mes, p. ej. `06 ABRIL`, `13-ABRIL`).
- En cada hoja, una tabla con columnas **FECHA**, **MOVIL** y **ESTADO** (valores típicos: `L`, `S`, `MS`).
- Detalle completo y ejemplo de filas: [`docs/ejemplo-excel-esperado.md`](docs/ejemplo-excel-esperado.md).

---

## Script opcional (Python)

Solo si quieres generar informes desde la línea de comandos en tu máquina:

```bash
pip install -r requirements.txt
python generar_dashboard.py
```

Genera `informe_limpieza.html` y `resumen_limpieza.xlsx` junto al Excel de entrada `CONTROL LIMPIEZA MOVILES.xlsx` en la misma carpeta.

---

## Privacidad

- El panel **no envía** el Excel a internet: la lectura es **en el navegador** (JavaScript).
- Si el repositorio es **público**, no subas archivos con datos personales o operativos reales.

---

## Licencia y autor

Ajusta esta sección si usas una licencia concreta (MIT, propia, etc.).
