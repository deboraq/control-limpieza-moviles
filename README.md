# Control de limpieza — móviles

Panel web para cargar un libro Excel de control, ver **gráficos**, **filtrar** la tabla y **exportar** a Excel o PDF para supervisores. Todo el procesamiento es **local en el navegador** (los datos no se suben a ningún servidor).

**Repositorio:** [github.com/deboraq/control-limpieza-moviles](https://github.com/deboraq/control-limpieza-moviles)

---

## Qué hay en este proyecto

| Archivo | Descripción |
|--------|-------------|
| **`ver_graficos_control.html`** | **Principal.** Abre este archivo en el navegador (o úsalo con GitHub Pages). No requiere instalación. |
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

## GitHub Pages (enlace web sin enviar el archivo)

Si activas Pages en este repositorio, tendrás una URL pública para abrir el panel sin adjuntar el HTML por correo.

1. En GitHub: **Settings** → **Pages**.
2. **Source:** Deploy from a branch → rama **`main`** y carpeta **`/ (root)`**.
3. Tras unos minutos, la URL será algo como:  
   `https://deboraq.github.io/control-limpieza-moviles/ver_graficos_control.html`

*(Si GitHub muestra solo la raíz del sitio, entra a `/ver_graficos_control.html` o renombra el archivo a `index.html` en una rama futura.)*

---

## Qué subir a este repositorio (mantenimiento)

**Sí conviene incluir en el commit:**

- `ver_graficos_control.html`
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
