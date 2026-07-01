# Fórmulas y Funciones Esenciales de Excel — Aumovio

Curso interactivo de una sola página (HTML estático) sobre las fórmulas y funciones
esenciales de Excel, con teoría, referencia rápida ES/EN, quiz y **6 ejercicios
prácticos descargables** en un workbook `.xlsx`.

## Contenido

| Módulo | Tema | Ejercicio (hoja del workbook) |
|--------|------|-------------------------------|
| 1 | Fundamentos: operadores y referencias `$` | `Ej1_Fundamentos` |
| 2 | Matemáticas y estadística (KPIs) | `Ej2_MatEstadistica` |
| 3 | Lógicas (IF / IFS / AND / OR / NOT) | `Ej3_Logicas` |
| 4 | Búsqueda y referencia (XLOOKUP / INDEX+MATCH) | `Ej4_Busqueda` |
| 5 | Texto (parseo de Part Numbers) | `Ej5_Texto` |
| 6 | Fecha y hora (lead time, días hábiles) | `Ej6_Fechas` |

Cada ejercicio tiene su hoja `_Solucion` al lado.

## Archivos

```
curso_formulas_web/
├── index.html                          # La página (abre directo en el navegador)
├── ejercicios_formulas_aumovio.xlsx    # Workbook descargable de ejercicios
├── generar_ejercicios_formulas.py      # Script que genera el .xlsx (openpyxl)
├── vercel.json                         # Config de despliegue
├── .gitignore
└── README.md
```

## Ver en local

Es un sitio 100% estático. Basta con abrir `index.html` en el navegador, o servirlo:

```bash
# Opción rápida con Python
python -m http.server 8080
# luego abre http://localhost:8080
```

## Regenerar el workbook de ejercicios

Requiere `openpyxl`:

```bash
pip install openpyxl
python generar_ejercicios_formulas.py
```

## Publicar en GitHub + Vercel

### 1. GitHub
Crea un repositorio nuevo (por ejemplo `curso-excel-formulas`) y sube esta carpeta:

```bash
git remote add origin https://github.com/<tu-usuario>/curso-excel-formulas.git
git branch -M main
git push -u origin main
```

### 2. Vercel
1. Entra a [vercel.com](https://vercel.com) → **Add New… → Project**.
2. Importa el repositorio de GitHub.
3. **Framework Preset:** `Other` (es HTML estático, no requiere build).
4. **Root Directory:** la carpeta que contiene `index.html`
   (si subiste solo esta carpeta, déjalo en la raíz).
5. **Build Command:** vacío · **Output Directory:** vacío (o `.`).
6. **Deploy.**

Vercel servirá `index.html` como página principal y el `.xlsx` como descarga
directa (el header `Content-Disposition` ya está configurado en `vercel.json`).

> Cada `git push` a `main` genera un nuevo despliegue automático.

## Controles de la presentación

- `←` / `→` o barra espaciadora — navegar
- `F` — pantalla completa
- `D` — alternar modo Panel (dashboard)
- `Inicio` / `Fin` — primera / última diapositiva

---

Notas de las funciones: los nombres se muestran en **inglés (español)** —
p. ej. `SUM` (SUMA), `IF` (SI), `XLOOKUP` (BUSCARX). Excel muestra las funciones
en el idioma de la interfaz del usuario; el archivo `.xlsx` las guarda en inglés
y se traducen automáticamente al abrirlo.
