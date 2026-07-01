"""Genera el workbook de ejercicios para el curso 'Formulas y Funciones Esenciales de Excel'.

6 ejercicios (uno por modulo del temario) + hoja de soluciones para cada uno.
Salida: ejercicios_formulas_aumovio.xlsx (junto a este script, para servir en la web).

Las formulas se escriben con nombres en INGLES (openpyxl las guarda asi; Excel las
muestra traducidas al idioma de la interfaz del usuario).
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime, os

# -------- Paleta Aumovio --------
RED = "E2231A"
RED_DARK = "B81810"
BLACK = "0E0E10"
GREEN_DARK = "0F7B3F"
LIGHT_RED = "FDE7E5"
LIGHT_GREEN = "E7F8EE"
LIGHT_AMBER = "FFF4DC"
INPUT_YELLOW = "FFFDE7"
GRAY_BG = "F4F4F5"
SEGOE = "Segoe UI"

font_title = Font(name=SEGOE, size=18, bold=True, color=RED)
font_sub = Font(name=SEGOE, size=11, italic=True, color="595959")
font_h = Font(name=SEGOE, size=11, bold=True, color="FFFFFF")
font_normal = Font(name=SEGOE, size=11)
font_bold = Font(name=SEGOE, size=11, bold=True)
font_mono = Font(name="Consolas", size=10, color=RED_DARK)
font_solution = Font(name="Consolas", size=10, color=GREEN_DARK, bold=True)
font_hint = Font(name=SEGOE, size=11, italic=True, color="8B5A00")

fill_header = PatternFill("solid", fgColor=RED)
fill_section = PatternFill("solid", fgColor=BLACK)
fill_step = PatternFill("solid", fgColor=GRAY_BG)
fill_solution = PatternFill("solid", fgColor=LIGHT_GREEN)
fill_problem = PatternFill("solid", fgColor=LIGHT_RED)
fill_hint = PatternFill("solid", fgColor=LIGHT_AMBER)
fill_input = PatternFill("solid", fgColor=INPUT_YELLOW)

thin = Side(border_style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
align_left = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
align_left_top = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)


def setup_sheet(ws, title, subtitle, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    last_col = get_column_letter(len(widths))
    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = title
    ws["A1"].font = font_title
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32
    ws.merge_cells(f"A2:{last_col}2")
    ws["A2"] = subtitle
    ws["A2"].font = font_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22
    ws.sheet_view.showGridLines = False


def write_header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = font_h
        c.fill = fill_header
        c.alignment = align_center
        c.border = border
    ws.row_dimensions[row].height = 26


def write_data_row(ws, row, values, fill=None):
    for i, v in enumerate(values, 1):
        c = ws.cell(row=row, column=i, value=v)
        c.font = font_normal
        c.alignment = align_left
        c.border = border
        if fill:
            c.fill = fill


def block(ws, row, c0, c1, text, fill=fill_step, font=font_bold, height=None):
    first, last = get_column_letter(c0), get_column_letter(c1)
    ws.merge_cells(f"{first}{row}:{last}{row}")
    cell = ws.cell(row=row, column=c0, value=text)
    cell.font = font
    cell.fill = fill
    cell.alignment = align_left_top
    cell.border = border
    if height:
        ws.row_dimensions[row].height = height


def mark_input(ws, row, col):
    c = ws.cell(row=row, column=col)
    c.fill = fill_input
    c.font = font_mono
    c.border = border


# ============================================================
wb = Workbook()

# ---------- 00 INSTRUCCIONES ----------
ws0 = wb.active
ws0.title = "00_Instrucciones"
setup_sheet(ws0,
            "AUMOVIO  ·  Formulas y Funciones Esenciales de Excel",
            "Curso practico  ·  nivel basico-intermedio  ·  6 ejercicios",
            [4, 30, 78])

ws0.merge_cells("A4:C4")
ws0["A4"] = "Como usar este libro"
ws0["A4"].font = Font(name=SEGOE, size=14, bold=True, color="FFFFFF")
ws0["A4"].fill = fill_section
ws0["A4"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws0.row_dimensions[4].height = 28

guide = [
    ("1.", "Lee el OBJETIVO y los PASOS", "En la parte superior de cada hoja de ejercicio."),
    ("2.", "Completa las celdas AMARILLAS", "Son las que debes escribir con tu formula."),
    ("3.", "Compara con la hoja _Solucion", "Cada ejercicio tiene su solucion al lado. Abrela solo despues de intentar."),
    ("4.", "Los nombres estan en ingles", "Excel los muestra en tu idioma. Ej: SUM=SUMA, IF=SI, XLOOKUP=BUSCARX."),
]
for i, (n, t, d) in enumerate(guide, start=6):
    ws0.cell(row=i, column=1, value=n).font = Font(name=SEGOE, size=12, bold=True, color=RED)
    ws0.cell(row=i, column=2, value=t).font = font_bold
    ws0.cell(row=i, column=3, value=d).font = font_normal
    ws0.row_dimensions[i].height = 22

idx_row = 12
ws0.merge_cells(f"A{idx_row}:C{idx_row}")
ws0.cell(row=idx_row, column=1, value="Indice de ejercicios").font = Font(name=SEGOE, size=14, bold=True, color="FFFFFF")
ws0.cell(row=idx_row, column=1).fill = fill_section
ws0.cell(row=idx_row, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws0.row_dimensions[idx_row].height = 26

index = [
    ("Ej 1", "Fundamentos de formulas",
     "Operadores y referencias relativas / absolutas / mixtas (=, +, *, $A$1)"),
    ("Ej 2", "Matematicas y estadistica",
     "SUM, AVERAGE, MIN, MAX, COUNT/COUNTA, ROUND, INT, MOD  (KPIs de planta)"),
    ("Ej 3", "Funciones logicas",
     "IF, IFS, AND, OR, NOT  (clasificacion OK/NOK, semaforos)"),
    ("Ej 4", "Busqueda y referencia",
     "XLOOKUP / VLOOKUP e INDEX+MATCH  (cruce de catalogos)"),
    ("Ej 5", "Funciones de texto",
     "LEFT/RIGHT/MID, LEN, TRIM, PROPER, TEXTJOIN, FIND, SUBSTITUTE  (parseo de PN)"),
    ("Ej 6", "Fecha y hora",
     "TODAY, DATE, DATEDIF, EOMONTH, WORKDAY, NETWORKDAYS  (lead time, dias habiles)"),
]
for i, (k, n, d) in enumerate(index, start=idx_row + 1):
    ws0.cell(row=i, column=1, value=k).font = Font(name=SEGOE, size=11, bold=True, color=RED)
    ws0.cell(row=i, column=2, value=n).font = font_bold
    ws0.cell(row=i, column=3, value=d).font = font_normal
    ws0.row_dimensions[i].height = 20


# ============================================================
# EJERCICIO 1  ·  Fundamentos: operadores y referencias
# ============================================================
ws = wb.create_sheet("Ej1_Fundamentos")
setup_sheet(ws,
            "Ejercicio 1  ·  Fundamentos: operadores y referencias",
            "Aprende la diferencia entre referencia relativa, absoluta ($) y mixta",
            [22, 14, 14, 16, 40])

block(ws, 4, 1, 5,
      "OBJETIVO: calcular el costo total por pieza y el % que representa cada linea sobre el "
      "gran total. La clave: al copiar la formula hacia abajo, el precio unitario debe quedar "
      "FIJO con referencia absoluta ($), pero la cantidad debe moverse (relativa).",
      fill=fill_step, height=54)
block(ws, 5, 1, 5,
      "PASOS:  (1) En D8 = Cantidad * Precio unitario.  (2) En E8 calcula el % sobre el gran "
      "total de E: usa $ para fijar el rango del total.  (3) Copia D8:E8 hacia abajo.",
      fill=fill_hint, font=font_hint, height=40)
block(ws, 6, 1, 5,
      "PISTA referencias:  A1 = relativa (se mueve)   ·   $A$1 = absoluta (fija)   ·   "
      "A$1 y $A1 = mixtas (fija solo fila o solo columna).",
      fill=fill_hint, font=font_hint, height=26)

write_header_row(ws, 8, ["Componente", "Cantidad", "Precio unit.", "Costo total (=B*C)", "% del total (formula)"])
ej1 = [
    ("Carcasa", 120, 4.50),
    ("Tornilleria", 800, 0.12),
    ("Sensor", 120, 9.80),
    ("Conector", 240, 1.35),
    ("Cable", 120, 2.75),
    ("Etiqueta", 120, 0.08),
]
r0 = 9
for i, (nombre, qty, precio) in enumerate(ej1):
    r = r0 + i
    write_data_row(ws, r, (nombre, qty, precio))
    ws.cell(row=r, column=3).number_format = '"$"#,##0.00'
    mark_input(ws, r, 4)
    mark_input(ws, r, 5)
rN = r0 + len(ej1) - 1
# fila de total
tr = rN + 1
ws.cell(row=tr, column=1, value="GRAN TOTAL").font = font_bold
mark_input(ws, tr, 4)
ws.cell(row=tr, column=4).number_format = '"$"#,##0.00'
block(ws, tr + 2, 1, 5,
      f"El % de cada fila debe apuntar al mismo gran total (D${tr}). Si lo dejas relativo, al copiar "
      f"se desalinea. Escribe:  =D9/$D${tr}   y da formato de %.",
      fill=fill_step, font=font_normal, height=30)

# Solucion 1
wss = wb.create_sheet("Ej1_Solucion")
setup_sheet(wss, "Solucion  ·  Ejercicio 1",
            "Costo = B*C  ·  % = costo / $gran_total$ (referencia absoluta)",
            [22, 14, 14, 16, 18])
write_header_row(wss, 4, ["Componente", "Cantidad", "Precio unit.", "Costo total", "% del total"])
sr0 = 5
for i, (nombre, qty, precio) in enumerate(ej1):
    r = sr0 + i
    write_data_row(wss, r, (nombre, qty, precio))
    wss.cell(row=r, column=3).number_format = '"$"#,##0.00'
    c = wss.cell(row=r, column=4, value=f"=B{r}*C{r}")
    c.font = font_solution; c.fill = fill_solution; c.number_format = '"$"#,##0.00'
srN = sr0 + len(ej1) - 1
str_ = srN + 1
wss.cell(row=str_, column=1, value="GRAN TOTAL").font = font_bold
tc = wss.cell(row=str_, column=4, value=f"=SUM(D{sr0}:D{srN})")
tc.font = font_solution; tc.fill = fill_solution; tc.number_format = '"$"#,##0.00'
for i in range(len(ej1)):
    r = sr0 + i
    pc = wss.cell(row=r, column=5, value=f"=D{r}/$D${str_}")
    pc.font = font_solution; pc.fill = fill_solution; pc.number_format = "0.0%"


# ============================================================
# EJERCICIO 2  ·  Matematicas y estadistica (KPIs)
# ============================================================
ws = wb.create_sheet("Ej2_MatEstadistica")
setup_sheet(ws,
            "Ejercicio 2  ·  Funciones matematicas y estadisticas",
            "Calcula KPIs de produccion: total, promedio, min, max, conteos y redondeo",
            [10, 12, 12, 12, 12, 34])

block(ws, 4, 1, 6,
      "OBJETIVO: a partir de la produccion diaria de una linea, calcula los KPIs del panel de la "
      "derecha. Fijate en las celdas amarillas: cada una pide una funcion distinta.",
      fill=fill_step, height=40)
block(ws, 5, 1, 6,
      "FUNCIONES:  SUM (SUMA) · AVERAGE (PROMEDIO) · MIN · MAX · COUNT (CONTAR, solo numeros) · "
      "COUNTA (CONTARA, no vacias) · ROUND (REDONDEAR) · INT (ENTERO) · MOD (RESIDUO).",
      fill=fill_hint, font=font_hint, height=32)

write_header_row(ws, 7, ["Dia", "Turno", "Piezas OK", "Scrap", "", ""])
ej2 = [
    (1, "A", 480, 6),
    (2, "A", 512, 4),
    (3, "B", 468, 9),
    (4, "A", 501, 3),
    (5, "B", 495, 7),
    (6, "A", None, None),   # dia sin registro -> COUNT vs COUNTA
    (7, "B", 470, 5),
]
d0 = 8
for i, (dia, turno, ok, scrap) in enumerate(ej2):
    r = d0 + i
    write_data_row(ws, r, (dia, turno, ok, scrap))
dN = d0 + len(ej2) - 1

# Panel KPI (col E-F)
kpis = [
    ("Total piezas OK", "SUM"),
    ("Promedio diario", "AVERAGE"),
    ("Mejor dia (max)", "MAX"),
    ("Peor dia (min)", "MIN"),
    ("Dias con registro", "COUNT"),
    ("Dias en la tabla", "COUNTA"),
    ("Promedio redondeado", "ROUND"),
    ("Piezas por caja de 24", "INT"),
    ("Sobrantes (no caben)", "MOD"),
]
k0 = 8
for i, (lbl, fn) in enumerate(kpis):
    r = k0 + i
    ws.cell(row=r, column=5, value=lbl).font = font_bold
    ws.cell(row=r, column=5).border = border
    mark_input(ws, r, 6)
block(ws, k0 + len(kpis) + 1, 5, 6,
      "INT y MOD: usa el Total OK. Caja=24  ->  cajas llenas = INT(total/24), "
      "sobrantes = MOD(total,24).", fill=fill_step, font=font_normal, height=32)

# Solucion 2
wss = wb.create_sheet("Ej2_Solucion")
setup_sheet(wss, "Solucion  ·  Ejercicio 2", "KPIs con SUM/AVERAGE/MIN/MAX/COUNT/ROUND/INT/MOD",
            [10, 12, 12, 12, 22, 30])
write_header_row(wss, 4, ["Dia", "Turno", "Piezas OK", "Scrap", "KPI", "Formula"])
s0 = 5
for i, (dia, turno, ok, scrap) in enumerate(ej2):
    r = s0 + i
    write_data_row(wss, r, (dia, turno, ok, scrap))
sN = s0 + len(ej2) - 1
rng = f"C{s0}:C{sN}"
sol2 = [
    ("Total piezas OK", f"=SUM({rng})"),
    ("Promedio diario", f"=AVERAGE({rng})"),
    ("Mejor dia (max)", f"=MAX({rng})"),
    ("Peor dia (min)", f"=MIN({rng})"),
    ("Dias con registro", f"=COUNT({rng})"),
    ("Dias en la tabla", f"=COUNTA(A{s0}:A{sN})"),
    ("Promedio redondeado", f"=ROUND(AVERAGE({rng}),0)"),
    ("Cajas llenas de 24", f"=INT(SUM({rng})/24)"),
    ("Sobrantes (MOD 24)", f"=MOD(SUM({rng}),24)"),
]
for i, (lbl, f) in enumerate(sol2):
    r = s0 + i
    wss.cell(row=r, column=5, value=lbl).font = font_bold
    wss.cell(row=r, column=5).border = border
    c = wss.cell(row=r, column=6, value=f)
    c.font = font_solution; c.fill = fill_solution


# ============================================================
# EJERCICIO 3  ·  Funciones logicas
# ============================================================
ws = wb.create_sheet("Ej3_Logicas")
setup_sheet(ws,
            "Ejercicio 3  ·  Funciones logicas (IF / IFS / AND / OR / NOT)",
            "Clasifica piezas OK/NOK y asigna un semaforo de calidad automatico",
            [10, 12, 12, 12, 18, 22])

block(ws, 4, 1, 6,
      "OBJETIVO: para cada lote decide si PASA o RECHAZA (columna E) y asigna un semaforo "
      "Verde/Amarillo/Rojo (columna F) segun el FPY.",
      fill=fill_step, height=36)
block(ws, 5, 1, 6,
      "REGLAS:  PASA si FPY >= 98% Y scrap <= 5.  (usa IF + AND).   "
      "Semaforo:  Verde si FPY>=99, Amarillo si 97-98.9, Rojo si <97  (usa IFS).",
      fill=fill_hint, font=font_hint, height=34)

write_header_row(ws, 7, ["Lote", "FPY %", "Scrap", "Retrabajo", "Resultado (IF+AND)", "Semaforo (IFS)"])
ej3 = [
    ("L-101", 99.2, 3, 1),
    ("L-102", 97.5, 8, 4),
    ("L-103", 98.4, 2, 0),
    ("L-104", 96.1, 12, 9),
    ("L-105", 99.8, 1, 0),
    ("L-106", 98.0, 6, 3),
]
e0 = 8
for i, (lote, fpy, scrap, rt) in enumerate(ej3):
    r = e0 + i
    write_data_row(ws, r, (lote, fpy, scrap, rt))
    ws.cell(row=r, column=2).number_format = "0.0"
    mark_input(ws, r, 5)
    mark_input(ws, r, 6)
block(ws, e0 + len(ej3) + 1, 1, 6,
      "Reto extra: usa NOT para marcar los lotes que NO pasan, u OR para marcar "
      "cualquier lote con scrap>10 O retrabajo>8.", fill=fill_step, font=font_normal, height=30)

# Solucion 3
wss = wb.create_sheet("Ej3_Solucion")
setup_sheet(wss, "Solucion  ·  Ejercicio 3", "IF + AND para PASA/RECHAZA  ·  IFS para el semaforo",
            [10, 12, 12, 12, 24, 26])
write_header_row(wss, 4, ["Lote", "FPY %", "Scrap", "Retrabajo", "Resultado", "Semaforo"])
s0 = 5
for i, (lote, fpy, scrap, rt) in enumerate(ej3):
    r = s0 + i
    write_data_row(wss, r, (lote, fpy, scrap, rt))
    wss.cell(row=r, column=2).number_format = "0.0"
    c1 = wss.cell(row=r, column=5, value=f'=IF(AND(B{r}>=98,C{r}<=5),"PASA","RECHAZA")')
    c1.font = font_solution; c1.fill = fill_solution
    c2 = wss.cell(row=r, column=6,
                  value=f'=IFS(B{r}>=99,"Verde",B{r}>=97,"Amarillo",TRUE,"Rojo")')
    c2.font = font_solution; c2.fill = fill_solution


# ============================================================
# EJERCICIO 4  ·  Busqueda y referencia
# ============================================================
ws = wb.create_sheet("Ej4_Busqueda")
setup_sheet(ws,
            "Ejercicio 4  ·  Busqueda y referencia (XLOOKUP / VLOOKUP / INDEX+MATCH)",
            "Cruza el Work Center capturado contra el catalogo maestro de lineas",
            [14, 22, 22, 4, 14, 22, 14])

block(ws, 4, 1, 7,
      "OBJETIVO: en la tabla de capturas (izquierda) trae la LINEA y el AREA desde el catalogo "
      "maestro (derecha, cols F:H) usando el Work Center como llave.",
      fill=fill_step, height=38)
block(ws, 5, 1, 7,
      "PASOS:  (1) Linea con XLOOKUP (recomendado).  (2) Area con INDEX+MATCH.  "
      "(3) Envuelve en IFERROR para W.C. no encontrados.",
      fill=fill_hint, font=font_hint, height=32)

# Catalogo maestro (F:H)
write_header_row(ws, 7, ["W.C. capturado", "Linea (XLOOKUP)", "Area (INDEX+MATCH)", "", "W.C.", "Linea", "Area"])
catalogo = [
    ("1112233", "Linea A03", "Ensamble"),
    ("1112244", "Linea B07", "Soldadura"),
    ("1112255", "Linea C11", "Pintura"),
    ("1112266", "Linea A03", "Ensamble"),
    ("1112277", "Linea D02", "Pruebas"),
]
capturas = ["1112255", "1112233", "9999999", "1112277", "1112244", "1112266"]

c0 = 8
for i, wc in enumerate(capturas):
    r = c0 + i
    write_data_row(ws, r, (wc,))
    mark_input(ws, r, 2)
    mark_input(ws, r, 3)
# catalogo a la derecha
for i, (wc, linea, area) in enumerate(catalogo):
    r = c0 + i
    ws.cell(row=r, column=5, value=wc).border = border
    ws.cell(row=r, column=6, value=linea).border = border
    ws.cell(row=r, column=7, value=area).border = border
catN = c0 + len(catalogo) - 1
block(ws, c0 + len(capturas) + 1, 1, 7,
      f"El catalogo esta en E:G  (E=W.C., F=Linea, G=Area).   "
      f"XLOOKUP:  =XLOOKUP(A8,$E$8:$E${catN},$F$8:$F${catN},\"No encontrado\")   ·   "
      f"INDEX+MATCH:  =INDEX($G$8:$G${catN},MATCH(A8,$E$8:$E${catN},0))",
      fill=fill_step, font=font_normal, height=34)

# Solucion 4
wss = wb.create_sheet("Ej4_Solucion")
setup_sheet(wss, "Solucion  ·  Ejercicio 4",
            "XLOOKUP para Linea, INDEX+MATCH para Area, ambos con IFERROR",
            [14, 24, 24, 4, 14, 20, 16])
write_header_row(wss, 4, ["W.C.", "Linea (XLOOKUP)", "Area (INDEX+MATCH)", "", "W.C.", "Linea", "Area"])
s0 = 5
for i, (wc, linea, area) in enumerate(catalogo):
    r = s0 + i
    wss.cell(row=r, column=5, value=wc).border = border
    wss.cell(row=r, column=6, value=linea).border = border
    wss.cell(row=r, column=7, value=area).border = border
scatN = s0 + len(catalogo) - 1
for i, wc in enumerate(capturas):
    r = s0 + i
    wss.cell(row=r, column=1, value=wc).border = border
    c1 = wss.cell(row=r, column=2,
                  value=f'=IFERROR(XLOOKUP(A{r},$E${s0}:$E${scatN},$F${s0}:$F${scatN}),"No encontrado")')
    c1.font = font_solution; c1.fill = fill_solution
    c2 = wss.cell(row=r, column=3,
                  value=f'=IFERROR(INDEX($G${s0}:$G${scatN},MATCH(A{r},$E${s0}:$E${scatN},0)),"No encontrado")')
    c2.font = font_solution; c2.fill = fill_solution
block(wss, scatN + 2, 1, 7,
      "Alternativa VLOOKUP (Linea):  =IFERROR(VLOOKUP(A5,$E$5:$G$9,2,FALSE),\"No encontrado\"). "
      "XLOOKUP es mejor porque no depende del numero de columna ni del orden.",
      fill=fill_step, font=font_normal, height=32)


# ============================================================
# EJERCICIO 5  ·  Texto (parseo de Part Numbers)
# ============================================================
ws = wb.create_sheet("Ej5_Texto")
setup_sheet(ws,
            "Ejercicio 5  ·  Funciones de texto (parseo de Part Numbers)",
            "Extrae, limpia y recompone codigos de parte con funciones de texto",
            [22, 12, 12, 12, 12, 30])

block(ws, 4, 1, 6,
      "OBJETIVO: el Part Number tiene el patron  AAA-1234-XX  (prefijo-numero-revision). "
      "Descomponlo en sus partes y luego reconstruye una etiqueta limpia.",
      fill=fill_step, height=38)
block(ws, 5, 1, 6,
      "FUNCIONES:  LEFT (IZQUIERDA) · RIGHT (DERECHA) · MID (EXTRAE) · LEN (LARGO) · "
      "TRIM (ESPACIOS) · FIND (ENCONTRAR) · SUBSTITUTE (SUSTITUIR) · TEXTJOIN (UNIRCADENAS).",
      fill=fill_hint, font=font_hint, height=32)

write_header_row(ws, 7, ["Part Number crudo", "Prefijo (LEFT)", "Rev (RIGHT)", "Largo (LEN)", "Nro (MID)", "Etiqueta (TEXTJOIN)"])
ej5 = [
    ("  ABC-1234-A1 ", ), ("XYZ-0987-B2", ), (" DEF-4455-C3 ", ),
    ("GHI-7788-D4", ), ("  JKL-6600-E5", ),
]
p0 = 8
for i, (pn,) in enumerate(ej5):
    r = p0 + i
    c = ws.cell(row=r, column=1, value=pn); c.font = font_normal; c.border = border; c.fill = fill_problem
    for col in (2, 3, 4, 5, 6):
        mark_input(ws, r, col)
block(ws, p0 + len(ej5) + 1, 1, 6,
      "PISTAS:  primero limpia con TRIM. Prefijo = LEFT(limpio,3). Rev = RIGHT(limpio,2). "
      "Nro = MID(limpio,5,4).  Etiqueta = TEXTJOIN(\"/\",TRUE,prefijo,nro,rev).",
      fill=fill_step, font=font_normal, height=34)

# Solucion 5
wss = wb.create_sheet("Ej5_Solucion")
setup_sheet(wss, "Solucion  ·  Ejercicio 5",
            "TRIM + LEFT/RIGHT/MID + LEN + TEXTJOIN",
            [22, 14, 12, 12, 12, 26])
write_header_row(wss, 4, ["PN crudo", "Prefijo", "Rev", "Largo", "Nro", "Etiqueta"])
s0 = 5
for i, (pn,) in enumerate(ej5):
    r = s0 + i
    wss.cell(row=r, column=1, value=pn).border = border
    # usar una celda limpia via TRIM inline
    clean = f"TRIM(A{r})"
    fs = [
        (2, f"=LEFT({clean},3)"),
        (3, f"=RIGHT({clean},2)"),
        (4, f"=LEN({clean})"),
        (5, f"=MID({clean},5,4)"),
        (6, f'=TEXTJOIN("/",TRUE,LEFT({clean},3),MID({clean},5,4),RIGHT({clean},2))'),
    ]
    for col, f in fs:
        c = wss.cell(row=r, column=col, value=f)
        c.font = font_solution; c.fill = fill_solution
block(wss, s0 + len(ej5) + 1, 1, 6,
      "Con FIND puedes ubicar el guion sin asumir posiciones fijas:  "
      "MID(TRIM(A5),FIND(\"-\",TRIM(A5))+1,4).  SUBSTITUTE(A5,\"-\",\"\") quita todos los guiones.",
      fill=fill_step, font=font_normal, height=32)


# ============================================================
# EJERCICIO 6  ·  Fecha y hora (lead time / dias habiles)
# ============================================================
ws = wb.create_sheet("Ej6_Fechas")
setup_sheet(ws,
            "Ejercicio 6  ·  Fecha y hora (lead time y dias habiles)",
            "Calcula duraciones, dias laborables y fechas de entrega",
            [16, 16, 18, 18, 18, 30])

block(ws, 4, 1, 6,
      "OBJETIVO: con la fecha de orden y la fecha de entrega, calcula el lead time total, "
      "los dias habiles y proyecta una fecha comprometida.",
      fill=fill_step, height=36)
block(ws, 5, 1, 6,
      "FUNCIONES:  TODAY (HOY) · DATEDIF (SIFECHA) · NETWORKDAYS (DIAS.LAB) · "
      "WORKDAY (DIA.LAB) · EOMONTH (FIN.MES).",
      fill=fill_hint, font=font_hint, height=30)

write_header_row(ws, 7, ["Orden", "F. orden", "F. entrega", "Lead (dias)", "Dias habiles", "+10 habiles / fin de mes"])
base = datetime.date(2026, 6, 1)
ej6 = [
    ("OP-01", datetime.date(2026, 6, 1), datetime.date(2026, 6, 12)),
    ("OP-02", datetime.date(2026, 6, 3), datetime.date(2026, 6, 18)),
    ("OP-03", datetime.date(2026, 6, 8), datetime.date(2026, 6, 22)),
    ("OP-04", datetime.date(2026, 6, 15), datetime.date(2026, 7, 2)),
    ("OP-05", datetime.date(2026, 6, 22), datetime.date(2026, 7, 10)),
]
f0 = 8
for i, (op, fo, fe) in enumerate(ej6):
    r = f0 + i
    write_data_row(ws, r, (op, fo, fe))
    ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"
    ws.cell(row=r, column=3).number_format = "yyyy-mm-dd"
    mark_input(ws, r, 4)
    mark_input(ws, r, 5)
    mark_input(ws, r, 6)
block(ws, f0 + len(ej6) + 1, 1, 6,
      "PISTAS:  Lead = C-B (formato numero).  Dias habiles = NETWORKDAYS(B,C).  "
      "Compromiso = WORKDAY(B,10)  o fin de mes = EOMONTH(B,0).",
      fill=fill_step, font=font_normal, height=32)

# Solucion 6
wss = wb.create_sheet("Ej6_Solucion")
setup_sheet(wss, "Solucion  ·  Ejercicio 6",
            "Resta de fechas, DATEDIF, NETWORKDAYS, WORKDAY, EOMONTH",
            [16, 16, 18, 16, 16, 22])
write_header_row(wss, 4, ["Orden", "F. orden", "F. entrega", "Lead (dias)", "Dias habiles", "+10 habiles"])
s0 = 5
for i, (op, fo, fe) in enumerate(ej6):
    r = s0 + i
    write_data_row(wss, r, (op, fo, fe))
    wss.cell(row=r, column=2).number_format = "yyyy-mm-dd"
    wss.cell(row=r, column=3).number_format = "yyyy-mm-dd"
    c1 = wss.cell(row=r, column=4, value=f"=C{r}-B{r}")
    c1.font = font_solution; c1.fill = fill_solution; c1.number_format = "0"
    c2 = wss.cell(row=r, column=5, value=f"=NETWORKDAYS(B{r},C{r})")
    c2.font = font_solution; c2.fill = fill_solution
    c3 = wss.cell(row=r, column=6, value=f"=WORKDAY(B{r},10)")
    c3.font = font_solution; c3.fill = fill_solution; c3.number_format = "yyyy-mm-dd"
block(wss, s0 + len(ej6) + 1, 1, 6,
      "DATEDIF(B5,C5,\"d\") da el mismo lead en dias.  EOMONTH(B5,0) = ultimo dia del mes de la orden. "
      "TODAY() actualiza al abrir el archivo (util para 'dias transcurridos').",
      fill=fill_step, font=font_normal, height=32)


# ============================================================
out = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                   "ejercicios_formulas_aumovio.xlsx")
wb.save(out)
print("Workbook generado:", out)
print("Hojas:", wb.sheetnames)
