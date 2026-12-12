# -*- coding: utf-8 -*-
"""Genera la Guía Paso a Paso autocontenida en Excel:
  Excel_Paso_a_Paso_Superstore.xlsx
Portada · Los 10 pasos · Demostraciones con formato · Figuras · Banco de fórmulas · Errores · Checklist
"""
import json, math
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from PIL import Image as PILImage

BASE = "/home/user/Analisis_Ventas_Excel"
OUT = f"{BASE}/02_Paso_a_Paso/Excel_Paso_a_Paso_Superstore.xlsx"
A = f"{BASE}/02_Paso_a_Paso/imagenes"
R = json.load(open(f"{BASE}/scripts/figures.json", encoding="utf-8"))
G = R["general"]; Q = R["calidad"]

NAVY="FF1F3864"; NAVY2="FF2E4E84"; BLUE="FF2E75B6"; TEAL="FF0E7C86"; GOLD="FFB7791F"
RED="FFC0392B"; GREEN="FF1E8449"; GRAY="FF6B7280"; DGRAY="FF374151"
BG="FFF4F6FA"; LGRAY="FFE7ECF4"; MGRAY="FFB9C6DE"; WHITE="FFFFFFFF"

F_T = Font(name="Calibri", size=24, bold=True, color=WHITE)
F_S = Font(name="Calibri", size=11, color=MGRAY)
F_H1 = Font(name="Calibri", size=16, bold=True, color=NAVY)
F_H2 = Font(name="Calibri", size=12, bold=True, color=NAVY)
F_H3 = Font(name="Calibri", size=10.5, bold=True, color=DGRAY)
F_B = Font(name="Calibri", size=10, color=DGRAY)
F_SM = Font(name="Calibri", size=8.5, color=GRAY)
F_MONO = Font(name="Consolas", size=9.5, color=NAVY)
F_WB = Font(name="Calibri", size=10, bold=True, color=WHITE)
FILL = lambda c: PatternFill("solid", start_color=c)
THIN = Side(style="thin", color="FFD0D7E5")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
JUST = Alignment(horizontal="left", vertical="top", wrap_text=True)
CTR = Alignment(horizontal="center", vertical="center", wrap_text=True)

def put(ws, coord, v=None, font=None, fill=None, align=None, fmt=None, border=None, merge=None, h=None):
    c = ws[coord]
    if v is not None: c.value = v
    if font: c.font = font
    if fill: c.fill = fill
    if align: c.alignment = align
    if fmt: c.number_format = fmt
    if border: c.border = border
    if merge: ws.merge_cells(merge)
    if h: ws.row_dimensions[c.row].height = h
    return c

def band(ws, r1, r2, c1, c2, color):
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            ws.cell(row=r, column=c).fill = FILL(color)

def add_img(ws, path, anchor, width_px, max_h=None):
    im = PILImage.open(path); ratio = im.height/im.width
    dst = path.replace(".png", f"_{width_px}.png")
    im.resize((int(width_px*1.7), int(width_px*1.7*ratio)), PILImage.LANCZOS).save(dst)
    xi = XLImage(dst); xi.width = width_px; xi.height = int(width_px*ratio)
    ws.add_image(xi, anchor)

wb = Workbook()

# ══════════════ HOJA 1 · PORTADA ══════════════
ws = wb.active; ws.title = "Portada"
ws.sheet_view.showGridLines = False
for col, w in {"A":2.3,"B":15,"C":26,"D":13,"E":13,"F":13,"G":13,"H":13,"I":13,"J":2.3}.items():
    ws.column_dimensions[col].width = w
for r in range(1, 70): ws.row_dimensions[r].height = 15
band(ws, 2, 6, 1, 10, NAVY)
ws.row_dimensions[2].height = 14; ws.row_dimensions[3].height = 40; ws.row_dimensions[4].height = 22; ws.row_dimensions[6].height = 10
put(ws, "B3", "Guía Paso a Paso · Análisis de Ventas con Excel", font=F_T)
put(ws, "B4", "De los datos crudos al dashboard profesional · Sample Superstore (9,994 pedidos · 2015–2018)", font=F_S)

put(ws, "B8", "Objetivo de esta guía", font=F_H1)
put(ws, "B9", "Aprender, paso a paso y solo con Excel, cómo un analista de datos profesional convierte un dataset en un dashboard ejecutivo con conclusiones accionables. Cada paso muestra la acción concreta, la fórmula exacta y el resultado real obtenido en este proyecto.", font=F_B, align=JUST)
ws.merge_cells("B9:J10"); ws.row_dimensions[9].height = 16; ws.row_dimensions[10].height = 16

put(ws, "B12", "Qué contiene", font=F_H1)
blocks = [
 ("Los 10 pasos", "Metodología completa: importar → auditar → limpiar → modelar → tablas dinámicas → KPIs → visualizar → dashboard → validar → informe."),
 ("Demostraciones", "Hoja con las fórmulas reales (SUMA, SUMAR.SI.CONJUNTO, CONTAR.SI.CONJUNTO, SI anidado, POTENCIA, BUSCARX) ejecutadas con los datos del proyecto."),
 ("Figuras del proyecto", "8 gráficos profesionales generados a partir del análisis, listos como referencia de estilo."),
 ("Banco de fórmulas", "Las 20 fórmulas que dominarás, con su sintaxis en español y en inglés."),
 ("Errores comunes", "Los 10 errores que arruinan un análisis y cómo evitarlos."),
 ("Checklist final", "16 puntos de control para saber si tu proyecto está a nivel profesional."),
]
r = 13
for t, d in blocks:
    put(ws, f"B{r}", "▪ " + t, font=Font(name="Calibri", size=10, bold=True, color=TEAL))
    put(ws, f"C{r}", d, font=F_B, align=JUST)
    ws.merge_cells(f"C{r}:J{r}")
    ws.row_dimensions[r].height = 32
    r += 1

put(ws, "B20", "Herramientas del proyecto", font=F_H1)
tools = [("Libro de trabajo", "Dashboard_Ventas_Superstore.xlsx", "Dashboard, Resumen, Datos, Paso a Paso, Preguntas y Diccionario."),
         ("Datos limpios", "Sample_Superstore_limpio.csv", "9,994 pedidos listos para analizar (de 10,800 filas crudas)."),
         ("Datos crudos", "Sample_Superstore_raw.csv", "Fuente original con 806 filas basura y 504 duplicados para practicar la limpieza."),
         ("Informe ejecutivo", "Informe_Ejecutivo.docx", "Documento formal con metodología, hallazgos y recomendaciones."),
         ("Dashboard (vista)", "Vista_previa_Dashboard.png", "Imagen del dashboard para presentaciones o portafolio.")]
r = 21
for t, f_, d in tools:
    put(ws, f"B{r}", t, font=F_H3)
    put(ws, f"C{r}", f_, font=Font(name="Consolas", size=8.5, color=TEAL), align=Alignment(horizontal="left", vertical="center", wrap_text=False))
    put(ws, f"D{r}", d, font=F_B, align=JUST)
    ws.merge_cells(f"D{r}:J{r}")
    ws.row_dimensions[r].height = 20
    r += 1

put(ws, "B28", "Cómo usar esta guía", font=F_H1)
pasos_uso = [
 "1. Lee el paso en la hoja «Los 10 Pasos» (objetivo, acción y resultado esperado).",
 "2. Abre «Demostraciones» y reproduce las fórmulas sobre la hoja Datos del libro Dashboard_Ventas_Superstore.xlsx.",
 "3. Usa «Figuras» como referencia de estilo para tus propios gráficos.",
 "4. Antes de entregar, completa el checklist de la última hoja.",
]
for i, t in enumerate(pasos_uso):
    put(ws, f"B{29+i}", t, font=F_B, align=JUST)
    ws.merge_cells(f"B{29+i}:J{29+i}")

band(ws, 37, 39, 2, 9, BG)
put(ws, "B38", "Consejo profesional: un análisis vale por las decisiones que habilita. Termina siempre con «qué hacer, quién lo hace y cuánto vale».", font=Font(name="Calibri", size=11, italic=True, bold=True, color=NAVY), align=Alignment(horizontal="left", vertical="center", wrap_text=True))
ws.merge_cells("B38:I38")
ws.row_dimensions[38].height = 30

# ══════════════ HOJA 2 · LOS 10 PASOS ══════════════
wsp = wb.create_sheet("Los 10 Pasos")
wsp.sheet_view.showGridLines = False
wsp.sheet_view.zoomScale = 90
for col, w in {"A":2.3,"B":6,"C":17,"D":60,"E":30,"F":26}.items():
    wsp.column_dimensions[col].width = w
band(wsp, 1, 3, 1, 6, NAVY)
wsp.row_dimensions[1].height = 10; wsp.row_dimensions[2].height = 30; wsp.row_dimensions[3].height = 8
put(wsp, "B2", "LOS 10 PASOS DEL PROYECTO", font=Font(name="Calibri", size=17, bold=True, color=WHITE))
wsp.merge_cells("B2:C2")
put(wsp, "D2", "Metodología profesional aplicada a Excel · objetivos, acciones y resultados reales", font=Font(name="Calibri", size=10, color=MGRAY))
wsp.merge_cells("D2:F2")

HDR = 5
for c, t in zip("BCDEF", ["#", "Etapa", "Qué se hace (acción concreta en Excel)", "Resultado real en este proyecto", "Fórmula/herramienta clave"]):
    put(wsp, f"{c}{HDR}", t, font=F_WB, fill=FILL(NAVY2), align=CTR, border=BOX)
wsp.row_dimensions[HDR].height = 24

PASOS = [
 ("1", "Comprensión del problema",
  "Definir stakeholders y preguntas de negocio. Explorar el dataset (¿qué columnas hay? ¿qué decisión debe habilitar el análisis?). Redactar 10 preguntas guía.",
  "10 preguntas de negocio respondidas con cifras verificables.",
  "—"),
 ("2", "Importación ordenada",
  "Datos ▸ Obtener datos ▸ Desde texto/CSV. Delimitador coma, UTF-8, revisar tipos en el editor de Power Query y NO modificar el archivo original: trabajar sobre una copia.",
  "10,800 filas importadas con tipos correctos; archivo crudo intacto para auditoría.",
  "Power Query / DATOS.IMPORTAR"),
 ("3", "Auditoría de calidad",
  "Contar filas, nulos, duplicados, valores fuera de rango y coherencia de fechas ANTES de analizar. Documentar el diagnóstico.",
  "806 filas auxiliares al final + 504 duplicados + 11 nulos en Código Postal detectados y registrados.",
  "CONTAR.BLANCO, CONTAR.SI.CONJUNTO"),
 ("4", "Limpieza",
  "Datos ▸ Quitar duplicados. Eliminar las filas de la tabla anexada (sin fecha/ventas). Completar el nulo (Burlington, VT = 05401). Validar fecha de envío ≥ fecha de pedido.",
  "9,994 pedidos limpios y 0 errores de coherencia. 0 nulos restantes.",
  "COUNTBLANK=0, Ctrl+⇧+L (filtros)"),
 ("5", "Columnas calculadas",
  "Crear Año, Mes, Trimestre, Días de envío, Margen y Banda de descuento. Cada columna nace de una fórmula, no de copiar y pegar.",
  "8 columnas nuevas que permiten cruzar tiempo, rentabilidad y descuento.",
  "AÑO / YEAR, TEXTO / TEXT, SI anidado / IF"),
 ("6", "Tabla y modelo (Ctrl+T)",
  "Convertir el rango en tabla (tblDatos). Así las fórmulas usan nombres legibles y se expanden solas al añadir filas. Añadir validaciones de datos donde se introducirá información.",
  "Tabla tblDatos de 9,994 filas con filtros automáticos y formato condicional.",
  "Ctrl+T, referencias estructuradas"),
 ("7", "Tablas dinámicas",
  "Armar 3 tablas dinámicas: Categoría–Región, Año–Mes y Banda de descuento. Explorar, agrupar, ordenar y comparar.",
  "Lecturas clave: Technology lidera en ventas ($836 K); nov–dic concentra 29.5%; los descuentos ≥21% dan margen negativo.",
  "Insertar ▸ Tabla dinámica"),
 ("8", "KPIs y métricas",
  "Definir y calcular las 6 métricas ejecutivas (ventas, utilidad, margen, pedidos únicos, clientes, ticket medio). Usar SUMAR.SI.CONJUNTO para que el dashboard se recalcule solo.",
  "Ventas $2.297.201 · Utilidad $286.397 · Margen 12,5 % · Pedidos 5.009 · Clientes 793 · Ticket $459.",
  "SUMA, SUMAR.SI.CONJUNTO, CONTAR.SI.CONJUNTO"),
 ("9", "Visualización y dashboard",
  "Elegir el gráfico correcto por pregunta: tendencia (líneas), comparación (barras), composición (dona), relación descuento–margen (barras con eje 0). Montar todo en una sola pantalla con KPIs arriba.",
  "Dashboard de 1 pantalla: 6 KPI + 6 gráficos + lecturas ejecutivas.",
  "Gráficos, minigráficos, formato condicional"),
 ("10", "Validación e informe",
  "Comprobar totales (la suma por categoría debe dar el total), revisar visualmente el dashboard a tamaño real, y redactar el informe: situación → hallazgos → recomendaciones → próximos pasos.",
  "Informe ejecutivo con 6 secciones, 4 recomendaciones con impacto estimado y limitaciones declaradas.",
  "Tabla dinámica de control + revisión cruzada"),
]
r = HDR + 1
for n, etapa, accion, resultado, f_ in PASOS:
    fillr = BG if int(n) % 2 == 1 else "FFFFFFFF"
    put(wsp, f"B{r}", n, font=Font(name="Calibri", size=16, bold=True, color=GOLD), fill=FILL(fillr), align=CTR, border=BOX)
    put(wsp, f"C{r}", etapa, font=Font(name="Calibri", size=10.5, bold=True, color=NAVY), fill=FILL(fillr), align=LEFT, border=BOX)
    put(wsp, f"D{r}", accion, font=F_B, fill=FILL(fillr), align=JUST, border=BOX)
    put(wsp, f"E{r}", resultado, font=F_B, fill=FILL(fillr), align=JUST, border=BOX)
    put(wsp, f"F{r}", f_, font=Font(name="Consolas", size=8.5, color=TEAL), fill=FILL(fillr), align=LEFT, border=BOX)
    wsp.row_dimensions[r].height = 62
    r += 1

put(wsp, f"B{r+1}", "Regla de oro del analista: ningún número sale del informe si no puede reconstruirse con una fórmula o una tabla dinámica.", font=Font(name="Calibri", size=10.5, italic=True, bold=True, color=TEAL))
wsp.merge_cells(f"B{r+1}:F{r+1}")

# ══════════════ HOJA 3 · DEMOSTRACIONES ══════════════
wsd = wb.create_sheet("Demostraciones")
wsd.sheet_view.showGridLines = False
for col, w in {"A":2.3,"B":36,"C":58,"D":20,"E":16}.items():
    wsd.column_dimensions[col].width = w
band(wsd, 1, 3, 1, 5, NAVY)
wsd.row_dimensions[1].height = 10; wsd.row_dimensions[2].height = 30; wsd.row_dimensions[3].height = 8
put(wsd, "B2", "TALLER DE FÓRMULAS · 20 demostraciones ejecutadas", font=Font(name="Calibri", size=17, bold=True, color=WHITE))
put(wsd, "D2", "Resultado verificado sobre los datos del proyecto", font=Font(name="Calibri", size=10, color=MGRAY))

DEMOS = [
 ("BLOQUE 1 · FUNDAMENTOS (pasos 2–6)", None, None, None),
 ("Ventas totales", "SUMA / SUM", "=SUMA(Datos!Q:Q)", "$2,297,201", "money"),
 ("Utilidad total", "SUMA / SUM", "=SUMA(Datos!T:T)", "$286,397", "money"),
 ("Número de pedidos (líneas)", "CONTAR(A:A)", "=CONTARA(Datos!A:A)-1", "9,994", "int"),
 ("Pedidos únicos", "Columna Pedido Único + SUMA", "=SUMA(Datos!AB:AB)", "5,009", "int"),
 ("Clientes únicos", "Columna Cliente Único + SUMA", "=SUMA(Datos!AC:AC)", "793", "int"),
 ("Nulos en una columna", "CONTAR.BLANCO / COUNTBLANK", "=CONTAR.BLANCO(Datos!K2:K9995)", "0", "int"),
 ("Duplicados exactos", "Formato condicional › Dar formato a duplicados", "ninguna fórmula", "504 eliminados", "txt"),
 ("BLOQUE 2 · FILTRAR Y CRUZAR (pasos 7–8)", None, None, None),
 ("Ventas de 2018", "SUMAR.SI.CONJUNTO / SUMIFS", "=SUMAR.SI.CONJUNTO(Datos!Q:Q,Datos!V:V,2018)", "$733,215", "money"),
 ("Ventas de Technology", "SUMAR.SI.CONJUNTO", "=SUMAR.SI.CONJUNTO(Datos!Q:Q,Datos!N:N,\"Technology\")", "$836,154", "money"),
 ("Ventas de Furniture en West", "SUMAR.SI.CONJUNTO (2 criterios)", "=SUMAR.SI.CONJUNTO(Datos!Q:Q,Datos!N:N,\"Furniture\",Datos!L:L,\"West\")", "$252,613", "money"),
 ("Pedidos de Corporate", "CONTAR.SI.CONJUNTO / COUNTIFS", "=CONTAR.SI.CONJUNTO(Datos!G:G,\"Corporate\")", "3,020", "int"),
 ("Margen con descuento > 30%", "SUMAR.SI.CONJUNTO ÷ SUMAR.SI.CONJUNTO", "=SUMAR.SI.CONJUNTO(Datos!T:T,Datos!S:S,\">0,3\")/SUMAR.SI.CONJUNTO(Datos!Q:Q,Datos!S:S,\">0,3\")", "−48.2%", "pct"),
 ("Descuento medio ponderado", "SUMAPRODUCTO / SUMPRODUCT", "=SUMAPRODUCTO(Datos!Q:Q,Datos!S:S)/SUMA(Datos!Q:Q)", "14.0%", "pct"),
 ("BLOQUE 3 · ANÁLISIS Y CONTROL (pasos 9–10)", None, None, None),
 ("Margen por línea", "División + SI.ERROR / IFERROR", "=SI.ERROR(Datos!T2/Datos!Q2,0)", "16.0%", "pct"),
 ("Clasificar por descuento", "SI anidado / IF", "=SI(S2=0,\"0%\",SI(S2<=0,1,\"1-10%\",SI(S2<=0,2,\"11-20%\",SI(S2<=0,3,\"21-30%\",\"31%+\"))))", "banda", "txt"),
 ("Punto de equilibrio de descuento", "SI + comparación de márgenes", "margen(≥umbral) < 0 → umbral crítico", "≈ 21%", "txt"),
 ("Crecimiento anual (CAGR)", "POTENCIA / POWER", "=(733215/484247)^(1/3)-1", "14.8%", "pct"),
 ("Participación acumulada (Pareto)", "SUMA acumulada / SUMA total", "=SUMA($C$80:C84)/SUMA($C$80:$C$96)", "77.3%", "pct"),
 ("Buscar dato de un producto", "XLOOKUP / BUSCARX", "=BUSCARX(\"Tables\",Datos!O:O,Datos!T:T)", "−$17,725", "money"),
 ("Verificación de control", "SUMA de categorías = suma total", "=SUMAR.SI.CONJUNTO(...)+...+...=SUMA(Datos!Q:Q)", "VERDADERO", "txt"),
]
r = 5
for row in DEMOS:
    if row[1] is None:
        band(wsd, r, r, 2, 5, NAVY2)
        put(wsd, f"B{r}", row[0], font=Font(name="Calibri", size=10.5, bold=True, color=WHITE))
        wsd.merge_cells(f"B{r}:E{r}")
        wsd.row_dimensions[r].height = 20
        r += 1; continue
    nombre, tecnica, formula, valor, fmt = row
    filr = BG if r % 2 == 0 else "FFFFFFFF"
    put(wsd, f"B{r}", nombre, font=F_B, fill=FILL(filr), align=LEFT, border=BOX)
    cform = put(wsd, f"C{r}", formula if formula != "ninguna fórmula" else tecnica, font=Font(name="Consolas", size=8.5, color=NAVY) if formula != "ninguna fórmula" else F_B, fill=FILL(filr), align=LEFT, border=BOX)
    cform.data_type = "s"
    put(wsd, f"D{r}", tecnica, font=F_SM, fill=FILL(filr), align=LEFT, border=BOX)
    nf = {"money":"\"$\"#,##0","pct":"0.0%","int":"#,##0"}.get(fmt)
    put(wsd, f"E{r}", valor, font=Font(name="Calibri", size=10, bold=True, color=NAVY), fill=FILL(filr), align=CTR, border=BOX, fmt=None)
    wsd.row_dimensions[r].height = 32
    r += 1

put(wsd, f"B{r+1}", "Nota: las fórmulas están en español (Excel ES). En Excel en inglés cambia SUMA→SUM, SUMAR.SI.CONJUNTO→SUMIFS, CONTAR.SI.CONJUNTO→COUNTIFS, SI.ERROR→IFERROR, POTENCIA→POWER, BUSCARX→XLOOKUP. En la hoja Resumen del libro principal están las versiones en inglés con resultado ya guardado.", font=F_SM)
wsd.merge_cells(f"B{r+1}:E{r+1}")
wsd.row_dimensions[r+1].height = 26
wsd[f"B{r+1}"].alignment = JUST

# ══════════════ HOJA 4 · FIGURAS ══════════════
wsf = wb.create_sheet("Figuras")
wsf.sheet_view.showGridLines = False
band(wsf, 1, 2, 1, 12, NAVY)
wsf.row_dimensions[1].height = 8; wsf.row_dimensions[2].height = 30
put(wsf, "B2", "FIGURAS DEL PROYECTO · referencia de estilo", font=Font(name="Calibri", size=17, bold=True, color=WHITE))
capt = {
 "chart_anual": "Fig. 1 · Ventas y margen por año. El margen mejora hasta 2017 (13.4%) y cae a 12.7% en 2018 pese al crecimiento.",
 "chart_mensual": "Fig. 2 · Estacionalidad. Nov–Dic concentra 29.5% de las ventas; el pico absoluto es nov-2018.",
 "chart_categoria": "Fig. 3 · Categorías. Technology lidera en ventas y margen; Furniture apenas 2.5% de margen.",
 "chart_region": "Fig. 4 · Regiones. West (14.9%) y East (13.5%) impulsan; Central es la más débil (7.9%).",
 "chart_descuento": "Fig. 5 · Descuento vs margen. Desde 21% el margen es negativo; con ≥51% cae a −119.2%.",
 "chart_top_productos": "Fig. 6 · Top productos. Un solo producto (Canon imageCLASS 2200) aporta $61.6 K.",
 "chart_segmento": "Fig. 7 · Segmentos. Consumer es 50.6% del negocio; Home Office es el de mayor margen (14.0%).",
 "chart_pareto": "Fig. 8 · Pareto. El 20% de los productos genera 77.3% de las ventas.",
}
r = 4
for i, name in enumerate(capt, start=1):
    put(wsf, f"B{r}", capt[name], font=Font(name="Calibri", size=9.5, bold=True, color=NAVY))
    wsf.merge_cells(f"B{r}:L{r}")
    add_img(wsf, f"{A}/{name}.png", f"B{r+1}", 780)
    r += 30

# ══════════════ HOJA 5 · BANCO DE FÓRMULAS ══════════════
wsb = wb.create_sheet("Banco de Fórmulas")
wsb.sheet_view.showGridLines = False
for col, w in {"A":2.3,"B":6,"C":34,"D":36,"E":36,"F":56}.items():
    wsb.column_dimensions[col].width = w
band(wsb, 1, 2, 1, 6, NAVY)
wsb.row_dimensions[1].height = 8; wsb.row_dimensions[2].height = 30
put(wsb, "B2", "BANCO DE FÓRMULAS · las 20 imprescindibles en análisis de datos", font=Font(name="Calibri", size=17, bold=True, color=WHITE))
for c, t in zip("BCDEF", ["#", "Nombre (ES)", "Sintaxis en español", "Equivalente en inglés", "Para qué sirve en este análisis"]):
    put(wsb, f"{c}4", t, font=F_WB, fill=FILL(NAVY2), align=CTR, border=BOX)
F = [
 ("SUMA / SUM", "=SUMA(rango)", "=SUM(range)", "Ventas y utilidad totales."),
 ("SUMAR.SI.CONJUNTO", "=SUMAR.SI.CONJUNTO(rango;criterio) ó (rango_suma;rango;criterio)", "=SUMIFS(...)", "KPIs por año, categoría, región, banda de descuento."),
 ("CONTAR.SI.CONJUNTO", "=CONTAR.SI.CONJUNTO(rango;criterio)", "=COUNTIFS(...)", "Contar pedidos/líneas por segmento o región."),
 ("CONTARA", "=CONTARA(rango)", "=COUNTA(...)", "Contar celdas no vacías (verificar filas)."),
 ("CONTAR.BLANCO", "=CONTAR.BLANCO(rango)", "=COUNTBLANK(...)", "Auditoría de nulos (paso 3)."),
 ("PROMEDIO", "=PROMEDIO(rango)", "=AVERAGE(...)", "Ticket medio, días de envío medios."),
 ("SUMAPRODUCTO", "=SUMAPRODUCTO(rango1;rango2)", "=SUMPRODUCT(...)", "Descuento medio ponderado por ventas."),
 ("SI / SI anidado", "=SI(condición;valor_si;valor_no)", "=IF(...)", "Bandas de descuento, alertas de margen negativo."),
 ("SI.ERROR", "=SI.ERROR(fórmula;valor)", "=IFERROR(...)", "Evitar #¡DIV/0! al calcular margen."),
 ("MAX / MIN", "=MAX(rango) / =MIN(rango)", "=MAX / =MIN", "Pico de ventas, margen mínimo."),
 ("AÑO / MES", "=AÑO(fecha) / =MES(fecha)", "=YEAR / =MONTH", "Columnas de tiempo para dinámicas."),
 ("TEXTO", "=TEXTO(valor;\"formato\")", "=TEXT(...)", "Mes abreviado, «ene», «feb»."),
 ("REDONDEAR.MAS", "=REDONDEAR.MAS(n;0)", "=ROUNDUP(...)", "Trimestre = T1..T4."),
 ("POTENCIA", "=POTENCIA(base;exp) ó base^exp", "=POWER(...)", "CAGR (crecimiento anual compuesto)."),
 ("BUSCARX", "=BUSCARX(valor;rango_búsqueda;rango_resultado)", "=XLOOKUP(...)", "Traer el margen de una subcategoría concreta."),
 ("INDICE + COINCIDIR", "=INDICE(rango;COINCIDIR(...))", "=INDEX(...;MATCH(...))", "Alternativa a BUSCARX en versiones antiguas."),
 ("JERARQUIA / K.ESIMO.MAYOR", "=JERARQUIA.MEDIA(v;rango)", "=RANK.EQ(...)", "Ranking de productos por ventas."),
 ("TABLA (Ctrl+T)", "referencia: tblDatos[Ventas]", "structured refs", "Fórmulas legibles y autoexpandibles."),
 ("QUITAR DUPLICADOS", "Datos › Quitar duplicados", "Remove Duplicates", "Paso 4: dejar solo pedidos válidos."),
 ("TABLA DINÁMICA", "Insertar › Tabla dinámica", "PivotTable", "Paso 7: resumir por cualquier dimensión."),
]
r = 5
for i, (n, es, en, uso) in enumerate(F, start=1):
    filr = BG if i % 2 == 0 else "FFFFFFFF"
    put(wsb, f"B{r}", i, font=F_SM, fill=FILL(filr), align=CTR, border=BOX)
    put(wsb, f"C{r}", n, font=Font(name="Calibri", size=9.5, bold=True, color=NAVY), fill=FILL(filr), align=LEFT, border=BOX)
    put(wsb, f"D{r}", es, font=F_MONO, fill=FILL(filr), align=LEFT, border=BOX)
    put(wsb, f"E{r}", en, font=F_MONO, fill=FILL(filr), align=LEFT, border=BOX)
    put(wsb, f"F{r}", uso, font=F_B, fill=FILL(filr), align=JUST, border=BOX)
    wsb.row_dimensions[r].height = 24
    r += 1

# ══════════════ HOJA 6 · ERRORES COMUNES ══════════════
wse = wb.create_sheet("Errores Comunes")
wse.sheet_view.showGridLines = False
for col, w in {"A":2.3,"B":6,"C":40,"D":62,"E":40}.items():
    wse.column_dimensions[col].width = w
band(wse, 1, 2, 1, 5, NAVY)
wse.row_dimensions[1].height = 8; wse.row_dimensions[2].height = 30
put(wse, "B2", "10 ERRORES QUE ARRUINAN UN ANÁLISIS (y cómo evitarlos)", font=Font(name="Calibri", size=17, bold=True, color=WHITE))
for c, t in zip("BCDE", ["#", "Error", "Por qué es grave", "Cómo se evita"]):
    put(wse, f"{c}4", t, font=F_WB, fill=FILL(NAVY2), align=CTR, border=BOX)
ERR = [
 ("Analizar sin auditar la calidad", "Un solo duplicado infla las ventas y todas las conclusiones.", "Paso 3 siempre primero: nulos, duplicados, rangos, coherencia."),
 ("Trabajar sobre el archivo original", "Si algo se rompe, no puedes volver atrás ni auditar.", "Guardar raw.csv intacto y trabajar sobre una copia limpia."),
 ("Rangos fijos en fórmulas", "$Q$2:$Q$5000 se rompe al agregar filas o cambiar el rango.", "Tabla Ctrl+T y SUMAR.SI.CONJUNTO con referencias estructuradas."),
 ("Gráficos 3D y colores aleatorios", "El ruido visual tapa el mensaje; los gráficos 3D distorsionan.", "2D, máximo 4–5 colores consistentes, una idea por gráfico."),
 ("Contar facturas en vez de pedidos", "Una orden con 8 líneas se cuenta como 8 ventas.", "Contar IDs únicos (columna marcador o CONTAR.SI.CONJUNTO/UNIQUE)."),
 ("Ignorar los valores negativos", "1,871 líneas venden con pérdida: eliminarlas esconde el hallazgo.", "Analizar el margen y reportar las pérdidas como insight."),
 ("Confundir correlación con causalidad", "El descuento coincide con menores márgenes; no siempre es la única causa.", "Declarar supuestos y validar con segmentos de control."),
 ("Dashboards saturados", "50 gráficos en 4 hojas: nadie los lee.", "1 pantalla, 6 KPI y 6 gráficos; lo demás va en anexos."),
 ("Porcentajes sin contexto", "«+20% de crecimiento» sin base temporal ni absolutos.", "Mostrar cifra absoluta + % + periodo de comparación."),
 ("Entregar datos sin recomendaciones", "El stakeholder no sabe qué hacer.", "Cerrar con acciones priorizadas y dueño."),
]
r = 5
for i, (e, g, s) in enumerate(ERR, start=1):
    filr = BG if i % 2 == 0 else "FFFFFFFF"
    put(wse, f"B{r}", i, font=F_SM, fill=FILL(filr), align=CTR, border=BOX)
    put(wse, f"C{r}", e, font=Font(name="Calibri", size=9.5, bold=True, color=DGRAY), fill=FILL(filr), align=LEFT, border=BOX)
    put(wse, f"D{r}", g, font=F_B, fill=FILL(filr), align=JUST, border=BOX)
    put(wse, f"E{r}", s, font=F_B, fill=FILL(filr), align=JUST, border=BOX)
    wse.row_dimensions[r].height = 30
    r += 1

# ══════════════ HOJA 7 · CHECKLIST ══════════════
wsc = wb.create_sheet("Checklist")
wsc.sheet_view.showGridLines = False
for col, w in {"A":2.3,"B":6,"C":80,"D":16}.items():
    wsc.column_dimensions[col].width = w
band(wsc, 1, 2, 1, 4, NAVY)
wsc.row_dimensions[1].height = 8; wsc.row_dimensions[2].height = 30
put(wsc, "B2", "CHECKLIST PROFESIONAL · ¿tu proyecto está listo?", font=Font(name="Calibri", size=17, bold=True, color=WHITE))
for c, t in zip("BCD", ["✓", "Criterio de calidad profesional", "Estado"]):
    put(wsc, f"{c}4", t, font=F_WB, fill=FILL(NAVY2), align=CTR, border=BOX)
CHK = [
 ("El archivo original (raw) está intacto y la versión limpia es reproducible."),
 ("La auditoría de calidad está documentada (nulos, duplicados, anomalías)."),
 ("Cada regla de limpieza tiene una justificación escrita."),
 ("Las fechas y tipos numéricos son correctos en todas las columnas."),
 ("Existe una tabla (Ctrl+T) con referencias estructuradas."),
 ("Las cifras del dashboard se recalculan solas con fórmulas/tablas dinámicas."),
 ("Los totales se validaron por dos vías (categorías = total general)."),
 ("Los KPIs responden preguntas de negocio concretas."),
 ("Cada gráfico responde UNA pregunta y el tipo de gráfico es el adecuado."),
 ("El dashboard se entiende en menos de 5 segundos."),
 ("La paleta de colores es consistente (máx. 4–5 colores)."),
 ("Hay hallazgos «incómodos» reportados con evidencia (p. ej. pérdidas)."),
 ("Las recomendaciones tienen impacto estimado y un responsable."),
 ("Las limitaciones y supuestos están declarados."),
 ("El informe tiene portada, metodología, hallazgos y próximos pasos."),
 ("Los archivos están organizados y versionados (01_Datos, 02, 03, 04)."),
]
r = 5
for i, t in enumerate(CHK, start=1):
    put(wsc, f"B{r}", "☐", font=Font(name="Calibri", size=12, color=GRAY), align=CTR, border=BOX)
    put(wsc, f"C{r}", t, font=F_B, align=LEFT, border=BOX)
    put(wsc, f"D{r}", "", font=F_B, align=CTR, border=BOX, fill=FILL(BG))
    wsc.row_dimensions[r].height = 22
    r += 1
put(wsc, f"B{r+1}", "Cuando marques las 16 casillas, tienes un proyecto digno de portafolio.", font=Font(name="Calibri", size=11, italic=True, bold=True, color=TEAL))
wsc.merge_cells(f"B{r+1}:D{r+1}")

def page_setup(ws, landscape=True, fit_w=1, fit_h=0, area=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = fit_w
    ws.page_setup.fitToHeight = fit_h
    if area: ws.print_area = area
    ws.print_options.horizontalCentered = True
page_setup(wb["Portada"], True, 1, 1, "B1:J37")
page_setup(wb["Los 10 Pasos"], True, 1, 0)
page_setup(wb["Demostraciones"], True, 1, 0)
page_setup(wb["Figuras"], True, 1, 0)
page_setup(wb["Banco de Fórmulas"], True, 1, 0)
page_setup(wb["Errores Comunes"], True, 1, 0)
page_setup(wb["Checklist"], True, 1, 1)
for nm, col in [("Portada","B7791F"),("Los 10 Pasos","1F3864"),("Demostraciones","2E75B6"),
                ("Figuras","0E7C86"),("Banco de Fórmulas","5B4B8A"),("Errores Comunes","C0392B"),("Checklist","1E8449")]:
    wb[nm].sheet_properties.tabColor = col

wb.save(OUT)
print("guardado:", OUT)
