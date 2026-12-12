# -*- coding: utf-8 -*-
"""Construye el libro Excel profesional:
Portada · Dashboard · Resumen · Paso a Paso · Datos · Preguntas · Diccionario
Con fórmulas vivas (se cachean resultados para que se vean en cualquier visor)."""
import json, re, zipfile, shutil, os
from datetime import date, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.drawing.image import Image as XLImage
from openpyxl.chart import BarChart, LineChart, DoughnutChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import Marker
from PIL import Image as PILImage

BASE = "/home/user/Analisis_Ventas_Excel"
OUT = f"{BASE}/03_Dashboard/Dashboard_Ventas_Superstore.xlsx"
ASSETS = f"{BASE}/scripts/assets"
R = json.load(open(f"{BASE}/scripts/figures.json", encoding="utf-8"))
G = R["general"]; Q = R["calidad"]

# ───────────────────────── paleta y estilos ─────────────────────────
NAVY="FF1F3864"; NAVY2="FF2E4E84"; BLUE="FF2E75B6"; LBLUE="FFD6E4F5"
TEAL="FF0E7C86"; GOLD="FFB7791F"; RED="FFC0392B"; GREEN="FF1E8449"
GRAY="FF6B7280"; DGRAY="FF374151"; BG="FFF4F6FA"; WHITE="FFFFFFFF"
LGRAY="FFE7ECF4"; MGRAY="FFB9C6DE"; DARK="FF16233F"

F_TITLE   = Font(name="Calibri", size=26, bold=True, color=WHITE)
F_SUB     = Font(name="Calibri", size=12, color=MGRAY)
F_H1      = Font(name="Calibri", size=18, bold=True, color=NAVY)
F_H2      = Font(name="Calibri", size=13, bold=True, color=NAVY)
F_H3      = Font(name="Calibri", size=11, bold=True, color=DGRAY)
F_BODY    = Font(name="Calibri", size=10, color=DGRAY)
F_SMALL   = Font(name="Calibri", size=9, color=GRAY)
F_WHITE   = Font(name="Calibri", size=10, color=WHITE)
F_WHITE_B = Font(name="Calibri", size=10, bold=True, color=WHITE)
F_MONO    = Font(name="Consolas", size=9.5, color=DARK)
F_KPI_LBL = Font(name="Calibri", size=9, bold=True, color=WHITE)
F_KPI_VAL = Font(name="Calibri", size=20, bold=True, color=WHITE)
F_KPI_SUB = Font(name="Calibri", size=8.5, color=WHITE)

FILL = lambda c: PatternFill("solid", start_color=c)
NOB = Border()
THIN = Side(style="thin", color="FFD0D7E5")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
CTR  = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

NUMDOLLAR = '"$"#,##0' 
NUMDOLLAR_K = '"$"#,##0,"K"'
NUMDOLLAR2 = '"$"#,##0.00'
NUMINT = '#,##0'
PCT1 = '0.0%'
PCT0 = '0%'

cached = {}     # (hoja, coord) -> valor esperado (para inyectar caché)
def F(ws, coord, formula, value=None, font=None, fill=None, align=None, fmt=None, border=None):
    c = ws[coord]; c.value = formula
    if font: c.font = font
    if fill: c.fill = fill
    if align: c.alignment = align
    if fmt: c.number_format = fmt
    if border: c.border = border
    if value is not None:
        cached[(ws.title, coord)] = value
    return c

def put(ws, coord, value=None, font=None, fill=None, align=None, fmt=None, border=None, merge=None):
    c = ws[coord]
    if value is not None: c.value = value
    if font: c.font = font
    if fill: c.fill = fill
    if align: c.alignment = align
    if fmt: c.number_format = fmt
    if border: c.border = border
    if merge: ws.merge_cells(merge)
    return c

def band(ws, row, c1, c2, fill=None, h=26):
    for col in range(c1, c2+1):
        c = ws.cell(row=row, column=col)
        if fill: c.fill = fill

def width(ws, spec):
    for col, w in spec.items(): ws.column_dimensions[col].width = w

wb = Workbook()

# ═══════════════════════════ 1. PORTADA ═══════════════════════════
ws = wb.active; ws.title = "Portada"
ws.sheet_view.showGridLines = False
width(ws, {"A":2.5,"B":14,"C":14,"D":14,"E":14,"F":14,"G":14,"H":14,"I":14,"J":2.5})
for r in range(1, 58): ws.row_dimensions[r].height = 16

# banda superior
for r in (2,3,4): band(ws, r, 1, 10, FILL(NAVY))
ws.row_dimensions[2].height = 30; ws.row_dimensions[3].height = 44; ws.row_dimensions[4].height = 26
put(ws, "B2", "ANÁLISIS DE DATOS  ·  PROYECTO PROFESIONAL", font=Font(name="Calibri", size=10, bold=True, color=MGRAY))
put(ws, "B3", "Dashboard Comercial: Ventas y Rentabilidad", font=F_TITLE)
put(ws, "B4", "Dataset público Sample Superstore  ·  9,994 pedidos  ·  793 clientes  ·  2015 – 2018  ·  100% Microsoft Excel", font=F_SUB)

# tarjeta de contexto
for r in range(6, 17): band(ws, r, 2, 9, FILL(BG))
put(ws, "B6", "  ¿QUÉ ENCONTRARÁS EN ESTE LIBRO?", font=Font(name="Calibri", size=12, bold=True, color=NAVY))
esc = [
 ("Dashboard", "Panel ejecutivo de una sola pantalla: 6 KPI, 6 gráficos y lectura de negocio. Es la hoja que se presenta."),
 ("Resumen", "Motor del dashboard: tablas calculadas con SUMAR.SI.CONJUNTO sobre la hoja Datos (fórmulas vivas y auditables)."),
 ("Paso a Paso", "Guía de 12 pasos que replica todo el análisis solo con Excel, con demostraciones de fórmula y resultados reales."),
 ("Datos", "9,994 pedidos limpios y validados (de 10,800 filas originales), listos para tabla dinámica, Power Query o tablas."),
 ("Preguntas", "10 preguntas de negocio con respuesta ejecutiva y su cifra de respaldo."),
 ("Diccionario", "Definición de cada campo, reglas de limpieza, supuestos y limitaciones del análisis."),
]
r = 7
for name, desc in esc:
    put(ws, f"B{r}", f"  {name.upper()}", font=Font(name="Calibri", size=10, bold=True, color=TEAL))
    put(ws, f"C{r}", desc, font=F_BODY)
    ws.merge_cells(f"C{r}:I{r}")
    ws.row_dimensions[r].height = 24
    r += 1

# franja de KPI en portada
kr = 18
kpi_band = [("VENTAS", "$2.30 M"), ("UTILIDAD", "$286.4 K"), ("MARGEN", "12.5%"),
            ("CRECIMIENTO", "+14.8%"), ("PEDIDOS", "5,009")]
cols = ["B","C","D","E","F"]
for col, (lbl, val) in zip(cols, kpi_band):
    put(ws, f"{col}{kr}", lbl, font=F_KPI_LBL, fill=FILL(NAVY), align=CTR)
    put(ws, f"{col}{kr+1}", val, font=Font(name="Calibri", size=16, bold=True, color=NAVY), fill=FILL(LGRAY), align=CTR)
for rr in (kr, kr+1): ws.row_dimensions[rr].height = 22

# miniatura dashboard
img = XLImage(f"{ASSETS}/dashboard_preview.png")
img.width = 900; img.height = int(900*img.height/img.width)
ws.add_image(img, "B21")

put(ws, "B52", "Proyecto de análisis de datos · Área de Análisis", font=F_H2)
put(ws, "B53", "Elaborado en Microsoft Excel (tablas, fórmulas, tablas dinámicas, formato condicional y visualización). Elaboración propia a partir de datos públicos de Kaggle (Sample Superstore).", font=F_SMALL)
ws.merge_cells("B53:I53")
put(ws, "B54", "Última actualización: diciembre de 2026  ·  Moneda: USD  ·  Fuente: Sample Superstore (9,994 pedidos, 2015–2018)", font=F_SMALL)

# ═══════════════════════════ 2. DATOS ═══════════════════════════
import pandas as pd
df = pd.read_csv(f"{BASE}/01_Datos/Sample_Superstore_limpio.csv", encoding="utf-8-sig", low_memory=False)
ws2 = wb.create_sheet("Datos")
cols_d = ["ID Pedido","Fecha Pedido","Fecha Envio","Modo Envio","ID Cliente","Cliente","Segmento","Pais","Ciudad",
          "Estado","Codigo Postal","Region","ID Producto","Categoria","Subcategoria","Producto","Ventas","Cantidad",
          "Descuento","Utilidad","Dias Envio","Anio","Mes N","Mes","Trimestre","Margen","Banda Descuento",
          "Pedido Unico","Cliente Unico"]
hdr_fill = FILL(NAVY)
for j, col in enumerate(cols_d, start=1):
    c = ws2.cell(row=1, column=j, value=col)
    c.font = F_WHITE_B; c.fill = hdr_fill; c.alignment = CTR; c.border = NOB
ws2.row_dimensions[1].height = 22
fmts = {"Ventas": NUMDOLLAR2, "Utilidad": NUMDOLLAR2, "Descuento": PCT0, "Margen": PCT1,
        "Fecha Pedido": "dd/mm/yyyy", "Fecha Envio": "dd/mm/yyyy"}
df["Fecha Pedido"] = pd.to_datetime(df["Fecha Pedido"]).dt.date
df["Fecha Envio"] = pd.to_datetime(df["Fecha Envio"]).dt.date
for i, row in enumerate(df[cols_d].itertuples(index=False), start=2):
    for j, v in enumerate(row, start=1):
        c = ws2.cell(row=i, column=j, value=v)
        col = cols_d[j-1]
        if col in fmts: c.number_format = fmts[col]
        c.font = Font(name="Calibri", size=9, color=DGRAY)
nrows = len(df) + 1
tab = Table(displayName="tblDatos", ref=f"A1:AC{nrows}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False)
ws2.add_table(tab)
ws2.freeze_panes = "B2"
# condicional: utilidad negativa y datos-barra de ventas
ws2.conditional_formatting.add(f"T2:T{nrows}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL("FFFDE8E6"), font=Font(color=RED)))
ws2.conditional_formatting.add(f"Q2:Q{nrows}", DataBarRule(start_type="min", end_type="max", color="FF2E75B6", showValue=True))
ws2.conditional_formatting.add(f"Z2:Z{nrows}", CellIsRule(operator="lessThan", formula=["0"], font=Font(color=RED, bold=True)))
width(ws2, {"A":15,"B":12,"C":12,"D":13,"E":11,"F":18,"G":12,"H":13,"I":14,"J":15,"K":11,"L":10,
            "M":16,"N":14,"O":15,"P":42,"Q":11,"R":9,"S":10,"T":11,"U":9,"V":7,"W":7,"X":6,"Y":9,"Z":9,"AA":13,"AB":9,"AC":9})

# ═══════════════════════════ 3. RESUMEN (motor) ═══════════════════════════
ws3 = wb.create_sheet("Resumen")
ws3.sheet_view.showGridLines = False
width(ws3, {"A":3,"B":16,"C":13,"D":13,"E":11,"F":10,"G":13,"H":12,"I":12,"J":12,"K":12,"L":3})
put(ws3, "B1", "Resumen · motor de cálculo del dashboard", font=F_H1)
put(ws3, "B2", "Todas las cifras son fórmulas vivas (SUMA, SUMAR.SI.CONJUNTO, CONTAR.SI.CONJUNTO, PROMEDIO) sobre la hoja Datos.",
    font=F_SMALL)
DV = "Datos!$Q$2:$Q$9995"; DU = "Datos!$T$2:$T$9995"; DP = "Datos!$AB$2:$AB$9995"
DA = "Datos!$V$2:$V$9995"; DM = "Datos!$W$2:$W$9995"; DC = "Datos!$N$2:$N$9995"
DR = "Datos!$L$2:$L$9995"; DS = "Datos!$G$2:$G$9995"; DE = "Datos!$D$2:$D$9995"
DB = "Datos!$AA$2:$AA$9995"; DD = "Datos!$S$2:$S$9995"; DCI = "Datos!$I$2:$I$9995"
DCL = "Datos!$F$2:$F$9995"; DPR = "Datos!$P$2:$P$9995"; DUN = "Datos!$R$2:$R$9995"

def section(ws, row, title, span="B:K"):
    put(ws, f"B{row}", title, font=F_H2, fill=FILL(LGRAY))
    ws.merge_cells(f"B{row}:K{row}")
    ws.row_dimensions[row].height = 22

def table_header(ws, row, labels, start_col=2):
    for j, lab in enumerate(labels):
        c = ws.cell(row=row, column=start_col+j, value=lab)
        c.font = F_WHITE_B; c.fill = FILL(NAVY2); c.alignment = CTR; c.border = BOX

# — Anual
put(ws3, "C3", "Ventas 2015–2018", font=F_H3, fill=FILL(LGRAY))
section(ws3, 4, "1 · Ventas, utilidad, pedidos y margen por año")
table_header(ws3, 5, ["Año","Ventas ($)","Utilidad ($)","Pedidos","Margen"])
anual = R["anual"]
r = 6
for y in sorted(anual, key=int):
    a = anual[y]
    put(ws3, f"B{r}", int(y), font=F_BODY, align=Alignment(horizontal="center"))
    F(ws3, f"C{r}", f"=SUMIFS({DV},{DA},B{r})", a["ventas"], fmt=NUMDOLLAR)
    F(ws3, f"D{r}", f"=SUMIFS({DU},{DA},B{r})", a["utilidad"], fmt=NUMDOLLAR)
    F(ws3, f"E{r}", f"=SUMIFS({DP},{DA},B{r})", a["pedidos"], fmt=NUMINT)
    F(ws3, f"F{r}", f"=D{r}/C{r}", a["margen"], fmt=PCT1)
    r += 1
put(ws3, f"B{r}", "TOTAL", font=F_H3)
F(ws3, f"C{r}", "=SUM(C6:C9)", G["ventas"], font=F_H3, fmt=NUMDOLLAR)
F(ws3, f"D{r}", "=SUM(D6:D9)", G["utilidad"], font=F_H3, fmt=NUMDOLLAR)
F(ws3, f"E{r}", "=SUM(E6:E9)", G["pedidos"], font=F_H3, fmt=NUMINT)
F(ws3, f"F{r}", "=D10/C10", G["margen_global"], font=F_H3, fmt=PCT1)

# — Mensual matriz (alimenta gráfico nativo)
section(ws3, 12, "2 · Ventas mensuales por año (matriz para gráfico)")
table_header(ws3, 13, ["Mes"] + [str(y) for y in sorted(anual, key=int)])
MESES = ["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"]
mens = {(m["Anio"], m["MesN"]): m for m in R["mensual"]}
r = 14
for i, mes in enumerate(MESES, start=1):
    put(ws3, f"B{r}", mes, font=F_BODY, align=Alignment(horizontal="center"))
    for j, y in enumerate(sorted(anual, key=int), start=3):
        v = mens.get((int(y), i), {}).get("ventas", 0)
        F(ws3, f"{get_column_letter(j)}{r}", f"=SUMIFS({DV},{DM},{i},{DA},{y})", v, fmt=NUMDOLLAR)
    r += 1

# — Categoría
section(ws3, 28, "3 · Categorías")
table_header(ws3, 29, ["Categoría","Ventas ($)","Utilidad ($)","Margen","% del total"])
r = 30
for c_ in R["categoria"]:
    put(ws3, f"B{r}", c_["Category"], font=F_BODY)
    F(ws3, f"C{r}", f'=SUMIFS({DV},{DC},B{r})', c_["ventas"], fmt=NUMDOLLAR)
    F(ws3, f"D{r}", f'=SUMIFS({DU},{DC},B{r})', c_["utilidad"], fmt=NUMDOLLAR)
    F(ws3, f"E{r}", f"=D{r}/C{r}", c_["margen"], fmt=PCT1)
    F(ws3, f"F{r}", f"=C{r}/$C$10", c_["share"], fmt=PCT1)
    r += 1

# — Región
section(ws3, 34, "4 · Regiones")
table_header(ws3, 35, ["Región","Ventas ($)","Utilidad ($)","Margen","% del total"])
r = 36
for c_ in R["region"]:
    put(ws3, f"B{r}", c_["Region"], font=F_BODY)
    F(ws3, f"C{r}", f'=SUMIFS({DV},{DR},B{r})', c_["ventas"], fmt=NUMDOLLAR)
    F(ws3, f"D{r}", f'=SUMIFS({DU},{DR},B{r})', c_["utilidad"], fmt=NUMDOLLAR)
    F(ws3, f"E{r}", f"=D{r}/C{r}", c_["margen"], fmt=PCT1)
    F(ws3, f"F{r}", f"=C{r}/$C$10", c_["share"], fmt=PCT1)
    r += 1

# — Segmento
section(ws3, 41, "5 · Segmentos")
table_header(ws3, 42, ["Segmento","Ventas ($)","Utilidad ($)","Margen","% del total"])
r = 43
for c_ in R["segmento"]:
    put(ws3, f"B{r}", c_["Segment"], font=F_BODY)
    F(ws3, f"C{r}", f'=SUMIFS({DV},{DS},B{r})', c_["ventas"], fmt=NUMDOLLAR)
    F(ws3, f"D{r}", f'=SUMIFS({DU},{DS},B{r})', c_["utilidad"], fmt=NUMDOLLAR)
    F(ws3, f"E{r}", f"=D{r}/C{r}", c_["margen"], fmt=PCT1)
    F(ws3, f"F{r}", f"=C{r}/$C$10", c_["share"], fmt=PCT1)
    r += 1

# — Modo envío
section(ws3, 47, "6 · Modo de envío")
table_header(ws3, 48, ["Modo","Pedidos","Días envío (prom.)","% ventas"])
r = 49
for c_ in R["envio"]:
    put(ws3, f"B{r}", c_["Ship Mode"], font=F_BODY)
    F(ws3, f"C{r}", f'=SUMIFS({DP},{DE},B{r})', c_["pedidos"], fmt=NUMINT)
    F(ws3, f"D{r}", '=AVERAGEIFS(Datos!$U$2:$U$9995,' + DE + f',B{r})', c_["dias"], fmt="0.0")
    F(ws3, f"E{r}", f'=SUMIFS({DV},{DE},B{r})/$C$10', c_["share"], fmt=PCT1)
    r += 1

# — Descuentos
section(ws3, 54, "7 · Bandas de descuento → margen")
table_header(ws3, 55, ["Banda","Líneas","Ventas ($)","Utilidad ($)","Margen"])
r = 56
for c_ in R["descuentos"]:
    put(ws3, f"B{r}", c_["banda"], font=F_BODY, align=Alignment(horizontal="center"))
    F(ws3, f"C{r}", f'=COUNTIFS({DB},B{r})', c_["lineas"], fmt=NUMINT)
    F(ws3, f"D{r}", f'=SUMIFS({DV},{DB},B{r})', c_["ventas"], fmt=NUMDOLLAR)
    F(ws3, f"E{r}", f'=SUMIFS({DU},{DB},B{r})', c_["utilidad"], fmt=NUMDOLLAR)
    F(ws3, f"F{r}", f"=E{r}/D{r}", c_["margen"], fmt=PCT1)
    r += 1

# — Top 10 productos
section(ws3, 64, "8 · Top 10 productos por ventas")
table_header(ws3, 65, ["#","Producto","Ventas ($)","Utilidad ($)","Margen"])
r = 66
for i, p_ in enumerate(R["top_productos"], start=1):
    put(ws3, f"B{r}", i, font=F_BODY, align=Alignment(horizontal="center"))
    put(ws3, f"C{r}", p_["Product Name"], font=Font(name="Calibri", size=9, color=DGRAY))
    F(ws3, f"D{r}", f'=SUMIFS({DV},DP,C{r})', p_["ventas"], fmt=NUMDOLLAR)
    F(ws3, f"E{r}", f'=SUMIFS({DU},DP,C{r})', p_["utilidad"], fmt=NUMDOLLAR)
    F(ws3, f"F{r}", f"=E{r}/D{r}", p_["margen"], fmt=PCT1)
    r += 1

# — Subcategorías (Pareto)
section(ws3, 78, "9 · Subcategorías (base del Pareto)")
table_header(ws3, 79, ["Subcategoría","Ventas ($)","Utilidad ($)","Margen","% acumulado"])
r = 80
subs = R["subcategoria"]
total_sub = sum(s["ventas"] for s in subs)
acc = 0
for c_ in subs:
    acc += c_["ventas"]
    put(ws3, f"B{r}", c_["Sub-Category"], font=F_BODY)
    F(ws3, f"C{r}", f'=SUMIFS({DV},Datos!$O$2:$O$9995,B{r})', c_["ventas"], fmt=NUMDOLLAR)
    F(ws3, f"D{r}", f'=SUMIFS({DU},Datos!$O$2:$O$9995,B{r})', c_["utilidad"], fmt=NUMDOLLAR)
    F(ws3, f"E{r}", f"=D{r}/C{r}", c_["margen"], fmt=PCT1)
    F(ws3, f"F{r}", f"=SUM($C$80:C{r})/$C$10", acc/total_sub*G["ventas"]/G["ventas"], fmt=PCT1)
    r += 1
width(ws3, {"B":18,"C":44,"D":13,"E":13,"F":10,"G":10})
ws3.column_dimensions["C"].width = 44
ws3.sheet_view.zoomScale = 90

# ═══════════════════════════ 4. DASHBOARD ═══════════════════════════
wsd = wb.create_sheet("Dashboard")
wsd.sheet_view.showGridLines = False
wsd.sheet_view.zoomScale = 85
width(wsd, {c: 12.7 for c in "ABCDEFGHIJKLMN"})
for r in range(1, 64): wsd.row_dimensions[r].height = 15

# header
for r in range(1, 5): band(wsd, r, 1, 14, FILL(NAVY))
wsd.row_dimensions[1].height = 8
wsd.row_dimensions[2].height = 30
wsd.row_dimensions[3].height = 18
wsd.row_dimensions[4].height = 8
put(wsd, "B2", "DASHBOARD COMERCIAL", font=Font(name="Calibri", size=22, bold=True, color=WHITE))
put(wsd, "B3", "Sample Superstore · Ventas y rentabilidad 2015 – 2018 · 9,994 pedidos · 793 clientes", font=Font(name="Calibri", size=10, color=MGRAY))
put(wsd, "K2", "Área de Análisis de Datos", font=Font(name="Calibri", size=10, color=MGRAY), align=Alignment(horizontal="right"), merge="K2:N2")
put(wsd, "K3", "Actualización: dic-2026 · Microsoft Excel", font=Font(name="Calibri", size=8.5, color="FF8FA3C8"), align=Alignment(horizontal="right"), merge="K3:N3")

# KPIs: 6 tarjetas × 2 columnas
kpis = [
 ("VENTAS TOTALES", f"${G['ventas']/1e6:.2f} M", f"+{R['yoy_ultimo']*100:.1f}% vs 2017", NAVY),
 ("UTILIDAD", f"${G['utilidad']/1e3:.1f} K", f"margen {G['margen_global']*100:.1f}%", BLUE),
 ("MARGEN", f"{G['margen_global']*100:.1f}%", f"sin descuento: {R['descuentos'][0]['margen']*100:.1f}%", TEAL),
 ("PEDIDOS", f"{G['pedidos']:,}".replace(",", " "), f"ticket medio ${G['ticket_promedio']:,.0f}".replace(",", " "), GOLD),
 ("CLIENTES", f"{G['clientes']}", "top 10% = 30.6% ventas", "FF5B4B8A"),
 ("CRECIMIENTO CAGR", f"{R['cagr']*100:.1f}%", "2015 → 2018", GREEN),
]
r0, r1 = 6, 9
col_pairs = [("B","C"),("D","E"),("F","G"),("H","I"),("J","K"),("L","M")]
for (c1, c2), (lbl, val, sub, col) in zip(col_pairs, kpis):
    for rr in range(r0, r1+1):
        for cc in (c1, c2):
            wsd[f"{cc}{rr}"].fill = FILL(col)
    put(wsd, f"{c1}{r0}", " " + lbl, font=F_KPI_LBL)
    wsd.merge_cells(f"{c1}{r0}:{c2}{r0}")
    put(wsd, f"{c1}{r0+1}", " " + val, font=F_KPI_VAL)
    wsd.merge_cells(f"{c1}{r0+1}:{c2}{r0+1}")
    put(wsd, f"{c2}{r0+1}", None)
    put(wsd, f"{c1}{r0+2}", " " + sub, font=F_KPI_SUB)
    wsd.merge_cells(f"{c1}{r0+2}:{c2}{r0+2}")
wsd.row_dimensions[r0].height = 17
wsd.row_dimensions[r0+1].height = 30
wsd.row_dimensions[r0+2].height = 16

# gráficos como imágenes en grid 3×2
chart_imgs = ["chart_anual", "chart_mensual", "chart_categoria",
              "chart_region", "chart_descuento", "chart_top_productos"]
anchors = [("B11","F25", 366), ("F11","J25", 366), ("J11","N25", 366),
           ("B26","F40", 366), ("F26","J40", 366), ("J26","N40", 366)]
os.makedirs(f"{BASE}/scripts/tmp_img", exist_ok=True)
for name, (a1, a2, wpx) in zip(chart_imgs, anchors):
    src = f"{ASSETS}/{name}.png"
    im = PILImage.open(src); ratio = im.height / im.width
    dst = f"{BASE}/scripts/tmp_img/{name}_dash.png"
    im.resize((int(wpx*1.6), int(wpx*1.6*ratio)), PILImage.LANCZOS).save(dst)
    xi = XLImage(dst); xi.width = wpx; xi.height = int(wpx*ratio)
    wsd.add_image(xi, a1)

# panel lecturas
for rr in range(43, 54): band(wsd, rr, 2, 13, FILL(NAVY))
wsd.row_dimensions[42].height = 6
put(wsd, "B43", "  LECTURA EJECUTIVA", font=Font(name="Calibri", size=10.5, bold=True, color="FFD9A441"))
lect = [
 f"1. El negocio facturó ${G['ventas']/1e6:.2f} M con margen {G['margen_global']*100:.1f}%. Tras una caída de {(R['anual']['2016']['ventas']/R['anual']['2015']['ventas']-1)*100:+.1f}% en 2016, creció {(R['anual']['2017']['ventas']/R['anual']['2016']['ventas']-1)*100:+.1f}% en 2017 y +{R['yoy_ultimo']*100:.1f}% en 2018 (CAGR {R['cagr']*100:.1f}%).",
 "2. Technology y Office Supplies alcanzan márgenes de 17%; Furniture solo 2.5%: la subcategoría Tables pierde $17.7 K.",
 f"3. Los descuentos > 20% destruyen valor: las líneas con descuento ≥ 41% tienen margen de −35.7% a −119.2%. {R['lineas_con_perdida']:,} líneas se vendieron con pérdida.".replace(",", " "),
 f"4. Nov–Dic concentra {R['share_nov_dic']*100:.1f}% de las ventas (pico en nov-2018: $118 K) y el 20% de los productos genera {R['pareto_20pct_productos']*100:.0f}% de las ventas (Pareto).",
 "5. Central es la región más débil (margen 7.9%, −7 pts vs West); West y East concentran el 61% de la facturación.",
]
for i, ln in enumerate(lect):
    c = put(wsd, f"B{44+i}", "  " + ln, font=Font(name="Calibri", size=9.3, color=WHITE))
    wsd.merge_cells(f"B{44+i}:M{44+i}")
    wsd.row_dimensions[44+i].height = 17
put(wsd, "B53", r"  Fuente: Sample Superstore (Kaggle) · Elaboración propia", font=Font(name="Calibri", size=7.8, color="FF8FA3C8"))
wsd.merge_cells("B53:M53")

# ═══════════════════════════ 5. GRÁFICOS NATIVOS ═══════════════════════════
wsg = wb.create_sheet("Graficos nativos")
wsg.sheet_view.showGridLines = False
put(wsg, "B2", "Gráficos nativos de Excel (editables)", font=F_H1)
put(wsg, "B3", "Vinculados a la hoja Resumen. Puedes cambiar colores, datos y estilos directamente en Excel.", font=F_SMALL)

# 1) barras anuales
ch = BarChart(); ch.type = "col"; ch.style = 10
ch.title = "Ventas por año"; ch.y_axis.title = None; ch.x_axis.title = None
ch.height = 7.2; ch.width = 11.5
data = Reference(ws3, min_col=3, min_row=3, max_row=9)
cats = Reference(ws3, min_col=2, min_row=6, max_row=9)
ch.add_data(data, titles_from_data=True); ch.set_categories(cats)
ch.series[0].tx = None
ch.legend = None; ch.dLbls = DataLabelList(); ch.dLbls.showVal = True
wsg.add_chart(ch, "B5")

# 2) líneas mensuales
ch2 = LineChart(); ch2.style = 12
ch2.title = "Ventas mensuales por año"; ch2.height = 7.2; ch2.width = 11.5
data = Reference(ws3, min_col=3, max_col=6, min_row=13, max_row=26)
cats = Reference(ws3, min_col=2, min_row=14, max_row=26)
ch2.add_data(data, titles_from_data=True); ch2.set_categories(cats)
for s_ in ch2.series: s_.smooth = False
wsg.add_chart(ch2, "B20")

# 3) categorías ventas-utilidad
ch3 = BarChart(); ch3.type = "col"; ch3.style = 10; ch3.grouping = "clustered"
ch3.title = "Ventas y utilidad por categoría"; ch3.height = 7.2; ch3.width = 11.5
data = Reference(ws3, min_col=3, max_col=4, min_row=29, max_row=32)
cats = Reference(ws3, min_col=2, min_row=30, max_row=32)
ch3.add_data(data, titles_from_data=True); ch3.set_categories(cats)
wsg.add_chart(ch3, "B35")

# 4) regiones
ch4 = BarChart(); ch4.type = "bar"; ch4.style = 10
ch4.title = "Ventas por región"; ch4.height = 7.2; ch4.width = 11.5
data = Reference(ws3, min_col=3, min_row=35, max_row=39)
cats = Reference(ws3, min_col=2, min_row=36, max_row=39)
ch4.add_data(data, titles_from_data=True); ch4.set_categories(cats)
ch4.legend = None
wsg.add_chart(ch4, "B50")

# 5) descuentos
ch5 = BarChart(); ch5.type = "col"; ch5.style = 10
ch5.title = "Margen por banda de descuento"; ch5.height = 7.2; ch5.width = 11.5
data = Reference(ws3, min_col=6, min_row=55, max_row=62)
cats = Reference(ws3, min_col=2, min_row=56, max_row=62)
ch5.add_data(data, titles_from_data=True); ch5.set_categories(cats)
ch5.legend = None; ch5.dLbls = DataLabelList(); ch5.dLbls.showVal = True
wsg.add_chart(ch5, "B65")

# 6) dona segmentos
ch6 = DoughnutChart(); ch6.style = 10
ch6.title = "Mix de ventas por segmento"; ch6.height = 7.2; ch6.width = 11.5
data = Reference(ws3, min_col=3, min_row=42, max_row=45)
cats = Reference(ws3, min_col=2, min_row=43, max_row=45)
ch6.add_data(data, titles_from_data=True); ch6.set_categories(cats)
ch6.dLbls = DataLabelList(); ch6.dLbls.showPercent = True
wsg.add_chart(ch6, "B80")

# 7) top productos
ch7 = BarChart(); ch7.type = "bar"; ch7.style = 10
ch7.title = "Top 10 productos por ventas"; ch7.height = 7.2; ch7.width = 11.5
data = Reference(ws3, min_col=4, min_row=65, max_row=75)
cats = Reference(ws3, min_col=3, min_row=66, max_row=75)
ch7.add_data(data, titles_from_data=True); ch7.set_categories(cats)
ch7.legend = None
wsg.add_chart(ch7, "B95")

# ═══════════════════════════ 6. PASO A PASO ═══════════════════════════
wsp = wb.create_sheet("Paso a Paso")
wsp.sheet_view.showGridLines = False
wsp.sheet_view.zoomScale = 90
width(wsp, {"A":2.2,"B":7,"C":34,"D":16,"E":30,"F":17,"G":26})
for r in range(1, 560): wsp.row_dimensions[r].height = 16

def band_navy(row, h=30):
    for col in range(1, 8): wsp.cell(row=row, column=col).fill = FILL(NAVY)
    wsp.row_dimensions[row].height = h

band_navy(2, 34)
band_navy(3, 16)
put(wsp, "B2", "GUÍA PASO A PASO · Análisis de ventas con Excel", font=Font(name="Calibri", size=18, bold=True, color=WHITE))
put(wsp, "B3", "Cada paso incluye: objetivo → qué hacer en Excel → demostración con fórmula real → resultado verificado.", font=Font(name="Calibri", size=10, color=MGRAY))
wsp.merge_cells("B3:G3")

PASOS = [
 # (n, título, objetivo, [ (descripción/acción, fórmula, resultado, formato) ... ], nota)
 (1, "Entender el dataset y definir las preguntas",
  "Antes de tocar Excel: conocer la fuente, las 21 columnas y los 10 KPIs que responderá el análisis.",
  [("Registros originales", None, "10,800 filas", "txt"),
   ("Pedidos únicos (tras limpieza)", None, "5,009", "txt"),
   ("Periodo cubierto", None, "ene-2015 → dic-2018", "txt"),
   ("Moneda y mercado", None, "USD · EE.UU. (4 regiones, 49 estados)", "txt"),
   ("Campo objetivo (variable a analizar)", None, "Sales, Profit, Discount, Quantity", "txt")],
  "Fuente: Kaggle → 「Sample Superstore」. Preguntas guía: ¿cuánto vendemos?, ¿somos rentables?, ¿qué categoría/región empuja o frena?, ¿el descuento genera valor?, ¿cuándo se vende más?"),
 (2, "Importar los datos (CSV → Excel)",
  "Datos ▸ Obtener datos ▸ Desde texto/CSV. Delimitador coma, codificación UTF-8, y en 「Transformar datos」 asignar tipos (fecha, número, texto).",
  [("Registros importados a Excel", None, "10,800", "txt"),
   ("Columnas", None, "21 originales + 8 calculadas", "txt"),
   ("Carga recomendada", None, "Power Query (actualizable con 1 clic)", "txt")],
  "Consejo profesional: importa con Power Query, no copiando y pegando. Así el informe se actualiza solo cuando cambian los datos."),
 (3, "Auditoría de calidad (siempre primero)",
  "Revisar duplicados, nulos, tipos y valores absurdos con fórmulas antes de analizar.",
  [("Filas basura al final (tabla anexada)", None, "806 (fechas y ventas vacías)", "txt"),
   ("Duplicados exactos", None, "504", "txt"),
   ("Nulos en Código Postal", "=COUNTBLANK(Datos!K2:K9995)", 0, "int"),
   ("Líneas con venta ≤ 0", "=COUNTIFS(Datos!Q2:Q9995,\"<=0\")", 0, "int"),
   ("Completitud de campos clave", None, "100% tras limpieza", "txt")],
  "Regla de oro: si el diagnóstico no está documentado, el análisis no es auditable. Aquí el registro se hizo en la hoja Diccionario."),
 (4, "Limpieza de datos",
  "Datos ▸ Quitar duplicados; filtrar y eliminar las 806 filas auxiliares; completar el único nulo (CP de Burlington, VT = 05401); verificar fechas de envío ≥ fecha de pedido.",
  [("Filas eliminadas (basura + duplicadas)", None, "806 + 504 → colapsan a 9,994 válidas", "txt"),
   ("Nulos restantes en todo el dataset", None, "0", "txt"),
   ("Envíos con fecha anterior al pedido", "=COUNTIF(Datos!U2:U9995,\"<0\")", 0, "int"),
   ("Quedan (filas limpias)", "=COUNTA(Datos!A2:A9995)", 9994, "int")],
  "Tasa de calidad: el 93% de las filas originales eran válidas. Documenta cada regla: eso distingue un análisis profesional de uno aficionado."),
 (5, "Crear columnas calculadas",
  "Convertir la tabla en analizable: Año, Mes, Trimestre, Días de envío, Margen y Banda de descuento con fórmulas.",
  [("Año (fila 2)", "=YEAR(Datos!B2)", 2015, "int"),
   ("Mes abreviado", "=TEXT(Datos!B2,\"mmm\")", "ene", "txt"),
   ("Trimestre", "=\"T\"&ROUNDUP(MONTH(Datos!B2)/3,0)", "T1", "txt"),
   ("Días de envío", "=Datos!C2-Datos!B2", 3, "int"),
   ("Margen", "=Datos!T2/Datos!Q2", 0.16, "pct"),
   ("Banda de descuento", "=IF(Datos!S2=0,\"0%\",IF(Datos!S2<=0.1,\"1-10%\",IF(Datos!S2<=0.2,\"11-20%\",IF(Datos!S2<=0.3,\"21-30%\",\"31%+\"))))", "0%", "txt")],
  "Fíjate en las 6 columnas nuevas de la hoja Datos (U a AA): todas nacen de una fórmula como estas. IF anidado = potente clasificador."),
 (6, "Convertir en Tabla (Ctrl+T)",
  "Seleccionar A1:AC9995 ▸ Insertar ▸ Tabla. Nombrarla tblDatos. Ventajas: referencias por nombre, formato automático y expansión al agregar filas.",
  [("Nombre asignado", None, "tblDatos", "txt"),
   ("Referencia por nombre (ejemplo)", "SUM(tblDatos[Ventas])  ó  SUM(Datos!Q:Q)", G["ventas"], "money"),
   ("Ventaja clave", None, "las fórmulas no se rompen al añadir datos", "txt")],
  "Profesionalismo: usa nombres de tabla, no rangos fijos ($Q$2:$Q$9995). Las fórmulas se leen solas: SUM(tblDatos[Ventas])."),
 (7, "Tablas dinámicas (la herramienta estrella)",
  "Insertar ▸ Tabla dinámica. Filas: Categoría ▸ Columnas: Región ▸ Valores: SUMA de Ventas. Repite por Año y por Banda de descuento.",
  [("Categoría con más ventas", None, "Technology: $836 K", "txt"),
   ("Región con mejor margen", None, "West: 14.9%", "txt"),
   ("Banda que concentra ventas", None, "Sin descuento: $1.09 M (48% de líneas)", "txt"),
   ("Equivalente en fórmulas", "=SUMIFS(Datos!Q2:Q9995,Datos!N2:N9995,\"Technology\")", 836154, "money")],
  "El resultado de tus 3 tablas dinámicas ya está replicado en la hoja Resumen, con SUMAR.SI.CONJUNTO, para que el dashboard se recalcule solo."),
 (8, "Calcular los KPIs del negocio",
  "Construir las métricas que verá la dirección. Aquí están las fórmulas reales y su resultado sobre este dataset.",
  [("Ventas totales", "=SUM(Datos!Q2:Q9995)", G["ventas"], "money"),
   ("Utilidad total", "=SUM(Datos!T2:T9995)", G["utilidad"], "money"),
   ("Margen global", "=SUM(Datos!T2:T9995)/SUM(Datos!Q2:Q9995)", G["margen_global"], "pct"),
   ("Pedidos únicos", "=SUM(Datos!AB2:AB9995)", G["pedidos"], "int"),
   ("Ticket promedio", "=SUM(Datos!Q2:Q9995)/SUM(Datos!AB2:AB9995)", G["ticket_promedio"], "money"),   # referencias se ajustan al construir
   ("Ventas 2018", "=SUMIFS(Datos!Q2:Q9995,Datos!V2:V9995,2018)", R["anual"]["2018"]["ventas"], "money")],
  "Cada KPI debe responder una pregunta de negocio. Si no cambia una decisión, sobra."),
 (9, "Diagnóstico de rentabilidad: el hallazgo clave",
  "Cruzar descuento con margen. Este análisis justifica por sí solo el proyecto: demuestra dónde se fuga la utilidad.",
  [("Margen con descuento ≤ 20%", None, "≈ 26%", "txt"),
   ("Margen con descuento > 30%", "=SUMIFS(Datos!T2:T9995,Datos!S2:S9995,\">0.3\")/SUMIFS(Datos!Q2:Q9995,Datos!S2:S9995,\">0.3\")", R["margen_desc_alto"], "pct"),
   ("Descuento medio ponderado", "=SUMPRODUCT(Datos!Q2:Q9995,Datos!S2:S9995)/SUM(Datos!Q2:Q9995)", G["descuento_medio_pond"], "pct"),
   ("Líneas vendidas con pérdida", "=COUNTIFS(Datos!T2:T9995,\"<0\")", R["lineas_con_perdida"], "int"),
   ("Subcategoría que más pierde", None, "Tables: −$17.7 K", "txt")],
  "Traducción ejecutiva: cada punto de descuento por encima del 20% se paga con margen. Política sugerida: techo del 20% y aprobación especial para excepciones."),
 (10, "Análisis Pareto (regla 80/20)",
  "Ordenar subcategorías/productos por ventas y calcular el % acumulado para ver dónde se concentra el negocio.",
  [("Top 20% de productos → % de ventas", "=SUM($C$80:C84)/SUM($C$80:$C$100)", R["pareto_20pct_productos"], "pct"),
   ("Sin descuento, las ventas caen", None, "dependencia del precio: 48% de líneas sin descuento", "txt")],
  "El Pareto orienta el inventario y la fuerza comercial: el 20% de los productos genera 77% de la facturación."),
 (11, "Construir el dashboard (1 pantalla, 5 segundos)",
  "Estructura fija: título → 6 KPI → 6 gráficos (tendencia, categoría, región, descuento, top productos, mix) → lecturas. Formato condicional y colores consistentes.",
  [("Reglas del dashboard", None, "máx. 5 s para entenderlo · 1 idea por gráfico · sin decoración", "txt"),
   ("Paleta usada", None, "azul marino, azul, verde azulado, dorado (máx. 4 colores)", "txt")],
  "Menos es más: aquí cada gráfico responde una pregunta distinta. Nada de gráficos 3D ni colores aleatorios."),
 (12, "Informe y storytelling",
  "Cerrar el ciclo: situación → hallazgos → recomendaciones con impacto estimado → próximos pasos. Adjuntar metodología y limitaciones.",
  [("Entregables", None, "Dashboard + Informe ejecutivo + Guía (este libro)", "txt"),
   ("Recomendación #1", None, "política de descuentos ≤ 20%", "txt")],
  "Un análisis sin recomendación es un adorno. Termina siempre con: qué hacer, quién lo hace y cuánto vale."),
]

wsp_row = 5
demo_row_lookup = {}
for (n, titulo, objetivo, demos, nota) in PASOS:
    # separador
    for col in range(2, 8): wsp.cell(row=wsp_row, column=col).fill = FILL(BG)
    put(wsp, f"B{wsp_row}", f"{n:02d}", font=Font(name="Calibri", size=16, bold=True, color=GOLD), align=Alignment(horizontal="center", vertical="center"))
    put(wsp, f"C{wsp_row}", titulo, font=Font(name="Calibri", size=13, bold=True, color=NAVY))
    wsp.merge_cells(f"C{wsp_row}:G{wsp_row}")
    wsp.row_dimensions[wsp_row].height = 24
    wsp_row += 1
    put(wsp, f"C{wsp_row}", objetivo, font=Font(name="Calibri", size=9.5, italic=True, color=GRAY))
    wsp.merge_cells(f"C{wsp_row}:G{wsp_row}")
    wsp.row_dimensions[wsp_row].height = 15
    wsp_row += 1
    # encabezado demo
    wsp.cell(row=wsp_row, column=2).value = "Concepto / acción"
    wsp.cell(row=wsp_row, column=4).value = "Fórmula en Excel (si aplica)"
    wsp.cell(row=wsp_row, column=6).value = "Resultado real"
    wsp.merge_cells(f"B{wsp_row}:C{wsp_row}")
    wsp.merge_cells(f"D{wsp_row}:E{wsp_row}")
    wsp.merge_cells(f"F{wsp_row}:G{wsp_row}")
    for col in range(2, 8):
        cc = wsp.cell(row=wsp_row, column=col)
        cc.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
        cc.fill = FILL(NAVY2); cc.alignment = CTR
    wsp.row_dimensions[wsp_row].height = 17
    wsp_row += 1
    for (concepto, formula, resultado, fmt) in demos:
        put(wsp, f"B{wsp_row}", concepto, font=F_BODY, border=BOX, align=LEFT)
        wsp.merge_cells(f"B{wsp_row}:C{wsp_row}")
        if formula:
            put(wsp, f"D{wsp_row}", formula, font=F_MONO, border=BOX, align=LEFT)
            wsp.merge_cells(f"D{wsp_row}:E{wsp_row}")
        else:
            put(wsp, f"D{wsp_row}", "—", font=F_SMALL, border=BOX, align=CTR)
            wsp.merge_cells(f"D{wsp_row}:E{wsp_row}")
        numfmt = None
        if fmt == "money": numfmt = NUMDOLLAR
        elif fmt == "pct": numfmt = PCT1
        elif fmt == "int": numfmt = NUMINT
        put(wsp, f"F{wsp_row}", resultado, font=Font(name="Calibri", size=9.5, bold=True, color=DARK), border=BOX, fmt=numfmt, align=LEFT)
        wsp.merge_cells(f"F{wsp_row}:G{wsp_row}")
        wsp.row_dimensions[wsp_row].height = 15
        wsp_row += 1
    put(wsp, f"B{wsp_row}", "→ " + nota, font=Font(name="Calibri", size=9, italic=True, color=TEAL))
    wsp.merge_cells(f"B{wsp_row}:G{wsp_row}")
    wsp.row_dimensions[wsp_row].height = 26
    wsp.cell(row=wsp_row, column=2).alignment = WRAP
    wsp_row += 2

put(wsp, f"B{wsp_row}", "Nota: las fórmulas están escritas como se capturan en Excel en inglés (el archivo .xlsx las guarda así); Excel en español las muestra traducidas automáticamente (SUM → SUMA, SUMIFS → SUMAR.SI.CONJUNTO). Verifícalas en la hoja Resumen.", font=F_SMALL)
wsp.merge_cells(f"B{wsp_row}:G{wsp_row}")
wsp.cell(row=wsp_row, column=2).alignment = WRAP
wsp.row_dimensions[wsp_row].height = 28

# ═══════════════════════════ 7. PREGUNTAS DE NEGOCIO ═══════════════════════════
wsq = wb.create_sheet("Preguntas")
wsq.sheet_view.showGridLines = False
width(wsq, {"A":2,"B":6,"C":46,"D":58,"E":18})
put(wsq, "B1", "10 preguntas de negocio y sus respuestas", font=F_H1)
put(wsq, "B2", "Cada respuesta está respaldada por una cifra verificable en la hoja Resumen o Datos.", font=F_SMALL)
hdr = ["#", "Pregunta de negocio", "Respuesta ejecutiva", "Cifra de respaldo"]
for j, lab in enumerate(hdr):
    c = wsq.cell(row=4, column=2+j, value=lab)
    c.font = F_WHITE_B; c.fill = FILL(NAVY2); c.alignment = CTR; c.border = BOX
QA = [
 ("¿Cuánto vendió la empresa en el periodo?", "USD 2.30 M en 4 años, con crecimiento sostenido desde 2016 (CAGR 14.8%).", "$2,297,201"),
 ("¿Es rentable el negocio?", "Sí, pero justo: margen neto 12.5% ($286.4 K). Sin descuentos el margen sería ~29.5%.", "12.5%"),
 ("¿Qué categoría conviene impulsar?", "Technology (mayor volumen: $836 K y margen 17.4%). Office Supplies es la más rentable en % junto a ella.", "Technology"),
 ("¿Qué producto del catálogo destruye valor?", "Furniture: margen 2.5%; la subcategoría Tables pierde $17.7 K (margen −8.6%).", "−$17,725"),
 ("¿Los descuentos funcionan?", "No en rentabilidad: desde 21% el margen es negativo; con ≥51% el margen cae a −119%.", "−119.2%"),
 ("¿Cuál es la región más sólida y la más débil?", "West lidera ($725 K, margen 14.9%); Central es la más débil ($501 K, margen 7.9%).", "West / Central"),
 ("¿Cuál es el mejor cliente?", "Sean Miller: $25.0 K. El top 10% de clientes concentra 30.6% de las ventas.", "Sean Miller"),
 ("¿Cuándo vende más la empresa?", "Nov–Dic: 29.5% de la facturación anual. Pico absoluto nov-2018 ($118 K).", "29.5%"),
 ("¿Cómo se mueve la operación logística?", "Standard Class: 59.1% de ventas y 5 días promedio; First Class promete 2.2 días.", "5.0 días"),
 ("¿Cómo se concentra el catálogo?", "El 20% de los productos genera 77.3% de las ventas (Pareto); el top 10 de productos suma $244.6 K.", "77.3%"),
]
r = 5
for i, (qq, aa, vv) in enumerate(QA, start=1):
    put(wsq, f"B{r}", i, font=F_H3, align=CTR, border=BOX)
    put(wsq, f"C{r}", qq, font=Font(name="Calibri", size=10, bold=True, color=NAVY), align=LEFT, border=BOX)
    put(wsq, f"D{r}", aa, font=F_BODY, align=LEFT, border=BOX)
    put(wsq, f"E{r}", vv, font=Font(name="Calibri", size=9.5, bold=True, color=TEAL), align=CTR, border=BOX)
    wsq.row_dimensions[r].height = 34
    r += 1

# ═══════════════════════════ 8. DICCIONARIO ═══════════════════════════
wsd2 = wb.create_sheet("Diccionario")
wsd2.sheet_view.showGridLines = False
width(wsd2, {"A":2,"B":22,"C":24,"D":52,"E":40})
put(wsd2, "B1", "Diccionario de datos y metodología", font=F_H1)
put(wsd2, "B2", "Fuente, definición de campos, reglas de limpieza, supuestos y limitaciones.", font=F_SMALL)

def sub_hdr(row, labels):
    for j, lab in enumerate(labels):
        c = wsd2.cell(row=row, column=2+j, value=lab)
        c.font = F_WHITE_B; c.fill = FILL(NAVY2); c.alignment = CTR; c.border = BOX

put(wsd2, "B4", "1 · Fuente", font=F_H2)
info = [("Dataset", "Sample Superstore (retail EE.UU.)"),
        ("Origen", "Kaggle (vía espejo público de GitHub: leonism/sample-superstore)"),
        ("Filas originales", "10,800 (incluye 806 de una tabla auxiliar anexada)"),
        ("Filas válidas analizadas", "9,994 pedidos-línea · 5,009 pedidos · 793 clientes · 1,862 productos"),
        ("Periodo", "03-ene-2015 a 30-dic-2018"),
        ("Moneda", "USD (dólares estadounidenses)")]
r = 5
for k, v in info:
    put(wsd2, f"B{r}", k, font=F_H3, border=BOX)
    put(wsd2, f"C{r}", v, font=F_BODY, border=BOX)
    wsd2.merge_cells(f"C{r}:E{r}")
    r += 1

r += 1
put(wsd2, f"B{r}", "2 · Campos clave", font=F_H2); r += 1
sub_hdr(r, ["Campo", "Tipo", "Descripción", "Uso en el análisis"]); r += 1
campos = [
 ("ID Pedido", "Texto", "Identificador único del pedido (una orden puede tener varias líneas)", "Conteo de pedidos únicos"),
 ("Fecha Pedido / Envío", "Fecha", "Fecha de compra y de despacho", "Tendencia, estacionalidad, días de envío"),
 ("Modo Envío", "Texto", "Standard / Second / First Class / Same Day", "Análisis logístico"),
 ("Segmento", "Texto", "Consumer / Corporate / Home Office", "Mix comercial"),
 ("Región / Estado / Ciudad", "Texto", "Geografía del cliente (4 regiones, 49 estados)", "Análisis territorial"),
 ("Categoría / Subcategoría", "Texto", "3 categorías y 17 subcategorías", "Rentabilidad por línea de producto"),
 ("Ventas (Sales)", "Numérico $", "Importe de la línea", "KPI principal"),
 ("Cantidad", "Entero", "Unidades vendidas", "Volumen"),
 ("Descuento", "Porcentaje", "Descuento aplicado a la línea (0 a 80%)", "Análisis descuento–margen"),
 ("Utilidad (Profit)", "Numérico $", "Ganancia de la línea (puede ser negativa)", "Rentabilidad"),
]
for k, t, d, u in campos:
    put(wsd2, f"B{r}", k, font=F_H3, border=BOX)
    put(wsd2, f"C{r}", t, font=F_BODY, border=BOX)
    put(wsd2, f"D{r}", d, font=F_BODY, border=BOX)
    put(wsd2, f"E{r}", u, font=F_BODY, border=BOX)
    r += 1

r += 1
put(wsd2, f"B{r}", "3 · Columnas calculadas (hoja Datos)", font=F_H2); r += 1
sub_hdr(r, ["Columna", "Fórmula Excel", "Definición", "Detalle"]); r += 1
calc = [
 ("Días Envio", "Fecha Envio − Fecha Pedido", "Días entre pedido y despacho", "0 a 7 días"),
 ("Año / Mes / Trimestre", "YEAR() · TEXT(...,\"mmm\") · \"T\"&ROUNDUP(MONTH()/3,0)", "Dimensiones temporales", "2015–2018"),
 ("Margen", "Utilidad / Ventas", "Rentabilidad por línea", "Negativo si hubo pérdida"),
 ("Banda Descuento", "IF(...) anidado", "Clasifica el descuento en 7 bandas", "0%, 1-10% ... 51%+"),
 ("Pedido Único", "1 en la 1ª aparición del ID", "Marca para contar pedidos sin doble conteo", "Suma = 5,009"),
 ("Cliente Único", "1 en la 1ª aparición del cliente", "Marca para contar clientes", "Suma = 793"),
]
for k, fml, d, det in calc:
    put(wsd2, f"B{r}", k, font=F_H3, border=BOX)
    put(wsd2, f"C{r}", fml, font=F_MONO, border=BOX, align=LEFT)
    put(wsd2, f"D{r}", d, font=F_BODY, border=BOX)
    put(wsd2, f"E{r}", det, font=F_BODY, border=BOX)
    r += 1

r += 1
put(wsd2, f"B{r}", "4 · Reglas de limpieza aplicadas", font=F_H2); r += 1
sub_hdr(r, ["#", "Regla", "Justificación", "Filas afectadas"]); r += 1
lim = [
 (1, "Eliminar 806 filas sin fecha ni ventas", "Tabla auxiliar anexada al final del CSV (no son pedidos)", "806"),
 (2, "Verificar duplicados exactos", "Sin duplicados en la versión analizada (0 encontrados tras excluir basura)", "0"),
 (3, "Completar Código Postal nulo", "Burlington (VT) = 05401; no afecta al análisis", "11"),
 (4, "Conservar pedidos con utilidad negativa", "Son parte del negocio real y explican la fuga de margen", "1,871 líneas"),
 (5, "Validar coherencia Fecha Envío ≥ Fecha Pedido", "Control de integridad logística: 0 anomalías", "0"),
]
for n_, reg, jus, afect in lim:
    put(wsd2, f"B{r}", f"Regla {n_}", font=F_H3, border=BOX)
    put(wsd2, f"C{r}", reg, font=F_BODY, border=BOX)
    put(wsd2, f"D{r}", jus, font=F_BODY, border=BOX)
    put(wsd2, f"E{r}", afect, font=F_BODY, border=BOX, align=CTR)
    r += 1

r += 1
put(wsd2, f"B{r}", "5 · Supuestos y limitaciones", font=F_H2); r += 1
sup = [
 "· Los importes están en USD nominales; no se ha aplicado inflación ni tipo de cambio.",
 "· El dataset no incluye coste de adquisición separado: el margen se calcula sobre Sales y Profit tal como vienen en la fuente.",
 "· Un pedido puede contener varias líneas; los KPI de pedidos usan IDs únicos (columna Pedido Único).",
 "· Los datos provienen de una muestra didáctica de retail; los hallazgos ilustran la metodología, no a una empresa real.",
 "· El análisis es descriptivo/diagnóstico (no predictivo). Como siguiente paso se recomienda un modelo de previsión.",
]
for s_ in sup:
    put(wsd2, f"B{r}", s_, font=F_BODY)
    wsd2.merge_cells(f"B{r}:E{r}")
    wsd2.cell(row=r, column=2).alignment = WRAP
    wsd2.row_dimensions[r].height = 15
    r += 1

# ── configuración de impresión profesional ─────────────────────────────────
def page_setup(ws, landscape=True, fit_w=1, fit_h=0, area=None, paper=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = fit_w
    ws.page_setup.fitToHeight = fit_h
    if paper: ws.page_setup.paperSize = paper
    if area: ws.print_area = area
    ws.print_options.horizontalCentered = True

page_setup(wb["Portada"], True, 1, 1, "B1:I56")
page_setup(wb["Dashboard"], True, 1, 1, "B1:N55")
page_setup(wb["Resumen"], False, 1, 0, "B1:K96")
page_setup(wb["Datos"], True, 1, 0, f"A1:AC{nrows}")
page_setup(wb["Graficos nativos"], False, 1, 0)
page_setup(wb["Paso a Paso"], False, 1, 0, f"B1:G{wsp_row}")
page_setup(wb["Preguntas"], False, 1, 1, "B1:E14")
page_setup(wb["Diccionario"], False, 1, 0)
wb["Dashboard"].sheet_properties.tabColor = "1F3864"
wb["Portada"].sheet_properties.tabColor = "B7791F"
wb["Paso a Paso"].sheet_properties.tabColor = "0E7C86"
wb["Resumen"].sheet_properties.tabColor = "2E75B6"
wb["Datos"].sheet_properties.tabColor = "6B7280"
wb["Preguntas"].sheet_properties.tabColor = "1E8449"
wb["Diccionario"].sheet_properties.tabColor = "5B4B8A"

# ── guardar y cachear resultados de fórmulas ───────────────────────────────
wb.calculation.fullCalcOnLoad = True
os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print("guardado:", OUT)

# ═══════ inyección de valores en caché (para visores que no calculan) ═══════
def inject_cache(path, cached):
    import zipfile, shutil
    tmp = path + ".tmp"
    with zipfile.ZipFile(path, "r") as zin:
        names = zin.namelist()
        data = {n: zin.read(n) for n in names}
    # relación nombre-hoja → archivo
    import xml.etree.ElementTree as ET
    NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    wbxml = ET.fromstring(data["xl/workbook.xml"])
    rels = ET.fromstring(data["xl/_rels/workbook.xml.rels"])
    rid2target = {rel.get("Id"): rel.get("Target") for rel in rels}
    sheet_file = {}
    for sh in wbxml.find("m:sheets", NS):
        rid = sh.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        tgt = rid2target[rid]
        tgt = tgt.lstrip("/")
        if not tgt.startswith("xl/"): tgt = "xl/" + tgt
        sheet_file[sh.get("name")] = tgt
    done = 0
    from collections import defaultdict
    by_sheet = defaultdict(dict)
    for (sh_name, coord), val in cached.items():
        by_sheet[sh_name][coord] = val
    for sheet, vals in by_sheet.items():
        f = sheet_file.get(sheet)
        if not f or f not in data: continue
        xml = data[f].decode("utf-8")
        for coord, val in vals.items():
            pat = re.compile(r'(<c r="%s"[^>]*>)(.*?)(</c>)' % re.escape(coord), re.S)
            m = pat.search(xml)
            if not m: continue
            attrs, mid, close = m.group(1), m.group(2), m.group(3)
            if "<f" not in mid: continue
            mid = re.sub(r"<v>\s*</v>", "", mid)          # limpiar caché vacío
            mid = re.sub(r"<v>.*?</v>", "", mid, flags=re.S)
            if isinstance(val, bool): val = int(val)
            if isinstance(val, (int, float)):
                nv = f"{val:.10g}"
                xml = xml[:m.start()] + attrs + mid + f"<v>{nv}</v>" + close + xml[m.end():]
                done += 1
            elif isinstance(val, str):
                attrs2 = attrs
                if ' t="' not in attrs2:
                    attrs2 = attrs2[:-1] + ' t="str">'
                v = val.replace("&", "&amp;").replace("<", "&lt;")
                xml = xml[:m.start()] + attrs2 + mid + f"<v>{v}</v>" + close + xml[m.end():]
                done += 1
        data[f] = xml.encode("utf-8")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            zout.writestr(n, data[n])
    shutil.move(tmp, path)
    print(f"cache inyectado: {done} celdas")

inject_cache(OUT, cached)
print("LISTO workbook")
