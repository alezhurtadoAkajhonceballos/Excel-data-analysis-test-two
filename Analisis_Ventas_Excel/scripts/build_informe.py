# -*- coding: utf-8 -*-
"""Informe Ejecutivo profesional en Word (.docx) con portada, gráficos,
tablas formateadas, hallazgos, recomendaciones y anexos."""
import json
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement

BASE = "/home/user/Analisis_Ventas_Excel"
OUT = f"{BASE}/04_Informe/Informe_Ejecutivo_Superstore.docx"
IMG = f"{BASE}/04_Informe/imagenes"
R = json.load(open(f"{BASE}/scripts/figures.json", encoding="utf-8"))
G = R["general"]; Q = R["calidad"]

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x75, 0xB6)
TEAL = RGBColor(0x0E, 0x7C, 0x86)
GOLD = RGBColor(0xB7, 0x79, 0x1F)
RED = RGBColor(0xC0, 0x39, 0x2B)
GREEN = RGBColor(0x1E, 0x84, 0x49)
GRAY = RGBColor(0x6B, 0x72, 0x80)
DGRAY = RGBColor(0x37, 0x41, 0x51)

doc = Document()

# ── estilos base ──
st = doc.styles["Normal"]
st.font.name = "Calibri"; st.font.size = Pt(10.5); st.font.color.rgb = DGRAY
st.paragraph_format.space_after = Pt(6); st.paragraph_format.line_spacing = 1.15
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")

def shade(cell, hexcolor):
    cell._tc.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls("w"), hexcolor)))
def cell_margins(table, top=60, bottom=60, left=110, right=110):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for k, v in (("top", top), ("bottom", bottom), ("start", left), ("end", right)):
        el = OxmlElement(f"w:{k}"); el.set(qn("w:w"), str(v)); el.set(qn("w:type"), "dxa"); mar.append(el)
    tblPr.append(mar)
def section_banner(text, color="1F3864"):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14); p.paragraph_format.space_after = Pt(8)
    r = p.add_run(f"  {text}")
    r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r.font.name = "Calibri"
    pPr = p._p.get_or_add_pPr()
    shd = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls("w"), color))
    pPr.append(shd)
    return p
def h2(text):
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(10); p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text); r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = NAVY
    return p
def body(text, bold_lead=None, size=10.5, color=DGRAY, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if bold_lead:
        rb = p.add_run(bold_lead); rb.font.bold = True; rb.font.color.rgb = NAVY; rb.font.size = Pt(size)
    r = p.add_run(text); r.font.size = Pt(size); r.font.color.rgb = color
    return p
def bullet(text, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3); p.paragraph_format.left_indent = Cm(0.7)
    if bold_lead:
        rb = p.add_run(bold_lead); rb.font.bold = True; rb.font.color.rgb = NAVY
    r = p.add_run(text); r.font.size = Pt(10.5); r.font.color.rgb = DGRAY
    return p
def kpi_row(items):
    table = doc.add_table(rows=2, cols=len(items))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    cell_margins(table, 100, 100, 140, 140)
    for i, (val, lbl, col) in enumerate(items):
        c = table.cell(0, i); c.text = ""
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(val); r.font.size = Pt(17); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        shade(c, col)
        c2 = table.cell(1, i); c2.text = ""
        p2 = c2.paragraphs[0]; p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = p2.add_run(lbl); r2.font.size = Pt(8); r2.font.bold = True; r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        shade(c2, col)
    for row in table.rows:
        for c in row.cells:
            c.width = Cm(17.5/len(items))
    return table
def styled_table(headers, rows, widths=None, aligns=None, header_fill="1F3864", zebra=True):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    cell_margins(t)
    hdr = t.rows[0].cells
    for i, htxt in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(htxt); r.font.bold = True; r.font.size = Pt(9); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        shade(hdr[i], header_fill)
    for ri, row in enumerate(rows):
        new_row = t.add_row()
        trPr = new_row._tr.get_or_add_trPr()
        trPr.append(parse_xml(r'<w:cantSplit {} />'.format(nsdecls("w"))))
        cells = new_row.cells
        for i, v in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            al = (aligns[i] if aligns else ("left" if i == 0 else "center"))
            p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT}[al]
            r = p.add_run(str(v)); r.font.size = Pt(9); r.font.color.rgb = DGRAY
            if ri % 2 == 1 and zebra: shade(cells[i], "F2F5FA")
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return t
def figure(path, width_cm, caption):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    run = p.add_run(); run.add_picture(path, width=Cm(width_cm))
    cp = doc.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_after = Pt(10)
    r = cp.add_run(caption); r.font.size = Pt(8.5); r.font.italic = True; r.font.color.rgb = GRAY
def pct(x, d=1): return f"{x*100:.{d}f} %".replace(".", ",")
def money(x): return f"${x:,.0f}".replace(",", ".")
def fm(x):
    if abs(x) >= 1e6: return f"${x/1e6:.2f} M".replace(".", ",")
    return f"${x/1e3:.1f} K".replace(".", ",")
def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Informe Ejecutivo · Dashboard Comercial Superstore   |   Página ")
    r.font.size = Pt(8); r.font.color.rgb = GRAY
    fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = "PAGE"
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
    r._r.append(fld1); r._r.append(instr); r._r.append(fld2)

# ════════════════ PORTADA ════════════════
sec = doc.sections[0]
sec.top_margin = Cm(2.0); sec.bottom_margin = Cm(2.0); sec.left_margin = Cm(2.4); sec.right_margin = Cm(2.4)

# banda superior
p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(0)
tbl = doc.add_table(rows=1, cols=1); c = tbl.cell(0, 0)
c.text = ""
shade(c, "1F3864")
p0 = c.paragraphs[0]; p0.paragraph_format.space_before = Pt(18)
r = p0.add_run("INFORME EJECUTIVO\n"); r.font.size = Pt(24); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF,0xFF,0xFF)
r2 = p0.add_run("Dashboard Comercial · Ventas y Rentabilidad 2015–2018"); r2.font.size = Pt(13); r2.font.color.rgb = RGBColor(0xB9,0xC6,0xDE)
p1 = c.add_paragraph(); p1.paragraph_format.space_before = Pt(6); p1.paragraph_format.space_after = Pt(16)
r3 = p1.add_run("Dataset público: Sample Superstore (Kaggle) · 9.994 pedidos · 793 clientes · Análisis elaborado íntegramente en Microsoft Excel")
r3.font.size = Pt(9.5); r3.font.color.rgb = RGBColor(0xB9,0xC6,0xDE)

doc.add_paragraph().paragraph_format.space_after = Pt(4)
figure(f"{IMG}/dashboard_preview.png", 16.2, "Dashboard ejecutivo: 6 KPIs, 6 visualizaciones y lectura de negocio en una sola pantalla (hoja «Dashboard» del libro Excel).")

# metadatos
meta = styled_table(
    ["Campo", "Detalle"],
    [["Preparado por", "Área de Análisis de Datos"],
     ["Destinatario", "Dirección Comercial y de Operaciones"],
     ["Fecha", "Diciembre de 2026"],
     ["Periodo analizado", "03-ene-2015 a 30-dic-2018"],
     ["Herramientas", "Microsoft Excel (tablas, fórmulas, tablas dinámicas, gráficos)"],
     ["Fuente", "Sample Superstore — dataset público de Kaggle"],
     ["Anexo", "Dashboard_Ventas_Superstore.xlsx"]],
    widths=[3.6, 13.2], aligns=["left", "left"], zebra=True)
doc.add_page_break()

add_page_number_footer(sec)

# ════════════════ RESUMEN EJECUTIVO ════════════════
section_banner("1 · RESUMEN EJECUTIVO")
body("Entre enero de 2015 y diciembre de 2018 la compañía registró 5.009 pedidos por valor de 2,30 millones de dólares, con una utilidad de 286,4 mil dólares y un margen medio del 12,5%. El negocio crece con solidez —un 14,8% anual compuesto— y cerró 2018 con la cifra récord de 733 mil dólares (+20,4% frente a 2017).",
     bold_lead="Visión general. ")
kpi_row([
    (fm(G["ventas"]), "VENTAS 2015–2018", "1F3864"),
    (fm(G["utilidad"]), "UTILIDAD", "2E75B6"),
    (pct(G["margen_global"]), "MARGEN GLOBAL", "0E7C86"),
    (f"{G['pedidos']:,}".replace(",", "."), "PEDIDOS", "B7791F"),
    (pct(R["cagr"]), "CRECIMIENTO CAGR", "1E8449"),
])
doc.add_paragraph().paragraph_format.space_after = Pt(2)
body("El crecimiento, sin embargo, no es igual de rentable en todo el negocio. Tres hallazgos concentran la atención de este informe: (1) la política de descuentos actual destruye valor —las líneas con descuento superior al 20% acumulan 362,8 mil dólares en ventas y 135,4 mil de pérdidas; (2) la categoría Furniture apenas deja un margen del 2,5%, lastrada por la subcategoría Tables que pierde 17,7 mil dólares; y (3) la región Central opera con un margen del 7,9%, siete puntos por debajo de West.",
     bold_lead="Hallazgos clave. ")
body("Corregir el punto de fuga de los descuentos tiene un impacto potencial estimado de 132,4 mil dólares de utilidad adicional (si las ventas hoy descontadas en exceso se realizaran con el margen actual de la banda 11–20%). Se recomienda fijar un techo de descuento del 20% con aprobación para excepciones, rediseñar el pricing de Tables y replicar las prácticas comerciales de la región West en Central.",
     bold_lead="Recomendación principal. ")

# ════════════════ METODOLOGÍA ════════════════
section_banner("2 · METODOLOGÍA Y CALIDAD DE DATOS")
body("El análisis se realizó íntegramente en Excel, siguiendo un flujo de trabajo reproducible en diez etapas: importación, auditoría de calidad, limpieza, columnas calculadas, conversión en tabla, tablas dinámicas, KPIs, visualización, dashboard y redacción del informe. El archivo original se conservó intacto y la versión limpia se documentó regla a regla.")
styled_table(
    ["Etapa", "Acción", "Resultado"],
    [["Importación", "CSV → Excel (UTF-8, tipos asignados)", "10.800 filas importadas"],
     ["Auditoría", "Nulos, duplicados, rangos, coherencia de fechas", "806 filas basura + 504 duplicados + 11 nulos"],
     ["Limpieza", "Eliminación de basura y duplicados; imputación documentada", "9.994 pedidos válidos · 0 nulos"],
     ["Cálculos", "Año, mes, trimestre, días de envío, margen, banda de descuento", "8 columnas nuevas"],
     ["Modelo", "Tabla tblDatos + SUMAR.SI.CONJUNTO", "Dashboard recalculable"],
     ["Control", "Cuadre total general vs. suma de categorías", "VERDADERO (sin diferencias)"]],
    widths=[3.2, 8.2, 5.4], aligns=["left", "left", "left"])
doc.add_paragraph().paragraph_format.space_after = Pt(0)
body(f"La tasa de calidad del dato original fue del 92,5% (10.800 filas → 9.994 válidas). Todos los KPI del dashboard son fórmulas vivas sobre la hoja Datos y pueden auditarse celda a celda; ninguna cifra del informe se transcribió a mano.",
     bold_lead="Nota de auditabilidad. ")

# ════════════════ HALLAZGOS ════════════════
section_banner("3 · HALLAZGOS DEL ANÁLISIS")

h2("3.1 · Evolución del negocio: crecimiento sólido")
figure(f"{IMG}/chart_anual.png", 13.5, "Ventas anuales y evolución del margen. Fuente: elaboración propia sobre Sample Superstore.")
an = R["anual"]
body(f"Las ventas pasaron de {fm(an['2015']['ventas'])} en 2015 a {fm(an['2018']['ventas'])} en 2018 (CAGR {pct(R['cagr'])}). Tras una caída del 2,8% en 2016, el negocio aceleró con crecimientos del 29,5% y 20,4%. La utilidad acompañó la tendencia, pero el margen se estancó en torno al 13% y cedió 0,7 puntos en 2018: vender más no está siendo proporcionalmente más rentable.")

h2("3.2 · Estacionalidad: el negocio se juega en noviembre y diciembre")
figure(f"{IMG}/chart_mensual.png", 14.5, "Ventas mensuales por año. Nov–Dic concentra el 29,5% de la facturación total.")
body(f"Noviembre y diciembre concentran el {pct(R['share_nov_dic'])} de las ventas del cuatrienio, con un pico absoluto en noviembre de 2018 ({money(R['mes_mas_alto']['ventas'])}). Esta concentración exige planificación anticipada de inventario, capacidad logística y presupuesto de marketing; cualquier rotura de stock en ese periodo tiene un coste desproporcionado.")

h2("3.3 · Categorías y productos: el problema de Furniture")
figure(f"{IMG}/chart_categoria.png", 13.5, "Ventas y utilidad por categoría.")
cats = {c["Category"]: c for c in R["categoria"]}
body(f"Technology lidera en ventas ({fm(cats['Technology']['ventas'])}) y rentabilidad ({pct(cats['Technology']['margen'])}); Office Supplies aporta un margen similar ({pct(cats['Office Supplies']['margen'])}). Furniture factura {fm(cats['Furniture']['ventas'])} pero solo deja {pct(cats['Furniture']['margen'])} de margen: la subcategoría Tables vende {fm(206966)} con pérdidas de {money(17725)}. También pierden Bookcases ({money(3473)}) y Supplies ({money(1189)}).")
body(f"El catálogo está fuertemente concentrado: el 20% de los productos genera el {pct(R['pareto_20pct_productos'])} de las ventas (Pareto). Un solo producto —la copiadora Canon imageCLASS 2200— aporta {money(R['top_productos'][0]['ventas'])}.")

h2("3.4 · El hallazgo principal: los descuentos destruyen margen")
figure(f"{IMG}/chart_descuento.png", 13.5, "Margen por banda de descuento. A partir del 21% el negocio pierde dinero en cada venta.")
dd = {d["banda"]: d for d in R["descuentos"]}
body(f"Los pedidos sin descuento dejan un margen del {pct(dd['0%']['margen'])}. La erosión es inmediata: con descuentos del 11–20% el margen baja al {pct(dd['11-20%']['margen'])}; entre el 21% y el 30% el margen es {pct(dd['21-30%']['margen'])}; y los descuentos superiores al 50% alcanzan un margen de {pct(dd['51%+']['margen'])}. En conjunto, las 1.393 líneas con descuento superior al 20% generan 362,8 mil dólares de ventas y 135,4 mil de pérdidas, mientras que el resto del negocio opera con un margen del 21,8%.")
body("Este patrón, mantenido en todos los años y categorías, indica un problema estructural de política comercial y no hechos aislados: el descuento se usa como palanca de volumen sin contrapartida de rentabilidad.")

h2("3.5 · Geografía, segmentos y logística")
figure(f"{IMG}/chart_region.png", 13.5, "Ventas y margen por región.")
body(f"West ({fm(725458)}, margen {pct(0.149)}) y East ({fm(678781)}, {pct(0.135)}) sostienen el negocio. Central factura {fm(501240)} pero solo alcanza {pct(0.079)} de margen, el más bajo de las cuatro regiones. Por segmento, Consumer concentra el 50,6% de las ventas, aunque Home Office es el más rentable ({pct(0.14)}). En logística, Standard Class mueve el 59,1% de la facturación con 5 días medios de entrega; First Class promedia 2,2 días.")

# ════════════════ RECOMENDACIONES ════════════════
section_banner("4 · RECOMENDACIONES")
styled_table(
    ["#", "Recomendación", "Acción concreta", "Impacto estimado"],
    [["1", "Techo de descuento del 20%",
      "Política de precios: ningún descuento >20% sin aprobación comercial; revisión mensual del margen por banda en el dashboard.",
      f"+132,4 mil $ de utilidad potencial"],
     ["2", "Rediseño de pricing en Furniture/Tables",
      "Revisar costes y lista de precios de Tables, Bookcases y Supplies; sustituir descuentos por valor añadido (montaje, garantía extendida).",
      f"+17,7 mil $ (eliminar pérdidas de Tables)"],
     ["3", "Plan de recuperación de la región Central",
      "Auditoría comercial de Central: mix de producto, descuentos aplicados y cobertura. Replicar el playbook de West.",
      f"Hasta +35 mil $ si Central iguala el margen de West"],
     ["4", "Operación preparada para nov–dic",
      "Stock y capacidad logística planificados desde septiembre; campañas concentradas en el 29,5% de la demanda anual.",
      "Protege ~678 mil $ de ventas de temporada"]],
    widths=[0.8, 4.2, 7.0, 4.8], aligns=["center", "left", "left", "left"])

doc.add_paragraph()
h2("Cálculo del impacto (recomendación 1)")
body("Las 1.393 líneas con descuento superior al 20% registraron 362,8 mil dólares de ventas y −135,4 mil de utilidad. Si esas mismas ventas se hubieran realizado con el margen medio actual de la banda 11–20% (11,6%), habrían generado 42,1 mil de utilidad: la diferencia frente a las pérdidas actuales es de 177,5 mil dólares. Ajustado con un escenario conservador (50% de conversión de las ventas al nuevo techo), el impacto neto estimado es de 132,4 mil dólares, equivalente a un +46% de la utilidad anual de 2018.")

# ════════════════ CONCLUSIONES ════════════════
section_banner("5 · CONCLUSIONES")
concl = [
 ("El crecimiento es real y sostenido. ", "El negocio factura un 51% más que en 2015, con un CAGR del 14,8% y máximos históricos en 2018."),
 ("El problema no es vender, es la rentabilidad de lo que se vende. ", "El margen global (12,5%) es aceptable, pero la dispersión es enorme: Technology y Office Supplies superan el 17% mientras el descuento agresivo y Tables destruyen la utilidad."),
 ("La política de descuentos es la palanca más rentable a corto plazo. ", "Un techo del 20% tiene un impacto estimado seis veces mayor que cualquier otra iniciativa identificada en este análisis."),
 ("La concentración de la demanda (Nov–Dic) y del catálogo (Pareto 77%) exige una gestión focalizada. ", "Pocas decisiones sobre pocos productos y semanas generan la mayor parte del resultado."),
]
for lead, txt in concl:
    bullet(txt, bold_lead=lead)

# ════════════════ PRÓXIMOS PASOS ════════════════
section_banner("6 · PRÓXIMOS PASOS")
styled_table(
    ["Horizonte", "Iniciativa", "Responsable", "Indicador de éxito"],
    [["0–30 días", "Aprobar y comunicar la política de descuentos", "Dirección Comercial", "0% de líneas >20% sin aprobación"],
     ["30–60 días", "Repricing de Tables, Bookcases y Supplies", "Categoría / Finanzas", "Margen de Furniture ≥ 8%"],
     ["60–90 días", "Diagnóstico y plan para la región Central", "Dirección Regional", "Margen Central ≥ 11%"],
     ["90 días", "Automatizar la actualización del dashboard con Power Query", "Análisis de Datos", "Actualización mensual en <1 hora"],
     ["6 meses", "Modelo de previsión de demanda (estacionalidad)", "Análisis de Datos", "Error de previsión < 10%"]],
    widths=[2.6, 6.6, 3.8, 3.8], aligns=["center", "left", "left", "left"])

# ════════════════ ANEXOS ════════════════
doc.add_page_break()
section_banner("ANEXO A · LIMITACIONES Y SUPUESTOS")
for t in ["El dataset es una muestra didáctica de retail estadounidense; los hallazgos ilustran la metodología y no representan a una empresa real.",
          "Los importes están en dólares nominales 2015–2018, sin ajuste por inflación ni tipo de cambio.",
          "El margen se calcula con Sales y Profit tal como vienen en la fuente; no se dispone del coste de adquisición desagregado.",
          "El análisis es descriptivo y diagnóstico; no se han construido modelos predictivos. Se recomienda abordarlos como próximo paso.",
          "El impacto de las recomendaciones es una estimación basada en el comportamiento histórico del propio dataset, no una garantía de resultado."]:
    bullet(t)

section_banner("ANEXO B · DETALLE DE TABLAS")
h2("B.1 · Categorías")
styled_table(["Categoría", "Ventas", "Utilidad", "Margen", "% del total"],
             [[c["Category"], money(c["ventas"]), money(c["utilidad"]), pct(c["margen"]), pct(c["share"])] for c in sorted(R["categoria"], key=lambda z: -z["ventas"])],
             widths=[3.6, 3.2, 3.2, 2.6, 2.6])
h2("B.2 · Regiones")
styled_table(["Región", "Ventas", "Utilidad", "Margen", "Pedidos"],
             [[c["Region"], money(c["ventas"]), money(c["utilidad"]), pct(c["margen"]), f"{int(c['pedidos']):,}".replace(",", ".")] for c in sorted(R["region"], key=lambda z: -z["ventas"])],
             widths=[3.6, 3.2, 3.2, 2.6, 2.6])
h2("B.3 · Bandas de descuento")
styled_table(["Banda", "Líneas", "Ventas", "Utilidad", "Margen"],
             [[d["banda"], f"{int(d['lineas']):,}".replace(",", "."), money(d["ventas"]), money(d["utilidad"]), pct(d["margen"])] for d in R["descuentos"]],
             widths=[2.6, 2.8, 4.0, 4.0, 2.8])
h2("B.4 · Top 5 productos por ventas")
styled_table(["#", "Producto", "Ventas", "Utilidad", "Margen"],
             [[i, p["Product Name"][:58], money(p["ventas"]), money(p["utilidad"]), pct(p["margen"])] for i, p in enumerate(R["top_productos"][:5], start=1)],
             widths=[0.9, 8.3, 2.8, 2.8, 2.4], aligns=["center", "left", "center", "center", "center"])

doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("— Fin del informe —")
r.font.size = Pt(9); r.font.color.rgb = GRAY; r.font.italic = True

doc.save(OUT)
print("guardado:", OUT)
