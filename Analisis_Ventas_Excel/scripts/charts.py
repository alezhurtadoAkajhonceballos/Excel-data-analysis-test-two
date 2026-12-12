# -*- coding: utf-8 -*-
"""Genera los gráficos del proyecto (PNG, alta resolución, estilo corporativo).
Salidas -> scripts/assets/*.png  (luego se copian a cada carpeta)."""
import json, os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np

BASE = "/home/user/Analisis_Ventas_Excel"
OUT = f"{BASE}/scripts/assets"
os.makedirs(OUT, exist_ok=True)
R = json.load(open(f"{BASE}/scripts/figures.json", encoding="utf-8"))

NAVY = "#1F3864"; BLUE = "#2E75B6"; TEAL = "#0E7C86"; GOLD = "#B7791F"
RED = "#C0392B"; GREEN = "#1E8449"; GRAY = "#6B7280"; LGRAY = "#D9DEE8"
PAL = [NAVY, BLUE, TEAL, GOLD, "#5B4B8A", "#A85232"]

plt.rcParams.update({
    "font.family": "Liberation Sans",
    "axes.edgecolor": LGRAY, "axes.linewidth": 0.8,
    "axes.labelcolor": GRAY, "xtick.color": GRAY, "ytick.color": GRAY,
    "axes.titlecolor": NAVY, "figure.facecolor": "white",
    "axes.grid": True, "grid.color": "#E8ECF3", "grid.linewidth": 0.8,
    "axes.axisbelow": True,
})

def km(v):  # formato $K / $M
    if abs(v) >= 1e6: return f"${v/1e6:.2f}M"
    if abs(v) >= 1e3: return f"${v/1e3:.0f}K"
    return f"${v:.0f}"

def style(ax, title=None, sub=None, yfmt=km):
    for s in ("top", "right"): ax.spines[s].set_visible(False)
    if title:
        ax.set_title(title, fontsize=12.5, fontweight="bold", loc="left", pad=24)
    if sub:
        ax.text(0, 1.008, sub, transform=ax.transAxes, fontsize=8.6, color=GRAY, va="bottom")
    if yfmt: ax.yaxis.set_major_formatter(mtick.FuncFormatter(lambda v, p: yfmt(v)))
    ax.tick_params(labelsize=9)

def save(fig, name):
    p = f"{OUT}/{name}.png"
    fig.savefig(p, dpi=160, bbox_inches="tight", facecolor="white", pad_inches=0.18)
    plt.close(fig)
    print("ok", name)
    return p

# 1 ▸ Ventas anuales + margen -------------------------------------------------
def chart_anual(name="chart_anual", figsize=(6.6, 4.0)):
    an = R["anual"]; yrs = sorted(an.keys(), key=int)
    v = [an[y]["ventas"] for y in yrs]; m = [an[y]["margen"]*100 for y in yrs]
    fig, ax = plt.subplots(figsize=figsize)
    bars = ax.bar([str(y) for y in yrs], v, width=0.55, color=[LGRAY, "#9FB3D1", BLUE, NAVY], zorder=3)
    for b, val in zip(bars, v):
        ax.text(b.get_x()+b.get_width()/2, val*1.015, km(val), ha="center", va="bottom",
                fontsize=9, color=NAVY, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot([str(y) for y in yrs], m, color=TEAL, marker="o", lw=2.2, ms=5, zorder=4)
    for x, val in zip(range(len(yrs)), m):
        ax2.annotate(f"{val:.1f}%", (x, val), textcoords="offset points", xytext=(0, 9),
                     ha="center", fontsize=8.5, color=TEAL, fontweight="bold")
    ax2.set_ylim(0, max(m)*1.5); ax2.set_yticks([]); ax2.grid(False)
    for x, val in zip(range(len(yrs)), m):
        pass
    for s in ("top", "right"): ax2.spines[s].set_visible(False)
    style(ax, "Ventas por año y margen", "Barras: ventas ($) · Línea: margen (%)")
    save(fig, name)

# 2 ▸ Tendencia mensual multi-año --------------------------------------------
def chart_mensual(name="chart_mensual", figsize=(7.4, 4.0)):
    MESES = ["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"]
    fig, ax = plt.subplots(figsize=figsize)
    colors = {2015: "#B8C2D4", 2016: "#8FA9CC", 2017: BLUE, 2018: NAVY}
    for y in sorted({m["Anio"] for m in R["mensual"]}):
        rows = sorted([m for m in R["mensual"] if m["Anio"] == y], key=lambda d: d["MesN"])
        ax.plot(MESES, [r["ventas"] for r in rows], color=colors.get(y, GRAY),
                lw=3 if y == 2018 else 1.7, marker="o" if y == 2018 else None,
                ms=4, label=str(y))
    ax.axvspan(9.5, 11.5, color="#FFF3D6", zorder=0)
    ax.text(10.5, ax.get_ylim()[1]*0.02, "temporada\nNov–Dic", ha="center", fontsize=8, color=GOLD)
    style(ax, "Ventas mensuales por año", "Nov–Dic concentra ~29.5% de las ventas")
    ax.legend(frameon=False, fontsize=9, ncol=4, loc="upper left")
    save(fig, name)

# 3 ▸ Categoría: ventas vs utilidad -----------------------------------------
def chart_categoria(name="chart_categoria", figsize=(6.6, 4.0)):
    cats = sorted(R["categoria"], key=lambda c: -c["ventas"])
    names = [c["Category"] for c in cats]
    v = [c["ventas"] for c in cats]; u = [c["utilidad"] for c in cats]
    m = [c["margen"]*100 for c in cats]
    fig, ax = plt.subplots(figsize=figsize)
    x = np.arange(len(names)); w = 0.36
    b1 = ax.bar(x-w/2, v, w, color=NAVY, label="Ventas", zorder=3)
    b2 = ax.bar(x+w/2, u, w, color=TEAL, label="Utilidad", zorder=3)
    for xi, vi, mi in zip(x, v, m):
        ax.text(xi-w/2, vi*1.02, km(vi), ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(xi+w/2, max(u)*1.02+2e4*0, "", ha="center")
    for xi, ui in zip(x, u):
        ax.text(xi+w/2, ui+1.2e4, km(ui), ha="center", fontsize=8, color=TEAL, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(names, fontsize=9)
    cats_ = {c["Category"]: c for c in R["categoria"]}
    sub2 = "Margen: " + " · ".join(f'{k} {c["margen"]*100:.1f}%' for k, c in cats_.items())
    style(ax, "Ventas y utilidad por categoría", sub2)
    ax.legend(frameon=False, fontsize=9, loc="upper right")
    ax.set_ylim(0, max(v)*1.22)
    save(fig, name)

# 4 ▸ Región ----------------------------------------------------------------
def chart_region(name="chart_region", figsize=(6.6, 4.0)):
    regs = sorted(R["region"], key=lambda c: c["ventas"])
    names = [c["Region"] for c in regs]; v = [c["ventas"] for c in regs]; m = [c["margen"]*100 for c in regs]
    fig, ax = plt.subplots(figsize=figsize)
    cols = [RED if mi < 9 else (GOLD if mi < 12 else TEAL) for mi in m]
    bars = ax.barh(names, v, height=0.55, color=[NAVY if n != "Central" else "#7C93B8" for n in names], zorder=3)
    for b, val, mi in zip(bars, v, m):
        ax.text(val+8e3, b.get_y()+b.get_height()/2, f"{km(val)}  ·  margen {mi:.1f}%",
                va="center", fontsize=9, color=NAVY)
    style(ax, "Ventas por región", "West y East lideran; Central el margen más bajo (7.9%)", yfmt=None)
    ax.set_xlim(0, max(v)*1.38)
    ax.xaxis.set_major_formatter(mtick.FuncFormatter(lambda v_, p: km(v_)))
    save(fig, name)

# 5 ▸ Descuento vs margen (insight clave) ------------------------------------
def chart_descuento(name="chart_descuento", figsize=(6.6, 4.0)):
    ds = R["descuentos"]
    bands = [d["banda"] for d in ds]; marg = [d["margen"]*100 for d in ds]
    fig, ax = plt.subplots(figsize=figsize)
    cols = [GREEN if v > 0 else RED for v in marg]
    bars = ax.bar(bands, marg, width=0.6, color=cols, zorder=3)
    ax.axhline(0, color="#333", lw=1)
    for b, val in zip(bars, marg):
        off = 2.5 if val >= 0 else -5.5
        ax.text(b.get_x()+b.get_width()/2, val+off, f"{val:.0f}%", ha="center",
                fontsize=8.5, color=GREEN if val > 0 else RED, fontweight="bold")
    style(ax, "Margen según banda de descuento", "A partir de 21% de descuento el margen se vuelve negativo",
          yfmt=lambda v, p=None: f"{v:.0f}%")
    ax.set_ylim(min(marg)*1.35, max(marg)*1.4)
    save(fig, name)

# 6 ▸ Top productos ----------------------------------------------------------
def short(s, n=30):
    return s if len(s) <= n else s[:n-1] + "…"
def chart_top_productos(name="chart_top_productos", figsize=(7.2, 4.3)):
    tops = list(reversed(R["top_productos"]))
    names = [short(p["Product Name"], 34) for p in tops]
    v = [p["ventas"] for p in tops]
    fig, ax = plt.subplots(figsize=figsize)
    shades = ["#1F3864", "#24406F", "#2A4A7C", "#305488", "#365E94", "#3C68A0", "#4272AC", "#4A7CB6", "#5286BE", "#5B90C6"]
    bars = ax.barh(names, v, height=0.62, color=shades[:len(v)], zorder=3)
    for b, val in zip(bars, v):
        ax.text(val+3e3, b.get_y()+b.get_height()/2, km(val), va="center", fontsize=8, color=NAVY)
    top1 = R["top_productos"][0]
    style(ax, "Top 10 productos por ventas", f'El #1 ({short(top1["Product Name"], 22)}) vendió {km(top1["ventas"])}', yfmt=None)
    ax.xaxis.set_major_formatter(mtick.FuncFormatter(lambda v_, p: km(v_)))
    ax.tick_params(axis="y", labelsize=8)
    ax.set_xlim(0, max(v)*1.18)
    save(fig, name)

# 7 ▸ Segmento (dona) -------------------------------------------------------
def chart_segmento(name="chart_segmento", figsize=(5.2, 4.0)):
    segs = sorted(R["segmento"], key=lambda c: -c["ventas"])
    names = [s["Segment"] for s in segs]; v = [s["ventas"] for s in segs]
    fig, ax = plt.subplots(figsize=figsize)
    wedges, _ = ax.pie(v, colors=[NAVY, BLUE, TEAL], startangle=90,
                       wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2))
    total = sum(v)
    for w, n, val in zip(wedges, names, v):
        ang = (w.theta2 + w.theta1) / 2
        xx, yy = np.cos(np.deg2rad(ang))*1.22, np.sin(np.deg2rad(ang))*1.22
        ax.text(xx, yy, f"{n}\n{val/total*100:.1f}%", ha="center", va="center",
                fontsize=9, color=NAVY, fontweight="bold")
    ax.text(0, 0.12, "Consumer", ha="center", fontsize=8.5, color=GRAY)
    ax.text(0, -0.10, f"{v[0]/sum(v)*100:.1f}%", ha="center", fontsize=13, fontweight="bold", color=NAVY)
    ax.set_title("Mix de ventas por segmento", fontsize=12.5, fontweight="bold", color=NAVY, loc="left", pad=12)
    save(fig, name)

# 8 ▸ Pareto productos ------------------------------------------------------
def chart_pareto(name="chart_pareto", figsize=(7.2, 4.2)):
    prods = sorted(R["subcategoria"], key=lambda c: -c["ventas"])  # subcategorías como proxy legible
    names = [p["Sub-Category"] for p in prods]; v = [p["ventas"] for p in prods]
    cum = np.cumsum(v)/sum(v)*100
    fig, ax = plt.subplots(figsize=figsize)
    bars = ax.bar(names, v, width=0.62, color=BLUE, zorder=3)
    bars[0].set_color(NAVY)
    ax.set_xticks(range(len(names)))
    ax.set_xticklabels(names, rotation=55, ha="right", fontsize=8)
    ax2 = ax.twinx()
    ax2.plot(names, cum, color=GOLD, marker="o", ms=3.5, lw=2, zorder=4)
    ax2.axhline(80, color=RED, ls="--", lw=1.2)
    ax2.text(len(names)-0.6, 82, "80%", color=RED, fontsize=8.5, ha="right")
    ax2.set_ylim(0, 108); ax2.set_yticks([0, 20, 40, 60, 80, 100])
    ax2.yaxis.set_major_formatter(mtick.FuncFormatter(lambda v_, p: f"{v_:.0f}%"))
    for s in ("top",):
        ax2.spines[s].set_visible(False)
    style(ax, "Pareto por subcategoría", "Top 20% de productos genera 77% de las ventas", yfmt=km)
    save(fig, name)

# 9 ▸ Dashboard completo (replica visual para portada / informe) ------------
def dashboard(name="dashboard_preview", figsize=(16.2, 10.2)):
    fig = plt.figure(figsize=figsize, facecolor="#EEF2F8")
    # header
    axh = fig.add_axes([0.0, 0.905, 1.0, 0.095])
    axh.set_facecolor(NAVY); axh.set_xticks([]); axh.set_yticks([])
    for s in axh.spines.values(): s.set_visible(False)
    axh.text(0.018, 0.72, "DASHBOARD COMERCIAL", color="white", fontsize=21, fontweight="bold")
    axh.text(0.018, 0.36, "Sample Superstore · Ventas y rentabilidad 2015 – 2018 · 9,994 pedidos · 793 clientes",
             color="#B9C6DE", fontsize=10.5)
    axh.text(0.982, 0.72, "Área de Análisis de Datos", color="#B9C6DE", fontsize=9.5, ha="right")
    axh.text(0.982, 0.38, "Actualización: diciembre de 2026 · Elaborado en Microsoft Excel", color="#8FA3C8", fontsize=8.5, ha="right")

    # KPI cards
    g = R["general"]
    kpis = [
        ("VENTAS TOTALES", f"${g['ventas']/1e6:.2f}M", "+20.4% vs 2017", NAVY),
        ("UTILIDAD", f"${g['utilidad']/1e3:.1f}K", "margen 12.5%", BLUE),
        ("MARGEN PROMEDIO", "12.5%", "antes de descuentos: 29.5%", TEAL),
        ("PEDIDOS", f"{g['pedidos']:,}", "5,009 · ticket $459", GOLD),
        ("CLIENTES", "793", "top 10% = 30.6% ventas", "#5B4B8A"),
        ("CRECIMIENTO CAGR", "14.8%", "2015 → 2018", GREEN),
    ]
    w = 0.147; gap = 0.0136; x0 = 0.018
    for i, (lab, val, sub, col) in enumerate(kpis):
        x = x0 + i*(w+gap)
        axk = fig.add_axes([x, 0.762, w, 0.118])
        axk.set_facecolor(col)
        axk.set_xticks([]); axk.set_yticks([])
        for s in axk.spines.values():
            s.set_visible(True); s.set_color("white"); s.set_linewidth(0)
        axk.text(0.07, 0.84, lab, color="white", alpha=0.85, fontsize=8.2, fontweight="bold")
        axk.text(0.07, 0.47, val, color="white", fontsize=17, fontweight="bold")
        axk.text(0.07, 0.13, sub, color="white", alpha=0.75, fontsize=7.6)

    # charts grid
    charts = ["chart_anual", "chart_mensual", "chart_categoria",
              "chart_region", "chart_descuento", "chart_top_productos"]
    pos = [(0.018, 0.505, 0.315, 0.232), (0.342, 0.505, 0.322, 0.232), (0.673, 0.505, 0.309, 0.232),
           (0.018, 0.245, 0.315, 0.232), (0.342, 0.245, 0.322, 0.232), (0.673, 0.245, 0.309, 0.232)]
    for ch, (x, y, ww, hh) in zip(charts, pos):
        axc = fig.add_axes([x, y, ww, hh])
        img = plt.imread(f"{OUT}/{ch}.png")
        axc.imshow(img); axc.axis("off")

    # insight band
    axi = fig.add_axes([0.018, 0.028, 0.964, 0.19])
    axi.set_facecolor(NAVY); axi.set_xticks([]); axi.set_yticks([])
    for s in axi.spines.values(): s.set_visible(False)
    axi.text(0.012, 0.84, "LECTURA EJECUTIVA", color="#D9A441", fontsize=10.5, fontweight="bold")
    an = R["anual"]; y15, y16, y17, y18 = an["2015"]["ventas"], an["2016"]["ventas"], an["2017"]["ventas"], an["2018"]["ventas"]
    d16 = (y16/y15-1)*100; d17 = (y17/y16-1)*100; d18 = (y18/y17-1)*100
    lines = [
        f"1. Tras una leve caída en 2016 ({d16:+.1f}%), la facturación aceleró: {d17:+.1f}% en 2017 y {d18:+.1f}% en 2018 (CAGR 14.8%).",
        "2. Technology y Office Supplies aportan márgenes de 17%; Furniture solo 2.5% por la subcategoría Tables (−$17.7K).",
        "3. Descuentos >20% destruyen rentabilidad: las líneas con descuento ≥41% pierden entre 36% y 119% por dólar vendido.",
        "4. Nov–Dic concentra 29.5% de las ventas; y el 20% de los productos genera 77% de las ventas (Pareto).",
        "5. Central es la región más débil (margen 7.9% vs 14.9% de West); 1,871 líneas se vendieron con pérdida.",
    ]
    for i, ln in enumerate(lines):
        axi.text(0.012, 0.70 - i*0.152, ln, color="white", fontsize=9.1)
    axi.text(0.988, 0.10, "Fuente: Sample Superstore (Kaggle) · elaboración propia", color="#8FA3C8",
             fontsize=7.8, ha="right")
    p = f"{OUT}/{name}.png"
    fig.savefig(p, dpi=150, facecolor="#EEF2F8")
    plt.close(fig); print("ok", name); return p

if __name__ == "__main__":
    chart_anual(); chart_mensual(); chart_categoria(); chart_region()
    chart_descuento(); chart_top_productos(); chart_segmento(); chart_pareto()
    dashboard()
