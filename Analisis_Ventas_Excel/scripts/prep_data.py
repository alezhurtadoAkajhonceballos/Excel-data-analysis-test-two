# -*- coding: utf-8 -*-
"""Paso 0 – Motor analítico: auditoría de calidad, limpieza y cálculo de todas
las cifras que alimentan el Excel (paso a paso, dashboard e informe).
Dataset público: Sample Superstore (pedidos retail EE.UU. 2015-2018)."""
import json
import pandas as pd
import numpy as np

BASE = "/home/user/Analisis_Ventas_Excel"
RAW = f"{BASE}/01_Datos/Sample_Superstore_raw.csv"

df = pd.read_csv(RAW, encoding="utf-8-sig", low_memory=False)
df.columns = [c.strip() for c in df.columns]
report = {"filas_raw": len(df), "columnas_raw": len(df.columns)}

q = {}
# ---------- AUDITORÍA (antes de tocar nada) ----------
df["Order Date"] = pd.to_datetime(df["Order Date"], errors="coerce")
df["Ship Date"] = pd.to_datetime(df["Ship Date"], errors="coerce")
aux = df["Order Date"].isna() | df["Sales"].isna()
q["filas_auxiliares"] = int(aux.sum())          # tabla "Returns" anexada al final
order = df[~aux].copy()
q["duplicados_exactos"] = int(order.duplicated().sum())
q["nulos_por_columna"] = {c: int(order[c].isna().sum()) for c in order.columns if order[c].isna().sum() > 0}
q["ventas_negativas_o_cero"] = int((order["Sales"] <= 0).sum())
q["descuentos_fuera_rango"] = int(((order["Discount"] < 0) | (order["Discount"] > 0.8)).sum())
q["paises"] = sorted(order["Country"].dropna().unique().tolist())
q["categorias"] = sorted(order["Category"].dropna().unique().tolist())
q["regiones"] = sorted(order["Region"].dropna().unique().tolist())
q["segmentos"] = sorted(order["Segment"].dropna().unique().tolist())
q["modos_envio"] = sorted(order["Ship Mode"].dropna().unique().tolist())

# ---------- LIMPIEZA ----------
clean = order.drop_duplicates().copy()          # 1) quitar duplicados exactos
clean["Postal Code"] = clean["Postal Code"].fillna(0).astype(int).astype(str).str.zfill(5)  # 2) nulos
clean = clean[(clean["Sales"] > 0) & (clean["Quantity"] > 0)].copy()   # 3) ventas válidas
clean["DiasEnvio"] = (clean["Ship Date"] - clean["Order Date"]).dt.days # 4) control de envíos

q["fechas_invalidas"] = int(clean["Order Date"].isna().sum())
q["envios_antes_del_pedido"] = int((clean["DiasEnvio"] < 0).sum())
q["filas_limpias"] = len(clean)
q["rango_fechas"] = [clean["Order Date"].min().strftime("%Y-%m-%d"), clean["Order Date"].max().strftime("%Y-%m-%d")]
q["pedidos_unicos"] = int(clean["Order ID"].nunique())
q["clientes_unicos"] = int(clean["Customer ID"].nunique())
q["productos_unicos"] = int(clean["Product ID"].nunique())
q["ciudades"] = int(clean["City"].nunique())
q["estados"] = int(clean["State"].nunique())
q["lineas_por_pedido"] = round(len(clean) / clean["Order ID"].nunique(), 2)

# ---------- COLUMNAS DERIVADAS ----------
MESES = ["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"]
clean["Anio"] = clean["Order Date"].dt.year.astype("int64")
clean["MesN"] = clean["Order Date"].dt.month.astype("int64")
clean["Mes"] = clean["MesN"].map(lambda m: MESES[m-1])
clean["Trimestre"] = "T" + clean["Order Date"].dt.quarter.astype(str)
clean["Margen"] = np.where(clean["Sales"] != 0, clean["Profit"] / clean["Sales"], 0)

def banda(d):
    if d == 0: return "0%"
    if d <= 0.10: return "1-10%"
    if d <= 0.20: return "11-20%"
    if d <= 0.30: return "21-30%"
    if d <= 0.40: return "31-40%"
    if d <= 0.50: return "41-50%"
    return "51%+"
clean["BandaDescuento"] = clean["Discount"].apply(banda)
clean["PedidoUnico"] = (~clean["Order ID"].duplicated()).astype(int)
clean["ClienteUnico"] = (~clean["Customer ID"].duplicated()).astype(int)
report["calidad"] = q

# ---------- MÉTRICAS GENERALES ----------
g = {}
g["ventas"] = float(clean["Sales"].sum())
g["utilidad"] = float(clean["Profit"].sum())
g["margen_global"] = g["utilidad"] / g["ventas"]
g["unidades"] = int(clean["Quantity"].sum())
g["ticket_promedio"] = g["ventas"] / q["pedidos_unicos"]
g["descuento_medio_pond"] = float((clean["Sales"] * clean["Discount"]).sum() / clean["Sales"].sum())
g["dias_envio_medio"] = float(clean["DiasEnvio"].mean())
g["pedidos"] = q["pedidos_unicos"]
g["clientes"] = q["clientes_unicos"]
report["general"] = g

# ---------- AÑO ----------
anual = clean.groupby("Anio").agg(ventas=("Sales","sum"), utilidad=("Profit","sum"),
                                  pedidos=("Order ID","nunique"), unidades=("Quantity","sum"))
anual["margen"] = anual["utilidad"]/anual["ventas"]
anual["ticket"] = anual["ventas"]/anual["pedidos"]
report["anual"] = {int(k): {m: float(v) for m, v in row.items()} for k, row in anual.iterrows()}
yrs = sorted(report["anual"].keys())
y0, y1 = yrs[0], yrs[-1]; n = y1 - y0
report["crecimiento_total"] = float(anual.loc[y1,"ventas"]/anual.loc[y0,"ventas"]-1)
report["yoy_ultimo"] = float(anual.loc[y1,"ventas"]/anual.loc[y1-1,"ventas"]-1)
report["cagr"] = float((anual.loc[y1,"ventas"]/anual.loc[y0,"ventas"])**(1/n)-1)

# ---------- MENSUAL ----------
men = clean.groupby(["Anio","MesN"]).agg(ventas=("Sales","sum"), utilidad=("Profit","sum"),
                                         pedidos=("Order ID","nunique")).reset_index()
men["margen"] = men["utilidad"]/men["ventas"]
report["mensual"] = men.assign(Anio=men["Anio"].astype(int), MesN=men["MesN"].astype(int)).to_dict("records")
serie = clean.set_index("Order Date")["Sales"].resample("ME").sum()
report["mes_mas_alto"] = {"mes": serie.idxmax().strftime("%Y-%m"), "ventas": float(serie.max())}
report["mes_mas_bajo"] = {"mes": serie.idxmin().strftime("%Y-%m"), "ventas": float(serie.min())}
report["share_nov_dic"] = float(clean[clean["MesN"].isin([11,12])]["Sales"].sum()/clean["Sales"].sum())
estacional = clean.groupby("MesN")["Sales"].sum()
report["mejores_meses_prom"] = [MESES[i-1] for i in estacional.nlargest(3).index.tolist()]

# ---------- DIMENSIONES ----------
cat = clean.groupby("Category").agg(ventas=("Sales","sum"), utilidad=("Profit","sum"),
                                    pedidos=("Order ID","nunique"), unidades=("Quantity","sum"))
cat["margen"] = cat["utilidad"]/cat["ventas"]; cat["share"] = cat["ventas"]/g["ventas"]
report["categoria"] = cat.reset_index().to_dict("records")

sub = clean.groupby(["Category","Sub-Category"]).agg(ventas=("Sales","sum"), utilidad=("Profit","sum"))
sub["margen"] = sub["utilidad"]/sub["ventas"]
report["subcategoria"] = sub.reset_index().sort_values("ventas", ascending=False).to_dict("records")
report["subcategoria_perdida"] = sub[sub["utilidad"]<0].sort_values("utilidad").reset_index().to_dict("records")

reg = clean.groupby("Region").agg(ventas=("Sales","sum"), utilidad=("Profit","sum"), pedidos=("Order ID","nunique"))
reg["margen"] = reg["utilidad"]/reg["ventas"]; reg["share"] = reg["ventas"]/g["ventas"]
report["region"] = reg.reset_index().to_dict("records")
est = clean.groupby("State").agg(ventas=("Sales","sum"), utilidad=("Profit","sum"))
est["margen"] = est["utilidad"]/est["ventas"]
report["top_estados"] = est.sort_values("ventas", ascending=False).head(10).reset_index().to_dict("records")

seg = clean.groupby("Segment").agg(ventas=("Sales","sum"), utilidad=("Profit","sum"), pedidos=("Order ID","nunique"))
seg["margen"] = seg["utilidad"]/seg["ventas"]; seg["share"] = seg["ventas"]/g["ventas"]
report["segmento"] = seg.reset_index().to_dict("records")

env = clean.groupby("Ship Mode").agg(ventas=("Sales","sum"), pedidos=("Order ID","nunique"), dias=("DiasEnvio","mean")).reset_index()
env["share"] = env["ventas"]/g["ventas"]
report["envio"] = env.to_dict("records")

# ---------- DESCUENTOS ----------
ORD = ["0%","1-10%","11-20%","21-30%","31-40%","41-50%","51%+"]
bd = clean.groupby("BandaDescuento").agg(ventas=("Sales","sum"), utilidad=("Profit","sum"), lineas=("Sales","count")).reindex(ORD).fillna(0)
bd["margen"] = np.where(bd["ventas"]>0, bd["utilidad"]/bd["ventas"], 0)
bd["share_lineas"] = bd["lineas"]/len(clean)
report["descuentos"] = bd.reset_index().rename(columns={"BandaDescuento":"banda"}).to_dict("records")
perd = clean[clean["Profit"]<0]
report["lineas_con_perdida"] = int(len(perd))
report["ventas_con_perdida"] = float(perd["Sales"].sum())
report["share_ventas_perdida"] = float(perd["Sales"].sum()/g["ventas"])
report["margen_desc_bajo"] = float(clean[clean["Discount"]<=0.30]["Profit"].sum()/clean[clean["Discount"]<=0.30]["Sales"].sum())
report["margen_desc_alto"] = float(clean[clean["Discount"]>0.30]["Profit"].sum()/clean[clean["Discount"]>0.30]["Sales"].sum())
report["descuento_punto_equilibrio"] = None
for umbral in [0.1,0.2,0.3,0.35,0.4,0.45,0.5]:
    m = clean[clean["Discount"]>=umbral]["Profit"].sum()/clean[clean["Discount"]>=umbral]["Sales"].sum()
    if m < 0:
        report["descuento_punto_equilibrio"] = umbral; break

# ---------- TOP PRODUCTOS / CLIENTES ----------
prod = clean.groupby(["Product ID","Product Name","Category"]).agg(ventas=("Sales","sum"), utilidad=("Profit","sum"), unidades=("Quantity","sum"))
prod["margen"] = prod["utilidad"]/prod["ventas"]
report["top_productos"] = prod.reset_index().sort_values("ventas", ascending=False).head(10).to_dict("records")
rank = prod.reset_index().sort_values("ventas", ascending=False)
rank["Rank"] = range(1, len(rank)+1)
report["ranking_productos"] = rank.head(20)[["Rank","Product Name","Category","ventas","utilidad","margen"]].to_dict("records")
rep = clean.groupby(["Product ID","Product Name"]).agg(ventas=("Sales","sum"), utilidad=("Profit","sum"))
rep["margen"] = rep["utilidad"]/rep["ventas"]
report["productos_perdida_top"] = rep[rep["utilidad"]<0].sort_values("utilidad").head(10).reset_index().to_dict("records")

cl = clean.groupby(["Customer ID","Customer Name","Segment"]).agg(ventas=("Sales","sum"), utilidad=("Profit","sum"), pedidos=("Order ID","nunique"))
cl["margen"] = cl["utilidad"]/cl["ventas"]
report["top_clientes"] = cl.reset_index().sort_values("ventas", ascending=False).head(10).to_dict("records")

p = prod.sort_values("ventas", ascending=False)["ventas"].cumsum()/prod["ventas"].sum()
n20 = max(1, int(round(len(p)*0.20)))
report["pareto_20pct_productos"] = float(p.iloc[n20-1])
clientes_ord = cl.sort_values("ventas", ascending=False)
report["top10_clientes_share"] = float(clientes_ord.head(int(0.1*len(clientes_ord)))["ventas"].sum()/g["ventas"])

# ---------- GUARDAR ----------
ren = {"Order ID":"ID Pedido","Order Date":"Fecha Pedido","Ship Date":"Fecha Envio","Ship Mode":"Modo Envio",
       "Customer ID":"ID Cliente","Customer Name":"Cliente","Segment":"Segmento","Country":"Pais","City":"Ciudad",
       "State":"Estado","Postal Code":"Codigo Postal","Region":"Region","Product ID":"ID Producto","Category":"Categoria",
       "Sub-Category":"Subcategoria","Product Name":"Producto","Sales":"Ventas","Quantity":"Cantidad",
       "Discount":"Descuento","Profit":"Utilidad","DiasEnvio":"Dias Envio","Anio":"Anio","MesN":"Mes N",
       "Mes":"Mes","Trimestre":"Trimestre","Margen":"Margen","BandaDescuento":"Banda Descuento",
       "PedidoUnico":"Pedido Unico","ClienteUnico":"Cliente Unico","Row ID":"Fila ID"}
out = clean.rename(columns=ren).drop(columns=["Row ID"], errors="ignore")
colorder = ["ID Pedido","Fecha Pedido","Fecha Envio","Modo Envio","ID Cliente","Cliente","Segmento","Pais","Ciudad",
            "Estado","Codigo Postal","Region","ID Producto","Categoria","Subcategoria","Producto","Ventas","Cantidad",
            "Descuento","Utilidad","Dias Envio","Anio","Mes N","Mes","Trimestre","Margen","Banda Descuento",
            "Pedido Unico","Cliente Unico"]
out = out[colorder]
out["Fecha Pedido"] = out["Fecha Pedido"].dt.strftime("%Y-%m-%d")
out["Fecha Envio"] = out["Fecha Envio"].dt.strftime("%Y-%m-%d")
out["Margen"] = out["Margen"].round(4)
out.to_csv(f"{BASE}/01_Datos/Sample_Superstore_limpio.csv", index=False, encoding="utf-8-sig")

with open(f"{BASE}/scripts/figures.json","w",encoding="utf-8") as f:
    json.dump(report, f, ensure_ascii=False, indent=1, default=float)

print("Raw:", report["filas_raw"], "| auxiliares:", q["filas_auxiliares"], "| dupes:", q["duplicados_exactos"], "-> limpias:", q["filas_limpias"])
print("Nulos col:", q["nulos_por_columna"])
print("Pedidos:", q["pedidos_unicos"], "| Clientes:", q["clientes_unicos"], "| Productos:", q["productos_unicos"])
print("Ventas: %.0f | Utilidad: %.0f | Margen: %.1f%%" % (g["ventas"], g["utilidad"], 100*g["margen_global"]))
print("Anual:", {k: round(v["ventas"]) for k,v in report["anual"].items()})
print("CAGR %.1f%% | YoY ult %.1f%% | NovDic %.1f%%" % (100*report["cagr"], 100*report["yoy_ultimo"], 100*report["share_nov_dic"]))
print("Pareto20 %.1f%% | perdidas %d lineas (%.1f%% ventas)" % (100*report["pareto_20pct_productos"], report["lineas_con_perdida"], 100*report["share_ventas_perdida"]))
print("Margen d<=30: %.1f%% | d>30: %.1f%% | breakeven: %s" % (100*report["margen_desc_bajo"], 100*report["margen_desc_alto"], report["descuento_punto_equilibrio"]))
print("Meses top:", report["mejores_meses_prom"], "| max:", report["mes_mas_alto"]["mes"])
print("Categorias:", [(c["Category"], round(c["ventas"])) for c in report["categoria"]])
print("Regiones:", [(c["Region"], round(c["ventas"])) for c in report["region"]])
print("Envios antes pedido:", q["envios_antes_del_pedido"], "| top10 clientes share: %.1f%%" % (100*report["top10_clientes_share"]))
