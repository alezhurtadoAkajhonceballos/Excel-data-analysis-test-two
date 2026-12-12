# Dashboard Comercial · Sample Superstore
### Proyecto profesional de Análisis de Datos · 100 % Microsoft Excel

Análisis completo de **9,994 pedidos** de retail en EE. UU. (2015–2018): limpieza de datos,
análisis exploratorio, KPIs, dashboard ejecutivo e informe con recomendaciones accionables.

---

## Resumen de resultados

| Indicador | Valor |
|---|---|
| Ventas 2015–2018 | $2,297,201 |
| Utilidad | $286,397 |
| Margen global | 12.5% |
| Pedidos únicos | 5,009 |
| Clientes | 793 |
| Ticket promedio | $459 |
| CAGR 2015→2018 | 14.8% |

**Hallazgo principal:** los descuentos superiores al 20 % destruyen rentabilidad
(margen −37 % en las líneas con descuento > 20 %). Impacto potencial de corregirlo: **≈ $132 mil**.

---

## Archivos del proyecto

| Carpeta | Archivo | Descripción |
|---|---|---|
| `01_Datos/` | `Sample_Superstore_raw.csv` | Dataset original (10,800 filas con problemas reales) |
| `01_Datos/` | `Sample_Superstore_limpio.csv` | 9,994 pedidos limpios y calculados |
| `02_Paso_a_Paso/` | `Excel_Paso_a_Paso_Superstore.xlsx` | **Guía de 10 pasos** + 20 demostraciones + figuras + banco de fórmulas |
| `02_Paso_a_Paso/imagenes/` | `demostracion_pasos.png` | Resumen visual de demostraciones |
| `03_Dashboard/` | `Dashboard_Ventas_Superstore.xlsx` | **Libro principal**: Portada, Dashboard, Resumen, Datos, Gráficos nativos, Paso a Paso, Preguntas, Diccionario |
| `03_Dashboard/` | `Vista_previa_Dashboard.png` | Imagen del dashboard |
| `04_Informe/` | `Informe_Ejecutivo_Superstore.docx` | **Informe formal** (11 páginas): metodología, hallazgos, recomendaciones |
| `scripts/` | `prep_data.py`, `charts.py`, `build_workbook.py`, ... | Scripts reproducibles de generación |

---

## El flujo de trabajo (10 pasos)

1. **Comprensión del problema** → 10 preguntas de negocio
2. **Importación ordenada** → CSV con tipos correctos (Power Query)
3. **Auditoría de calidad** → 806 filas basura + 504 duplicados + 11 nulos detectados
4. **Limpieza** → 9,994 pedidos válidos, 0 nulos
5. **Columnas calculadas** → Año, Mes, Trimestre, Días envío, Margen, Banda de descuento
6. **Tabla (Ctrl+T)** → `tblDatos`, fórmulas con referencias estructuradas
7. **Tablas dinámicas** → categoría/región, año/mes, banda de descuento
8. **KPIs** → `SUMAR.SI.CONJUNTO` sobre la hoja Datos
9. **Dashboard** → 1 pantalla · 6 KPIs · 6 gráficos · lecturas ejecutivas
10. **Informe** → situación, hallazgos, recomendaciones con impacto, próximos pasos

---

## Hallazgos clave

- **Crecimiento:** +14.8% anual compuesto; 2018 récord con crecimiento de +20.4%.
- **Descuentos:** a partir del 21 % el margen es negativo; con ≥ 51 % llega a −119 %. Las líneas con descuento > 20 % acumulan $362.8 mil en ventas y −$135.4 mil de utilidad.
- **Categorías:** Technology y Office Supplies dejan 17 %; Furniture solo 2.5 % (Tables pierde $17,725).
- **Regiones:** West lidera (14.9 % margen); Central es la más débil (7.9 %).
- **Estacionalidad:** Nov–Dic = 29.5 % de las ventas.
- **Concentración:** el 20 % de productos genera 77.3 % de las ventas (Pareto).

## Cómo usarlo

1. Abre **`03_Dashboard/Dashboard_Ventas_Superstore.xlsx`** → hoja *Dashboard* (todo el proyecto).
2. La hoja *Paso a Paso* enseña la metodología con fórmulas reales; la hoja *Resumen* es el motor de cálculo.
3. Para aprender el proceso desde cero: **`02_Paso_a_Paso/Excel_Paso_a_Paso_Superstore.xlsx`**.
4. Para leer las conclusiones: **`04_Informe/Informe_Ejecutivo_Superstore.docx`**.

> Los datos son públicos (Kaggle · Sample Superstore) y el análisis se elaboró con fines didácticos
> y de portafolio. Todas las cifras son recalcula­bles desde la hoja *Datos*.
