# -*- coding: utf-8 -*-
"""Genera CEZ_Entregable3_Excel_Auditable.xlsx a partir del Excel de la segunda entrega.

Todas las operaciones calculables son fórmulas de Excel. Los datos históricos
(Cal-23, Cal-24, EUR/CZK, spot, futuros front-year) y las cifras publicadas por ČEZ
se guardan como valores observados.
"""
import re, sys, datetime as dt
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Border, Side, Alignment
from openpyxl.chart import ScatterChart, BarChart, LineChart, Reference, Series
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.drawing.line import LineProperties
from openpyxl.utils import get_column_letter as COL

W = sys.argv[1]            # carpeta de trabajo con csv
SRC = sys.argv[2]          # Excel de la entrega 2
OUT = sys.argv[3]          # salida

# ------------------------------------------------------------------ estilos
F_T = Font(name="Calibri", size=13, bold=True)
F_B = Font(name="Calibri", size=11, bold=True)
F_N = Font(name="Calibri", size=11)
F_I = Font(name="Calibri", size=10, italic=True)
thin, med = Side(style="thin"), Side(style="medium")
N2 = r'#,##0.00;\(#,##0.00\);"-"'
N1 = r'#,##0.0;\(#,##0.0\);"-"'
N0 = r'#,##0;\(#,##0\);"-"'
N3 = r'#,##0.000;\(#,##0.000\);"-"'
N4 = '0.0000'
P1 = r'0.0%;\-0.0%;0.0%'
P2 = r'0.00%;\-0.00%;0.00%'
DF = r'dd\-mmm\-yyyy'
WRAP = Alignment(wrap_text=True, vertical="top")


def put(ws, addr, v, fmt=None, bold=False, wrap=False, italic=False):
    c = ws[addr]
    c.value = v
    c.font = F_B if bold else (F_I if italic else F_N)
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(wrap_text=wrap, vertical="center")
    return c


def title(ws, t, sub=None):
    ws["A1"].value = t
    ws["A1"].font = F_T
    if sub:
        ws["A2"].value = sub
        ws["A2"].font = F_I


def section(ws, row, text, c1=1, c2=6):
    for c in range(c1, c2 + 1):
        ws.cell(row, c).border = Border(bottom=thin)
    cell = ws.cell(row, c1)
    cell.value = text
    cell.font = F_B


def header(ws, row, labels, c1=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row, c1 + i)
        c.value = lab
        c.font = F_B
        c.border = Border(bottom=med)
        c.alignment = Alignment(wrap_text=True, vertical="bottom")


def widths(ws, d):
    for k, v in d.items():
        ws.column_dimensions[k].width = v


# ------------------------------------------------------------------ datos
cal = pd.read_csv(f"{W}/cal23.csv", parse_dates=["fecha"])
fx = pd.read_csv(f"{W}/fx.csv", parse_dates=["fecha"])
fx = fx[(fx.fecha >= "2022-01-03") & (fx.fecha <= "2023-03-31")].reset_index(drop=True)
spot = pd.read_csv(f"{W}/spot_daily.csv", parse_dates=["fecha"])
fy = pd.read_csv(f"{W}/frontyear.csv", parse_dates=["fecha"])

n = len(cal)
R0, R1 = 5, 5 + n - 1           # filas diarias (DATOS_REALES, BACKTEST, VOLATILIDAD, LIQUIDEZ)

# ------------------------------------------------------------------ libro base (E2)
wb = openpyxl.load_workbook(SRC)
KEEP = ["PARAMETROS", "DATOS_MERCADO", "EXPOSICION", "BLACK76", "COBERTURA", "ESCENARIOS", "LIQUIDEZ"]
for s in list(wb.sheetnames):
    if s not in KEEP:
        del wb[s]
pat = re.compile(r"(?<![A-Za-z0-9_'])(" + "|".join(KEEP) + r")!")
for s in KEEP:
    ws = wb[s]
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                c.value = pat.sub(r"E2_\1!", c.value)
    for dv in ws.data_validations.dataValidation:
        if dv.formula1:
            dv.formula1 = pat.sub(r"E2_\1!", dv.formula1)
for s in KEEP:
    wb[s].title = "E2_" + s
    wb["E2_" + s].sheet_properties.tabColor = "808080"

NEW = ["README", "PARAMETROS", "DATOS_REALES", "CONTEXTO", "EXPOSICION", "BACKTEST", "COBERTURAS", "VOLATILIDAD",
       "LIQUIDEZ", "CEZ_REAL", "COMPARACION", "GRAFICOS", "FUENTES", "CONTROL"]
for i, s in enumerate(NEW):
    wb.create_sheet(s, i)

# =====================================================================================
# PARAMETROS
# =====================================================================================
ws = wb["PARAMETROS"]
title(ws, "Parámetros de la tercera entrega: decisión original (sin cambios) y supuestos de la evaluación posterior",
      "Columna F: O = observado; E = estimación o cálculo propio; S = supuesto. La sección A solo enlaza las hojas E2_ (copia íntegra de la segunda entrega).")
header(ws, 3, ["Concepto", "Valor", "Unidad", "Fuente / justificación", "Enlace", "Clase"])
P = {}
rows = [
    ("sec", "A. Decisión del 23-feb-2022 (enlazada a la segunda entrega; no se modifica)"),
    ("t0", "Fecha de decisión", "=E2_PARAMETROS!$B$5", DF, "fecha", "E2_PARAMETROS!B5.", "", "O"),
    ("F0", "Precio del Cal-23 en la decisión (F0)", "=E2_PARAMETROS!$B$6", N2, "EUR/MWh", "E2_PARAMETROS!B6 (Energy-Charts, fuente original EEX).", "", "O"),
    ("F24_0", "Precio del Cal-24 en la decisión", "=E2_PARAMETROS!$B$7", N2, "EUR/MWh", "E2_PARAMETROS!B7.", "", "O"),
    ("K", "Strike de la call (K)", "=E2_PARAMETROS!$B$17", N2, "EUR/MWh", "ATM: K = F0.", "", "S"),
    ("T", "Tiempo al vencimiento de la valoración original (T)", "=E2_PARAMETROS!$B$18", N2, "años", "Supuesto de la segunda entrega.", "", "S"),
    ("venc0", "Vencimiento implícito original", "=E2_PARAMETROS!$B$19", DF, "fecha", "Fecha de decisión + T × 365 días (12-dic-2022).", "", "S"),
    ("r", "Tasa de descuento r (continua)", "=E2_PARAMETROS!$B$20", P2, "anual", "Bundesbank, bono cupón cero dic-2022 (E2).", "", "E"),
    ("s0", "Volatilidad de la decisión (σ principal)", "=E2_PARAMETROS!$B$24", P2, "anual", "Histórica del Cal-23 hasta el corte (E2).", "", "E"),
    ("c0", "Prima teórica de la call (Black-76)", "=E2_BLACK76!$B$37", N3, "EUR/MWh", "E2_BLACK76!B37.", "", "E"),
    ("be", "Punto de equilibrio de la call (K + prima)", "=B8+B13", N2, "EUR/MWh", "K + c0.", "", "E"),
    ("fx0", "Tipo de cambio en la decisión", "=E2_PARAMETROS!$B$9", N3, "CZK por EUR", "ČNB, fixing del 23-feb-2022.", "", "O"),
    ("Qh", "Ventas a plazo 2023 (capa financiera corta, Qh)", "=E2_PARAMETROS!$B$32", N2, "TWh", "ČEZ, 3T 2021 (última información pública antes del corte).", "", "O"),
    ("Ks", "Precio pactado de las ventas 2023", "=E2_PARAMETROS!$B$33", N2, "EUR/MWh", "Ídem.", "", "O"),
    ("QT", "Generación esperada 2023 (QT)", "=E2_PARAMETROS!$B$31", N2, "TWh", "Punto medio de 44 a 47 TWh (E2).", "", "E"),
    ("Q24", "Ventas a plazo 2024", "=E2_PARAMETROS!$B$36", N2, "TWh", "ČEZ, 3T 2021.", "", "O"),
    ("Ks24", "Precio pactado de las ventas 2024", "=E2_PARAMETROS!$B$37", N2, "EUR/MWh", "ČEZ, 3T 2021.", "", "O"),
    ("h", "Razón de cobertura h", "=E2_PARAMETROS!$B$46", N2, "MWh por MWh", "E2.", "", "S"),
    ("liq", "Liquidez de referencia (efectivo + líneas no dispuestas, 30-sep-2021)", "=E2_PARAMETROS!$B$53", N0, "CZK mill.", "E2_PARAMETROS!B53.", "", "O"),
    ("repo", "Tasa repo del ČNB (costo de financiar la prima)", "=E2_PARAMETROS!$B$67", P2, "anual", "Vigente al corte (E2). Se mantiene: evaluación con la información de la decisión.", "", "O"),
    ("mwh", "MWh por TWh", "=E2_PARAMETROS!$B$13", N0, "MWh/TWh", "Definición.", "", "O"),
    ("mwhc", "MWh por contrato anual (1 MW × 8.760 h)", "=E2_PARAMETROS!$B$12", N0, "MWh", "EEX.", "", "O"),
    ("dh", "Días hábiles por año", "=E2_PARAMETROS!$B$14", N0, "días", "Convención del curso.", "", "S"),
    ("lvlrec", "Nivel recomendado en la segunda entrega", "=E2_PARAMETROS!$B$45", P1, "fracción", "E2_PARAMETROS!B45.", "", "S"),
    ("shock", "Choque máximo de la segunda entrega", "=E2_PARAMETROS!$B$60", P1, "fracción de F0", "±10 %, ±20 % y ±30 %.", "", "S"),
    ("sec", "B. Estrategias comparadas (las posiciones heredadas se mantienen en todas)"),
    ("L0", "Nivel 0: sin nueva cobertura", 0, P1, "fracción de Qh", "Conserva las ventas a plazo; no compra la call.", "", "S"),
    ("L1", "Nivel 1", "=E2_PARAMETROS!$B$25", P1, "fracción de Qh", "E2.", "", "S"),
    ("L2", "Nivel 2", "=E2_PARAMETROS!$B$26", P1, "fracción de Qh", "E2.", "", "S"),
    ("L3", "Nivel 3", "=E2_PARAMETROS!$B$27", P1, "fracción de Qh", "E2.", "", "S"),
    ("sec", "C. Fechas de vencimiento (fase 3)"),
    ("vb", "Vencimiento base: supuesto original (T = 0,8)", "=B10", DF, "fecha", "Escenario base de la evaluación: no se altera la decisión.", "", "S"),
    ("veex", "Último día de negociación de la opción anual de EEX (Base Year Jan Option)", "=DATE(YEAR(B10),12,1)+MOD(4-WEEKDAY(DATE(YEAR(B10),12,1),2),7)+7", DF, "fecha",
     "Segundo jueves de diciembre del año previo a la entrega. EEX, Contract Specifications, Release 0081b (09-ene-2023, la versión más antigua del archivo oficial), sección C.4.1.1, p. 29; la misma regla sigue en la Release 0105a (2026).",
     "https://www.eex.com/fileadmin/EEX/Downloads/Rules/Contract_Specifications/20261120_EEX_Contract_Specifications_History.zip", "O"),
    ("vfut", "Último día de negociación del futuro Cal-23", "=WORKDAY(DATE(YEAR(B10)+1,1,1),-3)", DF, "fecha",
     "Tercer día de bolsa antes del inicio de la entrega (EEX, Release 0081b, sección C.1, p. 28). Coincide con el último dato de la serie.", "", "O"),
    ("vsel_i", "Selector de vencimiento (1 = base; 2 = calendario EEX; 3 = último día del futuro)", 1, "0", "índice", "Cambia todas las hojas de resultados.", "", "S"),
    ("vsel", "Vencimiento seleccionado", "=CHOOSE(B38,B35,B36,B37)", DF, "fecha", "", "", "S"),
    ("sec", "D. Valoración teórica de la call durante su vida (no hay liquidaciones observadas de opciones)"),
    ("ssel_i", "Selector de σ (1 = σ de la decisión; 2 = σ realizada durante la vida, ex post)", 1, "0", "índice", "Sensibilidad exigida: no hay volatilidad implícita contemporánea.", "", "S"),
    ("sreal", "σ realizada del Cal-23 entre la decisión y el último día", "=VOLATILIDAD!$B$7", P2, "anual", "VOLATILIDAD!B7.", "", "E"),
    ("ssel", "σ usada en el valor teórico", "=CHOOSE(B41,B12,B42)", P2, "anual", "", "", "S"),
    ("ruse", "r usada en el valor teórico", "=B11", P2, "anual", "Se mantiene la de la decisión; su efecto es menor a EUR 0,1/MWh.", "", "S"),
    ("sec", "E. Liquidez: fracción efectivamente marginada de las ventas heredadas (θ)"),
    ("th1", "θ escenario 1", 0.25, P1, "fracción", "Sensibilidad.", "", "S"),
    ("th2", "θ escenario 2", 0.5, P1, "fracción", "Sensibilidad (E2).", "", "S"),
    ("th3", "θ escenario 3", 0.75, P1, "fracción", "Sensibilidad.", "", "S"),
    ("th4", "θ escenario 4", 1, P1, "fracción", "Cota superior (E2).", "", "S"),
    ("thsel_i", "Selector de θ para la trayectoria diaria (1 a 4)", 1, "0", "índice", "1 = 25 %, cercano al θ implícito calibrado con los depósitos de ČEZ (LIQUIDEZ D); 4 = 100 %, prueba de la segunda entrega.", "", "S"),
    ("thsel", "θ seleccionada", "=CHOOSE(B50,B46,B47,B48,B49)", P1, "fracción", "", "", "S"),
    ("sec", "F. Factibilidad y márgenes del mercado (observado)"),
    ("eexo21", "Volumen anual de opciones eléctricas de EEX en 2021 (todas las zonas)", 96.861263, N1, "TWh",
     "EEX Group Annual Volume Report 2021 (20-ene-2022, disponible antes de la decisión): 96.861.263 MWh.",
     "https://www.eex.com/fileadmin/Global/News/EEX/EEX_Press_Release/2022/20220120_EEX_Group_2021_Annual_Volume_Report.pdf", "O"),
    ("eexo22", "Volumen anual de opciones eléctricas de EEX en 2022", 40.768458, N1, "TWh",
     "EEX Group Volume Report 2022 (24-ene-2023): 40.768.458 MWh (−58 %).",
     "https://www.eex.com/fileadmin/Global/News/Group/News/20230124_EEX_Group_Annual_Volume_Report.pdf", "O"),
    ("eexf21", "Volumen anual de futuros eléctricos alemanes de EEX en 2021", 3097.560872, N1, "TWh", "Ídem 2021: 3.097.560.872 MWh.", "", "O"),
    ("eexf22", "Volumen anual de futuros eléctricos alemanes de EEX en 2022", 2250.043968, N1, "TWh", "Ídem 2022: 2.250.043.968 MWh (−27 %).", "", "O"),
    ("imr0", "Margen inicial / valor del contrato, electricidad alemana en EEX, inicio de 2021", 0.10, P1, "fracción",
     "BIS Bulletin 77 (13-sep-2023), p. 4 y gráfico 2.B; cifra aproximada del texto.", "https://www.bis.org/publ/bisbull77.htm", "O"),
    ("imr1", "Margen inicial / valor del contrato, electricidad alemana en EEX, máximo de 2022", 0.50, P1, "fracción", "Ídem: «se acercó a un máximo de 50 %».", "", "O"),
    ("imr2", "Margen inicial / valor del contrato, electricidad alemana en EEX, fines de 2022", 0.30, P1, "fracción", "Ídem: bajó gradualmente a 30 %.", "", "O"),
]
r = 4
for item in rows:
    if item[0] == "sec":
        section(ws, r, item[1])
    else:
        key, lab, val, fmt, unit, src, link, cls = item
        put(ws, f"A{r}", lab, wrap=True)
        put(ws, f"B{r}", val, fmt)
        put(ws, f"C{r}", unit)
        put(ws, f"D{r}", src, wrap=True)
        put(ws, f"E{r}", link)
        put(ws, f"F{r}", cls)
        P[key] = f"PARAMETROS!$B${r}"
    r += 1
widths(ws, {"A": 62, "B": 15, "C": 16, "D": 80, "E": 40, "F": 7})
ws.freeze_panes = "A4"
# controles de posición de filas usadas en fórmulas internas
assert P["K"] == "PARAMETROS!$B$8" and P["c0"] == "PARAMETROS!$B$13" and P["venc0"] == "PARAMETROS!$B$10"
assert P["vb"] == "PARAMETROS!$B$35" and P["vsel_i"] == "PARAMETROS!$B$38" and P["ssel_i"] == "PARAMETROS!$B$41"
assert P["sreal"] == "PARAMETROS!$B$42" and P["thsel_i"] == "PARAMETROS!$B$50" and P["th1"] == "PARAMETROS!$B$46"


def p(k):
    return P[k]

# =====================================================================================
# DATOS_REALES
# =====================================================================================
ws = wb["DATOS_REALES"]
title(ws, "Serie A (backtesting): futuro anual alemán de electricidad base Cal-23, 23-feb-2022 a 28-dic-2022",
      "Precios de liquidación de EEX publicados por Energy-Charts (archivo power_year.json, «Abrechnungspreis»); coinciden exactamente con la serie de las entregas 1 y 2. Tipo de cambio: fixing diario del ČNB. Repo: historial del ČNB. Columnas E a I, Q y R son fórmulas.")
put(ws, "A3", "Serie contractual Cal-23 (no es una serie continua ni un precio spot)", bold=True)
put(ws, "K3", "Fixing ČNB (CZK por EUR)", bold=True)
header(ws, 4, ["Fecha", "Cal-23 (EUR/MWh)", "Cal-24 (EUR/MWh)", "EUR/CZK (último fixing ≤ fecha)", "Δ Cal-23 (EUR/MWh)",
               "Rend. % Cal-23", "Rend. log Cal-23", "Cal-23 / F0 − 1", "Cal-23 − K (EUR/MWh)"])
header(ws, 4, ["Fecha", "EUR/CZK"], c1=11)
FXR1 = R0 + len(fx) - 1
for i, row in cal.iterrows():
    rr = R0 + i
    put(ws, f"A{rr}", row.fecha.to_pydatetime(), DF)
    put(ws, f"B{rr}", float(row["2023"]), N2)
    put(ws, f"C{rr}", float(row["2024"]), N2)
    put(ws, f"D{rr}", f"=VLOOKUP(A{rr},$K${R0}:$L${FXR1},2,TRUE)", N3)
    if i > 0:
        put(ws, f"E{rr}", f"=B{rr}-B{rr-1}", N2)
        put(ws, f"F{rr}", f"=B{rr}/B{rr-1}-1", P2)
        put(ws, f"G{rr}", f"=LN(B{rr}/B{rr-1})", N4)
    put(ws, f"H{rr}", f"=B{rr}/{p('F0')}-1", P1)
    put(ws, f"I{rr}", f"=B{rr}-{p('K')}", N2)
for i, row in fx.iterrows():
    rr = R0 + i
    put(ws, f"K{rr}", row.fecha.to_pydatetime(), DF)
    put(ws, f"L{rr}", float(row.eurczk), N3)
# tasa repo a dos semanas del ČNB (observada) y su efecto en el costo de financiar la prima
put(ws, "N3", "Repo a dos semanas del ČNB (observada)", bold=True)
header(ws, 4, ["Vigente desde", "Tasa", "Vigente hasta", "Días en [decisión, vencimiento)", "Tasa × días / 365"], c1=14)
REPO = [(dt.datetime(2021, 12, 23), 0.0375), (dt.datetime(2022, 2, 4), 0.045), (dt.datetime(2022, 4, 1), 0.05),
        (dt.datetime(2022, 5, 6), 0.0575), (dt.datetime(2022, 6, 23), 0.07), (dt.datetime(2023, 12, 22), 0.0675)]
RP0, RP1 = R0, R0 + len(REPO) - 1
for j, (d0, rt) in enumerate(REPO):
    rr = R0 + j
    put(ws, f"N{rr}", d0, DF)
    put(ws, f"O{rr}", rt, P2)
    if j < len(REPO) - 1:
        put(ws, f"P{rr}", f"=N{rr+1}", DF)
    else:
        put(ws, f"P{rr}", dt.datetime(2024, 2, 9), DF)
    put(ws, f"Q{rr}", f"=MAX(0,MIN(P{rr},{p('vsel')})-MAX(N{rr},{p('t0')}))", "0")
    put(ws, f"R{rr}", f"=O{rr}*Q{rr}/365", N4)
put(ws, f"N{RP1+1}", "Total", bold=True)
put(ws, f"Q{RP1+1}", f"=SUM(Q{RP0}:Q{RP1})", "0")
put(ws, f"R{RP1+1}", f"=SUM(R{RP0}:R{RP1})", N4)
put(ws, f"N{RP1+2}", "Fuente: ČNB, historial de la repo a dos semanas (development_of_the_cnb_2w_repo_rate.txt). La última fila vence el 9-feb-2024 (siguiente cambio).", italic=True)
REPO_SUM = f"DATOS_REALES!$R${RP1+1}"
REPO_DAYS = f"DATOS_REALES!$Q${RP1+1}"
widths(ws, {"A": 13, "B": 12, "C": 12, "D": 14, "E": 12, "F": 11, "G": 11, "H": 12, "I": 12, "J": 3, "K": 13, "L": 10, "M": 3, "N": 13, "O": 9, "P": 13, "Q": 13, "R": 12})
ws.freeze_panes = "B5"
DR = lambda c: f"DATOS_REALES!${c}${R0}:${c}${R1}"

# =====================================================================================
# CONTEXTO (serie B)
# =====================================================================================
ws = wb["CONTEXTO"]
title(ws, "Serie B (contexto, no es la trayectoria del Cal-23): electricidad alemana 2023 a 2026",
      "Spot: day-ahead DE-LU, promedio diario de todos los intervalos (Bundesnetzagentur | SMARD.de vía API de Energy-Charts, CC BY 4.0). Futuro front-year: año siguiente en cada fecha (Energy-Charts, fuente EEX).")
header(ws, 4, ["Fecha", "Spot base DE-LU (EUR/MWh)", "Intervalos del día"], c1=1)
header(ws, 4, ["Fecha", "Año de entrega", "Futuro anual front-year (EUR/MWh)"], c1=5)
SR1 = R0 + len(spot) - 1
for i, row in spot.iterrows():
    rr = R0 + i
    put(ws, f"A{rr}", row.fecha.to_pydatetime(), DF)
    put(ws, f"B{rr}", float(row.base), N2)
    put(ws, f"C{rr}", int(row.n), "0")
YR1 = R0 + len(fy) - 1
for i, row in fy.iterrows():
    rr = R0 + i
    put(ws, f"E{rr}", row.fecha.to_pydatetime(), DF)
    put(ws, f"F{rr}", int(row.anio_entrega), "0")
    put(ws, f"G{rr}", float(row.precio), N2)
# resumen anual
section(ws, 3, "Resumen anual (fórmulas)", 9, 16)
header(ws, 4, ["Año", "Spot medio (EUR/MWh)", "Spot mín. diario", "Spot máx. diario", "Días con dato",
               "Front-year primer dato", "Front-year último dato", "Fecha del último dato"], c1=9)
years = [2023, 2024, 2025, 2026]
for j, y in enumerate(years):
    rr = 5 + j
    put(ws, f"I{rr}", y, "0")
    a = f"COUNTIF($A${R0}:$A${SR1},\"<\"&DATE(I{rr},1,1))+1"
    b = f"COUNTIF($A${R0}:$A${SR1},\"<=\"&DATE(I{rr},12,31))"
    put(ws, f"J{rr}", f"=AVERAGEIFS($B${R0}:$B${SR1},$A${R0}:$A${SR1},\">=\"&DATE(I{rr},1,1),$A${R0}:$A${SR1},\"<=\"&DATE(I{rr},12,31))", N2)
    put(ws, f"K{rr}", f"=MIN(INDEX($B${R0}:$B${SR1},{a}):INDEX($B${R0}:$B${SR1},{b}))", N2)
    put(ws, f"L{rr}", f"=MAX(INDEX($B${R0}:$B${SR1},{a}):INDEX($B${R0}:$B${SR1},{b}))", N2)
    put(ws, f"M{rr}", f"=COUNTIFS($A${R0}:$A${SR1},\">=\"&DATE(I{rr},1,1),$A${R0}:$A${SR1},\"<=\"&DATE(I{rr},12,31))", "0")
    fa = f"COUNTIF($E${R0}:$E${YR1},\"<\"&DATE(I{rr},1,1))+1"
    fb = f"COUNTIF($E${R0}:$E${YR1},\"<=\"&DATE(I{rr},12,31))"
    put(ws, f"N{rr}", f"=INDEX($G${R0}:$G${YR1},{fa})", N2)
    put(ws, f"O{rr}", f"=INDEX($G${R0}:$G${YR1},{fb})", N2)
    put(ws, f"P{rr}", f"=INDEX($E${R0}:$E${YR1},{fb})", DF)
put(ws, "I10", "La fila 2026 llega hasta la última fecha disponible de cada serie (spot: CONTEXTO!A; futuros: CONTEXTO!E).", italic=True)
section(ws, 12, "Promedios mensuales (para gráficos)", 9, 16)
header(ws, 13, ["Mes", "Spot medio (EUR/MWh)", "Front-year medio (EUR/MWh)", "Días spot"], c1=9)
months = pd.date_range("2023-01-01", "2026-11-01", freq="MS")
MR0 = 14
for j, m in enumerate(months):
    rr = MR0 + j
    put(ws, f"I{rr}", m.to_pydatetime(), r"mmm\-yyyy")
    put(ws, f"J{rr}", f"=IFERROR(AVERAGEIFS($B${R0}:$B${SR1},$A${R0}:$A${SR1},\">=\"&I{rr},$A${R0}:$A${SR1},\"<=\"&EOMONTH(I{rr},0)),NA())", N2)
    put(ws, f"K{rr}", f"=IFERROR(AVERAGEIFS($G${R0}:$G${YR1},$E${R0}:$E${YR1},\">=\"&I{rr},$E${R0}:$E${YR1},\"<=\"&EOMONTH(I{rr},0)),NA())", N2)
    put(ws, f"L{rr}", f"=COUNTIFS($A${R0}:$A${SR1},\">=\"&I{rr},$A${R0}:$A${SR1},\"<=\"&EOMONTH(I{rr},0))", "0")
MR1 = MR0 + len(months) - 1
widths(ws, {"A": 13, "B": 13, "C": 9, "D": 3, "E": 13, "F": 9, "G": 14, "H": 3, "I": 11, "J": 13, "K": 13, "L": 12, "M": 10, "N": 13, "O": 13, "P": 14})
ws.freeze_panes = "A5"
SPOT23 = "CONTEXTO!$J$5"

# =====================================================================================
# EXPOSICION (posiciones, calendario de la protección y exposición remanente en 2023)
# =====================================================================================
ws = wb["EXPOSICION"]
title(ws, "Exposición: capas de riesgo, calendario de la protección y exposición remanente durante la entrega de 2023",
      "Capas y volúmenes de la decisión (E2_EXPOSICION), fechas de los contratos (EEX, Release 0081b) y liquidación mensual de la capa corta contra el spot de 2023 (serie B). EUR mill. = TWh × EUR/MWh.")
section(ws, 3, "A. Capas de riesgo en la decisión (segunda entrega)", 1, 6)
header(ws, 4, ["Capa", "Posición", "Volumen (TWh)", "Precio de referencia (EUR/MWh)", "Efecto de +1 % en F (EUR mill.)", "Origen"])
for j in range(4):
    rr = 5 + j; er = 6 + j
    put(ws, f"A{rr}", f"=E2_EXPOSICION!A{er}", wrap=True)
    put(ws, f"B{rr}", f"=E2_EXPOSICION!B{er}")
    put(ws, f"C{rr}", f"=E2_EXPOSICION!C{er}", N2)
    put(ws, f"D{rr}", f"=E2_EXPOSICION!D{er}", N2)
    put(ws, f"E{rr}", f"=E2_EXPOSICION!F{er}", N1)
    put(ws, f"F{rr}", f"E2_EXPOSICION fila {er}", italic=True)

section(ws, 10, "B. Base de la cobertura y volumen protegido por estrategia (TWh)", 1, 6)
header(ws, 11, ["Concepto", "Sin nueva cobertura", "Call 30 %", "Call 70 %", "Call 100 %", "Nota"])
EXB = [
    (12, "Capa corta 2023 (Qh)", lambda c: f"={p('Qh')}", "Ventas a plazo conocidas al corte"),
    (13, "Volumen protegido por la call hasta su vencimiento", lambda c: f"=COBERTURAS!{c}8", "COBERTURAS fila 8"),
    (14, "Capa corta sin protección hasta el vencimiento", lambda c: f"={c}12-{c}13", "Sigue expuesta a alzas"),
    (15, "Capa corta sin la nueva protección durante la entrega de 2023", lambda c: f"={c}12", "La call ya venció"),
    (16, "Ventas 2024 (sin protección en todas las estrategias)", lambda c: f"={p('Q24')}", "Riesgo residual"),
]
for rr, lab, f, note in EXB:
    put(ws, f"A{rr}", lab, wrap=True)
    for c in ["B", "C", "D", "E"]:
        put(ws, f"{c}{rr}", f(c), N2)
    put(ws, f"F{rr}", note, italic=True)

section(ws, 18, "C. Calendario de la protección y de la exposición (fechas de los contratos de EEX)", 1, 6)
header(ws, 19, ["Hito", "Fecha", "Días desde la decisión", "Qué ocurre", "Capa corta 2023", "Fuente"])
CAL_E = [
    (20, "Decisión y compra de la call", f"={p('t0')}", "Se negocia la call ATM sobre el Cal-23.", "22,3 TWh vendidos; la call protege su fracción", "Segunda entrega"),
    (21, "Pago de la prima (estilo prima)", f"=WORKDAY({p('t0')},1)", "La prima se paga el día hábil de ECC siguiente a la compra.", "Salida de caja inicial", "EEX 0081b, A.4.2.1"),
    (22, "Último día de negociación de la opción anual", f"={p('veex')}", "Ejercicio automático si está dentro del dinero: se recibe un futuro Cal-23 al strike.", "Fin de la protección real", "EEX 0081b, C.4.1.1"),
    (23, "Liquidación tras el ejercicio", f"=WORKDAY({p('veex')},1)", "Estilo futuro: pago final de la prima; el futuro recibido se liquida a precio de mercado.", "Entra el pago de la call", "EEX 0081b, D.5.3"),
    (24, "Vencimiento supuesto en la decisión (T = 0,8)", f"={p('vb')}", "Fecha base de la evaluación (no se modifica la decisión).", "Fin de la protección en el modelo", "Segunda entrega"),
    (25, "Último día del futuro Cal-23", f"={p('vfut')}", "El futuro anual se divide en trimestres y meses de 2023.", "Sin la nueva protección", "EEX 0081b, C.1"),
    (26, "Inicio de la entrega 2023", "=DATE(2023,1,1)", "Las ventas se liquidan mes a mes contra el precio de referencia del mes.", "Sin la nueva protección", "Serie B"),
    (27, "Fin de la entrega 2023", "=DATE(2023,12,31)", "Termina la exposición de las ventas de 2023.", "Liquidada", "Serie B"),
]
for rr, lab, d, que, cap, src in CAL_E:
    put(ws, f"A{rr}", lab, wrap=True); put(ws, f"B{rr}", d, DF); put(ws, f"C{rr}", f"=B{rr}-{p('t0')}", "0")
    put(ws, f"D{rr}", que, wrap=True); put(ws, f"E{rr}", cap, wrap=True); put(ws, f"F{rr}", src, italic=True)

section(ws, 29, "D. Liquidación mensual de la capa corta durante 2023 contra el spot alemán (serie B, observada; EUR mill.)", 1, 11)
header(ws, 30, ["Mes", "Días", "Volumen del mes (TWh)", "Spot medio del mes (EUR/MWh)", "Resultado frente a F_T", "Resultado frente a F0", "Resultado frente al precio pactado", "Acumulado frente a F_T",
                "F0 (gráfico)", "F_T (gráfico)", "Precio pactado (gráfico)"])
EXM0 = 31
for m in range(1, 13):
    rr = EXM0 + m - 1
    put(ws, f"A{rr}", dt.datetime(2023, m, 1), r"mmm\-yyyy")
    put(ws, f"B{rr}", f"=DAY(EOMONTH(A{rr},0))", "0")
    put(ws, f"C{rr}", f"={p('Qh')}*B{rr}/365", N3)
    put(ws, f"D{rr}", f"=INDEX(CONTEXTO!$J${MR0}:$J${MR1},MATCH(A{rr},CONTEXTO!$I${MR0}:$I${MR1},0))", N2)
    put(ws, f"E{rr}", f"=-C{rr}*(D{rr}-COBERTURAS!$C$21)", N1)
    put(ws, f"F{rr}", f"=-C{rr}*(D{rr}-{p('F0')})", N1)
    put(ws, f"G{rr}", f"=C{rr}*({p('Ks')}-D{rr})", N1)
    put(ws, f"H{rr}", f"=SUM($E${EXM0}:E{rr})", N1)
    put(ws, f"I{rr}", f"={p('F0')}", N2)
    put(ws, f"J{rr}", "=COBERTURAS!$C$21", N2)
    put(ws, f"K{rr}", f"={p('Ks')}", N2)
EXM1 = EXM0 + 11
EXRT = EXM1 + 1
put(ws, f"A{EXRT}", "Total 2023", bold=True)
put(ws, f"B{EXRT}", f"=SUM(B{EXM0}:B{EXM1})", "0")
put(ws, f"C{EXRT}", f"=SUM(C{EXM0}:C{EXM1})", N2)
put(ws, f"D{EXRT}", f"=SUMPRODUCT(B{EXM0}:B{EXM1},D{EXM0}:D{EXM1})/B{EXRT}", N2)
for c in ["E", "F", "G"]:
    put(ws, f"{c}{EXRT}", f"=SUM({c}{EXM0}:{c}{EXM1})", N1)
put(ws, f"A{EXRT+1}", "Volumen mensual proporcional a los días (venta base uniforme). El total frente a F0 coincide con COBERTURAS fila 50.", italic=True)

section(ws, 46, "E. Renovación (roll-over): instrumentos y fechas que habría requerido; no se valora porque sus precios no se observaron", 1, 6)
header(ws, 47, ["Instrumento sobre el Cal-23 o sus partes", "Último día de negociación", "Regla de EEX (Release 0081b, C.4.1.1)", "Volumen para mantener el 30 % (TWh)", "Precio o volatilidad observados", "Supuestos necesarios para valorarla"])
THU3 = "DATE(2022,12,1)+MOD(4-WEEKDAY(DATE(2022,12,1),2),7)+14"
ROLL = [
    (48, "Opción trimestral Q1-2023", f"={THU3}", "Tercer jueves del diciembre previo", f"={p('Qh')}*0.3*90/365"),
    (49, "Opción trimestral Q2-2023", "=WORKDAY(DATE(2023,4,1),-4)", "Cuatro días de bolsa antes del trimestre", f"={p('Qh')}*0.3*91/365"),
    (50, "Opción trimestral Q3-2023", "=WORKDAY(DATE(2023,7,1),-4)", "Cuatro días de bolsa antes del trimestre", f"={p('Qh')}*0.3*92/365"),
    (51, "Opción trimestral Q4-2023", "=WORKDAY(DATE(2023,10,1),-4)", "Cuatro días de bolsa antes del trimestre", f"={p('Qh')}*0.3*92/365"),
    (52, "Opción mensual enero 2023 (alternativa)", f"={THU3}", "Tercer jueves del diciembre previo", f"={p('Qh')}*0.3*31/365"),
]
for rr, ins, d, rule, vol in ROLL:
    put(ws, f"A{rr}", ins); put(ws, f"B{rr}", d, DF); put(ws, f"C{rr}", rule, wrap=True); put(ws, f"D{rr}", vol, N3)
    put(ws, f"E{rr}", "No disponible: no hay liquidaciones de opciones de EEX en las fuentes", wrap=True)
    put(ws, f"F{rr}", "Strike, volatilidad implícita de dic-2022, prima y caja de cada compra", wrap=True)
put(ws, "A54", "Las opciones trimestrales de 2023 debían comprarse en diciembre de 2022, cuando el Cal-23 valía 350,90 EUR/MWh y la volatilidad realizada superaba el 80 %; WORKDAY no descuenta feriados de EEX.", italic=True)
widths(ws, {"A": 46, "B": 14, "C": 16, "D": 52, "E": 34, "F": 26, "G": 16, "H": 14, "I": 12, "J": 12, "K": 12})
ws.freeze_panes = "A5"

# =====================================================================================
# COBERTURAS (definición y resultados al vencimiento)
# =====================================================================================
ws = wb["COBERTURAS"]
title(ws, "Comparación de estrategias: sin nueva cobertura y call comprada al 30 %, 70 % y 100 % de la capa corta",
      "Perspectiva de ČEZ. Signo: + ganancia o entrada; − pérdida o salida. EUR mill. = TWh × EUR/MWh. Las ventas a plazo heredadas se mantienen en las cuatro columnas.")
cols = ["B", "C", "D", "E"]
lv = ["L0", "L1", "L2", "L3"]
section(ws, 4, "A. Definición de las estrategias", 1, 7)
header(ws, 5, ["Concepto", "Sin nueva cobertura", "Call 30 %", "Call 70 %", "Call 100 %", "Unidad", "Fórmula"])
labels = [
    (6, "Nivel de cobertura", lambda c, k: f"={p(k)}", P1, "fracción", "PARAMETROS"),
    (7, "Base: ventas a plazo 2023 (Qh)", lambda c, k: f"={p('Qh')}", N2, "TWh", "PARAMETROS"),
    (8, "Volumen cubierto", lambda c, k: f"={c}6*{c}7*{p('h')}", N2, "TWh", "nivel × Qh × h"),
    (9, "Volumen cubierto", lambda c, k: f"={c}8*{p('mwh')}", N0, "MWh", "TWh × 1.000.000"),
    (10, "Contratos operables (1 MW × 8.760 h)", lambda c, k: f"=ROUND({c}9/{p('mwhc')},0)", N0, "contratos", "redondeo"),
    (11, "Nocional", lambda c, k: f"={c}8*{p('F0')}", N1, "EUR mill.", "volumen × F0"),
    (12, "Prima unitaria", lambda c, k: f"=IF({c}8>0,{p('c0')},0)", N2, "EUR/MWh", "Black-76 (E2)"),
    (13, "Prima total", lambda c, k: f"={c}8*{c}12", N1, "EUR mill.", "volumen × prima"),
    (14, "Prima total", lambda c, k: f"={c}13*{p('fx0')}", N0, "CZK mill.", "× EUR/CZK del 23-feb-2022"),
    (15, "Prima / liquidez de referencia", lambda c, k: f"={c}14/{p('liq')}", P1, "fracción", "E2"),
    (16, "Costo de financiar la prima hasta el vencimiento (repo de la decisión)", lambda c, k: f"={c}14*{p('repo')}*({p('vsel')}-{p('t0')})/365", N1, "CZK mill.", "prima × repo × días/365"),
    (17, "Costo de financiar la prima con la repo observada (4,50 % a 7,00 %)", lambda c, k: f"={c}14*{REPO_SUM}", N1, "CZK mill.", "prima × Σ repo × días/365 (DATOS_REALES)"),
]
for rr, lab, f, fmt, unit, note in labels:
    put(ws, f"A{rr}", lab)
    for c, k in zip(cols, lv):
        put(ws, f"{c}{rr}", f(c, k), fmt)
    put(ws, f"F{rr}", unit)
    put(ws, f"G{rr}", note, italic=True)

section(ws, 18, "B. Resultado al vencimiento seleccionado (PARAMETROS!B38)", 1, 7)
header(ws, 19, ["Concepto", "Sin nueva cobertura", "Call 30 %", "Call 70 %", "Call 100 %", "Unidad", "Fórmula"])
FEXP = f"INDEX({DR('B')},MATCH({p('vsel')},{DR('A')},1))"
F24EXP = f"INDEX({DR('C')},MATCH({p('vsel')},{DR('A')},1))"
FXEXP = f"VLOOKUP({p('vsel')},DATOS_REALES!$K${R0}:$L${FXR1},2,TRUE)"
blabels = [
    (20, "Fecha de vencimiento", lambda c: f"={p('vsel')}", DF, "fecha", "PARAMETROS"),
    (21, "Cal-23 al vencimiento (F_T)", lambda c: f"={FEXP}", N2, "EUR/MWh", "DATOS_REALES"),
    (22, "Variación de F desde la decisión", lambda c: f"={c}21/{p('F0')}-1", P1, "fracción", "F_T / F0 − 1"),
    (23, "Pago unitario de la call", lambda c: f"=MAX({c}21-{p('K')},0)", N2, "EUR/MWh", "máx(F_T − K, 0)"),
    (24, "Pago total del derivado", lambda c: f"={c}8*{c}23", N1, "EUR mill.", "volumen × pago"),
    (25, "Resultado neto del derivado", lambda c: f"={c}24-{c}13", N1, "EUR mill.", "pago − prima"),
    (26, "Rentabilidad del derivado sobre la prima", lambda c: f"=IF({c}13>0,{c}25/{c}13,0)", P1, "fracción", "neto / prima"),
    (27, "Tipo de cambio al vencimiento (ČNB)", lambda c: f"={FXEXP}", N3, "CZK por EUR", "DATOS_REALES"),
    (28, "Resultado neto del derivado con costo financiero", lambda c: f"={c}24*{c}27-{c}14-{c}16", N0, "CZK mill.", "pago × FX_T − prima CZK − financiamiento"),
    (29, "Cambio de valor de la capa corta 2023 (decisión → vencimiento)", lambda c: f"=-{p('Qh')}*({c}21-{p('F0')})", N1, "EUR mill.", "−Qh × (F_T − F0)"),
    (30, "Resultado conjunto: capa corta + derivado", lambda c: f"={c}29+{c}25", N1, "EUR mill.", "fila 29 + fila 25"),
    (31, "Diferencia frente a sin nueva cobertura", lambda c: f"={c}30-$B$30", N1, "EUR mill.", "fila 30 − columna B"),
    (32, "Pérdida de la capa corta compensada por el pago", lambda c: f"=IF({c}29<0,{c}24/-{c}29,0)", P1, "fracción", "pago / pérdida"),
    (33, "Pérdida de la capa corta compensada, neta de prima", lambda c: f"=IF({c}29<0,{c}25/-{c}29,0)", P1, "fracción", "(pago − prima) / pérdida"),
    (34, "Costo de protección por MWh cubierto", lambda c: f"=IF({c}8>0,{c}13/{c}8,0)", N2, "EUR/MWh", "prima / volumen"),
    (35, "Costo de protección por MWh cubierto, con financiamiento", lambda c: f"=IF({c}8>0,({c}14+{c}16)/{p('fx0')}/{c}8,0)", N2, "EUR/MWh", "(prima + financiamiento) / volumen"),
    (36, "Cambio de valor de las ventas 2024 (no cubiertas por la call)", lambda c: f"=-{p('Q24')}*({F24EXP}-{p('F24_0')})", N1, "EUR mill.", "−Q24 × (Cal-24_T − Cal-24_0)"),
    (37, "Resultado económico 2023 a F_T (definición de la segunda entrega)", lambda c: f"={p('QT')}*{c}21+{p('Qh')}*({p('Ks')}-{c}21)+{c}25", N1, "EUR mill.", "QT·F_T + Qh(Ks − F_T) + neto"),
    (38, "Resultado económico 2023 a F0 (referencia de la decisión)", lambda c: f"={p('QT')}*{p('F0')}+{p('Qh')}*({p('Ks')}-{p('F0')})-{c}13", N1, "EUR mill.", "QT·F0 + Qh(Ks − F0) − prima"),
    (39, "Resultado neto del derivado con costo financiero observado (realizado)", lambda c: f"={c}24*{c}27-{c}14-{c}17", N0, "CZK mill.", "pago × FX_T − prima CZK − financiamiento observado"),
]
for rr, lab, f, fmt, unit, note in blabels:
    put(ws, f"A{rr}", lab, wrap=True)
    for c in cols:
        put(ws, f"{c}{rr}", f(c), fmt)
    put(ws, f"F{rr}", unit)
    put(ws, f"G{rr}", note, italic=True)

section(ws, 40, "C. Sensibilidad del resultado neto del derivado a la fecha de vencimiento (EUR mill.)", 1, 9)
header(ws, 41, ["Fecha de referencia", "Fecha", "Cal-23 (EUR/MWh)", "Pago unitario (EUR/MWh)", "Sin nueva cobertura", "Call 30 %", "Call 70 %", "Call 100 %", "Naturaleza"])
sens = [
    (42, "Base: vencimiento supuesto en la decisión (T = 0,8)", f"={p('vb')}", "Observado: precio del Cal-23 en esa fecha"),
    (43, "Calendario de EEX para la opción anual (segundo jueves de diciembre)", f"={p('veex')}", "Observado"),
    (44, "Último día de negociación del futuro Cal-23", f"={p('vfut')}", "Observado"),
    (45, "Máximo del Cal-23 (valor intrínseco; solo si la call se hubiera cerrado ese día)", f"=VOLATILIDAD!$C$10", "Ex post: no realizable sin conocer el máximo"),
]
for rr, lab, d, nat in sens:
    put(ws, f"A{rr}", lab, wrap=True)
    put(ws, f"B{rr}", d, DF)
    put(ws, f"C{rr}", f"=INDEX({DR('B')},MATCH(B{rr},{DR('A')},1))", N2)
    put(ws, f"D{rr}", f"=MAX(C{rr}-{p('K')},0)", N2)
    for c, cc in zip(["E", "F", "G", "H"], cols):
        put(ws, f"{c}{rr}", f"={cc}$8*($D{rr}-{cc}$12)", N1)
    put(ws, f"I{rr}", nat, italic=True, wrap=True)

section(ws, 47, "D. Liquidación final de la capa corta durante la entrega de 2023 (serie B, observada)", 1, 9)
header(ws, 48, ["Concepto", "Sin nueva cobertura", "Call 30 %", "Call 70 %", "Call 100 %", "Unidad", "Fórmula"])
dl = [
    (49, "Precio spot medio de 2023, DE-LU (referencia de liquidación de los futuros mensuales)", lambda c: f"={SPOT23}", N2, "EUR/MWh", "CONTEXTO!J5"),
    (50, "Capa corta 2023 liquidada contra el spot, frente a F0", lambda c: f"=-{p('Qh')}*({c}49-{p('F0')})", N1, "EUR mill.", "−Qh × (S_2023 − F0)"),
    (51, "Capa corta 2023: reversión entre F_T y el spot de 2023", lambda c: f"=-{p('Qh')}*({c}49-{c}21)", N1, "EUR mill.", "−Qh × (S_2023 − F_T)"),
    (52, "Resultado final: capa corta frente a F0 + derivado", lambda c: f"={c}50+{c}25", N1, "EUR mill.", "fila 50 + fila 25"),
    (53, "Diferencia final frente a sin nueva cobertura", lambda c: f"={c}52-$B$52", N1, "EUR mill.", "igual al resultado neto del derivado"),
]
for rr, lab, f, fmt, unit, note in dl:
    put(ws, f"A{rr}", lab, wrap=True)
    for c in cols:
        put(ws, f"{c}{rr}", f(c), fmt)
    put(ws, f"F{rr}", unit)
    put(ws, f"G{rr}", note, italic=True)
put(ws, "A55", "La call vence en diciembre de 2022; las ventas de 2023 se entregan y liquidan durante 2023. Entre ambas fechas la capa corta queda sin la nueva protección (sección D). No se supone renovación ni se usan precios de contratos posteriores no observados.", italic=True)
section(ws, 57, "E. Inconsistencias de los parámetros de la decisión y su impacto (sin modificar el escenario base)", 1, 7)
header(ws, 58, ["Concepto", "Valor", "Unidad", "Nota"])
INC = [
    (59, "Ventas 2023 usadas en la decisión (30-sep-2021)", f"={p('Qh')}", N1, "TWh", "Última cifra pública al 23-feb-2022."),
    (60, "Ventas 2023 reales al 31-dic-2021", "=CEZ_REAL!$C$6", N1, "TWh", "Publicada el 15-mar-2022: no disponible en la decisión."),
    (61, "Ventas 2023 reales al 31-mar-2022", "=CEZ_REAL!$C$7", N1, "TWh", "Publicada el 10-may-2022."),
    (62, "Fracción de la capa corta real (31-dic-2021) cubierta por la call de 30 %", "=C8/B60", P1, "fracción", "6,69 TWh ÷ 26,4 TWh."),
    (63, "Pérdida adicional de la capa corta real no incluida, decisión → vencimiento", "=-(B60-B59)*(C21-" + p('F0') + ")", N1, "EUR mill.", "−(26,4 − 22,3) × (F_T − F0)."),
    (64, "Resultado neto de la call 30 %: calendario de EEX menos vencimiento base", "=F43-F42", N1, "EUR mill.", "Efecto de la fecha de vencimiento."),
    (65, "σ realizada / σ de la decisión", "=VOLATILIDAD!$B$9", N2, "veces", "La prima teórica subestimó la volatilidad que siguió."),
    (66, "Liquidez publicada por ČEZ al 30-jun-2022 / liquidez de referencia", "=LIQUIDEZ!$B$7/" + p('liq'), N2, "veces", "La liquidez de referencia (sep-2021) no refleja el financiamiento posterior."),
]
for rr, lab, f, fmt, unit, note in INC:
    put(ws, f"A{rr}", lab, wrap=True); put(ws, f"B{rr}", f, fmt); put(ws, f"C{rr}", unit); put(ws, f"D{rr}", note, italic=True)

section(ws, 68, "F. Sensibilidad del resultado neto a la prima: prima de mercado con otra volatilidad (EUR mill.; vencimiento seleccionado)", 1, 8)
header(ws, 69, ["Volatilidad usada para la prima", "σ anual", "Prima (EUR/MWh)", "Call 30 %", "Call 70 %", "Call 100 %", "Rentabilidad sobre la prima", "Fuente de la prima"])
SENSP = [
    (70, "σ principal de la decisión (historial completo)", "=E2_BLACK76!$B$14", "=E2_BLACK76!$B$22", "E2_BLACK76!B22"),
    (71, "σ de 126 días al corte", "=E2_BLACK76!$C$14", "=E2_BLACK76!$C$22", "E2_BLACK76!C22"),
    (72, "σ de 60 días al corte", "=E2_BLACK76!$D$14", "=E2_BLACK76!$D$22", "E2_BLACK76!D22"),
]
for rr, lab, sg, pr, src in SENSP:
    put(ws, f"A{rr}", lab, wrap=True); put(ws, f"B{rr}", sg, P2); put(ws, f"C{rr}", pr, N2)
    for c, cc in zip(["D", "E", "F"], ["C", "D", "E"]):
        put(ws, f"{c}{rr}", f"=COBERTURAS!${cc}$8*(COBERTURAS!${cc}$23-$C{rr})", N1)
    put(ws, f"G{rr}", f"=(C$23-C{rr})/C{rr}", P1)
    put(ws, f"H{rr}", src, italic=True)
put(ws, "A73", "Con σ de 60 días la prima habría sido de EUR 39,93/MWh: la cobertura sigue siendo rentable en los tres niveles. Las primas son teóricas (no hay cotizaciones de EEX).", italic=True)

section(ws, 75, "G. Factibilidad: tamaño de la cobertura frente al volumen negociado en EEX", 1, 8)
header(ws, 76, ["Concepto", "Sin nueva cobertura", "Call 30 %", "Call 70 %", "Call 100 %", "Unidad", "Fuente"])
FEAS = [
    (77, "Volumen cubierto", lambda c: f"={c}8", N2, "TWh", "fila 8"),
    (78, "Proporción del volumen anual de opciones eléctricas de EEX en 2021", lambda c: f"={c}8/{p('eexo21')}", P1, "fracción", "dato disponible el 20-ene-2022"),
    (79, "Proporción del volumen anual de opciones eléctricas de EEX en 2022", lambda c: f"={c}8/{p('eexo22')}", P1, "fracción", "ex post"),
    (80, "Proporción del volumen anual de futuros eléctricos alemanes de EEX en 2021", lambda c: f"={c}8/{p('eexf21')}", P2, "fracción", "dato disponible el 20-ene-2022"),
]
for rr, lab, f, fmt, unit, note in FEAS:
    put(ws, f"A{rr}", lab, wrap=True)
    for c in cols:
        put(ws, f"{c}{rr}", f(c), fmt)
    put(ws, f"F{rr}", unit); put(ws, f"G{rr}", note, italic=True)
put(ws, "A81", "Las opciones anuales también podían registrarse fuera de la pantalla (registro de operaciones OTC en EEX); no se dispuso del interés abierto de la opción Cal-23.", italic=True)
widths(ws, {"A": 60, "B": 16, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 34})
ws.freeze_panes = "B6"
CB = {k: f"COBERTURAS!${c}$" for k, c in zip(["s0", "s30", "s70", "s100"], cols)}

# =====================================================================================
# BACKTEST (diario)
# =====================================================================================
ws = wb["BACKTEST"]
title(ws, "Evolución diaria: valor teórico de la call (Black-76) y cambio de valor de la capa corta, 23-feb a 28-dic-2022",
      "El valor de la call es teórico (σ de PARAMETROS!B43), no una liquidación de EEX. Desde el vencimiento seleccionado el derivado queda fijado en su pago. EUR mill. salvo indicación.")
hdr = ["Fecha", "Cal-23 (EUR/MWh)", "τ (años)", "d1", "d2", "Valor de la call (EUR/MWh)", "Valor intrínseco (EUR/MWh)", "Valor temporal (EUR/MWh)",
       "Capa corta 2023: cambio de valor", "Call 30 %: valor − prima", "Call 70 %: valor − prima", "Call 100 %: valor − prima",
       "Conjunto sin nueva cobertura", "Conjunto con call 30 %", "Conjunto con call 70 %", "Conjunto con call 100 %",
       "Cal-24 (EUR/MWh)", "Ventas 2024: cambio de valor", "Protección vigente (1 = sí)"]
header(ws, 4, hdr)
S = p("ssel"); RU = p("ruse"); K_ = p("K")
PAY = "COBERTURAS!$C$23"   # pago unitario al vencimiento (igual en las columnas con volumen)
for i in range(n):
    rr = R0 + i
    put(ws, f"A{rr}", f"=DATOS_REALES!A{rr}", DF)
    put(ws, f"B{rr}", f"=DATOS_REALES!B{rr}", N2)
    put(ws, f"C{rr}", f"=MAX({p('vsel')}-A{rr},0)/365", N4)
    put(ws, f"D{rr}", f"=IF(C{rr}>0,(LN(B{rr}/{K_})+0.5*{S}^2*C{rr})/({S}*SQRT(C{rr})),\"\")", N4)
    put(ws, f"E{rr}", f"=IF(C{rr}>0,D{rr}-{S}*SQRT(C{rr}),\"\")", N4)
    put(ws, f"F{rr}", f"=IF(C{rr}>0,EXP(-{RU}*C{rr})*(B{rr}*NORMSDIST(D{rr})-{K_}*NORMSDIST(E{rr})),{PAY})", N2)
    put(ws, f"G{rr}", f"=IF(C{rr}>0,MAX(B{rr}-{K_},0),{PAY})", N2)
    put(ws, f"H{rr}", f"=F{rr}-G{rr}", N2)
    put(ws, f"I{rr}", f"=-{p('Qh')}*(B{rr}-{p('F0')})", N1)
    for c, cc in zip(["J", "K", "L"], ["C", "D", "E"]):
        put(ws, f"{c}{rr}", f"=COBERTURAS!${cc}$8*(F{rr}-COBERTURAS!${cc}$12)", N1)
    put(ws, f"M{rr}", f"=I{rr}", N1)
    put(ws, f"N{rr}", f"=I{rr}+J{rr}", N1)
    put(ws, f"O{rr}", f"=I{rr}+K{rr}", N1)
    put(ws, f"P{rr}", f"=I{rr}+L{rr}", N1)
    put(ws, f"Q{rr}", f"=DATOS_REALES!C{rr}", N2)
    put(ws, f"R{rr}", f"=-{p('Q24')}*(Q{rr}-{p('F24_0')})", N1)
    put(ws, f"S{rr}", f"=IF(C{rr}>0,1,0)", "0")
widths(ws, {"A": 13, **{COL(k): 12 for k in range(2, 20)}})
ws.freeze_panes = "B5"
BT = lambda c: f"BACKTEST!${c}${R0}:${c}${R1}"

# =====================================================================================
# VOLATILIDAD
# =====================================================================================
ws = wb["VOLATILIDAD"]
title(ws, "Volatilidad, máximos, mínimos, cambios de tendencia y episodios de estrés del Cal-23 (23-feb a 28-dic-2022)",
      "Rendimientos logarítmicos diarios de DATOS_REALES. Anualización con √252 (convención del curso). Bloque diario en las columnas N a U.")
section(ws, 3, "A. Estadísticos del periodo", 1, 5)
header(ws, 4, ["Estadístico", "Valor", "Fecha", "Unidad", "Fórmula"])
VR = f"$N${R0}:$N${R1}"; VP = f"$O${R0}:$O${R1}"; VJ = f"$P${R0}:$P${R1}"
A = [
    (5, "Observaciones de precio", f"=COUNT({VP})", "0", "", "días"),
    (6, "Rendimientos diarios", f"=COUNT({VJ})", "0", "", "días"),
    (7, "σ realizada anualizada (decisión → último día)", f"=STDEV({VJ})*SQRT({p('dh')})", P2, "", "anual"),
    (8, "σ de la decisión (segunda entrega)", f"={p('s0')}", P2, "", "anual"),
    (9, "σ realizada / σ de la decisión", "=B7/B8", N2, "", "veces"),
    (10, "Precio máximo", f"=MAX({VP})", N2, f"=INDEX({VR},MATCH(B10,{VP},0))", "EUR/MWh"),
    (11, "Alza máxima frente a F0", f"=B10/{p('F0')}-1", P1, "", "fracción"),
    (12, "Precio mínimo", f"=MIN({VP})", N2, f"=INDEX({VR},MATCH(B12,{VP},0))", "EUR/MWh"),
    (13, "Caída máxima frente a F0", f"=B12/{p('F0')}-1", P1, "", "fracción"),
    (14, "Mínimo posterior al máximo", f"=MIN(INDEX({VP},MATCH(C10,{VR},0)):$O${R1})", N2, f"=INDEX({VR},MATCH(C10,{VR},0)-1+MATCH(B14,INDEX({VP},MATCH(C10,{VR},0)):$O${R1},0))", "EUR/MWh"),
    (15, "Caída desde el máximo hasta ese mínimo", "=B14/B10-1", P1, "", "fracción"),
    (16, "Precio en el último día de negociación", f"=INDEX({VP},{n})", N2, f"=INDEX({VR},{n})", "EUR/MWh"),
    (17, "Variación total decisión → último día", f"=B16/{p('F0')}-1", P1, "", "fracción"),
    (18, "Días con F > K", f"=COUNTIF({VP},\">\"&{p('K')})", "0", "", "días"),
    (19, "Días con F > punto de equilibrio de la call", f"=COUNTIF({VP},\">\"&{p('be')})", "0", "", "días"),
    (20, "Días con F por encima del escenario +30 % de la segunda entrega", f"=COUNTIF({VP},\">\"&{p('F0')}*(1+{p('shock')}))", "0", "", "días"),
    (21, "Proporción de días con F > +30 %", "=B20/B5", P1, "", "fracción"),
    (22, "Desviaciones estándar del máximo bajo el supuesto de la decisión", f"=LN(B10/{p('F0')})/({p('s0')}*SQRT((C10-{p('t0')})/365))", N2, "", "z = ln(Fmáx/F0)/(σ0√t)"),
    (23, "P(F_T > +30 %) al vencimiento según el modelo de la decisión", f"=1-NORMSDIST((LN(1+{p('shock')})+0.5*{p('s0')}^2*{p('T')})/({p('s0')}*SQRT({p('T')})))", P1, "", "lognormal, sin deriva"),
    (24, "P(F_T > F_T observado) según el modelo de la decisión", f"=1-NORMSDIST((LN(COBERTURAS!$C$21/{p('F0')})+0.5*{p('s0')}^2*{p('T')})/({p('s0')}*SQRT({p('T')})))", P2, "", "lognormal, sin deriva"),
    (25, "Rendimiento diario máximo", f"=MAX({VJ})", P2, f"=INDEX({VR},MATCH(B25,{VJ},0))", "log"),
    (26, "Rendimiento diario mínimo", f"=MIN({VJ})", P2, f"=INDEX({VR},MATCH(B26,{VJ},0))", "log"),
]
for rr, lab, f, fmt, fd, unit in A:
    put(ws, f"A{rr}", lab, wrap=True)
    put(ws, f"B{rr}", f, fmt)
    if fd:
        put(ws, f"C{rr}", fd, DF)
    put(ws, f"D{rr}", unit)

section(ws, 28, "B. Escenarios de la segunda entrega frente a la trayectoria observada", 1, 6)
header(ws, 29, ["Escenario", "Precio umbral (EUR/MWh)", "¿Se alcanzó?", "Primera fecha", "Días más allá del umbral", "Comentario"])
for j, s in enumerate([-0.3, -0.2, -0.1, 0.1, 0.2, 0.3]):
    rr = 30 + j
    put(ws, f"A{rr}", s, P1)
    put(ws, f"B{rr}", f"={p('F0')}*(1+A{rr})", N2)
    if s > 0:
        put(ws, f"C{rr}", f"=IF(MAX({VP})>=B{rr},\"Sí\",\"No\")")
        put(ws, f"D{rr}", f"=IF(C{rr}=\"Sí\",INDEX({VR},COUNTIF($S${R0}:$S${R1},\"<\"&B{rr})+1),\"\")", DF)
        put(ws, f"E{rr}", f"=COUNTIF({VP},\">=\"&B{rr})", "0")
    else:
        put(ws, f"C{rr}", f"=IF(MIN({VP})<=B{rr},\"Sí\",\"No\")")
        put(ws, f"D{rr}", f"=IF(C{rr}=\"Sí\",INDEX({VR},COUNTIF($T${R0}:$T${R1},\">\"&B{rr})+1),\"\")", DF)
        put(ws, f"E{rr}", f"=COUNTIF({VP},\"<=\"&B{rr})", "0")
rr = 36
put(ws, f"A{rr}", "Punto de equilibrio de la call", )
put(ws, f"B{rr}", f"={p('be')}", N2)
put(ws, f"C{rr}", f"=IF(MAX({VP})>=B{rr},\"Sí\",\"No\")")
put(ws, f"D{rr}", f"=IF(C{rr}=\"Sí\",INDEX({VR},COUNTIF($S${R0}:$S${R1},\"<\"&B{rr})+1),\"\")", DF)
put(ws, f"E{rr}", f"=COUNTIF({VP},\">=\"&B{rr})", "0")
put(ws, "F30", "Las caídas de −10 % o más no se observaron: el mínimo fue el 25-feb-2022.", italic=True)
put(ws, "F35", "El alza máxima multiplicó por más de 17 el escenario extremo de la segunda entrega.", italic=True)

section(ws, 38, "C. Mayores movimientos diarios (rendimiento logarítmico)", 1, 6)
header(ws, 39, ["Orden", "Alza", "Fecha", "Caída", "Fecha", "Precio tras la caída"])
for k in range(1, 6):
    rr = 39 + k
    put(ws, f"A{rr}", k, "0")
    put(ws, f"B{rr}", f"=LARGE({VJ},A{rr})", P2)
    put(ws, f"C{rr}", f"=INDEX({VR},MATCH(B{rr},{VJ},0))", DF)
    put(ws, f"D{rr}", f"=SMALL({VJ},A{rr})", P2)
    put(ws, f"E{rr}", f"=INDEX({VR},MATCH(D{rr},{VJ},0))", DF)
    put(ws, f"F{rr}", f"=INDEX({VP},MATCH(D{rr},{VJ},0))", N2)

section(ws, 46, "D. Volatilidad y variación por mes", 1, 8)
header(ws, 47, ["Mes", "Primera fila", "Última fila", "Precio al cierre del mes", "Variación del mes", "σ anualizada del mes", "Máximo del mes", "Mínimo del mes"])
for j, m in enumerate(range(2, 13)):
    rr = 48 + j
    put(ws, f"A{rr}", dt.datetime(2022, m, 1), r"mmm\-yyyy")
    put(ws, f"B{rr}", f"=MAX(2,COUNTIF({VR},\"<\"&A{rr})+1)", "0")
    put(ws, f"C{rr}", f"=COUNTIF({VR},\"<=\"&EOMONTH(A{rr},0))", "0")
    put(ws, f"D{rr}", f"=INDEX({VP},C{rr})", N2)
    put(ws, f"E{rr}", f"=D{rr}/INDEX({VP},B{rr}-1)-1", P1)
    put(ws, f"F{rr}", f"=IF(C{rr}-B{rr}>=1,STDEV(INDEX({VJ},B{rr}):INDEX({VJ},C{rr}))*SQRT({p('dh')}),\"\")", P1)
    put(ws, f"G{rr}", f"=MAX(INDEX({VP},B{rr}):INDEX({VP},C{rr}))", N2)
    put(ws, f"H{rr}", f"=MIN(INDEX({VP},B{rr}):INDEX({VP},C{rr}))", N2)
put(ws, "A59", "Febrero solo incluye 24 a 28-feb (posterior a la decisión): su σ usa 3 rendimientos y es indicativa.", italic=True)

section(ws, 61, "E. Episodios de alta volatilidad y cambios de tendencia (fechas de inicio y fin son entradas; el resto, fórmulas)", 1, 11)
header(ws, 62, ["Episodio", "Inicio", "Fin", "Precio inicial", "Precio final", "Variación", "Máximo", "Mínimo", "σ anualizada", "Mayor alza diaria", "Mayor caída diaria"])
EP = [
    ("1. Invasión rusa de Ucrania y primer choque de gas", dt.datetime(2022, 2, 23), dt.datetime(2022, 3, 8)),
    ("2. Alza gradual de marzo a junio", dt.datetime(2022, 3, 8), dt.datetime(2022, 6, 10)),
    ("3. Reducción de flujos de Nord Stream 1 (junio)", dt.datetime(2022, 6, 10), dt.datetime(2022, 6, 30)),
    ("4. Escalada hasta el máximo histórico", dt.datetime(2022, 6, 30), dt.datetime(2022, 8, 26)),
    ("5. Desplome tras el máximo e intervención de la UE", dt.datetime(2022, 8, 26), dt.datetime(2022, 9, 30)),
    ("6. Normalización del cuarto trimestre", dt.datetime(2022, 9, 30), dt.datetime(2022, 12, 28)),
]
for j, (lab, d1, d2) in enumerate(EP):
    rr = 63 + j
    put(ws, f"A{rr}", lab, wrap=True)
    put(ws, f"B{rr}", d1, DF)
    put(ws, f"C{rr}", d2, DF)
    i1 = f"MATCH(B{rr},{VR},1)"
    i2 = f"MATCH(C{rr},{VR},1)"
    put(ws, f"D{rr}", f"=INDEX({VP},{i1})", N2)
    put(ws, f"E{rr}", f"=INDEX({VP},{i2})", N2)
    put(ws, f"F{rr}", f"=E{rr}/D{rr}-1", P1)
    put(ws, f"G{rr}", f"=MAX(INDEX({VP},{i1}):INDEX({VP},{i2}))", N2)
    put(ws, f"H{rr}", f"=MIN(INDEX({VP},{i1}):INDEX({VP},{i2}))", N2)
    put(ws, f"I{rr}", f"=STDEV(INDEX({VJ},{i1}+1):INDEX({VJ},{i2}))*SQRT({p('dh')})", P1)
    put(ws, f"J{rr}", f"=MAX(INDEX({VJ},{i1}+1):INDEX({VJ},{i2}))", P1)
    put(ws, f"K{rr}", f"=MIN(INDEX({VJ},{i1}+1):INDEX({VJ},{i2}))", P1)
put(ws, "A70", "Fechas de los episodios elegidas por la propia serie (máximos, mínimos y giros) y contrastadas con los hechos descritos en el informe; los hechos externos se citan en FUENTES.", italic=True)

# bloque diario
put(ws, "N3", "Bloque diario", bold=True)
header(ws, 4, ["Fecha", "Cal-23 (EUR/MWh)", "Rend. log", "σ móvil 20 días (anual)", "σ de la decisión", "Máximo acumulado", "Mínimo acumulado", "Caída desde el máximo acumulado"], c1=14)
for i in range(n):
    rr = R0 + i
    put(ws, f"N{rr}", f"=DATOS_REALES!A{rr}", DF)
    put(ws, f"O{rr}", f"=DATOS_REALES!B{rr}", N2)
    if i > 0:
        put(ws, f"P{rr}", f"=DATOS_REALES!G{rr}", N4)
    if i >= 20:
        put(ws, f"Q{rr}", f"=STDEV(P{rr-19}:P{rr})*SQRT({p('dh')})", P1)
    else:
        put(ws, f"Q{rr}", "=NA()", P1)
    put(ws, f"R{rr}", f"={p('s0')}", P1)
    put(ws, f"S{rr}", f"=MAX($O${R0}:O{rr})", N2)
    put(ws, f"T{rr}", f"=MIN($O${R0}:O{rr})", N2)
    put(ws, f"U{rr}", f"=O{rr}/S{rr}-1", P1)
    # σ móvil de 60 días con la historia previa a la decisión (solo información disponible en cada fecha)
    if i == 0:
        put(ws, f"V{rr}", f"=STDEV(E2_DATOS_MERCADO!$D$241:$D$300)*SQRT({p('dh')})", P1)
    elif i < 60:
        put(ws, f"V{rr}", f"=STDEV(E2_DATOS_MERCADO!$D${241+i}:$D$300,$P${R0+1}:P{rr})*SQRT({p('dh')})", P1)
    else:
        put(ws, f"V{rr}", f"=STDEV(P{rr-59}:P{rr})*SQRT({p('dh')})", P1)
ws.cell(4, 22).value = "σ móvil 60 días con historia previa (anual)"
ws.cell(4, 22).font = F_B
ws.cell(4, 22).border = Border(bottom=med)
ws.cell(4, 22).alignment = Alignment(wrap_text=True, vertical="bottom")


def b76(F, K, tau, sig, r):
    d1 = f"((LN({F}/{K})+0.5*{sig}^2*{tau})/({sig}*SQRT({tau})))"
    return f"EXP(-{r}*{tau})*({F}*NORMSDIST({d1})-{K}*NORMSDIST({d1}-{sig}*SQRT({tau})))"


section(ws, 72, "F. Valor teórico de la call en fechas clave con tres volatilidades (EUR/MWh; vencimiento base)", 1, 9)
header(ws, 73, ["Fecha", "Cal-23 (EUR/MWh)", "τ (años)", "σ 60 días en la fecha", "Con σ de la decisión", "Con σ 60 días en la fecha", "Con σ realizada (ex post)", "Valor intrínseco", "Nota"])
KEYD = [
    (74, f"={p('t0')}", "Decisión: valor = prima de cada σ"),
    (75, "=DATE(2022,6,30)", "Fin del 1S 2022"),
    (76, "=$C$10", "Máximo del Cal-23"),
    (77, "=DATE(2022,9,30)", "Tras el desplome"),
    (78, "=DATE(2022,10,31)", ""),
    (79, f"={p('veex')}", "Último día de la opción en EEX"),
]
for rr, d, note in KEYD:
    put(ws, f"A{rr}", d, DF)
    put(ws, f"B{rr}", f"=INDEX({VP},MATCH(A{rr},{VR},0))", N2)
    put(ws, f"C{rr}", f"=({p('vb')}-A{rr})/365", N4)
    put(ws, f"D{rr}", f"=INDEX($V${R0}:$V${R1},MATCH(A{rr},{VR},0))", P1)
    put(ws, f"E{rr}", "=" + b76(f"B{rr}", p('K'), f"C{rr}", p('s0'), p('r')), N2)
    put(ws, f"F{rr}", "=" + b76(f"B{rr}", p('K'), f"C{rr}", f"D{rr}", p('r')), N2)
    put(ws, f"G{rr}", "=" + b76(f"B{rr}", p('K'), f"C{rr}", "$B$7", p('r')), N2)
    put(ws, f"H{rr}", f"=MAX(B{rr}-{p('K')},0)", N2)
    put(ws, f"I{rr}", note, italic=True)
put(ws, "A81", "Efectivo acumulado de la call de 30 % en estilo futuro al máximo (EUR mill.) = volumen × (valor al máximo − valor en la decisión)", wrap=True)
for c in ["E", "F", "G"]:
    put(ws, f"{c}81", f"=COBERTURAS!$C$8*({c}76-{c}74)", N1)
put(ws, "A82", "La σ de 60 días usa en cada fecha solo rendimientos observados hasta esa fecha (incluye la historia previa al 23-feb-2022). Ninguna de las tres es una volatilidad implícita: son aproximaciones explícitas.", italic=True)
widths(ws, {"A": 52, "B": 13, "C": 13, "D": 14, "E": 13, "F": 13, "G": 13, "H": 13, "I": 12, "J": 12, "K": 12, "L": 3, "M": 3, "N": 13, "O": 12, "P": 11, "Q": 12, "R": 11, "S": 12, "T": 12, "U": 12, "V": 14})
ws.freeze_panes = "A5"

# =====================================================================================
# CEZ_REAL
# =====================================================================================
ws = wb["CEZ_REAL"]
title(ws, "ČEZ en la realidad: coberturas, depósitos de margen y liquidez (información publicada por ČEZ)",
      "Todos los valores de esta hoja son observados en documentos de ČEZ (ver columna Fuente y la hoja FUENTES); las columnas calculadas se indican.")
section(ws, 3, "A. Ventas a plazo de la generación checa (estado de cobertura publicado)", 1, 16)
header(ws, 4, ["Fecha de corte", "Publicado", "2023 vendido (TWh)", "2023 precio (EUR/MWh)", "2023 % de entregas", "2024 vendido (TWh)", "2024 precio (EUR/MWh)", "2024 %",
               "2025 vendido (TWh)", "2025 precio (EUR/MWh)", "2025 %", "Fuente", "Δ 2023 vendido (TWh, calc.)", "Precio implícito de las ventas 2023 añadidas (EUR/MWh, calc.)",
               "Δ 2024 vendido (TWh, calc.)", "Precio implícito de las ventas 2024 añadidas (EUR/MWh, calc.)"])
H = [
    (dt.datetime(2021, 9, 30), dt.datetime(2021, 11, 9), 22.3, 54.3, 0.49, 9.4, 56.1, 0.21, 1.9, 58.4, 0.04, "ČEZ, resultados 3T 2021, diap. 8"),
    (dt.datetime(2021, 12, 31), dt.datetime(2022, 3, 15), 26.4, 61.5, 0.58, 11.8, 61.8, 0.28, 2.6, 64.6, 0.06, "ČEZ, resultados 2021 (15-mar-2022), diap. 27"),
    (dt.datetime(2022, 3, 31), dt.datetime(2022, 5, 10), 29.3, 70.9, 0.61, 14.0, 69.2, 0.32, 4.1, 76.3, 0.10, "ČEZ, resultados 1T 2022 (10-may-2022), diap. 17"),
    (dt.datetime(2022, 6, 30), dt.datetime(2022, 8, 9), 33.0, 90.5, 0.70, 17.2, 88.7, 0.36, 6.2, 101.7, 0.13, "ČEZ, resultados 1S 2022, diap. 23"),
    (dt.datetime(2022, 9, 30), dt.datetime(2022, 11, 10), 35.2, 108, 0.73, 20.7, 120, 0.44, 8.5, 126, 0.18, "ČEZ, resultados 1T-3T 2022 (10-nov-2022), diap. 21"),
    (dt.datetime(2022, 12, 31), dt.datetime(2023, 3, 21), 35.9, 117, 0.75, 21.2, 120, 0.47, 9.2, 129, 0.21, "ČEZ, resultados 2022, diap. 20; Informe anual 2022, nota 18.3"),
]
for j, h in enumerate(H):
    rr = 5 + j
    put(ws, f"A{rr}", h[0], DF); put(ws, f"B{rr}", h[1], DF)
    for c, v, fmt in zip("CDEFGHIJK", h[2:11], [N1, N1, P1, N1, N1, P1, N1, N1, P1]):
        put(ws, f"{c}{rr}", v, fmt)
    put(ws, f"L{rr}", h[11], wrap=True)
    if j > 0:
        put(ws, f"M{rr}", f"=C{rr}-C{rr-1}", N1)
        put(ws, f"N{rr}", f"=IF(M{rr}>0,(C{rr}*D{rr}-C{rr-1}*D{rr-1})/M{rr},\"\")", N1)
        put(ws, f"O{rr}", f"=F{rr}-F{rr-1}", N1)
        put(ws, f"P{rr}", f"=IF(O{rr}>0,(F{rr}*G{rr}-F{rr-1}*G{rr-1})/O{rr},\"\")", N1)
put(ws, "A11", "Publicado: fecha de la presentación. La cifra de 31-dic-2021 (26,4 TWh) se publicó el 15-mar-2022, después de la decisión: no podía usarse el 23-feb-2022. Precios implícitos aproximados por el redondeo de las cifras publicadas.", italic=True)
put(ws, "A12", "Todas las presentaciones se verificaron en cez.cz (fechas de portada). Las cifras de la decisión (30-sep-2021) son las únicas publicadas antes del 23-feb-2022.", italic=True)

section(ws, 14, "B. Depósitos de margen de ČEZ en bolsas y con contrapartes (observados)", 1, 8)
header(ws, 15, ["Fecha", "Depósitos (CZK mil mill.)", "Precisión", "Fuente", "Cal-23 en la fecha (EUR/MWh, calc.)", "Margen modelado con la θ seleccionada, desde la decisión (CZK mil mill., calc.)"])
DEP = [
    (dt.datetime(2022, 3, 8), 100, "más de", "ČEZ, 1T 2022, diap. 6"),
    (dt.datetime(2022, 3, 31), 60, "menos de", "ČEZ, 1T 2022, diap. 6"),
    (dt.datetime(2022, 6, 30), 63, "exacto", "ČEZ, 1S 2022, diap. 11"),
    (dt.datetime(2022, 8, 2), 89, "exacto", "ČEZ, 1S 2022, diap. 11"),
    (dt.datetime(2022, 8, 26), 195, "máximo de agosto", "ČEZ, resultados 2022, diap. 18; Informe anual 2022, p. 110"),
    (dt.datetime(2022, 9, 30), 149, "exacto", "ČEZ, 1T-3T 2022, diap. 13"),
    (dt.datetime(2022, 10, 31), 116, "exacto", "ČEZ, 1T-3T 2022, diap. 13"),
    (dt.datetime(2022, 12, 30), 76, "exacto", "ČEZ, resultados 2022, diap. 18"),
    (dt.datetime(2023, 3, 13), 32, "exacto", "ČEZ, resultados 2022, diap. 18"),
]
for j, d in enumerate(DEP):
    rr = 16 + j
    put(ws, f"A{rr}", d[0], DF); put(ws, f"B{rr}", d[1], N0); put(ws, f"C{rr}", d[2]); put(ws, f"D{rr}", d[3], wrap=True)
    put(ws, f"E{rr}", f"=IF(A{rr}-DATOS_REALES!$A${R1}<=3,INDEX({DR('B')},MATCH(A{rr},{DR('A')},1)),\"\")", N2)
    put(ws, f"F{rr}", f"=IF(A{rr}-DATOS_REALES!$A${R1}<=3,{p('thsel')}*INDEX(LIQUIDEZ!$S${R0}:$S${R1},MATCH(A{rr},LIQUIDEZ!$L${R0}:$L${R1},1))/1000,\"\")", N1)
put(ws, "A25", "Columnas E y F del 30-dic-2022 usan el último dato del Cal-23 (28-dic-2022). Fecha del máximo: ČEZ informa el pico de CZK 195 mil millones en agosto de 2022 junto con el máximo de precios del 26-ago-2022; la fecha exacta del depósito máximo es aproximada.", italic=True)

section(ws, 27, "C. Liquidez disponible publicada por ČEZ (CZK mil millones)", 1, 7)
header(ws, 28, ["Fecha", "Efectivo", "Líneas de crédito", "Contratado con el Estado checo", "Total publicado", "Total calculado", "Fuente"])
LQ = [
    (dt.datetime(2022, 6, 30), 46, 46, 0, 92, "ČEZ, 1S 2022, diap. 11"),
    (dt.datetime(2022, 8, 2), 65, 46, 25, 136, "ČEZ, 1S 2022, diap. 11"),
    (dt.datetime(2022, 9, 30), 79, 46, 0, 125, "ČEZ, 1T-3T 2022, diap. 13"),
    (dt.datetime(2022, 10, 31), 90, 47, 0, 137, "ČEZ, 1T-3T 2022, diap. 13"),
    (dt.datetime(2022, 12, 30), 47, 69, 0, 115, "ČEZ, resultados 2022, diap. 18"),
    (dt.datetime(2023, 3, 13), 81, 92, 0, 173, "ČEZ, resultados 2022, diap. 18"),
]
for j, d in enumerate(LQ):
    rr = 29 + j
    put(ws, f"A{rr}", d[0], DF)
    for c, v in zip("BCDE", d[1:5]):
        put(ws, f"{c}{rr}", v, N0)
    put(ws, f"F{rr}", f"=B{rr}+C{rr}+D{rr}", N0)
    put(ws, f"G{rr}", d[5])
put(ws, "A35", "Referencia de la segunda entrega: CZK 39,4 mil millones al 30-sep-2021 (E2_PARAMETROS!B53). Diferencias entre total publicado y calculado: redondeo de ČEZ.", italic=True)

section(ws, 37, "D. Medidas de liquidez y de gestión de riesgos (2022-2023)", 1, 6)
header(ws, 38, ["Medida", "Fecha", "Monto", "Unidad", "Monto (CZK mil mill., calc.)", "Fuente"])
MED = [
    ("Préstamo del Ministerio de Finanzas checo para depósitos de margen (EUR 2.000 mill. dispuestos el 13-jul; utilizado en su totalidad en agosto)", dt.datetime(2022, 7, 13), 3000, "EUR mill.", "Informe anual 2022, pp. 20 y 111"),
    ("Líneas de crédito comprometidas disponibles al 31-dic-2021", dt.datetime(2021, 12, 31), 15.2, "CZK mil mill.", "Informe anual 2022, nota 18.2, p. 277"),
    ("Líneas de crédito comprometidas disponibles al 31-dic-2022 (aumento de aprox. 50 % durante 2022)", dt.datetime(2022, 12, 31), 50.3, "CZK mil mill.", "Informe anual 2022, p. 111 y nota 18.2, p. 277"),
    ("Bono vinculado a sostenibilidad (5 años)", dt.datetime(2022, 4, 30), 600, "EUR mill.", "Informe anual 2022, p. 111"),
    ("Disposición del préstamo del BEI firmado a fines de 2021", dt.datetime(2022, 12, 31), 400, "EUR mill.", "Informe anual 2022, p. 111"),
    ("Schuldscheindarlehen (fin de 2022 y ene-feb 2023)", dt.datetime(2023, 2, 28), 500, "EUR mill.", "Informe anual 2022, p. 111"),
    ("Pago en pocas horas por requerimientos de margen durante agosto", dt.datetime(2022, 8, 26), 50, "CZK mil mill.", "ČEZ, resultados 2022, diap. 18"),
    ("Dividendo pagado con fecha diferida al 1-nov-2022 (para cubrir agosto-septiembre)", dt.datetime(2022, 11, 1), 25.4, "CZK mil mill.", "Informe anual 2022, p. 111"),
    ("Valor razonable de los derivados de cobertura de flujos (futuros y forwards de venta en Alemania), 31-dic-2022", dt.datetime(2022, 12, 31), -73096, "CZK mill.", "Informe anual 2022, nota 18.3, p. 277"),
    ("Ídem al 31-dic-2021", dt.datetime(2021, 12, 31), -77985, "CZK mill.", "Informe anual 2022, nota 18.3, p. 277"),
]
for j, m in enumerate(MED):
    rr = 39 + j
    put(ws, f"A{rr}", m[0], wrap=True); put(ws, f"B{rr}", m[1], DF); put(ws, f"C{rr}", m[2], N1); put(ws, f"D{rr}", m[3])
    if m[3] == "EUR mill.":
        put(ws, f"E{rr}", f"=C{rr}*VLOOKUP(MIN(B{rr},DATOS_REALES!$K${FXR1}),DATOS_REALES!$K${R0}:$L${FXR1},2,TRUE)/1000", N1)
    elif m[3] == "CZK mill.":
        put(ws, f"E{rr}", f"=C{rr}/1000", N1)
    else:
        put(ws, f"E{rr}", f"=C{rr}", N1)
    put(ws, f"F{rr}", m[4], wrap=True)
put(ws, "A49", "Fechas de las emisiones aproximadas al mes informado. El monto en CZK usa el fixing del ČNB de la fecha (o el último disponible).", italic=True)

section(ws, 51, "E. Cambios en la política de cobertura (textual, ČEZ)", 1, 4)
header(ws, 52, ["Periodo", "Decisión publicada", "Fuente", "Implicación"])
POL = [
    ("1T 2022", "El Comité de Riesgos limitó temporalmente la cobertura mediante contratos que exigen margen (ventas en bolsa), reduciendo el ritmo de ventas anticipadas.", "ČEZ, 1T 2022, diap. 17", "La liquidez pasó a condicionar la cobertura."),
    ("2T 2022", "Optimización de posiciones en bolsas europeas y con contrapartes (reducción de depósitos en más de CZK 10 mil millones); compensación multilateral de márgenes.", "ČEZ, 1S 2022, diap. 8 y 11", "Gestión activa de garantías."),
    ("Agosto de 2022", "Se suspendió la cobertura de la generación mediante contratos en bolsas de energía y se redujo la exposición de trading en bolsa.", "ČEZ, 1T-3T 2022, diap. 21; resultados 2022, diap. 20", "Respuesta al peor momento de liquidez."),
    ("1T 2023", "Se restableció la cobertura al ritmo original, con límites ligados a la evolución de precios para gestionar el riesgo de liquidez de los márgenes.", "ČEZ, resultados 2022, diap. 20", "Cambio permanente de la política de riesgo."),
    ("2022", "Posibilidad de sustituir parcialmente depósitos de margen por garantías bancarias.", "Informe anual 2022, p. 111", "Menor uso de efectivo por garantía."),
]
for j, m in enumerate(POL):
    rr = 53 + j
    for c, v in zip("ABCD", m):
        put(ws, f"{c}{rr}", v, wrap=True)

section(ws, 59, "F. Resultado de 2023 previsto por ČEZ (marzo de 2023)", 1, 4)
header(ws, 60, ["Concepto", "Valor", "Unidad", "Fuente"])
OUT23 = [
    ("Precio realizado esperado de la generación checa 2023 (punto central)", 130, "EUR/MWh", "ČEZ, resultados 2022, diap. 19"),
    ("Rango del precio realizado esperado 2023: mínimo", 120, "EUR/MWh", "Ídem"),
    ("Rango del precio realizado esperado 2023: máximo", 160, "EUR/MWh", "Ídem"),
    ("Posición abierta 2023: mínimo", 0.17, "fracción de entregas", "Ídem"),
    ("Posición abierta 2023: máximo", 0.23, "fracción de entregas", "Ídem"),
    ("Impuesto extraordinario checo 2023 (efecto en EBITDA): mínimo", -25, "CZK mil mill.", "Ídem"),
    ("Impuesto extraordinario checo 2023: máximo", -20, "CZK mil mill.", "Ídem"),
    ("Gravamen sobre ingresos por encima de topes (2023): mínimo", -12, "CZK mil mill.", "Ídem"),
    ("Gravamen sobre ingresos por encima de topes (2023): máximo", -8, "CZK mil mill.", "Ídem"),
]
for j, m in enumerate(OUT23):
    rr = 61 + j
    put(ws, f"A{rr}", m[0], wrap=True); put(ws, f"B{rr}", m[1], P1 if "fracción" in m[2] else N0); put(ws, f"C{rr}", m[2]); put(ws, f"D{rr}", m[3])
section(ws, 71, "G. Lo que no se encontró en las fuentes", 1, 4)
put(ws, "A72", "No hay evidencia documental de que ČEZ comprara opciones call para cubrir la generación: los instrumentos de cobertura informados son futuros y forwards de venta (nota 18.3). Las opciones aparecen solo dentro del trading por cuenta propia (9 % del margen de trading de 2022 incluye emisiones, opciones y operaciones estructuradas; Informe anual 2022, p. 83).", wrap=True)
put(ws, "A73", "No se publican márgenes diarios ni la fracción de las ventas sujeta a garantías en efectivo: θ no es observable y se calibra en LIQUIDEZ.", wrap=True)
widths(ws, {"A": 46, "B": 13, "C": 13, "D": 22, "E": 13, "F": 13, "G": 13, "H": 10, "I": 11, "J": 11, "K": 9, "L": 36, "M": 12, "N": 16, "O": 12, "P": 16})
for rr in (72, 73):
    ws.merge_cells(f"A{rr}:L{rr}")
    ws.row_dimensions[rr].height = 45
section(ws, 75, "H. Resultado observado de 2023 (ČEZ, resultados 2023, publicado el 21-mar-2024)", 1, 4)
header(ws, 76, ["Concepto", "Valor", "Unidad", "Fuente"])
R23 = [
    (77, "Electricidad vendida de la generación checa en 2023", 43.5, N1, "TWh", "ČEZ, resultados 2023, diap. 12"),
    (78, "Precio medio de venta realizado en 2023", 126, N1, "EUR/MWh", "ČEZ, resultados 2023, diap. 12"),
    (79, "Impuesto extraordinario (windfall tax) de 2023", 30.1, N1, "CZK mil mill.", "ČEZ, resultados 2023, diap. 12"),
    (80, "Gravamen sobre ingresos excedentes de la generación en 2023", 10.0, N1, "CZK mil mill.", "ČEZ, resultados 2023, diap. 12"),
    (81, "Depósitos de margen recuperados durante 2023 (flujo de caja)", 56.6, N1, "CZK mil mill.", "ČEZ, resultados 2023, diap. 46"),
    (82, "Precio realizado 2023 menos spot medio DE-LU de 2023 (calc.)", f"=B78-{SPOT23}", N1, "EUR/MWh", "CONTEXTO!J5"),
    (83, "Precio realizado 2023 menos Cal-23 en la decisión (calc.)", f"=B78-{p('F0')}", N1, "EUR/MWh", "PARAMETROS"),
]
for rr, lab, v, fmt, unit, src in R23:
    put(ws, f"A{rr}", lab, wrap=True); put(ws, f"B{rr}", v, fmt); put(ws, f"C{rr}", unit); put(ws, f"D{rr}", src)
section(ws, 85, "I. Coberturas vigentes a fines de 2023: la política de ventas anticipadas continuó (ČEZ, resultados 2023, diap. 19)", 1, 5)
header(ws, 86, ["Año de entrega", "Vendido al 31-dic-2023 (TWh)", "Precio (EUR/MWh)", "Proporción cubierta al 29-feb-2024", "Fuente"])
H23 = [(2024, 39.4, 129, 0.94), (2025, 26.0, 125, 0.65), (2026, 10.7, 107, 0.29), (2027, 2.5, 92, 0.07)]
for j, (y, v, pr, sh) in enumerate(H23):
    rr = 87 + j
    put(ws, f"A{rr}", y, "0"); put(ws, f"B{rr}", v, N1); put(ws, f"C{rr}", pr, N0); put(ws, f"D{rr}", sh, P1)
    put(ws, f"E{rr}", "ČEZ, resultados 2023, diap. 19 (proporciones aproximadas «~»)")

# =====================================================================================
# LIQUIDEZ
# =====================================================================================
ws = wb["LIQUIDEZ"]
title(ws, "Impacto en caja: prima, márgenes de las ventas heredadas, flujos de la opción y peor momento de liquidez",
      "+ = efectivo consumido (salida); − = entrada. Margen modelado = θ × cambio de valor de las ventas 2023 y 2024 desde la decisión. Bloque diario en las columnas L a AH. Escenarios, no márgenes observados.")
section(ws, 3, "A. Insumos", 1, 6)
header(ws, 4, ["Concepto", "Valor", "Unidad", "Fuente"])
ins = [
    (5, "θ seleccionada (trayectoria diaria)", f"={p('thsel')}", P1, "fracción", "PARAMETROS"),
    (6, "Liquidez de referencia de la segunda entrega", f"={p('liq')}", N0, "CZK mill.", "E2 (30-sep-2021)"),
    (7, "Liquidez publicada por ČEZ al 30-jun-2022", "=CEZ_REAL!$E$29*1000", N0, "CZK mill.", "CEZ_REAL (observado)"),
    (8, "Liquidez publicada por ČEZ al 2-ago-2022 (con el préstamo estatal)", "=CEZ_REAL!$E$30*1000", N0, "CZK mill.", "CEZ_REAL (observado)"),
    (9, "Vencimiento seleccionado", f"={p('vsel')}", DF, "fecha", "PARAMETROS"),
    (10, "Tipo de cambio al vencimiento", "=COBERTURAS!$C$27", N3, "CZK por EUR", "COBERTURAS"),
]
for rr, lab, f, fmt, unit, src in ins:
    put(ws, f"A{rr}", lab, wrap=True); put(ws, f"B{rr}", f, fmt); put(ws, f"C{rr}", unit); put(ws, f"D{rr}", src)

STRATS = [("AA", "Sin nueva cobertura"), ("AB", "Call 30 %, estilo prima"), ("AC", "Call 70 %, estilo prima"), ("AD", "Call 100 %, estilo prima"),
          ("AE", "Call 30 %, estilo futuro"), ("AF", "Call 70 %, estilo futuro"), ("AG", "Call 100 %, estilo futuro")]
section(ws, 12, "B. Peor momento modelado con la θ seleccionada (CZK mill.)", 1, 9)
header(ws, 13, ["Estrategia", "Necesidad máxima de caja", "Fecha del peor momento", "Holgura frente a la liquidez de referencia", "Holgura frente a la liquidez de ČEZ al 2-ago-2022",
                "Necesidad a la fecha del máximo del Cal-23", "Necesidad al vencimiento", "Necesidad al último día", "Efectivo de la opción al peor momento"])
for j, (cc, lab) in enumerate(STRATS):
    rr = 14 + j
    rng = f"${cc}${R0}:${cc}${R1}"
    put(ws, f"A{rr}", lab)
    put(ws, f"B{rr}", f"=MAX({rng})", N0)
    put(ws, f"C{rr}", f"=INDEX($L${R0}:$L${R1},MATCH(B{rr},{rng},0))", DF)
    put(ws, f"D{rr}", f"=$B$6-B{rr}", N0)
    put(ws, f"E{rr}", f"=$B$8-B{rr}", N0)
    put(ws, f"F{rr}", f"=INDEX({rng},MATCH(VOLATILIDAD!$C$10,$L${R0}:$L${R1},0))", N0)
    put(ws, f"G{rr}", f"=INDEX({rng},MATCH($B$9,$L${R0}:$L${R1},1))", N0)
    put(ws, f"H{rr}", f"=INDEX({rng},{n})", N0)
    put(ws, f"I{rr}", f"=B{rr}-INDEX($AA${R0}:$AA${R1},MATCH(C{rr},$L${R0}:$L${R1},0))", N0)
put(ws, "A21", "Columna I: diferencia entre la necesidad de la estrategia y la de no cubrirse en la misma fecha (+ = la opción consume caja; − = la opción aporta caja).", italic=True)

section(ws, 23, "C. Necesidad máxima de caja por θ y estrategia (CZK mil millones; peor momento de cada combinación)", 1, 9)
header(ws, 24, ["θ"] + [s[1] for s in STRATS] + ["Fecha del peor momento sin cobertura"])
PRM = {"AB": "U", "AC": "V", "AD": "W", "AE": "X", "AF": "Y", "AG": "Z"}
for j, th in enumerate(["th1", "th2", "th3", "th4"]):
    rr = 25 + j
    put(ws, f"A{rr}", f"={p(th)}", P1)
    for k, (cc, lab) in enumerate(STRATS):
        col = COL(2 + k)
        if cc == "AA":
            expr = f"$A{rr}*$S${R0}:$S${R1}"
        else:
            oc = PRM[cc]
            expr = f"$A{rr}*$S${R0}:$S${R1}+${oc}${R0}:${oc}${R1}"
        put(ws, f"{col}{rr}", f"=MAX(INDEX({expr},0))/1000", N1)
    put(ws, f"I{rr}", f"=INDEX($L${R0}:$L${R1},MATCH(MAX(INDEX($A{rr}*$S${R0}:$S${R1},0)),INDEX($A{rr}*$S${R0}:$S${R1},0),0))", DF)
section(ws, 30, "Holgura frente a la liquidez de referencia de la segunda entrega (CZK mil millones)", 1, 9)
header(ws, 31, ["θ"] + [s[1] for s in STRATS])
for j in range(4):
    rr = 32 + j
    put(ws, f"A{rr}", f"=A{25+j}", P1)
    for k in range(7):
        col = COL(2 + k)
        put(ws, f"{col}{rr}", f"=$B$6/1000-{col}{25+j}", N1)

section(ws, 37, "D. Calibración de θ con los depósitos observados de ČEZ (estimación propia)", 1, 9)
header(ws, 38, ["Ventana", "Fecha inicial", "Fecha final", "Δ depósitos observados (CZK mil mill.)", "Δ margen modelado θ = 100 %, cartera E2 (CZK mil mill.)", "θ implícito, cartera E2",
                "Δ margen θ = 100 %, cartera publicada al inicio (CZK mil mill.)", "θ implícito, cartera publicada", "Nota"])
CAL = [
    ("Subida de junio al máximo", 18, 20, 7, "Cartera publicada al 30-jun-2022 (2023 y 2024)."),
    ("Subida de agosto (2-ago al máximo)", 19, 20, 7, "Ídem."),
    ("Caída del máximo al 30-sep", 20, 21, 7, "Cartera al 30-jun; ČEZ suspendió las ventas en bolsa en agosto."),
    ("Caída del máximo al 30-dic", 20, 23, 7, "Usa el Cal-23 del 28-dic (último dato)."),
]
for j, (lab, ra, rb, hr, note) in enumerate(CAL):
    rr = 39 + j
    put(ws, f"A{rr}", lab, wrap=True)
    put(ws, f"B{rr}", f"=CEZ_REAL!$A${ra}", DF)
    put(ws, f"C{rr}", f"=CEZ_REAL!$A${rb}", DF)
    put(ws, f"D{rr}", f"=CEZ_REAL!$B${rb}-CEZ_REAL!$B${ra}", N0)
    ia = f"MATCH(B{rr},$L${R0}:$L${R1},1)"; ib = f"MATCH(C{rr},$L${R0}:$L${R1},1)"
    put(ws, f"E{rr}", f"=(INDEX($S${R0}:$S${R1},{ib})-INDEX($S${R0}:$S${R1},{ia}))/1000", N0)
    put(ws, f"F{rr}", f"=D{rr}/E{rr}", P1)
    fxm = f"AVERAGE(INDEX($M${R0}:$M${R1},{ia}),INDEX($M${R0}:$M${R1},{ib}))"
    put(ws, f"G{rr}", f"=(CEZ_REAL!$C${5+3}*(INDEX($N${R0}:$N${R1},{ib})-INDEX($N${R0}:$N${R1},{ia}))+CEZ_REAL!$F${5+3}*(INDEX($O${R0}:$O${R1},{ib})-INDEX($O${R0}:$O${R1},{ia})))*{fxm}/1000", N0)
    put(ws, f"H{rr}", f"=D{rr}/G{rr}", P1)
    put(ws, f"I{rr}", note, italic=True, wrap=True)
put(ws, "A44", "θ implícito medio, cartera E2", bold=True); put(ws, "B44", "=AVERAGE(F39:F42)", P1)
put(ws, "A45", "θ implícito medio, cartera publicada", bold=True); put(ws, "B45", "=AVERAGE(H39:H42)", P1)
put(ws, "A46", "Los depósitos reales incluyen además emisiones, gas, entregas de 2022, trading propio, compensación entre posiciones y garantías bancarias: θ implícito no es un parámetro contractual, sino la fracción del cambio de valor de las ventas de electricidad que se tradujo en depósitos.", italic=True)

section(ws, 48, "E. Pérdida de valoración frente a salida de caja en el peor momento modelado (EUR mill.)", 1, 6)
header(ws, 49, ["Concepto", "Sin nueva cobertura", "Call 30 %", "Call 70 %", "Call 100 %", "Nota"])
iPK = f"MATCH(VOLATILIDAD!$C$10,$L${R0}:$L${R1},0)"
E = [
    (50, "Pérdida de valoración de la capa corta 2023 en el máximo", lambda c: f"=INDEX(BACKTEST!$I${R0}:$I${R1},{iPK})", "Independiente de θ"),
    (51, "Margen de variación con la θ seleccionada (ventas 2023 y 2024)", lambda c: f"=-$B$5*INDEX($R${R0}:$R${R1},{iPK})", "Salida de caja modelada"),
    (52, "Valor teórico de la call menos la prima en el máximo", lambda c: f"=INDEX(BACKTEST!${ {'B':'M','C':'J','D':'K','E':'L'}[c] }${R0}:${ {'B':'M','C':'J','D':'K','E':'L'}[c] }${R1},{iPK})" if c != "B" else "=0", "Ganancia económica no realizada"),
    (53, "Efectivo recibido de la call en el máximo: estilo prima", lambda c: "=0" if c == "B" else f"=-COBERTURAS!{c}$13", "Solo se pagó la prima"),
    (54, "Efectivo recibido de la call en el máximo: estilo futuro", lambda c: "=0" if c == "B" else f"={c}52", "Margen de variación a favor"),
]
for rr, lab, f, note in E:
    put(ws, f"A{rr}", lab, wrap=True)
    for c in ["B", "C", "D", "E"]:
        put(ws, f"{c}{rr}", f(c), N1)
    put(ws, f"F{rr}", note, italic=True)

section(ws, 56, "F. Márgenes del mercado alemán en 2022 y la alternativa de vender futuros descartada en la segunda entrega (ilustrativo)", 1, 6)
header(ws, 57, ["Concepto", "Valor", "Unidad", "Fuente"])
FUTALT = [
    (58, "Margen inicial / valor del contrato, electricidad alemana en EEX: inicio de 2021", f"={p('imr0')}", P1, "fracción", "BIS Bulletin 77 (PARAMETROS F)"),
    (59, "Ídem: máximo de 2022", f"={p('imr1')}", P1, "fracción", "BIS Bulletin 77"),
    (60, "Ídem: fines de 2022", f"={p('imr2')}", P1, "fracción", "BIS Bulletin 77"),
    (61, "Margen de referencia usado en la segunda entrega (CME, futuro mensual)", "=E2_PARAMETROS!$B$63", P1, "fracción del nocional", "E2_PARAMETROS!B63"),
    (62, "Futuro vendido sobre 6,69 TWh: margen de variación acumulado al máximo", f"=COBERTURAS!$C$8*(VOLATILIDAD!$B$10-{p('F0')})", N1, "EUR mill.", "volumen × (Fmáx − F0)"),
    (63, "Futuro vendido sobre 6,69 TWh: margen inicial al máximo con la razón máxima", f"=COBERTURAS!$C$8*VOLATILIDAD!$B$10*B59", N1, "EUR mill.", "volumen × Fmáx × razón máxima (ilustrativo)"),
    (64, "Total ilustrativo del futuro vendido al máximo", "=B62+B63", N1, "EUR mill.", "fila 62 + fila 63"),
    (65, "Total ilustrativo del futuro vendido al máximo", f"=B64*VLOOKUP(VOLATILIDAD!$C$10,DATOS_REALES!$K${R0}:$L${FXR1},2,TRUE)/1000", N1, "CZK mil mill.", "× EUR/CZK del 26-ago-2022"),
    (66, "Call de 30 % en estilo prima: efectivo exigido después de la prima", 0, N1, "EUR mill.", "Contract Specifications de EEX, A.4.2.1"),
]
for rr, lab, f, fmt, unit, src in FUTALT:
    put(ws, f"A{rr}", lab, wrap=True); put(ws, f"B{rr}", f, fmt); put(ws, f"C{rr}", unit); put(ws, f"D{rr}", src, italic=True)
put(ws, "A67", "BIS (2023): en electricidad alemana, las llamadas diarias de margen de variación llegaron a unos EUR 9.000 millones y las de margen inicial a casi EUR 6.000 millones en el máximo; el interés abierto cayó de unos 2.200 a 1.500 millones de MWh. Varios gobiernos crearon facilidades de liquidez (p. ej., EUR 19.000 millones a Uniper).", italic=True, wrap=True)
ws.merge_cells("A67:I67"); ws.row_dimensions[67].height = 45

# bloque diario
put(ws, "L3", "Bloque diario (CZK mill. salvo indicación)", bold=True)
dh = ["Fecha", "EUR/CZK", "Cal-23", "Cal-24", "Ventas 2023: margen θ=100 % (EUR mill.)", "Ventas 2024: margen θ=100 % (EUR mill.)", "Margen total θ=100 % (EUR mill.)",
      "Margen acumulado θ=100 % (CZK mill.)", "Valor de la call para caja (EUR/MWh)",
      "Call 30 % estilo prima: caja consumida", "Call 70 % estilo prima", "Call 100 % estilo prima",
      "Call 30 % estilo futuro: caja consumida", "Call 70 % estilo futuro", "Call 100 % estilo futuro"] + [s[1] + ": necesidad" for s in STRATS] + ["Liquidez de referencia"]
header(ws, 4, dh, c1=12)
for i in range(n):
    rr = R0 + i
    put(ws, f"L{rr}", f"=DATOS_REALES!A{rr}", DF)
    put(ws, f"M{rr}", f"=DATOS_REALES!D{rr}", N3)
    put(ws, f"N{rr}", f"=DATOS_REALES!B{rr}", N2)
    put(ws, f"O{rr}", f"=DATOS_REALES!C{rr}", N2)
    put(ws, f"P{rr}", f"={p('Qh')}*(N{rr}-{p('F0')})", N1)
    put(ws, f"Q{rr}", f"={p('Q24')}*(O{rr}-{p('F24_0')})", N1)
    put(ws, f"R{rr}", f"=P{rr}+Q{rr}", N1)
    if i == 0:
        put(ws, f"S{rr}", f"=R{rr}*M{rr}", N0)
    else:
        put(ws, f"S{rr}", f"=S{rr-1}+(R{rr}-R{rr-1})*M{rr}", N0)
    put(ws, f"T{rr}", f"=BACKTEST!F{rr}", N2)
    for c, cc in zip(["U", "V", "W"], ["C", "D", "E"]):
        put(ws, f"{c}{rr}", f"=COBERTURAS!${cc}$14-IF(L{rr}>$B$9,COBERTURAS!${cc}$24*$B$10,0)", N0)
    for c, cc in zip(["X", "Y", "Z"], ["C", "D", "E"]):
        if i == 0:
            put(ws, f"{c}{rr}", f"=-COBERTURAS!${cc}$8*(T{rr}-COBERTURAS!${cc}$12)*M{rr}", N0)
        else:
            put(ws, f"{c}{rr}", f"={c}{rr-1}-COBERTURAS!${cc}$8*(T{rr}-T{rr-1})*M{rr}", N0)
    put(ws, f"AA{rr}", f"=$B$5*S{rr}", N0)
    for c, oc in PRM.items():
        put(ws, f"{c}{rr}", f"=AA{rr}+{oc}{rr}", N0)
    put(ws, f"AH{rr}", "=$B$6", N0)
widths(ws, {"A": 46, "B": 15, "C": 14, "D": 15, "E": 15, "F": 15, "G": 15, "H": 15, "I": 17, "J": 3, "K": 3,
            **{COL(k): 12 for k in range(12, 35)}})
ws.freeze_panes = "A5"

# =====================================================================================
# COMPARACION
# =====================================================================================
ws = wb["COMPARACION"]
title(ws, "Propuesta académica frente a la estrategia real de ČEZ",
      "Solo se completan datos verificables. Columnas D y E: cifras enlazadas a las hojas de cálculo y a CEZ_REAL.")
header(ws, 3, ["Criterio", "Propuesta académica (segunda entrega)", "Estrategia real de ČEZ (2022)", "Cifra de la propuesta", "Cifra de ČEZ", "Unidad", "Fuente de ČEZ"])
CMP = [
    ("Instrumento", "Call europea comprada sobre el futuro Cal-23 (ATM), además de las ventas heredadas.", "Ventas a plazo de la generación: futuros y forwards de venta en Alemania (bolsa y OTC con acuerdos EFET/ISDA y CSA). No consta compra de calls para cubrir la generación.", "", "", "", "Informe anual 2022, notas 17.2 (p. 273) y 18.3 (p. 277)"),
    ("Riesgo protegido", "Pérdida de valoración de la capa corta 2023 ante alzas (y, en resultado, su efecto de liquidez).", "Precio de venta de la generación (capa larga): fija ingresos; genera la capa corta y su riesgo de liquidez.", "", "", "", "Informe anual 2022, nota 18.3, p. 277"),
    ("Volumen", "30 % de las ventas 2023 conocidas al corte: 6,69 TWh.", "Ventas 2023: de 26,4 TWh (31-dic-2021) a 35,9 TWh (31-dic-2022); la capa corta aumentó.", "=COBERTURAS!$C$8", "=CEZ_REAL!$C$10-CEZ_REAL!$C$6", "TWh (ČEZ: ventas 2023 añadidas en 2022)", "CEZ_REAL A"),
    ("Precio", "Strike 156,43 EUR/MWh; prima 23,01 EUR/MWh.", "Precio medio de las ventas 2023: de 61,5 a 117 EUR/MWh; ventas añadidas en 2022 a precios mucho mayores.", f"={p('K')}", "=CEZ_REAL!$D$10", "EUR/MWh", "CEZ_REAL A"),
    ("Horizonte", "Hasta diciembre de 2022 (vencimiento de la opción); la entrega de 2023 queda fuera.", "Cobertura rodante de 3 a 4 años (2023 a 2026) que se liquida con la entrega.", "=COBERTURAS!$C$20", "=CEZ_REAL!$A$10", "fecha", "CEZ_REAL A"),
    ("Costo", "Prima pagada al inicio (estilo prima).", "Sin prima; costo financiero de los depósitos y de la deuda contratada para cubrirlos.", "=COBERTURAS!$C$14/1000", "=CEZ_REAL!$B$20", "CZK mil mill. (ČEZ: depósitos máximos)", "CEZ_REAL B"),
    ("Liquidez", "Prima de 9,6 % de la liquidez de referencia; sin márgenes adicionales del comprador.", "Depósitos de hasta CZK 195 mil millones; préstamo estatal de EUR 3.000 millones; líneas comprometidas de CZK 15,2 a 50,3 mil millones.", "=COBERTURAS!$C$15", "=CEZ_REAL!$C$41", "fracción / CZK mil mill.", "CEZ_REAL B y D"),
    ("Limitaciones", "Compensa al vencimiento, no cuando se exigen los márgenes (salvo estilo futuro o venta); vence antes de la entrega; prima teórica.", "Concentró el riesgo de liquidez; obligó a suspender ventas en bolsa y a buscar financiamiento extraordinario.", "", "", "", "CEZ_REAL E"),
]
for j, row in enumerate(CMP):
    rr = 4 + j
    for c, v in zip("ABCDEFG", row):
        put(ws, f"{c}{rr}", v, wrap=True)
    ws[f"D{rr}"].number_format = DF if row[0] == "Horizonte" else N2
    ws[f"E{rr}"].number_format = DF if row[0] == "Horizonte" else N2
put(ws, "A13", "Lectura: la propuesta y la estrategia real no son sustitutas. ČEZ gestionó el riesgo de precio de su generación con ventas a plazo (que crean la capa corta) y gestionó la liquidez con financiamiento; la propuesta añade una opción para compensar parte de la capa corta. Ninguna es automáticamente superior.", italic=True, wrap=True)
ws.merge_cells("A13:G13"); ws.row_dimensions[13].height = 48
widths(ws, {"A": 16, "B": 48, "C": 56, "D": 14, "E": 14, "F": 24, "G": 30})

# =====================================================================================
# FUENTES
# =====================================================================================
ws = wb["FUENTES"]
title(ws, "Fuentes, clasificación de la información y limitaciones",
      "Clase: O = observado; E = estimación propia; S = supuesto. Las fuentes de la segunda entrega se conservan en sus hojas E2_.")
header(ws, 3, ["#", "Documento o serie", "Emisor", "Fecha", "Uso en el libro", "Enlace", "Clase"])
SRCS = [
    ("Futuros anuales base de Alemania (Cal-23, Cal-24 y front-year 2023-2026): precios de liquidación diarios", "Energy-Charts (Fraunhofer ISE); fuente EEX (archivo power_year.json, «Abrechnungspreis»)", "datos hasta 27-nov-2026", "DATOS_REALES, CONTEXTO", "https://energy-charts.info/charts/price_futures/data/de/power_year.json", "O"),
    ("Precio day-ahead DE-LU, intervalos horarios y de 15 minutos", "Bundesnetzagentur | SMARD.de, vía API de Energy-Charts (CC BY 4.0)", "1-ene-2023 a 27-nov-2026", "CONTEXTO (promedio diario: cálculo propio)", "https://api.energy-charts.info/price?bzn=DE-LU", "O"),
    ("Tipos de cambio del ČNB (fixing diario), 2022 y 2023", "Česká národní banka", "2022-2023", "DATOS_REALES", "https://www.cnb.cz/en/financial-markets/foreign-exchange-market/central-bank-exchange-rate-fixing/central-bank-exchange-rate-fixing/year.txt?year=2022", "O"),
    ("Historial de la tasa repo a dos semanas", "Česká národní banka", "1995-2026", "DATOS_REALES (repo), COBERTURAS fila 17", "https://www.cnb.cz/en/faq/.galleries/development_of_the_cnb_2w_repo_rate.txt", "O"),
    ("Contract Specifications, Release 0081b (versión más antigua del archivo oficial): vencimientos y estilos de opciones", "European Energy Exchange", "09-ene-2023", "PARAMETROS C, EXPOSICION C y E", "https://www.eex.com/fileadmin/EEX/Downloads/Rules/Contract_Specifications/20261120_EEX_Contract_Specifications_History.zip", "O"),
    ("Contract Specifications, Release 0105a (la regla de la opción anual se mantiene)", "European Energy Exchange", "02-oct-2026", "PARAMETROS C", "https://www.eex.com/fileadmin/EEX/Downloads/Rules/Contract_Specifications/20261002_EEX_Contract_Spezifications_0105a_E_FINAL.pdf", "O"),
    ("EEX Group Annual Volume Report 2021 (opciones eléctricas y futuros alemanes)", "European Energy Exchange", "20-ene-2022", "PARAMETROS F, COBERTURAS G", "https://www.eex.com/fileadmin/Global/News/EEX/EEX_Press_Release/2022/20220120_EEX_Group_2021_Annual_Volume_Report.pdf", "O"),
    ("EEX Group Volume Report 2022", "European Energy Exchange", "24-ene-2023", "PARAMETROS F, COBERTURAS G", "https://www.eex.com/fileadmin/Global/News/Group/News/20230124_EEX_Group_Annual_Volume_Report.pdf", "O"),
    ("Clearing Circular 46/2020: opciones con margen estilo futuro desde el 15-feb-2021", "European Commodity Clearing", "19-nov-2020", "LIQUIDEZ (régimen estilo futuro)", "https://www.ecc.de/fileadmin/Global/News/ECC/ECC_Circulars/2020/20201119_ECC_Clearing_Circular_No._46_Futures_Style_Options.pdf", "O"),
    ("BIS Bulletin 77: Margins and liquidity in European energy markets in 2022 (Avalos, Huang y Tracol)", "Bank for International Settlements", "13-sep-2023", "PARAMETROS F, LIQUIDEZ F", "https://www.bis.org/publ/bisbull77.htm", "O"),
    ("Presentation on CEZ Group financial results in Q3 2021", "ČEZ, a. s.", "09-nov-2021", "CEZ_REAL A", "https://www.cez.cz/webpublic/file/edee/ospol/fileexport-s/pro-investory/informacni-povinnost-emitenta/2021-11/en-tk-3q-2021-presentation.pdf", "O"),
    ("Report on CEZ Group financial results in 2021", "ČEZ, a. s.", "15-mar-2022", "CEZ_REAL A", "https://www.cez.cz/webpublic/file/edee/ospol/fileexport-s/pro-investory/informacni-povinnost-emitenta/2022-03/en-tk-4q-2021-presentation.pdf", "O"),
    ("Report on CEZ Group financial results in Q1 2022", "ČEZ, a. s.", "10-may-2022", "CEZ_REAL A, B, E", "https://www.cez.cz/webpublic/file/edee/ospol/fileexport-s/pro-investory/informacni-povinnost-emitenta/2022-05/en-tk-1q-2022-presentation.pdf", "O"),
    ("Report on CEZ Group financial results in H1 2022", "ČEZ, a. s.", "09-ago-2022", "CEZ_REAL A, B, C, E", "https://www.cez.cz/webpublic/file/edee/ospol/fileexport-s/pro-investory/informacni-povinnost-emitenta/2022-08/en-tk-2q-2022-presentation.pdf", "O"),
    ("Report on CEZ Group financial results for Q1-Q3 2022", "ČEZ, a. s.", "10-nov-2022", "CEZ_REAL A, B, C, E", "https://www.cez.cz/webpublic/file/edee/ospol/fileexport-s/pro-investory/informacni-povinnost-emitenta/2022-11/en-tk-3q-2022-presentation.pdf", "O"),
    ("Report on CEZ Group financial results for 2022", "ČEZ, a. s.", "21-mar-2023", "CEZ_REAL A a F", "https://www.cez.cz/webpublic/file/edee/ospol/fileexport-s/pro-investory/informacni-povinnost-emitenta/2023-03/en_report-on-results_2022.pdf", "O"),
    ("Report on CEZ Group financial results for 2023", "ČEZ, a. s.", "21-mar-2024", "CEZ_REAL H e I", "https://www.cez.cz/webpublic/file/edee/ospol/fileexport-s/pro-investory/informacni-povinnost-emitenta/2024-03/en-report-on-financial-results-4q2023.pdf", "O"),
    ("Annual Financial Report 2022 (incluye estados consolidados y notas 17.2, 18.2 y 18.3)", "ČEZ, a. s.", "mar-2023", "CEZ_REAL A, D, G", "https://www.cez.cz/webpublic/file/edee/esg/documents/anual-reports/cez-group-annual-financial-report-2022-pdf.pdf", "O"),
    ("Council Regulation (EU) 2022/1854 on an emergency intervention to address high energy prices", "Consejo de la UE", "06-oct-2022", "VOLATILIDAD E (episodio 5)", "https://eur-lex.europa.eu/eli/reg/2022/1854/oj", "O"),
    ("When corporate risk management amplifies risks: Evidence from Europe's energy crisis in 2022", "Giannozzi y Kirilova (J. Banking & Finance)", "2026", "Marco del riesgo de margen", "https://doi.org/10.1016/j.jbankfin.2026.107700", "O"),
    ("Excel auditable de la segunda entrega (hojas E2_)", "Equipo", "19-nov-2026", "Decisión original", "cez_entregable2_excel_auditable_final.xlsx", "O"),
]
for j, s in enumerate(SRCS):
    rr = 4 + j
    put(ws, f"A{rr}", j + 1, "0")
    for c, v in zip("BCDEFG", s):
        put(ws, f"{c}{rr}", v, wrap=True)
rr = 4 + len(SRCS) + 1
section(ws, rr, "Limitaciones", 1, 7); rr += 1
LIM = [
    "No se dispuso de liquidaciones ni de volatilidad implícita de las opciones de EEX: el valor de la call durante su vida es teórico (Black-76) y se presenta con tres volatilidades (VOLATILIDAD F).",
    "El vencimiento base (12-dic-2022) es el supuesto de la segunda entrega. La regla de EEX (segundo jueves de diciembre: 8-dic-2022) se verificó en la Release 0081b del 9-ene-2023, la versión más antigua del archivo oficial; la versión vigente el 8-dic-2022 no está en ese archivo.",
    "No se publican márgenes diarios de ČEZ: la trayectoria de caja es un escenario (θ) calibrado con depósitos trimestrales publicados; no es el peor momento histórico real.",
    "La capa corta usa los volúmenes conocidos al corte (22,3 TWh de 2023 y 9,4 TWh de 2024); ČEZ tenía 26,4 TWh de 2023 al 31-dic-2021, dato publicado después de la decisión.",
    "La serie de futuros de las entregas 1 y 2 (extracción propia) se contrastó con el archivo de datos de Energy-Charts (power_year.json, fuente EEX): coincide exactamente en todos los contratos y fechas comunes.",
    "Las razones de margen inicial del BIS se leyeron del texto del boletín (valores aproximados); no se dispuso de los parámetros de margen de ECC por contrato.",
    "El spot de 2023 a 2026 es contexto: no se usa como trayectoria del Cal-23 ni para valorar la opción.",
]
for t in LIM:
    put(ws, f"B{rr}", t, wrap=True); ws.merge_cells(f"B{rr}:G{rr}"); ws.row_dimensions[rr].height = 32; rr += 1
widths(ws, {"A": 5, "B": 52, "C": 30, "D": 16, "E": 28, "F": 60, "G": 7})

# =====================================================================================
# CONTROL
# =====================================================================================
ws = wb["CONTROL"]
title(ws, "Validaciones numéricas", "Cada control compara un valor con su referencia y una tolerancia. Estado OK o REVISAR.")
header(ws, 3, ["#", "Control", "Valor", "Tolerancia", "Estado"])
CTL = [
    ("F0 de la serie real = F0 de la segunda entrega", f"=ABS(DATOS_REALES!B{R0}-{p('F0')})", 1e-9),
    ("Primera fecha de la serie = fecha de decisión", f"=ABS(DATOS_REALES!A{R0}-{p('t0')})", 0),
    ("Fechas estrictamente crecientes (número de violaciones)", f"=SUMPRODUCT(--(DATOS_REALES!A{R0+1}:A{R1}<=DATOS_REALES!A{R0}:A{R1-1}))", 0),
    ("Precios sin vacíos (observaciones − filas)", f"=ABS(COUNT({DR('B')})-ROWS({DR('B')}))+ABS(COUNT({DR('C')})-ROWS({DR('C')}))", 0),
    ("Último dato del Cal-23 = último día de negociación (regla EEX)", f"=ABS(DATOS_REALES!A{R1}-{p('vfut')})", 0),
    ("Máximo del Cal-23 frente al publicado por ČEZ (984 EUR/MWh, 26-ago-2022)", "=ABS(VOLATILIDAD!B10-984)", 2),
    ("Cal-23 al 30-sep-2022 frente a ČEZ (442 EUR/MWh), desviación relativa", f"=ABS(INDEX({DR('B')},MATCH(DATE(2022,9,30),{DR('A')},0))/442-1)", 0.03),
    ("Cal-23 al 31-oct-2022 frente a ČEZ (368 EUR/MWh), desviación relativa", f"=ABS(INDEX({DR('B')},MATCH(DATE(2022,10,31),{DR('A')},0))/368-1)", 0.03),
    ("Valor teórico de la call el día de la decisión = prima de la segunda entrega (σ de la decisión, vencimiento base)", f"=IF(AND({p('ssel_i')}=1,{p('vsel_i')}=1),ABS(BACKTEST!F{R0}-{p('c0')}),0)", 1e-9),
    ("Primas totales = segunda entrega (E2_ESCENARIOS fila 18)", "=ABS(COBERTURAS!C13-E2_ESCENARIOS!B18)+ABS(COBERTURAS!D13-E2_ESCENARIOS!C18)+ABS(COBERTURAS!E13-E2_ESCENARIOS!D18)", 1e-9),
    ("Volúmenes = segunda entrega (E2_ESCENARIOS fila 17)", "=ABS(COBERTURAS!C8-E2_ESCENARIOS!B17)+ABS(COBERTURAS!D8-E2_ESCENARIOS!C17)+ABS(COBERTURAS!E8-E2_ESCENARIOS!D17)", 1e-9),
    ("Contratos del nivel recomendado = 764", "=ABS(COBERTURAS!C10-E2_COBERTURA!B19)", 0),
    ("Signos: con K = F0, pago de la call al 100 % + cambio de la capa corta = 0 cuando F_T > K", "=IF(COBERTURAS!E21>COBERTURAS!E$6*0+{K},ABS(COBERTURAS!E24+COBERTURAS!E29),0)".replace("{K}", p("K")), 1e-6),
    ("Proporcionalidad: neto 70 % = neto 30 % × 70/30", "=ABS(COBERTURAS!D25-COBERTURAS!C25*COBERTURAS!D6/COBERTURAS!C6)", 1e-6),
    ("Sin nueva cobertura: diferencia frente a sí misma = 0", "=ABS(COBERTURAS!B31)", 1e-12),
    ("Conjunto = capa corta + derivado (30 %)", "=ABS(COBERTURAS!C30-COBERTURAS!C29-COBERTURAS!C25)", 1e-9),
    ("Compensación bruta del nivel 30 % = nivel (K = F0)", "=ABS(COBERTURAS!C32-COBERTURAS!C6)", 1e-9),
    ("Unidades: MWh × EUR/MWh ÷ 10^6 = TWh × EUR/MWh (prima 30 %)", f"=ABS(COBERTURAS!C9*COBERTURAS!C12/{p('mwh')}-COBERTURAS!C13)", 1e-9),
    ("Conversión CZK: prima CZK ÷ prima EUR = tipo de cambio de la decisión", f"=ABS(COBERTURAS!C14/COBERTURAS!C13-{p('fx0')})", 1e-9),
    ("Contratos × 8.760 MWh frente al volumen (diferencia < 1 contrato)", f"=ABS(COBERTURAS!C10*{p('mwhc')}-COBERTURAS!C9)/{p('mwhc')}", 0.5),
    ("Caja estilo futuro al final: tipo de cambio implícito (CZK ÷ neto EUR, 30 %) dentro del rango diario del ČNB", "=IF(AND(-LIQUIDEZ!X{0}/COBERTURAS!C25>=MIN(LIQUIDEZ!M{1}:M{0}),-LIQUIDEZ!X{0}/COBERTURAS!C25<=MAX(LIQUIDEZ!M{1}:M{0})),0,1)".format(R1, R0), 0),
    ("Caja estilo prima al final = prima CZK − pago × FX_T (30 %)", "=ABS(LIQUIDEZ!U{0}-(COBERTURAS!C14-IF(DATOS_REALES!A{0}>{1},COBERTURAS!C24*COBERTURAS!C27,0)))".format(R1, p("vsel")), 1e-6),
    ("Necesidad sin cobertura el día de la decisión = 0", f"=ABS(LIQUIDEZ!AA{R0})", 1e-9),
    ("Bloque diario alineado: fechas de BACKTEST, VOLATILIDAD y LIQUIDEZ = DATOS_REALES", f"=SUMPRODUCT(--(BACKTEST!A{R0}:A{R1}<>DATOS_REALES!A{R0}:A{R1}))+SUMPRODUCT(--(LIQUIDEZ!L{R0}:L{R1}<>DATOS_REALES!A{R0}:A{R1}))+SUMPRODUCT(--(VOLATILIDAD!N{R0}:N{R1}<>DATOS_REALES!A{R0}:A{R1}))", 0),
    ("Promedio spot 2023 dentro del rango diario", "=IF(AND(CONTEXTO!J5>CONTEXTO!K5,CONTEXTO!J5<CONTEXTO!L5),0,1)", 0),
    ("Días spot 2023 = 365", "=ABS(CONTEXTO!M5-365)", 0),
    ("Segunda entrega: paridad put-call ATM (E2_BLACK76)", "=MAX(MAX(E2_BLACK76!B31:D31),-MIN(E2_BLACK76!B31:D31))", 1e-9),
    ("Segunda entrega: volúmenes Qh + Qab − QT", "=ABS(E2_PARAMETROS!B32+E2_PARAMETROS!B35-E2_PARAMETROS!B31)", 1e-9),
    ("σ móvil de 60 días en la decisión = σ de 60 días de la segunda entrega (E2_DATOS_MERCADO!I5)", f"=ABS(VOLATILIDAD!V{R0}-E2_DATOS_MERCADO!I5)", 1e-12),
    ("Último dato de la serie de la segunda entrega = fecha de decisión (E2_DATOS_MERCADO!A300)", f"=ABS(E2_DATOS_MERCADO!A300-{p('t0')})", 0),
    ("Valor teórico en la decisión con σ de la decisión = prima (VOLATILIDAD F)", f"=ABS(VOLATILIDAD!E74-{p('c0')})", 1e-9),
    ("Valor teórico en la decisión con σ de 60 días = prima de la segunda entrega con σ de 60 días (E2_BLACK76!D22)", "=ABS(VOLATILIDAD!F74-E2_BLACK76!D22)", 1e-9),
    ("Sensibilidad de la prima: neto con σ de la decisión = neto de la sección B (call 30 %)", "=ABS(COBERTURAS!D70-COBERTURAS!C25)", 1e-9),
    ("Repo observada: días cubiertos = días entre la decisión y el vencimiento seleccionado", f"=ABS({REPO_DAYS}-({p('vsel')}-{p('t0')}))", 0),
    ("Liquidación mensual de 2023 frente a F0 = total anual de COBERTURAS (fila 50)", f"=ABS(EXPOSICION!F{EXRT}-COBERTURAS!B50)", 1e-6),
    ("Días de 2023 en la liquidación mensual = 365", f"=ABS(EXPOSICION!B{EXRT}-365)", 0),
    ("Calendario EEX: el último día de la opción anual y de la opción Q1-2023 son jueves", f"=IF(AND(WEEKDAY({p('veex')},2)=4,WEEKDAY(EXPOSICION!B48,2)=4),0,1)", 0),
    ("Futuro alternativo: margen de variación al máximo = nivel × pérdida de la capa corta", f"=ABS(LIQUIDEZ!B62+{p('L1')}*LIQUIDEZ!B50)", 1e-6),
    ("Errores de fórmula en hojas nuevas (excluye #N/A intencionales de series para gráficos)",
     "=SUMPRODUCT(--ISERROR(PARAMETROS!A1:F70))+SUMPRODUCT(--ISERROR(DATOS_REALES!A1:R{0}))+SUMPRODUCT(--ISERROR(EXPOSICION!A1:K60))+SUMPRODUCT(--ISERROR(BACKTEST!A1:S{0}))+SUMPRODUCT(--ISERROR(COBERTURAS!A1:I85))+SUMPRODUCT(--ISERROR(VOLATILIDAD!A1:L85))+SUMPRODUCT(--ISERROR(VOLATILIDAD!V1:V{0}))+SUMPRODUCT(--ISERROR(LIQUIDEZ!A1:I70))+SUMPRODUCT(--ISERROR(LIQUIDEZ!L1:AH{0}))+SUMPRODUCT(--ISERROR(CEZ_REAL!A1:P23))+SUMPRODUCT(--ISERROR(CEZ_REAL!A26:P95))+SUMPRODUCT(--ISERROR(COMPARACION!A1:G15))+SUMPRODUCT(--ISERROR(CONTEXTO!I1:P10))".format(R1 + 5), 0),
]
for j, (lab, f, tol) in enumerate(CTL):
    rr = 4 + j
    put(ws, f"A{rr}", j + 1, "0")
    put(ws, f"B{rr}", lab, wrap=True)
    put(ws, f"C{rr}", f, "0.000000")
    put(ws, f"D{rr}", tol, "0.000000")
    put(ws, f"E{rr}", f"=IF(C{rr}<=D{rr},\"OK\",\"REVISAR\")")
last = 4 + len(CTL)
put(ws, f"B{last+1}", "Controles en estado REVISAR", bold=True)
put(ws, f"C{last+1}", f"=COUNTIF(E4:E{last-1},\"REVISAR\")", "0")
widths(ws, {"A": 5, "B": 90, "C": 14, "D": 12, "E": 10})
CTL_SUM = f"CONTROL!$C${last+1}"

# =====================================================================================
# README
# =====================================================================================
ws = wb["README"]
title(ws, "ČEZ, a. s.: Excel auditable de la tercera entrega (CA-0308, Caso 06). Impacto posterior de la cobertura con calls sobre el Cal-23",
      "Decisión del 23-feb-2022 evaluada con datos reales posteriores. Las hojas E2_ son copias de la segunda entrega con sus fórmulas (referencias renombradas); no se modificaron sus parámetros.")
put(ws, "A4", "Preguntas", bold=True)
put(ws, "A5", "1. ¿Funcionó la cobertura? (rentabilidad realizada: COBERTURAS, BACKTEST)")
put(ws, "A6", "2. ¿Fue correcta la decisión? (calidad con información ex ante: VOLATILIDAD, LIQUIDEZ, CEZ_REAL, COMPARACION)")
put(ws, "A8", "Mapa del archivo", bold=True)
MAP = [
    ("PARAMETROS", "Decisión original enlazada a E2_ y supuestos de la fase 3 (selectores de vencimiento, σ y θ)."),
    ("DATOS_REALES", "Serie A: Cal-23 y Cal-24 diarios (23-feb a 28-dic-2022) y fixing EUR/CZK del ČNB."),
    ("CONTEXTO", "Serie B: spot DE-LU diario y futuro front-year 2023 a 2026 (contexto, no el mismo contrato)."),
    ("EXPOSICION", "Capas de riesgo, calendario de la protección según EEX, liquidación mensual de 2023 y requisitos de una renovación."),
    ("BACKTEST", "Valor teórico diario de la call, capa corta y resultado conjunto por estrategia."),
    ("COBERTURAS", "Comparación 0 %, 30 %, 70 % y 100 %: primas, pagos, resultados, compensación, sensibilidad al vencimiento y liquidación de 2023."),
    ("VOLATILIDAD", "σ realizada, máximos y mínimos, escenarios ±10/20/30 %, mayores movimientos, meses y episodios."),
    ("LIQUIDEZ", "Caja diaria por estrategia y régimen (estilo prima y estilo futuro), peor momento, θ y calibración con depósitos reales."),
    ("CEZ_REAL", "Coberturas, depósitos de margen, liquidez y medidas reales de ČEZ (observado)."),
    ("COMPARACION", "Propuesta académica frente a la estrategia real."),
    ("GRAFICOS", "Gráficos de Excel vinculados a las tablas."),
    ("FUENTES", "Procedencia de los datos y limitaciones."),
    ("CONTROL", "Validaciones numéricas."),
    ("E2_*", "Copias de la segunda entrega necesarias para la trazabilidad (parámetros, datos al corte, exposición, Black-76, cobertura, escenarios y liquidez)."),
]
for j, (a, b) in enumerate(MAP):
    put(ws, f"A{9+j}", a, bold=True); put(ws, f"B{9+j}", b)
rr = 9 + len(MAP) + 1
put(ws, f"A{rr}", "Resultados clave (vencimiento y supuestos seleccionados en PARAMETROS)", bold=True); rr += 1
header(ws, rr, ["Concepto", "Sin nueva cobertura", "Call 30 %", "Call 70 %", "Call 100 %", "Unidad"]); rr += 1
KEY = [
    ("Prima total", 13, N1, "EUR mill."),
    ("Pago total al vencimiento", 24, N1, "EUR mill."),
    ("Resultado neto del derivado", 25, N1, "EUR mill."),
    ("Cambio de valor de la capa corta 2023", 29, N1, "EUR mill."),
    ("Pérdida de la capa corta compensada (bruta)", 32, P1, "fracción"),
    ("Resultado neto del derivado con financiamiento (repo de la decisión)", 28, N0, "CZK mill."),
    ("Resultado neto del derivado con financiamiento observado (realizado)", 39, N0, "CZK mill."),
]
for lab, row_, fmt, unit in KEY:
    put(ws, f"A{rr}", lab)
    for c in cols:
        put(ws, f"{c}{rr}", f"=COBERTURAS!{c}{row_}", fmt)
    put(ws, f"F{rr}", unit); rr += 1
put(ws, f"A{rr}", "Necesidad máxima de caja con la θ seleccionada, estilo prima (CZK mill.)")
for c, lr in zip(cols, [14, 15, 16, 17]):
    put(ws, f"{c}{rr}", f"=LIQUIDEZ!B{lr}", N0)
rr += 1
put(ws, f"A{rr}", "Fecha del peor momento modelado")
put(ws, f"B{rr}", "=LIQUIDEZ!C14", DF); rr += 1
put(ws, f"A{rr}", "Depósitos de margen máximos observados de ČEZ (CZK mil mill.)"); put(ws, f"B{rr}", "=CEZ_REAL!B20", N0); rr += 1
put(ws, f"A{rr}", "σ realizada del Cal-23 (decisión → último día)"); put(ws, f"B{rr}", "=VOLATILIDAD!B7", P2); rr += 1
put(ws, f"A{rr}", "Resultado neto de la call 30 % con el calendario de EEX (8-dic-2022), EUR mill."); put(ws, f"B{rr}", "=COBERTURAS!F43", N1); rr += 1
put(ws, f"A{rr}", "Volumen de la call 30 % / opciones eléctricas negociadas en EEX en 2021"); put(ws, f"B{rr}", "=COBERTURAS!C78", P1); rr += 1
put(ws, f"A{rr}", "Controles en estado REVISAR"); put(ws, f"B{rr}", f"={CTL_SUM}", "0"); rr += 2
put(ws, f"A{rr}", "Convenciones", bold=True); rr += 1
for t in ["Perspectiva de ČEZ. + = ganancia o entrada de caja; − = pérdida o salida (salvo en LIQUIDEZ, donde + = efectivo consumido).",
          "TWh × EUR/MWh = EUR millones; EUR mill. × CZK/EUR = CZK mill.",
          "Sin nueva cobertura = conserva las ventas a plazo heredadas y no compra la call.",
          "Observado: datos de mercado y cifras publicadas. Contrafactual modelado: resultados de las estrategias con precios reales. Escenario hipotético: θ, régimen de la opción y valor teórico."]:
    put(ws, f"A{rr}", t); rr += 1
widths(ws, {"A": 70, "B": 18, "C": 14, "D": 14, "E": 14, "F": 12})

# =====================================================================================
# GRAFICOS
# =====================================================================================
ws = wb["GRAFICOS"]
title(ws, "Gráficos vinculados a las tablas del libro", "Cada gráfico lee directamente las hojas indicadas en su título; se actualizan con los selectores de PARAMETROS.")
BLACK, G1, G2, G3 = "000000", "595959", "8C8C8C", "BFBFBF"


def style_line(s, color, dash=None, w=19050):
    s.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.width = w
    if dash:
        s.graphicalProperties.line.prstDash = dash
    s.marker.symbol = "none"
    s.smooth = False


def scatter(title_, ytitle, xmin=44615, xmax=44926, major=61, xfmt="mmm-yy"):
    ch = ScatterChart()
    ch.title = title_
    ch.style = 1
    ch.y_axis.title = None
    ch.x_axis.number_format = xfmt
    ch.x_axis.majorGridlines = None
    ch.x_axis.scaling.min = xmin
    ch.x_axis.scaling.max = xmax
    ch.x_axis.majorUnit = major
    ch.y_axis.number_format = "#,##0"
    ch.legend.position = "b"
    ch.legend.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.width, ch.height = 17, 9.5
    return ch


def add_xy(ch, sheet, xcol, ycol, r0, r1, name, color, dash=None, w=19050):
    xs = Reference(wb[sheet], min_col=xcol, min_row=r0, max_row=r1)
    ys = Reference(wb[sheet], min_col=ycol, min_row=r0, max_row=r1)
    s = Series(ys, xs, title=name)
    style_line(s, color, dash, w)
    ch.series.append(s)
    return s

# 1. Cal-23 con K, punto de equilibrio y +30 %
put(ws, "A4", "Líneas de referencia (para el gráfico 1)", bold=True)
header(ws, 5, ["Fecha", "K", "Punto de equilibrio", "F0 × (1 + 30 %)"])
put(ws, "A6", f"=DATOS_REALES!A{R0}", DF); put(ws, "A7", f"=DATOS_REALES!A{R1}", DF)
for rr in (6, 7):
    put(ws, f"B{rr}", f"={p('K')}", N2); put(ws, f"C{rr}", f"={p('be')}", N2); put(ws, f"D{rr}", f"={p('F0')}*(1+{p('shock')})", N2)
put(ws, "A9", "Vencimientos (para el gráfico 1)", bold=True)
header(ws, 10, ["Fecha", "Cal-23", "Etiqueta"])
for j, (k, lab) in enumerate([("vb", "Base"), ("veex", "EEX"), ("vfut", "Futuro")]):
    rr = 11 + j
    put(ws, f"A{rr}", f"={p(k)}", DF)
    put(ws, f"B{rr}", f"=INDEX({DR('B')},MATCH(A{rr},{DR('A')},1))", N2)
    put(ws, f"C{rr}", lab)
ch = scatter("1. Cal-23 diario frente al strike y al escenario +30 % (DATOS_REALES, EUR/MWh)", "EUR/MWh")
add_xy(ch, "DATOS_REALES", 1, 2, R0, R1, "Cal-23 (observado)", BLACK, w=22225)
add_xy(ch, "GRAFICOS", 1, 2, 6, 7, "Strike K = F0", G1, "dash")
add_xy(ch, "GRAFICOS", 1, 3, 6, 7, "Punto de equilibrio de la call", G2, "sysDot")
add_xy(ch, "GRAFICOS", 1, 4, 6, 7, "Escenario +30 % (segunda entrega)", G2, "lgDash")
s = add_xy(ch, "GRAFICOS", 1, 2, 11, 13, "Vencimientos (base, EEX, futuro)", BLACK)
s.graphicalProperties.line = LineProperties(noFill=True)
s.marker.symbol = "diamond"; s.marker.size = 7
s.marker.graphicalProperties.solidFill = BLACK
ws.add_chart(ch, "F4")

# 2. Resultado conjunto por estrategia (BACKTEST)
ch = scatter("2. Capa corta 2023 + call: cambio de valor desde la decisión (BACKTEST, EUR mill.)", "EUR mill.")
add_xy(ch, "BACKTEST", 1, 13, R0, R1, "Sin nueva cobertura", BLACK, w=22225)
add_xy(ch, "BACKTEST", 1, 14, R0, R1, "Call 30 %", G1, "dash")
add_xy(ch, "BACKTEST", 1, 15, R0, R1, "Call 70 %", G2, "sysDot")
add_xy(ch, "BACKTEST", 1, 16, R0, R1, "Call 100 %", G2, "lgDash")
ch.x_axis.crosses = "min"
ws.add_chart(ch, "F24")

# 3. Comparación de estrategias al vencimiento (COBERTURAS)
ch = BarChart()
ch.type = "col"; ch.grouping = "clustered"; ch.style = 1
ch.title = "3. Prima, pago y resultado neto del derivado al vencimiento (COBERTURAS, EUR mill.)"
ch.y_axis.title = None
ch.y_axis.number_format = "#,##0"
ch.legend.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False
ch.legend.position = "b"; ch.width, ch.height = 17, 9
cats = Reference(wb["COBERTURAS"], min_col=2, max_col=5, min_row=5)
for rr_, name, color in [(13, "Prima total", G3), (24, "Pago total", G2), (25, "Resultado neto", BLACK)]:
    vals = Reference(wb["COBERTURAS"], min_col=2, max_col=5, min_row=rr_)
    sr = Series(vals, title=name)
    sr.graphicalProperties.solidFill = color
    sr.graphicalProperties.line.solidFill = BLACK
    ch.series.append(sr)
ch.set_categories(cats)
ws.add_chart(ch, "F44")

# 4. Liquidez (LIQUIDEZ)
ch = scatter("4. Necesidad acumulada de caja con la θ seleccionada (LIQUIDEZ, CZK mill.)", "CZK mill.")
add_xy(ch, "LIQUIDEZ", 12, 27, R0, R1, "Sin nueva cobertura", BLACK, w=22225)
add_xy(ch, "LIQUIDEZ", 12, 28, R0, R1, "Call 30 %, estilo prima", G1, "dash")
add_xy(ch, "LIQUIDEZ", 12, 31, R0, R1, "Call 30 %, estilo futuro", G2, "sysDot")
add_xy(ch, "LIQUIDEZ", 12, 34, R0, R1, "Liquidez de referencia (E2)", G3, w=25400)
ch.x_axis.crosses = "min"
ws.add_chart(ch, "F64")

# 5. Depósitos reales frente al margen modelado
ch = scatter("5. Depósitos de margen de ČEZ (observados) frente al margen modelado con la θ seleccionada (CZK mil mill.)", "CZK mil mill.", xmin=44593, xmax=45000)
s = add_xy(ch, "CEZ_REAL", 1, 2, 16, 24, "Depósitos observados de ČEZ", BLACK)
s.marker.symbol = "circle"; s.marker.size = 6; s.marker.graphicalProperties.solidFill = BLACK
s2 = add_xy(ch, "CEZ_REAL", 1, 6, 16, 23, "Margen modelado (θ seleccionada, cartera E2, desde la decisión)", G2, "dash")
s2.marker.symbol = "triangle"; s2.marker.size = 6
ws.add_chart(ch, "F84")

# 6. Volatilidad móvil
ch = scatter("6. Volatilidad realizada móvil de 20 días frente a la σ de la decisión (VOLATILIDAD, anual)", "anual")
add_xy(ch, "VOLATILIDAD", 14, 17, R0, R1, "σ móvil 20 días", BLACK, w=22225)
add_xy(ch, "VOLATILIDAD", 14, 22, R0, R1, "σ móvil 60 días (con historia previa)", G1, "sysDot", w=22225)
add_xy(ch, "VOLATILIDAD", 14, 18, R0, R1, "σ de la decisión (41,24 %)", G2, "dash")
ch.y_axis.number_format = "0%"
ws.add_chart(ch, "F104")

# 7. Valor teórico de la call
ch = scatter("7. Valor teórico de la call (Black-76) y valor intrínseco (BACKTEST, EUR/MWh)", "EUR/MWh")
add_xy(ch, "BACKTEST", 1, 6, R0, R1, "Valor teórico", BLACK, w=22225)
add_xy(ch, "BACKTEST", 1, 7, R0, R1, "Valor intrínseco", G2, "dash")
ws.add_chart(ch, "F124")

# 8. ČEZ: ventas a plazo 2023 y 2024
ch = scatter("8. ČEZ: volumen de la generación checa vendido a plazo para 2023 y 2024 (CEZ_REAL, TWh)", "TWh", xmin=44440, xmax=44930)
s8 = add_xy(ch, "CEZ_REAL", 1, 3, 5, 10, "Vendido para 2023", BLACK, w=22225)
s8.marker.symbol = "circle"; s8.marker.size = 6; s8.marker.graphicalProperties.solidFill = BLACK
s9 = add_xy(ch, "CEZ_REAL", 1, 6, 5, 10, "Vendido para 2024", G2, "dash")
s9.marker.symbol = "triangle"; s9.marker.size = 6
ws.add_chart(ch, "F144")

# 9. Serie B
ch = scatter("9. Serie B: spot DE-LU y futuro front-year, promedios mensuales 2023-2026 (CONTEXTO, EUR/MWh)", "EUR/MWh", xmin=44927, xmax=46357, major=182)
add_xy(ch, "CONTEXTO", 9, 10, MR0, MR1, "Spot day-ahead DE-LU", BLACK, w=22225)
add_xy(ch, "CONTEXTO", 9, 11, MR0, MR1, "Futuro anual del año siguiente", G2, "dash")
ws.add_chart(ch, "F164")

# 10. Liquidación mensual de 2023 frente a F0, F_T y el precio pactado
ch = scatter("10. Spot alemán mensual de 2023 frente a F0, F_T y el precio pactado de las ventas (EXPOSICION, EUR/MWh)", "EUR/MWh", xmin=44927, xmax=45261, major=31)
s10 = add_xy(ch, "EXPOSICION", 1, 4, EXM0, EXM1, "Spot medio mensual 2023", BLACK, w=22225)
s10.marker.symbol = "circle"; s10.marker.size = 5; s10.marker.graphicalProperties.solidFill = BLACK
add_xy(ch, "EXPOSICION", 1, 10, EXM0, EXM1, "Cal-23 al vencimiento (F_T)", G1, "dash")
add_xy(ch, "EXPOSICION", 1, 9, EXM0, EXM1, "Cal-23 en la decisión (F0 = K)", G2, "sysDot")
add_xy(ch, "EXPOSICION", 1, 11, EXM0, EXM1, "Precio pactado de las ventas 2023", G2, "lgDash")
ws.add_chart(ch, "F184")
widths(ws, {"A": 13, "B": 10, "C": 12, "D": 12})

# ------------------------------------------------------------------ orden y guardado
order = NEW + ["E2_" + s for s in KEEP]
wb._sheets = [wb[s] for s in order]
wb.active = 0
for wsx in wb.worksheets:
    wsx.sheet_view.tabSelected = (wsx.title == "README")
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT, "rows", R0, R1, "fx rows", FXR1, "spot rows", SR1, "fy rows", YR1, "months", MR0, MR1)
