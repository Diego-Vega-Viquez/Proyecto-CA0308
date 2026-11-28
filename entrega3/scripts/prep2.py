# -*- coding: utf-8 -*-
"""Prepara las series de la tercera entrega a partir de fuentes oficiales.

- Futuros anuales base de Alemania: archivo de datos de la gráfica de Energy-Charts
  (charts/price_futures/data/de/power_year.json; datasource EEX; etiqueta alemana
  "Abrechnungspreis" = precio de liquidación).
- Spot day-ahead DE-LU: API de Energy-Charts (Bundesnetzagentur | SMARD.de).
- EUR/CZK: archivos anuales de fixing del ČNB.
Uso: python -I prep2.py <carpeta_fuente> <carpeta_salida>
"""
import json, sys, datetime as dt
import pandas as pd

SRC, OUT = sys.argv[1], sys.argv[2]

# 1. Futuros (JSON oficial de Energy-Charts)
j = json.load(open(f"{SRC}/power_year.json", encoding="utf-8"))
x = [dt.datetime.strptime(s, "%d.%m.%Y") for s in j[0]["xAxisValues"]]
ser = {e["name"]: pd.Series(e["data"], index=x, dtype="float64") for e in j}
cal = pd.DataFrame({"fecha": x, "2023": ser["2023"].values, "2024": ser["2024"].values})
cal = cal[(cal.fecha >= "2022-02-23") & (cal.fecha <= "2022-12-31")].dropna(subset=["2023"])
cal.to_csv(f"{OUT}/cal23.csv", index=False)
rows = []
for d in x:
    if d < dt.datetime(2023, 1, 1):
        continue
    y = d.year + 1
    v = ser.get(str(y))
    if v is not None and pd.notna(v[d]):
        rows.append((d, y, float(v[d])))
fy = pd.DataFrame(rows, columns=["fecha", "anio_entrega", "precio"])
fy.to_csv(f"{OUT}/frontyear.csv", index=False)
print("cal23", len(cal), cal.fecha.min().date(), cal.fecha.max().date(), "| frontyear", len(fy), fy.fecha.min().date(), fy.fecha.max().date())

# 2. Spot DE-LU (promedio diario ponderado por tiempo)
frames = []
for y in (2023, 2024, 2025, 2026):
    jj = json.load(open(f"{SRC}/spot_{y}.json", encoding="utf-8"))
    s = pd.Series(jj["price"], index=pd.to_datetime(jj["unix_seconds"], unit="s", utc=True).tz_convert("Europe/Berlin"))
    frames.append(s)
s = pd.concat(frames)
s = s[~s.index.duplicated()].dropna()
s15 = s.resample("15min").ffill()
day = s15.groupby(s15.index.date).mean()
cnt = s.groupby(s.index.date).count()
day = pd.DataFrame({"fecha": pd.to_datetime(day.index), "base": day.values.round(2), "n": cnt.reindex(day.index).values})
last_full = max(d for d, c in zip(day.fecha, day.n) if c in (23, 24, 25, 92, 96, 100))
day = day[day.fecha <= last_full]
day.to_csv(f"{OUT}/spot_daily.csv", index=False)
print("spot", len(day), day.fecha.min().date(), day.fecha.max().date(), "| medias anuales", day.groupby(day.fecha.dt.year).base.mean().round(2).to_dict())

# 3. EUR/CZK del ČNB
fx = []
for y in (2022, 2023):
    lines = open(f"{SRC}/cnb_{y}.txt", encoding="utf-8").read().splitlines()
    hdr = lines[0].split("|"); i = hdr.index("1 EUR")
    for l in lines[1:]:
        p = l.split("|")
        if p[0] == "Date":
            hdr = p; i = hdr.index("1 EUR"); continue
        fx.append((pd.to_datetime(p[0], format="%d.%m.%Y"), float(p[i])))
pd.DataFrame(fx, columns=["fecha", "eurczk"]).to_csv(f"{OUT}/fx.csv", index=False)
print("fx", len(fx))
