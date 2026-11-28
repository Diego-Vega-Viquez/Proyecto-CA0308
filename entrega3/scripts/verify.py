import pandas as pd, numpy as np
from math import log, sqrt, exp
from scipy.stats import norm
c = pd.read_csv("cal23.csv", parse_dates=["fecha"]).rename(columns={"2023":"F","2024":"G"})
fx = pd.read_csv("fx.csv", parse_dates=["fecha"]).sort_values("fecha")
c = pd.merge_asof(c.sort_values("fecha"), fx, on="fecha")
F0=156.43; K=F0; r=log(100/100.538)/(295/365); s0=0.41235460417733905; T=0.8
def b76(F,t,s=s0):
    if t<=0: return max(F-K,0)
    d1=(log(F/K)+0.5*s*s*t)/(s*sqrt(t)); d2=d1-s*sqrt(t)
    return exp(-r*t)*(F*norm.cdf(d1)-K*norm.cdf(d2))
c0=b76(F0,T); exp_d=pd.Timestamp("2022-12-12"); FT=c.loc[c.fecha==exp_d,"F"].item(); pay=max(FT-K,0)
c["tau"]=(exp_d-c.fecha).dt.days.clip(lower=0)/365
c["C"]=[b76(F,t) if t>0 else pay for F,t in zip(c.F,c.tau)]
Qh,Q24,G0=22.3,9.4,118.88
c["VM"]=Qh*(c.F-F0)+Q24*(c.G-G0)
c["S"]=(c.VM.diff().fillna(c.VM.iloc[0])*c.eurczk).cumsum()
fxT=c.loc[c.fecha==exp_d,"eurczk"].item()
out={}
for lv in (0.3,0.7,1.0):
    N=Qh*lv; P=N*c0*24.475
    prem=P - np.where(c.fecha>exp_d, N*pay*fxT, 0)
    fut=-(N*c.C.diff().fillna(c.C.iloc[0]-c0)*c.eurczk).cumsum()
    for th in (0.25,1.0):
        out[(lv,th,"P")]=(th*c.S+prem).max(); out[(lv,th,"F")]=(th*c.S+fut).max()
print("c0",c0,"FT",FT,"pay",pay,"fxT",fxT)
print("noh peak th1", c.S.max(), c.loc[c.S.idxmax(),"fecha"].date(), "th.25", 0.25*c.S.max())
for k,v in out.items(): print(k, round(v,1))
# net CZK with financing 30%
N=6.69; print("net CZK 30%", N*pay*fxT - N*c0*24.475 - N*c0*24.475*0.045*292/365)
