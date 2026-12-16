import json, pandas as pd, numpy as np
D="/tmp/claude-0/s/955201227762/scratchpad/data/"
END=pd.Timestamp("2026-12-14")
def load(s,pref=""):
    r=json.load(open(D+pref+s+".json"))["chart"]["result"][0]
    q=r["indicators"]; c=q["adjclose"][0]["adjclose"] if "adjclose" in q else q["quote"][0]["close"]
    idx=pd.to_datetime(r["timestamp"],unit="s").normalize()
    x=pd.Series(c,idx).dropna(); x=x[~x.index.duplicated(keep="last")]
    return x[x.index<=END]
stocks={"ASELS.IS":("ASELSAN","XU100.IS",299907.00),"TUPRS.IS":("TÜPRAŞ","XU100.IS",299976.00),
"YKBNK.IS":("Yapı Kredi","XU100.IS",299992.98),"AKBNK.IS":("Akbank","XU100.IS",299979.60),
"BIMAS.IS":("BİM","XU100.IS",299924.00),"NVDA":("NVIDIA","%5EGSPC",297670.90),
"SPCX":("SpaceX","%5EGSPC",293618.88),"INTC":("Intel","%5EGSPC",398541.51)}
def beta(s,m,pref,start):
    a=load(s,pref); b=load(m,pref)
    if pref=="": # weekly: align on week
        a.index=a.index.to_period("W"); b.index=b.index.to_period("W")
        a=a[~a.index.duplicated(keep="last")]; b=b[~b.index.duplicated(keep="last")]
    df=pd.concat([a,b],axis=1,join="inner").dropna()
    if pref=="": df=df[df.index.start_time>=start]
    else: df=df[df.index>=start]
    r=np.log(df).diff().dropna()
    cov=np.cov(r.iloc[:,0],r.iloc[:,1]); bt=cov[0,1]/cov[1,1]
    corr=np.corrcoef(r.iloc[:,0],r.iloc[:,1])[0,1]
    return bt, corr**2, len(r)
rows=[]
for s,(n,m,v) in stocks.items():
    bw,r2w,nw=beta(s,m,"",pd.Timestamp("2024-12-14"))
    bd,r2d,nd=beta(s,m,"d_",pd.Timestamp("2025-12-14"))
    rows.append(dict(Hisse=n,Kod=s.replace(".IS",""),Endeks="BIST 100" if m=="XU100.IS" else "S&P 500",
        Deger=v,Beta_2y_haftalik=bw,R2_haftalik=r2w,N_hafta=nw,Beta_1y_gunluk=bd,R2_gunluk=r2d,N_gun=nd))
df=pd.DataFrame(rows)
df["Agirlik"]=df.Deger/df.Deger.sum()
pd.set_option("display.width",200)
print(df.round(3).to_string())
for g,x in [("BIST",df[df.Endeks=="BIST 100"]),("ABD",df[df.Endeks=="S&P 500"]),("Tümü",df)]:
    w=x.Deger/x.Deger.sum()
    print(g,"eşit ağırlık:",round(x.Beta_2y_haftalik.mean(),3),"değer ağırlıklı:",round((w*x.Beta_2y_haftalik).sum(),3),
          "| günlük değer ağ.:",round((w*x.Beta_1y_gunluk).sum(),3))
df.to_pickle("/tmp/claude-0/s/955201227762/scratchpad/beta.pkl")
