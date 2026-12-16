import pandas as pd, numpy as np, matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
df=pd.read_pickle("/tmp/claude-0/s/955201227762/scratchpad/beta.pkl")
OUT="/home/user/Moodlength/portfoy_odevi/"
def tr(x,d=2): return f"{x:,.{d}f}".replace(",","X").replace(".",",").replace("X",".")
bist=df[df.Endeks=="BIST 100"]; us=df[df.Endeks=="S&P 500"]
wa=lambda x:(x.Deger/x.Deger.sum()*x.Beta_2y_haftalik).sum()
bB,bU,bA=wa(bist),wa(us),wa(df)

# --- bar chart ---
d=pd.concat([bist.sort_values("Beta_2y_haftalik"),us.sort_values("Beta_2y_haftalik")])
fig,ax=plt.subplots(figsize=(10,5.8),dpi=200)
y=np.arange(len(d))[::-1]; y=np.where(d.Endeks.values=="BIST 100",y+0.6,y)
col=np.where(d.Endeks=="BIST 100","#1F4E79","#3FA9F5")
ax.barh(y,d.Beta_2y_haftalik,color=col,height=0.7)
for yi,b,n in zip(y,d.Beta_2y_haftalik,d.N_hafta):
    ax.text(b+0.03,yi,tr(b)+("  (*)" if n<52 else ""),va="center",fontsize=11)
ax.set_yticks(y); ax.set_yticklabels([f"{h} ({k})" for h,k in zip(d.Hisse,d.Kod)],fontsize=11)
ax.axvline(1,color="#444",ls="--",lw=1); ax.text(1.02,y.min()-0.75,"β = 1 (piyasa)",ha="left",fontsize=9,color="#444")
ax.set_xlim(0,2.6); ax.set_ylim(y.min()-0.9,y.max()+0.6); ax.set_xlabel("Beta (2 yıllık haftalık getiri)",fontsize=11)
for s in ["top","right"]: ax.spines[s].set_visible(False)
from matplotlib.patches import Patch
ax.legend(handles=[Patch(color="#1F4E79",label=f"BIST hisse — endeks: BIST 100 (ort. β {tr(bB)})"),
                   Patch(color="#3FA9F5",label=f"ABD hisse — endeks: S&P 500 (ort. β {tr(bU)})")],
          loc="upper right",frameon=False,fontsize=10)
fig.suptitle("Hisse Betaları — 14.12.2026",fontsize=17,fontweight="bold",x=0.08,ha="left")
ax.set_title(f"Hisse portföyünün değer ağırlıklı ortalama betası: {tr(bA)}",fontsize=11,color="#555",loc="left")
fig.text(0.01,0.005,"Kaynak: Yahoo Finance haftalık kapanışlar, 14.12.2024–14.12.2026, log getiri. (*) SpaceX: halka arzdan beri 27 hafta.",fontsize=8,color="#666")
fig.tight_layout(rect=(0,0.03,1,1)); fig.savefig(OUT+"1_beta_grafigi_14.12.2026.png",bbox_inches="tight"); plt.close(fig)

# --- table png ---
cols=["Hisse","Endeks","Ağırlık*","Beta (2y haftalık)","R²","Beta (1y günlük)","Yorum"]
def yorum(b): return "Agresif (β>1,2)" if b>1.2 else ("Piyasa gibi" if b>=0.8 else "Defansif (β<0,8)")
rows=[[f"{h} ({k})",e,"%"+tr(w*100,1),tr(b),tr(r,2),tr(bd),yorum(b)] for h,k,e,w,b,r,bd in
      zip(df.Hisse,df.Kod,df.Endeks,df.Agirlik,df.Beta_2y_haftalik,df.R2_haftalik,df.Beta_1y_gunluk)]
rows+= [["BIST ortalaması","BIST 100","","%s"%tr(bB),"",tr((bist.Deger/bist.Deger.sum()*bist.Beta_1y_gunluk).sum()),""],
        ["ABD ortalaması","S&P 500","","%s"%tr(bU),"",tr((us.Deger/us.Deger.sum()*us.Beta_1y_gunluk).sum()),""],
        ["Hisse portföyü ortalaması","","%100","%s"%tr(bA),"",tr((df.Agirlik*df.Beta_1y_gunluk).sum()),""]]
fig=plt.figure(figsize=(12,0.42*(len(rows)+3)),dpi=200); ax=fig.add_axes([0,0,1,1]); ax.axis("off")
n=len(rows)+3; ax.set_xlim(0,12); ax.set_ylim(0,n)
ax.add_patch(plt.Rectangle((0.1,n-1),11.8,1,color="#3DAE2B"))
ax.text(6,n-0.5,"Hisse Betaları ve Ortalama Beta — 14.12.2026",ha="center",va="center",color="white",fontsize=13,fontweight="bold")
X=[0.2,3.0,5.0,6.9,7.8,9.3,9.6]; al=["left","left","right","right","right","right","left"]
for x,h,a in zip(X,cols,al): ax.text(x,n-1.6,h,ha=a,va="center",fontsize=9.5,fontweight="bold")
ax.plot([0.1,11.9],[n-2,n-2],color="k",lw=1.5)
yy=n-2.5
for i,r in enumerate(rows):
    bold=i>=len(df)
    if i==len(df): ax.plot([0.1,11.9],[yy+0.5,yy+0.5],color="k",lw=1.2)
    for x,c,a in zip(X,r,al): ax.text(x,yy,c,ha=a,va="center",fontsize=9.5,fontweight="bold" if bold else "normal")
    yy-=1
ax.plot([0.1,11.9],[yy+0.5,yy+0.5],color="k",lw=1.2)
ax.text(0.2,yy+0.05,"* Hisse portföyü içindeki değer ağırlığı. Beta = Cov(hisse, endeks) / Var(endeks), log getiriler. Kaynak: Yahoo Finance. SpaceX haftalık beta 27 haftalık veriyle.",fontsize=7.5,color="#555",va="center")
fig.savefig(OUT+"1_beta_tablosu_14.12.2026.png",bbox_inches="tight"); plt.close(fig)

# --- excel sheet ---
p=OUT+"3_portfoy_tablosu_14.12.2026.xlsx"; wb=load_workbook(p)
if "Beta" in wb.sheetnames: del wb["Beta"]
ws=wb.create_sheet("Beta")
h=["Hisse","Kod","Endeks","Değer (TL)","Hisse port. ağırlığı","Beta 2y haftalık","R² haftalık","Hafta sayısı","Beta 1y günlük","R² günlük","Gün sayısı"]
for i,x in enumerate(h,1): c=ws.cell(1,i,x); c.font=Font(bold=True); c.fill=PatternFill("solid",fgColor="D9D9D9")
for r,row in enumerate(df.itertuples(),2):
    vals=[row.Hisse,row.Kod,row.Endeks,row.Deger,row.Agirlik,row.Beta_2y_haftalik,row.R2_haftalik,row.N_hafta,row.Beta_1y_gunluk,row.R2_gunluk,row.N_gun]
    for i,v in enumerate(vals,1): ws.cell(r,i,v)
last=len(df)+1
ws.cell(last+2,1,"Değer ağırlıklı ortalama beta (Excel formülü)").font=Font(bold=True)
ws.cell(last+2,6,f"=SUMPRODUCT(E2:E{last},F2:F{last})")
ws.cell(last+2,9,f"=SUMPRODUCT(E2:E{last},I2:I{last})")
for r in range(2,last+3):
    ws.cell(r,4).number_format="#,##0.00"; ws.cell(r,5).number_format="0.0%"
    for c in (6,7,9,10): ws.cell(r,c).number_format="0.000"
for col,w in zip("ABCDEFGHIJK",[14,8,10,14,12,12,11,11,12,10,10]): ws.column_dimensions[col].width=w
wb.save(p)
print(round(bB,3),round(bU,3),round(bA,3))
