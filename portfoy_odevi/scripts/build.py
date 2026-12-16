import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

OUT="/home/user/Moodlength/portfoy_odevi/"
USD=51.2330
# (kategori, varlık, fiyat, para birimi, adet, değer TL)
A=[
("Sabit getirili TL","Hazine Bonosu TRB061027T19",75.83,"TRY",26370,1999637.10),
("Sabit getirili TL","TL vadeli mevduat (32 gün)",1.00,"TRY",500000,500000.00),
("Döviz (USD)","USD vadesiz döviz hesabı",USD,"TRY/$",11711,599989.66),
("Değerli maden","Gram altın",6058.00,"TRY",165.07,999994.06),
("Değerli maden","Gram gümüş",70.86,"TRY",5644.93,399999.74),
("BIST hisse","ASELSAN (ASELS)",354.50,"TRY",846,299907.00),
("BIST hisse","TÜPRAŞ (TUPRS)",323.25,"TRY",928,299976.00),
("BIST hisse","Yapı Kredi (YKBNK)",31.22,"TRY",9609,299992.98),
("BIST hisse","Akbank (AKBNK)",56.05,"TRY",5352,299979.60),
("BIST hisse","BİM (BIMAS)",388.00,"TRY",773,299924.00),
("ABD hisse","NVIDIA (NVDA)",123.62,"USD",47,297670.90),
("ABD hisse","SpaceX (SPCX)",146.95,"USD",39,293618.88),
("ABD hisse","Intel (INTC)",51.86,"USD",150,398541.51),
("Nakit","Vadesiz TL (küsurat)",1.00,"TRY",10768.57,10768.57),
]
TOTAL=sum(a[5] for a in A); assert abs(TOTAL-7_000_000)<0.01, TOTAL
cats=[]; 
for a in A:
    if a[0] not in cats: cats.append(a[0])
cv={c:sum(a[5] for a in A if a[0]==c) for c in cats}
DATE="14.12.2026"

# ---------- 2. Pasta grafik ----------
colors={"Sabit getirili TL":"#5B8C2A","Döviz (USD)":"#F2C200","Değerli maden":"#C9A227",
        "BIST hisse":"#1F4E79","ABD hisse":"#3FA9F5","Nakit":"#9E9E9E"}
colors["Değerli maden"]="#E08A1E"
fig,ax=plt.subplots(figsize=(10,6.2),dpi=200)
vals=[cv[c] for c in cats]
def lab(p): return f"%{p:.1f}".replace(".",",") if p>=1 else ""
w,t,at=ax.pie(vals,colors=[colors[c] for c in cats],startangle=90,counterclock=False,
    autopct=lab,pctdistance=0.72,wedgeprops=dict(edgecolor="white",linewidth=2),
    textprops=dict(color="white",fontsize=13,fontweight="bold"))
ax.set_aspect("equal")
legend=[f"{c}  —  {cv[c]:,.0f} TL (%{cv[c]/TOTAL*100:.2f})".replace(",","X").replace(".",",").replace("X",".") for c in cats]
ax.legend(w,legend,loc="center left",bbox_to_anchor=(1.0,0.5),frameon=False,fontsize=11)
fig.suptitle(f"Başlangıç Portföyü — {DATE}",fontsize=18,fontweight="bold",x=0.42,y=0.97)
ax.set_title("Toplam: 7.000.000 TL  |  USD/TRY 51,2330",fontsize=11,color="#555")
fig.tight_layout(); fig.savefig(OUT+"2_pasta_grafik_14.12.2026.png",bbox_inches="tight"); plt.close(fig)

# ---------- 3. Tablo (Excel, örnek formatta) ----------
wb=Workbook(); ws=wb.active; ws.title="Başlangıç 14.12.2026"
green=PatternFill("solid",fgColor="3DAE2B"); grey=PatternFill("solid",fgColor="D9D9D9")
thin=Side(style="thin"); med=Side(style="medium")
ws.merge_cells("A1:F1"); ws["A1"]=f"Başlangıç Portföyü — {DATE}"
ws["A1"].fill=green; ws["A1"].font=Font(bold=True,size=13,color="FFFFFF"); ws["A1"].alignment=Alignment(horizontal="center")
ws.merge_cells("A2:F2"); ws["A2"]="Portföy Değeri  (USD/TRY = 51,2330 satış)"; ws["A2"].font=Font(bold=True); ws["A2"].alignment=Alignment(horizontal="center")
hdr=["Başlangıç yatırımı","%","Fiyat","Para birimi","Adet / Miktar","Değer (TL)"]
for i,h in enumerate(hdr,1):
    c=ws.cell(3,i,h); c.font=Font(bold=True); c.border=Border(bottom=med,top=thin); c.alignment=Alignment(horizontal="center")
r=4
for cat in cats:
    ws.cell(r,1,cat).font=Font(bold=True); ws.cell(r,1).fill=grey; r+=1
    for a in [x for x in A if x[0]==cat]:
        ws.cell(r,1,a[1]).alignment=Alignment(indent=2)
        ws.cell(r,2,a[5]/TOTAL*100).number_format="0.00"
        ws.cell(r,3,a[2]).number_format="#,##0.00##"
        ws.cell(r,4,a[3]).alignment=Alignment(horizontal="center")
        ws.cell(r,5,a[4]).number_format="#,##0.##"
        ws.cell(r,6,a[5]).number_format="#,##0.00"; r+=1
    for i in range(1,7): ws.cell(r,i).border=Border(top=thin,bottom=med); ws.cell(r,i).font=Font(bold=True)
    ws.cell(r,1,f"Toplam {cat}"); ws.cell(r,2,cv[cat]/TOTAL*100).number_format="0.00"
    ws.cell(r,6,cv[cat]).number_format="#,##0.00"; r+=2
ws.cell(r,1,"Toplam portföy değeri"); ws.cell(r,2,100).number_format="0.00"; ws.cell(r,6,TOTAL).number_format="#,##0.00"
for i in range(1,7): ws.cell(r,i).font=Font(bold=True); ws.cell(r,i).border=Border(top=med,bottom=med)
r+=2
ws.cell(r,1,"Not: ABD hisse fiyatları $ cinsindendir; Değer (TL) = Fiyat × Adet × 51,2330. Hazine bonosu fiyatı 100 TL nominal başınadır.").font=Font(italic=True,size=9)
for col,wd in zip("ABCDEF",[34,8,12,12,15,16]): ws.column_dimensions[col].width=wd
wb.save(OUT+"3_portfoy_tablosu_14.12.2026.xlsx")

# ---------- 3. Tablo PNG (PPT'ye koymak için) ----------
def tr(x,d=2): return f"{x:,.{d}f}".replace(",","X").replace(".",",").replace("X",".")
rows=[]
for cat in cats:
    rows.append(("cat",cat,"","","","",""))
    for a in [x for x in A if x[0]==cat]:
        p=tr(a[2],4) if a[3]=="TRY/$" else tr(a[2]); q=tr(a[4],0) if float(a[4]).is_integer() else tr(a[4])
        rows.append(("row","   "+a[1],tr(a[5]/TOTAL*100),p,a[3],q,tr(a[5])))
    rows.append(("sub","Toplam "+cat,tr(cv[cat]/TOTAL*100),"","","",tr(cv[cat])))
rows.append(("tot","TOPLAM PORTFÖY DEĞERİ","100,00","","","",tr(TOTAL)))
H=0.32; fig=plt.figure(figsize=(11,(len(rows)+3)*H),dpi=200); ax=fig.add_axes([0,0,1,1]); ax.axis("off")
n=len(rows)+3; ax.set_xlim(0,11); ax.set_ylim(0,n)
ax.add_patch(plt.Rectangle((0.2,n-1),10.6,1,color="#3DAE2B"))
ax.text(5.5,n-0.5,f"Başlangıç Portföyü — {DATE}",ha="center",va="center",color="white",fontsize=13,fontweight="bold")
ax.text(5.5,n-1.5,"Portföy Değeri  (USD/TRY = 51,2330)",ha="center",va="center",fontsize=10,fontweight="bold")
X=[0.3,5.3,6.4,7.4,8.8,10.7]; al=["left","right","right","center","right","right"]
for x,h,a_ in zip(X,hdr,al): ax.text(x,n-2.5,h,ha=a_,va="center",fontsize=9,fontweight="bold")
ax.plot([0.2,10.8],[n-3,n-3],color="black",lw=1.5)
y=n-3.5
for kind,*cells in rows:
    if kind=="cat": ax.add_patch(plt.Rectangle((0.2,y-0.5),3.6,1,color="#D9D9D9"))
    fw="bold" if kind in("cat","sub","tot") else "normal"
    for x,c,a_ in zip(X,cells,al): ax.text(x,y,c,ha=a_,va="center",fontsize=9,fontweight=fw)
    if kind in("sub","tot"): ax.plot([0.2,10.8],[y-0.5,y-0.5],color="black",lw=1.2); ax.plot([0.2,10.8],[y+0.5,y+0.5],color="black",lw=0.5)
    y-=1
fig.savefig(OUT+"3_portfoy_tablosu_14.12.2026.png",bbox_inches="tight"); plt.close(fig)
print("ok", {c:round(cv[c]/TOTAL*100,2) for c in cats})
