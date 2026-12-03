import numpy as np, struct
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle, FancyArrowPatch
from matplotlib.colors import LightSource
plt.rcParams.update({"font.family":"Carlito","savefig.dpi":220})
O="out/"
# wymiary [mm]
d1=55; g=1.5; D2=275; G=1.5; lc=700; lr=600; stub=150
r1i=d1/2; r1o=r1i+g; r2i=D2/2; r2o=r2i+G
x0=0
segs=[("pipe",-stub,0),("ch",0,lc),("pipe",lc,lc+lr),("ch",lc+lr,2*lc+lr),("pipe",2*lc+lr,2*lc+lr+stub)]
# ---------- rysunek 2D (przekrój osiowy)
fig,ax=plt.subplots(figsize=(12.5,4.6))
ax.set_aspect("equal"); ax.axis("off")
def hrect(x,y,w,h): ax.add_patch(Rectangle((x,y),w,h,facecolor="none",edgecolor="black",hatch="////",lw=0.8))
for kind,a,b in segs:
    if kind=="pipe":
        for s in (1,-1):
            y=r1i if s>0 else -r1o
            hrect(a,y,b-a,g)
    else:
        for s in (1,-1):
            y=r2i if s>0 else -r2o
            hrect(a-G,y,(b-a)+2*G,G)
        for xw in (a-G,b):
            hrect(xw,r1o,G,r2i-r1o); hrect(xw,-r2i,G,r2i-r1o)
L_tot=2*lc+lr
ax.plot([-stub-60,L_tot+stub+60],[0,0],color="black",lw=0.6,ls=(0,(12,3,2,3)))
def dim_h(x1,x2,y,txt,ext_from=None):
    ax.annotate("",xy=(x1,y),xytext=(x2,y),arrowprops=dict(arrowstyle="<|-|>",lw=0.7,color="black",shrinkA=0,shrinkB=0,mutation_scale=8))
    ax.text((x1+x2)/2,y+12,txt,ha="center",va="bottom",fontsize=10)
    if ext_from is not None:
        for x in (x1,x2): ax.plot([x,x],[ext_from,y+(8 if y>0 else -8)],color="black",lw=0.5)
def dim_v(x,y1,y2,txt):
    ax.annotate("",xy=(x,y1),xytext=(x,y2),arrowprops=dict(arrowstyle="<|-|>",lw=0.7,color="black",shrinkA=0,shrinkB=0,mutation_scale=8))
    ax.text(x+14,(y1+y2)/2,txt,ha="left",va="center",fontsize=10,rotation=90)
top=r2o
dim_h(0,lc,top+60,"l$_c$ = 700",ext_from=top)
dim_h(lc,lc+lr,top+60,"l$_r$ = 600",ext_from=top)
dim_h(lc+lr,L_tot,top+60,"l$_c$ = 700",ext_from=top)
dim_h(0,L_tot,top+150,"2000",ext_from=top+60)
dim_h(-stub,0,-r2o-60,"150",ext_from=-r1o); dim_h(L_tot,L_tot+stub,-r2o-60,"150",ext_from=-r1o)
dim_v(lc*0.82,-r2i,r2i,"Ø275")
ax.annotate("",xy=(lc+lr*0.3,-r1i),xytext=(lc+lr*0.3,r1i),arrowprops=dict(arrowstyle="<|-|>",lw=0.7,shrinkA=0,shrinkB=0,mutation_scale=8)); ax.text(lc+lr*0.3+12,r1o+18,"Ø55",fontsize=10)
ax.text(-stub-20,40,"WLOT\nspalin",ha="right",va="bottom",fontsize=10)
ax.text(L_tot+stub+20,40,"WYLOT",ha="left",va="bottom",fontsize=10)
ax.annotate("",xy=(-stub+70,0),xytext=(-stub-60,0),arrowprops=dict(arrowstyle="-|>",lw=1.5,color="#C00000"))
ax.annotate("",xy=(L_tot+stub+80,0),xytext=(L_tot+stub-40,0),arrowprops=dict(arrowstyle="-|>",lw=1.5,color="#C00000"))
ax.text(lc*0.4,-r2i/2,"KOMORA 1",ha="center",fontsize=11,weight="bold")
ax.text(lc+lr+lc*0.5,-r2i/2,"KOMORA 2",ha="center",fontsize=11,weight="bold")
ax.text(lc+lr/2,-80,"kanał zewnętrzny\n(łączący)",ha="center",va="top",fontsize=9.5)
# tabelka rysunkowa
tx,ty,tw,th=L_tot-760,-r2o-330,920,190
ax.add_patch(Rectangle((tx,ty),tw,th,fill=False,lw=1.2))
for yy in (ty+th*0.5,ty+th*0.25): ax.plot([tx,tx+tw],[yy,yy],color="black",lw=0.7)
ax.plot([tx+tw*0.55,tx+tw*0.55],[ty,ty+th*0.5],color="black",lw=0.7)
ax.text(tx+tw/2,ty+th*0.75,"TŁUMIK REFLEKSYJNY 2-KOMOROWY\nZ KANAŁEM ZEWNĘTRZNYM",ha="center",va="center",fontsize=10.5,weight="bold")
ax.text(tx+10,ty+th*0.375,"Temat 13 – samochód, silnik 5-cyl.",va="center",fontsize=9)
ax.text(tx+10,ty+th*0.125,"Materiał: stal nierdzewna 1.4512",va="center",fontsize=9)
ax.text(tx+tw*0.55+10,ty+th*0.375,"Skala 1:10",va="center",fontsize=9)
ax.text(tx+tw*0.55+10,ty+th*0.125,"Wymiary w mm",va="center",fontsize=9)
ax.text(-stub,-r2o-200,"Uwagi:\n– rura Ø55×1,5 (wymiar wewnętrzny Ø55)\n– płaszcz komór Ø275×2 (wymiar wewn. Ø275)\n– dna komór blacha gr. 2 mm\n– m = F₂/F₁ = (275/55)² = 25",fontsize=9,va="top")
ax.set_xlim(-stub-170,L_tot+stub+200); ax.set_ylim(-r2o-345,r2o+185)
ax.set_title("Rysunek złożeniowy tłumika – przekrój osiowy",fontsize=13,weight="bold")
fig.tight_layout(); fig.savefig(O+"rys_rysunek_2D.png"); plt.close(fig)
# ---------- schemat ukladu 4,7 m
fig,ax=plt.subplots(figsize=(11,2.4)); ax.set_aspect("equal"); ax.axis("off")
xs=[0,1500,2200,2800,3500,4700]; s=1
ax.add_patch(Rectangle((-350,-200),350,400,facecolor="#D9D9D9",edgecolor="black")); ax.text(-175,0,"SILNIK",ha="center",va="center",fontsize=10)
for a,b in [(0,1500),(2200,2800),(3500,4700)]: ax.add_patch(Rectangle((a,-29),b-a,58,facecolor="#A5A5A5",edgecolor="black",lw=0.8))
for a,b in [(1500,2200),(2800,3500)]: ax.add_patch(Rectangle((a,-139),b-a,278,facecolor="#4472C4",edgecolor="black",lw=0.8))
ax.text(1850,0,"komora 1",ha="center",va="center",color="white",fontsize=10,weight="bold"); ax.text(3150,0,"komora 2",ha="center",va="center",color="white",fontsize=10,weight="bold")
for a,b,t in [(0,1500,"1500"),(1500,2200,"700"),(2200,2800,"600"),(2800,3500,"700"),(3500,4700,"1200")]:
    ax.annotate("",xy=(a,230),xytext=(b,230),arrowprops=dict(arrowstyle="<|-|>",lw=0.7,mutation_scale=8,shrinkA=0,shrinkB=0)); ax.text((a+b)/2,250,t,ha="center",fontsize=9.5)
ax.annotate("",xy=(0,-260),xytext=(4700,-260),arrowprops=dict(arrowstyle="<|-|>",lw=0.7,mutation_scale=8,shrinkA=0,shrinkB=0)); ax.text(2350,-330,"długość układu wydechowego 4700 mm",ha="center",fontsize=10)
ax.set_xlim(-400,4800); ax.set_ylim(-380,330)
fig.tight_layout(); fig.savefig(O+"rys_schemat_ukladu.png",bbox_inches="tight",pad_inches=0.1); plt.close(fig)
# ---------- STL
tris=[]
def stl_tube(x1,x2,r,inward=False,n=72):
    th=np.linspace(0,2*np.pi,n+1)
    for i in range(n):
        p=[(x1,r*np.cos(th[i]),r*np.sin(th[i])),(x2,r*np.cos(th[i]),r*np.sin(th[i])),(x2,r*np.cos(th[i+1]),r*np.sin(th[i+1])),(x1,r*np.cos(th[i+1]),r*np.sin(th[i+1]))]
        t1=(p[0],p[2],p[1]); t2=(p[0],p[3],p[2])
        if inward: t1=t1[::-1]; t2=t2[::-1]
        tris.extend([t1,t2])
def stl_ann(x,r0,r1,facing,n=72):
    th=np.linspace(0,2*np.pi,n+1)
    for i in range(n):
        a=(x,r0*np.cos(th[i]),r0*np.sin(th[i])); b=(x,r1*np.cos(th[i]),r1*np.sin(th[i]))
        c_=(x,r1*np.cos(th[i+1]),r1*np.sin(th[i+1])); d=(x,r0*np.cos(th[i+1]),r0*np.sin(th[i+1]))
        t1=(a,b,c_); t2=(a,c_,d)
        if facing<0: t1=t1[::-1]; t2=t2[::-1]
        tris.extend([t1,t2])
for kind,a,b in segs:
    if kind=="pipe":
        stl_tube(a,b,r1o); stl_tube(a,b,r1i,True); stl_ann(a,r1i,r1o,-1); stl_ann(b,r1i,r1o,1)
    else:
        stl_tube(a-G,b+G,r2o); stl_tube(a,b,r2i,True)
        stl_ann(a-G,r1o,r2o,-1); stl_ann(b+G,r1o,r2o,1); stl_ann(a,r1o,r2i,1); stl_ann(b,r1o,r2i,-1)
        stl_tube(a-G,a,r1o,True); stl_tube(b,b+G,r1o,True)
with open(O+"tlumik_temat13.stl","wb") as f:
    f.write(b"Tlumik 2-komorowy z kanalem zewnetrznym - Temat 13".ljust(80,b" ")); f.write(struct.pack("<I",len(tris)))
    for t in tris:
        v=np.array(t); nrm=np.cross(v[1]-v[0],v[2]-v[0]); ln=np.linalg.norm(nrm); nrm=nrm/ln if ln>0 else nrm
        f.write(struct.pack("<12fH",*nrm,*v[0],*v[1],*v[2],0))
print(len(tris))
