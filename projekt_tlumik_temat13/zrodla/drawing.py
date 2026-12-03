import numpy as np, matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Polygon, Circle, Rectangle, FancyArrowPatch
from matplotlib.path import Path
plt.rcParams.update({"font.family":"DejaVu Sans","hatch.linewidth":0.45,"pdf.fonttype":42})
O="out/"
MM=72/25.4  # pt per mm
THK=0.5*MM; THN=0.25*MM
fig=plt.figure(figsize=(420/25.4,297/25.4)); ax=fig.add_axes([0,0,1,1]); ax.set_xlim(0,420); ax.set_ylim(0,297); ax.set_aspect("equal"); ax.axis("off")
def L(xs,ys,lw=THN,**k): ax.plot(xs,ys,color="black",lw=lw,solid_capstyle="butt",**k)
def T(x,y,s,size=3.5,**k): ax.text(x,y,s,fontsize=size/0.72*MM*0.72*1.0/0.72*0.72 if False else size*MM/0.72*0.72*1.38,**k)
def txt(x,y,s,h=2.5,ha="center",va="bottom",rot=0,**k): ax.text(x,y,s,fontsize=h*MM*1.38,ha=ha,va=va,rotation=rot,**k)
def arrow(x,y,dx,dy,l=2.5,w=0.9):
    n=np.hypot(dx,dy); ux,uy=dx/n,dy/n; px,py=-uy,ux
    ax.add_patch(Polygon([(x,y),(x-ux*l+px*w/2,y-uy*l+py*w/2),(x-ux*l-px*w/2,y-uy*l-py*w/2)],closed=True,color="black",lw=0))
def dimH(x1,x2,yobj1,yobj2,yd,text,tx=None):
    for x,yo in ((x1,yobj1),(x2,yobj2)):
        s=1 if yd>yo else -1; L([x,x],[yo+s*1.0,yd+s*2.0])
    L([x1,x2],[yd,yd]); arrow(x1,yd,-1,0); arrow(x2,yd,1,0)
    txt((x1+x2)/2 if tx is None else tx,yd+0.6,text,h=2.5)
def dimV(y1,y2,xd,text,xobj=None,side="left"):
    L([xd,xd],[y1,y2]); arrow(xd,y1,0,-1); arrow(xd,y2,0,1)
    txt(xd-0.6 if side=="left" else xd+0.6,(y1+y2)/2,text,ha="right" if side=="left" else "left",va="center",rot=90) if False else \
    txt(xd-0.7,(y1+y2)/2,text,ha="center",va="bottom",rot=90)
def center(xs,ys): L(xs,ys,lw=THN,dashes=(12,2,1.5,2))
# ---------- ramka
ax.add_patch(Rectangle((20,10),390,277,fill=False,lw=0.7*MM))
for x,y in ((210,287),(210,10)): L([x,x],[y,y+(5 if y>200 else -5)],lw=0.7*MM)
for x,y in ((20,148.5),(410,148.5)): L([x-(5 if x<100 else -5),x],[y,y],lw=0.7*MM)
# ---------- geometria (model mm)
t=1.5; r1i=27.5; r1o=29; r2i=137.5; r2o=139; Ls=150; Lc=703; Lr=600
X=[0,Ls,Ls+Lc,Ls+Lc+Lr,Ls+2*Lc+Lr,2*Ls+2*Lc+Lr]; Ltot=X[5]
S=0.1; x0=42; ya=212
P=lambda x,r:(x0+x*S,ya+r*S)
Te=6.0  # pogrubienie scianek (zaczernienie) w mm modelu
def wall_half(sg):
    outer=[(X[0],r1o),(X[1],r1o),(X[1],r2o),(X[2],r2o),(X[2],r1o),(X[3],r1o),(X[3],r2o),(X[4],r2o),(X[4],r1o),(X[5],r1o)]
    ri=r1o-Te; Ri=r2o-Te
    inner=[(X[5],ri),(X[4]-Te,ri),(X[4]-Te,Ri),(X[3]+Te,Ri),(X[3]+Te,ri),(X[2]-Te,ri),(X[2]-Te,Ri),(X[1]+Te,Ri),(X[1]+Te,ri),(X[0],ri)]
    pts=[P(x,sg*r) for x,r in outer+inner]
    ax.add_patch(Polygon(pts,closed=True,facecolor="black",edgecolor="black",lw=THN))
wall_half(1); wall_half(-1)
center([x0-6,x0+Ltot*S+6],[ya,ya])
# wymiary lancuchowe
plt.rcParams["mathtext.fontset"]="dejavusans"
yt=ya+r2o*S; yd=yt+8
tops=[r1o,r2o,r1o,r2o,r1o]
for i in range(5):
    dimH(x0+X[i]*S,x0+X[i+1]*S,ya+tops[i]*S,ya+tops[i]*S,yd,["150","703","600","703","150"][i])
dimH(x0,x0+Ltot*S,ya+r1o*S,ya+r1o*S,yd+8,"2306")
# srednice (w przekroju)
xd=x0+(X[1]+0.5*Lc)*S; yi=(r2o-Te)*S
L([xd,xd],[ya-yi,ya+yi]); arrow(xd,ya-yi,0,-1); arrow(xd,ya+yi,0,1)
txt(xd-0.6,ya+3,"Ø275",rot=90,ha="center",va="bottom")
xp=x0+(X[2]+0.5*Lr)*S
L([xp,xp],[ya-r1o*S-7,ya+r1o*S+7]); arrow(xp,ya-r1o*S,0,1); arrow(xp,ya+r1o*S,0,-1)
txt(xp-0.6,ya+r1o*S+1.2,"Ø58",rot=90,ha="center",va="bottom")
# znacznik szczegolu B
cB=P(X[1],r1o); ax.add_patch(Circle(cB,3.2,fill=False,lw=THN)); txt(cB[0]-4.6,cB[1]+2.2,"B",h=3.5)
txt(x0+Ltot*S/2,yd+14,"A–A",h=5)
# ---------- widok z lewej
cx,cy=352,ya
for r in (r2o,r1o,r1i): ax.add_patch(Circle((cx,cy),r*S,fill=False,lw=THK))
center([cx-r2o*S-4,cx+r2o*S+4],[cy,cy]); center([cx,cx],[cy-r2o*S-4,cy+r2o*S+4])
for sg in (1,-1):
    yy=cy+sg*(r2o*S+6); L([cx,cx],[yy-sg*2.5,yy+sg*2.5],lw=0.7*MM)
    L([cx,cx-7],[yy,yy]); arrow(cx-7,yy,-1,0,l=3,w=1.1); txt(cx-10.5,yy-2.5 if sg>0 else yy-2.5,"A",h=5,va="bottom")
a45=np.radians(45); pe=(cx+r2o*S*np.cos(a45),cy+r2o*S*np.sin(a45)); pk=(cx+22,cy+22)
L([pe[0],pk[0]],[pe[1],pk[1]]); arrow(pe[0],pe[1],-(pk[0]-pe[0]),-(pk[1]-pe[1])); L([pk[0],pk[0]+13],[pk[1],pk[1]]); txt(pk[0]+6.5,pk[1]+0.6,"Ø278")
# ---------- szczegol B (5:1)
SB=5.0; bx,by=88,128; R0=34
cxm,crm=X[1]+1.5,r1o
Q=lambda x,r:(bx+(x-cxm)*SB,by+(r-crm)*SB)
clip=Circle((bx,by),R0,transform=ax.transData)
shape=[(X[1]-40,r1i),(X[1]+t,r1i),(X[1]+t,r2i),(X[1],r2i),(X[1],r1o),(X[1]-40,r1o)]
poly=Polygon([Q(*p) for p in shape],closed=True,facecolor="white",edgecolor="black",lw=THK,hatch="////")
ax.add_patch(poly); poly.set_clip_path(clip)
ax.add_patch(Circle((bx,by),R0,fill=False,lw=THN,ls=(0,(6,2))))
p1=Q(X[1],r1o+3.5); p2=Q(X[1]+t,r1o+3.5)
L([p1[0]-9,p1[0]],[p1[1],p1[1]]); arrow(p1[0],p1[1],1,0); L([p2[0],p2[0]+9],[p2[1],p2[1]]); arrow(p2[0],p2[1],-1,0)
txt(p2[0]+5,p2[1]+0.6,"1,5")
q1=Q(X[1]-3.6,r1i); q2=Q(X[1]-3.6,r1o)
L([q1[0],q1[0]],[q1[1]-9,q1[1]]); arrow(q1[0],q1[1],0,1); L([q2[0],q2[0]],[q2[1],q2[1]+9]); arrow(q2[0],q2[1],0,-1)
txt(q2[0]-0.6,q2[1]+2.5,"1,5",rot=90,ha="center",va="bottom")
q3=Q(X[1]-1.0,r1i); kk=(q3[0]+10,q3[1]-13)
L([q3[0],kk[0]],[q3[1],kk[1]]); arrow(q3[0],q3[1],q3[0]-kk[0],q3[1]-kk[1]); L([kk[0],kk[0]+12],[kk[1],kk[1]]); txt(kk[0]+6,kk[1]+0.6,"Ø55")
txt(bx,by+R0+3,"B (5:1)",h=5)
# ---------- widok izometryczny
img=plt.imread(O+"cad_iso_white.png")
ax.imshow(img,extent=(160,340,84,156),interpolation="lanczos",zorder=0)
# ---------- wymagania techniczne
req=["Wymagania techniczne:",
"1. Materiał: stal nierdzewna X2CrTi12 (1.4512), grubość ścianek 1,5 mm.",
"2. Połączenia spawane metodą TIG, spoiny szczelne.",
"3. Wymiary akustyczne: $l_c$ = 700 mm (długość wewn. komory), $l_r$ = 600 mm,",
"    $m = F_2/F_1$ = 25.",
"4. Tolerancje wymiarów niezaznaczonych wg PN-EN 22768-1 – m.",
"5. Krawędzie stępić."]
for i,s_ in enumerate(req): txt(26,56-i*5.4,s_,h=2.5 if i else 3,ha="left",va="baseline",weight="bold" if i==0 else "normal")
# ---------- tabelka (PN-EN ISO 7200)
tx0,ty0,tw,th=230,10,180,48
ax.add_patch(Rectangle((tx0,ty0),tw,th,fill=False,lw=0.7*MM))
Lw=0.35*MM
xs=tx0+70
L([xs,xs],[ty0,ty0+th],lw=Lw)
rows=[ty0+th-9.6*i for i in range(6)]
for yy in rows[1:-1]: L([tx0,xs],[yy,yy],lw=Lw)
labs=[("Politechnika Warszawska",""),("Wydział Transportu",""),("Opracował:",""),("Sprawdził:",""),("Data:","")]
for i,(a,b) in enumerate(labs):
    y=rows[i]-9.6/2
    if i<2: txt(tx0+35,y,a,h=3 if i==0 else 2.7,va="center",weight="bold" if i==0 else "normal")
    else: txt(tx0+2,y+2.3,a,h=2,ha="left",va="center")
L([xs,tx0+tw],[ty0+22,ty0+22],lw=Lw); L([xs,tx0+tw],[ty0+11,ty0+11],lw=Lw)
txt(xs+55,ty0+38.5,"TŁUMIK DWUKOMOROWY",h=5,va="center",weight="bold")
txt(xs+55,ty0+29,"z kanałem zewnętrznym – Temat 13",h=3,va="center")
txt(xs+2,ty0+20,"Nr rysunku",h=1.8,ha="left",va="top"); txt(xs+33,ty0+15.2,"WT-T13-01",h=3.5,va="center")
L([xs+66,xs+66],[ty0+11,ty0+22],lw=Lw); txt(xs+68,ty0+20,"Arkusz",h=1.8,ha="left",va="top"); txt(xs+88,ty0+15.2,"1/1",h=3.5,va="center")
cells=[(xs,"Skala","1:10"),(xs+22,"Masa","18,6 kg"),(xs+48,"Format","A3"),(xs+66,"Materiał","1.4512")]
for i,(x,a,b) in enumerate(cells):
    if i: L([x,x],[ty0,ty0+11],lw=Lw)
    nx=cells[i+1][0] if i<3 else tx0+tw
    txt(x+1.5,ty0+9.6,a,h=1.8,ha="left",va="top"); txt((x+nx)/2,ty0+4.2,b,h=3.2,va="center")
# symbol rzutowania (metoda europejska) w tabelce
sx,sy=xs+58.5,ty0+15.6
ax.add_patch(Polygon([(sx-7,sy-2.2),(sx-7,sy+2.2),(sx-1.5,sy+3.5),(sx-1.5,sy-3.5)],closed=True,fill=False,lw=THN))
for r in (3.5,2.2): ax.add_patch(Circle((sx+3.5,sy),r,fill=False,lw=THN))
L([sx-8,sx-0.5],[sy,sy],dashes=(4,1,1,1)); L([sx+3.5-4.5,sx+3.5+4.5],[sy,sy],dashes=(4,1,1,1))
fig.savefig(O+"Rysunek_tlumik_A3.pdf"); fig.savefig(O+"rys_rysunek_A3.png",dpi=220)
print("ok")
