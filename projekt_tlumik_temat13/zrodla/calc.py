import numpy as np, json
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
plt.rcParams.update({"font.family":"Carlito","font.size":11,"axes.edgecolor":"#BFBFBF","axes.grid":True,
 "grid.color":"#D9D9D9","grid.linewidth":0.8,"axes.spines.top":False,"axes.spines.right":False,
 "axes.titlesize":13,"axes.titleweight":"bold","savefig.dpi":200})
BLUE,ORANGE,GRAY,GREEN="#4472C4","#ED7D31","#A5A5A5","#70AD47"
O="out/"
# ---- dane
D=0.0718; z=5; nmax=5100; B=70; t=470; Lsys=4.7; tau=2
c=345*np.sqrt((t+273)/295)
def Lpl(n): return 15.8*np.log10(D*n*np.sqrt(z))+B
def f1(n): return n*z/(60*tau)
# ---- przeplyw / srednica rury
S=1.1*D; Vss=z*np.pi/4*D**2*S; etav=0.9; T0=293
Q=Vss*nmax/(60*tau)*etav*(t+273)/T0
d1=0.055; F1=np.pi/4*d1**2; v1=Q/F1
D2=0.275; F2=np.pi/4*D2**2; m=F2/F1; v2=Q/F2
lc=0.70; lr=0.60
def k(f): return 2*np.pi*f/c
def LTL(f,m=None,lc=None,lr=None):
    m=m or globals()['m']; lc=lc or globals()['lc']; lr=lr or globals()['lr']
    kk=k(f)
    A=1/(4*m)*((m+1)**2*np.cos(2*kk*(lc+lr))-(m-1)**2*np.cos(2*kk*(lc-lr)))
    Bv=1/(8*m**2)*((m**2+1)*(m+1)**2*np.sin(2*kk*(lc+lr))-(m**2+1)*(m-1)**2*np.sin(2*kk*(lc-lr))-2*(m**2-1)**2*np.sin(2*kk*lr))
    return A,Bv,10*np.log10(A**2+Bv**2)
def L1(f): return 10*np.log10(1+0.25*(m-1/m)**2*np.sin(k(f)*lc)**2)
fc=c/(2*np.pi)/np.sqrt(m*lc*lr+lc/3*(lc-lr))
R={}
R["c"]=c; R["S"]=S; R["Vss"]=Vss; R["Q"]=Q; R["v1"]=v1; R["v2"]=v2; R["m"]=m; R["fc"]=fc
R["F1"]=F1; R["F2"]=F2
# lambda/4 dla f1max
R["lam_max"]=c/f1(nmax)
ns=[800,1000,1500,2000,2500,3000,3500,4000,4500,5100]
R["tab_n"]=[dict(n=n,f1=f1(n),inner=D*n*np.sqrt(z),lg=np.log10(D*n*np.sqrt(z)),L=Lpl(n),lam=c/f1(n),
   ltl=LTL(f1(n))[2],after=Lpl(n)-LTL(f1(n))[2],ltl1=L1(f1(n)),f2=2*f1(n),f3=3*f1(n),f4=4*f1(n)) for n in ns]
R["harm"]=[dict(mm=i,f=i*f1(nmax),ltl=LTL(i*f1(nmax))[2]) for i in range(1,11)]
fe=f1(nmax); A,Bv,L=LTL(fe)
kk=k(fe)
R["ex"]=dict(f=fe,k=kk,a1=2*kk*(lc+lr),a2=2*kk*(lc-lr),a3=2*kk*lr,A=A,B=Bv,L=L,
  cos1=np.cos(2*kk*(lc+lr)),cos2=np.cos(2*kk*(lc-lr)),sin1=np.sin(2*kk*(lc+lr)),sin2=np.sin(2*kk*(lc-lr)),sin3=np.sin(2*kk*lr))
fg=np.arange(20,2001,1.0); Lg=LTL(fg)[2]
band=(fg>=f1(800))&(fg<=f1(nmax))
R["ltl_band_mean"]=float(Lg[band].mean()); R["ltl_band_min"]=float(Lg[band].min()); R["ltl_band_max"]=float(Lg[band].max())
R["ltl_all_mean"]=float(Lg.mean())
nn=np.arange(800,5101,50); before=Lpl(nn); after=before-LTL(f1(nn))[2]
R["avg_red"]=float((before-after).mean())
# ---- rysunki
def save(fig,name): fig.tight_layout(); fig.savefig(O+name); plt.close(fig)
# 1 pasma
fig,ax=plt.subplots(figsize=(7.5,4.3))
nl=np.linspace(800,5100,200)
for i,col in zip(range(1,5),[BLUE,ORANGE,GRAY,GREEN]):
    ax.plot(nl,i*f1(nl),color=col,lw=2.2,label=f"m = {i}"+(" (podstawowa)" if i==1 else ""))
for lo,hi,lab in [(22.4,45,"31,5"),(45,90,"63"),(90,180,"125"),(180,355,"250"),(355,710,"500"),(710,1420,"1000")]:
    pass
ax.set_xlabel("Prędkość obrotowa n [obr/min]"); ax.set_ylabel("Częstotliwość f [Hz]")
ax.set_title("Częstotliwości harmoniczne hałasu wylotu w funkcji n"); ax.legend(frameon=False); ax.set_xlim(800,5100); ax.set_ylim(0,900)
save(fig,"rys_pasma.png")
# 2 L(f)
fig,ax=plt.subplots(figsize=(7.5,4.3))
fl=f1(nl); ax.plot(fl,Lpl(nl),color=BLUE,lw=2.2)
ax.plot([f1(n) for n in ns],[Lpl(n) for n in ns],"o",color=BLUE,ms=6)
for n in ns:
    if n in (800,2000,3000,4000,5100): ax.annotate(f"{n} obr/min",(f1(n),Lpl(n)),textcoords="offset points",xytext=(6,-14),fontsize=9,color="#404040")
ax.set_xlabel("Częstotliwość podstawowa f₁ [Hz]"); ax.set_ylabel("Poziom ciśnienia akustycznego L [dB]")
ax.set_title("Poziom emisji ciśnienia akustycznego silnika (1 m)"); ax.set_xlim(20,230); ax.set_ylim(100,120)
save(fig,"rys_L_f.png")
# 3 jednokomorowy vs dwukomorowy
fig,ax=plt.subplots(figsize=(7.5,4.3))
ax.plot(fg,L1(fg),color=GRAY,lw=1.8,label="tłumik 1-komorowy, wzór (3)")
ax.plot(fg,Lg,color=BLUE,lw=1.6,label="tłumik 2-komorowy z kanałem zewn., wzory (7)–(9)")
ax.set_xscale("log"); ax.set_xticks([20,50,100,200,500,1000,2000]); ax.set_xticklabels(["20","50","100","200","500","1000","2000"])
ax.set_xlabel("Częstotliwość f [Hz]"); ax.set_ylabel("Tłumienie przenoszenia L$_{TL}$ [dB]")
ax.set_title("Porównanie tłumika 1- i 2-komorowego (m = 25, l$_c$ = 0,7 m)"); ax.legend(frameon=False,loc="upper left"); ax.set_xlim(20,2000); ax.set_ylim(0,80)
save(fig,"rys_porownanie_komor.png")
# 4 LTL charakterystyka
fig,ax=plt.subplots(figsize=(7.5,4.3))
ax.axvspan(f1(800),f1(nmax),color=ORANGE,alpha=0.12,lw=0,label="zakres f₁ (800–5100 obr/min)")
ax.plot(fg,Lg,color=BLUE,lw=1.6,label="L$_{TL}$ – zaprojektowany tłumik")
ax.axvline(fc,color="#C00000",ls="--",lw=1.2,label=f"częstotliwość odcięcia ≈ {fc:.1f} Hz".replace(".",","))
ax.set_xscale("log"); ax.set_xticks([20,50,100,200,500,1000,2000]); ax.set_xticklabels(["20","50","100","200","500","1000","2000"])
ax.set_xlabel("Częstotliwość f [Hz]"); ax.set_ylabel("Tłumienie przenoszenia L$_{TL}$ [dB]")
ax.set_title("Charakterystyka tłumienia zaprojektowanego tłumika"); ax.legend(frameon=False,loc="upper left",fontsize=9.5); ax.set_xlim(20,2000); ax.set_ylim(0,80)
save(fig,"rys_LTL.png")
# 5 przed/po
fig,ax=plt.subplots(figsize=(7.5,4.3))
ax.plot(f1(nn),before,color=ORANGE,lw=2.2,label="przed zastosowaniem tłumika")
ax.plot(f1(nn),after,color=BLUE,lw=2.2,label="po zastosowaniu tłumika")
ax.fill_between(f1(nn),after,before,color=BLUE,alpha=0.08,lw=0)
ax.set_xlabel("Częstotliwość podstawowa f₁ [Hz]"); ax.set_ylabel("Poziom ciśnienia akustycznego L [dB]")
ax.set_title("Poziom emisji ciśnienia akustycznego przed i po tłumiku"); ax.legend(frameon=False,loc="lower left"); ax.set_xlim(30,215); ax.set_ylim(50,125)
save(fig,"rys_przed_po.png")
# wariant I vs II
m1,lc1,lr1=16,0.60,1.00
fc1=c/(2*np.pi)/np.sqrt(m1*lc1*lr1+lc1/3*(lc1-lr1))
LgI=LTL(fg,m1,lc1,lr1)[2]
R["varI"]=dict(m=m1,lc=lc1,lr=lr1,fc=fc1,mean=float(LgI[band].mean()),min=float(LgI[band].min()),fmin=float(fg[band][LgI[band].argmin()]))
R["varII"]=dict(mean=float(Lg[band].mean()),min=float(Lg[band].min()),fmin=float(fg[band][Lg[band].argmin()]))
fig,ax=plt.subplots(figsize=(7.5,4.3))
fb=np.arange(25,260,0.5)
ax.axvspan(f1(800),f1(nmax),color=ORANGE,alpha=0.12,lw=0,label="zakres f₁ (800–5100 obr/min)")
ax.plot(fb,LTL(fb,m1,lc1,lr1)[2],color=GRAY,lw=2,label="wariant I: m = 16, l$_c$ = 0,60 m, l$_r$ = 1,00 m")
ax.plot(fb,LTL(fb)[2],color=BLUE,lw=2.2,label="wariant II (przyjęty): m = 25, l$_c$ = 0,70 m, l$_r$ = 0,60 m")
ax.set_xlabel("Częstotliwość f [Hz]"); ax.set_ylabel("Tłumienie przenoszenia L$_{TL}$ [dB]")
ax.set_title("Dobór wymiarów tłumika – porównanie wariantów"); ax.legend(frameon=False,loc="lower right",fontsize=9.5); ax.set_xlim(25,260); ax.set_ylim(0,60)
save(fig,"rys_warianty.png")
R["nn"]=nn.tolist()
json.dump(R,open(O+"wyniki.json","w"),indent=1,default=float)
print(json.dumps({k:v for k,v in R.items() if not isinstance(v,list)},indent=1,default=float))
for r in R["tab_n"]: print({k:round(v,2) for k,v in r.items()})
for r in R["harm"]: print({k:round(v,2) for k,v in r.items()})
