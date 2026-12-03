import numpy as np
from PIL import Image, ImageDraw
# geometria [mm], scianka 1,5 wszedzie
t=1.5; r1i=27.5; r1o=r1i+t; r2i=137.5; r2o=r2i+t
Ls=150; Lc=700+2*t; Lr=600
X=[0,Ls,Ls+Lc,Ls+Lc+Lr,Ls+2*Lc+Lr,2*Ls+2*Lc+Lr]  # granice segmentow (zewn.)
STEEL=np.array([0.80,0.81,0.83]); INNER=np.array([0.86,0.87,0.89]); CUTC=np.array([0.55,0.58,0.63])
def build(th0=0,th1=2*np.pi,n=120):
    tri=[]; full=abs(th1-th0-2*np.pi)<1e-9
    th=np.linspace(th0,th1,n+1)
    P=lambda x,r,a:(x,r*np.cos(a),r*np.sin(a))
    def tube(x1,x2,r,out,col):
        for i in range(n):
            a,b=th[i],th[i+1]; am=(a+b)/2; nn=np.array([0,np.cos(am),np.sin(am)])*(1 if out else -1)
            v=[P(x1,r,a),P(x2,r,a),P(x2,r,b),P(x1,r,b)]
            tri.append(((v[0],v[1],v[2]),nn,col)); tri.append(((v[0],v[2],v[3]),nn,col))
    def ann(x,ra,rb,sgn,col):
        for i in range(n):
            a,b=th[i],th[i+1]; v=[P(x,ra,a),P(x,rb,a),P(x,rb,b),P(x,ra,b)]; nn=np.array([sgn,0,0.])
            tri.append(((v[0],v[1],v[2]),nn,col)); tri.append(((v[0],v[2],v[3]),nn,col))
    def cut(x1,x2,ra,rb):
        if full: return
        for a,s in ((th0,-1),(th1,1)):
            nn=s*np.array([0,-np.sin(a),np.cos(a)])
            v=[P(x1,ra,a),P(x2,ra,a),P(x2,rb,a),P(x1,rb,a)]
            tri.append(((v[0],v[1],v[2]),nn,CUTC)); tri.append(((v[0],v[2],v[3]),nn,CUTC))
    # rury
    for a,b in [(X[0],X[1]),(X[2],X[3]),(X[4],X[5])]:
        tube(a,b,r1o,True,STEEL); tube(a,b,r1i,False,INNER); cut(a,b,r1i,r1o)
    ann(X[0],r1i,r1o,-1,STEEL); ann(X[5],r1i,r1o,1,STEEL)
    for a,b in [(X[1],X[2]),(X[3],X[4])]:
        tube(a,b,r2o,True,STEEL); tube(a+t,b-t,r2i,False,INNER)
        ann(a,r1o,r2o,-1,STEEL); ann(b,r1o,r2o,1,STEEL); ann(a+t,r1i,r2i,1,INNER); ann(b-t,r1i,r2i,-1,INNER)
        tube(a,a+t,r1i,False,INNER); tube(b-t,b,r1i,False,INNER)
        cut(a,b,r2i,r2o); cut(a,a+t,r1i,r2i); cut(b-t,b,r1i,r2i)
    return tri
def rot(az,el):
    a,e=np.radians(az),np.radians(el)
    Rz=np.array([[np.cos(a),-np.sin(a),0],[np.sin(a),np.cos(a),0],[0,0,1]]); Rx=np.array([[1,0,0],[0,np.cos(e),-np.sin(e)],[0,np.sin(e),np.cos(e)]])
    return Rx@Rz
def render(tri,az,el,W,H,bg="white",pad=40):
    R=rot(az,el); view=R[1,:]  # depth axis (wieksze = dalej)
    V=np.array([np.array(t[0]) for t in tri]); N=np.array([t[1] for t in tri]); C=np.array([t[2] for t in tri])
    Vr=V@R.T; sx,dep,sy=Vr[...,0],Vr[...,1],Vr[...,2]
    mn=[sx.min(),sy.min()]; mx=[sx.max(),sy.max()]
    sc=min((W-2*pad)/(mx[0]-mn[0]),(H-2*pad)/(mx[1]-mn[1]))
    ox=(W-(mx[0]-mn[0])*sc)/2; oy=(H-(mx[1]-mn[1])*sc)/2
    tx=lambda X_,Y_:((X_-mn[0])*sc+ox, H-((Y_-mn[1])*sc+oy))
    px,py=tx(sx,sy)
    if bg=="grad":
        g=np.linspace(0,1,H)[:,None,None]; img=(np.array([0.97,0.98,1.0])*(1-g)+np.array([0.80,0.84,0.90])*g)*np.ones((H,W,3))
    else: img=np.ones((H,W,3))
    zb=np.full((H,W),np.inf)
    Lg=np.array([-0.35,-0.75,0.55]); Lg/=np.linalg.norm(Lg); Nr=N@R.T
    eye=np.array([0,-1,0.])
    for i in range(len(V)):
        x=px[i]; y=py[i]; z=dep[i]; n=Nr[i]
        if n@(-eye)>0 and np.all(C[i]==STEEL) and False: pass
        diff=max(0,n@Lg); h=(Lg+(-np.array([0,1,0])))/np.linalg.norm(Lg+(-np.array([0,1,0]))); spec=max(0,n@h)**30
        col=np.clip(C[i]*(0.50+0.50*diff+0.12*max(0,-(n@Lg)))+0.22*spec,0,1)
        x0,x1=int(max(0,np.floor(x.min()))),int(min(W-1,np.ceil(x.max()))); y0,y1=int(max(0,np.floor(y.min()))),int(min(H-1,np.ceil(y.max())))
        if x1<x0 or y1<y0: continue
        XX,YY=np.meshgrid(np.arange(x0,x1+1)+0.5,np.arange(y0,y1+1)+0.5)
        den=(y[1]-y[2])*(x[0]-x[2])+(x[2]-x[1])*(y[0]-y[2])
        if abs(den)<1e-9: continue
        w0=((y[1]-y[2])*(XX-x[2])+(x[2]-x[1])*(YY-y[2]))/den; w1=((y[2]-y[0])*(XX-x[2])+(x[0]-x[2])*(YY-y[2]))/den; w2=1-w0-w1
        ins=(w0>=-1e-3)&(w1>=-1e-3)&(w2>=-1e-3); Z=w0*z[0]+w1*z[1]+w2*z[2]
        sub=zb[y0:y1+1,x0:x1+1]; m=ins&(Z<sub); sub[m]=Z[m]; img[y0:y1+1,x0:x1+1][m]=col
    # krawedzie: wspolne krawedzie trojkatow
    key=lambda p:tuple(np.round(p,3))
    E={}
    for i,(t_,n_,c_) in enumerate(tri):
        for a,b in ((0,1),(1,2),(2,0)):
            k=tuple(sorted((key(t_[a]),key(t_[b])))); E.setdefault(k,[]).append(i)
    vdir=view
    segs=[]
    for k,fs in E.items():
        if len(fs)==1: feat=True
        else:
            n1,n2=N[fs[0]],N[fs[1]]
            feat=(n1@n2<np.cos(np.radians(25))) or ((n1@vdir)*(n2@vdir)<0)
            # krawedz przekatnej kwadratu (ta sama plaszczyzna) pomijamy automatycznie
        if feat: segs.append(k)
    im=Image.fromarray((img*255).astype(np.uint8)); dr=ImageDraw.Draw(im)
    for a,b in segs:
        a=np.array(a);b=np.array(b)
        qa=R@a; qb=R@b; A2=np.array(tx(qa[0],qa[2])); B2=np.array(tx(qb[0],qb[2]))
        ns=max(2,int(np.linalg.norm(B2-A2)/2))
        pts=[]
        for s0 in np.linspace(0,1,ns+1):
            q=qa+(qb-qa)*s0; X_,Y_=tx(q[0],q[2]); xi,yi=int(X_),int(Y_); vis=False
            for dx in (-1,0,1):
                for dy in (-1,0,1):
                    if 0<=yi+dy<H and 0<=xi+dx<W and q[1]<=zb[yi+dy,xi+dx]+3: vis=True
            if vis: pts.append((X_,Y_))
            else:
                if len(pts)>1: dr.line(pts,fill=(25,25,30),width=2)
                pts=[]
        if len(pts)>1: dr.line(pts,fill=(25,25,30),width=2)
    return im
if __name__=="__main__":
    O="out/"
    full=build(); 
    render(full,-30,24,2600,1000,bg="grad").save(O+"cad_iso.png")
    R=rot(-30,24); cam=-R[1,:]; phi=np.arctan2(cam[2],cam[1])
    cutm=build(phi+np.pi/4,phi+np.pi/4+1.5*np.pi)
    render(cutm,-30,24,2600,1000,bg="grad").save(O+"cad_iso_przekroj.png")
    render(full,-30,24,1400,560,bg="white",pad=10).save(O+"cad_iso_white.png")
