import numpy as np
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
plt.rcParams.update({"font.family":"Carlito"})
O="out/"
d1=55; g=1.5; D2=275; G=2.0; lc=700; lr=600; stub=150
r1i=d1/2; r1o=r1i+g; r2i=D2/2; r2o=r2i+G
segs=[("pipe",-stub,0),("ch",0,lc),("pipe",lc,lc+lr),("ch",lc+lr,2*lc+lr),("pipe",2*lc+lr,2*lc+lr+stub)]
PIPE=np.array([0.62,0.62,0.64]); SHELL=np.array([0.27,0.45,0.77]); INNER=np.array([0.80,0.85,0.92]); CUT=np.array([0.85,0.20,0.15])
def P(x,r,t): return np.array([x,r*np.cos(t),r*np.sin(t)])
def build(cut,az=-28,el=22):
    T=[]
    a_,e_=np.radians(az),np.radians(el)
    Rz=np.array([[np.cos(a_),-np.sin(a_),0],[np.sin(a_),np.cos(a_),0],[0,0,1]]); Rx=np.array([[1,0,0],[0,np.cos(e_),-np.sin(e_)],[0,np.sin(e_),np.cos(e_)]])
    cam=-(Rx@Rz)[1,:]; phi=np.arctan2(cam[2],cam[1])
    th0,th1=(phi+np.pi/4,phi+np.pi/4+1.5*np.pi) if cut else (0,2*np.pi)
    n=96; th=np.linspace(th0,th1,n+1)
    def tube(x1,x2,r,col):
        for i in range(n):
            a,b,c,d=P(x1,r,th[i]),P(x2,r,th[i]),P(x2,r,th[i+1]),P(x1,r,th[i+1])
            T.append(((a,b,c),col)); T.append(((a,c,d),col))
    def ann(x,r0,r1,col):
        for i in range(n):
            a,b,c,d=P(x,r0,th[i]),P(x,r1,th[i]),P(x,r1,th[i+1]),P(x,r0,th[i+1])
            T.append(((a,b,c),col)); T.append(((a,c,d),col))
    def cutface(x1,x2,r0,r1):
        if not cut: return
        for t in (th0,th1):
            a,b,c,d=P(x1,r0,t),P(x2,r0,t),P(x2,r1,t),P(x1,r1,t)
            T.append(((a,b,c),CUT)); T.append(((a,c,d),CUT))
    for kind,a,b in segs:
        if kind=="pipe":
            tube(a,b,r1o,PIPE); tube(a,b,r1i,PIPE*0.7); ann(a,r1i,r1o,PIPE); ann(b,r1i,r1o,PIPE); cutface(a,b,r1i,r1o)
        else:
            tube(a-G,b+G,r2o,SHELL); tube(a,b,r2i,INNER)
            ann(a-G,r1o,r2o,SHELL); ann(b+G,r1o,r2o,SHELL); ann(a,r1o,r2i,INNER); ann(b,r1o,r2i,INNER)
            cutface(a-G,b+G,r2i,r2o); cutface(a-G,a,r1o,r2i); cutface(b,b+G,r1o,r2i)
    return T
def render(T,az,el,W=2400,H=1000,name="x.png",title=""):
    az,el=np.radians(az),np.radians(el)
    Rz=np.array([[np.cos(az),-np.sin(az),0],[np.sin(az),np.cos(az),0],[0,0,1]])
    Rx=np.array([[1,0,0],[0,np.cos(el),-np.sin(el)],[0,np.sin(el),np.cos(el)]])
    # world: x axis along pipe, z up -> map: view uses (x,y,z) with y depth
    R=Rx@Rz
    V=np.array([t for t,_ in T]); C=np.array([c for _,c in T])
    Vr=V@R.T   # columns: screen x, depth, screen y
    sx,dep,sy=Vr[...,0],Vr[...,1],Vr[...,2]
    mn=np.array([sx.min(),sy.min()]); mx=np.array([sx.max(),sy.max()])
    sc=min((W-80)/(mx[0]-mn[0]),(H-80)/(mx[1]-mn[1]))
    px=(sx-mn[0])*sc+(W-(mx[0]-mn[0])*sc)/2; py=H-((sy-mn[1])*sc+(H-(mx[1]-mn[1])*sc)/2)
    img=np.ones((H,W,3)); zb=np.full((H,W),np.inf)
    nrm=np.cross(Vr[:,1]-Vr[:,0],Vr[:,2]-Vr[:,0]); nrm/=np.linalg.norm(nrm,axis=1)[:,None]+1e-12
    L=np.array([-0.4,-0.8,0.6]); L/=np.linalg.norm(L)
    shade=0.35+0.65*np.abs(nrm@L)
    for i in range(len(V)):
        x=px[i]; y=py[i]; z=dep[i]
        x0,x1=int(max(0,np.floor(x.min()))),int(min(W-1,np.ceil(x.max()))); y0,y1=int(max(0,np.floor(y.min()))),int(min(H-1,np.ceil(y.max())))
        if x1<x0 or y1<y0: continue
        X,Y=np.meshgrid(np.arange(x0,x1+1)+0.5,np.arange(y0,y1+1)+0.5)
        den=(y[1]-y[2])*(x[0]-x[2])+(x[2]-x[1])*(y[0]-y[2])
        if abs(den)<1e-9: continue
        w0=((y[1]-y[2])*(X-x[2])+(x[2]-x[1])*(Y-y[2]))/den; w1=((y[2]-y[0])*(X-x[2])+(x[0]-x[2])*(Y-y[2]))/den; w2=1-w0-w1
        ins=(w0>=-1e-3)&(w1>=-1e-3)&(w2>=-1e-3)
        Z=w0*z[0]+w1*z[1]+w2*z[2]
        sub=zb[y0:y1+1,x0:x1+1]; m=ins&(Z<sub)
        sub[m]=Z[m]; img[y0:y1+1,x0:x1+1][m]=np.clip(C[i]*shade[i],0,1)
    # crop
    nz=np.where(np.isfinite(zb)); ya,yb,xa,xb=nz[0].min()-30,nz[0].max()+30,nz[1].min()-30,nz[1].max()+30
    img=img[max(0,ya):yb,max(0,xa):xb]
    fig=plt.figure(figsize=(img.shape[1]/200,img.shape[0]/200+0.35),dpi=200)
    ax=fig.add_axes([0,0,1,img.shape[0]/(img.shape[0]+70)]); ax.imshow(img); ax.axis("off")
    fig.suptitle(title,fontsize=12,weight="bold",y=0.995)
    fig.savefig(O+name,dpi=200); plt.close(fig)
render(build(False),-28,22,name="rys_model3D.png",title="Model 3D tłumika – widok ogólny")
render(build(True),-28,22,name="rys_model3D_przekroj.png",title="Model 3D tłumika – widok z wycięciem ćwiartki")
