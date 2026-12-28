import numpy as np, gmsh, time
from shapely.geometry import Polygon
T=time.time()
d=np.load('car.npz'); V,F=d['V'],d['F']
X0,X1,Y0,Y1,Z0,Z1=0,6660,-28545,12735,0,6336
H0,GR,HMAX=35,0.16,900
def hf(p):
    lo=np.array([0,-2745,0.]); hi=np.array([951,2414,1568.])
    dist=np.linalg.norm(np.maximum(0,np.maximum(lo-p,p-hi)))
    h=min(HMAX,H0+GR*dist)
    if -8000<p[1]<-2700 and p[0]<1200 and p[2]<2000: h=min(h,110)
    return h
def loops(edges):
    adj={}
    for a,b in edges: adj.setdefault(a,[]).append(b); adj.setdefault(b,[]).append(a)
    bad=[k for k,v in adj.items() if len(v)!=2]
    assert not bad,('non-simple loop',len(bad))
    seen=set(); out=[]
    for s in adj:
        if s in seen: continue
        L=[s]; seen.add(s); prev=None; cur=s
        while True:
            n=adj[cur][0] if adj[cur][0]!=prev else adj[cur][1]
            if n==s: break
            L.append(n); seen.add(n); prev,cur=cur,n
        out.append(L)
    return out
gmsh.initialize(); gmsh.option.setNumber('General.Verbosity',2)
g=gmsh.model.geo
c={(i,j,k):g.addPoint([X0,X1][i],[Y0,Y1][j],[Z0,Z1][k]) for i in(0,1) for j in(0,1) for k in(0,1)}
lines={}
def ln(a,b):
    if (a,b) in lines: return lines[a,b]
    if (b,a) in lines: return -lines[b,a]
    lines[a,b]=g.addLine(c[a],c[b]); return lines[a,b]
def rect(q): return g.addCurveLoop([ln(q[i],q[(i+1)%4]) for i in range(4)])
quad={'symmetry':[(0,0,0),(0,1,0),(0,1,1),(0,0,1)],'side':[(1,0,0),(1,1,0),(1,1,1),(1,0,1)],
'inlet':[(0,1,0),(1,1,0),(1,1,1),(0,1,1)],'outlet':[(0,0,0),(1,0,0),(1,0,1),(0,0,1)],
'ground':[(0,0,0),(1,0,0),(1,1,0),(0,1,0)],'top':[(0,0,1),(1,0,1),(1,1,1),(0,1,1)]}
pts={}; fixed=[]
def pt(i):
    if i not in pts: pts[i]=g.addPoint(*V[i])
    return pts[i]
surf={}
for name,q in quad.items():
    outer=rect(q); holes=[]
    if name in('symmetry','ground'):
        ax=(1,2) if name=='symmetry' else (0,1)
        Ls=loops([tuple(e) for e in d['bx' if name=='symmetry' else 'bz']])
        P=[Polygon(V[L][:,ax]) for L in Ls]
        depth=[sum(P[j].contains(P[i].representative_point()) and P[j].area>P[i].area for j in range(len(P)) if j!=i) for i in range(len(P))]
        print(name,'loops',len(Ls),depth)
        cl=[]
        for L in Ls:
            seg=[g.addLine(pt(L[k]),pt(L[(k+1)%len(L)])) for k in range(len(L))]
            fixed+=seg; cl.append(g.addCurveLoop(seg,reorient=True))
        holes=[cl[i] for i in range(len(Ls)) if depth[i]==0]
        extra=[]
        for i in range(len(Ls)):
            if depth[i]%2==1:
                inner=[cl[j] for j in range(len(Ls)) if depth[j]==depth[i]+1 and P[i].contains(P[j].representative_point())]
                extra.append(g.addPlaneSurface([cl[i]]+inner))
    surf[name]=[g.addPlaneSurface([outer]+holes)]+(extra if holes else [])
g.synchronize()
for l in fixed: gmsh.model.mesh.setTransfiniteCurve(l,2)
gmsh.model.mesh.setSizeCallback(lambda dim,tag,x,y,z,lc: hf(np.array([x,y,z])))
for o in('MeshSizeExtendFromBoundary','MeshSizeFromPoints','MeshSizeFromCurvature'): gmsh.option.setNumber('Mesh.'+o,0)
gmsh.model.mesh.generate(2)
tags,co,_=gmsh.model.mesh.getNodes(); co=co.reshape(-1,3); idx={t:i for i,t in enumerate(tags)}
allV=[V]; zones={}
off=len(V); allV.append(co)
for name,ss in surf.items():
    tr=[]
    for s in ss:
        _,_,nn=gmsh.model.mesh.getElements(2,s)
        tr.append(np.array([idx[t] for t in nn[0]]).reshape(-1,3)+off)
    zones[name]=np.vstack(tr)
gmsh.finalize()
P=np.vstack(allV)
# wheels get their own zones
cen=V[F].mean(1); lab=np.full(len(F),'car',dtype=object)
for nm,y in(('wheel_front',1830),('wheel_rear',-1830)):
    w=(np.abs(cen[:,0]-771)<100)&(np.hypot(cen[:,1]-y,cen[:,2]-373)<392); lab[w]=nm
for nm in('car','wheel_front','wheel_rear'): zones[nm]=F[lab==nm]
key=np.round(P,3); uniq,inv=np.unique(key,axis=0,return_inverse=True); inv=inv.ravel()
for n in zones: zones[n]=inv[zones[n]]
used=np.unique(np.vstack(list(zones.values()))); rm=-np.ones(len(uniq),int); rm[used]=np.arange(len(used))
P=uniq[used]; zones={n:rm[t] for n,t in zones.items()}
allT=np.vstack(list(zones.values()))
E=np.sort(np.vstack([allT[:,[0,1]],allT[:,[1,2]],allT[:,[2,0]]]),1)
_,cnt=np.unique(E,axis=0,return_counts=True)
print('surface tris',len(allT),'edge use',np.bincount(cnt),{n:len(t) for n,t in zones.items()},time.time()-T)
import pickle; pickle.dump((P,zones),open('surf.pkl','wb'))
gmsh.initialize(); gmsh.option.setNumber('General.Verbosity',3)
gmsh.model.add('v'); sid=[]
gmsh.model.addDiscreteEntity(2,1)
gmsh.model.mesh.addNodes(2,1,np.arange(1,len(P)+1),P.ravel())
gmsh.model.mesh.addElementsByType(1,2,[],(allT+1).ravel())
loop=gmsh.model.geo.addSurfaceLoop([1]); gmsh.model.geo.addVolume([loop]); gmsh.model.geo.synchronize()
gmsh.model.mesh.setSizeCallback(lambda dim,tag,x,y,z,lc: hf(np.array([x,y,z])))
for o in('MeshSizeExtendFromBoundary','MeshSizeFromPoints','MeshSizeFromCurvature'): gmsh.option.setNumber('Mesh.'+o,0)
gmsh.option.setNumber('Mesh.Algorithm3D',1); gmsh.option.setNumber('Mesh.Optimize',1); gmsh.option.setNumber('Mesh.OptimizeNetgen',1)
gmsh.model.mesh.generate(3)
for _ in range(3):
    gmsh.model.mesh.optimize('',True)
gmsh.model.mesh.optimize('Netgen',True)
tags,co,_=gmsh.model.mesh.getNodes(); co=co.reshape(-1,3); o=np.argsort(tags); tags,co=tags[o],co[o]
lut=np.zeros(int(tags.max())+1,int); lut[tags]=np.arange(len(tags))
_,tn=gmsh.model.mesh.getElementsByType(4); tet=lut[tn].reshape(-1,4)
np.savez('vol.npz',P=co,tet=tet,**{'z_'+n:lut[t+1] for n,t in zones.items()})
print('nodes',len(co),'tets',len(tet),time.time()-T)
gmsh.finalize()
