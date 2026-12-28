import numpy as np
from itertools import combinations
d=np.load('vol.npz'); P=list(d['P']); T=d['tet'].tolist()
zones={k:d[k] for k in d.files if k.startswith('z_')}
surfT=np.vstack(list(zones.values()))
surfV=set(surfT.ravel().tolist())
surfE={frozenset(p) for t in surfT for p in combinations(t.tolist(),2)}
# orient positive
def vol(q): a,b,c,e=q; return np.dot(np.cross(b-a,c-a),e-a)/6
for t in T:
    if vol([P[i] for i in t])<0: t[0],t[1]=t[1],t[0]
def qual(Q):
    a,b,c,e=Q[:,0],Q[:,1],Q[:,2],Q[:,3]
    v=np.einsum('ij,ij->i',np.cross(b-a,c-a),e-a)/6
    A=np.stack([b-a,c-a,e-a],1); det=np.linalg.det(A); ok=np.abs(det)>1e-9
    R=np.full(len(Q),1e12)
    x=np.linalg.solve(A[ok],(0.5*(A[ok]**2).sum(2))[...,None])[...,0]; R[ok]=np.linalg.norm(x,axis=1)
    s=v/(8*np.sqrt(3)/27*R**3)
    return s      # 1-skew, negative if inverted
rng=np.random.default_rng(1)
for it in range(6):
    A=np.array(T); Pa=np.array(P); s=qual(Pa[A]); bad=np.where(s<0.08)[0]
    print('iter',it,'bad',len(bad),'min',s.min())
    if not len(bad): break
    v2t={}
    for k,t in enumerate(T):
        for i in t: v2t.setdefault(i,set()).add(k)
    def smooth(i):
        ids=list(v2t[i]); tt=np.array([T[k] for k in ids]); Q=np.array([[P[j] for j in t] for t in tt]); m=tt==i
        def f(x): Q[m]=x; return qual(Q).min()
        x=P[i].copy(); best=f(x); h=0.4*np.median(np.linalg.norm(Q[:,1]-Q[:,0],axis=1))
        for n in range(150):
            y=x+rng.normal(size=3)*h
            v=f(y)
            if v>best: x,best=y,v
            elif n%10==9: h*=0.75
        P[i]=x; return best
    for k in bad:
        t=T[k]
        if qual(np.array([[P[j] for j in t]]))[0]>=0.08: continue
        inner=[i for i in t if i not in surfV]
        for i in inner: smooth(i)
        if qual(np.array([[P[j] for j in T[k]]]))[0]>=0.08: continue
        E=[(a,b) for a,b in combinations(T[k],2) if frozenset((a,b)) not in surfE]
        E.sort(key=lambda e:-np.linalg.norm(P[e[0]]-P[e[1]]))
        for a,b in E[:3]:
            ring=list(v2t[a]&v2t[b]); old=[T[r][:] for r in ring]
            before=qual(np.array([[P[j] for j in t] for t in old])).min()
            m=len(P); P.append((P[a]+P[b])/2)
            new=[[m if j==a else j for j in t] for t in old]+[[m if j==b else j for j in t] for t in old]
            idx=ring+list(range(len(T),len(T)+len(ring)))
            bk={j:set(v2t[j]) for t in old for j in t}
            T.extend([None]*len(ring))
            for t,r in zip(old,ring):
                for j in t: v2t[j].discard(r)
            v2t[m]=set()
            for r,t in zip(idx,new):
                T[r]=t
                for j in t: v2t.setdefault(j,set()).add(r)
            after=smooth(m)
            if after>=max(0.06,1.5*before): break
            del T[len(T)-len(ring):]; 
            for r,t in zip(ring,old): T[r]=t
            for j,sv in bk.items(): v2t[j]=sv
            del v2t[m]; P.pop()
A=np.array(T); Pa=np.array(P); s=qual(Pa[A])
np.savez('vol_fixed.npz',P=Pa,tet=A,**zones)
print('tets',len(A),'nodes',len(Pa),'neg',(s<=0).sum(),'skew max',1-s.min(),'>0.9',(s<.1).sum(),'>0.95',(s<.05).sum())
