import numpy as np
exec(open('fix.py').read().split('rng=')[0].replace("'vol.npz'","'vol_fixed.npz'"))
P=np.array(P); T=np.array(T); rng=np.random.default_rng(3)
P0=P.copy()
vz={}
for n,z in zones.items():
    for i in np.unique(z): vz.setdefault(int(i),set()).add(n)
def move_rule(i):
    z=vz.get(i)
    if z is None: return np.array([1,1,1.]),1e9
    mask=np.ones(3); limit=1e9
    for n in z:
        if n=='z_symmetry': mask[0]=0
        elif n=='z_ground': mask[2]=0
        elif n=='z_side': mask[0]=0
        elif n=='z_top': mask[2]=0
        elif n in('z_inlet','z_outlet'): mask[1]=0
        else: limit=4.0
    return mask,limit
v2t=[[] for _ in P]
for k,t in enumerate(T):
    for i in t: v2t[i].append(k)
for it in range(8):
    s=qual(P[T]); bad=np.where(s<0.12)[0]
    print(it,len(bad),(s<.05).sum(),1-s.min(),flush=True)
    for i in np.unique(T[bad]):
        tt=T[v2t[i]]; Q=P[tt].copy(); m=tt==i
        mask,limit=move_rule(int(i))
        def f(x): Q[m]=x; return qual(Q).min()
        x=P[i].copy(); best=f(x)
        if best>=0.15: continue
        h=0.3*np.median(np.linalg.norm(Q[:,1]-Q[:,0],axis=1))
        if limit<1e8: h=min(h,limit)
        for n in range(120):
            y=x+rng.normal(size=3)*h*mask
            if np.linalg.norm(y-P0[i])>limit: continue
            v=f(y)
            if v>best+1e-9: x,best=y,v
            elif n%12==11: h*=0.7
        P[i]=x
s=qual(P[T])
a,b,c,e=(P[T[:,i]] for i in range(4)); v=np.einsum('ij,ij->i',np.cross(b-a,c-a),e-a)/6
print('neg',(v<=0).sum(),'skew max',1-s.min(),'>0.9',(s<.1).sum(),'>0.95',(s<.05).sum(),'vol m3',v.sum()/1e9,'max move',np.linalg.norm(P-P0,axis=1).max())
np.savez('vol_final.npz',P=P,tet=T,**zones)
