import numpy as np
from itertools import combinations
exec(open('fix.py').read().split('rng=')[0])
zmap={}
for n,z in zones.items():
    for f in z: zmap[frozenset(f.tolist())]=n
alive=np.ones(len(T),bool); changed=True
def q1(k): return qual(np.array([[P[j] for j in T[k]]]))[0]
s=qual(np.array(P)[np.array(T)])
cnt=0
while changed:
    changed=False
    bedge={}
    for f in zmap:
        for e in combinations(f,2): bedge[frozenset(e)]=bedge.get(frozenset(e),0)+1
    for k in np.argsort(s):
        if s[k]>=0.08: break
        if not alive[k]: continue
        faces=[frozenset(c) for c in combinations(T[k],3)]
        on=[f for f in faces if f in zmap]; off=[f for f in faces if f not in zmap]
        if len(on)==2:
            new_edge=off[0]&off[1]
            if frozenset(new_edge) in bedge: continue
        elif len(on)!=3: continue
        name=zmap[on[0]]
        if name in('z_ground','z_symmetry') and any(zmap[f]!=name for f in on): pass
        for f in on: del zmap[f]
        for f in off: zmap[f]=name
        alive[k]=False; changed=True; cnt+=1
        for f in off:
            for e in combinations(f,2): bedge.setdefault(frozenset(e),2)
T2=np.array(T)[alive]; Pa=np.array(P)
used=np.unique(T2); rm=-np.ones(len(Pa),int); rm[used]=np.arange(len(used))
T2=rm[T2]; Pa=Pa[used]
z2={n:[] for n in zones}
for f,n in zmap.items(): z2[n].append(rm[list(f)])
z2={n:np.array(v) for n,v in z2.items()}
s=qual(Pa[T2])
# boundary consistency
from collections import Counter
fc=Counter(frozenset(c) for t in T2.tolist() for c in combinations(t,3))
bnd={f for f,c in fc.items() if c==1}; zf={frozenset(f.tolist()) for v in z2.values() for f in v}
allT=np.vstack(list(z2.values())); E=np.sort(np.vstack([allT[:,[0,1]],allT[:,[1,2]],allT[:,[2,0]]]),1)
print('peeled',cnt,'tets',len(T2),'nodes',len(Pa),'maxfaceuse',max(fc.values()),'bnd==zones',bnd==zf,'edgeuse',np.unique(np.unique(E,axis=0,return_counts=True)[1]))
print('neg',(s<=0).sum(),'skew max',1-s.min(),'>0.9',(s<.1).sum(),'>0.95',(s<.05).sum(),'>0.98',(s<.02).sum())
rest=np.where(s<.05)[0]
S=set(allT.ravel().tolist())
print('surf verts of remaining',np.bincount([sum(i in S for i in T2[t]) for t in rest],minlength=5))
print('faces on bnd',np.bincount([sum(frozenset(c) in zf for c in combinations(T2[t].tolist(),3)) for t in rest],minlength=4))
np.savez('vol_fixed.npz',P=Pa,tet=T2,**z2)
