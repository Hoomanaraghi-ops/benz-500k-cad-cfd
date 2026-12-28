import numpy as np
d=np.load('vol_final.npz'); P=d['P']/1000.0; T=d['tet'].astype(np.int64)
a,b,c,e=(P[T[:,i]] for i in range(4)); v=np.einsum('ij,ij->i',np.cross(b-a,c-a),e-a)/6
assert (v>0).all()
nc=len(T)
F=np.concatenate([T[:,[0,1,2]],T[:,[0,3,1]],T[:,[0,2,3]],T[:,[1,3,2]]]); C=np.tile(np.arange(1,nc+1),4)
key=np.sort(F,1); o=np.lexsort(key.T[::-1]); key,F,C=key[o],F[o],C[o]
same=(key[1:]==key[:-1]).all(1); first=np.r_[same,False]; second=np.r_[False,same]
single=~(first|second)
interior=np.c_[F[first]+1,C[first],C[second]]
BF,BC,BK=F[single],C[single],key[single]
lut={tuple(k):i for i,k in enumerate(BK.tolist())}
names=[('inlet','velocity-inlet',0x0a),('outlet','pressure-outlet',5),('symmetry','symmetry',7),('ground','wall',3),('side','symmetry',7),('top','symmetry',7),('car','wall',3),('wheel_front','wall',3),('wheel_rear','wall',3)]
secs=[(3,'interior-fluid','interior',2,interior)]
used=0
for k,(n,t,code) in enumerate(names):
    idx=[lut[tuple(sorted(f))] for f in d['z_'+n].tolist()]; used+=len(idx)
    secs.append((4+k,n,t,code,np.c_[BF[idx]+1,BC[idx],np.zeros(len(idx),int)]))
assert used==len(BF)
nf=sum(len(s[4]) for s in secs)
with open('Benz500K_CFD_Netz.msh','w') as f:
    f.write('(0 "Benz 500K half model, units m")\n(2 3)\n(10 (0 1 %x 0 3))\n(12 (0 1 %x 0))\n(13 (0 1 %x 0))\n'%(len(P),nc,nf))
    f.write('(10 (1 1 %x 1 3)(\n'%len(P)); np.savetxt(f,P,fmt='%.9g'); f.write('))\n')
    f.write('(12 (2 1 %x 1 2))\n'%nc)
    s0=1
    for zid,n,t,code,A in secs:
        f.write('(13 (%x %x %x %x 3)(\n'%(zid,s0,s0+len(A)-1,code))
        f.write(''.join('%x %x %x %x %x\n'%tuple(r) for r in A.tolist())); f.write('))\n'); s0+=len(A)
    f.write('(45 (2 fluid fluid)())\n')
    for zid,n,t,code,A in secs: f.write('(45 (%d %s %s)())\n'%(zid,t,n))
# checks
area=lambda A: (0.5*np.linalg.norm(np.cross(P[A[:,1]-1]-P[A[:,0]-1],P[A[:,2]-1]-P[A[:,0]-1]),axis=1)).sum()
for zid,n,t,code,A in secs[1:]: print(zid,n,len(A),'area %.3f m2'%area(A))
# projected frontal area of half body
car=np.vstack([secs[i][4][:,:3] for i in range(7,10)])-1
from shapely.geometry import Polygon
from shapely.ops import unary_union
pol=[Polygon(P[t][:,[0,2]]) for t in car]
u=unary_union([p for p in pol if p.area>1e-9]); print('half frontal area m2',u.area,'cells',nc,'nodes',len(P))
