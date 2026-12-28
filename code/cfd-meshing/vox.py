import numpy as np, trimesh, glob
from scipy import ndimage
from skimage import measure
m=trimesh.load('car_wrap_20mm.stl'); m.merge_vertices()
h=12.0; lo=m.bounds[0]-5*h; hi=m.bounds[1]+5*h
n=np.ceil((hi-lo)/h).astype(int)
xs=lo[0]+h*np.arange(n[0])+0.0137; ys=lo[1]+h*np.arange(n[1])+0.0071; zs=lo[2]+h*np.arange(n[2])
cnt=np.zeros((n[0],n[1],n[2]+1),np.int32)
for t in m.triangles:
    a,b,c=t
    i0,i1=np.searchsorted(xs,[t[:,0].min(),t[:,0].max()]); j0,j1=np.searchsorted(ys,[t[:,1].min(),t[:,1].max()])
    if i0==i1 or j0==j1: continue
    X,Y=np.meshgrid(xs[i0:i1],ys[j0:j1],indexing='ij')
    d=(b[1]-c[1])*(a[0]-c[0])+(c[0]-b[0])*(a[1]-c[1])
    if abs(d)<1e-9: continue
    l1=((b[1]-c[1])*(X-c[0])+(c[0]-b[0])*(Y-c[1]))/d
    l2=((c[1]-a[1])*(X-c[0])+(a[0]-c[0])*(Y-c[1]))/d
    l3=1-l1-l2
    I,J=np.nonzero((l1>=0)&(l2>=0)&(l3>=0))
    if len(I)==0: continue
    z=l1[I,J]*a[2]+l2[I,J]*b[2]+l3[I,J]*c[2]
    np.add.at(cnt,(I+i0,J+j0,np.searchsorted(zs,z)),1)
par=np.cumsum(cnt[:,:,:n[2]],axis=2)
print('open columns',int((cnt.sum(2)%2).sum()))
occ=(par%2)==1
ball=ndimage.generate_binary_structure(3,1)
occ=ndimage.binary_closing(np.pad(occ,4),ball,iterations=2)
occ=ndimage.binary_fill_holes(occ)
lab,k=ndimage.label(occ); s=np.bincount(lab.ravel()); s[0]=0; occ=lab==s.argmax()
f=ndimage.gaussian_filter(occ.astype(np.float32),0.9)
V,F,_,_=measure.marching_cubes(f,0.5,spacing=(h,h,h))
V=V+np.array([xs[0],ys[0],zs[0]])-4*h
out=trimesh.Trimesh(V,F[:,::-1])
if out.volume<0: out.invert()
parts=out.split(only_watertight=False); out=max(parts,key=lambda p:abs(p.volume))
print(len(parts),out.is_watertight,out.volume/1e9,len(out.faces))
out.export('car_vox.stl')
