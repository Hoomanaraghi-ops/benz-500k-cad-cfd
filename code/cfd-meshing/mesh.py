import numpy as np, trimesh, pymeshlab, manifold3d as mf, gmsh, sys, time
T=time.time()
m=trimesh.load('car_vox.stl')
m.merge_vertices()
print('in',len(m.faces),m.is_watertight,m.bounds.tolist())
def remesh(V,F,L,it=8):
    ms=pymeshlab.MeshSet(); ms.add_mesh(pymeshlab.Mesh(V,F))
    ms.meshing_isotropic_explicit_remeshing(targetlen=pymeshlab.PureValue(L),iterations=it,featuredeg=35,adaptive=False,maxsurfdist=pymeshlab.PureValue(SD))
    ms.meshing_remove_duplicate_vertices(); ms.meshing_remove_unreferenced_vertices()
    g=ms.current_mesh(); return g.vertex_matrix(),g.face_matrix()
import sys; L1,L2,SD=float(sys.argv[1]),float(sys.argv[2]),float(sys.argv[3])
V,F=remesh(m.vertices,m.faces,L1)
V=V.copy(); V[:,2]-=12
def man(V,F): return mf.Manifold(mf.Mesh(vert_properties=np.asarray(V,np.float32),tri_verts=np.asarray(F,np.uint32)))
car=man(V,F); print('manifold',car.status())
half=car ^ mf.Manifold.cube([3000,8000,4000]).translate([0,-4000,0])
half=max(half.decompose(),key=lambda p:p.volume())
g=half.to_mesh(); V=np.array(g.vert_properties)[:,:3].astype(float); F=np.array(g.tri_verts)
V,F=remesh(V,F,L2,10)
V[np.abs(V[:,0])<0.5,0]=0; V[np.abs(V[:,2])<0.5,2]=0
h=trimesh.Trimesh(V,F,process=True); V,F=np.array(h.vertices),np.array(h.faces)
print('half car watertight',h.is_watertight,len(F))
onx=np.all(V[F][:,:,0]==0,1); onz=np.all(V[F][:,:,2]==0,1)
F=F[~(onx|onz)]
E=np.sort(np.vstack([F[:,[0,1]],F[:,[1,2]],F[:,[2,0]]]),1)
u,c=np.unique(E,axis=0,return_counts=True); B=u[c==1]
assert (c<=2).all()
bx=[e for e in B if V[e[0],0]==0 and V[e[1],0]==0]
bz=[e for e in B if V[e[0],2]==0 and V[e[1],2]==0 and not (V[e[0],0]==0 and V[e[1],0]==0)]
print('boundary edges',len(B),len(bx),len(bz))
assert len(B)==len(bx)+len(bz)
np.savez('car.npz',V=V,F=F,bx=bx,bz=bz)
