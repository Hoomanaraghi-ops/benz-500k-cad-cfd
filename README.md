# Mercedes-Benz 500 K Spezial Roadster (1936): CAD, Rendering and CFD

![Rendered model in a 1930s street scene](images/render-car.jpg)

A personal project that takes a 1:24 die-cast toy car through a full engineering chain: parametric CAD in **SolidWorks**, visualisation in **Blender** and an external aerodynamics study in **Ansys Fluent**.

| Stage | Tool | Output |
|---|---|---|
| CAD model | SolidWorks 2026 (Student), Python API | Part-by-part assembly, STEP and STL export |
| Visualisation | Blender | 1930s street scene with day and night lighting |
| Aerodynamics | Ansys Fluent 2027 R1 (Student) | Drag, lift, pressure and flow fields at 100 km/h |

## 1. CAD model

The car is modelled at full scale (1:1, mm) and built from Python scripts through the SolidWorks API (pywin32).

- Parts: layout skeleton, wire-spoke wheels, ladder frame and axles, straight-eight engine with supercharger, body, fenders and running boards, spare wheels, windscreen and doors, interior, lights and bumpers, radiator grille
- One shared coordinate system, so the assembly fits together without mates
- Separate closed outer hull for the flow simulation
- Materials assigned in SolidWorks and documented for later structural analysis

**Dimensions:** length 5140 mm, width 1820 mm, height 1580 mm, wheelbase 3660 mm.

The proportions follow the toy model, not factory drawings. It is a concept model, not a replica: the wheelbase, for example, is longer than on the original car, and most parts are solid bodies without real wall thickness.

### In SolidWorks

![Complete assembly in SolidWorks](images/sw-assembly-iso.jpg)

| Ladder frame and axles | Straight-eight engine |
|---|---|
| ![Chassis part](images/sw-chassis.jpg) | ![Engine part](images/sw-engine.jpg) |

| Wire-spoke wheel | Radiator grille |
|---|---|
| ![Wheel part](images/sw-wheel.jpg) | ![Radiator grille part](images/sw-grille.jpg) |

![Interior part with seats and steering wheel](images/sw-interior.jpg)

The feature tree on the left of each screenshot shows how the part is built up (feature names are in German).

## 2. Blender scene

| Day | Night |
|---|---|
| ![Crossroads by day](images/scene-day.jpg) | ![Crossroads by night](images/scene-night.jpg) |

![Street in the evening](images/scene-evening.jpg)

Cobbled street with shop fronts, trees, street lamps, signs and a traffic light.

## 3. Aerodynamics (CFD)

### Setup

| Item | Setting |
|---|---|
| Solver | Steady, pressure-based, k-ω SST, 400 iterations |
| Inflow | 27.8 m/s (100 km/h), air ρ = 1.204 kg/m³, μ = 1.825·10⁻⁵ Pa·s |
| Domain | Half model with symmetry plane |
| Boundaries | Moving ground, rotating wheels (72.2 rad/s), pressure outlet |
| Mesh | 620,440 tetrahedra |

The CAD hull was too detailed to mesh directly, so it was wrapped, voxelised, remeshed and volume-meshed with a Python workflow (trimesh, PyMeshLab, manifold3d, Gmsh) before it went into Fluent.

### Results (full car, frontal area 2.20 m²)

| Quantity | Value |
|---|---|
| Drag coefficient c_d | ≈ 0.67 |
| Lift coefficient c_l | ≈ 0.37 (upwards) |
| Drag force | ≈ 680 N |
| Lift force | ≈ 380 N |
| Power to overcome drag | ≈ 19 kW |

A high drag coefficient is expected for an open roadster of this era with free-standing fenders and an upright windscreen. As a plausibility check, the maximum static pressure (466 Pa) matches the dynamic pressure of the free stream (465 Pa).

| Surface pressure | Surface pressure, side |
|---|---|
| ![Pressure, isometric](images/cfd-pressure-iso.png) | ![Pressure, side](images/cfd-pressure-side.png) |

| Streamlines | Streamlines, side |
|---|---|
| ![Streamlines, isometric](images/cfd-streamlines-iso.png) | ![Streamlines, side](images/cfd-streamlines-side.png) |

![Velocity magnitude in the symmetry plane](images/cfd-velocity.png)

### Limitations

The values are estimates, not validated results:

- Simplified hull without mirrors and steering wheel, small details smoothed
- No prism layers, so the boundary layer is not resolved
- No mesh independence study
- No comparison with wind tunnel data

## Code

| File | Purpose |
|---|---|
| [`code/solidworks/benz500k.py`](code/solidworks/benz500k.py) | Builds the parts and the assembly through the SolidWorks API, and handles export and CFD/Ansys preparation |
| [`code/solidworks/werkstoffe_erzeugen.py`](code/solidworks/werkstoffe_erzeugen.py) | Creates the material definitions |
| [`code/cfd-meshing/`](code/cfd-meshing/) | Wraps, repairs and meshes the outer hull for Fluent |

**CAD scripts** need Windows, SolidWorks and `pywin32`. Each stage is run as `python benz500k.py <mode>`, for example `layout`, `rad`, `fahrgestell`, `motor`, `karosserie` or `baugruppe`.

**Meshing scripts** run in this order: `vox.py` → `mesh.py L1 L2 SD` (mesh sizing arguments) → `vol.py` → `fix.py` → `peel.py` → `sm.py` → `write.py`. They read and write intermediate files in the working directory and are kept as they were used in the project, not as a packaged tool. The input geometry is not part of this repository.

Code comments are in German.

## Next steps

- Mesh with prism layers and a mesh independence study
- Structural analysis in Ansys Mechanical: static load, modal analysis, frame torsion
- Missing details: radiator star, horns, side exhaust pipes, opening doors

## How it was built

I developed this project with the help of an AI assistant (Claude), which supported the CAD scripting, the scene and the simulation workflow.

---

*Private, non-commercial study project made with student software licences. Not affiliated with or endorsed by Mercedes-Benz.*
