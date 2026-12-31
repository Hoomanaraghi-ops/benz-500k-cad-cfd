# Mercedes-Benz 500 K Spezial Roadster (1936)
**From a 1:24 die-cast model to three engineering models** · Hooman Araghi

![Roadster render](images/render-car.jpg)

How much of a wire-spoke wheel belongs in a simulation? I kept the spokes in the SolidWorks assembly, prescribed wheel rotation in Fluent and treated the wheels as rigid bodies in Abaqus. Each model answers a different question.

| Question | Model | Result |
|---|---|---|
| Can I assemble the car from scripted components? | Python + SolidWorks | Full-scale assembly with a shared coordinate system |
| How much power goes into overcoming drag at 100 km/h? | Closed exterior hull + Fluent | Approximately **19 kW** for this geometry |
| How does the simplified structure deform on impact? | Shells + rigid bodies in Abaqus/Explicit | Qualitative deformation sequence over 100 ms |

## Building the assembly

![SolidWorks assembly](images/sw-assembly-iso.jpg)

I used the proportions of a die-cast car to build a full-scale concept in millimetres. A common layout positions the parts without assembly mates. The model measures **5,140 × 1,820 × 1,580 mm**, with a 3,660 mm wheelbase. The wheelbase exceeds that of the original vehicle. Most components are solid, so their geometry alone cannot establish realistic mass or sheet thickness.

| Ladder frame and axles | Supercharged straight-eight |
|---|---|
| ![Frame](images/sw-chassis.jpg) | ![Engine](images/sw-engine.jpg) |
| **Wire-spoke wheel** | **Radiator grille** |
| ![Wheel](images/sw-wheel.jpg) | ![Grille](images/sw-grille.jpg) |

[Interior](images/sw-interior.jpg) · Parts and assembly export to STEP and STL.

## Turning detailed CAD into a flow model

The detailed exterior was difficult to mesh directly. I created a separate closed hull, wrapped and voxelised it, then rebuilt the surface and generated a tetrahedral volume mesh. This smoothed small features and omitted the mirrors and steering wheel.

| Static pressure | Streamlines |
|---|---|
| ![Surface pressure](images/cfd-pressure-iso.png) | ![Flow around the body](images/cfd-streamlines-iso.png) |

[Side pressure view](images/cfd-pressure-side.png) · [Side streamlines](images/cfd-streamlines-side.png) · [Velocity field](images/cfd-velocity.png)

**Fluent setup** · Steady pressure-based solver, k–ω SST, 400 iterations. Half-domain symmetry, moving ground, wheels at 72.2 rad/s and a pressure outlet. The mesh contains 620,440 tetrahedra. Air density was 1.204 kg/m³ and dynamic viscosity was 1.825 × 10⁻⁵ Pa·s.

### Checking the reported loads

At 27.8 m/s, the dynamic pressure is 465.2 Pa. The reported peak static pressure of 466 Pa is consistent with the expected stagnation pressure rise if both use the same free-stream reference. This local check cannot establish drag accuracy.

| Full vehicle | Reported estimate | Recalculated from rounded coefficients |
|---|---:|---:|
| Drag, Cd ≈ 0.67 | ≈ 680 N | 685.8 N |
| Lift, Cl ≈ +0.37 | ≈ 380 N upward | 378.7 N upward |
| Aerodynamic power | ≈ 19 kW | 19.06 kW |

Run [the arithmetic check](code/check_aero.py) with Python 3.8+ and no external packages.

```bash
python code/check_aero.py
```

The script uses q = ρV²/2, D = qACd, L = qACl and P = DV. The full frontal area of 2.20 m² already accounts for both halves. The extra digits show the arithmetic precision only. The last solver iteration gives Cd = 0.669 and Cl = 0.375, which corresponds to 684 N drag and 383 N lift and agrees with the rounded estimates.

![Drag and lift coefficient over 400 iterations](images/cfd-force-history.png)

Over the last 100 iterations the peak-to-peak range (maximum minus minimum, relative to the mean) is 1.4 % for Cd and 7.7 % for Cl. These figures describe fluctuation between iterations, not the error of the simulation. The lift value is less settled than the drag value. Data: [force history](data/cfd-cdcl-history.out).

**What remains uncertain** · The mesh lacks prism layers, and near-wall resolution has not been demonstrated. A useful next test would compare drag and lift across three mesh sizes with controlled wall treatment and reported y⁺. No wind-tunnel comparison is available.

## Exploring frontal deformation

![Equivalent plastic strain during a simulated frontal impact](images/crash-front.gif)

At 50 km/h the simplified vehicle strikes a rigid wall. The animation shows equivalent plastic strain from 0 to 100 ms in slow motion. In this run the model stops after roughly 60 ms.

I represented the frame, body, fenders, running boards and bumper with shells. The engine and wheels are rigid. A nonlinear spring approximates tyre contact with the wall. The symmetric half-model uses about 900 nodes under the Learning Edition limit of 1,000.

The assumed full vehicle mass is 2,500 kg. Material properties and tyre stiffness are assumptions. The coarse mesh and lack of test data limit interpretation to qualitative behaviour. No conclusion about real vehicle safety follows from this run. 

### Energy balance

![Energy balance of the crash run](images/crash-energy.png)

Total energy drifts by 2.8 % over the run. At the end, artificial (hourglass-control) energy is 9.8 % of internal energy, clearly above the usual guideline of about 5 %. This confirms that the run is only qualitative. Further investigation should include mesh refinement and an assessment of element formulation and hourglass control; the node limit of the Learning Edition restricts refinement here. Data: [energy histories](data/crash-energies.csv).

## Visualising the design in Blender

| Day | Night |
|---|---|
| ![Daylight street scene](images/scene-day.jpg) | ![Night street scene](images/scene-night.jpg) |

[Evening lighting](images/scene-evening.jpg) · The same street scene shows how the body contours read under different lighting.

## Running the project scripts

- [CAD generator](code/solidworks/benz500k.py) requires Windows, SolidWorks 2026 Student and pywin32. Run individual stages with `python benz500k.py <mode>`. Examples include `layout`, `rad`, `fahrgestell`, `motor`, `karosserie` and `baugruppe`.
- [Material definitions](code/solidworks/werkstoffe_erzeugen.py) create the SolidWorks materials.
- [Meshing scripts](code/cfd-meshing/) use trimesh, PyMeshLab, manifold3d and Gmsh. Run in order in a shared working directory with the source geometry available. L1, L2 and SD are mesh sizing arguments.

```text
vox.py → mesh.py L1 L2 SD → vol.py → fix.py → peel.py → sm.py → write.py
```

[The plot script](code/plots/plot_results.py) redraws the force history and energy balance from the files in `data/` (needs matplotlib).

The input geometry is absent from this repository. Only the arithmetic check and the plot script are self-contained. Original code comments are in German. Solver versions were Ansys Fluent 2027 R1 Student and Abaqus/Explicit 2026 Learning Edition.

## Project scope

Independent, non-commercial study using student software licences. The geometry is based on a scale model, without factory drawings. Mercedes-Benz has no affiliation with this project and has not endorsed it.

Claude assisted with CAD scripting, scene creation and simulation workflows. ChatGPT assisted with this documentation and the aerodynamic arithmetic check.
