"""Recalculate full-car loads from rounded coefficients. No solver required."""
import argparse
import math


def loads(speed, rho, area, cd, cl):
    """Return dynamic pressure (Pa), drag (N), lift (N), drag power (kW)."""
    if not all(map(math.isfinite, (speed, rho, area, cd, cl))):
        raise ValueError("Inputs must be finite")
    if speed < 0 or rho <= 0 or area <= 0 or cd < 0:
        raise ValueError("Use positive density and area, nonnegative speed and drag coefficient")
    q = 0.5 * rho * speed**2
    drag = q * area * cd
    return q, drag, q * area * cl, drag * speed / 1000


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for name, default, label in [
        ("speed", 27.8, "free stream in m/s"),
        ("rho", 1.204, "air density in kg/m³"),
        ("area", 2.20, "full frontal area in m²"),
        ("cd", 0.67, "drag coefficient"),
        ("cl", 0.37, "lift coefficient, upward positive"),
    ]:
        parser.add_argument("--" + name, type=float, default=default, help=label)
    try:
        q, drag, lift, power = loads(**vars(parser.parse_args()))
    except ValueError as exc:
        parser.error(str(exc))
    print(f"q = {q:.1f} Pa | drag = {drag:.1f} N | lift = {lift:.1f} N | drag power = {power:.2f} kW")
