"""Plot the CFD force-coefficient history and the crash energy balance from data/."""
import csv
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parents[2]
BLUE, ORANGE, AQUA, YELLOW = "#257de0", "#f47230", "#00b894", "#f2a600"


def style(ax):
    ax.grid(axis="y", color="#e6e6e6")
    ax.spines[["top", "right"]].set_visible(False)


def cfd():
    rows = [line.split() for line in open(ROOT / "data" / "cfd-cdcl-history.out") if line[:1].isdigit()]
    it = [int(r[0]) for r in rows]
    series = [("Cd (drag)", [float(r[1]) for r in rows], BLUE), ("Cl (lift)", [float(r[2]) for r in rows], ORANGE)]
    fig, axs = plt.subplots(1, 2, figsize=(10, 3.8), dpi=150)
    for name, y, color in series:
        axs[0].plot(it, y, color=color, lw=2, label=name)
        axs[0].annotate("%.3f" % y[-1], (it[-1], y[-1]), xytext=(6, 0), textcoords="offset points", va="center", fontsize=8)
    axs[0].set_title("All 400 iterations", fontsize=10)
    axs[0].legend(frameon=False, loc="center")
    for name, y, color in series:
        tail = y[-100:]
        mean = sum(tail) / len(tail)
        axs[1].plot(it[-100:], [100 * (v / mean - 1) for v in tail], color=color, lw=2, label=name)
        print(name, "last %.4f mean %.4f range %.2f %%" % (y[-1], mean, 100 * (max(tail) - min(tail)) / mean))
    axs[1].set_title("Last 100 iterations: deviation from their mean [%]", fontsize=10)
    for ax in axs:
        style(ax)
        ax.set_xlabel("Iteration")
    axs[0].set_ylabel("Coefficient")
    fig.tight_layout()
    fig.savefig(ROOT / "images" / "cfd-force-history.png")


def crash():
    rows = list(csv.DictReader(open(ROOT / "data" / "crash-energies.csv")))
    t = [1000 * float(r["time_s"]) for r in rows]
    fig, ax = plt.subplots(figsize=(8, 4.4), dpi=150)
    for key, name, color in (("ETOTAL_J", "Total (ETOTAL)", BLUE), ("ALLKE_J", "Kinetic (ALLKE)", ORANGE),
                             ("ALLIE_J", "Internal (ALLIE)", AQUA), ("ALLAE_J", "Artificial (ALLAE)", YELLOW)):
        y = [float(r[key]) / 1000 for r in rows]
        ax.plot(t, y, color=color, lw=2, label=name)
        ax.annotate("%.1f" % y[-1], (t[-1], y[-1]), xytext=(6, 0), textcoords="offset points", va="center", fontsize=8)
    end = rows[-1]
    print("ALLAE/ALLIE %.1f %%" % (100 * float(end["ALLAE_J"]) / float(end["ALLIE_J"])))
    print("ETOTAL drift %.2f %%" % (100 * (1 - float(end["ETOTAL_J"]) / float(rows[0]["ETOTAL_J"]))))
    style(ax)
    ax.set_xlim(0, 100)
    ax.set_ylim(bottom=0)
    ax.set_xlabel("Time [ms]")
    ax.set_ylabel("Energy, half model [kJ]")
    ax.legend(frameon=False, ncol=4, loc="lower center", bbox_to_anchor=(0.5, 1.0), fontsize=8.5)
    fig.tight_layout()
    fig.savefig(ROOT / "images" / "crash-energy.png")


cfd()
crash()
