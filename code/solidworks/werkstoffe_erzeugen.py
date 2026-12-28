# -*- coding: utf-8 -*-
"""Erzeugt Werkstoff-Tabellen fuer Ansys aus WERKSTOFFE/MAT_TEILE (benz500k.py) und den Volumen der Teile (Lauf matinv)."""
import csv, os, sys
HIER = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HIER)
sys.path.insert(0, os.path.join(HIER, ".."))
import benz500k as b

_ansys = os.path.join(HIER, "..", "08_Fuer_Ansys", "Werkstoffe")
OUT = _ansys if os.path.isdir(os.path.join(HIER, "..", "08_Fuer_Ansys")) else os.path.join(HIER, "Werkstoffe")
os.makedirs(OUT, exist_ok=True)

# (Teil, Gruppe, Instanzen im Modell, Werkstoffschluessel, Volumen je Instanz in cm3, Zielmasse je Instanz in kg (Teil))
# Volumina: Lauf "matinv" (SolidWorks, 27.12.2026). Zielmassen: Schaetzung, Summe 2300 kg.
G = [
 ("Teil02_Rad",               "Rad (Reifen, Felge, Speichen)",   4, "stahl_blech",  51346.0, 30.0, "Rad komplett in einem Koerper"),
 ("Teil03_Fahrgestell",       "Fahrgestell (Rahmen, Achsen, Kardanwelle)", 1, "stahl_rahmen", 199616.0, 1130.0, "Zielmasse enthaelt nicht modellierte Teile (Federn, Getriebe, Tank, Kleinteile)"),
 ("Teil04_Motor",             "Motor M24",                       1, "grauguss",     295468.0, 450.0, ""),
 ("Teil05a_Karosserie",       "Karosserie",                      1, "stahl_blech", 3332231.0, 240.0, "massiver Hohlraum-Ersatzkoerper"),
 ("Teil05b_Kotfluegel",       "Trittbretter/Kotfluegel (2 Koerper)", 1, "stahl_blech", 1362038.0, 90.0, "2 x 681019 cm3"),
 ("Teil05c_Reserveraeder",    "Reserveraeder (2 Koerper)",       1, "stahl_blech",  170324.0, 70.0, "2 x 85162 cm3"),
 ("Teil05d_Scheibe_Tueren",   "Tueren (2 Koerper)",              1, "stahl_blech",   10952.0, 45.0, "2 x 5476 cm3; Zielmasse gilt fuer das ganze Teil"),
 ("Teil05d_Scheibe_Tueren",   "Spiegelarme + Scheibenrahmen",    1, "messing",        4202.0, 45.0, ""),
 ("Teil05d_Scheibe_Tueren",   "Zierleisten (2 Koerper)",         1, "messing",         520.0, 45.0, "2 x 260 cm3"),
 ("Teil06_Innenraum",         "Innenraum (Sitze, Armaturenbrett)", 1, "polster",    341164.0, 90.0, ""),
 ("Teil07a_Licht_Stossstangen","Lampenkappen (2 Koerper)",       1, "messing",       11438.0, 45.0, "2 x 5719 cm3; Zielmasse gilt fuer das ganze Teil"),
 ("Teil07a_Licht_Stossstangen","Stossstangen-Stege",             1, "stahl_blech",    9409.0, 45.0, "4963 + 4446 cm3"),
 ("Teil07b_Kuehlergrill",     "Kuehlergrill",                    1, "messing",       11082.0, 20.0, ""),
]

W = b.WERKSTOFFE
teile = {}
for t, g, n, wk, v, z, _ in G:
    teile.setdefault(t, {"z": z, "n": n, "rows": []})["rows"].append((g, wk, v))

def f(x, d=3):
    return ("%.*g" % (d, x)).replace(".", ",")

rows = []
summe = 0.0
for t, info in teile.items():
    m_real = sum(W[wk]["rho"] * v * 1e-6 for g, wk, v in info["rows"])      # kg je Instanz mit echter Dichte
    phi = info["z"] / m_real
    summe += info["z"] * info["n"]
    for (t2, g, n, wk, v, z, bem) in [r for r in G if r[0] == t]:
        w = W[wk]
        rho_eff = phi * w["rho"]
        E_eff = phi * w["E"]
        rows.append([t, g, n, w["name"].split(" (")[0], f(v, 6), f(w["rho"] * v * 1e-6, 4), f(z, 4), f(phi, 3),
                     f(w["rho"], 4), f(rho_eff, 4), f(rho_eff * 1e-12, 4), f(w["E"], 4), f(E_eff, 4), f(E_eff * 1e3, 4),
                     f(w["nu"], 3), f(w["rp"], 4), f(w["rm"], 4), bem])
hdr = ["Teil", "Koerpergruppe", "Anzahl im Modell", "Werkstoff (real)", "Volumen je Instanz [cm3]",
       "Masse mit realer Dichte je Instanz [kg]", "Zielmasse Teil je Instanz [kg, geschaetzt]", "Faktor phi (Ersatz/real)",
       "rho real [kg/m3]", "rho Ersatz [kg/m3]", "rho Ersatz [t/mm3]", "E real [GPa]", "E Ersatz [GPa]", "E Ersatz [MPa]",
       "Poissonzahl", "Streckgrenze real [MPa]", "Zugfestigkeit real [MPa]", "Bemerkung"]
with open(os.path.join(OUT, "Werkstoffe_Teile.csv"), "w", encoding="utf-8-sig", newline="") as fh:
    wr = csv.writer(fh, delimiter=";")
    wr.writerow(hdr)
    wr.writerows(rows)

hdr2 = ["Schluessel", "Werkstoff", "SolidWorks-Bibliothek", "rho [kg/m3]", "E [GPa]", "Poissonzahl", "Streckgrenze [MPa]", "Zugfestigkeit [MPa]",
        "Waermeleitfaehigkeit [W/mK]", "spez. Waermekapazitaet [J/kgK]", "Waermeausdehnung [1e-6/K]", "Beleg / Sicherheit"]
sw = {"stahl_blech": "Plain Carbon Steel", "stahl_rahmen": "Plain Carbon Steel", "grauguss": "Gray Cast Iron", "messing": "Brass", "polster": "keiner (nur Eigenschaften)"}
with open(os.path.join(OUT, "Werkstoffe_Bibliothek.csv"), "w", encoding="utf-8-sig", newline="") as fh:
    wr = csv.writer(fh, delimiter=";")
    wr.writerow(hdr2)
    for k, w in W.items():
        wr.writerow([k, w["name"], sw[k], f(w["rho"], 4), f(w["E"], 4), f(w["nu"], 3), f(w["rp"], 4), f(w["rm"], 4),
                     f(w["k"], 3), f(w["cp"], 4), f(w["alpha"], 3), w["beleg"]])
print("Summe Zielmassen:", summe, "kg;", len(rows), "Zeilen")
for r in rows:
    print(r[0], "|", r[1], "| phi", r[7], "| rho_eff", r[9], "| E_eff GPa", r[12])
