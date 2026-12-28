# -*- coding: utf-8 -*-
r"""Mercedes-Benz 500 K Spezial Roadster (1936) - SolidWorks-Projektskript (Hooman Araghi)

START (PowerShell):
    python "C:\Aus Hard\Work\Benz 500k\07_Skripte\benz500k.py" <modus>

  masse     druckt die Massetabelle (Wert, Qualitaet, Quelle); ohne SolidWorks
  vorschau  zeichnet das Layout als PNG (Layout_Vorschau.png); ohne SolidWorks
  layout    Teil 01: Layout-Skelett in SolidWorks (nur Skizzen, kein Volumenkoerper):
            Seitenansicht (Ebene vorne), Draufsicht (Ebene oben), Vorderansicht (Ebene rechts),
            Gleichungen (globale Variablen), Eigenschaften, Speichern in 01_SolidWorks\Teile\Teil01_Layout.SLDPRT
  radvorschau  zeichnet das Rad (Schnitt und Speichen) als PNG und rechnet die Soll-Volumen; ohne SolidWorks
  fgvorschau  zeichnet das Fahrgestell (Seitenansicht und Draufsicht) als PNG; ohne SolidWorks
  fahrgestell Teil 03: Rahmen, Vorderachse (Querlenker), Hinterachse mit Differential in Teile\Teil03_Fahrgestell.SLDPRT
  motorvorschau zeichnet Motor, Kompressor und Getriebe (drei Ansichten) und prueft den Zusammenhang; ohne SolidWorks
  motor     Teil 04: Reihen-Achtzylinder mit Kompressor, Getriebe in Teile\Teil04_Motor.SLDPRT
  step      STEP aller Teile und der Baugruppe nach 08_Fuer_Ansys (fuer Ansys)
  cfd       Teil 08: CFD-Huelle (ein Koerper, Raeder massiv) aus der neuesten Baugruppe, STEP nach 08_Fuer_Ansys\CFD
  ansys     step + cfd + README_Ansys.md in einem Lauf
  rad       Teil 02: Drahtspeichenrad mit Weisswandreifen (1 Koerper) in Teile\Teil02_Rad.SLDPRT
            (lokale Koordinaten: Radachse = Normale der Ebene rechts; wird spaeter 4x plus Ersatzrad in die Baugruppe gesetzt)

KOORDINATENSYSTEM (gilt fuer ALLE Teile des Projekts, damit die Baugruppe spaeter ohne Verknuepfung passt):
    Ursprung = Mitte zwischen Vorder- und Hinterachse, auf dem Boden (y = 0)
    +X = Fahrtrichtung (vorne), +Y = oben, Mittelebene des Autos = Ebene vorne (z = 0)
    Boden = Ebene oben. Die Seitenansicht (Ebene vorne) zeigt die rechte Fahrzeugseite, Front nach rechts.

REGELN
- Neue Dateien werden nie ueberschrieben (_2, _3, ...).
- SolidWorks darf keinen offenen Dialog haben (Lizenz, Willkommen); das Skript haengt sich an die laufende Instanz.
- Die Masse unten sind zum Teil geschaetzt (siehe Spalte Qualitaet) und werden spaeter mit Fotos/Blueprint kalibriert.
"""
import math
import os
import sys

try:
    import win32com.client
    import pythoncom
    from win32com.client import VARIANT
    SW_OK = True
except ImportError:                       # z. B. fuer Modus masse/vorschau auf einem Rechner ohne pywin32
    SW_OK = False

VERSION = "benz500k 1.20.7 (27.12.2026)"

# ===================== PARAMETER (mm) =====================
PROJEKT = r"C:\Aus Hard\Work\Benz 500k"
if not os.path.isdir(PROJEKT):
    _skript_ordner = os.path.dirname(os.path.abspath(__file__))
    PROJEKT = os.path.dirname(_skript_ordner) if os.path.basename(_skript_ordner) == "07_Skripte" else _skript_ordner
# Ordnerstruktur (seit 1.17.0): 01_SolidWorks\(Teile, Baugruppe), 02_STL_Export, 04_Bilder\Vorschau, 07_Skripte
SW_DIR = os.path.join(PROJEKT, "01_SolidWorks")
TEILE = os.path.join(SW_DIR, "Teile")
STL_DIR = os.path.join(PROJEKT, "02_STL_Export")
VORSCHAU_DIR = os.path.join(PROJEKT, "04_Bilder", "Vorschau")
if not os.path.isdir(SW_DIR) and os.path.isdir(os.path.join(PROJEKT, "Teile")):
    # alte, noch nicht aufgeraeumte Struktur weiter unterstuetzen
    SW_DIR = PROJEKT
    TEILE = os.path.join(PROJEKT, "Teile")
    STL_DIR = os.path.join(PROJEKT, "Export")
    VORSCHAU_DIR = PROJEKT

RADSTAND = 3660.0          # aus dem Seitenfoto: Radstand = 4,75 Reifendurchmesser; Modell-Gesamtlaenge ~ 21 cm (AR) -> 5140 mm; Modell-Radstand ~ 152 mm. (Archiv nennt 3290 bzw. 2980 fuer das echte Auto, das Modell ist gedrungener)
SPUR_VORNE = 1535.0        # teilweise belegt (Archiv nennt auch 1515)
SPUR_HINTEN = 1547.0       # teilweise belegt (Archiv nennt auch 1502)
LAENGE = 5140.0            # Modell ~ 21 cm (AR-Messung) mal 24; Seitenfoto ergibt 6,67 Reifendurchmesser = 5135 mm
BREITE = 1820.0            # belegt: Archiv 1820-1880
HOEHE = 1580.0             # belegt: Archiv 1580-1650 (Oberkante Windschutzscheibe, Verdeck offen)
UEBERHANG_VORNE = 585.0    # aus dem Seitenfoto: 0,76 Reifendurchmesser vor der Vorderachse (Spitze Stossstange); hinten ca. 895
RAD_AUSSEN_D = 770.0       # GESCHAETZT aus Reifen 7.00-17
FELGE_D = 432.0            # 17 Zoll
RAD_BREITE = 180.0         # GESCHAETZT (Reifenbreite)
MODELL_MASSSTAB = 24       # Modellauto laut Karton 1:24 (Radstand Modell = 124.2 mm)
# ==========================================================

MM = 0.001
NOTHING = VARIANT(pythoncom.VT_DISPATCH, None) if SW_OK else None


def masse_tabelle():
    """(Name, Wert, Einheit, Qualitaet, Quelle)"""
    heck = LAENGE - RADSTAND - UEBERHANG_VORNE
    return [
        ("Radstand", RADSTAND, "mm", "belegt/Foto", "Standardchassis 3290 (kurz: 2980); Unterbodenfoto spricht fuer 3290"),
        ("Spur vorne", SPUR_VORNE, "mm", "teilweise", "Archiv: 1515 oder 1535; Ultimatecarpage 1535"),
        ("Spur hinten", SPUR_HINTEN, "mm", "teilweise", "Archiv: 1502 oder 1547; Ultimatecarpage 1547"),
        ("Gesamtlaenge", LAENGE, "mm", "widerspruechlich", "Archiv 5150-5250; Ultimatecarpage 4880"),
        ("Gesamtbreite", BREITE, "mm", "belegt", "Archiv 1820-1880; supercars.net 1820"),
        ("Gesamthoehe", HOEHE, "mm", "belegt", "Archiv 1580-1650"),
        ("Ueberhang vorne", UEBERHANG_VORNE, "mm", "GESCHAETZT", "aus Unterbodenfoto; mit Blueprint kalibrieren"),
        ("Ueberhang hinten (berechnet)", heck, "mm", "GESCHAETZT", "Laenge - Radstand - Ueberhang vorne"),
        ("Reifen aussen Durchmesser", RAD_AUSSEN_D, "mm", "GESCHAETZT", "aus Reifen 7.00-17"),
        ("Felge Durchmesser", FELGE_D, "mm", "belegt", "17 Zoll"),
        ("Reifenbreite", RAD_BREITE, "mm", "GESCHAETZT", "typisch 7.00-17"),
        ("Modell Radstand (1:%d)" % MODELL_MASSSTAB, RADSTAND / MODELL_MASSSTAB, "mm",
         "berechnet", "zum Nachmessen mit dem Messschieber am Modellauto"),
        ("Modell Gesamtlaenge (1:%d)" % MODELL_MASSSTAB, LAENGE / MODELL_MASSSTAB, "mm",
         "berechnet", "zum Nachmessen mit dem Messschieber am Modellauto"),
    ]


def drucke_masse():
    print(VERSION)
    print("%-32s %9s  %-17s %s" % ("Groesse", "Wert", "Qualitaet", "Quelle"))
    for n, w, e, q, s in masse_tabelle():
        print("%-32s %9.1f  %-17s %s" % (n + " [" + e + "]", w, q, s))


# ============================================================================================
# Geometrie (rein mathematisch, ohne SolidWorks). Alle Werte in mm.
# Primitive: ("line", x1, y1, x2, y2) | ("center", ...) Konstruktionslinie | ("rect", x1, y1, x2, y2)
#            ("circle", x, y, r) | ("point", x, y)
# Skizzenkoordinaten: Ebene vorne (x = X, y = Y), Ebene oben (x = X, y = -Z), Ebene rechts (x = Z, y = Y)
# ============================================================================================
def layout_geometrie():
    wb = RADSTAND
    xv, xh = wb / 2.0, -wb / 2.0
    x_front = xv + UEBERHANG_VORNE
    x_heck = xh - (LAENGE - wb - UEBERHANG_VORNE)
    rr, rf = RAD_AUSSEN_D / 2.0, FELGE_D / 2.0
    yc = rr                                         # Reifen steht auf dem Boden
    B, H, bw = BREITE, HOEHE, RAD_BREITE
    ueber = 300.0                                   # Ueberstand der Hilfslinien

    seite = [("line", x_heck - ueber, 0, x_front + ueber, 0),                   # Bodenlinie
             ("line", x_heck, 0, x_heck, H),                                    # Huelle: Heck, oben, vorne
             ("line", x_heck, H, x_front, H),
             ("line", x_front, H, x_front, 0),
             ("center", 0, 0, 0, H + 150)]                                      # Mitte zwischen den Achsen
    for x in (xv, xh):
        seite += [("circle", x, yc, rr), ("circle", x, yc, rf), ("point", x, yc),
                  ("center", x, 0, x, H + 150)]

    oben = [("rect", x_heck, -B / 2, x_front, B / 2),                            # Huellrechteck
            ("center", x_heck - ueber, 0, x_front + ueber, 0)]                  # Laengsachse
    for x, spur in ((xv, SPUR_VORNE), (xh, SPUR_HINTEN)):
        oben.append(("center", x, -B / 2 - 150, x, B / 2 + 150))                # Achslinie
        for s in (1, -1):
            oben.append(("rect", x - rr, s * spur / 2 - bw / 2, x + rr, s * spur / 2 + bw / 2))

    vorne = [("line", -B / 2 - ueber, 0, B / 2 + ueber, 0),
             ("rect", -B / 2, 0, B / 2, H),
             ("center", 0, 0, 0, H + 150)]
    for s in (1, -1):
        vorne.append(("rect", s * SPUR_VORNE / 2 - bw / 2, 0, s * SPUR_VORNE / 2 + bw / 2, 2 * rr))
    return {"seite": seite, "oben": oben, "vorne": vorne,
            "x_front": x_front, "x_heck": x_heck, "xv": xv, "xh": xh}


def vorschau(pfad):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Circle, Rectangle
    g = layout_geometrie()
    fig, axs = plt.subplots(3, 1, figsize=(12, 13))
    plan = (("seite", "Seitenansicht (Ebene vorne): Front nach rechts", "X (mm)", "Y (mm)"),
            ("oben", "Draufsicht (Ebene oben)", "X (mm)", "-Z (mm)"),
            ("vorne", "Vorderansicht (Ebene rechts)", "Z (mm)", "Y (mm)"))
    for ax, (key, titel, xl, yl) in zip(axs, plan):
        for p in g[key]:
            if p[0] == "line":
                ax.plot([p[1], p[3]], [p[2], p[4]], color="#1b3a5c", lw=1.4)
            elif p[0] == "center":
                ax.plot([p[1], p[3]], [p[2], p[4]], color="#c0392b", lw=0.9, ls="-.")
            elif p[0] == "rect":
                x1, y1, x2, y2 = p[1:]
                ax.add_patch(Rectangle((min(x1, x2), min(y1, y2)), abs(x2 - x1), abs(y2 - y1),
                                       fill=False, ec="#1b3a5c", lw=1.4))
            elif p[0] == "circle":
                ax.add_patch(Circle((p[1], p[2]), p[3], fill=False, ec="#1b3a5c", lw=1.4))
            elif p[0] == "point":
                ax.plot([p[1]], [p[2]], "o", color="#c0392b", ms=4)
        ax.set_aspect("equal")
        ax.autoscale_view()
        ax.set_title(titel)
        ax.set_xlabel(xl)
        ax.set_ylabel(yl)
        ax.grid(True, alpha=0.25)
    axs[0].set_ylim(-600, 1800)
    axs[0].annotate("", xy=(g["xv"], -120), xytext=(g["xh"], -120), arrowprops=dict(arrowstyle="<->", color="#27ae60"))
    axs[0].text(0, -230, "Radstand %.0f" % RADSTAND, ha="center", color="#27ae60")
    axs[0].annotate("", xy=(g["x_front"], -330), xytext=(g["x_heck"], -330), arrowprops=dict(arrowstyle="<->", color="#8e44ad"))
    axs[0].text(0, -440, "Laenge %.0f" % LAENGE, ha="center", color="#8e44ad")
    fig.suptitle("Mercedes-Benz 500 K Spezial Roadster - Layout (Teil 01)", fontsize=14)
    fig.tight_layout()
    os.makedirs(os.path.dirname(pfad) or ".", exist_ok=True)
    fig.savefig(pfad, dpi=110)
    print("Vorschau gespeichert:", pfad)


# ============================================================================================
# COM-Grundlagen (aus sw_haupt.py uebernommen, dort auf dem Rechner bestaetigt)
# ============================================================================================
def val(x):
    return x() if callable(x) else x


def dsp(x):
    if x is None or hasattr(x, "_oleobj_"):
        return x
    try:
        return win32com.client.Dispatch(x)
    except Exception:
        return x


def koerper_faerben(kb, farbe):
    """Faerbt einen Koerper und zusaetzlich alle seine Flaechen (Koerperfarbe allein war in der Baugruppe nicht sichtbar)."""
    dk = dsp(kb)
    dk.MaterialPropertyValues = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, farbe)
    n = 0
    try:
        for fc in (dk.GetFaces() or []):
            dsp(fc).MaterialPropertyValues = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, farbe)
            n += 1
    except Exception as e:
        print("       (Flaechenfarben: %s)" % e)
    print("       %d Flaechen gefaerbt" % n)


def com_call(obj, name, *args):
    obj = dsp(obj)
    dispid = obj._oleobj_.GetIDsOfNames(name)
    if isinstance(dispid, (tuple, list)):
        dispid = dispid[0]
    res = obj._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_METHOD, True, *args)
    if isinstance(res, (tuple, list)) or res is None:
        return res
    try:
        return win32com.client.Dispatch(res)
    except Exception:
        return res


def rufe(obj, name, *args):
    obj = dsp(obj)
    if not args:
        try:
            return com_call(obj, name)
        except Exception:
            return val(getattr(obj, name))
    try:
        return getattr(obj, name)(*args)
    except Exception:
        return com_call(obj, name, *args)


def schritt(name, fn):
    try:
        r = fn()
        print("OK     ", name)
        return r
    except Exception as e:
        print("UEBERSPRUNGEN", name, "->", e)
        return None


def waehle_ebene(model, namen):
    for n in namen:
        if model.Extension.SelectByID2(n, "PLANE", 0, 0, 0, False, 0, NOTHING, 0):
            return True
    return False


def letzte_skizze_waehlen(model):
    f = model.FeatureByPositionReverse(0)
    model.ClearSelection2(True)
    f.Select2(False, 0)
    return f


def verbinde():
    """Verbindet mit einem laufenden SolidWorks. Laeuft keines, wird es gestartet und gewartet, bis es antwortet
    (bis ca. 3 Minuten); 'Visible' wird nur versucht und darf scheitern (bei gerade startendem SolidWorks ist es noch nicht setzbar)."""
    import time
    sw = None
    try:
        sw = win32com.client.GetActiveObject("SldWorks.Application")
    except Exception:
        sw = None
    if sw is None:
        print("       SolidWorks laeuft nicht oder antwortet nicht - Start/Verbindung wird versucht (bis zu 3 Minuten) ...")
    t0 = time.time()
    letzter = None
    while True:
        try:
            if sw is None:
                sw = win32com.client.Dispatch("SldWorks.Application")
            rev = val(sw.RevisionNumber)
            if rev:
                break
        except Exception as e:
            letzter = e
            sw = None
        if time.time() - t0 > 180:
            sys.exit("Keine Verbindung zu SolidWorks (%s). Bitte SolidWorks von Hand starten, warten bis es ganz geladen ist "
                     "(Startbildschirm weg) und dasselbe Fenster/Adminrechte wie PowerShell verwenden (beide normal oder beide als Administrator)." % letzter)
        time.sleep(3)
    try:
        sw.Visible = True
    except Exception as e:
        print("       (Visible konnte nicht gesetzt werden: %s - unkritisch, wenn SolidWorks schon sichtbar ist)" % e)
    print("       SolidWorks Revision: %s" % rev)
    return sw


def teilevorlage(sw):
    import glob
    t = val(sw.GetUserPreferenceStringValue(8))             # 8 = Teil
    if t and os.path.isfile(t) and t.lower().endswith(".prtdot"):
        return t
    kand = []
    for pat in (r"C:\ProgramData\SolidWorks\SOLIDWORKS *\templates\*.prtdot",
                r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS *\templates\*.prtdot"):
        kand += glob.glob(pat)
    bev = [k for k in kand if os.path.basename(k).lower() in ("teil.prtdot", "part.prtdot")]
    erg = sorted(bev or kand, reverse=True)
    if not erg:
        sys.exit("Keine Teilevorlage gefunden. Bitte in SolidWorks unter Optionen > Standardvorlagen setzen.")
    return erg[0]


def neues_teil(sw):
    template = teilevorlage(sw)
    print("       Vorlage: %s" % template)
    model = sw.NewDocument(template, 0, 0, 0)
    if model is None:
        sys.exit("NewDocument fehlgeschlagen. Ist SolidWorks vollstaendig gestartet und ohne offenen Dialog?")
    return model


def speichern_unter(model, vorgabe, stl=True):
    """Speichert nie ueber eine vorhandene Datei, sondern haengt _2, _3, ... an."""
    os.makedirs(os.path.dirname(vorgabe), exist_ok=True)
    basis, ext_ = os.path.splitext(vorgabe)
    # hoechste vorhandene Nummer + 1, damit nach dem Aufraeumen keine Luecken neu belegt werden
    import re
    muster = re.compile(re.escape(os.path.basename(basis)) + r"(?:_(\d+))?" + re.escape(ext_), re.I)
    treffer = [muster.fullmatch(n) for n in os.listdir(os.path.dirname(vorgabe))]
    nr = max([int(m.group(1) or 1) for m in treffer if m], default=0) + 1
    pfad = vorgabe if nr == 1 else "%s_%d%s" % (basis, nr, ext_)
    err = model.SaveAs3(pfad, 0, 1)
    if err:
        raise RuntimeError("SaveAs3 Fehlercode %s (Datei evtl. noch in SolidWorks offen)" % err)
    print("       Gespeichert:", pfad)
    if stl:
        stl_export(model, pfad)
        # Teil nach dem Speichern schliessen (spart Arbeitsspeicher; Baugruppen bleiben offen)
        try:
            titel = val(model.GetTitle)
            sw_app = win32com.client.Dispatch("SldWorks.Application")
            sw_app.CloseDoc(titel)
            print("       Dokument '%s' geschlossen (Datei liegt auf der Platte)." % titel)
        except Exception as e:
            print("       (Dokument nicht geschlossen: %s)" % e)
    return pfad


def stl_export(model, sldprt_pfad):
    """Exportiert zusaetzlich eine STL-Datei nach ..\\Export\\ (fuer Blender, Einheiten: mm, Auto-Koordinaten)."""
    try:
        ordner = STL_DIR
        os.makedirs(ordner, exist_ok=True)
        ziel = os.path.join(ordner, os.path.splitext(os.path.basename(sldprt_pfad))[0] + ".stl")
        err = model.SaveAs3(ziel, 0, 1)
        if err or not os.path.exists(ziel):
            print("       STL-Export: nicht moeglich (Code %s), nicht schlimm, SLDPRT ist gespeichert." % err)
        else:
            print("       STL fuer Blender: %s (%.0f KB)" % (ziel, os.path.getsize(ziel) / 1e3))
    except Exception as e:
        print("       STL-Export uebersprungen: %s" % e)


# ============================================================================================
# Teil 01: Layout-Skelett
# ============================================================================================
def skizze_zeichnen(model, name, ebene, prims):
    """Eine Skizze auf der Ebene mit allen Primitiven; Rueckgabe: Anzahl gezeichneter Elemente."""
    sm = model.SketchManager
    model.ClearSelection2(True)
    if not waehle_ebene(model, ebene):
        raise RuntimeError("Ebene nicht gefunden: %s" % (ebene,))
    sm.InsertSketch(True)
    schritt("Skizze beschleunigen", lambda: (setattr(sm, "AddToDB", True), setattr(sm, "DisplayWhenAdded", False)))
    n = 0
    try:
        for p in prims:
            k = p[0]
            if k == "line":
                sm.CreateLine(p[1] * MM, p[2] * MM, 0, p[3] * MM, p[4] * MM, 0)
            elif k == "center":
                sm.CreateCenterLine(p[1] * MM, p[2] * MM, 0, p[3] * MM, p[4] * MM, 0)
            elif k == "rect":
                sm.CreateCornerRectangle(p[1] * MM, p[2] * MM, 0, p[3] * MM, p[4] * MM, 0)
            elif k == "circle":
                sm.CreateCircleByRadius(p[1] * MM, p[2] * MM, 0, p[3] * MM)
            elif k == "point":
                sm.CreatePoint(p[1] * MM, p[2] * MM, 0)
            else:
                raise RuntimeError("Unbekanntes Primitiv: %s" % k)
            n += 1
    finally:
        schritt("Skizze Normalmodus", lambda: (setattr(sm, "AddToDB", False), setattr(sm, "DisplayWhenAdded", True)))
        sm.InsertSketch(True)
    f = letzte_skizze_waehlen(model)
    schritt("Skizze '%s' benennen" % name, lambda: setattr(f, "Name", name))
    model.ClearSelection2(True)
    print("       %s: %d Elemente" % (name, n))
    return n


def bau_layout():
    g = layout_geometrie()
    print("Teil 01 Layout: Radstand %.0f, Laenge %.0f, Breite %.0f, Hoehe %.0f mm" %
          (RADSTAND, LAENGE, BREITE, HOEHE))
    print("       Vorderachse x = %+.0f, Hinterachse x = %+.0f, Front x = %+.0f, Heck x = %+.0f mm" %
          (g["xv"], g["xh"], g["x_front"], g["x_heck"]))
    sw = verbinde()
    model = neues_teil(sw)

    schritt("Skizze_Seite (Ebene vorne)", lambda: skizze_zeichnen(
        model, "Skizze_Seite", ("Ebene vorne", "Front Plane"), g["seite"]))
    schritt("Skizze_Draufsicht (Ebene oben)", lambda: skizze_zeichnen(
        model, "Skizze_Draufsicht", ("Ebene oben", "Top Plane"), g["oben"]))
    schritt("Skizze_Vorderansicht (Ebene rechts)", lambda: skizze_zeichnen(
        model, "Skizze_Vorderansicht", ("Ebene rechts", "Right Plane"), g["vorne"]))

    def gleichungen():
        eq = rufe(model, "GetEquationMgr")
        eintraege = [("Radstand", RADSTAND), ("Spur_vorne", SPUR_VORNE), ("Spur_hinten", SPUR_HINTEN),
                     ("Laenge", LAENGE), ("Breite", BREITE), ("Hoehe", HOEHE),
                     ("Ueberhang_vorne", UEBERHANG_VORNE), ("Reifen_D", RAD_AUSSEN_D), ("Felge_D", FELGE_D)]
        for k, v in eintraege:
            eq.Add2(-1, '"%s"= %.1fmm' % (k, v), True)
    schritt("Gleichungen (globale Variablen)", gleichungen)

    def eigenschaften():
        cpm = model.Extension.CustomPropertyManager("")
        for n, w, e, q, s in masse_tabelle():
            cpm.Add3(n.replace(" ", "_"), 30, "%.1f %s (%s)" % (w, e, q), 0)
        cpm.Add3("Bezeichnung", 30, "Mercedes-Benz 500 K Spezial Roadster 1936 - Layout-Skelett", 0)
        cpm.Add3("Koordinatensystem", 30, "Ursprung Mitte Radstand auf Boden, +X vorne, +Y oben, Mittelebene = Ebene vorne", 0)
    schritt("Benutzerdefinierte Eigenschaften", eigenschaften)

    schritt("Isometrische Ansicht", lambda: model.ShowNamedView2("*Isometrisch", 7))
    schritt("Zoom", lambda: model.ViewZoomtofit2())
    schritt("Speichern", lambda: speichern_unter(model, os.path.join(TEILE, "Teil01_Layout.SLDPRT")))
    print("Fertig.")


# ============================================================================================
# Teil 02: Rad (Drahtspeichenrad mit Weisswandreifen). Ein Rad, lokale Koordinaten:
#   Radachse = x-Achse der Skizzen auf Ebene vorne (= Normale der Ebene rechts), Radmitte im Ursprung.
#   Hinweis: in Hoomans Vorlage zeigt die Hochachse nach Z, Radachse ist dort die Welt-Y-Achse.
#   Koerper: Reifen (schwarz), 2 Weisswandringe, Felge mit Nabe und 72 Speichen (verchromt).
# ============================================================================================
RAD_NOTCH = 2.0                 # Tiefe der Weisswand im Reifen (mm)
RAD_WW_VON, RAD_WW_BIS = 0.14, 0.60     # Weisswand von ... bis ... der Seitenwandhoehe (Hooman bevorzugt diese schmalere Variante; Foto-Variante waere 0.0 / 0.84)
RAD_SPALT = 0.1                 # Luft zwischen Koerpern, die sich sonst beruehren wuerden (mm)
RAD_NABE_R = 80.0               # Radius der Nabenflansche
RAD_SPEICHEN_N = 36             # Speichen je Lage (2 Lagen = 72)
RAD_SPEICHEN_B = 3.0            # Speichenbreite = Dicke der Lage (mm)
RAD_SPEICHEN_X = 35.0           # Lage der Speichenebenen (+-X)
RAD_SPEICHEN_R_INNEN = 72.0     # Speichenanfang (im Nabenflansch)
RAD_SPEICHEN_SCHRAEG = 38.0     # Winkelversatz zwischen Innen- und Aussenpunkt (Grad)


mm = MM
LAGEN_X = {}


def ebene_x_mm(feature):
    """x-Lage einer Referenzebene (mm) aus ihrer Transformation; None, wenn nicht lesbar."""
    try:
        rp = feature.GetSpecificFeature2
        rp = rp() if callable(rp) else rp
        t = rp.Transform
        t = t() if callable(t) else t
        return float(t.ArrayData[9]) / mm
    except Exception as e:
        print("       (Lage der Ebene nicht lesbar:", e, ")")
        return None


def _hw_aussen(r, rim_r, r_aussen, hw_wulst, hw_max, hw_krone):
    """Halbe Reifenbreite an der Seitenwand bei Radius r (glatte Kontur Wulst -> Breitenmaximum -> Schulter)."""
    r_mid = rim_r + 0.5 * (r_aussen - rim_r)
    if r <= r_mid:
        t = (r - rim_r) / (r_mid - rim_r)
        return hw_wulst + (hw_max - hw_wulst) * math.sin(t * math.pi / 2)
    t = (r - r_mid) / (r_aussen - r_mid)
    return hw_krone + (hw_max - hw_krone) * math.cos(t * math.pi / 2)


def _poly_pappus(poly):
    """Volumen (mm3) des Rotationskoerpers um die x-Achse fuer ein geschlossenes Profil (x, r)."""
    a, s = 0.0, 0.0
    n = len(poly)
    for i in range(n):
        x1, r1 = poly[i]
        x2, r2 = poly[(i + 1) % n]
        cr = x1 * r2 - x2 * r1
        a += cr
        s += (r1 + r2) * cr
    a *= 0.5
    if abs(a) < 1e-9:
        return 0.0
    rbar = s / (6.0 * a)
    return 2 * math.pi * abs(a) * abs(rbar)


def _quads_schneiden(p, q):
    """Trennachsentest fuer zwei konvexe Vierecke: True, wenn sie sich ueberlappen."""
    for poly in (p, q):
        for i in range(len(poly)):
            x1, y1 = poly[i]
            x2, y2 = poly[(i + 1) % len(poly)]
            nx, ny = -(y2 - y1), (x2 - x1)
            pa = [nx * x + ny * y for x, y in p]
            pb = [nx * x + ny * y for x, y in q]
            if max(pa) < min(pb) - 1e-9 or max(pb) < min(pa) - 1e-9:
                return False
    return True


def speichen_quads(vorzeichen):
    """Speichen einer Lage als Rechtecke (Ecken in der Ebene der Lage). vorzeichen = +1 / -1 (Neigungsrichtung)."""
    r_in = RAD_SPEICHEN_R_INNEN
    r_out = FELGE_D / 2.0 - 1.5                     # endet in der 3 mm dicken Felgenwand (r 213 ... 216), nicht im Reifen
    delta = math.radians(RAD_SPEICHEN_SCHRAEG) * vorzeichen
    quads = []
    for i in range(RAD_SPEICHEN_N):
        a0 = 2 * math.pi * i / RAD_SPEICHEN_N
        p = (r_in * math.cos(a0), r_in * math.sin(a0))
        q = (r_out * math.cos(a0 + delta), r_out * math.sin(a0 + delta))
        dx, dy = q[0] - p[0], q[1] - p[1]
        ln = math.hypot(dx, dy)
        nx, ny = -dy / ln * RAD_SPEICHEN_B / 2, dx / ln * RAD_SPEICHEN_B / 2
        quads.append([(p[0] + nx, p[1] + ny), (q[0] + nx, q[1] + ny), (q[0] - nx, q[1] - ny), (p[0] - nx, p[1] - ny)])
    return quads


def rad_geometrie():
    """Profile (x, r) in mm. 'aussen' = Reifen und Felge als EIN Profil (erste Rotation), 'nabe' separat.
    Die Weisswand ist keine eigene Geometrie, sondern ein Farbband auf den Seitenflaechen (r_w)."""
    rim_r = FELGE_D / 2.0
    r_aus = RAD_AUSSEN_D / 2.0
    hw_max = RAD_BREITE / 2.0
    hw_wulst, hw_krone = 0.69 * hw_max, 0.58 * hw_max
    h = r_aus - rim_r
    r_w0, r_w1 = rim_r + RAD_WW_VON * h, rim_r + RAD_WW_BIS * h

    def hw(r):
        return _hw_aussen(r, rim_r, r_aus, hw_wulst, hw_max, hw_krone)

    n = 36
    rs = sorted(set([rim_r + (r_aus - rim_r) * i / n for i in range(n + 1)] + [r_w0, r_w1]))
    kr = rim_r + 13.0                       # Oberkante des Felgenhorns
    fa = hw(kr) + 2.0                       # Horn steht 2 mm seitlich ueber dem Reifen
    # Reifen und Felge als ein Profil: unten Felgenbett (r - 3), seitlich das Horn, darueber die Reifenflanke
    oben = [(hw(r), r) for r in rs if r > kr + 1e-9]
    aussen = ([(-fa, rim_r - 3.0), (fa, rim_r - 3.0), (fa, kr), (hw(kr), kr)] + oben +
              [(-x, r) for (x, r) in reversed(oben)] + [(-hw(kr), kr), (-fa, kr)])
    # Rueckfall, falls die Gesamtrotation nicht klappt: Reifen und Felge einzeln
    voll = [(hw(r), r) for r in rs]
    reifen = [(-hw_wulst, rim_r)] + voll + [(-x, r) for (x, r) in reversed(voll)][:-1]
    felge = [(-fa, rim_r - 3.0), (fa, rim_r - 3.0), (fa, kr), (-fa, kr)]
    nabe = [(-52, 15), (-52, 46), (-38, 46), (-38, RAD_NABE_R), (-32, RAD_NABE_R), (-32, 46), (32, 46),
            (32, RAD_NABE_R), (38, RAD_NABE_R), (38, 46), (52, 46), (60, 40), (70, 26), (70, 15)]
    lagen = [(+RAD_SPEICHEN_X, speichen_quads(+1)), (-RAD_SPEICHEN_X, speichen_quads(-1))]
    return {"aussen": aussen, "reifen": reifen, "felge": felge, "nabe": nabe, "lagen": lagen,
            "r_w": (r_w0, r_w1), "r_horn": kr}


def rad_pruefen():
    """Rechnet Volumen (Pappus) und prueft, dass sich Speichen einer Lage nicht schneiden."""
    g = rad_geometrie()
    v = {k: _poly_pappus(g[k]) for k in ("aussen", "reifen", "felge", "nabe")}
    for nr, (x, quads) in enumerate(g["lagen"], 1):
        for i in range(len(quads)):
            for j in range(i + 1, len(quads)):
                if _quads_schneiden(quads[i], quads[j]):
                    raise RuntimeError("Speichen %d und %d in Lage %d schneiden sich" % (i, j, nr))
    return v


def rad_vorschau(pfad):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    g = rad_geometrie()
    fig, axs = plt.subplots(1, 2, figsize=(14, 7))
    ax = axs[0]
    for key, farbe in (("aussen", "#222222"), ("nabe", "#2980b9")):
        pts = g[key] + [g[key][0]]
        ax.plot([p[0] for p in pts], [p[1] for p in pts], color=farbe, lw=1.4)
        ax.plot([p[0] for p in pts], [-p[1] for p in pts], color=farbe, lw=0.7, alpha=0.5)
    pts = g["aussen"] + [g["aussen"][0]]
    for (xa, ra), (xb, rb) in zip(pts, pts[1:]):
        if g["r_w"][0] - 1e-6 <= ra <= g["r_w"][1] + 1e-6 and g["r_w"][0] - 1e-6 <= rb <= g["r_w"][1] + 1e-6 and ra != rb:
            ax.plot([xa, xb], [ra, rb], color="#e5c07b", lw=4.0, solid_capstyle="round")
    ax.axhline(0, color="#c0392b", ls="-.", lw=0.8)
    ax.set_aspect("equal")
    ax.set_title("Schnitt: x = Radachse, y = Radius (mm)")
    ax.grid(True, alpha=0.25)
    ax = axs[1]
    t = [i * 2 * math.pi / 200 for i in range(201)]
    for rad_, farbe in (((RAD_AUSSEN_D / 2.0), "#222222"), ((FELGE_D / 2.0), "#2980b9"), (RAD_NABE_R, "#2980b9"),
                        (g["r_w"][0], "#e5c07b"), (g["r_w"][1], "#e5c07b")):
        ax.plot([rad_ * math.cos(a) for a in t], [rad_ * math.sin(a) for a in t], color=farbe, lw=1.0)
    for (x, quads), farbe in zip(g["lagen"], ("#c0392b", "#27ae60")):
        for q in quads:
            xs = [p[0] for p in q] + [q[0][0]]
            ys = [p[1] for p in q] + [q[0][1]]
            ax.plot(xs, ys, color=farbe, lw=0.6)
    ax.set_aspect("equal")
    ax.set_title("Ansicht: 2 x %d Speichen (rot Lage +X, gruen Lage -X)" % RAD_SPEICHEN_N)
    fig.suptitle("Teil 02 Rad - Geometrie", fontsize=13)
    fig.tight_layout()
    os.makedirs(os.path.dirname(pfad) or ".", exist_ok=True)
    fig.savefig(pfad, dpi=100)
    print("Vorschau gespeichert:", pfad)


def materialnamen(db):
    import html
    import re
    raw = open(db, "rb").read()
    for enc in ("utf-8", "utf-16"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        return []
    return [html.unescape(n) for n in re.findall(r'<material\s[^>]*?name="([^"]+)"', text)]


def werkstoff_datenbanken(sw):
    """Bevorzugt die in SolidWorks registrierten Werkstoffdatenbanken (nur diese nimmt die API an), sonst die Ordner unter lang\\*."""
    reg = []
    try:
        gm = sw.GetMaterialDatabases
        gm = gm() if callable(gm) else gm
        for d in (gm or []):
            d = _langpfad(os.path.abspath(str(d)))
            if os.path.isfile(d) and os.path.basename(d).lower() == "solidworks materials.sldmat":
                reg.append(d)
    except Exception as e:
        print("       (GetMaterialDatabases nicht lesbar: %s)" % e)
    if reg:
        return list(dict.fromkeys(reg))
    return _werkstoff_datenbanken_suche(sw)


def _werkstoff_datenbanken_suche(sw):
    import glob
    ep = sw.GetExecutablePath
    ep = ep() if callable(ep) else ep
    exe = ep if os.path.isdir(ep) else os.path.dirname(ep)
    dbs = []
    for pat in (os.path.join(exe, "lang", "*", "sldmaterials", "SOLIDWORKS Materials.sldmat"),
                os.path.join(exe, "..", "lang", "*", "sldmaterials", "SOLIDWORKS Materials.sldmat")):
        dbs += [os.path.abspath(d) for d in glob.glob(pat)]
    return list(dict.fromkeys(_langpfad(d) for d in dbs))


def _langpfad(pfad):
    """8.3-Kurzpfad (C:\\PROGRA~1\\...) in den langen Pfad umwandeln - SolidWorks nimmt fuer Werkstoffdatenbanken nur den langen."""
    try:
        import ctypes
        puf = ctypes.create_unicode_buffer(1024)
        n = ctypes.windll.kernel32.GetLongPathNameW(pfad, puf, 1024)
        if 0 < n < 1024:
            return puf.value
    except Exception:
        pass
    return pfad


def aktive_konfig(mdl):
    """Name der aktiven Konfiguration (SolidWorks will fuer Werkstoffe den echten Namen, z. B. Standard/Default)."""
    for fn in (lambda: dsp(mdl).GetActiveConfiguration(), lambda: dsp(mdl).ConfigurationManager.ActiveConfiguration):
        try:
            c = dsp(fn())
            n = val(c.Name)
            if n:
                return str(n)
        except Exception:
            pass
    return "Default"


def teil_werkstoff_lesen(mdl, konfig=None):
    """Liest Datenbank und Namen des Teilwerkstoffs zurueck (None wenn nicht lesbar)."""
    konfig = konfig if konfig is not None else aktive_konfig(mdl)
    try:
        db = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
        name = dsp(mdl).GetMaterialPropertyName2(konfig, db)
        return name, db.value
    except Exception as e:
        return None, "nicht lesbar: %s" % e


def finde_werkstoff(dbs, schluessel):
    for key in schluessel:
        for db in dbs:
            for name in materialnamen(db):
                if key.lower() in name.lower():
                    return db, name
    return None


def massprop(model):
    fehler = []
    for name in ("CreateMassProperty2", "CreateMassProperty"):
        try:
            mp = com_call(model.Extension, name)
            if mp is not None:
                return mp
        except Exception as e:
            fehler.append("%s: %s" % (name, e))
    raise RuntimeError("Keine Massenberechnung moeglich (%s)" % "; ".join(fehler))


def volumen(model, leise=False):
    try:
        model.ForceRebuild3(False)
        return massprop(model).Volume * 1e9            # m3 -> mm3
    except Exception as e:
        if not leise:
            print("       (Volumenpruefung nicht moeglich:", e, ")")
        return None


def feature_faces(feat):
    """Flaechen, die ein Feature erzeugt hat (Liste, leer wenn nicht lesbar)."""
    try:
        f = dsp(feat)
        faces = rufe(f, "GetFaces")
        return [dsp(x) for x in faces] if faces else []
    except Exception as e:
        print("       (Flaechen von Feature nicht lesbar:", e, ")")
        return []


def faces_box(faces):
    """Gemeinsame Box (xmin, ymin, zmin, xmax, ymax, zmax) in mm aus Face2.GetBox, None wenn nicht lesbar."""
    box = None
    for f in faces:
        try:
            gb = rufe(f, "GetBox")
            gb = [v / mm for v in gb]
        except Exception:
            continue
        if box is None:
            box = list(gb)
        else:
            for k in range(3):
                box[k] = min(box[k], gb[k])
                box[k + 3] = max(box[k + 3], gb[k + 3])
    return box


def rotation_profil(model, name, profs, erwartet=None):
    """Rotiert ein oder mehrere (getrennte) geschlossene Profile (x, r) um die X-Achse in EINEM Feature."""
    sm, fm = model.SketchManager, model.FeatureManager
    v0 = volumen(model, True) or 0.0
    model.ClearSelection2(True)
    if not waehle_ebene(model, ("Ebene vorne", "Front Plane")):
        raise RuntimeError("Ebene vorne nicht gefunden")
    sm.InsertSketch(True)
    try:
        xs = [p[0] for prof in profs for p in prof]
        sm.CreateCenterLine((min(xs) - 10) * mm, 0, 0, (max(xs) + 10) * mm, 0, 0)
        for prof in profs:
            for a, bb in zip(prof, prof[1:] + [prof[0]]):
                sm.CreateLine(a[0] * mm, a[1] * mm, 0, bb[0] * mm, bb[1] * mm, 0)
    finally:
        sm.InsertSketch(True)
    rev = None
    for merge, scope in ((True, True), (False, True), (True, False)):
        letzte_skizze_waehlen(model)
        rev = fm.FeatureRevolve2(True, True, False, False, False, False, 0, 0,
                                 2 * math.pi, 0, False, False, 0, 0, 0, 0, 0, merge, scope, scope)
        if rev is not None:
            if (merge, scope) != (True, True):
                print("       (Rotation '%s' erst mit Merge=%s, FeatScope=%s moeglich)" % (name, merge, scope))
            break
    if rev is None:
        raise RuntimeError("Rotation '%s' fehlgeschlagen" % name)
    schritt("Feature '%s' benennen" % name, lambda: setattr(rev, "Name", name))
    v1 = volumen(model)
    if v1 is not None and erwartet:
        d = v1 - v0
        abw = 100.0 * (d / erwartet - 1.0)
        print("       %s: Volumen +%.0f mm3 (Soll %.0f mm3, Abweichung %+.2f %%)" % (name, d, erwartet, abw))
        if abs(abw) > 1.0:
            print("       WARNUNG: Volumen von '%s' weicht um mehr als 1 %% ab" % name)
    return rev


def _axiale_mitte(box):
    """Aus einer Box (xmin,ymin,zmin,xmax,ymax,zmax) die duennste Richtung (Index) und ihre Mitte (mm)."""
    ausd = [box[k + 3] - box[k] for k in range(3)]
    achse = min(range(3), key=lambda k: ausd[k])
    return achse, ausd[achse], 0.5 * (box[achse] + box[achse + 3])


def _loesche_mit_folgen(model, feat):
    model.ClearSelection2(True)
    feat.Select2(False, 0)
    model.Extension.DeleteSelection2(3)             # 1 = absorbierte, 2 = abhaengige Features
    model.ClearSelection2(True)


def speichenlage(model, name_ebene, x_mm, quads, name):
    """Eine Speichenlage bei axialer Lage x_mm (mm, Vorzeichen = Seite). Prueft die Lage und versucht
    bei negativem x mehrere Varianten fuer den Versatz in die Gegenrichtung."""
    sm, fm = model.SketchManager, model.FeatureManager
    if x_mm >= 0:
        varianten = [(8, x_mm)]
    else:
        varianten = [(264, -x_mm), (8 | 262144, -x_mm), (8, x_mm)]
    prims = []
    for q in quads:
        for i in range(4):
            a, bb = q[i], q[(i + 1) % 4]
            prims.append(("line", a[0], a[1], bb[0], bb[1]))
    for vnr, (flag, dist) in enumerate(varianten, 1):
        v0 = volumen(model, True) or 0.0
        model.ClearSelection2(True)
        if not waehle_ebene(model, ("Ebene rechts", "Right Plane")):
            raise RuntimeError("Ebene rechts nicht gefunden")
        pl = fm.InsertRefPlane(flag, dist * mm, 0, 0, 0, 0)
        if pl is None:
            print("       %s: Versatzebene Variante %d (Flag %d) nicht moeglich" % (name, vnr, flag))
            continue
        pl.Name = name_ebene
        model.ClearSelection2(True)
        skizze_zeichnen(model, "Skizze_" + name, (name_ebene,), prims)
        letzte_skizze_waehlen(model)
        ext = fm.FeatureExtrusion2(True, False, False, 6, 0, RAD_SPEICHEN_B * mm, 0,
                                   False, False, False, False, 0, 0, False, False, False, False,
                                   True, True, True, 0, 0, False)
        ok = ext is not None
        mitte = None
        if ok:
            box = faces_box(feature_faces(ext))
            if box:
                achse, dicke, mitte = _axiale_mitte(box)
                print("       %s: Variante %d (Flag %d): Box roh %s, Mitte bei %+.1f mm (gewuenscht %+.1f)" %
                      (name, vnr, flag, ", ".join("%.1f" % v for v in box), mitte, x_mm))
                ok = abs(mitte - x_mm) < 0.6
        if ok:
            schritt("Feature '%s' benennen" % name, lambda: setattr(ext, "Name", name))
            v1 = volumen(model)
            if v1 is not None:
                print("       %s: Volumen +%.0f mm3 (%d Speichen)" % (name, v1 - v0, len(quads)))
            LAGEN_X[name] = mitte if mitte is not None else x_mm
            if mitte is None:
                print("       WARNUNG: Lage von %s nicht pruefbar" % name)
            return ext, pl
        print("       %s: Variante %d verworfen, loesche und versuche die naechste" % (name, vnr))
        _loesche_mit_folgen(model, pl)
    raise RuntimeError("Speichenlage %s: keine Variante ergab die Lage %+.1f mm" % (name, x_mm))


def bau_rad():
    g = rad_geometrie()
    v_soll = rad_pruefen()
    print("Teil 02 Rad: Reifen %.0f mm aussen, Felge %.0f mm, Breite %.0f mm, 2 x %d Speichen" %
          (RAD_AUSSEN_D, FELGE_D, RAD_BREITE, RAD_SPEICHEN_N))
    print("       Soll-Volumen (Pappus): Reifen mit Felge %.0f, Nabe %.0f mm3" % (v_soll["aussen"], v_soll["nabe"]))
    sw = verbinde()
    model = neues_teil(sw)
    feats = {}

    def aussen():
        feats["Radkoerper"] = rotation_profil(model, "Radkoerper", [g["aussen"]], v_soll["aussen"])
    schritt("Rotation Reifen mit Felge (ein Profil)", aussen)
    if "Radkoerper" not in feats:
        print("       Rueckfall: Reifen und Felge einzeln")
        def reifen():
            feats["Reifen"] = rotation_profil(model, "Reifen", [g["reifen"]], v_soll["reifen"])
        schritt("Reifen", reifen)
        def felge():
            feats["Felgenbett"] = rotation_profil(model, "Felgenbett", [g["felge"]], v_soll["felge"])
        schritt("Felgenbett", felge)

    def nabe():
        feats["Nabe"] = rotation_profil(model, "Nabe", [g["nabe"]], v_soll["nabe"])
    schritt("Nabe", nabe)

    ebenen = []
    for (x, quads), nm, ebene in zip(g["lagen"], ("Speichen_A", "Speichen_B"), ("Ebene_Speichen_A", "Ebene_Speichen_B")):
        def lage(x=x, quads=quads, nm=nm, ebene=ebene):
            ext, pl = speichenlage(model, ebene, x, quads, nm)
            feats[nm] = ext
            ebenen.append(ebene)
        schritt(nm, lage)

    if len(LAGEN_X) == 2:
        xa, xb = LAGEN_X.values()
        if abs(xa + xb) > 0.5:
            print("       WARNUNG: Die beiden Speichenlagen liegen nicht symmetrisch (%+.1f / %+.1f mm). "
                  "Bitte Ausgabe an Claude schicken." % (xa, xb))

    koerper = []
    try:
        koerper = list(model.GetBodies2(0, True) or [])
        print("       Anzahl Volumenkoerper: %d (Soll 1: Reifen, Felge, Nabe und Speichen verschmolzen)" % len(koerper))
    except Exception as e:
        print("       (Koerperliste nicht lesbar:", e, ")")

    def farben():
        werte = {"schwarz": (0.07, 0.07, 0.07, 0.5, 0.5, 0.2, 0.3, 0.0, 0.0),
                 "weiss": (0.96, 0.95, 0.90, 0.6, 0.6, 0.2, 0.3, 0.0, 0.0),
                 "chrom": (0.82, 0.84, 0.88, 0.8, 0.9, 0.9, 0.6, 0.0, 0.0)}

        def setze(obj, name):
            dsp(obj).MaterialPropertyValues = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, werte[name])
        for kb in koerper:
            setze(kb, "schwarz")
        r_w0, r_w1 = g["r_w"]
        r_horn = g["r_horn"]
        anz = {"schwarz": 0, "weiss": 0, "chrom": 0}
        for nm in ("Radkoerper", "Reifen", "Felgenbett", "Nabe", "Speichen_A", "Speichen_B"):
            if nm not in feats:
                continue
            for f in feature_faces(feats[nm]):
                if nm in ("Felgenbett", "Nabe", "Speichen_A", "Speichen_B"):
                    farbe = "chrom"
                else:
                    try:
                        gb = rufe(f, "GetBox")
                        rmax = max(abs(gb[k + 3] - gb[k]) for k in range(3)) / 2.0 / mm
                    except Exception:
                        continue
                    if rmax <= r_horn + 0.5:
                        farbe = "chrom"
                    elif r_w0 + 0.5 <= rmax <= r_w1 + 0.5:
                        farbe = "weiss"
                    else:
                        farbe = "schwarz"
                setze(f, farbe)
                anz[farbe] += 1
        print("       Flaechen: %d schwarz (Reifen), %d weiss (Weisswand), %d chrom (Felge, Nabe, Speichen)" %
              (anz["schwarz"], anz["weiss"], anz["chrom"]))
    schritt("Farben je Flaeche", farben)

    def ausblenden():
        ok = False
        for e in ebenen:
            model.ClearSelection2(True)
            model.Extension.SelectByID2(e, "PLANE", 0, 0, 0, False, 0, NOTHING, 0)
            for obj in (model, model.Extension):
                try:
                    rufe(obj, "BlankRefGeometry")
                    ok = True
                    break
                except Exception:
                    pass
        model.ClearSelection2(True)
        if not ok:
            print("       Hinweis: Ebene_Speichen_A/B im Baum rechts anklicken und 'Ausblenden' waehlen (nur Anzeige).")
    schritt("Versatzebenen ausblenden", ausblenden)

    def eigenschaften():
        cpm = model.Extension.CustomPropertyManager("")
        for k, v in {"Bezeichnung": "Drahtspeichenrad mit Weisswandreifen, Mercedes-Benz 500 K",
                     "Reifen_Aussendurchmesser": "%.0f mm" % RAD_AUSSEN_D, "Felgendurchmesser": "%.0f mm" % FELGE_D,
                     "Reifenbreite": "%.0f mm" % RAD_BREITE, "Speichen": str(2 * RAD_SPEICHEN_N),
                     "Koordinaten": "Radachse = Normale der Ebene rechts, Radmitte im Ursprung"}.items():
            cpm.Add3(k, 30, v, 0)
    schritt("Benutzerdefinierte Eigenschaften", eigenschaften)

    schritt("Isometrische Ansicht", lambda: model.ShowNamedView2("*Isometrisch", 7))
    schritt("Zoom", lambda: model.ViewZoomtofit2())

    def masse():
        mp = massprop(model)
        print("       Volumen gesamt: %.0f cm3" % (mp.Volume * 1e6))
        bx = model.GetPartBox(True)
        print("       Teilbox roh (mm): %s" % ", ".join("%.1f" % (v / mm) for v in bx))
    schritt("Volumen und Box", masse)
    schritt("Speichern", lambda: speichern_unter(model, os.path.join(TEILE, "Teil02_Rad.SLDPRT")))
    print("Fertig.")


# ============================================================================================
# Teil 03: Fahrgestell (Leiterrahmen, Vorderachse mit Querlenkern, Hinterachse mit Differential).
# Globale Fahrzeugkoordinaten (wie Teil 01). Alles wird auf Ebene vorne skizziert (x = X, y = Y)
# und symmetrisch zur Mittelebene extrudiert; Teile neben der Mitte (Laengstraeger, Achsschenkel, Naben)
# als Paar auf Versatzebenen bei +/- z. Masse sind Schaetzwerte fuer ein erstes Fahrgestell (Platzhalter fuer Details).
# ============================================================================================
RAHMEN_Z = 360.0               # Mitte der Laengstraeger zur Mittelebene (GESCHAETZT)
RAHMEN_B = 70.0                # Traegerbreite quer (GESCHAETZT)
RAHMEN_H = 170.0               # Traegerhoehe (GESCHAETZT)
FG = {"k": None, "s": None, "boxen": {}}


def fg_elemente():
    """Liste der Bauteile: name, prims (Ebene vorne), dicke (mm, quer), z (None = mittig, sonst Paar bei +/- z)."""
    wb = RADSTAND
    xv, xh = wb / 2.0, -wb / 2.0
    yc = RAD_AUSSEN_D / 2.0
    xr_v, xr_h = xv + 520.0, xh - 700.0          # Enden der Laengstraeger
    yb, yk, h = 250.0, 520.0, RAHMEN_H           # Unterkante Mitte / hinten (ueber der Hinterachse), Traegerhoehe
    x_k0, x_k1 = xh + 650.0, xh + 300.0          # Beginn und Ende der Kroepfung
    rail = [(xr_v, yb), (x_k0, yb), (x_k1, yk), (xr_h, yk), (xr_h, yk + h), (x_k1, yk + h),
            (x_k0, yb + h), (xr_v, yb + h)]
    prims = [("line", p[0], p[1], q[0], q[1]) for p, q in zip(rail, rail[1:] + rail[:1])]
    E = []

    def add(name, pr, dicke, z=None, gruppe="Rahmen"):
        E.append({"name": name, "prims": pr, "dicke": dicke, "z": z, "gruppe": gruppe})

    add("Laengstraeger", prims, RAHMEN_B, RAHMEN_Z)
    qb = 2.0 * RAHMEN_Z
    gb_hinten = xv + MOTOR_VERSATZ - MOTOR_L - GETRIEBE_L - 125.0     # Hinterkante Getriebe (Teil 04)
    for i, (xc, y0, y1) in enumerate(((xv + 450.0, yb, yb + h), (xv - 180.0, yb, yb + h), (gb_hinten - 60.0, yb, yb + h),
                                      (gb_hinten - 330.0, yb, yb + h), (xh - 255.0, yk, yk + h), (xr_h + 40.0, yk, yk + h)), 1):
        add("Quertraeger_%d" % i, [("rect", xc - 40.0, y0, xc + 40.0, y1)], qb)
    # Vorderachse: Querlenker unten/oben als Rundstaebe, Achsschenkel als Platte, Nabenstummel
    sv = SPUR_VORNE / 2.0
    add("Querlenker_unten", [("circle", xv, 235.0, 22.0)], 2 * (sv - 80.0), None, "Vorderachse")
    add("Querlenker_oben", [("circle", xv, 545.0, 16.0)], 2 * (sv - 120.0), None, "Vorderachse")
    add("Achsschenkel", [("rect", xv - 20.0, 213.0, xv + 20.0, 561.0)], 30.0, sv - 110.0, "Vorderachse")
    add("Vorderachsnabe", [("circle", xv, yc, 32.0)], 160.0, sv - 60.0, "Vorderachse")
    # Hinterachse: Achsrohr, Differentialgehaeuse, Naben, Federboecke, Kardanwelle
    sh = SPUR_HINTEN / 2.0
    add("Hinterachsrohr", [("circle", xh, yc, 45.0)], 2 * (sh - 60.0), None, "Hinterachse")
    add("Differential", [("circle", xh, yc, 135.0)], 260.0, None, "Hinterachse")
    add("Hinterachsnabe", [("circle", xh, yc, 32.0)], 160.0, sh - 60.0, "Hinterachse")
    add("Federbock_hinten", [("rect", xh - 35.0, yc + 40.0, xh + 35.0, yk + 5.0)], 60.0, RAHMEN_Z, "Hinterachse")
    add("Kardanwelle", [("rect", xh + 125.0, yc - 25.0, gb_hinten + 50.0, yc + 25.0)], 50.0, None, "Antrieb")
    return E


def _prims_bbox(prims):
    xs, ys = [], []
    for p in prims:
        if p[0] in ("line", "rect", "center"):
            xs += [p[1], p[3]]
            ys += [p[2], p[4]]
        elif p[0] == "circle":
            xs += [p[1] - p[3], p[1] + p[3]]
            ys += [p[2] - p[3], p[2] + p[3]]
    return min(xs), min(ys), max(xs), max(ys)


def fg_vorschau(pfad):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Circle, Rectangle
    E = fg_elemente()
    wb = RADSTAND
    xv, xh = wb / 2.0, -wb / 2.0
    rr = RAD_AUSSEN_D / 2.0
    farben = {"Rahmen": "#34495e", "Vorderachse": "#c0392b", "Hinterachse": "#2980b9", "Antrieb": "#27ae60"}
    fig, axs = plt.subplots(2, 1, figsize=(13, 9.5))
    ax = axs[0]
    for x in (xv, xh):
        ax.add_patch(Circle((x, rr), rr, fill=False, ls="--", color="#999999", lw=1))
        ax.add_patch(Circle((x, rr), FELGE_D / 2.0, fill=False, ls=":", color="#bbbbbb", lw=1))
    ax.axhline(0, color="#555555", lw=1)
    for e in E:
        c = farben[e["gruppe"]]
        for p in e["prims"]:
            if p[0] == "line":
                ax.plot([p[1], p[3]], [p[2], p[4]], color=c, lw=1.6)
            elif p[0] == "rect":
                ax.add_patch(Rectangle((p[1], p[2]), p[3] - p[1], p[4] - p[2], fill=True, alpha=0.45, color=c))
            elif p[0] == "circle":
                ax.add_patch(Circle((p[1], p[2]), p[3], fill=True, alpha=0.45, color=c))
    ax.set_aspect("equal")
    ax.set_xlim(xh - 1100, xv + 900)
    ax.set_ylim(-60, 900)
    ax.set_title("Fahrgestell Seitenansicht (Front nach rechts): Rahmen blau-grau, Vorderachse rot, Hinterachse blau, Antrieb gruen")
    ax.grid(True, alpha=0.25)
    ax = axs[1]
    for e in E:
        x0, y0, x1, y1 = _prims_bbox(e["prims"])
        c = farben[e["gruppe"]]
        zs = [(-e["dicke"] / 2.0, e["dicke"] / 2.0)] if e["z"] is None else \
            [(e["z"] - e["dicke"] / 2.0, e["z"] + e["dicke"] / 2.0), (-e["z"] - e["dicke"] / 2.0, -e["z"] + e["dicke"] / 2.0)]
        for z0, z1 in zs:
            ax.add_patch(Rectangle((x0, z0), x1 - x0, z1 - z0, fill=True, alpha=0.4, color=c))
    for x, spur in ((xv, SPUR_VORNE), (xh, SPUR_HINTEN)):
        for s in (1, -1):
            ax.add_patch(Rectangle((x - rr, s * spur / 2.0 - RAD_BREITE / 2.0), 2 * rr, RAD_BREITE,
                                   fill=False, ls="--", color="#999999"))
    ax.set_aspect("equal")
    ax.set_xlim(xh - 1100, xv + 900)
    ax.set_ylim(-1000, 1000)
    ax.set_title("Draufsicht: x = X, y = Z (Raeder gestrichelt)")
    ax.grid(True, alpha=0.25)
    fig.tight_layout()
    os.makedirs(os.path.dirname(pfad) or ".", exist_ok=True)
    fig.savefig(pfad, dpi=95)
    print("Vorschau gespeichert:", pfad)


def fg_lage_ok(box, k, s, z, dicke, seite):
    """Prueft die Quer-Lage der neuen Flaechen. Ein Teil, das in einen bestehenden Koerper hineinragt
    (Nabe im Achsrohr), zeigt nur den freien Teil: dann muss die aeussere Kante stimmen und die Box im
    erwarteten Bereich liegen."""
    lo, hi = box[k], box[k + 3]
    mitte, ausd = 0.5 * (lo + hi), hi - lo
    if z is None:
        # mittig extrudiert: symmetrisch zur Mittelebene und mindestens so dick wie geplant. Bei Quertraegern
        # gehoeren auch die angeschnittenen Laengstraeger-Flaechen zum Feature, die Box ist dann etwas breiter.
        ok = abs(mitte) < 0.6 and ausd > dicke - 9.0       # Enden duerfen bis 4 mm je Seite im Nachbarkoerper stecken (Glas im Holm)
        return ok, "Quermitte %+.1f, Breite %.1f (erwartet 0 / mind. %.1f)%s" % (
            mitte, ausd, dicke, "" if abs(ausd - dicke) < 0.6 else ", inkl. angeschnittener Nachbarflaechen")
    vorz = seite * s
    e0, e1 = sorted((vorz * z - dicke / 2.0, vorz * z + dicke / 2.0))
    ok = lo > e0 - 0.6 and hi < e1 + 0.6 and ausd > 1.0 and (abs(lo - e0) < 0.6 or abs(hi - e1) < 0.6)
    if not ok and lo <= e0 + 0.6 and hi >= e1 - 0.6 and (vorz > 0) == (e0 + e1 > 0):
        ok = True                      # Box enthaelt den erwarteten Bereich (angeschnittene Nachbarflaechen gehoeren dazu)
    voll = abs(ausd - dicke) < 0.6
    return ok, "Quer %+.1f ... %+.1f (erwartet %+.1f ... %+.1f), %s" % (
        lo, hi, e0, e1, "voll" if voll else "teilweise sichtbar (steckt im Nachbarkoerper)")


def fg_feature(model, name, prims, dicke, z=None, seite=1):
    """Skizze auf Ebene vorne (bei z != None auf einer Versatzebene bei seite*z) und Extrusion mittig um die
    Skizzenebene (Gesamtdicke = dicke). Die Lage wird aus der Koerperbox geprueft; bei Seite -1 werden mehrere
    Varianten fuer den Versatz in Gegenrichtung probiert."""
    fm = model.FeatureManager
    if z is None:
        varianten = [None]
    elif seite > 0:
        varianten = [(8, z)]
    else:
        varianten = [(264, z), (8 | 262144, z)]
    for vnr, var in enumerate(varianten, 1):
        v0 = volumen(model, True) or 0.0
        ebene = ("Ebene vorne", "Front Plane")
        pl = None
        if var is not None:
            model.ClearSelection2(True)
            if not waehle_ebene(model, ebene):
                raise RuntimeError("Ebene vorne nicht gefunden")
            pl = fm.InsertRefPlane(var[0], var[1] * mm, 0, 0, 0, 0)
            if pl is None:
                print("       %s: Versatzebene Variante %d (Flag %d) nicht moeglich" % (name, vnr, var[0]))
                continue
            pl.Name = "Ebene_" + name
            ebene = ("Ebene_" + name,)
        skizze_zeichnen(model, "Skizze_" + name, ebene, prims)
        letzte_skizze_waehlen(model)
        ext = fm.FeatureExtrusion2(True, False, False, 6, 0, dicke * mm, 0, False, False, False, False, 0, 0,
                                   False, False, False, False, True, True, True, 0, 0, False)
        if ext is None:
            if pl is None:
                raise RuntimeError("Extrusion '%s' fehlgeschlagen" % name)
            print("       %s: Variante %d: Extrusion fehlgeschlagen, loesche und versuche die naechste" % (name, vnr))
            _loesche_mit_folgen(model, pl)
            continue
        ok, info = True, ""
        box = faces_box(feature_faces(ext))
        v1 = volumen(model)
        if box:
            ausd = [box[i + 3] - box[i] for i in range(3)]
            if FG["k"] is None and z is not None:
                # Querachse = die Achse, deren Ausdehnung = dicke und deren Mitte = +/-z ist (nicht einfach die duennste:
                # ein flaches Profil, z.B. Sitzpolster 130 mm hoch bei 520 mm Dicke, ist in der Hoehe duenner als quer)
                kand = [i for i in range(3) if abs(ausd[i] - dicke) < 0.6 and
                        abs(abs(0.5 * (box[i] + box[i + 3])) - z) < 0.6]
                k = kand[0] if kand else min(range(3), key=lambda i: ausd[i])
                mitte = 0.5 * (box[k] + box[k + 3])
                if abs(abs(mitte) - z) < 0.6 and abs(ausd[k] - dicke) < 0.6:
                    FG["k"], FG["s"] = k, (1 if mitte * seite > 0 else -1)
                    info = "Querachse = Rohachse %d, Vorzeichen %+d" % (k, FG["s"])
                else:
                    ok = False
                    info = "Mitte %.1f, Dicke %.1f (erwartet %.1f / %.1f)" % (mitte, ausd[k], z, dicke)
            elif FG["k"] is not None:
                k = FG["k"]
                ok, info = fg_lage_ok(box, k, FG["s"], z, dicke, seite)
                if ok and z is not None:
                    basis = name[:-2]
                    if seite > 0:
                        FG["boxen"][basis] = box
                    elif basis in FG["boxen"]:
                        vb = FG["boxen"][basis]
                        for i in range(3):
                            if i != k and (abs(box[i] - vb[i]) > 0.6 or abs(box[i + 3] - vb[i + 3]) > 0.6):
                                print("       WARNUNG: %s ist gegenueber der Gegenseite verschoben/gespiegelt (Achse %d)" % (name, i))
            print("       %s: Variante %d: Box roh %s, %s" % (name, vnr, ", ".join("%.1f" % v for v in box), info))
        elif z is not None:
            ok = v1 is not None and v0 is not None and (v1 - v0) > 1.0
            print("       %s: Lage nicht pruefbar, Volumenzuwachs %s -> %s" %
                  (name, "%.0f mm3" % (v1 - v0) if (v1 is not None and v0 is not None) else "?",
                   "akzeptiert" if ok else "verworfen"))
        else:
            print("       %s: Lage nicht pruefbar" % name)
        if ok:
            schritt("Feature '%s' benennen" % name, lambda: setattr(ext, "Name", name))
            if v1 is not None:
                print("       %s: Volumen +%.0f cm3" % (name, (v1 - v0) / 1000.0))
            return ext
        if pl is None:
            raise RuntimeError("Lage von '%s' stimmt nicht" % name)
        print("       %s: Variante %d verworfen, loesche und versuche die naechste" % (name, vnr))
        _loesche_mit_folgen(model, pl)
    raise RuntimeError("'%s': keine Variante ergab die gewuenschte Lage" % name)


def bau_fahrgestell():
    E = fg_elemente()
    print("Teil 03 Fahrgestell: Radstand %.0f, Spur v/h %.0f/%.0f, Rahmen %.0f x %.0f mm bei z = +/-%.0f" %
          (RADSTAND, SPUR_VORNE, SPUR_HINTEN, RAHMEN_B, RAHMEN_H, RAHMEN_Z))
    print("       Vorderachse x = %+.0f, Hinterachse x = %+.0f, Achshoehe y = %.0f mm" %
          (RADSTAND / 2.0, -RADSTAND / 2.0, RAD_AUSSEN_D / 2.0))
    sw = verbinde()
    model = neues_teil(sw)
    FG.update({"k": None, "s": None, "boxen": {}})
    for e in E:
        if e["z"] is None:
            schritt(e["name"], lambda e=e: fg_feature(model, e["name"], e["prims"], e["dicke"]))
        else:
            for suffix, seite in (("_R", 1), ("_L", -1)):
                schritt(e["name"] + suffix, lambda e=e, suffix=suffix, seite=seite: fg_feature(
                    model, e["name"] + suffix, e["prims"], e["dicke"], e["z"], seite))

    koerper = []
    try:
        koerper = list(model.GetBodies2(0, True) or [])
        print("       Anzahl Volumenkoerper: %d (Soll 1: alles ist miteinander verschmolzen)" % len(koerper))
    except Exception as e:
        print("       (Koerperliste nicht lesbar:", e, ")")

    def farben():
        for kb in koerper:
            dsp(kb).MaterialPropertyValues = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                                                     (0.16, 0.17, 0.19, 0.5, 0.6, 0.3, 0.2, 0.0, 0.0))
    schritt("Farbe Fahrgestell", farben)

    def eigenschaften():
        cpm = model.Extension.CustomPropertyManager("")
        for k, v in {"Bezeichnung": "Fahrgestell Mercedes-Benz 500 K (Rahmen, Vorder- und Hinterachse)",
                     "Radstand": "%.0f mm" % RADSTAND, "Spur_vorne": "%.0f mm" % SPUR_VORNE,
                     "Spur_hinten": "%.0f mm" % SPUR_HINTEN,
                     "Koordinaten": "Fahrzeugkoordinaten wie Teil 01: Ursprung Mitte Radstand auf Boden, +X vorne, +Y oben"}.items():
            cpm.Add3(k, 30, v, 0)
    schritt("Benutzerdefinierte Eigenschaften", eigenschaften)
    schritt("Isometrische Ansicht", lambda: model.ShowNamedView2("*Isometrisch", 7))
    schritt("Zoom", lambda: model.ViewZoomtofit2())

    def masse():
        mp = massprop(model)
        print("       Volumen gesamt: %.0f cm3" % (mp.Volume * 1e6))
        bx = model.GetPartBox(True)
        print("       Teilbox roh (mm): %s" % ", ".join("%.1f" % (v / mm) for v in bx))
        print("       Erwartet (Box roh): Laenge %.0f mm, Querbreite etwa %.0f mm, Hoehe 213 ... 690 mm" %
              (RADSTAND + 1300.0, 2 * (SPUR_HINTEN / 2.0 + 20.0)))
    schritt("Volumen und Box", masse)
    schritt("Speichern", lambda: speichern_unter(model, os.path.join(TEILE, "Teil03_Fahrgestell.SLDPRT")))
    print("       Hinweis: Versatzebenen 'Ebene_...' im Baum bei Bedarf ausblenden (nur Anzeige).")
    print("Fertig.")


# ============================================================================================
# Teil 04: Motor (Reihen-Achtzylinder 5,0 l mit Kompressor, Getriebe), vereinfacht.
# Globale Fahrzeugkoordinaten wie Teil 01/03. Motorachse (Kurbelwelle) = Antriebsachse bei y = 385 mm,
# Motor sitzt zwischen den Laengstraegern (Innenmass +/-325), Kurbelwelle laeuft in X-Richtung.
# Seitenansicht-Koerper: Skizze auf Ebene vorne, mittig oder als Paar auf Versatzebenen (wie Teil 03).
# Runde Teile mit Achse in Fahrtrichtung (Riemenscheibe, Glocke, Rohre, Kompressor): Skizze (Kreis) auf einer
# Versatzebene von Ebene rechts, mittig extrudiert. Die Richtung der Versatzebene und das Vorzeichen der Skizzenachse
# werden vorher an einer Probe weit ausserhalb des Motors gemessen (rp_kalibrieren) und die Probe wieder geloescht.
# Linke Seite (Fahrer) = Zuendkerzen, Ansaugrohr, Kompressor; rechte Seite = Auspuffkruemmer (wie 500 K / Fotos).
# ============================================================================================
MOTOR_VERSATZ = -450.0     # Vorderkante Steuergehaeuse relativ zur Vorderachse (Seitenfoto: Kuehler sitzt hinter der Vorderachse, Motor hinter dem Kuehler)
MOTOR_L = 1150.0           # Laenge des Motorblocks (Kurbelgehaeuse)
GETRIEBE_L = 855.0         # Laenge des Getriebes ab Motorhinterkante (Getriebe reicht 125 mm in die Glocke)
EBENE_RECHTS = ("Ebene rechts", "Right Plane")
RP = {"pos": None, "sign": None}

MO_FARBEN = {"schwarz": (0.07, 0.07, 0.08, 0.5, 0.6, 0.3, 0.3, 0.0, 0.0),
             "alu": (0.80, 0.82, 0.85, 0.8, 0.9, 0.9, 0.6, 0.0, 0.0),
             "guss": (0.60, 0.62, 0.65, 0.6, 0.7, 0.4, 0.4, 0.0, 0.0),
             "chrom": (0.86, 0.88, 0.92, 0.8, 0.9, 0.9, 0.7, 0.0, 0.0),
             "dunkel": (0.30, 0.24, 0.20, 0.5, 0.6, 0.2, 0.2, 0.0, 0.0),
             "braun": (0.22, 0.14, 0.09, 0.5, 0.6, 0.2, 0.2, 0.0, 0.0)}


def mo_elemente():
    """Bauteile in Baureihenfolge. typ front: prims (Ebene vorne), dicke quer, z/seite (z None = mittig;
    seite 0 = Paar, +1 nur rechts, -1 nur links). typ rp: kreis (quer, hoehe, r), xc, dicke in X."""
    xv = RADSTAND / 2.0
    xf = xv + MOTOR_VERSATZ              # Vorderkante Steuergehaeuse (Riemenscheibe davor)
    xr = xf - MOTOR_L                     # Hinterkante Kurbelgehaeuse
    ya = RAD_AUSSEN_D / 2.0              # Kurbelwellenachse = Achshoehe
    E = []

    def front(name, prims, dicke, z=None, seite=0, farbe="schwarz"):
        E.append({"name": name, "typ": "front", "prims": prims, "dicke": dicke, "z": z, "seite": seite, "farbe": farbe})

    def rp(name, lat, y, r, xc, t, farbe):
        E.append({"name": name, "typ": "rp", "kreis": (lat, y, r), "xc": xc, "dicke": t, "farbe": farbe})

    poly = [(xr + 250.0, 250.0), (xf - 220.0, 250.0), (xf - 140.0, 335.0), (xr + 170.0, 335.0)]
    front("Oelwanne", [("line", p[0], p[1], q[0], q[1]) for p, q in zip(poly, poly[1:] + poly[:1])], 250.0)
    front("Kurbelgehaeuse", [("rect", xr, 330.0, xf, 520.0)], 350.0)
    front("Zylinderblock", [("rect", xr + 40.0, 510.0, xf - 20.0, 715.0)], 330.0)
    front("Zylinderkopf", [("rect", xr + 40.0, 705.0, xf - 20.0, 800.0)], 300.0)
    front("Haube_unten", [("rect", xr + 80.0, 795.0, xf - 50.0, 850.0)], 270.0, farbe="alu")
    front("Haube_oben", [("rect", xr + 130.0, 845.0, xf - 100.0, 905.0)], 215.0, farbe="alu")
    front("Steuergehaeuse", [("rect", xf - 25.0, 340.0, xf + 40.0, 640.0)], 300.0, farbe="guss")
    front("Getriebe", [("rect", xr - 980.0, ya - 120.0, xr - 125.0, ya + 120.0)], 250.0)
    x0, x1 = xr + 40.0, xf - 20.0
    pitch = (x1 - x0) / 8.0
    front("Zuendkerzenstecker", [("circle", x1 - pitch * (i + 0.5), 640.0, 12.0) for i in range(8)],
          70.0, 195.0, -1, "braun")
    front("Motorlager_vorne", [("rect", xf - 110.0, 395.0, xf - 30.0, 435.0)], 200.0, 260.0, 0)
    front("Motorlager_hinten", [("rect", xr + 50.0, 395.0, xr + 130.0, 435.0)], 200.0, 260.0, 0)
    rp("Riemenscheibe", 0.0, ya, 70.0, xf + 68.0, 68.0, "dunkel")
    rp("Glockengehaeuse", 0.0, ya, 165.0, xr - 65.0, 140.0, "schwarz")
    rp("Ansaugrohr", -190.0, 575.0, 30.0, 0.5 * ((xr + 150.0) + (xf - 100.0)), (xf - 100.0) - (xr + 150.0), "chrom")
    rp("Auspuffkruemmer", 190.0, 575.0, 38.0, 0.5 * ((xr + 150.0) + (xf - 100.0)), (xf - 100.0) - (xr + 150.0), "dunkel")
    rp("Kompressor", -235.0, 540.0, 80.0, xf - 170.0, 260.0, "guss")
    rp("Kompressor_Nase", -235.0, 540.0, 45.0, xf - 10.0, 80.0, "guss")
    return E


def mo_seiten(e):
    """Liste (suffix, seite) der zu bauenden Features eines front-Elements."""
    if e["z"] is None:
        return [("", 1)]
    if e["seite"] == 0:
        return [("_R", 1), ("_L", -1)]
    return [("_R", 1)] if e["seite"] > 0 else [("_L", -1)]


def _form_schnitt(p, y):
    """x-Intervall einer Skizzenform (rect, circle) bei der Hoehe y, oder None."""
    if p[0] == "rect":
        return (p[1], p[3]) if p[2] <= y <= p[4] else None
    dy = abs(y - p[2])
    if dy > p[3]:
        return None
    h = math.sqrt(p[3] * p[3] - dy * dy)
    return (p[1] - h, p[1] + h)


def _poly_schnitt(pts, y):
    """x-Intervall eines konvexen Polygons bei der Hoehe y, oder None."""
    xs = []
    for (x0, y0), (x1, y1) in zip(pts, pts[1:] + pts[:1]):
        if (y0 - y) * (y1 - y) <= 0 and y0 != y1:
            xs.append(x0 + (y - y0) * (x1 - x0) / (y1 - y0))
    return (min(xs), max(xs)) if len(xs) >= 2 else None


def mo_bereiche(e):
    """Raeumliche Bereiche eines Elements (reines Python, ohne SolidWorks und ohne Zusatzpakete):
    Liste (Name, Funktion y -> (x-Intervalle, quer-Intervalle), Box x0, x1, quer0, quer1, y0, y1)."""
    out = []
    if e["typ"] == "front":
        pr = e["prims"]
        poly = [(p[1], p[2]) for p in pr] if pr and pr[0][0] == "line" else None
        formen = [p for p in pr if p[0] in ("rect", "circle")]
        xs, ys = [], []
        if poly:
            xs += [q[0] for q in poly]
            ys += [q[1] for q in poly]
        for p in formen:
            if p[0] == "rect":
                xs += [p[1], p[3]]
                ys += [p[2], p[4]]
            else:
                xs += [p[1] - p[3], p[1] + p[3]]
                ys += [p[2] - p[3], p[2] + p[3]]
        d = e["dicke"]
        if e["z"] is None:
            zi = [(-d / 2.0, d / 2.0)]
        else:
            zi = [(-e["z"] - d / 2.0, -e["z"] + d / 2.0) if s < 0 else (e["z"] - d / 2.0, e["z"] + d / 2.0)
                  for suf, s in mo_seiten(e)]
        for i, (lo, hi) in enumerate(zi):
            def sl(y, poly=poly, formen=formen, lo=lo, hi=hi):
                iv = []
                if poly:
                    r = _poly_schnitt(poly, y)
                    if r:
                        iv.append(r)
                for p in formen:
                    r = _form_schnitt(p, y)
                    if r:
                        iv.append(r)
                return (iv, [(lo, hi)]) if iv else ([], [])
            out.append((e["name"] + ("_%d" % i if len(zi) > 1 else ""), sl,
                        (min(xs), max(xs), lo, hi, min(ys), max(ys))))
    else:
        lat, yc, r = e["kreis"]
        xc, t = e["xc"], e["dicke"]

        def sl(y, lat=lat, yc=yc, r=r, xc=xc, t=t):
            dy = abs(y - yc)
            if dy > r:
                return [], []
            h = math.sqrt(r * r - dy * dy)
            return [(xc - t / 2.0, xc + t / 2.0)], [(lat - h, lat + h)]
        out.append((e["name"], sl, (xc - t / 2.0, xc + t / 2.0, lat - r, lat + r, yc - r, yc + r)))
    return out


def mo_pruefen(verbose=True):
    """Pruefung ohne SolidWorks: verbinden sich alle Bauteile zu EINEM Koerper? Rueckgabe: Anzahl Komponenten."""
    E = mo_elemente()
    items = []
    for e in E:
        items += mo_bereiche(e)
    n = len(items)
    par = list(range(n))

    def f(i):
        while par[i] != i:
            par[i] = par[par[i]]
            i = par[i]
        return i

    def ueber(a, b):
        return any(min(p[1], q[1]) - max(p[0], q[0]) > 0.01 for p in a for q in b)
    y = 200.0
    while y <= 1000.0:
        sls = [it[1](y) for it in items]
        for i in range(n):
            if not sls[i][0]:
                continue
            for j in range(i + 1, n):
                if sls[j][0] and ueber(sls[i][0], sls[j][0]) and ueber(sls[i][1], sls[j][1]):
                    par[f(i)] = f(j)
        y += 2.0
    comps = {}
    for i in range(n):
        comps.setdefault(f(i), []).append(items[i][0])
    box = [min(it[2][0] for it in items), max(it[2][1] for it in items), min(it[2][2] for it in items),
           max(it[2][3] for it in items), min(it[2][4] for it in items), max(it[2][5] for it in items)]
    if verbose:
        print("Motor: %d Features (%d Teilkoerper-Bereiche), %d zusammenhaengende Gruppe(n)" % (len(E), n, len(comps)))
        if len(comps) > 1:
            for c in comps.values():
                print("       Gruppe:", ", ".join(c))
        print("       Box (mm): X %.0f ... %.0f, quer %.0f ... %.0f, Hoehe %.0f ... %.0f" % tuple(box))
    return len(comps), box


def mo_vorschau(pfad):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Circle, Rectangle, Polygon as MPoly
    E = mo_elemente()
    nr, box = mo_pruefen()
    farb = {"schwarz": "#222222", "alu": "#aab4c0", "guss": "#8d9399", "chrom": "#c8d2dc", "dunkel": "#6b5547", "braun": "#5b3a24"}
    xv = RADSTAND / 2.0
    rr = RAD_AUSSEN_D / 2.0
    fig, axs = plt.subplots(3, 1, figsize=(13, 13.5), gridspec_kw={"height_ratios": [1.0, 1.0, 0.9]})
    ax = axs[0]
    ax.add_patch(Circle((xv, rr), rr, fill=False, ls="--", color="#999999"))
    ax.add_patch(Rectangle((-RADSTAND / 2.0 - 1000.0, 250.0), RADSTAND + 2200.0, 170.0, fill=False, ec="#bbbbbb", ls=":"))
    ax.axhline(0, color="#555555", lw=1)
    for e in E:
        c = farb[e["farbe"]]
        if e["typ"] == "front":
            for p in e["prims"]:
                if p[0] == "rect":
                    ax.add_patch(Rectangle((p[1], p[2]), p[3] - p[1], p[4] - p[2], color=c, alpha=0.75))
                elif p[0] == "circle":
                    ax.add_patch(Circle((p[1], p[2]), p[3], color=c, alpha=0.9))
            if e["prims"][0][0] == "line":
                ax.add_patch(MPoly([(p[1], p[2]) for p in e["prims"]], color=c, alpha=0.75))
        else:
            lat, yc, r = e["kreis"]
            ax.add_patch(Rectangle((e["xc"] - e["dicke"] / 2.0, yc - r), e["dicke"], 2 * r, color=c, alpha=0.7))
    ax.set_aspect("equal")
    ax.set_xlim(xv + MOTOR_VERSATZ - MOTOR_L - 1200, xv + 450)
    ax.set_ylim(0, 1000)
    ax.set_title("Motor und Getriebe, Seitenansicht (Front nach rechts), Kurbelwelle = Antriebsachse bei y = 385")
    ax.grid(True, alpha=0.25)
    ax = axs[1]
    for e in E:
        c = farb[e["farbe"]]
        if e["typ"] == "front":
            for it in mo_bereiche(e):
                x0, x1, z0, z1, _, _ = it[2]
                ax.add_patch(Rectangle((x0, z0), x1 - x0, z1 - z0, color=c, alpha=0.6))
        else:
            lat, yc, r = e["kreis"]
            ax.add_patch(Rectangle((e["xc"] - e["dicke"] / 2.0, lat - r), e["dicke"], 2 * r, color=c, alpha=0.6))
    for z in (-360.0, 360.0):
        ax.add_patch(Rectangle((xv + MOTOR_VERSATZ - MOTOR_L - 1200, z - 35), MOTOR_L + 2500, 70, fill=False, ec="#bbbbbb", ls=":"))
    ax.set_aspect("equal")
    ax.set_xlim(xv + MOTOR_VERSATZ - MOTOR_L - 1200, xv + 450)
    ax.set_ylim(-450, 450)
    ax.set_title("Draufsicht (oben = rechte Fahrzeugseite, unten = linke: Zuendkerzen, Ansaugrohr, Kompressor)")
    ax.grid(True, alpha=0.25)
    ax = axs[2]
    for e in E:
        c = farb[e["farbe"]]
        if e["typ"] == "front":
            for it in mo_bereiche(e):
                _, _, z0, z1, y0, y1 = it[2]
                ax.add_patch(Rectangle((z0, y0), z1 - z0, y1 - y0, color=c, alpha=0.35))
        else:
            lat, yc, r = e["kreis"]
            ax.add_patch(Circle((lat, yc), r, color=c, alpha=0.5))
    ax.set_aspect("equal")
    ax.set_xlim(-450, 450)
    ax.set_ylim(200, 950)
    ax.set_title("Vorderansicht (links im Bild = linke Fahrzeugseite)")
    ax.grid(True, alpha=0.25)
    fig.tight_layout()
    os.makedirs(os.path.dirname(pfad) or ".", exist_ok=True)
    fig.savefig(pfad, dpi=90)
    print("Vorschau gespeichert:", pfad)


def mo_bbox_roh(e, seite):
    """Erwartete Box (quer, X, Hoehe) in Rohachsen 0, 1, 2 (min..max) eines Features, fuer die Flaechenfaerbung."""
    if e["typ"] == "front":
        xs, ys = [], []
        for p in e["prims"]:
            if p[0] in ("line", "rect", "center"):
                xs += [p[1], p[3]]
                ys += [p[2], p[4]]
            elif p[0] == "circle":
                xs += [p[1] - p[3], p[1] + p[3]]
                ys += [p[2] - p[3], p[2] + p[3]]
        d = e["dicke"]
        if e["z"] is None:
            z0, z1 = -d / 2.0, d / 2.0
        else:
            c = seite * e["z"]
            z0, z1 = c - d / 2.0, c + d / 2.0
        return [z0, min(xs), min(ys), z1, max(xs), max(ys)]
    lat, yc, r = e["kreis"]
    return [lat - r, e["xc"] - e["dicke"] / 2.0, yc - r, lat + r, e["xc"] + e["dicke"] / 2.0, yc + r]


def rp_kalibrieren(model):
    """Misst an einer isolierten Probe (Kreis r 10 auf Versatzebene von Ebene rechts bei 3500 mm), welche Flag-Richtung
    nach +X (vorne) versetzt und welches Vorzeichen die Skizzen-x-Achse hat. Danach wird die Probe geloescht."""
    fm = model.FeatureManager
    model.ClearSelection2(True)
    if not waehle_ebene(model, EBENE_RECHTS):
        raise RuntimeError("Ebene rechts nicht gefunden")
    pl = fm.InsertRefPlane(8, 3500.0 * mm, 0, 0, 0, 0)
    if pl is None:
        raise RuntimeError("Probeebene nicht moeglich")
    pl.Name = "Ebene_Probe"
    skizze_zeichnen(model, "Skizze_Probe", ("Ebene_Probe",), [("circle", 100.0, 385.0, 10.0)])
    letzte_skizze_waehlen(model)
    ext = fm.FeatureExtrusion2(True, False, False, 6, 0, 20.0 * mm, 0, False, False, False, False, 0, 0,
                               False, False, False, False, True, True, True, 0, 0, False)
    if ext is None:
        raise RuntimeError("Probe-Extrusion fehlgeschlagen")
    box = faces_box(feature_faces(ext))
    if not box:
        raise RuntimeError("Probe nicht messbar")
    cx, cl, ch = 0.5 * (box[0] + box[3]), 0.5 * (box[1] + box[4]), 0.5 * (box[2] + box[5])
    print("       Probe: Box roh %s" % ", ".join("%.1f" % v for v in box))
    if abs(abs(cl) - 3500.0) > 1.0 or abs(abs(cx) - 100.0) > 1.0 or abs(ch - 385.0) > 1.0:
        raise RuntimeError("Probe unerwartet: quer %.1f, X %.1f, Hoehe %.1f" % (cx, cl, ch))
    RP["pos"] = 8 if cl > 0 else 264
    RP["sign"] = 1 if cx > 0 else -1
    print("       Kalibrierung: Flag %d versetzt nach +X (vorne), Skizzen-x der Ebene rechts = %s Fahrzeugquerachse" %
          (RP["pos"], "+" if RP["sign"] > 0 else "-"))
    _loesche_mit_folgen(model, pl)


def rp_feature(model, name, kreis, dicke, xc):
    """Kreis (quer, Hoehe, r) auf Versatzebene von Ebene rechts bei X = xc, mittig um die Ebene extrudiert."""
    if RP["pos"] is None:
        raise RuntimeError("Rechtsebene nicht kalibriert")
    fm = model.FeatureManager
    lat, y, r = kreis
    v0 = volumen(model, True) or 0.0
    flag = RP["pos"] if xc >= 0 else (264 if RP["pos"] == 8 else 8)
    model.ClearSelection2(True)
    if not waehle_ebene(model, EBENE_RECHTS):
        raise RuntimeError("Ebene rechts nicht gefunden")
    pl = fm.InsertRefPlane(flag, abs(xc) * mm, 0, 0, 0, 0)
    if pl is None:
        raise RuntimeError("Versatzebene fuer %s nicht moeglich" % name)
    pl.Name = "Ebene_" + name
    skizze_zeichnen(model, "Skizze_" + name, ("Ebene_" + name,), [("circle", RP["sign"] * lat, y, r)])
    letzte_skizze_waehlen(model)
    ext = fm.FeatureExtrusion2(True, False, False, 6, 0, dicke * mm, 0, False, False, False, False, 0, 0,
                               False, False, False, False, True, True, True, 0, 0, False)
    if ext is None:
        _loesche_mit_folgen(model, pl)
        raise RuntimeError("Extrusion '%s' fehlgeschlagen" % name)
    schritt("Feature '%s' benennen" % name, lambda: setattr(ext, "Name", name))
    v1 = volumen(model)
    box = faces_box(feature_faces(ext))
    if box:
        e0 = [lat - r, xc - dicke / 2.0, y - r, lat + r, xc + dicke / 2.0, y + r]
        # neue Flaechen koennen teilweise verdeckt oder um angeschnittene Nachbarflaechen erweitert sein:
        # Pruefung nur auf Ueberlappung mit dem erwarteten Bereich und auf die richtige Seite
        ok = all(box[i] <= e0[i + 3] + 0.6 and box[i + 3] >= e0[i] - 0.6 for i in range(3))
        print("       %s: Box roh %s, %s" % (name, ", ".join("%.1f" % v for v in box),
                                            "Lage ok" if ok else "WARNUNG: Lage weicht ab, erwartet %s" %
                                            ", ".join("%.1f" % v for v in e0)))
    if v1 is not None:
        print("       %s: Volumen +%.0f cm3" % (name, (v1 - v0) / 1000.0))
    return ext


def bau_motor():
    E = mo_elemente()
    nr, box = mo_pruefen()
    if nr != 1:
        raise RuntimeError("Entwurf haengt nicht zusammen, Abbruch (siehe Gruppen oben)")
    print("Teil 04 Motor und Getriebe: Radstand %.0f, Motorfront x = %+.0f, Achse y = %.0f mm" %
          (RADSTAND, RADSTAND / 2.0 + MOTOR_VERSATZ, RAD_AUSSEN_D / 2.0))
    sw = verbinde()
    model = neues_teil(sw)
    FG.update({"k": 0, "s": 1, "boxen": {}})           # aus Teil 03: Rohachse 0 = quer, rechts = +
    RP.update({"pos": None, "sign": None})
    feats = []
    for n, e in enumerate(E):
        if e["typ"] == "front":
            for suf, s in mo_seiten(e):
                nm = e["name"] + suf
                f = schritt(nm, lambda e=e, nm=nm, s=s: fg_feature(model, nm, e["prims"], e["dicke"], e["z"], s))
                feats.append((e, s, nm))
        else:
            feats.append((e, 0, e["name"]))
            schritt(e["name"], lambda e=e: rp_feature(model, e["name"], e["kreis"], e["dicke"], e["xc"]))
        if n == 0:
            schritt("Kalibrierung Ebene rechts", lambda: rp_kalibrieren(model))

    koerper = []
    try:
        koerper = list(model.GetBodies2(0, True) or [])
        print("       Anzahl Volumenkoerper: %d (Soll 1: alles ist miteinander verschmolzen)" % len(koerper))
    except Exception as ex:
        print("       (Koerperliste nicht lesbar:", ex, ")")

    def farben():
        def setze(obj, name):
            dsp(obj).MaterialPropertyValues = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, MO_FARBEN[name])
        for kb in koerper:
            setze(kb, "schwarz")
        anz = {}
        for e, s, nm in feats:
            try:
                ft = rufe(model, "FeatureByName", nm)
            except Exception:
                ft = None
            if ft is None:
                continue
            bb = mo_bbox_roh(e, s)
            for fc in feature_faces(ft):
                fb = faces_box([fc])
                if not fb or not all(fb[i] >= bb[i] - 1.0 and fb[i + 3] <= bb[i + 3] + 1.0 for i in range(3)):
                    continue
                setze(fc, e["farbe"])
                anz[e["farbe"]] = anz.get(e["farbe"], 0) + 1
        print("       Flaechen gefaerbt: %s" % ", ".join("%d %s" % (v, k) for k, v in sorted(anz.items())))
    schritt("Farben je Flaeche", farben)

    def eigenschaften():
        cpm = model.Extension.CustomPropertyManager("")
        for k, v in {"Bezeichnung": "Motor M24 Reihen-Achtzylinder mit Kompressor und Getriebe, Mercedes-Benz 500 K (vereinfacht)",
                     "Hubraum": "5018 cm3", "Bohrung_Hub": "86 x 108 mm",
                     "Koordinaten": "Fahrzeugkoordinaten wie Teil 01: Ursprung Mitte Radstand am Boden, +X vorne, +Y oben"}.items():
            cpm.Add3(k, 30, v, 0)
    schritt("Benutzerdefinierte Eigenschaften", eigenschaften)
    schritt("Isometrische Ansicht", lambda: model.ShowNamedView2("*Isometrisch", 7))
    schritt("Zoom", lambda: model.ViewZoomtofit2())

    def masse():
        mp = massprop(model)
        print("       Volumen gesamt: %.0f cm3" % (mp.Volume * 1e6))
        bx = model.GetPartBox(True)
        print("       Teilbox roh (mm): %s" % ", ".join("%.1f" % (v / mm) for v in bx))
        print("       Erwartet (Box roh): quer %.0f ... %.0f, X %.0f ... %.0f, Hoehe %.0f ... %.0f" %
              (box[2], box[3], box[0], box[1], box[4], box[5]))
    schritt("Volumen und Box", masse)
    schritt("Speichern", lambda: speichern_unter(model, os.path.join(TEILE, "Teil04_Motor.SLDPRT")))
    print("       Hinweis: Versatzebenen 'Ebene_...' im Baum bei Bedarf ausblenden (Ansicht, Ausblenden/Einblenden, Ebenen).")
    print("Fertig.")


# ============================================================================================
# Teil 05a: Karosserie-Rohbau (Wanne, Heck, Spritzwand, Motorhaube, Kuehler-Rohform), vereinfacht massiv.
# Obere Silhouette aus dem Seitenfoto (Referenz/Seitenprofil_Einheiten_D.json, Einheit = Reifendurchmesser D,
# X ab Mitte Hinterrad, Y ab Boden). Globale Koordinaten: X = xd * D - RADSTAND/2, Y = yd * D.
# Alle Teile: Skizze auf Ebene vorne, mittig extrudiert (Breite quer) oder als Paar bei +/- z. Kotfluegel,
# Trittbretter, Kofferraum/Reserverad und Windschutzscheibe folgen in 05b bis 05d.
# ============================================================================================
KA_OBEN_D = [(-1.159, 1.167), (-1.011, 1.347), (-0.802, 1.462), (-0.49, 1.568), (-0.18, 1.662), (0.179, 1.738),
             (0.434, 1.821), (0.545, 1.918), (0.788, 1.934), (0.888, 1.599), (2.517, 1.541), (2.541, 1.735),
             (4.172, 1.71), (4.191, 1.812), (4.484, 1.802), (4.507, 1.314), (4.623, 1.256), (4.83, 1.247),
             (5.106, 1.163), (5.334, 1.045), (5.447, 0.898), (5.447, 0.834)]
KA_BREITE = 1300.0           # Wannenbreite aussen (GESCHAETZT; Gesamtbreite 1820 inkl. Kotfluegel)
KA_WAND = 50.0               # Wandstaerke der Kabinenseiten
KA_BODEN_Y = 230.0           # Unterkante Wanne (Schweller laut Foto ~172 mm, hier etwas hoeher)
KA_HAUBE_B = 760.0           # Breite der Motorhaube
KA_KUEHLER_B = 520.0         # Breite der Kuehler-Rohform
KA_FARBE = (0.03, 0.03, 0.035, 0.5, 0.6, 0.6, 0.5, 0.0, 0.0)     # schwarzer Hochglanzlack (Wunsch 26.12.2026; vorher Creme 0.80/0.78/0.70)


def ka_punkte():
    """Obere Silhouette in mm (globale Koordinaten)."""
    xh = -RADSTAND / 2.0
    return [(xd * RAD_AUSSEN_D + xh, yd * RAD_AUSSEN_D) for xd, yd in KA_OBEN_D]


def _ka_poly(pts):
    return [("line", p[0], p[1], q[0], q[1]) for p, q in zip(pts, pts[1:] + pts[:1])]


def ka_elemente():
    P = ka_punkte()
    yb = KA_BODEN_Y
    x_hk = P[9][0]                                   # Rueckwand Fahrerraum (Sitzbank)
    x_cow = P[10][0]                                 # Beginn Spritzwand (Beltline endet)
    x_cow_o = P[11][0]
    x_hf = P[12][0]                                  # Haubenende (Kuehler beginnt)
    E = []

    def add(name, prims, dicke, z=None, gruppe="Karosserie"):
        E.append({"name": name, "prims": prims, "dicke": dicke, "z": z, "gruppe": gruppe})
    # Kabinenseiten (Paar, zuerst: eicht die Querachse)
    seite = [(x_hk - 60.0, yb), (x_cow, yb), (x_cow, P[10][1]), (x_hk, P[9][1]), (x_hk - 60.0, P[9][1])]
    add("Kabinenwand", _ka_poly(seite), KA_WAND, KA_BREITE / 2.0 - KA_WAND / 2.0)
    add("Boden", [("rect", x_hk - 60.0, yb, x_cow_o - 10.0, yb + 70.0)], KA_BREITE)
    add("Spritzwand", _ka_poly([(x_cow_o - 90.0, yb), (x_cow_o, yb), (x_cow_o, P[11][1]), (x_cow_o - 90.0, P[11][1])]),
        KA_BREITE)
    heck = P[:10] + [(x_hk, yb), (P[0][0], yb)]
    add("Heckteil", _ka_poly(heck), KA_BREITE)
    add("Motorhaube", _ka_poly([(x_cow_o - 30.0, 560.0), (x_cow_o - 30.0, P[11][1]), (P[12][0], P[12][1]), (x_hf, 560.0)]),
        KA_HAUBE_B)
    add("Kuehler_Rohform", _ka_poly([(x_hf - 20.0, 420.0), (x_hf - 20.0, P[13][1]), (P[14][0], P[14][1]),
                                      (P[15][0], P[15][1]), (P[15][0], 420.0)]), KA_KUEHLER_B)
    return E


def ka_vorschau(pfad, E=None, titel="Karosserie 05a", hintergrund=None):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Circle, Rectangle, Polygon
    E = E or ka_elemente()
    rr = RAD_AUSSEN_D / 2.0
    xv, xh = RADSTAND / 2.0, -RADSTAND / 2.0
    fig, axs = plt.subplots(2, 1, figsize=(13, 9.5))
    ax = axs[0]
    farben = ["#c9b99a", "#b3a58a", "#d8c9a8", "#c7b693", "#9fb0bd", "#7f8c8d"]
    for x in (xv, xh):
        ax.add_patch(Circle((x, rr), rr, fill=False, ls="--", color="#999999", lw=1))
    ax.axhline(0, color="#555555", lw=1)
    P = ka_punkte()
    ax.plot([p[0] for p in P], [p[1] for p in P], "r.", ms=4)
    for e in (hintergrund or []):
        pts = [(p[1], p[2]) for p in e["prims"] if p[0] == "line"]
        if pts:
            ax.add_patch(Polygon(pts, closed=True, fill=True, alpha=0.18, color="#888888"))
    for i, e in enumerate(E):
        pts = [(p[1], p[2]) for p in e["prims"] if p[0] == "line"]
        if pts:
            ax.add_patch(Polygon(pts, closed=True, fill=True, alpha=0.5, color=farben[i % len(farben)]))
            ax.add_patch(Polygon(pts, closed=True, fill=False, ec="#444444", lw=0.8))
        else:
            for p in e["prims"]:
                if p[0] == "rect":
                    ax.add_patch(Rectangle((p[1], p[2]), p[3] - p[1], p[4] - p[2], fill=True, alpha=0.5, color=farben[i % len(farben)]))
                elif p[0] == "circle":
                    ax.add_patch(Circle((p[1], p[2]), p[3], fill=True, alpha=0.35, ec="#444444", color=farben[i % len(farben)]))
    ax.set_aspect("equal")
    ax.set_xlim(xh - 1100, xv + 900)
    ax.set_ylim(-60, 1800)
    ax.set_title("%s Seitenansicht (Front nach rechts), rote Punkte = Foto-Silhouette" % titel)
    ax.grid(True, alpha=0.25)
    ax = axs[1]
    for e in (hintergrund or []):
        x0, y0, x1, y1 = _prims_bbox(e["prims"])
        zs = [(-e["dicke"] / 2.0, e["dicke"] / 2.0)] if e["z"] is None else \
            [(e["z"] - e["dicke"] / 2.0, e["z"] + e["dicke"] / 2.0), (-e["z"] - e["dicke"] / 2.0, -e["z"] + e["dicke"] / 2.0)]
        for z0, z1 in zs:
            ax.add_patch(Rectangle((x0, z0), x1 - x0, z1 - z0, fill=True, alpha=0.15, color="#888888"))
    for i, e in enumerate(E):
        x0, y0, x1, y1 = _prims_bbox(e["prims"])
        zs = [(-e["dicke"] / 2.0, e["dicke"] / 2.0)] if e["z"] is None else \
            [(e["z"] - e["dicke"] / 2.0, e["z"] + e["dicke"] / 2.0), (-e["z"] - e["dicke"] / 2.0, -e["z"] + e["dicke"] / 2.0)]
        for z0, z1 in zs:
            ax.add_patch(Rectangle((x0, z0), x1 - x0, z1 - z0, fill=True, alpha=0.4, color=farben[i % len(farben)]))
            ax.add_patch(Rectangle((x0, z0), x1 - x0, z1 - z0, fill=False, ec="#444444", lw=0.8))
    for x, spur in ((xv, SPUR_VORNE), (xh, SPUR_HINTEN)):
        for s in (1, -1):
            ax.add_patch(Rectangle((x - rr, s * spur / 2.0 - RAD_BREITE / 2.0), 2 * rr, RAD_BREITE,
                                   fill=False, ls="--", color="#999999"))
    ax.set_aspect("equal")
    ax.set_xlim(xh - 1100, xv + 900)
    ax.set_ylim(-1000, 1000)
    ax.set_title("Draufsicht: x = X, y = Z")
    ax.grid(True, alpha=0.25)
    fig.tight_layout()
    os.makedirs(os.path.dirname(pfad) or ".", exist_ok=True)
    fig.savefig(pfad, dpi=95)
    print("Vorschau gespeichert:", pfad)


def bau_karosserie():
    E = ka_elemente()
    print("Teil 05a Karosserie: Radstand %.0f, Wannenbreite %.0f, Haube %.0f, Kuehler %.0f mm" %
          (RADSTAND, KA_BREITE, KA_HAUBE_B, KA_KUEHLER_B))
    P = ka_punkte()
    print("       Silhouette: Heck x = %+.0f (y %.0f), Haubenoberkante y = %.0f, Kuehlerschale oben y = %.0f, vorne x = %+.0f" %
          (P[0][0], P[0][1], P[12][1], P[14][1], P[-1][0]))
    sw = verbinde()
    model = neues_teil(sw)
    FG.update({"k": None, "s": None, "boxen": {}})
    for e in E:
        if e["z"] is None:
            schritt(e["name"], lambda e=e: fg_feature(model, e["name"], e["prims"], e["dicke"]))
        else:
            for suffix, seite in (("_R", 1), ("_L", -1)):
                schritt(e["name"] + suffix, lambda e=e, suffix=suffix, seite=seite: fg_feature(
                    model, e["name"] + suffix, e["prims"], e["dicke"], e["z"], seite))
    koerper = []
    try:
        koerper = list(model.GetBodies2(0, True) or [])
        print("       Anzahl Volumenkoerper: %d (Soll 1: alles ist miteinander verschmolzen)" % len(koerper))
    except Exception as e:
        print("       (Koerperliste nicht lesbar:", e, ")")

    def farben():
        for kb in koerper:
            koerper_faerben(kb, KA_FARBE)
    schritt("Farbe Karosserie", farben)

    def eigenschaften():
        cpm = model.Extension.CustomPropertyManager("")
        for k, v in {"Bezeichnung": "Karosserie-Rohbau Mercedes-Benz 500 K Spezial-Roadster (Wanne, Heck, Haube, Kuehler)",
                     "Radstand": "%.0f mm" % RADSTAND, "Laenge": "%.0f mm" % LAENGE,
                     "Quelle": "Silhouette aus Seitenfoto, Einheit Reifendurchmesser",
                     "Koordinaten": "Fahrzeugkoordinaten wie Teil 01: Ursprung Mitte Radstand auf Boden, +X vorne, +Y oben"}.items():
            cpm.Add3(k, 30, v, 0)
    schritt("Benutzerdefinierte Eigenschaften", eigenschaften)
    schritt("Isometrische Ansicht", lambda: model.ShowNamedView2("*Isometrisch", 7))
    schritt("Zoom", lambda: model.ViewZoomtofit2())

    def masse():
        mp = massprop(model)
        print("       Volumen gesamt: %.0f cm3" % (mp.Volume * 1e6))
        bx = model.GetPartBox(True)
        print("       Teilbox roh (mm): %s" % ", ".join("%.1f" % (v / mm) for v in bx))
        print("       Erwartet (Box roh): quer +/-%.0f, X %.0f ... %.0f, Hoehe %.0f ... %.0f" %
              (KA_BREITE / 2.0, P[0][0], P[-1][0] if False else P[15][0], KA_BODEN_Y, max(p[1] for p in P)))
    schritt("Volumen und Box", masse)
    schritt("Speichern", lambda: speichern_unter(model, os.path.join(TEILE, "Teil05a_Karosserie.SLDPRT")))
    print("       Hinweis: Versatzebenen 'Ebene_...' im Baum bei Bedarf ausblenden (Ansicht, Ausblenden/Einblenden, Ebenen).")
    print("Fertig.")


# ============================================================================================
# Teil 05b: Kotfluegel vorne und hinten mit Radausschnitt und Trittbretter (je Seite ein Koerper).
# Seitenprofil: Skizze auf Ebene vorne, als Paar bei +/- z extrudiert (wie Teil 03). Radausschnitt = Halbkreis um die
# Radachse mit Radius Reifenradius + 45 mm. Die Kotfluegel ragen 10 mm in die Haube bzw. das Heck von Teil 05a
# hinein (bei der Montage entstehen daraus keine Luecken). Dieses Teil hat 2 Koerper (rechts, links).
# ============================================================================================
KF_SPIEL = 45.0              # Spiel zwischen Reifen und Ausschnitt
KF_V_Z0, KF_V_Z1 = 370.0, 900.0     # vorne: von der Haubenflanke bis ueber die Reifenaussenseite (Reifen bis 857)
KF_H_Z0, KF_H_Z1 = 640.0, 900.0     # hinten: ab Heckwand (650) bis ueber die Reifenaussenseite


def _kf_bogen(xm, ym, r, w0, w1, n=14):
    """Punkte auf dem Halbkreis um (xm, ym) von Winkel w0 nach w1 (Grad)."""
    import math
    return [(xm + r * math.cos(math.radians(w0 + (w1 - w0) * i / float(n))),
             ym + r * math.sin(math.radians(w0 + (w1 - w0) * i / float(n)))) for i in range(n + 1)]


def kf_elemente():
    xv, xh = RADSTAND / 2.0, -RADSTAND / 2.0
    yc = RAD_AUSSEN_D / 2.0
    ra = RAD_AUSSEN_D / 2.0 + KF_SPIEL
    P = ka_punkte()
    yb = 300.0
    # vorne: Profil gegen den Uhrzeigersinn, Radbogen von hinten ueber den Scheitel nach vorne (180 -> 0 Grad)
    bog_v = _kf_bogen(xv, yc, ra, 180.0, 0.0)
    vorn = [(250.0, yb), (bog_v[0][0], yb)] + bog_v + [(bog_v[-1][0] + 40.0, yc + 70.0), (P[-1][0] - 30.0, P[-1][1] - 100.0),
            (P[-2][0], P[-2][1]), (P[-3][0], P[-3][1]), (P[-4][0], P[-4][1]), (P[-5][0], P[-5][1]), (P[-6][0], P[-6][1]),
            (P[-7][0], P[-7][1]), (P[-7][0] - 90.0, P[-7][1]),
            (xv - 800.0, 1000.0), (xv - 1230.0, 940.0), (xv - 1480.0, 760.0), (250.0, 500.0)]
    # hinten
    bog_h = _kf_bogen(xh, yc, ra, 0.0, 180.0)           # von vorne (x gross) ueber den Scheitel nach hinten
    hint = [(-1100.0, yb), (bog_h[0][0], yb)] + bog_h + [(bog_h[-1][0] - 30.0, yc + 55.0), (P[0][0] + 40.0, P[0][1] - 20.0),
            (P[2][0] + 40.0, 960.0), (xh + 200.0, 985.0), (xh + 600.0, 985.0), (xh + 800.0, 930.0), (-1100.0, 700.0)]
    E = []

    def add(name, prims, dicke, z=None, gruppe="Kotfluegel"):
        E.append({"name": name, "prims": prims, "dicke": dicke, "z": z, "gruppe": gruppe})
    add("Kotfluegel_vorne", _ka_poly(vorn), KF_V_Z1 - KF_V_Z0, 0.5 * (KF_V_Z0 + KF_V_Z1))
    add("Kotfluegel_hinten", _ka_poly(hint), KF_H_Z1 - KF_H_Z0, 0.5 * (KF_H_Z0 + KF_H_Z1))
    add("Trittbrett", [("rect", -1180.0, 230.0, 400.0, 320.0)], KF_H_Z1 - KF_H_Z0, 0.5 * (KF_H_Z0 + KF_H_Z1))
    return E


def bau_aus_elementen(E, kopf, datei, bezeichnung, soll_koerper, farbe, erwartet):
    """Gemeinsamer Ablauf wie Teil 03/05a: Features nacheinander, Koerper zaehlen, faerben, Eigenschaften, speichern."""
    print(kopf)
    sw = verbinde()
    model = neues_teil(sw)
    FG.update({"k": None, "s": None, "boxen": {}})
    def feature_faerben(ext, fb):
        if ext is None or not fb:
            return
        n = 0
        for fc in (feature_faces(ext) or []):
            dsp(fc).MaterialPropertyValues = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, fb)
            n += 1
        print("       %s: %d Flaechen gefaerbt" % (getattr(ext, "Name", "?"), n))
    for e in E:
        if e["z"] is None:
            ext = schritt(e["name"], lambda e=e: fg_feature(model, e["name"], e["prims"], e["dicke"]))
            feature_faerben(ext, e.get("farbe"))
        else:
            for suffix, seite in (("_R", 1), ("_L", -1)):
                ext = schritt(e["name"] + suffix, lambda e=e, suffix=suffix, seite=seite: fg_feature(
                    model, e["name"] + suffix, e["prims"], e["dicke"], e["z"], seite))
                feature_faerben(ext, e.get("farbe"))
    koerper = []
    try:
        koerper = list(model.GetBodies2(0, True) or [])
        print("       Anzahl Volumenkoerper: %d (Soll %d)" % (len(koerper), soll_koerper))
    except Exception as ex:
        print("       (Koerperliste nicht lesbar:", ex, ")")

    def farben():
        for kb in koerper:
            koerper_faerben(kb, farbe)
    if farbe:
        schritt("Farbe", farben)
    else:
        print("       Farben je Feature (siehe oben)")

    def eigenschaften():
        cpm = model.Extension.CustomPropertyManager("")
        for k, v in {"Bezeichnung": bezeichnung, "Radstand": "%.0f mm" % RADSTAND, "Laenge": "%.0f mm" % LAENGE,
                     "Koordinaten": "Fahrzeugkoordinaten wie Teil 01: Ursprung Mitte Radstand auf Boden, +X vorne, +Y oben"}.items():
            cpm.Add3(k, 30, v, 0)
    schritt("Benutzerdefinierte Eigenschaften", eigenschaften)
    schritt("Isometrische Ansicht", lambda: model.ShowNamedView2("*Isometrisch", 7))
    schritt("Zoom", lambda: model.ViewZoomtofit2())

    def masse():
        mp = massprop(model)
        print("       Volumen gesamt: %.0f cm3" % (mp.Volume * 1e6))
        bx = model.GetPartBox(True)
        print("       Teilbox roh (mm): %s" % ", ".join("%.1f" % (v / mm) for v in bx))
        print("       Erwartet (Box roh): %s" % erwartet)
    schritt("Volumen und Box", masse)
    schritt("Speichern", lambda: speichern_unter(model, os.path.join(TEILE, datei)))
    print("       Hinweis: Versatzebenen 'Ebene_...' im Baum bei Bedarf ausblenden (Ansicht, Ausblenden/Einblenden, Ebenen).")
    print("Fertig.")


def bau_kotfluegel():
    E = kf_elemente()
    xv = RADSTAND / 2.0
    bau_aus_elementen(
        E, "Teil 05b Kotfluegel: Radstand %.0f, Radausschnitt R = %.0f mm, vorne z = %.0f ... %.0f, hinten z = %.0f ... %.0f" %
        (RADSTAND, RAD_AUSSEN_D / 2.0 + KF_SPIEL, KF_V_Z0, KF_V_Z1, KF_H_Z0, KF_H_Z1),
        "Teil05b_Kotfluegel.SLDPRT", "Kotfluegel und Trittbretter Mercedes-Benz 500 K (vorne, hinten, Trittbrett)",
        2, KA_FARBE, "quer +/-%.0f, X ca. %.0f ... %.0f" % (KF_V_Z1, -RADSTAND / 2.0 - 900.0, xv + 560.0))


# ============================================================================================
# Teil 05c: zwei Reserveraeder in den vorderen Kotfluegeln (Seitenmontage, je Seite ein Koerper).
# Rad: Reifen (schwarz), Weisswand, Felge und Nabe (Chrom) als gestapelte Scheiben mit gleicher Achse (quer).
# Jedes Rad ragt 40 mm ueber die Kotfluegelflanke (z = 900) hinaus; die Mulde im Kotfluegel folgt in Teil 07.
# ============================================================================================
RR_X, RR_Y = 1000.0, 620.0          # Radmitte (Seitenansicht), hinter dem vorderen Radlauf
RR_ZA = 940.0                       # aeussere Radflaeche
RR_BREITE = RAD_BREITE              # 180
RR_Z = RR_ZA - RR_BREITE / 2.0      # Radmitte quer = 850
FARBE_REIFEN = (0.07, 0.07, 0.07, 0.5, 0.6, 0.15, 0.2, 0.0, 0.0)
FARBE_WEISS = (0.93, 0.92, 0.87, 0.5, 0.7, 0.2, 0.2, 0.0, 0.0)
FARBE_CHROM = (0.86, 0.87, 0.89, 0.5, 0.8, 0.9, 0.1, 0.0, 0.0)


def rr_elemente():
    r = RAD_AUSSEN_D / 2.0
    E = []

    def add(name, radius, dicke, farbe):
        E.append({"name": name, "prims": [("circle", RR_X, RR_Y, radius)], "dicke": dicke, "z": RR_Z,
                  "gruppe": "Reserverad", "farbe": farbe})
    add("Reserve_Reifen", r, RR_BREITE, FARBE_REIFEN)
    add("Reserve_Weisswand", r - 45.0, RR_BREITE + 1.0, FARBE_WEISS)
    add("Reserve_Felge", FELGE_D / 2.0, RR_BREITE + 6.0, FARBE_CHROM)
    add("Reserve_Nabe", 70.0, RR_BREITE + 22.0, FARBE_CHROM)
    return E


def bau_reserveraeder():
    E = rr_elemente()
    bau_aus_elementen(
        E, "Teil 05c Reserveraeder: Mitte x = %.0f, y = %.0f, Radius %.0f mm, quer z = +/-%.0f (Breite %.0f)" %
        (RR_X, RR_Y, RAD_AUSSEN_D / 2.0, RR_Z, RR_BREITE),
        "Teil05c_Reserveraeder.SLDPRT", "Reserveraeder Mercedes-Benz 500 K (Seitenmontage vorne, Reifen, Weisswand, Felge)",
        2, None, "quer +/-%.0f, X %.0f ... %.0f, Hoehe %.0f ... %.0f" %
        (RR_ZA + 11.0, RR_X - RAD_AUSSEN_D / 2.0, RR_X + RAD_AUSSEN_D / 2.0, RR_Y - RAD_AUSSEN_D / 2.0, RR_Y + RAD_AUSSEN_D / 2.0))


# ============================================================================================
# Teil 05d: Windschutzscheibe (Chromrahmen, getoentes Glas), Tueren mit Chromgriffen, Chrom-Zierleiste an der Guertellinie
# und Aussenspiegel (Stiel + runder Spiegelkopf). Alle Masse wie die Karosserie 05a (gleiche Koordinaten, Einbau bei 0/0/0).
# Seitenprofile: Skizze auf Ebene vorne, mittig extrudiert (Paar bei +/- z); Spiegelkoepfe: Kreise auf Versatzebenen von Ebene rechts.
# ============================================================================================
SC_Y0 = 1334.0                # Unterkante der Rahmenholme (2 mm in der Spritzwand von 05a)
SC_Y1 = 1580.0                # Oberkante Windschutzscheibe (= HOEHE)
SC_NEIGUNG = 0.2745           # Rueckneigung: x-Verschiebung je mm Hoehe (ca. 15 Grad)
SC_TIEFE = 28.0               # Rahmentiefe in Fahrtrichtung
SC_HOLM_Z = 585.0             # Mitte der Seitenholme (quer)
SC_HOLM_B = 36.0              # Holmbreite quer
SC_GLAS_T = 6.0               # Glasdicke
TU_X_HINTEN, TU_X_VORN = -770.0, 30.0            # hintere / vordere Tuerkante (gegenlaeufige Tuer: Scharnier hinten, Griff vorn)
TU_GRIFF_X0, TU_GRIFF_X1 = TU_X_VORN - 150.0, TU_X_VORN - 70.0      # Griff 70 mm hinter der Vorderkante
TU_SCHARNIER_Y = (430.0, 780.0, 1090.0)          # Hoehen der drei Scharniere an der hinteren Tuerkante
FARBE_GLAS = (0.62, 0.78, 0.86, 0.5, 0.3, 0.9, 0.3, 0.7, 0.0)           # Transparenz 0.7
FARBE_SPIEGEL = (0.82, 0.86, 0.90, 0.5, 0.4, 1.0, 0.05, 0.0, 0.0)
FARBE_LEDER = (0.62, 0.31, 0.14, 0.5, 0.7, 0.35, 0.35, 0.0, 0.0)         # cognacfarbenes Leder (wie im Foto)
FARBE_TEPPICH_HELL = (0.76, 0.68, 0.52, 0.5, 0.9, 0.05, 0.1, 0.0, 0.0)    # heller Teppichboden (beige)
FARBE_HOLZ = (0.33, 0.17, 0.08, 0.5, 0.6, 0.5, 0.45, 0.0, 0.0)          # Armaturenbrett (Edelholz)
FARBE_TEPPICH = (0.20, 0.11, 0.07, 0.5, 0.9, 0.05, 0.1, 0.0, 0.0)
FARBE_ELFENBEIN = (0.90, 0.86, 0.74, 0.5, 0.7, 0.3, 0.3, 0.0, 0.0)
FARBE_ZIFFERBLATT = (0.95, 0.94, 0.88, 0.5, 0.7, 0.2, 0.2, 0.0, 0.0)
FARBE_ZEIGER = (0.75, 0.05, 0.05, 0.5, 0.7, 0.2, 0.2, 0.0, 0.0)
FARBE_DUNKEL = (0.05, 0.05, 0.05, 0.5, 0.6, 0.3, 0.3, 0.0, 0.0)


def sc_elemente():
    """Seitenprofil-Elemente (E) und Kreis-Elemente auf Ebene rechts (R) fuer Teil 05d."""
    P = ka_punkte()
    xr0 = P[11][0] - 8.0 - SC_TIEFE
    x9, y9 = P[9]
    x10, y10 = P[10]

    def xr(y):
        return xr0 - (y - SC_Y0) * SC_NEIGUNG

    def wand(x):
        return y9 + (y10 - y9) * (x - x9) / (x10 - x9)

    def band(ya, yb, vers=0.0, t=SC_TIEFE):
        return _ka_poly([(xr(ya) + vers, ya), (xr(ya) + vers + t, ya), (xr(yb) + vers + t, yb), (xr(yb) + vers, yb)])
    zw = KA_BREITE / 2.0                                  # Aussenflaeche der Kabinenwand
    E = []

    def add(name, prims, dicke, z=None, farbe=None, seite=None):
        E.append({"name": name, "prims": prims, "dicke": dicke, "z": z, "gruppe": "Scheibe/Tuer", "farbe": farbe, "seite": seite})
    add("Tuer", _ka_poly([(-770.0, 340.0), (30.0, 340.0), (30.0, wand(30.0) - 26.0), (-770.0, wand(-770.0) - 26.0)]),
        8.0, zw, KA_FARBE)
    add("Zierleiste", _ka_poly([(-1140.0, wand(-1140.0) - 18.0), (100.0, wand(100.0) - 18.0), (100.0, wand(100.0) + 3.0),
                                 (-1140.0, wand(-1140.0) + 3.0)]), 10.0, zw + 1.0, FARBE_CHROM)
    # Tueren wie beim Rolls-Royce hinten angeschlagen (gegenlaeufig): Scharniere an der hinteren Tuerkante (x = -770),
    # Griff an der vorderen Kante (x = 30). Die Tuer schwingt also mit der Vorderkante nach aussen/hinten auf.
    add("Tuergriff", [("rect", TU_GRIFF_X0, 1100.0, TU_GRIFF_X1, 1118.0)], 12.0, zw + 8.0, FARBE_CHROM)
    add("Tuerscharniere", [("rect", TU_X_HINTEN - 22.0, yh - 32.0, TU_X_HINTEN + 22.0, yh + 32.0) for yh in TU_SCHARNIER_Y],
        16.0, zw + 4.0, FARBE_CHROM)
    add("Scheibenholm", band(SC_Y0, SC_Y1), SC_HOLM_B, SC_HOLM_Z, FARBE_CHROM)
    add("Scheibenrahmen_unten", band(SC_Y0, SC_Y0 + 28.0), 2.0 * SC_HOLM_Z, None, FARBE_CHROM)
    add("Scheibenrahmen_oben", band(SC_Y1 - 28.0, SC_Y1), 2.0 * SC_HOLM_Z, None, FARBE_CHROM)
    add("Scheibe", band(SC_Y0 + 22.0, SC_Y1 - 20.0, 11.0, SC_GLAS_T), 2.0 * (SC_HOLM_Z - SC_HOLM_B / 2.0 + 4.0), None, FARBE_GLAS)
    ys = 1470.0
    add("Spiegelarm", [("rect", xr(ys) + 6.0, ys - 7.0, xr(ys) + 22.0, ys + 7.0)], 105.0, 652.0, FARBE_CHROM)
    R = []
    xk = xr(ys) + 14.0
    for sn, lat in (("R", 740.0), ("L", -740.0)):
        R.append({"name": "Spiegel_Kopf_" + sn, "prims": [("circle", lat, ys, 55.0)], "dicke": 30.0, "xc": xk, "farbe": FARBE_CHROM})
        R.append({"name": "Spiegel_Glas_" + sn, "prims": [("circle", lat, ys, 47.0)], "dicke": 6.0, "xc": xk - 14.0, "farbe": FARBE_SPIEGEL})
    return E, R


def _zeiger(lat, y, r, winkel_grad, breite=3.0):
    import math
    w = math.radians(winkel_grad)
    dx, dy = math.cos(w), math.sin(w)
    nx, ny = -dy, dx
    L = 0.82 * r
    p = [(lat + nx * breite / 2.0, y + ny * breite / 2.0), (lat + dx * L + nx * breite / 4.0, y + dy * L + ny * breite / 4.0),
         (lat + dx * L - nx * breite / 4.0, y + dy * L - ny * breite / 4.0), (lat - nx * breite / 2.0, y - ny * breite / 2.0)]
    return [("line", p[i][0], p[i][1], p[(i + 1) % 4][0], p[(i + 1) % 4][1]) for i in range(4)]


# ============================================================================================
# Teil 06: Innenraum - zwei Einzelsitze (braunes Leder), Teppich, Armaturenbrett mit Instrumenten (Tacho, Drehzahlmesser,
# 4 kleine Anzeigen), Lenksaeule und Lenkrad (Linkslenker), Pedale, Schalthebel, Handbremshebel.
# Fahrerseite links (z negativ). Lenkrad senkrecht (die Neigung folgt spaeter in Teil 07).
# ============================================================================================
IN_LENK_LAT, IN_LENK_Y, IN_LENK_X = -290.0, 880.0, -250.0
IN_INSTR = [(-400.0, 960.0, 62.0, 225.0), (-180.0, 960.0, 62.0, 100.0), (60.0, 960.0, 34.0, 70.0), (160.0, 960.0, 34.0, 120.0),
            (260.0, 960.0, 34.0, 150.0), (360.0, 960.0, 34.0, 95.0)]       # quer, Hoehe, Radius, Zeigerwinkel


IN_BODEN = 432.0                 # Oberkante Teppich: ueber den Rahmentraegern (Teil 03: Hoehe 250..420), die sonst durch den Boden stechen
SI_NEIG = 50.0 / 540.0           # Rueckneigung der Sitzlehne (x je mm Hoehe)


def _lehne_hinten(y):
    """x der Rueckseite der Sitzlehne bei Hoehe y (Neigung nach hinten)."""
    return -945.0 - (y - 500.0) * SI_NEIG


def in_elemente():
    E = []

    def add(name, prims, dicke, z=None, farbe=None, seite=None):
        E.append({"name": name, "prims": prims, "dicke": dicke, "z": z, "gruppe": "Innenraum", "farbe": farbe, "seite": seite})
    yb = IN_BODEN - 2.0                                      # 2 mm in den Teppich, damit die Koerper verschmelzen
    # Sitzpolster: Mittelteil flacher (Mulde), seitlich je ein hoeherer Wulst; vorn abgerundet
    add("Sitz_Polster", _ka_poly([(-930.0, yb), (-436.0, yb), (-426.0, 456.0), (-424.0, 486.0), (-434.0, 510.0), (-456.0, 526.0),
                                  (-500.0, 536.0), (-700.0, 552.0), (-930.0, 560.0)]), 520.0, 290.0, FARBE_LEDER)
    wulst = [(-930.0, yb), (-420.0, yb), (-408.0, 460.0), (-406.0, 495.0), (-418.0, 525.0), (-440.0, 548.0), (-490.0, 566.0),
             (-700.0, 590.0), (-930.0, 600.0)]
    add("Sitz_Wulst_innen", _ka_poly(wulst), 40.0, 50.0, FARBE_LEDER)
    add("Sitz_Wulst_aussen", _ka_poly(wulst), 40.0, 530.0, FARBE_LEDER)

    # Sitzlehne: leicht nach hinten geneigt, oben zur Rolle gerundet; seitlich hoehere Wangen
    def xr(y):
        return _lehne_hinten(y)

    def xf(y):
        return _lehne_hinten(y) + 60.0
    rolle = [(-935.0, 1040.0), (-939.0, 1055.0), (-950.0, 1066.0), (-965.0, 1070.0), (-980.0, 1066.0), (-991.0, 1055.0), (-995.0, 1040.0)]
    add("Sitzlehne", _ka_poly([(xr(500.0), 500.0), (xf(500.0), 500.0)] + rolle), 520.0, 290.0, FARBE_LEDER)
    wange = [(xr(500.0), 500.0), (xf(500.0) + 42.0, 500.0), (xf(700.0) + 42.0, 700.0), (xf(820.0) + 21.0, 820.0),
             (xf(940.0) + 4.0, 940.0), (xr(952.0), 952.0)]
    add("Lehne_Wange_innen", _ka_poly(wange), 40.0, 50.0, FARBE_LEDER)
    add("Lehne_Wange_aussen", _ka_poly(wange), 40.0, 530.0, FARBE_LEDER)
    add("Teppich", [("rect", -1100.0, 300.0, 30.0, IN_BODEN)], 1140.0, None, FARBE_TEPPICH_HELL)
    add("Spritzwand_Verkleidung", [("rect", -12.0, 306.0, 40.0, 700.0)], 1140.0, None, FARBE_TEPPICH)
    add("Armaturenbrett", _ka_poly([(-20.0, 700.0), (90.0, 700.0), (90.0, 1150.0), (-20.0, 1110.0)]), 1140.0, None, FARBE_HOLZ)
    add("Lenksaeule", _ka_poly([(-265.0, 858.0), (-265.0, 902.0), (-5.0, 822.0), (-5.0, 778.0)]), 44.0, -IN_LENK_LAT, FARBE_DUNKEL, -1)
    for i, zz in enumerate((370.0, 290.0, 140.0), 1):
        add("Pedal_%d" % i, _ka_poly([(-10.0, IN_BODEN + 8.0), (4.0, IN_BODEN + 8.0), (-62.0, IN_BODEN + 118.0), (-76.0, IN_BODEN + 118.0)]), 56.0, zz, FARBE_CHROM, -1)
    add("Schalthebel", _ka_poly([(-470.0, IN_BODEN - 2.0), (-440.0, IN_BODEN - 2.0), (-425.0, 640.0), (-455.0, 640.0)]), 20.0, None, FARBE_CHROM)
    add("Schaltknauf", [("circle", -440.0, 662.0, 26.0)], 36.0, None, FARBE_ELFENBEIN)
    add("Handbremshebel", _ka_poly([(-300.0, IN_BODEN - 2.0), (-282.0, IN_BODEN - 2.0), (-238.0, 540.0), (-256.0, 540.0)]), 16.0, None, FARBE_CHROM)
    add("Handbremsgriff", [("circle", -247.0, 556.0, 18.0)], 30.0, None, FARBE_DUNKEL)
    R = []
    lx, ly, lxc = IN_LENK_LAT, IN_LENK_Y, IN_LENK_X
    R.append({"name": "Lenkrad_Kranz", "prims": [("circle", lx, ly, 215.0), ("circle", lx, ly, 188.0)], "dicke": 30.0, "xc": lxc,
              "farbe": FARBE_ELFENBEIN})
    R.append({"name": "Lenkrad_Speiche_quer", "prims": [("rect", lx - 195.0, ly - 8.0, lx + 195.0, ly + 8.0)], "dicke": 14.0, "xc": lxc,
              "farbe": FARBE_ELFENBEIN})
    R.append({"name": "Lenkrad_Speiche_unten", "prims": [("rect", lx - 8.0, ly - 192.0, lx + 8.0, ly - 10.0)], "dicke": 14.0, "xc": lxc,
              "farbe": FARBE_ELFENBEIN})
    R.append({"name": "Lenkrad_Nabe", "prims": [("circle", lx, ly, 44.0)], "dicke": 46.0, "xc": lxc - 2.0, "farbe": FARBE_CHROM})
    R.append({"name": "Instr_Ring", "prims": [c for (q, h, r, w) in IN_INSTR for c in (("circle", q, h, r + 10.0), ("circle", q, h, r))],
              "dicke": 14.0, "xc": -26.0, "farbe": FARBE_CHROM})
    R.append({"name": "Instr_Zifferblatt", "prims": [("circle", q, h, r) for (q, h, r, w) in IN_INSTR], "dicke": 8.0, "xc": -22.0,
              "farbe": FARBE_ZIFFERBLATT})
    zg = []
    for (q, h, r, w) in IN_INSTR:
        zg += _zeiger(q, h, r, w)
    R.append({"name": "Instr_Zeiger", "prims": zg, "dicke": 4.0, "xc": -27.0, "farbe": FARBE_ZEIGER})
    for yn in (640.0, 780.0, 900.0):                           # waagrechte Polsternaehte auf der Lehne (beide Sitze)
        R.append({"name": "Lehne_Naht_%d" % int(yn), "prims": [("rect", 70.0, yn - 7.0, 510.0, yn + 7.0),
                                                              ("rect", -510.0, yn - 7.0, -70.0, yn + 7.0)],
                  "dicke": 8.0, "xc": _lehne_hinten(yn) + 62.0, "farbe": FARBE_LEDER})
    return E, R


def _prims_lat_bbox(prims):
    xs, ys = [], []
    for p in prims:
        if p[0] == "circle":
            xs += [p[1] - p[3], p[1] + p[3]]
            ys += [p[2] - p[3], p[2] + p[3]]
        elif p[0] == "rect":
            xs += [p[1], p[3]]
            ys += [p[2], p[4]]
        elif p[0] == "line":
            xs += [p[1], p[3]]
            ys += [p[2], p[4]]
    return min(xs), min(ys), max(xs), max(ys)


def rp_skizze(model, name, prims, dicke, xc):
    """Wie rp_feature, aber mit beliebigen Primitiven (Kreise, Rechtecke, Linien) in Fahrzeug-Quer/Hoehen-Koordinaten:
    Skizze auf Versatzebene von Ebene rechts bei X = xc, mittig um die Ebene extrudiert."""
    if RP["pos"] is None:
        raise RuntimeError("Rechtsebene nicht kalibriert")
    fm = model.FeatureManager
    sg = RP["sign"]
    v0 = volumen(model, True) or 0.0
    flag = RP["pos"] if xc >= 0 else (264 if RP["pos"] == 8 else 8)
    model.ClearSelection2(True)
    if not waehle_ebene(model, EBENE_RECHTS):
        raise RuntimeError("Ebene rechts nicht gefunden")
    pl = fm.InsertRefPlane(flag, abs(xc) * mm, 0, 0, 0, 0)
    if pl is None:
        raise RuntimeError("Versatzebene fuer %s nicht moeglich" % name)
    pl.Name = "Ebene_" + name
    sk = []
    for p in prims:
        if p[0] == "circle":
            sk.append(("circle", sg * p[1], p[2], p[3]))
        elif p[0] == "rect":
            sk.append(("rect", sg * p[1], p[2], sg * p[3], p[4]))
        elif p[0] == "line":
            sk.append(("line", sg * p[1], p[2], sg * p[3], p[4]))
        else:
            raise RuntimeError("Primitiv nicht unterstuetzt: %s" % p[0])
    skizze_zeichnen(model, "Skizze_" + name, ("Ebene_" + name,), sk)
    letzte_skizze_waehlen(model)
    ext = fm.FeatureExtrusion2(True, False, False, 6, 0, dicke * mm, 0, False, False, False, False, 0, 0,
                               False, False, False, False, True, True, True, 0, 0, False)
    if ext is None:
        _loesche_mit_folgen(model, pl)
        raise RuntimeError("Extrusion '%s' fehlgeschlagen" % name)
    schritt("Feature '%s' benennen" % name, lambda: setattr(ext, "Name", name))
    v1 = volumen(model)
    box = faces_box(feature_faces(ext))
    if box:
        l0, h0, l1, h1 = _prims_lat_bbox(prims)
        e0 = [min(l0, l1), xc - dicke / 2.0, h0, max(l0, l1), xc + dicke / 2.0, h1]
        ok = all(box[i] <= e0[i + 3] + 0.6 and box[i + 3] >= e0[i] - 0.6 for i in range(3))
        print("       %s: Box roh %s, %s" % (name, ", ".join("%.1f" % v for v in box),
                                            "Lage ok" if ok else "WARNUNG: Lage weicht ab, erwartet %s" % ", ".join("%.1f" % v for v in e0)))
    if v1 is not None:
        print("       %s: Volumen +%.0f cm3" % (name, (v1 - v0) / 1000.0))
    return ext


def bau_gemischt(E, R, kopf, datei, bezeichnung, erwartet):
    """Wie bau_aus_elementen, dazu optional Kreis-/Rechteck-Features auf Ebene rechts (R) und einseitige Paar-Elemente
    (Schluessel 'seite': -1 nur links, +1 nur rechts). Jedes Feature wird einzeln eingefaerbt (Schluessel 'farbe')."""
    print(kopf)
    sw = verbinde()
    model = neues_teil(sw)
    FG.update({"k": None, "s": None, "boxen": {}})
    RP.update({"pos": None, "sign": None})

    def faerben(ext, fb):
        if ext is None or not fb:
            return
        n = 0
        for fc in (feature_faces(ext) or []):
            dsp(fc).MaterialPropertyValues = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, fb)
            n += 1
        print("       %s: %d Flaechen gefaerbt" % (getattr(ext, "Name", "?"), n))
    for e in E:
        if e["z"] is None:
            ext = schritt(e["name"], lambda e=e: fg_feature(model, e["name"], e["prims"], e["dicke"]))
            faerben(ext, e.get("farbe"))
        else:
            seiten = (("_R", 1), ("_L", -1))
            if e.get("seite"):
                seiten = tuple(s for s in seiten if s[1] == e["seite"])
            for suffix, seite in seiten:
                ext = schritt(e["name"] + suffix, lambda e=e, suffix=suffix, seite=seite: fg_feature(
                    model, e["name"] + suffix, e["prims"], e["dicke"], e["z"], seite))
                faerben(ext, e.get("farbe"))
    if R:
        schritt("Kalibrierung Ebene rechts", lambda: rp_kalibrieren(model))
        for r in R:
            ext = schritt(r["name"], lambda r=r: rp_skizze(model, r["name"], r["prims"], r["dicke"], r["xc"]))
            faerben(ext, r.get("farbe"))
    try:
        koerper = list(model.GetBodies2(0, True) or [])
        print("       Anzahl Volumenkoerper: %d" % len(koerper))
    except Exception as ex:
        print("       (Koerperliste nicht lesbar:", ex, ")")

    def eigenschaften():
        cpm = model.Extension.CustomPropertyManager("")
        for k, v in {"Bezeichnung": bezeichnung, "Radstand": "%.0f mm" % RADSTAND, "Laenge": "%.0f mm" % LAENGE,
                     "Koordinaten": "Fahrzeugkoordinaten wie Teil 01: Ursprung Mitte Radstand auf Boden, +X vorne, +Y oben"}.items():
            cpm.Add3(k, 30, v, 0)
    schritt("Benutzerdefinierte Eigenschaften", eigenschaften)
    schritt("Isometrische Ansicht", lambda: model.ShowNamedView2("*Isometrisch", 7))
    schritt("Zoom", lambda: model.ViewZoomtofit2())

    def masse():
        mp = massprop(model)
        print("       Volumen gesamt: %.0f cm3" % (mp.Volume * 1e6))
        bx = model.GetPartBox(True)
        print("       Teilbox roh (mm): %s" % ", ".join("%.1f" % (v / mm) for v in bx))
        print("       Erwartet (Box roh): %s" % erwartet)
    schritt("Volumen und Box", masse)
    schritt("Speichern", lambda: speichern_unter(model, os.path.join(TEILE, datei)))
    print("       Hinweis: Versatzebenen 'Ebene_...' im Baum bei Bedarf ausblenden (Ansicht, Ausblenden/Einblenden, Ebenen).")
    print("Fertig.")


def bau_scheibe():
    E, R = sc_elemente()
    bau_gemischt(E, R, "Teil 05d Scheibe und Tueren: Windschutzscheibe y %.0f ... %.0f, Holme z = +/-%.0f, Tueren an der Kabinenwand (z = +/-%.0f), Spiegel z = +/-740" %
                 (SC_Y0, SC_Y1, SC_HOLM_Z, KA_BREITE / 2.0),
                 "Teil05d_Scheibe_Tueren.SLDPRT", "Windschutzscheibe, Tueren, Zierleiste und Spiegel Mercedes-Benz 500 K",
                 "quer +/-%.0f ... 795, Hoehe %.0f ... %.0f" % (KA_BREITE / 2.0 + 14.0, 340.0, SC_Y1))


def bau_innenraum():
    E, R = in_elemente()
    bau_gemischt(E, R, "Teil 06 Innenraum: 2 Sitze (z = +/-290), Lenkrad links (z = %.0f, x = %.0f, y = %.0f), Armaturenbrett mit %d Anzeigen" %
                 (IN_LENK_LAT, IN_LENK_X, IN_LENK_Y, len(IN_INSTR)),
                 "Teil06_Innenraum.SLDPRT", "Innenraum Mercedes-Benz 500 K (Sitze, Armaturenbrett, Instrumente, Lenkrad, Pedale, Hebel)",
                 "quer +/-570, X -995 ... 90, Hoehe 300 ... 1150")


# ============================================================================================
# Teil 07a: Scheinwerfer und Stossstangen (alles Chrom, Lampenglas leicht gelb).
# Scheinwerfer: zwei runde Lampen (Gehaeuse, Chromring, gewoelbtes Glas, Reflektorkappe) auf je einem Stiel oben auf dem
# vorderen Kotfluegel. Stossstangen: vorn und hinten je zwei Blaetter (oben/unten) mit Stegen, Endkappen und zwei Haltern
# zum Rahmen. Alle Masse in Fahrzeugkoordinaten wie Teil 05a/05b, Einbau ueber die Teilbox-Mitte (siehe bau_baugruppe).
# ============================================================================================
LI_Z = 580.0                   # Lampenmitte quer (auf dem vorderen Kotfluegel z = 370 ... 900, neben dem Kuehler)
LI_Y = 1150.0                  # Lampenmitte, Hoehe (Kotfluegeloberkante dort ca. 1010)
LI_R_GEH, LI_R_RING_A, LI_R_RING_I, LI_R_GLAS = 100.0, 113.0, 94.0, 96.0
LI_DX = 1650.0 - 2130.0        # Verschiebung gegenueber der ersten Fassung (Lampen vom Kotfluegelende neben den Kuehler)
LI_X_GEH = (2060.0 + LI_DX, 2200.0 + LI_DX)    # Gehaeuse von ... bis (Achse = X)
LI_X_RING = (2188.0 + LI_DX, 2222.0 + LI_DX)
LI_X_GLAS = (2186.0 + LI_DX, 2230.0 + LI_DX)
LI_X_KAPPE = (2222.0 + LI_DX, 2236.0 + LI_DX)
SV_X, SH_X = 2405.0, -2735.0   # Mitte der Stossstangenblaetter (vorn / hinten), Tiefe 20 mm
SV_HALB, SH_HALB = 760.0, 690.0   # halbe Blattbreite
SB_OBEN, SB_UNTEN = (455.0, 515.0), (375.0, 435.0)
FARBE_LAMPENGLAS = (0.97, 0.95, 0.80, 0.5, 0.3, 0.9, 0.2, 0.35, 0.0)


def d07_elemente():
    """Seitenprofil-Paare (E, fg_feature) und Elemente auf Ebene rechts (R, rp_skizze) fuer Teil 07a."""
    E, R = [], []

    def add(name, prims, dicke, z, farbe=FARBE_CHROM):
        E.append({"name": name, "prims": prims, "dicke": dicke, "z": z, "gruppe": "Beleuchtung/Stossstange", "farbe": farbe,
                  "seite": None})

    def rad(name, prims, dicke, xc, farbe=FARBE_CHROM):
        R.append({"name": name, "prims": prims, "dicke": dicke, "xc": xc, "farbe": farbe})
    # Halter und Endkappen (zuerst ein Paar: eicht die Querachse)
    add("Stoss_V_Halter", [("rect", 2300.0, 385.0, 2402.0, 465.0)], 40.0, 330.0)
    add("Stoss_V_Kappe", _ka_poly([(2415.0, 375.0), (2415.0, 515.0), (2365.0, 495.0), (2365.0, 395.0)]), 14.0, SV_HALB + 3.0)
    add("Stoss_H_Halter", [("rect", -2745.0, 385.0, -2500.0, 465.0)], 40.0, 330.0)
    add("Stoss_H_Kappe", _ka_poly([(-2745.0, 375.0), (-2745.0, 515.0), (-2695.0, 495.0), (-2695.0, 395.0)]), 14.0, SH_HALB + 3.0)
    xl = 0.5 * (LI_X_GEH[0] + LI_X_GEH[1])
    add("Lampenstiel", [("rect", xl - 18.0, 985.0, xl + 18.0, LI_Y - LI_R_GEH + 15.0)], 36.0, LI_Z)     # reicht 15 mm ins Gehaeuse
    # Scheinwerfer (beide Seiten je Feature)
    zz = (LI_Z, -LI_Z)
    rad("Lampe_Gehaeuse", [("circle", q, LI_Y, LI_R_GEH) for q in zz], LI_X_GEH[1] - LI_X_GEH[0], 0.5 * sum(LI_X_GEH))
    rad("Lampe_Ring", [("circle", q, LI_Y, r) for q in zz for r in (LI_R_RING_A, LI_R_RING_I)],
        LI_X_RING[1] - LI_X_RING[0], 0.5 * sum(LI_X_RING))
    rad("Lampe_Glas", [("circle", q, LI_Y, LI_R_GLAS) for q in zz], LI_X_GLAS[1] - LI_X_GLAS[0], 0.5 * sum(LI_X_GLAS),
        FARBE_LAMPENGLAS)
    rad("Lampe_Kappe", [("circle", q, LI_Y, 30.0) for q in zz], LI_X_KAPPE[1] - LI_X_KAPPE[0], 0.5 * sum(LI_X_KAPPE))
    # Stossstangen: zwei Blaetter und Stege (2 mm Ueberlappung, damit alles zu einem Koerper verschmilzt)
    for tag, xm, hb, steg in (("V", SV_X, SV_HALB, 290.0), ("H", SH_X, SH_HALB, 250.0)):
        rad("Stoss_%s_Blatt_oben" % tag, [("rect", -hb, SB_OBEN[0], hb, SB_OBEN[1])], 20.0, xm)
        rad("Stoss_%s_Blatt_unten" % tag, [("rect", -hb, SB_UNTEN[0], hb, SB_UNTEN[1])], 20.0, xm)
        rad("Stoss_%s_Stege" % tag, [("rect", sg * steg - 18.0, SB_UNTEN[1] - 2.0, sg * steg + 18.0, SB_OBEN[0] + 2.0) for sg in (1, -1)],
            20.0, xm)
    return E, R


def d07_vorschau(pfad, E=None, R=None, titel="Teil 07a", fenster=None):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Circle, Rectangle, Polygon
    if E is None:
        E, R = d07_elemente()
    rr = RAD_AUSSEN_D / 2.0
    xv, xh = RADSTAND / 2.0, -RADSTAND / 2.0
    fig, axs = plt.subplots(3, 1, figsize=(13, 15))
    hint = ka_elemente() + kf_elemente()
    ax = axs[0]
    for x in (xv, xh):
        ax.add_patch(Circle((x, rr), rr, fill=False, ls="--", color="#999999", lw=1))
    ax.axhline(0, color="#555555", lw=1)
    for e in hint:
        pts = [(p[1], p[2]) for p in e["prims"] if p[0] == "line"]
        if pts:
            ax.add_patch(Polygon(pts, closed=True, fill=True, alpha=0.15, color="#888888"))
    for e in E:
        pts = [(p[1], p[2]) for p in e["prims"] if p[0] == "line"]
        if pts:
            ax.add_patch(Polygon(pts, closed=True, fill=True, alpha=0.7, color="#3b7dd8"))
        for p in e["prims"]:
            if p[0] == "rect":
                ax.add_patch(Rectangle((p[1], p[2]), p[3] - p[1], p[4] - p[2], fill=True, alpha=0.7, color="#3b7dd8"))
    for r in R:
        for p in r["prims"]:
            if p[0] == "circle":
                ax.add_patch(Rectangle((r["xc"] - r["dicke"] / 2.0, p[2] - p[3]), r["dicke"], 2 * p[3], fill=True, alpha=0.5, color="#d85a3b"))
            elif p[0] == "rect":
                ax.add_patch(Rectangle((r["xc"] - r["dicke"] / 2.0, p[2]), r["dicke"], p[4] - p[2], fill=True, alpha=0.7, color="#d85a3b"))
        ln = [q for q in r["prims"] if q[0] == "line"]
        if ln:
            ys = [q[2] for q in ln] + [q[4] for q in ln]
            ax.add_patch(Rectangle((r["xc"] - r["dicke"] / 2.0, min(ys)), r["dicke"], max(ys) - min(ys), fill=True, alpha=0.4, color="#d85a3b"))
    ax.set_aspect("equal")
    ax.set_xlim(xh - 1100, xv + 900)
    ax.set_ylim(-60, 1700)
    ax.set_title("%s Seitenansicht (Front nach rechts): blau = Seitenprofile, rot = Elemente auf Ebene rechts" % titel)
    ax.grid(True, alpha=0.25)
    ax = axs[1]            # Vorderansicht (quer, Hoehe)
    for e in hint:
        if e["z"] is None:
            continue
        x0, y0, x1, y1 = _prims_bbox(e["prims"])
        for sg in (1, -1):
            ax.add_patch(Rectangle((sg * e["z"] - e["dicke"] / 2.0, y0), e["dicke"], y1 - y0, fill=True, alpha=0.12, color="#888888"))
    for e in E:
        x0, y0, x1, y1 = _prims_bbox(e["prims"])
        for sg in (1, -1):
            ax.add_patch(Rectangle((sg * e["z"] - e["dicke"] / 2.0, y0), e["dicke"], y1 - y0, fill=True, alpha=0.7, color="#3b7dd8"))
    for r in R:
        for p in r["prims"]:
            if p[0] == "circle":
                ax.add_patch(Circle((p[1], p[2]), p[3], fill=True, alpha=0.3, ec="#d85a3b", color="#d85a3b"))
            elif p[0] == "rect":
                ax.add_patch(Rectangle((p[1], p[2]), p[3] - p[1], p[4] - p[2], fill=True, alpha=0.6, color="#d85a3b"))
        ln = [(p[1], p[2]) for p in r["prims"] if p[0] == "line"]
        if ln:
            ax.plot([q[0] for q in ln] + [ln[0][0]], [q[1] for q in ln] + [ln[0][1]], color="#d85a3b", lw=1.2)
    ax.set_aspect("equal")
    ax.set_xlim(*(fenster[:2] if fenster else (-1000, 1000)))
    ax.set_ylim(*(fenster[2:] if fenster else (-60, 1700)))
    ax.set_title("Vorder-/Hinteransicht: x = quer, y = Hoehe")
    ax.grid(True, alpha=0.25)
    ax = axs[2]            # Draufsicht (X, quer)
    for e in hint:
        x0, y0, x1, y1 = _prims_bbox(e["prims"])
        zs = [(-e["dicke"] / 2.0, e["dicke"] / 2.0)] if e["z"] is None else \
            [(e["z"] - e["dicke"] / 2.0, e["z"] + e["dicke"] / 2.0), (-e["z"] - e["dicke"] / 2.0, -e["z"] + e["dicke"] / 2.0)]
        for z0, z1 in zs:
            ax.add_patch(Rectangle((x0, z0), x1 - x0, z1 - z0, fill=True, alpha=0.12, color="#888888"))
    for e in E:
        x0, y0, x1, y1 = _prims_bbox(e["prims"])
        for sg in (1, -1):
            ax.add_patch(Rectangle((x0, sg * e["z"] - e["dicke"] / 2.0), x1 - x0, e["dicke"], fill=True, alpha=0.7, color="#3b7dd8"))
    for r in R:
        for p in r["prims"]:
            if p[0] == "circle":
                ax.add_patch(Rectangle((r["xc"] - r["dicke"] / 2.0, p[1] - p[3]), r["dicke"], 2 * p[3], fill=True, alpha=0.4, color="#d85a3b"))
            elif p[0] == "rect":
                ax.add_patch(Rectangle((r["xc"] - r["dicke"] / 2.0, p[1]), r["dicke"], p[3] - p[1], fill=True, alpha=0.6, color="#d85a3b"))
    ax.set_aspect("equal")
    ax.set_xlim(xh - 1100, xv + 900)
    ax.set_ylim(-1000, 1000)
    ax.set_title("Draufsicht: x = X, y = quer")
    ax.grid(True, alpha=0.25)
    fig.tight_layout()
    os.makedirs(os.path.dirname(pfad) or ".", exist_ok=True)
    fig.savefig(pfad, dpi=85)
    print("Vorschau gespeichert:", pfad)


def bau_details():
    E, R = d07_elemente()
    bau_gemischt(E, R, "Teil 07a Scheinwerfer und Stossstangen: Lampen z = +/-%.0f, Hoehe %.0f, x %.0f ... %.0f; Stossstange vorn x = %.0f, hinten x = %.0f" %
                 (LI_Z, LI_Y, LI_X_GEH[0], LI_X_KAPPE[1], SV_X, SH_X),
                 "Teil07a_Licht_Stossstangen.SLDPRT", "Scheinwerfer und Stossstangen Mercedes-Benz 500 K (Chrom)",
                 "quer +/-%.0f, X %.0f ... %.0f, Hoehe %.0f ... %.0f" % (SV_HALB + 10.0, SH_X - 10.0, SV_X + 10.0, SB_UNTEN[0], LI_Y + LI_R_RING_A))



# ============================================================================================
# Teil 07b: Kuehlergrill (Kuehlerschale aus Chrom mit spitz zulaufender Oberkante, 32 senkrechte Lamellen, Mittelsteg und
# 6 Querstreben als Gitter) auf der Vorderflaeche der Kuehler-Rohform von Teil 05a (Vorderflaeche x = 1640, Breite 520,
# Hoehe 420 ... 1390). Hinter den Lamellen bleibt die schwarze Rohform sichtbar. Die Seitenwaende der Schale (E) umfassen
# die Rohform 80 mm tief. Einbau ueber die Teilbox-Mitte (siehe bau_baugruppe).
# ============================================================================================
GR_X = 1640.0                  # Vorderflaeche der Kuehler-Rohform (= Punkt 15 der Silhouette)
GR_HALB_A, GR_HALB_I = 272.0, 236.0              # halbe Breite aussen / Oeffnung
GR_Y0, GR_Y1 = 430.0, 466.0                      # Unterkante Schale aussen / Oeffnung
GR_AUSSEN = [(-272.0, 430.0), (272.0, 430.0), (272.0, 1318.0), (150.0, 1372.0), (0.0, 1392.0), (-150.0, 1372.0), (-272.0, 1318.0)]
GR_INNEN = [(-236.0, 466.0), (236.0, 466.0), (236.0, 1306.0), (138.0, 1348.0), (0.0, 1364.0), (-138.0, 1348.0), (-236.0, 1306.0)]
GR_LAM_ABSTAND, GR_LAM_B = 14.0, 6.0


def _gr_oben(q):
    """Hoehe der Oeffnungs-Oberkante bei Querlage q."""
    a = abs(q)
    if a <= 138.0:
        return 1364.0 - 16.0 * a / 138.0
    return 1348.0 - 42.0 * (a - 138.0) / 98.0


def gr_elemente():
    E, R = [], []
    E.append({"name": "Grill_Seitenwand", "prims": [("rect", GR_X - 80.0, GR_Y0, GR_X + 40.0, 1316.0)], "dicke": 12.0,
              "z": GR_HALB_A - 6.0, "gruppe": "Kuehlergrill", "farbe": FARBE_CHROM, "seite": None})

    def rad(name, prims, dicke, xc, farbe=FARBE_CHROM):
        R.append({"name": name, "prims": prims, "dicke": dicke, "xc": xc, "farbe": farbe})

    def schleife(pts):
        return [("line", p[0], p[1], q[0], q[1]) for p, q in zip(pts, pts[1:] + pts[:1])]
    rad("Grill_Rahmen", schleife(GR_AUSSEN) + schleife(GR_INNEN), 40.0, GR_X + 20.0)
    lam = []
    n = int(GR_HALB_I / GR_LAM_ABSTAND)
    for i in range(-n, n + 1):
        if i == 0:
            continue
        q = i * GR_LAM_ABSTAND
        lam.append(("rect", q - GR_LAM_B / 2.0, GR_Y1 - 3.0, q + GR_LAM_B / 2.0, _gr_oben(abs(q) + GR_LAM_B / 2.0) + 3.0))
    rad("Grill_Lamellen", lam, 28.0, GR_X + 10.0)
    rad("Grill_Mittelsteg", [("rect", -7.0, GR_Y1 - 3.0, 7.0, _gr_oben(0.0) + 3.0)], 50.0, GR_X + 25.0)
    rad("Grill_Querstreben", [("rect", -GR_HALB_I + 4.0, yb - 5.0, GR_HALB_I - 4.0, yb + 5.0)
                              for yb in (560.0, 700.0, 840.0, 980.0, 1120.0, 1240.0)], 16.0, GR_X + 8.0)
    return E, R


def bau_grill():
    E, R = gr_elemente()
    bau_gemischt(E, R, "Teil 07b Kuehlergrill: Vorderflaeche x = %.0f, Schale %.0f breit, y %.0f ... %.0f, %d Lamellen" %
                 (GR_X, 2 * GR_HALB_A, GR_Y0, 1392.0, sum(1 for p in R[1]["prims"])),
                 "Teil07b_Kuehlergrill.SLDPRT", "Kuehlergrill Mercedes-Benz 500 K (Chromschale, Lamellen, Mittelsteg, Querstreben)",
                 "quer +/-%.0f, X %.0f ... %.0f, Hoehe %.0f ... 1392" % (GR_HALB_A, GR_X - 80.0, GR_X + 40.0, GR_Y0))


# ============================================================================================
# Baugruppe: alle fertigen Teile in einer Baugruppe (alle Teile teilen das Fahrzeug-Koordinatensystem, Einbau bei 0/0/0).
# Raeder (Teil 02) liegen in lokalen Koordinaten und kommen spaeter mit Lage-Transformation dazu.
# ============================================================================================
def gebox(nm, dc, titel):
    """Gibt die Box einer Baugruppenkomponente (Fahrzeugkoordinaten, mm) aus und liefert sie zurueck."""
    try:
        bx = [v / mm for v in dc.GetBox(False, False)]
        print("       %-9s %s Box quer %+.0f..%+.0f  X %+.0f..%+.0f  hoch %+.0f..%+.0f mm  (Breiten quer/X/hoch %.0f / %.0f / %.0f)"
              % (nm, titel, bx[0], bx[3], bx[1], bx[4], bx[2], bx[5], bx[3] - bx[0], bx[4] - bx[1], bx[5] - bx[2]))
        return bx
    except Exception as e:
        print("       %-9s Box nicht lesbar: %s" % (nm, e))
        return None


def bau_radauto():
    """Dreht das Rad (Teil 02) einmalig im Teil selbst so, dass die Radachse quer liegt (Teilbox: duenn in Rohachse 0),
    und speichert es als Teil02_RadAuto. Dann braucht die Baugruppe nur noch Verschiebungen (die funktionieren)."""
    quelle = neueste_datei("Teil02_Rad_*.SLDPRT")
    print("       Quelle: %s" % (quelle or "NICHT GEFUNDEN"))
    if not quelle:
        sys.exit("Teil02_Rad_*.SLDPRT nicht gefunden.")
    sw = verbinde()

    def box_von(model):
        bx = [v / mm for v in model.GetPartBox(True)]
        print("       Teilbox mm: Rohachse0 %+.1f..%+.1f  Rohachse1 %+.1f..%+.1f  Rohachse2 %+.1f..%+.1f  (Breiten %.1f / %.1f / %.1f)" %
              (bx[0], bx[3], bx[1], bx[4], bx[2], bx[5], bx[3] - bx[0], bx[4] - bx[1], bx[5] - bx[2]))
        return [bx[3] - bx[0], bx[4] - bx[1], bx[5] - bx[2]]

    def schliessen(model):
        try:
            sw.CloseDoc(val(model.GetTitle))
        except Exception as e:
            print("       (Schliessen: %s)" % e)

    ergebnis = None
    # InsertMoveCopyBody2(TransX, TransY, TransZ, TransDist, RotPointX, RotPointY, RotPointZ,
    #                     RotAngleX, RotAngleY, RotAngleZ, BCopy, NumCopies). Welcher Winkelparameter um welche Achse
    # dreht, ist hier nicht sicher: es wird probiert und jeweils die Teilbox geprueft (Wunsch: duenn in Rohachse 0).
    for pos, name in ((8, "RotAngleY"), (7, "RotAngleX"), (9, "RotAngleZ")):
        print("       --- Versuch mit %s = 90 Grad ---" % name)
        model = sw.OpenDoc(quelle, 1)
        if model is None:
            model = val(sw.ActiveDoc)
        if model is None:
            sys.exit("Rad konnte nicht geoeffnet werden.")
        vor = box_von(model)
        try:
            koerper = list(model.GetBodies2(0, True) or [])
            model.ClearSelection2(True)
            for k, kb in enumerate(koerper):
                n = val(dsp(kb).Name)
                model.Extension.SelectByID2(n, "SOLIDBODY", 0, 0, 0, k > 0, 1, NOTHING, 0)
            w = [0.0, 0.0, 0.0]
            w[pos - 7] = math.pi / 2.0
            f = model.FeatureManager.InsertMoveCopyBody2(0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, w[0], w[1], w[2], False, 1)
            model.ClearSelection2(True)
            if f is None:
                raise RuntimeError("InsertMoveCopyBody2 lieferte nichts")
        except Exception as e:
            print("       Versuch fehlgeschlagen: %s" % e)
            schliessen(model)
            continue
        nach = box_von(model)
        if nach[0] < 0.3 * nach[1] and nach[0] < 0.3 * nach[2] and abs(nach[0] - vor[1]) < 1.0:
            print("       Drehung OK: Rad ist jetzt in Rohachse 0 duenn (%.0f mm), Rohachse 1 und 2 sind %.0f / %.0f mm" %
                  (nach[0], nach[1], nach[2]))
            ergebnis = model
            break
        print("       Drehung falsch (Rohachse 0 ist %.0f mm statt ca. %.0f) - Datei wird ohne Speichern geschlossen." % (nach[0], vor[1]))
        schliessen(model)
    if ergebnis is None:
        print("       Drehung FEHLGESCHLAGEN (keine der Varianten ergab die richtige Lage).")
    else:
        model = ergebnis
        schritt("Eigenschaft Koordinaten", lambda: model.Extension.CustomPropertyManager("").Add3(
            "Koordinaten", 30, "Radachse quer (Rohachse 0 der Baugruppe), Radmitte im Ursprung", 0))
        schritt("Speichern", lambda: speichern_unter(model, os.path.join(TEILE, "Teil02_RadAuto.SLDPRT"), stl=False))
        schliessen(model)
    print("Fertig.")


def neueste_datei(muster):
    import glob
    liste = glob.glob(os.path.join(TEILE, muster))
    if not liste:
        return None

    def nr(p):
        n = os.path.splitext(os.path.basename(p))[0].split("_")[-1]
        return int(n) if n.isdigit() else 1
    return sorted(liste, key=nr)[-1]


def komponenten_boxen(asm):
    """Gibt jede Komponente mit ihrer Box in Baugruppenkoordinaten aus (quer, X, hoch): zur Kontrolle der Bodenfreiheit."""
    tiefste = None
    for c in list(asm.GetComponents(True) or []):
        dc = dsp(c)
        try:
            nm = val(dc.Name2)
            bx = [v / mm for v in dc.GetBox(False, False)]
            try:
                ad = [float(v) for v in val(dsp(val(dc.Transform2)).ArrayData)]
                tv = "Verschiebung %+.0f / %+.0f / %+.0f" % (ad[9] / mm, ad[10] / mm, ad[11] / mm)
            except Exception:
                tv = ""
            print("       %-30s quer %+7.0f..%+7.0f  X %+7.0f..%+7.0f  hoch %+7.0f..%+7.0f  %s" %
                  (nm, bx[0], bx[3], bx[1], bx[4], bx[2], bx[5], tv))
            if "Rad" not in nm and (tiefste is None or bx[2] < tiefste[1]):
                tiefste = (nm, bx[2])
        except Exception as e:
            print("       Box nicht lesbar: %s" % e)
    if tiefste:
        print("       Tiefster Punkt ausser den Raedern: %s bei hoch = %+.0f mm (Raeder stehen auf hoch = 0)" % tiefste)


def _ansicht(model):
    """ModelView des aktiven Fensters (mehrere Zugriffswege)."""
    wege = (("ActiveView", lambda: model.ActiveView), ("GetFirstModelView", lambda: model.GetFirstModelView()),
            ("ModelViewManager.ActiveView", lambda: model.ModelViewManager.ActiveView))
    for nm, fn in wege:
        try:
            v = dsp(val(fn()))
            if v is not None:
                return v
        except Exception:
            continue
    return None


_ANS_FEHLER = []


def _ansichtsmatrix(model):
    """3x3-Teil der Ansichtsmatrix (ModelView.Orientation3) oder None."""
    try:
        mv = _ansicht(model)
        if mv is None:
            raise RuntimeError("keine ModelView")
        t = None
        for nm, fn in (("Orientation3", lambda: mv.Orientation3), ("Orientation3()", lambda: mv.Orientation3()),
                       ("Invoke", lambda: mv._oleobj_.Invoke(mv._oleobj_.GetIDsOfNames("Orientation3")[0], 0, 2, True))):
            try:
                t = fn()
                if t is not None and not isinstance(t, (int, float)):
                    break
            except Exception as e:
                if nm not in _ANS_FEHLER:
                    _ANS_FEHLER.append(nm)
                    print("       (Orientation3 ueber %s nicht moeglich: %s)" % (nm, e))
        if t is None:
            raise RuntimeError("Orientation3 nicht lesbar")
        t = dsp(t)
        d = [float(v) for v in val(t.ArrayData)]
        return [d[0:3], d[3:6], d[6:9]]
    except Exception as e:
        print("       (Ansichtsmatrix nicht lesbar: %s)" % e)
        return None


def ansichten_hochkant(model):
    """Die Fahrzeugteile liegen in der Baugruppe mit hoch = Z (quer = X, vorne = Y). SolidWorks zeigt dagegen Y als oben,
    das Auto erscheint deshalb gekippt. Hier wird die Ansicht per RotateAboutCenter so gedreht, dass das Auto auf den
    Raedern steht (Z nach oben, Front nach rechts), geprueft an der Ansichtsmatrix, und als benannte Ansichten gespeichert."""
    a = math.pi / 2.0
    model.ShowNamedView2("*Rechts", 4)
    M = _ansichtsmatrix(model)
    if M is None:
        print("       Ansicht nicht pruefbar - Standardansicht bleibt.")
        return
    print("       Matrix *Rechts: %s" % ["%+.2f/%+.2f/%+.2f" % tuple(z) for z in M])
    if M[0][2] < -0.9 and M[2][0] > 0.9:
        zeilen = True
    elif M[0][2] > 0.9 and M[2][0] < -0.9:
        zeilen = False
    else:
        zeilen = True
        print("       WARNUNG: *Rechts hat nicht die erwartete Lage (Standardansichten evtl. veraendert) - nehme Zeilen an.")
    print("       Matrix-Konvention: %s" % ("Zeilen = Bildschirmachsen" if zeilen else "Spalten = Bildschirmachsen"))

    def achsen():
        m = _ansichtsmatrix(model)
        if m is None:
            return None
        if zeilen:
            return m[0], m[1], m[2]
        return ([m[0][0], m[1][0], m[2][0]], [m[0][1], m[1][1], m[2][1]], [m[0][2], m[1][2], m[2][2]])

    def setze(ops, basis=("*Vorne", 1)):
        model.ShowNamedView2(basis[0], basis[1])
        for dx, dy in ops:
            _ansicht(model).RotateAboutCenter(dx, dy)
        return achsen()

    kand = [(0.0, 0.0), (a, 0.0), (-a, 0.0), (0.0, a), (0.0, -a)]

    def finde(krit, name):
        import itertools
        for n in (1, 2, 3):
            for ops in itertools.product(kand, repeat=n):
                ax = setze(list(ops))
                if ax is not None and krit(*ax):
                    print("       Ansicht '%s' gefunden mit %d Drehung(en)" % (name, n))
                    return list(ops)
        print("       Ansicht '%s' nicht gefunden" % name)
        return None

    seite = finde(lambda re, ob, zu: ob[2] > 0.95 and re[1] > 0.95, "Seite (Z oben, Front rechts)")
    if seite is None:
        setze([(0.5, 0.0)])
        print("       Testdrehung (0.5, 0): %s" % ["%+.2f/%+.2f/%+.2f" % tuple(z) for z in (_ansichtsmatrix(model) or [])])
        model.ShowNamedView2("*Isometrisch", 7)
        return
    oben = finde(lambda re, ob, zu: zu[2] > 0.95 and ob[1] > 0.95, "Oben")
    vorne = finde(lambda re, ob, zu: zu[1] > 0.95 and ob[2] > 0.95, "Vorne")
    iso = None
    extra = [(w, 0.0) for w in (math.radians(35), -math.radians(35))] + [(0.0, w) for w in (math.radians(35), -math.radians(35))]
    extra2 = [(w, 0.0) for w in (math.radians(25), -math.radians(25))] + [(0.0, w) for w in (math.radians(25), -math.radians(25))]
    for e1 in extra:
        for e2 in extra2:
            ax = setze(seite + [e1, e2])
            if ax is not None and ax[1][2] > 0.7 and ax[2][0] > 0.3 and ax[2][1] > 0.3 and ax[2][2] > 0.3:
                iso = seite + [e1, e2]
                break
        if iso:
            break
    for name, ops in (("Fahrzeug_Oben", oben), ("Fahrzeug_Vorne", vorne), ("Fahrzeug_Seite", seite), ("Fahrzeug_Iso", iso)):
        if ops is None:
            continue
        setze(ops)
        try:
            model.NameView(name)
            print("       Ansicht gespeichert: %s" % name)
        except Exception as e:
            print("       Ansicht %s nicht speicherbar: %s" % (name, e))
    setze(iso or seite)
    try:
        model.ViewZoomtofit2()
    except Exception:
        pass
    ax = achsen()
    if ax:
        print("       Jetzt: oben = (%+.2f %+.2f %+.2f), rechts = (%+.2f %+.2f %+.2f)  [Modell: X quer, Y vorne, Z hoch]" %
              (tuple(ax[1]) + tuple(ax[0])))


def bau_ansicht():
    """Oeffnet die neueste Benz500K_Gesamt_*.SLDASM (oder nimmt die aktive), gibt die Boxen aus, stellt die Ansichten
    so, dass das Auto auf den Raedern steht, und speichert die Baugruppe an Ort und Stelle."""
    import glob
    sw = verbinde()
    model = dsp(val(sw.ActiveDoc))
    ok = False
    try:
        ok = model is not None and val(model.GetType) == 2 and "Benz500K_Gesamt" in str(val(model.GetTitle))
    except Exception:
        ok = False
    if not ok:
        liste = glob.glob(os.path.join(SW_DIR, "Benz500K_Gesamt_*.SLDASM"))

        def nr(p):
            n = os.path.splitext(os.path.basename(p))[0].split("_")[-1]
            return int(n) if n.isdigit() else 0
        if not liste:
            sys.exit("Keine Benz500K_Gesamt_*.SLDASM gefunden.")
        d = sorted(liste, key=nr)[-1]
        print("       Oeffne %s" % d)
        model = dsp(sw.OpenDoc(d, 2))
        if model is None:
            model = dsp(val(sw.ActiveDoc))
    print("       Baugruppe: %s" % val(model.GetTitle))
    schritt("Komponentenboxen", lambda: komponenten_boxen(model))
    schritt("Ansichten (Z oben)", lambda: ansichten_hochkant(model))
    schritt("Speichern (gleiche Datei)", lambda: model.Save())
    print("Fertig.")



def bau_baugruppe():
    teile = [("Teil03_Fahrgestell*.SLDPRT", "Fahrgestell"), ("Teil04_Motor*.SLDPRT", "Motor"),
             ("Teil05a_Karosserie*.SLDPRT", "Karosserie"), ("Teil05b_Kotfluegel*.SLDPRT", "Kotfluegel"),
             ("Teil05c_Reserveraeder*.SLDPRT", "Reserveraeder"),
             ("Teil05d_Scheibe_Tueren*.SLDPRT", "Scheibe_Tueren"), ("Teil06_Innenraum*.SLDPRT", "Innenraum"),
             ("Teil07a_Licht_Stossstangen*.SLDPRT", "Licht_Stossstangen"),
             ("Teil07b_Kuehlergrill*.SLDPRT", "Kuehlergrill")]
    dateien = []
    for muster, name in teile:
        d = neueste_datei(muster)
        print("       %-14s %s" % (name, d or "NICHT GEFUNDEN"))
        if d:
            dateien.append(d)
    rad_auto = neueste_datei("Teil02_RadAuto*.SLDPRT")
    rad = rad_auto or neueste_datei("Teil02_Rad_*.SLDPRT")
    auto = rad_auto is not None
    print("       %-14s %s%s" % ("Rad (4x)", rad or "NICHT GEFUNDEN", "  (schon quer gedreht)" if auto else "  (muss in der Baugruppe gedreht werden)"))
    sw = verbinde()
    teilboxen = {}

    def oeffnen(d):
        m = dsp(sw.OpenDoc(d, 1))
        if m is None:
            m = dsp(val(sw.ActiveDoc))
        try:
            bx = [v / mm for v in m.GetPartBox(True)]
            teilboxen[d] = bx
            print("       %-30s Teilbox quer %+7.0f..%+7.0f  X %+7.0f..%+7.0f  hoch %+7.0f..%+7.0f" %
                  (os.path.basename(d), bx[0], bx[3], bx[1], bx[4], bx[2], bx[5]))
        except Exception as e:
            print("       Teilbox von %s nicht lesbar: %s" % (os.path.basename(d), e))
        return m
    for d in dateien + ([rad] if rad else []):
        schritt("Teil oeffnen: " + os.path.basename(d), lambda d=d: oeffnen(d))
    vorlage = val(sw.GetUserPreferenceStringValue(9))
    if not (vorlage and os.path.isfile(vorlage)):
        import glob
        k = sorted(glob.glob(r"C:\ProgramData\SolidWorks\SOLIDWORKS *\templates\*.asmdot"), reverse=True)
        vorlage = k[0] if k else None
    if not vorlage:
        sys.exit("Keine Baugruppenvorlage gefunden (Optionen > Standardvorlagen).")
    print("       Vorlage: %s" % vorlage)
    asm = sw.NewDocument(vorlage, 0, 0, 0)
    if asm is None:
        sys.exit("NewDocument (Baugruppe) fehlgeschlagen.")
    for d in dateien:
        def add(d=d):
            # AddComponent5 legt offenbar die MITTE der Teilbox auf den Einfuegepunkt (Log: alle Teile standen mit der
            # Box-Mitte im Ursprung statt in Fahrzeugkoordinaten). Darum wird auf die Mitte der Teilbox eingefuegt.
            bx = teilboxen.get(d)
            ctr = ((bx[0] + bx[3]) / 2.0, (bx[1] + bx[4]) / 2.0, (bx[2] + bx[5]) / 2.0) if bx else (0.0, 0.0, 0.0)
            c = asm.AddComponent5(d, 0, "", False, "", ctr[0] * mm, ctr[1] * mm, ctr[2] * mm)
            if c is None:
                import time
                time.sleep(2.0)
                c = asm.AddComponent5(d, 0, "", False, "", ctr[0] * mm, ctr[1] * mm, ctr[2] * mm)
            if c is None:
                raise RuntimeError("AddComponent5 lieferte nichts (Speicherwarnung mit Nein beantwortet?)")
            dc = dsp(c)
            try:
                ib = [v / mm for v in dc.GetBox(False, False)]
                ic = ((ib[0] + ib[3]) / 2.0, (ib[1] + ib[4]) / 2.0, (ib[2] + ib[5]) / 2.0)
                abw = max(abs(ic[i] - ctr[i]) for i in range(3))
                gr = max(abs((ib[i + 3] - ib[i]) - (bx[i + 3] - bx[i])) for i in range(3)) if bx else 0.0
                print("       %-30s Einfuegepunkt %+.0f / %+.0f / %+.0f, Box-Mitte danach %+.0f / %+.0f / %+.0f  %s" %
                      (os.path.basename(d), ctr[0], ctr[1], ctr[2], ic[0], ic[1], ic[2],
                       "ok" if (abw < 3.0 and gr < 3.0) else "ABWEICHUNG %.1f mm (Groesse %.1f)" % (abw, gr)))
            except Exception as e:
                print("       Kontrolle der Lage nicht moeglich: %s" % e)
            return c
        schritt("Komponente: " + os.path.basename(d), add)
    if rad:
        # Rad (Teil 02): Radachse = Welt-Y des Teils, Hochachse Z. Im Fahrzeug liegt die Radachse quer (Rohachse 0),
        # Fahrzeug-X = Rohachse 1: Drehung um Z um 90 Grad, dann Verschiebung auf die Radmitte (Rohkoordinaten quer, X, hoch).
        mu = None
        typed = False
        try:
            if auto:
                raise RuntimeError("Rad ist schon gedreht, keine Transformation noetig")
            # Frueh gebundene Schnittstelle (Typbibliothek von SolidWorks): damit werden Transformationen sauber uebergeben.
            from win32com.client import gencache
            sw_typ = gencache.EnsureDispatch("SldWorks.Application")
            mu = sw_typ.GetMathUtility()
            typed = mu is not None
            if typed:
                print("       MathUtility ueber Typbibliothek geholt (early binding).")
        except Exception as e:
            if not auto:
                print("       Typbibliothek nicht nutzbar (%s) - versuche spaete Bindung." % e)
        if mu is None and not auto:
            for versuch in (lambda: sw.GetMathUtility, lambda: sw.GetMathUtility(), lambda: sw.IGetMathUtility(),
                            lambda: sw.GetMathUtility(0)):
                try:
                    kand = versuch()
                    if kand is not None and hasattr(dsp(kand), "CreateTransform"):
                        mu = dsp(kand)
                        break
                except Exception:
                    continue
        if mu is None and not auto:
            print("       WARNUNG: MathUtility nicht erreichbar - Raeder werden uebersprungen.")
        r = RAD_AUSSEN_D / 2.0
        orte = [("vorne_R", SPUR_VORNE / 2.0, RADSTAND / 2.0), ("vorne_L", -SPUR_VORNE / 2.0, RADSTAND / 2.0),
                ("hinten_R", SPUR_HINTEN / 2.0, -RADSTAND / 2.0), ("hinten_L", -SPUR_HINTEN / 2.0, -RADSTAND / 2.0)]
        for nm, q, x in (orte if (mu is not None or auto) else []):
            def rad_setzen(nm=nm, q=q, x=x):
                # Rad wird schon beim Einfuegen auf die Radmitte gelegt (Meter); danach wird es um 90 Grad gedreht
                # (Radachse von Fahrzeug-Laengsrichtung nach quer).
                c = asm.AddComponent5(rad, 0, "", False, "", q * mm, x * mm, r * mm)
                if c is None:
                    raise RuntimeError("AddComponent5 (Rad) lieferte nichts")
                dc = dsp(c)
                if auto:
                    bx = gebox(nm, dc, "Auto-Rad")
                    if bx is not None:
                        mitte = ((bx[0] + bx[3]) / 2, (bx[1] + bx[4]) / 2, (bx[2] + bx[5]) / 2)
                        if not (abs((bx[3] - bx[0]) - RAD_BREITE) < 15 and abs(mitte[0] - q) < 3 and abs(mitte[1] - x) < 3
                                and abs(mitte[2] - r) < 3):
                            raise RuntimeError("Rad %s steht NICHT richtig: Mitte %.0f / %.0f / %.0f, quer breit %.0f mm"
                                               % (nm, mitte[0], mitte[1], mitte[2], bx[3] - bx[0]))
                        print("       %-9s Rad steht richtig (Mitte %.1f / %.1f / %.1f mm, quer breit %.0f mm)" %
                              (nm, mitte[0], mitte[1], mitte[2], bx[3] - bx[0]))
                    return c
                daten = (0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, q * mm, x * mm, r * mm, 1.0, 0.0, 0.0, 0.0)
                try:
                    if typed:
                        tr = mu.CreateTransform(daten)
                    else:
                        tr = dsp(mu.CreateTransform(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, daten)))
                except Exception as e:
                    print("       %-9s CreateTransform nicht moeglich: %s" % (nm, e))
                    tr = None
                ct = None
                if typed:
                    try:
                        from win32com.client import CastTo
                        ct = CastTo(c, "IComponent2")
                    except Exception as e:
                        print("       %-9s Typumwandlung nicht moeglich: %s" % (nm, e))

                def box_zeigen(titel):
                    try:
                        bx = [v / mm for v in dc.GetBox(False, False)]
                        print("       %-9s %s Box quer %+.0f..%+.0f  X %+.0f..%+.0f  hoch %+.0f..%+.0f mm  (Breiten quer/X/hoch %.0f / %.0f / %.0f)"
                              % (nm, titel, bx[0], bx[3], bx[1], bx[4], bx[2], bx[5], bx[3] - bx[0], bx[4] - bx[1], bx[5] - bx[2]))
                        return bx
                    except Exception as e:
                        print("       %-9s Box nicht lesbar: %s" % (nm, e))
                        return None
                box_zeigen("vor Drehung")

                def v_typ():
                    ct.Transform2 = tr

                def v_typ_solve():
                    ct.SetTransformAndSolve2(tr)

                def v_putref():
                    dispid = dc._oleobj_.GetIDsOfNames("Transform2")[0]
                    dc._oleobj_.Invoke(dispid, 0, 8, 0, tr._oleobj_ if hasattr(tr, "_oleobj_") else tr)

                def v_solve():
                    dc.SetTransformAndSolve2(tr)

                def v_setattr():
                    dc.Transform2 = tr
                varianten = []
                if tr is not None:
                    if ct is not None:
                        varianten += [("typisiert Transform2", v_typ), ("typisiert SetTransformAndSolve2", v_typ_solve)]
                    varianten += [("PUTREF", v_putref), ("SetTransformAndSolve2", v_solve), ("Transform2 =", v_setattr)]
                ok = False
                for vname, fn in varianten:
                    try:
                        fn()
                        bx = box_zeigen("nach [%s]" % vname)
                        if bx is None:
                            ok = True
                            break
                        mitte = ((bx[0] + bx[3]) / 2, (bx[1] + bx[4]) / 2, (bx[2] + bx[5]) / 2)
                        breite_quer = bx[3] - bx[0]
                        if (abs(breite_quer - RAD_BREITE) < 15 and abs(mitte[0] - q) < 3 and abs(mitte[1] - x) < 3
                                and abs(mitte[2] - r) < 3):
                            print("       %-9s Rad steht richtig (Mitte %.1f / %.1f / %.1f mm, quer breit %.0f mm)" %
                                  (nm, mitte[0], mitte[1], mitte[2], breite_quer))
                            ok = True
                            break
                        print("       %-9s [%s] gesetzt, aber Lage stimmt nicht: Soll Mitte %.0f / %.0f / %.0f, Ist %.0f / %.0f / %.0f"
                              % (nm, vname, q, x, r, mitte[0], mitte[1], mitte[2]))
                    except Exception as e:
                        print("       %-9s [%s] nicht moeglich: %s" % (nm, vname, e))
                if not ok:
                    raise RuntimeError("Rad %s steht NICHT richtig (siehe Zeilen darueber)" % nm)
                return c
            schritt("Rad " + nm, rad_setzen)
    def fixieren():
        # Alle Teile liegen im gemeinsamen Fahrzeug-Koordinatensystem; ohne Mates wuerden sie beim Ziehen wandern.
        n_neu = 0
        for c in list(asm.GetComponents(True) or []):
            cc = dsp(c)
            try:
                if val(cc.IsFixed):
                    continue
            except Exception:
                pass
            asm.ClearSelection2(True)
            if cc.Select4(False, NOTHING, False):
                asm.FixComponent()
                n_neu += 1
            else:
                print("       WARNUNG: %s liess sich nicht auswaehlen" % getattr(cc, "Name2", "?"))
        asm.ClearSelection2(True)
        print("       %d Komponenten fixiert (Rest war schon fixiert)" % n_neu)
    schritt("Alle Komponenten fixieren", fixieren)
    schritt("Komponentenboxen", lambda: komponenten_boxen(asm))
    schritt("Ansichten (Z oben)", lambda: ansichten_hochkant(asm))
    schritt("Zoom", lambda: asm.ViewZoomtofit2())
    try:
        print("       Komponenten in der Baugruppe: %s" % len(list(asm.GetComponents(True) or [])))
    except Exception as e:
        print("       (Komponentenzahl nicht lesbar: %s)" % e)
    schritt("Speichern", lambda: speichern_unter(asm, os.path.join(SW_DIR, "Benz500K_Gesamt.SLDASM"), False))
    print("Fertig.")


# ============================================================================================
# Ordner 08_Fuer_Ansys: STEP-Export (Baugruppe und Teile) und Teil 08 CFD-Huelle
# ============================================================================================
ANSYS_DIR = os.path.join(PROJEKT, "08_Fuer_Ansys")
STEP_MUSTER = ["Teil02_Rad_*.SLDPRT", "Teil02_RadAuto*.SLDPRT", "Teil03_Fahrgestell*.SLDPRT", "Teil04_Motor*.SLDPRT",
               "Teil05a_Karosserie*.SLDPRT", "Teil05b_Kotfluegel*.SLDPRT", "Teil05c_Reserveraeder*.SLDPRT",
               "Teil05d_Scheibe_Tueren*.SLDPRT", "Teil06_Innenraum*.SLDPRT", "Teil07a_Licht_Stossstangen*.SLDPRT",
               "Teil07b_Kuehlergrill*.SLDPRT"]
SWBODYADD = 15903          # Vereinigen (Test 1.18.7: 15901 = Schnitt, 15902 = Differenz, 15903 = Vereinigung)
UNION_OP = [None]
RAD_EINSINKEN = 4.0        # mm: die vereinfachten Raeder tauchen so tief unter z = 0, damit der Boden eine Aufstandsflaeche schneidet


def _alt_sichern(pfad):
    """Eine vorhandene Exportdatei wird nicht geloescht, sondern nach _Zum_Loeschen\\08_Fuer_Ansys verschoben."""
    import shutil
    import time
    if not os.path.exists(pfad):
        return
    ziel_ordner = os.path.join(PROJEKT, "_Zum_Loeschen", "08_Fuer_Ansys")
    os.makedirs(ziel_ordner, exist_ok=True)
    basis, ext_ = os.path.splitext(os.path.basename(pfad))
    shutil.move(pfad, os.path.join(ziel_ordner, "%s__%s%s" % (basis, time.strftime("%H%M%S"), ext_)))


def step_export(model, ziel):
    """Exportiert das aktive Dokument als STEP (mm). Gibt True zurueck, wenn die Datei existiert."""
    os.makedirs(os.path.dirname(ziel), exist_ok=True)
    _alt_sichern(ziel)
    fehler = None
    for name, fn in (("SaveAs3", lambda: model.SaveAs3(ziel, 0, 1)),
                     ("SaveAs2", lambda: model.SaveAs2(ziel, 0, True, False))):
        try:
            r = fn()
            if os.path.exists(ziel) and os.path.getsize(ziel) > 0:
                print("       STEP: %s (%.0f KB)" % (ziel, os.path.getsize(ziel) / 1e3))
                return True
            fehler = "%s lieferte %s, Datei fehlt" % (name, r)
        except Exception as e:
            fehler = "%s: %s" % (name, e)
    print("       STEP-Export fehlgeschlagen: %s" % fehler)
    return False


def asm_oeffnen(sw):
    """Oeffnet die neueste Benz500K_Gesamt_*.SLDASM (still) und gibt das Dokument zurueck."""
    import glob
    liste = glob.glob(os.path.join(SW_DIR, "Benz500K_Gesamt_*.SLDASM"))

    def nr(p):
        n = os.path.splitext(os.path.basename(p))[0].split("_")[-1]
        return int(n) if n.isdigit() else 0
    if not liste:
        raise RuntimeError("Keine Benz500K_Gesamt_*.SLDASM gefunden.")
    d = sorted(liste, key=nr)[-1]
    print("       Oeffne %s" % d)
    model = dsp(sw.OpenDoc(d, 2))
    if model is None:
        model = dsp(val(sw.ActiveDoc))
    if model is None or val(model.GetType) != 2:
        raise RuntimeError("Baugruppe liess sich nicht oeffnen (Speicherwarnung? Dialog offen?)")
    print("       Baugruppe: %s, %d Komponenten" % (val(model.GetTitle), len(list(model.GetComponents(True) or []))))
    return model, d


def step_teile(sw):
    """STEP jeder neuesten Teildatei nach 08_Fuer_Ansys\\Teile."""
    n_ok = 0
    for muster in STEP_MUSTER:
        d = neueste_datei(muster)
        if not d:
            print("       %-36s NICHT GEFUNDEN" % muster)
            continue

        def exp(d=d):
            mdl = dsp(sw.OpenDoc(d, 1))
            if mdl is None:
                mdl = dsp(val(sw.ActiveDoc))
            ziel = os.path.join(ANSYS_DIR, "Teile", os.path.splitext(os.path.basename(d))[0] + ".step")
            ok = step_export(mdl, ziel)
            try:
                sw.CloseDoc(val(mdl.GetTitle))
            except Exception:
                pass
            if not ok:
                raise RuntimeError("STEP fehlt")
            return ok
        if schritt("STEP Teil " + os.path.basename(d), exp):
            n_ok += 1
    print("       %d von %d Teilen als STEP exportiert" % (n_ok, len(STEP_MUSTER)))
    return n_ok


def step_baugruppe(asm, asm_datei):
    ziel = os.path.join(ANSYS_DIR, os.path.splitext(os.path.basename(asm_datei))[0] + ".step")
    if not step_export(asm, ziel):
        raise RuntimeError("STEP der Baugruppe fehlt")
    return ziel


def _box_mm(body):
    return [v / mm for v in rufe(body, "GetBodyBox")]


def _union_box(boxen):
    return [min(b[i] for b in boxen) for i in range(3)] + [max(b[i + 3] for b in boxen) for i in range(3)]


def _boxen_ueberlappen(a, b, tol=1.0):
    return all(a[i] - tol <= b[i + 3] and b[i] - tol <= a[i + 3] for i in range(3))


def _gruppen_nach_box(boxen, tol=1.0):
    """Zerlegt Koerper in Gruppen, deren Boxen sich (mit Toleranz) ueberlappen; Rueckgabe: Listen von Indizes."""
    n = len(boxen)
    eltern = list(range(n))

    def wurzel(i):
        while eltern[i] != i:
            eltern[i] = eltern[eltern[i]]
            i = eltern[i]
        return i
    for i in range(n):
        for j in range(i + 1, n):
            if _boxen_ueberlappen(boxen[i], boxen[j], tol):
                a, b = wurzel(i), wurzel(j)
                if a != b:
                    eltern[b] = a
    gr = {}
    for i in range(n):
        gr.setdefault(wurzel(i), []).append(i)
    return sorted(gr.values(), key=len, reverse=True)


def cfd_koerper_sammeln(sw, asm):
    """Kopien aller Volumenkoerper aller Komponenten (ohne Raeder) in Baugruppenkoordinaten. Rueckgabe: (Kopien, Raeder)."""
    kopien = []
    raeder = []
    for c in list(asm.GetComponents(True) or []):
        dc = dsp(c)
        nm = val(dc.Name2)
        try:
            cb = [v / mm for v in dc.GetBox(False, False)]
        except Exception:
            cb = None
        if "Rad" in nm:
            raeder.append((nm, cb))
            continue
        pm = None
        try:
            pm = dsp(rufe(dc, "GetModelDoc2"))
        except Exception as e:
            print("       %s: GetModelDoc2 nicht moeglich (%s)" % (nm, e))
        if pm is None:
            try:
                pfad = rufe(dc, "GetPathName")
                print("       %s: Teil wird ueber den Pfad geoeffnet: %s" % (nm, pfad))
                pm = dsp(sw.OpenDoc(pfad, 1))
                if pm is None:
                    pm = dsp(val(sw.ActiveDoc))
            except Exception as e:
                print("       %s: Modell nicht ladbar (%s)" % (nm, e))
        if pm is None:
            print("       WARNUNG: %s uebersprungen (kein Modell)" % nm)
            continue
        koerper = list(rufe(pm, "GetBodies2", 0, True) or [])
        try:
            tr = dsp(val(dc.Transform2))
        except Exception:
            tr = None

        def kopieren(mit):
            out = []
            for b in koerper:
                cp = dsp(rufe(b, "Copy"))
                if mit and tr is not None:
                    rufe(cp, "ApplyTransform", tr)
                out.append(cp)
            return out

        def abweichung(kk):
            if not kk or cb is None:
                return 0.0 if kk else 1e9
            ub = _union_box([_box_mm(k) for k in kk])
            return max(abs(ub[i] - cb[i]) for i in range(6))
        k1 = kopieren(True)
        a1 = abweichung(k1)
        variante = "mit Transformation"
        if a1 > 3.0 and tr is not None:
            k2 = kopieren(False)
            a2 = abweichung(k2)
            if a2 < a1:
                k1, a1, variante = k2, a2, "ohne Transformation"
        print("       %-34s %3d Koerper, Box-Abweichung zur Komponente %.1f mm (%s)%s" %
              (nm, len(k1), a1, variante, "" if a1 <= 3.0 else "  <-- WARNUNG: Lage pruefen"))
        for k in k1:
            kopien.append((nm, k))
    return kopien, raeder


def temp_vereinigen(bodies, max_versuche=300):
    """Vereinigt temporaere Koerper (Body2.Operations2) paarweise, bevor Features entstehen.
    Gearbeitet wird an Kopien. Ein Ergebnis wird nur uebernommen, wenn es genau ein Koerper ist und sein Volumen
    zu einer Vereinigung passt (zwischen dem groesseren Einzelvolumen und der Volumensumme); so wird jeder
    Operationscode geprueft und keine Schnitt- oder Differenzoperation versehentlich uebernommen."""
    def box(b):
        try:
            r = rufe(b, "GetBodyBox")
            return [v / mm for v in r] if r else None
        except Exception:
            return None

    def volu(b):
        try:
            r = rufe(b, "GetMassProperties", 1.0)
            return float(r[3]) if r else None
        except Exception:
            return None
    bodies = [dsp(b) for b in bodies]
    gescheitert = set()
    versuche = erfolge = meldungen = 0
    op_zaehler = {}
    OPS = (15903,)          # 15903 = Vereinigen (Test 1.18.7); 15902 = Differenz, 15901 = Schnitt
    while versuche < max_versuche:
        boxen = [box(b) for b in bodies]
        gefunden = False
        for i in range(len(bodies)):
            for j in range(len(bodies)):
                if i == j or boxen[i] is None or boxen[j] is None or not _boxen_ueberlappen(boxen[i], boxen[j], 1.0):
                    continue
                key = (id(bodies[i]), id(bodies[j]))
                if key in gescheitert or (key[1], key[0]) in gescheitert:
                    continue
                versuche += 1
                va, vb = volu(bodies[i]), volu(bodies[j])
                erg = []
                for op in OPS:
                    try:
                        ka = dsp(rufe(bodies[i], "Copy"))
                        kb = dsp(rufe(bodies[j], "Copy"))
                        err = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                        res = rufe(ka, "Operations2", op, kb, err)
                        cand = []
                        if isinstance(res, (tuple, list)):
                            cand = [dsp(x) for x in res if x is not None]
                        elif res is not None and hasattr(res, "_oleobj_"):
                            cand = [res]
                        vr = volu(cand[0]) if len(cand) == 1 else None
                        if meldungen < 10:
                            print("       Paar %d: Operation %s -> %d Koerper, Volumen %s (Einzel %s / %s, Fehlercode %s)" %
                                  (versuche, op, len(cand), "%.4f" % vr if vr is not None else "?",
                                   "%.4f" % va if va is not None else "?", "%.4f" % vb if vb is not None else "?",
                                   getattr(err, "value", "?")))
                            meldungen += 1
                        ok = (len(cand) == 1 and box(cand[0]) is not None and vr is not None and va is not None
                              and vb is not None and vr >= max(va, vb) * 0.999 and vr <= (va + vb) * 1.001)
                        if ok:
                            erg = cand
                            op_zaehler[op] = op_zaehler.get(op, 0) + 1
                            UNION_OP[0] = op
                            break
                    except Exception as e:
                        if meldungen < 10:
                            print("       Operations2 (%s) nicht moeglich: %s" % (op, e))
                            meldungen += 1
                if erg:
                    erfolge += 1
                    bodies = [b for k, b in enumerate(bodies) if k not in (i, j)] + erg
                    gefunden = True
                    break
                gescheitert.add(key)
            if gefunden:
                break
        if not gefunden:
            break
    print("       Temporaere Koerper: %d Versuche, %d Vereinigungen (Codes %s), %d Paare nicht vereinigbar" %
          (versuche, erfolge, op_zaehler, len(gescheitert)))
    return bodies


def cfd_vereinigen(model, max_versuche=250):
    """Vereinigt Koerper paarweise (Kombinieren, Hinzufuegen). Nur Paare mit ueberlappenden Boxen werden versucht;
    ein Paar, das sich nicht vereinigen laesst (z. B. Koerper beruehren sich nicht), wird gemerkt und nicht wiederholt."""
    fm = model.FeatureManager
    holen = lambda: list(rufe(model, "GetBodies2", 0, True) or [])
    vorher = len(holen())
    gescheitert = set()
    versuche = 0
    erfolge = 0
    fortschritt = True
    while fortschritt and versuche < max_versuche:
        fortschritt = False
        koerper = holen()
        boxen = [_box_mm(k) for k in koerper]
        schl = lambda i: tuple(round(v, 1) for v in boxen[i])
        for i in range(len(koerper)):
            for j in range(len(koerper)):
                if i == j or not _boxen_ueberlappen(boxen[i], boxen[j], 1.0):
                    continue
                paar = (schl(i), schl(j))
                if paar in gescheitert or (paar[1], paar[0]) in gescheitert:
                    continue
                versuche += 1
                n0 = len(koerper)
                try:
                    f = rufe(fm, "InsertCombineFeature", UNION_OP[0] or SWBODYADD, dsp(koerper[i]),
                             VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, [dsp(koerper[j])]))
                    try:
                        model.ForceRebuild3(False)
                    except Exception:
                        pass
                    n1 = len(holen())
                except Exception as e:
                    n1 = n0
                    if versuche <= 3:
                        print("       Kombinieren nicht moeglich: %s" % e)
                if n1 < n0:
                    erfolge += 1
                    fortschritt = True
                    break
                gescheitert.add(paar)
            if fortschritt:
                break
    nachher = len(holen())
    print("       %d Versuche, %d Vereinigungen, %d Paare nicht vereinigbar" % (versuche, erfolge, len(gescheitert)))
    return vorher, nachher


def bau_cfd(sw, asm, stat):
    """Teil 08: eine Huelle fuer Ansys: alle Koerper der Baugruppe vereinigt, Raeder als massive Zylinder
    (die Drahtspeichen sind fuer eine Stroemungsrechnung nicht vernetzbar), Aufstandsflaeche durch Einsinken."""
    print("Teil 08 CFD-Huelle")
    kopien, raeder = cfd_koerper_sammeln(sw, asm)
    print("       %d Koerper aus %d Komponenten, %d Raeder werden durch Zylinder ersetzt" %
          (len(kopien), len(set(k[0] for k in kopien)), len(raeder)))
    # vereinfachte Raeder als temporaere Zylinder
    stat["raeder"] = []
    modeler = None
    try:
        modeler = dsp(rufe(sw, "GetModeler"))
    except Exception as e:
        print("       Modeler nicht erreichbar: %s - Raeder fehlen in der Huelle" % e)
    koerper = [bd for nm, bd in kopien]
    for nm, cb in raeder:
        if modeler is None or cb is None:
            break
        mx, my, mz = (cb[0] + cb[3]) / 2.0, (cb[1] + cb[4]) / 2.0, (cb[2] + cb[5]) / 2.0
        breite, radius = cb[3] - cb[0], (cb[5] - cb[2]) / 2.0
        zc = mz - RAD_EINSINKEN
        stat["raeder"].append((nm, mx, my, mz, radius, breite))
        try:
            par = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                          (cb[0] * mm, my * mm, zc * mm, 1.0, 0.0, 0.0, radius * mm, breite * mm))
            zyl = dsp(rufe(modeler, "CreateBodyFromCyl", par))
            if zyl is None:
                raise RuntimeError("CreateBodyFromCyl lieferte nichts")
            koerper.append(zyl)
            print("       Rad %-20s Mitte quer %+.0f / vorne %+.0f / hoch %.0f, Radius %.0f, Breite %.0f -> Zylinder ok" %
                  (nm, mx, my, mz, radius, breite))
        except Exception as e:
            print("       Rad %s: Zylinder nicht moeglich: %s" % (nm, e))

    v0 = len(koerper)
    print("       %d temporaere Koerper (Bauteile und Radzylinder)" % v0)
    koerper = temp_vereinigen(koerper)
    print("       Nach dem Vereinigen der temporaeren Koerper: %d" % len(koerper))

    model = neues_teil(sw)
    n_ok = 0
    for bd in koerper:
        try:
            f = rufe(model, "CreateFeatureFromBody3", bd, False, 0)
            if f is not None:
                n_ok += 1
            else:
                print("       Feature aus Koerper = None")
        except Exception as e:
            print("       Feature aus Koerper nicht moeglich: %s" % e)
    print("       %d von %d Koerpern uebernommen" % (n_ok, len(koerper)))
    v1 = len(list(rufe(model, "GetBodies2", 0, True) or []))
    if v1 > 1:
        _, v1 = cfd_vereinigen(model, max_versuche=40)
    print("       Koerper vor dem Vereinigen: %d, danach: %d" % (v0, v1))
    stat["koerper_vorher"], stat["koerper_nachher"] = v0, v1

    def masse():
        mp = massprop(model)
        stat["volumen_cm3"] = mp.Volume * 1e6
        print("       Volumen gesamt: %.0f cm3" % stat["volumen_cm3"])
        bx = [v / mm for v in model.GetPartBox(True)]
        stat["box"] = bx
        print("       Box (quer, vorne, hoch) %+.0f..%+.0f / %+.0f..%+.0f / %+.0f..%+.0f mm" %
              (bx[0], bx[3], bx[1], bx[4], bx[2], bx[5]))
    schritt("Volumen und Box", masse)

    def eigenschaften():
        cpm = model.Extension.CustomPropertyManager("")
        for k, v in {"Bezeichnung": "CFD-Huelle Mercedes 500 K (Raeder massiv, Aufstandsflaeche durch Einsinken)",
                     "Koordinaten": "X quer (+ rechts), Y vorne, Z hoch, Boden z = 0, Einheit mm"}.items():
            cpm.Add3(k, 30, v, 0)
    schritt("Benutzerdefinierte Eigenschaften", eigenschaften)
    schritt("Isometrische Ansicht", lambda: model.ShowNamedView2("*Isometrisch", 7))
    schritt("Zoom", lambda: model.ViewZoomtofit2())
    ziel = os.path.join(ANSYS_DIR, "CFD", "Teil08_CFD_Huelle.step")
    stat["step_huelle"] = bool(schritt("STEP CFD-Huelle", lambda: step_export(model, ziel)))
    schritt("Speichern", lambda: speichern_unter(model, os.path.join(TEILE, "Teil08_CFD_Huelle.SLDPRT")))
    print("Fertig.")


def ansys_readme(stat):
    import time
    z = []
    z.append("# Daten fuer Ansys: Mercedes-Benz 500 K Spezial Roadster")
    z.append("")
    z.append("Erzeugt am %s von `07_Skripte\\benz500k.py` (Modus `ansys`)." % time.strftime("%d.%m.%Y %H:%M"))
    z.append("")
    z.append("## Inhalt")
    z.append("")
    z.append("| Datei | Verwendung |")
    z.append("|---|---|")
    z.append("| `CFD\\Teil08_CFD_Huelle.step` | **Stroemung (Fluent / CFX):** ein Koerper, geschlossene Aussenhaut, Raeder massiv |")
    z.append("| `Benz500K_Gesamt_<Nr>.step` | komplette Baugruppe mit allen Teilen und Drahtspeichenraedern (Struktur, Anschauung) |")
    z.append("| `Teile\\*.step` | jedes Teil einzeln (Struktur-Rechnung mit Mechanical, eigenes Material je Teil) |")
    z.append("")
    z.append("## Koordinaten und Einheiten")
    z.append("")
    z.append("- Einheit **mm**. Die Geometrie ist **1:1** (Radstand 3660 mm, Laenge 5140 mm); das Modellauto 1:24 entsteht erst durch Skalieren mit 1/24.")
    z.append("- **X** = quer (positiv zur rechten Fahrzeugseite), **Y** = nach vorne (Fahrtrichtung), **Z** = nach oben.")
    z.append("- Boden bei **Z = 0**, Fahrzeug-Mittelebene bei **X = 0** (Halbmodell mit Symmetrie moeglich).")
    z.append("- Anstroemung: Das Auto faehrt nach +Y, also stroemt die Luft relativ zum Auto in **-Y**. Einlass auf der +Y-Seite, Auslass hinten.")
    z.append("")
    if stat.get("box"):
        b = stat["box"]
        z.append("## CFD-Huelle (Messwerte aus SolidWorks)")
        z.append("")
        z.append("- Koerper: %s vor dem Vereinigen, **%s danach** (Soll: 1; bleiben es mehr, in SpaceClaim `Kombinieren` oder `Shrinkwrap` anwenden)." %
                 (stat.get("koerper_vorher", "?"), stat.get("koerper_nachher", "?")))
        z.append("- Volumen: %.0f cm3 (massiver Koerper, die Einzelteile sind vereinigt, innen sind keine Hohlraeume modelliert)" % stat.get("volumen_cm3", 0.0))
        z.append("- Box: quer %+.0f .. %+.0f mm (%.0f breit), vorne %+.0f .. %+.0f mm (%.0f lang), hoch %+.0f .. %+.0f mm (%.0f hoch)" %
                 (b[0], b[3], b[3] - b[0], b[1], b[4], b[4] - b[1], b[2], b[5], b[5] - b[2]))
        z.append("")
    if stat.get("raeder"):
        z.append("## Raeder (fuer die Drehzahl und fuer rotierende Wand)")
        z.append("")
        z.append("| Rad | Mitte quer | Mitte vorne | Mitte hoch | Radius | Breite |")
        z.append("|---|---|---|---|---|---|")
        for nm, mx, my, mz, r, w in stat["raeder"]:
            z.append("| %s | %+.0f | %+.0f | %.0f | %.0f | %.0f |" % (nm, mx, my, mz, r, w))
        z.append("")
        z.append("Drehachse = X-Richtung durch die Radmitte; Winkelgeschwindigkeit = v / Radius (v in m/s, Radius in m). "
                 "Boden als bewegte Wand mit derselben Geschwindigkeit.")
        z.append("")
    z.append("Die Raeder sind in der Huelle massive Zylinder (Drahtspeichen kann man nicht sinnvoll vernetzen) und tauchen %.0f mm unter den Boden. "
             "Wird die Huelle vom Rechengebiet abgezogen und der Boden bei Z = 0 gesetzt, entsteht dadurch eine kleine ebene Aufstandsflaeche statt einer Beruehrlinie." % RAD_EINSINKEN)
    z.append("")
    z.append("## Vorschlag fuer den Ablauf (CFD)")
    z.append("")
    z.append("1. SpaceClaim / Discovery: STEP importieren (mm), pruefen, dass genau ein Koerper da ist (sonst `Kombinieren`). "
             "Eingeschlossene Hohlraeume im Auto, falls vorhanden, loeschen oder fuellen.")
    z.append("2. Rechengebiet als Quader um das Auto (Richtwerte, an die eigene Erfahrung anpassen): Einlass etwa 2 Fahrzeuglaengen vor der Nase, "
             "Auslass etwa 5 Laengen hinter dem Heck, seitlich je etwa 3 Fahrzeugbreiten, Hoehe etwa 4 Fahrzeughoehen. Boden bei Z = 0.")
    z.append("3. Fluidgebiet = Quader minus Huelle (`Subtract`, Original behalten); Randbedingungen benennen "
             "(inlet, outlet, ground, sides/symmetry, car).")
    z.append("4. Geschwindigkeit z. B. 100 km/h = 27,8 m/s am Einlass und als Bodengeschwindigkeit; Raeder rotierend (siehe Tabelle). "
             "Fuer das Modell 1:24 die Geometrie mit 1/24 skalieren und die Reynolds-Zahl beachten.")
    z.append("")
    z.append("## Hinweise")
    z.append("")
    z.append("- Das Fahrzeug ist ein offener Roadster ohne Verdeck: Innenraum, Sitze und Armaturenbrett gehoeren zur Huelle und sind umstroemt.")
    z.append("- Der Fahrzeugboden (Rahmen, Achsen, Motor) ist mit modelliert; die tiefste Stelle ausser den Raedern liegt rund 213 mm ueber dem Boden.")
    z.append("")
    pfad = os.path.join(ANSYS_DIR, "README_Ansys.md")
    os.makedirs(ANSYS_DIR, exist_ok=True)
    with open(pfad, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(z))
    print("       README geschrieben: %s" % pfad)


def bau_step():
    sw = verbinde()
    os.makedirs(os.path.join(ANSYS_DIR, "Teile"), exist_ok=True)
    print("Ordner 08_Fuer_Ansys: STEP der Teile und der Baugruppe")
    step_teile(sw)
    asm, d = asm_oeffnen(sw)
    schritt("STEP Baugruppe", lambda: step_baugruppe(asm, d))
    print("Fertig.")


def bau_cfd_modus():
    sw = verbinde()
    asm, d = asm_oeffnen(sw)
    stat = {}
    bau_cfd(sw, asm, stat)
    schritt("README Ansys", lambda: ansys_readme(stat))


def bau_ansys():
    sw = verbinde()
    os.makedirs(os.path.join(ANSYS_DIR, "Teile"), exist_ok=True)
    print("Ordner 08_Fuer_Ansys: STEP der Teile, STEP der Baugruppe, CFD-Huelle (Teil 08)")
    step_teile(sw)
    asm, d = asm_oeffnen(sw)
    schritt("STEP Baugruppe", lambda: step_baugruppe(asm, d))
    stat = {}
    schritt("CFD-Huelle", lambda: bau_cfd(sw, asm, stat))
    schritt("README Ansys", lambda: ansys_readme(stat))
    print("Fertig.")



# ---------------------------------------------------------------------------------------------
# Werkstoffe (1.19.0): Inventar der Koerper je Teil, danach Zuweisung je Koerper
# ---------------------------------------------------------------------------------------------
def _koerper_info(b):
    """Name, Volumen (cm3), Box (mm), Zahl der Flaechen, Name des ersten Features, Farbe der ersten Flaeche."""
    info = {"name": "?", "vol": 0.0, "box": None, "faces": 0, "feat": "?", "farbe": None}
    try:
        info["name"] = str(val(dsp(b).Name))
    except Exception:
        pass
    try:
        info["vol"] = float(rufe(b, "GetMassProperties", 1.0)[3]) * 1e6
    except Exception:
        pass
    try:
        info["box"] = _box_mm(b)
    except Exception:
        pass
    try:
        fl = list(rufe(b, "GetFaces") or [])
        info["faces"] = len(fl)
        if fl:
            f0 = dsp(fl[0])
            try:
                info["feat"] = str(val(dsp(rufe(f0, "GetFeature")).Name))
            except Exception:
                pass
            try:
                mv = list(val(f0.MaterialPropertyValues) or [])
                info["farbe"] = [round(x, 2) for x in mv[:3]]
            except Exception:
                pass
    except Exception:
        pass
    return info


def _teil_koerper(sw, datei):
    mdl = dsp(sw.OpenDoc(datei, 1))
    if mdl is None:
        mdl = dsp(val(sw.ActiveDoc))
    koerper = list(rufe(mdl, "GetBodies2", 0, False) or [])
    return mdl, koerper


def bau_matinv():
    sw = verbinde()
    print("Werkstoff-Inventar: Koerper je Teil (nur Lesen, es wird nichts gespeichert)")
    dbs = werkstoff_datenbanken(sw)
    print("       Werkstoffdatenbanken:", dbs)
    for muster in STEP_MUSTER:
        d = neueste_datei(muster)
        if not d:
            print("%-40s NICHT GEFUNDEN" % muster)
            continue
        try:
            mdl, koerper = _teil_koerper(sw, d)
        except Exception as e:
            print("%-40s Fehler: %s" % (os.path.basename(d), e))
            continue
        try:
            aktuell = rufe(mdl, "GetMaterialPropertyName2", "")
        except Exception:
            aktuell = "?"
        print("%s: %d Koerper, aktuelles Material: %s" % (os.path.basename(d), len(koerper), aktuell))
        for i, b in enumerate(koerper):
            inf = _koerper_info(b)
            bx = inf["box"]
            bs = ("x %.0f..%.0f  y %.0f..%.0f  z %.0f..%.0f" % (bx[0], bx[3], bx[1], bx[4], bx[2], bx[5])) if bx else "?"
            print("   [%2d] %-22s %-22s vol %10.1f cm3  Flaechen %4d  Farbe %s  %s" %
                  (i, inf["name"][:22], inf["feat"][:22], inf["vol"], inf["faces"], inf["farbe"], bs))
        try:
            sw.CloseDoc(val(mdl.GetTitle))
        except Exception:
            pass
    print("Fertig.")



# ---------------------------------------------------------------------------------------------
# Werkstoffe (1.20.0): Werkstofftabelle, Zuordnung je Teil/Koerper, Zielmassen, Zuweisung in SolidWorks
# Quellen (Stand 27.12.2026): Rahmen = gepresster Stahl-Kastenrahmen, Karosserie = Stahlblech ueber Eschenholz-Gerippe,
# Motor M24 = Graugussblock und -kopf (conceptcarz, ultimatecarpage, Classic Driver, Mercedes-Benz Classic);
# Leergewicht 2240-2400 kg (auto-motor-und-sport.de). Kennwerte sind uebliche Handbuchwerte, Gueten teils angenommen.
# ---------------------------------------------------------------------------------------------
WERKSTOFFE = {
    "stahl_blech": dict(
        name="Stahlblech (weicher Tiefziehstahl, Karosserie, Raeder, Stossstangen)", sw=["Einfacher Kohlenstoffstahl", "Unlegierter Stahl", "Plain Carbon Steel", "AISI 1020"],
        rho=7850.0, E=210.0, nu=0.30, rp=200.0, rm=330.0, k=50.0, cp=470.0, alpha=12.0,
        beleg="Stahlblech-Karosserie ueber Eschenholz-Gerippe: belegt; Guete (etwa DC01/St 12): angenommen"),
    "stahl_rahmen": dict(
        name="Rahmenstahl (gepresster Kastenrahmen, Achsen, Wellen)", sw=["Einfacher Kohlenstoffstahl", "Unlegierter Stahl", "Plain Carbon Steel", "AISI 1020"],
        rho=7850.0, E=210.0, nu=0.30, rp=355.0, rm=510.0, k=50.0, cp=470.0, alpha=12.0,
        beleg="Pressstahl-Kastenrahmen: belegt; Festigkeit (etwa S355): angenommen"),
    "grauguss": dict(
        name="Grauguss (Zylinderblock und -kopf, Kurbelgehaeuse)", sw=["Grauguss", "Gray Cast Iron", "Gusseisen"],
        rho=7200.0, E=105.0, nu=0.26, rp=0.0, rm=200.0, k=52.0, cp=460.0, alpha=10.5,
        beleg="Block und Kopf aus Gusseisen: belegt; Kennwerte etwa EN-GJL-200: Handbuch"),
    "messing": dict(
        name="Messing (Zierleisten, Spiegelarme, Lampenkappen, Kuehlergrill, verchromt/vernickelt)", sw=["Messing", "Brass"],
        rho=8440.0, E=100.0, nu=0.35, rp=200.0, rm=350.0, k=120.0, cp=380.0, alpha=20.0,
        beleg="Messing-Zierteile bei Spezial-Roadstern: belegt (Restaurierungsberichte); Verwendung je Teil: angenommen"),
    "polster": dict(
        name="Polster (Leder ueber Rosshaar/Schaum, Sitze und Armaturenbrett)", sw=["Leder", "Leather"],
        rho=1000.0, E=0.05, nu=0.40, rp=2.0, rm=10.0, k=0.15, cp=1500.0, alpha=100.0,
        beleg="Ledersitze: belegt; Kennwerte: Schaetzwerte ohne Quelle"),
}

# Teil-Muster -> (Standardwerkstoff, {Koerpername-Anfang: Werkstoff}, Zielmasse des ganzen Teils in kg)
# Zielmassen sind GESCHAETZT, damit die Summe (2300 kg) im belegten Leergewichtsbereich 2240-2400 kg liegt.
MAT_TEILE = [
    ("Teil02_Rad_*.SLDPRT",            "stahl_blech", {}, 30.0),
    ("Teil02_RadAuto*.SLDPRT",         "stahl_blech", {}, 30.0),
    ("Teil03_Fahrgestell*.SLDPRT",     "stahl_rahmen", {}, 1130.0),
    ("Teil04_Motor*.SLDPRT",           "grauguss", {}, 450.0),
    ("Teil05a_Karosserie*.SLDPRT",     "stahl_blech", {}, 240.0),
    ("Teil05b_Kotfluegel*.SLDPRT",     "stahl_blech", {}, 90.0),
    ("Teil05c_Reserveraeder*.SLDPRT",  "stahl_blech", {}, 70.0),
    ("Teil05d_Scheibe_Tueren*.SLDPRT", "stahl_blech", {"Spiegel": "messing", "Zierleiste": "messing"}, 45.0),
    ("Teil06_Innenraum*.SLDPRT",       "polster", {}, 90.0),
    ("Teil07a_Licht_Stossstangen*.SLDPRT", "stahl_blech", {"Lampe": "messing"}, 45.0),
    ("Teil07b_Kuehlergrill*.SLDPRT",   "messing", {}, 20.0),
]


def _sw_werkstoff(dbs, wkey):
    return finde_werkstoff(dbs, WERKSTOFFE[wkey]["sw"])


def _stahl_name_aus_db(dbs, schluessel):
    return finde_werkstoff(dbs, schluessel)


def bau_material():
    """Weist jedem Teil (und wo noetig jedem Koerper) den Werkstoff zu und schreibt Kennwerte als Eigenschaften.
    Vor dem Speichern wird jede Teiledatei nach _Zum_Loeschen\\Material_Sicherung kopiert (nichts geht verloren)."""
    import shutil
    sw = verbinde()
    dbs = werkstoff_datenbanken(sw)
    print("Werkstoffe zuweisen. Datenbanken:", dbs)
    sicher = os.path.join(PROJEKT, "_Zum_Loeschen", "Material_Sicherung")
    os.makedirs(sicher, exist_ok=True)
    gefunden = {}
    for wk in WERKSTOFFE:
        gefunden[wk] = _sw_werkstoff(dbs, wk)
        print("       %-12s -> SolidWorks-Bibliothek: %s" % (wk, gefunden[wk][1] if gefunden[wk] else "NICHT GEFUNDEN (nur Eigenschaften)"))
    for muster, std, ausn, ziel in MAT_TEILE:
        d = neueste_datei(muster)
        if not d:
            print("%-40s NICHT GEFUNDEN" % muster)
            continue
        print(os.path.basename(d))
        try:
            kopie = os.path.join(sicher, os.path.basename(d))
            if not os.path.exists(kopie):
                shutil.copy2(d, kopie)
            mdl, koerper = _teil_koerper(sw, d)
        except Exception as e:
            print("   Fehler beim Oeffnen/Sichern: %s" % e)
            continue

        def part_material(wk, mdl=mdl):
            g = gefunden.get(wk)
            if not g:
                return False
            r = rufe(mdl, "SetMaterialPropertyName2", konfig, g[0], g[1])
            return r
        konfig = aktive_konfig(mdl)
        print("   Konfiguration: %s" % konfig)
        r = None
        try:
            r = part_material(std)
            print("   Teilmaterial %s: %s (Rueckgabe %s)" % (std, gefunden[std][1] if gefunden.get(std) else "-", r))
        except Exception as e:
            print("   Teilmaterial nicht setzbar: %s" % e)
        genutzt = {std}
        for b in koerper:
            bn = ""
            try:
                bn = str(val(dsp(b).Name))
            except Exception:
                pass
            wk = std
            for pre, w in ausn.items():
                if bn.startswith(pre):
                    wk = w
            genutzt.add(wk)
            if wk != std and gefunden.get(wk):
                try:
                    gewaehlt = None
                    for arg in (None, NOTHING, 0):
                        try:
                            gewaehlt = dsp(b).Select2(False, arg)
                            break
                        except Exception as e1:
                            gewaehlt = "Fehler %s" % e1
                    rr = rufe(b, "SetMaterialProperty", konfig, gefunden[wk][0], gefunden[wk][1])
                    try:
                        dbv = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
                        lese = dsp(b).GetMaterialPropertyName(konfig, dbv)
                    except Exception as e2:
                        lese = "nicht lesbar: %s" % e2
                    print("   Koerper %-22s -> %s (Auswahl %s, Rueckgabe %s, Rueckgelesen %s)" % (bn, gefunden[wk][1], gewaehlt, rr, lese))
                except Exception as e:
                    print("   Koerper %-22s -> %s: nicht setzbar (%s)" % (bn, wk, e))
        masse_real = None
        try:
            try:
                mdl.ForceRebuild3(False)
            except Exception:
                pass
            mp = massprop(mdl)
            masse_real = mp.Mass
            print("   Nach Zuweisung: Dichte %.0f kg/m3, Teilwerkstoff %s" % (mp.Density, teil_werkstoff_lesen(mdl)))
        except Exception:
            pass

        def eigenschaften(mdl=mdl, std=std, genutzt=genutzt, ziel=ziel, masse_real=masse_real):
            cpm = mdl.Extension.CustomPropertyManager("")
            w = WERKSTOFFE[std]
            cpm.Add3("Werkstoff", 30, ", ".join(WERKSTOFFE[g]["name"] for g in sorted(genutzt)), 2)
            cpm.Add3("Werkstoff_Hauptteil", 30, w["name"], 2)
            cpm.Add3("E_Modul_GPa", 30, "%.3g" % w["E"], 2)
            cpm.Add3("Poissonzahl", 30, "%.2f" % w["nu"], 2)
            cpm.Add3("Dichte_kgm3", 30, "%.0f" % w["rho"], 2)
            cpm.Add3("Streckgrenze_MPa", 30, "%.0f" % w["rp"], 2)
            cpm.Add3("Zugfestigkeit_MPa", 30, "%.0f" % w["rm"], 2)
            cpm.Add3("Zielmasse_kg_geschaetzt", 30, "%.0f" % ziel, 2)
            if masse_real:
                cpm.Add3("Masse_Vollkoerper_kg", 30, "%.0f" % masse_real, 2)
            cpm.Add3("Hinweis_Werkstoff", 30, "Teil ist ein massiver Ersatzkoerper; fuer Ansys siehe 08_Fuer_Ansys\\Werkstoffe (Ersatzdichte, Ersatz-E-Modul)", 2)
        schritt("Eigenschaften", eigenschaften)
        if masse_real:
            print("   Masse mit echter Dichte (massiver Koerper): %.0f kg, Zielmasse %.0f kg" % (masse_real, ziel))
        try:
            err = mdl.SaveAs3(d, 0, 1)
            print("   Gespeichert (Fehlercode %s)" % err)
        except Exception as e:
            print("   Speichern fehlgeschlagen: %s" % e)
        try:
            sw.CloseDoc(val(mdl.GetTitle))
        except Exception:
            pass
    print("Fertig.")


def bau_matcheck():
    """Nur Lesen: oeffnet die gespeicherten Teile neu und meldet Werkstoff, Dichte und Masse (nichts wird gespeichert)."""
    sw = verbinde()
    print("Werkstoff-Pruefung (nur Lesen)")
    for muster, std, ausn, ziel in MAT_TEILE:
        d = neueste_datei(muster)
        if not d:
            print("%-40s NICHT GEFUNDEN" % muster)
            continue
        try:
            mdl, koerper = _teil_koerper(sw, d)
        except Exception as e:
            print("%-40s Fehler: %s" % (os.path.basename(d), e))
            continue
        print(os.path.basename(d))
        print("   Teilwerkstoff:", teil_werkstoff_lesen(mdl))
        try:
            mdl.ForceRebuild3(False)
        except Exception:
            pass
        try:
            mp = massprop(mdl)
            print("   Masse %.1f kg, Dichte %.1f kg/m3, Volumen %.0f cm3" % (mp.Mass, mp.Density, mp.Volume * 1e6))
        except Exception as e:
            print("   Masse nicht lesbar:", e)
        for b in koerper:
            bn = ""
            try:
                bn = str(val(dsp(b).Name))
            except Exception:
                pass
            for fn in ("GetMaterialPropertyName", "MaterialPropertyName", "GetMaterialPropertyName2"):
                try:
                    r = rufe(b, fn, aktive_konfig(mdl)) if fn != "MaterialPropertyName" else rufe(b, fn)
                    print("   Koerper %-22s %s -> %s" % (bn, fn, r))
                    break
                except Exception as e:
                    last = e
            else:
                print("   Koerper %-22s Werkstoff nicht lesbar (%s)" % (bn, last))
        try:
            sw.CloseDoc(val(mdl.GetTitle))
        except Exception:
            pass
    print("Fertig.")


def bau_swclose():
    """Beendet eine laufende SolidWorks-Sitzung, wenn kein Dokument offen ist (frischer Speicher fuer den naechsten Lauf)."""
    try:
        sw = win32com.client.GetActiveObject("SldWorks.Application")
    except Exception:
        print("SolidWorks laeuft nicht - nichts zu beenden.")
        return
    try:
        n = sw.GetDocumentCount
        n = n() if callable(n) else n
    except Exception:
        n = None
    if n:
        print("SolidWorks hat %s offene Dokumente - es wird NICHT beendet." % n)
        return
    try:
        sw.ExitApp()
        print("SolidWorks beendet.")
    except Exception as e:
        print("ExitApp fehlgeschlagen:", e)


def bau_matliste():
    """Nur Lesen: listet in den registrierten Werkstoffdatenbanken die Namen, die zu den gesuchten Stichworten passen."""
    sw = verbinde()
    dbs = werkstoff_datenbanken(sw)
    print("Registrierte Datenbanken:", dbs)
    for db in dbs:
        ns = materialnamen(db)
        print(db, "->", len(ns), "Werkstoffe")
        for key in ("stahl", "guss", "messing", "leder", "kunststoff"):
            tr = [n for n in ns if key in n.lower()]
            print("   %-8s (%d): %s" % (key, len(tr), "; ".join(tr[:40])))
    for wk in WERKSTOFFE:
        print("   Auswahl %-12s -> %s" % (wk, _sw_werkstoff(dbs, wk)))
    print("Fertig.")


def bau_matdebug():
    """Diagnose: probiert Werkstoff-Zuweisungsvarianten an Teil07b (1 Koerper) und liest nach jeder zurueck. Speichert NICHTS."""
    sw = verbinde()
    dbs = werkstoff_datenbanken(sw)
    g = _sw_werkstoff(dbs, "messing")
    print("Werkstoff Messing:", g)
    d = neueste_datei("Teil07b_Kuehlergrill*.SLDPRT")
    print("Matdebug an", d)
    mdl, koerper = _teil_koerper(sw, d)
    konfig = aktive_konfig(mdl)
    print("Konfiguration:", konfig, "| Koerper:", len(koerper))

    def lies(tag):
        try:
            mdl.ForceRebuild3(True)
        except Exception:
            pass
        try:
            dichte = massprop(mdl).Density
        except Exception as e:
            dichte = "?%s" % e
        kw = []
        for b in koerper:
            try:
                db = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
                kw.append(dsp(b).GetMaterialPropertyName(konfig, db))
            except Exception as e:
                kw.append("Fehler %s" % e)
        print("   [%s] Dichte %s | Teil %s | Koerper %s" % (tag, dichte, teil_werkstoff_lesen(mdl, konfig), kw))

    lies("Start")
    if not g:
        print("Messing nicht gefunden - Abbruch")
        return
    db_voll, name = g
    versuche = [("A Dateiname", konfig, os.path.basename(db_voll)),
                ("B leer", konfig, ""),
                ("C voll", konfig, db_voll)]
    for tag, cfg, db in versuche:
        try:
            dsp(mdl).SetMaterialPropertyName2(cfg, db, name)
        except Exception as e:
            print("   Teil-%s Fehler: %s" % (tag, e))
        lies("Teil " + tag)
    for b in koerper:
        for tag, cfg, db in versuche:
            try:
                r = dsp(b).SetMaterialProperty(cfg, db, name)
            except Exception as e:
                r = "Fehler %s" % e
            print("   Koerper-%s Rueckgabe %s" % (tag, r))
            lies("Koerper " + tag)
    try:
        sw.CloseDoc(val(mdl.GetTitle))
    except Exception:
        pass
    print("Fertig (nichts gespeichert).")


MODI = {"masse": drucke_masse, "layout": bau_layout,
        "vorschau": lambda: vorschau(os.path.join(VORSCHAU_DIR, "Layout_Vorschau.png")),
        "radvorschau": lambda: (rad_pruefen(), rad_vorschau(os.path.join(VORSCHAU_DIR, "Rad_Vorschau.png"))),
        "rad": bau_rad,
        "fgvorschau": lambda: fg_vorschau(os.path.join(VORSCHAU_DIR, "Fahrgestell_Vorschau.png")),
        "fahrgestell": bau_fahrgestell,
        "motorvorschau": lambda: mo_vorschau(os.path.join(VORSCHAU_DIR, "Motor_Vorschau.png")),
        "motor": bau_motor,
        "karvorschau": lambda: ka_vorschau(os.path.join(VORSCHAU_DIR, "Karosserie_Vorschau.png")),
        "karosserie": bau_karosserie,
        "kfvorschau": lambda: ka_vorschau(os.path.join(VORSCHAU_DIR, "Kotfluegel_Vorschau.png"), kf_elemente(), "Kotfluegel 05b", ka_elemente()),
        "kotfluegel": bau_kotfluegel,
        "rrvorschau": lambda: ka_vorschau(os.path.join(VORSCHAU_DIR, "Reserveraeder_Vorschau.png"), rr_elemente(), "Reserveraeder 05c",
                                          ka_elemente() + kf_elemente()),
        "reserveraeder": bau_reserveraeder,
        "scvorschau": lambda: ka_vorschau(os.path.join(VORSCHAU_DIR, "Scheibe_Vorschau.png"), sc_elemente()[0], "Scheibe/Tueren 05d",
                                          ka_elemente() + kf_elemente()),
        "scheibe": bau_scheibe,
        "invorschau": lambda: ka_vorschau(os.path.join(VORSCHAU_DIR, "Innenraum_Vorschau.png"), in_elemente()[0], "Innenraum 06",
                                          ka_elemente() + kf_elemente()),
        "innenraum": bau_innenraum,
        "d07vorschau": lambda: d07_vorschau(os.path.join(VORSCHAU_DIR, "Teil07a_Vorschau.png")),
        "details": bau_details,
        "grvorschau": lambda: d07_vorschau(os.path.join(VORSCHAU_DIR, "Teil07b_Vorschau.png"), *gr_elemente(), titel="Teil 07b Kuehlergrill",
                                           fenster=(-450, 450, 380, 1450)),
        "grill": bau_grill,
        "baugruppe": bau_baugruppe, "radauto": bau_radauto, "ansicht": bau_ansicht,
        "step": bau_step, "cfd": bau_cfd_modus, "ansys": bau_ansys, "matinv": bau_matinv, "material": bau_material, "matcheck": bau_matcheck, "matdebug": bau_matdebug, "matliste": bau_matliste, "swclose": bau_swclose}


def cli(argv):
    modus = argv[1].lower() if len(argv) > 1 else ""
    if modus not in MODI:
        print(VERSION)
        print('Aufruf:  python benz500k.py <modus>   (masse | vorschau | layout | radvorschau | rad | fgvorschau | fahrgestell | motorvorschau | motor | karvorschau | karosserie | kfvorschau | kotfluegel | rrvorschau | reserveraeder | scvorschau | scheibe | invorschau | innenraum | d07vorschau | details | grvorschau | grill | radauto | baugruppe | ansicht | step | cfd | ansys | matinv | material | matcheck | matdebug | matliste | swclose)')
        return 1
    if modus in ("layout", "rad", "fahrgestell", "motor", "karosserie", "kotfluegel", "reserveraeder", "scheibe", "innenraum", "details", "grill", "radauto", "baugruppe", "ansicht", "step", "cfd", "ansys", "matinv", "material", "matcheck", "matdebug", "matliste") and not SW_OK:
        sys.exit("pywin32 fehlt: pip install pywin32")
    print(VERSION, "-", modus)
    MODI[modus]()
    return 0


if __name__ == "__main__":
    sys.exit(cli(sys.argv))
