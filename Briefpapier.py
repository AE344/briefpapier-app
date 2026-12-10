#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Briefpapier  –  Briefkopf flaechenfuellend hinter PDFs legen (macOS-App)
=======================================================================
Ablauf:
  1. Brief / Rechnung / Mahnung in Word oder Excel als PDF speichern
  2. Briefpapier.app oeffnen, Dateien ins Fenster ziehen
     (PDF, Word, Excel, PowerPoint, Pages, Numbers, Keynote, JPG, PNG, GIF, HEIC …)
  3. Briefpapier anklicken  ->  "Speichern"
     Der Briefkopf wird randlos ueber die ganze Seitenflaeche hinter jede
     Seite gelegt und als neue PDF gespeichert.

Seitenformat = Format des Briefpapiers. Briefpapier mit Ueberfueller (Beschnitt bis
6 mm je Seite) wird automatisch auf A4 (210 x 297 mm) zugeschnitten. Bilder und Dokumente in anderem Format
werden in die freie weisse Flaeche eingepasst: links 2 cm, rechts 1,2 cm,
1,5 cm Abstand zu Briefkopf und Fusszeile (werden automatisch erkannt).

Briefpapier-PDF:
  - 1 Seite      -> auf allen Seiten
  - mehr Seiten  -> Seite 1 = Seite 1, Seite 2 = Seite 2 usw.;
                    weitere Dokumentseiten bekommen die letzte Briefpapier-Seite
  - Mit Beschnittzugabe (Druckerei-PDF): das Endformat (TrimBox) wird
    flaechenfuellend verwendet, Schnittmarken/Beschnitt fallen weg.

Daten: ~/Library/Application Support/Briefpapier/
       (firmen.json + Kopien der Briefpapier-PDFs)

Oberflaeche: ui.html in einem nativen Mac-Fenster (pywebview / WebKit).
Gebaut wird die App automatisch auf GitHub (.github/workflows/app-bauen.yml).
Ohne Fenster:  python3 Briefpapier.py --firma 2 Rechnung.pdf [-o Zielordner]
"""

import argparse
import base64
import json
import os
import re
import shlex
import shutil
import subprocess
import sys
import tempfile
import threading
import zipfile
from pathlib import Path

APPDIR = Path.home() / "Library" / "Application Support" / "Briefpapier"
STORE = APPDIR / "Briefpapiere"
CONFIG = APPDIR / "firmen.json"
VORSCHAU_H = 424          # Pixelhoehe der Vorschaubilder (Retina)
UPDATE_REPO = "AE344/briefpapier-app"   # hier liegen die fertigen Versionen (Releases)

try:                      # beim Bauen auf GitHub erzeugt
    from _version import VERSION
except Exception:
    VERSION = "0.0.0"


def ressource(name):
    """Pfad zu mitgelieferten Dateien – auch innerhalb der gebauten .app."""
    basis = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return basis / name


# ============================================================ Einstellungen
def lade_daten():
    daten = {"firmen": [], "zuletzt": 0, "optionen": {}}
    if CONFIG.exists():
        try:
            daten.update(json.loads(CONFIG.read_text(encoding="utf-8")))
        except Exception:
            pass
    daten["firmen"] = [f for f in daten["firmen"] if f.get("datei")]
    daten.setdefault("optionen", {})
    return daten


def speichere_daten(daten):
    APPDIR.mkdir(parents=True, exist_ok=True)
    tmp = CONFIG.with_suffix(".tmp")
    tmp.write_text(json.dumps(daten, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(CONFIG)


def pfad(firma):
    return STORE / firma["datei"]


def briefpapier_kopieren(quelle):
    """Kopiert eine PDF in den App-Ordner, gibt den neuen Dateinamen zurueck."""
    STORE.mkdir(parents=True, exist_ok=True)
    quelle = Path(quelle)
    ziel = STORE / quelle.name
    n = 2
    while ziel.exists():
        ziel = STORE / f"{quelle.stem} ({n}){quelle.suffix}"
        n += 1
    shutil.copy2(quelle, ziel)
    return ziel.name


def briefpapier_loeschen(firma):
    try:
        pfad(firma).unlink(missing_ok=True)
    except Exception:
        pass


def dateiname_sicher(text):
    t = re.sub(r'[\\/:*?"<>|]+', "", text).strip()
    return t or "Briefpapier"


# ============================================================ PDF hinterlegen
CM = 72 / 2.54                 # 1 cm in Punkt
RAND_LINKS = 2.0 * CM          # freie Flaeche: Abstand zum linken Rand
RAND_RECHTS = 1.2 * CM         # Abstand zum rechten Rand
ABSTAND_KOPF = 1.5 * CM        # Abstand unter dem Briefkopf
ABSTAND_FUSS = 1.5 * CM        # Abstand ueber der Fusszeile (bzw. zum unteren Rand)
TINTE = 225                    # Grauwert, ab dem ein Pixel als "bedruckt" gilt (0 = schwarz)
A4 = (210 * CM / 10, 297 * CM / 10)   # 210 x 297 mm in Punkt
UEBERFUELLER_MAX = 6 * CM / 10        # bis 6 mm Ueberfueller je Seite wird abgeschnitten


def endformat(bg):
    """Endformat einer Briefpapier-Seite als (links, unten, breite, hoehe) in Punkt.
    Hat die PDF umlaufend Ueberfueller (Beschnitt, z. B. 1-2 mm) und ist sonst A4,
    wird mittig auf genau 210 x 297 mm (bzw. quer) zugeschnitten."""
    t = bg.trimbox                      # ohne TrimBox: CropBox bzw. MediaBox
    l, b, w, h = float(t.left), float(t.bottom), float(t.width), float(t.height)
    for aw, ah in (A4, A4[::-1]):
        dw, dh = w - aw, h - ah
        if max(dw, dh) > 0.5 and -0.5 <= dw <= 2 * UEBERFUELLER_MAX and -0.5 <= dh <= 2 * UEBERFUELLER_MAX:
            return l + dw / 2, b + dh / 2, aw, ah
    return l, b, w, h


def _seite_graustufen(pdf, index, dpi=72):
    """Briefpapier-Seite als Graustufenbild rendern (macOS Quartz).
    Gibt (breite, hoehe, bytes_pro_zeile, pixel) zurueck, Zeile 0 = oben."""
    import Quartz
    from Foundation import NSURL
    doc = Quartz.CGPDFDocumentCreateWithURL(NSURL.fileURLWithPath_(str(pdf)))
    page = Quartz.CGPDFDocumentGetPage(doc, index + 1)
    box = Quartz.CGPDFPageGetBoxRect(page, Quartz.kCGPDFTrimBox)
    s = dpi / 72
    w, h = max(1, int(box.size.width * s)), max(1, int(box.size.height * s))
    cs = Quartz.CGColorSpaceCreateDeviceGray()
    ctx = Quartz.CGBitmapContextCreate(None, w, h, 8, 0, cs, Quartz.kCGImageAlphaNone)
    Quartz.CGContextSetGrayFillColor(ctx, 1.0, 1.0)
    Quartz.CGContextFillRect(ctx, Quartz.CGRectMake(0, 0, w, h))
    Quartz.CGContextScaleCTM(ctx, s, s)
    Quartz.CGContextTranslateCTM(ctx, -box.origin.x, -box.origin.y)
    Quartz.CGContextDrawPDFPage(ctx, page)
    img = Quartz.CGBitmapContextCreateImage(ctx)
    daten = bytes(Quartz.CGDataProviderCopyData(Quartz.CGImageGetDataProvider(img)))
    return w, h, Quartz.CGImageGetBytesPerRow(img), daten


_flaechen_cache = {}


def freie_flaeche(briefpapier_pdf, index, w, h):
    """Freie weisse Flaeche einer Briefpapier-Seite in Punkt, gemessen von oben:
    (kopf_unten, fuss_oben). Erkennt Briefkopf und Fusszeile durch Abtasten."""
    try:
        key = (str(briefpapier_pdf), Path(briefpapier_pdf).stat().st_mtime, index)
    except OSError:
        key = None
    if key in _flaechen_cache:
        return _flaechen_cache[key]
    kopf, fuss = 0.0, h                       # ohne Erkennung: ganze Seite
    try:
        pw, ph, zeile, px = _seite_graustufen(briefpapier_pdf, index)
        tinte = [min(px[y * zeile: y * zeile + pw]) < TINTE for y in range(ph)]
        oben = [y for y in range(int(ph * 0.40)) if tinte[y]]          # Briefkopf: obere 40 %
        unten = [y for y in range(int(ph * 0.75), ph) if tinte[y]]     # Fusszeile: untere 25 %
        if oben:
            kopf = (max(oben) + 1) / ph * h
        if unten:
            fuss = min(unten) / ph * h
    except Exception as e:
        print("Briefpapier konnte nicht abgetastet werden:", e)
    _flaechen_cache[key] = (kopf, fuss)
    return kopf, fuss


def _einpassen(cw, ch, w, h, kopf, fuss):
    """Skalierung und Lage, um ein cw x ch grosses Blatt in die freie Flaeche zu setzen
    (oben buendig, waagrecht mittig)."""
    x0, x1 = RAND_LINKS, w - RAND_RECHTS
    y_oben = h - (kopf + ABSTAND_KOPF)                    # PDF-Koordinaten: 0 = unten
    y_unten = (h - fuss) + ABSTAND_FUSS
    bw, bh = max(x1 - x0, 1), max(y_oben - y_unten, 1)
    s = min(bw / cw, bh / ch)
    return s, x0 + (bw - cw * s) / 2, y_oben - ch * s


def _weiss_durchsichtig(seite):
    """Inhalt im Modus 'Multiplizieren' zeichnen: Weiss wird durchsichtig,
    so scheint der Briefkopf auch hinter Bildern/Scans durch."""
    from pypdf.generic import NameObject, DictionaryObject, ContentStream
    res = seite[NameObject("/Resources")].get_object()
    eg = res.get("/ExtGState")
    if eg is None:
        eg = DictionaryObject()
        res[NameObject("/ExtGState")] = eg
    else:
        eg = eg.get_object()
    eg[NameObject("/BPmul")] = DictionaryObject({
        NameObject("/Type"): NameObject("/ExtGState"),
        NameObject("/BM"): NameObject("/Multiply")})
    cs = ContentStream(seite.get_contents(), seite.pdf)
    cs.set_data(b"/BPmul gs\n" + cs.get_data())
    seite.replace_contents(cs)


_SCHWELLE = bytes(0 if v < TINTE else 255 for v in range(256))


def inhalt_rahmen(pdf, index):
    """Wo steht auf einer Dokumentseite tatsaechlich etwas?
    (links, oben, rechts, unten) in Punkt, gemessen von links oben; None = leer/unbekannt."""
    try:
        pw, ph, zeile, px = _seite_graustufen(pdf, index)
    except Exception:
        return None
    from pypdf import PdfReader
    box = PdfReader(str(pdf)).pages[index].trimbox
    sx, sy = float(box.width) / pw, float(box.height) / ph
    l, r, o, u = pw, -1, None, None
    for y in range(ph):
        z = px[y * zeile: y * zeile + pw].translate(_SCHWELLE)
        a = z.find(b"\x00")
        if a < 0:
            continue
        if o is None:
            o = y
        u = y
        l, r = min(l, a), max(r, z.rfind(b"\x00"))
    if o is None:
        return None
    return l * sx, o * sy, (r + 1) * sx, (u + 1) * sy


def briefkopf_hinterlegen(inhalt_pdf, briefkopf_pdf, ziel, oben=False,
                          verhaeltnis=False, nur_erste=False, weiss_durchsichtig=False):
    """Jede Seite bekommt das Format des Briefpapiers.
    - Dokument, dessen Inhalt Briefkopf, Fusszeile und Raender frei laesst
      (z. B. A4-Brief aus Word): 1:1 uebernommen.
    - Sonst (Inhalt ragt in den Briefkopf, anderes Format): der Inhalt wird in die
      freie Flaeche eingepasst (links 2 cm, rechts 1,2 cm, 1,5 cm Abstand zu Briefkopf
      und Fusszeile), oben links buendig, nur verkleinert, auf allen Seiten gleich gross.
    - Bilder: als Ganzes in die freie Flaeche eingepasst.
    - Briefpapier-Seite 1 -> Seite 1, Seite 2 -> Seite 2 …, danach die letzte."""
    from pypdf import PdfReader, PdfWriter, PageObject, Transformation

    bg_seiten = PdfReader(str(briefkopf_pdf)).pages
    if weiss_durchsichtig:
        seiten = PdfWriter(clone_from=str(inhalt_pdf)).pages
    else:
        seiten = PdfReader(str(inhalt_pdf)).pages
    writer = PdfWriter()

    # ---- 1. Durchgang: Format, freie Flaeche und Inhalt jeder Seite bestimmen
    info = []
    for i, seite in enumerate(seiten):
        gedreht = bool(seite.rotation)
        if gedreht:                              # Querformat korrekt behandeln
            seite.transfer_rotation_to_content()
        bi = min(i, len(bg_seiten) - 1)
        bg = bg_seiten[bi]
        el, eb, w, h = endformat(bg)             # Endformat (Ueberfueller abgeschnitten)
        mit_bg = not (nur_erste and i > 0)
        if mit_bg:
            tb = bg.trimbox                      # abgetastet wird die ganze Seite inkl. Ueberfueller
            kopf, fuss = freie_flaeche(briefkopf_pdf, bi, float(tb.width), float(tb.height))
            versatz = float(tb.top) - (eb + h)   # Ueberfueller oben
            kopf, fuss = max(kopf - versatz, 0.0), min(fuss - versatz, h)
        else:
            kopf, fuss = 0.0, h
        rahmen = None if (weiss_durchsichtig or gedreht) else inhalt_rahmen(inhalt_pdf, i)
        info.append(dict(bg=bg, el=el, eb=eb, w=w, h=h, mit_bg=mit_bg, kopf=kopf, fuss=fuss,
                         rahmen=rahmen, cw=float(seite.mediabox.width), ch=float(seite.mediabox.height),
                         cx=float(seite.mediabox.left), cy=float(seite.mediabox.bottom)))

    # ---- Inhalt eines Dokuments (kein Bild): gemeinsamer Rahmen ueber alle Seiten
    rahmen = [d["rahmen"] for d in info if d["rahmen"]]
    gesamt = (min(r[0] for r in rahmen), min(r[1] for r in rahmen),
              max(r[2] for r in rahmen), max(r[3] for r in rahmen)) if rahmen else None

    def frei(d):                                 # freie Flaeche, gemessen von links oben
        return (RAND_LINKS, d["kopf"] + ABSTAND_KOPF, d["w"] - RAND_RECHTS,
                (d["fuss"] - ABSTAND_FUSS) if d["fuss"] < d["h"] else d["h"] - ABSTAND_FUSS)

    def passt(d):
        if not gesamt:
            return abs(d["cw"] - d["w"]) < 3 and abs(d["ch"] - d["h"]) < 3
        x0, y0, x1, y1 = frei(d)
        gleich = abs(d["cw"] - d["w"]) < 3 and abs(d["ch"] - d["h"]) < 3
        return gleich and gesamt[0] >= x0 - 2 and gesamt[2] <= x1 + 2 \
            and (not d["mit_bg"] or gesamt[1] >= y0 - 2) and gesamt[3] <= y1 + 2

    alles_passt = not weiss_durchsichtig and all(passt(d) for d in info)
    s_gemeinsam = 1.0
    if gesamt and not alles_passt:
        bw, bh = max(gesamt[2] - gesamt[0], 1), max(gesamt[3] - gesamt[1], 1)
        for d in info:
            x0, y0, x1, y1 = frei(d)
            s_gemeinsam = min(s_gemeinsam, (x1 - x0) / bw, max(y1 - y0, 1) / bh)

    # ---- 2. Durchgang: Seiten zusammensetzen
    for seite, d in zip(seiten, info):
        w, h = d["w"], d["h"]
        t_bg = Transformation().translate(-d["el"], -d["eb"])
        t_inhalt = Transformation().translate(-d["cx"], -d["cy"])
        if alles_passt:
            pass                                 # 1:1
        elif gesamt:                             # Inhaltsrahmen oben links in die freie Flaeche
            x0, y0, _, _ = frei(d)
            s = s_gemeinsam
            t_inhalt = t_inhalt.scale(s, s).translate(x0 - gesamt[0] * s,
                                                      (h - y0) - (d["ch"] - gesamt[1]) * s)
        else:                                    # Bild / unbekannt: ganze Seite einpassen
            s, tx, ty = _einpassen(d["cw"], d["ch"], w, h, d["kopf"], d["fuss"])
            t_inhalt = t_inhalt.scale(s, s).translate(tx, ty)

        neu = PageObject.create_blank_page(width=w, height=h)
        if d["mit_bg"] and not oben:             # Briefkopf dahinter
            neu.merge_transformed_page(d["bg"], t_bg)
        if weiss_durchsichtig and d["mit_bg"] and not oben:
            _weiss_durchsichtig(seite)
        neu.merge_transformed_page(seite, t_inhalt)
        if d["mit_bg"] and oben:                 # als Wasserzeichen darueber
            neu.merge_transformed_page(d["bg"], t_bg)
        writer.add_page(neu)

    writer.compress_identical_objects()
    with open(ziel, "wb") as f:
        writer.write(f)
    return Path(ziel)


# ============================================================ Umwandeln in PDF
BILD = {".jpg", ".jpeg", ".png", ".gif", ".tif", ".tiff", ".bmp", ".heic", ".heif", ".webp"}
TEXT = {".doc", ".docx", ".rtf", ".odt", ".txt", ".pages"}
TABELLE = {".xls", ".xlsx", ".xlsm", ".csv", ".ods", ".numbers"}
PRAES = {".ppt", ".pptx", ".odp", ".key"}
ALLE = {".pdf"} | BILD | TEXT | TABELLE | PRAES
DATEITYPEN = ("Dokumente und Bilder (" + ";".join("*" + e for e in sorted(ALLE)) + ")",)

def art(pfad):
    e = Path(pfad).suffix.lower()
    return ("pdf" if e == ".pdf" else "bild" if e in BILD else "text" if e in TEXT
            else "tabelle" if e in TABELLE else "praes" if e in PRAES else None)


def bild_zu_pdf(quelle, ziel):
    """Bild -> PDF (Seite = Bildgroesse) ueber das macOS-Werkzeug 'sips'
    (JPG, PNG, GIF, HEIC, TIFF …). Eingepasst wird beim Hinterlegen."""
    with tempfile.TemporaryDirectory() as td:
        roh = Path(td) / "bild.pdf"
        subprocess.run(["sips", "-s", "format", "pdf", str(quelle), "--out", str(roh)],
                       capture_output=True, timeout=120)
        if not roh.exists() or roh.stat().st_size == 0:
            raise RuntimeError("Bild konnte nicht gelesen werden.")
        shutil.copy2(roh, ziel)
    return Path(ziel)


_APPS = {   # Programm, Bundle-ID, Art des AppleScripts
    "text":    [("Microsoft Word", "com.microsoft.Word", "word"),
                ("Pages", "com.apple.iWork.Pages", "iwork")],
    "tabelle": [("Microsoft Excel", "com.microsoft.Excel", "excel"),
                ("Numbers", "com.apple.iWork.Numbers", "iwork")],
    "praes":   [("Microsoft PowerPoint", "com.microsoft.Powerpoint", "powerpoint"),
                ("Keynote", "com.apple.iWork.Keynote", "iwork")],
}
_NUR = {".pages": "Pages", ".numbers": "Numbers", ".key": "Keynote"}

_AS_RUMPF = {
    "word": [
        "tell application APP",
        "    open inF",
        "    set d to active document",
        "    save as d file name outHFS file format format PDF",
        "    close d saving no",
        "end tell"],
    "excel": [
        "tell application APP",
        "    open inF",
        "    set wb to active workbook",
        "    save workbook as wb filename outHFS file format PDF file format",
        "    close wb saving no",
        "end tell"],
    "powerpoint": [
        "tell application APP",
        "    open inF",
        "    set p to active presentation",
        "    save p in outHFS as save as PDF",
        "    close p",
        "end tell"],
    "iwork": [
        "tell application APP",
        "    set d to open inF",
        "    export d to (POSIX file outP) as PDF",
        "    close d saving no",
        "end tell"],
}


def _app_vorhanden(name):
    return any(Path(d, name + ".app").exists()
               for d in ("/Applications", str(Path.home() / "Applications")))


def _as(s):
    return '"' + str(s).replace("\\", "\\\\").replace('"', '\\"') + '"'


def _applescript(app, typ, ein, aus):
    zeilen = [f"set inF to POSIX file {_as(ein)}",
              f"set outP to {_as(aus)}",
              "set outHFS to (POSIX file outP) as string",
              f"set warAn to application {_as(app)} is running"]
    zeilen += [z.replace("APP", _as(app)) for z in _AS_RUMPF[typ]]
    zeilen.append(f"if not warAn then tell application {_as(app)} to quit")
    return "\n".join(zeilen)


def office_zu_pdf(quelle, ziel):
    """Word/Excel/PowerPoint/Pages/Numbers/Keynote -> PDF ueber die installierten Programme."""
    quelle, ziel = Path(quelle), Path(ziel)
    a = art(quelle)
    kandidaten = list(_APPS[a])
    if quelle.suffix.lower() in _NUR:
        kandidaten = [k for k in kandidaten if k[0] == _NUR[quelle.suffix.lower()]]
    versucht = []
    for app, bundle, typ in kandidaten:
        if not _app_vorhanden(app):
            continue
        versucht.append(app)
        # Im "Container" der App arbeiten -> keine Zugriffs-Rueckfragen von macOS
        container = Path.home() / "Library" / "Containers" / bundle / "Data"
        basis = container if container.exists() else Path(tempfile.gettempdir())
        arbeit = Path(tempfile.mkdtemp(prefix="briefpapier-", dir=basis))
        try:
            ein = arbeit / ("quelle" + quelle.suffix.lower())
            aus = arbeit / "ergebnis.pdf"
            shutil.copy2(quelle, ein)
            subprocess.run(["osascript", "-"], input=_applescript(app, typ, ein, aus),
                           text=True, capture_output=True, timeout=240)
            if aus.exists() and aus.stat().st_size > 0:
                shutil.move(str(aus), ziel)
                return ziel
        except Exception:
            pass
        finally:
            shutil.rmtree(arbeit, ignore_errors=True)

    # Ersatz: LibreOffice
    soffice = shutil.which("soffice")
    if not soffice and Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").exists():
        soffice = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    if soffice:
        with tempfile.TemporaryDirectory() as td:
            subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", td, str(quelle)],
                           capture_output=True, timeout=300)
            erg = Path(td) / (quelle.stem + ".pdf")
            if erg.exists():
                shutil.move(str(erg), ziel)
                return ziel

    noetig = {"text": "Microsoft Word oder Pages", "tabelle": "Microsoft Excel oder Numbers",
              "praes": "Microsoft PowerPoint oder Keynote"}[a]
    if versucht:
        raise RuntimeError(f"Umwandlung mit {' / '.join(versucht)} fehlgeschlagen. Bitte unter "
                           "Systemeinstellungen › Datenschutz & Sicherheit › Automation erlauben, "
                           "dass „Briefpapier“ diese Programme steuern darf.")
    raise RuntimeError(f"Zum Umwandeln wird {noetig} benötigt.")


def zu_pdf(quelle, ordner, briefpapier=False):
    """Unterstuetzte Datei -> PDF. Gibt (pdf_pfad, weiss_durchsichtig) zurueck."""
    quelle = Path(quelle)
    a = art(quelle)
    if a == "pdf":
        return quelle, False
    if a is None:
        raise RuntimeError(f"Dateityp {quelle.suffix or '?'} wird nicht unterstützt.")
    ziel = Path(ordner) / (quelle.stem + ".pdf")
    if a == "bild":
        return bild_zu_pdf(quelle, ziel), True
    return office_zu_pdf(quelle, ziel), False


# ============================================================ Vorschaubilder
def seitenzahl(pdf):
    try:
        from pypdf import PdfReader
        return len(PdfReader(str(pdf)).pages)
    except Exception:
        return 0


_vorschau_cache = {}


def vorschau_dataurl(pdf):
    """Erste Seite als PNG (data-URL) – ueber macOS-eigene Werkzeuge."""
    pdf = Path(pdf)
    try:
        key = (str(pdf), pdf.stat().st_mtime)
    except OSError:
        return None
    if key in _vorschau_cache:
        return _vorschau_cache[key]
    png = None
    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "v.png"
        try:
            subprocess.run(["sips", "-s", "format", "png", "-Z", str(VORSCHAU_H),
                            str(pdf), "--out", str(out)], capture_output=True, timeout=30)
            if out.exists():
                png = out.read_bytes()
            else:
                subprocess.run(["qlmanage", "-t", "-s", str(VORSCHAU_H), "-o", td, str(pdf)],
                               capture_output=True, timeout=30)
                for p in Path(td).glob("*.png"):
                    png = p.read_bytes()
        except Exception:
            pass
    url = "data:image/png;base64," + base64.b64encode(png).decode() if png else None
    _vorschau_cache[key] = url
    return url


# ============================================================ Automatische Aktualisierung
def _version_tuple(v):
    return tuple(int(x) for x in re.findall(r"\d+", str(v))) or (0,)


def _curl(args, timeout=60):
    """macOS-eigenes curl: nutzt die Zertifikate des Systems, setzt keine Quarantaene."""
    return subprocess.run(["/usr/bin/curl", "-fsSL", "--max-time", str(timeout), *args],
                          capture_output=True, timeout=timeout + 10)


def neueste_version():
    try:
        r = _curl(["-H", "Accept: application/vnd.github+json",
                   f"https://api.github.com/repos/{UPDATE_REPO}/releases/latest"], 15)
        if r.returncode:
            return None
        d = json.loads(r.stdout)
    except Exception:
        return None
    url = next((a.get("browser_download_url") for a in d.get("assets", [])
                if str(a.get("name", "")).lower().endswith(".dmg")), None)
    return {"version": str(d.get("tag_name", "")).lstrip("v"), "url": url}


def app_bundle():
    """Pfad der laufenden Briefpapier.app (nur in der gebauten App)."""
    if not getattr(sys, "frozen", False):
        return None
    for teil in Path(sys.executable).resolve().parents:
        if teil.suffix == ".app":
            return teil
    return None


def update_skript(pid, dmg, app, arbeit):
    """Shell-Skript: wartet bis die App beendet ist, tauscht sie aus, startet neu."""
    q = shlex.quote
    return f"""#!/bin/bash
while kill -0 {pid} 2>/dev/null; do sleep 0.5; done
MNT=$(mktemp -d)
if hdiutil attach -nobrowse -readonly -mountpoint "$MNT" {q(str(dmg))} >/dev/null; then
  ZIEL={q(str(app))}
  if ditto "$MNT/Briefpapier.app" "$ZIEL.neu"; then
    rm -rf "$ZIEL" && mv "$ZIEL.neu" "$ZIEL"
  fi
  rm -rf "$ZIEL.neu"
  hdiutil detach "$MNT" -quiet
  xattr -cr "$ZIEL" 2>/dev/null
fi
open {q(str(app))}
rm -rf {q(str(arbeit))}
"""


# ============================================================ Schnittstelle zur Oberflaeche
class Api:
    """Alle Funktionen, die ui.html ueber window.pywebview.api.* aufruft."""

    def __init__(self):
        self._daten = lade_daten()
        self._lock = threading.Lock()
        self.window = None

    # ---- Hilfen
    @property
    def _firmen(self):
        return self._daten["firmen"]

    def _speichern(self):
        speichere_daten(self._daten)

    def _dialog(self, art, **kw):
        import webview
        fd = getattr(webview, "FileDialog", None)
        typ = {"open": fd.OPEN if fd else webview.OPEN_DIALOG,
               "save": fd.SAVE if fd else webview.SAVE_DIALOG,
               "folder": fd.FOLDER if fd else webview.FOLDER_DIALOG}[art]
        res = self.window.create_file_dialog(typ, **kw)
        if not res:
            return []
        return [res] if isinstance(res, str) else list(res)

    def _waehle_dateien(self, mehrere=False):
        return self._dialog("open", allow_multiple=mehrere, file_types=DATEITYPEN)

    # ---- Briefpapiere
    def status(self):
        with self._lock:
            karten = []
            for f in self._firmen:
                p = pfad(f)
                karten.append({"name": f["name"], "vorschau": vorschau_dataurl(p),
                               "seiten": seitenzahl(p), "fehlt": not p.exists()})
            return {"briefpapiere": karten, "version": VERSION,
                    "auswahl": min(self._daten.get("zuletzt", 0), max(len(karten) - 1, 0)),
                    "optionen": self._daten["optionen"]}

    def _als_briefpapier(self, quelle):
        """Datei (PDF, Bild, Word …) als Briefpapier-PDF in den App-Ordner legen."""
        with tempfile.TemporaryDirectory() as td:
            pdf, _ = zu_pdf(quelle, td, briefpapier=True)
            return briefpapier_kopieren(pdf)

    def briefpapiere_ablegen(self, pfade):
        neu, fehler = 0, []
        for p in pfade:
            try:
                datei = self._als_briefpapier(p)
            except Exception as e:
                fehler.append(f"{Path(p).name}: {e}")
                continue
            with self._lock:
                self._firmen.append({"name": Path(p).stem, "datei": datei})
                self._daten["zuletzt"] = len(self._firmen) - 1
            neu += 1
        if neu:
            self._speichern()
        st = self.status()
        st["fehler"] = fehler
        return st

    def hinzufuegen(self):
        return self.briefpapiere_ablegen(self._waehle_dateien(mehrere=True))

    def tauschen(self, i):
        p = self._waehle_dateien()
        fehler = []
        if p:
            try:
                datei = self._als_briefpapier(p[0])
                with self._lock:
                    f = self._firmen[i]
                    briefpapier_loeschen(f)
                    f["datei"] = datei
                self._speichern()
            except Exception as e:
                fehler.append(f"{Path(p[0]).name}: {e}")
        st = self.status()
        st["fehler"] = fehler
        return st

    def entfernen(self, i):
        with self._lock:
            briefpapier_loeschen(self._firmen[i])
            del self._firmen[i]
            z = self._daten.get("zuletzt", 0)
            if z >= i:
                self._daten["zuletzt"] = max(z - 1, 0)
        self._speichern()
        return self.status()

    def umbenennen(self, i, name):
        with self._lock:
            self._firmen[i]["name"] = name.strip() or self._firmen[i]["name"]
        self._speichern()
        return True

    def waehlen(self, i):
        self._daten["zuletzt"] = int(i)
        self._speichern()
        return True

    def verschieben(self, von, nach):
        """Briefpapier an eine neue Position ziehen; die Auswahl bleibt beim gewaehlten Briefpapier."""
        with self._lock:
            liste = self._firmen
            gewaehlt = liste[min(self._daten.get("zuletzt", 0), len(liste) - 1)] if liste else None
            f = liste.pop(int(von))
            liste.insert(max(0, min(int(nach), len(liste))), f)
            if gewaehlt is not None:
                self._daten["zuletzt"] = next(k for k, x in enumerate(liste) if x is gewaehlt)
        self._speichern()
        return self.status()

    def optionen(self, opt):
        self._daten["optionen"].update(opt)
        self._speichern()
        return True

    def briefpapier_oeffnen(self, i):
        subprocess.run(["open", str(pfad(self._firmen[i]))])

    # ---- Dokumente
    def dokument_info(self, pfade):
        info = []
        for p in pfade:
            a = art(p)
            if a and Path(p).is_file():
                info.append({"pfad": p, "name": Path(p).name, "art": a,
                             "seiten": seitenzahl(p) if a == "pdf" else 0})
        return info

    def dokumente_waehlen(self):
        return self.dokument_info(self._waehle_dateien(mehrere=True))

    def _ein_dokument(self, q, bg, z, opt):
        """Ein Dokument (PDF, Word, Bild …) mit Briefpapier als PDF nach z schreiben."""
        with tempfile.TemporaryDirectory() as td:
            pdf, durchsichtig = zu_pdf(q, td)      # Word, Excel, Bild … -> PDF
            briefkopf_hinterlegen(pdf, bg, z,
                                  oben=bool(opt.get("oben")),
                                  nur_erste=bool(opt.get("nur_erste")),
                                  weiss_durchsichtig=durchsichtig)

    def erstellen(self, i, pfade, opt):
        """pfade in der Reihenfolge der Liste. opt["zusammen"]: alles in EINE PDF."""
        f = self._firmen[i]
        bg = pfad(f)
        if not bg.exists():
            return {"fehler": [f"Briefpapier „{f['name']}“ fehlt – bitte neu wählen."], "ok": []}
        endung = dateiname_sicher(f["name"])
        quellen = [Path(p) for p in pfade]
        zusammen = bool(opt.get("zusammen")) and len(quellen) > 1

        if len(quellen) == 1 or zusammen:
            name = f"{quellen[0].stem} - {endung}.pdf" if not zusammen \
                else f"{quellen[0].stem} und {len(quellen) - 1} weitere - {endung}.pdf"
            z = self._dialog("save", directory=str(quellen[0].parent), save_filename=name)
            if not z:
                return {"abgebrochen": True}
            ziel = Path(z[0])
            if ziel.suffix.lower() != ".pdf":
                ziel = ziel.with_suffix(".pdf")
        else:
            d = self._dialog("folder", directory=str(quellen[0].parent))
            if not d:
                return {"abgebrochen": True}

        ok, fehler = [], []
        if zusammen:
            from pypdf import PdfWriter
            writer = PdfWriter()
            with tempfile.TemporaryDirectory() as td:
                for n, q in enumerate(quellen):
                    try:
                        teil = Path(td) / f"teil{n}.pdf"
                        self._ein_dokument(q, bg, teil, opt)
                        writer.append(str(teil))
                    except Exception as e:
                        fehler.append(f"{q.name}: {e}")
                if len(writer.pages):
                    if any(ziel.resolve() == q.resolve() for q in quellen):
                        return {"ok": [], "fehler": ["Ziel ist dieselbe Datei wie ein Original"]}
                    with open(ziel, "wb") as fh:
                        writer.write(fh)
                    ok.append(str(ziel))
            return {"ok": ok, "fehler": fehler, "firma": f["name"], "zusammen": True,
                    "anzahl": len(quellen) - len(fehler)}

        ziele = [(quellen[0], ziel)] if len(quellen) == 1 else \
            [(q, Path(d[0]) / f"{q.stem} - {endung}.pdf") for q in quellen]
        for q, z in ziele:
            try:
                if z.resolve() == q.resolve():
                    raise RuntimeError("Ziel ist dieselbe Datei wie das Original")
                self._ein_dokument(q, bg, z, opt)
                ok.append(str(z))
            except Exception as e:
                fehler.append(f"{q.name}: {e}")
        return {"ok": ok, "fehler": fehler, "firma": f["name"]}

    # ---- Aktualisierung
    def update_pruefen(self):
        info = neueste_version()
        if not info or not info["url"]:
            return {"neu": False, "aktuell": VERSION}
        neu = app_bundle() is not None and _version_tuple(info["version"]) > _version_tuple(VERSION)
        return {"neu": neu, "version": info["version"], "aktuell": VERSION}

    def update_installieren(self):
        info = neueste_version()
        if not info or not info["url"]:
            return {"fehler": "Keine neue Version gefunden. Bitte Internetverbindung prüfen."}
        arbeit = Path(tempfile.mkdtemp(prefix="briefpapier-update-"))
        dmg = arbeit / "Briefpapier.dmg"
        r = _curl(["-o", str(dmg), info["url"]], 600)
        if r.returncode or not dmg.exists() or dmg.stat().st_size == 0:
            return {"fehler": "Download fehlgeschlagen. Bitte Internetverbindung prüfen."}
        app = app_bundle()
        # Nicht in "Programme" installiert oder keine Schreibrechte -> von Hand austauschen
        if app is None or "AppTranslocation" in str(app) or not os.access(app.parent, os.W_OK):
            subprocess.run(["open", str(dmg)])
            return {"manuell": True}
        skript = arbeit / "update.sh"
        skript.write_text(update_skript(os.getpid(), dmg, app, arbeit), encoding="utf-8")
        subprocess.Popen(["/bin/bash", str(skript)], start_new_session=True,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        threading.Timer(0.8, lambda: self.window.destroy()).start()   # App beenden -> Austausch
        return {"ok": True}

    def im_finder_zeigen(self, p):
        subprocess.run(["open", "-R", p])

    # ---- Export / Import (fuer weitere Macs)
    def exportieren(self):
        if not self._firmen:
            return {"fehler": "Noch keine Briefpapiere vorhanden."}
        z = self._dialog("save", save_filename="Briefpapiere.zip")
        if not z:
            return {"abgebrochen": True}
        with zipfile.ZipFile(z[0], "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("firmen.json",
                        json.dumps({"firmen": self._firmen}, ensure_ascii=False, indent=2))
            for f in self._firmen:
                if pfad(f).exists():
                    zf.write(pfad(f), "Briefpapiere/" + f["datei"])
        return {"anzahl": len(self._firmen), "pfad": z[0]}

    def importieren(self):
        z = self._dialog("open", file_types=("Briefpapier-Export (*.zip)",))
        if not z:
            return {"abgebrochen": True}
        anzahl = 0
        try:
            with zipfile.ZipFile(z[0]) as zf, tempfile.TemporaryDirectory() as td:
                neu = json.loads(zf.read("firmen.json").decode("utf-8")).get("firmen", [])
                for f in neu:
                    im_zip = "Briefpapiere/" + f.get("datei", "")
                    if im_zip not in zf.namelist():
                        continue
                    tmp = Path(td) / Path(f["datei"]).name
                    tmp.write_bytes(zf.read(im_zip))
                    with self._lock:
                        self._firmen.append({"name": f.get("name", tmp.stem),
                                             "datei": briefpapier_kopieren(tmp)})
                    anzahl += 1
        except Exception as e:
            return {"fehler": f"Import fehlgeschlagen: {e}"}
        self._speichern()
        return {"anzahl": anzahl}


# ============================================================ Start
def fenster_starten():
    import webview

    api = Api()
    window = webview.create_window(
        "Briefpapier", url=str(ressource("ui.html")), js_api=api,
        width=1180, height=860, min_size=(900, 680),
        background_color="#E3E5E8")
    api.window = window

    def dateien_ablegen(window):
        """PDFs ins Fenster ziehen -> volle Dateipfade an die Oberflaeche geben."""
        try:
            from webview.dom import DOMEventHandler

            def beim_ablegen(e):
                pfade = [f.get("pywebviewFullPath") for f in e["dataTransfer"]["files"]]
                pfade = [p for p in pfade if p]
                if pfade:
                    window.evaluate_js(f"window.dateienAbgelegt({json.dumps(pfade)})")

            window.dom.document.events.dragover += DOMEventHandler(lambda e: None, True, True)
            window.dom.document.events.drop += DOMEventHandler(beim_ablegen, True, True)
        except Exception as e:
            print("Drag & Drop nicht verfuegbar:", e)

    webview.start(dateien_ablegen, window)


def main():
    ap = argparse.ArgumentParser(description="Briefkopf flächenfüllend hinter PDFs legen")
    ap.add_argument("dateien", nargs="*", help="PDF-Dateien")
    ap.add_argument("--firma", type=int, help="Nummer des Briefpapiers (ohne Fenster)")
    ap.add_argument("-b", "--briefkopf", help="Briefkopf-PDF direkt angeben (ohne Fenster)")
    ap.add_argument("-o", "--ausgabe", help="Zielordner (Standard: neben dem Original)")
    ap.add_argument("--oben", action="store_true")
    ap.add_argument("--seitenverhaeltnis", action="store_true")
    ap.add_argument("--nur-erste", action="store_true")
    ap.add_argument("--version", action="version", version=f"Briefpapier {VERSION}")
    a, _ = ap.parse_known_args()      # macOS haengt beim App-Start eigene Argumente an

    if not a.firma and not a.briefkopf:
        fenster_starten()
        return

    if a.firma:
        liste = lade_daten()["firmen"]
        if not 1 <= a.firma <= len(liste):
            sys.exit(f"Briefpapier {a.firma} gibt es nicht (vorhanden: 1–{len(liste)}).")
        f = liste[a.firma - 1]
        bg, endung = pfad(f), dateiname_sicher(f["name"])
    else:
        bg, endung = Path(a.briefkopf), dateiname_sicher(Path(a.briefkopf).stem)
    if not bg.exists():
        sys.exit("Briefkopf-PDF nicht gefunden.")
    for d in a.dateien:
        src = Path(d).resolve()
        zielordner = Path(a.ausgabe) if a.ausgabe else src.parent
        zielordner.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory() as td:
            pdf, durchsichtig = zu_pdf(src, td)
            ziel = briefkopf_hinterlegen(pdf, bg, zielordner / f"{src.stem} - {endung}.pdf",
                                         oben=a.oben, verhaeltnis=a.seitenverhaeltnis,
                                         nur_erste=a.nur_erste, weiss_durchsichtig=durchsichtig)
        print("✓", ziel)


if __name__ == "__main__":
    main()
