"""
cron-urlaubspreise - generalisierte, token-freie Flugpreis-Abfrage.

Liest die Konfiguration (config.xlsx, Ort steht in config-pfad.json), fragt fuer jede
aktive Reise alle Routen (Abflug x Ziel)
ueber mehrere Datums-Proben im Reisezeitraum per HEADLESS Browser (Playwright) bei
Google Flights ab, filtert nach Preis-Schwelle und max. Flugdauer, und schreibt:
  - best-of.xlsx   (Reiter "Best Of" global + je Reise ein Reiter)
  - lauf.log       (pro Reise ein Eintrag)

Aufruf:
  python flugpreise.py                 # alle aktiven Reisen, headless
  python flugpreise.py --sichtbar      # sichtbarer Browser (Debug)
  python flugpreise.py --reise kenia
  python flugpreise.py --limit 4       # max. N Routen-Abfragen gesamt (schneller Test)

Dauer-Filter beide Richtungen: Pro Route/Datum wird zusaetzlich die Rueck-Richtung
(dest->orig am Rueckdatum) als eigene Suche abgefragt. Eine Route/ein Datum gilt nur
als gueltig, wenn es in BEIDEN Richtungen Fluege <= max_flugdauer gibt. dauer_rueck =
kuerzeste gueltige Rueck-Richtungs-Dauer (Naeherung: bestaetigt, dass ein gueltiger
Rueckflug existiert; keine itinerar-genaue Kopplung an den jeweiligen Preis - das waere
nur ueber den fragilen Klick-Drill-in moeglich). Kostet ~2x Abfragen pro Route/Datum.
"""
import argparse
import base64
import datetime as dt
import json
import os
import re
import sys
import time
from pathlib import Path

from playwright.sync_api import sync_playwright

import datenbank as db

BASE = Path(__file__).resolve().parent


def _pfade():
    """Zentrale Pfad-Konfiguration aus config-pfad.json im Projektordner:
    'zielordner' = Ordner fuer alle Dateien, 'config' und 'best_of_datei' =
    Dateinamen relativ zum Zielordner."""
    zeiger = BASE / "config-pfad.json"
    if zeiger.exists():
        return json.loads(zeiger.read_text(encoding="utf-8-sig"))
    return {}


def _abs(p, standard):
    """Pfad aufloesen: absolut wird direkt verwendet, relativ gilt relativ zu BASE."""
    p = p or standard
    return Path(p) if Path(p).is_absolute() else BASE / p


PFADE = _pfade()
ZIEL = _abs(PFADE.get("zielordner"), ".")
CONFIG = ZIEL / PFADE.get("config", "config.json")


def _ja(v):
    return str(v).strip().lower() in ("ja", "j", "x", "wahr", "true", "1")


def _liste(v):
    return [t.strip() for t in str(v or "").split(",") if t.strip()]


def _naechte(v):
    """Naechte 'min, max' tolerant lesen: '10-13', '10, 13', '10 bis 13', '10;13' oder eine
    einzelne Zahl. Excel speichert '10,13' (deutsches Komma) als Dezimalzahl 10.13 und
    '10-13' bzw. '8-11' als Datum - beides wird zurueckuebersetzt."""
    if isinstance(v, (dt.datetime, dt.date)):
        # Excel macht aus '8-11' ein Datum (08.11.) und aus '10-13' Monat/Jahr (Okt. 2013)
        if v.day == 1 and v.year != dt.date.today().year:
            v = f"{v.month}-{v.year % 100}"
        else:
            v = f"{v.day}-{v.month}"
    elif isinstance(v, float) and not v.is_integer():
        v = f"{v:.2f}".replace(".", ",")
    elif isinstance(v, float):
        v = int(v)
    zahlen = [int(z) for z in re.findall(r"\d+", str(v or ""))]
    if not zahlen:
        return [7, 7]
    if len(zahlen) == 1:
        return [zahlen[0], zahlen[0]]
    return sorted(zahlen[:2])


def _ziele_mit_aufenthalt(v):
    """Zerlegt 'SFO (72), HNL(48), MNL' in (['SFO','HNL','MNL'], [72, 48, None]).
    Die Klammer-Angabe ist der Mindestaufenthalt in Stunden (Hopping); ohne Klammer None."""
    codes, stunden = [], []
    for t in _liste(v):
        m = re.match(r"^(.*?)\s*\((\d+)\)$", t)
        if m:
            codes.append(re.sub(r"\s*/\s*", "/", m.group(1).strip()))
            stunden.append(int(m.group(2)))
        else:
            codes.append(re.sub(r"\s*/\s*", "/", t))
            stunden.append(None)
    return codes, stunden


def lade_config(pfad):
    """Laedt die Konfiguration aus config.xlsx (Reiter 'Reisen' + 'Einstellungen')
    und liefert dieselbe Struktur wie frueher die config.json. Ein .json-Pfad wird
    weiterhin direkt geladen (Fallback/Altbestand)."""
    if pfad.suffix.lower() == ".json":
        return _normalisiere(json.loads(pfad.read_text(encoding="utf-8-sig")))

    from openpyxl import load_workbook
    # OneDrive/Excel koennen die Datei kurzzeitig sperren: ein paar Versuche mit Wartezeit
    for versuch in range(4):
        try:
            wb = load_workbook(pfad, data_only=True, read_only=True)
            break
        except PermissionError:
            if versuch == 3:
                raise
            time.sleep(5)

    einst = {}
    for row in wb["Einstellungen"].iter_rows(min_row=2, values_only=True):
        if row and row[0] is not None:
            einst[str(row[0]).strip()] = row[1]

    hopping_default_h = int(einst.get("hopping_min_aufenthalt_h", 48))

    konstellationen = []
    blatt = "Reisen" if "Reisen" in wb.sheetnames else "Konstellationen"  # alter Reitername als Fallback
    zeilen = wb[blatt].iter_rows(values_only=True)
    header = [str(h).strip().lower() if h is not None else "" for h in next(zeilen)]
    for row in zeilen:
        d = dict(zip(header, row))
        if not d.get("name"):
            continue
        ziele, aufenthalt = _ziele_mit_aufenthalt(d.get("ziele"))
        k = {
            "name": str(d["name"]).strip(),
            "aktiv": _ja(d.get("aktiv")),
            "typ": str(d.get("typ") or "return").strip().lower(),
            "ziele": ziele,
            "zeitraum": str(d.get("zeitraum") or "").strip(),
            "naechte": _naechte(d.get("naechte")),
        }
        if k["typ"] == "hopping":
            # Mindestaufenthalt je Station in Stunden; ohne Klammer-Angabe gilt der Default
            k["min_aufenthalt_h"] = [s if s is not None else hopping_default_h for s in aufenthalt]
        if d.get("schwelle_eur") is not None:
            k["schwelle_eur"] = float(d["schwelle_eur"])
        if d.get("personen"):
            k["personen"] = int(d["personen"])
        if d.get("max_flugdauer_h"):
            k["max_flugdauer_h_pro_richtung"] = float(d["max_flugdauer_h"])
        konstellationen.append(k)
    wb.close()

    return {
        "waehrung": str(einst.get("waehrung", "EUR")).strip(),
        "abflug": _liste(einst.get("abflug")),
        "job": {"zeitplan": {
            "frequenz_stunden": int(einst.get("frequenz_stunden", 1)),
            "verpasste_nachholen": _ja(einst.get("verpasste_nachholen")),
        }},
        "ausgaben": {
            "best_of_excel": {
                "datei": str(einst.get("best_of_datei", "best-of.xlsx")).strip(),
                "n": int(einst.get("n_best", 3)),
            },
            "log_datei": str(einst.get("log_datei", "lauf.log")).strip(),
        },
        "hopping_min_aufenthalt_h": hopping_default_h,
        "max_laufzeit_min": int(einst.get("max_laufzeit_min", SOFT_DEADLINE_STANDARD_MIN)),
        "konstellationen": konstellationen,
    }

def _gh_env(repo):
    """Umgebung fuer gh-Aufrufe mit dem Token des Repo-Besitzers, unabhaengig davon,
    welches gh-Konto gerade aktiv ist (fremdes Konto ohne Schreibrecht -> GitHub meldet 404).
    None = aktives Konto verwenden."""
    import subprocess
    t = subprocess.run(["gh", "auth", "token", "--user", repo.split("/")[0]],
                       capture_output=True, text=True, timeout=30,
                       creationflags=subprocess.CREATE_NO_WINDOW)
    if t.returncode == 0 and t.stdout.strip():
        return {**os.environ, "GH_TOKEN": t.stdout.strip()}
    return None


def lade_aktuelle_config():
    """Konfiguration aus der Datenbank (gepflegt in der Desktop-App). Ist die Datenbank
    noch leer, wird einmalig die bisherige Konfiguration uebernommen: zuletzt von der
    Web-App geladene config-web.json, sonst config.xlsx."""
    if db.ist_leer():
        cache = BASE / "config-web.json"
        if cache.exists():
            db.importiere_config(_normalisiere(json.loads(cache.read_text(encoding="utf-8-sig"))))
        elif CONFIG.exists():
            db.importiere_config(lade_config(CONFIG))
    return db.config_dict()


def _normalisiere(cfg):
    """Gleiche Toleranz wie beim Excel-Import, damit die JSON-Config robust bleibt."""
    for k in cfg.get("konstellationen", []):
        k["naechte"] = _naechte(k.get("naechte"))
        k.setdefault("typ", "return")
        k.setdefault("aktiv", True)
    cfg.setdefault("abflug", [])
    cfg.setdefault("ausgaben", {}).setdefault("best_of_excel", {}).setdefault("n", 3)
    cfg["ausgaben"].setdefault("log_datei", "lauf.log")
    cfg.setdefault("job", {}).setdefault("zeitplan", {"frequenz_minuten": 60, "verpasste_nachholen": True})
    return cfg


# --- bekannter, funktionierender tfs-Bauplan (FRA->MBA, 2026-08-08 / 2026-08-22) ---
# Zwei Legs mit FIXEN Feldlaengen: Datum (10), Flughafen (3). Daher Byte-Ersetzung moeglich.
_TEMPLATE_TFS = (
    "CBwQAhoeEgoyMDI2LTA4LTA4agcIARIDRlJBcgcIARIDTUJBGh4SCjIwMjYtMDgtMjJqBwgBEgN"
    "NQkFyBwgBEgNGUkFAAUgBcAGCAQsI____________AZgBAQ")
_TEMPLATE = base64.urlsafe_b64decode(_TEMPLATE_TFS + "=" * (-len(_TEMPLATE_TFS) % 4))
# Byte-Positionen (aus Dekodierung verifiziert):
_POS = {"dep_date": 8, "out_orig": 24, "out_dest": 33,
        "ret_date": 40, "ret_orig": 56, "ret_dest": 65}

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36")


def starte_browser(p, sichtbar=False):
    """Chromium starten. Seit 12/2026 liefert Google Flights dem alten Headless-Modus
    (headless-shell) und erkennbar automatisierten Browsern nur noch leere Seiten. Daher:
    neuer Headless-Modus (channel 'chromium') ohne das Automatisierungs-Merkmal."""
    return p.chromium.launch(headless=not sichtbar, channel="chromium",
                             args=["--disable-blink-features=AutomationControlled"])


def ua_fuer(browser):
    """User-Agent passend zur echten Browser-Version (ohne 'HeadlessChrome')."""
    haupt = browser.version.split(".")[0]
    return UA.replace("126.0.0.0", f"{haupt}.0.0.0")

# Soft-Deadline pro Reise: bricht kontrolliert ab, BEVOR die Windows-Aufgabe
# den Lauf nach 30 Min hart killt. So werden Teilergebnis, Marker-Ersetzung und State
# noch sauber geschrieben (statt mitten im Lauf verloren zu gehen).
SOFT_DEADLINE_STANDARD_MIN = 24   # in der config.xlsx ueberschreibbar:
                                  # Einstellungen -> max_laufzeit_min


def append_log(log_path, line):
    with log_path.open("a", encoding="utf-8") as f:
        f.write(line + "\n")
        f.flush()
    print(line)


def tag_trenner_falls_noetig(log_path):
    """Setzt zwei Strich-Zeilen vor den ersten Eintrag eines neuen Tages,
    um Tageswechsel im Log optisch klar abzusetzen."""
    if not log_path.exists():
        return
    zeilen = [z for z in log_path.read_text(encoding="utf-8").splitlines() if z.strip()]
    if not zeilen:
        return
    if set(zeilen[-1].strip()) == {"-"}:
        return  # Log endet bereits mit einem Trenner
    letztes_datum = None
    for z in reversed(zeilen):
        if set(z.strip()) == {"-"}:
            continue
        letztes_datum = z[:10]  # fuehrendes YYYY-MM-DD des letzten Eintrags
        break
    if letztes_datum == dt.date.today().isoformat():
        return  # heute wurde bereits etwas geloggt -> kein neuer Tag
    with log_path.open("a", encoding="utf-8") as f:
        f.write(("-" * 80 + "\n") * 2)


def bereinige_marker(log_path):
    """Entfernt verwaiste 'LAEUFT'-Zeilen frueherer Laeufe, die abgewuergt wurden
    (z. B. PC-Standby oder Zeitlimit), bevor sie ihre finale Zeile schreiben konnten.
    Da immer nur eine Instanz laeuft, ist jede beim Start vorhandene LAEUFT-Zeile verwaist."""
    if not log_path.exists():
        return
    zeilen = log_path.read_text(encoding="utf-8").splitlines(keepends=True)
    behalten = [z for z in zeilen if "| Status: LAEUFT |" not in z]
    if len(behalten) != len(zeilen):
        log_path.write_text("".join(behalten), encoding="utf-8")


def rolliere_log(log_path, tage=7):
    """Haelt das Log rollierend auf den gleichen Zeitraum wie die Historie in Excel/App:
    Eintraege aelter als 'tage' Tage werden entfernt (das Log ist chronologisch, also
    wird einfach der alte Anfang abgeschnitten, inklusive verwaister Tages-Trenner)."""
    if not log_path.exists():
        return
    grenze = (dt.date.today() - dt.timedelta(days=tage - 1)).isoformat()
    text = log_path.read_text(encoding="utf-8", errors="replace")
    sauber = text.replace("\x00", "")  # NUL-Reste aus frueheren Schreib-Kollisionen tilgen
    zeilen = [z for z in sauber.splitlines(keepends=True) if z.strip("\n\r ")]
    idx = None
    for i, z in enumerate(zeilen):
        d = z[:10]
        if len(d) == 10 and d[4:5] == "-" and d >= grenze:
            idx = i
            break
    neu = "".join(zeilen[idx:]) if idx is not None else ""
    if neu != text:
        log_path.write_text(neu, encoding="utf-8")


def schreibe_lauf_marker(log_path, line):
    """Schreibt eine provisorische 'LAEUFT'-Zeile ans Ende und liefert die Byte-Position
    VOR der Zeile zurueck, damit sie spaeter exakt ersetzt/entfernt werden kann."""
    pos = log_path.stat().st_size if log_path.exists() else 0
    append_log(log_path, line)
    return pos


def ersetze_lauf_marker(log_path, pos, line=None):
    """Ersetzt die zuvor geschriebene LAEUFT-Markerzeile durch die finale Zeile (oder
    entfernt sie, wenn line None ist). Sucht die Markerzeile im aktuellen Inhalt statt
    blind an einer Byte-Position zu schreiben - robust gegen zwischenzeitliche
    Log-Aenderungen durch parallele Laeufe (frueher entstanden dadurch NUL-Luecken)."""
    zeilen = []
    if log_path.exists():
        zeilen = log_path.read_text(encoding="utf-8").splitlines(keepends=True)
    marker = "| Status: LAEUFT |"
    if line is not None and line.count(" | ") >= 2:
        # eigenen Marker anhand des Reise-Namens finden (parallele Laeufe moeglich)
        marker = "| " + line.split(" | ")[1] + " " + marker
    idx = next((i for i in range(len(zeilen) - 1, -1, -1)
                if marker in zeilen[i]), None)
    if idx is None:
        idx = next((i for i in range(len(zeilen) - 1, -1, -1)
                    if "| Status: LAEUFT |" in zeilen[i]), None)
    if idx is not None:
        del zeilen[idx]
    if line is not None:
        zeilen.append(line + "\n")
    log_path.write_text("".join(zeilen), encoding="utf-8")
    if line is not None:
        print(line)


def build_tfs(orig: str, dest: str, dep: str, ret: str) -> str:
    """Baut den tfs-Parameter fuer eine Route (orig->dest) mit Hin-/Rueckdatum (YYYY-MM-DD)."""
    b = bytearray(_TEMPLATE)
    def put(pos, s, n):
        b[pos:pos + n] = s.encode()
    put(_POS["dep_date"], dep, 10)
    put(_POS["out_orig"], orig, 3)
    put(_POS["out_dest"], dest, 3)
    put(_POS["ret_date"], ret, 10)
    put(_POS["ret_orig"], dest, 3)
    put(_POS["ret_dest"], orig, 3)
    return base64.urlsafe_b64encode(bytes(b)).decode().rstrip("=")


def search_url(orig, dest, dep, ret):
    return "https://www.google.com/travel/flights/search?tfs=" + build_tfs(orig, dest, dep, ret)


def build_tfs_legs(legs, trip_typ):
    """Baut den tfs-Parameter fuer beliebige Etappen [(orig, dest, dep), ...].
    trip_typ: 1 = Hin+Rueck, 2 = One-Way, 3 = Multi-City. Der Etappen-Block (Bytes 4-35)
    und das Trip-Typ-Byte (letztes Byte, Feld 19) stammen aus dem verifizierten Template."""
    teile = [_TEMPLATE[:4]]
    for orig, dest, dep in legs:
        leg = bytearray(_TEMPLATE[4:36])
        leg[4:14] = dep.encode()
        leg[20:23] = orig.encode()
        leg[29:32] = dest.encode()
        teile.append(bytes(leg))
    teile.append(_TEMPLATE[68:-1] + bytes([trip_typ]))
    return base64.urlsafe_b64encode(b"".join(teile)).decode().rstrip("=")


def search_url_oneway(orig, dest, dep):
    return "https://www.google.com/travel/flights/search?tfs=" + build_tfs_legs([(orig, dest, dep)], 2)


def search_url_kette(legs):
    """Multi-City-Suche mit allen Etappen vorbefuellt - als Buchungs-Link je Ketten-Angebot."""
    return "https://www.google.com/travel/flights/search?tfs=" + build_tfs_legs(legs, 3)


_DATUM = re.compile(r"(\d{1,4})[.\-/](\d{1,2})[.\-/](\d{2,4})")


def _parse_datum(m):
    a, b, c = m.groups()
    if len(a) == 4:                      # ISO: JJJJ-MM-TT
        jahr, monat, tag = int(a), int(b), int(c)
    else:                                # TT.MM.JJJJ
        tag, monat, jahr = int(a), int(b), int(c)
        if jahr < 100:
            jahr += 2000
    return dt.date(jahr, monat, tag)


def parse_zeitraum(s: str):
    """'08.08.2026-28.08.2026' -> (date, date). Toleriert '.', '-' und '/' als Trenner
    innerhalb eines Datums sowie ISO-Schreibweise ('2026-08-08 bis 2026-08-28'), damit
    Tippfehler wie '18-10.2026' den Lauf nicht abbrechen."""
    treffer = list(_DATUM.finditer(str(s or "")))
    if len(treffer) != 2:
        raise ValueError(f"Zeitraum '{s}' nicht lesbar - erwartet z. B. '18.10.2026-31.10.2026'")
    start, ende = (_parse_datum(m) for m in treffer)
    if ende < start:
        start, ende = ende, start
    return start, ende


def datums_proben(zeitraum, naechte, schritt_tage=4):
    """Erzeugt (dep, ret)-Paare im Fenster: dep gestuft, naechte = [min, max]."""
    start, ende = parse_zeitraum(zeitraum)
    nmin, nmax = naechte
    paare = []
    dep = start
    while dep <= ende:
        for n in sorted({nmin, nmax}):
            ret = dep + dt.timedelta(days=n)
            if ret <= ende:
                paare.append((dep.isoformat(), ret.isoformat()))
        dep += dt.timedelta(days=schritt_tage)
    return paare


def raster_kacheln(von, bis, nmin, nmax, heute=None):
    """Mittelpunkte (dep, ret) fuer Datumsraster-Abfragen. Google liefert je Abfrage ein
    7x7-Raster (Abflug +-3 Tage x Rueckflug +-3 Tage). Die Kacheln decken ALLE Varianten
    ab: jeder Abflugtag im Fenster x jede Naechtezahl nmin..nmax, Rueckflug im Fenster."""
    heute = heute or dt.date.today()
    erster = max(von, heute + dt.timedelta(days=1))
    offen = {(erster + dt.timedelta(days=i), erster + dt.timedelta(days=i + n))
             for i in range(max(0, (bis - erster).days + 1)) for n in range(nmin, nmax + 1)
             if erster + dt.timedelta(days=i + n) <= bis}
    kacheln = []
    while offen:
        d0, r0 = min(offen)
        kacheln.append((d0 + dt.timedelta(days=3), r0 + dt.timedelta(days=3)))
        offen = {(d, r) for d, r in offen
                 if not (0 <= (d - d0).days <= 6 and 0 <= (r - r0).days <= 6)}
    return kacheln


def varianten(von, bis, nmin, nmax, heute=None):
    """Alle gueltigen (dep, ret)-Paare im Fenster (Abflug ab morgen)."""
    heute = heute or dt.date.today()
    erster = max(von, heute + dt.timedelta(days=1))
    return [(erster + dt.timedelta(days=i), erster + dt.timedelta(days=i + n))
            for i in range(max(0, (bis - erster).days + 1)) for n in range(nmin, nmax + 1)
            if erster + dt.timedelta(days=i + n) <= bis]


def _parse_raster(text):
    """GetCalendarGrid-Antwort (batchexecute) -> [(dep, ret, preis)]."""
    zellen = []
    for zeile in text.splitlines():
        if not zeile.startswith('[["wrb.fr"'):
            continue
        try:
            innen = json.loads(json.loads(zeile)[0][2])
        except (ValueError, TypeError, IndexError):
            continue
        for e in (innen[1] if len(innen) > 1 and innen[1] else []):
            try:
                preis = e[2][0][1]
            except (TypeError, IndexError):
                preis = None
            if isinstance(preis, (int, float)) and 30 <= preis <= 50000:
                zellen.append((e[0], e[1], int(preis)))
    return zellen


def query_raster(page, orig, dest, dep, ret):
    """Datumsraster um (dep, ret): oeffnet die Suche, klickt 'Kalender' und liest die
    Antwort von GetCalendarGrid mit. None = nichts erhalten (blockiert/geaendert)."""
    return _kalender_abfrage(page, search_url(orig, dest, dep, ret), "Kalender", "GetCalendarGrid")


def query_preisgrafik(page, orig, dest, dep):
    """One-Way-Preise je Abflugtag (Google 'Preisgrafik', ca. dep-7 bis dep+52 Tage).
    Liefert {iso_datum: preis} oder None (nichts erhalten)."""
    z = _kalender_abfrage(page, search_url_oneway(orig, dest, dep), "Preisgrafik", "GetCalendarGraph")
    return None if z is None else {d: p for d, _, p in z}


def _kalender_abfrage(page, url, knopf_name, rpc):
    """Oeffnet die Suche, klickt den Kalender-/Grafik-Knopf und liest die RPC-Antwort mit."""
    for versuch in range(2):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(2000)
            handle_consent(page)
            knopf = page.get_by_role("button", name=knopf_name).first
            for _ in range(2):  # Google zeigt gelegentlich "Es ist ein Fehler aufgetreten / Neu laden"
                try:
                    knopf.wait_for(state="visible", timeout=20000)
                    break
                except Exception:
                    neu = page.get_by_role("button", name="Neu laden")
                    if not neu.count():
                        raise
                    neu.first.click()
            knopf.wait_for(state="visible", timeout=5000)
            with page.expect_response(lambda r: rpc in r.url, timeout=25000) as info:
                knopf.click()
            zellen = _parse_raster(info.value.text())
            page.keyboard.press("Escape")
            if zellen:
                return zellen
        except Exception:
            pass
        page.wait_for_timeout(2000 + 2000 * versuch)
    return None


def _airline(text):
    """'KLM, Kenya AirwaysDurchgefuehrt von KLM Cityhopper' -> 'KLM, Kenya Airways'."""
    return re.split(r"Durchgef|Operated by", text)[0].strip(" ,·")[:60]


_DUR = re.compile(r"(\d+)\s*Std\.?(?:\s*(\d+)\s*Min)?")  # "17 Std." (glatt) ODER "14 Std. 45 Min."
_PRICE = re.compile(r"(\d[\d.]{0,5})\s?€")  # auch zweistellige One-Way-Preise (z. B. 78 €)
_STOPS = re.compile(r"(\d+)\s*Stopp")  # "1 Stopp" / "2 Stopps"; Nonstop = 0


def dur_to_min(text):
    """Groesste 'X Std. Y Min.'-Angabe = Gesamt-Bruttodauer (Layover ist immer kuerzer)."""
    best = None
    for m in _DUR.finditer(text):
        h = int(m.group(1)); mi = int(m.group(2) or 0)
        val = h * 60 + mi
        if best is None or val > best:
            best = val
    return best


def handle_consent(page):
    """Google-Cookie-Einwilligung ablehnen. Die Seite (consent.google.com, 'Bevor du zu Google
    weitergehst') laedt teils langsam - daher auf den Knopf warten statt nur einmal zu zaehlen."""
    if "consent." not in page.url and page.locator("text=/Bevor (Sie fortfahren|du zu Google)/").count() == 0:
        return False
    for label in ["Alle ablehnen", "Reject all", "Alle akzeptieren", "Accept all"]:
        btn = page.get_by_role("button", name=label).first
        try:
            btn.wait_for(state="attached", timeout=15000 if label == "Alle ablehnen" else 2000)
        except Exception:
            continue
        try:
            btn.click(timeout=10000)
            page.wait_for_url(lambda u: "consent." not in u, timeout=20000)
        except Exception:
            pass
        page.wait_for_timeout(2000)
        return True
    return False


def query_route(page, orig, dest, dep, ret):
    """Liefert Liste von Angeboten [{preis, dauer_hin_min, airline}] fuer eine Route+Datum."""
    url = search_url(orig, dest, dep, ret)
    geladen = False
    for attempt in range(2):  # ein Retry bei traegem Laden
        page.goto(url, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2500)
        handle_consent(page)
        try:
            page.wait_for_selector("text=/\\d[\\d.]*\\s?€/", timeout=20000)
            geladen = True
            break
        except Exception:
            page.wait_for_timeout(1500)
    if not geladen:
        return None  # nichts geladen / blockiert
    page.wait_for_timeout(1500)

    angebote = []
    # Flug-Ergebnisse sind Listeneintraege; aria-label enthaelt Dauer+Preis+Airline.
    items = page.locator("li").all()
    for it in items:
        try:
            txt = (it.get_attribute("aria-label") or "") + " " + it.inner_text()
        except Exception:
            continue
        # Nur echte Round-Trip-Ergebniskarten (Marker "Hin und zur[ueck]") akzeptieren -
        # schliesst Fragmente/Teilstrecken aus, die unmoegliche Mini-Dauern (z.B. 2h) liefern.
        if "€" not in txt or "Std" not in txt or "Hin und zur" not in txt:
            continue
        pm = _PRICE.search(txt)
        dh = dur_to_min(txt)
        if not pm or dh is None:
            continue
        preis = int(pm.group(1).replace(".", ""))
        if not (100 <= preis <= 20000):
            continue
        air = ""
        # Airline = Zeile direkt vor der ersten Gesamtdauer-Zeile ("X Std.").
        # In der Ergebniskarte steht der Carrier (ggf. mehrere bei Codeshare) genau dort,
        # nach den Uhrzeiten und vor der Dauer. Generisch statt fester Carrier-Liste.
        zeilen = [l.strip() for l in txt.splitlines() if l.strip()]
        for i, l in enumerate(zeilen):
            if re.match(r"^\d+\s*Std", l):
                if i > 0 and not any(ch.isdigit() for ch in zeilen[i - 1]):
                    air = _airline(zeilen[i - 1])
                break
        sm = _STOPS.search(txt)
        umstiege = int(sm.group(1)) if sm else (0 if "Nonstop" in txt else None)
        angebote.append({"preis": preis, "dauer_hin_min": dh, "airline": air, "umstiege": umstiege})
    # dedupe + sort
    seen, out = set(), []
    for a in sorted(angebote, key=lambda x: x["preis"]):
        key = (a["preis"], a["dauer_hin_min"], a["umstiege"])
        if key not in seen:
            seen.add(key); out.append(a)
    return out


def query_leg(page, orig, dest, dep):
    """Liefert One-Way-Angebote [{preis, dauer_hin_min, airline, umstiege}] fuer eine Etappe."""
    url = search_url_oneway(orig, dest, dep)
    geladen = False
    for attempt in range(2):
        page.goto(url, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2500)
        handle_consent(page)
        try:
            page.wait_for_selector("text=/\\d[\\d.]*\\s?€/", timeout=20000)
            geladen = True
            break
        except Exception:
            page.wait_for_timeout(1500)
    if not geladen:
        return None
    page.wait_for_timeout(1500)

    angebote = []
    for it in page.locator("li").all():
        try:
            txt = (it.get_attribute("aria-label") or "") + " " + it.inner_text()
        except Exception:
            continue
        # Echte Ergebniskarten enthalten beide Flughafencodes (z. B. "FRA–SFO");
        # das schliesst Vorschlags-/Fragment-Zeilen aus.
        if "€" not in txt or "Std" not in txt or orig not in txt or dest not in txt:
            continue
        pm = _PRICE.search(txt)
        dh = dur_to_min(txt)
        if not pm or dh is None:
            continue
        preis = int(pm.group(1).replace(".", ""))
        if not (30 <= preis <= 20000):  # One-Way-Etappen koennen guenstig sein
            continue
        air = ""
        zeilen = [l.strip() for l in txt.splitlines() if l.strip()]
        for i, l in enumerate(zeilen):
            if re.match(r"^\d+\s*Std", l):
                if i > 0 and not any(ch.isdigit() for ch in zeilen[i - 1]):
                    air = _airline(zeilen[i - 1])
                break
        sm = _STOPS.search(txt)
        umstiege = int(sm.group(1)) if sm else (0 if "Nonstop" in txt else None)
        angebote.append({"preis": preis, "dauer_hin_min": dh, "airline": air, "umstiege": umstiege})
    seen, out = set(), []
    for a in sorted(angebote, key=lambda x: x["preis"]):
        key = (a["preis"], a["dauer_hin_min"], a["umstiege"])
        if key not in seen:
            seen.add(key); out.append(a)
    return out


def hopping_proben(k, schritt_tage):
    """Startdaten fuer eine Hopping-Kette: gestuft im Zeitraum, sodass die Kette
    (Flugtage + Mindestaufenthalte) noch komplett ins Fenster passt. Max. 4 Proben."""
    start, ende = parse_zeitraum(k["zeitraum"])
    aufenthalt = k.get("min_aufenthalt_h", [])
    grob = sum(1 + -(-h // 24) for h in aufenthalt) + 2  # je Station Flugtag + Aufenthalt, + Rueckflug
    if k.get("naechte"):
        grob = max(grob, min(k["naechte"]))  # Mindest-Gesamtdauer der Reise
    proben = []
    d = start
    while d + dt.timedelta(days=grob) <= ende and len(proben) < 4:
        proben.append(d)
        d += dt.timedelta(days=max(schritt_tage, 2))
    return proben


def bepreise_kette(page, k, abf, startdatum, maxdauer_min, schwelle, cache):
    """Bepreist alle Varianten einer Hopping-Kette ab 'abf': Alternativen je Station
    stehen per '/' im Ziel (z. B. 'SFO/LAX'); jede Kombination ist eine eigene Kette.
    Liefert (dict variante->angebot, neue_abfragen, blockierte)."""
    import itertools
    alternativen = [z.split("/") for z in k["ziele"]]
    kombis = list(itertools.product(*alternativen))
    if len(kombis) > 12:
        print(f"[!] {k['name']}: {len(kombis)} Ketten-Varianten - nur die ersten 12 werden bepreist.")
        kombis = kombis[:12]
    ergebnisse = {}
    n_gesamt, blockiert_gesamt = 0, 0
    for stationen in kombis:
        kette, n, b = _bepreise_feste_kette(page, k, abf, startdatum, list(stationen),
                                            maxdauer_min, schwelle, cache)
        n_gesamt += n
        blockiert_gesamt += b
        if kette:
            ergebnisse[kette["dest"]] = kette
    return ergebnisse, n_gesamt, blockiert_gesamt


def _bepreise_feste_kette(page, k, abf, startdatum, stationen, maxdauer_min, schwelle, cache):
    """Bepreist EINE konkrete Kette (feste Stationsfolge): jede Etappe als One-Way-Suche,
    Folgetermine aus Ankunftstag + Mindestaufenthalt (tagesgenau, +6 h Puffer fuer
    Abflugzeit/Zeitzonen). Liefert (angebot|None, neue_abfragen, blockierte)."""
    aufenthalt = k.get("min_aufenthalt_h", [48] * len(stationen))
    naechte = k.get("naechte") or []
    nmin = min(naechte) if naechte else None
    nmax = max(naechte) if naechte else None
    _, zeitraum_ende = parse_zeitraum(k["zeitraum"])
    legs = [(abf, stationen[0])] + list(zip(stationen, stationen[1:])) + [(stationen[-1], abf)]
    dep = startdatum
    etappen, geplant = [], []
    n_abfragen = 0
    ende = None
    for i, (von, nach) in enumerate(legs):
        if i == len(stationen) and nmin is not None and (dep - startdatum).days < nmin - 1:
            # Kette kuerzer als Mindest-Gesamtdauer: Aufenthalt an der letzten Station
            # verlaengern, sodass die Rueckkehr fruehestens nach nmin Naechten liegt.
            dep = startdatum + dt.timedelta(days=nmin - 1)
        datum = dep.isoformat()
        key = (von, nach, datum)
        if key in cache:
            angebote = cache[key]
            if angebote is None:
                return None, n_abfragen, 0  # Fehlschlag bereits gezaehlt (gleiche Etappe)
        else:
            angebote = query_leg(page, von, nach, datum)
            n_abfragen += 1
            if angebote is None:
                # Google-Aussetzer: kurz warten und einmal wiederholen
                page.wait_for_timeout(8000)
                angebote = query_leg(page, von, nach, datum)
                n_abfragen += 1
            cache[key] = angebote
            if angebote is None:
                return None, n_abfragen, 1
        gueltig = [a for a in angebote if a["dauer_hin_min"] <= maxdauer_min]
        if not gueltig:
            return None, n_abfragen, 0
        best = min(gueltig, key=lambda a: a["preis"])
        etappen.append({"von": von, "nach": nach, "datum": datum, "preis": best["preis"],
                        "dauer_min": best["dauer_hin_min"], "umstiege": best["umstiege"],
                        "airline": best["airline"]})
        geplant.append((von, nach, datum))
        ankunft = dep + dt.timedelta(days=-(-(best["dauer_hin_min"] + 360) // 1440))
        if i < len(stationen):
            dep = ankunft + dt.timedelta(days=-(-aufenthalt[i] // 24))
        else:
            ende = ankunft
    if ende > zeitraum_ende:
        return None, n_abfragen, 0  # Kette passt nicht mehr ins Reisefenster
    if nmax is not None and (ende - startdatum).days > nmax:
        return None, n_abfragen, 0  # Gesamtdauer ueber dem Maximum aus 'Naechte'
    preis = sum(e["preis"] for e in etappen)
    airlines = ", ".join(dict.fromkeys(e["airline"] for e in etappen if e["airline"]))
    return ({
        "orig": abf, "dest": "-".join(stationen), "preis": preis,
        "dauer_hin_min": etappen[0]["dauer_min"], "dauer_rueck_min": etappen[-1]["dauer_min"],
        "airline": airlines[:60],
        "umstiege_hin": etappen[0]["umstiege"], "umstiege_rueck": etappen[-1]["umstiege"],
        "reisetage": (ende - startdatum).days,
        "dep": startdatum.isoformat(), "ret": ende.isoformat(),
        "unter": (schwelle is not None and preis < schwelle),
        "etappen": etappen,
        "url": search_url_kette(geplant),
    }, n_abfragen, 0)


def exportiere(veroeffentlichen=True):
    """Alle Ausgaben aus der Datenbank erzeugen: best-of.xlsx, best-of.html, statische
    Web-App (index.html + daten.json) im Zielordner und optional auf GitHub Pages.
    Wird nach jedem Lauf und auf Knopfdruck aus der Desktop-App aufgerufen."""
    cfg = db.config_dict()
    aktive = [k for k in cfg["konstellationen"] if k.get("aktiv")]
    n_best = cfg["ausgaben"]["best_of_excel"]["n"]
    gesamt = db.bestpreise()
    historie = db.tagesbestpreise(HISTORIE_TAGE)
    schwellen = {k["name"]: k.get("schwelle_eur") for k in aktive}
    ZIEL.mkdir(parents=True, exist_ok=True)
    schreibe_excel(ZIEL / PFADE.get("best_of_datei", "best-of.xlsx"), gesamt, n_best, historie)
    schreibe_html(ZIEL / PFADE.get("best_of_html", "best-of.html"), gesamt, n_best, historie, schwellen)
    daten = baue_daten(gesamt, n_best, historie, schwellen)
    # Fuer die Handy-Seite: Reisefenster und alle Varianten (Preiskalender) je aktiver Reise
    nach_name = {r["name"]: r for r in db.reisen(nur_aktive=True)}
    for k in daten["konstellationen"]:
        r = nach_name.get(k["name"])
        if not r:
            continue
        k.update(von=r["von"], bis=r["bis"], naechte=[r["naechte_min"], r["naechte_max"]], typ=r["typ"])
        k["varianten"] = [{"o": v["orig"], "d": v["dest"], "dep": v["dep"], "ret": v["ret"], "n": v["naechte"],
                           "p": v["preis"], "g": 1 if v["geprueft"] else 0, "a": v["abgefragt"]}
                          for v in db.preis_matrix(r["id"])]
    schreibe_web(ZIEL, daten)
    if veroeffentlichen and PFADE.get("github_pages_repo"):
        veroeffentliche_web(PFADE["github_pages_repo"], daten)
    return daten


def pruefe_kombi(page, orig, dest, dep, ret, maxdauer_min):
    """Detailsuche fuer eine Variante (Hin- und Rueckrichtung je eine Suche).
    -> (angebot|None, blockiert: bool). None ohne Blockade = keine Verbindung im Dauer-Limit."""
    angebote = query_route(page, orig, dest, dep, ret)
    if angebote is None:
        return None, True
    # Rueck-Richtung als eigene Suche (dest->orig am Rueckdatum): liefert zuverlaessig die
    # Rueckflug-Dauern, ohne fragiles Klicken.
    rueck = query_route(page, dest, orig, ret, dep)
    if rueck is None:
        return None, True
    rueck_valid = [(r["dauer_hin_min"], r["umstiege"]) for r in rueck if r["dauer_hin_min"] <= maxdauer_min]
    hin_valid = [a for a in angebote if a["dauer_hin_min"] <= maxdauer_min]
    if not rueck_valid or not hin_valid:
        return None, False
    best_rueck, umstiege_rueck = min(rueck_valid, key=lambda x: x[0])
    a = min(hin_valid, key=lambda x: x["preis"])
    return {"orig": orig, "dest": dest, "dep": dep, "ret": ret, "preis": a["preis"],
            "dauer_hin_min": a["dauer_hin_min"], "dauer_rueck_min": best_rueck,
            "umstiege_hin": a["umstiege"], "umstiege_rueck": umstiege_rueck, "airline": a["airline"],
            "reisetage": (dt.date.fromisoformat(ret) - dt.date.fromisoformat(dep)).days,
            "url": search_url(orig, dest, dep, ret)}, False


def query_multi(page, legs):
    """Multi-City-Suche: Gesamtpreise (Feld 'gesamte Reise') mit Daten der ersten Etappe.
    -> [{preis, dauer_hin_min, airline, umstiege}] oder None (nichts geladen)."""
    url = search_url_kette(legs)
    orig, dest = legs[0][0], legs[0][1]
    for versuch in range(2):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(2500)
            handle_consent(page)
            page.wait_for_selector("li >> text=/gesamte Reise/", timeout=45000)  # laedt langsamer als Hin/Rueck
            page.wait_for_timeout(1500)
            break
        except Exception:
            page.wait_for_timeout(3000)
    else:
        return None
    out = []
    for it in page.locator("li").all():
        try:
            txt = (it.get_attribute("aria-label") or "") + " " + it.inner_text()
        except Exception:
            continue
        if "gesamte Reise" not in txt or orig not in txt or dest not in txt:
            continue
        pm, dh = _PRICE.search(txt), dur_to_min(txt)
        if not pm or dh is None:
            continue
        air = ""
        zeilen = [l.strip() for l in txt.splitlines() if l.strip()]
        for i, l in enumerate(zeilen):
            if re.match(r"^\d+\s*Std", l):
                if i > 0 and not any(ch.isdigit() for ch in zeilen[i - 1]):
                    air = _airline(zeilen[i - 1])
                break
        sm = _STOPS.search(txt)
        out.append({"preis": int(pm.group(1).replace(".", "")), "dauer_hin_min": dh, "airline": air,
                    "umstiege": int(sm.group(1)) if sm else (0 if "Nonstop" in txt else None)})
    return sorted(out, key=lambda a: a["preis"])


def gabel_ziele(k):
    """Gabelflug: ziele = [Hinflugziel(e), Rueckflugort(e)], Alternativen mit '/'."""
    z = k["ziele"]
    return z[0].split("/"), (z[1] if len(z) > 1 else z[0]).split("/")


def suche_link(typ, orig, dest, dep, ret):
    """Google-Suchlink fuer eine Variante; beim Gabelflug ist dest 'HIN-RUECK' (z. B. BKK-SGN)."""
    if typ == "gabel" and "-" in dest:
        hin, rueck = dest.split("-", 1)
        return search_url_kette([(orig, hin, dep), (rueck, orig, ret)])
    if typ == "oneway":
        return search_url_oneway(orig, dest, dep)
    return search_url(orig, dest, dep, ret)


def gabel_preise(page, abflug, hin, rueck, von, bis, nmin, nmax):
    """Preisgrafiken je Hinflug (Heimat -> Hinziel) und Rueckflug (Rueckort -> Heimat),
    kombiniert zu allen Varianten im Fenster: [(orig, 'HIN-RUECK', dep, ret, summe)].
    Liefert (zellen, abfragen, fehlgeschlagen)."""
    def grafik(o, d, ab, bis_):
        preise, n, fehl = {}, 0, 0
        start = ab
        while start <= bis_:  # eine Grafik deckt ~52 Tage nach dem Startdatum ab
            n += 1
            g = query_preisgrafik(page, o, d, start.isoformat())
            if g is None:
                page.wait_for_timeout(6000)
                n += 1
                g = query_preisgrafik(page, o, d, start.isoformat())
            if g is None:
                fehl += 1
            else:
                preise.update(g)
            start += dt.timedelta(days=50)
        return preise, n, fehl
    morgen = dt.date.today() + dt.timedelta(days=1)
    erster = max(von, morgen)
    hinp, rueckp, n_ges, fehl_ges = {}, {}, 0, 0
    for a in abflug:
        for h in hin:
            hinp[(a, h)], n, f = grafik(a, h, erster, bis - dt.timedelta(days=nmin))
            n_ges += n; fehl_ges += f
        for r in rueck:
            rueckp[(r, a)], n, f = grafik(r, a, erster + dt.timedelta(days=nmin), bis)
            n_ges += n; fehl_ges += f
    zellen = []
    for dep, ret in varianten(von, bis, nmin, nmax):
        for a in abflug:
            for h in hin:
                ph = hinp[(a, h)].get(dep.isoformat())
                if ph is None:
                    continue
                for r in rueck:
                    pr = rueckp[(r, a)].get(ret.isoformat())
                    if pr is not None:
                        zellen.append((a, f"{h}-{r}", dep.isoformat(), ret.isoformat(), ph + pr))
    return zellen, n_ges, fehl_ges


def pruefe_gabel(page, orig, dest, dep, ret, maxdauer_min, mit_multi=True):
    """Detailpruefung einer Gabelflug-Variante: Hin- und Rueckflug als Einzelflug und
    (optional) als Multi-City-Ticket; das Guenstigere gewinnt. -> (angebot|None, blockiert)."""
    hin, rueck = dest.split("-", 1)
    h = query_leg(page, orig, hin, dep)
    r = query_leg(page, rueck, orig, ret) if h is not None else None
    if h is None or r is None:
        return None, True
    h = [a for a in h if a["dauer_hin_min"] <= maxdauer_min]
    r = [a for a in r if a["dauer_hin_min"] <= maxdauer_min]
    if not h or not r:
        return None, False
    bh, br = min(h, key=lambda a: a["preis"]), min(r, key=lambda a: a["preis"])
    preis, ticket = bh["preis"] + br["preis"], "Einzelflüge"
    airline = ", ".join(dict.fromkeys(x for x in (bh["airline"], br["airline"]) if x))
    dauer_hin, umst_hin = bh["dauer_hin_min"], bh["umstiege"]
    if mit_multi:
        m = query_multi(page, [(orig, hin, dep), (rueck, orig, ret)])
        m = [a for a in (m or []) if a["dauer_hin_min"] <= maxdauer_min]
        if m and m[0]["preis"] < preis:
            preis, ticket, airline = m[0]["preis"], "Multi-City-Ticket", m[0]["airline"]
            dauer_hin, umst_hin = m[0]["dauer_hin_min"], m[0]["umstiege"]
    etappen = [{"von": orig, "nach": hin, "datum": dep, "preis": bh["preis"], "dauer_min": bh["dauer_hin_min"],
                "umstiege": bh["umstiege"], "airline": bh["airline"]},
               {"von": rueck, "nach": orig, "datum": ret, "preis": br["preis"], "dauer_min": br["dauer_hin_min"],
                "umstiege": br["umstiege"], "airline": br["airline"]}]
    return {"orig": orig, "dest": dest, "dep": dep, "ret": ret, "preis": preis,
            "dauer_hin_min": dauer_hin, "dauer_rueck_min": br["dauer_hin_min"],
            "umstiege_hin": umst_hin, "umstiege_rueck": br["umstiege"], "airline": f"{airline[:40]} ({ticket})",
            "reisetage": (dt.date.fromisoformat(ret) - dt.date.fromisoformat(dep)).days,
            "etappen": etappen, "url": suche_link("gabel", orig, dest, dep, ret)}, False


def _kandidaten(zellen, n_top):
    """Welche Raster-Varianten im Detail pruefen: die guenstigste je Route plus die
    insgesamt guenstigsten - als Liste nach Preis, mit Reserve fuer zu lange Fluege."""
    sortiert = sorted(zellen, key=lambda z: z[4])
    gewaehlt, routen = [], set()
    for z in sortiert:
        if (z[0], z[1]) not in routen:
            routen.add((z[0], z[1]))
            gewaehlt.append(z)
    for z in sortiert:
        if len(gewaehlt) >= len(routen) + n_top * 2:
            break
        if z not in gewaehlt:
            gewaehlt.append(z)
    return sorted(gewaehlt, key=lambda z: z[4])


def _sperre():
    """Nur ein Abfrage-Lauf gleichzeitig (Task, Desktop-App, Hand-Start). Die Sperre
    gehoert dem Prozess und faellt mit ihm weg - auch bei Absturz."""
    import msvcrt
    f = open(BASE / "lauf.lock", "a+")
    try:
        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        f.close()
        return None
    return f


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sichtbar", action="store_true", help="Browser sichtbar (Debug)")
    ap.add_argument("--reise", "--konstellation", dest="reise", help="nur diese Reise")
    ap.add_argument("--alle", action="store_true", help="alle aktiven Reisen nacheinander, ohne Zeitbudget")
    ap.add_argument("--limit", type=int, default=0, help="max. Abfragen gesamt (Test)")
    ap.add_argument("--schritt-tage", type=int, default=None,
                    help="Abstand der Startdaten bei Hopping-Reisen (Standard: Einstellung)")
    ap.add_argument("--nur-export", action="store_true",
                    help="nichts abfragen, nur Excel/HTML/statische Seite aus der Datenbank erzeugen")
    ap.add_argument("--keine-veroeffentlichung", action="store_true", help="nicht nach GitHub Pages hochladen")
    args = ap.parse_args()
    if args.nur_export:
        exportiere(veroeffentlichen=not args.keine_veroeffentlichung)
        return

    zeit = lambda: dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")  # noqa: E731
    cfg = lade_aktuelle_config()
    einst = db.einstellungen()
    if args.schritt_tage is None:
        args.schritt_tage = cfg.get("schritt_tage", 4)
    log_path = BASE / cfg["ausgaben"].get("log_datei", "lauf.log")
    sperre = _sperre()
    if sperre is None:
        print("Es laeuft bereits eine Abfrage - abgebrochen.")
        return
    abflug = cfg["abflug"]
    budget_s = cfg.get("max_laufzeit_min", SOFT_DEADLINE_STANDARD_MIN) * 60
    bereinige_marker(log_path)  # verwaiste LAEUFT-Zeilen abgewuergter Laeufe entfernen
    db.bereinige_laeufe()       # dito in der Datenbank
    rolliere_log(log_path)
    nach_name = {k["name"]: k for k in cfg["konstellationen"]}

    if args.reise:
        konst = [k for k in cfg["konstellationen"] if k["name"] == args.reise]
    else:
        ws = db.warteschlange(einst)
        konst = [nach_name[w["name"]] for w in ws if (w["faellig"] or args.alle) and w["name"] in nach_name]
        if not konst:
            tag_trenner_falls_noetig(log_path)
            append_log(log_path, f"{zeit()} | - | Status: NICHTS_ZU_TUN | "
                       f"Keine Reise faellig (Mindestabstand {einst.get('min_abstand_h', 3)} h).")
            print("Keine Reise faellig.")
            return

    state_path = BASE / "state.json"  # nur noch: Fortsetzungs-Offsets von Hopping-Reisen
    try:
        resume = json.loads(state_path.read_text(encoding="utf-8-sig")).get("resume", {})
    except (OSError, ValueError):
        resume = {}

    t_lauf = time.time()
    gesamt_abfragen = 0

    # Notbremse: haengt Playwright/Chromium (kein Timeout greift), beendet sich der Prozess
    # spaetestens 20 Min nach dem Zeitbudget. Sonst haelt er die Sperre (lauf.lock) stundenlang.
    import threading
    harte_grenze = budget_s * (len(konst) if (args.alle or args.reise) else 1) + 20 * 60

    def _notbremse():
        try:
            append_log(log_path, f"{zeit()} | - | Status: ABGEBROCHEN | Lauf hing laenger als "
                                 f"{harte_grenze // 60} Min und wurde beendet.")
        finally:
            os._exit(3)
    wachhund = threading.Timer(harte_grenze, _notbremse)
    wachhund.daemon = True
    wachhund.start()

    with sync_playwright() as p:
        browser = starte_browser(p, sichtbar=args.sichtbar)
        ctx = browser.new_context(user_agent=ua_fuer(browser), locale="de-DE", timezone_id="Europe/Berlin",
                                  viewport={"width": 1366, "height": 900})
        page = ctx.new_page()

        for nr, k in enumerate(konst):
            if args.limit and gesamt_abfragen >= args.limit:
                break
            if not (args.reise or args.alle):
                # Zeitbudget gilt fuer den ganzen Lauf: neue Reise nur, wenn noch genug Zeit bleibt.
                if nr > 0 and time.time() - t_lauf > budget_s - 6 * 60:
                    break
                deadline = t_lauf + budget_s
            else:
                deadline = time.time() + budget_s
            name = k["name"]
            ziele = k["ziele"]
            schwelle = k.get("schwelle_eur")
            maxdauer_min = k.get("max_flugdauer_h_pro_richtung", 99) * 60

            tag_trenner_falls_noetig(log_path)
            marker_pos = schreibe_lauf_marker(log_path, f"{zeit()} | {name} | Status: LAEUFT | Abfrage laeuft gerade ...")
            lauf_id = db.lauf_beginnen(k.get("id"), name, "manuell" if args.reise else "task")
            print(f"[{zeit()[11:]}] {name}", flush=True)
            funde, zellen = [], []
            t0 = time.time()
            abfragen = gueltige = blockiert = 0
            abgebrochen = False
            status, hinweis = "OK", ""

            def ueberspringen(st, txt):
                ersetze_lauf_marker(log_path, marker_pos, f"{zeit()} | {name} | Status: {st} | {txt}")
                db.lauf_beenden(lauf_id, st, hinweis=txt)

            try:
                von, bis = parse_zeitraum(k["zeitraum"])
            except ValueError as e:
                ueberspringen("KONFIG_FEHLER", str(e))
                continue
            if bis < dt.date.today():
                ueberspringen("ZEITRAUM_VERGANGEN", f"Reisefenster {k['zeitraum']} liegt in der Vergangenheit.")
                continue

            try:
                if k["typ"] == "hopping":
                    combos = [(abf, probe) for probe in hopping_proben(k, args.schritt_tage) for abf in abflug]
                    if not combos:
                        ueberspringen("KONFIG_FEHLER", "keine Startdaten im Reisefenster - Zeitraum/Naechte pruefen")
                        continue
                    start = resume.get(name, 0) if resume.get(name, 0) < len(combos) else 0
                    leg_cache = {}
                    verarbeitet = 0
                    for abf, probe in combos[start:]:
                        if time.time() > deadline or (args.limit and gesamt_abfragen >= args.limit):
                            abgebrochen = True
                            break
                        abfragen += 1
                        verarbeitet += 1
                        ketten, n_neu, n_blockiert = bepreise_kette(page, k, abf, probe, maxdauer_min, schwelle, leg_cache)
                        gesamt_abfragen += n_neu
                        blockiert += n_blockiert
                        for kv in ketten.values():
                            gueltige += 1
                            funde.append(kv)
                    if abgebrochen and start + verarbeitet < len(combos):
                        resume[name] = start + verarbeitet
                    else:
                        resume.pop(name, None)
                elif k["typ"] == "oneway":
                    # Nur Hinflug: Reisefenster = moegliche Abflugtage. Je Route eine Preisgrafik
                    # (ca. 60 Tage auf einmal), danach Detailpruefung der guenstigsten Tage.
                    erster = max(von, dt.date.today() + dt.timedelta(days=1))
                    tage = {(erster + dt.timedelta(days=i)).isoformat() for i in range((bis - erster).days + 1)}
                    n_top = einst.get("pruefen_top", 6)
                    for orig in abflug:
                        for dest in [x for z in ziele for x in z.split("/")]:
                            start = erster
                            while start <= bis:
                                if time.time() > deadline:
                                    abgebrochen = True
                                    break
                                abfragen += 1
                                gesamt_abfragen += 1
                                g = query_preisgrafik(page, orig, dest, start.isoformat())
                                if g is None:
                                    page.wait_for_timeout(6000)
                                    gesamt_abfragen += 1
                                    g = query_preisgrafik(page, orig, dest, start.isoformat())
                                if g is None:
                                    blockiert += 1
                                else:
                                    zellen.extend((orig, dest, d, d, p) for d, p in g.items() if d in tage)
                                start += dt.timedelta(days=50)
                    gueltige = len(zellen)
                    db.speichere_raster(lauf_id, k.get("id"), zellen)
                    erfolge = 0
                    for orig, dest, dep, _, _ in _kandidaten(zellen, n_top):
                        if erfolge >= n_top + len({(z[0], z[1]) for z in zellen}) or time.time() > deadline:
                            break
                        gesamt_abfragen += 1
                        angebote = query_leg(page, orig, dest, dep)
                        if angebote is None:
                            blockiert += 1
                            continue
                        ok = [a for a in angebote if a["dauer_hin_min"] <= maxdauer_min]
                        if ok:
                            a = ok[0]
                            erfolge += 1
                            funde.append({"orig": orig, "dest": dest, "dep": dep, "ret": dep, "preis": a["preis"],
                                          "dauer_hin_min": a["dauer_hin_min"], "dauer_rueck_min": None,
                                          "umstiege_hin": a["umstiege"], "umstiege_rueck": None,
                                          "airline": a["airline"], "reisetage": 0,
                                          "url": search_url_oneway(orig, dest, dep)})
                    hinweis = f"{len(tage)} Abflugtage, {gueltige} mit Preis, {len(funde)} geprueft"
                elif k["typ"] == "gabel":
                    nmin, nmax = k.get("naechte", [7, 7])
                    var = varianten(von, bis, nmin, nmax)
                    if not var:
                        ueberspringen("KONFIG_FEHLER", f"Naechte {nmin}-{nmax} passen nicht in das Reisefenster "
                                      f"{k['zeitraum']} - Zeitraum verlaengern oder Naechte verringern")
                        continue
                    hin, rueck = gabel_ziele(k)
                    n_top = einst.get("pruefen_top", 6)
                    # 1) Preisgrafiken: je Hinflug- und Rueckflug-Strecke eine Abfrage fuer alle Tage
                    zellen, n, fehl = gabel_preise(page, abflug, hin, rueck, von, bis, nmin, nmax)
                    abfragen += n
                    gesamt_abfragen += n
                    blockiert += fehl
                    gueltige = len(zellen)
                    db.speichere_raster(lauf_id, k.get("id"), zellen)
                    # 2) Detailpruefung: Einzelfluege + (fuer die guenstigsten) Multi-City-Ticket
                    routen_n = len({(z[0], z[1]) for z in zellen})
                    erfolge = 0
                    for orig, dest, dep, ret, _ in _kandidaten(zellen, n_top):
                        if erfolge >= n_top + min(routen_n, 8) or time.time() > deadline:
                            abgebrochen = abgebrochen or time.time() > deadline
                            break
                        mit_multi = erfolge < n_top
                        gesamt_abfragen += 3 if mit_multi else 2
                        angebot, blk = pruefe_gabel(page, orig, dest, dep, ret, maxdauer_min, mit_multi)
                        if blk:
                            blockiert += 1
                        if angebot:
                            erfolge += 1
                            funde.append(angebot)
                    hinweis = f"{len(var)} Reisedaten, {gueltige} Varianten mit Preis, {len(funde)} geprueft"
                else:
                    nmin, nmax = k.get("naechte", [7, 7])
                    var = {(d.isoformat(), r.isoformat()) for d, r in varianten(von, bis, nmin, nmax)}
                    kacheln = raster_kacheln(von, bis, nmin, nmax)
                    if not kacheln:
                        ueberspringen("KONFIG_FEHLER", f"Naechte {nmin}-{nmax} passen nicht in das Reisefenster "
                                      f"{k['zeitraum']} - Zeitraum verlaengern oder Naechte verringern")
                        continue
                    n_top = einst.get("pruefen_top", 6)
                    reserve = n_top * 25  # Sekunden fuer die Detailpruefung freihalten
                    # 1) Datumsraster: je Route und Kachel eine Abfrage, liefert bis zu 49 Varianten
                    # Fehlgeschlagene Raster (Google-Aussetzer) am Ende einmal wiederholen.
                    aufgaben = [(o, d, c) for o in abflug for d in ziele for c in kacheln]
                    for runde in range(2):
                        fehlgeschlagen = []
                        for orig, dest, (dc, rc) in aufgaben:
                            if time.time() > deadline - reserve or (args.limit and gesamt_abfragen >= args.limit):
                                abgebrochen = True
                                break
                            if runde == 0:
                                abfragen += 1
                            gesamt_abfragen += 1
                            z = query_raster(page, orig, dest, dc.isoformat(), rc.isoformat())
                            if z is None:
                                fehlgeschlagen.append((orig, dest, (dc, rc)))
                                continue
                            zellen.extend((orig, dest, d, r, pr) for d, r, pr in z if (d, r) in var)
                        if abgebrochen or not fehlgeschlagen:
                            break
                        aufgaben = fehlgeschlagen
                        page.wait_for_timeout(5000)
                    blockiert += len(fehlgeschlagen) if not abgebrochen else 0
                    # Doppelte (ueberlappende Kacheln): guenstigsten behalten
                    eindeutig = {}
                    for z in zellen:
                        if z[:4] not in eindeutig or z[4] < eindeutig[z[:4]][4]:
                            eindeutig[z[:4]] = z
                    zellen = list(eindeutig.values())
                    gueltige = len(zellen)
                    db.speichere_raster(lauf_id, k.get("id"), zellen)
                    # 2) Detailpruefung der guenstigsten Varianten (Dauer-Limit, Airline, Umstiege)
                    erfolge = 0
                    for orig, dest, dep, ret, _ in _kandidaten(zellen, n_top):
                        if erfolge >= n_top + len({(z[0], z[1]) for z in zellen}) or time.time() > deadline:
                            break
                        gesamt_abfragen += 2
                        angebot, blk = pruefe_kombi(page, orig, dest, dep, ret, maxdauer_min)
                        if blk:
                            blockiert += 1
                        if angebot:
                            erfolge += 1
                            funde.append(angebot)
                    hinweis = f"{len(var)} Varianten, {gueltige} mit Preis, {len(funde)} geprueft"
            except Exception as e:
                status = "FEHLER"
                hinweis = str(e).splitlines()[0][:120] if str(e) else ""

            dauer_s = int(time.time() - t0)
            bestf = min(funde, key=lambda a: a["preis"], default=None)
            if status != "FEHLER":
                if gueltige == 0 and blockiert:
                    status, hinweis = "BLOCKIERT", f"{blockiert} Abfragen ohne Ergebnis (evtl. Captcha)"
                elif gueltige == 0:
                    status = "KEINE_TREFFER"
                elif abgebrochen:
                    status = "TEILWEISE"
                    hinweis = f"Zeitlimit erreicht - {hinweis}"
                if blockiert and status != "BLOCKIERT":
                    hinweis += f" | {blockiert} Abfragen ohne Ergebnis"
            verworfen = db.speichere_angebote(lauf_id, k.get("id"), funde)
            if verworfen:
                hinweis += f" | {len(verworfen)} Ausreisser verworfen (max {max(a['preis'] for a in verworfen)} EUR)"
            db.lauf_beenden(lauf_id, status if abfragen else "UEBERSPRUNGEN", abfragen, gueltige, blockiert,
                            bestf["preis"] if bestf else None, hinweis)
            if abfragen:
                ersetze_lauf_marker(log_path, marker_pos,
                    f"{zeit()} | {name} | Status: {status} | Routen: {abfragen} | gueltige Treffer: {gueltige} | "
                    f"guenstigster: {str(bestf['preis']) + ' EUR (' + bestf['orig'] + '->' + bestf['dest'] + ')' if bestf else '-'}"
                    f" | Dauer: {dauer_s}s | {hinweis}")
            else:
                ersetze_lauf_marker(log_path, marker_pos, None)
            print(f"  {status}: {hinweis}", flush=True)
            state_path.write_text(json.dumps({"resume": resume}), encoding="utf-8")

        browser.close()

    # Bestpreise, Verlauf und alle Ausgaben werden aus der Datenbank abgeleitet.
    exportiere(veroeffentlichen=not args.keine_veroeffentlichung)
    print(f"Fertig. Abfragen: {gesamt_abfragen}.")


def schreibe_excel(xlsx_path, best_pro_konst, n_best, historie=None):
    historie = historie or []
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    HEAD  = PatternFill("solid", fgColor="2F5496"); HEADF  = Font(bold=True, color="FFFFFF")
    HIN   = PatternFill("solid", fgColor="1F6B3A"); HINF   = Font(bold=True, color="FFFFFF")
    RUECK = PatternFill("solid", fgColor="7B3F00"); RUECKF = Font(bold=True, color="FFFFFF")
    GREEN = PatternFill("solid", fgColor="C6EFCE")
    RED   = Font(bold=True, color="C00000")           # Direktfluege (0 Umstiege) hervorheben
    ROSE  = PatternFill("solid", fgColor="FFEAF0")     # sehr leichter Rosé-Ton als Hintergrund
    CENTER = Alignment(horizontal="center", vertical="center")
    stand = dt.datetime.now().strftime("%Y-%m-%dT%H:%M")

    def mark_direkt(ws, gruppen):
        """gruppen = Liste von (umstiege_spalte, [zu_faerbende_spalten]).
        Ist die Umstiege-Zelle einer Richtung 0 (Direktflug/Nonstop), werden alle
        Spalten dieser Richtung (Datum, Dauer, Umstiege) rot + sehr leicht rosé hinterlegt."""
        row = ws.max_row
        for umst_col, cols in gruppen:
            if ws.cell(row=row, column=umst_col).value == 0:
                for col in cols:
                    cell = ws.cell(row=row, column=col)
                    cell.font = RED
                    cell.fill = ROSE

    def gruppenheader(ws, meta):
        """meta = Liste von (Gruppenname, Farbe, Schrift, [Spaltennamen]).
           Schreibt Zeile 1 (Gruppenbezeichnungen, zusammengefasst) und Zeile 2 (Spaltennamen)."""
        col = 1
        for gruppe, fill, font, cols in meta:
            n = len(cols)
            if gruppe:
                start = get_column_letter(col)
                end   = get_column_letter(col + n - 1)
                ws.merge_cells(f"{start}1:{end}1")
                c = ws[f"{start}1"]
                c.value = gruppe; c.fill = fill; c.font = font; c.alignment = CENTER
            else:
                for i in range(n):
                    c = ws.cell(row=1, column=col + i)
                    c.fill = fill; c.font = font
            for i, name in enumerate(cols):
                c = ws.cell(row=2, column=col + i)
                c.value = name; c.fill = fill; c.font = font; c.alignment = CENTER
            col += n
        ws.row_dimensions[1].height = 18
        ws.freeze_panes = "A3"

    def autofit(ws):
        for col in ws.columns:
            maxlen = max((len(str(c.value)) for c in col if c.value is not None), default=0)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(maxlen + 2, 60)

    link_font = Font(color="0563C1", underline="single")

    def set_link(ws, url):
        c = ws.cell(row=ws.max_row, column=ws.max_column)
        c.value = "Suche oeffnen"; c.hyperlink = url; c.font = link_font

    def fmt(minutes):
        if minutes is None:
            return ""
        return f"{minutes//60} Std. {minutes%60} Min."

    def datum(iso):
        d = dt.date.fromisoformat(iso)
        return f"{d.day:02d}.{d.month:02d}.{d.year}"

    wb = Workbook()

    # --- Best Of Tab ---
    ws = wb.active; ws.title = "Best Of"
    # Spalten: [Allgemein x6] [Hinflug x3] [Rückflug x3] [Rest x3]
    gruppenheader(ws, [
        (None,       HEAD,  HEADF,  ["Rang", "Reise", "Abflug", "Ziel", "Preis (EUR)", "Reisetage"]),
        ("Hinflug",  HIN,   HINF,   ["Datum", "Dauer", "Umstiege"]),
        ("Rueckflug",RUECK, RUECKF, ["Datum", "Dauer", "Umstiege"]),
        (None,       HEAD,  HEADF,  ["Airline", "Stand", "Link"]),
    ])
    alle = [(name, v) for name, routen in best_pro_konst.items() for v in routen.values()]
    alle.sort(key=lambda x: x[1]["preis"])
    for i, (name, v) in enumerate(alle[:n_best], 1):
        ws.append([i, name, v["orig"], v["dest"], v["preis"], v.get("reisetage"),
                   datum(v["dep"]), fmt(v["dauer_hin_min"]),  v.get("umstiege_hin"),
                   datum(v["ret"]), fmt(v["dauer_rueck_min"]), v.get("umstiege_rueck"),
                   v["airline"], stand, ""])
        set_link(ws, v.get("url") or search_url(v["orig"], v["dest"], v["dep"], v["ret"]))
        if v["unter"]:
            ws.cell(row=ws.max_row, column=5).fill = GREEN
        mark_direkt(ws, [(9, [7, 8, 9]), (12, [10, 11, 12])])  # Hin / Rueck: Datum, Dauer, Umstiege
    autofit(ws)

    # --- Reise-Tabs ---
    for name, routen in best_pro_konst.items():
        ws2 = wb.create_sheet(name[:31])
        gruppenheader(ws2, [
            (None,       HEAD,  HEADF,  ["Abflug", "Ziel", "Preis (EUR)", "Reisetage"]),
            ("Hinflug",  HIN,   HINF,   ["Datum", "Dauer", "Umstiege"]),
            ("Rueckflug",RUECK, RUECKF, ["Datum", "Dauer", "Umstiege"]),
            (None,       HEAD,  HEADF,  ["Airline", "Stand", "Link"]),
        ])
        for v in sorted(routen.values(), key=lambda x: x["preis"]):
            ws2.append([v["orig"], v["dest"], v["preis"], v.get("reisetage"),
                        datum(v["dep"]), fmt(v["dauer_hin_min"]),  v.get("umstiege_hin"),
                        datum(v["ret"]), fmt(v["dauer_rueck_min"]), v.get("umstiege_rueck"),
                        v["airline"], stand, ""])
            set_link(ws2, v.get("url") or search_url(v["orig"], v["dest"], v["dep"], v["ret"]))
            if v["unter"]:
                ws2.cell(row=ws2.max_row, column=3).fill = GREEN
            mark_direkt(ws2, [(7, [5, 6, 7]), (10, [8, 9, 10])])  # Hin / Rueck: Datum, Dauer, Umstiege
        autofit(ws2)
        baue_chart(ws2, name, historie)

    # --- Historie Tab (Rohdaten der letzten 7 Tage) ---
    wsh = wb.create_sheet("Historie")
    hcols = ["Datum", "Reise", "Verbindung", "Abflug", "Ziel", "Preis (EUR)",
             "Hinflug", "Rueckflug", "Umstiege Hin", "Umstiege Rueck", "Reisetage", "Airline"]
    wsh.append(hcols)
    for c in wsh[1]:
        c.font = HEADF; c.fill = HEAD; c.alignment = CENTER
    wsh.freeze_panes = "A2"
    for r in sorted(historie, key=lambda x: (x["konstellation"], x["route"], x["datum"])):
        wsh.append([datum(r["datum"]), r["konstellation"], r["route"], r["orig"], r["dest"],
                    r["preis"], datum(r["dep"]), datum(r["ret"]),
                    r.get("umstiege_hin"), r.get("umstiege_rueck"), r.get("reisetage"),
                    r.get("airline")])
        mark_direkt(wsh, [(9, [7, 9]), (10, [8, 10])])  # Hin / Rueck: Datum, Umstiege (keine Dauer-Spalte)
    autofit(wsh)

    try:
        wb.save(xlsx_path)
    except PermissionError:
        print(f"[!] {xlsx_path.name} ist gesperrt (in Excel geoeffnet?) - Excel uebersprungen.")


# Mobile Ansicht: eine selbst enthaltene, statische HTML-Datei OHNE JavaScript.
# Alle Inhalte werden beim Lauf fertig gerendert; Navigation ueber Anker-Links und
# <details>-Abschnitte. Funktioniert damit auch in Viewern, die kein JavaScript
# ausfuehren (iOS-Dateivorschau / Quick Look / OneDrive-Vorschau).
_HTML_KOPF = """<!doctype html>
<html lang="de">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Urlaubspreise</title>
<style>
:root{--bg:#f5f4f0;--card:#ffffff;--text:#1a1a18;--mut:#6b6a64;--line:#e2e0d8;--acc:#0b5fa5;--ok-bg:#dcefdc;--ok-tx:#1f6b3a;--warn:#c00000;}
@media(prefers-color-scheme:dark){:root{--bg:#161614;--card:#232320;--text:#ececea;--mut:#a3a29b;--line:#3a3936;--acc:#7db8e8;--ok-bg:#1f3a26;--ok-tx:#8fd3a0;--warn:#ff8a80;}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);font-family:-apple-system,"Segoe UI",Roboto,sans-serif;font-size:15px;}
@media (max-device-width:500px) and (min-width:600px){body{zoom:2.4;}}
@media (min-device-width:501px) and (max-device-width:900px) and (min-width:960px){body{zoom:1.5;}}
header{position:sticky;top:0;background:var(--card);border-bottom:1px solid var(--line);padding:8px 14px 0;z-index:2;}
h1{font-size:17px;margin:0;font-weight:600;}
.stand{font-size:12px;color:var(--mut);margin:2px 0 6px;}
.topnav{display:flex;gap:20px;}
.topnav a{color:var(--acc);text-decoration:none;font-size:14px;font-weight:600;padding:2px 0 9px;}
main{padding:10px 10px 30px;max-width:720px;margin:0 auto;}
section{scroll-margin-top:92px;}
h2{font-size:16px;margin:18px 2px 8px;}
.sub{font-size:12.5px;color:var(--mut);margin:0 2px 8px;}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:10px 12px;margin:0 0 8px;display:flex;justify-content:space-between;gap:10px;align-items:center;}
.card .t{font-weight:600;font-size:15px;margin:0;}
.card .s{font-size:12.5px;color:var(--mut);margin:2px 0 0;}
.preis{font-size:17px;font-weight:700;white-space:nowrap;text-align:right;}
.badge{display:inline-block;background:var(--ok-bg);color:var(--ok-tx);font-size:12px;border-radius:6px;padding:1px 7px;margin-top:4px;}
.direkt{color:var(--warn);font-weight:600;}
a.link{color:var(--acc);font-size:12.5px;}
details{background:var(--card);border:1px solid var(--line);border-radius:12px;margin:0 0 8px;padding:0 10px;}
details[open]{padding-bottom:8px;}
summary{display:flex;justify-content:space-between;align-items:center;gap:10px;padding:10px 2px;cursor:pointer;list-style:none;}
summary::-webkit-details-marker{display:none}
summary .t{font-weight:600;font-size:15px;margin:0;}
summary .s{font-size:12.5px;color:var(--mut);margin:2px 0 0;}
details .card{background:var(--bg);}
</style>
</head>
<body>
"""


def schreibe_html(html_path, best_pro_konst, n_best, historie=None, schwellen=None):
    """Schreibt die mobile HTML-Ansicht: statische, selbst enthaltene Seite ohne
    JavaScript mit denselben Daten wie die Excel (Best Of, Reisen, 7-Tage-Historie)."""
    from html import escape
    historie = historie or []
    schwellen = schwellen or {}

    def eur(p):
        return f"{p:,.0f}".replace(",", ".") + " €"

    def fd(iso):
        return f"{iso[8:10]}.{iso[5:7]}." if iso else ""

    def fd_lang(iso):
        return f"{iso[8:10]}.{iso[5:7]}.{iso[0:4]}"

    def fdau(mi):
        return "" if mi is None else f"{mi // 60}h{mi % 60:02d}"

    def umst(u):
        if u == 0:
            return '<span class="direkt">direkt</span>'
        if u is None:
            return "?"
        return f"{u} Stopp" + ("s" if u > 1 else "")

    def karte(v, konst=None, link=False):
        t = f"{escape(v['orig'])} → {escape(v['dest'])}" + (f" · {escape(konst)}" if konst else "")
        zeilen = [f"{fd(v['dep'])}–{fd(v['ret'])}" + (f" · {v['reisetage']} Tage" if v.get("reisetage") else "")]
        if v.get("etappen"):
            zeilen.extend(f"{escape(e['von'])} → {escape(e['nach'])} {fd(e['datum'])} · "
                          f"{eur(e['preis'])} ({umst(e['umstiege'])})" for e in v["etappen"])
        elif v.get("dauer_hin_min") is not None:
            zeilen.append(f"Hin {fdau(v['dauer_hin_min'])} ({umst(v.get('umstiege_hin'))}) · "
                          f"Rück {fdau(v.get('dauer_rueck_min'))} ({umst(v.get('umstiege_rueck'))})")
        else:
            zeilen.append(f"Hin {umst(v.get('umstiege_hin'))} · Rück {umst(v.get('umstiege_rueck'))}")
        rest = escape(v.get("airline") or "")
        if link:
            url = v.get("url") or search_url(v["orig"], v["dest"], v["dep"], v["ret"])
            rest += (" · " if rest else "") + f'<a class="link" href="{escape(url)}" target="_blank" rel="noopener">Suche öffnen</a>'
        if rest:
            zeilen.append(rest)
        subs = "".join(f'<p class="s">{z}</p>' for z in zeilen)
        badge = '<span class="badge">unter Schwelle</span>' if v.get("unter") else ""
        return (f'<div class="card"><div><p class="t">{t}</p>{subs}{badge}</div>'
                f'<div class="preis">{eur(v["preis"])}</div></div>')

    stand = dt.datetime.now().strftime("%d.%m.%Y %H:%M")
    konst_liste = [(name, sorted(routen.values(), key=lambda x: x["preis"]))
                   for name, routen in best_pro_konst.items()]
    konst_liste.sort(key=lambda x: x[1][0]["preis"] if x[1] else 9e9)
    alle = [(name, v) for name, rr in konst_liste for v in rr]
    alle.sort(key=lambda x: x[1]["preis"])

    teile = [_HTML_KOPF,
             f'<header><h1>Urlaubspreise</h1><p class="stand">Stand {stand}</p>'
             '<nav class="topnav"><a href="#bestof">Best Of</a><a href="#reisen">Reisen</a>'
             '<a href="#historie">Historie</a></nav></header><main>']

    teile.append(f'<section id="bestof"><h2>Best Of</h2>'
                 f'<p class="sub">Die {min(n_best, len(alle))} günstigsten Angebote über alle Reisen</p>')
    for name, v in alle[:n_best]:
        teile.append(karte(v, konst=name, link=True))
    if not alle:
        teile.append('<p class="sub">Noch keine Daten.</p>')
    teile.append("</section>")

    teile.append('<section id="reisen"><h2>Reisen</h2>'
                 '<p class="sub">Antippen zum Aufklappen – beste Verbindung je Route</p>')
    for name, rr in konst_liste:
        s = schwellen.get(name)
        sub = f"{len(rr)} Routen" + (f" · Schwelle {eur(s)}" if s else "")
        ab = f"ab {eur(rr[0]['preis'])}" if rr else "–"
        teile.append(f'<details><summary><span><p class="t">{escape(name)}</p><p class="s">{sub}</p></span>'
                     f'<span class="preis">{ab}</span></summary>')
        teile.extend(karte(v, link=True) for v in rr)
        teile.append("</details>")
    teile.append("</section>")

    teile.append('<section id="historie"><h2>Historie</h2>'
                 '<p class="sub">Tagesbestpreise der letzten 7 Tage</p>')
    tage = sorted({r["datum"] for r in historie}, reverse=True)
    for i, tag in enumerate(tage):
        rows = sorted((r for r in historie if r["datum"] == tag), key=lambda r: r["preis"])
        teile.append(f'<details{" open" if i == 0 else ""}><summary><span>'
                     f'<p class="t">{fd_lang(tag)}</p><p class="s">{len(rows)} Einträge</p></span></summary>')
        teile.extend(karte(r, konst=r.get("konstellation")) for r in rows)
        teile.append("</details>")
    if not tage:
        teile.append('<p class="sub">Noch keine Historie.</p>')
    teile.append("</section></main></body></html>")

    try:
        html_path.write_text("\n".join(teile), encoding="utf-8")
    except PermissionError:
        print(f"[!] {html_path.name} ist gesperrt - HTML uebersprungen.")


# App-Ansicht: interaktive Ein-Datei-Anwendung (Tabs, Filter) fuer echte Browser.
# Wird als best-of-app.html geschrieben und nach jedem Lauf als GitHub-Pages-Seite
# (index.html) veroeffentlicht, damit sie auf dem Handy unter fester Adresse laeuft.
# ---------- Web-Ausgabe: Daten (daten.json) getrennt von der Oberflaeche ----------
# Die statische Seite liegt fertig in web/static/index.html und laedt daten.json.
# Der Lauf schreibt nur noch die Daten; die Seite wird nur hochgeladen, wenn sie sich aendert.
WEB_STATIC = BASE / "web" / "static" / "index.html"
HISTORIE_TAGE = 30  # Verlauf in Excel/statischer Seite; die Datenbank behaelt alles


def baue_daten(best_pro_konst, n_best, historie=None, schwellen=None):
    """Gemeinsames Datenformat fuer statische Seite und Desktop-App."""
    historie = historie or []
    schwellen = schwellen or {}
    jetzt = dt.datetime.now()
    konst = []
    for name, routen in best_pro_konst.items():
        rr = []
        for v in sorted(routen.values(), key=lambda x: x["preis"]):
            r = dict(v)
            r["url"] = v.get("url") or search_url(v["orig"], v["dest"], v["dep"], v["ret"])
            rr.append(r)
        konst.append({"name": name, "schwelle": schwellen.get(name), "routen": rr})
    konst.sort(key=lambda k: k["routen"][0]["preis"] if k["routen"] else 9e9)
    return {"stand": jetzt.strftime("%d.%m.%Y %H:%M"), "stand_iso": jetzt.isoformat(timespec="seconds"),
            "n_best": n_best,
            "konstellationen": konst, "historie": historie}


def schreibe_web(ziel_dir, daten):
    """daten.json + statische Seite in den Zielordner (lokal ansehbar, z. B. per Desktop-App)."""
    try:
        (ziel_dir / "daten.json").write_text(json.dumps(daten, ensure_ascii=False), encoding="utf-8")
        (ziel_dir / "index.html").write_bytes(WEB_STATIC.read_bytes())
        alt = ziel_dir / "best-of-app.html"  # frueheres Format mit eingebetteten Daten
        if alt.exists():
            alt.unlink()
    except PermissionError:
        print("[!] Web-Dateien im Zielordner gesperrt - uebersprungen.")


def _git_blob_sha(inhalt):
    import hashlib
    return hashlib.sha1(b"blob %d\0" % len(inhalt) + inhalt).hexdigest()


def veroeffentliche_datei(repo, pfad_im_repo, inhalt, nachricht):
    """Laedt eine Datei per GitHub-API ins Repo, aber nur, wenn sie sich geaendert hat.
    Liefert True (hochgeladen), False (unveraendert) oder None (Fehler).
    Fehler (kein Netz, gh fehlt, ...) brechen den Lauf nicht ab."""
    import subprocess
    kein_fenster = subprocess.CREATE_NO_WINDOW  # sonst blitzt ein Konsolenfenster auf
    try:
        env = _gh_env(repo)  # Konto des Repo-Besitzers
        api = f"repos/{repo}/contents/{pfad_im_repo}"
        r = subprocess.run(["gh", "api", api, "-q", ".sha"], capture_output=True, text=True,
                           timeout=60, creationflags=kein_fenster, env=env)
        sha = r.stdout.strip() if r.returncode == 0 else ""
        if sha and sha == _git_blob_sha(inhalt):
            return False
        body = {"message": nachricht, "content": base64.b64encode(inhalt).decode()}
        if sha:
            body["sha"] = sha
        r = subprocess.run(["gh", "api", "-X", "PUT", api, "--input", "-"], input=json.dumps(body),
                           capture_output=True, text=True, timeout=120, creationflags=kein_fenster, env=env)
        if r.returncode != 0:
            print(f"[!] Veroeffentlichung {pfad_im_repo} fehlgeschlagen: {r.stderr.strip()[:200]}")
            return None
        return True
    except Exception as e:
        print(f"[!] Veroeffentlichung {pfad_im_repo} fehlgeschlagen: {str(e)[:200]}")
        return None


def veroeffentliche_web(repo, daten):
    """Statische Seite (nur bei Aenderung) und aktuelle Daten nach GitHub Pages."""
    import subprocess
    stand = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    veroeffentliche_datei(repo, "index.html", WEB_STATIC.read_bytes(), "Web-App aktualisiert " + stand)
    ok = veroeffentliche_datei(repo, "daten.json",
                               json.dumps(daten, ensure_ascii=False).encode("utf-8"), "Stand " + stand)
    if ok:
        # Voriger Pages-Build kaputt (GitHub-Infrastruktur)? Dann Neuaufbau anstossen.
        try:
            env = _gh_env(repo)
            v = subprocess.run(["gh", "api", f"repos/{repo}/pages/builds/latest", "-q", ".status"],
                               capture_output=True, text=True, timeout=60,
                               creationflags=subprocess.CREATE_NO_WINDOW, env=env)
            if v.returncode == 0 and v.stdout.strip() == "errored":
                subprocess.run(["gh", "api", "-X", "POST", f"repos/{repo}/pages/builds"],
                               capture_output=True, text=True, timeout=60,
                               creationflags=subprocess.CREATE_NO_WINDOW, env=env)
        except Exception:
            pass


def baue_chart(ws, name, historie):
    """Fuegt unter der Tabelle eine Preis-Pivot (Datum x Verbindung) plus Liniendiagramm ein."""
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.axis import ChartLines
    from openpyxl.chart.marker import Marker
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    recs = [r for r in historie if r["konstellation"] == name]
    if not recs:
        return
    dates = sorted({r["datum"] for r in recs})
    routes = sorted({r["route"] for r in recs})
    preis = {}
    for r in recs:
        k = (r["datum"], r["route"])
        if k not in preis or r["preis"] < preis[k]:
            preis[k] = r["preis"]

    pstart = ws.max_row + 3
    bold = Font(bold=True)
    c = ws.cell(row=pstart, column=1, value="Datum"); c.font = bold
    for j, rt in enumerate(routes, start=2):
        c = ws.cell(row=pstart, column=j, value=rt); c.font = bold
    for i, d in enumerate(dates, start=1):
        ws.cell(row=pstart + i, column=1, value=d[8:10] + "." + d[5:7] + "." + d[0:4])
        for j, rt in enumerate(routes, start=2):
            val = preis.get((d, rt))
            if val is not None:
                ws.cell(row=pstart + i, column=j, value=val)

    chart = LineChart()
    chart.title = f"Preis-Historie {name} (7 Tage)"
    chart.y_axis.title = "Preis (EUR)"
    chart.x_axis.title = "Datum"
    chart.height = 8; chart.width = 18
    data = Reference(ws, min_col=2, max_col=1 + len(routes), min_row=pstart, max_row=pstart + len(dates))
    cats = Reference(ws, min_col=1, min_row=pstart + 1, max_row=pstart + len(dates))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    # Markierungspunkte: macht auch einen einzelnen Tag (1 Datenpunkt) sichtbar -
    # ein Liniendiagramm zeichnet sonst erst ab 2 Punkten eine Linie.
    for s in chart.series:
        s.marker = Marker(symbol="circle", size=7)
        s.smooth = False

    # Achsenbeschriftung erzwingen (openpyxl blendet sie sonst per Default aus) -
    # so sind sowohl Preis- als auch Datums-Skala sichtbar.
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.tickLblPos = "low"
    chart.y_axis.tickLblPos = "nextTo"
    chart.x_axis.majorTickMark = "out"
    chart.y_axis.majorTickMark = "out"
    chart.y_axis.numFmt = "#,##0"
    chart.y_axis.majorGridlines = ChartLines()
    # Preis-Skala an die Daten anpassen -> auch bei nur 1 Tag gut ablesbar.
    vals = list(preis.values())
    if vals:
        lo, hi = min(vals), max(vals)
        spanne = hi - lo
        pad = max(50, int(spanne * 0.15)) if spanne else max(50, int(hi * 0.05))
        chart.y_axis.scaling.min = max(0, lo - pad)
        chart.y_axis.scaling.max = hi + pad

    anchor = get_column_letter(1 + len(routes) + 2)
    ws.add_chart(chart, f"{anchor}{pstart}")


if __name__ == "__main__":
    main()
