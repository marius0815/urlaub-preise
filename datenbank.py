"""Datenbasis von cron-urlaubspreise (SQLite, Datei urlaub.db im Projektordner).

Enthaelt
  - die Konfiguration (Reisen + allgemeine Einstellungen) - gepflegt in der Desktop-App,
  - jede gefundene Verbindung mit Zeitstempel (Tabelle 'angebote'),
  - jeden Lauf des Hintergrund-Tasks (Tabelle 'laeufe').
Bestpreise, Tagesverlauf und Exporte (Excel, statische Seite) werden daraus abgeleitet.
Das Modul kennt flugpreise.py nicht; es wird von dort und von der Desktop-App genutzt.
"""
import datetime as dt
import json
import os
import re
import shutil
import sqlite3
from contextlib import closing
from pathlib import Path

# URLAUB_DB: anderer Pfad, z. B. fuer Tests mit einer Kopie
DB_PFAD = Path(os.environ.get("URLAUB_DB") or Path(__file__).resolve().parent / "urlaub.db")
SCHEMA_VERSION = 4

STANDARD_EINSTELLUNGEN = {
    "abflug": ["FRA"],
    "n_best": 20,
    "max_laufzeit_min": 24,
    "schritt_tage": 4,          # nur noch fuer Hopping-Reisen
    "min_abstand_h": 3,         # eine Reise fruehestens nach so vielen Stunden erneut abfragen
    "pruefen_top": 6,           # so viele guenstigste Raster-Varianten je Lauf im Detail pruefen
    "hopping_min_aufenthalt_h": 48,
    "frequenz_minuten": 60,
    "verpasste_nachholen": True,
    "waehrung": "EUR",
}

_SCHEMA = """
CREATE TABLE IF NOT EXISTS einstellungen (
    schluessel TEXT PRIMARY KEY,
    wert       TEXT NOT NULL              -- JSON
);
CREATE TABLE IF NOT EXISTS reisen (
    id               INTEGER PRIMARY KEY,
    name             TEXT NOT NULL UNIQUE COLLATE NOCASE,
    aktiv            INTEGER NOT NULL DEFAULT 1,
    typ              TEXT NOT NULL DEFAULT 'return' CHECK (typ IN ('return', 'hopping', 'gabel', 'oneway')),
    ziele            TEXT NOT NULL,       -- JSON-Liste, z. B. ["BKK", "SYD/AKL"]; gabel: [Hinziel(e), Rueckort(e)]
    min_aufenthalt_h TEXT,                -- JSON-Liste je Station (nur Hopping)
    von              TEXT NOT NULL,       -- ISO-Datum, Beginn Reisefenster
    bis              TEXT NOT NULL,       -- ISO-Datum, Ende Reisefenster
    naechte_min      INTEGER NOT NULL,
    naechte_max      INTEGER NOT NULL,
    schwelle_eur     REAL,
    max_flugdauer_h  REAL,
    personen         INTEGER NOT NULL DEFAULT 1,
    notiz            TEXT NOT NULL DEFAULT '',
    reihenfolge      INTEGER NOT NULL DEFAULT 0,
    erstellt         TEXT NOT NULL,
    geaendert        TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS laeufe (
    id         INTEGER PRIMARY KEY,
    reise_id   INTEGER REFERENCES reisen(id) ON DELETE SET NULL,
    reise_name TEXT NOT NULL,
    start      TEXT NOT NULL,
    ende       TEXT,
    status     TEXT NOT NULL DEFAULT 'LAEUFT',
    abfragen   INTEGER NOT NULL DEFAULT 0,
    treffer    INTEGER NOT NULL DEFAULT 0,
    blockiert  INTEGER NOT NULL DEFAULT 0,
    bestpreis  INTEGER,
    hinweis    TEXT NOT NULL DEFAULT '',
    ausloeser  TEXT NOT NULL DEFAULT 'task'
);
CREATE TABLE IF NOT EXISTS angebote (
    id              INTEGER PRIMARY KEY,
    lauf_id         INTEGER REFERENCES laeufe(id) ON DELETE CASCADE,
    reise_id        INTEGER REFERENCES reisen(id) ON DELETE CASCADE,
    abgefragt       TEXT NOT NULL,
    orig            TEXT NOT NULL,
    dest            TEXT NOT NULL,
    dep             TEXT NOT NULL,
    ret             TEXT NOT NULL,
    preis           INTEGER NOT NULL,
    dauer_hin_min   INTEGER,
    dauer_rueck_min INTEGER,
    umstiege_hin    INTEGER,
    umstiege_rueck  INTEGER,
    airline         TEXT NOT NULL DEFAULT '',
    url             TEXT NOT NULL DEFAULT '',
    etappen         TEXT                  -- JSON (nur Hopping)
);
CREATE TABLE IF NOT EXISTS raster (
    id        INTEGER PRIMARY KEY,
    lauf_id   INTEGER REFERENCES laeufe(id) ON DELETE CASCADE,
    reise_id  INTEGER REFERENCES reisen(id) ON DELETE CASCADE,
    abgefragt TEXT NOT NULL,
    orig      TEXT NOT NULL,
    dest      TEXT NOT NULL,
    dep       TEXT NOT NULL,
    ret       TEXT NOT NULL,
    preis     INTEGER NOT NULL           -- guenstigster Preis laut Google-Datumsraster (ohne Dauer-Filter)
);
CREATE INDEX IF NOT EXISTS ix_raster_kombi ON raster (reise_id, orig, dest, dep, ret, abgefragt);
CREATE INDEX IF NOT EXISTS ix_angebote_kombi ON angebote (reise_id, orig, dest, dep, ret, abgefragt);
CREATE INDEX IF NOT EXISTS ix_angebote_zeit ON angebote (abgefragt);
CREATE INDEX IF NOT EXISTS ix_laeufe_start ON laeufe (start);
"""


class Ungueltig(ValueError):
    """Eingabe verletzt eine Regel; Text ist fuer Menschen gedacht."""


def jetzt():
    return dt.datetime.now().isoformat(timespec="seconds")


def verbinde(pfad=None):
    con = sqlite3.connect(pfad or DB_PFAD, timeout=30)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    con.execute("PRAGMA journal_mode = WAL")
    if con.execute("PRAGMA user_version").fetchone()[0] < SCHEMA_VERSION:
        con.executescript(_SCHEMA)
        _typ_check_erweitern(con)
        con.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")
        con.commit()
    return con


def _typ_check_erweitern(con):
    """Schema 3/4: Reisetypen 'gabel' und 'oneway' zulassen. SQLite kann CHECK-Regeln nicht
    aendern - daher Tabelle 'reisen' neu anlegen und Daten uebernehmen (ids bleiben erhalten)."""
    sql = con.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name='reisen'").fetchone()[0]
    if "'oneway'" in sql:
        return
    con.commit()
    con.execute("PRAGMA foreign_keys = OFF")
    neu = re.sub(r"CHECK \(typ IN \([^)]*\)\)", "CHECK (typ IN ('return', 'hopping', 'gabel', 'oneway'))", sql)
    neu = re.sub(r'CREATE TABLE "?reisen"?', "CREATE TABLE reisen_neu", neu, count=1)
    con.executescript(f"""BEGIN;
        {neu};
        INSERT INTO reisen_neu SELECT * FROM reisen;
        DROP TABLE reisen;
        ALTER TABLE reisen_neu RENAME TO reisen;
        COMMIT;""")
    con.execute("PRAGMA foreign_keys = ON")


def ist_leer():
    with closing(verbinde()) as con:
        return con.execute("SELECT COUNT(*) FROM reisen").fetchone()[0] == 0 and \
            con.execute("SELECT COUNT(*) FROM einstellungen").fetchone()[0] == 0


# ---------------------------------------------------------------- Einstellungen

def einstellungen():
    with closing(verbinde()) as con:
        werte = {r["schluessel"]: json.loads(r["wert"]) for r in con.execute("SELECT * FROM einstellungen")}
    alt = werte.pop("frequenz_stunden", None)  # frueher in Stunden gespeichert
    if alt is not None and "frequenz_minuten" not in werte:
        werte["frequenz_minuten"] = int(alt) * 60
    return {**STANDARD_EINSTELLUNGEN, **werte}


def pruefe_einstellungen(e):
    abflug = [str(a).strip().upper() for a in e.get("abflug", []) if str(a).strip()]
    if not abflug:
        raise Ungueltig("Mindestens einen Abflughafen angeben.")
    for a in abflug:
        if not re.fullmatch(r"[A-Z]{3}", a):
            raise Ungueltig(f"„{a}“ ist kein Flughafen-Code (3 Buchstaben).")
    aus = {"abflug": abflug}
    for k, lo, hi in (("n_best", 1, 500), ("max_laufzeit_min", 5, 180), ("schritt_tage", 1, 14),
                      ("hopping_min_aufenthalt_h", 1, 720), ("frequenz_minuten", 5, 1440),
                      ("min_abstand_h", 0, 48), ("pruefen_top", 1, 30)):
        if k in e:
            try:
                v = int(e[k])
            except (TypeError, ValueError):
                raise Ungueltig(f"{k}: keine Zahl.")
            if not lo <= v <= hi:
                raise Ungueltig(f"{k} muss zwischen {lo} und {hi} liegen.")
            aus[k] = v
    if "verpasste_nachholen" in e:
        aus["verpasste_nachholen"] = bool(e["verpasste_nachholen"])
    return aus


def speichere_einstellungen(e):
    werte = pruefe_einstellungen(e)
    with closing(verbinde()) as con, con:
        for k, v in werte.items():
            con.execute("INSERT INTO einstellungen VALUES (?, ?) ON CONFLICT(schluessel) DO UPDATE SET wert = excluded.wert",
                        (k, json.dumps(v)))
    return einstellungen()


# ---------------------------------------------------------------- Reisen

_DATUM = re.compile(r"(\d{1,4})[.\-/](\d{1,2})[.\-/](\d{2,4})")


def zeitraum_iso(s):
    """'18.10.2026-31.10.2026' (auch ISO) -> ('2026-10-18', '2026-10-31')."""
    daten = []
    for m in _DATUM.finditer(str(s or "")):
        a, b, c = m.groups()
        if len(a) == 4:
            daten.append(dt.date(int(a), int(b), int(c)))
        else:
            daten.append(dt.date(int(c) + (2000 if len(c) == 2 else 0), int(b), int(a)))
    if len(daten) != 2:
        raise Ungueltig(f"Zeitraum „{s}“ nicht lesbar.")
    a, b = sorted(daten)
    return a.isoformat(), b.isoformat()


def _zeile_zu_reise(r):
    d = dict(r)
    d["aktiv"] = bool(d["aktiv"])
    d["ziele"] = json.loads(d["ziele"])
    d["min_aufenthalt_h"] = json.loads(d["min_aufenthalt_h"]) if d["min_aufenthalt_h"] else None
    return d


def reisen(nur_aktive=False):
    sql = "SELECT * FROM reisen" + (" WHERE aktiv = 1" if nur_aktive else "") + " ORDER BY reihenfolge, id"
    with closing(verbinde()) as con:
        return [_zeile_zu_reise(r) for r in con.execute(sql)]


def reise(rid):
    with closing(verbinde()) as con:
        r = con.execute("SELECT * FROM reisen WHERE id = ?", (rid,)).fetchone()
    return _zeile_zu_reise(r) if r else None


def pruefe_reise(r, alle=None):
    """Normalisiert und prueft eine Reise. Wirft Ungueltig mit verstaendlichem Text."""
    fehler = []
    name = str(r.get("name") or "").strip()
    if not name:
        fehler.append("Name fehlt.")
    alle = alle if alle is not None else reisen()
    if name and any(x["name"].lower() == name.lower() and x["id"] != r.get("id") for x in alle):
        fehler.append(f"Es gibt schon eine Reise „{name}“.")
    typ = r.get("typ") or "return"
    if typ not in ("return", "hopping", "gabel", "oneway"):
        fehler.append("Typ muss 'return', 'hopping', 'gabel' oder 'oneway' sein.")
    ziele = []
    for z in r.get("ziele") or []:
        z = re.sub(r"\s*/\s*", "/", str(z).strip().upper())
        if z and not re.fullmatch(r"[A-Z]{3}(/[A-Z]{3})*", z):
            fehler.append(f"„{z}“ ist kein Flughafen-Code (3 Buchstaben, mehrere mit /).")
        if z:
            ziele.append(z)
    if typ == "gabel":
        # genau zwei Eintraege: Hinflugziel(e) und Rueckflugort(e), Alternativen mit '/'
        if len(ziele) != 2:
            fehler.append("Gabelflug: Hinflugziel und Rückflugort angeben.")
    elif not ziele:
        fehler.append("Mindestens ein Ziel angeben.")
    von, bis = str(r.get("von") or ""), str(r.get("bis") or "")
    try:
        dvon, dbis = dt.date.fromisoformat(von), dt.date.fromisoformat(bis)
    except ValueError:
        fehler.append("Reisefenster von/bis angeben.")
        dvon = dbis = None
    if dvon and dbis and dbis < dvon:
        fehler.append("Das Reisefenster endet vor seinem Beginn.")
    if typ == "oneway":
        nmin = nmax = 0  # nur Hinflug: Reisefenster = moegliche Abflugtage, keine Reisedauer
    else:
        try:
            nmin, nmax = int(r.get("naechte_min")), int(r.get("naechte_max"))
        except (TypeError, ValueError):
            fehler.append("Nächte min./max. angeben.")
            nmin = nmax = None
    if nmin is not None and typ != "oneway":
        if nmin < 1 or nmax < 1:
            fehler.append("Nächte müssen mindestens 1 sein.")
        elif nmax < nmin:
            fehler.append("Nächte max. ist kleiner als Nächte min.")
        elif dvon and dbis and typ in ("return", "gabel") and nmin > (dbis - dvon).days:
            fehler.append(f"Mindestens {nmin} Nächte passen nicht ins Reisefenster "
                          f"({(dbis - dvon).days} Nächte) – dann wird nichts abgefragt.")
    aufenthalt = None
    if typ == "hopping":
        roh = r.get("min_aufenthalt_h") or []
        aufenthalt = []
        for i in range(len(ziele)):
            v = roh[i] if i < len(roh) else None
            aufenthalt.append(int(v) if v not in (None, "") else None)
    def zahl(k, ganz=False):
        v = r.get(k)
        if v in (None, ""):
            return None
        try:
            v = float(v)
        except (TypeError, ValueError):
            fehler.append(f"{k}: keine Zahl.")
            return None
        if v <= 0:
            fehler.append(f"{k} muss größer als 0 sein.")
        return int(v) if ganz else v
    schwelle, maxdauer = zahl("schwelle_eur"), zahl("max_flugdauer_h")
    personen = zahl("personen", True) or 1
    if fehler:
        raise Ungueltig("\n".join(fehler))
    return {"id": r.get("id"), "name": name, "aktiv": bool(r.get("aktiv", True)), "typ": typ,
            "ziele": ziele, "min_aufenthalt_h": aufenthalt, "von": von, "bis": bis,
            "naechte_min": nmin, "naechte_max": nmax, "schwelle_eur": schwelle,
            "max_flugdauer_h": maxdauer, "personen": personen,
            "notiz": str(r.get("notiz") or "")}


def speichere_reise(r):
    """Neu anlegen (ohne id) oder aendern. Liefert die gespeicherte Reise."""
    k = pruefe_reise(r)
    werte = (k["name"], int(k["aktiv"]), k["typ"], json.dumps(k["ziele"]),
             json.dumps(k["min_aufenthalt_h"]) if k["min_aufenthalt_h"] is not None else None,
             k["von"], k["bis"], k["naechte_min"], k["naechte_max"], k["schwelle_eur"],
             k["max_flugdauer_h"], k["personen"], k["notiz"])
    with closing(verbinde()) as con, con:
        if k["id"]:
            cur = con.execute("""UPDATE reisen SET name=?, aktiv=?, typ=?, ziele=?, min_aufenthalt_h=?, von=?, bis=?,
                                 naechte_min=?, naechte_max=?, schwelle_eur=?, max_flugdauer_h=?, personen=?, notiz=?,
                                 geaendert=? WHERE id=?""", werte + (jetzt(), k["id"]))
            if cur.rowcount == 0:
                raise Ungueltig("Diese Reise gibt es nicht mehr.")
            rid = k["id"]
        else:
            pos = con.execute("SELECT COALESCE(MAX(reihenfolge), 0) + 1 FROM reisen").fetchone()[0]
            rid = con.execute("""INSERT INTO reisen (name, aktiv, typ, ziele, min_aufenthalt_h, von, bis, naechte_min,
                                 naechte_max, schwelle_eur, max_flugdauer_h, personen, notiz, reihenfolge, erstellt, geaendert)
                                 VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", werte + (pos, jetzt(), jetzt())).lastrowid
    return reise(rid)


def setze_aktiv(ids, aktiv):
    with closing(verbinde()) as con, con:
        con.executemany("UPDATE reisen SET aktiv = ?, geaendert = ? WHERE id = ?",
                        [(int(aktiv), jetzt(), i) for i in ids])


def setze_zeitraum(ids, von, bis, naechte_min=None, naechte_max=None):
    """Sammel-Aenderung: gleiches Reisefenster (und optional Naechte) fuer mehrere Reisen.
    Prueft jede Reise einzeln und speichert nur, wenn alle gueltig sind."""
    alle = reisen()
    neu = []
    for r in alle:
        if r["id"] in ids:
            r = dict(r, von=von, bis=bis)
            if naechte_min:
                r["naechte_min"] = naechte_min
            if naechte_max:
                r["naechte_max"] = naechte_max
            try:
                neu.append(pruefe_reise(r, alle))
            except Ungueltig as e:
                raise Ungueltig(f"{r['name']}: {e}")
    for r in neu:
        speichere_reise(r)


def loesche_reise(rid):
    with closing(verbinde()) as con, con:
        con.execute("DELETE FROM reisen WHERE id = ?", (rid,))


def sortiere(ids):
    with closing(verbinde()) as con, con:
        con.executemany("UPDATE reisen SET reihenfolge = ? WHERE id = ?", [(i, rid) for i, rid in enumerate(ids)])


# ---------------------------------------------------------------- Config fuer den Lauf

def config_dict():
    """Konfiguration im Format, das flugpreise.main() erwartet (frueher config.xlsx/json)."""
    e = einstellungen()
    konst = []
    for r in reisen():
        de = lambda iso: dt.date.fromisoformat(iso).strftime("%d.%m.%Y")  # noqa: E731
        k = {"id": r["id"], "name": r["name"], "aktiv": r["aktiv"], "typ": r["typ"], "ziele": r["ziele"],
             "zeitraum": f"{de(r['von'])}-{de(r['bis'])}", "naechte": [r["naechte_min"], r["naechte_max"]],
             "personen": r["personen"]}
        if r["typ"] == "hopping":
            k["min_aufenthalt_h"] = [h if h is not None else e["hopping_min_aufenthalt_h"]
                                     for h in (r["min_aufenthalt_h"] or [None] * len(r["ziele"]))]
        if r["schwelle_eur"] is not None:
            k["schwelle_eur"] = r["schwelle_eur"]
        if r["max_flugdauer_h"] is not None:
            k["max_flugdauer_h_pro_richtung"] = r["max_flugdauer_h"]
        konst.append(k)
    return {"waehrung": e["waehrung"], "abflug": e["abflug"],
            "job": {"zeitplan": {"frequenz_minuten": e["frequenz_minuten"],
                                 "verpasste_nachholen": e["verpasste_nachholen"]}},
            "ausgaben": {"best_of_excel": {"datei": "best-of.xlsx", "n": e["n_best"]}, "log_datei": "lauf.log"},
            "hopping_min_aufenthalt_h": e["hopping_min_aufenthalt_h"],
            "max_laufzeit_min": e["max_laufzeit_min"], "schritt_tage": e["schritt_tage"],
            "konstellationen": konst}


def importiere_config(cfg):
    """Einmalige Uebernahme einer Alt-Konfiguration (config.xlsx/json-Struktur)."""
    e = {"abflug": cfg.get("abflug") or ["FRA"],
         "n_best": cfg.get("ausgaben", {}).get("best_of_excel", {}).get("n", 20),
         "max_laufzeit_min": cfg.get("max_laufzeit_min", 24),
         "hopping_min_aufenthalt_h": cfg.get("hopping_min_aufenthalt_h", 48),
         "frequenz_minuten": cfg.get("job", {}).get("zeitplan", {}).get("frequenz_minuten")
                             or cfg.get("job", {}).get("zeitplan", {}).get("frequenz_stunden", 1) * 60,
         "verpasste_nachholen": cfg.get("job", {}).get("zeitplan", {}).get("verpasste_nachholen", True)}
    speichere_einstellungen(e)
    vorhanden = {r["name"].lower() for r in reisen()}
    for k in cfg.get("konstellationen", []):
        if k["name"].lower() in vorhanden:
            continue
        von, bis = zeitraum_iso(k.get("zeitraum"))
        n = k.get("naechte") or [7, 7]
        r = {"name": k["name"], "aktiv": k.get("aktiv", True), "typ": k.get("typ", "return"),
             "ziele": k.get("ziele", []), "min_aufenthalt_h": k.get("min_aufenthalt_h"),
             "von": von, "bis": bis, "naechte_min": min(n), "naechte_max": max(n),
             "schwelle_eur": k.get("schwelle_eur"), "max_flugdauer_h": k.get("max_flugdauer_h_pro_richtung"),
             "personen": k.get("personen", 1)}
        try:
            speichere_reise(r)
        except Ungueltig:
            # Altbestand darf unvollstaendig sein (z. B. Naechte passen nicht): inaktiv uebernehmen
            r["aktiv"] = False
            r["naechte_min"] = min(r["naechte_min"], max(1, (dt.date.fromisoformat(bis) - dt.date.fromisoformat(von)).days))
            r["notiz"] = "Beim Import angepasst – bitte prüfen."
            speichere_reise(r)


# ---------------------------------------------------------------- Laeufe und Angebote

def lauf_beginnen(reise_id, reise_name, ausloeser="task"):
    with closing(verbinde()) as con, con:
        return con.execute("INSERT INTO laeufe (reise_id, reise_name, start, ausloeser) VALUES (?,?,?,?)",
                           (reise_id, reise_name, jetzt(), ausloeser)).lastrowid


def lauf_beenden(lauf_id, status, abfragen=0, treffer=0, blockiert=0, bestpreis=None, hinweis=""):
    with closing(verbinde()) as con, con:
        con.execute("""UPDATE laeufe SET ende=?, status=?, abfragen=?, treffer=?, blockiert=?, bestpreis=?, hinweis=?
                       WHERE id=?""", (jetzt(), status, abfragen, treffer, blockiert, bestpreis, hinweis, lauf_id))


def bereinige_laeufe():
    """Laeufe, die abgewuergt wurden (Status LAEUFT, aelter als 3 h), als ABGEBROCHEN markieren."""
    grenze = (dt.datetime.now() - dt.timedelta(hours=3)).isoformat(timespec="seconds")
    with closing(verbinde()) as con, con:
        con.execute("UPDATE laeufe SET status='ABGEBROCHEN', ende=COALESCE(ende, start) WHERE status='LAEUFT' AND start < ?",
                    (grenze,))


AUSREISSER_FAKTOR = 3      # Preis > Faktor x Median der Reise (letzte 30 Tage) gilt als Ausreisser
AUSREISSER_MIN_WERTE = 10  # erst ab so vielen Vergleichspreisen wird gefiltert


def speichere_angebote(lauf_id, reise_id, angebote):
    """Je abgefragter Kombination (Abflug, Ziel, Hin-, Rueckdatum) das beste gueltige Angebot.
    Ausreisser (vermutlich Fehlpreise, z. B. Business statt Economy) werden verworfen.
    Rueckgabe: Liste der verworfenen Angebote."""
    t = jetzt()
    with closing(verbinde()) as con, con:
        grenze = (dt.datetime.now() - dt.timedelta(days=30)).isoformat(timespec="seconds")
        ref = [r[0] for r in con.execute("SELECT preis FROM angebote WHERE reise_id = ? AND abgefragt >= ?",
                                         (reise_id, grenze))] + [a["preis"] for a in angebote]
        verworfen = []
        if len(ref) >= AUSREISSER_MIN_WERTE:
            ref.sort()
            n = len(ref)
            median = ref[n // 2] if n % 2 else (ref[n // 2 - 1] + ref[n // 2]) / 2
            verworfen = [a for a in angebote if a["preis"] > AUSREISSER_FAKTOR * median]
            angebote = [a for a in angebote if a["preis"] <= AUSREISSER_FAKTOR * median]
        con.executemany("""INSERT INTO angebote (lauf_id, reise_id, abgefragt, orig, dest, dep, ret, preis, dauer_hin_min,
                           dauer_rueck_min, umstiege_hin, umstiege_rueck, airline, url, etappen)
                           VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                        [(lauf_id, reise_id, t, a["orig"], a["dest"], a["dep"], a["ret"], a["preis"],
                          a.get("dauer_hin_min"), a.get("dauer_rueck_min"), a.get("umstiege_hin"),
                          a.get("umstiege_rueck"), a.get("airline") or "", a.get("url") or "",
                          json.dumps(a["etappen"], ensure_ascii=False) if a.get("etappen") else None)
                         for a in angebote])
    return verworfen


def speichere_raster(lauf_id, reise_id, zellen):
    """zellen: [(orig, dest, dep, ret, preis)] aus dem Google-Datumsraster."""
    t = jetzt()
    with closing(verbinde()) as con, con:
        con.executemany("INSERT INTO raster (lauf_id, reise_id, abgefragt, orig, dest, dep, ret, preis) VALUES (?,?,?,?,?,?,?,?)",
                        [(lauf_id, reise_id, t, *z) for z in zellen])


def _juengstes_raster(con, reise_id, von, bis):
    return {(z["orig"], z["dest"], z["dep"], z["ret"]): dict(z) for z in con.execute("""
        SELECT * FROM (SELECT r.*, ROW_NUMBER() OVER (PARTITION BY orig, dest, dep, ret ORDER BY abgefragt DESC, id DESC) rn
                       FROM raster r WHERE reise_id = ? AND dep >= ? AND ret <= ?) WHERE rn = 1""",
        (reise_id, von, bis))}


def _angebot(r, schwelle=None):
    d = dict(r)
    d.pop("rn", None)
    d["etappen"] = json.loads(d["etappen"]) if d.get("etappen") else None
    d["reisetage"] = (dt.date.fromisoformat(d["ret"]) - dt.date.fromisoformat(d["dep"])).days
    d["unter"] = schwelle is not None and d["preis"] < schwelle
    d["alter_h"] = round((dt.datetime.now() - dt.datetime.fromisoformat(d["abgefragt"])).total_seconds() / 3600, 1)
    d["veraltet"] = d["alter_h"] > 36
    return d


def aktuelle_angebote(r):
    """Juengste Beobachtung je Kombination, die zur aktuellen Reise-Konfiguration passt
    (Reisefenster, Naechte, Abflug noch in der Zukunft)."""
    heute = dt.date.today().isoformat()
    with closing(verbinde()) as con:
        zeilen = con.execute("""
            SELECT * FROM (
              SELECT a.*, ROW_NUMBER() OVER (PARTITION BY orig, dest, dep, ret ORDER BY abgefragt DESC, id DESC) AS rn
              FROM angebote a WHERE reise_id = ?)
            WHERE rn = 1 AND dep >= ? AND dep >= ? AND ret <= ?""", (r["id"], r["von"], heute, r["bis"])).fetchall()
        raster = _juengstes_raster(con, r["id"], r["von"], r["bis"])
    aus = []
    for z in zeilen:
        a = _angebot(z, r["schwelle_eur"])
        neuer = raster.get((a["orig"], a["dest"], a["dep"], a["ret"]))
        if r["typ"] in ("return", "oneway") and neuer and neuer["abgefragt"] > a["abgefragt"] and neuer["preis"] > a["preis"] + 5:
            continue  # spaeteres Datumsraster: so guenstig gibt es die Verbindung nicht mehr
            # (Gabelflug nicht: dort ist das Raster eine Einzelflug-Summe, Multi-City kann darunter liegen)
        if r["typ"] in ("return", "gabel", "oneway") and not r["naechte_min"] <= a["reisetage"] <= r["naechte_max"]:
            continue
        aus.append(a)
    return aus


def bestpreise(nur_aktive=True):
    """{Reisename: {Route 'ORIG->DEST': bestes Angebot}} - Format der frueheren best-of-data.json."""
    aus = {}
    for r in reisen(nur_aktive):
        best = {}
        for a in aktuelle_angebote(r):
            route = f"{a['orig']}->{a['dest']}"
            if route not in best or a["preis"] < best[route]["preis"]:
                best[route] = a
        aus[r["name"]] = best
    return aus


def tagesbestpreise(tage=None, reise_id=None):
    """Bester Preis je Tag, Reise und Route (Format der frueheren historie.json)."""
    bed, par = [], []
    if tage:
        bed.append("substr(a.abgefragt, 1, 10) >= ?")
        par.append((dt.date.today() - dt.timedelta(days=tage - 1)).isoformat())
    if reise_id:
        bed.append("a.reise_id = ?")
        par.append(reise_id)
    where = ("WHERE " + " AND ".join(bed)) if bed else ""
    with closing(verbinde()) as con:
        zeilen = con.execute(f"""
            SELECT * FROM (
              SELECT substr(a.abgefragt, 1, 10) AS datum, r.name AS konstellation, a.orig, a.dest,
                     a.orig || '->' || a.dest AS route, a.preis, a.dep, a.ret, a.airline,
                     a.umstiege_hin, a.umstiege_rueck, a.reise_id,
                     ROW_NUMBER() OVER (PARTITION BY substr(a.abgefragt, 1, 10), a.reise_id, a.orig, a.dest
                                        ORDER BY a.preis, a.abgefragt DESC) AS rn
              FROM angebote a JOIN reisen r ON r.id = a.reise_id {where})
            WHERE rn = 1 ORDER BY datum, konstellation, route""", par).fetchall()
    aus = []
    for z in zeilen:
        d = dict(z)
        d.pop("rn")
        d["reisetage"] = (dt.date.fromisoformat(d["ret"]) - dt.date.fromisoformat(d["dep"])).days
        aus.append(d)
    return aus


def preis_matrix(reise_id):
    """Alle Varianten (Route x Abflugtag x Naechte) der aktuellen Reise-Konfiguration:
    juengster Rasterpreis, ergaenzt um das im Detail gepruefte Angebot (Dauer, Airline)."""
    r = reise(reise_id)
    if not r or r["typ"] not in ("return", "gabel", "oneway"):
        return []
    heute = dt.date.today().isoformat()
    with closing(verbinde()) as con:
        raster = _juengstes_raster(con, r["id"], max(r["von"], heute), r["bis"])
    detail = {(a["orig"], a["dest"], a["dep"], a["ret"]): a for a in aktuelle_angebote(r)}
    aus = []
    for key in set(raster) | set(detail):
        orig, dest, dep, ret = key
        n = (dt.date.fromisoformat(ret) - dt.date.fromisoformat(dep)).days
        if not r["naechte_min"] <= n <= r["naechte_max"] or dep < max(r["von"], heute):
            continue
        z, a = raster.get(key), detail.get(key)
        if a and (not z or a["abgefragt"] >= z["abgefragt"]):
            preis, stand = a["preis"], a["abgefragt"]
        else:
            preis, stand = z["preis"], z["abgefragt"]
        aus.append({"route": f"{orig}->{dest}", "orig": orig, "dest": dest, "dep": dep, "ret": ret, "naechte": n,
                    "preis": preis, "abgefragt": stand, "geprueft": bool(a), "airline": a["airline"] if a else "",
                    "dauer_hin_min": a["dauer_hin_min"] if a else None, "dauer_rueck_min": a["dauer_rueck_min"] if a else None,
                    "umstiege_hin": a["umstiege_hin"] if a else None, "umstiege_rueck": a["umstiege_rueck"] if a else None,
                    "unter": r["schwelle_eur"] is not None and preis < r["schwelle_eur"]})
    return sorted(aus, key=lambda x: (x["preis"], x["dep"]))


def warteschlange(e=None):
    """Abfrage nach Bedarf: aktive Reisen nach Dringlichkeit. Dringlicher = Preise aelter,
    Bestpreis nah an/unter der Schwelle, Abflug bald. Kurz nach einem Fehlschlag Pause."""
    e = e or einstellungen()
    jetzt_ = dt.datetime.now()
    heute = dt.date.today().isoformat()
    with closing(verbinde()) as con:
        erfolg = {z[0]: z[1] for z in con.execute(
            "SELECT reise_id, MAX(COALESCE(ende, start)) FROM laeufe WHERE status IN ('OK','TEILWEISE') GROUP BY reise_id")}
    letzte = letzter_lauf_je_reise()
    best = bestpreise()
    aus = []
    for r in reisen(nur_aktive=True):
        if r["bis"] < heute:
            continue
        ok = erfolg.get(r["id"])
        alter = (jetzt_ - dt.datetime.fromisoformat(ok)).total_seconds() / 3600 if ok else None
        prio, gruende = (1000.0 if alter is None else alter), []
        bp = min((a["preis"] for a in best.get(r["name"], {}).values()), default=None)
        if r["schwelle_eur"] and bp is not None and bp <= r["schwelle_eur"] * 1.1:
            prio *= 1.5
            gruende.append("nah an/unter Schwelle")
        bis_abflug = (dt.date.fromisoformat(max(r["von"], heute)) - dt.date.today()).days
        if bis_abflug <= 45:
            prio *= 1.3
            gruende.append("Abflug bald")
        faellig = alter is None or alter >= e.get("min_abstand_h", 3)
        l = letzte.get(r["id"])
        if l and l["status"] in ("BLOCKIERT", "FEHLER", "KEINE_TREFFER", "ABGEBROCHEN", "KONFIG_FEHLER") and l.get("ende") and \
                (jetzt_ - dt.datetime.fromisoformat(l["ende"])).total_seconds() < 2 * 3600:
            faellig = False
            gruende.append("Pause nach Fehlschlag")
        if alter is None:
            gruende.insert(0, "noch nie abgefragt")
        elif not faellig and "Pause nach Fehlschlag" not in gruende:
            gruende.insert(0, f"frisch (Mindestabstand {e.get('min_abstand_h', 3)} h)")
        aus.append({"id": r["id"], "name": r["name"], "alter_h": None if alter is None else round(alter, 1),
                    "prio": round(prio, 1), "faellig": faellig, "gruende": gruende, "bestpreis": bp})
    return sorted(aus, key=lambda x: (not x["faellig"], -x["prio"]))


def laeufe(limit=200, reise_id=None, tage=None):
    bed, par = [], []
    if reise_id:
        bed.append("reise_id = ?")
        par.append(reise_id)
    if tage:
        bed.append("start >= ?")
        par.append((dt.datetime.now() - dt.timedelta(days=tage)).isoformat(timespec="seconds"))
    where = ("WHERE " + " AND ".join(bed)) if bed else ""
    with closing(verbinde()) as con:
        return [dict(z) for z in con.execute(f"SELECT * FROM laeufe {where} ORDER BY start DESC LIMIT ?", par + [limit])]


def letzter_lauf_je_reise():
    with closing(verbinde()) as con:
        return {z["reise_id"]: dict(z) for z in con.execute("""
            SELECT * FROM (SELECT l.*, ROW_NUMBER() OVER (PARTITION BY reise_id ORDER BY start DESC) rn
                           FROM laeufe l WHERE reise_id IS NOT NULL) WHERE rn = 1""")}


def statistik():
    with closing(verbinde()) as con:
        q = lambda sql: con.execute(sql).fetchone()[0]  # noqa: E731
        return {"reisen": q("SELECT COUNT(*) FROM reisen"), "aktiv": q("SELECT COUNT(*) FROM reisen WHERE aktiv=1"),
                "angebote": q("SELECT COUNT(*) FROM angebote"), "raster": q("SELECT COUNT(*) FROM raster"), "laeufe": q("SELECT COUNT(*) FROM laeufe"),
                "erstes": q("SELECT MIN(abgefragt) FROM angebote"), "letztes": q("SELECT MAX(abgefragt) FROM angebote"),
                "db_bytes": DB_PFAD.stat().st_size if DB_PFAD.exists() else 0}


# ---------------------------------------------------------------- Sicherung / Reset

def sichern(grund="sicherung"):
    """Kopie der Datenbank als urlaub.db.bak-<Zeitstempel> (konsistent ueber die SQLite-Backup-API)."""
    ziel = DB_PFAD.with_name(f"{DB_PFAD.name}.bak-{dt.datetime.now():%Y-%m-%d_%H%M%S}")
    with closing(verbinde()) as con, closing(sqlite3.connect(ziel)) as dst:
        con.backup(dst)
    return ziel


def reset_preise():
    """Alle Preise und Laeufe loeschen, Reisen und Einstellungen bleiben. Vorher gesichert."""
    ziel = sichern("reset")
    with closing(verbinde()) as con, con:
        con.execute("DELETE FROM angebote")
        con.execute("DELETE FROM raster")
        con.execute("DELETE FROM laeufe")
    with closing(verbinde()) as con:
        con.execute("VACUUM")
    return ziel


def wiederherstellen(datei):
    p = DB_PFAD.with_name(Path(datei).name)
    if not p.name.startswith(DB_PFAD.name + ".bak-") or not p.exists():
        raise Ungueltig("Sicherung nicht gefunden.")
    sichern("vor-wiederherstellung")
    with closing(sqlite3.connect(p)) as src, closing(verbinde()) as con:
        src.backup(con)


def sicherungen():
    return [{"datei": p.name, "bytes": p.stat().st_size,
             "zeit": dt.datetime.fromtimestamp(p.stat().st_mtime).isoformat(timespec="seconds")}
            for p in sorted(DB_PFAD.parent.glob(DB_PFAD.name + ".bak-*"), reverse=True)]


def kopiere_nach(pfad):
    shutil.copy2(DB_PFAD, pfad)
