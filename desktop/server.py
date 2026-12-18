"""Desktop-App fuer cron-urlaubspreise: lokaler Webserver (nur 127.0.0.1) mit JSON-API.

Start:  desktop_starten.bat  (oder  python desktop/server.py)

Zusammenspiel:
  - Datenbasis ist urlaub.db (Modul datenbank.py): Reisen, Einstellungen, Preise, Laeufe.
  - Der Hintergrund-Task (flugpreise.py, Windows-Aufgabenplanung) liest dort die Reisen und
    schreibt Preise und Laeufe hinein - unabhaengig davon, ob die Desktop-App laeuft.
  - Die Desktop-App verwaltet Reisen/Einstellungen, zeigt Preise/Verlauf/Laeufe und
    steuert Task, Laeufe, Export der statischen Seite und Sicherungen.
Keine Zusatzpakete noetig (Standardbibliothek + Projektmodule).
"""
import datetime as dt
import json
import math
import os
import re
import subprocess
import sys
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

PROJEKT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJEKT))
import datenbank as db  # noqa: E402
import flugpreise as fp  # noqa: E402

WEB = Path(__file__).resolve().parent / "web"
PORT = int(os.environ.get("URLAUB_DESKTOP_PORT", "8130"))
TASK = "cron-urlaubspreise"
LAUF_AUSGABE = PROJEKT / "desktop-lauf.out"
SEK_JE_SUCHE = 8.5  # Erfahrungswert aus lauf.log (eine Google-Suche inkl. Laden)
KEIN_FENSTER = subprocess.CREATE_NO_WINDOW
TYPEN = {".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8",
         ".css": "text/css; charset=utf-8", ".svg": "image/svg+xml", ".json": "application/json",
         ".ico": "image/x-icon", ".png": "image/png"}


class Fehler(Exception):
    def __init__(self, status, text):
        super().__init__(text)
        self.status, self.text = status, text


def _ps(befehl, timeout=60):
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", befehl],
                       capture_output=True, text=True, timeout=timeout, creationflags=KEIN_FENSTER)
    return r.returncode, r.stdout.strip(), r.stderr.strip()


def _json_datei(name, standard):
    p = PROJEKT / name
    try:
        return json.loads(p.read_text(encoding="utf-8-sig")) if p.exists() else standard
    except (OSError, ValueError):
        return standard


# ---------------------------------------------------------------- Reisen

def _fp_reise(r, e):
    """Reise aus Datenbank/Formular -> Format, das flugpreise.py fuer die Proben erwartet."""
    de = lambda iso: dt.date.fromisoformat(iso).strftime("%d.%m.%Y")  # noqa: E731
    k = {"name": r.get("name"), "typ": r.get("typ") or "return", "ziele": r.get("ziele") or [],
         "zeitraum": f"{de(r['von'])}-{de(r['bis'])}",
         "naechte": [int(r.get("naechte_min") or 0), int(r.get("naechte_max") or 0)]}
    if k["typ"] == "hopping":
        roh = r.get("min_aufenthalt_h") or []
        k["min_aufenthalt_h"] = [(roh[i] if i < len(roh) and roh[i] not in (None, "") else e["hopping_min_aufenthalt_h"])
                                 for i in range(len(k["ziele"]))]
    return k


SEK_JE_RASTER = 16   # Datumsraster: Seite laden + Kalender oeffnen
SEK_JE_PRUEFUNG = 18  # Detailpruefung: Hin- und Rueckrichtung


def proben(r, e=None):
    """Was ein Lauf fuer diese Reise abfragt: Varianten, Raster-Abfragen, Pruefungen, Dauer."""
    e = e or db.einstellungen()
    try:
        k = _fp_reise(r, e)
        von, bis = dt.date.fromisoformat(r["von"]), dt.date.fromisoformat(r["bis"])
    except (KeyError, ValueError, TypeError):
        return {"fehler": "Reisefenster und Nächte angeben.", "paare": [], "suchen": 0}
    info = {"fenster_naechte": (bis - von).days, "vergangen": bis < dt.date.today(), "abflug": e["abflug"],
            "schritt_tage": e["schritt_tage"]}
    if k["typ"] == "hopping":
        starts = fp.hopping_proben(k, e["schritt_tage"])
        paare = [[d.isoformat(), None] for d in starts]
        kombis = len(starts) * len(e["abflug"])
        suchen = kombis * (len(k["ziele"]) + 1)
        dauer = suchen * 8.5
        info.update(varianten=len(paare), kacheln=0, pruefungen=0,
                    hinweis="Hopping: je Startdatum und Abflughafen wird jede Etappe einzeln gesucht (Schätzung).")
    elif k["typ"] == "oneway":
        erster = max(von, dt.date.today() + dt.timedelta(days=1))
        tage = max(0, (bis - erster).days + 1)
        routen = len(e["abflug"]) * len([x for z in k["ziele"] for x in z.split("/")])
        kombis = tage * routen
        grafiken = routen * max(1, math.ceil(tage / 50)) if tage else 0
        pruef = min(kombis, routen + e.get("pruefen_top", 6)) if kombis else 0
        suchen = grafiken + pruef
        dauer = grafiken * 10 + pruef * 9
        paare = [[(erster + dt.timedelta(days=i)).isoformat(), None] for i in range(tage)]
        info.update(varianten=tage, kacheln=0, raster=grafiken, pruefungen=pruef,
                    hinweis=f"Nur Hinflug: je Route eine Google-Preisgrafik ({grafiken} Abfragen) liefert den Preis jedes "
                            f"Abflugtags im Fenster; die günstigsten Tage werden im Detail geprüft (Flugdauer, Umstiege).")
    elif k["typ"] == "gabel":
        nmin, nmax = k["naechte"]
        var = fp.varianten(von, bis, nmin, nmax)
        hin, rueck = fp.gabel_ziele(k) if len(k["ziele"]) == 2 else ([], [])
        ab = len(e["abflug"])
        routen = ab * len(hin) * len(rueck)
        kombis = len(var) * routen
        grafiken = ab * (len(hin) + len(rueck)) * max(1, math.ceil(((bis - von).days + 1) / 50))
        top = e.get("pruefen_top", 6)
        pruef = min(kombis, top + min(routen, 8)) if kombis else 0
        suchen = grafiken + 2 * pruef + min(pruef, top)
        dauer = grafiken * 10 + pruef * 14 + min(pruef, top) * 20
        paare = [[d.isoformat(), r_.isoformat()] for d, r_ in var]
        info.update(varianten=len(var), kacheln=0, raster=grafiken, pruefungen=pruef,
                    hinweis=f"Gabelflug: Hin- und Rückflug je Strecke über die Google-Preisgrafik ({grafiken} Abfragen, "
                            f"alle Tage auf einmal), kombiniert zu allen Varianten mit {nmin}–{nmax} Nächten. Die günstigsten "
                            f"werden als Einzelflüge und als Multi-City-Ticket geprüft, das Günstigere zählt.")
    else:
        nmin, nmax = k["naechte"]
        var = fp.varianten(von, bis, nmin, nmax)
        kacheln = fp.raster_kacheln(von, bis, nmin, nmax)
        routen = len(e["abflug"]) * len(k["ziele"])
        kombis = len(var) * routen
        raster = len(kacheln) * routen
        pruef = min(kombis, routen + e.get("pruefen_top", 6)) if kombis else 0
        suchen = raster + 2 * pruef
        dauer = raster * SEK_JE_RASTER + pruef * SEK_JE_PRUEFUNG
        paare = [[d.isoformat(), r_.isoformat()] for d, r_ in var]
        info.update(varianten=len(var), kacheln=len(kacheln), raster=raster, pruefungen=pruef,
                    hinweis=f"Jeder Abflugtag mit {nmin}–{nmax} Nächten wird geprüft: {len(kacheln)} Datumsraster je Route "
                            f"(je bis zu 7×7 Tage) liefern die Preise aller Varianten, die günstigsten werden danach "
                            f"im Detail geprüft (Flugdauer, Umstiege, Airline).")
    return {**info, "paare": paare, "kombinationen": kombis, "suchen": suchen, "dauer_s": round(dauer),
            "laeufe_noetig": max(1, math.ceil(dauer / (e["max_laufzeit_min"] * 60))) if suchen else 0}


def _alter_h(iso):
    if not iso:
        return None
    return round((dt.datetime.now() - dt.datetime.fromisoformat(iso)).total_seconds() / 3600, 1)


def reisen_liste():
    e = db.einstellungen()
    best = db.bestpreise(nur_aktive=False)
    letzte = db.letzter_lauf_je_reise()
    heute = dt.date.today().isoformat()
    aus = []
    for r in db.reisen():
        routen = sorted(best.get(r["name"], {}).values(), key=lambda a: a["preis"])
        b = routen[0] if routen else None
        if r["bis"] < heute:
            fenster = "vergangen"
        elif r["von"] <= heute:
            fenster = "läuft"
        else:
            fenster = "geplant"
        pr = proben(r, e)
        aus.append({**r, "bestpreis": b["preis"] if b else None,
                    "beste_route": f"{b['orig']}→{b['dest']}" if b else None,
                    "beste_daten": [b["dep"], b["ret"]] if b else None,
                    "unter": bool(b and r["schwelle_eur"] is not None and b["preis"] < r["schwelle_eur"]),
                    "abgefragt": max((a["abgefragt"] for a in routen), default=None),
                    "alter_h": _alter_h(max((a["abgefragt"] for a in routen), default=None)),
                    "routen": len(routen), "fenster": fenster, "suchen": pr.get("suchen", 0),
                    "dauer_s": pr.get("dauer_s", 0), "varianten": pr.get("kombinationen", 0),
                    "konfig_fehler": r["aktiv"] and pr.get("suchen", 0) == 0,
                    "letzter_lauf": letzte.get(r["id"])})
    return aus


def reise_detail(rid):
    r = db.reise(rid)
    if not r:
        raise Fehler(404, "Reise nicht gefunden.")
    routen = sorted(db.bestpreise(nur_aktive=False).get(r["name"], {}).values(), key=lambda a: a["preis"])
    return {"reise": r, "routen": routen, "laeufe": db.laeufe(30, rid), "proben": proben(r)}


def sammel(b):
    ids = [int(i) for i in b.get("ids", [])]
    if not ids:
        raise Fehler(400, "Keine Reisen ausgewählt.")
    a = b.get("aktion")
    if a in ("aktivieren", "deaktivieren"):
        db.setze_aktiv(ids, a == "aktivieren")
    elif a == "zeitraum":
        db.setze_zeitraum(ids, b.get("von"), b.get("bis"), b.get("naechte_min"), b.get("naechte_max"))
    elif a == "loeschen":
        for i in ids:
            db.loesche_reise(i)
    else:
        raise Fehler(400, "Unbekannte Aktion.")
    return {"ok": True}


def duplizieren(rid):
    r = db.reise(rid)
    if not r:
        raise Fehler(404, "Reise nicht gefunden.")
    namen = {x["name"].lower() for x in db.reisen()}
    n, i = f"{r['name']} (Kopie)", 2
    while n.lower() in namen:
        n, i = f"{r['name']} (Kopie {i})", i + 1
    return db.speichere_reise({**r, "id": None, "name": n, "aktiv": False})


# ---------------------------------------------------------------- Uebersicht, Log

def uebersicht():
    liste = reisen_liste()
    aktiv = [r for r in liste if r["aktiv"]]
    mit = [r for r in aktiv if r["bestpreis"] is not None]
    return {"statistik": db.statistik(), "reisen": liste,
            "guenstigste": min(mit, key=lambda r: r["bestpreis"]) if mit else None,
            "unter": sum(1 for r in aktiv if r["unter"]),
            "veraltet": sum(1 for r in mit if (r["alter_h"] or 0) > 36),
            "konfig_fehler": [r["name"] for r in aktiv if r["konfig_fehler"]],
            "laeufe": db.laeufe(12), "task": task_status(), "warteschlange": db.warteschlange()}


_LOG = re.compile(r"^(\S+) \| (.*?) \| Status: (\S+)(?: \| (.*))?$")


def log_zeilen(tage=7):
    p = PROJEKT / "lauf.log"
    if not p.exists():
        return []
    grenze = (dt.datetime.now() - dt.timedelta(days=tage)).isoformat()
    aus = []
    for z in p.read_text(encoding="utf-8", errors="replace").splitlines():
        m = _LOG.match(z.strip())
        if m and m.group(1) >= grenze:
            aus.append({"zeit": m.group(1), "reise": m.group(2), "status": m.group(3), "text": m.group(4) or ""})
    return aus[::-1]


# ---------------------------------------------------------------- Task und Laeufe

_zustand = {"zeit": 0.0, "wert": None}
_zustand_lock = threading.Lock()


def _windows_zustand(frisch=False):
    """Task-Status und laufende flugpreise.py-Prozesse in EINEM PowerShell-Aufruf
    (PowerShell-Start kostet ~1 s), 5 s zwischengespeichert."""
    import time
    with _zustand_lock:
        if not frisch and _zustand["wert"] and time.time() - _zustand["zeit"] < 5:
            return _zustand["wert"]
        try:
            code, out, _ = _ps(
                "$p = @(Get-CimInstance Win32_Process -Filter \"Name like 'python%'\" | Where-Object { "
                "$_.CommandLine -match 'flugpreise\\.py' -and $_.CommandLine -notmatch 'nur-export' }).Count; "
                f"$t = Get-ScheduledTask -TaskName '{TASK}' -ErrorAction SilentlyContinue; "
                "if ($t) { $i = $t | Get-ScheduledTaskInfo; "
                "$f = { param($d) if ($d -and $d.Year -gt 2000) { $d.ToString('s') } else { $null } }; "
                "$task = [pscustomobject]@{ status = \"$($t.State)\"; letzter = (& $f $i.LastRunTime); "
                "naechster = (& $f $i.NextRunTime); ergebnis = $i.LastTaskResult; intervall = \"$($t.Triggers[0].Repetition.Interval)\" } } "
                "else { $task = [pscustomobject]@{ status = 'Fehlt'; hinweis = 'Task nicht eingerichtet.' } }; "
                "[pscustomobject]@{ task = $task; prozesse = $p } | ConvertTo-Json -Compress -Depth 3", timeout=20)
            wert = json.loads(out) if code == 0 and out else {"task": {"status": "Unbekannt"}, "prozesse": 0}
        except (subprocess.TimeoutExpired, ValueError):
            wert = {"task": {"status": "Unbekannt", "hinweis": "Aufgabenplanung antwortet nicht."}, "prozesse": 0}
        _zustand.update(zeit=time.time(), wert=wert)
        return wert


def task_status(frisch=False):
    return _windows_zustand(frisch)["task"]


def task_setzen(aktiv):
    code, _, err = _ps(f"{'Enable' if aktiv else 'Disable'}-ScheduledTask -TaskName '{TASK}' | Out-Null")
    if code != 0:
        raise Fehler(500, err[:200] or "Task konnte nicht geändert werden.")
    return task_status(frisch=True)


def task_registrieren():
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(PROJEKT / "register_task.ps1")], capture_output=True, text=True,
                       timeout=120, cwd=PROJEKT, creationflags=KEIN_FENSTER)
    if r.returncode != 0:
        raise Fehler(500, (r.stderr or r.stdout).strip()[:300])
    return {"ausgabe": r.stdout.strip(), "task": task_status(frisch=True)}


_lauf = {"proc": None, "start": None, "art": ""}
_lauf_lock = threading.Lock()


def laeuft_extern(frisch=False):
    return _windows_zustand(frisch)["prozesse"] > 0


def lauf_status():
    with _lauf_lock:
        p = _lauf["proc"]
        eigen = p is not None and p.poll() is None
        info = {"eigen": eigen, "art": _lauf["art"], "start": _lauf["start"],
                "exitcode": None if (p is None or eigen) else p.returncode}
    info["laeuft"] = eigen or laeuft_extern()
    info["ausgabe"] = LAUF_AUSGABE.read_text(encoding="utf-8", errors="replace")[-8000:] if LAUF_AUSGABE.exists() else ""
    info["aktuell"] = next((l for l in db.laeufe(5) if l["status"] == "LAEUFT"), None)
    return info


def lauf_starten(art, reise=None, sichtbar=False):
    with _lauf_lock:
        if (_lauf["proc"] and _lauf["proc"].poll() is None) or laeuft_extern(frisch=True):
            raise Fehler(409, "Es läuft bereits eine Abfrage.")
        if art == "reise":
            if not reise:
                raise Fehler(400, "Keine Reise gewählt.")
            cmd = [sys.executable, "-u", "flugpreise.py", "--reise", reise]
            text = f"Reise „{reise}“"
        elif art == "alle":
            cmd = [sys.executable, "-u", "flugpreise.py", "--alle"]
            text = "alle aktiven Reisen"
        else:
            cmd = [sys.executable, "-u", "flugpreise.py"]
            text = "fällige Reisen"
        if sichtbar:
            cmd.append("--sichtbar")
        aus = LAUF_AUSGABE.open("w", encoding="utf-8")
        aus.write(f"[{dt.datetime.now():%H:%M:%S}] Start: {text}\n")
        aus.flush()
        env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
        _lauf["proc"] = subprocess.Popen(cmd, cwd=PROJEKT, stdout=aus, stderr=subprocess.STDOUT,
                                         creationflags=KEIN_FENSTER, env=env)
        _lauf["start"] = dt.datetime.now().isoformat(timespec="seconds")
        _lauf["art"] = text


def lauf_abbrechen():
    with _lauf_lock:
        p = _lauf["proc"]
        if not p or p.poll() is not None:
            raise Fehler(409, "Kein von hier gestarteter Lauf aktiv.")
        subprocess.run(["taskkill", "/PID", str(p.pid), "/T", "/F"], capture_output=True, creationflags=KEIN_FENSTER)
    db.bereinige_laeufe()


def exportieren(veroeffentlichen):
    r = subprocess.run([sys.executable, "flugpreise.py", "--nur-export"] +
                       ([] if veroeffentlichen else ["--keine-veroeffentlichung"]),
                       cwd=PROJEKT, capture_output=True, text=True, timeout=300, creationflags=KEIN_FENSTER,
                       env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    if r.returncode != 0:
        raise Fehler(500, (r.stderr or r.stdout).strip()[-400:])
    return {"ausgabe": r.stdout.strip(), "veroeffentlicht": veroeffentlichen}


def reset():
    if lauf_status()["laeuft"]:
        raise Fehler(409, "Es läuft gerade eine Abfrage – Reset erst danach.")
    stempel = dt.datetime.now().strftime("%Y-%m-%d_%H%M")
    for n in ("state.json", "lauf.log"):
        p = PROJEKT / n
        if p.exists():
            p.replace(PROJEKT / f"{n}.bak-{stempel}")
    return {"sicherung": db.reset_preise().name}


def system_info():
    repo = fp.PFADE.get("github_pages_repo")
    return {"projekt": str(PROJEKT), "datenbank": str(db.DB_PFAD), "zielordner": str(fp.ZIEL),
            "pages_repo": repo, "pages_url": ("https://%s.github.io/%s/" % tuple(repo.split("/"))) if repo else None,
            "statistik": db.statistik(), "sicherungen": db.sicherungen(),
            "export_stand": _datei_zeit(fp.ZIEL / "daten.json")}


def _datei_zeit(p):
    return dt.datetime.fromtimestamp(p.stat().st_mtime).isoformat(timespec="seconds") if p.exists() else None


# ---------------------------------------------------------------- HTTP

class Handler(BaseHTTPRequestHandler):
    server_version = "UrlaubDesktop/2"

    def log_message(self, *a):
        pass

    def _senden(self, status, body, typ="application/json; charset=utf-8"):
        if not isinstance(body, bytes):
            body = json.dumps(body, ensure_ascii=False, default=str).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", typ)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _erlaubt(self):
        # Nur fuer diesen Rechner: fremde Webseiten duerfen den Server nicht fernsteuern
        # (DNS-Rebinding ueber den Host-Header, CSRF ueber Origin + eigenen Header).
        lokal = lambda h: h in ("127.0.0.1", "localhost") or h.endswith(".localhost")  # noqa: E731
        if not lokal((self.headers.get("Host") or "").rsplit(":", 1)[0]):
            return False
        if self.command != "GET":
            if self.headers.get("X-Urlaub") != "1":
                return False
            origin = self.headers.get("Origin")
            if origin and not lokal(urlparse(origin).hostname or ""):
                return False
        return True

    def _body(self):
        n = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(n)) if n else {}

    do_GET = do_POST = do_PUT = do_DELETE = lambda self: self._dispatch()

    def _dispatch(self):
        if not self._erlaubt():
            return self._senden(403, {"fehler": "nicht erlaubt"})
        url = urlparse(self.path)
        try:
            if url.path.startswith("/api/"):
                return self._senden(200, self._api(url.path[5:].strip("/"), parse_qs(url.query)))
            return self._statisch(url.path)
        except Fehler as e:
            return self._senden(e.status, {"fehler": e.text})
        except db.Ungueltig as e:
            return self._senden(400, {"fehler": str(e)})
        except Exception as e:
            return self._senden(500, {"fehler": f"{type(e).__name__}: {e}"})

    def _statisch(self, pfad):
        if pfad.startswith("/statisch"):  # Vorschau der exportierten statischen Seite
            ziel = fp.ZIEL.resolve()
            datei = (ziel / (pfad[len("/statisch"):].lstrip("/") or "index.html")).resolve()
            if datei.name not in ("index.html", "daten.json") or datei.parent != ziel or not datei.is_file():
                return self._senden(404, b"nicht gefunden", "text/plain")
            return self._senden(200, datei.read_bytes(), TYPEN.get(datei.suffix, "application/octet-stream"))
        datei = (WEB / (pfad.lstrip("/") or "index.html")).resolve()
        if WEB not in datei.parents or not datei.is_file():
            datei = WEB / "index.html"  # Single-Page-App
        self._senden(200, datei.read_bytes(), TYPEN.get(datei.suffix, "application/octet-stream"))

    def _api(self, pfad, q):
        m, teile = self.command, pfad.split("/")
        arg = lambda n, s=None: q.get(n, [s])[0]  # noqa: E731
        # Reisen
        if pfad == "reisen":
            if m == "GET":
                return reisen_liste()
            if m == "POST":
                return db.speichere_reise({**self._body(), "id": None})
        if pfad == "reisen/sammel" and m == "POST":
            return sammel(self._body())
        if pfad == "reisen/reihenfolge" and m == "POST":
            db.sortiere([int(i) for i in self._body()["ids"]])
            return {"ok": True}
        if teile[0] == "reisen" and len(teile) >= 2 and teile[1].isdigit():
            rid = int(teile[1])
            if len(teile) == 2:
                if m == "GET":
                    return reise_detail(rid)
                if m == "PUT":
                    return db.speichere_reise({**self._body(), "id": rid})
                if m == "DELETE":
                    db.loesche_reise(rid)
                    return {"ok": True}
            if teile[2:] == ["duplizieren"] and m == "POST":
                return duplizieren(rid)
            if teile[2:] == ["matrix"] and m == "GET":
                typ = (db.reise(rid) or {}).get("typ", "return")
                return [{**x, "url": fp.suche_link(typ, x["orig"], x["dest"], x["dep"], x["ret"])} for x in db.preis_matrix(rid)]
        if pfad == "proben" and m == "POST":
            b = self._body()
            return proben(b["reise"])
        # Auswertungen
        if pfad == "uebersicht" and m == "GET":
            return uebersicht()
        if pfad == "verlauf" and m == "GET":
            t = arg("tage")
            return db.tagesbestpreise(int(t) if t else None, int(arg("reise")) if arg("reise") else None)
        if pfad == "preise" and m == "GET":
            return [{**a, "reise": n} for n, rt in db.bestpreise().items() for a in rt.values()]
        if pfad == "laeufe" and m == "GET":
            return db.laeufe(int(arg("limit", "300")), int(arg("reise")) if arg("reise") else None,
                             int(arg("tage")) if arg("tage") else None)
        if pfad == "log" and m == "GET":
            return log_zeilen(int(arg("tage", "7")))
        # Einstellungen
        if pfad == "einstellungen":
            if m == "GET":
                return db.einstellungen()
            if m == "PUT":
                return db.speichere_einstellungen(self._body())
        # Task, Laeufe, Export
        if pfad == "status" and m == "GET":
            return {"task": task_status(), "lauf": lauf_status(), "warteschlange": db.warteschlange(),
                    "jetzt": dt.datetime.now().isoformat(timespec="seconds")}
        if pfad == "lauf":
            if m == "GET":
                return lauf_status()
            if m == "POST":
                b = self._body()
                lauf_starten(b.get("art", "naechste"), b.get("reise"), bool(b.get("sichtbar")))
                return lauf_status()
        if pfad == "lauf/abbrechen" and m == "POST":
            lauf_abbrechen()
            return {"ok": True}
        if pfad == "task" and m == "POST":
            return task_setzen(bool(self._body().get("aktiv")))
        if pfad == "task/registrieren" and m == "POST":
            return task_registrieren()
        if pfad == "export" and m == "POST":
            return exportieren(bool(self._body().get("veroeffentlichen")))
        # System
        if pfad == "system" and m == "GET":
            return system_info()
        if pfad == "reset" and m == "POST":
            return reset()
        if pfad == "sicherung" and m == "POST":
            return {"datei": db.sichern().name}
        if pfad == "wiederherstellen" and m == "POST":
            if lauf_status()["laeuft"]:
                raise Fehler(409, "Es läuft gerade eine Abfrage.")
            db.wiederherstellen(self._body()["datei"])
            return {"ok": True}
        raise Fehler(404, "Unbekannte Anfrage")


def main():
    fp.lade_aktuelle_config()  # legt die Datenbank an und uebernimmt beim ersten Mal die Alt-Konfiguration
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    url = f"http://localhost:{PORT}/"
    print(f"Urlaubspreise läuft auf {url}  – dieses Fenster offen lassen, Strg+C beendet.")
    if "--kein-browser" not in sys.argv:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
