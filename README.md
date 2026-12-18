# cron-urlaubspreise – Marktbeobachtung

> **Namenskonvention:** Das `cron-`-Prefix kennzeichnet dieses Verzeichnis als
> Projekt eines geplanten (gescheduleten) Tasks. Alle weiteren Cron-Projekte folgen
> demselben Schema (`cron-<thema>`), damit geplante Aufgaben auf einen Blick erkennbar sind.

Regelmäßige, automatisierte Abfrage von Flugpreisen für grob definierte
Reisen. Läuft **lokal** über die Windows-Aufgabenplanung und einen
**headless Browser** (Playwright/Chromium) – unsichtbar im Hintergrund, **datumsgenau**.
Sucht die aktuell günstigsten Optionen und pflegt eine Historie sowie eine
Best-of-Übersicht. **Zustellung erfolgt passiv**: kein aktiver Benachrichtigungskanal –
die Ergebnisse liegen lokal (`best-of.xlsx` / `preise.csv`) und werden bei Bedarf
selbst eingesehen. **Läuft nur, wenn der PC an ist**; verpasste Läufe werden **nicht**
nachgeholt.

> **Warum lokal + headless statt Cloud?** Datumsgenaue Flugpreise stehen nur hinter
> der interaktiven Suchmaske der Portale – ein statischer Cloud-Abruf liefert nur grobe
> „ab"-Lockpreise (im Test um Faktor ~3 daneben). Ein echter Browser liefert exakte
> Preise; headless läuft er unsichtbar im Hintergrund, ohne bei der Arbeit zu stören.
> Preis dafür: der PC muss laufen.

## Architektur (seit Dezember 2026)

```
 Desktop-App (desktop_starten.bat)          Hintergrund-Task (Windows-Aufgabenplanung)
 http://localhost:8130                       flugpreise.py, stündlich
   Reisen & Einstellungen pflegen  ─┐     ┌─  liest Reisen/Einstellungen
   Preise, Verlauf, Läufe ansehen   ├──►  urlaub.db  ◄──┤  schreibt Preise + Läufe
   Task/Läufe steuern, Export       ─┘   (SQLite)    └─  exportiert danach:
                                                          best-of.xlsx, best-of.html,
                                                          statische Seite (index.html + daten.json)
                                                          → Zielordner + GitHub Pages (nur lesend)
```

| Aspekt | Entscheidung |
|---|---|
| Datenbasis | **`urlaub.db`** (SQLite, Modul `datenbank.py`): Reisen, Einstellungen, **jede gefundene Verbindung mit Zeitstempel**, jeder Lauf. Bestpreise und Verlauf werden daraus abgeleitet; nichts wird überschrieben. |
| Verwaltung | **Desktop-App** (`desktop/`, lokaler Webserver nur auf 127.0.0.1, keine Zusatzpakete). Einziger Ort zum Bearbeiten von Reisen und Einstellungen. |
| Hintergrund | **Windows-Aufgabenplanung** startet `flugpreise.py` (headless Chromium/Playwright); läuft unabhängig davon, ob die Desktop-App offen ist. |
| Handy | **Statische Seite** auf GitHub Pages (https://marius0815.github.io/urlaub-preise/), reines Abfallprodukt: `index.html` (fest, `web/static/`) + `daten.json` (je Lauf neu). Nur lesend. |
| Alt-Konfiguration | `config.xlsx` wird nur noch **einmalig** beim ersten Start in die Datenbank übernommen. |

## Desktop-App

Start: Doppelklick auf **`desktop_starten.bat`** – öffnet http://localhost:8130 im Browser
(Fenster offen lassen; Schließen beendet die App, nicht den Hintergrund-Task).

| Bereich | Inhalt |
|---|---|
| Übersicht | Bestpreis je Reise gegen Schwelle, Hinweise (Task pausiert, Konfig-Probleme, veraltete Preise), letzte Läufe |
| Reisen | Liste mit Suche/Filter, Sortieren per Ziehen (= Reihenfolge der Rotation), Sammelaktionen (aktivieren, deaktivieren, gemeinsames Reisefenster, löschen). Je Reise: Überblick mit Verlaufsdiagramm, **Bearbeiten mit Abfrage-Vorschau** (welche Datumspaare, wie viele Suchen, geschätzte Dauer; warnt, wenn Nächte nicht ins Fenster passen), Preiskalender, Läufe |
| Preise | alle aktuellen Bestpreise, filter- und sortierbar, mit Alter der Preise |
| Verlauf | Tagesbestpreise je Route oder je Reise über 7 Tage bis „alles" |
| Läufe & Task | Task pausieren/aktivieren/neu einrichten, Lauf sofort starten (nächste Reise, bestimmte Reise, ganze Rotation) mit Live-Ausgabe, heutige Rotation, Lauf-Historie, Protokoll |
| Einstellungen | Abflughäfen, Abstand der Abflugtage, Laufzeitlimit, Zeitplan |
| Export & System | statische Seite erzeugen/veröffentlichen, Datenbank-Sicherungen anlegen/wiederherstellen, Preise & Läufe zurücksetzen |

## Dateien

| Datei | Zweck |
|---|---|
| `urlaub.db` | Datenbasis (nicht im Repo). Sicherungen: `urlaub.db.bak-*` |
| `datenbank.py` | Schema und Zugriff auf die Datenbank |
| `flugpreise.py` | Hintergrund-Lauf (Abfrage) und Export (`--nur-export`) |
| `desktop/` | Desktop-App: `server.py` (API) + `web/` (Oberfläche) |
| `web/static/index.html` | statische Handy-Seite (lädt `daten.json`) |
| `config-pfad.json` | Zielordner für Ausgaben, GitHub-Pages-Repo |
| `lauf.log` | Lauf-Protokoll, rollierend 7 Tage (die Läufe stehen zusätzlich vollständig in der Datenbank) |
| Zielordner | `best-of.xlsx`, `best-of.html`, `index.html` + `daten.json` – bei jedem Lauf neu erzeugt |

## Ablauf eines Laufs

1. **Warteschlange:** Aus allen aktiven Reisen werden die *fälligen* nach Dringlichkeit sortiert
   (lange nicht abgefragt, Bestpreis nah an/unter der Schwelle, Abflug bald). Eine Reise ist
   frühestens nach `min_abstand_h` Stunden wieder fällig, nach einem Fehlschlag erst nach 2 h.
   Der Lauf arbeitet fällige Reisen ab, bis das Zeitbudget (`max_laufzeit_min`) verbraucht ist.
2. **Datumsraster:** Für jede Route (Abflughafen × Ziel) liest der Lauf das Google-Datumsraster
   (7 × 7 Tage je Abfrage). Wenige Abfragen decken so **jede Variante** ab: jeden Abflugtag im
   Reisefenster mit jeder Reisedauer zwischen Nächte min. und max. Alle Rasterpreise werden in
   der Tabelle `raster` gespeichert.
3. **Detailprüfung:** Die günstigste Variante je Route und die insgesamt günstigsten
   (`pruefen_top`) werden einzeln gesucht (Hin- und Rückrichtung). Erst damit sind Flugdauer-Limit,
   Umstiege und Airline geprüft; diese Angebote stehen in `angebote` und zählen als Bestpreis.
   Zeigt ein späteres Raster für eine Verbindung einen höheren Preis, gilt das alte Angebot
   nicht mehr.
4. Lauf in Datenbank und `lauf.log` vermerken, danach Export (Excel, `best-of.html`,
   statische Seite + GitHub Pages).

Es läuft immer nur ein Abfrage-Lauf gleichzeitig (`lauf.lock`). Hopping-Reisen werden wie
bisher mit gestuften Startdaten (`schritt_tage`) abgefragt.

**Nur Hinflug (One-Way):** Das Reisefenster sind die möglichen Abflugtage, Nächte entfallen
(gespeichert als 0/0, Angebote mit `ret = dep`). Je Route eine Google-**Preisgrafik** (Preise
aller Abflugtage, ca. 60 Tage je Abfrage) → `raster`; die günstigsten Tage werden als
One-Way-Suche im Detail geprüft (Flugdauer, Umstiege, Airline).

**Gabelflug (Open Jaw):** Hinflug zu einem Ort (z. B. `BKK`), Rückflug von einem anderen Ort
(z. B. `HAN/DAD/SGN`) zurück zum Abflughafen; der Weg dazwischen wird nicht geplant. Gespeichert
als `ziele = [Hinziel(e), Rückort(e)]`, die Route heißt `HIN-RUECK` (z. B. `FRA->BKK-SGN`).
Ablauf: je Hin- und Rückstrecke eine Google-**Preisgrafik** (One-Way-Preise für ca. 60 Tage auf
einmal), kombiniert zu allen Varianten (Abflugtag × Nächte) → Tabelle `raster`. Die günstigsten
werden geprüft: beide Flüge einzeln (Dauer-Limit) und für die besten `pruefen_top` zusätzlich als
**Multi-City-Ticket** – der günstigere Gesamtpreis zählt (Airline-Feld nennt die Ticketart).

## Logging (`lauf.log`)

Da zur Laufzeit **keine KI** mitläuft, ist das Log die einzige Kontrolle, ob ein Lauf
sauber war. Pro Ausführung wird **je Reise genau eine Zeile** angehängt:

```
<zeitstempel> | <reise> | Status: <OK|KEINE_TREFFER|BLOCKIERT|FEHLER> | Routen: <n> | gueltige Treffer: <n> | guenstigster: <preis> EUR (<route>) | Dauer: <sek>s | <hinweis>
```

Beispiel:

```
2026-06-14T14:00:07 | kenia | Status: OK | Routen: 10 | gueltige Treffer: 7 | guenstigster: 1125 EUR (FRA->MBA) | Dauer: 138s |
2026-06-14T14:02:31 | kenia | Status: BLOCKIERT | Routen: 10 | gueltige Treffer: 0 | guenstigster: - | Dauer: 22s | Captcha auf Google Flights
```

`Status`-Werte: **OK** (Treffer geschrieben), **KEINE_TREFFER** (Abfrage lief, aber nichts
erfüllte die Filter), **BLOCKIERT** (Captcha/Bot-Wall), **FEHLER** (Skript-/Ladefehler).
So erkennst du auf einen Blick, wenn das Scraping gewartet werden muss.

**Wichtig:** Reisen, die in einem Lauf **gar nicht abgefragt** wurden (z. B. wegen
`--limit` übersprungen), erzeugen **keine** Log-Zeile. Geloggt wird nur, was tatsächlich
abgefragt wurde.

## Zeitplan (konfigurierbar, `job.zeitplan`)

Der Job läuft **nur innerhalb eines täglichen Zeitfensters** und darin in fester Frequenz:

| Feld | Bedeutung | Beispiel |
|---|---|---|
| `zeitfenster.von` | frühester Start am Tag (HH:MM) | `"08:00"` |
| `zeitfenster.bis` | spätester Lauf am Tag (HH:MM) | `"22:00"` |
| `frequenz_minuten` | Abstand zwischen Läufen in Minuten | `60` |
| `verpasste_nachholen` | verpasste Läufe (PC war aus) nachholen? | `false` |

Beispiel `08:00`–`22:00`, alle `6` h → Läufe um **08:00, 14:00, 20:00**. War der PC
zu einem Slot aus, wird dieser **nicht** nachgeholt – der nächste reguläre Slot greift.
Diese Werte werden beim Einrichten in die Trigger der Windows-Aufgabenplanung übersetzt
(„Task bei verpasstem Start sobald möglich ausführen" bleibt **deaktiviert**).

## Best-of-Excel: Reiter-Struktur

Die Datei wird bei jedem Lauf frisch erzeugt und enthält **nur aktuell gültige** Angebote
(Filter: Preis, max. Flugdauer/Richtung). Zwei Reiter-Typen:

| Reiter | Inhalt |
|---|---|
| **`Best Of`** | Die **Top N** besten gültigen Angebote **über alle Reisen** hinweg – die globale Bestenliste. `N` aus `ausgaben.best_of_excel.n` (Standard 3). |
| **je Reise** (Reitername = Reisename, z. B. `kenia`) | Für **diese** Reise der **beste Preis je Route/Ziel** (Abflughafen × Ziel), nach Preis sortiert. |

So zeigt „Best Of" die absoluten Top-Treffer, und jeder Reise-Reiter den Detail-Überblick,
welche Route innerhalb der Reise gerade am günstigsten ist.

## Vorgaben pflegen (Altformat `config.xlsx`)

> Seit Dezember 2026 werden Reisen und Einstellungen in der **Desktop-App** gepflegt. Die
> `config.xlsx` wird nur beim allerersten Start in die Datenbank übernommen; die folgende
> Beschreibung gilt für diese Übernahme.

Vorgaben ändern = einfach `config.xlsx` in Excel bearbeiten und speichern. Der nächste
Lauf nutzt automatisch die neue Version – die Routine selbst muss **nicht** neu angelegt
werden.

### Reiter „Einstellungen" (zentral, gilt für alle Reisen)

| Schlüssel | Bedeutung | Beispiel |
|---|---|---|
| `abflug` | mögliche Abflughäfen (IATA), Komma-getrennt | `FRA, AMS, BER` |
| `frequenz_stunden` | Job-Intervall in Stunden | `1` |
| `verpasste_nachholen` | verpasste Läufe nachholen (`ja`/`nein`) | `ja` |
| `n_best` | Top N im Reiter „Best Of" | `30` |
| `hopping_min_aufenthalt_h` | Default-Mindestaufenthalt je Hopping-Station in Stunden (greift ohne Klammer-Angabe am Ziel) | `48` |
| `log_datei` | Lauf-Protokoll, relativ zum Projektordner | `lauf.log` |

### Reiter „Reisen" (Tabelle, eine Zeile je Reise)

| Spalte | Bedeutung | Beispiel |
|---|---|---|
| `Name` | Anzeigename (wird Reitername in best-of.xlsx) | `Mittelmeer Sommer` |
| `Aktiv` | ob diese Reise abgefragt wird | `ja` / `nein` |
| `Typ` | Reisetyp: `return` (Standard, auch bei leerem Feld) oder `hopping` (s. unten) | `return` |
| `Ziele` | bei `return`: **alternative** Zielflughäfen (IATA), Komma-getrennt; bei `hopping`: **Stationen in Abflug-Reihenfolge**, Alternativen je Station per `/`, optional Mindestaufenthalt in Stunden in Klammern | `PMI, HER, FAO` bzw. `SFO/LAX (72), HNL (48)` |
| `Zeitraum` | Reisefenster als Text | `08.08.2026-28.08.2026` |
| `Naechte` | bei `return`: Aufenthaltsdauern in Nächten, Komma-getrennt; bei `hopping`: **minimale und maximale Gesamtdauer** der Reise in Nächten | `7, 14` |
| `Schwelle_EUR` | Wunschpreis – darunter wird in Excel markiert | `400` |
| `Personen` | Anzahl Reisende (optional, Standard 1) | `2` |
| `Max_Flugdauer_h` | max. **Bruttozeit** (Abflug → finale Ankunft) **je Richtung**, in Stunden (optional) | `16` |

### Reisetypen

- **`return`** (Standard): Hin- und Rückflug zwischen einem Abflughafen und **einem** Ziel;
  die Ziele-Liste sind Alternativen, aus denen das günstigste Angebot gesucht wird.
- **`hopping`**: eine **Kette von Zielen**, die ab dem Abflughafen in der angegebenen
  Reihenfolge abgeflogen wird (und am Ende zurück zum Abflughafen). Hinter jedem Ziel
  kann in Klammern der **Mindestaufenthalt in Stunden** stehen, z. B.
  `SFO (72), HNL (48), BKK (96), NBO (72)` = San Francisco (min. 72 h) → Hawaii (48 h) →
  Bangkok (96 h) → Nairobi (72 h). Ohne Klammer gilt der Default aus Einstellungen →
  `hopping_min_aufenthalt_h` (aktuell 48 h). **Alternativen je Station** werden per `/`
  angegeben, z. B. `SFO/LAX (72), HNL (48), BKK/HKT (96)` – jede Kombination
  wird als eigene Ketten-Variante bepreist (Etappen-Abfragen werden dabei wiederverwendet;
  ab 12 Varianten wird gekappt).

  **So wird bepreist:** Jede Etappe wird als **One-Way-Suche** abgefragt; der Kettenpreis
  ist die Summe der günstigsten gültigen Etappen. Die Folgetermine ergeben sich aus
  Ankunftstag + Mindestaufenthalt (tagesgenau geplant); die komplette Kette muss ins
  `Zeitraum`-Fenster passen. `Naechte` begrenzt die **Gesamtdauer**: Ist die geplante
  Kette kürzer als das Minimum, wird der Aufenthalt an der **letzten Station** verlängert;
  liegt sie über dem Maximum, gilt die Datums-Probe als ungültig. Je (Abflughafen × Startdatum-Probe) entsteht ein Angebot;
  `Schwelle_EUR` gilt auf den **Gesamtpreis**. Der „Suche öffnen"-Link führt zur
  vorbefüllten **Multi-City-Suche** bei Google Flights (dort steht der buchbare Preis –
  die Etappen-Summe kann leicht darüber liegen, weil Durchgangstarife fehlen).
  In Excel zeigen die Hinflug-/Rückflug-Spalten die **erste bzw. letzte Etappe**;
  App und HTML listen alle Etappen einzeln.

**Filter `Max_Flugdauer_h`:** Gilt für **Hin- und Rückflug getrennt**. Die
Bruttozeit ist die gesamte Reisedauer einer Richtung von Abflug bis zur finalen Ankunft
**inkl. aller Zwischenstopps/Umstiege**. Überschreitet **eine** der beiden Richtungen den
Wert, ist die Verbindung **kein gültiger Treffer** und fällt aus Historie und Best-of raus.

Neue Reise = einfach eine weitere Zeile in die Tabelle einfügen.

## Einrichten & Starten

**Voraussetzung (einmalig):** Python + Playwright inkl. Chromium
(`pip install playwright openpyxl`, dann `python -m playwright install chromium`).

| Aktion | Befehl |
|---|---|
| **Zeitplan registrieren** (aus `job.zeitplan`) | `powershell -ExecutionPolicy Bypass -File register_task.ps1` |
| **Manuell jetzt starten** | Doppelklick auf `run_jetzt.bat` (oder `python flugpreise.py`) |
| nur eine Reise | `python flugpreise.py --reise Kenia` |
| schneller Test (Browser sichtbar) | `python flugpreise.py --sichtbar --limit 4` |
| Zeitplan ändern | „Alle … Minuten" in der Desktop-App unter Einstellungen ändern und den Task neu einrichten lassen |
| **Updates pausieren** (z. B. Präsentation, Reise gebucht) | PowerShell: `Disable-ScheduledTask -TaskName cron-urlaubspreise` – wieder einschalten mit `Enable-ScheduledTask -TaskName cron-urlaubspreise` (oder Aufgabenplanung → Rechtsklick auf den Task). **Solange pausiert, frieren Excel, HTML und App auf dem letzten Stand ein** – erkennbar am „Stand"-Zeitstempel in der App. |
| **Alles zurücksetzen** (frisch beginnen, z. B. mit neuer Config) | Doppelklick auf `reset_jetzt.bat`: pausiert den Task, sichert `state.json`, `best-of-data.json`, `historie.json` und `lauf.log` als `*.bak-JJJJ-MM-TT_HHMM`, leert sie und fragt, ob gleich ein erster Lauf starten soll. Danach wird der Task wieder aktiviert (nur, wenn er vorher aktiv war). Bricht ab, wenn gerade eine Abfrage läuft. |

## Repository & Einrichtung auf neuem Rechner

Das GitHub-Repo [marius0815/urlaub-preise](https://github.com/marius0815/urlaub-preise)
enthält den Code und die Doku; die `index.html` im Repo-Root ist die **automatisch
veröffentlichte App-Ansicht** – sie wird von jedem Lauf per GitHub-API neu committet
(GitHub Pages: https://marius0815.github.io/urlaub-preise/). Laufzeitdaten
(`lauf.log`, `state.json`, `historie.json`, `best-of-data.json`) und die
maschinenspezifische `config-pfad.json` sind bewusst **nicht** im Repo (`.gitignore`).

Einrichtung auf einem neuen Rechner:

1. Repo klonen, dann `pip install playwright openpyxl` und `python -m playwright install chromium`.
2. `config-pfad.beispiel.json` als `config-pfad.json` kopieren und die Pfade anpassen
   (Zielordner = wo config.xlsx, best-of.xlsx und die HTML-Ansichten liegen sollen).
3. Die mitgelieferte **`config_template.xlsx`** in den Zielordner kopieren, in
   `config.xlsx` umbenennen und die Reisen/Einstellungen darin anpassen
   (Spalten-Bedeutung s. oben; die Vorlage enthält Beispiele für beide Reisetypen).
4. Optional Veröffentlichung: GitHub CLI (`gh`) installieren und anmelden, ein eigenes
   **öffentliches** Repo anlegen und dessen Namen (`owner/name`) in der
   `config-pfad.json` bei `github_pages_repo` eintragen. Einmalig in den
   Repo-Einstellungen **GitHub Pages aktivieren** (Settings → Pages → Branch `main`,
   Ordner `/`) – danach ist die App unter `https://<owner>.github.io/<name>/` erreichbar.
5. `register_task.ps1` ausführen → richtet den stündlichen Task ein.

Hinweis für Code-Änderungen: Vor einem `git push` immer erst `git pull` – der stündliche
Lauf committet die `index.html` direkt auf GitHub, der lokale Stand hängt also hinterher.

`register_task.ps1` legt den Task **cron-urlaubspreise** an: täglich ab `von`, alle
`frequenz_minuten` Minuten bis `bis`, **ohne** Nachholen verpasster Läufe, lautlos via `pythonw`.

## Status

**Lauffähig & geplant.** Skript generalisiert (alle Routen aus `config.xlsx`),
datumsgenaue Preise + Flugdauern **beider Richtungen**, Filter (Dauer beide Richtungen),
Schreiben in `preise.csv` / `best-of.xlsx` (Best Of + Reiter je Reise) / `lauf.log`.
Windows-Aufgabenplanung-Task **cron-urlaubspreise** registriert (08/12/16/20 Uhr, kein Nachholen).

**Bekannte Näherung:** Der Dauer-Filter prüft, dass in **beiden** Richtungen Flüge
≤ `max_flugdauer_h_pro_richtung` existieren; `dauer_rueck` ist die kürzeste gültige
Rück-Richtungs-Dauer (keine itinerar-genaue Kopplung an den jeweiligen Preis).

**Offen / Tuning:** Laufzeit. Volle Config (mehrere Abflughäfen × Ziele × Datums-Proben
× 2 Richtungen) kann pro Lauf länger dauern – bei Bedarf Abflughäfen reduzieren oder
Datums-Schritt vergröbern (`--schritt-tage`).
