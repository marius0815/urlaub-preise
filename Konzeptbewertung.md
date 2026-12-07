# Konzeptbewertung cron-urlaubspreise (Stand 06.12.2026)

**Zweck:** Für eine Reise immer den aktuellen Bestpreis finden, und zwar über einen
festgelegten Reisezeitraum hinweg.

## Aufbau heute
- **Windows-Task auf dem Laptop:** läuft stündlich und fragt pro Lauf **eine** Reise ab.
  Die Reisenfolge rotiert einmal pro Tag, danach meldet jeder Lauf nur noch `NICHTS_ZU_TUN`.
- **Datenquelle:** Google Flights über einen ferngesteuerten Browser (Playwright). Die Daten
  stammen aus der Webseite selbst (HTML-Scraping); erkannt werden deutsche Texte wie
  „Std.“, „Stopp“ und „Hin und zurück“.
- **Abfrage:** jede Kombination aus 4 Abflughäfen und allen Zielen, mit Datumsproben.
  Gespeichert wird je Verbindung der günstigste Preis.
- **Ausgabe:** Excel, HTML-Ansicht und App-Ansicht (GitHub Pages) plus eine
  7-Tage-Historie. Die Konfiguration steht in einer Excel-Datei auf OneDrive.

## Schwächen in Bezug auf den Zweck

### 1. Der Zeitraum wird nur stichprobenartig abgedeckt (Hauptproblem)
Abfahrtstage werden nur **alle 4 Tage** geprüft, und als Reisedauer nur **Minimum und
Maximum** der Nächte. Beispiel: Zeitraum 19.–29.10. mit 8–11 Nächten ergibt genau **eine**
abgefragte Kombination. Der echte Bestpreis liegt meist auf einem anderen Datum. Ist die
Config zu eng, wird gar nichts abgefragt (siehe `KONFIG_FEHLER`).
→ Das Ergebnis ist kein Bestpreis für den Zeitraum, sondern der Preis an einigen
Stichtagen.

### 2. Teilweise falsche oder irreführende Werte
- **Personenzahl:** `personen` wird gelesen, aber nicht an Google übergeben. Alle Preise
  gelten für **1 Person**.
- **Rückflugdauer:** Sie kommt aus einer separaten Suche und gehört meist nicht zu dem
  Angebot, dessen Preis angezeigt wird. Dauer- und Umsteige-Filter passen deshalb nicht
  zum gezeigten Preis.
- **Veraltete Preise:** Liefert ein Lauf nichts (Blockade, Config-Fehler), bleiben die
  alten Preise stehen und sehen aus wie aktuelle (z. B. Philippinen im Oktober).

### 3. Aktualität und Zuverlässigkeit
- **Aktualisierung:** jede Reise nur ca. **1× pro Tag**, und nur, wenn der Laptop an ist.
  Der stündliche Task läuft danach den Rest des Tages leer.
- **Scraping:** bricht bei jeder Layout- oder Textänderung von Google. Dazu kommen das
  Risiko von Captcha und Blockade und die Abhängigkeit von deutscher Sprache und Locale.
- **Aufwand:** ca. 1.500 Zeilen in einer einzigen Datei, mit drei Ausgabeformaten und
  einem GitHub-Workaround. Viel Wartung für ein privates Werkzeug.

### 4. Es fehlt eine Benachrichtigung
Es gibt die Markierung „unter Schwelle“, aber keinen Hinweis per Push oder Mail. Wer den
Bestpreis „immer“ haben will, muss selbst in die Ansicht schauen.

## Was das Konzept gut macht
Der eigentliche Mehrwert ist der **Vergleich über viele Ziele und Abflughäfen auf einen
Blick** (Mallorca vs. Thailand vs. Kuba, FRA/AMS/BER/HAJ), samt Schwellen und Verlauf.
Das können die Preisalarme von Google, Skyscanner oder Kayak nicht. Die Idee ist also
berechtigt, die Umsetzung erfüllt den Zweck aber nur eingeschränkt.

## Empfehlungen (nach Nutzen sortiert)
1. **Den ganzen Zeitraum statt Stichproben abfragen:** Die Datumsübersicht oder
   Preisgrafik von Google Flights (bzw. deren interne Daten) zeigt mit einer Abfrage den
   günstigsten Preis für jeden Abflugtag. So wird der Zeitraum vollständig und mit weniger
   Abfragen abgedeckt. Alternativ jeden Tag × jede Nächtezahl prüfen (deutlich mehr
   Abfragen).
2. **Strukturierte Datenquelle statt HTML-Scraping:** z. B. die Python-Bibliothek
   `fast-flights` (nutzt dieselbe Google-Schnittstelle wie der vorhandene
   `tfs`-Parameter), einen kostenpflichtigen Google-Flights-Dienst wie SerpApi oder eine
   Flug-API. Das ist deutlich robuster.
3. **Korrektheit sicherstellen:** Personenzahl übergeben, Rückflugdaten aus demselben
   Angebot nehmen, veraltete Preise mit Alter kennzeichnen oder ausblenden.
4. **Benachrichtigen**, wenn ein Preis unter die Schwelle fällt oder deutlich sinkt
   (Mail oder Push).
5. **Vereinfachen:** eine Ausgabe (die App) statt drei. Und alle Reisen in einem Lauf
   abfragen, wenn die Quelle das schneller schafft, statt eine pro Stunde.

**Kurzfazit:** Für einen groben Preisüberblick über viele Ziele taugt das Werkzeug. Für
einen zuverlässigen Bestpreis im gewählten Zeitraum ist es in der jetzigen Form
ungeeignet. Wichtigster Hebel ist Punkt 1, danach Punkt 3.
