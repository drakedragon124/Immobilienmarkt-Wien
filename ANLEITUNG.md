# Willhaben-Scraper — Anleitung (Windows)

## Schritt 1: Das Python-Problem lösen

Ihre Fehlermeldung:

```
Python wurde nicht gefunden; ohne Argumente ausführen, um aus dem Microsoft
Store zu installieren, oder deaktivieren Sie diese Verknüpfung unter ...
```

Das ist **kein Fehler im Skript**. Windows liefert einen Platzhalter namens
`python.exe` mit, der nur auf den Microsoft Store verweist. Sie haben also
entweder kein Python installiert, oder es liegt nicht im `PATH`.

**Lösung:**

1. Python von <https://www.python.org/downloads/> laden.
2. Beim Installieren **unbedingt** unten „**Add python.exe to PATH**" ankreuzen.
   Das ist der Schritt, der bei Ihnen gefehlt hat.
3. Danach **ein neues** Terminal öffnen (das alte kennt den neuen PATH nicht).
4. Prüfen:

```cmd
py --version
```

`py` ist der Windows-Python-Launcher und umgeht den Store-Platzhalter
zuverlässiger als `python`. Verwenden Sie im Zweifel immer `py` statt `python`.

Falls der Store-Platzhalter weiter stört:
*Einstellungen → Apps → Erweiterte App-Einstellungen → App-Ausführungsaliase* →
`python.exe` und `python3.exe` **ausschalten**.

## Schritt 2: Scraper starten

**Einfachster Weg:** Doppelklick auf `START_WINDOWS.bat`. Die Datei sucht
Python selbst, installiert die Pakete und startet den Scraper.

**Oder im Terminal:**

```cmd
py -m pip install requests beautifulsoup4 pandas openpyxl
py willhaben_scraper.py --diagnose
```

## Schritt 3: Immer zuerst `--diagnose`

```cmd
py willhaben_scraper.py --diagnose
```

Das prüft in einem Durchlauf:

1. Kommt eine Verbindung zu willhaben zustande? (HTTP-Status)
2. Wird das `__NEXT_DATA__`-JSON gefunden?
3. Wie viele Inserate stecken darin, und wie viele Treffer hat die Suche?
4. **Welche Attributnamen liefert willhaben tatsächlich?**
5. Welche davon werden auf welche Excel-Spalte abgebildet — inklusive `FEHLT`-Markierung
6. Wie sieht die fertige Zeile für das erste Inserat aus?

Punkt 4 und 5 sind der wichtige Teil. Bleibt später eine Spalte leer, hat
willhaben ein Feld umbenannt. Sie sehen dann in Schritt 4 den echten Namen und
tragen ihn in `willhaben_scraper.py` unter `ATTR_ALIASES` in die passende Liste
ein — eine Zeile, fertig. Das Skript sagt Ihnen am Ende jedes Laufs von selbst,
wenn eine Spalte komplett leer geblieben ist.

Zusätzlich wird das komplette JSON als `debug_next_data.json` gespeichert.

## Schritt 4: Echte Daten holen

```cmd
:: 3 Seiten (Standard, zum Testen)
py willhaben_scraper.py

:: ALLE Seiten der Suche
py willhaben_scraper.py --alle

:: Eigentumswohnungen Wien, 200.000-300.000 EUR, alle Seiten
py willhaben_scraper.py --alle --preis-von 200000 --preis-bis 300000

:: Mindestens 60 m2 und 3 Zimmer
py willhaben_scraper.py --alle --flaeche-von 60 --zimmer-von 3

:: Andere Suche (URL einfach aus dem Browser kopieren)
py willhaben_scraper.py --url "https://www.willhaben.at/iad/immobilien/mietwohnungen/wien"

:: Echtzeit-Modus: alle 15 Minuten neu laden, neue Inserate melden
py willhaben_scraper.py --watch 15 --alle
```

Ergebnis: `immobilien_uebersicht.xlsx` im selben Ordner.

## Alle Optionen

| Option | Standard | Bedeutung |
| --- | --- | --- |
| `--url` | Eigentumswohnungen Wien | Beliebige willhaben-Such-URL |
| `--pages` | `3` | Anzahl Seiten (`0` = alle) |
| `--alle` | — | Kurzform für `--pages 0` |
| `--preis-von` / `--preis-bis` | — | Kaufpreisspanne in Euro |
| `--flaeche-von` | — | Mindest-Wohnfläche in m² |
| `--zimmer-von` | — | Mindestanzahl Zimmer |
| `--watch N` | — | Alle N Minuten neu laden, neue Inserate melden |
| `--output` | `immobilien_uebersicht.xlsx` | Zieldatei |
| `--delay` | `2.0` | Sekunden Pause zwischen den Seiten |
| `--mode` | `html` | `html` = `__NEXT_DATA__`, `api` = `api.willhaben.at` |
| `--diagnose` | — | Verbindung testen, echte Feldnamen anzeigen |
| `--fixture` | — | Lokale HTML-Dateien parsen (offline) |

## Spalten der Excel-Datei

`#` · `Titel` · `Bezirk` · `PLZ/Ort` · `Wohnfläche (m²)` · `Zimmer` ·
`Kaufpreis (€)` · `Preis/m² (€)` · `Bautyp` · `Zustand` ·
`Letzte Aktualisierung` · `willhaben-Code` · `Link` (klickbar)

`Bezirk` wird aus der PLZ abgeleitet (1100 → „10., Favoriten"), unabhängig
davon ob willhaben das Feld mitliefert. `Preis/m²` wird berechnet.

## Wenn keine Daten kommen

Das Skript schreibt **niemals** eine Datei mit erfundenen Daten. Kommt nichts
zurück, meldet es das und bricht ab. Mögliche Ursachen:

| Symptom | Ursache | Lösung |
| --- | --- | --- |
| `HTTP 403` | willhaben blockt (Bot-Schutz) | `--delay 5` erhöhen, später erneut versuchen |
| `Kein __NEXT_DATA__` | Seitenstruktur geändert | `--diagnose`, dann `debug_seite.html` prüfen |
| `0 Inserate` bei vorhandenem JSON | Payload umgebaut | `--diagnose`, `debug_next_data.json` prüfen |
| Einzelne Spalten leer | Attribut umbenannt | `--diagnose`, Name in `ATTR_ALIASES` ergänzen |
| Verbindungsfehler | Firewall/Proxy | Netzwerk prüfen |

## Tests

```cmd
py tests\test_scraper.py
```

37 Tests, ohne Netzwerk. Sie prüfen die Parsing-Logik gegen gespeicherte
Seiten in `tests/fixtures/`, die den echten willhaben-Payload nachbilden —
inklusive der unangenehmen Fälle: „Preis auf Anfrage", Preise nur als
Anzeigetext, alte Feldnamen, halbe Zimmer, Duplikate über Seitengrenzen und
Werbeplätze, die keine Inserate sind.

## Rechtliches

Für private Recherche gedacht. Bitte die Nutzungsbedingungen von willhaben
beachten, den `--delay` nicht unnötig verkleinern und nicht dauerhaft mit
kurzen `--watch`-Intervallen laufen lassen.
