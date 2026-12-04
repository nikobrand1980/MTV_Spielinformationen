# MTV-Spielplan-Scraper

Holt automatisch alle Spielpaarungen sämtlicher Moerser-TV-Mannschaften
(Erwachsene + Jugend, Feld + Halle) über die Daten-Schnittstelle des
Hockey-Portals ([whv.hockey.de](https://whv.hockey.de)) und exportiert sie als
**CSV**, **XLSX** und **HTML**.

## Überblick

```
MTV_Spielinformationen/
├── whv_mtv_scraper.py      # Hauptscript mit CLI
├── config.yaml             # Konfiguration (Verein, User-Agent, Pfade)
├── requirements.txt        # Python-Abhängigkeiten
├── smoke_test.py           # Offline-Test gegen samples/
├── templates/
│   └── index.html.j2       # Jinja2-Template für die HTML-Übersicht
├── samples/                # api_beispiel.json für den Test; HTML-Dateien = altes Portal
└── exports/                # Wird beim ersten Lauf angelegt
```

## Installation

Voraussetzung: **Python 3.11+** (getestet mit 3.13).

```bash
pip install -r requirements.txt
```

> Auf Windows kann es helfen, `PYTHONUTF8=1` zu setzen, falls Umlaute beim
> `--verbose`-Logging falsch dargestellt werden:
> ```cmd
> set PYTHONUTF8=1
> ```

## API-Schlüssel

Seit dem Portal-Umbau am 24.11.2026 gibt es die Spieldaten nur noch mit
Zugangsschlüssel. Das Skript liest dafür bei jedem Lauf den Schlüssel der
WHV-Webseite aus. Die Abfrage ist uns erlaubt (Auskunft vom Dezember 2026),
einen eigenen Schlüssel gibt es nicht. Einzurichten ist nichts; der Schlüssel
wird weder gespeichert noch ins Repo geschrieben.

## Bedienung

```bash
# Standard: aktuelle Saison automatisch (Nov–Feb = Halle, sonst Feld)
python whv_mtv_scraper.py --saison auto --output ./exports

# Nur Feld
python whv_mtv_scraper.py --saison feld

# Nur Halle
python whv_mtv_scraper.py --saison halle

# Beide gleichzeitig
python whv_mtv_scraper.py --saison beide

# Nur die Mannschaften auflisten (kein Spielplan-Abruf)
python whv_mtv_scraper.py --dry-run

# Mehr Logging
python whv_mtv_scraper.py -v

# Mit anderem Bezugsdatum testen (für 'auto')
python whv_mtv_scraper.py --datum 2026-12-15 --saison auto
```

Der Scraper hält automatisch **1 Sekunde Pause** zwischen Requests und
nutzt einen erkennbaren User-Agent (siehe `config.yaml`).

## Was wird ausgegeben?

Im `--output`-Ordner entstehen pro Lauf:

| Datei | Inhalt |
|---|---|
| `spiele_gesamt.csv` | Alle Spiele, Semikolon-getrennt, UTF-8-BOM (Excel öffnet's direkt) |
| `spiele.xlsx` | Sheet **Alle** + ein Sheet pro MTV-Mannschaft |
| `index.html` | Responsive Übersicht mit Filtern (Team / Altersklasse / Geschlecht / Liga / Saison / H-A / Status / Volltext) |

### Spaltenübersicht der Exporte

| Spalte | Beispiel | Hinweis |
|---|---|---|
| Datum (ISO) | `2026-05-10` | Sortierbar |
| Datum | `Sonntag, 10. Mai 2026` | Anzeigeform |
| Uhrzeit | `12:00` | Leer bei vergangenen Spielen (nicht relevant) |
| Teamname | `Moerser TV 2` | Vereinsname, unterscheidet 1./2./3. Mannschaft |
| Altersklasse | `Herren`, `Damen`, `Senioren`, `U10`, `U14` … | Aus Liganamen — bei U-Klassen ohne Geschlechtspräfix |
| Geschlecht | `männlich` / `weiblich` | Aus Liganamen (bei U-Klassen aus M/W-Präfix) |
| Mannschaft (eindeutig) | `Moerser TV 2 \| WHV 2. Verbandsliga Feld Gruppe B Herren` | Garantiert eindeutiges Label |
| Team-ID | `53214` | Nummer aus der WHV-URL (`/team/53214`) |
| H/A | `Heim` / `Auswärts` | Aus Sicht des MTV |
| Heim | `Crefelder SV` | |
| Gast | `Moerser TV` | |
| Ergebnis | `5 : 1` | Leer bei kommenden Spielen, `abgesagt` bei Absagen |
| Halbzeit | `2 : 0` | Falls verfügbar |
| Liga | `WHV 1. Verbandsliga Feld Gruppe C Herren` | |
| Saison | `Feld` / `Halle` | |
| Spielort | `Bezirkssportanlage Mitte` | Leer bei vergangenen Spielen (nicht relevant) |
| Spielort-Link | Google-Maps-URL | |
| Spiel-URL | Link zur WHV-Spielseite | |

### Filter in der HTML-Übersicht

Die HTML-Tabelle (`index.html`) hat acht kombinierbare Filter:

- **Teamname** — z.B. nur Spiele von "Moerser TV 2"
- **Altersklasse** — z.B. nur "Herren" oder "U14"
- **Geschlecht** — männlich/weiblich
- **Liga** — z.B. "WHV Verbandsliga mU14 2026"
- **Saison** — Feld/Halle
- **Heim/Auswärts**
- **Status** — kommende vs. gespielte Spiele
- **Volltext-Suche** — Gegner, Liga, Ort

Mit Kombi z.B.: *Teamname = "Moerser TV"* + *Altersklasse = "Damen"* → nur die Oberliga-Damen-Spiele. Reset-Button (×) räumt alles auf einmal weg.

## Wie funktioniert das?

Drei Schritte:

1. **Mannschaften holen**: `/team?clubId=414`, gefiltert nach Feld oder Halle.
2. **Pro Mannschaft den Spielplan holen**: `/match?teamIds=...`. Liganamen und
   Spielorte werden danach gesammelt nachgeschlagen.
3. **Saison-Filter**: Spiele aus Vorjahren fliegen anhand des Datums raus.

## Designentscheidungen

| Wahl | Warum | Alternative |
|---|---|---|
| `requests` + API | Schnell, wenig Code, liefert fertige Daten | Playwright (Browser fernsteuern: geht ohne Schlüssel, aber langsamer) |
| Single-File-Skript | Übersichtlich, leicht zu lesen | Multi-Module (Overengineering für MVP) |
| `pandas` + `openpyxl` | Multi-Sheet-XLSX-Export ist trivial | Reines `csv`-Modul (zu wenig) |
| YAML-Config | Lesbar, kommentiert | TOML (auch fein, aber Spec sagt YAML) |
| System-Font-Stack im HTML | Kein Google-Fonts-Abruf = kein DSGVO-Risiko (Besucher-IP ginge sonst an Google), schnellere Seite | Google Fonts remote (rechtlich heikel) oder woff2 selbst hosten (mehr Pflege) |
| Gepinnte `requirements.txt` | CI installiert reproduzierbar dieselben Versionen | Nur Untergrenzen (CI zieht dann ungetestete neue Majors) |

## Test ohne Internet

Der Smoke-Test prüft die Auswertung mit Beispieldaten aus
`samples/api_beispiel.json`, ohne Internet und ohne Schlüssel:

```bash
python smoke_test.py
```

Die Beispieldaten sind von Hand gebaut (Feldnamen aus dem WHV-Frontend
abgelesen), kein echter Mitschnitt.

Der Smoke-Test läuft auch im GitHub-Workflow **vor** dem Live-Scrape.
Schlägt er fehl (z.B. weil eine Code-Änderung den Parser bricht), wird
gar nicht erst gescraped und die alte Pages-Version bleibt online.

## Automatischer Build und Veröffentlichung

Auf GitHub läuft **zweimal täglich** ein Workflow, der scraped und das
Ergebnis auf GitHub Pages hochlädt:

- **04:37 UTC** = 06:37 Sommer / 05:37 Winter
- **19:37 UTC** = 21:37 Sommer / 20:37 Winter

Krumme Minuten, weil GitHub-Schedule-Läufe zur vollen Stunde
gerne mal in der Spitzenlast verschluckt werden.

- **Workflow-Datei**: `.github/workflows/build-and-deploy.yml`
- **Live-URL**: https://nikobrand1980.github.io/MTV_Spielinformationen/
- **Manuell auslösen**: GitHub-Repo → *Actions* → *Spielplan scrapen und auf
  Pages deployen* → *Run workflow*

### Cron-Zeit ändern

Die Zeilen in der Workflow-Datei:
```yaml
- cron: "37 4 * * *"    # Minute Stunde Tag Monat Wochentag (alles UTC!)
- cron: "37 19 * * *"
```
Hilfsmittel zum Übersetzen: <https://crontab.guru>

### Pages neu einrichten (falls je nötig)

GitHub-Repo → *Settings* → *Pages* → *Source: GitHub Actions* auswählen.
Der Workflow erwartet das — kein `gh-pages`-Branch und kein `/docs`-Ordner
nötig.

## Bekannte Edge Cases (für Phase 2 zu testen)

- Spiele ohne `--final`-Flag, die in der Vergangenheit liegen
  (Freilose / verschobene Spiele) → werden aktuell als "kommend ohne Ergebnis"
  behandelt
- Turniere oder Spielfeste mit mehreren Begegnungen am selben Tag
- Mannschaften ohne hinterlegten Spielort
- Mannschaften, die in zwei Saisons gleichzeitig laufen
  (Erwachsenen-Feld + Halle in Übergangsmonaten)

## Lizenz / Hinweis

Dieser Scraper ist nur für persönlichen Gebrauch beim MTV gedacht.
Die Daten gehören dem Westdeutschen Hockeyverband (WHV). Bei Fragen
oder Beschwerden: Kontakt-Adresse im User-Agent eintragen
(`config.yaml → scraping.user_agent`).
