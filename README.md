# MTV-Spielplan-Scraper

Holt automatisch alle Spielpaarungen sämtlicher Moerser-TV-Mannschaften
(Erwachsene + Jugend, Feld + Halle) von der offiziellen WHV-Webseite
[whv.hockey.de](https://whv.hockey.de) und exportiert sie als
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
├── samples/                # Reale HTML-Snapshots (Phase-0-Recherche)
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
nutzt einen erkennbaren User-Agent (siehe `config.yaml`). Er respektiert
die [robots.txt](https://whv.hockey.de/robots.txt) (nur `/admin/` ist gesperrt).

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
| Team-ID | `moerser-tv-2-42819-7277` | Technischer Slug aus der WHV-URL |
| H/A | `Heim` / `Auswärts` | Aus Sicht des MTV |
| Heim | `Crefelder SV` | |
| Gast | `Moerser TV` | |
| Ergebnis | `5 : 1` | Leer bei kommenden Spielen |
| Halbzeit | `2 : 0` | Falls verfügbar |
| Liga | `WHV 1. Verbandsliga Feld Gruppe C Herren` | |
| Saison | `Feld` / `Halle` | |
| Spielort | `Bezirkssportanlage Mitte` | Leer bei vergangenen Spielen (nicht relevant) |
| Spielort-Link | Google-Maps-URL | |
| Spiel-URL | Link zum WHV-Spielbericht | |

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

1. **Vereinsseite holen**: `GET /club/moerser-turnverein-1850-mtv` →
   alle `<a href>`-Links matchen das Schema
   `/club/<verein>/<saison>/<liga>/<team>` und werden eingesammelt.
2. **Saison-Filter**: Anhand des aktuellen Datums (oder `--datum`) werden
   nur die Saison-Slugs der gewünschten Saison(en) behalten.
3. **Pro Mannschaft Spielplan holen**: Die Team-Seite enthält den
   **kompletten Saison-Spielplan** als statisches HTML. Felder werden
   per BeautifulSoup über die Klassen `table-schedule-condensed__*`
   extrahiert.

## Designentscheidungen

| Wahl | Warum | Alternative |
|---|---|---|
| `requests` + `BeautifulSoup` | WHV-Seite ist server-rendered, ~50 Requests, kein JS-Rendering nötig | Playwright (unnötiger Overhead) |
| Single-File-Skript | Übersichtlich, leicht zu lesen | Multi-Module (Overengineering für MVP) |
| `pandas` + `openpyxl` | Multi-Sheet-XLSX-Export ist trivial | Reines `csv`-Modul (zu wenig) |
| YAML-Config | Lesbar, kommentiert | TOML (auch fein, aber Spec sagt YAML) |
| System-Font-Stack im HTML | Kein Google-Fonts-Abruf = kein DSGVO-Risiko (Besucher-IP ginge sonst an Google), schnellere Seite | Google Fonts remote (rechtlich heikel) oder woff2 selbst hosten (mehr Pflege) |
| Gepinnte `requirements.txt` | CI installiert reproduzierbar dieselben Versionen | Nur Untergrenzen (CI zieht dann ungetestete neue Majors) |

## Test ohne Internet

Mit `samples/` liegen reale HTML-Snapshots im Repo. Der Smoke-Test
parst die offline und prüft, ob der Code greift:

```bash
python smoke_test.py
```

Erwartet u.a.: 117 Mannschaften gefunden, 14 Spiele in der 1. VL Herren,
7 gespielt + 7 kommend.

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
