"""Offline-Smoke-Test gegen die gespeicherten samples/-HTML-Dateien.

Damit prüfe ich Phase 1: greifen Vereinsseite-Parser und Team-Seiten-Parser
ohne echten HTTP-Call und liefern plausible Ergebnisse?
"""
from pathlib import Path
from whv_mtv_scraper import (
    parse_vereinsseite, parse_team_seite, Team,
    saison_art_aus_slug, kategorie_aus_slug,
    aktuelle_saison_patterns, filter_teams_nach_saison,
)
from datetime import date

BASIS_URL = "https://whv.hockey.de"
VEREINS_SLUG = "moerser-turnverein-1850-mtv"
SAMPLES = Path(__file__).parent / "samples"

print("=" * 72)
print("Test 1: Vereinsseite parsen")
print("=" * 72)
html = (SAMPLES / "vereinsseite_mtv.html").read_text(encoding="utf-8")
teams = parse_vereinsseite(html, VEREINS_SLUG, BASIS_URL)
print(f"Gefundene Mannschafts-Einträge insgesamt: {len(teams)}")
saisons = sorted({t.saison_slug for t in teams})
print(f"Verschiedene Saison-Slugs: {len(saisons)}")
for s in saisons:
    print(f"  - {s}")
print()
print(f"Beispiel-URLs (erste 3):")
for t in teams[:3]:
    print(f"  - {t.url}")
# Diagnose: Sind alle 117 URLs wirklich verschieden, oder hab ich
# einen Bug in der Deduplikation?
print(f"Unique URLs: {len({t.url for t in teams})} von {len(teams)}")

print()
print("=" * 72)
print("Test 2: Saison-Filter für 2026-05-04 (Mai = Feldsaison)")
print("=" * 72)
heute = date(2026, 5, 4)
for modus in ("auto", "feld", "halle", "beide"):
    patterns = aktuelle_saison_patterns(modus, heute)
    gefiltert = filter_teams_nach_saison(teams, modus, heute)
    print(f"  {modus:6s} -> Patterns {patterns}  ->  {len(gefiltert)} Teams")

print()
print("=" * 72)
print("Test 3: Team-Seite (1. Verbandsliga Herren) parsen")
print("=" * 72)
team_html = (SAMPLES / "team_seite_saison.html").read_text(encoding="utf-8")
demo_team = Team(
    saison_slug="feld-2025-2026",
    liga_slug="whv-1-verbandsliga-feld-gruppe-c-herren-whv1vlch-6056",
    team_slug="moerser-tv-42794-2813",
    url=f"{BASIS_URL}/club/{VEREINS_SLUG}/feld-2025-2026/whv-1-verbandsliga-feld-gruppe-c-herren-whv1vlch-6056/moerser-tv-42794-2813",
    saison_art="Feld",
    kategorie="Erwachsene",
)
spiele = parse_team_seite(team_html, demo_team, VEREINS_SLUG, BASIS_URL, "Moerser TV")
print(f"Spiele extrahiert: {len(spiele)}")
gespielt = sum(1 for s in spiele if s.gespielt)
kommend = len(spiele) - gespielt
print(f"  davon gespielt:  {gespielt}")
print(f"  davon kommend:   {kommend}")

print()
print("Erstes gespieltes Spiel:")
ersten = next((s for s in spiele if s.gespielt), None)
if ersten:
    for k in ("datum_text", "uhrzeit", "heim", "gast", "ergebnis", "halbzeit",
              "ha_mtv", "liga", "altersklasse", "spielort", "quell_url"):
        print(f"  {k:14s} = {getattr(ersten, k)!r}")

print()
print("Erstes kommendes Spiel:")
ersten_k = next((s for s in spiele if not s.gespielt), None)
if ersten_k:
    for k in ("datum_text", "uhrzeit", "heim", "gast", "ergebnis",
              "ha_mtv", "liga", "altersklasse", "spielort", "spielort_url", "quell_url"):
        print(f"  {k:14s} = {getattr(ersten_k, k)!r}")
