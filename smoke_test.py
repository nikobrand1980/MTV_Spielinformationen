"""Offline-Smoke-Test: prüft die Auswertung ohne Internet und ohne API-Schlüssel.

Statt der echten Schnittstelle antwortet eine Attrappe mit den Beispieldaten
aus samples/api_beispiel.json. Schlägt ein assert fehl, bricht der
GitHub-Workflow ab und die alte Seite bleibt online.
"""
import json
import tempfile
from datetime import date, datetime
from pathlib import Path

import whv_mtv_scraper as w

ORDNER = Path(__file__).parent
DATEN = json.loads((ORDNER / "samples" / "api_beispiel.json").read_text(encoding="utf-8"))
HEUTE = date(2026, 12, 4)


class FakeHttp(w.WHVHttp):
    """Attrappe: filtert die Beispieldaten so, wie es die API tun würde."""

    def get_json(self, pfad, parameter):
        zeilen = DATEN[pfad]
        if "ids" in parameter:
            ids = parameter["ids"].split(",")
            zeilen = [z for z in zeilen if str(z["id"]) in ids]
        if "teamIds" in parameter:
            t = parameter["teamIds"]
            zeilen = [z for z in zeilen if t in (str(z["homeTeamId"]), str(z["awayTeamId"]))]
        # Nur 2 Einträge pro Seite, damit auch das Blättern getestet wird
        start = (parameter["page"] - 1) * 2
        return {"data": zeilen[start:start + 2], "hasNext": start + 2 < len(zeilen)}


http = FakeHttp("https://api.invalid", "kein-token", "test", 0, 1, 1)

# 0) Schlüssel aus dem Seiten-HTML lesen
assert w.lies_token('<div data-props="{&quot;token&quot;:&quot;abc&quot;}">') == "abc"

# 1) Saison-Automatik und Mannschaften
assert w.saison_arten("auto", HEUTE) == {"Halle"}
assert w.saison_arten("auto", date(2026, 5, 4)) == {"Feld"}
teams = w.lade_teams(http, 414, {"Halle"})
assert [t.id for t in teams] == ["53214", "60001"], teams   # Feld raus, Dopplung raus
assert len(w.lade_teams(http, 414, {"Feld", "Halle"})) == 3

# 2) Spiele: Vorjahr und Platzhalter müssen rausfliegen
spiele, fehler = w.lade_spiele(http, teams, "https://whv.hockey.de", HEUTE)
nach_id = {s.quell_url.rsplit("/", 1)[1]: s for s in spiele}
assert not fehler and sorted(nach_id) == ["1", "2", "3", "5"], sorted(nach_id)

s = nach_id["1"]
assert (s.ergebnis, s.halbzeit, s.ha_mtv, s.uhrzeit) == ("4 : 10", "1 : 3", "Auswärts", "")
s = nach_id["2"]
assert (s.datum_text, s.uhrzeit) == ("Sonntag, 06. Dezember 2026", "10:00")
assert s.spielort.startswith("Münster") and s.altersklasse == "Herren" and not s.gespielt
assert nach_id["3"].ergebnis == "abgesagt"
s = nach_id["5"]
assert (s.mannschaft, s.altersklasse, s.geschlecht) == ("Moerser TV 2", "U14", "männlich")

# 3) Exporte laufen durch, Absagen stehen nicht in der Wochenvorschau
with tempfile.TemporaryDirectory() as tmp:
    ziel = Path(tmp)
    df = w.spiele_zu_dataframe(spiele)
    w.export_csv(df, ziel / "t.csv")
    w.export_xlsx(df, ziel / "t.xlsx")
    farben = w.lade_config(ORDNER / "config.yaml")["farben"]
    w.export_html(df, ziel / "index.html", ORDNER / "templates", farben,
                  "Moerser TV", "MTV", datetime(2026, 12, 4), HEUTE)
    html = (ziel / "index.html").read_text(encoding="utf-8")
    vorschau = html.split('class="filter-bar"')[0]
    assert "THC Münster 3" in vorschau and "Abgesagter HC" not in vorschau
    assert "Abgesagter HC" in html

print(f"Smoke-Test OK: {len(teams)} Mannschaften, {len(spiele)} Spiele")
