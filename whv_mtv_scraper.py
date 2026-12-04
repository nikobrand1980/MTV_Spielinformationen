#!/usr/bin/env python3
"""WHV-MTV-Spielplan-Scraper.

Holt alle Mannschaften des Moerser TV und deren Spielpläne über die
Daten-Schnittstelle (API) des Hockey-Portals und exportiert die Spiele
als CSV, XLSX und HTML.

Den Zugangsschlüssel liest das Skript bei jedem Lauf von der WHV-Webseite
(Nutzung vom Verband erlaubt, siehe README).

Aufruf: python whv_mtv_scraper.py --saison auto --output ./exports
"""
from __future__ import annotations

import argparse
import html
import json
import logging
import re
import shutil
import sys
import time
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import requests
import yaml
from jinja2 import Environment, FileSystemLoader, select_autoescape

# ---------------------------------------------------------------------------
# Konstanten
# ---------------------------------------------------------------------------

# Fürs Anzeigedatum ("Sonntag, 06. Dezember 2026")
WOCHENTAGE = ["Montag", "Dienstag", "Mittwoch", "Donnerstag",
              "Freitag", "Samstag", "Sonntag"]
MONATE = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli",
          "August", "September", "Oktober", "November", "Dezember"]

# Spielstatus-Codes, abgelesen aus dem Frontend-Code der WHV-Seite
STATUS_BEENDET = {4, 5, 6}
STATUS_ABGESAGT = 7
TEXT_ABGESAGT = "abgesagt"

# Regex zur Erkennung der Altersklasse aus dem Liga-Namen.
# Wichtig: keine rechte Wortgrenze — "Seniorenliga" muss "Senioren" liefern.
# Reihenfolge: Seniorinnen vor Senioren, sonst matcht der kürzere zuerst.
ALTERSKLASSE_REGEX = re.compile(
    r"\b(MU\d{1,2}|WU\d{1,2}|U\d{1,2}|Herren|Damen|Seniorinnen|Senioren)\w*",
    re.IGNORECASE,
)

# ---------------------------------------------------------------------------
# Datenmodelle
# ---------------------------------------------------------------------------

@dataclass
class Team:
    """Eine MTV-Mannschaft."""
    id: str                  # z.B. "53214" (auch in der URL: /team/53214)
    name: str                # z.B. "Moerser TV 2"
    saison_art: str          # "Feld" oder "Halle"
    liga_id: int | None      # Verweis auf die Liga
    liga: str = ""           # z.B. "WHV 1. Verbandsliga Halle Gruppe C Herren 2026/2027"


@dataclass
class Spiel:
    """Ein einzelnes Spiel des MTV."""
    datum_iso: str = ""             # "2026-12-06" (sortierbar)
    datum_text: str = ""            # "Sonntag, 06. Dezember 2026" (Anzeige)
    uhrzeit: str = ""               # "10:00" oder leer (bei vergangenen)
    heim: str = ""                  # "THC Münster 3"
    gast: str = ""                  # "Moerser TV"
    liga: str = ""                  # Liganame
    altersklasse: str = ""          # "Herren" / "U14" / ...
    saison_art: str = ""            # "Feld" / "Halle"
    spielort: str = ""              # leer bei vergangenen Spielen
    spielort_url: str = ""          # Google-Maps-Link (leer bei vergangenen)
    ergebnis: str = ""              # "5 : 1", "abgesagt" oder leer
    halbzeit: str = ""              # "2 : 0" oder leer
    ha_mtv: str = ""                # "Heim" / "Auswärts"
    mannschaft: str = ""            # MTV-Teamname (z.B. "Moerser TV 2")
    mannschaft_label: str = ""      # Eindeutiger Bezeichner: "<Team> | <Liga>"
    team_slug: str = ""             # Team-ID aus dem Portal — eindeutig
    geschlecht: str = ""            # "männlich" / "weiblich" / ""
    quell_url: str = ""             # Link zur Spielseite
    gespielt: bool = False          # True, wenn ein Endergebnis vorliegt


# ---------------------------------------------------------------------------
# HTTP: höflicher API-Client mit Pause + Retry
# ---------------------------------------------------------------------------

def lies_token(seite: str) -> str:
    """Zieht den API-Schlüssel aus dem HTML der Vereinsseite.

    Er steht dort als JSON im Attribut data-props="{...}".
    """
    for props in re.findall(r'data-props="([^"]*)"', seite):
        token = json.loads(html.unescape(props)).get("token")
        if token:
            return token
    raise RuntimeError("Kein API-Schlüssel auf der Vereinsseite gefunden — "
                       "hat sich die WHV-Seite geändert?")


def hole_token(url: str, user_agent: str, timeout: int) -> str:
    """Lädt die Vereinsseite und liest den Schlüssel aus (wird nie gespeichert)."""
    try:
        resp = requests.get(url, headers={"User-Agent": user_agent}, timeout=timeout)
        resp.raise_for_status()
    except requests.RequestException as exc:
        raise RuntimeError(f"Vereinsseite nicht erreichbar: {exc}") from exc
    return lies_token(resp.text)


class WHVHttp:
    """API-Client mit User-Agent, Rate-Limit und Exponential Backoff."""

    def __init__(self, api_url: str, token: str, user_agent: str,
                 pause_sekunden: float, timeout: int, retries: int):
        self.api_url = api_url.rstrip("/")
        self.pause = pause_sekunden
        self.timeout = timeout
        self.retries = retries
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": user_agent,
            "Accept": "application/json",
            "Authorization": f"Bearer {token}",
        })
        self._letzter_request: float = 0.0

    def get_json(self, pfad: str, parameter: dict) -> dict:
        """Ruft einen API-Pfad ab und gibt das JSON als dict zurück."""
        url = f"{self.api_url}{pfad}"

        # Mindest-Pause zwischen zwei Requests einhalten
        wartezeit = self.pause - (time.monotonic() - self._letzter_request)
        if wartezeit > 0:
            time.sleep(wartezeit)

        letzter_fehler: Exception | None = None
        for versuch in range(1, self.retries + 1):
            try:
                resp = self.session.get(url, params=parameter, timeout=self.timeout)
                self._letzter_request = time.monotonic()
                if resp.status_code < 400:
                    return resp.json()
                if resp.status_code in (401, 403):
                    raise RuntimeError(
                        f"Zugriff auf {pfad} verweigert ({resp.status_code}) — "
                        "Schlüssel ungültig oder Erlaubnis entzogen?"
                    )
                if resp.status_code < 500:
                    # 4xx = Logikfehler (z.B. falscher Pfad) — Retry bringt nichts
                    raise RuntimeError(
                        f"Konnte {pfad} nicht laden: {resp.status_code} {resp.reason}"
                    )
                # 5xx = Server-Problem → Retry lohnt sich
                letzter_fehler = requests.HTTPError(f"{resp.status_code} {resp.reason}")
            except requests.RequestException as exc:
                # Netzwerkfehler / Timeout → Retry lohnt sich ebenfalls
                letzter_fehler = exc
            if versuch == self.retries:
                break
            # Exponential Backoff: 1s, 2s, 4s, ...
            backoff = 2 ** (versuch - 1)
            logging.warning("GET %s fehlgeschlagen (Versuch %s/%s): %s — warte %ss",
                            pfad, versuch, self.retries, letzter_fehler, backoff)
            time.sleep(backoff)
        raise RuntimeError(f"Konnte {pfad} nicht laden: {letzter_fehler}")

    def get_liste(self, pfad: str, parameter: dict) -> list[dict]:
        """Holt eine Liste komplett — die API liefert sie seitenweise."""
        eintraege: list[dict] = []
        seite = 1
        while True:
            antwort = self.get_json(pfad, {**parameter, "page": seite, "limit": 100})
            eintraege.extend(antwort["data"])
            if not antwort.get("hasNext"):
                return eintraege
            seite += 1

    def get_nach_id(self, pfad: str, ids: set, **parameter) -> dict:
        """Schlägt mehrere IDs auf einmal nach → {id: Eintrag}."""
        sortiert = sorted(i for i in ids if i is not None)
        ergebnis: dict = {}
        # In 100er-Blöcken, damit die URL nicht zu lang wird
        for start in range(0, len(sortiert), 100):
            block = ",".join(str(i) for i in sortiert[start:start + 100])
            for eintrag in self.get_liste(pfad, {"ids": block, **parameter}):
                ergebnis[eintrag["id"]] = eintrag
        return ergebnis


# ---------------------------------------------------------------------------
# Helper: Datum, Saison, Altersklasse
# ---------------------------------------------------------------------------

def _norm(text: str | None) -> str:
    """Mehrfache Leerzeichen zusammenfassen ('Moerser TV  2' → 'Moerser TV 2')."""
    return re.sub(r"\s+", " ", text or "").strip()


def datum_als_text(d: date) -> str:
    """date(2026, 12, 6) → 'Sonntag, 06. Dezember 2026'."""
    return f"{WOCHENTAGE[d.weekday()]}, {d.day:02d}. {MONATE[d.month - 1]} {d.year}"


def saison_arten(saison_mode: str, heute: date) -> set[str]:
    """Welche Saison-Arten sind für den Modus gewünscht?"""
    if saison_mode == "auto":
        # Nov–Feb = Halle, sonst Feld (siehe README)
        return {"Halle"} if (heute.month >= 11 or heute.month <= 2) else {"Feld"}
    return {"feld": {"Feld"}, "halle": {"Halle"}, "beide": {"Feld", "Halle"}}[saison_mode]


def saison_zeitraum(saison_art: str, altersklasse: str, heute: date) -> tuple[date, date]:
    """Von wann bis wann läuft die aktuelle Saison?

    Jugend-Feld läuft im Kalenderjahr, alles andere von Juli bis Juni.
    """
    if saison_art == "Feld" and altersklasse.startswith("U"):
        return date(heute.year, 1, 1), date(heute.year, 12, 31)
    start = heute.year - 1 if heute.month <= 6 else heute.year
    return date(start, 7, 1), date(start + 1, 6, 30)


def in_aktueller_saison(spiel: Spiel, heute: date) -> bool:
    """Sortiert Spiele aus Vorjahren aus."""
    von, bis = saison_zeitraum(spiel.saison_art, spiel.altersklasse, heute)
    # Steht die Saison im Liganamen ("... 2025/2026"), muss sie passen. Fängt
    # Vorjahresspiele ab, die beim WHV mit falschem Jahr eingetragen sind.
    saison = re.search(r"(20\d\d)/20\d\d", spiel.liga)
    if saison and int(saison.group(1)) != von.year:
        return False
    if spiel.datum_iso:
        return von.isoformat() <= spiel.datum_iso <= bis.isoformat()
    # Noch kein Termin: dann muss das Saisonjahr im Liganamen stehen
    return str(von.year) in spiel.liga


def parse_altersklasse_geschlecht(liga_name: str) -> tuple[str, str]:
    """Aus Liganame Altersklasse und Geschlecht ableiten.

    - 'MU10' / 'mU10' / 'WU14' → ('U10', 'männlich') bzw. ('U14', 'weiblich');
      bei den U-Klassen trägt das M/W das Geschlecht, die Altersklasse ist
      reine Altersangabe.
    - 'Herren' / 'Damen' / 'Senioren' / 'Seniorinnen' → bleiben als
      Altersklasse, Geschlecht ergibt sich aus der Bezeichnung.
    """
    treffer = ALTERSKLASSE_REGEX.search(liga_name)
    if not treffer:
        return "", ""
    raw = treffer.group(1)

    # U-Klassen: M/W ist Geschlechts-Präfix, NICHT Teil der Altersklasse
    m = re.match(r"^([mwMW])(U\d+)$", raw, re.IGNORECASE)
    if m:
        geschl = "männlich" if m.group(1).lower() == "m" else "weiblich"
        return m.group(2).upper(), geschl

    altersklasse = raw.capitalize()
    geschlecht_map = {
        "Herren":      "männlich",
        "Damen":       "weiblich",
        "Senioren":    "männlich",
        "Seniorinnen": "weiblich",
    }
    return altersklasse, geschlecht_map.get(altersklasse, "")


# ---------------------------------------------------------------------------
# API-Daten → Mannschaften und Spiele
# ---------------------------------------------------------------------------

def lade_teams(http: WHVHttp, club_id: int, arten: set[str]) -> list[Team]:
    """Alle Mannschaften des Vereins für die gewünschten Saison-Arten."""
    feldtypen = {"OUTDOOR": "Feld", "INDOOR": "Halle"}
    teams: dict[str, Team] = {}   # dict statt Liste: entfernt doppelte IDs
    for t in http.get_liste("/team", {"clubId": club_id, "active": "true", "locale": "de"}):
        art = feldtypen.get(t.get("fieldType"), "")
        if art in arten:
            teams.setdefault(str(t["id"]), Team(
                id=str(t["id"]), name=_norm(t.get("name")),
                saison_art=art, liga_id=t.get("leagueId"),
            ))
    ligen = http.get_nach_id("/league", {t.liga_id for t in teams.values()}, locale="de")
    for t in teams.values():
        t.liga = _norm(ligen.get(t.liga_id, {}).get("name"))
    return list(teams.values())


def baue_spiel(m: dict, team: Team, ligen: dict, orte: dict, basis_url: str) -> Spiel:
    """Ein Spiel aus der API in unser Spiel-Objekt übersetzen."""
    spiel = Spiel(
        heim=_norm(m.get("homeTeamName")),
        gast=_norm(m.get("awayTeamName")),
        liga=_norm(ligen.get(m.get("leagueId"), {}).get("name")) or team.liga,
        saison_art=team.saison_art,
        team_slug=team.id,
        # Über die Team-ID, nicht den Namen: so stimmt's auch bei MTV 1 gegen MTV 2
        ha_mtv="Heim" if str(m.get("homeTeamId")) == team.id else "Auswärts",
        quell_url=f"{basis_url}/match/{m['id']}",
    )
    spiel.altersklasse, spiel.geschlecht = parse_altersklasse_geschlecht(spiel.liga)
    spiel.mannschaft = spiel.heim if spiel.ha_mtv == "Heim" else spiel.gast
    # Viele MTV-Teams heißen schlicht "Moerser TV" — erst die Liga macht sie eindeutig
    spiel.mannschaft_label = f"{spiel.mannschaft} | {spiel.liga}"

    if m.get("scheduleDate"):
        d = date.fromisoformat(m["scheduleDate"][:10])
        spiel.datum_iso, spiel.datum_text = d.isoformat(), datum_als_text(d)

    status = m.get("status")
    if status in STATUS_BEENDET:
        spiel.gespielt = True
        spiel.ergebnis = f"{m['homeGoals']} : {m['awayGoals']}"
        if m.get("homeHTGoals") is not None and not m.get("shootout"):
            spiel.halbzeit = f"{m['homeHTGoals']} : {m['awayHTGoals']}"
        return spiel

    # Uhrzeit und Ort interessieren nur bei Spielen, die noch kommen
    if status == STATUS_ABGESAGT:
        spiel.ergebnis = TEXT_ABGESAGT
    spiel.uhrzeit = (m.get("scheduleTime") or "")[:5]
    ort = orte.get(m.get("venueId"), {})
    spiel.spielort = _norm(ort.get("locationName") or m.get("locationName"))
    spiel.spielort_url = ort.get("mapsLink") or m.get("mapsLink") or ""
    return spiel


def lade_spiele(http: WHVHttp, teams: list[Team], basis_url: str,
                heute: date) -> tuple[list[Spiel], list[Team]]:
    """Spielpläne aller Teams holen → (Spiele, nicht abrufbare Teams)."""
    roh: list[tuple[Team, dict]] = []
    nicht_geladen: list[Team] = []
    for i, team in enumerate(teams, start=1):
        logging.info("[%s/%s] Lade Spielplan: %s | %s", i, len(teams), team.name, team.liga)
        try:
            matches = http.get_liste("/match", {"teamIds": team.id})
        except RuntimeError as exc:
            logging.error("  -> Spielplan konnte nicht geladen werden: %s", exc)
            nicht_geladen.append(team)
            continue
        # Ohne Heim-Team = Platzhalter (z.B. noch offene Endrunde)
        roh.extend((team, m) for m in matches if m.get("homeTeamName"))

    # Liganamen und Spielorte gesammelt nachschlagen (spart viele Requests)
    ligen = http.get_nach_id("/league", {m.get("leagueId") for _, m in roh}, locale="de")
    orte = http.get_nach_id("/venue", {m.get("venueId") for _, m in roh})
    spiele = [baue_spiel(m, team, ligen, orte, basis_url) for team, m in roh]
    return [s for s in spiele if in_aktueller_saison(s, heute)], nicht_geladen


# ---------------------------------------------------------------------------
# Exporte
# ---------------------------------------------------------------------------

# Reihenfolge der CSV/XLSX-Spalten — bewusst kompakt, kann später erweitert werden
SPALTEN_REIHENFOLGE = [
    "datum_iso", "datum_text", "uhrzeit",
    "mannschaft", "altersklasse", "geschlecht",
    "mannschaft_label", "team_slug", "ha_mtv",
    "heim", "gast", "ergebnis", "halbzeit", "liga",
    "saison_art", "spielort", "spielort_url", "quell_url",
]

SPALTEN_DEUTSCH = {
    "datum_iso": "Datum (ISO)",
    "datum_text": "Datum",
    "uhrzeit": "Uhrzeit",
    "mannschaft": "Teamname",
    "altersklasse": "Altersklasse",
    "geschlecht": "Geschlecht",
    "mannschaft_label": "Mannschaft (eindeutig)",
    "team_slug": "Team-ID",
    "ha_mtv": "H/A",
    "heim": "Heim",
    "gast": "Gast",
    "ergebnis": "Ergebnis",
    "halbzeit": "Halbzeit",
    "liga": "Liga",
    "saison_art": "Saison",
    "spielort": "Spielort",
    "spielort_url": "Spielort-Link",
    "quell_url": "Spiel-URL",
}


def _xlsx_eindeutige_sheet_namen(team_slugs: list[str], labels: dict[str, str]) -> dict[str, str]:
    """Mappt jeden team_slug auf einen <=31-Zeichen-Sheet-Namen ohne Sonderzeichen.

    Excel limitiert Sheet-Namen auf 31 Zeichen und verbietet \\/:*?[]. Bei Kollisionen
    nach Kürzung wird ein numerisches Suffix angehängt.
    """
    benutzt: set[str] = set()
    ergebnis: dict[str, str] = {}
    for slug in team_slugs:
        basis = re.sub(r"[\\/:*?\[\]]", "_", labels.get(slug, slug))[:31] or "Unbekannt"
        kandidat, n = basis, 2
        while kandidat in benutzt:
            suffix = f"_{n}"
            kandidat = (basis[: 31 - len(suffix)] + suffix)
            n += 1
        benutzt.add(kandidat)
        ergebnis[slug] = kandidat
    return ergebnis




def spiele_zu_dataframe(spiele: list[Spiel]) -> pd.DataFrame:
    """Wandelt Spiel-Objekte in einen sortierten pandas DataFrame um."""
    daten = [{spalte: getattr(s, spalte, "") for spalte in SPALTEN_REIHENFOLGE}
             for s in spiele]
    df = pd.DataFrame(daten, columns=SPALTEN_REIHENFOLGE)
    if not df.empty:
        # Sortierung: zuerst Datum, dann Uhrzeit. Spiele ohne Datum
        # (datum_iso == "") sollen ans Ende — leere Strings würden sonst
        # als kleinster Wert ganz oben landen (na_position greift nur bei
        # echten NaN). Deshalb Hilfsspalte mit 0/1 als primärer Sort-Key.
        df["_kein_datum"] = df["datum_iso"].apply(
            lambda x: 1 if not str(x).strip() else 0
        )
        df = (
            df.sort_values(["_kein_datum", "datum_iso", "uhrzeit"])
              .drop(columns=["_kein_datum"])
              .reset_index(drop=True)
        )
    df = df.rename(columns=SPALTEN_DEUTSCH)
    return df


def export_csv(df: pd.DataFrame, pfad: Path) -> None:
    """CSV mit Semikolon und utf-8-sig (Excel-kompatibel)."""
    df.to_csv(pfad, sep=";", index=False, encoding="utf-8-sig")


def export_xlsx(df: pd.DataFrame, pfad: Path) -> None:
    """XLSX mit Sheet 'Alle' + ein Sheet pro MTV-Mannschaft (eindeutig)."""
    with pd.ExcelWriter(pfad, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Alle", index=False)
        if "Team-ID" not in df.columns:
            return
        # Reihenfolge der Teams stabil halten (sortiert nach mannschaft_label)
        team_reihenfolge: list[str] = []
        team_zu_label: dict[str, str] = {}
        for slug, gruppe in df.groupby("Team-ID", sort=False):
            label = str(gruppe["Mannschaft (eindeutig)"].iloc[0]) if "Mannschaft (eindeutig)" in gruppe.columns else str(slug)
            team_zu_label[slug] = label
            team_reihenfolge.append(slug)
        team_reihenfolge.sort(key=lambda s: team_zu_label[s])
        sheet_namen = _xlsx_eindeutige_sheet_namen(team_reihenfolge, team_zu_label)
        for slug in team_reihenfolge:
            gruppe = df[df["Team-ID"] == slug]
            gruppe.to_excel(writer, sheet_name=sheet_namen[slug], index=False)


WOCHENTAGE_KURZ = ["Mo", "Di", "Mi", "Do", "Fr", "Sa", "So"]


def _tag_label(datum_iso: str, heute: date) -> str:
    """Liefert 'Heute' / 'Morgen' / 'Mo'…'So' für die Hero-Box."""
    if not datum_iso:
        return ""
    try:
        d = date.fromisoformat(str(datum_iso))
    except (ValueError, TypeError):
        return ""
    delta = (d - heute).days
    if delta == 0:
        return "Heute"
    if delta == 1:
        return "Morgen"
    if 0 <= delta < 7:
        return WOCHENTAGE_KURZ[d.weekday()]
    return ""


def export_html(df: pd.DataFrame, pfad: Path, template_dir: Path,
                farben: dict, verein_anzeige: str, verein_kuerzel: str,
                generiert_am: datetime, heute: date) -> None:
    """Statische HTML-Übersicht via Jinja2."""
    env = Environment(
        loader=FileSystemLoader(str(template_dir)),
        autoescape=select_autoescape(["html", "xml"]),
    )
    template = env.get_template("index.html.j2")
    spiele = df.to_dict(orient="records")

    # Status pro Spiel: drei Zustände statt zwei.
    #   'gespielt' — Endergebnis liegt vor
    #   'kommend'  — Datum heute oder in der Zukunft (oder gar kein Datum)
    #                und kein Ergebnis
    #   'offen'    — Datum in der Vergangenheit, aber kein Ergebnis
    #                (typischerweise: jemand hat das Eintragen vergessen)
    # Damit landen "vergessene" Spiele nicht mehr unter den kommenden.
    heute_iso = heute.isoformat()

    def _status(datum_iso: object, ergebnis: object) -> str:
        if str(ergebnis or "").strip():
            return "gespielt"
        d = str(datum_iso or "").strip()
        if d and d < heute_iso:
            return "offen"
        return "kommend"

    for s in spiele:
        s["_status"] = _status(s.get("Datum (ISO)"), s.get("Ergebnis"))

    # "Diese Woche": kommende 7 Tage, sortiert. Für die Hero-Box ganz oben.
    # Hier kürzen wir den Vereinsnamen aufs Kürzel (z.B. 'Moerser TV' → 'MTV')
    # und hängen bei den U-Klassen das Geschlechts-Präfix wieder dran
    # (U10 + männlich → MU10), damit die Wochenvorschau lesbar bleibt.
    def _kurz(text: object) -> str:
        if text is None:
            return ""
        return str(text).replace(verein_anzeige, verein_kuerzel)

    def _alter_mit_geschlecht(ak: object, ges: object) -> str:
        ak_s = str(ak or "")
        if re.match(r"^U\d+$", ak_s):
            if str(ges) == "männlich":
                return "M" + ak_s
            if str(ges) == "weiblich":
                return "W" + ak_s
        return ak_s

    naechste_spiele: list[dict] = []
    if "Datum (ISO)" in df.columns:
        # Exakt 7 Tage: heute + die nächsten 6 (sonst wären es 8 Tage,
        # und der 8. Tag bekäme kein Mo–So-Label mehr).
        ende_iso = (heute + timedelta(days=6)).isoformat()
        mask = (
            (df["Datum (ISO)"].astype(str) >= heute_iso)
            & (df["Datum (ISO)"].astype(str) <= ende_iso)
            & (df["Ergebnis"] != TEXT_ABGESAGT)  # Absagen nicht ankündigen
        )
        woche = df[mask].sort_values(["Datum (ISO)", "Uhrzeit"], na_position="last")
        for s in woche.to_dict(orient="records"):
            s["_tag"]        = _tag_label(s.get("Datum (ISO)", ""), heute)
            s["_team_kurz"]  = _kurz(s.get("Teamname"))
            s["_heim_kurz"]  = _kurz(s.get("Heim"))
            s["_gast_kurz"]  = _kurz(s.get("Gast"))
            s["_alter_kurz"] = _alter_mit_geschlecht(
                s.get("Altersklasse"), s.get("Geschlecht")
            )
            naechste_spiele.append(s)

    # Spielfest-Gruppierung für U6/U8/U10 — diese Klassen spielen meist
    # 3-4 Begegnungen pro Tag im Turnierformat. In der Wochen-Box wird
    # das zu einer Zeile zusammengefasst, wenn folgende vier Werte gleich
    # sind: Datum, Teamname, Altersklasse, Geschlecht.
    # Heim/Auswärts wird NICHT mit-gruppiert; bei gemischter H/A zeigt
    # das Badge "gemischt" statt zwei getrennte Zeilen zu erzeugen.
    KLEINKIND_AKS = {"U6", "U8", "U10"}

    def _gegner(spiel: dict) -> str:
        """Liefert den Gegner — die Nicht-Vereins-Seite der Begegnung."""
        heim = str(spiel.get("Heim", ""))
        gast = str(spiel.get("Gast", ""))
        return gast if verein_anzeige in heim else heim

    einzelspiele: list[dict] = []
    gruppen_buf: dict[tuple, list[dict]] = {}
    for s in naechste_spiele:
        if str(s.get("Altersklasse")) in KLEINKIND_AKS:
            key = (
                s.get("Datum (ISO)"),
                s.get("Teamname"),
                s.get("Altersklasse"),
                s.get("Geschlecht"),
            )
            gruppen_buf.setdefault(key, []).append(s)
        else:
            s["_typ"] = "einzeln"
            einzelspiele.append(s)

    for items in gruppen_buf.values():
        if len(items) == 1:
            # Nur eine Begegnung → wie bisher als Einzelzeile rendern
            items[0]["_typ"] = "einzeln"
            einzelspiele.append(items[0])
            continue
        items.sort(key=lambda x: str(x.get("Uhrzeit") or ""))
        has = {str(x.get("H/A") or "") for x in items}
        einzelspiele.append({
            "_typ":         "gruppe",
            "Datum (ISO)":  items[0].get("Datum (ISO)"),
            "Datum":        items[0].get("Datum"),
            "Uhrzeit":      items[0].get("Uhrzeit"),
            "_tag":         items[0]["_tag"],
            "_zeit_ab":     str(items[0].get("Uhrzeit") or ""),
            "_team_kurz":   items[0]["_team_kurz"],
            "_alter_kurz":  items[0]["_alter_kurz"],
            "_gegner":      [_gegner(x) for x in items],
            "_anzahl":      len(items),
            "H/A":          next(iter(has)) if len(has) == 1 else "gemischt",
        })

    # Neu sortieren — die Gruppen-Einträge müssen sich wieder
    # chronologisch in die Liste einreihen.
    einzelspiele.sort(key=lambda x: (
        str(x.get("Datum (ISO)") or ""),
        str(x.get("_zeit_ab") or x.get("Uhrzeit") or ""),
    ))
    naechste_spiele = einzelspiele

    def _werte(spalte: str) -> list[str]:
        if spalte not in df.columns:
            return []
        return sorted({str(v) for v in df[spalte].dropna().tolist() if str(v).strip()})

    # Altersklassen sortiert: Erwachsene (Herren/Damen/Senioren/Seniorinnen)
    # zuerst, dann U-Klassen aufsteigend (U6, U8, ..., U18).
    def _altersklasse_sortier(ak: str) -> tuple[int, int, str]:
        erwachsene_rang = {"Herren": 0, "Damen": 1, "Senioren": 2, "Seniorinnen": 3}
        if ak in erwachsene_rang:
            return (0, erwachsene_rang[ak], ak)
        m = re.match(r"^U(\d+)$", ak)
        if m:
            return (1, int(m.group(1)), ak)
        return (2, 0, ak)

    altersklassen = sorted(_werte("Altersklasse"), key=_altersklasse_sortier)

    ausgabe = template.render(
        spiele=spiele,
        naechste_spiele=naechste_spiele,
        teamnamen=_werte("Teamname"),
        altersklassen=altersklassen,
        geschlechter=_werte("Geschlecht"),
        ligen=_werte("Liga"),
        verein=verein_anzeige,
        generiert_am=generiert_am.strftime("%d.%m.%Y %H:%M"),
        farben=farben,
    )
    pfad.write_text(ausgabe, encoding="utf-8")

    # Vereinslogo daneben legen, damit <img src="logo.jpg"> im Header
    # funktioniert (lokal beim Öffnen UND auf GitHub Pages).
    # template_dir = ./templates → .parent = Projekt-Root → assets/logo.jpg
    logo_quelle = template_dir.parent / "assets" / "logo.jpg"
    if logo_quelle.exists():
        shutil.copy2(logo_quelle, pfad.parent / "logo.jpg")


# ---------------------------------------------------------------------------
# CLI / Hauptablauf
# ---------------------------------------------------------------------------

def lade_config(pfad: Path) -> dict:
    with pfad.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def parse_cli() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="WHV-MTV-Spielplan-Scraper — holt alle MTV-Spiele und exportiert sie.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    p.add_argument("--saison", choices=["auto", "feld", "halle", "beide"],
                   default="auto",
                   help="Welche Saison? auto = Nov–Feb Halle, sonst Feld.")
    p.add_argument("--output", type=Path, default=Path("./exports"),
                   help="Zielordner für Exporte (wird angelegt, wenn nicht da).")
    p.add_argument("--config", type=Path, default=Path("./config.yaml"),
                   help="Pfad zur Konfigurationsdatei.")
    p.add_argument("--dry-run", action="store_true",
                   help="Nur Mannschaften auflisten, keine Spielpläne abrufen.")
    p.add_argument("--verbose", "-v", action="store_true",
                   help="Mehr Logging-Ausgaben.")
    p.add_argument("--datum", type=str, default=None,
                   help="Bezugsdatum für 'auto' im Format JJJJ-MM-TT (Default: heute). "
                        "Praktisch zum Testen.")
    return p.parse_args()


def main() -> int:
    args = parse_cli()
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )

    if not args.config.exists():
        logging.error("Konfigurationsdatei nicht gefunden: %s", args.config)
        return 2

    config = lade_config(args.config)
    verein_cfg = config["verein"]
    scraping_cfg = config["scraping"]
    ausgabe_cfg = config["ausgabe"]
    farben_cfg = config.get("farben", {})

    heute = (datetime.fromisoformat(args.datum).date()
             if args.datum else date.today())
    logging.info("Bezugsdatum: %s (Saison-Modus: %s)", heute, args.saison)

    user_agent = scraping_cfg["user_agent"]
    timeout = int(scraping_cfg["timeout_sekunden"])
    try:
        vereins_url = f"{config['basis_url']}/club/{verein_cfg['club_id']}"
        http = WHVHttp(
            api_url=config["api_url"],
            token=hole_token(vereins_url, user_agent, timeout),
            user_agent=user_agent,
            pause_sekunden=float(scraping_cfg["pause_sekunden"]),
            timeout=timeout,
            retries=int(scraping_cfg["retries"]),
        )

        # 1) Mannschaften der gewünschten Saison holen
        teams = lade_teams(http, verein_cfg["club_id"], saison_arten(args.saison, heute))
        logging.info("%s Mannschaften gefunden", len(teams))

        if args.dry_run:
            print(f"\n{len(teams)} Mannschaften für Saison-Modus '{args.saison}':\n")
            for t in teams:
                print(f"  • {t.saison_art:5s}  {t.name:20s}  {t.liga}")
            return 0

        # 2) Pro Team den Spielplan ziehen
        alle_spiele, nicht_geladen = lade_spiele(http, teams, config["basis_url"], heute)
    except RuntimeError as exc:
        logging.error("Abbruch: %s", exc)
        return 1

    logging.info("Gesamt: %s Spiele aus %s/%s Mannschaften",
                 len(alle_spiele), len(teams) - len(nicht_geladen), len(teams))
    if nicht_geladen:
        logging.warning("Nicht abrufbar (%s Teams):", len(nicht_geladen))
        for t in nicht_geladen:
            logging.warning("  - %s | %s", t.name, t.liga)
    if not alle_spiele:
        logging.warning("Keine Spiele gefunden. Abbruch.")
        return 1

    # 3) Exporte schreiben
    args.output.mkdir(parents=True, exist_ok=True)
    df = spiele_zu_dataframe(alle_spiele)
    generiert_am = datetime.now()

    csv_pfad = args.output / ausgabe_cfg["csv_dateiname"]
    xlsx_pfad = args.output / ausgabe_cfg["xlsx_dateiname"]
    html_pfad = args.output / ausgabe_cfg["html_dateiname"]

    export_csv(df, csv_pfad)
    logging.info("CSV  geschrieben: %s", csv_pfad)
    export_xlsx(df, xlsx_pfad)
    logging.info("XLSX geschrieben: %s", xlsx_pfad)
    export_html(
        df, html_pfad,
        template_dir=Path(__file__).parent / "templates",
        farben=farben_cfg,
        verein_anzeige=verein_cfg["name"],
        verein_kuerzel=verein_cfg["kuerzel"],
        generiert_am=generiert_am,
        heute=heute,
    )
    logging.info("HTML geschrieben: %s", html_pfad)

    return 0


if __name__ == "__main__":
    sys.exit(main())
