#!/usr/bin/env python3
"""WHV-MTV-Spielplan-Scraper.

Liest alle Mannschaften des Moerser TV von https://whv.hockey.de aus,
holt pro Mannschaft den kompletten Saison-Spielplan und exportiert die
Spiele als CSV, XLSX und HTML.

Aufruf: python whv_mtv_scraper.py --saison auto --output ./exports
"""
from __future__ import annotations

import argparse
import logging
import re
import shutil
import sys
import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Iterable

import pandas as pd
import requests
import yaml
from bs4 import BeautifulSoup, Tag
from jinja2 import Environment, FileSystemLoader, select_autoescape

# ---------------------------------------------------------------------------
# Konstanten
# ---------------------------------------------------------------------------

# Deutsche Monatsnamen → Monatszahl, fürs Datum-Parsen ("31. August 2025")
DEUTSCHE_MONATE: dict[str, int] = {
    "Januar": 1, "Februar": 2, "März": 3, "April": 4,
    "Mai": 5, "Juni": 6, "Juli": 7, "August": 8,
    "September": 9, "Oktober": 10, "November": 11, "Dezember": 12,
}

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
    """Eine MTV-Mannschaft in einer bestimmten Saison + Liga."""
    saison_slug: str         # z.B. "feld-2025-2026"
    liga_slug: str           # z.B. "whv-1-verbandsliga-feld-gruppe-c-herren-whv1vlch-6056"
    team_slug: str           # z.B. "moerser-tv-42794-2813"
    url: str                 # Vollständige URL zur Team-Seite
    # Diese Felder werden aus dem Saison-Slug abgeleitet:
    saison_art: str = ""     # "Feld" oder "Halle"
    kategorie: str = ""      # "Erwachsene" oder "Jugend" (aus Saison-Slug)


@dataclass
class Spiel:
    """Ein einzelnes Spiel des MTV."""
    datum_iso: str = ""             # "2025-08-31" (sortierbar)
    datum_text: str = ""            # "Sonntag, 31. August 2025" (Anzeige)
    uhrzeit: str = ""               # "12:00" oder leer (bei vergangenen)
    heim: str = ""                  # "Crefelder SV"
    gast: str = ""                  # "Moerser TV"
    liga: str = ""                  # "WHV 1. Verbandsliga Feld Gruppe C Herren"
    altersklasse: str = ""          # "Herren" / "WU14" / ...
    saison_art: str = ""            # "Feld" / "Halle"
    saison_slug: str = ""           # "feld-2025-2026"
    spielort: str = ""              # "Bezirkssportanlage Mitte" (leer bei vergangenen)
    spielort_url: str = ""          # Google-Maps-Link (leer bei vergangenen)
    ergebnis: str = ""               # "5 : 1" oder leer
    halbzeit: str = ""               # "2 : 0" oder leer
    ha_mtv: str = ""                 # "Heim" / "Auswärts"
    mannschaft: str = ""             # MTV-Vereinsname (z.B. "Moerser TV 2") — Kurzanzeige
    mannschaft_label: str = ""       # Eindeutiger Bezeichner: "<Verein> | <Liga>"
    team_slug: str = ""              # Technische Team-ID aus der WHV-URL — global eindeutig
    geschlecht: str = ""             # "männlich" / "weiblich" / "" (aus Altersklasse abgeleitet)
    quell_url: str = ""              # Link zum Spielbericht/Liveticker
    gespielt: bool = False           # True, wenn ein Endergebnis vorliegt


# ---------------------------------------------------------------------------
# HTTP: höflicher Scraper mit Pause + Retry
# ---------------------------------------------------------------------------

class WHVHttp:
    """HTTP-Client mit User-Agent, Rate-Limit und Exponential Backoff.

    Ich nutze requests (statt httpx/async) weil die Anzahl Requests klein
    ist (~55) und sich Synchron-Code hier viel einfacher liest.
    """

    def __init__(self, basis_url: str, user_agent: str,
                 pause_sekunden: float, timeout: int, retries: int):
        self.basis_url = basis_url.rstrip("/")
        self.pause = pause_sekunden
        self.timeout = timeout
        self.retries = retries
        self.session = requests.Session()
        self.session.headers.update({"User-Agent": user_agent})
        self._letzter_request: float = 0.0

    def get(self, pfad_oder_url: str) -> str:
        """Lädt eine Seite und gibt das HTML als Text zurück."""
        url = (pfad_oder_url if pfad_oder_url.startswith("http")
               else f"{self.basis_url}{pfad_oder_url}")

        # Mindest-Pause zwischen zwei Requests einhalten
        wartezeit = self.pause - (time.monotonic() - self._letzter_request)
        if wartezeit > 0:
            time.sleep(wartezeit)

        letzter_fehler: Exception | None = None
        for versuch in range(1, self.retries + 1):
            try:
                resp = self.session.get(url, timeout=self.timeout)
                self._letzter_request = time.monotonic()
                if resp.status_code < 400:
                    return resp.text
                if resp.status_code < 500:
                    # 4xx = Logikfehler (z.B. falsche URL) — Retry bringt nichts
                    raise RuntimeError(
                        f"Konnte {url} nicht laden: {resp.status_code} {resp.reason}"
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
                            url, versuch, self.retries, letzter_fehler, backoff)
            time.sleep(backoff)
        raise RuntimeError(f"Konnte {url} nicht laden: {letzter_fehler}")


# ---------------------------------------------------------------------------
# Helper: Datum, Saison, Slugs
# ---------------------------------------------------------------------------

def parse_deutsches_datum(text: str) -> date | None:
    """Parst 'Sonntag, 31. August 2025' → date(2025, 8, 31)."""
    if not text:
        return None
    treffer = re.search(r"(\d{1,2})\.\s+(\w+)\s+(\d{4})", text)
    if not treffer:
        return None
    tag = int(treffer.group(1))
    monat_name = treffer.group(2)
    jahr = int(treffer.group(3))
    monat = DEUTSCHE_MONATE.get(monat_name)
    if monat is None:
        return None
    try:
        return date(jahr, monat, tag)
    except ValueError:
        return None


def aktuelle_saison_patterns(saison_mode: str, heute: date) -> list[str]:
    """Welche Saison-Slug-Präfixe sind für den Modus aktuell relevant?

    Erwachsenen-Saisons heißen 'feld-JJJJ-JJJJ' bzw. 'halle-JJJJ-JJJJ-...'.
    Jugend-Feldsaisons heißen 'feld-JJJJ-jugend' (im Kalenderjahr).
    Jugend-Hallensaisons stecken im 'halle-JJJJ-JJJJ-jugend'-Schema mit drin.
    """
    jahr, monat = heute.year, heute.month
    # Saisonjahr-Anfang für Saisons der Form JJJJ-JJJJ
    saison_jahr_start = jahr - 1 if monat <= 6 else jahr

    feld_patterns = [
        f"feld-{saison_jahr_start}-{saison_jahr_start + 1}",  # Erwachsene
        f"feld-{jahr}-jugend",                                  # Jugend (Kalenderjahr)
    ]
    halle_patterns = [
        f"halle-{saison_jahr_start}-{saison_jahr_start + 1}",  # Erwachsene + Jugend
    ]

    if saison_mode == "auto":
        # Nov–Feb = Halle, sonst Feld (siehe README)
        return halle_patterns if (monat >= 11 or monat <= 2) else feld_patterns
    if saison_mode == "feld":
        return feld_patterns
    if saison_mode == "halle":
        return halle_patterns
    if saison_mode == "beide":
        return feld_patterns + halle_patterns
    raise ValueError(f"Unbekannter Saison-Modus: {saison_mode}")


def saison_passt(team: Team, patterns: list[str]) -> bool:
    """Prüft, ob der Saison-Slug eines Teams zu einem der Patterns passt."""
    return any(team.saison_slug.startswith(p) for p in patterns)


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
    m = re.match(r"^([mwMW])(U\d+)$", raw)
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


def saison_art_aus_slug(saison_slug: str) -> str:
    """'feld-...' → 'Feld', 'halle-...' → 'Halle'."""
    if saison_slug.startswith("feld"):
        return "Feld"
    if saison_slug.startswith("halle"):
        return "Halle"
    return ""


def kategorie_aus_slug(saison_slug: str) -> str:
    """Erwachsene oder Jugend aus dem Saison-Slug ableiten."""
    if "jugend" in saison_slug:
        return "Jugend"
    return "Erwachsene"


# ---------------------------------------------------------------------------
# Parser: Vereinsseite → Team-Liste
# ---------------------------------------------------------------------------

# Regex auf den Team-Link: /club/<vereins-slug>/<saison-slug>/<liga-slug>/<team-slug>
def team_link_pattern(vereins_slug: str) -> re.Pattern[str]:
    return re.compile(
        rf"^/club/{re.escape(vereins_slug)}/([^/]+)/([^/]+)/([^/?#]+)$"
    )


def parse_vereinsseite(html: str, vereins_slug: str, basis_url: str) -> list[Team]:
    """Aus dem Vereinsseiten-HTML alle Mannschaften extrahieren.

    Wir ziehen alle <a href="/club/<verein>/<saison>/<liga>/<team>">-Links und
    deduplizieren über die Team-URL.
    """
    soup = BeautifulSoup(html, "lxml")
    pattern = team_link_pattern(vereins_slug)
    gesehen: set[str] = set()
    teams: list[Team] = []

    for a in soup.find_all("a", href=True):
        href: str = a["href"]
        match = pattern.match(href)
        if not match:
            continue
        if href in gesehen:
            continue
        gesehen.add(href)

        saison_slug, liga_slug, team_slug = match.groups()
        teams.append(Team(
            saison_slug=saison_slug,
            liga_slug=liga_slug,
            team_slug=team_slug,
            url=basis_url + href,
            saison_art=saison_art_aus_slug(saison_slug),
            kategorie=kategorie_aus_slug(saison_slug),
        ))

    return teams


# ---------------------------------------------------------------------------
# Parser: Team-Seite → Spielplan einer Mannschaft
# ---------------------------------------------------------------------------

def _norm(text: str | None) -> str:
    """Whitespace normalisieren: alle Folgen aus \\s+ → ein Leerzeichen, getrimmt.

    Hintergrund: Im WHV-HTML kommen vereinzelt Doppel-/Tab-Leerzeichen in
    Vereinsnamen vor (z.B. 'Moerser TV  2'). Ohne Normalisierung wird das
    intern als anderes Team behandelt.
    """
    if not text:
        return ""
    return re.sub(r"\s+", " ", text).strip()


def _text(tag: Tag | None) -> str:
    """Sicheres get_text(strip=True) auch für None — inkl. Whitespace-Normalisierung."""
    return _norm(tag.get_text(" ", strip=True)) if tag else ""


def _parse_ergebnis(time_wrapper: Tag) -> tuple[str, str]:
    """Aus '<div ...time-wrapper--final> 5 : 1 <span>2 : 0</span> </div>'
    → ('5 : 1', '2 : 0'). Falls keine Halbzeit gefunden: zweites Element leer.
    """
    halbzeit = _text(time_wrapper.find("span"))
    # Endstand ist der Plaintext im Wrapper ohne den Halbzeit-Span
    voll_text = time_wrapper.get_text(" ", strip=True)
    if halbzeit:
        voll_text = voll_text.replace(halbzeit, "").strip()
    # Auf "X : Y"-Muster reduzieren, falls noch Reste übrig sind
    treffer = re.search(r"\d+\s*:\s*\d+", voll_text)
    endstand = treffer.group(0) if treffer else ""
    return endstand, halbzeit


def parse_team_seite(html: str, team: Team, vereins_slug: str,
                     basis_url: str) -> list[Spiel]:
    """Aus dem Team-Seiten-HTML alle Spiele dieser Mannschaft parsen."""
    soup = BeautifulSoup(html, "lxml")
    spiele: list[Spiel] = []

    # Auf Team-Seiten taucht jedes Spiel als '__table-row' auf, davor steht ein
    # 'schedule-lite__title' mit dem Datum. Ein Datum gilt für alle folgenden
    # Rows bis zum nächsten Title.
    container = soup.find("div", class_="table-schedule-condensed__table")
    if not container:
        return spiele

    aktuelles_datum_text = ""
    aktuelles_datum_iso = ""

    for kind in container.children:
        if not isinstance(kind, Tag):
            continue
        klassen = kind.get("class", [])
        if "schedule-lite__title" in klassen:
            aktuelles_datum_text = kind.get_text(strip=True)
            datum_obj = parse_deutsches_datum(aktuelles_datum_text)
            aktuelles_datum_iso = datum_obj.isoformat() if datum_obj else ""
            continue
        if "table-schedule-condensed__table-row" not in klassen:
            continue

        # Zellen suchen
        heim_link = kind.select_one(".table-schedule-condensed__country--left a")
        gast_link = kind.select_one(".table-schedule-condensed__country--right a")
        time_wrapper = kind.select_one(".table-schedule-condensed__time-wrapper")
        liga_cell = kind.select_one(".table-schedule-condensed__table-cell--group")
        venue_cell = kind.select_one(".table-schedule-condensed__table-cell--venue")
        # Match-URL kommt aus dem onclick="window.location.href='...'" der Mittelzelle
        center_cell = kind.select_one(
            ".table-schedule-condensed__table-cell.u-text-center.has--link"
        )

        spiel = Spiel(
            datum_text=aktuelles_datum_text,
            datum_iso=aktuelles_datum_iso,
            heim=_text(heim_link.select_one(".mc-lite__team--desktop")) if heim_link else "",
            gast=_text(gast_link.select_one(".mc-lite__team--desktop")) if gast_link else "",
            liga=_text(liga_cell.select_one(".mc-lite__team--desktop")) if liga_cell else "",
            saison_slug=team.saison_slug,
            saison_art=team.saison_art,
            team_slug=team.team_slug,
        )
        spiel.altersklasse, spiel.geschlecht = parse_altersklasse_geschlecht(spiel.liga)

        # Heim/Auswärts UND Anzeigename: Wir matchen den Heim/Gast-Link
        # exakt gegen die Team-URL der aktuellen MTV-Mannschaft. Damit werden
        # MTV1-vs-MTV2-Begegnungen (z.B. Bezirksliga-Spielfeste) korrekt
        # zugeordnet — nicht nur auf den Verein, sondern auf die richtige Mannschaft.
        mein_pfad = f"/club/{vereins_slug}/{team.saison_slug}/{team.liga_slug}/{team.team_slug}"
        heim_href = heim_link.get("href", "") if heim_link else ""
        gast_href = gast_link.get("href", "") if gast_link else ""

        if heim_href == mein_pfad:
            spiel.ha_mtv = "Heim"
        elif gast_href == mein_pfad:
            spiel.ha_mtv = "Auswärts"
        else:
            # Fallback (sollte selten greifen): Verein-Match
            if heim_href.startswith(f"/club/{vereins_slug}/"):
                spiel.ha_mtv = "Heim"
            else:
                spiel.ha_mtv = "Auswärts"

        # Ergebnis vs. Uhrzeit
        if time_wrapper is not None:
            wrapper_klassen = time_wrapper.get("class", [])
            if "table-schedule-condensed__time-wrapper--final" in wrapper_klassen:
                spiel.ergebnis, spiel.halbzeit = _parse_ergebnis(time_wrapper)
                spiel.gespielt = bool(spiel.ergebnis)
            else:
                # Zukunft-Spiel: nur Uhrzeit drin
                zeit_span = time_wrapper.select_one(".table-schedule-condensed__time")
                spiel.uhrzeit = _text(zeit_span)

        # Spielort: nur bei zukünftigen Spielen erfassen (User-Wunsch).
        # Heuristik: leer bei gespielten, gefüllt bei ungespielten.
        if not spiel.gespielt and venue_cell is not None:
            ort_link = venue_cell.find("a")
            if ort_link:
                spiel.spielort = _text(ort_link)
                spiel.spielort_url = ort_link.get("href", "")
            else:
                spiel.spielort = _text(venue_cell)

        # Quell-URL aus onclick parsen
        if center_cell is not None:
            onclick = center_cell.get("onclick", "")
            url_match = re.search(r"window\.location\.href\s*=\s*'([^']+)'", onclick)
            if url_match:
                pfad = url_match.group(1).split("#")[0]
                spiel.quell_url = basis_url + pfad

        # Anzeigename der MTV-Mannschaft: Wenn MTV Heim → Heim-Name, sonst Gast-Name.
        # Damit unterscheiden wir "Moerser TV" von "Moerser TV 2" korrekt.
        spiel.mannschaft = spiel.heim if spiel.ha_mtv == "Heim" else spiel.gast

        # Eindeutiges Label bauen: viele MTV-Teams heißen schlicht "Moerser TV"
        # (z.B. mehrere MU10-Mannschaften); erst die Liga macht sie unterscheidbar.
        if spiel.mannschaft and spiel.liga:
            spiel.mannschaft_label = f"{spiel.mannschaft} | {spiel.liga}"
        else:
            spiel.mannschaft_label = spiel.mannschaft or spiel.team_slug

        spiele.append(spiel)

    return spiele


# ---------------------------------------------------------------------------
# Saison-Filter
# ---------------------------------------------------------------------------

def filter_teams_nach_saison(teams: list[Team], saison_mode: str,
                              heute: date) -> list[Team]:
    patterns = aktuelle_saison_patterns(saison_mode, heute)
    return [t for t in teams if saison_passt(t, patterns)]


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

    http = WHVHttp(
        basis_url=config["basis_url"],
        user_agent=scraping_cfg["user_agent"],
        pause_sekunden=float(scraping_cfg["pause_sekunden"]),
        timeout=int(scraping_cfg["timeout_sekunden"]),
        retries=int(scraping_cfg["retries"]),
    )

    # 1) Vereinsseite holen + Teams extrahieren
    vereins_url = f"/club/{verein_cfg['slug']}"
    logging.info("Lade Vereinsseite: %s", vereins_url)
    vereins_html = http.get(vereins_url)
    teams = parse_vereinsseite(vereins_html, verein_cfg["slug"], config["basis_url"])
    logging.info("Vereinsseite enthält %s Mannschafts-Einträge (über alle Saisons).", len(teams))

    # 2) Saison-Filter
    teams = filter_teams_nach_saison(teams, args.saison, heute)
    logging.info("Nach Saison-Filter (%s): %s Mannschaften", args.saison, len(teams))
    for t in teams:
        logging.debug("  → %s | %s | %s", t.saison_slug, t.liga_slug, t.team_slug)

    if args.dry_run:
        print(f"\n{len(teams)} Mannschaften für Saison-Modus '{args.saison}':\n")
        for t in teams:
            print(f"  • {t.saison_slug:30s}  {t.liga_slug}")
        return 0

    if not teams:
        logging.warning("Keine Mannschaften gefunden — Filter zu eng?")
        return 1

    # 3) Pro Team den Spielplan ziehen
    alle_spiele: list[Spiel] = []
    nicht_geladen: list[Team] = []
    for i, team in enumerate(teams, start=1):
        logging.info("[%s/%s] Lade Spielplan: %s", i, len(teams), team.team_slug)
        try:
            html_text = http.get(team.url)
        except RuntimeError as exc:
            logging.error("  -> Spielplan konnte nicht geladen werden: %s", exc)
            nicht_geladen.append(team)
            continue
        spiele = parse_team_seite(
            html_text, team, verein_cfg["slug"], config["basis_url"],
        )
        logging.info("  -> %s Spiele", len(spiele))
        alle_spiele.extend(spiele)

    logging.info("Gesamt: %s Spiele aus %s/%s Mannschaften",
                 len(alle_spiele), len(teams) - len(nicht_geladen), len(teams))
    if nicht_geladen:
        logging.warning("Nicht abrufbar (%s Teams):", len(nicht_geladen))
        for t in nicht_geladen:
            logging.warning("  - %s | %s", t.liga_slug, t.url)
    if not alle_spiele:
        logging.warning("Keine Spiele extrahiert. Abbruch.")
        return 1

    # 4) Exporte schreiben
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
