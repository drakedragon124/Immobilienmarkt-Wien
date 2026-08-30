#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Willhaben Immobilien-Scraper
============================

Holt ECHTE, aktuelle Inserate von willhaben.at und schreibt sie nach Excel.

Es gibt hier keine hartkodierten Beispieldaten: jede Zeile in der Ausgabe
stammt aus einem HTTP-Request an willhaben.at. Findet das Skript nichts,
schreibt es KEINE Datei, sondern meldet den Fehler.

Technik: willhaben ist eine Next.js-Anwendung. Jede Suchergebnisseite liefert
ihre Daten als JSON im Tag

    <script id="__NEXT_DATA__" type="application/json"> ... </script>

Dieses JSON wird direkt gelesen - schnell, ohne Browser-Automatisierung und
deutlich stabiler als das Parsen des gerenderten HTML.

Schnellstart
------------
    python willhaben_scraper.py --diagnose      # Verbindung + Feldnamen pruefen
    python willhaben_scraper.py --alle          # alle Seiten der Suche
    python willhaben_scraper.py --preis-von 200000 --preis-bis 300000
    python willhaben_scraper.py --watch 15      # alle 15 Minuten neu laden
"""

from __future__ import annotations

import argparse
import glob
import json
import math
import os
import random
import re
import sys
import time
from datetime import datetime
from typing import Any, Dict, Iterable, Iterator, List, Optional, Tuple

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Windows-Konsolen laufen oft unter cp1252 und wuerden an "Wohnflaeche (m2)"
# mit einem UnicodeEncodeError abstuerzen. Das verhindern wir hier.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass


# --------------------------------------------------------------------------- #
# Konfiguration
# --------------------------------------------------------------------------- #

BASE_URL = "https://www.willhaben.at/iad/immobilien/eigentumswohnung/wien"
OUTPUT_FILE = "immobilien_uebersicht.xlsx"
SITE_ROOT = "https://www.willhaben.at"
API_ROOT = "https://api.willhaben.at/restapi/v1/search/atz/seo"
ROWS_PER_PAGE = 25          # willhaben-Standard pro Suchseite
MAX_PAGES_SAFETY = 200      # Notbremse fuer --alle

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,application/xml;q=0.9,"
        "image/avif,image/webp,image/apng,*/*;q=0.8"
    ),
    "Accept-Language": "de-AT,de;q=0.9,en-US;q=0.8,en;q=0.7",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Sec-Fetch-User": "?1",
    "Connection": "keep-alive",
}

API_HEADERS = {
    **HEADERS,
    "Accept": "application/json",
    "x-wh-client": "api@willhaben.at;responsive_web;server;1.0.0;desktop",
    "Sec-Fetch-Dest": "empty",
    "Sec-Fetch-Mode": "cors",
    "Sec-Fetch-Site": "same-site",
}

# Attributnamen aus advertSummary.attributes.attribute[*].name.
# willhaben benennt Felder gelegentlich um, daher pro Spalte eine Aliasliste:
# der erste Treffer gewinnt, ein unbekannter Name ergibt eine leere Zelle
# statt eines Absturzes. Fehlt eine Spalte in der Ausgabe komplett, zeigt
# --diagnose die tatsaechlich gelieferten Namen an.
ATTR_ALIASES: Dict[str, List[str]] = {
    "title": ["HEADING", "TITLE", "HEADLINE"],
    "price_raw": [
        "PRICE", "ESTATE_PREIS/PREIS", "PRICE_FOR_DISPLAY_AMOUNT",
        "RENT/PER_MONTH_LETTINGS", "ESTATE_PRICE",
    ],
    "price_display": [
        "PRICE_FOR_DISPLAY", "PRICE/AMOUNT_DISPLAY",
        "RENT/PER_MONTH_LETTINGS_DISPLAY",
    ],
    "area": [
        "ESTATE_SIZE/LIVING_AREA", "ESTATE_SIZE", "ESTATE_SIZE/USEABLE_AREA",
        "LIVING_AREA", "ESTATE_SIZE_LIVING", "SURFACE_LIVING",
    ],
    "rooms": ["NUMBER_OF_ROOMS", "NO_OF_ROOMS", "ROOMS", "ESTATE_SIZE/ROOMS"],
    "postcode": ["POSTCODE", "ADDRESS/POSTCODE", "PLZ"],
    "city": ["LOCATION", "CITY", "ADDRESS/CITY"],
    "district": ["DISTRICT", "BEZIRK", "ADDRESS/DISTRICT"],
    "building_type": [
        "BUILDING_TYPE", "ESTATE_BUILDING_TYPE", "PROPERTY_TYPE_FOR_DISPLAY",
        "PROPERTY_TYPE", "ESTATE_TYPE",
    ],
    "condition": [
        "CONDITION", "BUILDING_CONDITION", "ESTATE_CONDITION",
        "STATE_OF_BUILDING", "ESTATE_STATE",
    ],
    "published": [
        "PUBLISHED_String", "PUBLISHED", "PUBLISHED_STRING",
        "CHANGED_DATE", "LAST_MODIFIED",
    ],
    "seo_url": ["SEO_URL", "SEOURL", "SEO_URL_PATH"],
    "seller": ["ORGNAME", "ORG_NAME", "SELLER_NAME"],
    "is_private": ["ISPRIVATE", "IS_PRIVATE"],
}

# Wiener Gemeindebezirke: aus der PLZ ableitbar, ohne Netzwerk und ohne
# Abhaengigkeit von willhabens DISTRICT-Attribut (das oft fehlt).
WIENER_BEZIRKE: Dict[str, str] = {
    "1010": "Innere Stadt", "1020": "Leopoldstadt", "1030": "Landstraße",
    "1040": "Wieden", "1050": "Margareten", "1060": "Mariahilf",
    "1070": "Neubau", "1080": "Josefstadt", "1090": "Alsergrund",
    "1100": "Favoriten", "1110": "Simmering", "1120": "Meidling",
    "1130": "Hietzing", "1140": "Penzing", "1150": "Rudolfsheim-Fünfhaus",
    "1160": "Ottakring", "1170": "Hernals", "1180": "Währing",
    "1190": "Döbling", "1200": "Brigittenau", "1210": "Floridsdorf",
    "1220": "Donaustadt", "1230": "Liesing",
}

COLUMNS = [
    "#", "Titel", "Bezirk", "PLZ/Ort", "Wohnfläche (m²)", "Zimmer",
    "Kaufpreis (€)", "Preis/m² (€)", "Bautyp", "Zustand",
    "Letzte Aktualisierung", "willhaben-Code", "Link",
]

COLUMN_WIDTHS = [5, 55, 20, 22, 15, 8, 15, 13, 16, 20, 20, 15, 60]


# --------------------------------------------------------------------------- #
# Parsing-Hilfen
# --------------------------------------------------------------------------- #


def to_number(value: Any) -> Optional[float]:
    """Wandelt willhaben-Zahlen in float um.

    Verarbeitet die oesterreichischen Formate aus dem Payload, z. B.
    "EUR 450.000,-", "1.234,56", "85,5 m2", "450000.0".
    Gibt None zurueck, wenn nichts Numerisches erkennbar ist.
    """
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)

    text = str(value).strip()
    if not text:
        return None

    cleaned = re.sub(r"[^\d,.\-]", "", text).strip("-")
    if not cleaned:
        return None

    has_dot, has_comma = "." in cleaned, "," in cleaned
    if has_dot and has_comma:
        # Das zuletzt stehende Trennzeichen ist das Dezimaltrennzeichen.
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif has_comma:
        cleaned = (
            cleaned.replace(",", "")
            if re.fullmatch(r"\d{1,3}(,\d{3})+", cleaned)
            else cleaned.replace(",", ".")
        )
    elif has_dot:
        # "450.000" ist Tausendertrennung, "450000.0" ist eine Dezimalzahl.
        if re.fullmatch(r"\d{1,3}(\.\d{3})+", cleaned):
            cleaned = cleaned.replace(".", "")

    cleaned = cleaned.rstrip(".")
    try:
        return float(cleaned)
    except ValueError:
        return None


def clean_text(value: Any) -> Optional[str]:
    """Entfernt HTML-Fragmente und normalisiert Whitespace."""
    if value is None:
        return None
    text = re.sub(r"<[^>]+>", " ", str(value))
    for entity, char in (
        ("&amp;", "&"), ("&nbsp;", " "), ("&quot;", '"'),
        ("&#39;", "'"), ("&lt;", "<"), ("&gt;", ">"), ("&euro;", "€"),
    ):
        text = text.replace(entity, char)
    text = re.sub(r"\s+", " ", text).strip()
    return text or None


def build_listing_url(seo_url: Optional[str], advert_id: Optional[str]) -> Optional[str]:
    """Baut aus SEO_URL (oder der reinen Inserats-ID) eine absolute URL."""
    if seo_url:
        seo = str(seo_url).strip()
        if seo.startswith("http"):
            return seo
        seo = seo.lstrip("/")
        if not seo.startswith("iad/"):
            seo = f"iad/{seo}"
        return f"{SITE_ROOT}/{seo}"
    if advert_id and str(advert_id).strip() not in ("", "0"):
        return f"{SITE_ROOT}/iad/object?adId={advert_id}"
    return None


def bezirk_from_postcode(postcode: Optional[str], fallback: Optional[str]) -> Optional[str]:
    """Wiener Bezirksnamen aus der PLZ, z. B. "1100" -> "10., Favoriten"."""
    if postcode:
        code = str(postcode).strip()
        name = WIENER_BEZIRKE.get(code)
        if name:
            return f"{int(code[1:3])}., {name}"
    return fallback


# --------------------------------------------------------------------------- #
# JSON-Traversierung
# --------------------------------------------------------------------------- #


def extract_next_data(html: str) -> Optional[dict]:
    """Holt das __NEXT_DATA__-JSON aus einer willhaben-HTML-Seite."""
    soup = BeautifulSoup(html, "html.parser")
    tag = soup.find("script", id="__NEXT_DATA__")
    if tag is None:
        match = re.search(
            r'<script[^>]+id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.DOTALL
        )
        raw = match.group(1) if match else None
    else:
        raw = tag.string or tag.get_text()

    if not raw:
        return None
    try:
        return json.loads(raw)
    except json.JSONDecodeError as exc:
        print(f"  ! __NEXT_DATA__ ist kein gueltiges JSON: {exc}", file=sys.stderr)
        return None


def _looks_like_advert(node: Any) -> bool:
    """True fuer ein dict mit willhabens attributes.attribute-Liste."""
    if not isinstance(node, dict):
        return False
    attributes = node.get("attributes")
    if isinstance(attributes, dict) and isinstance(attributes.get("attribute"), list):
        return True
    return isinstance(attributes, list) and any(
        isinstance(a, dict) and "name" in a and "values" in a for a in attributes
    )


def find_adverts(node: Any) -> Iterator[dict]:
    """Liefert rekursiv jedes inseratsfoermige dict aus dem JSON-Baum.

    willhaben hat die Inseratsliste innerhalb von __NEXT_DATA__ mehrfach
    verschoben (aktuell unter props.pageProps.searchResult.advertSummaryList
    .advertSummary). Die Suche nach der STRUKTUR statt nach einem festen
    Schluesselpfad ueberlebt solche Umbauten.
    """
    if isinstance(node, dict):
        if _looks_like_advert(node):
            yield node
            return
        for value in node.values():
            yield from find_adverts(value)
    elif isinstance(node, list):
        for item in node:
            yield from find_adverts(item)


def find_rows_found(node: Any) -> Optional[int]:
    """Sucht die Gesamttrefferzahl (rowsFound) im Payload."""
    if isinstance(node, dict):
        for key in ("rowsFound", "rowsFoundTotal", "totalCount"):
            value = node.get(key)
            if isinstance(value, int) and value >= 0:
                return value
        for value in node.values():
            found = find_rows_found(value)
            if found is not None:
                return found
    elif isinstance(node, list):
        for item in node:
            found = find_rows_found(item)
            if found is not None:
                return found
    return None


def attribute_map(advert: dict) -> Dict[str, Any]:
    """Flacht attributes.attribute zu {NAME: Wert} ab."""
    attributes = advert.get("attributes")
    if isinstance(attributes, dict):
        attributes = attributes.get("attribute")
    if not isinstance(attributes, list):
        return {}

    result: Dict[str, Any] = {}
    for attribute in attributes:
        if not isinstance(attribute, dict):
            continue
        name = attribute.get("name")
        if not name:
            continue
        values = attribute.get("values", attribute.get("value"))
        if isinstance(values, list):
            values = [str(v) for v in values if v is not None]
            result[name] = ", ".join(values) if values else None
        elif values is not None:
            result[name] = str(values)
    return result


def pick(attrs: Dict[str, Any], field: str) -> Optional[str]:
    """Erster nicht-leerer Wert unter den bekannten Aliassen eines Feldes."""
    for alias in ATTR_ALIASES.get(field, []):
        value = attrs.get(alias)
        if value not in (None, "", "null"):
            return value
    return None


# --------------------------------------------------------------------------- #
# Inserat -> Zeile
# --------------------------------------------------------------------------- #


def parse_advert(advert: dict) -> Optional[Dict[str, Any]]:
    """Bildet ein Inserat auf das Ausgabeschema ab.

    Liefert None fuer Eintraege ohne verwertbaren Inhalt (Werbeplaetze,
    Platzhalter). Jeder Feldzugriff ist defensiv: willhaben laesst Attribute
    haeufig weg, besonders PRICE ("Preis auf Anfrage") und NUMBER_OF_ROOMS.
    """
    try:
        attrs = attribute_map(advert)

        title = (
            clean_text(pick(attrs, "title"))
            or clean_text(advert.get("description"))
            or clean_text(advert.get("heading"))
        )
        advert_id = advert.get("id") or advert.get("adId") or attrs.get("AD_ID")
        advert_id = str(advert_id) if advert_id is not None else None

        seo_url = pick(attrs, "seo_url")
        url = build_listing_url(seo_url, advert_id)
        # Nur echte Inserate haben einen Titel oder eine echte SEO-URL.
        # Werbeplaetze haben beides nicht.
        if not title and not seo_url:
            return None

        price = to_number(pick(attrs, "price_raw"))
        price_display = clean_text(pick(attrs, "price_display"))
        if price is None and price_display:
            price = to_number(price_display)

        area = to_number(pick(attrs, "area"))
        rooms = to_number(pick(attrs, "rooms"))
        price_per_sqm = round(price / area) if price and area and area > 0 else None

        postcode = clean_text(pick(attrs, "postcode"))
        city = clean_text(pick(attrs, "city"))
        district = clean_text(pick(attrs, "district"))

        # "PLZ/Ort": "1100 Wien" statt willhabens "Wien, 10. Bezirk, Favoriten"
        if postcode and city:
            ort = city.split(",")[0].strip()
            plz_ort = f"{postcode} {ort}"
        else:
            plz_ort = postcode or city

        return {
            "Titel": title,
            "Bezirk": bezirk_from_postcode(postcode, district),
            "PLZ/Ort": plz_ort,
            "Wohnfläche (m²)": area,
            "Zimmer": rooms,
            "Kaufpreis (€)": price,
            "Preis/m² (€)": price_per_sqm,
            "Bautyp": clean_text(pick(attrs, "building_type")),
            "Zustand": clean_text(pick(attrs, "condition")),
            "Letzte Aktualisierung": clean_text(pick(attrs, "published")),
            "willhaben-Code": advert_id,
            "Link": url,
        }
    except Exception as exc:  # ein defektes Inserat darf den Lauf nicht killen
        print(f"  ! Inserat konnte nicht gelesen werden: {exc}", file=sys.stderr)
        return None


def matches_filters(row: Dict[str, Any], args: argparse.Namespace) -> bool:
    """Client-seitige Filter - unabhaengig von willhabens URL-Parametern."""
    price = row.get("Kaufpreis (€)")
    area = row.get("Wohnfläche (m²)")
    rooms = row.get("Zimmer")

    if args.preis_von is not None and (price is None or price < args.preis_von):
        return False
    if args.preis_bis is not None and (price is None or price > args.preis_bis):
        return False
    if args.flaeche_von is not None and (area is None or area < args.flaeche_von):
        return False
    if args.zimmer_von is not None and (rooms is None or rooms < args.zimmer_von):
        return False
    return True


# --------------------------------------------------------------------------- #
# Netzwerk
# --------------------------------------------------------------------------- #


def page_url(base_url: str, page: int, args: Optional[argparse.Namespace] = None) -> str:
    """Setzt page= und - falls angegeben - die Preisparameter in die URL."""
    from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse

    parts = urlparse(base_url)
    query = dict(parse_qsl(parts.query, keep_blank_values=True))
    query["page"] = str(page)
    if args is not None:
        if args.preis_von is not None:
            query["PRICE_FROM"] = str(int(args.preis_von))
        if args.preis_bis is not None:
            query["PRICE_TO"] = str(int(args.preis_bis))
    return urlunparse(parts._replace(query=urlencode(query)))


def api_url(base_url: str, page: int, rows: int) -> str:
    """Uebersetzt eine willhaben-Such-URL in ihr JSON-API-Gegenstueck."""
    from urllib.parse import parse_qsl, urlencode, urlparse

    parts = urlparse(base_url)
    path = parts.path.strip("/")
    if path.startswith("iad/"):
        path = path[len("iad/"):]
    query = dict(parse_qsl(parts.query, keep_blank_values=True))
    query.update({"page": str(page), "rows": str(rows)})
    return f"{API_ROOT}/{path}?{urlencode(query)}"


def fetch(
    session: requests.Session, url: str, headers: Dict[str, str],
    retries: int = 3, timeout: int = 30,
) -> Optional[requests.Response]:
    """GET mit exponentiellem Backoff. None, wenn alle Versuche scheitern."""
    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, headers=headers, timeout=timeout)
            if response.status_code == 200:
                return response
            if response.status_code in (403, 429):
                wait = 2 ** attempt + random.uniform(0, 1)
                print(f"  ! HTTP {response.status_code} (blockiert/gedrosselt), "
                      f"neuer Versuch in {wait:.1f}s", file=sys.stderr)
                time.sleep(wait)
                continue
            if 500 <= response.status_code < 600:
                time.sleep(2 ** attempt)
                continue
            print(f"  ! HTTP {response.status_code} bei {url}", file=sys.stderr)
            return None
        except requests.RequestException as exc:
            wait = 2 ** attempt
            print(f"  ! Anfrage fehlgeschlagen ({type(exc).__name__}: {exc}); "
                  f"Versuch {attempt}/{retries}, warte {wait}s", file=sys.stderr)
            if attempt < retries:
                time.sleep(wait)
    return None


def load_page(
    session: requests.Session, base_url: str, page: int,
    mode: str, rows: int, args: argparse.Namespace,
) -> Tuple[List[dict], Optional[int], Optional[str]]:
    """Laedt eine Ergebnisseite und liefert (Inserate, Gesamttreffer, URL)."""
    if mode == "api":
        url, headers = api_url(base_url, page, rows), API_HEADERS
    else:
        url, headers = page_url(base_url, page, args), HEADERS

    response = fetch(session, url, headers)
    if response is None:
        return [], None, url

    if mode == "api":
        try:
            payload = response.json()
        except ValueError:
            print("  ! API-Antwort war kein JSON", file=sys.stderr)
            return [], None, url
    else:
        payload = extract_next_data(response.text)
        if payload is None:
            print("  ! Kein __NEXT_DATA__ auf dieser Seite gefunden. "
                  "Bitte mit --diagnose pruefen.", file=sys.stderr)
            return [], None, url

    return list(find_adverts(payload)), find_rows_found(payload), url


# --------------------------------------------------------------------------- #
# Scrape-Ablauf
# --------------------------------------------------------------------------- #


def scrape(args: argparse.Namespace) -> List[Dict[str, Any]]:
    """Laeuft ueber die Ergebnisseiten und liefert geparste Zeilen."""
    session = requests.Session()
    collected: List[Dict[str, Any]] = []
    seen: set = set()
    gefiltert = 0

    page, total_pages = 1, args.pages if args.pages else MAX_PAGES_SAFETY
    while page <= total_pages:
        adverts, rows_found, url = load_page(
            session, args.url, page, args.mode, args.rows, args
        )
        print(f"[Seite {page}] {url}")

        # Bei --alle die noetige Seitenzahl aus der Trefferzahl ableiten.
        if args.pages == 0 and rows_found and page == 1:
            per_page = len(adverts) or ROWS_PER_PAGE
            total_pages = min(math.ceil(rows_found / per_page), MAX_PAGES_SAFETY)
            print(f"  -> {rows_found} Treffer gesamt, {total_pages} Seiten werden geladen")

        neu = 0
        for advert in adverts:
            row = parse_advert(advert)
            if row is None:
                continue
            key = row.get("willhaben-Code") or row.get("Link")
            if key in seen:
                continue
            seen.add(key)
            if not matches_filters(row, args):
                gefiltert += 1
                continue
            collected.append(row)
            neu += 1

        print(f"  -> {len(adverts)} Inserate gefunden, {neu} uebernommen")

        if not adverts:
            print("  -> keine weiteren Inserate, Ende der Pagination")
            break

        page += 1
        if page <= total_pages:
            time.sleep(args.delay + random.uniform(0, 0.8))

    if gefiltert:
        print(f"  ({gefiltert} Inserate durch Filter ausgeschlossen)")
    return collected


def scrape_fixture(pattern: str, args: argparse.Namespace) -> List[Dict[str, Any]]:
    """Parst lokal gespeicherte HTML-Seiten (Offline-Testpfad)."""
    collected: List[Dict[str, Any]] = []
    seen: set = set()
    files = sorted(glob.glob(pattern))
    if not files:
        print(f"! Keine Dateien passen zu {pattern!r}", file=sys.stderr)
        return collected

    for index, path in enumerate(files, start=1):
        with open(path, "r", encoding="utf-8") as handle:
            payload = extract_next_data(handle.read())
        adverts = list(find_adverts(payload)) if payload else []
        print(f"[Datei {index}/{len(files)}] {path}")

        neu = 0
        for advert in adverts:
            row = parse_advert(advert)
            if row is None:
                continue
            key = row.get("willhaben-Code") or row.get("Link")
            if key in seen:
                continue
            seen.add(key)
            if not matches_filters(row, args):
                continue
            collected.append(row)
            neu += 1
        print(f"  -> {len(adverts)} Inserate gefunden, {neu} uebernommen")
    return collected


# --------------------------------------------------------------------------- #
# Diagnose
# --------------------------------------------------------------------------- #


def diagnose(args: argparse.Namespace) -> int:
    """Prueft die Verbindung und zeigt die ECHTEN Attributnamen von willhaben.

    Das ist das Werkzeug fuer den Fall, dass Spalten leer bleiben: willhaben
    hat dann ein Attribut umbenannt. Der hier ausgegebene Name muss nur in
    ATTR_ALIASES ergaenzt werden.
    """
    print("=" * 70)
    print("DIAGNOSE")
    print("=" * 70)

    session = requests.Session()
    url = page_url(args.url, 1, args)
    print(f"1) Rufe ab: {url}")

    try:
        response = session.get(url, headers=HEADERS, timeout=30)
    except requests.RequestException as exc:
        print(f"   FEHLER: keine Verbindung ({type(exc).__name__}: {exc})")
        print("   -> Internetverbindung, Firewall oder Proxy pruefen.")
        return 1

    print(f"   HTTP {response.status_code}, {len(response.text):,} Zeichen empfangen")
    if response.status_code != 200:
        print("   -> willhaben hat die Anfrage abgelehnt (Bot-Schutz?).")
        return 1

    payload = extract_next_data(response.text)
    if payload is None:
        print("2) __NEXT_DATA__: NICHT GEFUNDEN")
        debug_html = "debug_seite.html"
        with open(debug_html, "w", encoding="utf-8") as handle:
            handle.write(response.text)
        print(f"   -> HTML gespeichert als {debug_html}")
        return 1

    print("2) __NEXT_DATA__: gefunden und als JSON geparst")
    with open("debug_next_data.json", "w", encoding="utf-8") as handle:
        json.dump(payload, handle, indent=1, ensure_ascii=False)
    print("   -> vollstaendiges JSON in debug_next_data.json gespeichert")

    rows_found = find_rows_found(payload)
    if rows_found is not None:
        print(f"   -> rowsFound (Treffer gesamt): {rows_found}")

    adverts = list(find_adverts(payload))
    print(f"3) Inserate im JSON gefunden: {len(adverts)}")
    if not adverts:
        print("   -> Die Struktur hat sich geaendert. debug_next_data.json pruefen.")
        return 1

    print("\n4) ECHTE Attributnamen des ersten Inserats")
    print("   (linke Spalte = willhaben-Name, rechts = Wert)")
    print("   " + "-" * 64)
    attrs = attribute_map(adverts[0])
    for name in sorted(attrs):
        value = str(attrs[name] or "")
        print(f"   {name:<34} {value[:60]}")

    print("\n5) Zuordnung auf die Excel-Spalten")
    print("   " + "-" * 64)
    for field, aliases in ATTR_ALIASES.items():
        hit = next((a for a in aliases if attrs.get(a) not in (None, "", "null")), None)
        status = f"OK  via '{hit}'" if hit else "FEHLT  -> Alias ergaenzen"
        print(f"   {field:<16} {status}")

    print("\n6) Ergebniszeile")
    print("   " + "-" * 64)
    row = parse_advert(adverts[0])
    for key, value in (row or {}).items():
        print(f"   {key:<24} {value}")

    print("\nDiagnose abgeschlossen. Fehlt oben ein Feld, den in Schritt 4")
    print("gezeigten Namen in ATTR_ALIASES eintragen.")
    return 0


# --------------------------------------------------------------------------- #
# Excel-Export
# --------------------------------------------------------------------------- #


def export_to_excel(rows: Iterable[Dict[str, Any]], output: str) -> pd.DataFrame:
    """Schreibt die Zeilen in eine formatierte Excel-Datei mit Links."""
    frame = pd.DataFrame(list(rows))
    for column in COLUMNS:
        if column not in frame.columns:
            frame[column] = None

    frame = frame.sort_values(
        by=["Kaufpreis (€)", "PLZ/Ort"], ascending=[True, True], na_position="last"
    ).reset_index(drop=True)
    frame["#"] = range(1, len(frame) + 1)
    frame = frame[COLUMNS]

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        frame.to_excel(writer, index=False, sheet_name="Immobilien")
        sheet = writer.sheets["Immobilien"]

        header_fill = PatternFill("solid", start_color="4472C4", end_color="4472C4")
        header_font = Font(bold=True, color="FFFFFF")
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", wrap_text=True)

        link_col = COLUMNS.index("Link") + 1
        for row_idx in range(2, len(frame) + 2):
            for col_idx in range(1, len(COLUMNS) + 1):
                cell = sheet.cell(row=row_idx, column=col_idx)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            link_cell = sheet.cell(row=row_idx, column=link_col)
            if link_cell.value:
                link_cell.hyperlink = link_cell.value
                link_cell.style = "Hyperlink"

        formats = {
            "Kaufpreis (€)": '#,##0 "€"',
            "Preis/m² (€)": '#,##0 "€"',
            "Wohnfläche (m²)": '#,##0.0',
            "Zimmer": "0.#",
        }
        for index, column in enumerate(COLUMNS, start=1):
            letter = get_column_letter(index)
            sheet.column_dimensions[letter].width = COLUMN_WIDTHS[index - 1]
            if column in formats:
                for cell in sheet[letter][1:]:
                    cell.number_format = formats[column]

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{len(frame) + 1}"

    return frame


def report(frame: pd.DataFrame, output: str) -> None:
    print("-" * 70)
    print(f"{len(frame)} Inserate exportiert nach: {os.path.abspath(output)}")
    mit_preis = frame["Kaufpreis (€)"].notna().sum()
    print(f"  mit Kaufpreis  : {mit_preis} von {len(frame)}")
    print(f"  mit Wohnfläche : {frame['Wohnfläche (m²)'].notna().sum()} von {len(frame)}")
    if mit_preis:
        print(f"  Preis Ø/min/max: {frame['Kaufpreis (€)'].mean():,.0f} / "
              f"{frame['Kaufpreis (€)'].min():,.0f} / "
              f"{frame['Kaufpreis (€)'].max():,.0f} €")
    if frame["Preis/m² (€)"].notna().any():
        print(f"  Ø Preis/m²     : {frame['Preis/m² (€)'].mean():,.0f} €")
    leer = [c for c in COLUMNS if c != "#" and frame[c].isna().all()]
    if leer:
        print(f"\n  HINWEIS: Diese Spalten sind komplett leer: {', '.join(leer)}")
        print("  willhaben hat die Felder vermutlich umbenannt.")
        print("  Bitte 'python willhaben_scraper.py --diagnose' ausfuehren.")
    print("-" * 70)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Scrapt Immobilieninserate von willhaben.at nach Excel.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""Beispiele:
  python willhaben_scraper.py --diagnose
  python willhaben_scraper.py --alle
  python willhaben_scraper.py --preis-von 200000 --preis-bis 300000 --alle
  python willhaben_scraper.py --url "https://www.willhaben.at/iad/immobilien/mietwohnungen/wien"
  python willhaben_scraper.py --watch 15
""",
    )
    parser.add_argument("--url", default=BASE_URL, help="willhaben-Such-URL")
    parser.add_argument("--pages", type=int, default=3,
                        help="Anzahl Seiten (0 = alle; Standard: 3)")
    parser.add_argument("--alle", action="store_true",
                        help="alle Seiten laden (entspricht --pages 0)")
    parser.add_argument("--output", default=OUTPUT_FILE, help="Ziel-Datei (.xlsx)")
    parser.add_argument("--mode", choices=("html", "api"), default="html",
                        help="html = __NEXT_DATA__ (Standard), api = api.willhaben.at")
    parser.add_argument("--rows", type=int, default=100,
                        help="Treffer pro Seite (nur im api-Modus)")
    parser.add_argument("--delay", type=float, default=2.0,
                        help="Sekunden Pause zwischen den Seiten")
    parser.add_argument("--preis-von", type=float, dest="preis_von", help="Mindestpreis")
    parser.add_argument("--preis-bis", type=float, dest="preis_bis", help="Hoechstpreis")
    parser.add_argument("--flaeche-von", type=float, dest="flaeche_von",
                        help="Mindest-Wohnfläche in m²")
    parser.add_argument("--zimmer-von", type=float, dest="zimmer_von",
                        help="Mindestanzahl Zimmer")
    parser.add_argument("--watch", type=int, metavar="MINUTEN",
                        help="alle N Minuten erneut laden und neue Inserate melden")
    parser.add_argument("--diagnose", action="store_true",
                        help="Verbindung testen und echte Feldnamen anzeigen")
    parser.add_argument("--fixture", help="Glob lokaler HTML-Dateien (offline)")

    args = parser.parse_args(argv)
    if args.alle:
        args.pages = 0
    return args


def run_once(args: argparse.Namespace) -> Optional[pd.DataFrame]:
    if args.fixture:
        print(f"Quelle : lokale Dateien {args.fixture}")
        rows = scrape_fixture(args.fixture, args)
    else:
        print(f"Quelle : {args.url}")
        umfang = "alle Seiten" if args.pages == 0 else f"{args.pages} Seiten"
        print(f"Modus  : {args.mode}, {umfang}")
        rows = scrape(args)

    if not rows:
        print("\nKeine Inserate gefunden - es wurde KEINE Datei geschrieben.",
              file=sys.stderr)
        print("Bitte 'python willhaben_scraper.py --diagnose' ausfuehren.",
              file=sys.stderr)
        return None

    frame = export_to_excel(rows, args.output)
    report(frame, args.output)
    return frame


def main(argv: Optional[List[str]] = None) -> int:
    args = parse_args(argv)

    print("=" * 70)
    print(f"Willhaben Immobilien-Scraper  |  {datetime.now():%d.%m.%Y %H:%M}")
    print("=" * 70)

    if args.diagnose:
        return diagnose(args)

    if not args.watch:
        return 0 if run_once(args) is not None else 1

    # Watch-Modus: wiederholt laden und neue Inserate melden.
    bekannt: set = set()
    lauf = 0
    try:
        while True:
            lauf += 1
            print(f"\n### Lauf {lauf} - {datetime.now():%d.%m.%Y %H:%M:%S}")
            frame = run_once(args)
            if frame is not None:
                codes = set(frame["willhaben-Code"].dropna())
                neu = codes - bekannt if lauf > 1 else set()
                if lauf > 1:
                    print(f"\n>>> {len(neu)} NEUE Inserate seit dem letzten Lauf")
                    for code in neu:
                        treffer = frame[frame["willhaben-Code"] == code].iloc[0]
                        print(f"    - {treffer['Titel']} | "
                              f"{treffer['Kaufpreis (€)']} € | {treffer['Link']}")
                bekannt |= codes
            print(f"\nNaechster Lauf in {args.watch} Minuten (Abbruch mit Strg+C)")
            time.sleep(args.watch * 60)
    except KeyboardInterrupt:
        print("\nWatch-Modus beendet.")
        return 0


if __name__ == "__main__":
    sys.exit(main())
