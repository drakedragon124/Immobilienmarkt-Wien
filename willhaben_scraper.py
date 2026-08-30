#!/usr/bin/env python3
"""
Willhaben Immobilien Scraper
============================

Scrapes real estate listings from willhaben.at and exports them to an Excel
workbook (``immobilien_uebersicht.xlsx``).

The scraper does **not** use a headless browser. Willhaben is a Next.js
application, so every search result page ships its data as JSON inside

    <script id="__NEXT_DATA__" type="application/json"> ... </script>

We read that JSON directly, which is both fast and far more stable than
scraping the rendered DOM. As a fallback the scraper can also talk to
willhaben's internal search API (``api.willhaben.at``), which returns the very
same ``advertSummary`` payload without any HTML around it.

Usage
-----
    python willhaben_scraper.py                          # 3 pages, default URL
    python willhaben_scraper.py --pages 5
    python willhaben_scraper.py --url "<any willhaben search url>"
    python willhaben_scraper.py --mode api               # use api.willhaben.at
    python willhaben_scraper.py --fixture "tests/fixtures/*.html"   # offline
"""

from __future__ import annotations

import argparse
import glob
import json
import random
import re
import sys
import time
from typing import Any, Dict, Iterable, Iterator, List, Optional

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Font

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #

BASE_URL = "https://www.willhaben.at/iad/immobilien/eigentumswohnung/wien"
OUTPUT_FILE = "immobilien_uebersicht.xlsx"
DEFAULT_PAGES = 3
SITE_ROOT = "https://www.willhaben.at"
API_ROOT = "https://api.willhaben.at/restapi/v1/search/atz/seo"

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
    "Accept-Encoding": "gzip, deflate, br",
    "Cache-Control": "no-cache",
    "Pragma": "no-cache",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Sec-Fetch-User": "?1",
    "Connection": "keep-alive",
}

# willhaben's own SPA sends this header to its JSON API.
API_HEADERS = {
    **HEADERS,
    "Accept": "application/json",
    "x-wh-client": (
        "api@willhaben.at;responsive_web;server;1.0.0;desktop"
    ),
    "Sec-Fetch-Dest": "empty",
    "Sec-Fetch-Mode": "cors",
    "Sec-Fetch-Site": "same-site",
}

# Attribute names as they appear in advertSummary.attributes.attribute[*].name.
# willhaben renames these occasionally, so every field carries a list of
# aliases and the first one that yields a value wins.
ATTR_ALIASES: Dict[str, List[str]] = {
    "title": ["HEADING", "TITLE", "HEADLINE"],
    "description": ["BODY_DYN", "DESCRIPTION", "TEASER"],
    "price_raw": [
        "PRICE",
        "ESTATE_PREIS/PREIS",
        "RENT/PER_MONTH_LETTINGS",
        "PRICE_FOR_DISPLAY_AMOUNT",
    ],
    "price_display": [
        "PRICE_FOR_DISPLAY",
        "PRICE/AMOUNT_DISPLAY",
        "RENT/PER_MONTH_LETTINGS_DISPLAY",
    ],
    "area": [
        "ESTATE_SIZE/LIVING_AREA",
        "ESTATE_SIZE",
        "ESTATE_SIZE/USEABLE_AREA",
        "LIVING_AREA",
        "ESTATE_SIZE_LIVING",
    ],
    "rooms": ["NUMBER_OF_ROOMS", "NO_OF_ROOMS", "ROOMS", "ESTATE_SIZE/ROOMS"],
    "postcode": ["POSTCODE", "ADDRESS/POSTCODE", "PLZ"],
    "city": ["LOCATION", "CITY", "ADDRESS/CITY"],
    "district": ["DISTRICT", "BEZIRK", "ADDRESS/DISTRICT"],
    "state": ["STATE", "FEDERAL_STATE", "BUNDESLAND"],
    "address": ["ADDRESS", "STREET", "ADDRESS/STREET"],
    "property_type": [
        "PROPERTY_TYPE_FOR_DISPLAY",
        "PROPERTY_TYPE",
        "ESTATE_TYPE",
    ],
    "seller": ["ORGNAME", "ORG_NAME", "SELLER_NAME"],
    "is_private": ["ISPRIVATE", "IS_PRIVATE"],
    "published": ["PUBLISHED_String", "PUBLISHED", "PUBLISHED_STRING"],
    "seo_url": ["SEO_URL", "SEOURL", "SEO_URL_PATH"],
    "coordinates": ["COORDINATES", "COORDS", "LOCATION_COORDINATES"],
    "floor": ["FLOOR", "ESTATE_SIZE/FLOOR"],
}

# Column order of the exported workbook.
COLUMNS = [
    "Titel",
    "Preis (EUR)",
    "Preis (Anzeige)",
    "Wohnfläche (m²)",
    "Preis pro m² (EUR)",
    "Zimmer",
    "PLZ",
    "Ort / Bezirk",
    "Bundesland",
    "Adresse",
    "Immobilientyp",
    "Stockwerk",
    "Anbieter",
    "Anbietertyp",
    "Veröffentlicht",
    "Inserat-ID",
    "URL",
]


# --------------------------------------------------------------------------- #
# Small parsing helpers
# --------------------------------------------------------------------------- #


def to_number(value: Any) -> Optional[float]:
    """Parse a willhaben number string into a float.

    Handles the Austrian formats that show up in the payload, e.g.
    ``"€ 450.000,-"``, ``"1.234,56"``, ``"85,5 m²"``, ``"450000.0"``.
    Returns ``None`` when nothing numeric can be recovered.
    """
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)

    text = str(value).strip()
    if not text:
        return None

    # Keep digits and separators only ("€ 450.000,-" -> "450.000,").
    cleaned = re.sub(r"[^\d,.\-]", "", text).strip("-")
    if not cleaned:
        return None

    has_dot, has_comma = "." in cleaned, "," in cleaned
    if has_dot and has_comma:
        # Whichever separator comes last is the decimal separator.
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif has_comma:
        # "450.000,-" already lost its dots above; "85,5" is a decimal, while
        # "1,234,567" would be thousands grouping.
        cleaned = (
            cleaned.replace(",", "")
            if re.fullmatch(r"\d{1,3}(,\d{3})+", cleaned)
            else cleaned.replace(",", ".")
        )
    elif has_dot:
        # "450.000" is thousands grouping, "450000.0" is a decimal.
        if re.fullmatch(r"\d{1,3}(\.\d{3})+", cleaned):
            cleaned = cleaned.replace(".", "")

    cleaned = cleaned.rstrip(".")
    try:
        return float(cleaned)
    except ValueError:
        return None


def clean_text(value: Any) -> Optional[str]:
    """Strip HTML fragments and collapse whitespace."""
    if value is None:
        return None
    text = re.sub(r"<[^>]+>", " ", str(value))
    text = (
        text.replace("&amp;", "&")
        .replace("&nbsp;", " ")
        .replace("&quot;", '"')
        .replace("&#39;", "'")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
    )
    text = re.sub(r"\s+", " ", text).strip()
    return text or None


def build_listing_url(seo_url: Optional[str], advert_id: Optional[str]) -> Optional[str]:
    """Turn a SEO_URL attribute (or bare advert id) into an absolute URL."""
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


# --------------------------------------------------------------------------- #
# JSON traversal
# --------------------------------------------------------------------------- #


def extract_next_data(html: str) -> Optional[dict]:
    """Pull the ``__NEXT_DATA__`` JSON blob out of a willhaben HTML page."""
    soup = BeautifulSoup(html, "html.parser")
    tag = soup.find("script", id="__NEXT_DATA__")
    if tag is None:
        # Fall back to a regex in case the markup shifts (e.g. attribute order).
        match = re.search(
            r'<script[^>]+id="__NEXT_DATA__"[^>]*>(.*?)</script>',
            html,
            re.DOTALL,
        )
        raw = match.group(1) if match else None
    else:
        raw = tag.string or tag.get_text()

    if not raw:
        return None
    try:
        return json.loads(raw)
    except json.JSONDecodeError as exc:
        print(f"  ! __NEXT_DATA__ is not valid JSON: {exc}", file=sys.stderr)
        return None


def _looks_like_advert(node: Any) -> bool:
    """True for a dict that carries a willhaben ``attributes.attribute`` list."""
    if not isinstance(node, dict):
        return False
    attributes = node.get("attributes")
    if isinstance(attributes, dict) and isinstance(
        attributes.get("attribute"), list
    ):
        return True
    # Some payload versions inline the attribute list directly.
    return isinstance(attributes, list) and any(
        isinstance(a, dict) and "name" in a and "values" in a for a in attributes
    )


def find_adverts(node: Any) -> Iterator[dict]:
    """Recursively yield every advert-shaped dict in the parsed JSON tree.

    Willhaben has moved the listings around inside ``__NEXT_DATA__`` several
    times (``props.pageProps.searchResult.advertSummaryList.advertSummary`` is
    the usual home). Walking the tree by *shape* instead of by a fixed key path
    keeps the scraper working across those reshuffles.
    """
    if isinstance(node, dict):
        if _looks_like_advert(node):
            yield node
            return  # adverts do not nest inside one another
        for value in node.values():
            yield from find_adverts(value)
    elif isinstance(node, list):
        for item in node:
            yield from find_adverts(item)


def attribute_map(advert: dict) -> Dict[str, Any]:
    """Flatten ``attributes.attribute`` into ``{NAME: value}``.

    Each attribute looks like ``{"name": "PRICE", "values": ["450000.0"]}``.
    Multi-value attributes are joined with ``", "``.
    """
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
    """Return the first non-empty value among a field's known aliases."""
    for alias in ATTR_ALIASES.get(field, []):
        value = attrs.get(alias)
        if value not in (None, "", "null"):
            return value
    return None


# --------------------------------------------------------------------------- #
# Advert -> row
# --------------------------------------------------------------------------- #


def parse_advert(advert: dict) -> Optional[Dict[str, Any]]:
    """Map one advert dict onto the exported row schema.

    Returns ``None`` for entries that carry no usable content (ad slots,
    placeholders). Every field access is defensive: willhaben omits attributes
    freely, especially ``PRICE`` ("Preis auf Anfrage") and ``NUMBER_OF_ROOMS``.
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
        # An entry is only a real listing if it has a title or a genuine SEO
        # URL. Ad slots and placeholders carry neither -- the id-derived
        # fallback URL above must not keep them alive.
        if not title and not seo_url:
            return None

        price = to_number(pick(attrs, "price_raw"))
        price_display = clean_text(pick(attrs, "price_display"))
        if price is None and price_display:
            price = to_number(price_display)

        area = to_number(pick(attrs, "area"))
        rooms = to_number(pick(attrs, "rooms"))

        price_per_sqm = (
            round(price / area, 2) if price and area and area > 0 else None
        )

        postcode = clean_text(pick(attrs, "postcode"))
        city = clean_text(pick(attrs, "city"))
        district = clean_text(pick(attrs, "district"))
        # "Ort / Bezirk": prefer the city, append the district when it adds info.
        location_parts = [p for p in (city, district) if p]
        if len(location_parts) == 2 and district and city and district in city:
            location_parts = [city]
        location = " – ".join(dict.fromkeys(location_parts)) or None

        is_private = pick(attrs, "is_private")
        if is_private is not None:
            seller_type = (
                "Privat" if str(is_private).lower() in ("1", "true", "yes") else "Gewerblich"
            )
        else:
            seller_type = None

        return {
            "Titel": title,
            "Preis (EUR)": price,
            "Preis (Anzeige)": price_display,
            "Wohnfläche (m²)": area,
            "Preis pro m² (EUR)": price_per_sqm,
            "Zimmer": rooms,
            "PLZ": postcode,
            "Ort / Bezirk": location,
            "Bundesland": clean_text(pick(attrs, "state")),
            "Adresse": clean_text(pick(attrs, "address")),
            "Immobilientyp": clean_text(pick(attrs, "property_type")),
            "Stockwerk": clean_text(pick(attrs, "floor")),
            "Anbieter": clean_text(pick(attrs, "seller")),
            "Anbietertyp": seller_type,
            "Veröffentlicht": clean_text(pick(attrs, "published")),
            "Inserat-ID": advert_id,
            "URL": url,
        }
    except Exception as exc:  # never let one bad advert kill the run
        print(f"  ! could not parse advert: {exc}", file=sys.stderr)
        return None


# --------------------------------------------------------------------------- #
# Fetching
# --------------------------------------------------------------------------- #


def page_url(base_url: str, page: int, rows: Optional[int] = None) -> str:
    """Add/replace the ``page`` (and optional ``rows``) query parameter."""
    from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse

    parts = urlparse(base_url)
    query = dict(parse_qsl(parts.query, keep_blank_values=True))
    query["page"] = str(page)
    if rows:
        query["rows"] = str(rows)
    return urlunparse(parts._replace(query=urlencode(query)))


def api_url(base_url: str, page: int, rows: int) -> str:
    """Translate a willhaben SEO search URL into its JSON API equivalent."""
    from urllib.parse import parse_qsl, urlencode, urlparse

    parts = urlparse(base_url)
    path = parts.path.strip("/")
    if path.startswith("iad/"):
        path = path[len("iad/") :]
    query = dict(parse_qsl(parts.query, keep_blank_values=True))
    query.update({"page": str(page), "rows": str(rows)})
    return f"{API_ROOT}/{path}?{urlencode(query)}"


def fetch(
    session: requests.Session,
    url: str,
    headers: Dict[str, str],
    retries: int = 3,
    timeout: int = 30,
) -> Optional[requests.Response]:
    """GET with exponential backoff. Returns ``None`` when all attempts fail."""
    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, headers=headers, timeout=timeout)
            if response.status_code == 200:
                return response
            if response.status_code in (403, 429):
                wait = 2**attempt + random.uniform(0, 1)
                print(
                    f"  ! HTTP {response.status_code} (rate limited/blocked), "
                    f"retrying in {wait:.1f}s",
                    file=sys.stderr,
                )
                time.sleep(wait)
                continue
            if 500 <= response.status_code < 600:
                time.sleep(2**attempt)
                continue
            print(f"  ! HTTP {response.status_code} for {url}", file=sys.stderr)
            return None
        except requests.RequestException as exc:
            wait = 2**attempt
            print(
                f"  ! request failed ({type(exc).__name__}: {exc}); "
                f"retry {attempt}/{retries} in {wait}s",
                file=sys.stderr,
            )
            if attempt < retries:
                time.sleep(wait)
    return None


def adverts_from_html(html: str) -> List[dict]:
    data = extract_next_data(html)
    if data is None:
        print("  ! no __NEXT_DATA__ found on this page", file=sys.stderr)
        return []
    return list(find_adverts(data))


# --------------------------------------------------------------------------- #
# Scrape drivers
# --------------------------------------------------------------------------- #


def scrape(
    base_url: str,
    pages: int,
    mode: str = "html",
    rows: int = 100,
    delay: float = 2.0,
) -> List[Dict[str, Any]]:
    """Scrape ``pages`` result pages and return parsed rows (deduplicated)."""
    session = requests.Session()
    collected: List[Dict[str, Any]] = []
    seen_ids: set = set()

    for page in range(1, pages + 1):
        if mode == "api":
            url = api_url(base_url, page, rows)
            headers = API_HEADERS
        else:
            url = page_url(base_url, page)
            headers = HEADERS

        print(f"[Seite {page}/{pages}] {url}")
        response = fetch(session, url, headers)
        if response is None:
            print(f"  ! page {page} could not be fetched, skipping", file=sys.stderr)
            continue

        if mode == "api":
            try:
                adverts = list(find_adverts(response.json()))
            except ValueError:
                print("  ! API response was not JSON", file=sys.stderr)
                adverts = []
        else:
            adverts = adverts_from_html(response.text)

        rows_added = 0
        for advert in adverts:
            row = parse_advert(advert)
            if row is None:
                continue
            key = row.get("Inserat-ID") or row.get("URL")
            if key in seen_ids:
                continue
            seen_ids.add(key)
            collected.append(row)
            rows_added += 1

        print(f"  -> {len(adverts)} Inserate gefunden, {rows_added} neu übernommen")

        if not adverts:
            print("  -> keine weiteren Inserate, Abbruch der Pagination")
            break

        if page < pages:
            time.sleep(delay + random.uniform(0, 0.8))  # be polite

    return collected


def scrape_fixture(pattern: str) -> List[Dict[str, Any]]:
    """Parse locally saved willhaben HTML pages (offline test path)."""
    collected: List[Dict[str, Any]] = []
    seen_ids: set = set()
    files = sorted(glob.glob(pattern))
    if not files:
        print(f"! no fixture files matched {pattern!r}", file=sys.stderr)
        return collected

    for index, path in enumerate(files, start=1):
        print(f"[Fixture {index}/{len(files)}] {path}")
        with open(path, "r", encoding="utf-8") as handle:
            adverts = adverts_from_html(handle.read())
        rows_added = 0
        for advert in adverts:
            row = parse_advert(advert)
            if row is None:
                continue
            key = row.get("Inserat-ID") or row.get("URL")
            if key in seen_ids:
                continue
            seen_ids.add(key)
            collected.append(row)
            rows_added += 1
        print(f"  -> {len(adverts)} Inserate gefunden, {rows_added} neu übernommen")
    return collected


# --------------------------------------------------------------------------- #
# Excel export
# --------------------------------------------------------------------------- #


def export_to_excel(rows: Iterable[Dict[str, Any]], output: str) -> pd.DataFrame:
    """Write the rows into a formatted single-sheet workbook."""
    frame = pd.DataFrame(list(rows))
    if frame.empty:
        frame = pd.DataFrame(columns=COLUMNS)
    else:
        for column in COLUMNS:
            if column not in frame.columns:
                frame[column] = None
        frame = frame[COLUMNS]
        frame = frame.sort_values(
            by=["PLZ", "Preis (EUR)"], ascending=[True, True], na_position="last"
        ).reset_index(drop=True)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        frame.to_excel(writer, index=False, sheet_name="Immobilien")
        sheet = writer.sheets["Immobilien"]

        widths = {
            "Titel": 60,
            "Preis (EUR)": 14,
            "Preis (Anzeige)": 16,
            "Wohnfläche (m²)": 15,
            "Preis pro m² (EUR)": 18,
            "Zimmer": 8,
            "PLZ": 8,
            "Ort / Bezirk": 26,
            "Bundesland": 14,
            "Adresse": 30,
            "Immobilientyp": 20,
            "Stockwerk": 11,
            "Anbieter": 30,
            "Anbietertyp": 13,
            "Veröffentlicht": 22,
            "Inserat-ID": 14,
            "URL": 60,
        }
        for index, column in enumerate(frame.columns, start=1):
            letter = sheet.cell(row=1, column=index).column_letter
            sheet.column_dimensions[letter].width = widths.get(column, 18)

            number_format = None
            if column in ("Preis (EUR)", "Preis pro m² (EUR)"):
                number_format = '#,##0.00 "€"'
            elif column == "Wohnfläche (m²)":
                number_format = '#,##0.0 "m²"'
            elif column == "Zimmer":
                number_format = "0.#"
            if number_format:
                for cell in sheet[letter][1:]:
                    cell.number_format = number_format

        header_font = Font(bold=True)
        for cell in sheet[1]:
            cell.font = header_font
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

    return frame


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Scrape willhaben.at real estate listings into an Excel file."
    )
    parser.add_argument("--url", default=BASE_URL, help="willhaben search URL")
    parser.add_argument(
        "--pages", type=int, default=DEFAULT_PAGES, help="number of pages (default: 3)"
    )
    parser.add_argument("--output", default=OUTPUT_FILE, help="output .xlsx path")
    parser.add_argument(
        "--mode",
        choices=("html", "api"),
        default="html",
        help="html = __NEXT_DATA__ (default), api = api.willhaben.at JSON",
    )
    parser.add_argument(
        "--rows", type=int, default=100, help="results per page in api mode"
    )
    parser.add_argument(
        "--delay", type=float, default=2.0, help="seconds to wait between pages"
    )
    parser.add_argument(
        "--fixture",
        help="glob of locally saved HTML pages; parses them instead of the network",
    )
    return parser.parse_args(argv)


def main(argv: Optional[List[str]] = None) -> int:
    args = parse_args(argv)

    print("=" * 72)
    print("Willhaben Immobilien Scraper")
    print("=" * 72)

    if args.fixture:
        print(f"Quelle : Fixtures {args.fixture}")
        rows = scrape_fixture(args.fixture)
    else:
        print(f"Quelle : {args.url}")
        print(f"Modus  : {args.mode}   Seiten: {args.pages}")
        rows = scrape(args.url, args.pages, args.mode, args.rows, args.delay)

    if not rows:
        print(
            "\nKeine Inserate gefunden – es wurde keine Datei geschrieben.",
            file=sys.stderr,
        )
        return 1

    frame = export_to_excel(rows, args.output)

    print("-" * 72)
    print(f"{len(frame)} Inserate exportiert nach: {args.output}")
    with_price = frame["Preis (EUR)"].notna().sum()
    with_area = frame["Wohnfläche (m²)"].notna().sum()
    print(f"  davon mit Preis      : {with_price}")
    print(f"  davon mit Wohnfläche : {with_area}")
    if with_price:
        print(f"  Preis  Ø / min / max : "
              f"{frame['Preis (EUR)'].mean():,.0f} / "
              f"{frame['Preis (EUR)'].min():,.0f} / "
              f"{frame['Preis (EUR)'].max():,.0f} EUR")
    print("-" * 72)
    return 0


if __name__ == "__main__":
    sys.exit(main())
