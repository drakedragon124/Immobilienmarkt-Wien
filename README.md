# Immobilienmarkt Wien — Willhaben Scraper

Scrapes real estate listings from [willhaben.at](https://www.willhaben.at) and
exports them to a formatted Excel workbook (`immobilien_uebersicht.xlsx`).

No Selenium, no Playwright. Willhaben is a Next.js app, so every search result
page carries its listing data as JSON inside
`<script id="__NEXT_DATA__" type="application/json">`. The scraper reads that
JSON directly — fast, and resilient against UI/markup changes.

## Install

```bash
pip install -r requirements.txt
```

## Usage

```bash
python willhaben_scraper.py                    # 3 pages of the default Vienna search
python willhaben_scraper.py --pages 5
python willhaben_scraper.py --url "https://www.willhaben.at/iad/immobilien/mietwohnungen/wien"
python willhaben_scraper.py --mode api         # use api.willhaben.at instead of HTML
python willhaben_scraper.py --output ergebnis.xlsx
```

| Flag | Default | Description |
| --- | --- | --- |
| `--url` | Vienna *Eigentumswohnung* search | Any willhaben real estate search URL |
| `--pages` | `3` | Number of result pages to walk (`?page=N`) |
| `--output` | `immobilien_uebersicht.xlsx` | Output workbook |
| `--mode` | `html` | `html` = `__NEXT_DATA__`, `api` = `api.willhaben.at` JSON |
| `--rows` | `100` | Results per page (api mode only) |
| `--delay` | `2.0` | Seconds between page requests |
| `--fixture` | — | Glob of saved HTML pages; parses them offline instead of hitting the network |

## Exported columns

Titel · Preis (EUR) · Preis (Anzeige) · Wohnfläche (m²) · Preis pro m² (EUR) ·
Zimmer · PLZ · Ort / Bezirk · Bundesland · Adresse · Immobilientyp · Stockwerk ·
Anbieter · Anbietertyp · Veröffentlicht · Inserat-ID · URL

`Preis pro m²` is derived; the rest is mapped straight from the payload.
The sheet ships with bold headers, a frozen header row, auto-filter, sized
columns and €/m² number formats.

## How it works

1. **Fetch** the search page with a realistic browser `User-Agent` (avoids 403),
   retrying with exponential backoff on `403`/`429`/`5xx`/network errors.
2. **Extract** the `__NEXT_DATA__` script tag via BeautifulSoup, with a regex
   fallback if the markup shifts.
3. **Locate the listings by shape, not by key path.** `find_adverts()` walks the
   JSON tree for any dict carrying an `attributes.attribute` list. Willhaben has
   relocated the listing array inside `__NEXT_DATA__` more than once (currently
   `props.pageProps.searchResult.advertSummaryList.advertSummary`); shape-based
   traversal survives those moves.
4. **Map** each advert's `{name, values[]}` attributes onto the row schema. Every
   field has a list of aliases (e.g. `ESTATE_SIZE/LIVING_AREA`, `ESTATE_SIZE`,
   `LIVING_AREA`) and the first hit wins, so renamed attributes degrade to a
   blank cell instead of breaking the run.
5. **Paginate**, deduplicating by advert ID, pausing between requests, and
   stopping early when a page yields no listings.
6. **Export** via pandas/openpyxl, sorted by PLZ then price.

Austrian number formats (`€ 450.000,-`, `85,5 m²`) are normalised to floats, so
prices and areas are real numbers in Excel and sort/filter correctly. Listings
without a price ("Preis auf Anfrage") are kept with an empty price cell rather
than dropped.

## Tests

```bash
python tests/test_scraper.py     # 29 unit + end-to-end tests, no network needed
```

The tests run against `tests/fixtures/*.html` — saved pages whose
`__NEXT_DATA__` mirrors the real payload structure, including the awkward cases:
display-only prices, "Preis auf Anfrage" listings, legacy attribute aliases,
half-room counts, duplicates across pages and non-listing ad slots.
Regenerate them with `python tests/make_fixtures.py`.

To test against a real page, save it and parse it offline:

```bash
curl -A "Mozilla/5.0" "https://www.willhaben.at/iad/immobilien/eigentumswohnung/wien" > page.html
python willhaben_scraper.py --fixture "page.html"
```

## Note on rate limiting

Default settings (3 pages, 2 s + jitter between requests) are deliberately
gentle. Raise `--delay` before raising `--pages`.
