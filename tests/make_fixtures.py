"""Generate offline fixtures that mirror willhaben's __NEXT_DATA__ payload.

The nesting (props.pageProps.searchResult.advertSummaryList.advertSummary),
the attributes.attribute[{name, values[]}] shape and the Austrian number
formats are modelled on the real response so the parser is exercised on the
same structure it meets in production.
"""
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "fixtures")


def advert(ad_id, attrs, description=None):
    return {
        "id": ad_id,
        "verticalId": 5,
        "adTypeId": 0,
        "description": description,
        "attributes": {
            "attribute": [
                {"name": name, "values": values if isinstance(values, list) else [values]}
                for name, values in attrs.items()
            ]
        },
    }


PAGE1 = [
    advert("1234567890", {
        "HEADING": "Sonnige 3-Zimmer-Altbauwohnung mit Balkon",
        "BODY_DYN": "<p>Wunderschöne <b>Altbauwohnung</b> im 7. Bezirk.</p>",
        "PRICE": "450000.0",
        "PRICE_FOR_DISPLAY": "€ 450.000,-",
        "ESTATE_SIZE/LIVING_AREA": "85.5",
        "NUMBER_OF_ROOMS": "3",
        "POSTCODE": "1070",
        "LOCATION": "Wien, 07. Bezirk, Neubau",
        "DISTRICT": "Neubau",
        "STATE": "Wien",
        "ADDRESS": "Lerchenfelder Straße 12",
        "PROPERTY_TYPE_FOR_DISPLAY": "Eigentumswohnung",
        "BUILDING_TYPE": "Altbau",
        "CONDITION": "Sehr gut/gut",
        "FLOOR": "3",
        "ORGNAME": "Musterimmobilien GmbH",
        "ISPRIVATE": "0",
        "PUBLISHED_String": "28.08.2026 09:14",
        "SEO_URL": "immobilien/eigentumswohnung/wien/wien-1070-neubau/sonnige-3-zimmer-altbauwohnung-1234567890/",
        "COORDINATES": "48.2033,16.3448",
    }),
    # Price only as a display string (no numeric PRICE attribute).
    advert("1234567891", {
        "HEADING": "Moderne 2-Zimmer-Neubauwohnung, Erstbezug",
        "PRICE_FOR_DISPLAY": "€ 329.900,-",
        "ESTATE_SIZE": "54,20",
        "NUMBER_OF_ROOMS": "2",
        "POSTCODE": "1100",
        "LOCATION": "Wien, 10. Bezirk, Favoriten",
        "STATE": "Wien",
        "PROPERTY_TYPE_FOR_DISPLAY": "Eigentumswohnung",
        "BUILDING_TYPE": "Neubau",
        "CONDITION": "Erstbezug",
        "ISPRIVATE": "1",
        "PUBLISHED_String": "27.08.2026 17:02",
        "SEO_URL": "/immobilien/eigentumswohnung/wien/wien-1100-favoriten/erstbezug-1234567891/",
    }),
    # "Preis auf Anfrage": no price at all, no rooms, no SEO_URL.
    advert("1234567892", {
        "HEADING": "Dachgeschoss-Maisonette mit Terrasse – Preis auf Anfrage",
        "ESTATE_SIZE/LIVING_AREA": "142",
        "POSTCODE": "1190",
        "LOCATION": "Wien, 19. Bezirk, Döbling",
        "DISTRICT": "Döbling",
        "STATE": "Wien",
        "ORGNAME": "Premium Wohnbau AG",
        "ISPRIVATE": "0",
        "PUBLISHED_String": "26.08.2026 11:48",
    }),
    # Older alias names (NO_OF_ROOMS / ESTATE_PREIS/PREIS) + absolute SEO_URL.
    advert("1234567893", {
        "TITLE": "Charmante 1-Zimmer-Garconniere Nähe Naschmarkt",
        "ESTATE_PREIS/PREIS": "215000",
        "PRICE_FOR_DISPLAY": "€ 215.000,-",
        "LIVING_AREA": "32,5",
        "NO_OF_ROOMS": "1",
        "POSTCODE": "1040",
        "CITY": "Wien, 04. Bezirk, Wieden",
        "FEDERAL_STATE": "Wien",
        "PROPERTY_TYPE": "Eigentumswohnung",
        "ISPRIVATE": "1",
        "SEOURL": "https://www.willhaben.at/iad/immobilien/d/eigentumswohnung/wien/1234567893/",
    }),
    # Advert-shaped noise: an ad slot with no title and no URL -> must be dropped.
    advert("0", {"AD_SLOT": "premium_banner"}),
]

PAGE2 = [
    advert("1234567894", {
        "HEADING": "Familienwohnung mit Garten in Hietzing",
        "PRICE": "789000.0",
        "PRICE_FOR_DISPLAY": "€ 789.000,-",
        "ESTATE_SIZE/LIVING_AREA": "121.0",
        "NUMBER_OF_ROOMS": "4",
        "POSTCODE": "1130",
        "LOCATION": "Wien, 13. Bezirk, Hietzing",
        "DISTRICT": "Hietzing",
        "STATE": "Wien",
        "PROPERTY_TYPE_FOR_DISPLAY": "Eigentumswohnung",
        "ORGNAME": "Wien Wohnen Immobilien e.U.",
        "ISPRIVATE": "0",
        "PUBLISHED_String": "29.08.2026 08:30",
        "SEO_URL": "immobilien/eigentumswohnung/wien/wien-1130-hietzing/familienwohnung-1234567894/",
    }),
    # Duplicate of a page-1 advert -> must be deduplicated.
    advert("1234567890", {
        "HEADING": "Sonnige 3-Zimmer-Altbauwohnung mit Balkon",
        "PRICE": "450000.0",
        "POSTCODE": "1070",
        "SEO_URL": "immobilien/eigentumswohnung/wien/wien-1070-neubau/sonnige-3-zimmer-altbauwohnung-1234567890/",
    }),
    # Title only in the sibling "description" field, half-room count.
    advert("1234567895", {
        "PRICE": "612500.5",
        "ESTATE_SIZE/USEABLE_AREA": "96,8",
        "NUMBER_OF_ROOMS": "3,5",
        "POSTCODE": "1030",
        "LOCATION": "Wien, 03. Bezirk, Landstraße",
        "STATE": "Wien",
        "ISPRIVATE": "0",
        "SEO_URL": "immobilien/eigentumswohnung/wien/wien-1030-landstrasse/stilaltbau-1234567895/",
    }, description="Stilaltbau-Etage mit Blick auf den Stadtpark"),
]


def page_json(adverts, page, rows_found):
    return {
        "props": {
            "pageProps": {
                "searchResult": {
                    "rowsFound": rows_found,
                    "rowsRequested": 25,
                    "pageRequested": page,
                    "advertSummaryList": {"advertSummary": adverts},
                    "breadcrumbs": [{"displayName": "Immobilien"}],
                }
            }
        },
        "page": "/iad/immobilien/[...slug]",
        "buildId": "fixture",
    }


HTML = """<!DOCTYPE html><html lang="de-AT"><head><meta charset="utf-8">
<title>Eigentumswohnung Wien - willhaben</title></head><body>
<div id="__next"><div>Server-rendered markup omitted in this fixture.</div></div>
<script id="__NEXT_DATA__" type="application/json">{payload}</script>
</body></html>"""


def main():
    os.makedirs(OUT, exist_ok=True)
    for page, adverts in ((1, PAGE1), (2, PAGE2)):
        payload = json.dumps(page_json(adverts, page, 4213), ensure_ascii=False)
        path = os.path.join(OUT, f"search_page_{page}.html")
        with open(path, "w", encoding="utf-8") as handle:
            handle.write(HTML.format(payload=payload))
        print("wrote", path)


if __name__ == "__main__":
    main()
