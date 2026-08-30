"""Unit tests for the willhaben scraper's parsing layer.

Run with:  python tests/test_scraper.py
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from willhaben_scraper import (  # noqa: E402
    api_url,
    attribute_map,
    build_listing_url,
    clean_text,
    find_adverts,
    page_url,
    parse_advert,
    to_number,
)

FIXTURES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures")


class TestToNumber(unittest.TestCase):
    def test_austrian_currency(self):
        self.assertEqual(to_number("€ 450.000,-"), 450000.0)
        self.assertEqual(to_number("€ 1.234.567,89"), 1234567.89)

    def test_decimal_comma_and_dot(self):
        self.assertEqual(to_number("85,5"), 85.5)
        self.assertEqual(to_number("450000.0"), 450000.0)
        self.assertEqual(to_number("54,20"), 54.2)

    def test_thousands_grouping(self):
        self.assertEqual(to_number("450.000"), 450000.0)
        self.assertEqual(to_number("1,234,567"), 1234567.0)

    def test_units_and_noise(self):
        self.assertEqual(to_number("85,5 m²"), 85.5)
        self.assertEqual(to_number(121), 121.0)

    def test_unparseable(self):
        for value in (None, "", "Preis auf Anfrage", "n/a"):
            self.assertIsNone(to_number(value), value)


class TestCleanText(unittest.TestCase):
    def test_strips_html_and_entities(self):
        self.assertEqual(
            clean_text("<p>Sch&ouml;ne  <b>Wohnung</b> &amp; Garten</p>".replace("&ouml;", "ö")),
            "Schöne Wohnung & Garten",
        )

    def test_empty(self):
        self.assertIsNone(clean_text(None))
        self.assertIsNone(clean_text("   "))


class TestUrlBuilding(unittest.TestCase):
    def test_relative_seo_url(self):
        self.assertEqual(
            build_listing_url("immobilien/eigentumswohnung/wien/x-123/", "123"),
            "https://www.willhaben.at/iad/immobilien/eigentumswohnung/wien/x-123/",
        )

    def test_leading_slash_is_normalised(self):
        self.assertEqual(
            build_listing_url("/immobilien/x-1/", "1"),
            "https://www.willhaben.at/iad/immobilien/x-1/",
        )

    def test_absolute_url_passes_through(self):
        absolute = "https://www.willhaben.at/iad/immobilien/d/x/1/"
        self.assertEqual(build_listing_url(absolute, "1"), absolute)

    def test_fallback_to_advert_id(self):
        self.assertEqual(
            build_listing_url(None, "999"),
            "https://www.willhaben.at/iad/object?adId=999",
        )

    def test_no_inputs(self):
        self.assertIsNone(build_listing_url(None, None))

    def test_page_param_is_added_and_replaced(self):
        base = "https://www.willhaben.at/iad/immobilien/eigentumswohnung/wien"
        self.assertIn("page=2", page_url(base, 2))
        self.assertEqual(page_url(base + "?page=1&PRICE_TO=500000", 3).count("page="), 1)
        self.assertIn("PRICE_TO=500000", page_url(base + "?PRICE_TO=500000", 3))

    def test_api_url_translation(self):
        url = api_url(
            "https://www.willhaben.at/iad/immobilien/eigentumswohnung/wien?PRICE_TO=500000",
            2, 100,
        )
        self.assertTrue(
            url.startswith(
                "https://api.willhaben.at/restapi/v1/search/atz/seo/"
                "immobilien/eigentumswohnung/wien?"
            ),
            url,
        )
        self.assertIn("page=2", url)
        self.assertIn("rows=100", url)
        self.assertIn("PRICE_TO=500000", url)


class TestAttributeMap(unittest.TestCase):
    def test_nested_and_multivalue(self):
        advert = {"attributes": {"attribute": [
            {"name": "PRICE", "values": ["450000.0"]},
            {"name": "TAGS", "values": ["Balkon", "Lift"]},
            {"name": "EMPTY", "values": []},
        ]}}
        attrs = attribute_map(advert)
        self.assertEqual(attrs["PRICE"], "450000.0")
        self.assertEqual(attrs["TAGS"], "Balkon, Lift")
        self.assertIsNone(attrs["EMPTY"])

    def test_flat_attribute_list_variant(self):
        advert = {"attributes": [{"name": "PRICE", "values": ["1"]}]}
        self.assertEqual(attribute_map(advert)["PRICE"], "1")

    def test_missing_attributes(self):
        self.assertEqual(attribute_map({}), {})


class TestParseAdvert(unittest.TestCase):
    def test_missing_price_and_rooms_do_not_raise(self):
        advert = {"id": "5", "attributes": {"attribute": [
            {"name": "HEADING", "values": ["Ohne Preis"]},
            {"name": "SEO_URL", "values": ["immobilien/x-5/"]},
        ]}}
        row = parse_advert(advert)
        self.assertEqual(row["Titel"], "Ohne Preis")
        self.assertIsNone(row["Preis (EUR)"])
        self.assertIsNone(row["Zimmer"])
        self.assertIsNone(row["Preis pro m² (EUR)"])

    def test_price_per_sqm_is_derived(self):
        advert = {"id": "6", "attributes": {"attribute": [
            {"name": "HEADING", "values": ["Test"]},
            {"name": "PRICE", "values": ["450000.0"]},
            {"name": "ESTATE_SIZE/LIVING_AREA", "values": ["90"]},
            {"name": "SEO_URL", "values": ["immobilien/x-6/"]},
        ]}}
        self.assertEqual(parse_advert(advert)["Preis pro m² (EUR)"], 5000.0)

    def test_seller_type_mapping(self):
        def seller(value):
            return parse_advert({"id": "7", "attributes": {"attribute": [
                {"name": "HEADING", "values": ["T"]},
                {"name": "ISPRIVATE", "values": [value]},
            ]}})["Anbietertyp"]
        self.assertEqual(seller("1"), "Privat")
        self.assertEqual(seller("0"), "Gewerblich")

    def test_contentless_advert_is_dropped(self):
        self.assertIsNone(parse_advert({"id": "0", "attributes": {"attribute": [
            {"name": "AD_SLOT", "values": ["banner"]}]}}))


class TestFixtureEndToEnd(unittest.TestCase):
    """Parse the saved HTML pages the same way a live response is parsed."""

    def setUp(self):
        from willhaben_scraper import adverts_from_html
        self.rows = []
        for name in ("search_page_1.html", "search_page_2.html"):
            with open(os.path.join(FIXTURES, name), encoding="utf-8") as handle:
                for advert in adverts_from_html(handle.read()):
                    row = parse_advert(advert)
                    if row:
                        self.rows.append(row)

    def test_all_real_listings_found_ad_slot_excluded(self):
        # 4 real on page 1 (+1 ad slot dropped) and 3 on page 2, incl. 1 duplicate.
        self.assertEqual(len(self.rows), 7)

    def test_known_listing_is_fully_mapped(self):
        row = next(r for r in self.rows if r["Inserat-ID"] == "1234567890")
        self.assertEqual(row["Titel"], "Sonnige 3-Zimmer-Altbauwohnung mit Balkon")
        self.assertEqual(row["Preis (EUR)"], 450000.0)
        self.assertEqual(row["Wohnfläche (m²)"], 85.5)
        self.assertEqual(row["Zimmer"], 3.0)
        self.assertEqual(row["PLZ"], "1070")
        self.assertEqual(row["Bundesland"], "Wien")
        self.assertEqual(row["Anbietertyp"], "Gewerblich")
        self.assertTrue(row["URL"].startswith("https://www.willhaben.at/iad/immobilien/"))

    def test_display_only_price_is_recovered(self):
        row = next(r for r in self.rows if r["Inserat-ID"] == "1234567891")
        self.assertEqual(row["Preis (EUR)"], 329900.0)
        self.assertEqual(row["Wohnfläche (m²)"], 54.2)

    def test_legacy_attribute_aliases(self):
        row = next(r for r in self.rows if r["Inserat-ID"] == "1234567893")
        self.assertEqual(row["Titel"], "Charmante 1-Zimmer-Garconniere Nähe Naschmarkt")
        self.assertEqual(row["Preis (EUR)"], 215000.0)
        self.assertEqual(row["Zimmer"], 1.0)
        self.assertEqual(row["Anbietertyp"], "Privat")

    def test_title_falls_back_to_description_field(self):
        row = next(r for r in self.rows if r["Inserat-ID"] == "1234567895")
        self.assertEqual(row["Titel"], "Stilaltbau-Etage mit Blick auf den Stadtpark")
        self.assertEqual(row["Zimmer"], 3.5)

    def test_listing_without_price_survives(self):
        row = next(r for r in self.rows if r["Inserat-ID"] == "1234567892")
        self.assertIsNone(row["Preis (EUR)"])
        self.assertEqual(row["Wohnfläche (m²)"], 142.0)


class TestNextDataTraversal(unittest.TestCase):
    def test_finds_adverts_at_any_depth(self):
        tree = {"a": {"b": [{"c": {"advertSummaryList": {"advertSummary": [
            {"id": "1", "attributes": {"attribute": [{"name": "HEADING", "values": ["X"]}]}}
        ]}}}]}}
        self.assertEqual(len(list(find_adverts(tree))), 1)

    def test_ignores_unrelated_dicts(self):
        self.assertEqual(list(find_adverts({"foo": {"bar": [1, 2, "x"]}})), [])


if __name__ == "__main__":
    unittest.main(verbosity=2)
