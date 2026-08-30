# -*- coding: utf-8 -*-
"""Tests fuer die Parsing-Schicht des willhaben-Scrapers.

Ausfuehren:  python tests/test_scraper.py
Kein Netzwerk noetig - es wird gegen tests/fixtures/*.html geparst.
"""
import argparse
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from willhaben_scraper import (  # noqa: E402
    api_url, attribute_map, bezirk_from_postcode, build_listing_url, clean_text,
    export_to_excel, extract_next_data, find_adverts, find_rows_found,
    matches_filters, page_url, parse_advert, to_number,
)

FIXTURES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures")


def no_filters(**overrides):
    base = dict(preis_von=None, preis_bis=None, flaeche_von=None, zimmer_von=None)
    base.update(overrides)
    return argparse.Namespace(**base)


class TestToNumber(unittest.TestCase):
    def test_oesterreichische_waehrung(self):
        self.assertEqual(to_number("€ 450.000,-"), 450000.0)
        self.assertEqual(to_number("€ 1.234.567,89"), 1234567.89)

    def test_dezimal_komma_und_punkt(self):
        self.assertEqual(to_number("85,5"), 85.5)
        self.assertEqual(to_number("450000.0"), 450000.0)
        self.assertEqual(to_number("54,20"), 54.2)

    def test_tausendertrennung(self):
        self.assertEqual(to_number("450.000"), 450000.0)
        self.assertEqual(to_number("1,234,567"), 1234567.0)

    def test_einheiten_und_stoerzeichen(self):
        self.assertEqual(to_number("85,5 m²"), 85.5)
        self.assertEqual(to_number(121), 121.0)

    def test_nicht_lesbar(self):
        for value in (None, "", "Preis auf Anfrage", "n/a"):
            self.assertIsNone(to_number(value), value)


class TestCleanText(unittest.TestCase):
    def test_entfernt_html_und_entities(self):
        self.assertEqual(clean_text("<p>Schöne  <b>Wohnung</b> &amp; Garten</p>"),
                         "Schöne Wohnung & Garten")

    def test_leer(self):
        self.assertIsNone(clean_text(None))
        self.assertIsNone(clean_text("   "))


class TestBezirk(unittest.TestCase):
    def test_wiener_plz_wird_zu_bezirk(self):
        self.assertEqual(bezirk_from_postcode("1100", None), "10., Favoriten")
        self.assertEqual(bezirk_from_postcode("1010", None), "1., Innere Stadt")
        self.assertEqual(bezirk_from_postcode("1230", None), "23., Liesing")

    def test_unbekannte_plz_nutzt_fallback(self):
        self.assertEqual(bezirk_from_postcode("4020", "Linz"), "Linz")
        self.assertIsNone(bezirk_from_postcode(None, None))


class TestUrls(unittest.TestCase):
    def test_relative_seo_url(self):
        self.assertEqual(build_listing_url("immobilien/eigentumswohnung/x-123/", "123"),
                         "https://www.willhaben.at/iad/immobilien/eigentumswohnung/x-123/")

    def test_fuehrender_slash(self):
        self.assertEqual(build_listing_url("/immobilien/x-1/", "1"),
                         "https://www.willhaben.at/iad/immobilien/x-1/")

    def test_absolute_url_bleibt(self):
        absolute = "https://www.willhaben.at/iad/immobilien/d/x/1/"
        self.assertEqual(build_listing_url(absolute, "1"), absolute)

    def test_fallback_auf_id(self):
        self.assertEqual(build_listing_url(None, "999"),
                         "https://www.willhaben.at/iad/object?adId=999")

    def test_ohne_eingaben(self):
        self.assertIsNone(build_listing_url(None, None))
        self.assertIsNone(build_listing_url(None, "0"))

    def test_page_parameter(self):
        base = "https://www.willhaben.at/iad/immobilien/eigentumswohnung/wien"
        self.assertIn("page=2", page_url(base, 2, no_filters()))
        self.assertEqual(page_url(base + "?page=1", 3, no_filters()).count("page="), 1)

    def test_preisfilter_landen_in_der_url(self):
        url = page_url("https://www.willhaben.at/iad/immobilien/eigentumswohnung/wien",
                       1, no_filters(preis_von=200000, preis_bis=300000))
        self.assertIn("PRICE_FROM=200000", url)
        self.assertIn("PRICE_TO=300000", url)

    def test_api_url_uebersetzung(self):
        url = api_url("https://www.willhaben.at/iad/immobilien/eigentumswohnung/wien"
                      "?PRICE_TO=500000", 2, 100)
        self.assertTrue(url.startswith("https://api.willhaben.at/restapi/v1/search/atz/"
                                       "seo/immobilien/eigentumswohnung/wien?"), url)
        self.assertIn("page=2", url)
        self.assertIn("rows=100", url)
        self.assertIn("PRICE_TO=500000", url)


class TestAttributeMap(unittest.TestCase):
    def test_verschachtelt_und_mehrwertig(self):
        advert = {"attributes": {"attribute": [
            {"name": "PRICE", "values": ["450000.0"]},
            {"name": "TAGS", "values": ["Balkon", "Lift"]},
            {"name": "EMPTY", "values": []},
        ]}}
        attrs = attribute_map(advert)
        self.assertEqual(attrs["PRICE"], "450000.0")
        self.assertEqual(attrs["TAGS"], "Balkon, Lift")
        self.assertIsNone(attrs["EMPTY"])

    def test_flache_attributliste(self):
        self.assertEqual(
            attribute_map({"attributes": [{"name": "PRICE", "values": ["1"]}]})["PRICE"],
            "1")

    def test_fehlende_attribute(self):
        self.assertEqual(attribute_map({}), {})


class TestParseAdvert(unittest.TestCase):
    def test_fehlender_preis_wirft_nicht(self):
        row = parse_advert({"id": "5", "attributes": {"attribute": [
            {"name": "HEADING", "values": ["Ohne Preis"]},
            {"name": "SEO_URL", "values": ["immobilien/x-5/"]}]}})
        self.assertEqual(row["Titel"], "Ohne Preis")
        self.assertIsNone(row["Kaufpreis (€)"])
        self.assertIsNone(row["Zimmer"])
        self.assertIsNone(row["Preis/m² (€)"])

    def test_preis_pro_qm_wird_berechnet(self):
        row = parse_advert({"id": "6", "attributes": {"attribute": [
            {"name": "HEADING", "values": ["Test"]},
            {"name": "PRICE", "values": ["450000.0"]},
            {"name": "ESTATE_SIZE/LIVING_AREA", "values": ["90"]},
            {"name": "SEO_URL", "values": ["immobilien/x-6/"]}]}})
        self.assertEqual(row["Preis/m² (€)"], 5000)

    def test_plz_ort_wird_zusammengesetzt(self):
        row = parse_advert({"id": "7", "attributes": {"attribute": [
            {"name": "HEADING", "values": ["T"]},
            {"name": "POSTCODE", "values": ["1100"]},
            {"name": "LOCATION", "values": ["Wien, 10. Bezirk, Favoriten"]}]}})
        self.assertEqual(row["PLZ/Ort"], "1100 Wien")
        self.assertEqual(row["Bezirk"], "10., Favoriten")

    def test_werbeplatz_wird_verworfen(self):
        self.assertIsNone(parse_advert({"id": "0", "attributes": {"attribute": [
            {"name": "AD_SLOT", "values": ["banner"]}]}}))


class TestFilter(unittest.TestCase):
    def test_preisspanne(self):
        row = {"Kaufpreis (€)": 250000, "Wohnfläche (m²)": 70, "Zimmer": 3}
        self.assertTrue(matches_filters(row, no_filters(preis_von=200000, preis_bis=300000)))
        self.assertFalse(matches_filters(row, no_filters(preis_von=260000)))
        self.assertFalse(matches_filters(row, no_filters(preis_bis=240000)))

    def test_inserat_ohne_preis_faellt_aus_der_preisspanne(self):
        row = {"Kaufpreis (€)": None, "Wohnfläche (m²)": 70, "Zimmer": 3}
        self.assertFalse(matches_filters(row, no_filters(preis_bis=300000)))
        self.assertTrue(matches_filters(row, no_filters()))

    def test_flaeche_und_zimmer(self):
        row = {"Kaufpreis (€)": 250000, "Wohnfläche (m²)": 70, "Zimmer": 3}
        self.assertFalse(matches_filters(row, no_filters(flaeche_von=80)))
        self.assertFalse(matches_filters(row, no_filters(zimmer_von=4)))
        self.assertTrue(matches_filters(row, no_filters(flaeche_von=60, zimmer_von=2)))


class TestFixtureEndToEnd(unittest.TestCase):
    def setUp(self):
        self.rows = []
        for name in ("search_page_1.html", "search_page_2.html"):
            with open(os.path.join(FIXTURES, name), encoding="utf-8") as handle:
                payload = extract_next_data(handle.read())
            for advert in find_adverts(payload):
                row = parse_advert(advert)
                if row:
                    self.rows.append(row)

    def test_alle_echten_inserate_ohne_werbeplatz(self):
        # Seite 1: 4 echte + 1 Werbeplatz, Seite 2: 3 inkl. 1 Duplikat.
        self.assertEqual(len(self.rows), 7)

    def test_bekanntes_inserat_vollstaendig(self):
        row = next(r for r in self.rows if r["willhaben-Code"] == "1234567890")
        self.assertEqual(row["Titel"], "Sonnige 3-Zimmer-Altbauwohnung mit Balkon")
        self.assertEqual(row["Kaufpreis (€)"], 450000.0)
        self.assertEqual(row["Wohnfläche (m²)"], 85.5)
        self.assertEqual(row["Zimmer"], 3.0)
        self.assertEqual(row["PLZ/Ort"], "1070 Wien")
        self.assertEqual(row["Bezirk"], "7., Neubau")
        self.assertEqual(row["Bautyp"], "Altbau")
        self.assertEqual(row["Zustand"], "Sehr gut/gut")
        self.assertTrue(row["Link"].startswith("https://www.willhaben.at/iad/immobilien/"))

    def test_preis_nur_als_anzeigetext(self):
        row = next(r for r in self.rows if r["willhaben-Code"] == "1234567891")
        self.assertEqual(row["Kaufpreis (€)"], 329900.0)
        self.assertEqual(row["Wohnfläche (m²)"], 54.2)

    def test_alte_attributnamen(self):
        row = next(r for r in self.rows if r["willhaben-Code"] == "1234567893")
        self.assertEqual(row["Kaufpreis (€)"], 215000.0)
        self.assertEqual(row["Zimmer"], 1.0)

    def test_titel_faellt_auf_description_zurueck(self):
        row = next(r for r in self.rows if r["willhaben-Code"] == "1234567895")
        self.assertEqual(row["Titel"], "Stilaltbau-Etage mit Blick auf den Stadtpark")
        self.assertEqual(row["Zimmer"], 3.5)

    def test_inserat_ohne_preis_bleibt_erhalten(self):
        row = next(r for r in self.rows if r["willhaben-Code"] == "1234567892")
        self.assertIsNone(row["Kaufpreis (€)"])
        self.assertEqual(row["Wohnfläche (m²)"], 142.0)

    def test_excel_export_mit_hyperlinks(self):
        import openpyxl
        out = os.path.join(FIXTURES, "_test_out.xlsx")
        frame = export_to_excel(self.rows, out)
        try:
            self.assertEqual(list(frame["#"]), list(range(1, len(frame) + 1)))
            ws = openpyxl.load_workbook(out)["Immobilien"]
            self.assertEqual(ws.cell(row=1, column=1).value, "#")
            self.assertEqual(ws.freeze_panes, "A2")
            link_cell = ws.cell(row=2, column=len(frame.columns))
            self.assertIsNotNone(link_cell.hyperlink)
        finally:
            os.path.exists(out) and os.remove(out)


class TestJsonTraversal(unittest.TestCase):
    def test_findet_inserate_in_jeder_tiefe(self):
        tree = {"a": {"b": [{"c": {"advertSummaryList": {"advertSummary": [
            {"id": "1", "attributes": {"attribute": [
                {"name": "HEADING", "values": ["X"]}]}}]}}}]}}
        self.assertEqual(len(list(find_adverts(tree))), 1)

    def test_ignoriert_fremde_dicts(self):
        self.assertEqual(list(find_adverts({"foo": {"bar": [1, 2, "x"]}})), [])

    def test_findet_rows_found(self):
        self.assertEqual(find_rows_found({"a": {"searchResult": {"rowsFound": 4213}}}), 4213)
        self.assertIsNone(find_rows_found({"a": {"b": 1}}))


if __name__ == "__main__":
    unittest.main(verbosity=1)
