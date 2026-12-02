import json
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import dcf


def example():
    return json.loads((dcf.ROOT / "examples/amd-2026/inputs.json").read_text(encoding="utf-8"))


def fictional_issuer():
    """A single-product, debt-free issuer with three independently balanced years."""
    profile = dcf.blank_profile("DEMO")
    profile.update(
        company="Fictional Components",
        currency="EUR",
        as_of="2026-02-05",
        history_start="2023-01-01",
        streams=["Components", "Unused B", "Unused C", "Unused D"],
    )
    profile["period_ends"] = [f"{year}-12-31" for year in range(2023, 2031)]
    profile["sources"] = {
        "F": {
            "title": "Synthetic regression fixture",
            "published": "2026-01-31",
            "url": "https://example.org/fixture",
        }
    }
    for field in dcf.FIELDS:
        key = field["key"]
        size = {"forecast": 5, "history": 3}.get(field["group"])
        profile["inputs"][key] = {
            "value": [0] * size if size else 0,
            "note": "Synthetic regression fixture.",
            "sources": ["F"],
        }

    def assign(values):
        for key, value in values.items():
            profile["inputs"][key]["value"] = value

    for key, value in {
        "revenue_1": 100,
        "revenue": 100,
        "cogs": 60,
        "sga": 20,
        "ebit": 20,
        "tax": 4,
        "net_income": 16,
        "basic": 10,
        "diluted": 10,
        "ar": 10,
        "inventory": 15,
        "ppe": 50,
        "ap": 10,
        "common_cap": 50,
        "da": 5,
        "cfo": 21,
        "capex": 5,
        "cfi": -5,
    }.items():
        assign({key: [value] * 3})
    assign(
        {
            "cash": [16, 32, 48],
            "assets": [91, 107, 123],
            "retained": [31, 47, 63],
            "equity": [81, 97, 113],
            "startcash": [0, 16, 32],
            "endcash": [16, 32, 48],
            "close": 15,
            "shares": 10,
            "rf": 0.03,
            "erp": 0.05,
            "beta": 1,
            "g": 0.02,
            "roic": 0.15,
            "wacc_step": 0.005,
            "growth_step": 0.0025,
            "q1_guidance": 25,
            "volume_1": [0.05] * 5,
            "gross_margin": [0.4] * 5,
            "sga_ratio": [0.2] * 5,
            "tax_rate": [0.2] * 5,
            "capex_rate": [0.05] * 5,
            "dep_rate": [0.1] * 5,
            "receivable_days": [36.5] * 5,
            "inventory_days": [90] * 5,
            "payable_days": [60] * 5,
            "margin_shock": -0.02,
            "volume_shock": -0.01,
            "price_shock": -0.01,
            "capex_shock": 0.01,
        }
    )
    return profile


class ValuationTests(unittest.TestCase):
    def test_public_example_and_independent_issuer_tie(self):
        for profile in [example(), fictional_issuer()]:
            self.assertEqual(dcf.validate(profile), [])

    def test_one_bad_balance_and_late_source_are_detected(self):
        profile = example()
        profile["inputs"]["cash"]["value"][2] += 1
        self.assertTrue(any("assets" in msg for msg in dcf.validate(profile)))
        profile["sources"]["K"]["published"] = "2026-02-06"
        self.assertTrue(any("postdates" in msg for msg in dcf.validate(profile)))

    def test_missing_is_distinct_from_zero_and_grid_gaps_are_checked(self):
        profile = fictional_issuer()
        self.assertEqual(dcf.validate(profile), [])
        profile["inputs"]["debt_fv"]["value"] = None
        self.assertTrue(any("finite" in msg for msg in dcf.validate(profile)))
        profile = fictional_issuer()
        profile["inputs"]["g"]["value"] = 0.075
        self.assertTrue(any("corner" in msg for msg in dcf.validate(profile)))

    def test_independent_export_changes_currency_issuer_and_citations(self):
        profile = fictional_issuer()
        with tempfile.TemporaryDirectory() as out:
            path = Path(out) / "demo.xlsx"
            dcf.populate(profile, path)
            with ZipFile(path) as book:
                self.assertIsNone(book.testzip())
                ledger = book.read("xl/worksheets/sheet6.xml").decode()
                self.assertIn("Fictional Components", ledger)
                self.assertIn("EUR M", ledger)
                links = book.read("xl/worksheets/_rels/sheet6.xml.rels").decode()
                self.assertIn("https://example.org/fixture", links)
                self.assertNotIn("amd.com", links)
                dcf_sheet = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
                self.assertIsNone(dcf_sheet.find(".//" + dcf.tag("c") + "[@r='C6']/" + dcf.tag("v")))
                self.assertIsNotNone(dcf_sheet.find(".//" + dcf.tag("f") + "[@t='dataTable']"))
                chart_sheet = ET.fromstring(book.read("xl/worksheets/sheet10.xml"))
                total_ev = chart_sheet.find(".//" + dcf.tag("c") + "[@r='F58']/" + dcf.tag("f"))
                self.assertIn("Valuation!C35/1000", total_ev.text)
                chart_parts = [name for name in book.namelist() if "/charts/chart" in name]
                self.assertEqual(len(chart_parts), 4)
                for name in chart_parts:
                    chart = ET.fromstring(book.read(name))
                    self.assertTrue(chart.findall(".//{*}f"))
                    for ref in chart.findall(".//{*}f"):
                        self.assertTrue(ref.text.startswith("'Charts'!"))

    def test_initialized_profile_has_no_issuer_data(self):
        profile = dcf.blank_profile("NEW")
        self.assertFalse(profile["sources"])
        self.assertTrue(all(v is None for v in profile["inputs"]["revenue"]["value"]))
        self.assertTrue(dcf.validate(profile))


if __name__ == "__main__":
    unittest.main()
