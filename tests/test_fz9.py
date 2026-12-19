import io
import json
import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from scripts import update_data as updater


def november_book():
    """Small workbook matching the published November 2026 FZ 9 layout."""
    w = Workbook()
    total = w.active
    total.title = "FZ 9.1"
    total["B6"] = "FZ 9.1 Besitzumschreibungen von Personenkraftwagen im November 2026 nach Marken"
    total.append([None, "Marke", "November 2026", None, "Januar - November 2026"])
    total.append([None, None, "Anzahl", "Anteil in %", "Anzahl"])
    total.append([None, "Insgesamt", 514450, 100, 5861912])
    fuels = w.create_sheet("FZ 9.2")
    fuels["B6"] = ("FZ 9.2 Besitzumschreibungen von Personenkraftwagen im November 2026 "
                   "nach Kraftstoffarten, Hubraum und Emissionsklassen")
    for row in [
        ("Kraftstoffart", "Hubraum", "Insgesamt", "Darunter nach Emissionsgruppen"),
        ("Benzin", "bis 1.399 cm³", 165075, 153), (None, "Zusammen", 290458, 715),
        ("Diesel", "bis 1.399 cm³", 1858, 6), (None, "Zusammen", 124947, 8),
        ("Flüssiggas (LPG) (einschl. bivalent)", None, 2874, 3),
        ("Erdgas (CNG) (einschl. bivalent)", None, 632, None),
        ("Elektro (BEV)", None, 28242, None), ("Hybrid", None, 67173, None),
        ("darunter Plug-in", None, 15196, None), ("Sonstige", None, 124, None),
        ("Insgesamt", None, 514450, 726),
    ]:
        fuels.append([None, *row])
    # Deliberately conflicting sheets that must never be treated as monthly Pkw.
    ytd = w.copy_worksheet(fuels)
    ytd.title = "FZ 9.2.1"
    ytd["D17"] = 5861912
    other = w.create_sheet("FZ 9.7")
    other.append([None, "Insgesamt", 592000])
    return w


class TestFZ9(unittest.TestCase):
    def setUp(self):
        self.book = november_book()
        self.month = "november 2026"

    def test_selects_monthly_pkw_total_and_exact_split(self):
        total = updater.extract_fz9_total(self.book, self.month)
        self.assertEqual(total, 514450)
        self.assertEqual(updater.extract_fz9_drivetrains(self.book, self.month, total),
                         {"Petrol": 290458, "Diesel": 124947, "BatteryElectric": 28242,
                          "PluginHybrid": 15196, "NonPluginHybrid": 51977, "Others": 3630})

    def test_rejects_workbook_for_different_month(self):
        with self.assertRaisesRegex(ValueError, "monthly Pkw heading"):
            updater.extract_fz9_total(self.book, "oktober 2026")

    def test_rejects_ytd_in_month_column(self):
        self.book["FZ 9.1"]["C7"] = "Januar - November 2026"
        with self.assertRaisesRegex(ValueError, "monthly count column"):
            updater.extract_fz9_total(self.book, self.month)

    def test_rejects_non_reconciling_split(self):
        self.book["FZ 9.2"]["D9"] = 290459
        with self.assertRaisesRegex(ValueError, "do not reconcile"):
            updater.extract_fz9_drivetrains(self.book, self.month, 514450)

    def run_update(self, *, workbook):
        fd = io.BytesIO()
        workbook.save(fd)
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "used.json"
            new = Path(temp) / "new.json"
            new.write_text(json.dumps({"rows": [{"ym":"202611","value":261709}]}))
            path.write_text(json.dumps({"market_totals": [
                {"ym":"202609", "year":2026, "month":9, "Used":620366, "New":256774}
            ]}))
            def download(urls):
                if "fz9_202611.xlsx" not in urls[0]:
                    raise RuntimeError("no workbook in test")
                return fd.getvalue(), urls[0]
            with patch.object(updater, "download_first", side_effect=download), patch.object(updater, "datetime", wraps=datetime) as clock:
                clock.now.return_value = datetime(2026, 12, 12, tzinfo=timezone.utc)
                outcome = updater.update_used_transfers(path, new, False)
            return outcome, json.loads(path.read_text())

    def test_backfills_split_and_monthly_total_through_updater(self):
        outcome, data = self.run_update(workbook=self.book)
        self.assertTrue(outcome.ok)
        self.assertEqual(data["market_totals"][-1]["Used"], 514450)
        self.assertEqual(data["market_totals"][-1]["New"], 261709)
        self.assertEqual(data["drivetrain_shares"][-1]["BatteryElectric"], 5.4897)
        self.assertEqual(data["latest_detailed"], "2026-11")

    def test_valid_total_advances_when_split_missing(self):
        del self.book["FZ 9.2"]
        outcome, data = self.run_update(workbook=self.book)
        self.assertFalse(outcome.ok)
        self.assertIn("drivetrain not validated: 202611", outcome.error)
        self.assertEqual(data["latest_total"], "2026-11")
        self.assertEqual(data["market_totals"][-1]["Used"], 514450)
        self.assertEqual(data["drivetrain_shares"], [])

    def test_failed_validation_warns_and_preserves_old_data(self):
        del self.book["FZ 9.1"]
        outcome, data = self.run_update(workbook=self.book)
        self.assertFalse(outcome.ok)
        self.assertIn("totals may be stale", outcome.error)
        self.assertEqual(data["market_totals"][-1]["Used"], 620366)
