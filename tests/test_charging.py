import io
import json
import sys
import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import update_data as u


def workbook(*, bad_total=False, missing_quarter=False, wrong_power_date=False, snapshot_month=11):
    wb = Workbook()
    points = wb.active
    points.title = "3.1 Ladepunkte"
    power = wb.create_sheet("3.2 Ladeleistung")
    current = wb.create_sheet("2. Aktueller Überblick DEU")
    for cell, label in {"E7": "Anzahl Ladepunkte", "E8": "Normalladepunkte",
                        "E9": "Schnellladepunkte", "E10": "Ladepunkte insgesamt"}.items():
        points[cell] = label
    power["E7"], power["E8"] = "Ladeleistung* insgesamt in kW", "Ladeleistung"
    for i in range(40):
        date = datetime(2017 + i // 4, 1 + 3 * (i % 4), 1)
        if missing_quarter and i == 6:
            continue
        col = 6 + i
        points.cell(7, col, date)
        power.cell(7, col, datetime(2026, 9, 1) if wrong_power_date and i == 39 else date)
        n, f = 6079 + i * 3900, 665 + i * 1450
        points.cell(8, col, n)
        points.cell(9, col, f)
        points.cell(10, col, n + f + (1 if bad_total and i == 39 else 0))
        power.cell(8, col, 139723.1 + i * 240000)
    for cell, label in {"F13": "Anzahl Ladepunkte", "F14": "Normalladepunkte",
                        "F15": "Schnellladepunkte", "F16": "Insgesamt", "F18": "Ladeleistung* in kW"}.items():
        current[cell] = label
    for col, year, n, f, p in ((8, 2026, 160783, 59109, 9818990),
                                (9, 2025, 145549, 46949, 7844901.1)):
        for row, value in ((13, datetime(year, snapshot_month, 1)), (14, n), (15, f), (16, n + f),
                           (18, datetime(year, snapshot_month, 1)), (19, p)):
            current.cell(row, col, value)
    stream = io.BytesIO()
    wb.save(stream)
    return stream.getvalue()


class ChargingTests(unittest.TestCase):
    def test_horizontal_national_series(self):
        rows, latest = u.extract_bnetza_workbook(workbook(), "official.xlsx")
        self.assertEqual(latest, "2026-11-01")
        self.assertEqual(len(rows), 42)
        self.assertEqual(sum(r["series"] == "quarterly" for r in rows), 40)
        self.assertEqual(rows[0]["power_mw"], 139.723)
        self.assertEqual(rows[-1]["normal"] + rows[-1]["fast"], 219892)
        self.assertEqual(rows[-1]["power_mw"], 9818.99)

    def test_invalid_quarter_and_total_fail_closed(self):
        for opt in ("bad_total", "missing_quarter", "wrong_power_date"):
            with self.subTest(opt=opt), self.assertRaises(ValueError):
                u.extract_bnetza_workbook(workbook(**{opt: True}), "official.xlsx")

    def test_workbook_only_when_headline_unavailable(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "charging.json"
            def get(url, *, binary=False):
                if url == u.BNETZA_WORKBOOK:
                    return workbook()
                raise RuntimeError("HTTP 404")
            with patch.object(u, "get", side_effect=get):
                result = u.update_charging(path, False, now=datetime(2026, 12, 22, tzinfo=timezone.utc))
            self.assertTrue(result.ok, result.error)
            self.assertEqual(json.loads(path.read_text())["latest"], "2026-11-01")

    def test_newest_valid_workbook_wins_over_first_valid(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "charging.json"
            november = "https://example.test/Ladesaeuleninfrastruktur.xlsx?v=1"
            december = "https://example.test/Ladesaeuleninfrastruktur.xlsx?v=2"
            pages = u.BNETZA_PAGES
            row = {"date": "2026-11-01", "normal": 160783, "fast": 59109, "power_mw": 9818.99}
            path.write_text(json.dumps({"rows": [row], "latest": row["date"]}))
            def get(url, *, binary=False):
                if url == november:
                    return workbook(snapshot_month=11)
                if url == december:
                    return workbook(snapshot_month=12)
                if url in pages[:2]:
                    month, link = ("November", november) if url == pages[0] else ("Dezember", december)
                    return (f'<p>160.783 Normalladepunkte und 59.109 Schnellladepunkte am 1. {month} 2026 insgesamt 9,82 GW</p>'
                            f'<a href="{link}">XLSX</a>')
                raise RuntimeError("HTTP 404")
            with patch.object(u, "get", side_effect=get):
                result = u.update_charging(path, False, now=datetime(2027, 1, 2, tzinfo=timezone.utc))
            self.assertTrue(result.ok, result.error)
            self.assertEqual(result.latest, "2026-12-01")
            self.assertEqual(json.loads(path.read_text())["source"]["workbook"], december)

    def test_conflicting_headlines_warn_and_keep_previous_snapshot(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "charging.json"
            row = {"date": "2026-11-01", "normal": 160783, "fast": 59109, "power_mw": 9818.99}
            path.write_text(json.dumps({"rows": [row], "latest": row["date"]}))
            pages = u.BNETZA_PAGES
            def get(url, *, binary=False):
                if url == u.BNETZA_WORKBOOK:
                    return workbook(snapshot_month=12)
                if url in pages[:2]:
                    n = "160.783" if url == pages[0] else "160.784"
                    return f'<p>{n} Normalladepunkte und 59.109 Schnellladepunkte am 1. Dezember 2026 insgesamt 9,82 GW</p>'
                raise RuntimeError("HTTP 404")
            with patch.object(u, "get", side_effect=get):
                result = u.update_charging(path, False, now=datetime(2027, 1, 2, tzinfo=timezone.utc))
            self.assertFalse(result.ok)
            self.assertEqual(json.loads(path.read_text())["rows"], [row])

    def test_newer_headline_without_workbook_advances_only_snapshot(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "charging.json"
            def get(url, *, binary=False):
                if url == u.BNETZA_WORKBOOK:
                    return workbook(snapshot_month=11)
                if url == u.BNETZA_PAGES[0]:
                    return '<p>161.000 Normalladepunkte und 60.000 Schnellladepunkte am 1. Dezember 2026 insgesamt 9,90 GW</p>'
                raise RuntimeError("HTTP 404")
            with patch.object(u, "get", side_effect=get):
                result = u.update_charging(path, False, now=datetime(2027, 1, 2, tzinfo=timezone.utc))
            self.assertFalse(result.ok)
            self.assertEqual(result.latest, "2026-12-01")
            o = json.loads(path.read_text())
            self.assertEqual(sum(r["series"] == "quarterly" for r in o["rows"]), 40)
            self.assertEqual(o["rows"][-1]["normal"], 161000)

    def test_failed_download_preserves_data_and_warns(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "charging.json"
            row = {"date": "2026-11-01", "normal": 160783, "fast": 59109, "power_mw": 9818.99}
            path.write_text(json.dumps({"rows": [row], "latest": row["date"]}))
            with patch.object(u, "get", side_effect=RuntimeError("HTTP 404")):
                result = u.update_charging(path, False, now=datetime(2026, 12, 22, tzinfo=timezone.utc))
            self.assertFalse(result.ok)
            self.assertEqual(json.loads(path.read_text())["rows"], [row])


if __name__ == "__main__":
    unittest.main()
