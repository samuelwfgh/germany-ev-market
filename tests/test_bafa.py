import io
import sys
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import update_data as updater


class PdfPage:
    def __init__(self, rows, section="6. Entwicklung der Inlandsablieferungen"):
        self.section = section
        self.rows = rows

    def extract_text(self):
        return self.section + "\nMengenangaben in Tonnen"

    def extract_words(self):
        def word(text, left, right, y):
            return dict(text=text, x0=left, x1=right, top=y)
        words = [word(self.section, 20, 200, 55),
                 word("Berichtsmonat", 261, 331, 110), word("Berichtsmonat", 359, 429, 110)]
        for idx, (label, current, previous) in enumerate(self.rows):
            y = 130 + idx * 15
            words.append(word(label, 20, 100, y))
            if current is not None:
                words.append(word(current, 286, 331, y))
            if previous is not None:
                words.append(word(previous, 384, 429, y))
        return words


class BafaTests(unittest.TestCase):
    def test_july_august_2025_original_reports(self):
        for diesel, petrol in (("2.983.395", "1.603.858"), ("2.764.410", "1.509.799")):
            page = PdfPage([("Rohbenzin", "942.274", "1.055.745"),
                            ("Ottokraftstoff", petrol, "1.561.549"),
                            ("Dieselkraftstoff", diesel, "2.950.030")])
            self.assertEqual(updater.bafa_pdf_page(page),
                             tuple(int(n.replace(".", "")) / 1000 for n in (diesel, petrol)))
        production = PdfPage([("Dieselkraftstoff", "2.709.600", "2.000.000")],
                             section="3. Nettoraffinerieerzeugung")
        self.assertEqual(updater.bafa_pdf_page(production), (None, None))

    def test_june_2026_rename_and_withheld_current_value(self):
        rows = [("Rohbenzin", "847.176", "956.096"),
                ("Motorenbenzin *", "1.616.929", "1.278.776"),
                ("Dieselkraftstoff", "2.946.220", "2.545.705")]
        self.assertEqual(updater.bafa_pdf_page(PdfPage(rows)), (2946.220, 1616.929))
        rows[1] = ("Motorenbenzin *", None, "1.278.776")
        self.assertEqual(updater.bafa_pdf_page(PdfPage(rows)), (2946.220, None))

    def test_spreadsheet_uses_only_current_domestic_table(self):
        wb = Workbook()
        wb.active.append(["Dieselkraftstoff", 2709600])
        ws = wb.create_sheet("6")
        ws.append(["Entwicklung der Inlandsablieferungen"])
        ws.append(["Mengenangaben in Tonnen"])
        ws.append(["Mineralölprodukte", "Berichtsmonat", "Berichtsmonat Vorjahr"])
        ws.append(["Rohbenzin", 847176, 956096])
        ws.append(["Motorenbenzin *", None, 1278776])
        ws.append(["Dieselkraftstoff", 2946220, 2545705])
        content = io.BytesIO()
        wb.save(content)
        self.assertEqual(updater.extract_bafa_xlsx(content.getvalue()), (2946.220, None))

    @patch.object(updater, "get")
    def test_direct_and_archive_links_do_not_depend_on_monthly_landing(self, get):
        def fetch(url, *, binary=False):
            if "Monatlicher_Bericht" in url:
                return b"%PDF sample"
            raise RuntimeError("HTTP 404")
        get.side_effect = fetch
        report = "https://www.bafa.de/SharedDocs/Downloads/Monatlicher_Bericht.pdf"
        actual = list(updater.bafa_month_files(2026, 6, [("Amtliche Mineralöldaten Juni 2026", report)]))
        self.assertEqual(actual, [(b"%PDF sample", "pdf", report)])
        self.assertTrue(any(".pdf?__blob=publicationFile" in call.args[0] for call in get.call_args_list[1:]))

    @patch.object(updater, "get")
    def test_unpadded_archive_landing_and_pdf_version(self, get):
        landing = updater.BAFA_BASE + "moel_amtliche_daten_2026_9.html"
        pdf = landing.replace(".html", ".pdf?__blob=publicationFile&v=3")
        def retrieve(url, *, binary=False):
            if url == landing:
                return f'<a href="{pdf}">Download</a>'.encode()
            if url == pdf:
                return b"%PDF sample"
            raise RuntimeError("HTTP 404")
        get.side_effect = retrieve
        iterator = updater.bafa_month_files(2026, 9, [("", landing)])
        self.assertEqual(next(iterator), (b"%PDF sample", "pdf", pdf))
        self.assertEqual([call.args[0] for call in get.call_args_list], [landing, pdf])

    def test_cid_decoder_is_limited_to_known_arial_font(self):
        class Encoded:
            chars = [{"text": "(cid:36)", "fontname": "ABCDEF+ArialMT"},
                     {"text": "(cid:3)", "fontname": "ABCDEF+ArialMT"},
                     {"text": "(cid:20)", "fontname": "ABCDEF+Arial-BoldMT"},
                     {"text": "(cid:36)", "fontname": "UnknownFont"},
                     {"text": "(cid:999)", "fontname": "ABCDEF+ArialMT"}]
        self.assertEqual("".join(c["text"] for c in updater.bafa_decoded_chars(Encoded())), "A 1��")

    def test_spreadsheet_report_period_required_in_live_import(self):
        wb = Workbook()
        wb.active.append(["Monat: Januar 2026"])
        stream = io.BytesIO()
        wb.save(stream)
        with self.assertRaises(ValueError):
            updater.extract_bafa_xlsx(stream.getvalue(), 2026, 2)
