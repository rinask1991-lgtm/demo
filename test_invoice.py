import unittest
from unittest.mock import patch
import invoice as app
from openpyxl import load_workbook


class Draft(unittest.TestCase):
    def test_rounding(self):
        self.assertEqual(app.parse("Demo\nTest | 0,5 | 0.01")[1][0][-1], app.CENT)

    def test_invalid(self):
        for text in ["Demo", "Demo\n=BAD|1|1", "Demo\nA|-1|2", "Demo\nA|NaN|1",
                     "Demo\nA|1|1.234", "Demo"+"\nA|1|1"*11]:
            with self.assertRaises(ValueError):
                app.parse(text)

    def test_exports(self):
        with app.TemporaryDirectory() as tmp:
            pdf, excel = app.render(app.Path("example.txt").read_text(encoding="utf8"), tmp)
            self.assertTrue(pdf.read_bytes().startswith(b"%PDF"))
            self.assertEqual(load_workbook(excel).active["E23"].value, 285)
            self.assertEqual(load_workbook(excel).active["E27"].value, 339.15)

    @patch("invoice.api")
    def test_chat(self, api):
        msg = {"chat":{"id":7,"type":"private"}, "from":{"id":7}, "text":"Demo\nA|1|2"}
        app.handle(msg, 8)
        app.handle(dict(msg, chat={"id":7,"type":"group"}), 7)
        api.assert_not_called()
        app.handle(msg, 7)
        self.assertEqual(api.call_count, 2)
        self.assertFalse(api.call_args.args[2].exists())
