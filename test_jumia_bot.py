import csv
import tempfile
import unittest
from pathlib import Path
from jumia_bot import HEADERS, read_data, raw_equal, formulas, cell_mismatches, mismatch_message, repair_row, typing_settings
from keyboard_entry import character_interval, control_formula, cell_text, Keyboard

class JumiaTests(unittest.TestCase):
    def test_csv_preserves_embedded_newline(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "input.csv"
            row = ["P1", 'A "quoted"\nname', "Brand", "EGP 1,200.00", "EGP 1,500.00",
                   "20%", "4.5", "(2 verified ratings)", "Available", "Seller", "Fashion"]
            with path.open("w", newline="", encoding="utf-8-sig") as f:
                csv.writer(f).writerows([HEADERS, row])
            self.assertEqual(read_data(path), [list(HEADERS), row])

    def test_wrong_headers(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "bad.csv"
            path.write_text("Wrong,Headers\n1,2\n", encoding="utf-8")
            with self.assertRaises(ValueError):
                read_data(path)

    def test_default_rate(self):
        self.assertAlmostEqual(character_interval(), 60/350)
        with self.assertRaises(ValueError):
            character_interval(0)

    def test_literal_typing(self):
        self.assertEqual(cell_text("00123"), "'00123")
        self.assertEqual(cell_text("=1+1"), "'=1+1")
        self.assertEqual(cell_text(""), "")
        self.assertEqual(cell_text("العربية"), "'العربية")
        self.assertIsNone(control_formula('He said "yes"'))

    def test_embedded_controls(self):
        self.assertEqual(control_formula('a"b\r\nc\td'),
                         '="a""b"&CHAR(13)&CHAR(10)&"c"&CHAR(9)&"d"')

    def test_keyboard_row_order(self):
        class Fake:
            def __init__(self): self.events = []
            def key(self, vk): self.events.append(vk)
            def type_text(self, text): self.events.append(text)
        fake = Fake()
        Keyboard.type_row(fake, ["001", "name", ""])
        self.assertEqual(fake.events, [0x71, "'001", 9, 0x71, "'name", 9, 0x2E, 13])

    def test_raw_comparison(self):
        self.assertTrue(raw_equal((("001", None),), [["001", ""]]))
        self.assertFalse(raw_equal(((1, None),), [["001", ""]]))
        self.assertFalse(raw_equal(None, [["001"]]))

    def test_mismatch_coordinates_and_exact_whitespace(self):
        expected = [["001", "A  B", "4"]]
        actual = (("001", "A B", 4),)
        differences = cell_mismatches(actual, expected, 103)
        self.assertEqual(differences, [(103, 2, "A  B", "A B"), (103, 3, "4", 4)])
        self.assertIn("B103 (Product Name): expected 'A  B', got 'A B'", mismatch_message(differences))

    def test_repair_retypes_only_wrong_cell(self):
        class Sheet:
            def __init__(self):
                self.values = ["001", "A B"]
                self.selected = None
                self.selections = []
            def Cells(self, i, j):
                sheet = self
                class Cell:
                    def Select(self):
                        sheet.selected = j
                        sheet.selections.append((i, j))
                return Cell()
            def Range(self, a, b):
                return self
            @property
            def Value2(self):
                return (tuple(self.values),)
        class Keys:
            def __init__(self, sheet):
                self.sheet = sheet
                self.events = []
            def check(self): pass
            def key(self, vk):
                self.events.append(vk)
                if vk == 0x2E:
                    self.sheet.values[self.sheet.selected-1] = ""
            def type_text(self, text):
                self.events.append(text)
                self.sheet.values[self.sheet.selected-1] = text[1:]
        sheet = Sheet()
        keys = Keys(sheet)
        repair_row(sheet, keys, ["001", "A  B"], 103)
        self.assertEqual(sheet.selections, [(103, 2)])
        self.assertEqual(keys.events, [0x2E, 0x71, "'A  B", 0x0D])

    def test_typing_settings_restored_on_error(self):
        from types import SimpleNamespace
        attrs = dict(ReplaceText=True, CorrectSentenceCap=True, CorrectTwoInitialCaps=True,
                     CorrectDays=True, CorrectCapsLock=True)
        app = SimpleNamespace(EnableAutoComplete=True, AutoCorrect=SimpleNamespace(**attrs))
        with self.assertRaises(RuntimeError):
            with typing_settings(app):
                self.assertFalse(app.EnableAutoComplete)
                self.assertFalse(app.AutoCorrect.ReplaceText)
                raise RuntimeError("stop")
        self.assertTrue(app.EnableAutoComplete)
        self.assertTrue(app.AutoCorrect.ReplaceText)

    def test_formula_layout(self):
        f = formulas(12)
        self.assertEqual(len(f), 10)
        self.assertIn('D12', f[0])
        self.assertIn('E12', f[1])
        self.assertIn('M12-L12', f[5])
        self.assertIn('Q12/M12', f[6])
        self.assertEqual(f[9], '=NOT(ISNUMBER(P12))')

if __name__ == "__main__":
    unittest.main()
