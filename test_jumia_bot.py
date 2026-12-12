import csv
import tempfile
import unittest
from pathlib import Path
from jumia_bot import HEADERS, read_data, keyboard_safe, entry_batches, raw_equal, formulas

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

    def test_keyboard_safety(self):
        self.assertTrue(keyboard_safe(["name", "EGP 1,200.00", "20%", "العربية"]))
        for value in ['=1+1', 'a\nb', 'a\tb', 'a"b', ' a', "'a"]:
            self.assertFalse(keyboard_safe([value]))

    def test_order_and_batch_limits(self):
        rows = [["a"], ["b"], ['c"d'], ["e"], ["f"], ["g"]]
        result = list(entry_batches(rows, 2, True))
        self.assertEqual([i for i, _, _ in result], [1, 3, 4, 6])
        self.assertEqual([v for _, block, _ in result for v in block], rows)
        self.assertEqual([k for _, _, k in result], [True, False, True, True])
        self.assertTrue(all(not key for _, _, key in entry_batches(rows, 2, False)))

    def test_raw_comparison(self):
        self.assertTrue(raw_equal((("001", None),), [["001", ""]]))
        self.assertFalse(raw_equal(((1, None),), [["001", ""]]))
        self.assertFalse(raw_equal(None, [["001"]]))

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
