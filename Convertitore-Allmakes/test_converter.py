from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook

from converter import ConversionError, read_allmakes, write_atomic


class ConverterTest(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)
        self.path = self.folder / "riepilogo.xlsx"

    def workbook(self, amount="EUR 32.16", total="EUR 48.26", quantity=2):
        workbook = Workbook()
        sheet = workbook.active
        # Intestazioni spostate e colonne riordinate rispetto al campione.
        sheet.append(["Allmakes"])
        sheet.append([])
        sheet.append(["Cliente", "QTY", "Goods Invoiced", "Part No", "Advice No"])
        sheet.append(["Landyparts", quantity, amount, " 0001.A ", "00756078"])
        sheet.append(["Landyparts", 1, "EUR 16.10", "0001.A", "00756078"])
        sheet.append([])
        sheet.append(["TOTALS", None, total])
        workbook.save(self.path)
        workbook.close()

    def test_exact_cube_bytes_and_duplicate_code(self):
        self.workbook()
        result = read_allmakes(self.path)
        self.assertEqual(result.reference, "00756078")
        self.assertEqual(result.quantity, 3)
        self.assertEqual(result.cube_bytes(), b"0001.A;2;16,08\r\n0001.A;1;16,10\r\n")

    def test_wrong_currency(self):
        self.workbook(amount="GBP 27.02")
        with self.assertRaisesRegex(ConversionError, "Riga Excel 4"):
            read_allmakes(self.path)

    def test_price_needs_more_than_two_decimals(self):
        self.workbook(amount="EUR 32.15")
        with self.assertRaisesRegex(ConversionError, "due decimali"):
            read_allmakes(self.path)

    def test_missing_quantity(self):
        self.workbook(quantity=None)
        with self.assertRaisesRegex(ConversionError, "quantità"):
            read_allmakes(self.path)

    def test_footer_mismatch(self):
        self.workbook(total="EUR 48.25")
        with self.assertRaisesRegex(ConversionError, "differisce"):
            read_allmakes(self.path)

    def test_other_workbook_layout(self):
        workbook = Workbook()
        workbook.active.title = "Customs"
        workbook.active.append(["InvoiceCurrency"])
        workbook.create_sheet("Packages").append(["Quantity", "Value"])
        workbook.save(self.path)
        workbook.close()
        with self.assertRaisesRegex(ConversionError, "Customs/Packages"):
            read_allmakes(self.path)

    def test_corrupt_file(self):
        self.path.write_bytes(b"not an xlsx")
        with self.assertRaisesRegex(ConversionError, "danneggiato"):
            read_allmakes(self.path)

    def test_failed_replace_preserves_previous_file(self):
        destination = self.folder / "allmakes-cube.txt"
        destination.write_bytes(b"previous")
        with patch.object(Path, "replace", side_effect=PermissionError):
            with self.assertRaises(PermissionError):
                write_atomic(destination, b"new")
        self.assertEqual(destination.read_bytes(), b"previous")
        self.assertEqual(list(self.folder.iterdir()), [destination])


if __name__ == "__main__":
    unittest.main()
