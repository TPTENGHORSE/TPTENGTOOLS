from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook

import Historic_TT_vs_Best2 as comparison


class HistoricVsBest2Tests(unittest.TestCase):
    def test_multiple_flows_and_unmatched_axis(self):
        groups = [("China>Spain", "DHL GF"), ("Korea>Brazil", "K&N")]
        offers = [
            {"group_id": i, "flow": f"China>Spain_Facility {i}", "ff": "DSV",
             "transit": i + 2, "source_row": i + 20, "best2_row": i + 6}
            for i in (1, 2)
        ]
        rows = comparison.comparison_rows(groups, {"China>Spain": offers})
        self.assertEqual(len(rows), 3)
        self.assertEqual([row[12] for row in rows], ["=$V$4", "=$V$5", None])
        self.assertEqual([row[2] for row in rows], ["DHL GF", "DHL GF", "K&N"])
        self.assertIn('ShipmentData[Axis],$A4', rows[0][4])
        self.assertIn('ShipmentData[FF],$C4', rows[0][4])
        self.assertIn('"Express"', rows[0][8])
        self.assertIn('"Normal"', rows[0][9])
        self.assertIn('"Economy"', rows[0][10])
        self.assertIn('P4-E4', rows[0][16])
        self.assertIn('E4=0', rows[0][17])
        self.assertIn('$Y$4', rows[0][15])
        self.assertIn("No BEST2 match", rows[2][18])

    def test_reads_tender_rows_only_and_keeps_each_facility(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "best.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Best 2"
            sheet["A1"] = "Express"
            sheet.append([])
            for _ in range(3):
                sheet.append([])
            sheet.append(["Group ID", "Flow", "Awarded provider", "Transit days", "Source row", "Integrity"])
            sheet.append([1, "Brasil>Spain_Facility 1", "DHL", 5, 12, "Complete"])
            sheet.append([2, "Brazil>Spain_Facility 2", "DSV", 6, 20, "Complete"])
            sheet.append(["TOTAL"])
            sheet.append(["Pivot content"])
            workbook.save(path)
            workbook.close()
            offers = comparison.read_best2(path)
            self.assertEqual([offer["group_id"] for offer in offers["Brazil>Spain"]], [1, 2])
            self.assertEqual(offers["Brazil>Spain"][0]["best2_row"], 7)

    def test_incomplete_tender_offer_is_rejected(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "best.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Best 2"
            sheet["A1"] = "Express"
            sheet.append([])
            for _ in range(3):
                sheet.append([])
            sheet.append(["Group ID", "Flow", "Awarded provider", "Transit days", "Source row", "Integrity"])
            sheet.append([1, "China>Spain_Facility", "DHL", 5, 12, "Incomplete: Express"])
            sheet.append(["TOTAL"])
            workbook.save(path)
            workbook.close()
            with self.assertRaisesRegex(ValueError, "incomplete BEST2"):
                comparison.read_best2(path)


if __name__ == "__main__":
    unittest.main()
