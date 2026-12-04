import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

import Historic_TT_Executive_Charts as executive
import Historic_TT_vs_Best2 as comparison


class ExecutiveChartsTests(unittest.TestCase):
    @unittest.skipUnless(os.name == "nt", "Chart generation requires Windows and Excel")
    def test_ranking_ties_missing_sides_and_unmatched_rows(self):
        with TemporaryDirectory() as directory:
            source = Path(directory) / "comparison.xlsx"
            output = Path(directory) / "executive.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = comparison.SHEET
            sheet.append(["Comparison"])
            sheet.append([])
            sheet.append(comparison.HEADERS)
            for index, (gap, status) in enumerate(
                [(-4, "Country-axis match"), (-4, "Country-axis match"),
                 (-1, "Country-axis match"), (0, "Country-axis match"),
                 (3, "Country-axis match"), (2, "Country-axis match"),
                 (-99, "No BEST2 match")], 1
            ):
                sheet.append([
                    "China>Spain", "ASIA", f"FF {index}", 2, 100, 1, 100, 1,
                    2, 0, 0, 0, index, f"China>Spain_Flow {index}", "DSV",
                    100 + gap, gap, gap / 100, status, "source",
                ])
            sheet.auto_filter.ref = "A3:T10"
            book.save(source)
            book.close()

            executive.create_report(source, output)
            result = load_workbook(output, data_only=True)
            data = result[executive.SHEET]
            self.assertEqual([data.cell(row, 5).value for row in range(8, 13)], [-4, -4, -1, None, None])
            self.assertEqual([data.cell(row, 11).value for row in range(8, 11)], [4, 5, 6])
            self.assertEqual([data.cell(row, 5).value for row in range(13, 18)], [3, 2, None, None, None])
            self.assertEqual([data.cell(row, 11).value for row in range(13, 15)], [8, 9])
            self.assertEqual(len(data._charts), 2)
            result.close()


if __name__ == "__main__":
    unittest.main()
