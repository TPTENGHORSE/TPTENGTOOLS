import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

import Historic_TT_All_Charts as charts
import Historic_TT_Executive_All as executive_all
import Historic_TT_Executive_Charts as executive
import Historic_TT_Executive_Complete as complete
import Historic_TT_vs_Best2 as comparison


class AllComparisonChartsTests(unittest.TestCase):
    @unittest.skipUnless(os.name == "nt", "Chart generation requires Windows and Excel")
    def test_paginates_all_valid_comparisons_and_skips_unmatched(self):
        with TemporaryDirectory() as directory:
            source = Path(directory) / "source.xlsx"
            executive_source = Path(directory) / "executive.xlsx"
            output = Path(directory) / "all_charts.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = comparison.SHEET
            sheet.append(["Comparison"])
            sheet.append([])
            sheet.append(comparison.HEADERS)
            for index in range(1, 14):
                matched = index not in (2, 8)
                gap = index - 6
                sheet.append([
                    "India>Chile", "ASIA", f"FF {index}", 2, 8, 1, 8,
                    '=""' if index == 1 else 1,
                    2, 0, 0, 0, index, f"India>Chile_Flow {index}", "DSV",
                    8 + gap, gap, '=""' if index == 1 else gap / 8,
                    "Country-axis match" if matched else "No BEST2 match", "source",
                ])
            sheet.auto_filter.ref = "A3:T16"
            book.save(source)
            book.close()

            executive.create_report(source, executive_source)
            charts.create_report(executive_source, output)
            result = load_workbook(output, data_only=True)
            data = result[charts.DATA_SHEET]
            expected = [index + 3 for index in range(1, 14) if index not in (2, 8)]
            self.assertEqual([data.cell(row, 11).value for row in range(8, 19)], expected)
            self.assertIsNone(data.cell(19, 11).value)
            self.assertEqual(data.cell(8, 5).value, -5)
            self.assertEqual(data.cell(18, 5).value, 7)
            self.assertEqual(data.cell(8, 19).value, "#N/A")
            self.assertEqual(len(result["All charts 1"]._charts), 2)
            self.assertEqual(len(result["All charts 2"]._charts), 2)
            result.close()

            consolidated = Path(directory) / "executive_all.xlsx"
            executive_all.create_report(output, consolidated)
            result = load_workbook(consolidated, data_only=True)
            executive_sheet = result["Executive charts"]
            self.assertEqual(len(executive_sheet._charts), 6)
            self.assertEqual(
                executive_sheet._charts[2].series[0].cat.strRef.f,
                "'All comparison data'!$B$8:$B$17",
            )
            self.assertEqual(
                executive_sheet._charts[4].series[0].cat.strRef.f,
                "'All comparison data'!$B$18:$B$20",
            )
            self.assertEqual(len(result["All charts 1"]._charts), 2)
            result.close()

            final = Path(directory) / "complete.xlsx"
            complete.create_report(consolidated, final)
            result = load_workbook(final, data_only=True)
            sheet = result["Executive charts"]
            self.assertEqual([sheet.cell(row, 11).value for row in range(8, 19)], expected)
            self.assertIsNone(sheet.cell(19, 11).value)
            self.assertIsNone(sheet.cell(8, 8).value)
            self.assertIsNone(sheet.cell(8, 6).value)
            self.assertEqual(sheet.cell(8, 1).value, "Faster")
            self.assertEqual(sheet.cell(12, 1).value, "Equal")
            self.assertEqual(sheet.cell(18, 1).value, "Slower")
            self.assertEqual(sheet["D7"].value, "BEST2 TT days")
            self.assertEqual(len(sheet._charts), 1)
            self.assertEqual(sheet._charts[0].series[0].cat.strRef.f, "'Executive charts'!$B$8:$B$20")
            self.assertEqual(len(result["All charts 1"]._charts), 2)
            result.close()


if __name__ == "__main__":
    unittest.main()
