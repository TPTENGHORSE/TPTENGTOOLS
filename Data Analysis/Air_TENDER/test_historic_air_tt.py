from datetime import datetime
from pathlib import Path
from statistics import stdev
from tempfile import TemporaryDirectory
import unittest

import pandas as pd
from openpyxl import Workbook, load_workbook

import Historic_Air_TT as analysis


def shipment(service, shipment_id, ff, pickup, arrival, days, axis="China>Spain"):
    return [service, shipment_id, "Customer", ff, "Origin", "Destination", "PVG", "MAD",
            pickup, arrival, days, axis]


class HistoricAirTransitTests(unittest.TestCase):
    def test_service_mapping_does_not_invent_unknown_categories(self):
        for value in (" Express ", "spot", "TENDER"):
            self.assertEqual(analysis.normalize_service(value), "Express")
        self.assertEqual(analysis.normalize_service("ECONOMY"), "Economy")
        self.assertEqual(analysis.normalize_service("normal"), "Normal")
        self.assertEqual(analysis.normalize_service("Standard"), "Unclassified")
        self.assertEqual(analysis.normalize_service(None), "Express")
        self.assertEqual(analysis.normalize_service("  "), "Express")

    def test_axis_normalization_and_unmapped_origin(self):
        self.assertEqual(analysis.normalize_axis(" Japon > Brazil "), ("Japan>Brazil", "ASIA"))
        self.assertEqual(analysis.normalize_axis("Turkey>Brazil"), ("Turkey>Brazil", "EAST_EUROPE"))
        self.assertEqual(analysis.normalize_axis("UK>Brazil"), ("UK>Brazil", "WEST_EUROPE"))
        self.assertEqual(analysis.normalize_axis("Unknown>Brazil"), ("Unknown>Brazil", "Unclassified"))
        self.assertEqual(analysis.normalize_axis(None), ("Unclassified", "Unclassified"))

    def test_validation_trends_and_export(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "input.xlsx"
            output = Path(directory) / "output.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "Tracker"
            sheet.append(analysis.HEADERS)
            sheet.append(shipment("Spot", 1, "DHL", datetime(2026, 1, 1), datetime(2026, 1, 3), 2))
            sheet.append(shipment("Tender", 2, "DHL", datetime(2026, 2, 1), datetime(2026, 2, 5), 4))
            sheet.append(shipment("Standard", 3, "DHL", datetime(2026, 4, 1), datetime(2026, 4, 1), 0))
            sheet.append(shipment(None, 4, "NE", datetime(2026, 4, 1), datetime(2026, 4, 2), 1))
            sheet.append(shipment("Normal", 5, "DHL", datetime(2026, 4, 1), datetime(2026, 4, 2), 4))
            sheet.append(shipment("Express", 6, "DHL", datetime(2026, 4, 2), datetime(2026, 4, 1), -1))
            book.save(path)
            book.close()

            valid, issues = analysis.read_shipments(path)
            self.assertEqual(len(valid), 4)
            self.assertEqual((issues["Status"] == "Excluded").sum(), 2)
            self.assertEqual((valid["Service"] == "Unclassified").sum(), 1)
            self.assertEqual(valid.loc[valid["ID"] == 1, "Service"].iloc[0], "Express")
            blank_service = valid.loc[valid["ID"] == 4].iloc[0]
            self.assertEqual((blank_service["FF"], blank_service["FF as provided"], blank_service["Service"]),
                             ("Nippon Express", "NE", "Express"))
            summary = analysis.summarize(valid, ["FF"]).set_index("FF")
            self.assertEqual(summary.loc["DHL", "Shipments"], 3)
            self.assertAlmostEqual(summary.loc["DHL", "Average days"], 4.0)
            self.assertEqual(summary.loc["DHL", "Min days"], 2)
            self.assertEqual(summary.loc["DHL", "Max days"], 6)
            self.assertAlmostEqual(summary.loc["DHL", "Std dev (days)"], 2.0)
            self.assertTrue(pd.isna(summary.loc["Nippon Express", "Std dev (days)"]))
            self.assertTrue(pd.isna(summary.loc["DHL", "Change vs previous month"]))
            by_service = analysis.summarize(valid, ["FF", "Service"]).set_index(["FF", "Service"])
            self.assertEqual(by_service.loc[("DHL", "Express"), "Change vs previous month"], 2)

            analysis.export_report(output, path, valid, issues)
            report = load_workbook(output)
            self.assertEqual(len(report["FF summary"]._charts), 1)
            self.assertEqual(len(report["Service chart"]._charts), 1)
            self.assertEqual(len(report["Trend chart"]._charts), 1)
            self.assertEqual(len(report["Axis summary"]._charts), 1)
            self.assertEqual(len(report["Origin area summary"]._charts), 1)
            self.assertEqual(report["Axis summary"]["A4"].value, "China>Spain")
            self.assertIn("Country mapping", report["Axis summary"]["B4"].value)
            self.assertIn("ShipmentData", report["Axis summary"]["C4"].value)
            self.assertEqual(report["Origin area summary"]["A4"].value, "ASIA")
            self.assertIn("COUNTIFS", report["Origin area summary"]["B4"].value)
            self.assertIn("AVERAGEIFS", report["Axis summary"]["D4"].value)
            self.assertIn("SUMPRODUCT", report["Axis summary"]["G4"].value)
            self.assertEqual(report["Axis FF service"]["B3"].value, "Origin region")
            self.assertEqual(report["Axis monthly trend"]["B3"].value, "Origin region")
            self.assertIn("Country mapping", report["Axis monthly trend"]["B4"].value)
            self.assertEqual(report["Shipment detail"].max_row, 7)
            self.assertIn("ShipmentData", report["Shipment detail"].tables)
            self.assertIsNone(report["Shipment detail"].auto_filter.ref)
            self.assertEqual(report["Shipment detail"]["V3"].value, "Input status")
            self.assertIn("TT differs from dates", report["Shipment detail"]["V4"].value)
            self.assertIn('SEARCH(">"', report["Shipment detail"]["V4"].value)
            self.assertIn("Delivery adjustment", report["Shipment detail"]["P3"].value)
            self.assertEqual(report["Data quality"].max_row, 6)
            self.assertIn("EDATE", report["FF and service"]["K4"].value)
            self.assertIn("COUNTIFS", report["FF and service"]["I4"].value)
            self.assertIn("SUMPRODUCT", report["FF and service"]["G4"].value)
            self.assertEqual(len(report["Service chart"]._charts[0].series), 4)
            self.assertEqual(len(report["Trend chart"]._charts[0].series), 2)
            service_headers = [cell.value for cell in report["Service chart"][3]]
            express_std_col = service_headers.index("Express std dev (days)") + 1
            self.assertIn("SUMPRODUCT", report["Service chart"].cell(4, express_std_col).value)
            self.assertIn("SUMPRODUCT", report["Service chart"].cell(5, express_std_col).value)
            self.assertEqual(report["Trend chart"]["A6"].value, datetime(2026, 3, 1))
            self.assertIn("AVERAGEIFS", report["Trend chart"]["B6"].value)
            report.close()

    def test_delivery_adjustments_and_unknown_destinations(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "input.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "Tracker"
            sheet.append(analysis.HEADERS)
            pickup = datetime(2026, 1, 1)
            arrival = datetime(2026, 1, 4)
            for index, axis in enumerate(
                ["France>Brazil", "India>CHILI", "China>Spain", "Japan>Sweden",
                 "China>Unknown", None], 1
            ):
                sheet.append(shipment("Express", index, "DHL", pickup, arrival, 3, axis))
            book.save(path)
            book.close()
            valid, issues = analysis.read_shipments(path)
            self.assertEqual(list(valid["Airport transit days"]), [3.0, 3.0, 3.0, 3.0])
            self.assertEqual(list(valid["Delivery adjustment days"]), [0, 0, 2, 2])
            self.assertEqual(list(valid["Adjusted transit days"]), [3.0, 3.0, 5.0, 5.0])
            self.assertEqual(list(valid["Destination country"]), ["Brazil", "Chile", "Spain", "Sweden"])
            self.assertEqual((issues["Status"] == "Excluded").sum(), 2)
            self.assertTrue(all("destination country" in reason for reason in issues["Reason"]))
            self.assertEqual(valid["ATA"].tolist(), [arrival] * 4)
            self.assertAlmostEqual(analysis.summarize(valid, ["FF"]).iloc[0]["Average days"], 4.0)
            self.assertAlmostEqual(
                analysis.monthly_stats(valid, ["FF"]).iloc[0]["Std dev (days)"], stdev([3, 3, 5, 5])
            )


if __name__ == "__main__":
    unittest.main()
