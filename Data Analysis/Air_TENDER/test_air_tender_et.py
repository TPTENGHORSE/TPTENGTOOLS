from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import pandas as pd
from openpyxl import load_workbook

import Air_tender_ET as tender
from test_air_tender_eco import create_source


class ExpressTenderTests(unittest.TestCase):
    def test_one_supplier_per_original_region_even_after_split(self):
        flows = pd.DataFrame([
            {"key": "a", "country": "CN", "region": "ASIA", "volume": 2.0},
            {"key": "b", "country": "JP", "region": "ASIA", "volume": 1.0},
        ])
        offers = {"a": {"A": {"rank": 1}, "B": {"rank": 3}},
                  "b": {"A": {"rank": 3}, "B": {"rank": 1}}}
        result = tender.solve(flows, offers, {}, {"a": "ASIA_A", "b": "ASIA_B"})
        self.assertIsNotNone(result)
        self.assertEqual(result["assignments"], {"a": "A", "b": "A"})

    def test_one_supplier_per_model_region_across_original_regions(self):
        flows = pd.DataFrame([
            {"key": "a", "country": "CN", "region": "ASIA", "volume": 1.0},
            {"key": "b", "country": "FR", "region": "EUROPE", "volume": 1.0},
        ])
        offers = {"a": {"A": {"rank": 1}}, "b": {"B": {"rank": 1}}}
        self.assertIsNone(tender.solve(flows, offers, {}, {"a": "MODEL", "b": "MODEL"}))

    def test_provider_can_cover_three_but_not_four_regions(self):
        flows = pd.DataFrame([
            {"key": str(i), "country": str(i), "region": f"R{i}", "volume": 1.0}
            for i in range(4)
        ])
        offers = {str(i): {"A": {"rank": 1}} for i in range(4)}
        three = {str(i): f"R{i}" for i in range(3)}
        four = {str(i): f"R{i}" for i in range(4)}
        self.assertIsNotNone(tender.solve(flows.iloc[:3], offers, {}, three))
        self.assertIsNone(tender.solve(flows, offers, {}, four))
        flows["region"] = "ASIA"
        self.assertIsNone(tender.solve(flows, offers, {}, four))

    def test_express_configuration_and_cached_values(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "source.xlsx"
            create_source(path)
            with self.assertRaisesRegex(ValueError, "Express"):
                tender.read_data(path)
            workbook = load_workbook(path)
            sheet = workbook["3_Analysis"]
            for cell, value in {"O1": 0, "Q1": 1, "AA2": 0, "AB2": 0, "AC2": 1}.items():
                sheet[cell] = value
            for row in range(4, 47):
                for col, value in {"N": 4, "U": 4, "Z": 1, "AC": 0.5,
                                   "AD": 0.5, "AF": 400}.items():
                    sheet[f"{col}{row}"] = value
            for col in range(1, 33):
                sheet.cell(47, col).value = sheet.cell(4, col).value
            sheet["I47"], sheet["N47"], sheet["U47"] = "DSV", None, 0
            workbook.save(path)
            workbook.close()
            flows, offers = tender.read_data(path)
            self.assertEqual(len(flows), 43)
            offer = offers["flow_1"]["DHL"]
            self.assertNotIn("DSV", offers["flow_1"])
            self.assertEqual((offer["rate"], offer["frequency_express"],
                              offer["transit_express"], offer["volume"]), (4, 7, 2, 100))
            workbook = load_workbook(path)
            workbook["3_Analysis"]["U4"] = 3
            workbook.save(path)
            workbook.close()
            with self.assertRaisesRegex(ValueError, "no coincide con Express"):
                tender.read_data(path)


if __name__ == "__main__":
    unittest.main()
