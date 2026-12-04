from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import pandas as pd
from openpyxl import Workbook, load_workbook

import Air_tender_Eco as tender


def create_source(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "3_Analysis"
    for cell, value in {"O1": 1, "P1": 0, "Q1": 0, "AA2": 1, "AB2": 0, "AC2": 0}.items():
        sheet[cell] = value
    for i in range(1, 44):
        row = i + 3
        values = {
            "A": f"flow_{i}", "B": "CN", "C": f"axis_{i}", "D": "ASIA", "E": i,
            "F": "Regular", "G": f"axis_{i}", "H": "shipper", "I": "DHL",
            "J": "PVG", "K": "MAD", "L": 3, "O": 2, "Q": 7, "R": 8,
            "T": 2, "U": 3, "X": 1, "AA": 1, "AD": 1, "AE": 1, "AF": 300,
        }
        for column, value in values.items():
            sheet[f"{column}{row}"] = value
    workbook.save(path)
    workbook.close()


class EconomyTenderTests(unittest.TestCase):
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
        regions = {str(i): f"R{i}" for i in range(4)}
        first_three = {str(i): f"R{i}" for i in range(3)}
        self.assertIsNotNone(tender.solve(flows.iloc[:3], offers, {}, first_three))
        self.assertIsNone(tender.solve(flows, offers, {}, regions))

    def test_provider_cannot_cover_four_model_subregions(self):
        flows = pd.DataFrame([
            {"key": str(i), "country": str(i), "region": "ASIA", "volume": 1.0}
            for i in range(4)
        ])
        offers = {str(i): {"A": {"rank": 1}} for i in range(4)}
        regions = {str(i): f"ASIA_{i}" for i in range(4)}
        self.assertIsNone(tender.solve(flows, offers, {}, regions))

    def test_reads_economy_price_and_service(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "source.xlsx"
            create_source(path)
            flows, offers = tender.read_data(path)
            self.assertEqual(len(flows), 43)
            offer = offers["flow_1"]["DHL"]
            self.assertEqual((offer["rate"], offer["frequency_economy"],
                              offer["transit_economy"], offer["volume"]), (3, 2, 8, 100))

    def test_rejects_non_economy_or_stale_ranking(self):
        for cell, value in (("O1", 0), ("AA2", 0.2), ("U4", 5), ("AE4", 2),
                            ("X4", 2), ("AD4", 0.8)):
            with self.subTest(cell=cell), TemporaryDirectory() as directory:
                path = Path(directory) / "source.xlsx"
                create_source(path)
                workbook = load_workbook(path)
                workbook["3_Analysis"][cell] = value
                workbook.save(path)
                workbook.close()
                with self.assertRaises(ValueError):
                    tender.read_data(path)

    def test_export_uses_economy_columns_and_preserves_auditable_summary(self):
        flows = pd.DataFrame([{
            "key": "k", "group_id": 1, "axis_key": "axis", "country": "CN",
            "region": "ASIA", "volume": 100.0,
        }])
        history = {"k": {"DHL_B": {"rank": 4.0, "rate": 2.0}}}
        offers = {"k": {"DHL": {"name": "DHL", "rank": 2.0, "rate": 3.0, "row": 4,
                                 "frequency_economy": 2, "transit_economy": 8}}}
        solution = {"assignments": {"k": "DHL"}, "regions": {"k": "ASIA"},
                    "score": 2.0, "specialist": None}
        with TemporaryDirectory() as directory:
            path = Path(directory) / "result.xlsx"
            tender.export(path, flows, history, offers, [("1_Score_puro", solution, [])], 0.05)
            formulas = load_workbook(path, data_only=False)
            values = load_workbook(path, data_only=True)
            sheet = formulas["1_Score_puro"]
            self.assertEqual((sheet["H7"].value, sheet["I7"].value),
                             ("Frecuencia Economy por semana", "TT Economy dias"))
            self.assertEqual((sheet["H8"].value, sheet["I8"].value), (2, 8))
            self.assertEqual(sheet["L8"].value, "=F8*K8")
            self.assertEqual(values["Resumen ejecutivo"]["C7"].value, 300)
            self.assertEqual(values["Resumen ejecutivo"]["J7"].value, 200)
            self.assertEqual(len(formulas["Resumen ejecutivo"]._charts), 2)
            formulas.close()
            values.close()


if __name__ == "__main__":
    unittest.main()
