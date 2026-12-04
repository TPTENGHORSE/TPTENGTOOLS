from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import pandas as pd
from openpyxl import Workbook, load_workbook

import Air_tender_NoFR as tender


def create_source(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "3_Analysis"
    for cell, value in {"O1": 0.1, "P1": 0.2, "Q1": 0.7,
                        "AA2": 0.5, "AB2": 0.15, "AC2": 0.35}.items():
        sheet[cell] = value
    for i in range(1, 44):
        row = i + 3
        values = {
            "A": f"flow_{i}", "B": "CN", "C": f"axis_{i}", "D": "ASIA",
            "E": i, "F": "Regular", "G": f"axis_{i}", "H": "shipper",
            "I": "DHL", "J": "PVG", "K": "MAD",
            "L": 3, "M": 5, "N": 10, "O": 2, "P": 4, "Q": 6,
            "R": 8, "S": 6, "T": 4, "U": 8.3, "V": 5.2, "W": 4.8,
            "AA": 0.8, "AB": 0.4, "AC": 0.6, "AD": 0.67, "AE": 1, "AF": 830,
        }
        if i == 1:
            values.update({"N": None, "Q": None, "T": None, "U": 1.3,
                           "V": 1, "W": 2, "AF": 130})
        for column, value in values.items():
            sheet[f"{column}{row}"] = value
    workbook.save(path)
    workbook.close()


class NoRankingTenderTests(unittest.TestCase):
    def test_reads_source_without_score_or_ranking(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "source.xlsx"
            create_source(path)
            workbook = load_workbook(path)
            sheet = workbook["3_Analysis"]
            for cell in ("AA2", "AB2", "AC2", "AA4", "AB4", "AC4", "AD4", "AE4"):
                sheet[cell] = None
            workbook.save(path)
            workbook.close()
            flows, history = tender.read_data(path)
            offer = tender.current_offers(history)["flow_1"]["DHL"]
            self.assertEqual(len(flows), 43)
            self.assertEqual((offer["rate"], offer["frequency_weighted"],
                              offer["transit_weighted"]), (1.3, 1, 2))
            self.assertEqual(offer["missing_services"], ("Express",))

    def test_optimizes_cost_and_retains_incumbent_at_margin_boundary(self):
        flows = pd.DataFrame([{"key": "a", "country": "CN", "region": "ASIA", "volume": 100}])
        regions = {"a": "ASIA"}
        history = {"a": {"DHL_B": {"rate": 100}}}
        offers = {"a": {"DHL": {"rate": 110}, "NEW": {"rate": 95}}}
        unrestricted = tender.solve(flows, offers, history, regions)
        retained = tender.solve(flows, offers, history, regions, retain=0.05)
        self.assertEqual(unrestricted["assignments"]["a"], "NEW")
        self.assertEqual(retained["assignments"]["a"], "DHL")
        offers["a"]["NEW"]["rate"] = 94
        improved = tender.solve(flows, offers, history, regions, retain=0.05)
        self.assertEqual(improved["assignments"]["a"], "NEW")
        self.assertEqual(improved["average_rate"], 94)

    def test_new_flows_and_region_rules_remain_in_force(self):
        flows = pd.DataFrame([
            {"key": "a", "country": "CN", "region": "ASIA", "volume": 2},
            {"key": "b", "country": "JP", "region": "ASIA", "volume": 1},
        ])
        offers = {"a": {"A": {"rate": 1}, "B": {"rate": 3}},
                  "b": {"A": {"rate": 3}, "B": {"rate": 1}}}
        result = tender.solve(flows, offers, {"a": {}, "b": {}},
                              {"a": "ASIA_A", "b": "ASIA_B"}, retain=0.05)
        self.assertEqual(result["assignments"], {"a": "A", "b": "A"})

    def test_export_formulas_and_incomplete_offer_summary(self):
        with TemporaryDirectory() as directory:
            source = Path(directory) / "source.xlsx"
            output = Path(directory) / "result.xlsx"
            create_source(source)
            flows, history = tender.read_data(source)
            offers = tender.current_offers(history)
            solution = {
                "assignments": {key: "DHL" for key in flows["key"]},
                "regions": {key: "ASIA" for key in flows["key"]},
                "average_rate": sum(f.volume * offers[f.key]["DHL"]["rate"]
                                    for f in flows.itertuples(index=False)) / flows["volume"].sum(),
                "specialist": None,
            }
            tender.export(output, flows, history, offers, [("1_Coste_minimo", solution, [])], 0.05)
            formulas = load_workbook(output, data_only=False)
            values = load_workbook(output, data_only=True)
            sheet = formulas["1_Coste_minimo"]
            self.assertEqual((sheet["H8"].value, sheet["I8"].value, sheet["J8"].value), (1, 2, 1.3))
            self.assertEqual(sheet["K8"].value, "=F8*J8")
            self.assertEqual(sheet["S8"].value, "Incompleta: Express")
            self.assertIn("$S$8:$S$50", formulas["Resumen ejecutivo"]["O7"].value)
            self.assertEqual(values["Resumen ejecutivo"]["O7"].value, 1)
            self.assertAlmostEqual(values["Resumen ejecutivo"]["F7"].value, solution["average_rate"])
            self.assertEqual(len(formulas["Resumen ejecutivo"]._charts), 2)
            formulas.close()
            values.close()


if __name__ == "__main__":
    unittest.main()
