from pathlib import Path
import os
from tempfile import TemporaryDirectory
import unittest

import pandas as pd
from openpyxl import load_workbook

import Air_TenderSummary as summary


class TenderSummaryTests(unittest.TestCase):
    def test_selects_lowest_cost_even_when_ranking_is_worse(self):
        first = {"score": 1.0}
        second = {"score": 2.0}
        scenarios = [("1", first, 300.0), ("2", None, None), ("3", second, 200.0)]
        self.assertEqual(summary.select_best(scenarios), ("3", second, 200.0))
        self.assertIsNone(summary.select_best([("2", None, None)]))
        self.assertEqual(summary.select_best([("1", first, 200.0), ("3", second, 200.0)])[0], "1")

    def test_exports_candidates_and_selected_auditable_formulas(self):
        flows = pd.DataFrame([{
            "key": "flow", "group_id": 1, "axis_key": "axis", "country": "CN",
            "region": "ASIA", "volume": 100.0,
        }])
        history = {"flow": {"DHL_B": {"rate": 5.0}}}
        offers = {"flow": {
            "DHL": {"name": "DHL", "rate": 3.0, "rank": 1, "frequency_weighted": 2.0,
                    "transit_weighted": 4.0, "missing_services": (), "row": 4},
            "NEW": {"name": "NEW", "rate": 2.0, "rank": 2, "frequency_weighted": 1.0,
                    "transit_weighted": 3.0, "missing_services": ("Express",), "row": 5},
        }}
        first = {"assignments": {"flow": "DHL"}, "regions": {"flow": "ASIA"}, "score": 1}
        second = {"assignments": {"flow": "NEW"}, "regions": {"flow": "ASIA"}, "score": 2}
        scenarios = [("1", first, 300.0), ("2", None, None), ("3", second, 200.0)]
        analysis = ("Mixed", summary.mixed_102070, (0.1, 0.2, 0.7), (0.1, 0.2, 0.7),
                    flows, history, offers, scenarios, summary.select_best(scenarios))
        with TemporaryDirectory() as directory:
            path = Path(directory) / "summary.xlsx"
            summary.export(path, [analysis], 0.05, "ASIA")
            formulas = load_workbook(path, data_only=False)
            values = load_workbook(path, data_only=True)
            self.assertEqual(values["Summary"]["B7"].value, "3")
            for col, expected in {"D": 200, "E": -100, "F": -1 / 3, "G": 2, "H": 1,
                                  "I": 1, "J": 100, "K": 500, "L": 200, "M": -300,
                                  "N": -0.6, "O": 1, "P": 1}.items():
                self.assertAlmostEqual(values["Summary"][f"{col}7"].value, expected)
                self.assertTrue(formulas["Summary"][f"{col}7"].value.startswith("="))
            self.assertEqual(formulas["Best 1"]["L7"].value, "=F7*K7")
            self.assertEqual(formulas["Best 1"]["O7"].value, "=F7*N7")
            self.assertEqual(values["Best 1"]["T7"].value, "Historical: current offer")
            self.assertEqual(formulas["Candidate audit"]["N2"].value, "=H2*M2")
            self.assertEqual(formulas["Candidate audit"]["N3"].value, "=H3*M3")
            self.assertEqual(values["Scenario comparison"]["C3"].value, "BLOCKED / INFEASIBLE")
            self.assertEqual(values["Scenario comparison"]["F4"].value, "YES")
            self.assertEqual(len(formulas["Summary"]._charts), 1)
            formulas.close()
            values.close()

    @unittest.skipUnless(os.name == "nt", "Excel PivotTables require Windows and Microsoft Excel")
    def test_pivots_filter_history_and_use_aggregate_variation(self):
        flows = pd.DataFrame([
            {"key": key, "group_id": i, "axis_key": key, "country": "CN",
             "region": "ASIA", "volume": volume}
            for i, (key, volume) in enumerate((("a", 100), ("b", 100), ("c", 10)), 1)
        ])
        history = {"a": {"DHL_B": {"rate": 1}}, "b": {"DHL_B": {"rate": 9}}, "c": {}}
        offers = {key: {"DHL": {"name": "DHL", "rate": rate, "rank": 1,
                                "frequency_weighted": 2, "transit_weighted": 4,
                                "missing_services": (), "row": i + 3}}
                  for i, (key, rate) in enumerate((("a", 2), ("b", 9), ("c", 100)), 1)}
        solution = {"assignments": {key: "DHL" for key in ("a", "b", "c")},
                    "regions": {key: "ASIA" for key in ("a", "b", "c")}, "score": 1}
        scenarios = [("1", solution, 2100)]
        analysis = ("Mixed", summary.mixed_102070, (0.1, 0.2, 0.7), (0.1, 0.2, 0.7),
                    flows, history, offers, scenarios, scenarios[0])
        with TemporaryDirectory() as directory:
            path = Path(directory) / "summary.xlsx"
            summary.export(path, [analysis], 0.05, "ASIA")
            summary.create_pivots(path, [analysis])
            workbook = load_workbook(path, data_only=True)
            sheet = workbook["Best 1"]
            self.assertEqual(len(sheet._pivots), 2)
            self.assertEqual(sheet._pivots[0].cache.cacheSource.worksheetSource.sheet, "Best 1")
            self.assertEqual(sheet["C15"].value, 2100)
            self.assertEqual(sheet["D15"].value, 1)
            self.assertEqual(sheet["M15"].value, 1100)
            self.assertEqual(sheet["N15"].value, 1000)
            self.assertAlmostEqual(sheet["O15"].value, 0.1)
            self.assertEqual(sheet["K12"].value, "Historical: current offer")
            workbook.close()

    @unittest.skipUnless(os.name == "nt", "Excel PivotTables require Windows and Microsoft Excel")
    def test_empty_historical_pivot_is_explicit(self):
        flows = pd.DataFrame([{"key": "flow", "group_id": 1, "axis_key": "axis",
                               "country": "CN", "region": "ASIA", "volume": 100.0}])
        history = {"flow": {}}
        offers = {"flow": {"DHL": {"name": "DHL", "rate": 3.0, "rank": 1,
                                     "frequency_weighted": 2.0, "transit_weighted": 4.0,
                                     "missing_services": (), "row": 4}}}
        solution = {"assignments": {"flow": "DHL"}, "regions": {"flow": "ASIA"}, "score": 1}
        scenarios = [("1", solution, 300.0)]
        analysis = ("Mixed", summary.mixed_102070, (0.1, 0.2, 0.7), (0.1, 0.2, 0.7),
                    flows, history, offers, scenarios, scenarios[0])
        with TemporaryDirectory() as directory:
            path = Path(directory) / "summary.xlsx"
            summary.export(path, [analysis], 0.05, "ASIA")
            summary.create_pivots(path, [analysis])
            workbook = load_workbook(path, data_only=True)
            sheet = workbook["Best 1"]
            self.assertEqual(len(sheet._pivots), 2)
            self.assertEqual(sheet["J13"].value, "No eligible flows")
            self.assertEqual(sheet["O13"].value, "N/A")
            workbook.close()

    def test_missing_baseline_and_historical_comparisons_are_not_invented(self):
        flows = pd.DataFrame([{"key": "flow", "group_id": 1, "axis_key": "axis",
                               "country": "CN", "region": "ASIA", "volume": 100.0}])
        history = {"flow": {}}
        offers = {"flow": {"DHL": {"name": "DHL", "rate": 3.0, "rank": 1,
                                     "frequency_weighted": 2.0, "transit_weighted": 4.0,
                                     "missing_services": (), "row": 4}}}
        solution = {"assignments": {"flow": "DHL"}, "regions": {"flow": "ASIA"}, "score": 1}
        scenarios = [("1", None, None), ("3", solution, 300.0)]
        analysis = ("Mixed", summary.mixed_102070, (0.1, 0.2, 0.7), (0.1, 0.2, 0.7),
                    flows, history, offers, scenarios, summary.select_best(scenarios))
        with TemporaryDirectory() as directory:
            path = Path(directory) / "summary.xlsx"
            summary.export(path, [analysis], 0.05, "ASIA")
            values = load_workbook(path, data_only=True)
            self.assertEqual([values["Summary"][f"{col}7"].value for col in ("E", "F", "M", "N")],
                             ["#N/A"] * 4)
            self.assertEqual(values["Summary"]["O7"].value, 0)
            values.close()


if __name__ == "__main__":
    unittest.main()
