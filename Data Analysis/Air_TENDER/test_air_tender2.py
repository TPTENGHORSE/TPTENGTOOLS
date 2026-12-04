from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import pandas as pd
from openpyxl import load_workbook

import Air_tender2 as tender


class TenderModelTests(unittest.TestCase):
    def test_retention_uses_strict_improvement_against_historical_rank(self):
        flows = pd.DataFrame([{"key": "k", "country": "CN", "volume": 100.0}])
        history = {"k": {"DHL_B": {"rank": 4.0}}}
        regions = {"k": "ASIA"}
        for rank, expected in ((3.8, "DHL"), (3.79, "New")):
            with self.subTest(rank=rank):
                offers = {"k": {"DHL": {"rank": 8.0}, "New": {"rank": rank}}}
                result = tender.solve(flows, offers, history, regions, retain=0.05)
                self.assertIsNotNone(result)
                self.assertEqual(result["assignments"]["k"], expected)

    def test_new_flows_and_missing_current_incumbent_are_eligible(self):
        flows = pd.DataFrame([
            {"key": "missing", "group_id": 1, "country": "CN", "volume": 1.0},
            {"key": "no_bid", "group_id": 2, "country": "CN", "volume": 1.0},
        ])
        history = {"missing": {}, "no_bid": {"DHL_B": {"rank": 4.0}}}
        offers = {"missing": {"Other": {"rank": 9.0}},
                  "no_bid": {"Other": {"rank": 3.0}}}
        self.assertEqual(tender.incumbent_issues(flows, history), [])
        result = tender.solve(flows, offers, history,
                              {"missing": "ASIA", "no_bid": "ASIA"}, retain=0.05)
        self.assertIsNotNone(result)
        self.assertEqual(result["assignments"], {"missing": "Other", "no_bid": "Other"})
        offers["no_bid"]["Other"]["rank"] = 4.0
        self.assertIsNone(tender.solve(flows, offers, history,
                                       {"missing": "ASIA", "no_bid": "ASIA"}, retain=0.05))

    def test_ambiguous_historical_incumbents_are_reported(self):
        flows = pd.DataFrame([{"key": "k", "group_id": 1}])
        history = {"k": {"DHL_B": {"rank": 2}, "Rohlig_H": {"rank": 3}}}
        issues = tender.incumbent_issues(flows, history)
        self.assertEqual(len(issues), 1)
        self.assertIn("Flujo 1", issues[0])

    def test_one_provider_per_country_across_regions(self):
        flows = pd.DataFrame([
            {"key": "a", "country": "CN", "volume": 2.0},
            {"key": "b", "country": "CN", "volume": 1.0},
        ])
        regions = {"a": "ASIA_A", "b": "ASIA_B"}
        offers = {
            "a": {"A": {"rank": 1}, "B": {"rank": 3}},
            "b": {"A": {"rank": 3}, "B": {"rank": 1}},
        }
        result = tender.solve(flows, offers, {}, regions)
        self.assertIsNotNone(result)
        self.assertEqual(result["assignments"], {"a": "A", "b": "A"})

    def test_country_without_common_provider_is_infeasible(self):
        flows = pd.DataFrame([
            {"key": "a", "country": "CN", "volume": 1.0},
            {"key": "b", "country": "CN", "volume": 1.0},
        ])
        offers = {"a": {"A": {"rank": 1}}, "b": {"B": {"rank": 1}}}
        self.assertIsNone(tender.solve(flows, offers, {}, {"a": "ASIA", "b": "ASIA"}))

    def test_regional_blocks_are_infeasible_without_common_bid(self):
        flows = pd.DataFrame([
            {"key": "a", "country": "CN", "volume": 1.0},
            {"key": "b", "country": "IN", "volume": 1.0},
        ])
        offers = {"a": {"A": {"rank": 1}}, "b": {"B": {"rank": 1}}}
        regions = {"a": "ASIA", "b": "ASIA"}
        self.assertIsNotNone(tender.solve(flows, offers, {}, regions))
        self.assertIsNone(tender.solve(flows, offers, {}, regions, blocks=True))

    def test_specialist_is_used_only_in_designated_region(self):
        flows = pd.DataFrame([
            {"key": str(i), "country": str(i), "volume": 1.0}
            for i in range(4)
        ])
        regions = {"0": "ASIA", "1": "LATAM", "2": "WEST", "3": "EAST"}
        offers = {str(i): {chr(65 + i): {"rank": 1}} for i in range(4)}
        result = tender.solve(flows, offers, {}, regions, max_providers=4, specialist="ASIA")
        self.assertIsNotNone(result)
        self.assertEqual(result["specialist"], "A")
        self.assertEqual(len(set(result["assignments"].values())), 4)

    def test_summary_links_formulas_and_handles_infeasible_scenarios(self):
        flows = pd.DataFrame([{
            "key": "k", "group_id": 1, "axis_key": "axis", "country": "CN",
            "region": "ASIA", "volume": 100.0,
        }])
        history = {"k": {"DHL_B": {"rank": 4.0, "rate": 2.0}}}
        offers = {"k": {"DHL": {"name": "DHL", "rank": 2.0, "rate": 3.0, "row": 4,
                                 "frequency_express": 5, "transit_express": 3}}}
        solution = {"assignments": {"k": "DHL"}, "regions": {"k": "ASIA"},
                    "score": 2.0, "specialist": None}
        results = [("1_Score_puro", solution, []), ("2_Estabilidad", None, [])]
        with TemporaryDirectory() as directory:
            path = Path(directory) / "summary.xlsx"
            tender.export(path, flows, history, offers, results, 0.05)
            formulas = load_workbook(path, data_only=False)
            values = load_workbook(path, data_only=True)
            sheet = formulas["Resumen ejecutivo"]
            summary_values = values["Resumen ejecutivo"]
            self.assertEqual(formulas.sheetnames[0], "Resumen ejecutivo")
            self.assertEqual(len(sheet._charts), 2)
            self.assertIn("'1_Score_puro'!$L$9", sheet["C7"].value)
            self.assertIn("'1_Score_puro'!$P$8:$P$8", sheet["J7"].value)
            self.assertIn("'1_Score_puro'!$M$8:$M$8", sheet["K7"].value)
            self.assertIn("'1_Score_puro'!$L$8:$L$8", sheet["K7"].value)
            self.assertEqual(summary_values["C7"].value, 300.0)
            self.assertEqual(summary_values["J7"].value, 200.0)
            self.assertEqual(summary_values["L7"].value, 100.0)
            self.assertEqual(summary_values["M7"].value, 0.5)
            self.assertEqual(summary_values["B8"].value, "BLOQUEADO / INFACTIBLE")
            self.assertEqual(summary_values["C8"].value, "#N/A")
            detail = formulas["1_Score_puro"]
            self.assertEqual([detail[f"{col}7"].value for col in "GHIJ"],
                             ["Adjudicatario", "Frecuencia Express por semana",
                              "TT Express dias", "Ranking"])
            self.assertEqual(detail["H8"].value, 5)
            self.assertEqual(detail["I8"].value, 3)
            self.assertEqual(detail["L8"].value, "=F8*K8")
            self.assertEqual(detail["P8"].value, "=F8*O8")
            self.assertEqual(detail["Q8"].value, "=L8-P8")
            self.assertEqual(detail["B10"].value, "=SUMPRODUCT(F8:F8,J8:J8)/SUM(F8:F8)")
            formulas.close()
            values.close()


if __name__ == "__main__":
    unittest.main()
