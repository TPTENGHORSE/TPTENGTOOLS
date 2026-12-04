from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

import Air_tender_ETR102070 as tender


def create_source(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "3_Analysis"
    for cell, value in {
        "O1": 0.1, "P1": 0.2, "Q1": 0.7,
        "AA2": 0.1, "AB2": 0.2, "AC2": 0.7,
    }.items():
        sheet[cell] = value
    for i in range(1, 44):
        row = i + 3
        values = {
            "A": f"flow_{i}", "B": "CN", "C": f"axis_{i}", "D": "ASIA",
            "E": i, "F": "Regular", "G": f"axis_{i}", "H": "shipper",
            "I": "DHL", "J": "PVG", "K": "MAD",
            "L": 3, "M": 5, "N": 10, "O": 2, "P": 4, "Q": 6,
            "R": 8, "S": 6, "T": 4, "U": 8.3, "V": 5.2, "W": 4.8,
            "AA": 0.8, "AB": 0.4, "AC": 0.6, "AD": 0.58, "AE": 2, "AF": 830,
        }
        if i == 1:
            values.update({"N": None, "Q": None, "T": None, "U": 1.3,
                           "V": 1, "W": 2, "AF": 130})
        for column, value in values.items():
            sheet[f"{column}{row}"] = value
    for column in range(1, 33):
        sheet.cell(47, column).value = sheet.cell(5, column).value
    sheet["I47"], sheet["AA47"], sheet["AD47"], sheet["AE47"] = "DSV", 1, 0.60, 1
    workbook.save(path)
    workbook.close()


class MixedRankingTests(unittest.TestCase):
    def test_reads_mixed_values_and_keeps_incomplete_offer(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "source.xlsx"
            create_source(path)
            flows, history = tender.read_data(path)
            offers = tender.current_offers(history)
            self.assertEqual(len(flows), 43)
            offer = offers["flow_1"]["DHL"]
            self.assertEqual((offer["rate"], offer["frequency_weighted"],
                              offer["transit_weighted"], offer["rank"], offer["volume"]),
                             (1.3, 1, 2, 2, 100))
            self.assertEqual(offer["missing_services"], ("Express",))
            self.assertEqual(offers["flow_2"]["DSV"]["rank"], 1)

    def test_rejects_stale_weights_values_score_and_rank(self):
        for cell, value in (("O1", 0), ("AB2", 0.15), ("U5", 10), ("V5", 6),
                            ("W5", 4), ("AD5", 0.7), ("AE47", 3)):
            with self.subTest(cell=cell), TemporaryDirectory() as directory:
                path = Path(directory) / "source.xlsx"
                create_source(path)
                workbook = load_workbook(path)
                workbook["3_Analysis"][cell] = value
                workbook.save(path)
                workbook.close()
                with self.assertRaises(ValueError):
                    tender.read_data(path)

    def test_export_preserves_formulas_and_flags_incomplete_awards(self):
        with TemporaryDirectory() as directory:
            source = Path(directory) / "source.xlsx"
            output = Path(directory) / "result.xlsx"
            create_source(source)
            flows, history = tender.read_data(source)
            offers = tender.current_offers(history)
            solution = {
                "assignments": {key: "DHL" for key in flows["key"]},
                "regions": {key: "ASIA" for key in flows["key"]},
                "score": 2, "specialist": None,
            }
            tender.export(output, flows, history, offers, [("1_Score_puro", solution, [])], 0.05)
            formulas = load_workbook(output, data_only=False)
            values = load_workbook(output, data_only=True)
            sheet = formulas["1_Score_puro"]
            self.assertEqual((sheet["H8"].value, sheet["I8"].value, sheet["K8"].value), (1, 2, 1.3))
            self.assertEqual(sheet["L8"].value, "=F8*K8")
            self.assertEqual(sheet["U8"].value, "Incompleta: Express")
            self.assertIn("COUNTIF", formulas["Resumen ejecutivo"]["O7"].value)
            self.assertEqual(values["Resumen ejecutivo"]["O7"].value, 1)
            self.assertEqual(len(formulas["Resumen ejecutivo"]._charts), 2)
            formulas.close()
            values.close()


if __name__ == "__main__":
    unittest.main()
