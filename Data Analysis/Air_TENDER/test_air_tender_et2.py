from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

import Air_tender_ET2 as tender


def create_source(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "3_Analysis"
    for cell, value in {
        "O1": 0.1, "P1": 0.2, "Q1": 0.7,
        "AA2": 0.5, "AB2": 0.15, "AC2": 0.35,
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
            "AA": 0.8, "AB": 0.4, "AC": 0.6, "AD": 0.67, "AE": 1, "AF": 830,
        }
        if i == 1:
            values.update({"N": None, "Q": None, "T": None, "U": 1.3,
                           "V": 1, "W": 2, "AF": 130})
        for column, value in values.items():
            sheet[f"{column}{row}"] = value
    workbook.save(path)
    workbook.close()


class MixedTenderTests(unittest.TestCase):
    def test_reads_weighted_service_and_keeps_incomplete_offer(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "source.xlsx"
            create_source(path)
            flows, history = tender.read_data(path)
            offers = tender.current_offers(history)
            self.assertEqual(len(flows), 43)
            incomplete = offers["flow_1"]["DHL"]
            self.assertEqual((incomplete["rate"], incomplete["frequency_weighted"],
                              incomplete["transit_weighted"], incomplete["volume"]),
                             (1.3, 1, 2, 100))
            self.assertEqual(incomplete["missing_services"], ("Express",))
            complete = offers["flow_2"]["DHL"]
            self.assertEqual((complete["rate"], complete["frequency_weighted"],
                              complete["transit_weighted"]), (8.3, 5.2, 4.8))
            self.assertEqual(complete["missing_services"], ())

    def test_rejects_stale_weighted_values_and_score(self):
        for cell, value in (("O1", 0), ("AA2", 0.2), ("U5", 10),
                            ("V5", 6), ("W5", 4), ("AD5", 0.8)):
            with self.subTest(cell=cell), TemporaryDirectory() as directory:
                path = Path(directory) / "source.xlsx"
                create_source(path)
                workbook = load_workbook(path)
                workbook["3_Analysis"][cell] = value
                workbook.save(path)
                workbook.close()
                with self.assertRaises(ValueError):
                    tender.read_data(path)

    def test_export_signals_incomplete_offers_with_formulas(self):
        with TemporaryDirectory() as directory:
            source = Path(directory) / "source.xlsx"
            output = Path(directory) / "result.xlsx"
            create_source(source)
            flows, history = tender.read_data(source)
            offers = tender.current_offers(history)
            solution = {
                "assignments": {key: "DHL" for key in flows["key"]},
                "regions": {key: "ASIA" for key in flows["key"]},
                "score": 1, "specialist": None,
            }
            tender.export(output, flows, history, offers, [("1_Score_puro", solution, [])], 0.05)
            formulas = load_workbook(output, data_only=False)
            values = load_workbook(output, data_only=True)
            sheet = formulas["1_Score_puro"]
            self.assertEqual((sheet["H8"].value, sheet["I8"].value, sheet["K8"].value),
                             (1, 2, 1.3))
            self.assertEqual(sheet["U8"].value, "Incompleta: Express")
            self.assertEqual(sheet["U9"].value, "Completa")
            self.assertEqual(sheet["L8"].value, "=F8*K8")
            self.assertIn("COUNTIF", formulas["Resumen ejecutivo"]["O7"].value)
            self.assertEqual(values["Resumen ejecutivo"]["O7"].value, 1)
            self.assertEqual(len(formulas["Resumen ejecutivo"]._charts), 2)
            formulas.close()
            values.close()


if __name__ == "__main__":
    unittest.main()
