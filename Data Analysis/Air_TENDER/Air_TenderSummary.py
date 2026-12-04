"""Consolida el escenario factible de menor coste de cada analisis de tender.

Requiere Windows, Microsoft Excel, pandas, openpyxl, XlsxWriter y PuLP con
un solver MILP. Excel recalcula copias temporales; el origen no se modifica.
Cada escenario se optimiza segun su aplicacion antes de compararlo por coste.
El informe en ingles incluye indicadores comparables y tablas dinamicas de
coste adjudicado y comparacion con historicos que tienen oferta actual.
"""

from __future__ import annotations

import argparse
import base64
import json
import math
import os
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory

import pandas as pd

import Air_tender_Eco as economy
import Air_tender_ET100 as express
import Air_tender_ETR102070 as mixed_102070
import Air_tender_Mixto as mixed_501535
import Air_tender_NoFR as no_ranking


SOURCE = mixed_102070.SOURCE
OUTPUT_NAME = "Best_Escenarios Air tender.xlsx"

ANALYSES = (
    ("Economy", economy, (1, 0, 0), (1, 0, 0)),
    ("Express", express, (0, 0, 1), (0, 0, 1)),
    ("Mixed 50-15-35", mixed_501535, (0.1, 0.2, 0.7), (0.5, 0.15, 0.35)),
    ("Mixed 10-20-70", mixed_102070, (0.1, 0.2, 0.7), (0.1, 0.2, 0.7)),
    ("Mixed without ranking", no_ranking, (0.1, 0.2, 0.7), (0.5, 0.1, 0.4)),
)

EXCEL_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null
$sheet = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    foreach ($item in (ConvertFrom-Json $env:AIR_TENDER_COPIES)) {
        $book = $excel.Workbooks.Open($item.path, 0, $false)
        $sheet = $book.Worksheets.Item('3_Analysis')
        $sheet.Range('O1').Value2 = [double]$item.service[0]
        $sheet.Range('P1').Value2 = [double]$item.service[1]
        $sheet.Range('Q1').Value2 = [double]$item.service[2]
        $sheet.Range('AA2').Value2 = [double]$item.score[0]
        $sheet.Range('AB2').Value2 = [double]$item.score[1]
        $sheet.Range('AC2').Value2 = [double]$item.score[2]
        $excel.CalculateFullRebuild()
        $book.Save()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        $sheet = $null
        $book.Close($false)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
        $book = $null
    }
}
finally {
    if ($null -ne $sheet) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet) }
    if ($null -ne $book) {
        $book.Close($false)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    }
    if ($null -ne $excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
}
"""


def recalculate_copies(source: Path, directory: Path) -> dict[tuple, Path]:
    if os.name != "nt":
        raise RuntimeError("El recalculo requiere Windows y Microsoft Excel.")
    original = mixed_102070.read_shared(source)
    copies = {}
    items = []
    for _, _, service, score in ANALYSES:
        weights = (service, score)
        if weights not in copies:
            path = directory / f"analysis_{len(copies)}.xlsx"
            path.write_bytes(original)
            copies[weights] = path
            items.append({"path": str(path), "service": service, "score": score})
    env = os.environ.copy()
    env["AIR_TENDER_COPIES"] = json.dumps(items)
    command = base64.b64encode(EXCEL_SCRIPT.encode("utf-16le")).decode("ascii")
    result = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", command],
        capture_output=True, text=True, env=env,
    )
    if result.returncode:
        raise RuntimeError(f"Excel no pudo recalcular las copias temporales:\n{result.stderr}\n{result.stdout}")
    return copies


def solve_analysis(module, flows: pd.DataFrame, history: dict, margin: float, specialist: str) -> tuple[list, dict]:
    offers = module.current_offers(history)
    regions = dict(zip(flows["key"], flows["region"]))
    issues = module.incumbent_issues(flows, history)
    first = module.solve(flows, offers, history, regions)
    second = None if issues else module.solve(flows, offers, history, regions, retain=margin)
    third = module.solve(flows, offers, history, regions, max_providers=4, specialist=specialist)
    fifth = module.solve_asia(flows, offers, history)
    first_name = "1 Minimum cost" if module is no_ranking else "1 Pure score"
    scenarios = [(first_name, first), ("2 Stability", second), ("3 Specialist", third),
                 ("4 Blocks", first), ("5 Asia split", fifth)]
    return [(name, solution, sum(
        f.volume * offers[f.key][solution["assignments"][f.key]]["rate"]
        for f in flows.itertuples(index=False)
    ) if solution else None) for name, solution in scenarios], offers


def select_best(scenarios: list):
    feasible = [item for item in scenarios if item[1] is not None]
    return min(feasible, key=lambda item: item[2]) if feasible else None


def export(output: Path, analyses: list, margin: float, specialist: str) -> None:
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        book = writer.book
        book.set_calc_mode("auto")
        header = book.add_format({"bold": True, "bg_color": "#17365D", "font_color": "white",
                                  "text_wrap": True, "valign": "vcenter"})
        money = book.add_format({"num_format": "#,##0.00"})
        percent = book.add_format({"num_format": "0.00%"})
        summary = book.add_worksheet("Summary")
        comparison = book.add_worksheet("Scenario comparison")
        audit = book.add_worksheet("Candidate audit")
        summary.write("A1", "Best scenario by application | lowest cost among optimized scenarios")
        summary.write("A2", "Services and objectives differ; costs do not represent equivalent service levels.")
        summary.write("A3", f"Retention {margin:.1%}; specialist {specialist}. Rank 1 is best.")
        summary.write("A4", "Historical comparison: flows with exactly one historical provider. Incomplete offers are included.")
        summary.write("A5", "Scenario 1 is the baseline within each application; unavailable comparisons are #N/A.")
        summary.write_row(5, 0, ["Application", "Selected scenario", "Status", "Projected cost EUR",
                                  "Delta vs scenario 1 EUR", "Delta vs scenario 1 %",
                                  "Average ranking", "Providers", "Flows covered", "Volume kg",
                                  "Comparable historical cost EUR", "Comparable awarded cost EUR",
                                  "Historical delta EUR", "Historical delta %", "Comparable flows",
                                  "Incomplete offers", "Economy/Normal/Express services",
                                  "Price/frequency/transit score"], header)
        summary.set_row(5, 32)
        comparison.write_row(0, 0, ["Application", "Scenario", "Status", "Cost EUR",
                                     "Objective: rank or EUR/kg", "Selected"], header)
        audit.write_row(0, 0, ["Application", "Scenario", "Group ID", "Flow", "Origin country",
                               "Original region", "Model region", "Volume kg", "Awarded provider",
                               "Frequency per week", "Transit days", "Ranking", "Rate EUR/kg",
                               "Cost EUR", "Source row", "Integrity"], header)
        comparison_row = 1
        audit_row = 1
        for index, analysis in enumerate(analyses):
            name, module, service, weights, flows, history, offers, scenarios, best = analysis
            baseline_row = comparison_row + 1
            baseline = scenarios[0][2] if scenarios and scenarios[0][1] is not None else None
            for scenario, solution, cost in scenarios:
                status = "OPTIMAL" if solution is not None else "BLOCKED / INFEASIBLE"
                comparison.write_row(comparison_row, 0, [name, scenario, status])
                if solution is not None:
                    first_audit_row = audit_row + 1
                    for f in flows.itertuples(index=False):
                        offer = offers[f.key][solution["assignments"][f.key]]
                        frequency = offer.get("frequency_weighted", offer.get("frequency_economy",
                                                                              offer.get("frequency_express")))
                        transit = offer.get("transit_weighted", offer.get("transit_economy",
                                                                          offer.get("transit_express")))
                        if not module.number(frequency) or not module.number(transit, positive=False):
                            raise ValueError(f"{name}, {scenario}: frecuencia o TT no valido en fila {offer['row']}.")
                        missing = offer.get("missing_services", ())
                        audit.write_row(audit_row, 0, [name, scenario, f.group_id, f.axis_key, f.country,
                                                       f.region, solution["regions"][f.key], f.volume,
                                                       offer["name"], frequency, transit])
                        if "rank" in offer:
                            audit.write(audit_row, 11, offer["rank"])
                        audit.write(audit_row, 12, offer["rate"])
                        audit.write_formula(audit_row, 13, f"=H{audit_row + 1}*M{audit_row + 1}",
                                            money, f.volume * offer["rate"])
                        audit.write(audit_row, 14, offer["row"])
                        audit.write(audit_row, 15, "Incomplete: " + ", ".join(missing) if missing else "Complete")
                        audit_row += 1
                    last_audit_row = audit_row
                    comparison.write_formula(comparison_row, 3,
                                             f"=SUM('Candidate audit'!N{first_audit_row}:N{last_audit_row})",
                                             money, cost)
                    objective = solution.get("score", solution.get("average_rate"))
                    comparison.write(comparison_row, 4, objective, money)
                    if best and scenario == best[0]:
                        comparison.write(comparison_row, 5, "YES")
                comparison_row += 1
            row = index + 6
            summary.write(row, 0, name)
            summary.write(row, 16, "/".join(f"{weight:.0%}" for weight in service))
            summary.write(row, 17, "Not applicable" if module is no_ranking else
                          "/".join(f"{weight:.0%}" for weight in weights))
            if best is None:
                summary.write(row, 2, "NO FEASIBLE SOLUTION")
                continue
            scenario, solution, cost = best
            sheet_name = f"Best {index + 1}"
            sheet = book.add_worksheet(sheet_name)
            sheet.write("A1", name)
            sheet.write("A2", f"{scenario}; selected by cost among optimized scenarios.")
            sheet.write("A3", "Missing services with positive weights are marked as incomplete.")
            sheet.write("A4", "Historical PivotTable filters to historical providers with a current offer.")
            sheet.write_row(5, 0, ["Group ID", "Flow", "Origin country", "Original region", "Model region",
                                   "Volume kg", "Awarded provider", "Frequency per week", "Transit days",
                                   "Ranking", "Rate EUR/kg", "Projected cost EUR", "Historical provider",
                                   "Historical rate EUR/kg", "Historical cost EUR", "Delta EUR",
                                   "Delta %", "Source row", "Integrity", "Historical status"], header)
            incomplete_count = 0
            comparable = []
            for n, f in enumerate(flows.itertuples(index=False), 6):
                offer = offers[f.key][solution["assignments"][f.key]]
                frequency = offer.get("frequency_weighted", offer.get("frequency_economy",
                                                                      offer.get("frequency_express")))
                transit = offer.get("transit_weighted", offer.get("transit_economy",
                                                                  offer.get("transit_express")))
                missing = offer.get("missing_services", ())
                incomplete_count += bool(missing)
                sheet.write_row(n, 0, [f.group_id, f.axis_key, f.country, f.region,
                                       solution["regions"][f.key], f.volume, offer["name"], frequency, transit])
                if "rank" in offer:
                    sheet.write(n, 9, offer["rank"])
                sheet.write(n, 10, offer["rate"])
                excel_row = n + 1
                new_cost = f.volume * offer["rate"]
                sheet.write_formula(n, 11, f"=F{excel_row}*K{excel_row}", money, new_cost)
                hist_names = [key for key in module.HISTORICAL if key in history[f.key]]
                if len(hist_names) == 1:
                    hist = history[f.key][hist_names[0]]
                    old_cost = f.volume * hist["rate"]
                    comparable.append((old_cost, new_cost))
                    sheet.write_row(n, 12, [hist_names[0], hist["rate"]])
                    sheet.write_formula(n, 14, f"=F{excel_row}*N{excel_row}", money, old_cost)
                    sheet.write_formula(n, 15, f"=L{excel_row}-O{excel_row}", money, new_cost - old_cost)
                    sheet.write_formula(n, 16, f'=IF(O{excel_row}=0,"",P{excel_row}/O{excel_row})',
                                        percent, (new_cost - old_cost) / old_cost if old_cost else "")
                    history_status = ("Historical: current offer" if module.HISTORICAL[hist_names[0]] in offers[f.key]
                                      else "Historical: no current offer")
                elif not hist_names:
                    history_status = "New: no history"
                else:
                    history_status = "Historical: multiple providers"
                sheet.write(n, 17, offer["row"])
                sheet.write(n, 18, "Incomplete: " + ", ".join(missing) if missing else "Complete")
                sheet.write(n, 19, history_status)
            last_row = 6 + len(flows)
            sheet.write(last_row, 0, "TOTAL")
            sheet.write_formula(last_row, 5, f"=SUM(F7:F{last_row})", money, float(flows["volume"].sum()))
            sheet.write_formula(last_row, 11, f"=SUM(L7:L{last_row})", money, cost)
            sheet.freeze_panes(6, 0)
            sheet.autofilter(5, 0, last_row - 1, 19)
            sheet.set_column("A:A", 12)
            sheet.set_column("B:B", 38)
            sheet.set_column("C:T", 22)
            summary.write(row, 1, scenario)
            summary.write(row, 2, "OPTIMAL")
            summary.write_formula(row, 3, f"='{sheet_name}'!L{last_row + 1}", money, cost)
            excel_row = row + 1
            delta = cost - baseline if baseline is not None else "#N/A"
            summary.write_formula(row, 4, f"=IF(ISNUMBER('Scenario comparison'!D{baseline_row}),"
                                  f"D{excel_row}-'Scenario comparison'!D{baseline_row},NA())", money, delta)
            ratio = delta / baseline if baseline and isinstance(delta, (int, float)) else "#N/A"
            summary.write_formula(row, 5, f"=IFERROR(E{excel_row}/'Scenario comparison'!D{baseline_row},NA())",
                                  percent, ratio)
            if "score" in solution:
                summary.write_formula(row, 6,
                                      f"=SUMPRODUCT('{sheet_name}'!F7:F{last_row},"
                                      f"'{sheet_name}'!J7:J{last_row})/SUM('{sheet_name}'!F7:F{last_row})",
                                      money, solution["score"])
            summary.write_formula(row, 8, f"=COUNT('{sheet_name}'!A7:A{last_row})", None, len(flows))
            providers = f"'{sheet_name}'!G7:G{last_row}"
            summary.write_formula(row, 7, f'=SUMPRODUCT(({providers}<>"")/COUNTIF({providers},{providers}&""))',
                                  None, len(set(solution["assignments"].values())))
            summary.write_formula(row, 9, f"='{sheet_name}'!F{last_row + 1}", money, float(flows["volume"].sum()))
            old_total = sum(old for old, _ in comparable)
            new_total = sum(new for _, new in comparable)
            historical = f"'{sheet_name}'!M7:M{last_row}"
            summary.write_formula(row, 10, f"=SUM('{sheet_name}'!O7:O{last_row})", money, old_total)
            summary.write_formula(row, 11, f'=SUMIF({historical},"<>",\'{sheet_name}\'!L7:L{last_row})',
                                  money, new_total)
            summary.write_formula(row, 12, f"=IF(O{excel_row}=0,NA(),L{excel_row}-K{excel_row})",
                                  money, new_total - old_total if comparable else "#N/A")
            summary.write_formula(row, 13, f"=IFERROR(M{excel_row}/K{excel_row},NA())",
                                  percent, (new_total - old_total) / old_total if old_total else "#N/A")
            summary.write_formula(row, 14, f'=COUNTIF({historical},"<>")', None, len(comparable))
            summary.write_formula(row, 15, f'=COUNTIF(\'{sheet_name}\'!S7:S{last_row},"Incomplete*")',
                                  None, incomplete_count)
        summary.set_column("A:B", 25)
        summary.set_column("C:R", 23)
        summary.freeze_panes(6, 0)
        comparison.set_column("A:F", 24)
        comparison.freeze_panes(1, 0)
        audit.set_column("A:P", 21)
        audit.set_column("D:D", 38)
        audit.freeze_panes(1, 0)
        audit.autofilter(0, 0, audit_row - 1, 15)
        chart = book.add_chart({"type": "bar"})
        chart.add_series({"name": "Projected cost EUR", "categories": f"='Summary'!$A$7:$A${6 + len(analyses)}",
                          "values": f"='Summary'!$D$7:$D${6 + len(analyses)}", "data_labels": {"value": True}})
        chart.set_title({"name": "Cost by analysis (different service levels)"})
        chart.set_legend({"none": True})
        chart.set_size({"width": 720, "height": 320})
        summary.insert_chart("A14", chart)


PIVOT_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($env:AIR_TENDER_OUTPUT, 0, $false)
    foreach ($item in (ConvertFrom-Json $env:AIR_TENDER_PIVOTS)) {
        $sheet = $book.Worksheets.Item($item.sheet)
        $lastRow = 6 + [int]$item.flows
        $pivotRow = 11 + [int]$item.flows
        $source = $sheet.Range("A6:T$lastRow")
        $sourceAddress = "'" + $sheet.Name.Replace("'", "''") + "'!" + $source.Address($true, $true, 1)
        $cache = $book.PivotCaches().Create(1, $sourceAddress)
        $pivot = $cache.CreatePivotTable($sheet.Cells.Item($pivotRow, 1), "Awarded$($item.index)")
        $pivot.GrandTotalName = 'Grand Total'
        foreach ($fieldName in @('Original region', 'Awarded provider')) {
            $field = $pivot.PivotFields($fieldName)
            $field.Orientation = 1
            $field.Subtotals = @($false, $false, $false, $false, $false, $false,
                                  $false, $false, $false, $false, $false, $false)
        }
        $pivot.RowAxisLayout(1)
        $total = $pivot.AddDataField($pivot.PivotFields('Projected cost EUR'), 'Total cost EUR', -4157)
        $total.NumberFormat = '#,##0.00'
        $share = $pivot.AddDataField($pivot.PivotFields('Projected cost EUR'), '% total cost', -4157)
        $share.Calculation = 8
        $share.NumberFormat = '0.00%'

        if (-not $item.hasCurrentHistory) {
            $sheet.Range('AA6:AT6').Value2 = $sheet.Range('A6:T6').Value2
            $sheet.Range("AA7:AT$lastRow").FormulaR1C1 = '=IF(RC[-26]="","",RC[-26])'
            $excel.Calculate()
            $dummyRow = $lastRow + 1
            $sheet.Cells.Item($dummyRow, 30).Value2 = 'No eligible flows'
            $sheet.Cells.Item($dummyRow, 33).Value2 = 'No eligible flows'
            $sheet.Cells.Item($dummyRow, 39).Value2 = 'No eligible flows'
            $sheet.Cells.Item($dummyRow, 38).Value2 = 0
            $sheet.Cells.Item($dummyRow, 41).Value2 = 0
            $sheet.Cells.Item($dummyRow, 46).Value2 = 'No eligible flows'
            $sheet.Range('AA:AT').EntireColumn.Hidden = $true
            $historicalSource = "'" + $sheet.Name.Replace("'", "''") + "'!" +
                $sheet.Range("AA6:AT$dummyRow").Address($true, $true, 1)
            $historyCache = $book.PivotCaches().Create(1, $historicalSource)
            $filterValue = 'No eligible flows'
        } else {
            $historyCache = $cache
            $filterValue = 'Historical: current offer'
        }
        $historyPivot = $historyCache.CreatePivotTable($sheet.Cells.Item($pivotRow, 10), "Historical$($item.index)")
        $historyPivot.GrandTotalName = 'Grand Total'
        $filter = $historyPivot.PivotFields('Historical status')
        $filter.Orientation = 3
        $filter.CurrentPage = $filterValue
        foreach ($fieldName in @('Original region', 'Awarded provider', 'Historical provider')) {
            $field = $historyPivot.PivotFields($fieldName)
            $field.Orientation = 1
            $field.Subtotals = @($false, $false, $false, $false, $false, $false,
                                  $false, $false, $false, $false, $false, $false)
        }
        $historyPivot.RowAxisLayout(1)
        $awarded = $historyPivot.AddDataField($historyPivot.PivotFields('Projected cost EUR'), 'Total cost EUR', -4157)
        $awarded.NumberFormat = '#,##0.00'
        $baseline = $historyPivot.AddDataField($historyPivot.PivotFields('Historical cost EUR'), 'Baseline cost EUR', -4157)
        $baseline.NumberFormat = '#,##0.00'
        $varianceField = $historyPivot.CalculatedFields().Add('Variance %',
            "='Projected cost EUR'/'Historical cost EUR'-1")
        $variance = $historyPivot.AddDataField($varianceField, 'Change %', -4157)
        $variance.NumberFormat = '0.00%'
        $historyPivot.ErrorString = 'N/A'
        $historyPivot.DisplayErrorString = $true
        $sheet.Columns.Item('J:O').AutoFit() | Out-Null
    }
    $excel.CalculateFullRebuild()
    $book.Save()
}
finally {
    if ($null -ne $book) {
        $book.Close($false)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    }
    if ($null -ne $excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
}
"""


def create_pivots(output: Path, analyses: list) -> None:
    if os.name != "nt":
        raise RuntimeError("PivotTables require Windows and Microsoft Excel.")
    items = []
    for index, analysis in enumerate(analyses, 1):
        _, module, _, _, flows, history, offers, _, best = analysis
        if best is None:
            continue
        has_current_history = any(
            len(names := [name for name in module.HISTORICAL if name in history[f.key]]) == 1
            and module.HISTORICAL[names[0]] in offers[f.key]
            for f in flows.itertuples(index=False)
        )
        items.append({"index": index, "sheet": f"Best {index}", "flows": len(flows),
                      "hasCurrentHistory": has_current_history})
    if not items:
        return
    env = os.environ.copy()
    env["AIR_TENDER_OUTPUT"] = str(output.resolve())
    env["AIR_TENDER_PIVOTS"] = json.dumps(items)
    command = base64.b64encode(PIVOT_SCRIPT.encode("utf-16le")).decode("ascii")
    result = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", command],
        capture_output=True, text=True, env=env,
    )
    if result.returncode:
        raise RuntimeError(f"Excel could not create PivotTables:\n{result.stderr}\n{result.stdout}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=SOURCE)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--margen", type=float, default=0.05)
    parser.add_argument("--region-especialista", choices=sorted(mixed_102070.EXPECTED_REGIONS), default="ASIA")
    args = parser.parse_args()
    if not 0 <= args.margen < 1:
        parser.error("--margen debe estar entre 0 incluido y 1 excluido")
    output = args.output or args.input.with_name(OUTPUT_NAME)
    if output.resolve() == args.input.resolve():
        parser.error("El archivo de salida no puede ser el de entrada")
    analyses = []
    with TemporaryDirectory(prefix="air_tender_") as directory:
        copies = recalculate_copies(args.input, Path(directory))
        reference_flows = None
        for name, module, service, weights in ANALYSES:
            flows, history = module.read_data(copies[(service, weights)])
            current_flows = {f.key: f for f in flows.itertuples(index=False)}
            if reference_flows is None:
                reference_flows = current_flows
            elif (current_flows.keys() != reference_flows.keys() or any(
                f.group_id != reference_flows[key].group_id
                or f.country != reference_flows[key].country
                or f.region != reference_flows[key].region
                or not math.isclose(f.volume, reference_flows[key].volume, rel_tol=1e-8, abs_tol=1e-6)
                for key, f in current_flows.items()
            )):
                raise ValueError(f"Flujos o volumenes inconsistentes tras recalcular {name}.")
            scenarios, offers = solve_analysis(module, flows, history, args.margen, args.region_especialista)
            best = select_best(scenarios)
            analyses.append((name, module, service, weights, flows, history, offers, scenarios, best))
    with TemporaryDirectory(prefix="air_tender_output_") as directory:
        temporary_output = Path(directory) / output.name
        export(temporary_output, analyses, args.margen, args.region_especialista)
        create_pivots(temporary_output, analyses)
        with TemporaryDirectory(prefix="air_tender_output_", dir=output.parent) as destination:
            staged_output = Path(destination) / output.name
            shutil.copyfile(temporary_output, staged_output)
            os.replace(staged_output, output)
    print(f"Archivo generado: {output}")
    for name, _, _, _, _, _, _, _, best in analyses:
        print(f"{name}: {best[0]}, {best[2]:,.2f} EUR" if best else f"{name}: SIN SOLUCION FACTIBLE")
    if any(analysis[-1] is None for analysis in analyses):
        raise SystemExit(2)


if __name__ == "__main__":
    main()
