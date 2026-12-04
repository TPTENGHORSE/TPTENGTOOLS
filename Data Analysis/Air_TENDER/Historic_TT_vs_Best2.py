"""Add an auditable historic-versus-BEST2 worksheet to a copy of the TT report.

Requires Windows and Excel. Existing shipment data and workbook features are
preserved. The BEST2 inputs are a snapshot of the selected tender workbook.
"""

from __future__ import annotations

import argparse
import base64
import json
import os
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

import Historic_Air_TT as historic


DEFAULT_BEST2 = historic.DIRECTORY / "Best_Escenarios Air tender.xlsx"
DEFAULT_OUTPUT = historic.DIRECTORY / "Historic_vs_Best2.xlsx"
SHEET = "Historic vs BEST2"
HEADERS = (
    "Axis", "Origin region", "Historical FF", "Historic shipments",
    "Historic average days", "Historic min days", "Historic max days",
    "Historic std dev days", "Express shipments", "Normal shipments",
    "Economy shipments", "Unclassified shipments", "BEST2 group ID",
    "BEST2 flow", "BEST2 awarded FF", "BEST2 TT days",
    "BEST2 minus historic days", "BEST2 vs historic %", "Comparison status",
    "BEST2 source row",
)


def read_historic_groups(path: Path) -> list[tuple[str, str]]:
    workbook = load_workbook(path, data_only=True, read_only=True, keep_links=False)
    try:
        sheet = workbook["Shipment detail"]
        rows = sheet.iter_rows(min_row=3, values_only=True)
        headers = next(rows)
        required = ("Axis", "FF", "Input status", "Adjusted transit days")
        if not all(name in headers for name in required):
            raise ValueError("Shipment detail is missing required columns.")
        positions = {name: headers.index(name) for name in required}
        groups = set()
        for row in rows:
            status = row[positions["Input status"]]
            if status is None:
                raise ValueError("Shipment detail has missing formula caches; recalculate and save it in Excel.")
            if status != "Valid":
                continue
            axis, ff, days = (row[positions[name]] for name in ("Axis", "FF", "Adjusted transit days"))
            if not isinstance(axis, str) or not isinstance(ff, str) or not historic._nonnegative_number(days):
                raise ValueError("A valid shipment has missing or invalid cached values.")
            groups.add((axis, ff))
        if not groups:
            raise ValueError("No valid historic shipments found.")
        return sorted(groups)
    finally:
        workbook.close()


def read_best2(path: Path) -> dict[str, list[dict]]:
    workbook = load_workbook(path, data_only=True, read_only=True, keep_links=False)
    try:
        sheet = workbook["Best 2"]
        if sheet["A1"].value != "Express":
            raise ValueError("Best 2 is not the Express application.")
        expected = ("Group ID", "Flow", "Awarded provider", "Transit days", "Source row", "Integrity")
        headers = [cell.value for cell in sheet[6]]
        if not all(name in headers for name in expected):
            raise ValueError("Best 2 is missing required columns.")
        positions = {name: headers.index(name) for name in expected}
        flows: dict[str, list[dict]] = {}
        seen = set()
        found_total = False
        for row_number, row in enumerate(sheet.iter_rows(min_row=7, values_only=True), 7):
            group_id = row[positions["Group ID"]]
            if group_id == "TOTAL":
                found_total = True
                break
            if group_id is None:
                raise ValueError(f"Unexpected blank BEST2 row {row_number} before TOTAL.")
            if not isinstance(group_id, (int, float)) or group_id in seen:
                raise ValueError(f"Invalid or duplicate BEST2 group ID at row {row_number}.")
            flow = row[positions["Flow"]]
            ff = row[positions["Awarded provider"]]
            transit = row[positions["Transit days"]]
            source_row = row[positions["Source row"]]
            integrity = row[positions["Integrity"]]
            if (not isinstance(flow, str) or "_" not in flow or not isinstance(ff, str)
                    or not ff.strip() or not historic._nonnegative_number(transit)
                    or not isinstance(source_row, (int, float)) or integrity != "Complete"):
                raise ValueError(f"Invalid or incomplete BEST2 input at row {row_number}.")
            axis, _ = historic.normalize_axis(flow.split("_", 1)[0])
            if axis == "Unclassified":
                raise ValueError(f"Invalid BEST2 axis at row {row_number}.")
            seen.add(group_id)
            flows.setdefault(axis, []).append({
                "group_id": group_id, "flow": flow, "ff": ff, "transit": transit,
                "source_row": source_row, "best2_row": row_number,
            })
        if not seen or not found_total:
            raise ValueError("No complete BEST2 flow table and TOTAL row found.")
        return flows
    finally:
        workbook.close()


def comparison_rows(groups: list[tuple[str, str]], flows: dict[str, list[dict]]) -> list[list]:
    rows = []
    input_rows = {offer["group_id"]: index + 4 for index, offer in enumerate(best2_inputs(flows))}
    for axis, ff in groups:
        for offer in flows.get(axis, [None]):
            row = len(rows) + 4
            input_row = input_rows[offer["group_id"]] if offer else None
            criteria = [("Input status", '"Valid"'), ("Axis", f"$A{row}"), ("FF", f"$C{row}")]
            stats = historic._stats_formulas(criteria)
            service_counts = [
                "=" + historic._count(criteria + [("Service", f'"{service}"')])
                for service in ("Express", "Normal", "Economy", "Unclassified")
            ]
            rows.append([
                axis, historic._origin_region_formula(f"A{row}"), ff,
                stats["Shipments"], stats["Average days"], stats["Min days"], stats["Max days"],
                stats["Std dev (days)"], *service_counts,
                f"=$V${input_row}" if offer else None, f"=$W${input_row}" if offer else None,
                f'=IF($X${input_row}="","",$X${input_row})' if offer else None,
                f'=IF(ISNUMBER($Y${input_row}),$Y${input_row},"")' if offer else None,
                f'=IF(OR(D{row}=0,NOT(ISNUMBER(P{row})),P{row}<0),"",P{row}-E{row})',
                f'=IF(OR(D{row}=0,NOT(ISNUMBER(P{row})),P{row}<0,E{row}=0),"",Q{row}/E{row})',
                f'=IF(D{row}=0,"No valid historic shipments",IF(M{row}="","No BEST2 match",'
                f'IF(O{row}="","Missing awarded FF",'
                f'IF(OR(NOT(ISNUMBER(P{row})),P{row}<0),"Invalid BEST2 TT","Country-axis match"))))',
                f'="Best 2 row "&$Z${input_row}&"; 3_Analysis row "&$AA${input_row}' if offer else None,
            ])
    return rows


def best2_inputs(flows: dict[str, list[dict]]) -> list[dict]:
    return sorted((offer for offers in flows.values() for offer in offers), key=lambda offer: offer["group_id"])


EXCEL_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null
try {
    $data = Get-Content -Raw -LiteralPath $env:AIR_TT_PAYLOAD | ConvertFrom-Json
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($env:AIR_TT_OUTPUT, 0, $false)
    foreach ($existing in $book.Worksheets) {
        if ($existing.Name -eq $data.sheet) { throw "Comparison sheet already exists." }
    }
    $excel.Calculation = -4135
    $sheet = $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count))
    $sheet.Name = $data.sheet
    $sheet.Range('A1').Value2 = 'HISTORIC AIRFREIGHT TT VS BEST2 - EXPRESS'
    $sheet.Range('A2').Value2 = 'Historic: all services, adjusted airport TT; BEST2: Express, 100% TT score. Match is country axis only.'
    for ($i = 0; $i -lt $data.headers.Count; $i++) {
        $sheet.Cells.Item(3, $i + 1).Value2 = $data.headers[$i]
    }
    for ($r = 0; $r -lt $data.rows.Count; $r++) {
        for ($c = 0; $c -lt $data.headers.Count; $c++) {
            $value = $data.rows[$r][$c]
            if ($null -eq $value) { continue }
            $cell = $sheet.Cells.Item($r + 4, $c + 1)
            if ($c -in @(1,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19)) {
                $cell.Formula = $value
            } elseif ($value -is [string]) {
                $cell.NumberFormat = '@'
                $cell.Value2 = "'" + $value
            } else {
                $cell.Value2 = [double]$value
            }
        }
    }
    $inputHeaders = @('BEST2 group ID', 'BEST2 flow', 'Awarded FF', 'Express TT days', 'Best 2 row', '3_Analysis row')
    for ($i=0; $i -lt $inputHeaders.Count; $i++) {
        $sheet.Cells.Item(3, $i + 22).Value2 = $inputHeaders[$i]
    }
    for ($r=0; $r -lt $data.inputs.Count; $r++) {
        $offer = $data.inputs[$r]
        $sheet.Cells.Item($r + 4, 22).Value2 = [double]$offer.group_id
        $sheet.Cells.Item($r + 4, 23).NumberFormat = '@'
        $sheet.Cells.Item($r + 4, 23).Value2 = "'" + $offer.flow
        $sheet.Cells.Item($r + 4, 24).NumberFormat = '@'
        $sheet.Cells.Item($r + 4, 24).Value2 = "'" + $offer.ff
        $sheet.Cells.Item($r + 4, 25).Value2 = [double]$offer.transit
        $sheet.Cells.Item($r + 4, 26).Value2 = [double]$offer.best2_row
        $sheet.Cells.Item($r + 4, 27).Value2 = [double]$offer.source_row
    }
    $sheet.Range('V1').Value2 = 'BEST2 INPUTS - EDIT EXPRESS TT OR AWARDED FF HERE'
    $inputHeader = $sheet.Range('V3:AA3')
    $inputHeader.Font.Bold = $true
    $inputHeader.Font.Color = 16777215
    $inputHeader.Interior.Color = 6104600
    $inputHeader.WrapText = $true
    $last = $data.rows.Count + 3
    $sheet.Range('A1').Font.Bold = $true
    $sheet.Range('A1').Font.Size = 15
    $header = $sheet.Range('A3:T3')
    $header.Font.Bold = $true
    $header.Font.Color = 16777215
    $header.Interior.Color = 6104600
    $header.WrapText = $true
    $header.RowHeight = 38
    $sheet.Range("A3:T$last").AutoFilter() | Out-Null
    $sheet.Columns.Item('A:T').ColumnWidth = 19
    $sheet.Columns.Item('N:N').ColumnWidth = 43
    $sheet.Columns.Item('S:T').ColumnWidth = 30
    $sheet.Columns.Item('V:AA').ColumnWidth = 20
    $sheet.Columns.Item('W:W').ColumnWidth = 43
    $sheet.Range("E4:H$last").NumberFormat = '0.00'
    $sheet.Range("P4:Q$last").NumberFormat = '0.00'
    $sheet.Range("R4:R$last").NumberFormat = '0.00%'
    $notes = $last + 3
    $sheet.Cells.Item($notes, 1).Value2 = 'Methodology and limitations'
    $sheet.Cells.Item($notes, 1).Font.Bold = $true
    $lines = @(
        'Historic averages include all services. Express counts include Spot, Tender and blank source services.',
        'Historic TT includes 2 modeled delivery days except Brazil/Chile; BEST2 TT is used as quoted without adjustment. Delivery scope comparability is not verified.',
        'A country-axis match does not establish a facility-level match. Historical and awarded FF can differ.',
        'BEST2 minus historic: negative means quoted BEST2 is faster; positive means slower. This is not a like-for-like service or performance guarantee.',
        'Each BEST2 flow is shown separately. Historic statistics repeat for multiple flows on the same axis; do not sum repeated shipment counts.',
        'Existing Shipment detail edits recalculate historic statistics. Edit BEST2 TT or awarded FF once in the input table at columns V:AA; it is a snapshot, not linked to the source file.',
        'Group and flow lists are fixed. Regenerate this report when axes, forwarders or tender flows change.',
        ('BEST2 source: ' + $data.source + ' | sheet Best 2')
    )
    for ($i=0; $i -lt $lines.Count; $i++) {
        $sheet.Cells.Item($notes + 1 + $i, 1).Value2 = $lines[$i]
    }
    $sheet.Activate() | Out-Null
    $sheet.Range('D4').Select() | Out-Null
    $excel.ActiveWindow.FreezePanes = $true
    $excel.Calculation = -4105
    $excel.CalculateFullRebuild()
    foreach ($ws in $book.Worksheets) {
        try {
            $errors = $ws.UsedRange.SpecialCells(-4123,16)
        } catch [System.Runtime.InteropServices.COMException] {
            $errors = $null
        }
        if ($null -ne $errors) { throw "Formula errors in worksheet $($ws.Name)." }
    }
    $book.Save()
    $book.Close($false)
    $book = $null
} finally {
    if ($null -ne $book) { $book.Close($false) }
    if ($null -ne $excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
}
"""


def create_report(source: Path, best2: Path, output: Path) -> None:
    if os.name != "nt":
        raise RuntimeError("Creating the comparison requires Windows and Excel.")
    if output.exists():
        raise FileExistsError(f"Output already exists: {output}")
    groups = read_historic_groups(source)
    flows = read_best2(best2)
    payload = {"sheet": SHEET, "headers": HEADERS, "rows": comparison_rows(groups, flows),
               "inputs": best2_inputs(flows), "source": str(best2)}
    with TemporaryDirectory() as temporary:
        temp = Path(temporary)
        temp_report = temp / "comparison.xlsx"
        shutil.copy2(source, temp_report)
        payload_path = temp / "payload.json"
        payload_path.write_text(json.dumps(payload, ensure_ascii=True), encoding="utf-8")
        env = os.environ.copy()
        env["AIR_TT_PAYLOAD"] = str(payload_path)
        env["AIR_TT_OUTPUT"] = str(temp_report)
        command = base64.b64encode(EXCEL_SCRIPT.encode("utf-16le")).decode("ascii")
        result = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", command],
            capture_output=True, text=True, env=env,
        )
        if result.returncode:
            raise RuntimeError(f"Excel comparison failed:\n{result.stderr}\n{result.stdout}")
        shutil.copyfile(temp_report, output)
    print(f"Report: {output}")
    print(f"Historic axis/FF groups: {len(groups)}; comparison rows: {len(payload['rows'])}.")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--historic", type=Path, default=historic.DEFAULT_OUTPUT)
    parser.add_argument("--best2", type=Path, default=DEFAULT_BEST2)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()
    create_report(args.historic, args.best2, args.output)


if __name__ == "__main__":
    main()
