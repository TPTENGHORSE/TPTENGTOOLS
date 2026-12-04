"""Replace the executive top-ten table with all comparisons and one chart.

Requires Windows and Excel. Uses the last-saved input workbook as a snapshot and
preserves its other worksheets; the input workbook itself is never changed.
"""

from __future__ import annotations

import argparse
import base64
from io import BytesIO
import json
import os
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

from Air_tender_ET100 import read_shared
import Historic_Air_TT as historic
import Historic_TT_Executive_All as executive_all
import Historic_TT_Executive_Charts as executive


DEFAULT_INPUT = executive_all.DEFAULT_OUTPUT
DEFAULT_OUTPUT = historic.DIRECTORY / "Air_TT_Best2_Executive_Complete.xlsx"


def validate_source(snapshot: bytes) -> int:
    slots = executive_all.chart_slot_count(snapshot)
    book = load_workbook(BytesIO(snapshot), data_only=False, read_only=False, keep_links=False)
    try:
        sheet = book["Executive charts"]
        if sheet["A7"].value != "Direction" or sheet["K7"].value != "Comparison row":
            raise ValueError("The executive table headers do not match the expected layout.")
        expected_charts = 2 + 2 * ((slots + 9) // 10)
        if len(sheet._charts) != expected_charts:
            raise ValueError("Unexpected executive charts; refusing to replace user-added charts.")
        last = max(slots + 7, 17)
        allowed = {
            "A20": "Historic versus proposed TT | Top 5 faster and top 5 slower",
            "A49": "BEST2 minus historic | Negative = faster, positive = slower",
        }
        original = executive.display_formulas(slots + 3)
        for row in sheet.iter_rows(min_row=8, max_row=last, min_col=1, max_col=11):
            for cell in row:
                if cell.value is None:
                    continue
                if cell.row <= 17 and cell.value == original[cell.row - 8][cell.column - 1]:
                    continue
                if allowed.get(cell.coordinate) == cell.value:
                    continue
                raise ValueError(f"Unexpected data in {cell.coordinate}; refusing to overwrite it.")
        for address, expected in allowed.items():
            if sheet[address].value not in (None, expected):
                raise ValueError(f"Unexpected data in {address}; refusing to overwrite it.")
        return slots
    finally:
        book.close()


def display_formulas(slots: int) -> list[list[str]]:
    source = "'All comparison data'!"
    rows = []
    for row in range(8, slots + 8):
        key = f"{source}$K{row}"
        gap = f"{source}$E{row}"
        direction = (
            f'=IF({key}="","",IF({gap}<0,"Faster",IF({gap}>0,"Slower","Equal")))'
        )
        values = []
        for column in "BCDEFGHIJK":
            value = f"{source}{column}{row}"
            if column in "FH":
                values.append(f'=IF({key}="","",IF({value}="","",{value}))')
            else:
                values.append(f'=IF({key}="","",{value})')
        rows.append([direction, *values])
    return rows


EXCEL_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null
try {
    $data = Get-Content -Raw -LiteralPath $env:AIR_COMPLETE_PAYLOAD | ConvertFrom-Json
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($env:AIR_COMPLETE_OUTPUT, 0, $false)
    $sheet = $book.Worksheets.Item('Executive charts')
    $excel.Calculation = -4135
    $slots = $data.rows.Count
    $last = $slots + 7
    for ($i=$sheet.ChartObjects().Count; $i -ge 1; $i--) {
        $sheet.ChartObjects($i).Delete()
    }
    $clearLast = [math]::Max($last, 17)
    $sheet.Range("A8:K$clearLast").ClearContents() | Out-Null
    $sheet.Range('A20').ClearContents() | Out-Null
    $sheet.Range('A49').ClearContents() | Out-Null
    $sheet.Range('A2').Value2 = 'All comparable axis / historic FF / BEST2 flow combinations, in source order.'
    $sheet.Range('A6').Value2 = 'Group # identifies the BEST2 flow. Edit shipment detail or BEST2 input TT/FF to update the table and chart. The table filter does not filter the chart.'
    for ($r=0; $r -lt $slots; $r++) {
        for ($c=0; $c -lt 11; $c++) {
            $sheet.Cells.Item($r+8,$c+1).Formula=$data.rows[$r][$c]
        }
    }
    $sheet.Range("A7:K$last").Borders.LineStyle = 1
    $sheet.Range("C8:E$last").NumberFormat = '0.00'
    $sheet.Range("F8:F$last").NumberFormat = '0.0%'
    $sheet.Range("H8:H$last").NumberFormat = '0.00'
    $sheet.Range("A7:K$last").AutoFilter() | Out-Null
    $sheet.Range("A$($last+2)").Value2 = 'All comparable flows | Historic average versus BEST2 proposed transit time'
    $chartObj = $sheet.ChartObjects().Add(10, $sheet.Range("A$($last+3)").Top, 1080, [math]::Max(390, 140 + 24*$slots))
    $chart = $chartObj.Chart
    $chart.ChartType = 57
    $chart.PlotVisibleOnly = $false
    $chart.HasTitle = $true
    $chart.ChartTitle.Text = "Historic vs BEST2 Transit Time | All Comparable Flows`nHistoric: all services, adjusted | BEST2: Express | Country-axis match; delivery scope unverified"
    $chart.ChartTitle.Format.TextFrame2.TextRange.Font.Size = 12
    $chart.HasLegend = $true
    $chart.Legend.Position = -4107
    $labels = "='Executive charts'!`$B`$8:`$B`$$last"
    $hist = $chart.SeriesCollection().NewSeries()
    $hist.Name = 'Historic average (all services)'
    $hist.Values = "='All comparison data'!`$P`$8:`$P`$$last"
    $hist.XValues = $labels
    $hist.Format.Fill.ForeColor.RGB = 10638598
    $hist.ApplyDataLabels() | Out-Null
    $tender = $chart.SeriesCollection().NewSeries()
    $tender.Name = 'Tender proposed (Express)'
    $tender.Values = "='All comparison data'!`$Q`$8:`$Q`$$last"
    $tender.XValues = $labels
    $tender.Format.Fill.ForeColor.RGB = 15773696
    $tender.ApplyDataLabels() | Out-Null
    $numberFormat = '0' + $excel.International(3) + '0'
    foreach ($series in @($hist,$tender)) {
        foreach ($point in $series.Points()) {
            $point.DataLabel.NumberFormatLinked = $false
            $point.DataLabel.NumberFormatLocal = $numberFormat
        }
    }
    $chart.Axes(1).ReversePlotOrder = $true
    $chart.Axes(2).HasTitle = $true
    $chart.Axes(2).AxisTitle.Text = 'Calendar days'
    $chart.Axes(2).TickLabels.NumberFormatLinked = $false
    $chart.Axes(2).TickLabels.NumberFormatLocal = $numberFormat
    $sheet.Activate() | Out-Null
    $excel.Calculation = -4105
    $excel.CalculateFullRebuild()
    foreach ($ws in $book.Worksheets) {
        $range = $ws.UsedRange
        if ($ws.Name -eq 'All comparison data') { $range = $ws.Range("A1:K$last") }
        try { $errors = $range.SpecialCells(-4123,16) }
        catch [System.Runtime.InteropServices.COMException] { $errors = $null }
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


def create_report(source: Path, output: Path) -> None:
    if os.name != "nt":
        raise RuntimeError("Creating the executive chart requires Windows and Excel.")
    if output.exists():
        raise FileExistsError(f"Output already exists: {output}")
    snapshot = read_shared(source)
    slots = validate_source(snapshot)
    with TemporaryDirectory() as temporary:
        temp = Path(temporary)
        temp_report = temp / "executive_complete.xlsx"
        temp_report.write_bytes(snapshot)
        payload = temp / "payload.json"
        payload.write_text(json.dumps({"rows": display_formulas(slots)}), encoding="utf-8")
        env = os.environ.copy()
        env["AIR_COMPLETE_OUTPUT"] = str(temp_report)
        env["AIR_COMPLETE_PAYLOAD"] = str(payload)
        encoded = base64.b64encode(EXCEL_SCRIPT.encode("utf-16le")).decode("ascii")
        result = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
            capture_output=True, text=True, env=env,
        )
        if result.returncode:
            raise RuntimeError(f"Excel chart generation failed:\n{result.stderr}\n{result.stdout}")
        output.write_bytes(temp_report.read_bytes())
    print(f"Report: {output}; comparison slots: {slots}.")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()
    create_report(args.input, args.output)


if __name__ == "__main__":
    main()
