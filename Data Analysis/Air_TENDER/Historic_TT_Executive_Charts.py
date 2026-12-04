"""Add dynamic executive charts to a copy of the historic versus BEST2 workbook.

Requires Windows and Excel. Existing shipment and tender inputs stay in the
copied workbook; chart selections recalculate when existing comparisons change.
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
from openpyxl.utils.cell import range_boundaries

import Historic_Air_TT as historic
import Historic_TT_vs_Best2 as comparison


DEFAULT_INPUT = comparison.DEFAULT_OUTPUT
DEFAULT_OUTPUT = historic.DIRECTORY / "Air_TT_Best2_Executive.xlsx"
SHEET = "Executive charts"
DATA_FIRST_ROW = 8
TOP_PER_DIRECTION = 5


def comparison_end_row(path: Path) -> int:
    workbook = load_workbook(path, read_only=False, data_only=False, keep_links=False)
    try:
        if SHEET in workbook.sheetnames:
            raise ValueError(f"'{SHEET}' already exists in the source workbook.")
        sheet = workbook[comparison.SHEET]
        headers = tuple(sheet.cell(3, col).value for col in range(1, len(comparison.HEADERS) + 1))
        if headers != comparison.HEADERS:
            raise ValueError("Historic vs BEST2 headers do not match the expected comparison.")
        if not sheet.auto_filter.ref:
            raise ValueError("The comparison table has no filter range.")
        first_col, first_row, last_col, last_row = range_boundaries(sheet.auto_filter.ref)
        if (first_col, first_row, last_col) != (1, 3, 20) or last_row < 4:
            raise ValueError("The comparison table filter range is invalid.")
        return last_row
    finally:
        workbook.close()


def rank_formulas(last_row: int) -> list[list[str | int]]:
    source = "'Historic vs BEST2'!"
    status_all = f"{source}$S$4:$S${last_row}"
    gap_all = f"{source}$Q$4:$Q${last_row}"
    rows = []
    for row in range(4, last_row + 1):
        status = f"{source}$S{row}"
        gap = f"{source}$Q{row}"
        status_so_far = f"{source}$S$4:$S{row}"
        gap_so_far = f"{source}$Q$4:$Q{row}"
        tie = f'COUNTIFS({status_so_far},"Country-axis match",{gap_so_far},{gap})'
        fast = (f'=IF(AND({status}="Country-axis match",ISNUMBER({gap}),{gap}<0),'
                f'COUNTIFS({status_all},"Country-axis match",{gap_all},"<"&{gap})+{tie},"")')
        slow = (f'=IF(AND({status}="Country-axis match",ISNUMBER({gap}),{gap}>0),'
                f'COUNTIFS({status_all},"Country-axis match",{gap_all},">"&{gap})+{tie},"")')
        rows.append([row, fast, slow])
    return rows


def display_formulas(last_row: int) -> list[list[str]]:
    last_helper = DATA_FIRST_ROW + last_row - 4
    source = "'Historic vs BEST2'!"
    rows = []
    for offset in range(TOP_PER_DIRECTION * 2):
        row = DATA_FIRST_ROW + offset
        faster = offset < TOP_PER_DIRECTION
        rank = offset + 1 if faster else offset - TOP_PER_DIRECTION + 1
        ranking_col = "O" if faster else "P"
        selected = (f'=IFERROR(INDEX($N${DATA_FIRST_ROW}:$N${last_helper},'
                    f'MATCH({rank},${ranking_col}${DATA_FIRST_ROW}:${ranking_col}${last_helper},0)),"")')
        def src(column: str) -> str:
            return f"INDEX({source}${column}:${column},$K{row})"
        label = (f'=IF($K{row}="","",{src("A")}&" | "&{src("C")}&" -> "&'
                 f'{src("O")}&" | n="&{src("D")}&" | #"&{src("M")})')
        rows.append([
            f'=IF($K{row}="","","{"Faster" if faster else "Slower"}")',
            label,
            *[f'=IF($K{row}="","",{src(col)})' for col in ("E", "P", "Q", "R", "D", "H", "B", "N")],
            selected,
        ])
    return rows


EXCEL_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null
try {
    $data = Get-Content -Raw -LiteralPath $env:AIR_EXEC_PAYLOAD | ConvertFrom-Json
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($env:AIR_EXEC_OUTPUT, 0, $false)
    $excel.Calculation = -4135
    $sheet = $book.Worksheets.Add($book.Worksheets.Item(1))
    $sheet.Name = 'Executive charts'
    $sheet.Range('A1').Value2 = 'AIRFREIGHT TRANSIT TIME | HISTORIC VS BEST2'
    $sheet.Range('A2').Value2 = 'Top 5 faster and top 5 slower comparisons by BEST2 minus historic days. Ties follow source order.'
    $sheet.Range('A3').Value2 = 'Historic: all services, airport TT plus modeled delivery days. BEST2: Express, 100% TT scoring.'
    $sheet.Range('A4').Value2 = 'Country-axis match only; FFs and facilities can differ. BEST2 delivery scope is not verified. Not a like-for-like comparison or performance guarantee.'
    $sheet.Range('A5').Value2 = 'Negative gap = faster proposed TT; positive = slower. Historic sample sizes repeat across tender flows; do not sum them.'
    $sheet.Range('A6').Value2 = 'Group # identifies the BEST2 flow. Edit shipment detail or BEST2 input TT/FF to recalculate rankings and charts.'
    $sheet.Range('A1').Font.Bold = $true
    $sheet.Range('A1').Font.Size = 17
    $sheet.Range('A1').Font.Color = 6104600
    $headers = @('Direction','Axis | historic FF -> BEST2 FF | n | group','Historic average days','BEST2 TT days','Gap days','Gap %','Historic n','Historic SD days','Origin region','BEST2 flow','Comparison row')
    for ($i=0; $i -lt $headers.Count; $i++) { $sheet.Cells.Item(7,$i+1).Value2 = $headers[$i] }
    $header=$sheet.Range('A7:K7')
    $header.Font.Bold=$true
    $header.Font.Color=16777215
    $header.Interior.Color=6104600
    $header.WrapText=$true
    $header.RowHeight=32
    for ($r=0; $r -lt $data.display.Count; $r++) {
        for ($c=0; $c -lt $data.display[$r].Count; $c++) {
            $sheet.Cells.Item($r+8,$c+1).Formula=$data.display[$r][$c]
        }
    }
    for ($r=0; $r -lt $data.ranks.Count; $r++) {
        $sheet.Cells.Item($r+8,14).Value2=[double]$data.ranks[$r][0]
        $sheet.Cells.Item($r+8,15).Formula=$data.ranks[$r][1]
        $sheet.Cells.Item($r+8,16).Formula=$data.ranks[$r][2]
    }
    $sheet.Columns.Item('A:A').ColumnWidth=12
    $sheet.Columns.Item('B:B').ColumnWidth=54
    $sheet.Columns.Item('C:I').ColumnWidth=15
    $sheet.Columns.Item('J:J').ColumnWidth=43
    $sheet.Columns.Item('K:K').ColumnWidth=13
    $sheet.Columns.Item('N:P').Hidden=$true
    $sheet.Range('C8:E17').NumberFormat='0.00'
    $sheet.Range('F8:F17').NumberFormat='0.0%'
    $sheet.Range('H8:H17').NumberFormat='0.00'
    $sheet.Range('A7:K17').Borders.LineStyle=1
    $sheet.Range('A20').Value2 = 'Historic versus proposed TT | Top 5 faster and top 5 slower'
    $sheet.Range('A49').Value2 = 'BEST2 minus historic | Negative = faster, positive = slower'
    $chartObj = $sheet.ChartObjects().Add(10, $sheet.Range('A21').Top, 1080, 390)
    $chart = $chartObj.Chart
    $chart.ChartType = 57
    $chart.HasTitle = $true
    $chart.ChartTitle.Text = "Historic vs BEST2 Transit Time | Top Changes`nHistoric: all services, adjusted | BEST2: Express | Country-axis match; delivery scope unverified"
    $chart.ChartTitle.Format.TextFrame2.TextRange.Font.Size = 12
    $chart.HasLegend = $true
    $chart.Legend.Position = -4107
    $decimal = $excel.International(3)
    $numberFormat = '0' + $decimal + '0'
    $historicSeries = $chart.SeriesCollection().NewSeries()
    $historicSeries.Name = 'Historic average (all services)'
    $historicSeries.Values = "='Executive charts'!`$C`$8:`$C`$17"
    $historicSeries.XValues = "='Executive charts'!`$B`$8:`$B`$17"
    $historicSeries.Format.Fill.ForeColor.RGB = 10638598
    $historicSeries.ApplyDataLabels() | Out-Null
    $bestSeries = $chart.SeriesCollection().NewSeries()
    $bestSeries.Name = 'BEST2 proposed (Express)'
    $bestSeries.Values = "='Executive charts'!`$D`$8:`$D`$17"
    $bestSeries.XValues = "='Executive charts'!`$B`$8:`$B`$17"
    $bestSeries.Format.Fill.ForeColor.RGB = 15773696
    $bestSeries.ApplyDataLabels() | Out-Null
    foreach ($series in @($historicSeries,$bestSeries)) {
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
    $chartObj2 = $sheet.ChartObjects().Add(10, $sheet.Range('A50').Top, 1080, 390)
    $gapChart = $chartObj2.Chart
    $gapChart.ChartType = 57
    $gapChart.HasTitle = $true
    $gapChart.ChartTitle.Text = "BEST2 Transit Time Gap | Proposed Minus Historic`nHistoric: all services, adjusted | BEST2: Express | Country-axis match; delivery scope unverified"
    $gapChart.ChartTitle.Format.TextFrame2.TextRange.Font.Size = 12
    $gapChart.HasLegend = $false
    $gapSeries = $gapChart.SeriesCollection().NewSeries()
    $gapSeries.Name = 'BEST2 minus historic (days)'
    $gapSeries.Values = "='Executive charts'!`$E`$8:`$E`$17"
    $gapSeries.XValues = "='Executive charts'!`$B`$8:`$B`$17"
    for ($i=1; $i -le 10; $i++) {
        if ($i -le 5) { $gapSeries.Points($i).Format.Fill.ForeColor.RGB=5479207 }
        else { $gapSeries.Points($i).Format.Fill.ForeColor.RGB=4277970 }
    }
    $gapSeries.ApplyDataLabels() | Out-Null
    foreach ($point in $gapSeries.Points()) {
        $point.DataLabel.NumberFormatLinked = $false
        $point.DataLabel.NumberFormatLocal = '+' + $numberFormat + ';-' + $numberFormat + ';' + $numberFormat
    }
    $gapChart.Axes(1).ReversePlotOrder = $true
    $gapChart.Axes(1).TickLabelPosition = -4134
    $gapChart.Axes(2).HasTitle = $true
    $gapChart.Axes(2).AxisTitle.Text = 'Calendar days | faster < 0 | slower > 0'
    $gapChart.Axes(2).TickLabels.NumberFormatLinked = $false
    $gapChart.Axes(2).TickLabels.NumberFormatLocal = $numberFormat
    $sheet.Activate() | Out-Null
    $sheet.Range('C8').Select() | Out-Null
    $excel.ActiveWindow.FreezePanes = $true
    $excel.Calculation = -4105
    $excel.CalculateFullRebuild()
    foreach ($ws in $book.Worksheets) {
        try { $errors = $ws.UsedRange.SpecialCells(-4123,16) }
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
        raise RuntimeError("Creating the executive charts requires Windows and Excel.")
    if output.exists():
        raise FileExistsError(f"Output already exists: {output}")
    last_row = comparison_end_row(source)
    payload = {"display": display_formulas(last_row), "ranks": rank_formulas(last_row)}
    with TemporaryDirectory() as temporary:
        temp = Path(temporary)
        temp_report = temp / "executive.xlsx"
        shutil.copy2(source, temp_report)
        payload_path = temp / "payload.json"
        payload_path.write_text(json.dumps(payload), encoding="utf-8")
        env = os.environ.copy()
        env["AIR_EXEC_PAYLOAD"] = str(payload_path)
        env["AIR_EXEC_OUTPUT"] = str(temp_report)
        encoded = base64.b64encode(EXCEL_SCRIPT.encode("utf-16le")).decode("ascii")
        result = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
            capture_output=True, text=True, env=env,
        )
        if result.returncode:
            raise RuntimeError(f"Excel chart generation failed:\n{result.stderr}\n{result.stdout}")
        shutil.copyfile(temp_report, output)
    print(f"Report: {output}; comparison rows: {last_row - 3}.")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()
    create_report(args.input, args.output)


if __name__ == "__main__":
    main()
