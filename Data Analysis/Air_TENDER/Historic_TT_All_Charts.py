"""Add paginated charts for every comparable historic versus BEST2 flow.

Requires Windows and Excel. The input is read as a last-saved snapshot, including
when it is open in Excel; the input workbook is never modified.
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
from openpyxl.utils.cell import range_boundaries

from Air_tender_ET100 import read_shared
import Historic_Air_TT as historic
import Historic_TT_Executive_Charts as executive
import Historic_TT_vs_Best2 as comparison


DEFAULT_INPUT = executive.DEFAULT_OUTPUT
DEFAULT_OUTPUT = historic.DIRECTORY / "Air_TT_Best2_All_Charts.xlsx"
DATA_SHEET = "All comparison data"
PAGE_SIZE = 10
FIRST_ROW = 8


def source_end_row(data: bytes) -> int:
    book = load_workbook(BytesIO(data), read_only=False, data_only=False, keep_links=False)
    try:
        if executive.SHEET not in book.sheetnames:
            raise ValueError("The source workbook does not contain Executive charts.")
        if DATA_SHEET in book.sheetnames or any(name.startswith("All charts ") for name in book.sheetnames):
            raise ValueError("All-comparison charts already exist in the source workbook.")
        sheet = book[comparison.SHEET]
        headers = tuple(sheet.cell(3, col).value for col in range(1, len(comparison.HEADERS) + 1))
        if headers != comparison.HEADERS or not sheet.auto_filter.ref:
            raise ValueError("The comparison headers or filter range are missing or invalid.")
        first_col, first_row, last_col, last_row = range_boundaries(sheet.auto_filter.ref)
        if (first_col, first_row, last_col) != (1, 3, 20) or last_row < 4:
            raise ValueError("The comparison table filter range is invalid.")
        return last_row
    finally:
        book.close()


def report_formulas(last_row: int) -> tuple[list[list], list[list]]:
    source = "'Historic vs BEST2'!"
    last_helper = FIRST_ROW + last_row - 4
    ranks = []
    rows = []
    for offset, source_row in enumerate(range(4, last_row + 1)):
        row = FIRST_ROW + offset
        valid = f'{source}$S{source_row}="Country-axis match"'
        numeric = f'ISNUMBER({source}$Q{source_row})'
        rank = (
            f'=IF(AND({valid},{numeric}),COUNTIFS({source}$S$4:$S{source_row},'
            f'"Country-axis match",{source}$Q$4:$Q{source_row},">=-1E+307"),"")'
        )
        ranks.append([source_row, rank])
        selected = (f'=IFERROR(INDEX($M${FIRST_ROW}:$M${last_helper},'
                    f'MATCH({offset + 1},$N${FIRST_ROW}:$N${last_helper},0)),"")')

        def src(column: str) -> str:
            return f"INDEX({source}${column}:${column},$K{row})"

        label = (f'=IF($K{row}="","",{src("A")}&" | "&{src("C")}&" -> "&'
                 f'{src("O")}&" | n="&{src("D")}&" | #"&{src("M")})')
        display = [
            f'=IF($K{row}="","",{src("A")})', label,
            *[f'=IF($K{row}="","",{src(col)})' for col in ("E", "P", "Q", "R", "D", "H", "B", "N")],
            selected,
        ]
        chart_values = [
            f'=IF($K{row}="",NA(),C{row})',
            f'=IF($K{row}="",NA(),D{row})',
            f'=IF($K{row}="",NA(),IF(E{row}<0,E{row},NA()))',
            f'=IF($K{row}="",NA(),IF(E{row}>=0,E{row},NA()))',
        ]
        rows.append(display + chart_values)
    return ranks, rows


CHART_FUNCTION = r"""
function Add-FlowCharts($pageSheet, $page, $pages, $start, $end, $firstTop, $secondTop, $numberFormat) {
    $categories = "='All comparison data'!`$B`$$start`:`$B`$$end"
    $historicValues = "='All comparison data'!`$P`$$start`:`$P`$$end"
    $bestValues = "='All comparison data'!`$Q`$$start`:`$Q`$$end"
    $fasterValues = "='All comparison data'!`$R`$$start`:`$R`$$end"
    $slowerValues = "='All comparison data'!`$S`$$start`:`$S`$$end"
    $chart = $pageSheet.ChartObjects().Add(10, $firstTop, 1080, 390).Chart
    $chart.ChartType=57
    $chart.PlotVisibleOnly=$false
    $chart.HasTitle=$true
    $chart.ChartTitle.Text="Historic vs BEST2 Transit Time | All Comparisons ($page/$pages)`nHistoric: all services, adjusted | BEST2: Express | Country-axis match; delivery scope unverified"
    $chart.ChartTitle.Format.TextFrame2.TextRange.Font.Size=12
    $chart.HasLegend=$true
    $chart.Legend.Position=-4107
    $hist=$chart.SeriesCollection().NewSeries()
    $hist.Name='Historic average (all services)'
    $hist.Values=$historicValues
    $hist.XValues=$categories
    $hist.Format.Fill.ForeColor.RGB=10638598
    $hist.ApplyDataLabels() | Out-Null
    $best=$chart.SeriesCollection().NewSeries()
    $best.Name='BEST2 proposed (Express)'
    $best.Values=$bestValues
    $best.XValues=$categories
    $best.Format.Fill.ForeColor.RGB=15773696
    $best.ApplyDataLabels() | Out-Null
    foreach ($series in @($hist,$best)) {
        foreach ($point in $series.Points()) {
            $point.DataLabel.NumberFormatLinked=$false
            $point.DataLabel.NumberFormatLocal=$numberFormat
        }
    }
    $chart.Axes(1).ReversePlotOrder=$true
    $chart.Axes(2).HasTitle=$true
    $chart.Axes(2).AxisTitle.Text='Calendar days'
    $chart.Axes(2).TickLabels.NumberFormatLinked=$false
    $chart.Axes(2).TickLabels.NumberFormatLocal=$numberFormat
    $gap=$pageSheet.ChartObjects().Add(10, $secondTop, 1080, 390).Chart
    $gap.ChartType=58
    $gap.PlotVisibleOnly=$false
    $gap.HasTitle=$true
    $gap.ChartTitle.Text="BEST2 Transit Time Gap | All Comparisons ($page/$pages)`nHistoric: all services, adjusted | BEST2: Express | Country-axis match; delivery scope unverified"
    $gap.ChartTitle.Format.TextFrame2.TextRange.Font.Size=12
    $gap.HasLegend=$true
    $gap.Legend.Position=-4107
    $fast=$gap.SeriesCollection().NewSeries()
    $fast.Name='Faster (negative gap)'
    $fast.Values=$fasterValues
    $fast.XValues=$categories
    $fast.Format.Fill.ForeColor.RGB=5479207
    $fast.ApplyDataLabels() | Out-Null
    $slow=$gap.SeriesCollection().NewSeries()
    $slow.Name='Slower or equal (non-negative gap)'
    $slow.Values=$slowerValues
    $slow.XValues=$categories
    $slow.Format.Fill.ForeColor.RGB=4277970
    $slow.ApplyDataLabels() | Out-Null
    foreach ($series in @($fast,$slow)) {
        foreach ($point in $series.Points()) {
            $point.DataLabel.NumberFormatLinked=$false
            $point.DataLabel.NumberFormatLocal='+' + $numberFormat + ';-' + $numberFormat + ';' + $numberFormat
        }
    }
    $gap.Axes(1).ReversePlotOrder=$true
    $gap.Axes(1).TickLabelPosition=-4134
    $gap.Axes(2).HasTitle=$true
    $gap.Axes(2).AxisTitle.Text='Calendar days | faster < 0 | slower > 0'
    $gap.Axes(2).TickLabels.NumberFormatLinked=$false
    $gap.Axes(2).TickLabels.NumberFormatLocal=$numberFormat
}
"""

EXCEL_SCRIPT = CHART_FUNCTION + r"""
$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null
try {
    $data = Get-Content -Raw -LiteralPath $env:AIR_ALL_PAYLOAD | ConvertFrom-Json
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($env:AIR_ALL_OUTPUT, 0, $false)
    $excel.Calculation = -4135
    $dataSheet = $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count))
    $dataSheet.Name = 'All comparison data'
    $dataSheet.Range('A1').Value2 = 'ALL COMPARABLE HISTORIC VS BEST2 FLOWS'
    $dataSheet.Range('A2').Value2 = 'Every eligible axis / historic FF / BEST2 flow combination, in source order. The charts are paginated in All charts 1, 2, etc.'
    $dataSheet.Range('A3').Value2 = 'Historic: all services and modeled delivery adjustment; BEST2: Express. Country-axis match only; delivery scope not verified.'
    $dataSheet.Range('A4').Value2 = 'Group # identifies the BEST2 flow. Historic counts repeat across flow comparisons and must not be summed.'
    $dataSheet.Range('A5').Value2 = 'Existing comparable groups and chart slots update automatically. Regenerate if new groups or flows are added.'
    $dataSheet.Range('A6').Value2 = 'Hidden chart-data cells intentionally use #N/A to suppress empty or opposite-direction bars.'
    $dataSheet.Range('A1').Font.Bold = $true
    $dataSheet.Range('A1').Font.Size = 16
    $headers = @('Axis','Axis | historic FF -> BEST2 FF | n | group','Historic average days','BEST2 TT days','Gap days','Gap %','Historic n','Historic SD days','Origin region','BEST2 flow','Comparison row')
    for ($i=0; $i -lt $headers.Count; $i++) { $dataSheet.Cells.Item(7,$i+1).Value2 = $headers[$i] }
    $header=$dataSheet.Range('A7:K7')
    $header.Font.Bold=$true
    $header.Font.Color=16777215
    $header.Interior.Color=6104600
    $header.WrapText=$true
    $header.RowHeight=32
    for ($r=0; $r -lt $data.rows.Count; $r++) {
        for ($c=0; $c -lt 11; $c++) {
            $dataSheet.Cells.Item($r+8,$c+1).Formula=$data.rows[$r][$c]
        }
        $dataSheet.Cells.Item($r+8,13).Value2=[double]$data.ranks[$r][0]
        $dataSheet.Cells.Item($r+8,14).Formula=$data.ranks[$r][1]
        for ($c=0; $c -lt 4; $c++) {
            $dataSheet.Cells.Item($r+8,$c+16).Formula=$data.rows[$r][$c+11]
        }
    }
    $dataSheet.Columns.Item('A:A').ColumnWidth=20
    $dataSheet.Columns.Item('B:B').ColumnWidth=54
    $dataSheet.Columns.Item('C:I').ColumnWidth=15
    $dataSheet.Columns.Item('J:J').ColumnWidth=43
    $dataSheet.Columns.Item('K:K').ColumnWidth=14
    $dataSheet.Columns.Item('M:T').Hidden=$true
    $last = $data.rows.Count + 7
    $dataSheet.Range("C8:E$last").NumberFormat='0.00'
    $dataSheet.Range("F8:F$last").NumberFormat='0.0%'
    $dataSheet.Range("H8:H$last").NumberFormat='0.00'
    $dataSheet.Range("A7:K$last").AutoFilter() | Out-Null
    $decimal = $excel.International(3)
    $numberFormat = '0' + $decimal + '0'
    $pages = [int][math]::Ceiling($data.rows.Count / 10.0)
    for ($page=1; $page -le $pages; $page++) {
        $pageSheet = $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count))
        $pageSheet.Name = "All charts $page"
        $pageSheet.Range('A1').Value2 = "ALL COMPARABLE FLOWS | PAGE $page OF $pages"
        $pageSheet.Range('A1').Font.Bold = $true
        $pageSheet.Range('A1').Font.Size = 16
        $pageSheet.Range('A2').Value2 = 'See All comparison data for full flow names, regions, sample sizes and underlying calculations.'
        $pageSheet.Range('A3').Value2 = 'Labels: country axis | historic FF -> BEST2 FF | historic n | BEST2 flow group #.'
        $start = 8 + (($page-1)*10)
        $end = [math]::Min($start+9, $last)
        Add-FlowCharts $pageSheet $page $pages $start $end ($pageSheet.Range('A5').Top) ($pageSheet.Range('A34').Top) $numberFormat
    }
    $book.Worksheets.Item('All charts 1').Activate() | Out-Null
    $excel.Calculation=-4105
    $excel.CalculateFullRebuild()
    foreach ($ws in $book.Worksheets) {
        $range = $ws.UsedRange
        if ($ws.Name -eq 'All comparison data') { $range = $ws.Range("A1:K$last") }
        try { $errors=$range.SpecialCells(-4123,16) }
        catch [System.Runtime.InteropServices.COMException] { $errors=$null }
        if ($null -ne $errors) { throw "Formula errors in worksheet $($ws.Name)." }
    }
    $book.Save()
    $book.Close($false)
    $book=$null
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
        raise RuntimeError("Creating the charts requires Windows and Excel.")
    if output.exists():
        raise FileExistsError(f"Output already exists: {output}")
    snapshot = read_shared(source)
    last_row = source_end_row(snapshot)
    ranks, rows = report_formulas(last_row)
    with TemporaryDirectory() as temporary:
        temp = Path(temporary)
        temp_report = temp / "all_charts.xlsx"
        temp_report.write_bytes(snapshot)
        payload_path = temp / "payload.json"
        payload_path.write_text(json.dumps({"ranks": ranks, "rows": rows}), encoding="utf-8")
        env = os.environ.copy()
        env["AIR_ALL_PAYLOAD"] = str(payload_path)
        env["AIR_ALL_OUTPUT"] = str(temp_report)
        encoded = base64.b64encode(EXCEL_SCRIPT.encode("utf-16le")).decode("ascii")
        result = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
            capture_output=True, text=True, env=env,
        )
        if result.returncode:
            raise RuntimeError(f"Excel chart generation failed:\n{result.stderr}\n{result.stdout}")
        output.write_bytes(temp_report.read_bytes())
    print(f"Report: {output}; comparison slots: {len(rows)}.")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()
    create_report(args.input, args.output)


if __name__ == "__main__":
    main()
