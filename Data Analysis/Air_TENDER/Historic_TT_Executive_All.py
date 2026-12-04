"""Add all comparable flow charts to Executive charts without replacing existing charts.

Requires Windows and Excel. The existing all-charts report is copied from its
last-saved state, including when it is open in Excel.
"""

from __future__ import annotations

import argparse
import base64
from io import BytesIO
import os
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

from Air_tender_ET100 import read_shared
import Historic_Air_TT as historic
import Historic_TT_All_Charts as all_charts
import Historic_TT_Executive_Charts as executive


DEFAULT_INPUT = all_charts.DEFAULT_OUTPUT
DEFAULT_OUTPUT = historic.DIRECTORY / "Air_TT_Best2_Executive_All.xlsx"


def chart_slot_count(snapshot: bytes) -> int:
    book = load_workbook(BytesIO(snapshot), data_only=False, read_only=False, keep_links=False)
    try:
        if executive.SHEET not in book.sheetnames or all_charts.DATA_SHEET not in book.sheetnames:
            raise ValueError("The source workbook does not contain executive and all-comparison sheets.")
        sheet = book[all_charts.DATA_SHEET]
        if not sheet.auto_filter.ref:
            raise ValueError("The all-comparison table has no filter range.")
        first_col, first_row, last_col, last_row = range_boundaries(sheet.auto_filter.ref)
        if (first_col, first_row, last_col) != (1, 7, 11) or last_row < 8:
            raise ValueError("The all-comparison table range is invalid.")
        slots = last_row - 7
        pages = (slots + all_charts.PAGE_SIZE - 1) // all_charts.PAGE_SIZE
        if any(f"All charts {page}" not in book.sheetnames for page in range(1, pages + 1)):
            raise ValueError("The source workbook is missing an all-comparison chart page.")
        return slots
    finally:
        book.close()


EXCEL_SCRIPT = all_charts.CHART_FUNCTION + r"""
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
    $book = $excel.Workbooks.Open($env:AIR_EXEC_ALL_OUTPUT, 0, $false)
    $sheet = $book.Worksheets.Item('Executive charts')
    $bottom = $sheet.Range('A20').Top
    foreach ($object in $sheet.ChartObjects()) {
        if ($object.Chart.HasTitle -and $object.Chart.ChartTitle.Text -like '*All Comparisons*') {
            throw 'All-comparison charts already exist in Executive charts.'
        }
        $bottom = [math]::Max($bottom, $object.Top + $object.Height)
    }
    $existingNote = $sheet.Range('A6').Value2
    $sheet.Range('A6').Value2 = $existingNote + ' Scroll below the top-change charts for all comparable flows.'
    $excel.Calculation = -4135
    $slots = [int]$env:AIR_EXEC_ALL_SLOTS
    $pages = [int][math]::Ceiling($slots / 10.0)
    $last = $slots + 7
    $numberFormat = '0' + $excel.International(3) + '0'
    for ($page=1; $page -le $pages; $page++) {
        $start = 8 + (($page-1)*10)
        $end = [math]::Min($start+9, $last)
        Add-FlowCharts $sheet $page $pages $start $end ($bottom+30) ($bottom+435) $numberFormat
        $bottom += 840
    }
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
        raise RuntimeError("Creating the executive charts requires Windows and Excel.")
    if output.exists():
        raise FileExistsError(f"Output already exists: {output}")
    snapshot = read_shared(source)
    slots = chart_slot_count(snapshot)
    with TemporaryDirectory() as temporary:
        temp_report = Path(temporary) / "executive_all.xlsx"
        temp_report.write_bytes(snapshot)
        env = os.environ.copy()
        env["AIR_EXEC_ALL_OUTPUT"] = str(temp_report)
        env["AIR_EXEC_ALL_SLOTS"] = str(slots)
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
