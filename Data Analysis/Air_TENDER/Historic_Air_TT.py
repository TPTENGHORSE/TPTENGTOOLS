"""Analyse adjusted airfreight transit times and export an Excel report.

The report adds two modeled delivery days outside Brazil and Chile, groups
shipment-level transit times and shows monthly pickup cohorts. Run with ``--help``
for paths.
"""

from __future__ import annotations

import argparse
from datetime import date, datetime
from math import isclose, isfinite
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


DIRECTORY = Path(
    r"C:\Users\OLMEDOGALVEZJorgeLui\OneDrive - Horse\Exchange VRAC"
    r"\02_Engineering Department\04. Tender Process\05. ONGOING TENDERS"
    r"\2027\Airfreights_All_OVS_Flows\Occon AF\Round 1"
)
DEFAULT_INPUT = DIRECTORY / "TT AIR Historic.xlsx"
DEFAULT_OUTPUT = DIRECTORY / "TT_AIR_Historic_Analysis_Dynamic.xlsx"
SHEET_NAME = "Tracker"
HEADERS = (
    "Service", "ID", "Requester", "FF", "From", "To", "POL", "POD",
    "P/Udate", "ATA", "Transit time", "Axis",
)
SERVICE_MAP = {
    "economy": "Economy",
    "normal": "Normal",
    "express": "Express",
    "spot": "Express",
    "tender": "Express",
}
SERVICES = ("Economy", "Normal", "Express", "Unclassified")
COUNTRIES = {
    "brazil": ("Brazil", "LATAM"),
    "brasil": ("Brazil", "LATAM"),
    "br": ("Brazil", "LATAM"),
    "chile": ("Chile", "LATAM"),
    "chili": ("Chile", "LATAM"),
    "cl": ("Chile", "LATAM"),
    "mexico": ("Mexico", "LATAM"),
    "china": ("China", "ASIA"),
    "india": ("India", "ASIA"),
    "japan": ("Japan", "ASIA"),
    "japon": ("Japan", "ASIA"),
    "korea": ("Korea", "ASIA"),
    "thailand": ("Thailand", "ASIA"),
    "france": ("France", "WEST_EUROPE"),
    "spain": ("Spain", "WEST_EUROPE"),
    "portugal": ("Portugal", "WEST_EUROPE"),
    "uk": ("UK", "WEST_EUROPE"),
    "romania": ("Romania", "EAST_EUROPE"),
    "turkey": ("Turkey", "EAST_EUROPE"),
}


def normalize_service(value: object) -> str:
    if value is None or (isinstance(value, str) and not value.strip()):
        return "Express"
    if not isinstance(value, str):
        return "Unclassified"
    return SERVICE_MAP.get(value.strip().casefold(), "Unclassified")


def normalize_axis(value: object) -> tuple[str, str]:
    """Return a cleaned origin-destination axis and its origin area."""
    if not isinstance(value, str):
        return "Unclassified", "Unclassified"
    parts = [part.strip() for part in value.split(">")]
    if len(parts) != 2 or not all(parts):
        return "Unclassified", "Unclassified"
    origin, area = COUNTRIES.get(parts[0].casefold(), (parts[0], "Unclassified"))
    destination = COUNTRIES.get(parts[1].casefold(), (parts[1], ""))[0]
    return f"{origin}>{destination}", area


def destination_adjustment(axis: str) -> tuple[str, int] | None:
    """Return the destination country and modeled delivery days when known."""
    parts = axis.split(">")
    if len(parts) != 2:
        return None
    destination = parts[1].strip()
    if not destination or destination.casefold() in {
        "unknown", "unclassified", "n/a", "na", "not specified", "missing", "-"
    }:
        return None
    return destination, 0 if destination.casefold() in {"brazil", "chile"} else 2


def _as_datetime(value: object) -> datetime | None:
    if isinstance(value, datetime):
        return value.replace(tzinfo=None) if value.tzinfo is None else None
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    return None


def _nonnegative_number(value: object) -> bool:
    return (
        isinstance(value, (int, float))
        and not isinstance(value, bool)
        and isfinite(value)
        and value >= 0
    )


def read_shipments(path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Validate source transit times, add delivery days and report data issues."""
    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    accepted = []
    issues = []
    try:
        if SHEET_NAME not in workbook.sheetnames:
            raise ValueError(f"Required worksheet '{SHEET_NAME}' was not found.")
        sheet = workbook[SHEET_NAME]
        header = next(sheet.iter_rows(min_row=1, max_row=1, max_col=len(HEADERS), values_only=True))
        if tuple(header) != HEADERS:
            raise ValueError(f"Unexpected headers in '{SHEET_NAME}': {header!r}")

        for source_row, values in enumerate(
            sheet.iter_rows(min_row=2, max_col=len(HEADERS), values_only=True), start=2
        ):
            if all(value is None for value in values):
                continue
            raw = dict(zip(HEADERS, values))
            ff = raw["FF"].strip() if isinstance(raw["FF"], str) else ""
            if ff.casefold() == "ne":
                ff = "Nippon Express"
            pickup = _as_datetime(raw["P/Udate"])
            arrival = _as_datetime(raw["ATA"])
            days = raw["Transit time"]
            reasons = []
            if not ff:
                reasons.append("Missing freight forwarder")
            if pickup is None or arrival is None:
                reasons.append("Missing or invalid pickup/ATA date")
            if not _nonnegative_number(days):
                reasons.append("Missing, non-numeric or negative transit time")
            if pickup is not None and arrival is not None:
                elapsed = (arrival - pickup).total_seconds() / 86400
                if elapsed < 0:
                    reasons.append("ATA is before pickup")
                elif _nonnegative_number(days) and not isclose(
                    days, elapsed, rel_tol=0, abs_tol=1e-6
                ):
                    reasons.append("Transit time does not match ATA minus pickup")
            service = normalize_service(raw["Service"])
            axis, origin_area = normalize_axis(raw["Axis"])
            destination = destination_adjustment(axis)
            if destination is None:
                reasons.append("Missing or unknown destination country for delivery adjustment")
            if reasons:
                issues.append({
                    "Source row": source_row, "ID": raw["ID"], "FF": raw["FF"],
                    "Service as provided": raw["Service"], "Axis as provided": raw["Axis"], "Status": "Excluded",
                    "Reason": "; ".join(reasons),
                })
                continue
            if destination is None:
                raise ValueError(f"Destination unexpectedly missing in source row {source_row}.")
            warnings = []
            if service == "Unclassified":
                warnings.append("Service not mapped; included as Unclassified")
            if axis == "Unclassified":
                warnings.append("Missing or invalid axis; included as Unclassified")
            elif origin_area == "Unclassified":
                warnings.append("Origin area not mapped; included as Unclassified")
            if warnings:
                issues.append({
                    "Source row": source_row, "ID": raw["ID"], "FF": ff,
                    "Service as provided": raw["Service"], "Axis as provided": raw["Axis"], "Status": "Included",
                    "Reason": "; ".join(warnings),
                })
            accepted.append({
                "Source row": source_row, "ID": raw["ID"], "FF": ff,
                "FF as provided": raw["FF"],
                "Service as provided": raw["Service"], "Service": service,
                "Requester": raw["Requester"], "From": raw["From"], "To": raw["To"],
                "POL": raw["POL"], "POD": raw["POD"], "Pickup": pickup,
                "ATA": arrival, "Airport transit days": float(days),
                "Destination country": destination[0], "Delivery adjustment days": destination[1],
                "Adjusted transit days": float(days) + destination[1], "Axis as provided": raw["Axis"],
                "Axis": axis, "Origin area": origin_area,
                "Pickup month": datetime(pickup.year, pickup.month, 1),
            })
    finally:
        workbook.close()
    if not accepted:
        raise ValueError("No valid shipments remain after validation.")
    return pd.DataFrame(accepted), pd.DataFrame(
        issues, columns=["Source row", "ID", "FF", "Service as provided", "Axis as provided", "Status", "Reason"]
    )


def summarize(shipments: pd.DataFrame, group_columns: list[str]) -> pd.DataFrame:
    """Compute unweighted shipment statistics and last consecutive-month change."""
    summary = (
        shipments.groupby(group_columns, sort=True, dropna=False)["Adjusted transit days"]
        .agg(Shipments="size", **{
            "Average days": "mean", "Min days": "min", "Max days": "max", "Std dev (days)": "std"
        })
        .reset_index()
    )
    monthly = monthly_stats(shipments, group_columns)
    changes = []
    for keys, group in monthly.groupby(group_columns, sort=True):
        keys = keys if isinstance(keys, tuple) else (keys,)
        group = group.sort_values("Pickup month")
        latest = group.iloc[-1]
        prior_month = latest["Pickup month"] - pd.DateOffset(months=1)
        previous = group[group["Pickup month"] == prior_month]
        change = None if previous.empty else float(latest["Average days"] - previous.iloc[0]["Average days"])
        changes.append({
            **dict(zip(group_columns, keys)),
            "Latest pickup month": latest["Pickup month"],
            "Latest month shipments": int(latest["Shipments"]),
            "Previous month shipments": None if previous.empty else int(previous.iloc[0]["Shipments"]),
            "Change vs previous month": change,
        })
    return summary.merge(pd.DataFrame(changes), on=group_columns, how="left")


def monthly_stats(shipments: pd.DataFrame, group_columns: list[str]) -> pd.DataFrame:
    return (
        shipments.groupby(group_columns + ["Pickup month"], sort=True)["Adjusted transit days"]
        .agg(Shipments="size", **{
            "Average days": "mean", "Min days": "min", "Max days": "max", "Std dev (days)": "std"
        })
        .reset_index()
    )


def _write_table(sheet, title: str, description: str, frame: pd.DataFrame) -> None:
    sheet.sheet_view.showGridLines = False
    sheet.append([title])
    sheet.append([description])
    sheet.append(list(frame.columns))
    sheet["A1"].font = Font(bold=True, size=15, color="17365D")
    sheet["A2"].font = Font(italic=True, color="666666")
    for cell in sheet[3]:
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    sheet.row_dimensions[3].height = 30
    for row in frame.itertuples(index=False, name=None):
        values = [None if pd.isna(value) else value for value in row]
        sheet.append(values)
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
    for index, name in enumerate(frame.columns, 1):
        sheet.column_dimensions[get_column_letter(index)].width = min(32, max(16, len(name) + 3))
        for col in sheet.iter_cols(min_col=index, max_col=index, min_row=4):
            for cell in col:
                if name in ("Pickup month", "Latest pickup month"):
                    cell.number_format = "mmm yyyy"
                elif name in ("Pickup", "ATA"):
                    cell.number_format = "dd mmm yyyy"
                elif "days" in name.lower() or name == "Change vs previous month":
                    cell.number_format = "0.00"
    if len(frame.columns):
        sheet.auto_filter.ref = f"A3:{get_column_letter(len(frame.columns))}{sheet.max_row}"
    sheet.freeze_panes = "C4"


def _add_stats_chart(sheet, rows: int, title: str, category_title: str, *, horizontal: bool = False) -> None:
    chart = BarChart()
    chart.type = "bar" if horizontal else "col"
    chart.grouping = "clustered"
    chart.title = title
    chart.x_axis.title = "Calendar days" if horizontal else category_title
    chart.y_axis.title = category_title if horizontal else "Calendar days"
    headers = [cell.value for cell in sheet[3]]
    first_stat = headers.index("Average days") + 1
    chart.add_data(Reference(sheet, min_col=first_stat, max_col=first_stat + 2,
                             min_row=3, max_row=3 + rows), titles_from_data=True)
    chart.set_categories(Reference(sheet, min_col=1, min_row=4, max_row=3 + rows))
    chart.width, chart.height = (23, max(12, rows * 0.9)) if horizontal else (21, 11)
    sheet.add_chart(chart, f"{get_column_letter(max(11, sheet.max_column + 2))}3")


def _origin_region_formula(axis_ref: str) -> str:
    last_mapping_row = len(COUNTRIES) + 3
    return (f'=IFERROR(VLOOKUP(TRIM(LEFT({axis_ref},FIND(">",{axis_ref})-1)),'
            f"'Country mapping'!$A$4:$B${last_mapping_row},2,FALSE),\"Unclassified\")")


def _write_detail_formulas(sheet) -> None:
    headers = {cell.value: cell.column_letter for cell in sheet[3]}
    for row in range(4, sheet.max_row + 1):
        ref = lambda name: f'{headers[name]}{row}'
        axis = ref("Axis")
        destination = ref("Destination country")
        pickup, arrival = ref("Pickup"), ref("ATA")
        airport, adjusted = ref("Airport transit days"), ref("Adjusted transit days")
        sheet[f'{destination}'] = f'=IFERROR(TRIM(MID({axis},FIND(">",{axis})+1,255)),"")'
        sheet[ref("Delivery adjustment days")] = (
            f'=IF(OR({destination}="",ISNUMBER(MATCH(LOWER({destination}),'
            '{"unknown","unclassified","n/a","na","not specified","missing","-"},0))),"",'
            f'IF(OR(LOWER({destination})="brazil",LOWER({destination})="brasil",'
            f'LOWER({destination})="br",LOWER({destination})="chile",'
            f'LOWER({destination})="chili",LOWER({destination})="cl"),0,2))'
        )
        sheet[adjusted] = f'=IF({ref("Input status")}="Valid",{airport}+{ref("Delivery adjustment days")},"")'
        sheet[ref("Origin area")] = _origin_region_formula(axis)
        sheet[ref("Pickup month")] = f'=IF(ISNUMBER({pickup}),DATE(YEAR({pickup}),MONTH({pickup}),1),"")'
        sheet[ref("Input status")] = (
            f'=IF(TRIM({ref("FF")}&"")="","Missing forwarder",'
            f'IF(NOT(OR({ref("Service")}="Economy",{ref("Service")}="Normal",'
            f'{ref("Service")}="Express",{ref("Service")}="Unclassified")),"Invalid service",'
            f'IF(OR(NOT(ISNUMBER({pickup})),NOT(ISNUMBER({arrival})),{arrival}<{pickup}),"Invalid dates",'
            f'IF(OR(NOT(ISNUMBER({airport})),{airport}<0),"Invalid airport transit days",'
            f'IF(ABS({arrival}-{pickup}-{airport})>0.000001,"TT differs from dates",'
            f'IF(OR(IFERROR(FIND(">",{axis}),0)<2,'
            f'IFERROR(TRIM(LEFT({axis},FIND(">",{axis})-1)),"")="",'
            f'ISNUMBER(SEARCH(">",{destination})),{destination}="",'
            f'{ref("Delivery adjustment days")}=""),"Invalid destination","Valid"))))))'
        )
    table = Table(displayName="ShipmentData", ref=f"A3:{get_column_letter(sheet.max_column)}{sheet.max_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.auto_filter.ref = None
    sheet.add_table(table)


def _criteria(sheet, row: int, group_columns: list[str], month_ref: str | None = None) -> list[tuple[str, str]]:
    headers = {cell.value: cell.column_letter for cell in sheet[3]}
    result = [("Input status", '"Valid"')]
    result.extend((name, f'${headers[name]}{row}') for name in group_columns)
    if month_ref is not None:
        result.append(("Pickup month", month_ref))
    return result


def _count(criteria: list[tuple[str, str]]) -> str:
    args = ",".join(f"ShipmentData[{name}],{value}" for name, value in criteria)
    return f"COUNTIFS({args})"


def _stats_formulas(criteria: list[tuple[str, str]]) -> dict[str, str]:
    count = _count(criteria)
    values = "ShipmentData[Adjusted transit days]"
    args = ",".join(f"ShipmentData[{name}],{value}" for name, value in criteria)
    masks = ",".join(f"--(ShipmentData[{name}]={value})" for name, value in criteria)
    mean = f"AVERAGEIFS({values},{args})"
    total = f"SUMPRODUCT({masks},{values})"
    squares = f"SUMPRODUCT({masks},{values},{values})"
    return {
        "Shipments": f"={count}",
        "Average days": f'=IF({count}=0,"",{mean})',
        "Min days": f'=IF({count}=0,"",_xlfn.MINIFS({values},{args}))',
        "Max days": f'=IF({count}=0,"",_xlfn.MAXIFS({values},{args}))',
        "Std dev (days)": f'=IF({count}<2,"",SQRT(MAX(0,({squares}-{total}^2/{count})/({count}-1))))',
    }


def _write_stats_formulas(sheet, group_columns: list[str], *, monthly: bool = False) -> None:
    headers = {cell.value: cell.column_letter for cell in sheet[3]}
    for row in range(4, sheet.max_row + 1):
        if "Origin region" in headers:
            sheet[f'{headers["Origin region"]}{row}'] = _origin_region_formula(f'${headers["Axis"]}{row}')
        month_ref = f'${headers["Pickup month"]}{row}' if monthly else None
        criteria = _criteria(sheet, row, group_columns, month_ref)
        for name, formula in _stats_formulas(criteria).items():
            sheet[f'{headers[name]}{row}'] = formula
        if not monthly:
            count = _count(criteria)
            args = ",".join(f"ShipmentData[{name}],{value}" for name, value in criteria)
            latest = f'{headers["Latest pickup month"]}{row}'
            sheet[latest] = f'=IF({count}=0,"",_xlfn.MAXIFS(ShipmentData[Pickup month],{args}))'
            current = _count(_criteria(sheet, row, group_columns, latest))
            previous = _count(_criteria(sheet, row, group_columns, f"EDATE({latest},-1)"))
            sheet[f'{headers["Latest month shipments"]}{row}'] = f'=IF({latest}="","",{current})'
            sheet[f'{headers["Previous month shipments"]}{row}'] = f'=IF({latest}="","",IF({previous}=0,"",{previous}))'
            current_avg = _stats_formulas(_criteria(sheet, row, group_columns, latest))["Average days"][1:]
            previous_avg = _stats_formulas(_criteria(sheet, row, group_columns, f"EDATE({latest},-1)"))["Average days"][1:]
            sheet[f'{headers["Change vs previous month"]}{row}'] = (
                f'=IF({latest}="","",IF({previous}=0,"",{current_avg}-{previous_avg}))'
            )


def _write_chart_formulas(service_sheet, trend_sheet) -> None:
    for row in range(4, service_sheet.max_row + 1):
        for index, service in enumerate(SERVICES, 2):
            criteria = [("Input status", '"Valid"'), ("FF", f"$A{row}"), ("Service", f'"{service}"')]
            stats = _stats_formulas(criteria)
            service_sheet.cell(row, index, stats["Average days"])
            service_sheet.cell(row, index + len(SERVICES), stats["Std dev (days)"])
    columns = (trend_sheet.max_column - 1) // 2
    for row in range(4, trend_sheet.max_row + 1):
        for index in range(2, 2 + columns):
            ff_header = f'{get_column_letter(index)}$3'
            criteria = [("Input status", '"Valid"'), ("FF", ff_header), ("Pickup month", f"$A{row}")]
            stats = _stats_formulas(criteria)
            trend_sheet.cell(row, index, stats["Average days"])
            trend_sheet.cell(row, index + columns, stats["Std dev (days)"])


def export_report(
    output: Path, source: Path, shipments: pd.DataFrame, issues: pd.DataFrame
) -> None:
    overall = summarize(shipments, ["FF"])
    services = summarize(shipments, ["FF", "Service"])
    by_month = monthly_stats(shipments, ["FF"])
    service_month = monthly_stats(shipments, ["FF", "Service"])
    by_axis = summarize(shipments, ["Axis"])
    by_axis.insert(1, "Origin region", by_axis["Axis"].map(
        shipments.drop_duplicates("Axis").set_index("Axis")["Origin area"]
    ))
    by_area = summarize(shipments, ["Origin area"])
    workbook = Workbook()
    summary = workbook.active
    summary.title = "FF summary"
    _write_table(
        summary, "AIRFREIGHT ADJUSTED TRANSIT TIME BY FORWARDER",
        "Airport TT plus 2 modeled delivery days outside Brazil and Chile; one observation per shipment.", overall,
    )

    _add_stats_chart(summary, len(overall), "Adjusted transit time by forwarder", "Freight forwarder")

    breakdown = workbook.create_sheet("FF and service")
    _write_table(
        breakdown, "ADJUSTED TRANSIT TIME BY FORWARDER AND SERVICE",
        "Includes modeled delivery days; Spot, Tender and blank services are Express.", services,
    )

    axis_sheet = workbook.create_sheet("Axis summary")
    _write_table(
        axis_sheet, "ADJUSTED TRANSIT TIME BY AXIS",
        "Origin > destination country; includes modeled delivery days.", by_axis,
    )
    _add_stats_chart(axis_sheet, len(by_axis), "Adjusted transit time by axis", "Axis", horizontal=True)
    area_sheet = workbook.create_sheet("Origin area summary")
    _write_table(
        area_sheet, "ADJUSTED TRANSIT TIME BY ORIGIN AREA",
        "Includes modeled delivery days; UK is classified as WEST_EUROPE.", by_area,
    )
    _add_stats_chart(area_sheet, len(by_area), "Adjusted transit time by origin area", "Origin area")

    axis_detail = workbook.create_sheet("Axis FF service")
    axis_detail_data = summarize(shipments, ["Axis", "FF", "Service"])
    axis_detail_data.insert(1, "Origin region", axis_detail_data["Axis"].map(
        shipments.drop_duplicates("Axis").set_index("Axis")["Origin area"]
    ))
    _write_table(
        axis_detail, "ADJUSTED TRANSIT TIME BY AXIS, FORWARDER AND SERVICE",
        "Adjusted shipment statistics and latest consecutive-month change.", axis_detail_data,
    )
    area_detail = workbook.create_sheet("Area FF service")
    _write_table(
        area_detail, "ADJUSTED TRANSIT TIME BY ORIGIN AREA, FORWARDER AND SERVICE",
        "Adjusted shipment statistics and latest consecutive-month change.", summarize(shipments, ["Origin area", "FF", "Service"]),
    )
    axis_month = workbook.create_sheet("Axis monthly trend")
    axis_month_data = monthly_stats(shipments, ["Axis"])
    axis_month_data.insert(1, "Origin region", axis_month_data["Axis"].map(
        shipments.drop_duplicates("Axis").set_index("Axis")["Origin area"]
    ))
    _write_table(
        axis_month, "MONTHLY TREND BY AXIS",
        "Adjusted TT grouped by pickup month; the latest month may be incomplete.", axis_month_data,
    )
    area_month = workbook.create_sheet("Area monthly trend")
    _write_table(
        area_month, "MONTHLY TREND BY ORIGIN AREA",
        "Adjusted TT grouped by pickup month; the latest month may be incomplete.", monthly_stats(shipments, ["Origin area"]),
    )

    service_chart_data = workbook.create_sheet("Service chart")
    pivot_mean = shipments.pivot_table(index="FF", columns="Service", values="Adjusted transit days", aggfunc="mean")
    pivot_mean = pivot_mean.reindex(columns=SERVICES)
    pivot_std = shipments.pivot_table(index="FF", columns="Service", values="Adjusted transit days", aggfunc="std")
    pivot_std = pivot_std.reindex(index=pivot_mean.index, columns=SERVICES)
    pivot_std.columns = [f"{service} std dev (days)" for service in SERVICES]
    pivot = pd.concat([pivot_mean, pivot_std], axis=1).reset_index()
    pivot.columns.name = None
    _write_table(
        service_chart_data, "AVERAGE ADJUSTED TRANSIT TIME BY SERVICE",
        "Bars show averages; SD columns show sample standard deviation. Blank SD = fewer than two observations.", pivot,
    )
    service_chart = BarChart()
    service_chart.type = "col"
    service_chart.grouping = "clustered"
    service_chart.title = "Average adjusted transit time by FF and service"
    service_chart.y_axis.title = "Calendar days"
    service_chart.x_axis.title = "Freight forwarder"
    service_chart.display_blanks = "gap"
    service_chart.add_data(Reference(service_chart_data, min_col=2, max_col=5, min_row=3, max_row=3 + len(pivot)), titles_from_data=True)
    service_chart.set_categories(Reference(service_chart_data, min_col=1, min_row=4, max_row=3 + len(pivot)))
    service_chart.width, service_chart.height = 22, 12
    service_chart_data.add_chart(service_chart, "K3")

    month_sheet = workbook.create_sheet("Monthly trend")
    _write_table(
        month_sheet, "MONTHLY TREND BY FREIGHT FORWARDER",
        "Adjusted TT grouped by pickup month; the latest month may be incomplete.", by_month,
    )
    monthly_services = workbook.create_sheet("Monthly by service")
    _write_table(
        monthly_services, "MONTHLY TREND BY FORWARDER AND SERVICE",
        "Adjusted TT grouped by pickup month; sample sizes vary by month and route.", service_month,
    )

    trend_sheet = workbook.create_sheet("Trend chart")
    trend_mean = by_month.pivot(index="Pickup month", columns="FF", values="Average days")
    first_month, last_month = trend_mean.index.min(), trend_mean.index.max()
    months = pd.date_range(first_month, last_month, freq="MS")
    trend_mean = trend_mean.reindex(months)
    trend_std = by_month.pivot(index="Pickup month", columns="FF", values="Std dev (days)")
    trend_std = trend_std.reindex(index=months, columns=trend_mean.columns)
    trend_std.columns = [f"{ff} std dev (days)" for ff in trend_mean.columns]
    trend_data = pd.concat([trend_mean, trend_std], axis=1).reset_index()
    trend_data = trend_data.rename(columns={"index": "Pickup month"})
    trend_data.columns.name = None
    _write_table(
        trend_sheet, "MONTHLY AVERAGE ADJUSTED TRANSIT TIME",
        "Lines show averages; SD columns show sample standard deviation. Missing observations are gaps.", trend_data,
    )
    trend_chart = LineChart()
    trend_chart.title = "Monthly average adjusted transit time by forwarder"
    trend_chart.y_axis.title = "Calendar days"
    trend_chart.x_axis.title = "Pickup month"
    trend_chart.display_blanks = "gap"
    trend_chart.add_data(Reference(trend_sheet, min_col=2, max_col=1 + len(trend_mean.columns),
                                  min_row=3, max_row=3 + len(trend_data)), titles_from_data=True)
    trend_chart.set_categories(Reference(trend_sheet, min_col=1, min_row=4, max_row=3 + len(trend_data)))
    for series in trend_chart.series:
        series.marker.symbol = "circle"
        series.marker.size = 5
    trend_chart.width, trend_chart.height = 23, 12
    trend_sheet.add_chart(trend_chart, f"{get_column_letter(len(trend_data.columns) + 2)}3")

    details = workbook.create_sheet("Shipment detail")
    detail_data = shipments.copy()
    detail_data["Input status"] = "Valid"
    _write_table(details, "VALID SHIPMENTS", "Edit FF, Service, Axis, Pickup, ATA and airport transit days; see Methodology.", detail_data)
    _write_detail_formulas(details)
    mapping = workbook.create_sheet("Country mapping")
    mapping_data = pd.DataFrame(
        [(key, area) for key, (_, area) in COUNTRIES.items()],
        columns=["Origin country", "Origin region"],
    )
    _write_table(mapping, "ORIGIN REGION MAPPING", "Editable country-to-region reference; unknown origins are Unclassified.", mapping_data)

    for sheet, groups, monthly in (
        (summary, ["FF"], False), (breakdown, ["FF", "Service"], False),
        (axis_sheet, ["Axis"], False), (area_sheet, ["Origin area"], False),
        (axis_detail, ["Axis", "FF", "Service"], False),
        (area_detail, ["Origin area", "FF", "Service"], False),
        (axis_month, ["Axis"], True), (area_month, ["Origin area"], True),
        (month_sheet, ["FF"], True), (monthly_services, ["FF", "Service"], True),
    ):
        _write_stats_formulas(sheet, groups, monthly=monthly)
    _write_chart_formulas(service_chart_data, trend_sheet)
    quality = workbook.create_sheet("Data quality")
    _write_table(
        quality, "DATA QUALITY ISSUES",
        "Excluded records are not analysed; unmapped services or areas remain included as Unclassified.", issues,
    )

    notes = workbook.create_sheet("Methodology")
    excluded = int((issues["Status"] == "Excluded").sum())
    unclassified = int((shipments["Service"] == "Unclassified").sum())
    unclassified_areas = int((shipments["Origin area"] == "Unclassified").sum())
    info = pd.DataFrame([
        ("Source", str(source)),
        ("Worksheet", SHEET_NAME),
        ("Valid shipments", len(shipments)),
        ("Excluded source rows", excluded),
        ("Unclassified services", unclassified),
        ("Unclassified origin areas", unclassified_areas),
        ("Service mapping", "Economy → Economy; Normal → Normal; Express, Spot, Tender and blank → Express. Other values → Unclassified."),
        ("Forwarder names", "NE → Nippon Express. Other FF names are kept as supplied, after trimming whitespace. Original FF is retained in shipment detail."),
        ("Axis", "Axis uses origin > destination country; Japon, Brasil, Chili and country-code variants BR/CL are normalized. Original axis is retained in shipment detail."),
        ("Origin area", "Derived from the origin country in Axis using tender areas ASIA, LATAM, WEST_EUROPE and EAST_EUROPE. UK is assigned to WEST_EUROPE; unknown origins are Unclassified."),
        ("Airport transit time", "Source Transit time is treated as airport-to-airport per the provided interpretation and validated against source ATA minus P/Udate. Same-day zero is valid."),
        ("Delivery adjustment", "Add 2 calendar days for destinations other than Brazil or Chile. Brazil and Chile receive 0 additional days because delivery is at the destination airport."),
        ("Adjusted transit time", "All tables, statistics, trends and charts use source airport transit time plus modeled delivery adjustment. Source TT, adjustment and adjusted TT are retained separately in shipment detail."),
        ("Dates", "Pickup and ATA remain source dates; the adjustment is a planning assumption, not an observed delivery date."),
        ("Validation", "Exclude missing FF, invalid dates, negative or non-numeric transit times, ATA before pickup, disagreement with ATA minus pickup, or unknown destination for adjustment."),
        ("Statistics", "Each shipment is one observation. Average, minimum, maximum and standard deviation use adjusted TT; no route or volume weighting is applied."),
        ("Standard deviation", "Sample standard deviation (n−1), in calendar days. A group with fewer than two shipments has no defined sample deviation and is left blank."),
        ("Monthly trend", "Pickup month determines the cohort. Changes compare the latest observed pickup month with the immediately preceding calendar month; no earlier month is substituted."),
        ("Missing months", "No shipments in a month are shown as blanks, not zero days. Change is blank if the preceding calendar month has no observations."),
        ("Interpretation", "A rise in average days means slower observed transit. Differences can reflect route and service mix; sample sizes are shown. The latest month may be incomplete."),
        ("Source period", f"Pickup: {shipments['Pickup'].min():%d %b %Y} to {shipments['Pickup'].max():%d %b %Y}; ATA: {shipments['ATA'].min():%d %b %Y} to {shipments['ATA'].max():%d %b %Y}."),
        ("Editing", "Edit FF, Service, Axis, Pickup, ATA and Airport transit days in existing Shipment detail rows. Use canonical group labels as shown. Airport transit days must match ATA minus Pickup; review Input status. Invalid rows are excluded from calculations."),
        ("Dynamic scope", "Excel formulas recalculate existing report groups, months and chart series. Group and month lists are fixed at generation: regenerate the report to include new FFs, axes, services, regions, combinations or months. Source and data quality sheets are snapshots."),
        ("Origin region", "Axis sheets display Origin region using the editable Country mapping sheet. The detail sheet calls the same classification Origin area. Mapping edits may require regenerating the report if they create a new region or combination."),
        ("Workbook calculations", "Open in Excel with automatic calculation enabled. Shipment detail formulas derive destination, adjustment, adjusted TT, origin area, pickup month and input status. Summary and chart data formulas reference the ShipmentData table."),
    ], columns=["Item", "Explanation"])
    _write_table(notes, "METHODOLOGY AND LIMITATIONS", "Original source workbook is not modified.", info)
    for row in range(4, notes.max_row + 1):
        if notes.cell(row, 1).value == "Valid shipments":
            notes.cell(row, 2).value = '=COUNTIF(ShipmentData[Input status],"Valid")'
        elif notes.cell(row, 1).value == "Unclassified services":
            notes.cell(row, 2).value = '=COUNTIFS(ShipmentData[Input status],"Valid",ShipmentData[Service],"Unclassified")'
        elif notes.cell(row, 1).value == "Unclassified origin areas":
            notes.cell(row, 2).value = '=COUNTIFS(ShipmentData[Input status],"Valid",ShipmentData[Origin area],"Unclassified")'
    notes.column_dimensions["A"].width = 28
    notes.column_dimensions["B"].width = 110
    for row in notes.iter_rows(min_row=4):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
        notes.row_dimensions[row[0].row].height = 32

    workbook.save(output)
    workbook.close()


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT, help="Source Excel workbook.")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="Output Excel workbook.")
    parser.add_argument("--overwrite", action="store_true", help="Replace an existing output workbook.")
    args = parser.parse_args()
    if args.input.resolve() == args.output.resolve():
        parser.error("Input and output paths must be different.")
    if args.output.exists() and not args.overwrite:
        parser.error(f"Output already exists: {args.output}. Use --overwrite to replace it.")
    shipments, issues = read_shipments(args.input)
    export_report(args.output, args.input, shipments, issues)
    print(f"Report: {args.output}")
    print(f"Valid shipments: {len(shipments)}; excluded: {(issues['Status'] == 'Excluded').sum()}; "
          f"unclassified services: {(shipments['Service'] == 'Unclassified').sum()}.")


if __name__ == "__main__":
    main()