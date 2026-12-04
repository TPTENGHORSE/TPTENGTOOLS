"""Optimizacion de tender aereo; solo lee datos de la hoja 3_Analysis.

Dependencias: pandas, openpyxl, XlsxWriter, PuLP y un solver MILP
(por ejemplo, highspy). Ejecutar: python Air_tender_ETR102070.py --help.

El ranking 1 es el mejor. El volumen se obtiene de Total Cost / EUR por kg:
la formula de Total Cost en el libro original referencia la hoja Volumes.
El ranking es ordinal; la tolerancia se aplica a la mejora relativa de ese
ordinal, no a los puntos del Score Total.
Los historicos son referencia, no ofertas adjudicables.
Todos los flujos de un pais de origen se adjudican a un unico proveedor.
Cada region original y region del modelo tiene un solo proveedor; cada
proveedor puede operar en un maximo de tres regiones de cada tipo.
Por defecto, el resultado se guarda junto al archivo de entrada.
Las caracteristicas adjudicadas corresponden a las columnas U, V y W,
ponderadas por servicios Economy/Normal/Express al 10 %/20 %/70 %.
El ranking precalculado debe usar precio/frecuencia/TT al 10 %/20 %/70 %.
Se incluyen ofertas incompletas segun los valores calculados del libro y se
identifican expresamente para evitar interpretar sus componentes vacios como ofertas.
"""

from __future__ import annotations

import argparse
import ctypes
import io
import math
import os
from pathlib import Path

import pandas as pd
import pulp
from openpyxl import load_workbook


SOURCE = Path(
    r"C:\Users\OLMEDOGALVEZJorgeLui\OneDrive - Horse\Exchange VRAC"
    r"\02_Engineering Department\04. Tender Process\05. ONGOING TENDERS"
    r"\2027\Airfreights_All_OVS_Flows\Occon AF\Round 1"
    r"\17112026_Horse AIR Freight Tender 2027 - Analysis R1.xlsx"
)
OUTPUT_NAME = "resultados_tender_v2_etr102070_102070.xlsx"
HISTORICAL = {"DHL_B": "DHL", "Rohlig_H": "ROHLIG"}
EXPECTED_REGIONS = {"ASIA", "LATAM", "WEST_EUROPE", "EAST_EUROPE"}


def read_shared(path: Path) -> bytes:
    """Permite leer un libro abierto en Excel, sin modificarlo."""
    if os.name != "nt":
        return path.read_bytes()
    import msvcrt
    from ctypes import wintypes

    create = ctypes.WinDLL("kernel32", use_last_error=True).CreateFileW
    create.argtypes = [
        wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
        wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE,
    ]
    create.restype = wintypes.HANDLE
    handle = create(str(path), 0x80000000, 0x1 | 0x2 | 0x4, None, 3, 0x80, None)
    if handle == wintypes.HANDLE(-1).value:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        fd = msvcrt.open_osfhandle(handle, os.O_RDONLY | os.O_BINARY)
    except Exception:
        ctypes.windll.kernel32.CloseHandle(wintypes.HANDLE(handle))
        raise
    with os.fdopen(fd, "rb") as stream:
        return stream.read()


def number(value: object, *, positive: bool = True) -> bool:
    return (
        isinstance(value, (int, float))
        and not isinstance(value, bool)
        and math.isfinite(value)
        and (value > 0 if positive else value >= 0)
    )


def provider_key(name: str) -> str:
    # El libro contiene un caracter de reemplazo en el nombre de Rohlig.
    if name.startswith("R") and name.endswith("hlig Logistics"):
        return "ROHLIG"
    return name


def read_data(path: Path) -> tuple[pd.DataFrame, dict[str, dict[str, dict]]]:
    workbook = load_workbook(
        io.BytesIO(read_shared(path)), read_only=True, data_only=True, keep_links=False
    )
    try:
        sheet = workbook["3_Analysis"]
        service_weights = tuple(sheet[cell].value for cell in ("O1", "P1", "Q1"))
        score_weights = tuple(sheet[cell].value for cell in ("AA2", "AB2", "AC2"))
        if any(not number(value, positive=False) for value in service_weights + score_weights) or any(
            not math.isclose(value, expected, rel_tol=1e-10, abs_tol=1e-10)
            for value, expected in zip(service_weights + score_weights, (0.1, 0.2, 0.7, 0.1, 0.2, 0.7))
        ):
            raise ValueError(
                "3_Analysis debe usar servicios Economy/Normal/Express = 10 %/20 %/70 % "
                "y precio/frecuencia/TT = 10 %/20 %/70 %; "
                "recalcule y guarde el libro."
            )
        rows = list(sheet.iter_rows(min_row=4, max_col=32, values_only=True))
    finally:
        workbook.close()
    records: dict[str, dict] = {}
    offers: dict[str, dict[str, dict]] = {}
    seen = set()
    for row_number, row in enumerate(rows, 4):
        key, country, axis_key, region, group_id, flow, axis, shipper, name, origin, dest = row[:11]
        if all(v is None for v in row):
            continue
        if not all(isinstance(v, str) and v.strip() for v in (key, country, axis_key, region, name)):
            raise ValueError(f"3_Analysis fila {row_number}: claves o formulas sin valor guardado.")
        if region not in EXPECTED_REGIONS or not number(group_id):
            raise ValueError(f"3_Analysis fila {row_number}: region o Group ID invalido.")
        signature = (key, name)
        if signature in seen:
            raise ValueError(f"Oferta duplicada: {signature}")
        seen.add(signature)
        metadata = dict(
            key=key, country=country, axis_key=axis_key, region=region,
            group_id=int(group_id), flow=flow, axis=axis, shipper=shipper,
            origin=origin, dest=dest,
        )
        if key in records and any(records[key][k] != v for k, v in metadata.items()):
            raise ValueError(f"Datos inconsistentes para el flujo {key}.")
        records.setdefault(key, metadata)
        offers.setdefault(key, {})
        missing_services = []
        components = []
        for i, service_name in enumerate(("Economy", "Normal", "Express")):
            values = (row[11 + i], row[14 + i], row[17 + i])
            if any(value is not None and not number(value, positive=False) for value in values):
                raise ValueError(f"Componente de {service_name} no valido en fila {row_number}.")
            if service_weights[i] > 0 and (
                not number(values[0]) or not number(values[1]) or not number(values[2], positive=False)
            ):
                missing_services.append(service_name)
            components.append(values)
        rate, frequency, transit, rank, total = row[20], row[21], row[22], row[30], row[31]
        for metric, value, index in (("U", rate, 0), ("V", frequency, 1), ("W", transit, 2)):
            expected = sum(weight * (0 if values[index] is None else values[index])
                           for weight, values in zip(service_weights, components))
            if not number(value, positive=False) or not math.isclose(
                value, expected, rel_tol=1e-10, abs_tol=1e-10
            ):
                raise ValueError(f"Valor {metric} inconsistente en fila {row_number}; recalcule el libro.")
        if rate == 0:
            continue
        if not number(frequency) or not number(transit, positive=False):
            raise ValueError(f"Frecuencia o TT ponderado no valido en fila {row_number}.")
        if not number(rank) or not number(total):
            raise ValueError(f"Ranking o coste sin valor positivo en fila {row_number}.")
        if any(not number(value, positive=False) for value in row[26:30]) or not math.isclose(
            row[29], sum(weight * score for weight, score in zip(score_weights, row[26:29])),
            rel_tol=1e-10, abs_tol=1e-10
        ):
            raise ValueError(f"Score ponderado inconsistente en fila {row_number}; recalcule el libro.")
        offers[key][name] = dict(rate=float(rate), rank=float(rank),
                                 frequency_weighted=float(frequency), transit_weighted=float(transit),
                                 missing_services=tuple(missing_services), total_score=float(row[29]),
                                 volume=float(total) / float(rate), row=row_number)
    if len(records) != 43:
        raise ValueError(f"Se esperaban 43 flujos; se encontraron {len(records)}.")
    if len({r["group_id"] for r in records.values()}) != len(records):
        raise ValueError("Group ID no identifica de forma unica los flujos.")
    for key, record in records.items():
        volumes = [offer["volume"] for offer in offers[key].values()]
        if not volumes or not all(math.isclose(v, volumes[0], rel_tol=1e-8, abs_tol=1e-6) for v in volumes):
            raise ValueError(f"Volumen no disponible o inconsistente para {key}.")
        for offer in offers[key].values():
            for other in offers[key].values():
                if (offer["total_score"] > other["total_score"] + 1e-10
                        and offer["rank"] >= other["rank"]):
                    raise ValueError(f"Ranking inconsistente con Score Total para {key}; recalcule el libro.")
        record["volume"] = volumes[0]
    return pd.DataFrame(records.values()).sort_values("group_id").reset_index(drop=True), offers


def current_offers(offers: dict[str, dict[str, dict]]) -> dict[str, dict[str, dict]]:
    result = {}
    for key, by_name in offers.items():
        result[key] = {}
        for name, offer in by_name.items():
            if name in HISTORICAL:
                continue
            provider = provider_key(name)
            if provider in result[key]:
                raise ValueError(f"Identidad de proveedor duplicada: {key}, {provider}")
            result[key][provider] = {**offer, "name": name}
        if not result[key]:
            raise ValueError(f"No hay ofertas validas para {key}.")
    return result


def incumbent_issues(flows: pd.DataFrame, offers: dict) -> list[str]:
    issues = []
    for f in flows.itertuples(index=False):
        history = [name for name in HISTORICAL if name in offers[f.key]]
        if len(history) > 1:
            issues.append(f"Flujo {f.group_id}: multiples incumbentes historicos validos.")
    return issues


def make_solver():
    available = pulp.listSolvers(onlyAvailable=True)
    if "HiGHS" in available:
        return pulp.HiGHS(msg=False, gapRel=0)
    if "PULP_CBC_CMD" in available:
        return pulp.PULP_CBC_CMD(msg=False, gapRel=0)
    raise RuntimeError("No hay solver MILP disponible. Instale highspy o CBC para PuLP.")


def status_code(result) -> int:
    # PuLP 4 devuelve estadisticas; PuLP 2/3 devuelve directamente el entero.
    return int(result.status if hasattr(result, "status") else result)


def solve(flows: pd.DataFrame, offers: dict, historical: dict, regions: dict,
          *, max_providers: int = 3, retain: float | None = None,
          specialist: str | None = None) -> dict | None:
    keys = list(flows["key"])
    providers = sorted({p for options in offers.values() for p in options})
    region_names = sorted(set(regions.values()))
    flow_rows = {r.key: r for r in flows.itertuples(index=False)}
    model = pulp.LpProblem("Air_tender", pulp.LpMinimize)
    binary = (lambda name: model.add_variable(name, cat="Binary")) if hasattr(
        model, "add_variable"
    ) else (lambda name: pulp.LpVariable(name, cat="Binary"))
    x = {(k, p): binary(f"x_{i}_{j}")
         for i, k in enumerate(keys) for j, p in enumerate(providers) if p in offers[k]}
    selected = {p: binary(f"p_{j}") for j, p in enumerate(providers)}
    used = {(p, r): binary(f"r_{j}_{i}")
            for j, p in enumerate(providers) for i, r in enumerate(region_names)}
    original_regions = sorted({flow_rows[k].region for k in keys})
    original_used = {(p, r): binary(f"original_{j}_{i}")
                     for j, p in enumerate(providers) for i, r in enumerate(original_regions)}
    countries = sorted({flow_rows[k].country for k in keys})
    country_used = {(p, country): binary(f"c_{j}_{i}")
                    for j, p in enumerate(providers) for i, country in enumerate(countries)}
    for k in keys:
        model += pulp.lpSum(x[k, p] for p in offers[k]) == 1
        for p in offers[k]:
            model += x[k, p] <= selected[p]
            model += x[k, p] <= used[p, regions[k]]
            model += x[k, p] <= original_used[p, flow_rows[k].region]
            model += x[k, p] <= country_used[p, flow_rows[k].country]
    for country in countries:
        model += pulp.lpSum(country_used[p, country] for p in providers) == 1
    for r in region_names:
        model += pulp.lpSum(used[p, r] for p in providers) == 1
    for r in original_regions:
        model += pulp.lpSum(original_used[p, r] for p in providers) == 1
    for p in providers:
        model += selected[p] <= pulp.lpSum(x[k, p] for k in keys if (k, p) in x)
        model += pulp.lpSum(used[p, r] for r in region_names) <= 3 * selected[p]
        model += pulp.lpSum(original_used[p, r] for r in original_regions) <= 3 * selected[p]
        for r in region_names:
            model += used[p, r] <= pulp.lpSum(x[k, p] for k in keys if regions[k] == r and (k, p) in x)
        for r in original_regions:
            model += original_used[p, r] <= pulp.lpSum(
                x[k, p] for k in keys if flow_rows[k].region == r and (k, p) in x
            )
    model += pulp.lpSum(selected.values()) == max_providers if specialist else pulp.lpSum(selected.values()) <= max_providers
    if retain is not None:
        for k in keys:
            names = [name for name in HISTORICAL if name in historical[k]]
            if not names:
                continue
            if len(names) != 1:
                raise ValueError(f"Multiples incumbentes historicos para {k}.")
            hist_name = names[0]
            incumbent = HISTORICAL[hist_name]
            baseline = historical[k][hist_name]["rank"]
            for p in offers[k]:
                if p != incumbent and offers[k][p]["rank"] >= baseline * (1 - retain):
                    model += x[k, p] == 0
    if specialist:
        if specialist not in region_names:
            raise ValueError(f"Region especialista inexistente: {specialist}.")
        z = {p: binary(f"specialist_{j}") for j, p in enumerate(providers)}
        model += pulp.lpSum(z.values()) == 1
        for p in providers:
            model += z[p] <= used[p, specialist]
            for r in region_names:
                if r != specialist:
                    model += z[p] + used[p, r] <= 1
    total_volume = float(flows["volume"].sum())
    score = pulp.lpSum(flow_rows[k].volume * offers[k][p]["rank"] * var
                       for (k, p), var in x.items()) / total_volume
    model.setObjective(score)
    solver = make_solver()
    status = status_code(model.solve(solver))
    if status == -1:
        return None
    if status != 1:
        raise RuntimeError(f"El solver no encontro un optimo: estado {status}.")
    optimum = pulp.value(score)
    model += score <= optimum + 1e-8
    fragmentation = pulp.lpSum(used.values())
    model.setObjective(fragmentation)
    status = status_code(model.solve(solver))
    if status != 1:
        raise RuntimeError(f"Fallo el desempate de consolidacion: estado {status}.")
    assignments = {k: next(p for p in offers[k] if pulp.value(x[k, p]) > 0.5) for k in keys}
    return dict(assignments=assignments, regions=regions.copy(), score=pulp.value(score),
                fragmentation=round(pulp.value(fragmentation)),
                specialist=next((p for p in providers if specialist and pulp.value(z[p]) > 0.5), None))


def solve_asia(flows: pd.DataFrame, offers: dict, historical: dict) -> dict | None:
    countries = sorted(flows.loc[flows["region"] == "ASIA", "country"].unique())
    if len(countries) < 2:
        raise ValueError("Asia necesita al menos dos paises para dividirse.")
    best = None
    # Fijar el primer pais en A elimina las particiones equivalentes por simetria.
    for mask in range(2 ** (len(countries) - 1) - 1):
        group_a = {countries[0]} | {c for i, c in enumerate(countries[1:]) if mask & (1 << i)}
        regions = {f.key: ("ASIA_A" if f.country in group_a else "ASIA_B")
                   if f.region == "ASIA" else f.region for f in flows.itertuples(index=False)}
        candidate = solve(flows, offers, historical, regions)
        if candidate is None:
            continue
        if best is None or candidate["score"] < best["score"] - 1e-8 or (
            abs(candidate["score"] - best["score"]) <= 1e-8
            and candidate["fragmentation"] < best["fragmentation"]
        ):
            best = candidate
    return best


def write_summary(book, sheet, flows: pd.DataFrame, historical: dict, offers: dict,
                  results: list[tuple[str, dict | None, list[str]]]) -> None:
    title_format = book.add_format({"bold": True, "font_size": 18, "font_color": "#17365D"})
    header = book.add_format({"bold": True, "bg_color": "#17365D", "font_color": "white",
                              "text_wrap": True, "valign": "vcenter"})
    money = book.add_format({"num_format": "#,##0.00"})
    percent = book.add_format({"num_format": "0.00%"})
    last_data_row = 7 + len(flows)
    total_row = last_data_row + 1
    score_row = total_row + 1
    first_summary_row = 7
    flow_list = list(flows.itertuples(index=False))
    cached = []
    for _, result, _ in results:
        if result is None:
            cached.append(None)
            continue
        total = sum(f.volume * offers[f.key][result["assignments"][f.key]]["rate"] for f in flow_list)
        comparable = []
        for f in flow_list:
            names = [name for name in HISTORICAL if name in historical[f.key]]
            if len(names) == 1:
                comparable.append((f, historical[f.key][names[0]]))
        old_cost = sum(f.volume * hist["rate"] for f, hist in comparable)
        new_cost = sum(f.volume * offers[f.key][result["assignments"][f.key]]["rate"]
                       for f, _ in comparable)
        incomplete = sum(bool(offers[f.key][result["assignments"][f.key]]["missing_services"])
                         for f in flow_list)
        cached.append((total, result["score"], len(set(result["assignments"].values())),
                       float(flows["volume"].sum()), old_cost, new_cost, len(comparable), incomplete))

    sheet.merge_range("A1:O1", "Tender aereo | Resumen ejecutivo", title_format)
    sheet.write("A2", "Ranking medio ponderado: menor es mejor. Costes proyectados en EUR.")
    sheet.write("A3", "Comparacion historica: solo flujos con un incumbente historico identificado.")
    sheet.write("A4", "Una empresa por region original y modelo; maximo 3 regiones de cada tipo por proveedor.")
    sheet.write("A5", "Ofertas incompletas incluidas: el libro trata los componentes vacios como cero.")
    headings = ["Escenario", "Estado", "Coste proyectado EUR", "Delta vs escenario 1 EUR",
                "Delta vs escenario 1 %", "Ranking medio", "Proveedores", "Flujos cubiertos",
                "Volumen kg", "Coste historico comparable EUR", "Coste adjudicado comparable EUR",
                "Delta historico EUR", "Delta historico %", "Flujos comparables",
                "Ofertas adjudicadas incompletas"]
    sheet.write_row(5, 0, headings, header)
    sheet.set_row(5, 32)
    baseline = cached[0][0] if cached and cached[0] is not None else None
    for i, (name, result, _) in enumerate(results):
        row = first_summary_row + i
        index = row - 1
        reference = "'" + name.replace("'", "''") + "'!"
        values = cached[i]
        status = "OPTIMO" if result is not None else "BLOQUEADO / INFACTIBLE"
        sheet.write(index, 0, name)
        sheet.write_formula(index, 1, f"={reference}$B$1", None, status)
        checks = f'$B{row}="OPTIMO"'
        def metric(column: int, expression: str, value, fmt=None) -> None:
            sheet.write_formula(index, column, f"=IF({checks},{expression},NA())",
                                fmt, value if values is not None else "#N/A")

        metric(2, f"{reference}$L${total_row}", values[0] if values else None, money)
        delta = values[0] - baseline if values and baseline is not None else "#N/A"
        metric(3, f"C{row}-$C${first_summary_row}", delta, money)
        ratio = delta / baseline if isinstance(delta, (int, float)) and baseline else "#N/A"
        metric(4, f"IF($C${first_summary_row}=0,NA(),D{row}/$C${first_summary_row})", ratio, percent)
        metric(5, f"{reference}$B${score_row}", values[1] if values else None, money)
        providers = f"{reference}$G$8:$G${last_data_row}"
        metric(6, f'SUMPRODUCT(({providers}<>"")/COUNTIF({providers},{providers}&""))',
               values[2] if values else None)
        metric(7, f"COUNT({reference}$A$8:$A${last_data_row})", len(flows))
        metric(8, f"{reference}$F${total_row}", values[3] if values else None, money)
        metric(9, f"SUM({reference}$P$8:$P${last_data_row})", values[4] if values else None, money)
        metric(10, f'SUMIF({reference}$M$8:$M${last_data_row},"<>",{reference}$L$8:$L${last_data_row})',
               values[5] if values else None, money)
        metric(11, f"K{row}-J{row}", values[5] - values[4] if values else None, money)
        old_ratio = (values[5] - values[4]) / values[4] if values and values[4] else "#N/A"
        metric(12, f"IF(J{row}=0,NA(),L{row}/J{row})", old_ratio, percent)
        metric(13, f'COUNTIF({reference}$M$8:$M${last_data_row},"<>")', values[6] if values else None)
        metric(14, f'COUNTIF({reference}$U$8:$U${last_data_row},"Incompleta*")',
               values[7] if values else None)

    sheet.set_column("A:A", 22)
    sheet.set_column("B:B", 24)
    sheet.set_column("C:O", 20)
    sheet.freeze_panes(6, 2)
    last_summary_row = first_summary_row + len(results) - 1
    for column, chart_title, color, position, axis in (
        ("C", "Coste proyectado (EUR)", "#4472C4", "A15", "EUR"),
        ("F", "Ranking medio ponderado (menor es mejor)", "#70AD47", "H15", "Ranking"),
    ):
        chart = book.add_chart({"type": "bar"})
        chart.add_series({
            "name": chart_title,
            "categories": f"='Resumen ejecutivo'!$A${first_summary_row}:$A${last_summary_row}",
            "values": f"='Resumen ejecutivo'!${column}${first_summary_row}:${column}${last_summary_row}",
            "fill": {"color": color},
            "border": {"none": True},
            "data_labels": {"value": True, "num_format": "#,##0.00"},
        })
        chart.set_title({"name": chart_title})
        chart.set_x_axis({"name": axis, "min": 0})
        chart.set_y_axis({"reverse": True})
        chart.set_legend({"none": True})
        chart.set_size({"width": 720, "height": 320})
        chart.show_blanks_as("gap")
        sheet.insert_chart(position, chart)


def export(output: Path, flows: pd.DataFrame, historical: dict, offers: dict,
           results: list[tuple[str, dict | None, list[str]]], margin: float) -> None:
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        book = writer.book
        book.set_calc_mode("auto")
        header = book.add_format({"bold": True, "bg_color": "#D9EAF7", "border": 1})
        money = book.add_format({"num_format": "#,##0.00"})
        percent = book.add_format({"num_format": "0.00%"})
        summary = book.add_worksheet("Resumen ejecutivo")
        writer.sheets["Resumen ejecutivo"] = summary
        cols = ["Group ID", "Flujo", "Pais origen", "Region original", "Region modelo",
                "Volumen kg", "Adjudicatario", "Frecuencia ponderada por semana",
                "TT ponderado dias", "Ranking", "Tarifa ponderada EUR/kg",
                "Costo total proyectado EUR", "Incumbente historico",
                "Ranking historico", "Tarifa historica EUR/kg", "Costo historico EUR",
                "Variacion EUR", "Variacion %", "Fila origen", "Estado historial",
                "Integridad de oferta"]
        for title, result, errors in results:
            sheet = book.add_worksheet(title)
            writer.sheets[title] = sheet
            sheet.write(0, 0, "Estado")
            sheet.write(0, 1, "OPTIMO" if result else "BLOQUEADO / INFACTIBLE")
            sheet.write(1, 0, "Metodo")
            sheet.write(1, 1, "Servicios 10/20/70; score precio/frecuencia/TT 10/20/70; un proveedor por region.")
            sheet.write(2, 0, "Volumen")
            sheet.write(2, 1, "Total Cost / tarifa desde 3_Analysis; Total Cost referencia Volumes.")
            sheet.write(3, 0, "Retencion")
            sheet.write(3, 1, f"Escenario 2: mejora > {margin:.1%}; flujos nuevos sin retencion; historicos no adjudicables.")
            if result is None:
                for i, error in enumerate(errors or ["No existe solucion con las restricciones indicadas."], 5):
                    sheet.write(i, 0, error)
                sheet.set_column(0, 0, 70)
                continue
            sheet.write(4, 0, "Especialista exclusivo")
            sheet.write(4, 1, result["specialist"] or "No aplica")
            sheet.write_row(6, 0, cols, header)
            for i, f in enumerate(flows.itertuples(index=False), 7):
                p = result["assignments"][f.key]
                offer = offers[f.key][p]
                if not number(offer["frequency_weighted"]) or not number(
                    offer["transit_weighted"], positive=False
                ):
                    raise ValueError(f"Frecuencia o TT ponderado invalido en fila origen {offer['row']}.")
                hist_names = [name for name in HISTORICAL if name in historical[f.key]]
                hist_name = hist_names[0] if len(hist_names) == 1 else None
                hist = historical[f.key][hist_name] if hist_name else None
                values = [f.group_id, f.axis_key, f.country, f.region, result["regions"][f.key],
                          f.volume, offer["name"], offer["frequency_weighted"],
                          offer["transit_weighted"], offer["rank"], offer["rate"]]
                sheet.write_row(i, 0, values)
                row = i + 1
                cost = f.volume * offer["rate"]
                sheet.write_formula(i, 11, f"=F{row}*K{row}", money, cost)
                if hist:
                    sheet.write_row(i, 12, [hist_name, hist["rank"], hist["rate"]])
                    old_cost = f.volume * hist["rate"]
                    sheet.write_formula(i, 15, f"=F{row}*O{row}", money, old_cost)
                    sheet.write_formula(i, 16, f"=L{row}-P{row}", money, cost - old_cost)
                    sheet.write_formula(i, 17, f"=IF(P{row}=0,\"\",Q{row}/P{row})", percent,
                                        (cost - old_cost) / old_cost)
                sheet.write(i, 18, offer["row"])
                if hist_name is None:
                    history_status = "Nuevo: sin historial"
                elif HISTORICAL[hist_name] not in offers[f.key]:
                    history_status = "Historico: sin oferta actual"
                else:
                    history_status = "Historico: con oferta actual"
                sheet.write(i, 19, history_status)
                missing = offer["missing_services"]
                sheet.write(i, 20, "Incompleta: " + ", ".join(missing) if missing else "Completa")
            last = 7 + len(flows)
            sheet.write(last, 0, "TOTAL")
            sheet.write_formula(last, 5, f"=SUM(F8:F{last})", money, float(flows["volume"].sum()))
            sheet.write_formula(last, 11, f"=SUM(L8:L{last})", money,
                                sum(f.volume * offers[f.key][result["assignments"][f.key]]["rate"]
                                    for f in flows.itertuples(index=False)))
            sheet.write(last + 1, 0, "Ranking medio ponderado")
            sheet.write_formula(last + 1, 1, f"=SUMPRODUCT(F8:F{last},J8:J{last})/SUM(F8:F{last})",
                                money, result["score"])
            sheet.write(last + 2, 0, "Variaciones: solo flujos con referencia historica.")
            sheet.autofilter(6, 0, last - 1, len(cols) - 1)
            sheet.freeze_panes(7, 0)
            sheet.set_column(0, 0, 12)
            sheet.set_column(1, 1, 36)
            sheet.set_column(2, 20, 25)
        write_summary(book, summary, flows, historical, offers, results)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=SOURCE)
    parser.add_argument("--output", type=Path, help="Ruta de salida; por defecto, junto al archivo de entrada.")
    parser.add_argument("--margen", type=float, default=0.05)
    parser.add_argument("--region-especialista", default="ASIA", choices=sorted(EXPECTED_REGIONS))
    args = parser.parse_args()
    if args.output is None:
        args.output = args.input.with_name(OUTPUT_NAME)
    if not 0 <= args.margen < 1:
        parser.error("--margen debe estar entre 0 incluido y 1 excluido")
    if args.input.resolve() == args.output.resolve():
        parser.error("El archivo de salida no puede ser el de entrada")
    flows, history = read_data(args.input)
    offers = current_offers(history)
    incomplete = sum(bool(offer["missing_services"]) for by_provider in offers.values()
                     for offer in by_provider.values())
    if incomplete:
        print(f"ADVERTENCIA: {incomplete} ofertas actuales incompletas incluidas; "
              "los componentes vacios se reflejan como cero en los valores del libro.")
    regions = dict(zip(flows["key"], flows["region"]))
    issues = incumbent_issues(flows, history)
    s1 = solve(flows, offers, history, regions)
    s2 = None if issues else solve(flows, offers, history, regions, retain=args.margen)
    s3 = solve(flows, offers, history, regions, max_providers=4, specialist=args.region_especialista)
    s4 = s1
    s5 = solve_asia(flows, offers, history)
    results = [("1_Score_puro", s1, []), ("2_Estabilidad", s2, issues),
               ("3_Especialista", s3, []), ("4_Bloques", s4, []),
               ("5_Split_Asia", s5, [])]
    export(args.output, flows, history, offers, results, args.margen)
    print(f"Archivo generado: {args.output}")
    for title, result, errors in results:
        print(f"{title}: " + (f"optimo, ranking medio {result['score']:.6f}" if result
                             else f"bloqueado/infactible ({len(errors)} incidencias de datos)"))
    if any(result is None for _, result, _ in results):
        raise SystemExit(2)


if __name__ == "__main__":
    main()