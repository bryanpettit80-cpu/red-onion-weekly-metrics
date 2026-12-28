"""Extract the approved kitchen display data from verified store workbook copies."""

from __future__ import annotations

from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from red_onion_runtime import write_json_atomic


LOCATIONS = {"RVA": ("RC Richmond", "RICH"), "VB": ("RC Virginia Beach", "VB")}
CENT = Decimal("0.01")


def _decimal(value: Any) -> Decimal:
    if type(value) not in {float, int}:
        raise ValueError("Store report display metrics must be recorded numeric values.")
    number = Decimal(str(value))
    if not number.is_finite():
        raise ValueError("Store report display metrics must be finite.")
    return number


def _money(value: Decimal) -> str:
    rounded = value.quantize(CENT, rounding=ROUND_HALF_UP)
    sign = "-" if rounded < 0 else ""
    return f"{sign}${abs(rounded):,.2f}"


def _percent(value: Decimal) -> str:
    rounded = (value * 100).quantize(CENT, rounding=ROUND_HALF_UP)
    return f"{rounded if rounded else Decimal(0):.2f}%"


def _fill(cell: Any) -> str | None:
    if cell.fill.patternType is None:
        return None
    color = cell.fill.fgColor
    if cell.fill.patternType != "solid" or color.type != "rgb":
        raise ValueError("A store report display fill is not a solid RGB color.")
    return "#" + color.rgb[-6:].upper()


def _read_rows(path: Path, location: str, label: str, week_start: date, week_end: date) -> list[dict]:
    with path.open("rb") as stream:
        workbook = load_workbook(stream)
        try:
            if "Report(All)" not in workbook.sheetnames:
                raise ValueError("The verified store workbook has no Report(All) sheet.")
            sheet = workbook["Report(All)"]
            metadata = str(sheet["A1"].value or "").splitlines()
            week_line = f"Week:  {week_start:%m/%d/%Y} - {week_end:%m/%d/%Y} (Tuesday-Sunday)"
            report_fields = {line.strip().lstrip("\N{BLACK CIRCLE}").strip() for line in metadata}
            if week_line not in report_fields or f"Locations:  {location}" not in report_fields:
                raise ValueError("The store workbook metadata does not match the requested week and location.")
            if any("PRELIMINARY" in line for line in metadata):
                raise ValueError("A preliminary store workbook cannot be used for kitchen display.")
            headers = (sheet["A2"].value, sheet["B2"].value, sheet["E2"].value, sheet["G2"].value)
            if headers not in {("Store", None, "Sales per Guest", "Wine %"), ("Store", "", "Sales per Guest", "Wine %")}:
                raise ValueError("The store workbook does not have the expected kitchen display columns.")

            rows = []
            prior_check = None
            for index in range(3, sheet.max_row + 1):
                store, name, check, wine = [sheet.cell(index, column) for column in (1, 2, 5, 7)]
                if index > 3 and all(cell.value is None for cell in (store, name, check, wine)):
                    continue
                total = index == 3
                if store.value != location or (total and name.value not in {None, ""}):
                    raise ValueError("A store report row does not match the display location or total row.")
                if not total and (name.data_type == "f" or not isinstance(name.value, str) or not name.value.strip()):
                    raise ValueError("A store report roster row has no valid display name.")
                value = _decimal(check.value)
                if not total:
                    if prior_check is not None and value > prior_check:
                        raise ValueError("The store workbook no longer has its published descending check order.")
                    prior_check = value
                rows.append({"store": label, "name": "" if total else name.value,
                             "check_average": _money(value), "wine_percent": _percent(_decimal(wine.value)),
                             "check_fill": _fill(check), "wine_fill": _fill(wine), "is_total": total})
            if not rows:
                raise ValueError("The store workbook has no store total row for kitchen display.")
            return rows
        finally:
            workbook.close()


def write_slide_data(week_end: date, workbook_paths: list[Path], path: Path) -> Path:
    """Write private slide data from two already-hash-verified store workbooks."""
    if week_end.weekday() != 6 or path.suffix.casefold() != ".json":
        raise ValueError("Kitchen display data requires a Sunday week end and a JSON destination.")
    names = {f"Check_Wine_{code}{week_end:%m%d%y}.xlsx": code for code in LOCATIONS}
    workbook_by_name = {workbook.name: workbook for workbook in workbook_paths}
    if len(workbook_paths) != len(names) or workbook_by_name.keys() != names.keys():
        raise ValueError("Kitchen display data requires the published Richmond and Virginia Beach store workbooks for the requested week.")

    week_start = week_end - timedelta(days=5)
    start_format = "%m.%d" if week_start.year == week_end.year else "%m.%d.%y"
    payload = {"week_end": week_end.isoformat(),
               "title": f"Server Performance {week_start:{start_format}}–{week_end:%m.%d.%y}",
               "locations": {}}
    for name, code in names.items():
        location, label = LOCATIONS[code]
        payload["locations"][code] = {"rows": _read_rows(workbook_by_name[name], location, label, week_start, week_end)}
    write_json_atomic(path, payload)
    return path
