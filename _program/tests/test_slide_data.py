from datetime import date
import json

from openpyxl import Workbook
from openpyxl.styles import PatternFill
import pytest

from red_onion_slide_data import write_slide_data


WEEK_END = date(2026, 12, 27)


def _write_store(path, location, *, wrong_date=False, check_formula=False, unsorted=False):
    workbook = Workbook()
    target = workbook.active
    target.title = "Report(All)"
    end = "12/26/2026" if wrong_date else "12/27/2026"
    target.append([f"FILTERS\n  \N{BLACK CIRCLE}  Week:  12/22/2026 - {end} (Tuesday-Sunday)\n  \N{BLACK CIRCLE}  Locations:  {location}"])
    target.append(["Store", None, "Gross Sales", "Guest Count", "Sales per Guest", "Wine Sales", "Wine %"])
    target.append([location, None, "private raw total", "private guests", 101.055, "private wine volume", 0.1025])
    target.append([location, "Example Server A", None, None, "=1+2" if check_formula else 120.05, None, 0.12505])
    target.append([location, "Example Server B", None, None, 121.00 if unsorted else 80.45, None, 0.18])
    target["E4"].fill = PatternFill("solid", fgColor="92D050")
    target["E5"].fill = PatternFill("solid", fgColor="F4CCCC")
    target["G5"].fill = PatternFill("solid", fgColor="FFFF00")
    workbook.create_sheet("Report Definition")["A1"] = "Not display content"
    workbook.save(path)
    workbook.close()


def _inputs(tmp_path, **richmond_options):
    richmond = tmp_path / "Check_Wine_RVA122726.xlsx"
    beach = tmp_path / "Check_Wine_VB122726.xlsx"
    _write_store(richmond, "RC Richmond", **richmond_options)
    _write_store(beach, "RC Virginia Beach")
    return richmond, beach


def test_verified_display_payload_preserves_order_formats_and_fills(tmp_path):
    richmond, beach = _inputs(tmp_path)
    output = tmp_path / "slides" / "display-data.json"
    assert write_slide_data(WEEK_END, [beach, richmond], output) == output
    raw = output.read_text(encoding="utf-8")
    payload = json.loads(raw)
    assert payload["title"] == "Server Performance 12.22–12.27.26"
    assert payload["week_end"] == WEEK_END.isoformat()
    assert set(payload["locations"]) == {"RVA", "VB"}
    assert "private" not in raw and "Not display content" not in raw
    assert payload["locations"]["RVA"]["rows"] == [
        {"store": "RICH", "name": "", "check_average": "$101.06", "wine_percent": "10.25%",
         "check_fill": None, "wine_fill": None, "is_total": True},
        {"store": "RICH", "name": "Example Server A", "check_average": "$120.05", "wine_percent": "12.51%",
         "check_fill": "#92D050", "wine_fill": None, "is_total": False},
        {"store": "RICH", "name": "Example Server B", "check_average": "$80.45", "wine_percent": "18.00%",
         "check_fill": "#F4CCCC", "wine_fill": "#FFFF00", "is_total": False},
    ]
    assert payload["locations"]["VB"]["rows"][0]["store"] == "VB"


@pytest.mark.parametrize("options, error", [
    ({"wrong_date": True}, "requested week and location"),
    ({"check_formula": True}, "recorded numeric values"),
    ({"unsorted": True}, "descending check order"),
])
def test_invalid_or_unverified_workbooks_leave_no_payload(tmp_path, options, error):
    paths = _inputs(tmp_path, **options)
    output = tmp_path / "slides.json"
    with pytest.raises(ValueError, match=error):
        write_slide_data(WEEK_END, list(paths), output)
    assert not output.exists()


def test_management_workbook_is_never_eligible(tmp_path):
    richmond, beach = _inputs(tmp_path)
    master = beach.rename(tmp_path / "Red_Onion_Server_Master.xlsx")
    with pytest.raises(ValueError, match="published Richmond and Virginia Beach"):
        write_slide_data(WEEK_END, [richmond, master], tmp_path / "slides.json")
