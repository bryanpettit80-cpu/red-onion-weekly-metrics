from datetime import timedelta
from pathlib import Path

import red_onion_workflow as workflow
from test_portable_workflow import LOCATIONS, WEEK_START, make_workspace, store_for, write_daily


WEEK_END = WEEK_START + timedelta(days=5)
CLOSED = WEEK_START + timedelta(days=3)


def scheduled_workspace(tmp_path):
    root = make_workspace(tmp_path / "workspace")
    staging = tmp_path / "mail-stage"
    staging.mkdir()
    (staging / "Daily Reports").mkdir()
    return root, staging, {
        "input_dir": root / "Daily Reports", "output_dir": root / "Finished Reports", "archive_dir": root / "Archive",
        "config_path": root / "_program/red_onion_config.json", "staged_input_dir": staging / "Daily Reports", "week_end": WEEK_END,
    }


def test_complete_scheduled_week_is_immutable_on_retry_and_leaves_manual_intake(tmp_path):
    root, staging, params = scheduled_workspace(tmp_path)
    unrelated = write_daily(root, WEEK_START + timedelta(days=7))
    originals = [write_daily(staging, WEEK_START + timedelta(days=offset)) for offset in (0, 1, 2, 4, 5)]
    params["confirmed_closed_dates"] = {location: [CLOSED] for location in LOCATIONS}

    readiness = workflow.inspect_scheduled_week(**params)
    assert readiness["status"] == "ready"
    assert readiness["coverage"] == {"expected": 12, "observed": 10, "declared_closed": 2, "missing": [], "conflicts": []}
    assert not list((root / "Finished Reports").iterdir())
    assert not list((root / "Archive").iterdir())

    first = workflow.run_scheduled_week(**params, input_set_id=readiness["input_set_id"])
    assert first["outcome"] == "published"
    assert first["published_this_attempt"]
    assert {Path(path) for path in first["accepted_staged_paths"]} == set(originals)
    assert unrelated.is_file() and all(path.is_file() for path in originals)
    assert [item["role"] for item in first["outputs"]] == ["restaurant", "restaurant", "master"]
    assert all(item["sha256"] == item["archive_sha256"] and item["size_bytes"] == Path(item["path"]).stat().st_size for item in first["outputs"])
    commit = store_for(root).current()
    assert commit["confirmed_closed_dates"] == {location: [CLOSED.isoformat()] for location in LOCATIONS}
    assert commit["changed_weeks"] == [WEEK_END.isoformat()]
    current_id = commit["run_id"]

    # A renamed but unchanged attachment can be credited to the verified archive without publishing again.
    renamed = originals[0].rename(staging / "Daily Reports" / "same workbook, new name.xlsx")
    second_readiness = workflow.inspect_scheduled_week(**params)
    assert second_readiness["status"] == "already_processed"
    assert second_readiness["input_set_id"] != readiness["input_set_id"]
    retry = workflow.run_scheduled_week(**params, input_set_id=readiness["input_set_id"])
    assert retry["outcome"] == "already_processed"
    assert not retry["published_this_attempt"]
    assert retry["publication_id"] == first["publication_id"] == current_id
    assert retry["outputs"] == first["outputs"]
    assert str(renamed) in retry["accepted_staged_paths"]
    assert [path.name for path in store_for(root).runs.iterdir()] == [current_id]

    # Later inspection does not need the one-off closure re-entered for the same week.
    without_override = workflow.inspect_scheduled_week(**(params | {"confirmed_closed_dates": None}))
    assert without_override["status"] == "already_processed"

    restaurant = Path(first["outputs"][0]["path"])
    with restaurant.open("ab") as stream:
        stream.write(b"changed output")
    assert workflow.inspect_scheduled_week(**params)["status"] == "needs_review"


def test_missing_conflicting_or_wrong_week_never_passes_inspection(tmp_path):
    root, staging, params = scheduled_workspace(tmp_path)
    first = workflow.inspect_scheduled_week(**params)
    assert first["status"] == "waiting_for_inputs"
    assert len(first["coverage"]["missing"]) == 12
    assert first["input_set_id"] is None

    out_of_week = write_daily(staging, WEEK_START + timedelta(days=7), filename="Looks like the expected week.xlsx")
    wrong = workflow.inspect_scheduled_week(**params)
    assert wrong["status"] == "needs_review"
    assert "outside the requested week" in wrong["issues"][0]["message"]
    out_of_week.unlink()

    write_daily(staging, CLOSED)
    closure = workflow.inspect_scheduled_week(**(params | {"confirmed_closed_dates": {LOCATIONS[0]: [CLOSED]}}))
    assert closure["status"] == "needs_review"
    assert "declared closed but source activity exists" in closure["coverage"]["conflicts"][0]

    write_daily(staging, CLOSED, filename="different totals.xlsx", sales=1600)
    conflict = workflow.inspect_scheduled_week(**params)
    assert conflict["status"] == "needs_review"
    assert CLOSED.isoformat() in conflict["issues"][0]["message"]
    assert not list((root / "Archive").iterdir())
    assert not list((root / "Finished Reports").iterdir())


def test_scheduled_run_holds_changed_inspection_without_publishing(tmp_path):
    root, staging, params = scheduled_workspace(tmp_path)
    for offset in range(6):
        write_daily(staging, WEEK_START + timedelta(days=offset))
    readiness = workflow.inspect_scheduled_week(**params)
    assert readiness["status"] == "ready"
    write_daily(staging, WEEK_START, sales=1700)

    result = workflow.run_scheduled_week(**params, input_set_id=readiness["input_set_id"])
    assert result["outcome"] == "needs_review"
    assert result["publication_id"] is None and not result["outputs"] and not result["accepted_staged_paths"]
    assert "changed" in result["issues"][0]["message"]
    assert not list((root / "Finished Reports").glob("*.xlsx"))
    assert store_for(root).current() is None
