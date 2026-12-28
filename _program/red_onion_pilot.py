"""Run the exact Red Onion Monday report set and deliver its store workbooks."""

from __future__ import annotations

import argparse
from datetime import date, timedelta
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import tempfile
from zipfile import BadZipFile

from xlrd.biffh import XLRDError

from red_onion_config import load_config
from red_onion_pilot_mail import open_pilot_mail
from red_onion_runtime import utc_now, write_json_atomic
from red_onion_slide_data import write_slide_data
from red_onion_transactions import atomic_bytes
from red_onion_weekly_metrics import parse_daily_report, report_date_for_records, workflow_run_lock
from red_onion_workflow import inspect_scheduled_week, run_scheduled_week


COMPLETE = {"published", "published_with_warnings", "already_processed"}
READY = {"ready", "already_processed"}
DIRECTORIES = {"input_dir": "01 Daily Reports - Drop Here", "output_dir": "02 Finished Reports",
               "archive_dir": "03 Archive"}
ATTACHMENT_LIMIT = 16 * 1024 * 1024
SLIDE_SCREENS = {"RVA": "RuthsChrisMidlothianKitchen", "VB": "RuthsChrisVBKitchen"}


def _sunday(value: str) -> date:
    try:
        day = date.fromisoformat(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("Enter the reporting Sunday in YYYY-MM-DD format.") from exc
    if day.isoformat() != value or day.weekday() != 6:
        raise argparse.ArgumentTypeError("Enter the reporting Sunday in YYYY-MM-DD format.")
    return day


def _closures(path: Path, week_end: date, config: dict) -> dict[str, list[date]]:
    if not path.exists():
        return {}
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if data.get("week_end") != week_end.isoformat() or not isinstance(data.get("closures"), list):
        raise ValueError("The closure confirmations must belong to the requested reporting week.")
    result: dict[str, list[date]] = {}
    for item in data["closures"]:
        name, when = item["location"], date.fromisoformat(item["business_date"])
        if (name not in config["locations"] or when.isoformat() != item["business_date"]
                or not 0 <= (week_end - when).days <= 5 or not str(item.get("confirmed_by", "")).strip()):
            raise ValueError("Each closure must identify a configured restaurant, exact Tuesday–Sunday date and confirmation.")
        values = result.setdefault(name, [])
        if when in values:
            raise ValueError("A restaurant-day may appear only once in the closure confirmation.")
        values.append(when)
    return result


def _stage_mail(mail, week_end: date, config: dict, staged: Path) -> tuple[dict[Path, list], dict[str, int]]:
    candidates = mail.find_daily_reports(week_end)
    paths: dict[Path, list] = {}
    counts = {"messages_examined": len(candidates), "partial_skipped": 0, "unusable_skipped": 0,
              "other_business_date_skipped": 0, "candidate_workbooks": 0}
    staged.mkdir()
    for attachment in candidates:
        if attachment.partial:
            counts["partial_skipped"] += 1
            continue
        name = Path(attachment.filename)
        if name.name != attachment.filename or name.suffix.casefold() not in {".xls", ".xlsx"}:
            raise ValueError("Marketing Vitals returned an unexpected attachment name.")
        digest = sha256(attachment.content).hexdigest()
        path = (staged / f"{digest}-{name.name}").resolve()
        if path in paths:
            paths[path].append(attachment)
            continue
        atomic_bytes(path, attachment.content, exclusive=True)
        try:
            records = parse_daily_report(path, config)
            business_date = report_date_for_records(path, records)
        except (ValueError, OSError, EOFError, BadZipFile, XLRDError):
            counts["unusable_skipped"] += 1
            path.unlink()
            continue
        if not 0 <= (week_end - business_date).days <= 5:
            counts["other_business_date_skipped"] += 1
            path.unlink()
            continue
        paths[path] = [attachment]
    counts["candidate_workbooks"] = len(paths)
    return paths, counts


def _mark_accepted(mail, result: dict, staged_mail: dict[Path, list], week_root: Path) -> int:
    accepted = {Path(path).resolve() for path in result.get("accepted_staged_paths", ())}
    if not accepted <= staged_mail.keys():
        raise ValueError("The publication named a mail attachment outside the staged input set.")
    attachments = [item for path in sorted(accepted) for item in staged_mail[path]]
    write_json_atomic(week_root / "accepted-mail.json", {
        "publication_id": result["publication_id"],
        "attachments": [{"message_id": item.message_id, "attachment_id": item.attachment_id,
                         "sha256": sha256(item.content).hexdigest()} for item in attachments],
    })
    failures = 0
    for item in attachments:
        if item.unread:
            try:
                mail.mark_read(item)
            except (OSError, RuntimeError, ValueError):
                failures += 1
    return failures


def _snapshots(result: dict, week_end: date, archive: Path, scratch: Path) -> list[Path]:
    names = {f"Check_Wine_{store}{week_end:%m%d%y}.xlsx" for store in ("RVA", "VB")}
    files = {}
    for item in result["outputs"]:
        expected_name = Path(item["path"]).name
        if item["role"] != "restaurant" or expected_name not in names:
            continue
        source = Path(item["archive_path"]).resolve(strict=True)
        if source.name != expected_name:
            raise ValueError("The archived store workbook has an unexpected name.")
        if not source.is_relative_to(archive.resolve(strict=True)) or source.name in files:
            raise ValueError("The store workbook receipt does not point to a unique archived snapshot.")
        with source.open("rb") as stream:
            content = stream.read(ATTACHMENT_LIMIT + 1)
        if (not 0 < len(content) <= ATTACHMENT_LIMIT or len(content) != item["size_bytes"]
                or sha256(content).hexdigest() != item["archive_sha256"]):
            raise ValueError("A store workbook failed its archived publication check.")
        files[source.name] = content
    if files.keys() != names or sum(map(len, files.values())) > ATTACHMENT_LIMIT:
        raise ValueError("A complete pair of store workbooks is required for email delivery.")
    paths = []
    for name, content in sorted(files.items()):
        destination = scratch / name
        atomic_bytes(destination, content, exclusive=True)
        paths.append(destination)
    return paths


def _slide_assets(*, publication_id: str, week_end: date, attachments: list[Path], week_root: Path) -> dict:
    """Render the kitchen-screen artwork separately from report and email delivery."""
    if not re.fullmatch(r"[a-f0-9-]{36}", publication_id):
        raise ValueError("The published Red Onion report has an invalid publication ID.")
    receipt_path = week_root / "ez-ad-tv-pending.json"
    directory = week_root / "slides" / publication_id
    outputs = {store: directory / f"Red_Onion_Server_Performance_{store}_{week_end.isoformat()}.png"
               for store in SLIDE_SCREENS}
    if receipt_path.is_file():
        prior = json.loads(receipt_path.read_text(encoding="utf-8"))
        if (prior.get("publication_id") == publication_id and set(prior.get("images", {})) == outputs.keys()
                and all(path.is_file() and sha256(path.read_bytes()).hexdigest() == prior["images"][store]["sha256"]
                        for store, path in outputs.items())):
            return prior

    windows_powershell = shutil.which("powershell.exe")
    if not windows_powershell:
        raise RuntimeError("The Red Onion TV artwork renderer requires Windows PowerShell.")
    directory.mkdir(parents=True, exist_ok=True)
    data = write_slide_data(week_end, attachments, directory / "data.json")
    renderer = Path(__file__).with_name("Export-PerformanceSlides.ps1")
    process = subprocess.run(
        [windows_powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(renderer),
         "-InputJson", str(data), "-OutputDirectory", str(directory)], capture_output=True, timeout=90,
    )
    if process.returncode:
        raise RuntimeError("The Red Onion TV artwork renderer did not complete.")
    images = {}
    for store, path in outputs.items():
        content = path.read_bytes()
        if (len(content) < 24 or content[:8] != b"\x89PNG\r\n\x1a\n"
                or struct.unpack_from(">II", content, 16) != (1920, 1080)):
            raise ValueError("The kitchen-screen artwork does not have the expected PNG dimensions.")
        images[store] = {"screen": SLIDE_SCREENS[store], "path": str(path), "sha256": sha256(content).hexdigest()}
    record = {"week_end": week_end.isoformat(), "publication_id": publication_id, "images": images,
              "status": "ready_for_ez_ad_tv"}
    write_json_atomic(receipt_path, record)
    return record


def _deliver(mail, week_end: date, week_root: Path, paths: list[Path], *, held: bool = False) -> str:
    message_type = "held" if held else "weekly"
    receipt = week_root / ("delivery-held-aol.json" if held else "delivery-aol.json")
    key = f"red-onion-{message_type}-aol-{week_end.isoformat()}"
    existing = json.loads(receipt.read_text(encoding="utf-8")) if receipt.is_file() else None
    if existing and existing.get("state") == "sent":
        return "already_sent"
    found = mail.find_delivery(key)
    if found:
        write_json_atomic(receipt, {"state": "sent", "message_id": found})
        return "verified_in_sent_mail"
    if existing:
        return "held_prior_send_uncertain"
    if held:
        subject = f"Red Onion Weekly Snapshot | Inputs pending for {week_end.isoformat()}"
        body = (f"The Red Onion run for the week ending {week_end.isoformat()} needs review.\n\n"
                "Check the run status on the reporting workstation for missing inputs or publication details.\n")
    else:
        subject = f"Red Onion Weekly Snapshot | Week ending {week_end.isoformat()}"
        body = (f"Red Onion for the week ending {week_end.isoformat()}\n\n"
                "The Richmond and Virginia Beach Check & Wine Excel workbooks are attached.\n")
    write_json_atomic(receipt, {"state": "pending_confirmation", "delivery_key": key})
    sent = mail.send_delivery(key, subject, body, attachments=paths)
    if not sent:
        raise RuntimeError("Gmail did not confirm the AOL delivery. Reconcile Sent before retrying.")
    write_json_atomic(receipt, {"state": "sent", "message_id": sent})
    return "sent"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--week-ending", type=_sunday, required=True)
    parser.add_argument("--operations-root", type=Path, required=True)
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--state-root", type=Path, required=True)
    parser.add_argument("--execute", action="store_true")
    parser.add_argument("--deliver", action="store_true")
    parser.add_argument("--send-held-status", action="store_true", help="Send an AOL status notice on the final retry.")
    parser.add_argument("--verify-delivery", action="store_true")
    args = parser.parse_args(argv)
    if (args.deliver and not args.execute) or (args.verify_delivery and args.execute):
        parser.error("Delivery requires execute mode; delivery verification is a dry-run check.")
    if args.send_held_status and not args.deliver:
        parser.error("The final status notice requires delivery mode.")

    state = args.state_root.resolve()
    week_end = args.week_ending
    week_root = state / "weeks" / week_end.isoformat()
    operations = args.operations_root.resolve(strict=True)
    config_path = args.config.resolve(strict=True)
    paths = {name: operations / folder for name, folder in DIRECTORIES.items()}
    if not all(path.is_dir() for path in paths.values()):
        parser.error("The configured Red Onion operations workspace is incomplete.")

    config = load_config(config_path)
    with workflow_run_lock(state / "coordinator-lock"):
        approved_closures = _closures(week_root / "confirmed-closures.json", week_end, config)
        mail = open_pilot_mail(allow_mark_read=args.execute, allow_send=args.deliver or args.verify_delivery)
        with tempfile.TemporaryDirectory(prefix="work-", dir=state) as temporary:
            scratch = Path(temporary)
            staged = scratch / "reports"
            staged_mail, intake = _stage_mail(mail, week_end, config, staged)
            request = dict(paths, config_path=config_path, staged_input_dir=staged, week_end=week_end,
                           confirmed_closed_dates=approved_closures)
            readiness = inspect_scheduled_week(**request)
            record = {"mode": "execute" if args.execute else "dry_run", "week_end": week_end.isoformat(),
                      "operations_root": str(operations), "config_path": str(config_path), "intake": intake,
                      "readiness": readiness, "delivery": "disabled", "delivery_destination": "aol"}
            receipt = week_root / ("last-run.json" if args.execute else "dry-run.json")
            complete = readiness["status"] in READY
            if args.verify_delivery:
                try:
                    mail.validate_delivery()
                    record["delivery_access"] = "verified"
                except (OSError, RuntimeError, ValueError) as exc:
                    record.update(delivery_access="held", delivery_error=str(exc))
                    complete = False
            if args.execute and complete:
                result = run_scheduled_week(**request, input_set_id=readiness["input_set_id"])
                accepted_paths = result.pop("accepted_staged_paths", [])
                record["result"] = result
                complete = result["outcome"] in COMPLETE
                write_json_atomic(receipt, record)
                if complete:
                    try:
                        failures = _mark_accepted(mail, {**result, "accepted_staged_paths": accepted_paths},
                                                  staged_mail, week_root)
                        record["mail_read_errors"] = failures
                        attachments = _snapshots(result, week_end, paths["archive_dir"], scratch)
                        try:
                            slides = _slide_assets(publication_id=result["publication_id"], week_end=week_end,
                                                   attachments=attachments, week_root=week_root)
                            record["slides"] = slides["status"]
                        except (OSError, RuntimeError, ValueError, KeyError, subprocess.TimeoutExpired) as exc:
                            record.update(slides="rendering_held", slide_error=str(exc))
                        if args.deliver:
                            record["delivery"] = _deliver(mail, week_end, week_root, attachments)
                        complete = not failures and record["delivery"] != "held_prior_send_uncertain"
                    except (OSError, RuntimeError, ValueError, KeyError) as exc:
                        record.update(delivery="held_or_unconfirmed", delivery_error=str(exc))
                        complete = False
            if args.send_held_status and not complete and record["delivery"] == "disabled":
                try:
                    record["delivery"] = _deliver(mail, week_end, week_root, [], held=True)
                    record["delivery_kind"] = "held_status"
                except (OSError, RuntimeError, ValueError) as exc:
                    record.update(delivery="held_or_unconfirmed", delivery_error=str(exc))
            record["finished_at"] = utc_now()
            write_json_atomic(receipt, record)
            print(json.dumps(record, indent=2))
    return int(not complete)


if __name__ == "__main__":
    raise SystemExit(main())
