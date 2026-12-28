from datetime import date
from hashlib import sha256
import json
from pathlib import Path
import struct
from types import SimpleNamespace

import pytest

import red_onion_pilot as pilot


WEEK = date(2026, 12, 27)


class Mail:
    def __init__(self, incoming=()):
        self.incoming = incoming
        self.read = []
        self.delivered = []

    def find_daily_reports(self, week_end):
        assert week_end == WEEK
        return self.incoming

    def mark_read(self, attachment):
        self.read.append(attachment.message_id)

    def find_delivery(self, key):
        return None

    def send_delivery(self, key, subject, body, attachments):
        self.delivered.append((key, subject, body, [path.name for path in attachments]))
        return "receipt"


def export(message, body, *, partial=False, unread=True):
    return SimpleNamespace(message_id=message, attachment_id="part:1", filename="Marketing Vitals.xls",
                           content=body, partial=partial, unread=unread)


def test_acceptance_uses_embedded_date_and_marks_only_committed_sources(tmp_path, monkeypatch):
    incoming = [export("valid", b"2026-12-27"), export("forward", b"2026-12-27", unread=False),
                export("earlier", b"2026-12-20"), export("partial", b"2026-12-27", partial=True),
                export("empty", b"NO DATA")]
    mail = Mail(incoming)
    monkeypatch.setattr(pilot, "parse_daily_report", lambda path, _: date.fromisoformat(path.read_text()))
    monkeypatch.setattr(pilot, "report_date_for_records", lambda _, business_date: business_date)
    staged, summary = pilot._stage_mail(mail, WEEK, {}, tmp_path / "intake")
    assert summary == {"messages_examined": 5, "partial_skipped": 1, "unusable_skipped": 1,
                       "other_business_date_skipped": 1, "candidate_workbooks": 1}
    assert mail.read == []
    [path] = staged
    result = {"publication_id": "publication", "accepted_staged_paths": [str(path)]}
    assert pilot._mark_accepted(mail, result, staged, tmp_path) == 0
    assert mail.read == ["valid"]
    receipt = json.loads((tmp_path / "accepted-mail.json").read_text())
    assert {entry["message_id"] for entry in receipt["attachments"]} == {"valid", "forward"}


def test_archive_pair_excludes_master_and_verifies_the_exact_attachment_bytes(tmp_path):
    archive = tmp_path / "archive"
    archive.mkdir()
    outputs = []
    for code, data in {"RVA": b"published Richmond", "VB": b"published Virginia Beach"}.items():
        name = f"Check_Wine_{code}122726.xlsx"
        path = archive / name
        path.write_bytes(data)
        outputs.append({"role": "restaurant", "path": str(tmp_path / "canonical" / name), "archive_path": str(path),
                        "archive_sha256": sha256(data).hexdigest(), "size_bytes": len(data)})
    outputs.append({"role": "master", "path": str(tmp_path / "Red_Onion_Server_Master.xlsx")})
    copies = pilot._snapshots({"outputs": outputs}, WEEK, archive, tmp_path / "attachments")
    assert {path.name: path.read_bytes() for path in copies} == {
        "Check_Wine_RVA122726.xlsx": b"published Richmond", "Check_Wine_VB122726.xlsx": b"published Virginia Beach",
    }
    (archive / "Check_Wine_RVA122726.xlsx").write_bytes(b"modified after publication")
    with pytest.raises(ValueError, match="publication check"):
        pilot._snapshots({"outputs": outputs}, WEEK, archive, tmp_path / "second")


def test_hold_and_report_have_independent_delivery_receipts(tmp_path):
    mail = Mail()
    paths = [Path("Check_Wine_RVA122726.xlsx"), Path("Check_Wine_VB122726.xlsx")]
    assert pilot._deliver(mail, WEEK, tmp_path, [], held=True) == "sent"
    assert pilot._deliver(mail, WEEK, tmp_path, paths) == "sent"
    assert pilot._deliver(mail, WEEK, tmp_path, paths) == "already_sent"
    assert mail.delivered[0][0] == "red-onion-held-aol-2026-12-27"
    assert mail.delivered[0][-1] == []
    assert mail.delivered[1][0] == "red-onion-weekly-aol-2026-12-27"
    assert mail.delivered[1][-1] == [path.name for path in paths]
    assert "Dropbox" not in mail.delivered[1][2]


def test_tv_artwork_stays_bound_to_the_publication_and_preserves_screen_receipts(tmp_path, monkeypatch):
    commands = []
    def slide_data(_, __, output):
        output.write_text("{}", encoding="utf-8")
        return output

    def render(command, **kwargs):
        commands.append(command)
        output = Path(command[-1])
        png = b"\x89PNG\r\n\x1a\n" + b"\0\0\0\rIHDR" + struct.pack(">II", 1920, 1080)
        for store in ("RVA", "VB"):
            (output / f"Red_Onion_Server_Performance_{store}_2026-12-27.png").write_bytes(png)
        return SimpleNamespace(returncode=0)

    monkeypatch.setattr(pilot, "write_slide_data", slide_data)
    monkeypatch.setattr(pilot.shutil, "which", lambda _: "powershell.exe")
    monkeypatch.setattr(pilot.subprocess, "run", render)
    request = {"publication_id": "2eb48c80-f70e-4c87-bc51-c82f3898e6ab", "week_end": WEEK,
               "attachments": [], "week_root": tmp_path}
    result = pilot._slide_assets(**request)
    assert result["status"] == "ready_for_ez_ad_tv"
    assert result["images"]["VB"]["screen"] == "RuthsChrisVBKitchen"
    path = tmp_path / "ez-ad-tv-pending.json"
    result["status"] = "assigned_to_screens"
    path.write_text(json.dumps(result), encoding="utf-8")
    assert pilot._slide_assets(**request)["status"] == "assigned_to_screens"
    assert len(commands) == 1
