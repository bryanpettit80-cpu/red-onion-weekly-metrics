import base64
import hashlib
from datetime import date, datetime, timezone
from email import policy
from email.parser import BytesParser
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

import red_onion_pilot_mail as mail


WEEK = date(2026, 12, 27)
KEY = "red-onion-weekly-aol-2026-12-27"
SUBJECT = "Red Onion Weekly Snapshot | Week ending 2026-12-27"
SENDER = "owner@example.com"
AOL = "owner@aol.com"
FILENAME = "Daily Report - TM (Auto-Run) - Marketing Vitals - 12-28-2026.xls"
WORKBOOK = mail.OLE_HEADER + b"synthetic workbook"
XLSX = b"PK\x03\x04synthetic workbook"


def _report(*, subject=mail.DAILY_SUBJECT, sender=mail.VENDOR, at=None, filename=FILENAME, content=WORKBOOK):
    start, _ = mail._delivery_window(WEEK)
    return {"id": "daily-id", "internalDate": str(at if at is not None else (start + 10) * 1000),
            "labelIds": ["INBOX", "UNREAD"], "payload": {
                "headers": [{"name": "Subject", "value": subject}, {"name": "From", "value": sender}],
                "parts": [{"filename": filename, "partId": "1",
                           "body": {"size": len(content), "attachmentId": "download-token"}}],
            }}


def test_reporting_window_uses_eastern_tuesday_through_monday():
    start, end = mail._delivery_window(WEEK)
    assert datetime.fromtimestamp(start, timezone.utc) == datetime(2026, 12, 22, 5, tzinfo=timezone.utc)
    assert datetime.fromtimestamp(end, timezone.utc) == datetime(2026, 12, 29, 5, tzinfo=timezone.utc)
    dst_start, dst_end = mail._delivery_window(date(2026, 11, 1))
    assert dst_end - dst_start == 169 * 60 * 60
    with pytest.raises(mail.PilotMailError, match="Sunday"):
        mail._delivery_window(date(2026, 12, 28))


@pytest.mark.parametrize("changes", [
    {"sender": "noreply@example.com"},
    {"subject": "Fwd: " + mail.DAILY_SUBJECT},
    {"subject": "Daily Report - Other Concept"},
    {"filename": "../" + FILENAME},
    {"filename": "Weekly Report 12-28-2026.xls"},
    {"at": mail._delivery_window(WEEK)[0] * 1000 - 1},
    {"at": mail._delivery_window(WEEK)[1] * 1000},
])
def test_only_exact_vendor_family_in_delivery_window_is_downloaded(changes):
    service = MagicMock()
    messages = service.users().messages()
    messages.get.return_value.execute.return_value = _report(**changes)
    assert mail._get_daily_report(service, "daily-id", *mail._delivery_window(WEEK)) is None
    messages.attachments.assert_not_called()


@pytest.mark.parametrize("subject, partial", [
    (mail.DAILY_SUBJECT, False),
    ("PARTIAL: " + mail.DAILY_SUBJECT, True),
    ("NO DATA: " + mail.DAILY_SUBJECT, True),
])
def test_source_flags_and_stable_mime_identity_survive_download_token_rotation(subject, partial):
    service = MagicMock()
    messages = service.users().messages()
    first, second = _report(subject=subject), _report(subject=subject)
    second["payload"]["parts"][0]["body"]["attachmentId"] = "refreshed-token"
    messages.get.return_value.execute.side_effect = [first, second]
    get_attachment = messages.attachments().get
    get_attachment.return_value.execute.return_value = {"data": mail._encode(WORKBOOK)}

    args = (service, "daily-id", *mail._delivery_window(WEEK))
    report, _ = mail._get_daily_report(*args)
    refreshed, _ = mail._get_daily_report(*args)
    assert report == refreshed
    assert report["attachment_id"] == "part:1" and report["unread"] and report["partial"] is partial
    assert get_attachment.call_args.kwargs["id"] == "refreshed-token"


def test_xlsx_source_extension_uses_matching_file_signature():
    service = MagicMock()
    messages = service.users().messages()
    messages.get.return_value.execute.return_value = _report(filename=FILENAME + "x", content=XLSX)
    download = messages.attachments().get.return_value.execute
    download.return_value = {"data": mail._encode(XLSX)}
    assert mail._get_daily_report(service, "daily-id", *mail._delivery_window(WEEK))[0]["filename"].endswith(".xlsx")
    download.return_value = {"data": mail._encode(b"a" * len(XLSX))}
    with pytest.raises(mail.PilotMailError, match="intact Excel"):
        mail._get_daily_report(service, "daily-id", *mail._delivery_window(WEEK))


def test_dry_run_cannot_mark_or_send_and_mark_request_pins_exact_acceptance(monkeypatch):
    mail_item = mail.MailAttachment(WEEK, "daily-id", "part:1", FILENAME, WORKBOOK, True,
                                    datetime(2026, 12, 28, tzinfo=timezone.utc), mail.DAILY_SUBJECT, False)
    dry = mail.RedOnionPilotMail(Path("not-executed.exe"))
    request = MagicMock()
    monkeypatch.setattr(dry, "_request", request)
    with pytest.raises(mail.PilotMailError, match="cannot mark"):
        dry.mark_read(mail_item)
    with pytest.raises(mail.PilotMailError, match="cannot send"):
        dry.send_delivery(KEY, SUBJECT, "body")
    request.assert_not_called()

    active = mail.RedOnionPilotMail(Path("not-executed.exe"), allow_mark_read=True)
    monkeypatch.setattr(active, "_request", request)
    active.mark_read(mail_item)
    start, end = mail._delivery_window(WEEK)
    request.assert_called_once_with("mark_read", start=start, end=end, message_id="daily-id",
                                    attachment_id="part:1", subject=mail.DAILY_SUBJECT,
                                    digest=hashlib.sha256(WORKBOOK).hexdigest())


def test_delivery_mime_contains_exactly_two_xlsx_and_sole_aol_recipient(tmp_path):
    service = MagicMock()
    messages = service.users().messages()
    messages.list.return_value.execute.return_value = {}
    messages.send.return_value.execute.return_value = {"id": "sent-id"}
    files = [tmp_path / "Richmond.xlsx", tmp_path / "Virginia Beach.xlsx"]
    for path in files:
        path.write_bytes(XLSX)
    with pytest.raises(mail.PilotMailError, match="two distinct store workbooks"):
        mail._delivery_files(files * 2)
    assert mail._send_delivery(service, SENDER, AOL, KEY, SUBJECT, "Weekly reports", mail._delivery_files(files)) == "sent-id"

    payload = messages.send.call_args.kwargs["body"]["raw"]
    message = BytesParser(policy=policy.default).parsebytes(base64.urlsafe_b64decode(payload))
    assert message["From"] == SENDER and message["To"] == AOL
    assert message["Cc"] is None and message["Bcc"] is None
    assert message["X-Red-Onion-Delivery-Key"] == mail._delivery_identity(KEY, SENDER, AOL)[1]
    assert {p.get_filename(): p.get_payload(decode=True) for p in message.iter_attachments()} == {
        "Richmond.xlsx": XLSX, "Virginia Beach.xlsx": XLSX,
    }
    messages.send.return_value.execute.assert_called_once_with(num_retries=0)


def test_final_hold_has_its_own_route_and_sends_no_attachments(tmp_path):
    held_key = "red-onion-held-aol-2026-12-27"
    held_subject = "Red Onion Weekly Snapshot | Inputs pending for 2026-12-27"
    service = MagicMock()
    messages = service.users().messages()
    messages.list.return_value.execute.return_value = {}
    messages.send.return_value.execute.return_value = {"id": "held-id"}
    assert mail._delivery_identity(KEY, SENDER, AOL) != mail._delivery_identity(held_key, SENDER, AOL)
    with pytest.raises(mail.PilotMailError, match="cannot include attachments"):
        mail._delivery_files([tmp_path / "Richmond.xlsx"], expected_count=0)
    with pytest.raises(mail.PilotMailError, match="weekly subject do not match"):
        mail._send_delivery(service, SENDER, AOL, held_key, SUBJECT, "Pending", [])

    assert mail._send_delivery(service, SENDER, AOL, held_key, held_subject, "Pending", []) == "held-id"
    assert 'subject:"Inputs pending for 2026-12-27"' in messages.list.call_args.kwargs["q"]
    payload = messages.send.call_args.kwargs["body"]["raw"]
    message = BytesParser(policy=policy.default).parsebytes(base64.urlsafe_b64decode(payload))
    assert message["To"] == AOL and list(message.iter_attachments()) == []


def _sent_message(message_id, digest, rfc_id):
    headers = {"From": SENDER, "To": AOL, "Message-ID": rfc_id, "Subject": SUBJECT,
               "X-Red-Onion-Delivery-Key": digest}
    return {"id": message_id, "labelIds": ["SENT"], "payload": {
        "headers": [{"name": name, "value": value} for name, value in headers.items()]}}


def test_sent_and_aol_receipt_use_provider_message_id_and_exact_digest():
    service = MagicMock()
    messages = service.users().messages()
    _, digest = mail._delivery_identity(KEY, SENDER, AOL)
    provider_id = "<provider+assigned=1@mail.gmail.com>"
    messages.list.return_value.execute.side_effect = [{}, {"messages": [{"id": "other"}, {"id": "sent-id"}]}]
    messages.get.return_value.execute.side_effect = [
        _sent_message("other", "other-digest", "<other@mail.gmail.com>"),
        _sent_message("sent-id", digest, provider_id),
    ]
    sent = mail._find_sent_delivery(service, SENDER, AOL, KEY)
    assert sent == mail._SentDelivery("sent-id", provider_id, digest)
    assert f'to:{AOL} subject:"Red Onion Weekly Snapshot"' in messages.list.call_args.kwargs["q"]

    client = MagicMock()
    client.select_folder.return_value = SimpleNamespace(uidnext=1042)
    client.search_uid_range.return_value = [1041]
    client.fetch_header_values_many.side_effect = [
        {1041: [provider_id]}, {1041: [SENDER]}, {1041: [AOL]}, {1041: []}, {1041: []}, {1041: [digest]},
    ]
    assert mail._find_aol_delivery(client, SENDER, AOL, sent)
    client.select_folder.assert_called_once_with("INBOX")
    client.conn.assert_not_called()


def test_duplicate_exact_sent_digest_holds_instead_of_replaying():
    service = MagicMock()
    messages = service.users().messages()
    _, digest = mail._delivery_identity(KEY, SENDER, AOL)
    messages.list.return_value.execute.side_effect = [{}, {"messages": [{"id": "id1"}, {"id": "id2"}]}]
    messages.get.return_value.execute.side_effect = [
        _sent_message("id1", digest, "<provider1@mail.gmail.com>"),
        _sent_message("id2", digest, "<provider2@mail.gmail.com>"),
    ]
    with pytest.raises(mail.PilotMailError, match="More than one Sent item"):
        mail._send_delivery(service, SENDER, AOL, KEY, SUBJECT, "Weekly reports", [])
    messages.send.assert_not_called()
