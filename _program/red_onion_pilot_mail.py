"""Local mail transport for the Red Onion pilot and its installed AOL bridge."""

from __future__ import annotations

import base64
import binascii
import hashlib
import json
import os
import re
import subprocess
import sys
from collections.abc import Iterable, Iterator
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta, timezone
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from email.utils import getaddresses
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo


VENDOR = "noreply@marketingvitals.com"
DAILY_SUBJECT = "Daily Report - TM (Auto-Run) (Daily Report) - MarketingVitals.com"
DAILY_FILENAME = re.compile(r"Daily Report - TM \(Auto-Run\) - Marketing Vitals - \d{2}-\d{2}-\d{4}\.(?:xls|xlsx)", re.IGNORECASE)
FLAGGED_SUBJECTS = {"PARTIAL: " + DAILY_SUBJECT, "NO DATA: " + DAILY_SUBJECT}
OLE_HEADER = bytes.fromhex("d0cf11e0a1b11ae1")
MAX_SOURCE_BYTES = 4 * 1024 * 1024
MAX_DELIVERY_BYTES = 16 * 1024 * 1024
MAX_CANDIDATES = 20
AOL_RECEIPT_UID_WINDOW = 1000
DELIVERY_MIME_TYPES = {
    ".xlsx": ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
}


class PilotMailError(RuntimeError):
    """The operation cannot safely establish the mail result."""


@dataclass(frozen=True)
class MailAttachment:
    period: date
    message_id: str
    attachment_id: str
    filename: str
    content: bytes
    unread: bool
    received_at: datetime
    subject: str
    partial: bool


@dataclass(frozen=True)
class _SentDelivery:
    message_id: str
    rfc_id: str
    digest: str


class RedOnionPilotMail:
    """Invoke mail operations with the pinned dependencies of the active bridge."""

    def __init__(self, bridge_python: Path, *, allow_mark_read: bool = False, allow_send: bool = False) -> None:
        self._python = bridge_python
        self._allow_mark_read = allow_mark_read
        self._allow_send = allow_send


    def find_daily_reports(self, week_ending: date) -> list[MailAttachment]:
        start, end = _delivery_window(week_ending)
        items = self._request("find_daily_reports", start=start, end=end)
        return [
            MailAttachment(week_ending, item["message_id"], item["attachment_id"], item["filename"],
                           _decode(item["content"], MAX_SOURCE_BYTES), item["unread"],
                           datetime.fromtimestamp(item["received_ms"] / 1000, timezone.utc),
                           item["subject"], item["partial"])
            for item in items
        ]

    def mark_read(self, attachment: MailAttachment) -> None:
        """Run after the caller has validated the workbook and durably staged its bytes."""
        if not self._allow_mark_read:
            raise PilotMailError("This pilot session cannot mark source messages read.")
        if attachment.unread:
            start, end = _delivery_window(attachment.period)
            self._request("mark_read", start=start, end=end, message_id=attachment.message_id,
                          attachment_id=attachment.attachment_id, subject=attachment.subject,
                          digest=hashlib.sha256(attachment.content).hexdigest())

    def validate_delivery(self) -> None:
        """Verify the Gmail sender, AOL destination and Sent lookup through reads."""
        self._request("validate_delivery")

    def find_delivery(self, delivery_key: str) -> str | None:
        return self._request("find_delivery", delivery_key=_validate_delivery_key(delivery_key))

    def find_aol_delivery(self, delivery_key: str) -> bool:
        """Check recent AOL Inbox headers without changing flags."""
        return self._request("find_aol_delivery", delivery_key=_validate_delivery_key(delivery_key))

    def send_delivery(self, delivery_key: str, subject: str, body: str, attachments: Iterable[Path] = ()) -> str:
        if not self._allow_send:
            raise PilotMailError("This pilot session cannot send report emails.")
        delivery_key = _validate_delivery_key(delivery_key)
        count = _delivery_attachment_count(delivery_key, subject)
        return self._request("send_delivery", delivery_key=delivery_key, subject=subject, body=body,
                             files=_delivery_files(attachments, expected_count=count))

    def _request(self, operation: str, **data: Any) -> Any:
        try:
            result = subprocess.run(
                [str(self._python), "-I", "-B", str(Path(__file__).resolve()), operation],
                input=json.dumps(data), text=True, encoding="utf-8", capture_output=True,
                timeout=180, check=False,
            )
            response = json.loads(result.stdout)
        except (OSError, subprocess.TimeoutExpired, ValueError) as exc:
            raise PilotMailError(f"Mail operation {operation} did not return a verified response.") from exc
        if isinstance(response, dict) and "error" in response:
            raise PilotMailError(response["error"])
        if result.returncode != 0 or not isinstance(response, dict) or "value" not in response:
            raise PilotMailError(f"Mail operation {operation} failed.")
        return response["value"]


def open_pilot_mail(*, allow_mark_read: bool = False, allow_send: bool = False) -> RedOnionPilotMail:
    sync_home = os.environ.get("AOL_GMAIL_SYNC_HOME")
    local_appdata = os.environ.get("LOCALAPPDATA")
    if not sync_home and not local_appdata:
        raise PilotMailError("The local AOL bridge runtime is unavailable.")
    root = Path(sync_home) if sync_home else Path(local_appdata) / "AolToGmailSync"
    try:
        pointer = json.loads((root / "current-release.json").read_text(encoding="utf-8-sig"))
        release_id = pointer["release_id"]
        wheel_digest = pointer["wheel_sha256"]
        if (pointer["schema_version"] != 1 or not re.fullmatch(r"release-[a-f0-9]{20}", release_id)
                or not re.fullmatch(r"[a-f0-9]{64}", wheel_digest)):
            raise ValueError("Invalid release selector")
        release = root / "releases" / release_id
        ready = json.loads((release / "ready.json").read_text(encoding="utf-8-sig"))
        if ready["release_id"] != release_id or ready["wheel_sha256"] != wheel_digest:
            raise ValueError("Release receipt does not match the selector")
        python = release / "venv" / "Scripts" / "python.exe"
        if not python.is_file():
            raise ValueError("Release Python not installed")
    except (OSError, ValueError, TypeError, KeyError) as exc:
        raise PilotMailError("The active AOL bridge release could not be verified.") from exc
    return RedOnionPilotMail(python, allow_mark_read=allow_mark_read, allow_send=allow_send)



def _delivery_window(week_ending: date) -> tuple[int, int]:
    if week_ending.weekday() != 6:
        raise PilotMailError("Red Onion reports require a Sunday week ending.")
    eastern = ZoneInfo("America/New_York")
    # Tuesday through the following Monday, including Sunday reports delivered Monday.
    first = datetime.combine(week_ending - timedelta(days=5), time.min, eastern)
    until = datetime.combine(week_ending + timedelta(days=2), time.min, eastern)
    return int(first.timestamp()), int(until.timestamp())


def _decode(value: str, max_size: int) -> bytes:
    if not isinstance(value, str) or len(value) > (max_size + 2) // 3 * 4:
        raise PilotMailError("Mail data exceeds the expected size limit.")
    try:
        content = base64.b64decode(value + "=" * (-len(value) % 4), altchars=b"-_", validate=True)
    except (ValueError, binascii.Error) as exc:
        raise PilotMailError("Mail returned an invalid attachment encoding.") from exc
    if not content or len(content) > max_size:
        raise PilotMailError("Mail returned an invalid attachment size.")
    return content


def _encode(content: bytes) -> str:
    return base64.urlsafe_b64encode(content).decode("ascii")


def _list_ids(service: Any, query: str) -> Iterator[str]:
    page = None
    seen = set()
    pages = set()
    while True:
        response = service.users().messages().list(userId="me", q=query, maxResults=MAX_CANDIDATES,
                                                   pageToken=page, includeSpamTrash=False).execute(num_retries=2)
        for item in response.get("messages", ()):
            message_id = item["id"]
            if message_id not in seen:
                seen.add(message_id)
                if len(seen) > MAX_CANDIDATES:
                    raise PilotMailError("Mail search exceeded the expected candidate limit.")
                yield message_id
        next_page = response.get("nextPageToken")
        if not next_page:
            return
        if next_page in pages or len(pages) >= MAX_CANDIDATES or not response.get("messages"):
            raise PilotMailError("Mail search returned incomplete pagination.")
        pages.add(next_page)
        page = next_page


def _header(payload: dict, name: str) -> str:
    values = [entry["value"] for entry in payload.get("headers", ()) if entry["name"].lower() == name.lower()]
    return values[0] if len(values) == 1 else ""


def _has_one_address(header: str, address: str) -> bool:
    try:
        addresses = getaddresses([header])
    except ValueError:
        return False
    return len(addresses) == 1 and addresses[0][1].casefold() == address.casefold()


def _parts(part: dict) -> Iterator[dict]:
    yield part
    for child in part.get("parts", ()):
        yield from _parts(child)



def _get_daily_report(service: Any, message_id: str, start: int, end: int) -> tuple[dict, dict] | None:
    messages = service.users().messages()
    message = messages.get(userId="me", id=message_id, format="full",
                           fields="id,internalDate,labelIds,payload").execute(num_retries=2)
    payload = message.get("payload", {})
    labels = message.get("labelIds", ())
    subject = _header(payload, "Subject")
    if (message.get("id") != message_id or {"SPAM", "TRASH", "DRAFT", "SENT"}.intersection(labels)
            or not _has_one_address(_header(payload, "From"), VENDOR)
            or (subject != DAILY_SUBJECT and subject not in FLAGGED_SUBJECTS)):
        return None
    try:
        received_ms = int(message["internalDate"])
    except (KeyError, TypeError, ValueError) as exc:
        raise PilotMailError("A daily report email has no verified delivery time.") from exc
    if not start * 1000 <= received_ms < end * 1000:
        return None

    attachments = [p for p in _parts(payload) if DAILY_FILENAME.fullmatch(str(p.get("filename", "")))]
    if not attachments:
        return None
    if len(attachments) != 1:
        raise PilotMailError("An exact daily report email contains multiple eligible workbook attachments.")
    part = attachments[0]
    filename, part_id = part["filename"], part.get("partId")
    if not isinstance(part_id, str):
        raise PilotMailError("Gmail did not provide a MIME part identity for the daily report attachment.")
    body = part.get("body", {})
    size = body.get("size", 0)
    if type(size) is not int or not len(OLE_HEADER) < size <= MAX_SOURCE_BYTES:
        raise PilotMailError("The daily report attachment has an invalid size.")
    attachment_id = body.get("attachmentId")
    raw = (messages.attachments().get(userId="me", messageId=message_id, id=attachment_id)
           .execute(num_retries=2) if attachment_id else body)
    content = _decode(raw.get("data"), MAX_SOURCE_BYTES)
    signature = OLE_HEADER if Path(filename).suffix.lower() == ".xls" else b"PK\x03\x04"
    if size != len(content) or not content.startswith(signature):
        raise PilotMailError("The daily report attachment is not the expected intact Excel workbook.")
    # Download tokens can rotate; the Gmail message ID and MIME part are stable.
    item = {"message_id": message_id, "attachment_id": "part:" + part_id, "filename": filename,
            "content": _encode(content), "unread": "UNREAD" in labels, "received_ms": received_ms,
            "subject": subject, "partial": subject in FLAGGED_SUBJECTS}
    return item, payload


def _find_daily_reports(service: Any, start: int, end: int) -> list[dict]:
    query = (f'from:{VENDOR} subject:"Daily Report" subject:"Auto-Run" '
             f'after:{start - 1} before:{end} has:attachment {{filename:xls filename:xlsx}}')
    matches = []
    for message_id in _list_ids(service, query):
        report = _get_daily_report(service, message_id, start, end)
        if report:
            matches.append(report[0])
    return sorted(matches, key=lambda item: (item["received_ms"], item["message_id"]))


def _profile(service: Any) -> str:
    result = service.users().getProfile(userId="me", fields="emailAddress").execute(num_retries=2)
    address = result.get("emailAddress", "")
    if not re.fullmatch(r"[A-Za-z0-9._+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", address):
        raise PilotMailError("The authorized Gmail mailbox identity could not be verified.")
    return address.casefold()


def _aol_recipient(config: dict) -> str:
    address = config["aol"].get("email", "")
    if (not isinstance(address, str) or not re.fullmatch(r"[A-Za-z0-9._+\-]+@aol\.com", address, re.IGNORECASE)
            or config["aol"].get("imap_server", "").casefold() != "imap.aol.com"
            or config["aol"].get("imap_port") != 993):
        raise PilotMailError("The authorized AOL Inbox identity could not be verified.")
    return address.casefold()


def _validate_delivery_key(delivery_key: str) -> str:
    if not isinstance(delivery_key, str) or not 1 <= len(delivery_key) <= 1000:
        raise PilotMailError("The report delivery key is missing or invalid.")
    return delivery_key


def _delivery_identity(delivery_key: str, sender: str, recipient: str) -> tuple[str, str]:
    identity = json.dumps([_validate_delivery_key(delivery_key), sender.casefold(), recipient.casefold()])
    digest = hashlib.sha256(identity.encode()).hexdigest()
    return f"<red-onion-pilot-{digest}@{sender.split('@', 1)[1]}>", digest


def _delivery_route(delivery_key: str) -> tuple[str, int] | None:
    match = re.fullmatch(r"red-onion-(weekly|held)-aol-(\d{4}-\d{2}-\d{2})", delivery_key)
    if match is None:
        return None
    kind, week_end = match.groups()
    if kind == "held":
        return f"Red Onion Weekly Snapshot | Inputs pending for {week_end}", 0
    return f"Red Onion Weekly Snapshot | Week ending {week_end}", 2


def _delivery_attachment_count(delivery_key: str, subject: str) -> int:
    route = _delivery_route(delivery_key)
    if route is None or route[0] != subject:
        raise PilotMailError("The Red Onion delivery key and weekly subject do not match.")
    return route[1]


def _find_sent_delivery(service: Any, sender: str, recipient: str, delivery_key: str) -> _SentDelivery | None:
    rfc_id, digest = _delivery_identity(delivery_key, sender, recipient)
    ids = set(_list_ids(service, f"in:sent rfc822msgid:{rfc_id}"))
    route = _delivery_route(delivery_key)
    subject = None
    if route:
        subject, _ = route
        subject_suffix = subject.split(" | ", 1)[1]
        # Gmail can replace the RFC Message-ID on delivery. The digest and
        # exact route still distinguish the report from other weekly subjects.
        ids.update(_list_ids(service, f'in:sent to:{recipient} subject:"Red Onion Weekly Snapshot" '
                                     f'subject:"{subject_suffix}"'))
    matches = []
    for message_id in sorted(ids):
        result = service.users().messages().get(
            userId="me", id=message_id, format="metadata", fields="id,labelIds,payload(headers)",
            metadataHeaders=["Message-ID", "From", "To", "Cc", "Bcc", "X-Red-Onion-Delivery-Key", "Subject"],
        ).execute(num_retries=2)
        headers = result.get("payload", {})
        actual_id = _header(headers, "Message-ID")
        delivery_headers = [entry["value"] for entry in headers.get("headers", ())
                            if entry["name"].casefold() == "x-red-onion-delivery-key"]
        if digest not in delivery_headers and actual_id != rfc_id:
            continue
        if (result.get("id") == message_id and "SENT" in result.get("labelIds", ())
                and delivery_headers == [digest] and (subject is None or _header(headers, "Subject") == subject)
                and re.fullmatch(r"<[A-Za-z0-9.!#$%&'*+\-/=?^_`{|}~]+@[A-Za-z0-9.-]+>", actual_id)
                and _has_one_address(_header(headers, "From"), sender)
                and _has_one_address(_header(headers, "To"), recipient)
                and not any(entry["name"].casefold() in {"cc", "bcc"} for entry in headers.get("headers", ()))):
            matches.append(_SentDelivery(message_id, actual_id, digest))
        else:
            raise PilotMailError("The Sent item for this delivery key could not be verified.")
    if len(matches) > 1:
        raise PilotMailError("More than one Sent item has the report delivery identity.")
    return matches[0] if matches else None


def _find_delivery(service: Any, sender: str, recipient: str, delivery_key: str) -> str | None:
    sent = _find_sent_delivery(service, sender, recipient, delivery_key)
    return sent.message_id if sent else None


def _aol_client(config: dict, recipient: str) -> Any:
    from aol_gmail_sync.bridge.imap_aol import AolImapClient
    from aol_gmail_sync.shared.secrets import decrypt_secret

    aol = config["aol"]
    return AolImapClient(aol["imap_server"], aol["imap_port"], recipient, decrypt_secret(aol["app_password_encrypted"]))


def _find_aol_delivery(client: Any, sender: str, recipient: str, sent: _SentDelivery) -> bool:
    inbox = client.select_folder("INBOX")
    if inbox.uidnext is None:
        raise PilotMailError("AOL did not provide a verified Inbox UID range.")
    if inbox.uidnext <= 1:
        return False
    uids = client.search_uid_range(max(1, inbox.uidnext - AOL_RECEIPT_UID_WINDOW), inbox.uidnext - 1)
    message_ids = client.fetch_header_values_many(uids, "Message-ID")
    if set(message_ids) != set(uids):
        raise PilotMailError("AOL returned incomplete headers for the recent Inbox search.")
    matches = [uid for uid, values in message_ids.items() if values == [sent.rfc_id]]
    if not matches:
        return False
    if len(matches) != 1:
        raise PilotMailError("More than one recent AOL Inbox message has the report delivery identity.")
    uid = matches[0]
    fields = {name: client.fetch_header_values_many([uid], name).get(uid, [])
              for name in ("From", "To", "Cc", "Bcc", "X-Red-Onion-Delivery-Key")}
    if (len(fields["From"]) != 1 or not _has_one_address(fields["From"][0], sender)
            or len(fields["To"]) != 1 or not _has_one_address(fields["To"][0], recipient)
            or fields["Cc"] or fields["Bcc"] or fields["X-Red-Onion-Delivery-Key"] != [sent.digest]):
        raise PilotMailError("The AOL Inbox item for this delivery key could not be verified.")
    return True


def _validate_attachment_count(names: Iterable[str], expected_count: int) -> None:
    names = [name.casefold() for name in names]
    if len(names) != expected_count or len(set(names)) != expected_count:
        if not expected_count:
            raise PilotMailError("A Red Onion held notification cannot include attachments.")
        raise PilotMailError("A Red Onion delivery requires two distinct store workbooks.")


def _delivery_files(paths: Iterable[Path], *, expected_count: int = 2) -> list[dict]:
    workbooks = tuple(map(Path, paths))
    _validate_attachment_count((path.name for path in workbooks), expected_count)
    files = []
    remaining = MAX_DELIVERY_BYTES
    for path in workbooks:
        if path.suffix.lower() not in DELIVERY_MIME_TYPES or not 0 < path.stat().st_size <= remaining:
            raise PilotMailError("Both Red Onion attachments must be XLSX files within the delivery size limit.")
        with path.open("rb") as handle:
            content = handle.read(remaining + 1)
        if not 0 < len(content) <= remaining:
            raise PilotMailError("Report attachments changed size or exceed the delivery limit.")
        remaining -= len(content)
        files.append({"name": path.name, "content": _encode(content)})
    return files


def _send_delivery(service: Any, sender: str, recipient: str, delivery_key: str, subject: str,
                   body: str, files: list[dict]) -> str:
    count = _delivery_attachment_count(delivery_key, subject)
    already_sent = _find_delivery(service, sender, recipient, delivery_key)
    if already_sent:
        return already_sent
    rfc_id, digest = _delivery_identity(delivery_key, sender, recipient)
    message = EmailMessage(policy=policy.SMTP)
    message["From"] = sender
    message["To"] = recipient
    message["Subject"] = subject
    message["Message-ID"] = rfc_id
    message["X-Red-Onion-Delivery-Key"] = digest
    message.set_content(body)
    _validate_attachment_count((item["name"] for item in files), count)
    remaining = MAX_DELIVERY_BYTES
    for item in files:
        name = item["name"]
        suffix = Path(name).suffix.lower()
        if suffix not in DELIVERY_MIME_TYPES or not re.fullmatch(r"[^\\/\x00-\x1f\x7f]+", name):
            raise PilotMailError("A report attachment has an invalid type or filename.")
        content = _decode(item["content"], remaining)
        if not content.startswith(b"PK\x03\x04"):
            raise PilotMailError("A Red Onion delivery attachment is not an XLSX workbook.")
        remaining -= len(content)
        maintype, subtype = DELIVERY_MIME_TYPES[suffix]
        message.add_attachment(content, maintype=maintype, subtype=subtype, filename=name)
    sent = service.users().messages().send(userId="me", body={"raw": _encode(message.as_bytes())}).execute(num_retries=0)
    if not sent.get("id"):
        raise PilotMailError("Gmail did not confirm the report send. Check Sent before any retry.")
    return sent["id"]


def _mark_read(reader: Any, writer: Any, config: dict, state_path: Path, *, start: int, end: int,
               message_id: str, attachment_id: str, subject: str, digest: str) -> None:
    from aol_gmail_sync.bridge.reader_contract import open_state_checks

    match = _get_daily_report(reader.service, message_id, start, end)
    if not match:
        raise PilotMailError("The staged source message no longer matches the exact vendor report.")
    item, gmail_headers = match
    if (item["subject"] != subject or item["attachment_id"] != attachment_id
            or hashlib.sha256(_decode(item["content"], MAX_SOURCE_BYTES)).hexdigest() != digest):
        raise PilotMailError("The mail attachment no longer matches the staged bytes.")
    with_state = open_state_checks(state_path)
    try:
        row = with_state.lookup_by_gmail_ids([message_id]).get(message_id)
    finally:
        with_state.close()
    original_id = _header(gmail_headers, "Message-ID").strip()
    if (row is None or row.status != "imported" or row.folder.casefold() != "inbox" or not original_id
            or row.message_id != original_id or _header(gmail_headers, "X-AOL-Gmail-Sync") != "true"
            or _header(gmail_headers, "X-AOL-Original-Folder").casefold() != row.folder.casefold()
            or _header(gmail_headers, "X-AOL-Original-UIDVALIDITY") != row.uidvalidity
            or _header(gmail_headers, "X-AOL-Original-UID") != str(row.uid)):
        raise PilotMailError("The exact Gmail message could not be matched to its authoritative AOL Inbox entry.")
    filename = item["filename"]
    with _aol_client(config, _aol_recipient(config)) as client:
        if client.select_folder("INBOX").uidvalidity != row.uidvalidity:
            raise PilotMailError("AOL reported a different Inbox UID namespace. Source flags were not changed.")
        raw, flags = client.fetch_message_with_flags(row.uid)
        message = BytesParser(policy=policy.default).parsebytes(raw)
        attachments = [part for part in message.walk() if not part.is_multipart() and part.get_filename() == filename]
        from_values = message.get_all("From", [])
        if ([str(value).strip() for value in message.get_all("Message-ID", [])] != [original_id]
                or [str(value) for value in message.get_all("Subject", [])] != [subject]
                or len(from_values) != 1 or not _has_one_address(str(from_values[0]), VENDOR) or len(attachments) != 1
                or hashlib.sha256(attachments[0].get_payload(decode=True) or b"").hexdigest() != digest):
            raise PilotMailError("AOL source email no longer matches the exact staged report.")
        if "\\Seen" not in flags:
            conn = client.conn
            # The bridge otherwise calls IMAP CLOSE on exit. After a writable
            # selection, logout must not expunge unrelated deleted messages.
            client._write_selected = True
            result, _ = conn.select("INBOX", readonly=False)
            _, uidvalidity = conn.response("UIDVALIDITY")
            if result != "OK" or uidvalidity != [row.uidvalidity.encode("ascii")]:
                raise PilotMailError("AOL write selection did not preserve the verified Inbox UID namespace.")
            result, _ = conn.uid("STORE", str(row.uid), "+FLAGS.SILENT", r"(\Seen)")
            if result != "OK" or "\\Seen" not in client.fetch_flags_many([row.uid]).get(row.uid, set()):
                raise PilotMailError("AOL read status could not be verified.")
    if "UNREAD" in writer.get_message_label_ids(message_id):
        writer.set_unread(message_id, False)
    if "UNREAD" in writer.get_message_label_ids(message_id):
        raise PilotMailError("Gmail read status could not be verified.")


def _run(operation: str, data: dict) -> Any:
    from aol_gmail_sync.bridge.gmail_api import CLEANUP_SCOPES, GmailImporter, token_has_scopes
    from aol_gmail_sync.bridge.reader_contract import open_gmail_read_access
    from aol_gmail_sync.shared.config import load_config, resolved_paths

    config = load_config()
    paths = resolved_paths(config)
    reader = open_gmail_read_access(paths["gmail_credentials"], paths["gmail_reader_token"])
    if operation == "find_daily_reports":
        return _find_daily_reports(reader.service, data["start"], data["end"])
    sender = _profile(reader.service)
    if operation == "find_delivery":
        return _find_delivery(reader.service, sender, _aol_recipient(config), data["delivery_key"])
    if operation == "find_aol_delivery":
        recipient = _aol_recipient(config)
        sent = _find_sent_delivery(reader.service, sender, recipient, data["delivery_key"])
        if sent is None:
            return False
        with _aol_client(config, recipient) as client:
            return _find_aol_delivery(client, sender, recipient, sent)
    if operation not in {"validate_delivery", "mark_read", "send_delivery"}:
        raise PilotMailError("Unknown Red Onion mail operation.")
    if not token_has_scopes(paths["gmail_token"], CLEANUP_SCOPES):
        raise PilotMailError("The existing Gmail bridge token lacks the authorized modify scope.")
    writer = GmailImporter(paths["gmail_credentials"], paths["gmail_token"], scopes=CLEANUP_SCOPES,
                           request_timeout_seconds=30, mutation_retries=0)
    if _profile(writer.service) != sender:
        raise PilotMailError("The Gmail reader and writer authorize different mailbox identities.")
    if operation == "mark_read":
        return _mark_read(reader, writer, config, paths["state"], **data)
    recipient = _aol_recipient(config)
    with _aol_client(config, recipient) as client:
        client.select_folder("INBOX")
    if operation == "validate_delivery":
        _find_delivery(writer.service, sender, recipient, "weekly-red-onion-pilot-authorization-check")
        return None
    return _send_delivery(writer.service, sender, recipient, **data)


if __name__ == "__main__":
    try:
        response = {"value": _run(sys.argv[1], json.load(sys.stdin))}
    except PilotMailError as exc:
        response = {"error": str(exc)}
    except Exception as exc:
        # Provider exceptions may contain request details or attachment bytes.
        response = {"error": f"The mail operation could not be verified ({type(exc).__name__})."}
    print(json.dumps(response))
