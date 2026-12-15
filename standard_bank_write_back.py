#!/usr/bin/env python3
"""Export new file notes for Standard Bank matters handed over since 6 October 2026.

With no MatterID or local handover option, scan FTP handovers from the monitoring
start date and export only FileNote RecordIDs that have not been delivered. An
explicit MatterID runs the original JSON lookup. The script reads LegalSuite
only; fields without a confirmed source remain empty.
"""

import argparse
import csv
import datetime as dt
import email.utils
import fcntl
import ftplib
import hashlib
import io
import json
import os
import re
import smtplib
import sqlite3
import sys
import tempfile
import time
import uuid
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from email.message import EmailMessage
from pathlib import Path
from urllib import error, parse, request
from zoneinfo import ZoneInfo

from env_config import load_env_file


LOCAL_TIMEZONE = ZoneInfo("Africa/Johannesburg")


def log_event(message: str, *, error: bool = False) -> None:
    """Write an immediately flushed, timestamped operational log entry."""
    timestamp = dt.datetime.now(LOCAL_TIMEZONE).isoformat(timespec="seconds")
    print(f"{timestamp} | pid={os.getpid()} | {message}", file=sys.stderr if error else sys.stdout,
          flush=True)


class SingleInstanceLock:
    """Prevent cron, systemd, and manual invocations from overlapping."""

    def __init__(self, path: Path) -> None:
        self.path = path
        self.handle = None

    def __enter__(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.handle = self.path.open("a+", encoding="utf-8")
        try:
            fcntl.flock(self.handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError as exc:
            self.handle.close()
            self.handle = None
            raise RuntimeError(f"Another Standard Bank write-back run holds lock {self.path}") from exc
        self.handle.seek(0)
        self.handle.truncate()
        self.handle.write(f"pid={os.getpid()} started={dt.datetime.now(LOCAL_TIMEZONE).isoformat()}\n")
        self.handle.flush()
        return self

    def __exit__(self, _exc_type, _exc, _traceback) -> None:
        if self.handle is not None:
            fcntl.flock(self.handle.fileno(), fcntl.LOCK_UN)
            self.handle.close()
            self.handle = None


DEFAULT_STAGES_FILE = Path(__file__).resolve().parent / "SBSA Panel L LegalSuite Stages.xlsx"
DEFAULT_MAPPINGS_FILE = Path(__file__).resolve().parent / "SD-E4 Message ID Mappings.xlsx"
DEFAULT_DOWNLOAD_DIR = Path(__file__).resolve().parent / "downloads_sbsa"
DEFAULT_CSV_DIR = Path(__file__).resolve().parent / "output_sbsa"
EXPORT_FORMAT_VERSION = 15
HANDOVER_MONITOR_START = dt.date(2026, 10, 6)
NOTE_STATE_FILENAME = "write_back_note_state.json"
FTP_WRITE_BACK_DIR = "/LSW TO APT/SBSA Panel Write Back Data"
FTP_STATE_BACKUP_DIR = "/LSW TO APT/SBSA Write Back Feedback Files/Automation State"
FTP_STATE_BACKUP_PREFIX = "standard_bank_write_back_state_"
FTP_STATE_BACKUP_RETENTION = 100
WRITE_BACK_REPORT_TO = (
    "helpdesk@iconis.co.za",
    "dev@iconis.co.za",
)
BANK_SUITE_CODE = "316"
CACS_SUPPLIER_HEADER = "CACS Supplier"
TEXT_FIELD_MAX_LENGTH = 40
BANK_ENVELOPE_HEADERS = (
    "suite", "lawRef", "messageID", "sender", "senderUser", "recipient", "date", "dateTime",
)
BANK_STAGE_FILENAME_OVERRIDES = {
    "MT321": "Defended_Matter",
}
BANK_STAGE_HEADER_OVERRIDES = {
    "MT321": (
        "CourtActionCasNo",
        "CourtActioncourtDate",
        "CourtActionamount",
        "DefendedDeclarationFiledDate",
        "DefendedPleaEnteredDate",
        "DefendedDeclarationReceived",
        "DefendedDeclarationReply",
        "DefendedNoticeOfBarIssued",
        "DefendedNoticeOfBarIssuedDate",
        "DefendedCounterClaimAmount",
        "DefendedTrialRequestDate",
        "DefendedPreTrialDate",
        "DefendedTrialDateSetDate",
        "DefendedTrialVerdictDate",
        "DefendedrescissionApplicationRec",
        "DefendedrescissionReason",
        "DefendedrescissionRecDate",
        "DefendedrescissionOpposedStatus",
        "DefendedopposingAffidavitIssued",
        "DefendedrescissionGranted",
        "Acccount Number",
    ),
}
API_BASE = "https://api.legalsuite.net"
SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RETRYABLE_STATUSES = {429, 500, 502, 503, 504}
LEGALSUITE_DATE_OFFSET = 36161
EXCEL_EPOCH = dt.datetime(1899, 12, 30)
ALLOWED_CLIENT_IDS = frozenset({
    "150307", "334695", "155128", "334565", "209250",
    "334568", "283850", "334567", "267742", "334569",
})
REQUIRED_MATTER_TYPE_ID = "4"
IGNORED_MAPPING_FIELDS = frozenset({
    ("MT335", "J"),  # Judgment Amount
    ("MT335", "L"),  # Additional Amount
    ("MT335", "M"),  # Additional Interest Rate
    ("MT351", "F"),  # Attached Goods Value
})
CLIENT_CODE_MAP = {
    "STA387": "150307", "DR387": "334695", "STD9": "155128", "DRR9": "334565",
    "STA482": "209250", "DR482": "334568", "STA822": "283850", "DR822": "334567",
    "STA614": "267742", "DR614": "334569",
}
HANDOVER_FILENAME = re.compile(r"^Standard_Bank_Panel_L_Handover_(\d{8})(_DR)?\.xlsx$", re.IGNORECASE)
PANEL_HANDOVER_DIR = "SBSA/Panel L/Handover_APT_LSW"
DEBT_REVIEW_HANDOVER_DIRS = (
    "SBSA/Debt Review/Debt_Review_Handover_APT_LWS",
    "SBSA/Debt Review/Debt_Review_ Handover_APT_LWS",
)
ENGLISH_MONTH_ABBR = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
MATTER_BATCH_SIZE = 100
_last_legalsuite_request_at: float | None = None
_shared_legalsuite_limiter: "SharedLegalSuiteLimiter | None" = None


@dataclass(frozen=True)
class HandoverSource:
    identity: str
    filename: str
    handover_date: dt.date
    kind: str
    remote_dir: str | None = None
    local_path: Path | None = None


@dataclass(frozen=True)
class HandoverAccount:
    row_number: int
    client_code: str
    client_id: str | None
    reference: str
    physical_city: str | None = None


def _cell_text(cell: ET.Element, shared_strings: list[str]) -> str:
    kind = cell.get("t")
    if kind == "inlineStr":
        return "".join(node.text or "" for node in cell.iter(f"{{{SPREADSHEET_NS}}}t"))
    value = cell.find(f"{{{SPREADSHEET_NS}}}v")
    if value is None or value.text is None:
        return ""
    return shared_strings[int(value.text)] if kind == "s" else value.text


def read_workbook_rows(workbook_path: Path, first_sheet_only: bool = False) -> list[tuple[int, dict[str, str]]]:
    """Read cell text from simple XLSX sheets without requiring openpyxl."""
    if not workbook_path.is_file():
        raise ValueError(f"Workbook not found: {workbook_path}")

    try:
        with zipfile.ZipFile(workbook_path) as workbook:
            shared_strings: list[str] = []
            if "xl/sharedStrings.xml" in workbook.namelist():
                root = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
                shared_strings = [
                    "".join(node.text or "" for node in item.iter(f"{{{SPREADSHEET_NS}}}t"))
                    for item in root.findall(f"{{{SPREADSHEET_NS}}}si")
                ]

            sheet_paths = sorted(
                name for name in workbook.namelist()
                if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")
            )
            if first_sheet_only:
                sheet_paths = sheet_paths[:1]
            rows: list[tuple[int, dict[str, str]]] = []
            for sheet_path in sheet_paths:
                sheet = ET.fromstring(workbook.read(sheet_path))
                for row in sheet.findall(f".//{{{SPREADSHEET_NS}}}sheetData/{{{SPREADSHEET_NS}}}row"):
                    cells = {
                        "".join(char for char in cell.get("r", "") if char.isalpha()):
                        _cell_text(cell, shared_strings).strip()
                        for cell in row.findall(f"{{{SPREADSHEET_NS}}}c")
                    }
                    rows.append((int(row.get("r", "0")), cells))
    except (zipfile.BadZipFile, ET.ParseError, IndexError, ValueError) as exc:
        raise ValueError(f"Could not read {workbook_path}: {exc}") from exc

    return rows


def load_stage_codes(workbook_path: Path) -> set[str]:
    """Read every nonempty Code cell below a Code header in the workbook."""
    codes: set[str] = set()
    code_column: str | None = None
    for _, cells in read_workbook_rows(workbook_path):
        if code_column is None:
            code_column = next(
                (column for column, value in cells.items() if value.casefold() == "code"),
                None,
            )
            continue
        code = cells.get(code_column, "").upper()
        if code:
            codes.add(code)

    if code_column is None:
        raise ValueError(f"No Code column found in {workbook_path}")
    if not codes:
        raise ValueError(f"The Code column has no stage codes in {workbook_path}")
    return codes


def _column_order(column: str) -> int:
    number = 0
    for character in column:
        number = number * 26 + ord(character) - ord("A") + 1
    return number


def load_message_mappings(workbook_path: Path) -> tuple[dict[str, dict], list[str]]:
    """Read the message name and ordered field labels for each numeric MT ID."""
    mappings: dict[str, dict] = {}
    warnings: list[str] = []
    for row_number, cells in read_workbook_rows(workbook_path):
        raw_id = cells.get("A", "")
        description = cells.get("B", "")
        if not raw_id.isdecimal() or not description:
            continue
        mt_id = f"MT{int(raw_id)}"
        # Row 50 in the supplied workbook duplicates MT349, while the stages
        # workbook names Writ Requested as MT350. Keep the source visible.
        if mt_id == "MT349" and description.casefold() == "writ requested date":
            mt_id = "MT350"
            warnings.append(
                f"Row {row_number}: Writ Requested Date is MT349 in the mapping "
                "workbook; using MT350 from the stages workbook."
            )
        if mt_id in mappings:
            raise ValueError(f"Duplicate message mapping for {mt_id} in {workbook_path}")
        fields = [
            {"column": column, "name": name}
            for column, name in sorted(cells.items(), key=lambda item: _column_order(item[0]))
            if _column_order(column) > 2 and name
        ]
        mappings[mt_id] = {
            "file_description": description,
            "source_row": row_number,
            "fields": fields,
        }
    if not mappings:
        raise ValueError(f"No MT message mappings found in {workbook_path}")
    return mappings, warnings


def _request_interval() -> float:
    raw = os.getenv("LEGALSUITE_REQUEST_INTERVAL_SECONDS", "0").strip()
    try:
        interval = float(raw or "0")
    except ValueError as exc:
        raise ValueError("LEGALSUITE_REQUEST_INTERVAL_SECONDS must be a number") from exc
    if interval < 0:
        raise ValueError("LEGALSUITE_REQUEST_INTERVAL_SECONDS cannot be negative")
    return interval


def _positive_int_setting(name: str, default: int) -> int:
    raw = os.getenv(name, str(default)).strip()
    try:
        value = int(raw)
    except ValueError as exc:
        raise ValueError(f"{name} must be a whole number") from exc
    if value < 1:
        raise ValueError(f"{name} must be greater than zero")
    return value


def _nonnegative_float_setting(name: str, default: float, minimum: float = 0.0) -> float:
    raw = os.getenv(name, str(default)).strip()
    try:
        value = float(raw)
    except ValueError as exc:
        raise ValueError(f"{name} must be a number") from exc
    if value < minimum:
        raise ValueError(f"{name} must be at least {minimum:g}")
    return value


class SharedLegalSuiteLimiter:
    """Coordinate LegalSuite quotas with other processes through SQLite."""

    def __init__(self, database_path: str, max_concurrent: int, max_per_minute: int,
                 max_per_day: int, window_seconds: float, safety_seconds: float,
                 timezone_name: str) -> None:
        self.database_path = database_path
        self.max_concurrent = max_concurrent
        self.max_per_minute = max_per_minute
        self.max_per_day = max_per_day
        self.window_seconds = max(1.0, window_seconds)
        self.safety_seconds = max(0.0, safety_seconds)
        try:
            self.timezone = ZoneInfo(timezone_name)
        except Exception as exc:
            raise ValueError(f"LEGALSUITE_LIMIT_TIMEZONE is invalid: {timezone_name}") from exc
        self._initialize()

    def acquire(self, endpoint: str) -> str:
        token = f"{os.getpid()}-{uuid.uuid4().hex}"
        while True:
            now = time.time()
            wait_seconds = 0.0
            with self._connect() as connection:
                connection.execute("BEGIN IMMEDIATE")
                connection.execute(
                    "DELETE FROM active_requests WHERE acquired_at < ?",
                    (now - 300.0,),
                )
                day_start, next_day = self._day_bounds(now)
                connection.execute("DELETE FROM request_history WHERE started_at < ?", (day_start,))
                active_count = connection.execute(
                    "SELECT COUNT(*) FROM active_requests"
                ).fetchone()[0]
                minute_count, oldest_minute = connection.execute(
                    "SELECT COUNT(*), MIN(started_at) FROM request_history WHERE started_at > ?",
                    (now - self.window_seconds,),
                ).fetchone()
                daily_count = connection.execute(
                    "SELECT COUNT(*) FROM request_history WHERE started_at >= ?",
                    (day_start,),
                ).fetchone()[0]

                if daily_count >= self.max_per_day:
                    wait_seconds = max(0.25, next_day - now + self.safety_seconds)
                elif minute_count >= self.max_per_minute:
                    wait_seconds = max(
                        0.25,
                        float(oldest_minute) + self.window_seconds - now + self.safety_seconds,
                    )
                elif active_count >= self.max_concurrent:
                    wait_seconds = 0.25
                else:
                    connection.execute(
                        "INSERT INTO active_requests(token, acquired_at, pid, endpoint) VALUES (?, ?, ?, ?)",
                        (token, now, os.getpid(), endpoint),
                    )
                    connection.execute(
                        "INSERT INTO request_history(started_at, pid, endpoint) VALUES (?, ?, ?)",
                        (now, os.getpid(), endpoint),
                    )
                    connection.commit()
                    return token
                connection.commit()
            time.sleep(min(wait_seconds, 60.0))

    def release(self, token: str) -> None:
        with self._connect() as connection:
            connection.execute("DELETE FROM active_requests WHERE token = ?", (token,))
            connection.commit()

    def _initialize(self) -> None:
        Path(self.database_path).expanduser().resolve().parent.mkdir(parents=True, exist_ok=True)
        with self._connect() as connection:
            connection.execute("PRAGMA journal_mode=WAL")
            connection.execute(
                "CREATE TABLE IF NOT EXISTS active_requests ("
                "token TEXT PRIMARY KEY, acquired_at REAL NOT NULL, pid INTEGER NOT NULL, endpoint TEXT NOT NULL)"
            )
            connection.execute(
                "CREATE TABLE IF NOT EXISTS request_history ("
                "id INTEGER PRIMARY KEY AUTOINCREMENT, started_at REAL NOT NULL, "
                "pid INTEGER NOT NULL, endpoint TEXT NOT NULL)"
            )
            connection.execute(
                "CREATE INDEX IF NOT EXISTS request_history_started_at_idx ON request_history(started_at)"
            )
            connection.commit()

    def _connect(self) -> sqlite3.Connection:
        return sqlite3.connect(self.database_path, timeout=30.0)

    def _day_bounds(self, timestamp: float) -> tuple[float, float]:
        local_now = dt.datetime.fromtimestamp(timestamp, self.timezone)
        day_start = dt.datetime.combine(local_now.date(), dt.time.min, tzinfo=self.timezone)
        next_day = dt.datetime.combine(
            local_now.date() + dt.timedelta(days=1), dt.time.min, tzinfo=self.timezone
        )
        return day_start.timestamp(), next_day.timestamp()


def _get_shared_legalsuite_limiter() -> SharedLegalSuiteLimiter:
    global _shared_legalsuite_limiter
    if _shared_legalsuite_limiter is None:
        database_path = os.getenv(
            "LEGALSUITE_LIMITER_DB", "/tmp/legalsuite_api_limiter.sqlite"
        ).strip()
        if not database_path:
            raise ValueError("LEGALSUITE_LIMITER_DB cannot be blank")
        _shared_legalsuite_limiter = SharedLegalSuiteLimiter(
            database_path=database_path,
            max_concurrent=_positive_int_setting("LEGALSUITE_MAX_CONCURRENT_REQUESTS", 2),
            max_per_minute=_positive_int_setting("LEGALSUITE_MAX_REQUESTS_PER_MINUTE", 45),
            max_per_day=_positive_int_setting("LEGALSUITE_MAX_REQUESTS_PER_DAY", 9000),
            window_seconds=_nonnegative_float_setting(
                "LEGALSUITE_RATE_WINDOW_SECONDS", 60.0, minimum=1.0
            ),
            safety_seconds=_nonnegative_float_setting(
                "LEGALSUITE_RATE_SAFETY_SECONDS", 1.0
            ),
            timezone_name=os.getenv(
                "LEGALSUITE_LIMIT_TIMEZONE", "Africa/Johannesburg"
            ).strip(),
        )
    return _shared_legalsuite_limiter


def _pace_legalsuite_request() -> None:
    global _last_legalsuite_request_at
    interval = _request_interval()
    now = time.monotonic()
    if interval and _last_legalsuite_request_at is not None:
        remaining = interval - (now - _last_legalsuite_request_at)
        if remaining > 0:
            time.sleep(remaining)
    _last_legalsuite_request_at = time.monotonic()


def _retry_after_seconds(exc: error.HTTPError, now: dt.datetime | None = None) -> float | None:
    value = exc.headers.get("Retry-After") if exc.headers is not None else None
    if not value:
        return None
    value = value.strip()
    if value.isdecimal():
        return min(float(value), 300.0)
    try:
        retry_at = email.utils.parsedate_to_datetime(value)
        if retry_at.tzinfo is None:
            retry_at = retry_at.replace(tzinfo=dt.timezone.utc)
        current = now or dt.datetime.now(dt.timezone.utc)
        return min(max((retry_at - current).total_seconds(), 0.0), 300.0)
    except (TypeError, ValueError, OverflowError):
        return None


def _fetch_records_form(table: str, form_items: list[tuple[str, str]], api_key: str,
                        timeout: int = 30) -> list[dict]:
    form = parse.urlencode(form_items).encode("utf-8")
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/x-www-form-urlencoded",
    }
    api_request = request.Request(f"{API_BASE}/{table}/get", data=form, headers=headers, method="POST")

    for attempt in range(3):
        delay = None
        try:
            _pace_legalsuite_request()
            limiter = _get_shared_legalsuite_limiter()
            permit = limiter.acquire(f"/{table}/get")
            try:
                with request.urlopen(api_request, timeout=timeout) as response:
                    payload = json.load(response)
            finally:
                limiter.release(permit)
            break
        except error.HTTPError as exc:
            if exc.code not in RETRYABLE_STATUSES or attempt == 2:
                raise RuntimeError(f"LegalSuite returned HTTP {exc.code}") from exc
            delay = _retry_after_seconds(exc) if exc.code == 429 else None
        except (error.URLError, TimeoutError) as exc:
            if attempt == 2:
                raise RuntimeError(f"Could not reach LegalSuite: {exc}") from exc
        if attempt < 2:
            time.sleep(delay if delay is not None else 2 * (attempt + 1))

    if not isinstance(payload, dict):
        raise ValueError("LegalSuite returned an unexpected response")
    if payload.get("errors"):
        raise ValueError(f"LegalSuite reported an error: {payload['errors']}")
    notes = payload.get("data")
    if not isinstance(notes, list) or any(not isinstance(note, dict) for note in notes):
        raise ValueError(f"LegalSuite response does not contain a {table} list")
    return notes


def _fetch_records(table: str, where: str | list[str], api_key: str, timeout: int = 30) -> list[dict]:
    clauses = [where] if isinstance(where, str) else where
    return _fetch_records_form(table, [("where[]", clause) for clause in clauses], api_key, timeout)


def _fetch_records_wherein(table: str, field: str, values: list[str], api_key: str,
                            timeout: int = 30) -> list[dict]:
    if not values:
        return []
    form_items = [("wherein[]", field), *(("wherein[]", value) for value in values)]
    return _fetch_records_form(table, form_items, api_key, timeout)


def fetch_filenotes(matter_id: str, api_key: str, timeout: int = 30) -> list[dict]:
    return _fetch_records("filenote", f"FileNote.MatterID,=,{matter_id}", api_key, timeout)


def fetch_matter(matter_id: str, api_key: str, timeout: int = 30) -> dict:
    matters = _fetch_records("matter", f"Matter.RecordID,=,{matter_id}", api_key, timeout)
    matches = [matter for matter in matters if str(matter.get("recordid")) == matter_id]
    if len(matches) != 1:
        raise ValueError(f"Expected one matter with RecordID {matter_id}; found {len(matches)}")
    return matches[0]


def fetch_matters_by_reference(client_id: str, reference: str, api_key: str, timeout: int = 30) -> list[dict]:
    matters = _fetch_records(
        "matter",
        [f"Matter.ClientID,=,{client_id}", f"Matter.TheirRef,=,{reference}"],
        api_key,
        timeout,
    )
    return [
        matter for matter in matters
        if str(matter.get("clientid") or "").strip() == client_id
        and normalize_reference(matter.get("theirref")) == reference
    ]


def _chunks(values: list[str], size: int = MATTER_BATCH_SIZE):
    for start in range(0, len(values), size):
        yield values[start:start + size]


def fetch_matters_by_references(accounts: list[HandoverAccount], api_key: str,
                                timeout: int = 30) -> dict[tuple[str, str], list[dict]]:
    """Batch matter reads, retaining the original ClientID + TheirRef matching rule."""
    references = sorted({account.reference for account in accounts
                         if account.client_id is not None and account.reference})
    index: dict[tuple[str, str], list[dict]] = {}
    for batch in _chunks(references):
        matters = _fetch_records_wherein("matter", "Matter.TheirRef", batch, api_key, timeout)
        for matter in matters:
            key = (
                str(matter.get("clientid") or "").strip(),
                normalize_reference(matter.get("theirref")),
            )
            if key[0] and key[1]:
                index.setdefault(key, []).append(matter)
    return index


def fetch_matters_by_ids(matter_ids: list[str], api_key: str,
                         timeout: int = 30) -> dict[str, dict]:
    """Batch exact RecordID reads and reject duplicate records."""
    result: dict[str, dict] = {}
    for batch in _chunks(sorted(set(matter_ids), key=int)):
        matters = _fetch_records_wherein("matter", "Matter.RecordID", batch, api_key, timeout)
        for matter in matters:
            matter_id = str(matter.get("recordid") or "").strip()
            if matter_id not in batch:
                continue
            if matter_id in result:
                raise ValueError(f"Expected one matter with RecordID {matter_id}; found multiple")
            result[matter_id] = matter
    missing = sorted(set(matter_ids) - result.keys(), key=int)
    if missing:
        raise ValueError(f"Expected matters with RecordIDs {', '.join(missing)}; not found")
    return result


def fetch_debtor_party(matter_id: str, api_key: str, timeout: int = 30) -> dict | None:
    """Find the single debtor linked to a matter, then read its party details."""
    links = _fetch_records(
        "matparty",
        [f"MatParty.MatterID,=,{matter_id}", "MatParty.RoleID,=,103"],
        api_key, timeout,
    )
    party_ids = {
        str(link.get("partyid") or "").strip()
        for link in links
        if str(link.get("matterid") or "").strip() == matter_id
        and str(link.get("roleid") or "").strip() == "103"
        and str(link.get("partyid") or "").strip().isdecimal()
    }
    if len(party_ids) != 1:
        print(f"Matter {matter_id}: expected one debtor PartyID from MatParty role 103; found {len(party_ids)}",
              file=sys.stderr)
        return None
    party_id = party_ids.pop()
    parties = _fetch_records("party", f"Party.RecordID,=,{party_id}", api_key, timeout)
    parties = [party for party in parties if str(party.get("recordid") or "").strip() == party_id]
    if len(parties) != 1:
        print(f"Matter {matter_id}: expected one Party record; found {len(parties)}", file=sys.stderr)
        return None
    languages = _fetch_records(
        "parlang",
        [f"ParLang.PartyID,=,{party_id}", "ParLang.LanguageID,=,1"],
        api_key, timeout,
    )
    languages = [row for row in languages if str(row.get("partyid") or "").strip() == party_id
                 and str(row.get("languageid") or "").strip() == "1"]
    if len(languages) != 1:
        print(f"Matter {matter_id}: expected one English ParLang record; found {len(languages)}",
              file=sys.stderr)
    return {"party": parties[0], "parlang": languages[0] if len(languages) == 1 else {}}


def matter_eligibility_reasons(matter: dict) -> list[str]:
    """Apply the Standard Bank matter predicate before requesting file notes."""
    reasons: list[str] = []
    if "archivestatus" not in matter:
        reasons.append("Matter.ArchiveStatus was not returned")
    elif matter["archivestatus"] is not None and str(matter["archivestatus"]).strip() != "0":
        reasons.append(f"Matter.ArchiveStatus must be 0 or NULL (got {matter['archivestatus']!r})")

    client_id = str(matter.get("clientid") or "").strip()
    if client_id not in ALLOWED_CLIENT_IDS:
        reasons.append(f"Matter.ClientID is not in the allowed list (got {client_id or 'missing'})")

    matter_type_id = str(matter.get("mattertypeid") or "").strip()
    if matter_type_id != REQUIRED_MATTER_TYPE_ID:
        reasons.append(f"Matter.MatterTypeID must be 4 (got {matter_type_id or 'missing'})")
    return reasons


def matching_filenotes(notes: list[dict], matter_id: str, stage_codes: set[str]) -> list[dict]:
    return [
        note for note in notes
        if str(note.get("matterid", "")).strip() == matter_id
        and str(note.get("stagecode") or "").strip().upper() in stage_codes
    ]


def _note_date(note: dict) -> dt.date | None:
    date_text = str(note.get("formatteddate") or "").strip()
    if date_text:
        try:
            return dt.datetime.strptime(date_text, "%d %b %Y").date()
        except ValueError:
            pass
    for key in ("formatteddatetime", "datetime"):
        timestamp_text = str(note.get(key) or "").strip()
        for pattern in ("%d %b %Y %H:%M:%S", "%d %b %Y %H:%M"):
            try:
                return dt.datetime.strptime(timestamp_text, pattern).date()
            except ValueError:
                pass
    raw_date = str(note.get("date") or "").strip()
    if raw_date.isdecimal() and int(raw_date) > LEGALSUITE_DATE_OFFSET:
        return (EXCEL_EPOCH + dt.timedelta(days=int(raw_date) - LEGALSUITE_DATE_OFFSET)).date()
    return None


def _note_datetime(note: dict) -> dt.datetime | None:
    for key in ("formatteddatetime", "datetime"):
        value = str(note.get(key) or "").strip()
        for date_format in ("%d %b %Y %H:%M:%S", "%d %b %Y %H:%M"):
            try:
                return dt.datetime.strptime(value, date_format)
            except ValueError:
                pass
    date_value = _note_date(note)
    time_text = str(note.get("formattedtime") or "").strip()
    if date_value and time_text:
        try:
            return dt.datetime.combine(date_value, dt.time.fromisoformat(time_text))
        except ValueError:
            pass
    raw_time = str(note.get("time") or "").strip()
    if date_value and raw_time.isdecimal() and int(raw_time) > 0:
        seconds = int(raw_time) // 100  # LegalSuite stores centiseconds after midnight.
        if 0 <= seconds < 86400:
            return dt.datetime.combine(date_value, dt.time()) + dt.timedelta(seconds=seconds)
    return None


def _first_party_value(party: dict, parlang: dict, key: str, prefer_parlang: bool = False) -> tuple[object, str | None]:
    candidates = (("ParLang", parlang), ("Party", party)) if prefer_parlang else (("Party", party), ("ParLang", parlang))
    for table, record in candidates:
        value = record.get(key)
        if value is not None and str(value).strip():
            return value, f"{table}.{key}"
    return None, None


def _mt397_debtor_field(field: dict, debtor_party: dict | None,
                        handover_city: str | None) -> tuple[object, str | None]:
    expected = {
        "C": "party type", "D": "id no.", "E": "party name", "F": "address line 1",
        "G": "address line 2", "H": "address line 3", "I": "city", "J": "postal code",
    }
    column = field["column"]
    if field["name"].strip().casefold() != expected.get(column):
        return None, None
    if column == "I":
        return (handover_city, "Handover.Town/City") if handover_city else (None, None)
    if debtor_party is None:
        return None, None
    party, parlang = debtor_party["party"], debtor_party["parlang"]
    if column == "C":
        return _first_party_value(party, parlang, "partytypeid")
    if column == "D":
        return _first_party_value(party, parlang, "identitynumber")
    if column == "E":
        value, source = _first_party_value(party, parlang, "name")
        if value is not None:
            return value, source
        return _first_party_value(party, parlang, "fullname", prefer_parlang=True)
    address_line = {"F": 1, "G": 2, "H": 3}.get(column)
    if address_line is not None:
        return _first_party_value(party, parlang, f"physicalline{address_line}", prefer_parlang=True)
    if column == "J":
        return _first_party_value(party, parlang, "postalcode", prefer_parlang=True)
    return None, None


def _field_value(field: dict, mt_id: str, matter: dict, note: dict,
                 note_date: dt.date | None, timestamp: dt.datetime | None,
                 debtor_party: dict | None = None,
                 handover_city: str | None = None) -> tuple[object, str | None]:
    if mt_id == "MT397" and field["column"] in {"C", "D", "E", "F", "G", "H", "I", "J"}:
        return _mt397_debtor_field(field, debtor_party, handover_city)
    if mt_id == "MT327":
        expected = {
            "E": "summons address line 1",
            "F": "summons address line 2",
            "G": "summons address line 3",
        }
        column = field["column"]
        if field["name"].strip().casefold() == expected.get(column) and debtor_party is not None:
            party, parlang = debtor_party["party"], debtor_party["parlang"]
            address_line = {"E": 1, "F": 2, "G": 3}[column]
            return _first_party_value(
                party, parlang, f"physicalline{address_line}", prefer_parlang=True
            )
    name = field["name"].strip().casefold()
    if mt_id == "MT303" and field["column"] == "F" and name == "ptptype":
        return "L", "Standard Bank business rule"
    if mt_id == "MT334" and field["column"] == "H" and name == "court name / place":
        for key, source in (
            ("magcourtheldat", "Matter.MagCourtHeldAt"),
            ("magcourtdistrict", "Matter.MagCourtDistrict"),
        ):
            value = matter.get(key)
            if value is not None and str(value).strip():
                return str(value).strip(), source
        return None, None
    if mt_id == "MT329" and (
        (field["column"] == "E" and name == "description 1")
        or (field["column"] == "F" and name == "description2")
    ):
        value = note.get("description")
        return (value, "FileNote.Description") if value else (None, None)
    if mt_id == "MT421" and (
        (field["column"] == "G" and name == "pla comment 1")
        or (field["column"] == "H" and name == "pla comment 2")
    ):
        value = note.get("description")
        return (value, "FileNote.Description") if value else (None, None)
    if name == "date":
        return (note_date.strftime("%Y%m%d"), "FileNote.Date") if note_date else (None, None)
    if name == "datetime":
        return (timestamp.strftime("%Y%m%d%H%M%S"), "FileNote.Date/Time") if timestamp else (None, None)
    if name == "account number":
        value = normalize_reference(matter.get("theirref"))
        return (value, "Matter.TheirRef") if value else (None, None)
    if name == "case number":
        value = matter.get("casenumber")
        return (value, "Matter.CaseNumber") if value else (None, None)
    if name == "text":
        value = note.get("description")
        if value is not None:
            value = str(value).strip()
            if mt_id == "MT355":
                value = re.sub(r"\s+", " ", value)
            value = value[:TEXT_FIELD_MAX_LENGTH]
        return (value, "FileNote.Description") if value else (None, None)
    return None, None


def add_message_data(note: dict, matter: dict, mappings: dict[str, dict],
                     debtor_party: dict | None = None, handover_city: str | None = None) -> dict:
    mt_id = str(note.get("stagecode") or "").strip().upper()
    mapping = mappings.get(mt_id)
    note_date = _note_date(note)
    timestamp = _note_datetime(note)
    fields = []
    if mapping:
        for field in mapping["fields"]:
            if (mt_id, field["column"]) in IGNORED_MAPPING_FIELDS:
                continue
            value, source = _field_value(field, mt_id, matter, note, note_date, timestamp,
                                         debtor_party, handover_city)
            fields.append({**field, "value": value, "source": source})
    message_data = {
        "mt_id": mt_id,
        "mapping_status": "mapped" if mapping else "not_in_mapping_workbook",
        "mapping_row": mapping["source_row"] if mapping else None,
        "file_description": mapping["file_description"] if mapping else note.get("description"),
        "file_description_source": "message mapping workbook" if mapping else "FileNote.Description",
        "file_note_description": note.get("description"),
        "date": note_date.strftime("%Y%m%d") if note_date else None,
        "datetime": timestamp.strftime("%Y%m%d%H%M%S") if timestamp else None,
        "account_number": matter.get("theirref") or None,
        "fields": fields,
        "unresolved_fields": [
            {"column": field["column"], "name": field["name"], "reason": "No confirmed LegalSuite source or value"}
            for field in fields if field["value"] is None
        ],
    }
    return {**note, "message_data": message_data}


def normalize_reference(value: object) -> str:
    text = str(value or "").strip()
    return text[1:].strip() if text.startswith("'") else text


def _normal_header(value: str) -> str:
    return "".join(character for character in value.casefold() if character.isalnum())


def read_handover_accounts(path: Path) -> list[HandoverAccount]:
    rows = read_workbook_rows(path, first_sheet_only=True)
    header_index = next(
        (index for index, (_, cells) in enumerate(rows[:10])
         if {"clientcode", "reference"}.issubset({_normal_header(value) for value in cells.values()})),
        None,
    )
    if header_index is None:
        raise ValueError(f"Client Code and Reference headers not found in {path}")
    headers = {
        _normal_header(value): column
        for column, value in rows[header_index][1].items()
    }
    physical_city_column = next(
        (column for column, value in sorted(rows[header_index][1].items(),
                                            key=lambda item: _column_order(item[0]))
         if _normal_header(value) == "towncity"),
        None,
    )
    accounts: list[HandoverAccount] = []
    seen: set[tuple[str, str]] = set()
    for row_number, cells in rows[header_index + 1:]:
        client_code = cells.get(headers["clientcode"], "").strip().upper()
        reference = normalize_reference(cells.get(headers["reference"], ""))
        if not client_code and not reference:
            continue
        key = (client_code, reference)
        if key in seen:
            continue
        seen.add(key)
        city = cells.get(physical_city_column, "").strip() if physical_city_column else ""
        accounts.append(HandoverAccount(row_number, client_code, CLIENT_CODE_MAP.get(client_code),
                                        reference, city or None))
    return accounts


def _matter_instructed_date(matter: dict) -> dt.date | None:
    formatted = str(matter.get("formatteddateinstructed") or "").strip()
    for pattern in ("%d %b %Y", "%d %B %Y"):
        try:
            return dt.datetime.strptime(formatted, pattern).date()
        except ValueError:
            pass
    raw = str(matter.get("dateinstructed") or "").strip()
    if raw.isdecimal() and int(raw) > LEGALSUITE_DATE_OFFSET:
        return (EXCEL_EPOCH + dt.timedelta(days=int(raw) - LEGALSUITE_DATE_OFFSET)).date()
    return None


def _is_new_handover_matter(matter: dict, handover_date: dt.date) -> bool:
    marker = f"Imported from handover file on {handover_date.strftime('%d %B %Y')}"
    return (
        _matter_instructed_date(matter) == handover_date
        and str(matter.get("internalcomment") or "").strip().casefold().startswith(marker.casefold())
    )


def _month_to_scan(value: str, today: dt.date | None = None) -> tuple[int, int]:
    today = today or dt.datetime.now(ZoneInfo("Africa/Johannesburg")).date()
    if value == "current":
        return today.year, today.month
    if value == "previous":
        last_month = dt.date(today.year, today.month, 1) - dt.timedelta(days=1)
        return last_month.year, last_month.month
    if not re.fullmatch(r"\d{4}-\d{2}", value):
        raise ValueError("--month must be previous, current, or YYYY-MM")
    year, month = (int(part) for part in value.split("-"))
    dt.date(year, month, 1)  # Validate the month.
    return year, month


def _source_from_name(filename: str, kind: str, identity: str, remote_dir: str | None = None,
                      local_path: Path | None = None) -> HandoverSource | None:
    match = HANDOVER_FILENAME.fullmatch(filename)
    if not match or (match.group(2) is not None) != (kind == "debt_review"):
        return None
    try:
        handover_date = dt.datetime.strptime(match.group(1), "%Y%m%d").date()
    except ValueError:
        return None
    return HandoverSource(identity, filename, handover_date, kind, remote_dir, local_path)


def _ftp_names(ftp: ftplib.FTP, remote_dir: str) -> list[str]:
    try:
        listing = ftp.nlst(remote_dir)
    except ftplib.error_perm:
        original_dir = ftp.pwd()
        try:
            ftp.cwd(remote_dir)
        except ftplib.error_perm:
            return []
        try:
            try:
                listing = ftp.nlst()
            except ftplib.error_perm:
                return []
        finally:
            ftp.cwd(original_dir)
    return [item.rsplit("/", 1)[-1] for item in listing]


def connect_ftp(timeout: int) -> ftplib.FTP:
    ftp = ftplib.FTP(os.environ["FTP_HOST"], timeout=timeout)
    ftp.login(os.environ["FTP_USER"], os.environ["FTP_PASS"])
    ftp.set_pasv(True)
    return ftp


def discover_ftp_handover_sources(ftp: ftplib.FTP, year: int, month: int) -> list[HandoverSource]:
    panel_dir = f"{PANEL_HANDOVER_DIR}/{ENGLISH_MONTH_ABBR[month - 1]} {year}"
    locations = [(panel_dir, "panel_l")]
    locations.extend((directory, "debt_review") for directory in DEBT_REVIEW_HANDOVER_DIRS)
    sources: list[HandoverSource] = []
    seen: set[tuple[str, str]] = set()
    for remote_dir, kind in locations:
        for filename in _ftp_names(ftp, remote_dir):
            source = _source_from_name(filename, kind, f"ftp:{remote_dir}/{filename}", remote_dir)
            if source is None or (source.handover_date.year, source.handover_date.month) != (year, month):
                continue
            key = (kind, filename.casefold())
            if key not in seen:
                seen.add(key)
                sources.append(source)
    return sorted(sources, key=lambda source: (source.handover_date, source.kind, source.filename))


def discover_ftp_handover_sources_since(ftp: ftplib.FTP, start: dt.date,
                                        end: dt.date) -> list[HandoverSource]:
    """Discover every handover dated in the inclusive monitoring window."""
    if end < start:
        return []
    sources: dict[str, HandoverSource] = {}
    cursor = dt.date(start.year, start.month, 1)
    end_month = dt.date(end.year, end.month, 1)
    while cursor <= end_month:
        for source in discover_ftp_handover_sources(ftp, cursor.year, cursor.month):
            if start <= source.handover_date <= end:
                sources[source.identity] = source
        cursor = (cursor.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
    return sorted(sources.values(), key=lambda source: (source.handover_date, source.kind, source.filename))


def local_handover_sources(paths: list[Path]) -> list[HandoverSource]:
    sources: list[HandoverSource] = []
    for path in paths:
        path = path.resolve()
        if not path.is_file():
            raise ValueError(f"Handover workbook not found: {path}")
        kind = "debt_review" if path.stem.upper().endswith("_DR") else "panel_l"
        source = _source_from_name(path.name, kind, f"local:{path}", local_path=path)
        if source is None:
            raise ValueError(f"Unrecognized handover filename: {path.name}")
        sources.append(source)
    return sorted(sources, key=lambda source: (source.handover_date, source.kind, source.filename))


def newest_sources(sources: list[HandoverSource]) -> list[HandoverSource]:
    latest_by_kind = {
        kind: max(source.handover_date for source in sources if source.kind == kind)
        for kind in {source.kind for source in sources}
    }
    return [source for source in sources if source.handover_date == latest_by_kind[source.kind]]


def download_handover_source(ftp: ftplib.FTP | None, source: HandoverSource, download_dir: Path) -> Path:
    if source.local_path is not None:
        return source.local_path
    if ftp is None or source.remote_dir is None:
        raise ValueError("FTP connection is required for a remote handover file")
    destination = download_dir / source.remote_dir / source.filename
    destination.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(dir=destination.parent, prefix=f".{source.filename}.", delete=False) as handle:
            temporary_path = Path(handle.name)
            ftp.retrbinary(f"RETR {source.remote_dir}/{source.filename}", handle.write)
        os.replace(temporary_path, destination)
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)
    return destination


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _stage_headers(mt_id: str, mappings: dict[str, dict]) -> list[str]:
    """Return the Standard Bank envelope and ordered MT-specific fields."""
    mapping = mappings.get(mt_id)
    if mapping is None:
        return [*BANK_ENVELOPE_HEADERS, "Account Number", CACS_SUPPLIER_HEADER]
    fields = [
        field for field in mapping["fields"]
        if field["column"] not in {"C", "D"}
        and (mt_id, field["column"]) not in IGNORED_MAPPING_FIELDS
    ]
    override = BANK_STAGE_HEADER_OVERRIDES.get(mt_id)
    if override is not None:
        if len(override) != len(fields):
            raise ValueError(
                f"{mt_id} bank header template has {len(override)} fields; "
                f"the mapping workbook requires {len(fields)}"
            )
        return [*BANK_ENVELOPE_HEADERS, *override, CACS_SUPPLIER_HEADER]
    names = [field["name"] for field in fields]
    duplicates = {name for name in names if names.count(name) > 1}
    headers = list(BANK_ENVELOPE_HEADERS)
    for field in fields:
        name = field["name"]
        headers.append("{} [{}]".format(name, field["column"]) if name in duplicates else name)
    headers.append(CACS_SUPPLIER_HEADER)
    return headers

def _stage_row(note: dict, mappings: dict[str, dict]) -> dict[str, object]:
    message = note["message_data"]
    mt_id = message["mt_id"]
    headers = _stage_headers(mt_id, mappings)
    envelope = [BANK_SUITE_CODE, "", mt_id.removeprefix("MT"), "", "", "",
                message["date"], message["datetime"]]
    if mt_id not in mappings:
        values = [message["account_number"], ""]
    else:
        values = [
            field["value"] for field in message["fields"]
            if field["column"] not in {"C", "D"}
        ]
        values.append("")
    return dict(zip(headers, [*envelope, *values]))


def _safe_csv_value(value: object) -> object:
    if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def write_csv(path: Path, rows: list[dict[str, object]], headers: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w", newline="", encoding="utf-8", dir=path.parent,
            prefix=f".{path.name}.", delete=False,
        ) as handle:
            temporary_path = Path(handle.name)
            writer = csv.DictWriter(handle, fieldnames=headers, extrasaction="ignore")
            writer.writeheader()
            for row in rows:
                writer.writerow({key: _safe_csv_value(value) for key, value in row.items()})
        os.replace(temporary_path, path)
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def timestamped_csv_name(mt_id: str, mappings: dict[str, dict], generated_at: dt.datetime) -> str:
    """Build the bank filename using numeric MT ID, description, date, and time."""
    if re.fullmatch(r"MT\d+", mt_id) is None:
        raise ValueError(f"Invalid MT ID for FTP folder: {mt_id!r}")
    mapping = mappings.get(mt_id)
    description = BANK_STAGE_FILENAME_OVERRIDES.get(mt_id)
    if description is None:
        description = re.sub(r"[^A-Za-z0-9]+", "_", str(
            mapping["file_description"] if mapping else "Write_Back"
        )).strip("_") or "Write_Back"
    return f"{mt_id.removeprefix('MT')}_{description}_{generated_at.strftime('%Y%m%d_%H%M%S')}.csv"


def ensure_ftp_directory(ftp: ftplib.FTP, remote_dir: str) -> None:
    """Create a nested FTP directory when needed, preserving the current directory."""
    normalized = remote_dir.strip().replace("\\", "/")
    if not normalized or normalized == ".":
        return

    original_dir = ftp.pwd()
    try:
        if normalized.startswith("/"):
            ftp.cwd("/")
        for part in (part for part in normalized.split("/") if part and part != "."):
            try:
                ftp.cwd(part)
            except ftplib.error_perm:
                ftp.mkd(part)
                ftp.cwd(part)
    finally:
        ftp.cwd(original_dir)


def upload_csv_to_ftp(ftp: ftplib.FTP, local_path: Path,
                      remote_base_dir: str, mt_id: str) -> str:
    """Upload a CSV atomically into its MT ID directory and return its remote path."""
    if re.fullmatch(r"MT\d+", mt_id) is None:
        raise ValueError(f"Invalid MT ID for FTP folder: {mt_id!r}")
    stage_folder = mt_id.removeprefix("MT")
    remote_dir = f"{remote_base_dir.rstrip('/')}/{stage_folder}"
    ensure_ftp_directory(ftp, remote_dir)
    remote_path = f"{remote_dir}/{local_path.name}"
    temporary_remote_path = f"{remote_path}.uploading"
    with local_path.open("rb") as handle:
        ftp.storbinary(f"STOR {temporary_remote_path}", handle)
    try:
        ftp.rename(temporary_remote_path, remote_path)
    except ftplib.all_errors:
        try:
            ftp.delete(temporary_remote_path)
        except ftplib.all_errors:
            pass
        raise
    return remote_path


def _latest_uploaded_stage_rows(ftp: ftplib.FTP, mt_id: str) -> tuple[list[str], set[tuple[str, ...]]] | None:
    """Download and parse the newest completed CSV previously uploaded for an MT ID."""
    stage_folder = mt_id.removeprefix("MT")
    remote_dir = f"{FTP_WRITE_BACK_DIR.rstrip('/')}/{stage_folder}"
    filenames = sorted(
        name for name in _ftp_names(ftp, remote_dir)
        if name.lower().endswith(".csv") and not name.endswith(".uploading")
    )
    if not filenames:
        return None
    payload = bytearray()
    ftp.retrbinary(f"RETR {remote_dir}/{filenames[-1]}", payload.extend)
    reader = csv.reader(io.StringIO(payload.decode("utf-8-sig", errors="strict")))
    try:
        headers = next(reader)
    except StopIteration:
        return ([], set())
    return headers, {tuple(row) for row in reader}


def _has_new_stage_rows(ftp: ftplib.FTP, mt_id: str, rows: list[dict[str, object]],
                        headers: list[str]) -> bool:
    """Return true only when the current stage contains rows absent from the latest FTP CSV."""
    snapshot = _latest_uploaded_stage_rows(ftp, mt_id)
    if snapshot is None:
        return True
    previous_headers, previous_rows = snapshot
    if previous_headers != headers:
        return True
    current_rows = {
        tuple(str(_safe_csv_value(row.get(header, "")) or "") for header in headers)
        for row in rows
    }
    return bool(current_rows - previous_rows)


def send_ftp_upload_summary_email(source: HandoverSource, counts: dict[str, int],
                                  uploads: list[dict[str, object]],
                                  completed_at: dt.datetime) -> bool:
    """Email the daily result after uploads, or report that no upload was needed."""
    smtp_host = os.getenv("MAIL_HOST", os.getenv("SMTP_HOST", "")).strip()
    smtp_port = int(os.getenv("MAIL_PORT", os.getenv("SMTP_PORT", "587")).strip() or "587")
    smtp_user = os.getenv("MAIL_USERNAME", os.getenv("SMTP_USER", "")).strip()
    smtp_pass = os.getenv("MAIL_PASSWORD", os.getenv("SMTP_PASS", "")).strip()
    smtp_from = os.getenv("MAIL_FROM_ADDRESS", os.getenv("SMTP_FROM", smtp_user)).strip()
    auth_mode = os.getenv("MAIL_AUTH_MODE", os.getenv("SMTP_AUTH_MODE", "login")).strip().lower()
    use_auth = auth_mode not in {"none", "noauth", "false", "0", "no"}
    encryption = os.getenv("MAIL_ENCRYPTION", "").strip().lower()
    use_tls = encryption not in {"", "null", "none", "false", "0", "no"} if "MAIL_ENCRYPTION" in os.environ else (
        os.getenv("SMTP_USE_TLS", "true").strip().lower() not in {"0", "false", "no"}
    )
    missing = [name for name, value in (("MAIL_HOST", smtp_host), ("MAIL_FROM_ADDRESS", smtp_from)) if not value]
    if missing:
        print(f"Write-back summary email skipped: missing settings: {', '.join(missing)}", file=sys.stderr)
        return False

    recipients = WRITE_BACK_REPORT_TO
    message = EmailMessage()
    result_label = "FTP upload summary" if uploads else "no-upload notification"
    message["Subject"] = (
        f"Standard Bank write-back {result_label} -- {completed_at.strftime('%Y/%m/%d %H:%M:%S')}"
    )
    message["From"] = smtp_from
    message["To"] = ", ".join(recipients)
    upload_lines = [
        f"- {item['mt_id']}: {item['rows']} row(s) -> {item['remote_path']}"
        for item in uploads
    ] or ["- No stage CSVs were generated."]
    duplicate_status = "No" if source.local_path is None else "Not applicable (local run)"
    result_text = (
        "The Standard Bank LegalSuite write-back CSV upload has completed."
        if uploads else
        "The Standard Bank LegalSuite daily check completed. No new file notes were found, "
        "so no CSV was generated or uploaded."
    )
    message.set_content(
        "Good Day,\n\n"
        f"{result_text}\n\n"
        f"Source handover: {source.filename}\n"
        f"Handover date: {source.handover_date.isoformat()}\n"
        f"Completed at: {completed_at.isoformat()}\n"
        f"Accounts: {counts['accounts']}\n"
        f"New matters: {counts['new_matters']}\n"
        f"File notes exported: {counts['file_notes']}\n"
        "Daily comparison summary:\n"
        f"1. Found {counts['file_notes']} file notes\n"
        f"2. MT IDs compared against latest FTP CSV: {counts.get('stages_compared', 0)}\n"
        f"3. New/changed MT IDs: {counts.get('stages_new', 0)}\n"
        f"4. MT IDs with no new file notes: {counts.get('stages_skipped', 0)}\n"
        f"5. Duplicate CSVs generated or uploaded: {duplicate_status}\n\n"
        f"Stage files uploaded: {len(uploads)}\n"
        f"Excluded accounts: {counts['excluded']}\n"
        f"Not-new accounts: {counts['not_new']}\n"
        f"Pending accounts: {counts['pending']}\n\n"
        "Uploaded files:\n" + "\n".join(upload_lines) + "\n\n"
        "Kind Regards,\n"
    )

    last_error: Exception | None = None
    for attempt in range(1, 4):
        try:
            with smtplib.SMTP(smtp_host, smtp_port, timeout=60) as server:
                if use_tls:
                    server.starttls()
                if use_auth and smtp_user:
                    server.login(smtp_user, smtp_pass)
                server.send_message(message, from_addr=smtp_from, to_addrs=recipients)
            return True
        except (OSError, smtplib.SMTPException) as exc:
            last_error = exc
            print(f"Write-back summary email attempt {attempt}/3 failed: {exc}", file=sys.stderr)
    print(f"Write-back summary email failed: {last_error}", file=sys.stderr)
    return False


def send_failure_notification(error_message: str, run_context: str) -> bool:
    """Notify the helpdesk when a write-back run fails before completion."""
    smtp_host = os.getenv("MAIL_HOST", os.getenv("SMTP_HOST", "")).strip()
    smtp_port = int(os.getenv("MAIL_PORT", os.getenv("SMTP_PORT", "587")).strip() or "587")
    smtp_user = os.getenv("MAIL_USERNAME", os.getenv("SMTP_USER", "")).strip()
    smtp_pass = os.getenv("MAIL_PASSWORD", os.getenv("SMTP_PASS", "")).strip()
    smtp_from = os.getenv("MAIL_FROM_ADDRESS", os.getenv("SMTP_FROM", smtp_user)).strip()
    auth_mode = os.getenv("MAIL_AUTH_MODE", os.getenv("SMTP_AUTH_MODE", "login")).strip().lower()
    use_auth = auth_mode not in {"none", "noauth", "false", "0", "no"}
    encryption = os.getenv("MAIL_ENCRYPTION", "").strip().lower()
    use_tls = encryption not in {"", "null", "none", "false", "0", "no"} if "MAIL_ENCRYPTION" in os.environ else (
        os.getenv("SMTP_USE_TLS", "true").strip().lower() not in {"0", "false", "no"}
    )
    if not smtp_host or not smtp_from:
        print("Failure notification skipped: MAIL_HOST and MAIL_FROM_ADDRESS are required", file=sys.stderr)
        return False

    failed_at = dt.datetime.now(ZoneInfo("Africa/Johannesburg"))
    message = EmailMessage()
    message["Subject"] = f"FAILED: Standard Bank write-back -- {failed_at.strftime('%Y/%m/%d %H:%M:%S')}"
    message["From"] = smtp_from
    message["To"] = ", ".join(WRITE_BACK_REPORT_TO)
    message.set_content(
        "Good Day,\n\n"
        "The Standard Bank LegalSuite write-back run failed and no completion state was recorded.\n\n"
        f"Run context: {run_context}\n"
        f"Failed at: {failed_at.isoformat()}\n"
        f"Error: {error_message}\n\n"
        "Please investigate the service connection and retry the run.\n\n"
        "Kind Regards,\n"
    )
    last_error: Exception | None = None
    for attempt in range(1, 4):
        try:
            with smtplib.SMTP(smtp_host, smtp_port, timeout=60) as server:
                if use_tls:
                    server.starttls()
                if use_auth and smtp_user:
                    server.login(smtp_user, smtp_pass)
                server.send_message(message, from_addr=smtp_from, to_addrs=WRITE_BACK_REPORT_TO)
            print("Failure notification email sent", file=sys.stderr)
            return True
        except (OSError, smtplib.SMTPException) as exc:
            last_error = exc
            print(f"Failure notification attempt {attempt}/3 failed: {exc}", file=sys.stderr)
    print(f"Failure notification email failed: {last_error}", file=sys.stderr)
    return False


def process_handover_source(source: HandoverSource, path: Path, api_key: str,
                            stage_codes: set[str], mappings: dict[str, dict]) -> tuple[dict[str, list[dict[str, object]]], dict[str, int]]:
    accounts = read_handover_accounts(path)
    matter_lookup = fetch_matters_by_references(accounts, api_key)
    rows_by_stage: dict[str, list[dict[str, object]]] = {}
    counts = {"accounts": len(accounts), "new_matters": 0, "excluded": 0,
              "not_new": 0, "pending": 0, "file_notes": 0}
    for account in accounts:
        if account.client_id is None or not account.reference:
            counts["pending"] += 1
            print(f"Handover row {account.row_number}: missing mapped client code or reference", file=sys.stderr)
            continue
        matters = matter_lookup.get((account.client_id, account.reference), [])
        if not matters:
            counts["pending"] += 1
            print(f"Handover row {account.row_number}: matter not found yet", file=sys.stderr)
            continue
        newly_created = [matter for matter in matters if _is_new_handover_matter(matter, source.handover_date)]
        if not newly_created:
            counts["not_new"] += 1
            continue
        if len(newly_created) != 1:
            counts["pending"] += 1
            print(f"Handover row {account.row_number}: multiple new matters matched", file=sys.stderr)
            continue
        matter = newly_created[0]
        reasons = matter_eligibility_reasons(matter)
        if reasons:
            counts["excluded"] += 1
            continue
        matter_id = str(matter.get("recordid") or "")
        if not matter_id.isdecimal():
            raise ValueError(f"Handover row {account.row_number}: matched matter has no RecordID")
        counts["new_matters"] += 1
        notes = matching_filenotes(fetch_filenotes(matter_id, api_key), matter_id, stage_codes)
        notes.sort(key=lambda note: (str(note.get("date") or ""), str(note.get("time") or ""),
                                     str(note.get("recordid") or "")))
        needs_debtor_party = any(
            str(note.get("stagecode") or "").strip().upper() in {"MT327", "MT397"}
            for note in notes
        )
        debtor_party = fetch_debtor_party(matter_id, api_key) if needs_debtor_party else None
        if needs_debtor_party and debtor_party is None:
            counts["pending"] += 1
        for note in notes:
            enriched = add_message_data(note, matter, mappings, debtor_party, account.physical_city)
            mt_id = enriched["message_data"]["mt_id"]
            rows_by_stage.setdefault(mt_id, []).append(_stage_row(enriched, mappings))
            counts["file_notes"] += 1
    return rows_by_stage, counts


def _load_state(path: Path) -> dict[str, dict]:
    if not path.exists():
        return {}
    state = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(state, dict) or any(not isinstance(value, dict) for value in state.values()):
        raise ValueError(f"Invalid processing state: {path}")
    return state


def _save_state(path: Path, state: dict[str, dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent,
                                         prefix=".state.", delete=False) as handle:
            temporary_path = Path(handle.name)
            json.dump(state, handle, indent=2, sort_keys=True)
            handle.write("\n")
        os.replace(temporary_path, path)
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def _pending_ftp_sources(state: dict[str, dict]) -> list[HandoverSource]:
    sources: list[HandoverSource] = []
    for identity, record in state.items():
        if record.get("complete") or not identity.startswith("ftp:"):
            continue
        remote_path = identity[4:]
        if "/" not in remote_path:
            continue
        remote_dir, filename = remote_path.rsplit("/", 1)
        if remote_dir.startswith(PANEL_HANDOVER_DIR + "/"):
            kind = "panel_l"
        elif remote_dir in DEBT_REVIEW_HANDOVER_DIRS:
            kind = "debt_review"
        else:
            continue
        source = _source_from_name(filename, kind, identity, remote_dir)
        if source is not None:
            sources.append(source)
    return sources


def _default_note_state() -> dict:
    return {
        "version": 1,
        "start_date": HANDOVER_MONITOR_START.isoformat(),
        "matters": {},
        "pending_batch": None,
    }


def _validate_note_state(state: object, source: object) -> dict:
    if not isinstance(state, dict) or not isinstance(state.get("matters"), dict):
        raise ValueError(f"Invalid file-note processing state: {source}")
    if state.get("start_date") != HANDOVER_MONITOR_START.isoformat():
        raise ValueError(
            f"File-note state start date must be {HANDOVER_MONITOR_START.isoformat()}: {source}"
        )
    return state


def _load_note_state(path: Path) -> dict:
    if not path.exists():
        return _default_note_state()
    return _validate_note_state(json.loads(path.read_text(encoding="utf-8")), path)


def _ftp_state_backup_names(ftp: ftplib.FTP) -> list[str]:
    pattern = re.compile(
        rf"^{re.escape(FTP_STATE_BACKUP_PREFIX)}\d{{8}}_\d{{12}}\.json$"
    )
    return sorted(name for name in _ftp_names(ftp, FTP_STATE_BACKUP_DIR) if pattern.fullmatch(name))


def backup_note_state_to_ftp(ftp: ftplib.FTP, state: dict) -> str:
    """Atomically upload a timestamped state snapshot and retain recent history."""
    ensure_ftp_directory(ftp, FTP_STATE_BACKUP_DIR)
    timestamp = dt.datetime.now(ZoneInfo("Africa/Johannesburg")).strftime("%Y%m%d_%H%M%S%f")
    filename = f"{FTP_STATE_BACKUP_PREFIX}{timestamp}.json"
    remote_path = f"{FTP_STATE_BACKUP_DIR}/{filename}"
    temporary_remote_path = f"{remote_path}.uploading"
    payload = (json.dumps(state, indent=2, sort_keys=True) + "\n").encode("utf-8")
    ftp.storbinary(f"STOR {temporary_remote_path}", io.BytesIO(payload))
    try:
        ftp.rename(temporary_remote_path, remote_path)
    except ftplib.all_errors:
        try:
            ftp.delete(temporary_remote_path)
        except ftplib.all_errors:
            pass
        raise
    backups = _ftp_state_backup_names(ftp)
    for old_name in backups[:-FTP_STATE_BACKUP_RETENTION]:
        try:
            ftp.delete(f"{FTP_STATE_BACKUP_DIR}/{old_name}")
        except ftplib.all_errors as exc:
            print(f"Could not prune old FTP state backup {old_name}: {exc}", file=sys.stderr)
    log_event(f"FTP state backup completed | remote_path={remote_path} bytes={len(payload)}")
    return remote_path


def _restore_note_state_from_ftp(ftp: ftplib.FTP, path: Path) -> dict | None:
    names = _ftp_state_backup_names(ftp)
    if not names:
        return None
    errors: list[str] = []
    for filename in reversed(names):
        payload = bytearray()
        remote_path = f"{FTP_STATE_BACKUP_DIR}/{filename}"
        try:
            ftp.retrbinary(f"RETR {remote_path}", payload.extend)
            state = _validate_note_state(json.loads(payload.decode("utf-8")), remote_path)
        except (ftplib.Error, OSError, EOFError, UnicodeError, ValueError) as exc:
            errors.append(f"{filename}: {exc}")
            continue
        _save_state(path, state)
        print(f"Restored file-note state from FTP: {remote_path}")
        return state
    raise ValueError("No valid FTP file-note state backup was found: " + "; ".join(errors))


def _load_or_restore_note_state(ftp: ftplib.FTP, path: Path) -> dict:
    if path.exists():
        return _load_note_state(path)
    restored = _restore_note_state_from_ftp(ftp, path)
    return restored if restored is not None else _default_note_state()


def _save_note_state(path: Path, state: dict, ftp: ftplib.FTP) -> str:
    _save_state(path, state)
    return backup_note_state_to_ftp(ftp, state)


def _note_record_id(note: dict, matter_id: str) -> str:
    record_id = str(note.get("recordid") or "").strip()
    if not record_id.isdecimal():
        raise ValueError(f"Matter {matter_id}: matching file note has no numeric RecordID")
    return record_id


def _remote_csv_path(local_path: Path, mt_id: str) -> str:
    return f"{FTP_WRITE_BACK_DIR.rstrip('/')}/{mt_id.removeprefix('MT')}/{local_path.name}"


def _ftp_file_exists(ftp: ftplib.FTP, remote_path: str) -> bool:
    remote_dir, filename = remote_path.rsplit("/", 1)
    return filename in _ftp_names(ftp, remote_dir)


def _register_handover_matters(ftp: ftplib.FTP, sources: list[HandoverSource],
                               state: dict, args: argparse.Namespace, api_key: str,
                               matter_cache: dict[str, dict] | None = None) -> dict[str, int]:
    matters = state["matters"]
    counts = {"handover_files": len(sources), "accounts": 0, "registered": 0,
              "pending": 0, "excluded": 0, "not_new": 0}
    entries: list[tuple[HandoverSource, HandoverAccount]] = []
    for source in sources:
        local_path = download_handover_source(ftp, source, args.download_dir)
        entries.extend((source, account) for account in read_handover_accounts(local_path))
    counts["accounts"] = len(entries)
    lookup = fetch_matters_by_references([account for _, account in entries], api_key)
    for source, account in entries:
        if account.client_id is None or not account.reference:
            counts["pending"] += 1
            continue
        matches = lookup.get((account.client_id, account.reference), [])
        if not matches:
            counts["pending"] += 1
            print(f"Handover row {account.row_number}: matter not found yet", file=sys.stderr)
            continue
        matches = [matter for matter in matches if _is_new_handover_matter(matter, source.handover_date)]
        if len(matches) != 1:
            counts["pending" if len(matches) > 1 else "not_new"] += 1
            continue
        matter = matches[0]
        instructed = _matter_instructed_date(matter)
        if instructed is None or instructed < HANDOVER_MONITOR_START:
            counts["not_new"] += 1
            continue
        if matter_eligibility_reasons(matter):
            counts["excluded"] += 1
            continue
        matter_id = str(matter.get("recordid") or "").strip()
        if not matter_id.isdecimal():
            raise ValueError(f"Handover row {account.row_number}: matched matter has no RecordID")
        if matter_cache is not None:
            matter_cache[matter_id] = matter
        previous = matters.get(matter_id, {})
        source_ids = sorted(set(previous.get("handover_sources", [])) | {source.identity})
        matters[matter_id] = {
            "matter_id": matter_id,
            "client_id": account.client_id,
            "account_reference": account.reference,
            "file_ref": str(matter.get("fileref") or ""),
            "date_instructed": instructed.isoformat(),
            "physical_city": account.physical_city,
            "handover_date": source.handover_date.isoformat(),
            "handover_sources": source_ids,
            "sent_file_note_ids": sorted(set(previous.get("sent_file_note_ids", []))),
        }
        if not previous:
            counts["registered"] += 1
    return counts


def _collect_unsent_file_notes(state: dict, api_key: str, stage_codes: set[str],
                               mappings: dict[str, dict],
                               matter_cache: dict[str, dict] | None = None) -> tuple[dict[str, list[dict[str, object]]],
                                                                    dict[str, list[str]], dict[str, int]]:
    rows_by_stage: dict[str, list[dict[str, object]]] = {}
    note_ids_by_matter: dict[str, list[str]] = {}
    counts = {"new_matters": 0, "file_notes": 0, "excluded": 0,
              "not_new": 0, "pending": 0}
    if matter_cache is not None:
        missing_ids = [matter_id for matter_id in state["matters"] if matter_id not in matter_cache]
        if missing_ids:
            matter_cache.update(fetch_matters_by_ids(missing_ids, api_key))
    for matter_id, registration in sorted(state["matters"].items(), key=lambda item: int(item[0])):
        matter = matter_cache[matter_id] if matter_cache is not None else fetch_matter(matter_id, api_key)
        instructed = _matter_instructed_date(matter)
        if instructed is None or instructed < HANDOVER_MONITOR_START:
            counts["not_new"] += 1
            continue
        if matter_eligibility_reasons(matter):
            counts["excluded"] += 1
            continue
        counts["new_matters"] += 1
        notes = matching_filenotes(fetch_filenotes(matter_id, api_key), matter_id, stage_codes)
        sent = {str(value) for value in registration.get("sent_file_note_ids", [])}
        unsent_by_id: dict[str, dict] = {}
        for note in notes:
            note_id = _note_record_id(note, matter_id)
            if note_id not in sent:
                unsent_by_id.setdefault(note_id, note)
        unsent = list(unsent_by_id.values())
        unsent.sort(key=lambda note: (str(note.get("date") or ""), str(note.get("time") or ""),
                                      str(note.get("recordid") or "")))
        if not unsent:
            continue
        needs_party = any(
            str(note.get("stagecode") or "").strip().upper() in {"MT327", "MT397"}
            for note in unsent
        )
        debtor_party = fetch_debtor_party(matter_id, api_key) if needs_party else None
        if needs_party and debtor_party is None:
            counts["pending"] += 1
        for note in unsent:
            note_id = _note_record_id(note, matter_id)
            mt_id = str(note.get("stagecode") or "").strip().upper()
            if mt_id in {"MT327", "MT397"} and debtor_party is None:
                continue
            enriched = add_message_data(
                note, matter, mappings, debtor_party, registration.get("physical_city")
            )
            mt_id = enriched["message_data"]["mt_id"]
            rows_by_stage.setdefault(mt_id, []).append(_stage_row(enriched, mappings))
            note_ids_by_matter.setdefault(matter_id, []).append(note_id)
            counts["file_notes"] += 1
    return rows_by_stage, note_ids_by_matter, counts


def _finish_pending_batch(ftp: ftplib.FTP, state: dict, state_path: Path) -> None:
    batch = state.get("pending_batch")
    if not isinstance(batch, dict):
        return
    uploads: list[dict[str, object]] = []
    for item in batch["files"]:
        local_path = Path(item["local_path"])
        remote_path = item["remote_path"]
        if not _ftp_file_exists(ftp, remote_path):
            if not local_path.is_file():
                headers = item.get("headers")
                rows = item.get("data")
                if not isinstance(headers, list) or not isinstance(rows, list):
                    raise RuntimeError(f"Pending write-back CSV is missing and cannot be rebuilt: {local_path}")
                local_path = state_path.parent / "recovered_pending" / local_path.name
                write_csv(local_path, rows, headers)
                item["local_path"] = str(local_path.resolve())
                print(f"Rebuilt pending write-back CSV from state backup: {local_path}")
            log_event(
                f"FTP CSV upload starting | stage={item['mt_id']} local_path={local_path} "
                f"remote_path={remote_path} bytes={local_path.stat().st_size}"
            )
            uploaded_path = upload_csv_to_ftp(ftp, local_path, FTP_WRITE_BACK_DIR, item["mt_id"])
            if uploaded_path != remote_path:
                raise RuntimeError(f"Unexpected FTP path for pending upload: {uploaded_path}")
            log_event(
                f"FTP CSV upload completed | stage={item['mt_id']} remote_path={remote_path} "
                f"bytes={local_path.stat().st_size}"
            )
        else:
            log_event(f"FTP CSV upload skipped; exact remote file exists | remote_path={remote_path}")
        if not item.get("uploaded"):
            item["uploaded"] = True
            _save_note_state(state_path, state, ftp)
        uploads.append({
            "mt_id": item["mt_id"],
            "rows": item.get("row_count", item.get("rows", 0)),
            "remote_path": remote_path,
        })
    source = _daily_monitor_source()
    if not send_ftp_upload_summary_email(
        source, batch["counts"], uploads, dt.datetime.now(ZoneInfo("Africa/Johannesburg"))
    ):
        raise RuntimeError("Write-back files uploaded, but the helpdesk summary email could not be sent")
    for matter_id, note_ids in batch["note_ids_by_matter"].items():
        registration = state["matters"][matter_id]
        registration["sent_file_note_ids"] = sorted(
            set(registration.get("sent_file_note_ids", [])) | set(note_ids), key=int
        )
    state["last_successful_run"] = dt.datetime.now(ZoneInfo("Africa/Johannesburg")).isoformat()
    state["pending_batch"] = None
    _save_note_state(state_path, state, ftp)


def _daily_monitor_source() -> HandoverSource:
    return HandoverSource(
        "daily-monitor", f"Handovers_from_{HANDOVER_MONITOR_START.strftime('%Y%m%d')}",
        HANDOVER_MONITOR_START, "daily",
    )


def _run_incremental_handover_batch_once(args: argparse.Namespace, api_key: str,
                                         stage_codes: set[str], mappings: dict[str, dict]) -> int:
    """Monitor matters handed over since 6 October and export unseen FileNote IDs."""
    state_path = args.csv_dir / NOTE_STATE_FILENAME
    missing = [
        name for name in ("FTP_HOST", "FTP_USER", "FTP_PASS")
        if not os.getenv(name, "").strip()
    ]
    if missing:
        raise ValueError(f"FTP settings missing: {', '.join(missing)}")
    ftp = connect_ftp(args.ftp_timeout)
    try:
        state = _load_or_restore_note_state(ftp, state_path)
        if state.get("pending_batch"):
            print("Resuming pending write-back delivery")
            _finish_pending_batch(ftp, state, state_path)
        today = dt.datetime.now(ZoneInfo("Africa/Johannesburg")).date()
        sources = discover_ftp_handover_sources_since(ftp, HANDOVER_MONITOR_START, today)
        if args.latest_only:
            sources = newest_sources(sources)
        matter_cache: dict[str, dict] = {}
        discovery = _register_handover_matters(
            ftp, sources, state, args, api_key, matter_cache
        )
        _save_note_state(state_path, state, ftp)
        rows_by_stage, note_ids_by_matter, counts = _collect_unsent_file_notes(
            state, api_key, stage_codes, mappings, matter_cache
        )
        counts.update({
            "accounts": discovery["accounts"],
            "pending": counts["pending"] + discovery["pending"],
            "excluded": counts["excluded"] + discovery["excluded"],
            "not_new": counts["not_new"] + discovery["not_new"],
            "stages_compared": len(rows_by_stage),
            "stages_new": len(rows_by_stage),
            "stages_skipped": 0,
        })
        state["last_checked_at"] = dt.datetime.now(ZoneInfo("Africa/Johannesburg")).isoformat()
        if not rows_by_stage:
            notification_at = dt.datetime.now(ZoneInfo("Africa/Johannesburg"))
            if not send_ftp_upload_summary_email(
                _daily_monitor_source(), counts, [], notification_at
            ):
                raise RuntimeError("No-upload status email could not be sent")
            state["last_no_upload_notification_at"] = notification_at.isoformat()
            _save_note_state(state_path, state, ftp)
            print(
                f"No new file notes; no CSV generated or uploaded; status email sent | "
                f"handover_files={discovery['handover_files']} registered_matters={len(state['matters'])}"
            )
            return 0
        generated_at = dt.datetime.now(ZoneInfo("Africa/Johannesburg"))
        csv_dir = args.csv_dir / generated_at.strftime("%Y-%m")
        files = []
        for mt_id, rows in sorted(rows_by_stage.items()):
            csv_path = csv_dir / timestamped_csv_name(mt_id, mappings, generated_at)
            headers = _stage_headers(mt_id, mappings)
            write_csv(csv_path, rows, headers)
            files.append({
                "mt_id": mt_id,
                "row_count": len(rows),
                "headers": headers,
                "data": rows,
                "local_path": str(csv_path.resolve()),
                "remote_path": _remote_csv_path(csv_path, mt_id),
                "uploaded": False,
            })
            print(f"CSV: {csv_path} | stage={mt_id} new_rows={len(rows)}")
        state["pending_batch"] = {
            "created_at": generated_at.isoformat(),
            "files": files,
            "note_ids_by_matter": note_ids_by_matter,
            "counts": counts,
        }
        _save_note_state(state_path, state, ftp)
        _finish_pending_batch(ftp, state, state_path)
        print(
            f"Incremental run complete | registered_matters={len(state['matters'])} "
            f"new_file_notes={counts['file_notes']} stage_files={len(files)} pending={counts['pending']}"
        )
        return 0
    finally:
        try:
            ftp.quit()
        except ftplib.all_errors:
            ftp.close()


def run_incremental_handover_batch(args: argparse.Namespace, api_key: str,
                                   stage_codes: set[str], mappings: dict[str, dict]) -> int:
    """Run the incremental workflow, reconnecting by safely restarting after FTP failures."""
    attempts = _positive_int_setting("SBSA_FTP_RUN_ATTEMPTS", 3)
    delay = _nonnegative_float_setting("SBSA_FTP_RETRY_DELAY_SECONDS", 5.0)
    retryable = ftplib.all_errors
    for attempt in range(1, attempts + 1):
        try:
            log_event(f"Incremental write-back attempt started | attempt={attempt}/{attempts}")
            return _run_incremental_handover_batch_once(args, api_key, stage_codes, mappings)
        except retryable as exc:
            if attempt == attempts:
                raise RuntimeError(
                    f"Incremental FTP workflow failed after {attempts} attempts: "
                    f"{type(exc).__name__}: {exc}"
                ) from exc
            wait_seconds = delay * (2 ** (attempt - 1))
            log_event(
                f"Incremental FTP workflow interrupted; reconnecting and restarting | "
                f"attempt={attempt}/{attempts} retry_in={wait_seconds:g}s "
                f"error={type(exc).__name__}: {exc}",
                error=True,
            )
            time.sleep(wait_seconds)
    raise AssertionError("unreachable")


def run_handover_batch(args: argparse.Namespace, api_key: str, stage_codes: set[str],
                       mappings: dict[str, dict]) -> int:
    if not args.handover_file and args.month == "previous":
        return run_incremental_handover_batch(args, api_key, stage_codes, mappings)

    year, month = _month_to_scan(args.month)
    state_path = args.csv_dir / "processed_handover_files.json"
    state = _load_state(state_path)
    ftp: ftplib.FTP | None = None
    try:
        if args.handover_file:
            sources = local_handover_sources(args.handover_file)
        else:
            missing = [
                name for name in ("FTP_HOST", "FTP_USER", "FTP_PASS")
                if not os.getenv(name, "").strip()
            ]
            if missing:
                raise ValueError(f"FTP settings missing: {', '.join(missing)}")
            ftp = connect_ftp(args.ftp_timeout)
            sources = discover_ftp_handover_sources(ftp, year, month)
            if args.month == "previous" and not args.latest_only:
                known = {source.identity for source in sources}
                sources.extend(source for source in _pending_ftp_sources(state) if source.identity not in known)
                sources.sort(key=lambda source: (source.handover_date, source.kind, source.filename))
        if args.latest_only:
            sources = newest_sources(sources)
        if not sources:
            print(f"No handover files found for {year:04d}-{month:02d}")
            return 0

        config_hashes = {"stages_sha256": _sha256(args.stages_file),
                         "mappings_sha256": _sha256(args.mappings_file)}
        processed = skipped = pending = 0
        for source in sources:
            local_path = download_handover_source(ftp, source, args.download_dir)
            source_hash = _sha256(local_path)
            csv_dir = args.csv_dir / source.handover_date.strftime("%Y-%m")
            previous = state.get(source.identity, {})
            if (not args.force and previous.get("complete") and previous.get("source_sha256") == source_hash
                    and all(previous.get(key) == value for key, value in config_hashes.items())
                    and previous.get("export_format_version") == EXPORT_FORMAT_VERSION
                    and isinstance(previous.get("csv_paths"), list)
                    and all(Path(path).is_file() for path in previous["csv_paths"])):
                print(f"Already processed: {source.identity}")
                skipped += 1
                continue
            rows_by_stage, counts = process_handover_source(source, local_path, api_key, stage_codes, mappings)
            counts.update(stages_compared=0, stages_skipped=0, stages_new=0)
            generated_at = dt.datetime.now(ZoneInfo("Africa/Johannesburg"))
            csv_paths: list[str] = []
            generated_files: list[tuple[str, Path, int]] = []
            for mt_id, rows in sorted(rows_by_stage.items()):
                headers = _stage_headers(mt_id, mappings)
                if source.local_path is None:
                    if ftp is None:
                        raise RuntimeError("FTP connection is unavailable for stage comparison")
                    try:
                        has_new_rows = _has_new_stage_rows(ftp, mt_id, rows, headers)
                    except (OSError, EOFError, UnicodeError, csv.Error) as exc:
                        raise RuntimeError(f"Could not compare previous FTP CSV for {mt_id}: {exc}") from exc
                    counts["stages_compared"] += 1
                    if not has_new_rows:
                        counts["stages_skipped"] += 1
                        print(f"No new file notes for {mt_id}; latest FTP CSV retained")
                        continue
                counts["stages_new"] += 1
                csv_path = csv_dir / timestamped_csv_name(mt_id, mappings, generated_at)
                write_csv(csv_path, rows, headers)
                csv_paths.append(str(csv_path.resolve()))
                generated_files.append((mt_id, csv_path, len(rows)))
                print(f"CSV: {csv_path} | stage={mt_id} rows={len(rows)}")

            uploads: list[dict[str, object]] = []
            notification_sent = False
            if source.local_path is None:
                if ftp is None:
                    raise RuntimeError("FTP connection is unavailable for write-back upload/notification")
                if generated_files:
                    try:
                        ftp.voidcmd("NOOP")
                    except ftplib.all_errors:
                        try:
                            ftp.close()
                        except ftplib.all_errors:
                            pass
                        ftp = connect_ftp(args.ftp_timeout)
                for mt_id, csv_path, row_count in generated_files:
                    remote_path = upload_csv_to_ftp(ftp, csv_path, FTP_WRITE_BACK_DIR, mt_id)
                    uploads.append({"mt_id": mt_id, "rows": row_count, "remote_path": remote_path})
                    print(f"FTP upload: {remote_path} | stage={mt_id} rows={row_count}")
                notification_sent = send_ftp_upload_summary_email(
                    source, counts, uploads, dt.datetime.now(ZoneInfo("Africa/Johannesburg"))
                )
                if not notification_sent:
                    raise RuntimeError("Write-back completed, but the helpdesk summary email could not be sent")
            complete = counts["pending"] == 0
            state[source.identity] = {
                "source_sha256": source_hash,
                **config_hashes,
                "export_format_version": EXPORT_FORMAT_VERSION,
                "complete": complete,
                "pending_accounts": counts["pending"],
                "csv_paths": csv_paths,
                "ftp_paths": [str(item["remote_path"]) for item in uploads],
                "notification_sent": notification_sent,
                "processed_at": dt.datetime.now(ZoneInfo("Africa/Johannesburg")).isoformat(),
            }
            _save_state(state_path, state)
            processed += 1
            pending += counts["pending"]
            print(f"Handover: {source.identity} | stage_files={len(csv_paths)} accounts={counts['accounts']} "
                  f"new_matters={counts['new_matters']} file_notes={counts['file_notes']} excluded={counts['excluded']} "
                  f"not_new={counts['not_new']} pending={counts['pending']}")
        print(f"Handover files processed={processed} already_processed={skipped} pending_accounts={pending}")
        return 0
    finally:
        if ftp is not None:
            try:
                ftp.quit()
            except ftplib.all_errors:
                ftp.close()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("matter_id", nargs="?", help="Single-matter JSON mode; omit to process handover files")
    parser.add_argument("--stages-file", type=Path, default=DEFAULT_STAGES_FILE)
    parser.add_argument("--mappings-file", type=Path, default=DEFAULT_MAPPINGS_FILE)
    parser.add_argument("--output", type=Path, help="JSON output path in single-matter mode")
    parser.add_argument(
        "--month", default="previous",
        help=("FTP mode: previous/default runs the incremental monitor from 2026-10-06; "
              "current or YYYY-MM runs the legacy month backfill"),
    )
    parser.add_argument("--handover-file", action="append", type=Path,
                        help="Use a local handover workbook instead of FTP; repeat for multiple files")
    parser.add_argument("--latest-only", action="store_true", help="Process only the newest dated file in each handover folder")
    parser.add_argument("--download-dir", type=Path, default=DEFAULT_DOWNLOAD_DIR)
    parser.add_argument("--csv-dir", type=Path, default=DEFAULT_CSV_DIR)
    parser.add_argument("--ftp-timeout", type=int, default=30)
    parser.add_argument("--force", action="store_true", help="Reprocess files marked complete in the state file")
    args = parser.parse_args(argv)

    if args.matter_id is not None and not args.matter_id.isdecimal():
        parser.error("matter_id must contain digits only")
    if args.matter_id is None and args.output is not None:
        parser.error("--output is for single-matter JSON mode; use --csv-dir for handover CSVs")
    if args.matter_id is not None and args.handover_file:
        parser.error("Use either matter_id or --handover-file")
    if args.ftp_timeout <= 0:
        parser.error("--ftp-timeout must be greater than zero")

    load_env_file()
    api_key = os.getenv("LEGALSUITE_API_KEY", "").strip()
    if not api_key:
        parser.error("LEGALSUITE_API_KEY is required in the environment or .env file")

    try:
        configured_stage_codes = load_stage_codes(args.stages_file)
        mappings, mapping_warnings = load_message_mappings(args.mappings_file)
        unsupported_stage_codes = configured_stage_codes - mappings.keys()
        stage_codes = configured_stage_codes & mappings.keys()
        if not stage_codes:
            raise ValueError("The stages and message mapping workbooks have no Message IDs in common")
        if args.matter_id is None:
            lock_path = Path(os.getenv(
                "SBSA_WRITE_BACK_LOCK_FILE", "/tmp/standard_bank_write_back.lock"
            )).expanduser()
            log_event(f"Write-back batch starting | lock_path={lock_path}")
            with SingleInstanceLock(lock_path):
                result = run_handover_batch(args, api_key, stage_codes, mappings)
            log_event(f"Write-back batch finished | exit_code={result}")
            return result
        matter = fetch_matter(args.matter_id, api_key)
        exclusion_reasons = matter_eligibility_reasons(matter)
        notes = fetch_filenotes(args.matter_id, api_key) if not exclusion_reasons else []
        matches = matching_filenotes(notes, args.matter_id, stage_codes)
        debtor_party = fetch_debtor_party(args.matter_id, api_key) if any(
            str(note.get("stagecode") or "").strip().upper() in {"MT327", "MT397"}
            for note in matches
        ) else None
        data = [add_message_data(note, matter, mappings, debtor_party) for note in matches]
        result = {
            "matter_id": args.matter_id,
            "matter_eligibility": {"eligible": not exclusion_reasons, "reasons": exclusion_reasons},
            "matching_count": len(data),
            "mapping_warnings": mapping_warnings,
            "unmapped_stage_codes": sorted(unsupported_stage_codes),
            "data": data,
        }
        formatted = json.dumps(result, indent=2, ensure_ascii=False) + "\n"
        if args.output:
            args.output.write_text(formatted, encoding="utf-8")
            print(f"Wrote {len(matches)} matching file notes to {args.output}", file=sys.stderr)
        else:
            sys.stdout.write(formatted)
        return 0
    except (OSError, ValueError, RuntimeError, ftplib.Error, EOFError) as exc:
        log_event(f"Write-back failed | error={type(exc).__name__}: {exc}", error=True)
        context = f"matter_id={args.matter_id}" if args.matter_id else "handover batch"
        send_failure_notification(str(exc), context)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
