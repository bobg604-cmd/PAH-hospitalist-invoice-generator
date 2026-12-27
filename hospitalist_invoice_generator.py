#!/usr/bin/env python3
"""Generate Fraser Health hospitalist invoice workbooks from the master schedule."""

from __future__ import annotations

import argparse
import csv
import html
import io
import json
import os
import re
import shutil
import subprocess
import threading
import time as time_module
from dataclasses import dataclass, field, replace
from datetime import date, datetime, time, timedelta
from email import policy
from email.parser import BytesParser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Iterable
from urllib.parse import parse_qs, quote, unquote, urlparse
from urllib.request import urlopen
from uuid import uuid4

OPENPYXL_IMPORT_ERROR: ModuleNotFoundError | None = None

try:
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill
    from openpyxl.workbook.properties import CalcProperties
except ModuleNotFoundError as exc:
    if exc.name != "openpyxl":
        raise
    OPENPYXL_IMPORT_ERROR = exc
    load_workbook = None
    PatternFill = None
    CalcProperties = None


BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "outputs"
SCRIPT_PATH = BASE_DIR / "hospitalist_invoice_generator.py"
TEMPLATE_DIR = BASE_DIR / "templates"
TEMPLATE_SETTINGS_FILE = TEMPLATE_DIR / ".active-template"
DATA_DIR = BASE_DIR / "data"
USAGE_METRICS_FILE = DATA_DIR / "usage_metrics.json"
USAGE_METRICS_LOCK = threading.Lock()
SHIFT_HOURS_FILE = DATA_DIR / "shift_hours.json"
SHIFT_HOURS_LOCK = threading.Lock()
BUNDLED_PYTHON = Path(
    r"C:\Users\bobg6\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
)
DEFAULT_MASTER_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1DlDnljstmxsqgJyKTU0eWdl4-YBRQvm3eaE7PENVVRE/edit?gid=61161592"
)
LEGACY_TEMPLATE = TEMPLATE_DIR / "FHA Invoice 2025 Hospitalist All Hours Final - 02172026.xlsx"
CURRENT_TEMPLATE = TEMPLATE_DIR / "FHA Invoice - Hospitalist V3.xlsx"
# FLEX Admission shifts are paid from temporary GO surge funding and must go in
# on this workbook, never on the regular one. It has the same layout as the V3
# workbook but its own cost codes, so it is always used for those shifts,
# whatever is picked in the Templates tab.
SURGE_TEMPLATE = TEMPLATE_DIR / "FHA Invoice - Hospitalist GO Surge.xlsx"
REGULAR_INVOICE = "regular"
SURGE_INVOICE = "surge"
INVOICE_TITLES = {REGULAR_INVOICE: "Regular invoice", SURGE_INVOICE: "GO Surge invoice"}
# The most a GO surge shift may bill. It cannot have clinical admin on top.
SURGE_SHIFT_LIMIT = timedelta(hours=10)
SURGE_INVOICE_REMINDER = (
    "Send this invoice in separately from the regular one. Encounter reporting is also required for these shifts, "
    "and each shift can bill at most 10 hours, with no clinical admin added."
)
# The department reissued the invoice workbook, with higher after-hours rates, for
# reporting periods from October 2026 onward. Earlier periods must keep billing at
# the old rates, so they keep using the previous workbook.
CURRENT_TEMPLATE_FIRST_PERIOD = (2026, 10)
AUTO_TEMPLATE_CHOICE = "__auto__"
START_ROW = 18
END_ROW = 217
ADMIN_MINUTES = 15
DEFAULT_CLINICAL_ADMIN_NOTE = "filling invoices and handover to on call physicians"
# After a night shift handover, which has its own row, the clinical admin note
# drops the mention of handover.
ADMIN_AFTER_HANDOVER_NOTE = "filling invoices"
# Rows whose hours the schedule does not state are written blank and shaded, so
# the physician can see at a glance which times still need typing in.
MANUAL_TIME_ROW_FILL = "FFF2CC"
MANUAL_TIME_CELL_FILL = "FFD966"
ON_CALL_DAY_SHIFT_START = time(6, 30)
ON_CALL_DAY_SHIFT_END = time(17, 30)
DEFAULT_SHIFT_HOURS: dict[str, tuple[time, time]] = {
    "day": (time(7, 0), time(17, 0)),
    "day_call": (time(6, 30), time(17, 30)),
    "daytime_admission": (time(7, 0), time(17, 0)),
    "evening": (time(17, 0), time(0, 0)),
    "overnight": (time(0, 0), time(7, 0)),
    "admit": (time(11, 0), time(17, 0)),
    "virtual": (time(17, 0), time(21, 0)),
}
SHIFT_HOURS_LABELS: dict[str, str] = {
    "day": "Day shift",
    "day_call": "Day shift on-call (*C)",
    "daytime_admission": "FLEX Admission shift",
    "evening": "Evening shift",
    "overnight": "Overnight shift",
    "admit": "ADMIT shift",
    "virtual": "VIRTUAL shift",
}
MONTH_NAMES = (
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
    "july",
    "august",
    "september",
    "october",
    "november",
    "december",
)
MONTH_NAME_TO_NUMBER: dict[str, int] = {}
for _month_number, _month_name in enumerate(MONTH_NAMES, start=1):
    MONTH_NAME_TO_NUMBER[_month_name] = _month_number
    MONTH_NAME_TO_NUMBER[_month_name[:3]] = _month_number
MONTH_NAME_TO_NUMBER["sept"] = 9
MONTH_HEADING_PATTERN = re.compile(r"^(?P<month>[A-Za-z]{3,9})\.?[\s\-/,]+(?P<year>\d{4}|\d{2})$")
ISO_DATE_PATTERN = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")
TEAM_HEADER_PATTERN = re.compile(r"^team\s*(\d+)$", re.IGNORECASE)
# One end of a time range: "0700", "07:00", "7:30am", "5pm" or a bare "7".
CLOCK_TOKEN_PATTERN = r"\d{1,2}\s*:\s*\d{2}\s*[ap]\.?m\.?|\d{1,2}\s*[ap]\.?m\.?|\d{1,2}\s*:\s*\d{2}|\d{3,4}|\d{1,2}"
TIME_RANGE_PATTERN = re.compile(
    rf"(?<![\w:])(?P<start>{CLOCK_TOKEN_PATTERN})\s*(?:-|\u2013|\u2014|to)\s*(?P<end>{CLOCK_TOKEN_PATTERN})(?![\w:])",
    re.IGNORECASE,
)
# Schedule cells separate the people sharing a shift with a slash, a semicolon
# or a line break.
SEGMENT_SPLIT_PATTERN = re.compile(r"[/;\r\n]+")
# What may trail a time range before the next person's name on the same line,
# as in "Johal, R. (0900-1400) Chang (0700-0900)" or "Chang (1700 - 2100 hrs)".
TIME_RANGE_TRAILER_PATTERN = re.compile(r"\s*(?:hrs?\b\.?|hours\b)?\s*\)?", re.IGNORECASE)
# The FLEX Admission column, matched after its spacing is collapsed. It was first
# headed "Daytime Admission", and may be labelled "GO SURGE" on the schedule.
FLEX_ADMISSION_HEADER_PATTERN = re.compile(r"\b(?:daytime admission|flex|go surge)\b")
SPECIAL_HEADER_KEYS = ("admit", "virtual", "evening", "overnight")
HEADER_SEARCH_ROWS = 40
ADMIN_TYPE_LABELS = {
    "scheduled": "Scheduled daytime/team shifts",
    "evening": "Evening shifts",
    "overnight": "Overnight shifts",
    "admit": "ADMIT shifts",
    "virtual": "VIRTUAL shifts",
}
# Optional unscheduled clinical admin beyond the 15-minute add-on. The evening
# handover sits right before the shift starts and the night handover right
# after it ends; either is left off when the physician is already on shift then.
HANDOVER_MINUTES = 15
# A stretch of team day shifts is handed over at a fixed evening time: the day
# before the stretch starts, and on its last day.
TEAM_HANDOVER_START = time(18, 0)
TEAM_HANDOVER_END = time(19, 0)
# When the physician is on an evening shift at 18:00-19:00, the team handover
# moves to the hour before it, leaving 16:45-17:00 free for the evening
# shift's own handover. When it is a VIRTUAL shift instead, the handover moves
# to after it.
TEAM_HANDOVER_BEFORE_EVENING = (time(15, 30), time(16, 30))
TEAM_HANDOVER_AFTER_VIRTUAL = (time(22, 0), time(23, 0))
# The on-call day doctor prints the day lists and billing sheets before 06:30.
DAY_CALL_PREP_START = time(6, 0)
DAY_CALL_PREP_END = time(6, 30)
DAY_CALL_PREP_NOTE = "printing day lists and billing sheets"
# The longest run of admin that can follow a shift: a handover, then clinical admin.
ADMIN_AFTER_SHIFT = timedelta(minutes=HANDOVER_MINUTES + ADMIN_MINUTES)
USAGE_COUNTER_KEYS = (
    "page_views",
    "invoice_attempts",
    "invoice_successes",
    "invoice_failures",
    "invoice_downloads",
    "template_selects",
    "template_uploads",
    "template_downloads",
)


def ensure_openpyxl_available() -> None:
    if OPENPYXL_IMPORT_ERROR is None:
        return

    bundled_hint = ""
    if BUNDLED_PYTHON.exists():
        bundled_hint = (
            f"\nRecommended launch command:\n"
            f'  "{BUNDLED_PYTHON}" "{SCRIPT_PATH}" --serve\n'
        )

    raise SystemExit(
        "This script needs the Python package 'openpyxl', but it is not installed in the Python you used to run it.\n"
        "You can fix this in either of these ways:\n"
        "1. Install it into your current Python:\n"
        "   python -m pip install openpyxl\n"
        "2. Use the bundled Python runtime that already has openpyxl available."
        f"{bundled_hint}"
    )


@dataclass(frozen=True)
class ShiftDefinition:
    column_index: int
    label: str
    default_start: time
    default_end: time
    site_mode: str
    schedule_mode: str
    service_category: str
    admin_categories: tuple[str, ...]
    invoice: str = REGULAR_INVOICE


@dataclass
class ShiftEntry:
    service_date: date
    start_time: time
    end_time: time
    site_mode: str
    schedule_mode: str
    service_category: str
    note: str | None = None
    source: str = ""
    admin_categories: tuple[str, ...] = ()
    display_order: int = 0
    # True when the schedule shared this shift between people without saying who
    # worked which hours. start_time and end_time then hold the usual hours for
    # that shift type, kept only so overlap checks and sorting still work, and
    # the invoice row is written blank and highlighted instead.
    needs_manual_time: bool = False
    source_cell: str = ""
    # A team day shift marked *C, the on-call day doctor for that date.
    on_call: bool = False
    # False for shifts read from the day either side of the reporting period.
    # They are not billed on this invoice, but they decide whether a handover
    # is needed and whether billed time would overlap the next invoice.
    in_period: bool = True
    # Which workbook bills this row, REGULAR_INVOICE or SURGE_INVOICE.
    invoice: str = REGULAR_INVOICE
    # One shift can be worked in several blocks, such as 0700-0900 and 1400-1700.
    # It still earns only one lot of admin: what comes before the shift goes
    # before its first block, and what comes after goes after its last.
    first_block: bool = True
    last_block: bool = True


@dataclass(frozen=True)
class ClinicalAdminExtras:
    """Optional unscheduled clinical admin added alongside the shifts."""

    evening_handover_minutes: int = 0
    overnight_handover_minutes: int = 0
    team_stretch_handover: bool = False
    day_call_prep: bool = False


@dataclass
class GenerationOptions:
    template: Path
    master_url: str
    physician_name: str
    first_name: str
    last_name: str
    msp: str
    site: str
    schedule_name: str
    schedule_aliases: list[str]
    year: int
    month: int
    period: str
    clinical_admin_types: set[str]
    clinical_admin_note: str
    submission_date: date
    output: Path | None = None
    dry_run: bool = False
    admin_extras: ClinicalAdminExtras = field(default_factory=ClinicalAdminExtras)


@dataclass
class InvoiceFile:
    """One workbook to hand in, and the rows it bills."""

    kind: str
    template: Path
    rows: list[ShiftEntry]
    manual_time_messages: list[str]
    output_path: Path | None = None

    @property
    def title(self) -> str:
        return INVOICE_TITLES[self.kind]


@dataclass
class GenerationResult:
    options: GenerationOptions
    aliases_used: list[str]
    matched_shifts: list[ShiftEntry]
    invoice_rows: list[ShiftEntry]
    added_admin_rows: list[ShiftEntry]
    skipped_admin_messages: list[str]
    invoices: list[InvoiceFile]
    source_tab: str | None = None
    other_source_tabs: list[str] = field(default_factory=list)
    adjustment_messages: list[str] = field(default_factory=list)
    # Neighbouring days that could not be read, so could not be checked for overlaps.
    unchecked_day_messages: list[str] = field(default_factory=list)


@dataclass
class ParsedFormData:
    values: dict[str, list[str]]
    uploaded_template_path: Path | None = None


TEAM_SHIFTS = [
    ShiftDefinition(
        i,
        f"Team {i - 1}",
        time(7, 0),
        time(17, 0),
        "On-Site",
        "Scheduled",
        "Patient Care",
        ("scheduled",),
    )
    for i in range(2, 11)
]
# Team 10 became an unscheduled line in December 2026. It is still a team day
# shift in every other way, and earlier months keep billing it as Scheduled.
UNSCHEDULED_TEAMS = ("Team 10",)
UNSCHEDULED_TEAMS_FIRST_DATE = date(2026, 12, 1)
ADMIT_SHIFT = ShiftDefinition(
    11,
    "ADMIT",
    time(11, 0),
    time(17, 0),
    "On-Site",
    "Non-Scheduled",
    "Patient Care",
    ("admit",),
)
# The FLEX Admission line, 07:00-17:00, added to the schedule in December 2026 as
# "Daytime Admission", which is still its key in saved shift hours and on the
# command line. It is GO surge funded, so it is billed on its own invoice. It has
# no fixed column in the fallback layout, so it is only read when the header
# names it.
DAYTIME_ADMISSION_SHIFT = ShiftDefinition(
    -1,
    "FLEX Admission",
    time(7, 0),
    time(17, 0),
    "On-Site",
    "Non-Scheduled",
    "Patient Care",
    (),  # never earns clinical admin: the hours on the schedule are all it can bill
    invoice=SURGE_INVOICE,
)
VIRTUAL_SHIFT = ShiftDefinition(
    12,
    "VIRTUAL",
    time(17, 0),
    time(21, 0),
    "Off-Site",
    "Non-Scheduled",
    "Virtual Shift",
    ("virtual",),
)
EVENING_SHIFT = ShiftDefinition(
    13,
    "Evening",
    time(17, 0),
    time(0, 0),
    "On-Site",
    "Scheduled",
    "Patient Care",
    ("evening",),
)
OVERNIGHT_SHIFT = ShiftDefinition(
    14,
    "Overnight",
    time(0, 0),
    time(7, 0),
    "On-Site",
    "Scheduled",
    "Patient Care",
    ("overnight",),
)


@dataclass(frozen=True)
class SchedulePlan:
    """Which spreadsheet column holds each shift type.

    The master schedule gains and loses team columns over time, so the layout is
    read from the sheet's own header row instead of being assumed.
    """

    teams: tuple[ShiftDefinition, ...]
    admit: ShiftDefinition | None
    virtual: ShiftDefinition | None
    evening: ShiftDefinition | None
    overnight: ShiftDefinition | None
    detected: bool
    daytime_admission: ShiftDefinition | None = None

    def named_shifts(self) -> tuple[ShiftDefinition, ...]:
        return tuple(
            item
            for item in (self.daytime_admission, self.admit, self.virtual, self.evening, self.overnight)
            if item
        )

    def all_shifts(self) -> tuple[ShiftDefinition, ...]:
        return self.teams + self.named_shifts()

    def required_row_length(self) -> int:
        columns = [definition.column_index for definition in self.all_shifts()]
        return max(columns) + 1 if columns else 2

    def describe(self) -> str:
        parts = [f"{definition.label}=col {definition.column_index + 1}" for definition in self.all_shifts()]
        source = "detected from the sheet header" if self.detected else "built-in fallback layout"
        return f"{source}: " + ", ".join(parts)


DEFAULT_SCHEDULE_PLAN = SchedulePlan(
    teams=tuple(TEAM_SHIFTS),
    admit=ADMIT_SHIFT,
    virtual=VIRTUAL_SHIFT,
    evening=EVENING_SHIFT,
    overnight=OVERNIGHT_SHIFT,
    detected=False,
)


def detect_schedule_plan(rows: list[list[str]]) -> SchedulePlan | None:
    """Locate the header row and map each shift type to its actual column."""
    for row in rows[:HEADER_SEARCH_ROWS]:
        if not row:
            continue
        team_columns: list[tuple[int, int]] = []
        special_columns: dict[str, int] = {}
        for index, cell in enumerate(row):
            label = cell.strip()
            if not label:
                continue
            team_match = TEAM_HEADER_PATTERN.match(label)
            if team_match:
                team_columns.append((int(team_match.group(1)), index))
                continue
            key = " ".join(label.split()).lower()
            if FLEX_ADMISSION_HEADER_PATTERN.search(key):
                key = "daytime_admission"
            elif key not in SPECIAL_HEADER_KEYS:
                continue
            if key not in special_columns:
                special_columns[key] = index
        if not team_columns or "overnight" not in special_columns:
            continue

        teams = tuple(
            replace(TEAM_SHIFTS[0], column_index=index, label=f"Team {number}")
            for number, index in sorted(team_columns)
        )

        def column_for(key: str, template: ShiftDefinition) -> ShiftDefinition | None:
            index = special_columns.get(key)
            return replace(template, column_index=index) if index is not None else None

        return SchedulePlan(
            teams=teams,
            admit=column_for("admit", ADMIT_SHIFT),
            virtual=column_for("virtual", VIRTUAL_SHIFT),
            evening=column_for("evening", EVENING_SHIFT),
            overnight=column_for("overnight", OVERNIGHT_SHIFT),
            detected=True,
            daytime_admission=column_for("daytime_admission", DAYTIME_ADMISSION_SHIFT),
        )
    return None


def build_parser() -> argparse.ArgumentParser:
    default_host = "0.0.0.0" if os.environ.get("PORT") else "127.0.0.1"
    default_port = int(os.environ.get("PORT", "8765"))
    parser = argparse.ArgumentParser(
        description="Generate a hospitalist invoice workbook from the Google Sheets master schedule."
    )
    parser.add_argument("--serve", action="store_true", help="Launch the local web form instead of running one-off CLI mode.")
    parser.add_argument("--host", default=default_host, help="Host for web mode.")
    parser.add_argument("--port", type=int, default=default_port, help="Port for web mode.")
    parser.add_argument(
        "--template",
        type=Path,
        default=None,
        help="Path to an existing workbook for the regular invoice. Defaults to the bundled workbook for the reporting "
        "period. FLEX Admission shifts always use the bundled GO Surge workbook.",
    )
    parser.add_argument("--master-url", default=DEFAULT_MASTER_URL, help="Google Sheets share or export URL.")
    parser.add_argument("--physician-name", help="Physician legal name for the invoice header.")
    parser.add_argument("--first-name", help="First name for the invoice header.")
    parser.add_argument("--last-name", help="Last name for the invoice header.")
    parser.add_argument("--msp", help="MSP number.")
    parser.add_argument("--site", help="Site / facility code, for example PAH.")
    parser.add_argument("--schedule-name", help="Name as it appears on the master schedule.")
    parser.add_argument(
        "--schedule-alias",
        action="append",
        default=[],
        help="Additional master schedule aliases. Repeat for multiple aliases; use ; to separate multiple aliases in one value.",
    )
    parser.add_argument("--year", type=int, help="Invoice year, for example 2026.")
    parser.add_argument("--month", type=int, help="Invoice month number, for example 3 for March.")
    parser.add_argument(
        "--period",
        choices=["first", "second"],
        help="Use 'first' for days 1-15 or 'second' for days 16-end of month.",
    )
    parser.add_argument(
        "--clinical-admin-type",
        action="append",
        default=[],
        help=f"Shift types eligible for one {ADMIN_MINUTES}-minute clinical admin add-on: scheduled, evening, overnight, "
        "admit, virtual. FLEX Admission shifts cannot have one.",
    )
    parser.add_argument(
        "--clinical-admin-note",
        default=DEFAULT_CLINICAL_ADMIN_NOTE,
        help="Optional note added to clinical admin rows.",
    )
    parser.add_argument(
        "--evening-handover",
        type=int,
        choices=(0, HANDOVER_MINUTES),
        default=HANDOVER_MINUTES,
        help=f"Minutes of handover just before each evening shift starts: {HANDOVER_MINUTES}, or 0 for none (default {HANDOVER_MINUTES}).",
    )
    parser.add_argument(
        "--night-handover",
        type=int,
        choices=(0, HANDOVER_MINUTES),
        default=HANDOVER_MINUTES,
        help=f"Minutes of handover just after each night shift ends: {HANDOVER_MINUTES}, or 0 for none (default {HANDOVER_MINUTES}).",
    )
    parser.add_argument(
        "--team-stretch-handover",
        action="store_true",
        help="Add a 1-hour 18:00-19:00 handover the day before a stretch of team day shifts and on its last day "
        "(15:30-16:30 if on an evening shift then, 22:00-23:00 if on VIRTUAL).",
    )
    parser.add_argument(
        "--day-call-prep",
        action="store_true",
        help="Add 06:00-06:30 before each on-call (*C) day shift for printing day lists and billing sheets.",
    )
    parser.add_argument("--submission-date", help="Submission date in YYYY-MM-DD format. Defaults to today.")
    parser.add_argument(
        "--output",
        type=Path,
        help='Destination workbook path. The GO Surge invoice, if there is one, is saved beside it with " - GO Surge" '
        "added to the name.",
    )
    parser.add_argument("--dry-run", action="store_true", help="Print matched shifts without writing a workbook.")
    return parser


def prompt_if_missing(current: str | None, label: str, default: str | None = None) -> str:
    if current:
        return current
    suffix = f" [{default}]" if default else ""
    value = input(f"{label}{suffix}: ").strip()
    return value or (default or "")


def prompt_if_missing_int(current: int | None, label: str, default: int | None = None) -> int:
    if current is not None:
        return current
    while True:
        raw = prompt_if_missing(None, label, str(default) if default is not None else None)
        try:
            return int(raw)
        except ValueError:
            print(f"Please enter a number for {label.lower()}.")


def prompt_if_missing_choice(current: str | None, label: str, choices: Iterable[str], default: str) -> str:
    if current:
        return current
    choice_list = "/".join(choices)
    while True:
        value = prompt_if_missing(None, f"{label} ({choice_list})", default).lower()
        if value in choices:
            return value
        print(f"Please choose one of: {choice_list}.")


def prompt_for_admin_types(current_values: list[str]) -> set[str]:
    parsed = parse_admin_type_values(current_values)
    if parsed:
        return parsed
    selected: set[str] = set()
    for key, label in ADMIN_TYPE_LABELS.items():
        while True:
            answer = input(f"Add {ADMIN_MINUTES}-minute clinical admin after {label}? [y/N]: ").strip().lower()
            if answer in {"", "n", "no"}:
                break
            if answer in {"y", "yes"}:
                selected.add(key)
                break
            print("Please answer y or n.")
    return selected


def normalize_text(value: str) -> str:
    return re.sub(r"\s+", " ", value.strip().lower())


def tokenize(value: str) -> list[str]:
    return re.findall(r"[a-z]+", normalize_text(value))


def alias_in_text(alias: str, text: str) -> bool:
    alias_tokens = tokenize(alias)
    text_tokens = tokenize(text)
    if not alias_tokens or not text_tokens or len(alias_tokens) > len(text_tokens):
        return False
    last_start = len(text_tokens) - len(alias_tokens) + 1
    for start in range(last_start):
        if text_tokens[start : start + len(alias_tokens)] == alias_tokens:
            return True
    return False


def split_aliases(raw_aliases: Iterable[str]) -> list[str]:
    aliases: list[str] = []
    for raw in raw_aliases:
        for part in re.split(r"[;|]", raw):
            cleaned = part.strip()
            if cleaned and cleaned not in aliases:
                aliases.append(cleaned)
    return aliases


def schedule_name_is_specific(value: str) -> bool:
    tokens = tokenize(value)
    normalized = normalize_text(value)
    return len(tokens) > 1 or "," in normalized or "." in normalized


def schedule_name_matches_person(
    schedule_name: str,
    first_name: str,
    last_name: str,
    physician_name: str,
) -> bool:
    schedule_name = schedule_name.strip()
    if not schedule_name:
        return False
    full_name = f"{first_name} {last_name}".strip()
    return any(
        [
            alias_in_text(schedule_name, physician_name),
            alias_in_text(schedule_name, full_name),
            alias_in_text(schedule_name, last_name),
            alias_in_text(last_name, schedule_name),
        ]
    )


def derive_default_aliases(first_name: str, last_name: str, physician_name: str, schedule_name: str | None) -> list[str]:
    aliases: list[str] = []
    schedule_name = (schedule_name or "").strip()
    candidates = [schedule_name]
    if not schedule_name or schedule_name_matches_person(schedule_name, first_name, last_name, physician_name):
        candidates.extend([physician_name, f"{first_name} {last_name}".strip()])
    if not schedule_name and last_name:
        candidates.extend(
            [
                last_name,
                f"{last_name}, {first_name[:1]}." if first_name else "",
                f"{last_name}, {first_name[:1]}" if first_name else "",
            ]
        )
    elif schedule_name_matches_person(schedule_name, first_name, last_name, physician_name) and not schedule_name_is_specific(schedule_name):
        candidates.extend(
            [
                last_name,
                f"{last_name}, {first_name[:1]}." if first_name else "",
                f"{last_name}, {first_name[:1]}" if first_name else "",
            ]
        )
    for candidate in candidates:
        candidate = candidate.strip()
        if candidate and candidate not in aliases:
            aliases.append(candidate)
    return aliases


def filter_aliases_for_schedule_name(schedule_name: str, aliases: list[str]) -> list[str]:
    schedule_name = schedule_name.strip()
    if not schedule_name_is_specific(schedule_name):
        return aliases
    return [alias for alias in aliases if schedule_name_is_specific(alias)]


def parse_admin_type_values(values: Iterable[str]) -> set[str]:
    result: set[str] = set()
    for raw in values:
        for part in re.split(r"[,;| ]+", raw.strip()):
            if not part:
                continue
            lowered = part.lower()
            if lowered == "all":
                return set(ADMIN_TYPE_LABELS)
            # FLEX Admission used to be a choice here. A page opened before it was
            # taken away can still send it, and it must not add anything.
            if lowered in ("none", "daytime_admission"):
                continue
            if lowered not in ADMIN_TYPE_LABELS:
                raise ValueError(
                    f"Unknown clinical admin shift type '{part}'. "
                    "Use scheduled, evening, overnight, admit, or virtual."
                )
            result.add(lowered)
    return result


def master_document_id(url: str) -> str:
    match = re.search(r"/spreadsheets/d/([^/]+)", urlparse(url).path)
    if not match:
        raise ValueError("Could not extract the Google Sheets document id from the master URL.")
    return match.group(1)


def share_url_to_csv_url(url: str) -> str:
    if "export?format=csv" in url:
        return url
    parsed = urlparse(url)
    doc_id = master_document_id(url)
    gid = parse_qs(parsed.query).get("gid", ["0"])[0]
    return f"https://docs.google.com/spreadsheets/d/{doc_id}/export?format=csv&gid={gid}"


def share_url_to_xlsx_url(url: str) -> str:
    return f"https://docs.google.com/spreadsheets/d/{master_document_id(url)}/export?format=xlsx"


def fetch_master_rows(url: str) -> list[list[str]]:
    csv_url = share_url_to_csv_url(url)
    with urlopen(csv_url, timeout=30) as response:
        csv_text = response.read().decode("utf-8-sig")
    return list(csv.reader(io.StringIO(csv_text)))


def cell_to_text(value: object) -> str:
    """Render a workbook cell the way the CSV export of the same tab would.

    Dates arrive as real date objects and whole numbers as floats, so day
    numbers must not become `1.0` and month headings must stay parseable.
    """
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def fetch_master_tabs(url: str) -> list[tuple[str, str, list[list[str]]]]:
    """Download every tab of the master workbook, archived and hidden ones included.

    The CSV export only ever returns a single tab, so the whole workbook is
    pulled as xlsx instead. Returns `(title, sheet_state, rows)` per tab.
    """
    ensure_openpyxl_available()
    with urlopen(share_url_to_xlsx_url(url), timeout=120) as response:
        payload = response.read()
    workbook = load_workbook(io.BytesIO(payload), read_only=True, data_only=True)
    try:
        return [
            (
                sheet.title,
                sheet.sheet_state,
                [[cell_to_text(value) for value in row] for row in sheet.iter_rows(values_only=True)],
            )
            for sheet in workbook.worksheets
        ]
    finally:
        workbook.close()


def parse_month_heading(cell_value: str) -> tuple[int, int] | None:
    """Read a month heading cell.

    The master schedule is not consistent about how these are written, so this
    accepts `August 2026`, `Aug 2026`, `Aug-26`, `Aug. 26` and similar. Some
    headings are real dates rather than text, which reach here as `2026-08-01`
    once the workbook is read; only the year and month matter either way.
    """
    value = cell_value.strip()
    iso_match = ISO_DATE_PATTERN.match(value)
    if iso_match:
        year, month = int(iso_match.group(1)), int(iso_match.group(2))
        return (year, month) if 1 <= month <= 12 else None
    match = MONTH_HEADING_PATTERN.match(value)
    if not match:
        return None
    month = MONTH_NAME_TO_NUMBER.get(match.group("month").lower())
    if month is None:
        return None
    year = int(match.group("year"))
    if year < 100:
        year += 2000
    return year, month


def parse_clock_token(token: str) -> tuple[int, int, str | None, bool] | None:
    """Read one end of a time range, such as "0700", "7:30", "7" or "5pm".

    Returns the hour, the minute, the am/pm half if one was written, and whether
    the token spelled its minutes out. A token that spelled its minutes out is a
    real clock reading even without am/pm, which is how "0700-1200" is told
    apart from a stray "1-2".
    """
    cleaned = re.sub(r"[\s.]", "", token).lower()
    meridiem: str | None = None
    if cleaned.endswith(("am", "pm")):
        meridiem = cleaned[-2:]
        cleaned = cleaned[:-2]
    if ":" in cleaned:
        hour_text, _, minute_text = cleaned.partition(":")
        minutes_written = True
    elif len(cleaned) in (3, 4):
        hour_text, minute_text = cleaned[:-2], cleaned[-2:]
        minutes_written = True
    else:
        hour_text, minute_text, minutes_written = cleaned, "0", False
    if not hour_text.isdigit() or not minute_text.isdigit():
        return None
    hour, minute = int(hour_text), int(minute_text)
    if minute > 59:
        return None
    if meridiem and not 1 <= hour <= 12:
        return None
    if not meridiem and hour > 24:
        return None
    return hour, minute, meridiem, minutes_written


def parse_time_expressions(part: str) -> list[tuple[time, time]]:
    """Every time range written in a piece of a schedule cell."""
    parsed = (parse_time_range(match) for match in TIME_RANGE_PATTERN.finditer(part))
    return [interval for interval in parsed if interval]


def parse_time_range(match: re.Match[str]) -> tuple[time, time] | None:
    start = parse_clock_token(match.group("start"))
    end = parse_clock_token(match.group("end"))
    if not start or not end:
        return None
    start_hour, start_minute, start_meridiem, start_written = start
    end_hour, end_minute, end_meridiem, end_written = end
    if not any((start_meridiem, end_meridiem, start_written, end_written)):
        # Two bare numbers, such as "1-2", are not a time range.
        return None
    if not start_meridiem and end_meridiem and not is_unambiguous_24_hour(start_hour, start_written):
        # "7-5pm" and "11-2pm" start in the morning; "12-6pm" starts at noon.
        start_meridiem = "am" if start_hour > end_hour and start_hour != 12 else end_meridiem
    if not end_meridiem and start_meridiem and not is_unambiguous_24_hour(end_hour, end_written):
        end_meridiem = start_meridiem
    return (
        resolve_clock_time(start_hour, start_minute, start_meridiem),
        resolve_clock_time(end_hour, end_minute, end_meridiem),
    )


def is_unambiguous_24_hour(hour: int, minutes_written: bool) -> bool:
    """True when a token can only be a 24-hour reading, such as "1700" or "0000"."""
    return minutes_written and (hour > 12 or hour == 0)


def resolve_clock_time(hour: int, minute: int, meridiem: str | None) -> time:
    if meridiem:
        return to_clock_time(hour, minute, meridiem)
    return time(0 if hour == 24 else hour, minute)


def to_clock_time(hour: int, minute: int, ampm: str) -> time:
    hour = hour % 12
    if ampm == "pm":
        hour += 12
    return time(hour, minute)


def schedule_segments(cell_value: str) -> list[str]:
    """Split one schedule cell into a piece per person.

    Split shifts are written as "Beegan/Gu" or with one name per line, and the
    hours, when they are given at all, sit beside or under the name. A piece
    holding only a time belongs to the name above it, so it is folded back in.
    """
    segments: list[str] = []
    for raw in SEGMENT_SPLIT_PATTERN.split(cell_value):
        for piece in split_after_time_ranges(raw):
            if segments and not segment_names_a_person(piece):
                segments[-1] = f"{segments[-1]} {piece}"
            else:
                segments.append(piece)
    return segments


def split_after_time_ranges(text: str) -> list[str]:
    """Split a line that names a second person after the first one's hours.

    Part shifts are sometimes written on one line, as in
    "Liang 0700 - 1500   Chang 1500-1700", with each name followed by its own
    hours. The line is cut after each time range that has another name after
    it, so every person keeps their own hours.
    """
    pieces: list[str] = []
    start = 0
    for match in TIME_RANGE_PATTERN.finditer(text):
        end = TIME_RANGE_TRAILER_PATTERN.match(text, match.end()).end()
        if segment_names_a_person(text[end:]):
            pieces.append(text[start:end])
            start = end
    pieces.append(text[start:])
    return [piece.strip() for piece in pieces if piece.strip()]


def segment_names_a_person(segment: str) -> bool:
    remainder = TIME_RANGE_PATTERN.sub(" ", segment)
    remainder = re.sub(r"[^A-Za-z]+", " ", remainder)
    return any(len(word) >= 2 for word in remainder.split())


def cell_splits_between_people(cell_value: str) -> bool:
    return sum(1 for segment in schedule_segments(cell_value) if segment_names_a_person(segment)) > 1


def describe_schedule_cell(cell_value: str) -> str:
    return " / ".join(schedule_segments(cell_value))


@dataclass(frozen=True)
class CellInterval:
    start: time
    end: time
    needs_manual_time: bool


def resolve_cell_intervals(
    cell_value: str,
    aliases: list[str],
    default_interval: tuple[time, time],
) -> list[CellInterval]:
    """Work out the hours one schedule cell bills for, one interval per block.

    Times written beside the name always win, and a name with several blocks of
    hours, as in "Ahmed (0700-0900) Johal (0900-1400) Ahmed (1400-1700)", gets all
    of them. Failing that, a cell shared between people is a split shift of
    unknown length, so the hours are left for the physician to fill in rather
    than guessed at. A cell naming one person keeps the usual hours for that
    shift type.
    """
    shared = cell_splits_between_people(cell_value)
    segments = matching_schedule_segments(cell_value, aliases)
    blocks = [block for segment in segments for block in parse_time_expressions(segment)]
    if shared and segments == [cell_value]:
        # The name could not be tied to one piece of a shared cell, so the later
        # hours may well be someone else's.
        blocks = blocks[:1]
    if not blocks and shared:
        return [CellInterval(*default_interval, True)]
    if not blocks:
        blocks = parse_time_expressions(cell_value) or [default_interval]
    return [CellInterval(start, end, False) for start, end in dict.fromkeys(blocks)]


def matching_schedule_segments(cell_value: str, aliases: list[str]) -> list[str]:
    segments = schedule_segments(cell_value)
    matches = [segment for segment in segments if any(alias_in_text(alias, segment) for alias in aliases)]
    if matches:
        return matches
    return [cell_value] if any(alias_in_text(alias, cell_value) for alias in aliases) else []


def is_on_call_day_shift(cell_value: str, aliases: list[str]) -> bool:
    for segment in matching_schedule_segments(cell_value, aliases):
        for match in re.finditer(r"([A-Za-z][A-Za-z .,'-]*?)\s*\*C\b", segment, re.IGNORECASE):
            flagged_name = match.group(1).strip(" ,")
            if any(alias_in_text(alias, flagged_name) or alias_in_text(flagged_name, alias) for alias in aliases):
                return True
    return False


def period_bounds(year: int, month: int, period: str) -> tuple[date, date]:
    """First and last schedule dates of one half-month reporting period."""
    if period == "first":
        return date(year, month, 1), date(year, month, 15)
    next_month = date(year + (month == 12), month % 12 + 1, 1)
    return date(year, month, 16), next_month - timedelta(days=1)


def row_matches_aliases(row_value: str, aliases: list[str]) -> bool:
    return bool(row_value and any(alias_in_text(alias, row_value) for alias in aliases))


def shift_note_for_definition(definition: ShiftDefinition, plan: SchedulePlan) -> str | None:
    if definition in plan.teams:
        return definition.label
    if definition is plan.daytime_admission:
        return "FLEX Admission"
    if definition is plan.admit:
        return None
    if definition is plan.virtual:
        return "Virtual"
    if definition is plan.evening:
        return "Evening"
    return None


def schedule_mode_on(definition: ShiftDefinition, service_date: date) -> str:
    if definition.label in UNSCHEDULED_TEAMS and service_date >= UNSCHEDULED_TEAMS_FIRST_DATE:
        return "Non-Scheduled"
    return definition.schedule_mode


def months_available_in_rows(rows: list[list[str]]) -> list[tuple[int, int]]:
    """List the month blocks a sheet tab actually contains, in order."""
    found: list[tuple[int, int]] = []
    for row in rows:
        if not row or not row[0]:
            continue
        heading = parse_month_heading(row[0])
        if heading and heading not in found:
            found.append(heading)
    return found


def format_year_month(year: int, month: int) -> str:
    return f"{MONTH_NAMES[month - 1].title()} {year}"


def no_shifts_message(
    options: GenerationOptions,
    aliases: list[str],
    master_rows: list[list[str]],
    plan: SchedulePlan,
    search: TabSearch,
) -> str:
    requested = format_year_month(options.year, options.month)
    if search.error:
        months = ", ".join(format_year_month(*item) for item in months_available_in_rows(master_rows))
        return (
            f"No shifts matched {requested} on the selected tab (months there: {months or 'none found'}), "
            f"and the other tabs of this workbook could not be searched: {search.error}"
        )
    if search.tabs_with_month:
        found_on = search.tabs_with_month[0]
        layout = search.tab_layouts.get(found_on, plan.describe())
        return (
            f"{requested} was found on {', '.join(search.tabs_with_month)}, but no shifts matched the "
            f"schedule name or aliases ({', '.join(aliases)}). Try adjusting the schedule name or aliases. "
            f"Columns read on {found_on} — {layout}."
        )
    return (
        f"No tab in this master schedule contains {requested}. Searched {search.tabs_scanned} tabs including "
        f"archives; the ones holding schedules were: {', '.join(search.schedule_tabs) or 'none'}. "
        "Check the month and year, or whether that month has been added to the workbook yet."
    )


@dataclass
class TabSearch:
    """What a sweep of every workbook tab turned up."""

    tabs_scanned: int = 0
    schedule_tabs: list[str] = field(default_factory=list)
    tabs_with_month: list[str] = field(default_factory=list)
    tab_layouts: dict[str, str] = field(default_factory=dict)
    matches: list[tuple[str, list[ShiftEntry]]] = field(default_factory=list)
    error: str | None = None
    # Every tab that was downloaded, as (title, sheet_state, rows).
    tabs: list[tuple[str, str, list[list[str]]]] = field(default_factory=list)


def search_all_tabs(
    url: str,
    aliases: list[str],
    year: int,
    month: int,
    period: str,
    shift_hours: dict[str, tuple[time, time]] | None = None,
) -> TabSearch:
    """Look for the requested month on every tab, including archives.

    Tabs without a recognisable schedule header (contact lists, surge lines) are
    skipped so they cannot contribute stray rows. Visible tabs are preferred
    over hidden ones, which are usually superseded copies.
    """
    search = TabSearch()
    if shift_hours is None:
        shift_hours = load_shift_hours()
    try:
        tabs = fetch_master_tabs(url)
    except Exception as exc:  # network, permissions, or an unreadable export
        search.error = str(exc)
        return search
    search.tabs = tabs

    ranked: list[tuple[int, str, list[ShiftEntry]]] = []
    for title, state, rows in tabs:
        search.tabs_scanned += 1
        plan = detect_schedule_plan(rows)
        if plan is None:
            continue
        search.schedule_tabs.append(title)
        if (year, month) not in months_available_in_rows(rows):
            continue
        search.tabs_with_month.append(title)
        search.tab_layouts[title] = plan.describe()
        entries = parse_master_schedule(rows, aliases, year, month, period, shift_hours, plan=plan, context_days=1)
        if any(entry.in_period for entry in entries):
            ranked.append((0 if state == "visible" else 1, title, entries))

    ranked.sort(key=lambda item: item[0])
    search.matches = [(title, entries) for _, title, entries in ranked]
    return search


def overnight_note(source_date: date, includes_evening: bool = False) -> str:
    month_label = source_date.strftime("%b")
    base = f"Overnight ({month_label} {source_date.day})"
    if includes_evening:
        return f"Evening + {base}"
    return base


def schedule_days(rows: list[list[str]], plan: SchedulePlan) -> Iterable[tuple[date, list[str]]]:
    """Each dated row of a schedule tab, with the date it stands for."""
    current_year_month: tuple[int, int] | None = None
    required_length = plan.required_row_length()
    for row in rows:
        if not row:
            continue
        heading = parse_month_heading(row[0]) if row[0] else None
        if heading:
            current_year_month = heading
            continue
        if current_year_month is None or len(row) < required_length:
            continue
        if not row[1].strip().isdigit():
            continue
        yield date(current_year_month[0], current_year_month[1], int(row[1])), row


def shift_blocks(
    definition: ShiftDefinition,
    intervals: list[CellInterval],
    cell_value: str,
    service_date: date,
    **fields,
) -> list[ShiftEntry]:
    """One entry per block of hours worked in a shift, in the order they start."""
    blocks = []
    for interval in intervals:
        entry_date = service_date
        if "overnight" in definition.admin_categories and (interval.needs_manual_time or interval.start < time(12, 0)):
            # An overnight normally bills 00:00-07:00 on the morning after the
            # night it is scheduled for. A split overnight written as 23:00-03:00
            # starts on the scheduled evening instead, so it stays on that date.
            entry_date = service_date + timedelta(days=1)
        blocks.append(
            ShiftEntry(
                service_date=entry_date,
                start_time=interval.start,
                end_time=interval.end,
                site_mode=definition.site_mode,
                schedule_mode=schedule_mode_on(definition, service_date),
                service_category=definition.service_category,
                source=definition.label,
                admin_categories=definition.admin_categories,
                needs_manual_time=interval.needs_manual_time,
                source_cell=describe_schedule_cell(cell_value),
                invoice=definition.invoice,
                **fields,
            )
        )
    blocks.sort(key=lambda block: actual_interval(block)[0])
    for index, block in enumerate(blocks):
        block.first_block = index == 0
        block.last_block = index == len(blocks) - 1
    return blocks


def parse_master_schedule(
    rows: list[list[str]],
    aliases: list[str],
    year: int,
    month: int,
    period: str,
    shift_hours: dict[str, tuple[time, time]] | None = None,
    plan: SchedulePlan | None = None,
    context_days: int = 0,
    window: tuple[date, date] | None = None,
) -> list[ShiftEntry]:
    """Read the physician's shifts for one reporting period.

    With context_days, shifts from that many days either side of the period are
    returned too, marked in_period=False, so handovers and overlaps can be
    judged across the boundary with the neighbouring invoice. A window reads just
    those dates instead, whether or not they fall in the period.
    """
    if shift_hours is None:
        shift_hours = load_shift_hours()
    if plan is None:
        plan = detect_schedule_plan(rows) or DEFAULT_SCHEDULE_PLAN
    period_first, period_last = period_bounds(year, month, period)
    window_first, window_last = window or (
        period_first - timedelta(days=context_days),
        period_last + timedelta(days=context_days),
    )
    day_start, day_end = shift_hours["day"]
    day_call_start, day_call_end = shift_hours["day_call"]
    daytime_admission_hours = shift_hours["daytime_admission"]
    admit_start, admit_end = shift_hours["admit"]
    virtual_start, virtual_end = shift_hours["virtual"]

    entries: list[ShiftEntry] = []

    for service_date, row in schedule_days(rows, plan):
        if not window_first <= service_date <= window_last:
            continue
        in_period = period_first <= service_date <= period_last

        day_definitions = list(plan.teams) + [
            item for item in (plan.daytime_admission, plan.admit, plan.virtual) if item
        ]
        for definition in day_definitions:
            cell_value = row[definition.column_index].strip()
            if not row_matches_aliases(cell_value, aliases):
                continue
            on_call = definition in plan.teams and is_on_call_day_shift(cell_value, aliases)
            if definition in plan.teams:
                default_interval = (day_start, day_end)
                if on_call:
                    default_interval = (day_call_start, day_call_end)
            elif definition is plan.daytime_admission:
                default_interval = daytime_admission_hours
            elif definition is plan.admit:
                default_interval = (admit_start, admit_end)
            elif definition is plan.virtual:
                default_interval = (virtual_start, virtual_end)
            else:
                default_interval = (definition.default_start, definition.default_end)
            intervals = resolve_cell_intervals(cell_value, aliases, default_interval)
            entries += shift_blocks(
                definition,
                intervals,
                cell_value,
                service_date,
                note=shift_note_for_definition(definition, plan),
                on_call=on_call,
                in_period=in_period,
            )

        for definition, default_interval, note in (
            (plan.evening, shift_hours["evening"], "Evening"),
            (plan.overnight, shift_hours["overnight"], overnight_note(service_date)),
        ):
            cell_value = row[definition.column_index].strip() if definition else ""
            if not row_matches_aliases(cell_value, aliases):
                continue
            entries += shift_blocks(
                definition,
                resolve_cell_intervals(cell_value, aliases, default_interval),
                cell_value,
                service_date,
                note=note,
                in_period=in_period,
            )

    for order, entry in enumerate(entries):
        entry.display_order = order
    return sorted(entries, key=lambda item: (item.service_date, item.start_time, item.display_order))


def actual_interval(entry: ShiftEntry) -> tuple[datetime, datetime]:
    start_dt = datetime.combine(entry.service_date, entry.start_time)
    end_dt = datetime.combine(entry.service_date, entry.end_time)
    if end_dt <= start_dt:
        end_dt += timedelta(days=1)
    return start_dt, end_dt


def overlaps_interval(candidate_start: datetime, candidate_end: datetime, occupied: Iterable[tuple[datetime, datetime]]) -> bool:
    for start_dt, end_dt in occupied:
        if candidate_start < end_dt and candidate_end > start_dt:
            return True
    return False


def prevent_double_billing(shifts: list[ShiftEntry], context_shifts: list[ShiftEntry]) -> list[str]:
    """Trim the shifts so that no minute is billed twice, on this or any other invoice.

    Shifts are taken in the order they start. One that starts before an earlier
    shift has finished is moved to start when that shift finishes: an on-call day
    after an overnight becomes 07:00-17:30, and an evening after an on-call day
    becomes 17:30-00:00. One that falls entirely within an earlier shift is left
    off. GO surge shifts are held to their limit in the same pass, because
    trimming one changes how much of the limit it uses.

    Shifts from the days either side of the period go through the same pass, so
    the neighbouring invoice reaches the same answer, but only changes to shifts
    billed on this invoice are reported. Shifts whose hours are still to be
    filled in cannot be compared, so they are left alone.
    """
    def running_order(shift: ShiftEntry) -> tuple[datetime, timedelta, int]:
        start_dt, end_dt = actual_interval(shift)
        return start_dt, start_dt - end_dt, shift.display_order

    messages: list[str] = []
    dropped: set[int] = set()
    surge_billed: dict[date, timedelta] = {}
    latest: ShiftEntry | None = None  # the shift running latest so far
    for shift in sorted((item for item in shifts + context_shifts if not item.needs_manual_time), key=running_order):
        start_dt, end_dt = actual_interval(shift)
        label, hours = describe_shift(shift), format_window(start_dt, end_dt)
        changes: list[str] = []
        new_start, new_end = start_dt, end_dt

        if latest and actual_interval(latest)[1] > start_dt:
            new_start = actual_interval(latest)[1]
            other = describe_shift(latest) + ("" if latest.in_period else ", which is on your neighbouring invoice")
            if new_start >= end_dt:
                changes.append(
                    f"{label} ({hours}) is left off, because that time is already billed by {other}. "
                    "The schedule has you on both at once, so check that both are really you."
                )
            else:
                changes.append(
                    f"{label} now starts at {new_start.strftime('%H:%M')} instead of {start_dt.strftime('%H:%M')} "
                    f"so it does not overlap {other}."
                )

        if shift.invoice == SURGE_INVOICE and new_start < end_dt:
            already = surge_billed.get(shift.service_date, timedelta())
            new_end = min(end_dt, new_start + SURGE_SHIFT_LIMIT - already)
            surge_billed[shift.service_date] = already + (new_end - new_start)
            if new_end < end_dt:
                changes.append(
                    f"{label} is billed {format_window(new_start, new_end)} instead of "
                    f"{format_window(new_start, end_dt)}, because a GO surge shift can bill at most 10 hours."
                    if new_start < new_end
                    else f"{label} ({hours}) is left off, because a GO surge shift can bill at most 10 hours."
                )

        if shift.in_period:
            messages.extend(changes)
        if new_start >= new_end:
            dropped.add(id(shift))
            continue
        shift.service_date = new_start.date()
        shift.start_time = new_start.time()
        shift.end_time = new_end.time()
        if latest is None or new_end > actual_interval(latest)[1]:
            latest = shift

    for group in (shifts, context_shifts):
        group[:] = sorted(
            (shift for shift in group if id(shift) not in dropped),
            key=lambda item: (item.service_date, item.start_time, item.display_order),
        )
    return messages


def ensure_no_double_billing(rows: Iterable[ShiftEntry]) -> None:
    """Refuse to go on if any two rows with hours overlap, whichever invoice they are on.

    Overlaps are already avoided when the rows are laid out. This is the last
    check before anything is written, so a mistake there cannot reach an invoice.
    """
    timed = sorted((row for row in rows if not row.needs_manual_time), key=lambda row: actual_interval(row))
    for earlier, later in zip(timed, timed[1:]):
        if actual_interval(later)[0] < actual_interval(earlier)[1]:
            raise ValueError(
                "No invoice was made, because it would have billed the same time twice: "
                f"{describe_shift(earlier)} ({format_window(*actual_interval(earlier))}) and "
                f"{describe_shift(later)} ({format_window(*actual_interval(later))}). "
                "Please report this, with the month and half you were invoicing."
            )


def clinical_admin_site_mode(shift: ShiftEntry) -> str:
    if "virtual" in shift.admin_categories:
        return "Off-Site"
    return "On-Site"


def clinical_admin_row(
    start_dt: datetime,
    end_dt: datetime,
    *,
    site_mode: str,
    note: str,
    source: str,
    needs_manual_time: bool = False,
    source_cell: str = "",
) -> ShiftEntry:
    """A Non-Scheduled Clinical Admin row, dated by the day it starts."""
    return ShiftEntry(
        service_date=start_dt.date(),
        start_time=start_dt.time(),
        end_time=end_dt.time(),
        site_mode=site_mode,
        schedule_mode="Non-Scheduled",
        service_category="Clinical Admin",
        note=note,
        source=source,
        needs_manual_time=needs_manual_time,
        source_cell=source_cell,
    )


def handover_for(shift: ShiftEntry, extras: ClinicalAdminExtras) -> tuple[int, str, str]:
    """Minutes, side and label of the handover a shift earns, if any.

    The evening doctor takes handover before the shift starts; the night
    doctor gives handover after the shift ends.
    """
    if "evening" in shift.admin_categories:
        return extras.evening_handover_minutes, "before", "evening shift"
    if "overnight" in shift.admin_categories:
        return extras.overnight_handover_minutes, "after", "night shift"
    return 0, "", ""


def team_day_stretches(shifts: Iterable[ShiftEntry]) -> list[tuple[date, date]]:
    """Runs of consecutive dates on which the physician works a team day shift."""
    team_dates = sorted({shift.service_date for shift in shifts if "scheduled" in shift.admin_categories})
    stretches: list[tuple[date, date]] = []
    for team_date in team_dates:
        if stretches and team_date == stretches[-1][1] + timedelta(days=1):
            stretches[-1] = (stretches[-1][0], team_date)
        else:
            stretches.append((team_date, team_date))
    return stretches


def describe_shift(shift: ShiftEntry) -> str:
    return f"{shift.service_date.isoformat()} {shift.note or shift.source}"


def format_window(start_dt: datetime, end_dt: datetime) -> str:
    return f"{start_dt.strftime('%H:%M')}-{end_dt.strftime('%H:%M')}"


def build_invoice_rows(
    shifts: list[ShiftEntry],
    enabled_admin_types: set[str],
    admin_note: str,
    extras: ClinicalAdminExtras | None = None,
    context_shifts: Iterable[ShiftEntry] = (),
    billing_dates: tuple[date, date] | None = None,
) -> tuple[list[ShiftEntry], list[ShiftEntry], list[str]]:
    """Lay out the billed rows: the shifts plus any clinical admin they earn.

    Rows for the regular and GO surge invoices are laid out together, so that no
    time is billed on both. Each row's `invoice` says which one it belongs to.

    Clinical admin is never allowed to overlap time already billed, whether a
    shift (including shifts from the days either side of the period, which go
    on the neighbouring invoice) or another admin row. A handover that would
    overlap is dropped, which is what leaves it off when the physician is
    already on shift right before or after.

    Handovers and prep belong to the invoice of the shift they surround. A team
    stretch handover is not attached to a shift, so it goes on the invoice whose
    period (billing_dates) contains its date, which bills it exactly once.

    The invoice for the period before may bill admin right after its last shifts,
    whichever boxes were ticked for it, so that time is left alone here.
    """
    extras = extras or ClinicalAdminExtras()
    context_shifts = list(context_shifts)
    every_shift = list(shifts) + context_shifts
    shift_intervals = [actual_interval(shift) for shift in every_shift]
    earlier_invoice: list[tuple[datetime, datetime]] = []
    if billing_dates:
        period_start = datetime.combine(billing_dates[0], time())
        earlier_invoice.append((period_start - timedelta(days=1), period_start))
        for shift in context_shifts:
            if shift.service_date <= billing_dates[0]:
                shift_end = actual_interval(shift)[1]
                earlier_invoice.append((shift_end, shift_end + ADMIN_AFTER_SHIFT))
    added_admin_rows: list[ShiftEntry] = []
    skipped_messages: list[str] = []
    timeline: list[tuple[datetime, int, ShiftEntry]] = []

    def place(row: ShiftEntry) -> None:
        timeline.append((actual_interval(row)[0], len(timeline), row))

    def already_billed(start_dt: datetime, end_dt: datetime) -> bool:
        occupied = shift_intervals + earlier_invoice + [actual_interval(row) for row in added_admin_rows]
        return overlaps_interval(start_dt, end_dt, occupied)

    def add_admin(start_dt: datetime, end_dt: datetime, **row_fields) -> None:
        row = clinical_admin_row(start_dt, end_dt, **row_fields)
        added_admin_rows.append(row)
        place(row)

    stretches = team_day_stretches(every_shift) if extras.team_stretch_handover else []
    stretch_ending_on = {last_day: (first_day, last_day) for first_day, last_day in stretches}
    team_handover_dates: set[date] = set()

    def window_on(day: date, start: time, end: time) -> tuple[datetime, datetime]:
        return datetime.combine(day, start), datetime.combine(day, end)

    def add_team_handover(handover_date: date, note: str, when: str, first_day: date, last_day: date) -> None:
        """Add the team handover, at 18:00-19:00 if that hour is free.

        If an evening shift covers 18:00-19:00 the handover moves to the hour
        before it, and if a VIRTUAL shift does, to after it. If the moved slot
        is taken too, or something else covers 18:00-19:00, it is left off.
        """
        if handover_date in team_handover_dates:
            return
        team_handover_dates.add(handover_date)
        if billing_dates and not billing_dates[0] <= handover_date <= billing_dates[1]:
            return
        stretch = f"{first_day.isoformat()} to {last_day.isoformat()}" if first_day != last_day else first_day.isoformat()
        source = f"Team handover, {when} team days {stretch}"
        usual = window_on(handover_date, TEAM_HANDOVER_START, TEAM_HANDOVER_END)
        if not already_billed(*usual):
            add_admin(*usual, site_mode="On-Site", note=note, source=source)
            return

        clashing = [shift for shift in every_shift if overlaps_interval(*usual, [actual_interval(shift)])]
        if any("evening" in shift.admin_categories for shift in clashing):
            moved, clash = window_on(handover_date, *TEAM_HANDOVER_BEFORE_EVENING), "your evening shift"
        elif any("virtual" in shift.admin_categories for shift in clashing):
            moved, clash = window_on(handover_date, *TEAM_HANDOVER_AFTER_VIRTUAL), "your VIRTUAL shift"
        else:
            skipped_messages.append(
                f"No team handover on {handover_date.isoformat()} ({when} your team days {stretch}), "
                f"because you are already billing {format_window(*usual)}."
            )
            return
        if already_billed(*moved):
            skipped_messages.append(
                f"No team handover on {handover_date.isoformat()} ({when} your team days {stretch}): "
                f"{format_window(*usual)} clashes with {clash}, and {format_window(*moved)} "
                "is already billed too."
            )
            return
        add_admin(*moved, site_mode="On-Site", note=note, source=source)

    for shift in shifts:
        place(shift)
        shift_start, shift_end = actual_interval(shift)
        admin_start = shift_end
        note = admin_note

        minutes, side, label = handover_for(shift, extras)
        if minutes and (shift.first_block if side == "before" else shift.last_block):
            length = timedelta(minutes=minutes)
            if side == "before":
                window = (shift_start - length, shift_start)
            else:
                window = (shift_end, shift_end + length)
            if already_billed(*window):
                skipped_messages.append(
                    f"No handover {side} the {describe_shift(shift)} shift ({format_window(*window)}), "
                    "because you are already billing that time."
                )
            else:
                add_admin(
                    *window,
                    site_mode=clinical_admin_site_mode(shift),
                    note=f"Handover {side} {label}",
                    source=f"Handover {side} {shift.source}",
                    needs_manual_time=shift.needs_manual_time,
                    source_cell=shift.source_cell,
                )
                if side == "after":
                    # The clinical admin follows the handover, not the shift. The
                    # handover already has its own row, so a note the physician
                    # typed is kept but the default one, which mentions handover,
                    # is swapped for plain "filling invoices".
                    admin_start = window[1]
                    if admin_note == DEFAULT_CLINICAL_ADMIN_NOTE:
                        note = ADMIN_AFTER_HANDOVER_NOTE

        if extras.day_call_prep and shift.on_call and shift.first_block:
            window = (
                datetime.combine(shift.service_date, DAY_CALL_PREP_START),
                datetime.combine(shift.service_date, DAY_CALL_PREP_END),
            )
            if already_billed(*window):
                skipped_messages.append(
                    f"No day call prep before the {describe_shift(shift)} shift ({format_window(*window)}), "
                    "because you are already billing that time."
                )
            else:
                add_admin(
                    *window,
                    site_mode=clinical_admin_site_mode(shift),
                    note=DAY_CALL_PREP_NOTE,
                    source=f"Day call prep before {shift.source}",
                    needs_manual_time=shift.needs_manual_time,
                    source_cell=shift.source_cell,
                )

        if "scheduled" in shift.admin_categories and shift.service_date in stretch_ending_on:
            first_day, last_day = stretch_ending_on[shift.service_date]
            # The clinical admin stays right after the shift; the hour-long
            # handover comes later in the evening.
            add_team_handover(
                last_day, "Patient handover, end of team day stretch", "the last day of", first_day, last_day
            )

        if not shift.last_block or not any(category in enabled_admin_types for category in shift.admin_categories):
            continue

        admin_end = admin_start + timedelta(minutes=ADMIN_MINUTES)
        # A shift with no hours on the schedule has no known end, so there is
        # nothing to test the admin window against. The row is still created, and
        # is left blank and highlighted alongside the shift it follows.
        if not shift.needs_manual_time and already_billed(admin_start, admin_end):
            skipped_messages.append(
                f"Skipped clinical admin after {shift.service_date.isoformat()} {shift.source} because it overlaps another billed interval."
            )
            continue

        add_admin(
            admin_start,
            admin_end,
            site_mode=clinical_admin_site_mode(shift),
            note=note,
            source=f"Clinical Admin after {shift.source}",
            needs_manual_time=shift.needs_manual_time,
            source_cell=shift.source_cell,
        )

    # The day before a stretch has no team shift of its own to hang off.
    for first_day, last_day in stretches:
        add_team_handover(
            first_day - timedelta(days=1), "Handover before team day stretch", "the day before", first_day, last_day
        )

    timeline.sort(key=lambda item: (item[0], item[1]))
    final_rows = [row for _, _, row in timeline]
    return final_rows, added_admin_rows, skipped_messages


def clear_invoice_rows(invoice_sheet) -> None:
    for row in range(START_ROW, END_ROW + 1):
        for column in range(1, 8):
            invoice_sheet.cell(row=row, column=column).value = None


def write_invoice_rows(invoice_sheet, rows: list[ShiftEntry]) -> None:
    if len(rows) > (END_ROW - START_ROW + 1):
        raise ValueError("The template does not have enough blank invoice rows for all matched shifts.")
    for offset, entry in enumerate(rows):
        row = START_ROW + offset
        invoice_sheet.cell(row=row, column=1, value=entry.service_date)
        invoice_sheet.cell(row=row, column=2, value=None if entry.needs_manual_time else entry.start_time)
        invoice_sheet.cell(row=row, column=3, value=None if entry.needs_manual_time else entry.end_time)
        invoice_sheet.cell(row=row, column=4, value=entry.site_mode)
        invoice_sheet.cell(row=row, column=5, value=entry.schedule_mode)
        invoice_sheet.cell(row=row, column=6, value=entry.service_category)
        invoice_sheet.cell(row=row, column=7, value=entry.note)
        if entry.needs_manual_time:
            highlight_manual_time_row(invoice_sheet, row)


def highlight_manual_time_row(invoice_sheet, row: int) -> None:
    """Shade a row the physician still has to put start and end times into."""
    if PatternFill is None:
        return
    for column in range(1, 8):
        color = MANUAL_TIME_CELL_FILL if column in (2, 3) else MANUAL_TIME_ROW_FILL
        invoice_sheet.cell(row=row, column=column).fill = PatternFill(
            fill_type="solid", start_color=color, end_color=color
        )


def manual_time_messages_for(rows: list[ShiftEntry]) -> list[str]:
    messages: list[str] = []
    for entry in rows:
        if not entry.needs_manual_time:
            continue
        if entry.service_category == "Clinical Admin":
            messages.append(
                f"{entry.service_date.isoformat()} {entry.source} goes with a split shift with no "
                "hours on the schedule, so its row is blank and highlighted as well. Fill it in, "
                "or clear it if it does not apply."
            )
            continue
        shared_with = f" ({entry.source_cell})" if entry.source_cell else ""
        messages.append(
            f"{entry.service_date.isoformat()} {entry.source} is a split shift{shared_with} and the "
            "schedule does not say which hours are yours, so that row is blank and highlighted in "
            "the workbook for you to fill in. Do not enter time that another row already bills."
        )
    return messages


def configure_invoice_header(
    workbook,
    physician_name: str,
    first_name: str,
    last_name: str,
    msp: str,
    site: str,
    submission_date: date,
) -> None:
    invoice = workbook["Invoice"]
    invoice["B3"] = physician_name
    invoice["E3"] = f"{first_name} {last_name}".strip()
    invoice["B5"] = str(msp)
    invoice["B11"] = site
    invoice["E5"] = submission_date


def parse_submission_date(raw_value: str | None) -> date:
    if not raw_value:
        return date.today()
    return datetime.strptime(raw_value, "%Y-%m-%d").date()


def default_output_path(
    output_arg: Path | None,
    physician_name: str,
    year: int,
    month: int,
    period: str,
    site: str,
    kind: str = REGULAR_INVOICE,
) -> Path:
    suffix = " - GO Surge" if kind == SURGE_INVOICE else ""
    if output_arg:
        return output_arg.with_name(f"{output_arg.stem}{suffix}{output_arg.suffix}")
    month_name = date(year, month, 1).strftime("%b %Y")
    period_label = "1st half" if period == "first" else "2nd half"
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", physician_name).strip("_")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    base_name = f"{month_name} {period_label} - {safe_name} - {site}{suffix}"
    timestamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    candidate = OUTPUT_DIR / f"{base_name} - {timestamp}.xlsx"
    counter = 2
    while candidate.exists():
        candidate = OUTPUT_DIR / f"{base_name} - {timestamp}-{counter}.xlsx"
        counter += 1
    return candidate


def recalculate_workbook_with_excel(workbook_path: Path) -> None:
    if os.name != "nt":
        return

    powershell = shutil.which("powershell") or shutil.which("pwsh")
    if not powershell:
        return

    escaped_path = str(workbook_path).replace("'", "''")
    script = (
        "$ErrorActionPreference='Stop';"
        f"$path='{escaped_path}';"
        "$wb=$null;$excel=$null;"
        "try {"
        "  $excel = New-Object -ComObject Excel.Application;"
        "  $excel.Visible = $false;"
        "  $excel.DisplayAlerts = $false;"
        "  $wb = $excel.Workbooks.Open($path);"
        "  $excel.CalculateFullRebuild();"
        "  Start-Sleep -Milliseconds 750;"
        "  $wb.Save();"
        "  $wb.Close($true);"
        "} finally {"
        "  if ($wb -ne $null) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null }"
        "  if ($excel -ne $null) { $excel.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }"
        "}"
    )
    try:
        subprocess.run(
            [powershell, "-NoProfile", "-NonInteractive", "-Command", script],
            check=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=120,
        )
    except (OSError, subprocess.SubprocessError):
        return


def ensure_template_dir() -> None:
    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)


def template_extensions() -> tuple[str, ...]:
    return (".xlsx", ".xlsm", ".xltx", ".xltm")


def list_available_templates() -> list[Path]:
    """Workbooks that can be picked for the regular invoice."""
    ensure_template_dir()
    templates = [
        path
        for path in TEMPLATE_DIR.iterdir()
        if path.is_file() and path.suffix.lower() in template_extensions() and path != SURGE_TEMPLATE
    ]
    return sorted(templates, key=lambda path: path.name.lower())


def selected_template_override() -> Path | None:
    """The template a user explicitly picked in the Templates tab, if any."""
    if TEMPLATE_SETTINGS_FILE.exists():
        selected_name = TEMPLATE_SETTINGS_FILE.read_text(encoding="utf-8").strip()
        if selected_name:
            candidate = TEMPLATE_DIR / selected_name
            if candidate.exists():
                return candidate
    return None


def bundled_template_for_period(year: int, month: int) -> Path:
    """Pick the bundled workbook that matches the rates in force for that reporting period."""
    if (year, month) >= CURRENT_TEMPLATE_FIRST_PERIOD:
        preferred, fallback = CURRENT_TEMPLATE, LEGACY_TEMPLATE
    else:
        preferred, fallback = LEGACY_TEMPLATE, CURRENT_TEMPLATE
    if preferred.exists():
        return preferred
    return fallback


def template_period_label(year: int, month: int) -> str:
    switch_label = date(*CURRENT_TEMPLATE_FIRST_PERIOD, 1).strftime("%B %Y")
    if (year, month) >= CURRENT_TEMPLATE_FIRST_PERIOD:
        return f"current workbook, used for {switch_label} onward"
    return f"previous workbook, used for periods before {switch_label}"


def get_active_template(year: int | None = None, month: int | None = None) -> Path:
    ensure_template_dir()
    override = selected_template_override()
    if override is not None:
        return override
    if year is not None and month is not None:
        return bundled_template_for_period(year, month)
    if CURRENT_TEMPLATE.exists():
        return CURRENT_TEMPLATE
    templates = list_available_templates()
    if templates:
        return templates[0]
    return CURRENT_TEMPLATE


def set_active_template(template_name: str) -> Path:
    ensure_template_dir()
    target = TEMPLATE_DIR / Path(template_name).name
    if not target.exists():
        raise FileNotFoundError(f"Template not found: {target.name}")
    if target == SURGE_TEMPLATE:
        raise ValueError("The GO Surge workbook is only for FLEX Admission shifts, which already use it automatically.")
    TEMPLATE_SETTINGS_FILE.write_text(target.name, encoding="utf-8")
    return target


def clear_active_template() -> None:
    """Go back to picking the bundled workbook from the reporting period."""
    ensure_template_dir()
    TEMPLATE_SETTINGS_FILE.unlink(missing_ok=True)


def ensure_data_dir() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)


def default_usage_metrics() -> dict[str, object]:
    now = datetime.now().isoformat(timespec="seconds")
    return {
        "first_started_at": now,
        "last_updated_at": now,
        "counts": {key: 0 for key in USAGE_COUNTER_KEYS},
    }


def load_usage_metrics_unlocked() -> dict[str, object]:
    ensure_data_dir()
    metrics = default_usage_metrics()
    if USAGE_METRICS_FILE.exists():
        try:
            loaded = json.loads(USAGE_METRICS_FILE.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            loaded = {}
        if isinstance(loaded, dict):
            if isinstance(loaded.get("first_started_at"), str):
                metrics["first_started_at"] = loaded["first_started_at"]
            if isinstance(loaded.get("last_updated_at"), str):
                metrics["last_updated_at"] = loaded["last_updated_at"]
            loaded_counts = loaded.get("counts", {})
            if isinstance(loaded_counts, dict):
                metrics["counts"].update(
                    {
                        key: int(loaded_counts.get(key, 0))
                        for key in USAGE_COUNTER_KEYS
                    }
                )
    return metrics


def save_usage_metrics_unlocked(metrics: dict[str, object]) -> None:
    ensure_data_dir()
    payload = json.dumps(metrics, indent=2, sort_keys=True)
    temp_path = USAGE_METRICS_FILE.with_suffix(".tmp")
    temp_path.write_text(payload, encoding="utf-8")
    temp_path.replace(USAGE_METRICS_FILE)


def read_usage_metrics() -> dict[str, object]:
    with USAGE_METRICS_LOCK:
        return load_usage_metrics_unlocked()


def record_usage_event(event_name: str) -> dict[str, object]:
    if event_name not in USAGE_COUNTER_KEYS:
        raise ValueError(f"Unsupported usage event: {event_name}")
    with USAGE_METRICS_LOCK:
        metrics = load_usage_metrics_unlocked()
        counts = metrics["counts"]
        counts[event_name] = int(counts.get(event_name, 0)) + 1
        metrics["last_updated_at"] = datetime.now().isoformat(timespec="seconds")
        save_usage_metrics_unlocked(metrics)
        return metrics


def parse_hhmm(value: object) -> time | None:
    if not isinstance(value, str):
        return None
    text = value.strip()
    if not text:
        return None
    if text in ("24:00", "2400"):
        return time(0, 0)
    match = re.fullmatch(r"(\d{1,2}):?(\d{2})", text)
    if not match:
        return None
    hour, minute = int(match.group(1)), int(match.group(2))
    if hour == 24 and minute == 0:
        return time(0, 0)
    if 0 <= hour <= 23 and 0 <= minute <= 59:
        return time(hour, minute)
    return None


def format_hhmm(value: time) -> str:
    return value.strftime("%H:%M")


def load_shift_hours_unlocked() -> dict[str, tuple[time, time]]:
    ensure_data_dir()
    hours = {key: value for key, value in DEFAULT_SHIFT_HOURS.items()}
    if SHIFT_HOURS_FILE.exists():
        try:
            loaded = json.loads(SHIFT_HOURS_FILE.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            loaded = {}
        if isinstance(loaded, dict):
            for key in hours:
                entry = loaded.get(key)
                if not isinstance(entry, dict):
                    continue
                start = parse_hhmm(entry.get("start"))
                end = parse_hhmm(entry.get("end"))
                if start is not None and end is not None:
                    hours[key] = (start, end)
    return hours


def save_shift_hours_unlocked(hours: dict[str, tuple[time, time]]) -> None:
    ensure_data_dir()
    payload = {
        key: {"start": format_hhmm(start), "end": format_hhmm(end)}
        for key, (start, end) in hours.items()
    }
    text = json.dumps(payload, indent=2, sort_keys=True)
    temp_path = SHIFT_HOURS_FILE.with_suffix(".tmp")
    temp_path.write_text(text, encoding="utf-8")
    temp_path.replace(SHIFT_HOURS_FILE)


def load_shift_hours() -> dict[str, tuple[time, time]]:
    with SHIFT_HOURS_LOCK:
        return load_shift_hours_unlocked()


def save_shift_hours(hours: dict[str, tuple[time, time]]) -> None:
    with SHIFT_HOURS_LOCK:
        save_shift_hours_unlocked(hours)


def format_usage_timestamp(raw_value: object) -> str:
    if not isinstance(raw_value, str) or not raw_value:
        return "Not yet"
    try:
        parsed = datetime.fromisoformat(raw_value)
    except ValueError:
        return str(raw_value)
    return parsed.strftime("%Y-%m-%d %H:%M")


def retry_on_permission_error(operation, *, attempts: int = 6, delay_seconds: float = 0.4):
    last_error: PermissionError | None = None
    for attempt in range(1, attempts + 1):
        try:
            return operation()
        except PermissionError as exc:
            last_error = exc
            if attempt == attempts:
                raise
            time_module.sleep(delay_seconds)
    if last_error is not None:
        raise last_error
    raise RuntimeError("Retry loop exited unexpectedly.")


def print_generation_summary(result: GenerationResult) -> None:
    if result.source_tab:
        print(f"Read from workbook tab: {result.source_tab}")
        if result.other_source_tabs:
            print(f"  This month also appears on: {', '.join(result.other_source_tabs)}")
    for invoice in result.invoices:
        print(f"\n{invoice.title}: {len(invoice.rows)} rows, using template {invoice.template.name}")
        if invoice.kind == SURGE_INVOICE:
            print(f"  {SURGE_INVOICE_REMINDER}")
        for entry in invoice.rows:
            note_suffix = f" | note: {entry.note}" if entry.note else ""
            hours = (
                "enter time"
                if entry.needs_manual_time
                else f"{entry.start_time.strftime('%H:%M')}-{entry.end_time.strftime('%H:%M')}"
            )
            print(
                f"  {entry.service_date.isoformat()} | {hours} | "
                f"{entry.site_mode} | {entry.schedule_mode} | {entry.service_category} | {entry.source}{note_suffix}"
            )
        if invoice.manual_time_messages:
            print("  Split shifts that need your times:")
            for message in invoice.manual_time_messages:
                print(f"    - {message}")
    if result.unchecked_day_messages:
        print("\nPlease check:")
        for message in result.unchecked_day_messages:
            print(f"  - {message}")
    if result.adjustment_messages:
        print("\nAdjusted hours:")
        for message in result.adjustment_messages:
            print(f"  - {message}")
    if result.skipped_admin_messages:
        print("\nClinical admin skipped:")
        for message in result.skipped_admin_messages:
            print(f"  - {message}")
    for invoice in result.invoices:
        if invoice.output_path:
            print(f"\nSaved {invoice.title} workbook to:\n{invoice.output_path}")


def build_generation_options_from_args(args: argparse.Namespace) -> GenerationOptions:
    today = date.today()
    physician_name = prompt_if_missing(args.physician_name, "Physician legal name")
    first_name = prompt_if_missing(args.first_name, "First name")
    last_name = prompt_if_missing(args.last_name, "Last name")
    msp = prompt_if_missing(args.msp, "MSP #")
    site = prompt_if_missing(args.site, "Site / facility", "PAH").upper()
    year = prompt_if_missing_int(args.year, "Invoice year", today.year)
    month = prompt_if_missing_int(args.month, "Invoice month", today.month)
    period = prompt_if_missing_choice(args.period, "Period", ["first", "second"], "first")
    schedule_name = prompt_if_missing(args.schedule_name, "Name as shown on master schedule", last_name)

    aliases = filter_aliases_for_schedule_name(schedule_name, split_aliases(args.schedule_alias))
    clinical_admin_types = prompt_for_admin_types(args.clinical_admin_type)

    return GenerationOptions(
        template=args.template or bundled_template_for_period(year, month),
        master_url=args.master_url,
        physician_name=physician_name,
        first_name=first_name,
        last_name=last_name,
        msp=msp,
        site=site,
        schedule_name=schedule_name,
        schedule_aliases=aliases,
        year=year,
        month=month,
        period=period,
        clinical_admin_types=clinical_admin_types,
        clinical_admin_note=args.clinical_admin_note,
        submission_date=parse_submission_date(args.submission_date),
        output=args.output,
        dry_run=args.dry_run,
        admin_extras=ClinicalAdminExtras(
            evening_handover_minutes=args.evening_handover,
            overnight_handover_minutes=args.night_handover,
            team_stretch_handover=args.team_stretch_handover,
            day_call_prep=args.day_call_prep,
        ),
    )


def generate_invoice(options: GenerationOptions) -> GenerationResult:
    ensure_openpyxl_available()

    aliases = split_aliases(options.schedule_aliases)
    for alias in derive_default_aliases(
        options.first_name,
        options.last_name,
        options.physician_name,
        options.schedule_name,
    ):
        if alias not in aliases:
            aliases.append(alias)

    master_rows = fetch_master_rows(options.master_url)
    plan = detect_schedule_plan(master_rows) or DEFAULT_SCHEDULE_PLAN
    # One day either side of the period is read as well, so handovers and
    # overlaps are judged against the neighbouring invoice's shifts.
    parsed_shifts = parse_master_schedule(
        master_rows,
        aliases,
        options.year,
        options.month,
        options.period,
        plan=plan,
        context_days=1,
    )
    source_tab: str | None = None
    other_source_tabs: list[str] = []
    source_rows, tabs = master_rows, None
    if not any(entry.in_period for entry in parsed_shifts):
        # The tab the URL points at only carries the current schedule, so older
        # months live on archive tabs elsewhere in the same workbook.
        search = search_all_tabs(
            options.master_url,
            aliases,
            options.year,
            options.month,
            options.period,
        )
        if search.matches:
            source_tab, parsed_shifts = search.matches[0]
            other_source_tabs = [title for title, _ in search.matches[1:]]
            tabs = search.tabs
            source_rows = next(rows for title, _, rows in tabs if title == source_tab)
        else:
            raise ValueError(no_shifts_message(options, aliases, master_rows, plan, search))

    matched_shifts = [entry for entry in parsed_shifts if entry.in_period]
    context_shifts = [entry for entry in parsed_shifts if not entry.in_period]
    neighbour_shifts, unchecked_day_messages = read_missing_neighbour_days(options, aliases, source_rows, tabs)
    context_shifts += neighbour_shifts
    adjustment_messages = prevent_double_billing(matched_shifts, context_shifts)

    invoice_rows, added_admin_rows, skipped_admin_messages = build_invoice_rows(
        matched_shifts,
        options.clinical_admin_types,
        options.clinical_admin_note,
        extras=options.admin_extras,
        context_shifts=context_shifts,
        billing_dates=period_bounds(options.year, options.month, options.period),
    )
    ensure_no_double_billing(invoice_rows + context_shifts)

    result = GenerationResult(
        options=options,
        aliases_used=aliases,
        matched_shifts=matched_shifts,
        invoice_rows=invoice_rows,
        added_admin_rows=added_admin_rows,
        skipped_admin_messages=skipped_admin_messages,
        invoices=split_into_invoices(invoice_rows, options.template),
        source_tab=source_tab,
        other_source_tabs=other_source_tabs,
        adjustment_messages=adjustment_messages,
        unchecked_day_messages=unchecked_day_messages,
    )

    if options.dry_run:
        return result

    for invoice in result.invoices:
        if not invoice.template.exists():
            raise FileNotFoundError(f"Template workbook not found: {invoice.template}")
    for invoice in result.invoices:
        write_invoice_workbook(options, invoice)
    return result


def read_missing_neighbour_days(
    options: GenerationOptions,
    aliases: list[str],
    source_rows: list[list[str]],
    tabs: list[tuple[str, str, list[list[str]]]] | None,
) -> tuple[list[ShiftEntry], list[str]]:
    """Find the days either side of the period when the source tab does not have them.

    The schedule moves to a new tab from time to time, which can put the day
    before or after the period on a different tab. Without that day, time could be
    billed on both this invoice and the neighbouring one. Returns the shifts
    found, and a message for each day that could not be read.
    """
    period_first, period_last = period_bounds(options.year, options.month, options.period)
    source_plan = detect_schedule_plan(source_rows) or DEFAULT_SCHEDULE_PLAN
    known_days = {day for day, _ in schedule_days(source_rows, source_plan)}
    neighbours = (period_first - timedelta(days=1), period_last + timedelta(days=1))
    missing = [day for day in neighbours if day not in known_days]
    if not missing:
        return [], []

    found: dict[date, list[ShiftEntry]] = {}
    try:
        tabs = fetch_master_tabs(options.master_url) if tabs is None else tabs
        # Hidden tabs are usually superseded copies, so visible ones come first.
        for _, _, rows in sorted(tabs, key=lambda tab: tab[1] != "visible"):
            plan = detect_schedule_plan(rows)
            days = {day for day, _ in schedule_days(rows, plan)} if plan else set()
            for day in missing:
                if day in days and day not in found:
                    found[day] = parse_master_schedule(
                        rows, aliases, options.year, options.month, options.period, plan=plan, window=(day, day)
                    )
    except Exception:  # network, permissions, or an unreadable tab: say so rather than fail the invoice
        pass

    messages = [
        f"{day.isoformat()} could not be read from the schedule, so check that nothing on this invoice overlaps "
        "a shift you work that day."
        for day in missing
        if day not in found
    ]
    return [shift for shifts in found.values() for shift in shifts], messages


def split_into_invoices(rows: list[ShiftEntry], regular_template: Path) -> list[InvoiceFile]:
    """Sort the billed rows into the workbooks to hand in, leaving out any with no rows."""
    invoices: list[InvoiceFile] = []
    for kind, template in ((REGULAR_INVOICE, regular_template), (SURGE_INVOICE, SURGE_TEMPLATE)):
        kind_rows = [row for row in rows if row.invoice == kind]
        if kind_rows:
            invoices.append(InvoiceFile(kind, template, kind_rows, manual_time_messages_for(kind_rows)))
    return invoices


def write_invoice_workbook(options: GenerationOptions, invoice: InvoiceFile) -> None:
    """Fill in a copy of the invoice's template and record where it was saved."""
    output_path = default_output_path(
        options.output,
        options.physician_name,
        options.year,
        options.month,
        options.period,
        options.site,
        invoice.kind,
    )
    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        retry_on_permission_error(lambda: shutil.copy2(invoice.template, output_path))
    except PermissionError as exc:
        raise PermissionError(
            f"Could not create the output workbook because Windows denied access to:\n{output_path}\n"
            "This is usually caused by Excel, OneDrive, or Windows temporarily locking the file. "
            "If that workbook is already open in Excel, close it and try again."
        ) from exc

    try:
        workbook = retry_on_permission_error(lambda: load_workbook(output_path))
    except PermissionError as exc:
        raise PermissionError(
            f"Could not open the new output workbook because Windows denied access to:\n{output_path}\n"
            "This is usually caused by Excel, OneDrive, or Windows temporarily locking the file. "
            "Please try again."
        ) from exc
    configure_invoice_header(
        workbook=workbook,
        physician_name=options.physician_name,
        first_name=options.first_name,
        last_name=options.last_name,
        msp=options.msp,
        site=options.site,
        submission_date=options.submission_date,
    )
    clear_invoice_rows(workbook["Invoice"])
    write_invoice_rows(workbook["Invoice"], invoice.rows)
    workbook.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)
    try:
        retry_on_permission_error(lambda: workbook.save(output_path))
    except PermissionError as exc:
        raise PermissionError(
            f"Could not save the output workbook because Windows denied access to:\n{output_path}\n"
            "This is usually caused by Excel, OneDrive, or Windows temporarily locking the file. "
            "If that workbook is already open in Excel, close it and try again."
        ) from exc
    recalculate_workbook_with_excel(output_path)
    invoice.output_path = output_path


def month_options(selected: int | None) -> str:
    options = []
    for month_number in range(1, 13):
        month_name = date(2000, month_number, 1).strftime("%B")
        selected_attr = " selected" if month_number == selected else ""
        options.append(f'<option value="{month_number}"{selected_attr}>{month_name}</option>')
    return "\n".join(options)


def render_invoice_download(invoice: InvoiceFile) -> str:
    """One workbook's download link, and what to know before sending it in."""
    output_html = ""
    if invoice.output_path:
        output_name = invoice.output_path.name
        output_html = (
            '<p class="success">'
            f'Workbook ready: <a href="/outputs/{quote(output_name)}">{html.escape(output_name)}</a>'
            "</p>"
        )
    reminder_html = f"<p>{html.escape(SURGE_INVOICE_REMINDER)}</p>" if invoice.kind == SURGE_INVOICE else ""
    manual_time_banner = ""
    if invoice.manual_time_messages:
        manual_time_banner = (
            '<div class="alert warning"><strong>'
            f"{len(invoice.manual_time_messages)} highlighted row(s) still need start and end times."
            "</strong> These are split shifts the schedule did not put hours against. "
            "Open the workbook, fill in the shaded cells, and the invoice totals will update. "
            "Do not enter time that another row already bills."
            "</div>"
        )
    return f"<h3>{html.escape(invoice.title)}</h3>{output_html}{reminder_html}{manual_time_banner}"


def render_invoice_rows(invoice: InvoiceFile) -> str:
    """The rows one workbook bills, for checking on the results page."""
    rows = []
    for entry in invoice.rows:
        row_class = ' class="needs-time"' if entry.needs_manual_time else ""
        start_cell = "Enter time" if entry.needs_manual_time else entry.start_time.strftime("%H:%M")
        end_cell = "Enter time" if entry.needs_manual_time else entry.end_time.strftime("%H:%M")
        rows.append(
            f"<tr{row_class}>"
            f"<td>{entry.service_date.isoformat()}</td>"
            f"<td>{start_cell}</td>"
            f"<td>{end_cell}</td>"
            f"<td>{html.escape(entry.site_mode)}</td>"
            f"<td>{html.escape(entry.schedule_mode)}</td>"
            f"<td>{html.escape(entry.service_category)}</td>"
            f"<td>{html.escape(entry.note or '')}</td>"
            "</tr>"
        )
    manual_time_html = ""
    if invoice.manual_time_messages:
        manual_items = "".join(f"<li>{html.escape(message)}</li>" for message in invoice.manual_time_messages)
        manual_time_html = f"<h4>Split Shifts That Need Your Times</h4><ul>{manual_items}</ul>"
    return (
        f"<h3>{html.escape(invoice.title)} rows</h3>"
        f"<p>Built from <strong>{html.escape(invoice.template.name)}</strong>.</p>"
        '<div class="table-wrap"><table><thead><tr>'
        "<th>Date</th><th>Start</th><th>End</th><th>Mode</th><th>Schedule</th><th>Category</th><th>Notes</th>"
        "</tr></thead><tbody>"
        f"{''.join(rows)}"
        "</tbody></table></div>"
        f"{manual_time_html}"
    )


def render_form(
    values: dict[str, str] | None = None,
    errors: list[str] | None = None,
    result: GenerationResult | None = None,
    active_tab: str = "invoice",
    template_errors: list[str] | None = None,
    template_message: str | None = None,
    settings_errors: list[str] | None = None,
    settings_message: str | None = None,
    settings_values: dict[str, dict[str, str]] | None = None,
) -> str:
    values = values or {}
    errors = errors or []
    template_errors = template_errors or []
    settings_errors = settings_errors or []
    if active_tab == "templates":
        active_tab = "templates"
    elif active_tab == "advanced":
        active_tab = "advanced"
    else:
        active_tab = "invoice"
    checked_admin = set(values.get("clinical_admin_types", "").split(",")) if values.get("clinical_admin_types") else set()
    selected_month = int(values["month"]) if values.get("month", "").isdigit() else date.today().month
    period_value = values.get("period", "first")
    current_year = date.today().year
    selected_year = int(values["year"]) if values.get("year", "").isdigit() else current_year
    available_templates = list_available_templates()
    template_override = selected_template_override()
    active_template = template_override or bundled_template_for_period(selected_year, selected_month)
    active_template_name = active_template.name if active_template else "No template selected"
    template_switch_label = date(*CURRENT_TEMPLATE_FIRST_PERIOD, 1).strftime("%B %Y")
    if template_override is not None:
        template_choice_hint = (
            f"Using <strong>{html.escape(active_template_name)}</strong> for every period, "
            "because it was picked by hand in the Templates tab."
        )
    else:
        template_choice_hint = (
            f"Using <strong>{html.escape(active_template_name)}</strong>, "
            f"the {html.escape(template_period_label(selected_year, selected_month))}. "
            "The workbook is chosen from the reporting period above."
        )
    def field(name: str, default: str = "") -> str:
        return html.escape(values.get(name, default))

    def checked(name: str) -> str:
        return " checked" if name in checked_admin else ""

    def flag(name: str) -> str:
        return " checked" if values.get(name) else ""

    def flag_on_by_default(name: str) -> str:
        # Ticked on a fresh form; after a submit, it shows what was sent.
        return " checked" if values.get(name, "1") else ""

    def alert_html(messages: list[str], title: str = "Please fix:") -> str:
        if not messages:
            return ""
        items = "".join(f"<li>{html.escape(message)}</li>" for message in messages)
        return f'<div class="alert error"><strong>{html.escape(title)}</strong><ul>{items}</ul></div>'

    error_html = alert_html(errors)
    template_error_html = alert_html(template_errors)
    template_success_html = (
        f'<div class="alert success"><strong>{html.escape(template_message)}</strong></div>' if template_message else ""
    )

    result_html = ""
    if result:
        source_tab_html = ""
        if result.source_tab:
            also = ""
            if result.other_source_tabs:
                also = " This month also appears on: " + html.escape(", ".join(result.other_source_tabs)) + "."
            source_tab_html = (
                "<p>That month was not on the selected tab, so it was read from the archived tab "
                f"<strong>{html.escape(result.source_tab)}</strong>.{also}</p>"
            )
        unchecked_html = "".join(
            f'<div class="alert warning">{html.escape(message)}</div>' for message in result.unchecked_day_messages
        )
        skipped_html = ""
        if result.adjustment_messages:
            adjustment_items = "".join(f"<li>{html.escape(message)}</li>" for message in result.adjustment_messages)
            skipped_html += f"<h3>Adjusted Hours</h3><ul>{adjustment_items}</ul>"
        if result.skipped_admin_messages:
            skipped_items = "".join(f"<li>{html.escape(message)}</li>" for message in result.skipped_admin_messages)
            skipped_html += f"<h3>Skipped Clinical Admin</h3><ul>{skipped_items}</ul>"
        result_html = (
            '<section class="panel results">'
            f"<h2>Generated {'Invoice' if len(result.invoices) == 1 else f'{len(result.invoices)} Invoices'}</h2>"
            # Every download comes before any table, so a second one is not missed below a long list of rows.
            f"{''.join(render_invoice_download(invoice) for invoice in result.invoices)}"
            f"{unchecked_html}"
            f"{source_tab_html}"
            f"<p>Matched {len(result.matched_shifts)} source shifts and added {len(result.added_admin_rows)} clinical admin rows.</p>"
            f"{''.join(render_invoice_rows(invoice) for invoice in result.invoices)}"
            f"{skipped_html}"
            "</section>"
        )

    auto_checked_attr = " checked" if template_override is None else ""
    auto_status = '<span class="active-pill">Active</span>' if template_override is None else ""
    template_cards = [
        '<label class="template-option">'
        f'<span class="template-option-main"><input type="radio" name="template_name" value="{AUTO_TEMPLATE_CHOICE}"{auto_checked_attr}>'
        f'<span><strong>Match the reporting period</strong><span class="badge">Recommended</span>{auto_status}'
        '<span class="template-meta">Picks the bundled workbook that matches the rates in force for the month being invoiced.</span>'
        "</span></span></label>"
    ]
    for template_path in available_templates:
        template_name = template_path.name
        download_url = f"/template-files/{quote(template_name)}"
        if template_path == CURRENT_TEMPLATE:
            badge = '<span class="badge">Bundled default</span>'
            meta = f"Used automatically for reporting periods from {template_switch_label} onward."
        elif template_path == LEGACY_TEMPLATE:
            badge = '<span class="badge">Bundled, earlier periods</span>'
            meta = f"Used automatically for reporting periods before {template_switch_label}."
        else:
            badge = ""
            meta = "Stored in the app and available to all users of this deployment."
        status = (
            '<span class="active-pill">Active</span>'
            if template_override is not None and template_path == template_override
            else ""
        )
        checked_attr = " checked" if template_override is not None and template_path == template_override else ""
        template_cards.append(
            '<label class="template-option">'
            f'<span class="template-option-main"><input type="radio" name="template_name" value="{html.escape(template_name)}"{checked_attr}>'
            f'<span><strong>{html.escape(template_name)}</strong>{badge}{status}<span class="template-meta">{html.escape(meta)}</span></span></span>'
            f'<a href="{download_url}">Download</a>'
            "</label>"
        )
    if SURGE_TEMPLATE.exists():
        template_cards.append(
            '<div class="template-option">'
            f'<span><strong>{html.escape(SURGE_TEMPLATE.name)}</strong><span class="badge">FLEX Admission only</span>'
            '<span class="template-meta">Always used for the separate GO Surge invoice, whatever is picked above.</span></span>'
            f'<a href="/template-files/{quote(SURGE_TEMPLATE.name)}">Download</a>'
            "</div>"
        )
    template_list_html = "".join(template_cards) or "<p>No templates are currently available. Upload one below to get started.</p>"
    invoice_panel = f"""
      <form class="panel" method="post" action="/generate" enctype="multipart/form-data">
        {error_html}
        <h2>Invoice Details</h2>
        <div class="two">
          <label>Physician Legal Name
            <input name="physician_name" value="{field('physician_name')}" required>
          </label>
          <label>MSP #
            <input name="msp" value="{field('msp')}" required>
          </label>
        </div>
        <div class="two">
          <label>First Name
            <input name="first_name" value="{field('first_name')}" required>
          </label>
          <label>Last Name
            <input name="last_name" value="{field('last_name')}" required>
          </label>
        </div>
        <div class="two">
          <label>Site / Facility
            <input name="site" value="{field('site', 'PAH')}" required>
          </label>
          <label>Name on Master Schedule
            <input name="schedule_name" value="{field('schedule_name')}" required>
            <span class="hint">Match the spreadsheet exactly. Usually last name only, unless the schedule uses a more specific name like "Johal, S".</span>
          </label>
        </div>
        <label>Extra Schedule Aliases
          <textarea name="schedule_aliases" placeholder="Optional. Separate aliases with ;">{field('schedule_aliases')}</textarea>
        </label>
        <div class="section-title">Reporting Period</div>
        <div class="two">
          <label>Year
            <input name="year" type="number" value="{field('year', str(current_year))}" required>
          </label>
          <label>Month
            <select name="month">{month_options(selected_month)}</select>
          </label>
        </div>
        <div class="two">
          <label>Half of Month
            <select name="period">
              <option value="first"{' selected' if period_value == 'first' else ''}>1 to 15</option>
              <option value="second"{' selected' if period_value == 'second' else ''}>16 to month end</option>
            </select>
          </label>
          <label>Submission Date
            <input name="submission_date" type="date" value="{field('submission_date', date.today().isoformat())}">
          </label>
        </div>
        <div class="section-title">Clinical Admin</div>
        <p class="hint">Optional unscheduled clinical admin. A handover is left off automatically when you are already on shift at that time.</p>
        <div class="checks single">
          <label class="check"><input type="checkbox" name="evening_handover" value="1"{flag_on_by_default('evening_handover')}><span>Evening shift handover<span class="hint">{HANDOVER_MINUTES} min, 16:45&ndash;17:00, just before each evening shift</span></span></label>
          <label class="check"><input type="checkbox" name="night_handover" value="1"{flag_on_by_default('night_handover')}><span>Night shift handover<span class="hint">{HANDOVER_MINUTES} min, 07:00&ndash;07:15, just after each night shift</span></span></label>
          <label class="check"><input type="checkbox" name="team_stretch_handover" value="1"{flag('team_stretch_handover')}><span>Team day stretch handover<span class="hint">1 h, 18:00&ndash;19:00, the day before your team days start and on the last day. Moves to 15:30&ndash;16:30 if you are on an evening shift then, or 22:00&ndash;23:00 if on VIRTUAL.</span></span></label>
          <label class="check"><input type="checkbox" name="day_call_prep" value="1"{flag('day_call_prep')}><span>Day call prep<span class="hint">06:00&ndash;06:30 before each *C day: printing day lists and billing sheets</span></span></label>
        </div>
        <p class="hint">{ADMIN_MINUTES}-minute clinical admin: checking a box adds one {ADMIN_MINUTES}-minute entry after each shift of that type. After a night shift handover it follows the handover instead (07:15&ndash;07:30), noted as {ADMIN_AFTER_HANDOVER_NOTE}. If it would overlap another billed interval, it is skipped automatically. FLEX Admission shifts cannot bill clinical admin.</p>
        <div class="checks">
          <label class="check"><input type="checkbox" name="clinical_admin_type" value="scheduled"{checked('scheduled')}>Scheduled / Team</label>
          <label class="check"><input type="checkbox" name="clinical_admin_type" value="evening"{checked('evening')}>Evening</label>
          <label class="check"><input type="checkbox" name="clinical_admin_type" value="overnight"{checked('overnight')}>Overnight</label>
          <label class="check"><input type="checkbox" name="clinical_admin_type" value="admit"{checked('admit')}>ADMIT</label>
          <label class="check"><input type="checkbox" name="clinical_admin_type" value="virtual"{checked('virtual')}>VIRTUAL</label>
        </div>
        <label>Clinical Admin Note
          <input name="clinical_admin_note" value="{field('clinical_admin_note', DEFAULT_CLINICAL_ADMIN_NOTE)}">
        </label>
        <div class="section-title">Sources</div>
        <label>Master Schedule URL
          <input name="master_url" value="{field('master_url', DEFAULT_MASTER_URL)}" required>
        </label>
        <p class="hint">{template_choice_hint} Change it in the Templates tab if needed.</p>
        <div class="actions">
          <button type="submit">Generate Workbook</button>
          <button class="ghost" type="button" onclick="window.location='/'">Reset</button>
        </div>
      </form>
    """

    invoice_side_panel = result_html or (
        '<section class="panel"><h2>How It Works</h2>'
        "<p>The app reads the live Google Sheets schedule, matches your name or aliases for the selected half-month, fills the active invoice template, and saves the workbook into the local outputs folder.</p>"
        "<p>If you worked any FLEX Admission shifts, you get two workbooks: your regular invoice, and a separate GO Surge invoice holding only those shifts.</p>"
        "<p><strong>You must enable editing and exit Protected View for the spreadsheet to work properly.</strong></p>"
        "<p>Use aliases when the master sheet uses abbreviations or a slightly different spelling for your name.</p>"
        "<p>This tool is intended for PAH hospitalists. Other sites may work, but they have not been tested yet.</p>"
        "</section>"
    )

    templates_panel = f"""
      <section class="panel">
        {template_error_html}
        {template_success_html}
        <h2>Templates</h2>
        <p class="hint">By default the app picks the workbook that matches the month being invoiced, because the department raised the after-hours rates from {html.escape(template_switch_label)}. Most people should leave this alone.</p>
        <div class="template-current">
          <span class="section-title">Current Active Template</span>
          <strong>{html.escape(template_override.name if template_override else "Match the reporting period")}</strong>
          <span class="template-meta">{html.escape(template_switch_label)} onward: {html.escape(CURRENT_TEMPLATE.name)}</span>
          <span class="template-meta">Before {html.escape(template_switch_label)}: {html.escape(LEGACY_TEMPLATE.name)}</span>
        </div>
        <form method="post" action="/templates/select">
          <div class="template-list">{template_list_html}</div>
          <div class="actions">
            <button type="submit">Use Selected Template</button>
          </div>
        </form>
        <div class="section-title">Upload Another Template</div>
        <form method="post" action="/templates/upload" enctype="multipart/form-data">
          <label>Template Workbook
            <input name="template_file" type="file" accept=".xlsx,.xlsm,.xltx,.xltm" required>
          </label>
          <p class="hint">Uploading here stores the workbook in the app and makes it available in the list above.</p>
          <div class="actions">
            <button type="submit">Upload and Use Template</button>
          </div>
        </form>
      </section>
    """

    templates_side_panel = (
        '<section class="panel"><h2>Template Notes</h2>'
        f"<p>The department reissued the invoice workbook for {html.escape(template_switch_label)} onward, with higher after-hours rates.</p>"
        "<p>Both bundled workbooks stay here. Leaving the choice on <strong>Match the reporting period</strong> means an "
        "invoice for an earlier month still bills at the rates that applied then.</p>"
        "<p>Picking one workbook by hand, or uploading your own, overrides that for every period until you switch back.</p>"
        "<p>FLEX Admission shifts always go on the separate GO Surge workbook, so these choices do not affect them.</p>"
        "<p>This is intended for PAH hospitalists. Other sites may work, but they have not been tested yet.</p>"
        "</section>"
    )

    saved_shift_hours = load_shift_hours()
    shift_hours_display: dict[str, dict[str, str]] = {}
    for key, (start, end) in saved_shift_hours.items():
        shift_hours_display[key] = {
            "start": format_hhmm(start),
            "end": format_hhmm(end),
        }
    if settings_values:
        for key in shift_hours_display:
            override = settings_values.get(key)
            if isinstance(override, dict):
                if "start" in override:
                    shift_hours_display[key]["start"] = override["start"]
                if "end" in override:
                    shift_hours_display[key]["end"] = override["end"]

    settings_error_html = alert_html(settings_errors)
    settings_success_html = (
        f'<div class="alert success"><strong>{html.escape(settings_message)}</strong></div>'
        if settings_message
        else ""
    )

    setting_rows_html = []
    for key, label in SHIFT_HOURS_LABELS.items():
        default_start, default_end = DEFAULT_SHIFT_HOURS[key]
        current = shift_hours_display[key]
        default_note = f"Default: {format_hhmm(default_start)}–{format_hhmm(default_end)}"
        setting_rows_html.append(
            '<div class="shift-row">'
            f'<div class="shift-label"><strong>{html.escape(label)}</strong>'
            f'<span class="shift-meta">{html.escape(default_note)}</span></div>'
            '<div class="shift-inputs">'
            '<label>Start'
            f'<input type="text" inputmode="numeric" pattern="([01]?[0-9]|2[0-3]):[0-5][0-9]" placeholder="HH:MM" maxlength="5" name="{html.escape(key)}_start" value="{html.escape(current["start"])}" required>'
            '</label>'
            '<label>End'
            f'<input type="text" inputmode="numeric" pattern="([01]?[0-9]|2[0-3]):[0-5][0-9]" placeholder="HH:MM" maxlength="5" name="{html.escape(key)}_end" value="{html.escape(current["end"])}" required>'
            '</label>'
            '</div>'
            '</div>'
        )
    settings_rows_html = "".join(setting_rows_html)

    advanced_panel = f"""
      <section class="panel">
        {settings_error_html}
        {settings_success_html}
        <h2>Advanced Settings</h2>
        <p class="hint">Customize the billed hours for each shift type. Times use 24-hour format. For shifts that end at midnight, enter <code>00:00</code> as the end time.</p>
        <form method="post" action="/settings/shifts">
          <div class="shift-grid">
            {settings_rows_html}
          </div>
          <div class="actions">
            <button type="submit">Save Shift Hours</button>
            <button class="ghost" type="submit" name="reset" value="1">Reset to Defaults</button>
          </div>
        </form>
      </section>
    """

    advanced_side_panel = (
        '<section class="panel"><h2>Notes</h2>'
        "<p>Day shift hours are used for regular team shifts, including Team 10.</p>"
        "<p>Day shift on-call hours apply only when the schedule entry is marked with <code>*C</code> after the name.</p>"
        "<p>Evening hours act as a fallback: if the schedule cell specifies a time range (e.g. <code>1700-2300</code>), that explicit range is used instead.</p>"
        "<p>FLEX Admission, ADMIT and VIRTUAL shifts use these hours unless the cell itself specifies otherwise, "
        "such as <code>Gu 0730-1100</code> for a part shift.</p>"
        "</section>"
    )

    if active_tab == "invoice":
        main_content = f'<div class="grid">{invoice_panel}{invoice_side_panel}</div>'
    elif active_tab == "templates":
        main_content = f'<div class="grid">{templates_panel}{templates_side_panel}</div>'
    else:
        main_content = f'<div class="grid">{advanced_panel}{advanced_side_panel}</div>'

    return f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Hospitalist Invoice Generator</title>
  <style>
    :root {{
      --bg: #f4efe4;
      --panel: #fffaf0;
      --ink: #1f2a2e;
      --muted: #5e6a6f;
      --accent: #0f766e;
      --accent-soft: #d7efe8;
      --border: #d4c8b4;
      --error: #8f2d2d;
      --error-bg: #f9e1e1;
      --shadow: 0 22px 50px rgba(55, 46, 32, 0.12);
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: "Segoe UI", Tahoma, sans-serif;
      background:
        radial-gradient(circle at top left, rgba(15, 118, 110, 0.14), transparent 32%),
        linear-gradient(180deg, #efe6d5 0%, var(--bg) 38%, #f8f5ee 100%);
      color: var(--ink);
    }}
    .shell {{
      max-width: 1180px;
      margin: 0 auto;
      padding: 28px 20px 48px;
    }}
    .hero {{
      padding: 18px 0 8px;
    }}
    .hero h1 {{
      margin: 0 0 10px;
      font-size: clamp(2rem, 4vw, 3.3rem);
      line-height: 1;
      letter-spacing: -0.03em;
    }}
    .hero p {{
      margin: 0;
      max-width: 760px;
      color: var(--muted);
      font-size: 1rem;
    }}
    .tabs {{
      display: inline-flex;
      gap: 10px;
      margin-top: 24px;
      padding: 8px;
      border: 1px solid var(--border);
      border-radius: 999px;
      background: rgba(255, 250, 240, 0.72);
      box-shadow: var(--shadow);
    }}
    .tab-link {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-width: 170px;
      padding: 12px 16px;
      border-radius: 999px;
      color: var(--muted);
      font-weight: 700;
      text-decoration: none;
    }}
    .tab-link.active {{
      background: var(--accent);
      color: #fff;
      box-shadow: 0 10px 24px rgba(15, 118, 110, 0.18);
    }}
    .grid {{
      display: grid;
      grid-template-columns: minmax(320px, 440px) minmax(0, 1fr);
      gap: 22px;
      align-items: start;
      margin-top: 24px;
    }}
    .footer-note {{
      margin-top: 26px;
      text-align: center;
      color: var(--muted);
      font-size: 0.86rem;
      letter-spacing: 0.02em;
    }}
    .panel {{
      background: rgba(255, 250, 240, 0.94);
      border: 1px solid var(--border);
      border-radius: 24px;
      padding: 22px;
      box-shadow: var(--shadow);
      backdrop-filter: blur(6px);
    }}
    .panel h2 {{
      margin: 0 0 18px;
      font-size: 1.2rem;
    }}
    .section-title {{
      margin: 20px 0 8px;
      font-size: 0.9rem;
      text-transform: uppercase;
      letter-spacing: 0.08em;
      color: var(--muted);
    }}
    .two {{
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 12px;
    }}
    label {{
      display: block;
      margin-bottom: 12px;
      font-weight: 600;
      font-size: 0.95rem;
    }}
    input, textarea, select {{
      width: 100%;
      margin-top: 6px;
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 12px 14px;
      font: inherit;
      color: var(--ink);
      background: #fffdf8;
    }}
    textarea {{
      min-height: 90px;
      resize: vertical;
    }}
    .checks {{
      display: grid;
      gap: 10px;
      grid-template-columns: 1fr 1fr;
      margin: 10px 0 18px;
    }}
    .check {{
      display: flex;
      align-items: center;
      gap: 10px;
      padding: 12px 14px;
      border: 1px solid var(--border);
      border-radius: 16px;
      background: #fffdf8;
      font-weight: 500;
    }}
    .check input {{
      width: auto;
      margin: 0;
      transform: scale(1.15);
    }}
    .checks.single {{
      grid-template-columns: 1fr;
    }}
    .check .hint {{
      display: block;
      margin: 2px 0 0;
      font-size: 0.84rem;
    }}
    .actions {{
      display: flex;
      gap: 12px;
      flex-wrap: wrap;
      margin-top: 18px;
    }}
    button {{
      border: 0;
      border-radius: 999px;
      padding: 13px 18px;
      font: inherit;
      font-weight: 700;
      cursor: pointer;
      background: var(--accent);
      color: white;
      box-shadow: 0 10px 24px rgba(15, 118, 110, 0.22);
    }}
    .ghost {{
      background: var(--accent-soft);
      color: var(--accent);
      box-shadow: none;
    }}
    .alert {{
      border-radius: 16px;
      padding: 14px 16px;
      margin-bottom: 16px;
    }}
    .error {{
      border: 1px solid #e0aaaa;
      background: var(--error-bg);
      color: var(--error);
    }}
    .success {{
      padding: 12px 14px;
      border-radius: 14px;
      background: var(--accent-soft);
    }}
    .success a {{
      color: var(--accent);
      font-weight: 700;
    }}
    .alert.success {{
      border: 1px solid #add9ce;
      background: var(--accent-soft);
      color: var(--accent);
    }}
    .alert.warning {{
      border: 1px solid #e3c069;
      background: #fdf4dd;
      color: #7a5600;
    }}
    tr.needs-time td {{
      background: #fdf4dd;
    }}
    tr.needs-time td:nth-child(2),
    tr.needs-time td:nth-child(3) {{
      background: #f8e2a8;
      font-weight: 700;
      color: #7a5600;
    }}
    .table-wrap {{
      overflow: auto;
      border: 1px solid var(--border);
      border-radius: 18px;
      background: white;
    }}
    .shift-grid {{
      display: flex;
      flex-direction: column;
      gap: 14px;
      margin-top: 6px;
    }}
    .shift-row {{
      display: flex;
      flex-direction: column;
      gap: 10px;
      padding: 12px 14px;
      border: 1px solid var(--border);
      border-radius: 14px;
      background: rgba(255, 255, 255, 0.6);
    }}
    .shift-label {{
      display: flex;
      flex-direction: column;
      gap: 2px;
    }}
    .shift-meta {{
      font-size: 0.82rem;
      color: var(--muted);
    }}
    .shift-inputs {{
      display: grid;
      grid-template-columns: minmax(0, 1fr) minmax(0, 1fr);
      gap: 10px;
    }}
    .shift-inputs label {{
      font-size: 0.82rem;
      color: var(--muted);
    }}
    .shift-inputs input[type="text"] {{
      width: 100%;
      min-width: 0;
      font-variant-numeric: tabular-nums;
    }}
    table {{
      width: 100%;
      border-collapse: collapse;
      min-width: 720px;
    }}
    th, td {{
      padding: 11px 12px;
      border-bottom: 1px solid #ece3d4;
      text-align: left;
      font-size: 0.93rem;
    }}
    th {{
      position: sticky;
      top: 0;
      background: #f8f2e7;
    }}
    .hint {{
      color: var(--muted);
      font-size: 0.9rem;
      margin-top: -4px;
      margin-bottom: 10px;
    }}
    .template-current {{
      display: grid;
      gap: 6px;
      padding: 16px;
      margin-bottom: 18px;
      border: 1px solid var(--border);
      border-radius: 18px;
      background: #fffdf8;
    }}
    .template-list {{
      display: grid;
      gap: 12px;
    }}
    .template-option {{
      display: flex;
      align-items: start;
      justify-content: space-between;
      gap: 14px;
      padding: 14px 16px;
      border: 1px solid var(--border);
      border-radius: 18px;
      background: #fffdf8;
      font-weight: 500;
    }}
    .template-option-main {{
      display: flex;
      gap: 12px;
      align-items: start;
    }}
    .template-option input {{
      width: auto;
      margin: 2px 0 0;
      transform: scale(1.15);
    }}
    .template-option a {{
      color: var(--accent);
      font-weight: 700;
      white-space: nowrap;
    }}
    .template-meta {{
      display: block;
      margin-top: 6px;
      color: var(--muted);
      font-size: 0.88rem;
      font-weight: 400;
    }}
    .badge,
    .active-pill {{
      display: inline-flex;
      align-items: center;
      margin-left: 8px;
      padding: 4px 8px;
      border-radius: 999px;
      font-size: 0.76rem;
      font-weight: 700;
    }}
    .badge {{
      background: #efe4bb;
      color: #705200;
    }}
    .active-pill {{
      background: var(--accent-soft);
      color: var(--accent);
    }}
    @media (max-width: 900px) {{
      .grid {{
        grid-template-columns: 1fr;
      }}
      .checks, .two {{
        grid-template-columns: 1fr;
      }}
      .tabs {{
        display: flex;
      }}
      .tab-link {{
        min-width: 0;
        flex: 1;
      }}
      .template-option {{
        flex-direction: column;
      }}
    }}
  </style>
</head>
<body>
  <div class="shell">
    <div class="hero">
      <h1>Hospitalist Invoice Generator</h1>
      <p>Generate invoice workbooks from the live master schedule, then switch templates in one place when the standard workbook changes.</p>
    </div>
    <div class="tabs">
      <a class="tab-link{' active' if active_tab == 'invoice' else ''}" href="/?tab=invoice">Generate Invoice</a>
      <a class="tab-link{' active' if active_tab == 'templates' else ''}" href="/?tab=templates">Templates</a>
      <a class="tab-link{' active' if active_tab == 'advanced' else ''}" href="/?tab=advanced">Advanced Settings</a>
    </div>
    {main_content}
    <div class="footer-note">Created by Dr Bobby Gu</div>
  </div>
</body>
</html>"""


def collect_form_value(data: dict[str, list[str]], key: str, default: str = "") -> str:
    values = data.get(key)
    if not values:
        return default
    return values[0].strip()


def build_options_from_form(data: dict[str, list[str]], uploaded_template_path: Path | None = None) -> GenerationOptions:
    physician_name = collect_form_value(data, "physician_name")
    first_name = collect_form_value(data, "first_name")
    last_name = collect_form_value(data, "last_name")
    msp = collect_form_value(data, "msp")
    site = collect_form_value(data, "site", "PAH").upper()
    schedule_name = collect_form_value(data, "schedule_name")
    aliases = filter_aliases_for_schedule_name(
        schedule_name,
        split_aliases([collect_form_value(data, "schedule_aliases")]),
    )
    year_raw = collect_form_value(data, "year", str(date.today().year))
    month_raw = collect_form_value(data, "month", str(date.today().month))
    period = collect_form_value(data, "period", "first")
    admin_types = parse_admin_type_values(data.get("clinical_admin_type", []))
    admin_extras = ClinicalAdminExtras(
        evening_handover_minutes=handover_minutes_from_form(collect_form_value(data, "evening_handover")),
        overnight_handover_minutes=handover_minutes_from_form(collect_form_value(data, "night_handover")),
        team_stretch_handover=bool(collect_form_value(data, "team_stretch_handover")),
        day_call_prep=bool(collect_form_value(data, "day_call_prep")),
    )

    missing = []
    for label, value in [
        ("Physician legal name", physician_name),
        ("First name", first_name),
        ("Last name", last_name),
        ("MSP #", msp),
        ("Site / facility", site),
        ("Name on master schedule", schedule_name),
    ]:
        if not value:
            missing.append(f"{label} is required.")
    if period not in {"first", "second"}:
        missing.append("Period must be first or second half of the month.")
    if missing:
        raise ValueError("\n".join(missing))

    try:
        year = int(year_raw)
        month = int(month_raw)
    except ValueError as exc:
        raise ValueError("Year and month must be valid numbers.") from exc
    if month < 1 or month > 12:
        raise ValueError("Month must be between 1 and 12.")

    template_path = uploaded_template_path or get_active_template(year, month)
    if template_path is None:
        raise ValueError("Template workbook not found.")
    master_url = collect_form_value(data, "master_url", DEFAULT_MASTER_URL)
    submission_date = parse_submission_date(collect_form_value(data, "submission_date", date.today().isoformat()))
    clinical_admin_note = collect_form_value(data, "clinical_admin_note", DEFAULT_CLINICAL_ADMIN_NOTE)

    return GenerationOptions(
        template=template_path,
        master_url=master_url,
        physician_name=physician_name,
        first_name=first_name,
        last_name=last_name,
        msp=msp,
        site=site,
        schedule_name=schedule_name,
        schedule_aliases=aliases,
        year=year,
        month=month,
        period=period,
        clinical_admin_types=admin_types,
        clinical_admin_note=clinical_admin_note,
        submission_date=submission_date,
        admin_extras=admin_extras,
    )


def handover_minutes_from_form(raw_value: str) -> int:
    # A ticked box sends "1". "0" is what the old None option sent, so a page
    # loaded before the checkbox change still means no handover.
    return HANDOVER_MINUTES if raw_value not in ("", "0") else 0


def form_values_from_request_data(data: dict[str, list[str]]) -> dict[str, str]:
    values = {
        "physician_name": collect_form_value(data, "physician_name"),
        "first_name": collect_form_value(data, "first_name"),
        "last_name": collect_form_value(data, "last_name"),
        "msp": collect_form_value(data, "msp"),
        "site": collect_form_value(data, "site", "PAH"),
        "schedule_name": collect_form_value(data, "schedule_name"),
        "schedule_aliases": collect_form_value(data, "schedule_aliases"),
        "year": collect_form_value(data, "year", str(date.today().year)),
        "month": collect_form_value(data, "month", str(date.today().month)),
        "period": collect_form_value(data, "period", "first"),
        "submission_date": collect_form_value(data, "submission_date", date.today().isoformat()),
        "clinical_admin_note": collect_form_value(data, "clinical_admin_note", DEFAULT_CLINICAL_ADMIN_NOTE),
        "master_url": collect_form_value(data, "master_url", DEFAULT_MASTER_URL),
        "clinical_admin_types": ",".join(data.get("clinical_admin_type", [])),
        "evening_handover": collect_form_value(data, "evening_handover"),
        "night_handover": collect_form_value(data, "night_handover"),
        "team_stretch_handover": collect_form_value(data, "team_stretch_handover"),
        "day_call_prep": collect_form_value(data, "day_call_prep"),
    }
    return values


def save_uploaded_template(filename: str, content: bytes, destination_dir: Path | None = None) -> Path | None:
    filename = Path(filename).name
    if not filename:
        return None

    if not content:
        return None

    upload_dir = destination_dir or (OUTPUT_DIR / "_uploads")
    upload_dir.mkdir(parents=True, exist_ok=True)
    suffix = Path(filename).suffix or ".xlsx"
    if destination_dir:
        stem = Path(filename).stem
        safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", stem).strip("._") or "template"
        target = upload_dir / f"{safe_stem}{suffix}"
        counter = 2
        while target.exists():
            target = upload_dir / f"{safe_stem}-{counter}{suffix}"
            counter += 1
    else:
        target = upload_dir / f"template-{uuid4().hex}{suffix}"
    target.write_bytes(content)
    return target


def parse_form_payload(handler: BaseHTTPRequestHandler) -> ParsedFormData:
    content_type = handler.headers.get("Content-Type", "")
    if content_type.startswith("multipart/form-data"):
        content_length = int(handler.headers.get("Content-Length", "0"))
        body = handler.rfile.read(content_length)
        message = BytesParser(policy=policy.default).parsebytes(
            b"Content-Type: " + content_type.encode("utf-8") + b"\r\n"
            b"MIME-Version: 1.0\r\n\r\n" + body
        )
        values: dict[str, list[str]] = {}
        uploaded_template_path: Path | None = None
        for part in message.iter_parts():
            key = part.get_param("name", header="content-disposition")
            if not key:
                continue
            filename = part.get_filename()
            content = part.get_payload(decode=True) or b""
            if filename:
                if key == "template_file" and uploaded_template_path is None:
                    uploaded_template_path = save_uploaded_template(filename, content)
                continue
            charset = part.get_content_charset() or "utf-8"
            values.setdefault(key, []).append(content.decode(charset))
        return ParsedFormData(values=values, uploaded_template_path=uploaded_template_path)

    content_length = int(handler.headers.get("Content-Length", "0"))
    body = handler.rfile.read(content_length).decode("utf-8")
    return ParsedFormData(values=parse_qs(body, keep_blank_values=True))


class InvoiceRequestHandler(BaseHTTPRequestHandler):
    server_version = "HospitalistInvoiceHTTP/1.0"

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/":
            record_usage_event("page_views")
            requested_tab = parse_qs(parsed.query).get("tab", ["invoice"])[0]
            if requested_tab not in ("invoice", "templates", "advanced"):
                requested_tab = "invoice"
            self.respond_html(render_form(active_tab=requested_tab))
            return
        if parsed.path.startswith("/template-files/"):
            self.serve_template_file(parsed.path.removeprefix("/template-files/"))
            return
        if parsed.path.startswith("/outputs/"):
            self.serve_output_file(parsed.path.removeprefix("/outputs/"))
            return
        self.send_error(HTTPStatus.NOT_FOUND, "Page not found.")

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/generate":
            self.handle_generate()
            return
        if parsed.path == "/templates/select":
            self.handle_template_select()
            return
        if parsed.path == "/templates/upload":
            self.handle_template_upload()
            return
        if parsed.path == "/settings/shifts":
            self.handle_settings_shifts()
            return
        self.send_error(HTTPStatus.NOT_FOUND, "Page not found.")

    def handle_generate(self) -> None:
        payload = parse_form_payload(self)
        values = form_values_from_request_data(payload.values)
        record_usage_event("invoice_attempts")

        try:
            options = build_options_from_form(payload.values, payload.uploaded_template_path)
            result = generate_invoice(options)
            record_usage_event("invoice_successes")
            self.respond_html(render_form(values=values, result=result, active_tab="invoice"))
        except Exception as exc:  # noqa: BLE001
            record_usage_event("invoice_failures")
            errors = str(exc).splitlines() or [str(exc)]
            self.respond_html(
                render_form(values=values, errors=errors, active_tab="invoice"),
                status=HTTPStatus.BAD_REQUEST,
            )
        finally:
            if payload.uploaded_template_path and payload.uploaded_template_path.exists():
                payload.uploaded_template_path.unlink(missing_ok=True)

    def handle_template_select(self) -> None:
        payload = parse_form_payload(self)
        template_name = collect_form_value(payload.values, "template_name")

        try:
            if not template_name:
                raise ValueError("Please select a template first.")
            if template_name == AUTO_TEMPLATE_CHOICE:
                clear_active_template()
                record_usage_event("template_selects")
                message = "Templates now follow the reporting period again."
            else:
                active_template = set_active_template(template_name)
                record_usage_event("template_selects")
                message = f"Active template changed to {active_template.name} for every reporting period."
            self.respond_html(
                render_form(
                    active_tab="templates",
                    template_message=message,
                )
            )
        except Exception as exc:  # noqa: BLE001
            errors = str(exc).splitlines() or [str(exc)]
            self.respond_html(
                render_form(active_tab="templates", template_errors=errors),
                status=HTTPStatus.BAD_REQUEST,
            )
        finally:
            if payload.uploaded_template_path and payload.uploaded_template_path.exists():
                payload.uploaded_template_path.unlink(missing_ok=True)

    def handle_template_upload(self) -> None:
        payload = parse_form_payload(self)

        try:
            if payload.uploaded_template_path is None or not payload.uploaded_template_path.exists():
                raise ValueError("Please choose a template workbook to upload.")
            suffix = payload.uploaded_template_path.suffix.lower()
            if suffix not in template_extensions():
                raise ValueError("Template must be an Excel workbook (.xlsx, .xlsm, .xltx, or .xltm).")
            uploaded_template = save_uploaded_template(
                payload.uploaded_template_path.name,
                payload.uploaded_template_path.read_bytes(),
                destination_dir=TEMPLATE_DIR,
            )
            if uploaded_template is None:
                raise ValueError("Template upload failed.")
            set_active_template(uploaded_template.name)
            record_usage_event("template_uploads")
            self.respond_html(
                render_form(
                    active_tab="templates",
                    template_message=f"Uploaded and activated {uploaded_template.name}.",
                )
            )
        except Exception as exc:  # noqa: BLE001
            errors = str(exc).splitlines() or [str(exc)]
            self.respond_html(
                render_form(active_tab="templates", template_errors=errors),
                status=HTTPStatus.BAD_REQUEST,
            )
        finally:
            if payload.uploaded_template_path and payload.uploaded_template_path.exists():
                payload.uploaded_template_path.unlink(missing_ok=True)

    def handle_settings_shifts(self) -> None:
        payload = parse_form_payload(self)
        try:
            if collect_form_value(payload.values, "reset"):
                hours = {key: value for key, value in DEFAULT_SHIFT_HOURS.items()}
                save_shift_hours(hours)
                self.respond_html(
                    render_form(
                        active_tab="advanced",
                        settings_message="Shift hours reset to defaults.",
                    )
                )
                return

            hours: dict[str, tuple[time, time]] = {}
            errors: list[str] = []
            entered: dict[str, dict[str, str]] = {}
            for key, label in SHIFT_HOURS_LABELS.items():
                raw_start = collect_form_value(payload.values, f"{key}_start")
                raw_end = collect_form_value(payload.values, f"{key}_end")
                entered[key] = {"start": raw_start, "end": raw_end}
                start_time_value = parse_hhmm(raw_start)
                end_time_value = parse_hhmm(raw_end)
                if start_time_value is None:
                    errors.append(f"{label}: start time is invalid (use HH:MM).")
                if end_time_value is None:
                    errors.append(f"{label}: end time is invalid (use HH:MM).")
                if start_time_value is not None and end_time_value is not None:
                    hours[key] = (start_time_value, end_time_value)
            if errors:
                self.respond_html(
                    render_form(
                        active_tab="advanced",
                        settings_errors=errors,
                        settings_values=entered,
                    ),
                    status=HTTPStatus.BAD_REQUEST,
                )
                return
            save_shift_hours(hours)
            self.respond_html(
                render_form(
                    active_tab="advanced",
                    settings_message="Shift hours saved.",
                )
            )
        finally:
            if payload.uploaded_template_path and payload.uploaded_template_path.exists():
                payload.uploaded_template_path.unlink(missing_ok=True)

    def serve_template_file(self, file_name: str) -> None:
        safe_name = Path(unquote(file_name)).name
        target = (TEMPLATE_DIR / safe_name).resolve()
        if TEMPLATE_DIR.resolve() not in target.parents or not target.exists():
            self.send_error(HTTPStatus.NOT_FOUND, "Page not found.")
            return

        record_usage_event("template_downloads")
        data = target.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Content-Disposition", f'attachment; filename="{target.name}"')
        self.end_headers()
        self.wfile.write(data)

    def serve_output_file(self, file_name: str) -> None:
        safe_name = Path(unquote(file_name)).name
        target = (OUTPUT_DIR / safe_name).resolve()
        if OUTPUT_DIR.resolve() not in target.parents or not target.exists():
            self.send_error(HTTPStatus.NOT_FOUND, "File not found.")
            return

        record_usage_event("invoice_downloads")
        data = target.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Content-Disposition", f'attachment; filename="{target.name}"')
        self.end_headers()
        self.wfile.write(data)

    def respond_html(self, body: str, status: HTTPStatus = HTTPStatus.OK) -> None:
        encoded = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.end_headers()
        self.wfile.write(encoded)

    def log_message(self, format: str, *args) -> None:  # noqa: A003
        return


def run_web_server(host: str, port: int) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer((host, port), InvoiceRequestHandler)
    print(f"Open http://{host}:{port} in your browser")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping server.")
    finally:
        server.server_close()


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()
    ensure_openpyxl_available()

    if args.serve:
        run_web_server(args.host, args.port)
        return

    options = build_generation_options_from_args(args)
    result = generate_invoice(options)
    print_generation_summary(result)


if __name__ == "__main__":
    main()
