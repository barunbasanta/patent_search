"""Import a reusable, explicitly confirmed faculty/patent review list."""
from __future__ import annotations

import csv
from dataclasses import dataclass
from datetime import date, datetime
from io import BytesIO, StringIO

from openpyxl import load_workbook

from patents import ID_PATTERN, Patent, normalize_patent_id, tokens


@dataclass(frozen=True)
class Entry:
    identifier: str
    faculty: str
    decision: str
    evidence: str
    date: date | None
    title: str
    assignee: str


def read_supplement(raw, extension, faculty):
    if extension == "csv":
        rows = list(csv.reader(StringIO(raw.decode("utf-8-sig"))))
    else:
        book = load_workbook(BytesIO(raw), read_only=True, data_only=True)
        try:
            sheet = book["Supplemental Patents"] if "Supplemental Patents" in book else book.active
            rows = list(sheet.values)
        finally:
            book.close()
    headers = {str(v).strip().casefold(): i for i, v in enumerate(rows[0])} if rows else {}
    if not {"patent id", "ki faculty", "decision", "evidence"} <= headers.keys():
        raise ValueError("Include Patent ID, KI Faculty, Decision, and Evidence columns.")
    names = {tokens(person.name): person.name for person in faculty}
    entries = {}
    for index, row in enumerate(rows[1:], 2):
        if not any(value not in ("", None) for value in row):
            continue

        def get(field):
            position = headers.get(field)
            return row[position] if position is not None and position < len(row) else None

        def value(field):
            item = get(field)
            return str(item).strip() if item is not None else ""

        identifier = normalize_patent_id(value("patent id"))
        name = names.get(tokens(value("ki faculty")))
        decision = value("decision").lower() or "review"
        evidence = value("evidence")
        if not ID_PATTERN.fullmatch(identifier) or not name:
            raise ValueError(f"Supplement row {index} needs an in-scope US or WO patent ID and a full name from the roster.")
        if decision not in {"confirmed", "review"} or (decision == "confirmed" and not evidence):
            raise ValueError(f"Supplement row {index} must use Review or Confirmed. Confirmed requires Evidence.")
        when = get("publication or grant date")
        try:
            when = when.date() if isinstance(when, datetime) else when if isinstance(when, date) else date.fromisoformat(str(when).strip()) if when not in (None, "") else None
        except ValueError as error:
            raise ValueError(f"Supplement row {index} needs an Excel date or YYYY-MM-DD.") from error
        entry = Entry(identifier, name, decision, evidence, when, value("title of patent"), value("assignee"))
        key = identifier, name
        if key in entries and entries[key] != entry:
            raise ValueError(f"Conflicting supplemental rows for {name} and {identifier}.")
        entries[key] = entry
    return list(entries.values())


def merge_supplement(patents, entries, start, end):
    docs = list(patents)
    indexed = {}
    for patent in patents:
        indexed.setdefault(normalize_patent_id(patent.identifier), []).append(patent)
    supplemental_dates = {}
    for entry in entries:
        if entry.decision == "confirmed" and entry.date:
            supplemental_dates.setdefault(entry.identifier, set()).add(entry.date)
    approvals, logs = {}, []
    for entry in entries:
        key = entry.identifier, entry.faculty
        matched = indexed.get(entry.identifier, [])
        lookup = "Returned for selected period" if matched else "Not returned for selected period"
        origin = "BigQuery" if matched else "User reference"
        if entry.decision == "review":
            outcome = "Lookup only. Confirmation pending"
        elif entry.date and not start <= entry.date <= end:
            outcome = "Outside selected period"
        elif len(supplemental_dates.get(entry.identifier, ())) > 1 or (
            entry.date and any(p.event_date != entry.date for p in matched)
        ):
            outcome = "Date conflict. Confirmation not applied"
        elif matched:
            approvals[key] = entry.evidence
            outcome = "Confirmation submitted"
        elif entry.date and entry.title and entry.assignee:
            # Add only fully documented, explicitly confirmed records.
            docs.append(Patent(entry.identifier, entry.title, entry.date, (entry.faculty,), (entry.assignee,)))
            approvals[key] = entry.evidence
            outcome = "Confirmation submitted"
        else:
            outcome = "Needs date, title, and assignee"
        logs.append((entry.identifier, entry.faculty, lookup, origin, outcome, entry.evidence))
    return docs, approvals, logs


def finalize_log(logs, report):
    verified = {(row[2], row[0]) for row in report[0]}
    return [(identifier, faculty, lookup, source,
             ("Included in both exports" if (identifier, faculty) in verified else "Needs review")
             if outcome == "Confirmation submitted" else outcome, evidence)
            for identifier, faculty, lookup, source, outcome, evidence in logs]
