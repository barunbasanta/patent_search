"""Roster parsing, patent classification, and Excel exports."""
from __future__ import annotations

import csv
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date
from io import BytesIO, StringIO

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

VERIFIED = "Verified"
REVIEW = "Needs review"
PATENT_COLUMNS = ("KI Faculty", "Year Published or Granted", "Patent ID",
                  "Title of Patent", "Verification Status", "Notes")
TEMPLATE_COLUMNS = PATENT_COLUMNS[:4] + ("Assignee", "Other KI Faculty",
                                       "Program 1", "Program 2", "Program 3")
SUMMARY_COLUMNS = ("KI Faculty", "Program", "Verified IDs", "Needs Review", "Search Status")
ID_PATTERN = re.compile(r"(?:US\d+(?:A1|A2|B1|B2)|WO\d+A[12])$")
AFFILIATION = re.compile(
    r"massachusetts institute of technology|\bmit\b|whitehead institute|"
    r"koch institute|broad institute|general hospital corp|massachusetts general hospital|"
    r"children.s medical center corp|boston children.s hospital|brigham and women.s hospital|"
    r"dana.farber cancer institute", re.I
)
ALIASES = {
    "Daniel Anderson": ("Daniel Griffith Anderson",),
    "Edward Boyden": ("Ed Boyden", "Edward Stuart Boyden"),
    "Paula Hammond": ("Paula Hammond Cunningham", "Paula T Hammond Cunningham"),
    "Francisco Sanchez-Rivera": ("Francisco Javier Sánchez Rivera", "Francisco J Sánchez-Rivera"),
    "Giovanni Traverso": ("Carlo Giovanni Traverso", "Carlo G Traverso", "Giovanni Carlo Traverso"),
    "Robert Langer": ("Robert S Langer Jr", "S Robert Langer"),
    "J. Christopher Love": ("John Christopher Love", "Christopher Love", "John C Love"),
    "K. Dane Wittrup": ("Karl Dane Wittrup", "Dane Wittrup", "Karl D Wittrup"),
    "Katie Galloway": ("Kate Galloway", "Kate E Galloway", "Katherine Galloway"),
    "Alex Shalek": ("Alexander K Shalek", "Alexander Shalek"),
    "Ron Weiss": ("Ronald Weiss",),
    "Omer Yilmaz": ("Ömer H Yılmaz", "Oemer H Yilmaz", "Oemer Yilmaz"),
    "Matthew Vander Heiden": ("Matthew G Vander Heiden", "Matthew VanderHeiden"),
    "Yadira Soto-Feliciano": ("Yadira M Soto Feliciano",),
}
COMPOUND = {"sanchez rivera", "soto feliciano", "vander heiden"}


def tokens(value: str) -> tuple[str, ...]:
    decomposed = unicodedata.normalize("NFKD", value.casefold().replace("ı", "i"))
    plain = "".join(char for char in decomposed if not unicodedata.combining(char))
    for surname in COMPOUND:
        plain = re.sub(r"\b" + surname.replace(" ", r"[\s-]*") + r"\b",
                       surname.replace(" ", ""), plain)
    words = re.findall(r"[a-z0-9]+", plain)
    if words and words[-1] in {"jr", "sr", "ii", "iii", "iv"}:
        words.pop()
    return tuple(words)


def identity(value: str) -> tuple[str, ...]:
    words = tokens(value)
    if len(words) < 2:
        return words
    return words[0], words[-1]


def inventor_keys(value: str) -> set[tuple[str, ...]]:
    keys = {identity(value)}
    if "," in value:
        keys.add(identity(" ".join(reversed(value.split(",", 1)))))
    else:
        words = tokens(value)
        if len(words) >= 2:
            # Some publisher records store names surname-first without a comma.
            keys.add((words[1], words[0]))
    return keys


BUILTIN = {tokens(name): values for name, values in ALIASES.items()}


@dataclass(frozen=True)
class Faculty:
    name: str
    program: int
    aliases: tuple[str, ...] = ()

    @property
    def forms(self) -> tuple[str, ...]:
        return (self.name, *BUILTIN.get(tokens(self.name), ()), *self.aliases)

    @property
    def label(self) -> str:
        if self.name in {"Jianzhu Chen", "Erin Chen"}:
            return self.name
        for surname in ("Vander Heiden", "Sanchez-Rivera", "Soto-Feliciano"):
            if tokens(self.name)[-1] == tokens(surname)[-1]:
                return surname
        return self.name.split()[-1]


def read_roster(raw: bytes, extension: str) -> list[Faculty]:
    if extension == "csv":
        data = list(csv.reader(StringIO(raw.decode("utf-8-sig"))))
    else:
        book = load_workbook(BytesIO(raw), read_only=True, data_only=True)
        try:
            data = list(book.active.values)
        finally:
            book.close()
    if not data:
        raise ValueError("The faculty file is empty.")
    headers = [str(value or "").strip().casefold() for value in data[0]]
    name_col = next((headers.index(key) for key in ("name", "ki faculty", "faculty") if key in headers), None)
    program_col = next((headers.index(key) for key in ("program", "program number") if key in headers), None)
    alias_col = headers.index("aliases") if "aliases" in headers else None
    if name_col is None or program_col is None:
        raise ValueError("Include Name and Program columns. Aliases is optional.")
    faculty = {}
    for row_num, row in enumerate(data[1:], 2):
        if not any(value not in (None, "") for value in row):
            continue
        name = " ".join(str(row[name_col] or "").split()) if name_col < len(row) else ""
        program = str(row[program_col] or "").strip() if program_col < len(row) else ""
        if len(tokens(name)) < 2 or not re.fullmatch(r"(?:program\s*)?[123](?:\.0)?", program, re.I):
            raise ValueError(f"Row {row_num} needs a full name and program 1, 2, or 3.")
        program_number = int(re.search(r"[123]", program).group())
        aliases = tuple(part.strip() for part in str(row[alias_col] or "").split(";") if part.strip()) if alias_col is not None and alias_col < len(row) else ()
        key = tokens(name)
        previous = faculty.get(key)
        if previous and previous.program != program_number:
            raise ValueError(f"Conflicting program numbers for {name}.")
        faculty[key] = Faculty(previous.name if previous else name, program_number,
                               tuple(dict.fromkeys((*(previous.aliases if previous else ()), *aliases))))
    if not faculty:
        raise ValueError("The file has no faculty rows.")
    return list(faculty.values())


def search_bounds(year: int, end: date | None) -> tuple[date, date]:
    if not 2018 <= year <= 2035:
        raise ValueError("Choose a year from 2018 through 2035.")
    start, finish = date(year, 1, 1), end or date(year, 12, 31)
    if finish.year != year:
        raise ValueError("The cutoff date must be in the selected year.")
    return start, finish


@dataclass(frozen=True)
class Patent:
    identifier: str
    title: str
    event_date: date
    inventors: tuple[str, ...]
    assignees: tuple[str, ...]


def normalize_patent_id(value: str) -> str:
    identifier = re.sub(r"[\s-]", "", value.upper())
    return re.sub(r"^(US20\d{2})(\d{6})(A[12])$", r"\g<1>0\2\3", identifier)


def short_org(value: str) -> str:
    value = value.strip()
    if value.casefold() == "massachusetts institute of technology":
        return "MIT"
    if value.casefold() == "whitehead institute for biomedical research":
        return "Whitehead Institute"
    return value


def compile_reports(faculty: list[Faculty], patents: list[Patent], start: date, end: date, approvals=None):
    approvals = approvals or {}
    lookup = defaultdict(set)
    for person in faculty:
        for name in person.forms:
            lookup[identity(name)].add(person)
    verified_rows, review_rows, template_rows = [], [], []
    # Merge duplicate source rows before matching. Conflicting event dates are not interchangeable.
    grouped = {}
    conflicts = set()
    for patent in patents:
        patent = Patent(normalize_patent_id(patent.identifier), patent.title, patent.event_date,
                        patent.inventors, patent.assignees)
        if not ID_PATTERN.fullmatch(patent.identifier) or not start <= patent.event_date <= end:
            continue
        existing = grouped.get(patent.identifier)
        if existing:
            if existing.event_date != patent.event_date:
                conflicts.add(patent.identifier)
            patent = Patent(patent.identifier, existing.title or patent.title, existing.event_date,
                            tuple(dict.fromkeys(existing.inventors + patent.inventors)),
                            tuple(dict.fromkeys(existing.assignees + patent.assignees)))
        grouped[patent.identifier] = patent
    for patent in grouped.values():
        hits = {}
        for inventor in patent.inventors:
            candidates = set().union(*(lookup[key] for key in inventor_keys(inventor)))
            for person in candidates:
                previous = hits.get(person)
                if previous is None or (previous[1] and len(candidates) == 1):
                    hits[person] = (inventor, len(candidates) > 1)
        for person in faculty:
            if (patent.identifier, person.name) in approvals and person not in hits:
                hits[person] = (person.name, False)
        confirmed = []
        institutions = ", ".join(dict.fromkeys(short_org(value) for value in patent.assignees if value.strip()))
        for person in faculty:
            if person not in hits:
                continue
            inventor, ambiguous = hits[person]
            reasons = []
            evidence = approvals.get((patent.identifier, person.name))
            if ambiguous and not evidence:
                reasons.append("Inventor name matches multiple roster entries.")
            if not AFFILIATION.search(institutions) and not evidence:
                reasons.append("Confirm inventor identity using assignee, co-inventors, or institutional records.")
            if patent.identifier in conflicts:
                reasons.append("Source records have conflicting event dates.")
            if not patent.title:
                reasons.append("Source record is missing a title.")
            notes = [f"Inventor listed as {inventor}."] if tokens(person.name) != tokens(inventor) else []
            if evidence:
                notes.append(f"Confirmed by uploaded review. Evidence: {evidence}.")
            row = (person.name, start.year, patent.identifier, patent.title)
            if reasons:
                review_rows.append((*row, REVIEW, " ".join(notes + reasons)))
            else:
                confirmed.append((person, row, notes))
        if confirmed:
            people = [item[0] for item in confirmed]
            def label(person):
                return person.name if sum(p.label == person.label for p in faculty) > 1 else person.label
            primary = people[0]
            for person, row, notes in confirmed:
                others = [p.name for p in people if p != person]
                if others:
                    notes.append("KI co-inventors include " + ", ".join(others) + ".")
                verified_rows.append((*row, VERIFIED, " ".join(notes)))
            template_rows.append((label(primary), start.year, patent.identifier, patent.title, institutions,
                                  ", ".join(label(p) for p in people[1:]),
                                  *(1 if any(p.program == number for p in people) else None
                                    for number in (1, 2, 3))))
    order = {person.name: i for i, person in enumerate(faculty)}
    verified_rows.sort(key=lambda row: (order[row[0]], row[2]))
    review_rows.sort(key=lambda row: (order[row[0]], row[2]))
    template_rows.sort(key=lambda row: (row[0].casefold(), row[2]))
    verified_counts = Counter(row[0] for row in verified_rows)
    review_counts = Counter(row[0] for row in review_rows)
    summary = [(person.name, person.program, verified_counts[person.name], review_counts[person.name],
                "Verified matches found" if verified_counts[person.name] else
                REVIEW if review_counts[person.name] else "No verified public match in this source")
               for person in faculty]
    return verified_rows, review_rows, template_rows, summary


def worksheet(book, name, columns, rows, widths, template=False):
    sheet = book.create_sheet(name)
    sheet.append(columns)
    for row in rows:
        sheet.append(row)
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
    for cell in sheet[1]:
        cell.font = Font(name="Arial" if template else "Calibri", bold=True,
                         color="000000" if template else "FFFFFF")
        cell.fill = PatternFill("solid", fgColor="CDEDF7" if template else "233B50")
    for cell, width in zip(sheet[1], widths):
        sheet.column_dimensions[cell.column_letter].width = width
    for cells in sheet.iter_rows(min_row=2) if sheet.max_row > 1 else ():
        for cell in cells:
            cell.alignment = Alignment(vertical="center", wrap_text=cell.column in (4, 5, 6))
        if "Patent ID" in columns:
            cells[2].number_format = "@"
        if name == "Patents By Faculty":
            for cell in cells[6:]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = template


def export_reports(report, start, end, supplement_log=()):
    verified, review, template_rows, summary = report
    downloads = {}
    for template in (False, True):
        workbook = Workbook()
        workbook.remove(workbook.active)
        if template:
            worksheet(workbook, "Patents By Faculty", TEMPLATE_COLUMNS, template_rows,
                      (24, 26, 21, 106, 55, 33, 12, 12, 12), True)
            if review:
                worksheet(workbook, "Needs Review", PATENT_COLUMNS, review, (27, 26, 21, 80, 23, 75), True)
        else:
            order = {row[0]: i for i, row in enumerate(summary)}
            rows = sorted(verified + review, key=lambda row: (order[row[0]], row[2]))
            worksheet(workbook, f"{start.year} Patents", PATENT_COLUMNS, rows, (27, 26, 21, 80, 23, 75))
        worksheet(workbook, "Faculty Search Summary", SUMMARY_COLUMNS, summary, (30, 12, 17, 17, 45), template)
        worksheet(workbook, "Search Details", ("Field", "Value"), [
            ("Source", "Google Patents Public Datasets on BigQuery"),
            ("Start date", start.isoformat()), ("End date (inclusive)", end.isoformat()),
            ("Scope", "First US and WO application publications and US grants"),
            ("Coverage", "Public index coverage and publication lag can affect results"),
            ("Verified IDs", len(template_rows)), ("Inventor attributions needing review", len(review))
        ], (39, 100), template)
        if supplement_log:
            worksheet(workbook, "Supplemental Review", ("Patent ID", "KI Faculty", "BigQuery lookup",
                      "Record source", "Outcome", "Evidence"), supplement_log, (22, 30, 48, 25, 50, 70), template)
        stream = BytesIO()
        workbook.save(stream)
        downloads["Template_Format" if template else "Verified"] = stream.getvalue()
    return downloads
