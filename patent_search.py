from __future__ import annotations

from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from html import unescape
from io import BytesIO
from threading import Event
import re
import unicodedata
from urllib.parse import urlencode, urljoin

from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
import requests

from config import ALIASES, COMMON_NAMES, YEAR_AFFILIATIONS

GOOGLE = "https://patents.google.com"
JUSTIA = "https://patents.justia.com"
ID_PATTERN = re.compile(r"[A-Z]{2}[0-9][A-Z0-9]{4,}")
HEADERS = ("KI Faculty", "Year Published or Granted", "Patent ID", "Title of Patent",
           "Assignee", "Other KI Faculty", "Program 1", "Program 2", "Program 3")


@dataclass(frozen=True)
class Faculty:
    name: str
    program: int
    aliases: tuple[str, ...] = ()

    def search_names(self):
        return tuple(dict.fromkeys((self.name, *self.aliases, *ALIASES.get(self.name, ()))))


@dataclass
class Patent:
    id: str
    day: date
    title: str
    assignees: str = ""
    inventors: tuple[str, ...] = ()
    url: str = ""
    hints: dict[str, set[str]] = field(default_factory=dict)
    related: set[str] = field(default_factory=set)
    document_verified: bool = False


def tokens(name):
    plain = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode()
    return tuple(sorted(re.findall(r"[a-z0-9]+", plain.lower())))


def parse_roster(content):
    book = load_workbook(BytesIO(content), read_only=True, data_only=True)
    try:
        values = book.active.values
        header = [tokens(str(v or "")) for v in next(values, ())]
        name_col = next((i for i, v in enumerate(header) if v in {tokens(s) for s in ("Name", "KI Faculty", "Faculty", "Faculty Name")}), None)
        program_col = next((i for i, v in enumerate(header) if v in {tokens(s) for s in ("Program", "Program Number", "Prog Number", "Prog")}), None)
        alias_col = header.index(("aliases",)) if ("aliases",) in header else None
        if name_col is None or program_col is None:
            raise ValueError("The first row needs Name and Program columns.")
        roster = {}
        for row_no, row in enumerate(values, 2):
            name = str(row[name_col] or "").strip()
            raw_program = row[program_col]
            if not name and raw_program is None:
                continue
            if not name or str(raw_program).strip() not in {"1", "2", "3", "1.0", "2.0", "3.0"}:
                raise ValueError(f"Row {row_no} needs a faculty name and a program from 1 to 3.")
            aliases = tuple(a.strip() for a in str(row[alias_col] or "").split(";") if a.strip()) if alias_col is not None else ()
            person = Faculty(name, int(float(raw_program)), aliases)
            key = tokens(name)
            if key in roster and roster[key] != person:
                raise ValueError(f"Conflicting roster entries for {name}.")
            roster[key] = person
        if not roster:
            raise ValueError("The roster has no faculty rows.")
        return list(roster.values())
    finally:
        book.close()


def clean(value):
    return " ".join(BeautifulSoup(unescape(str(value or "")), "html.parser").get_text(" ").split())


class SourceLimited(ValueError):
    pass


def get(url, **kwargs):
    response = requests.get(url, timeout=(8, 18), headers={"User-Agent": "KI Faculty Patent Search/1.0"}, **kwargs)
    if response.status_code in (429, 503):
        raise SourceLimited(f"HTTP {response.status_code}. Automated requests to this source were paused for this run.")
    response.raise_for_status()
    if "our systems have detected unusual traffic" in response.text.lower():
        raise SourceLimited("This source limited automated access.")
    return response


def google_search(name, start, end, options=()):
    records = []
    page = 0
    while True:
        query = urlencode([("inventor", name), ("after", "publication:" + (start - timedelta(days=1)).strftime("%Y%m%d")),
                           ("before", "publication:" + (end + timedelta(days=1)).strftime("%Y%m%d")),
                           ("num", 100), ("page", page), *options], safe=":")
        results = get(GOOGLE + "/xhr/query", params={"url": query, "exp": ""}).json()["results"]
        for cluster in results.get("cluster", []):
            for hit in cluster.get("result", []):
                p = hit.get("patent", {})
                pid = p.get("publication_number", "")
                published = p.get("publication_date", "")
                if ID_PATTERN.fullmatch(pid) and start.isoformat() <= published <= end.isoformat():
                    records.append(Patent(pid, date.fromisoformat(published), clean(p.get("title")),
                                          clean(p.get("assignee")), (clean(p.get("inventor")),),
                                          f"{GOOGLE}/patent/{pid}/en"))
        page += 1
        if page >= int(results.get("total_num_pages", 0)):
            return records


def justia_search(name, start, end):
    normalized = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode().lower()
    slug = re.sub(r"[^a-z0-9]+", "-", normalized).strip("-")
    url = f"{JUSTIA}/inventor/{slug}"
    seen = set()
    records = []
    while url and url not in seen:
        seen.add(url)
        try:
            page = BeautifulSoup(get(url).text, "html.parser")
        except requests.HTTPError as e:
            if e.response.status_code == 404 and len(seen) == 1:
                return records
            raise
        dates = []
        for row in page.select("#search-results > ul > li"):
            def field_text(selector):
                node = row.select_one(selector)
                if not node:
                    return ""
                label = node.find("strong")
                if label:
                    label.extract()
                return node.get_text(" ", strip=True)
            try:
                day = datetime.strptime(field_text(".date-issued"), "%B %d, %Y").date()
            except ValueError:
                continue
            dates.append(day)
            if not start <= day <= end:
                continue
            number = re.sub(r"\D", "", field_text(".number"))
            kind = field_text(".type")
            link = row.select_one(".head a")
            if not number or kind not in {"Application", "Grant"} or not link:
                continue
            # A grant needs document-level confirmation to distinguish B1 from B2.
            pid = f"US{number}A1" if kind == "Application" else f"US{number}"
            inventors = tuple(v.strip() for v in field_text(".inventors").split(", ") if v.strip())
            records.append(Patent(pid, day, link.get_text(" ", strip=True),
                                  field_text(".assignees") or field_text(".applicants"),
                                  inventors, urljoin(JUSTIA, link["href"])))
        next_link = page.select_one("link[rel=next]")
        url = urljoin(url, next_link["href"]) if next_link and not (dates and max(dates) < start) else ""
    return records


def google_detail(pid, start, end):
    last = None
    choices = (pid + "B2", pid + "B1") if re.fullmatch(r"US\d+", pid) else (pid,)
    for choice in choices:
        try:
            url = f"{GOOGLE}/patent/{choice}/en"
            soup = BeautifulSoup(get(url).text, "html.parser")
            def meta(selector):
                return tuple(tag["content"].strip() for tag in soup.select(selector) if tag.get("content"))
            number, = meta('meta[name="citation_patent_publication_number"]')
            number = re.sub(r"[^A-Z0-9]", "", number.upper())
            if number != choice:
                raise ValueError(f"Source returned {number} for {choice}.")
            day, = meta('meta[name="DC.date"]:not([scheme])')
            title, = meta('meta[name="DC.title"]')
            related = set()
            for row in soup.select('tr[itemprop="pubs"]'):
                p = row.select_one('[itemprop="publicationNumber"]')
                d = row.select_one('[itemprop="publicationDate"]')
                if p and d and start.isoformat() <= d.get_text(strip=True) <= end.isoformat():
                    related.add(p.get_text(strip=True))
            for link in soup.select('tr[itemprop="countryStatus"] a, dd[itemprop="countryStatus"] a'):
                found = re.search(r"/patent/([A-Z0-9]+)", link.get("href", ""))
                if found:
                    related.add(found.group(1))
            return Patent(number, date.fromisoformat(day), clean(title),
                          ", ".join(meta('meta[scheme="assignee"]')), meta('meta[scheme="inventor"]'),
                          url, related=related, document_verified=True)
        except SourceLimited:
            raise
        except (ValueError, requests.RequestException) as exc:
            last = exc
    raise ValueError(str(last))


def merge(index, patent, faculty=""):
    old = index.get(patent.id)
    if old:
        for name, variants in old.hints.items():
            patent.hints.setdefault(name, set()).update(variants)
        patent.related.update(old.related)
        if old.document_verified or (not patent.document_verified and len(old.inventors) > len(patent.inventors)):
            old.hints.update(patent.hints)
            old.related.update(patent.related)
            old.assignees = old.assignees or patent.assignees
            if faculty:
                old.hints.setdefault(faculty, set()).update(patent.inventors)
            return
        patent.assignees = patent.assignees or old.assignees
    if faculty:
        patent.hints.setdefault(faculty, set()).update(patent.inventors)
    index[patent.id] = patent


def affiliation_matches(assignees, affiliations):
    text = re.sub(r"[^a-z0-9]+", " ", assignees.lower()).strip()
    matched = []
    for name in affiliations:
        phrase = re.sub(r"[^a-z0-9]+", " ", name.lower()).strip()
        if f" {phrase} " in f" {text} " or (
            name.startswith("Massachusetts Institute") and (
                "mit" in text.split() or re.search(r"\bmassachusetts inst(?:itute)?(?: of)? tech(?:nology)?\b", text)
            )
        ):
            matched.append(name)
    return matched


def identify(patent, faculty, affiliations):
    """Return accepted people in inventor order and names that need review."""
    patterns = {f.name: {tokens(v) for v in f.search_names()} for f in faculty}
    accepted, review = [], set()
    normalized = tokens(patent.assignees)
    affiliated = bool(affiliation_matches(patent.assignees, affiliations))
    google_speech = "google" in normalized and bool(re.search(r"speech|audio|tacotron|utterance|voice", patent.title, re.I))
    for raw in patent.inventors:
        matches = [f for f in faculty if tokens(raw) in patterns[f.name]]
        if len(matches) != 1:
            review.update(f.name for f in matches)
            continue
        person = matches[0]
        if person.name == "Ron Weiss" and (tokens(raw) == tokens("Ron J Weiss") or google_speech):
            continue
        if person.name in COMMON_NAMES and not affiliated and len(tokens(raw)) <= 2:
            review.add(person.name)
            continue
        if person not in accepted:
            accepted.append(person)
    return accepted, sorted(review - {f.name for f in accepted})


def run_search(roster, year, end, progress):
    start = date(year, 1, 1)
    affiliations = YEAR_AFFILIATIONS.get(year, ())
    index, issues = {}, []
    jobs = []
    for person in roster:
        for name in person.search_names():
            jobs.append((person, name, "Google Patents", lambda n=name: google_search(n, start, end, (("dups", "language"),))))
            jobs.append((person, name, "Justia", lambda n=name: justia_search(n, start, end)))
        for options in ((("country", "US"), ("status", "GRANT")),
                        (("country", "US"), ("status", "APPLICATION")), (("country", "WO"),), (("country", "EP"),)):
            jobs.append((person, person.name, "Google Patents", lambda n=person.name, o=options: google_search(n, start, end, o)))
    source_limits = {"Google Patents": Event(), "Justia": Event()}
    def execute(source, call):
        key = "Google Patents" if source == "Patent record" else source
        blocked = source_limits[key]
        if blocked.is_set():
            raise SourceLimited("Skipped after the source limited automated access.")
        try:
            return call()
        except SourceLimited:
            blocked.set()
            raise
    def gather(jobs, offset, scale, callback):
        with ThreadPoolExecutor(max_workers=3) as pool:
            futures = {pool.submit(execute, source, call): (who, query, source) for who, query, source, call in jobs}
            for done, future in enumerate(as_completed(futures), 1):
                who, query, source = futures[future]
                try:
                    callback(who, future.result())
                except (ValueError, KeyError, TypeError, requests.RequestException) as exc:
                    issues.append((source, query, str(exc)[:350]))
                progress(offset + scale * done / max(len(jobs), 1), f"{source} · {done}/{len(jobs)} · {query}")
    def add_results(person, records):
        for patent in records:
            merge(index, patent, person.name if person else "")
    gather(jobs, 0, .63, add_results)
    for patent in list(index.values()):
        if re.fullmatch(r"US\d+", patent.id):
            for suffix in ("B1", "B2"):
                existing = index.get(patent.id + suffix)
                if existing:
                    merge(index, Patent(existing.id, patent.day, patent.title, patent.assignees,
                                        patent.inventors, patent.url, hints=patent.hints))
    original = sorted(i for i in index if not re.fullmatch(r"US\d+", i)
                      or not any(i + suffix in index for suffix in ("B1", "B2")))
    def detail_jobs(ids):
        return [(None, pid, "Patent record", lambda p=pid: google_detail(p, start, end)) for pid in ids]
    def add_detail(_, patent):
        if start <= patent.day <= end:
            merge(index, patent)
    gather(detail_jobs(original), .63, .24, add_detail)
    related = {p for patent in index.values() for p in patent.related if ID_PATTERN.fullmatch(p)} - set(index)
    gather(detail_jobs(sorted(related)), .87, .1, add_detail)
    # Justia grant numbers without a verified kind code are held for manual review.
    matches, review = [], []
    for patent in sorted(index.values(), key=lambda p: (p.day, p.id)):
        if re.fullmatch(r"US\d+", patent.id):
            if not any(patent.id + suffix in index for suffix in ("B1", "B2")):
                review.append((patent.id, patent.title, "U.S. grant kind code could not be confirmed", patent.url))
            continue
        people, uncertain = identify(patent, roster, affiliations)
        if not patent.document_verified and not people and not uncertain and patent.hints:
            review.append((patent.id, patent.title, "Search hit without a confirmed roster inventor", patent.url))
        if uncertain:
            review.append((patent.id, patent.title, "Check inventor identity: " + ", ".join(uncertain), patent.url))
        if people:
            matches.append((patent, people))
            if not patent.document_verified and len(people) > 1:
                review.append((patent.id, patent.title, "Check inventor order against the full document", patent.url))
    progress(1, "Search complete")
    return matches, review, issues


def excel_outputs(matches, roster, year, end, review, issues):
    def safe(value):
        if isinstance(value, str):
            value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", value)
            return "'" + value if value.startswith(("=", "+", "-", "@")) else value
        return value
    def append(sheet, row):
        sheet.append([safe(x) for x in row])
    def format_sheet(sheet, row, widths):
        from openpyxl.utils import get_column_letter
        for cell in sheet[row]:
            cell.font = Font(name="Arial", bold=True)
            cell.fill = PatternFill("solid", fgColor="E4EFDB")
        for i, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(i)].width = width
        sheet.freeze_panes = f"A{row+1}"
        sheet.auto_filter.ref = f"A{row}:{get_column_letter(len(widths))}{sheet.max_row}"
    def bytes_of(book):
        output = BytesIO()
        book.save(output)
        return output.getvalue()
    def label(name):
        if name.endswith("Vander Heiden"):
            return "Vander Heiden"
        last = name.split()[-1]
        return name if sum(f.name.split()[-1].lower() == last.lower() for f in roster) > 1 else last

    detail = Workbook()
    records = detail.active
    records.title = f"{year} Patents"
    records.append([f"{year} KI faculty patents through {end.isoformat()}"])
    records.append(["KI Faculty", "Program", "Patent ID", "Published or Granted", "Title of Patent", "Assignee", "Source"])
    counts = defaultdict(int)
    detail_rows = sorted(((f, p) for p, people in matches for f in people),
                         key=lambda item: (item[0].name.casefold(), item[1].day, item[1].id))
    for person, patent in detail_rows:
        counts[person.name] += 1
        append(records, [person.name, person.program, patent.id, patent.day, patent.title, patent.assignees, "Patent record"])
        records.cell(records.max_row, 4).number_format = "yyyy-mm-dd"
        if patent.url.startswith((GOOGLE + "/", JUSTIA + "/")):
            cell = records.cell(records.max_row, 7)
            cell.hyperlink = patent.url
            cell.style = "Hyperlink"
    format_sheet(records, 2, (27, 12, 22, 23, 95, 65, 18))
    coverage = detail.create_sheet("Faculty Search")
    coverage.append(["KI Faculty", "Program", f"{year} Records Found", "Search Result"])
    for f in sorted(roster, key=lambda f: f.name.casefold()):
        append(coverage, [f.name, f.program, counts[f.name], "Records found" if counts[f.name] else "No records confirmed in completed queries"])
    format_sheet(coverage, 1, (27, 12, 24, 60))
    evidence = detail.create_sheet("Affiliation Evidence")
    evidence.append(["Patent ID", "KI Faculty", "Configured institution in assignee", "Inventor evidence"])
    for patent, people in matches:
        institutions = ", ".join(affiliation_matches(patent.assignees, YEAR_AFFILIATIONS[year]))
        for f in people:
            basis = "Patent record" if patent.document_verified else "Source listing"
            append(evidence, [patent.id, f.name, institutions or None, basis])
    format_sheet(evidence, 1, (22, 27, 60, 27))
    if review:
        sheet = detail.create_sheet("Review")
        sheet.append(["Patent ID", "Title", "Reason", "Source"])
        for row in review:
            append(sheet, row)
        format_sheet(sheet, 1, (22, 78, 70, 65))
    if issues:
        sheet = detail.create_sheet("Source Issues")
        sheet.append(["Source", "Query or patent ID", "Issue"])
        for row in issues:
            append(sheet, row)
        format_sheet(sheet, 1, (21, 30, 105))
    formatted = Workbook()
    result = formatted.active
    result.title = "Patents By Faculty"
    result.append(HEADERS)
    for patent, people in sorted(matches, key=lambda item: (label(item[1][0].name).casefold(), item[0].id)):
        programs = {f.program for f in people}
        assignee = re.sub(r"\bMassachusetts Inst(?:itute)?(?: of)? Tech(?:nology)?\b", "MIT", patent.assignees, flags=re.I)
        append(result, [label(people[0].name), patent.day.year, patent.id, patent.title, assignee,
                        ", ".join(label(f.name) for f in people[1:]) or None,
                        *[1 if p in programs else None for p in (1, 2, 3)]])
        result.cell(result.max_row, 6).font = Font(name="Arial", bold=True)
    format_sheet(result, 1, (22, 28, 22, 100, 65, 35, 14, 14, 14))
    for sheet, cols, first in ((records, (5, 6), 3), (result, (4, 5, 6), 2)):
        for row in sheet.iter_rows(min_row=first):
            for i in cols:
                row[i-1].alignment = Alignment(wrap_text=True, vertical="center")
    return bytes_of(detail), bytes_of(formatted)
