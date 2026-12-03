from datetime import date, datetime
from hashlib import sha256
from os import getenv
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError
from zoneinfo import ZoneInfo

import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

from patents import compile_reports, export_reports, read_roster, search_bounds
from source import SearchUnavailable, query_patents

st.set_page_config(page_title="KI Faculty Patent Search", layout="centered")
st.title("KI Faculty Patent Search")
st.caption("Search US and WO publications and US grants. Export the verified and program formats.")

def setting(name, default=None):
    if (value := getenv(name)) is not None:
        return value
    try:
        return st.secrets.get(name, default)
    except FileNotFoundError:
        return default


today = datetime.now(ZoneInfo("America/New_York")).date()
upload = st.file_uploader("Faculty roster", type=["xlsx", "csv"],
                          help="Required columns are Name and Program (1–3). An optional Aliases column uses semicolon-separated names.")
year = st.number_input("Publication or grant year", min_value=2018, max_value=2035,
                       value=min(2035, max(2018, today.year)), step=1)
year = int(year)
limit_date = st.checkbox("Use an end date")
end_date = st.date_input("End date (inclusive)", value=today if today.year == year else date(year, 12, 31),
                         min_value=date(year, 1, 1), max_value=date(year, 12, 31),
                         key=f"cutoff-{year}") if limit_date else None
start, end = search_bounds(year, end_date)
st.write(f"**Search period**  {start:%b %d, %Y} through {end:%b %d, %Y}")
st.caption("Public index coverage and publication lag can affect results, especially near the cutoff date.")
raw = upload.getvalue() if upload else None
run_key = (sha256(raw).hexdigest(), start, end) if raw else None
if st.button("Search patents", type="primary", disabled=upload is None):
    st.session_state.pop("patent_result", None)
    try:
        roster = read_roster(raw, upload.name.rsplit(".", 1)[-1].lower())
    except (ValueError, OSError, BadZipFile, ParseError, InvalidFileException) as error:
        st.error(f"Roster could not be read. {error}")
        st.stop()
    with st.spinner(f"Searching public patent records for {len(roster)} faculty…", show_time=True):
        try:
            cap = float(setting("BIGQUERY_MAX_GIB", 100))
            if not 0 < cap < float("inf"):
                raise ValueError
            patents = query_patents(roster, start, end, setting("GCP_PROJECT"),
                                    setting("BIGQUERY_SERVICE_ACCOUNT_JSON"),
                                    int(setting("BIGQUERY_MAX_GIB", 20)))
        except SearchUnavailable as error:
            st.error(str(error))
            st.stop()
        except (ValueError, TypeError, OverflowError):
            st.error("Check BIGQUERY_MAX_GIB and the date values returned by the patent source.")
            st.stop()
        except (ValueError, TypeError):
            st.error("Check the source configuration and confirm BIGQUERY_MAX_GIB is a positive integer.")
            st.stop()
        report = compile_reports(roster, patents, start, end)
        st.session_state["patent_result"] = (run_key, report, export_reports(report, start, end))

saved = st.session_state.get("patent_result")
if saved and saved[0] == run_key:
    _, (verified, review, template, summary), downloads = saved
    left, middle, right = st.columns(3)
    left.metric("Verified patent IDs", len(template))
    middle.metric("Faculty with verified IDs", sum(row[2] > 0 for row in summary))
    right.metric("Attributions to review", len(review))
    if not verified:
        st.info("This search returned no verified matches in the public index for the selected period.")
    for column, (label, output) in zip(st.columns(2), downloads.items()):
        column.download_button(f"Download {label.replace('_', ' ')}",
                               output, f"KI_Faculty_Patents_{year}_{label}.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with st.expander("Faculty search summary"):
        st.dataframe([dict(zip(("Faculty", "Program", "Verified", "Needs review", "Status"), row))
                      for row in summary], hide_index=True)
