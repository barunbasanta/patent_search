from datetime import date, datetime
from functools import partial
from zoneinfo import ZoneInfo

import streamlit as st

from benchmark import benchmark_ids, compare_ids, patent_key
from config import YEAR_AFFILIATIONS
from patent_search import excel_outputs, parse_roster, run_search
from google_bigquery import search as search_dataset

st.set_page_config(page_title="KI Faculty Patent Search", layout="centered")
st.title("KI Faculty Patent Search")
st.write("Upload a faculty roster and download the search results in two Excel formats.")

with st.form("search"):
    uploaded = st.file_uploader("Faculty roster", type=["xlsx"], help="Use Name and Program columns. An optional Aliases column accepts semicolon-separated names.")
    years = sorted(YEAR_AFFILIATIONS, reverse=True)
    current_year = datetime.now(ZoneInfo("America/New_York")).year
    default_year = min(max(current_year, years[-1]), years[0])
    year = st.selectbox("Publication or grant year", years, index=years.index(default_year))
    cutoff = st.date_input("Optional cutoff date", value=None,
                           help="Leave blank to use December 31 or today, whichever comes first.")
    reference_upload = st.file_uploader(
        "Comparison workbook (optional)", type=["xlsx"], key="comparison_workbook",
        help="Upload a formatted patent workbook from the same reporting year. It is used only to compare IDs after the live search.",
    )
    submitted = st.form_submit_button("Search patents", type="primary")

if submitted:
    st.session_state.pop("patent_results", None)
    if not uploaded:
        st.error("Upload an Excel faculty roster first.")
    else:
        try:
            faculty = parse_roster(uploaded.getvalue())
        except (ValueError, OSError, KeyError) as exc:
            st.error(f"Could not read the faculty roster. {exc}")
        except Exception:
            st.error("Could not open this file as an Excel workbook.")
        else:
            today = datetime.now(ZoneInfo("America/New_York")).date()
            if year > today.year:
                st.error("Choose a year that has started.")
                st.stop()
            end = min(today, date(year, 12, 31))
            if cutoff:
                if not date(year, 1, 1) <= cutoff <= end:
                    st.error(f"Choose a cutoff between January 1, {year} and {end:%B %d, %Y}.")
                    st.stop()
                end = cutoff
            try:
                settings = st.secrets.get("google_patents_bigquery")
            except FileNotFoundError:
                settings = None
            bar = st.progress(0, text="Starting live Google patent searches")
            matches, review, issues = run_search(
                faculty, year, end,
                lambda fraction, message: bar.progress(fraction, text=message),
                dataset_search=partial(search_dataset, settings=settings) if settings else None,
            )
            if not settings:
                issues.insert(0, ("BigQuery", "Setup", "Add google_patents_bigquery credentials in Streamlit Secrets to enable this source"))
            comparison = None
            comparison_error = None
            if reference_upload:
                try:
                    reference_ids = benchmark_ids(reference_upload.getvalue(), year)
                    live_ids = {patent_key(patent.id) for patent, _ in matches}
                    comparison = compare_ids(live_ids, reference_ids)
                except Exception as exc:
                    comparison_error = str(exc) if isinstance(exc, ValueError) else "Could not read the comparison workbook."
            detail, formatted = excel_outputs(matches, faculty, year, end, review, issues)
            st.session_state["patent_results"] = (
                year, end, len(faculty), len(matches), sum(len(people) for _, people in matches),
                len(review), issues, detail, formatted, comparison, comparison_error,
            )

if result := st.session_state.get("patent_results"):
    result_year, end, roster_size, count, pairs, review_count, issues, detail, formatted, comparison, comparison_error = result
    st.subheader(f"{result_year} live search")
    if not count and issues:
        st.error("The live search could not confirm results. Download the detailed workbook for the source log.")
    else:
        st.write(f"{count:,} patent IDs and {pairs:,} faculty–patent pairs. {roster_size} faculty queried through {end:%B %d, %Y}.")
    if issues:
        summaries = {}
        for source, _, message in issues:
            summaries.setdefault(source, message)
        st.warning("Search coverage may be incomplete. " + " | ".join(
            f"{source}: {message}" for source, message in summaries.items()
        ))
    if review_count:
        st.write(f"{review_count} records flagged for review in the detailed workbook.")
    if comparison_error:
        st.warning(comparison_error)
    if comparison is not None:
        common, live_only, reference_only = comparison
        st.subheader("Comparison by patent ID")
        for column, label, ids in zip(st.columns(3),
                                      ("In both", "Live only", "Benchmark only"),
                                      (common, live_only, reference_only)):
            column.metric(label, len(ids))
        if issues:
            st.caption("One or more sources reported errors. These counts describe the partial run.")
        elif not live_only and not reference_only:
            st.success("The live run matched the benchmark patent IDs exactly.")
        with st.expander("IDs unique to either workbook"):
            st.write("Live only", ", ".join(sorted(live_only)) or "None")
            st.write("Benchmark only", ", ".join(sorted(reference_only)) or "None")
    cols = st.columns(2)
    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    base = f"KI_Faculty_Patents_{result_year}"
    cols[0].download_button("Detailed Excel", detail, f"{base}.xlsx", mime=mime, on_click="ignore")
    if count or not issues:
        cols[1].download_button("Formatted Excel", formatted, f"{base}_Formatted.xlsx", mime=mime, on_click="ignore")

with st.expander("Search sources and affiliation rules"):
    st.write("Each run searches Google Patents and, when configured, Google Patents Public Datasets in BigQuery. Access limits and dataset update timing can affect coverage. The detailed workbook lists source failures and uncertain matches.")
    st.write({year: list(YEAR_AFFILIATIONS[year])})
    st.write("Configured affiliations help verify ambiguous inventor names. A verified inventor can still be included when the patent lists a company or another institution.")
