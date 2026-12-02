from datetime import date, datetime
from zoneinfo import ZoneInfo

import streamlit as st

from config import YEAR_AFFILIATIONS
from patent_search import excel_outputs, parse_roster, run_search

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
            bar = st.progress(0, text="Starting patent search")
            matches, review, issues = run_search(faculty, year, end, lambda fraction, message: bar.progress(fraction, text=message))
            detail, formatted = excel_outputs(matches, faculty, year, end, review, issues)
            st.session_state["patent_results"] = (year, end, len(faculty), len(matches), sum(len(people) for _, people in matches), len(review), len(issues), detail, formatted)

if result := st.session_state.get("patent_results"):
    result_year, end, roster_size, count, pairs, review_count, errors, detail, formatted = result
    st.subheader(f"{result_year} search results")
    st.write(f"{count:,} patent IDs and {pairs:,} faculty–patent pairs. {roster_size} faculty searched through {end:%B %d, %Y}.")
    if errors or review_count:
        st.warning(f"{errors} source issues and {review_count} records flagged for review. See the detailed workbook.")
    cols = st.columns(2)
    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    base = f"KI_Faculty_Patents_{result_year}"
    cols[0].download_button("Detailed Excel", detail, f"{base}.xlsx", mime=mime, on_click="ignore")
    cols[1].download_button("Formatted Excel", formatted, f"{base}_Formatted.xlsx", mime=mime, on_click="ignore")

with st.expander("Search sources and affiliation rules"):
    st.write("The app searches Google Patents and Justia. Patent database access and indexing can affect coverage. The detailed workbook lists source failures and uncertain matches.")
    st.write({year: list(YEAR_AFFILIATIONS[year])})
    st.write("Configured affiliations help verify ambiguous inventor names. A verified inventor can still be included when the patent lists a company or another institution.")
    st.markdown("[USPTO Patent Public Search](https://ppubs.uspto.gov/pubwebapp/) · [WIPO PATENTSCOPE](https://patentscope.wipo.int/) · [Espacenet](https://worldwide.espacenet.com/)")
