# KI Faculty Patent Search

Streamlit app for finding KI faculty patent records and exporting two Excel workbooks.

## Run locally

Use Python 3.11 or 3.12.

```sh
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

For Streamlit Community Cloud, commit these files to a GitHub repository, connect the repository, and select `app.py` as the entry point.

## Input and outputs

Upload an Excel workbook with `Name` and `Program` in the first row. Use program values 1, 2, or 3. The optional `Aliases` column accepts semicolon-separated inventor names. Select the reporting year and submit. The default cutoff is December 31 or today's date in Eastern Time, whichever comes first. Use the optional cutoff to reproduce a prior year-to-date search.

- `KI_Faculty_Patents_YEAR.xlsx` has one row per faculty–patent pair, source links, a row for each searched faculty member, affiliation evidence, and review or source-issue tabs when applicable.
- `KI_Faculty_Patents_YEAR_Formatted.xlsx` follows the nine-column reporting layout with one row per full document ID. The first confirmed KI inventor is listed as primary. Other KI inventors are listed in order, and each represented program is flagged with a 1.

Edit `YEAR_AFFILIATIONS` and `ALIASES` in `config.py` to update the source-controlled rules. The affiliation sheet reports whether a configured institution appears as an assignee. This is patent-level corroboration. Affiliation and documented name variants help resolve identity. Short common names with insufficient corroboration are held for review. The app treats the uploaded roster as the faculty membership list for the selected year. It does not independently verify each faculty member's appointment dates.

## Coverage and 2026 check

Automatic retrieval uses Google Patents and Justia. Separate Google searches cover U.S. grants, U.S. applications, PCT, and EP records. An additional query covers all indexed jurisdictions. The app checks related publications where the document page provides them. USPTO, PATENTSCOPE, and Espacenet are manual cross-check links. Google Patents and Justia may throttle or block requests, especially on shared hosting. Source failures appear in the detailed workbook. A completed run can still have incomplete coverage. Grants without a confirmed kind code are held for review.

For a 2026 check, upload `Fac_Dec_2026.xlsx` and choose 2026 with a cutoff of December 2, 2026. Compare full IDs against `KI_Faculty_Patents_2026_Formatted.xlsx` (289 IDs). Separate any later publications and inspect reference-only IDs and the source issue log before assessing coverage.
