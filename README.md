# KI Faculty Patent Search

Upload a roster, select a year from 2018 to 2035, and download both Excel formats. Search starts on January 1. An optional inclusive cutoff replaces December 31. Dates refer to original US or WO application publication or US grant, as applicable.

## Faculty roster

Upload .xlsx (first worksheet) or .csv. Include **Name** and **Program** (1, 2, or 3). Add **Aliases** if needed, using semicolons between variants. See `sample_faculty.csv`. Normalization handles diacritics, initials, common compound surnames and built-in KI variants. All inventor identities are checked against the uploaded roster.

## Deploy from GitHub

1. Put the extracted contents at the root of your GitHub repository. Include the hidden configuration and workflow directories.
2. Enable BigQuery in your Google Cloud project. Set up billing and a service account with permission to create BigQuery jobs in that project (for example, BigQuery Job User). The patent table is public.
3. On Streamlit Community Cloud, create an app using your GitHub repository and set the entry point to `app.py`.
4. In Advanced settings → Secrets, copy the structure in `.streamlit/secrets.example.toml`. Set `GCP_PROJECT` and replace the sample JSON with the **entire** service account JSON file. The triple single quotes are TOML delimiters. Paste the JSON as issued, including the escaped newlines in the private key. Keep credentials in Streamlit Secrets or your local secret configuration.
5. Deploy. Test with the sample roster and a completed year before using a full roster. BigQuery charges follow your project settings. `BIGQUERY_MAX_GIB` caps bytes billed per query.

[Streamlit deployment](https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/deploy) · [Streamlit secrets](https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/secrets-management) · [Google Patents public dataset schema](https://github.com/google/patents-public-data/blob/master/tables/dataset_Google%20Patents%20Public%20Datasets.md)

## Run locally

```sh
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

For local use, set `GCP_PROJECT` and use Google Application Default Credentials, or copy the example to `.streamlit/secrets.toml` and populate it. Run tests with `python -m unittest discover -v`.

## How results are produced

- Queries Google's public patent index in BigQuery, using structured publication, grant, inventor, and assignee fields. The date range and inventor surname candidates are query parameters. Full names and aliases are matched after retrieval.
- Includes US and WO application publications and US grants with original kind codes. Corrections and separate search-report documents are excluded.
- A roster match with institutional assignee evidence is marked Verified. Ambiguous matches and matches without that evidence are available for review. Company-only assignees can therefore require review even when the inventor is a known faculty member.
- The Verified workbook uses one row per inventor and patent ID. Template Format uses one row per verified ID, lists other verified roster inventors, and flags every represented program. For shared patents, the first verified inventor in roster order is the primary display name. Both files include the faculty search summary and date scope.
- Public dataset coverage can differ from Google Patents' live site and other patent indexes. The historical reports used additional manual sources and identity judgment, so this workflow can produce different results, especially for recent WO publications or assignees outside the affiliation list. A future year can return zero records.
- A source error stops the run with an actionable message and clears its downloads. A completed search with zero matches can still export both reports.

## Optional exact-ID lookup and saved confirmations

Use `supplemental_2026_lookup.csv` as a starting point. It contains the ten IDs discussed in the 2026 comparison. All are marked **Review** so the file starts as a lookup list. Upload it in the new **Supplemental patents and confirmations** field.

- Required headers are **Patent ID**, **KI Faculty**, **Decision**, and **Evidence**. Use the full faculty name from your uploaded roster. For multiple faculty, enter one row per faculty member and patent ID.
- **Review** runs an exact-ID lookup in the same BigQuery job as the regular search. It does not override the app's verification rules.
- **Confirmed** requires evidence identifying this faculty member on this patent, such as a patent record and relevant affiliation or co-inventor evidence. If BigQuery returns a record for the date range, that record supplies the patent metadata.
- If BigQuery does not return the ID, complete **Publication or Grant Date**, **Title of Patent**, and **Assignee** with the verified record's values and set **Decision** to **Confirmed**. Use an Excel date or YYYY-MM-DD. Both exports use the resulting confirmed record if it falls inside the selected date range. Conflicting dates are flagged.
- Keep your confirmations in the CSV or Excel file and re-upload it with the roster on later runs. Confirmations are user-supplied and are visible with evidence in **Supplemental Review** in both workbooks. Omit unrelated or unconfirmed inventors from your confirmed entries.
- The app normalizes both unpadded US application numbers from BigQuery and standard publication IDs before exporting or deduplicating. Corrections and separately published search reports remain outside the default scope.

For an existing Streamlit deployment, replace the project files with this release and keep your current Streamlit secrets. Your existing `BIGQUERY_MAX_GIB = 50` setting remains applicable.
