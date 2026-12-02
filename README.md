# KI Faculty Patent Search

Each run searches the Google Patents website and, when configured, issues a fresh SQL query against Google Patents Public Datasets. Website blocks and BigQuery failures are logged independently. Results are merged by full publication ID with country and kind code. The ZIP contains no patent snapshots.

## Deploy

Unzip and commit the files to GitHub. Keep app.py as the Streamlit entry point. To enable BigQuery, enable the BigQuery API in a Google Cloud project and use a service account that can create query jobs in that project (BigQuery Job User). In Streamlit Secrets configure:

```toml
[google_patents_bigquery]
project = "your-query-project"
maximum_bytes_billed = 32212254720

[google_patents_bigquery.service_account]
# Copy the fields of your service-account JSON here as TOML keys.
# Include type, project_id, private_key_id, private_key, client_email,
# client_id, auth_uri, token_uri, and certificate URLs.
```

Keep credentials out of GitHub. BigQuery can charge the query project. The default cap is 30 GiB per run. If the scan exceeds the configured cap, BigQuery rejects the query rather than billing beyond it. Check the query estimate before increasing the cap. Dataset publication coverage may lag the website. Use of BigQuery without credentials is disabled and noted in the source log.

Upload the faculty roster, choose a year from 2000–2050 and optionally set a cutoff. Both Excel formats match the previous app. The detailed workbook identifies source coverage per patent and provides an error log if a source fails.

Google Patents Public Data by IFI CLAIMS Patent Services and Google, licensed CC BY 4.0. https://github.com/google/patents-public-data
