"""Parameterized Google Patents Public Datasets query."""
from __future__ import annotations

import json
from datetime import datetime

from patents import Patent, normalize_patent_id, tokens

SQL = r"""
WITH candidates AS (
  SELECT publication_number, kind_code,
    IF(country_code = 'US' AND kind_code IN ('B1', 'B2'),
        COALESCE(NULLIF(grant_date, 0), publication_date), publication_date) AS event_date,
    COALESCE(
      (SELECT text FROM UNNEST(title_localized) WHERE language = 'en' AND text != '' LIMIT 1),
      (SELECT text FROM UNNEST(title_localized) WHERE text != '' LIMIT 1), '') AS title,
    ARRAY_CONCAT(IFNULL(inventor, []),
                 ARRAY(SELECT entry.name FROM UNNEST(inventor_harmonized) entry
                       WHERE entry.name IS NOT NULL)) AS inventor_names,
    IF(ARRAY_LENGTH(assignee) > 0, assignee,
       ARRAY(SELECT entry.name FROM UNNEST(assignee_harmonized) entry
             WHERE entry.name IS NOT NULL)) AS assignees
  FROM `patents-public-data.patents.publications`
  WHERE ((country_code = 'US' AND kind_code IN ('A1', 'A2', 'B1', 'B2'))
         OR (country_code = 'WO' AND kind_code IN ('A1', 'A2')))
    AND ((publication_date BETWEEN @start_date AND @end_date)
         OR (grant_date BETWEEN @start_date AND @end_date))
)
SELECT publication_number, event_date, title, inventor_names, assignees
FROM candidates
WHERE event_date BETWEEN @start_date AND @end_date
  AND (REPLACE(UPPER(publication_number), '-', '') IN UNNEST(@exact_ids)
  OR EXISTS (
    SELECT 1
    FROM UNNEST(inventor_names) AS inventor_name
    WHERE REGEXP_CONTAINS(
      REGEXP_REPLACE(NORMALIZE_AND_CASEFOLD(REPLACE(inventor_name, 'ı', 'i'), NFKD),
                     r'[^a-z0-9]', ''), @surname_pattern)
  )
)
ORDER BY publication_number
"""


class SearchUnavailable(RuntimeError):
    """The public source did not return a complete response."""


def query_patents(faculty, start, end, project, service_account_json=None, max_gib=20, exact_ids=()):
    import re

    from google.api_core import exceptions
    from google.auth import exceptions as auth_errors
    from google.cloud import bigquery
    from google.oauth2 import service_account

    if not project:
        raise SearchUnavailable("Set GCP_PROJECT to the Google Cloud project that will run the query.")
    credentials = None
    if service_account_json:
        try:
            info = json.loads(service_account_json) if isinstance(service_account_json, str) else dict(service_account_json)
            credentials = service_account.Credentials.from_service_account_info(info)
        except (ValueError, TypeError, auth_errors.GoogleAuthError) as error:
            raise SearchUnavailable("BIGQUERY_SERVICE_ACCOUNT_JSON must contain the complete Google service account JSON. Check that private_key retains its original newline escapes.") from error

    surnames = sorted({tokens(form)[-1] for person in faculty for form in person.forms if len(tokens(form)) >= 2})
    id_variants = set(exact_ids)
    for identifier in exact_ids:
        if re.fullmatch(r"US20\d{2}0\d{6}A[12]", identifier):
            id_variants.add(identifier[:6] + identifier[7:])
    config = bigquery.QueryJobConfig(
        maximum_bytes_billed=int(max_gib * 1024**3),
        query_parameters=[
            bigquery.ScalarQueryParameter("start_date", "INT64", int(start.strftime("%Y%m%d"))),
            bigquery.ScalarQueryParameter("end_date", "INT64", int(end.strftime("%Y%m%d"))),
            bigquery.ArrayQueryParameter("exact_ids", "STRING", sorted(id_variants)),
            bigquery.ScalarQueryParameter("surname_pattern", "STRING", "|".join(map(re.escape, surnames))),
        ],
    )
    job = None
    try:
        with bigquery.Client(project=project, credentials=credentials, location="US") as client:
            job = client.query(SQL, job_config=config, timeout=30)
            records = list(job.result(timeout=150))
    except (exceptions.BadRequest, exceptions.Forbidden) as error:
        message = str(error).lower()
        if "maximum bytes billed" in message or "bytes billed limit" in message or "limit for bytes billed" in message:
            raise SearchUnavailable("The query exceeded BIGQUERY_MAX_GIB. Increase the cap if authorized and run again.") from error
        raise SearchUnavailable("BigQuery rejected the query. Check the project, billing, API access, and service account permissions.") from error
    except (exceptions.GoogleAPICallError, auth_errors.GoogleAuthError, TimeoutError) as error:
        if job is not None and isinstance(error, TimeoutError):
            try:
                job.cancel(timeout=10)
            except (exceptions.GoogleAPICallError, TimeoutError):
                pass
        raise SearchUnavailable("BigQuery did not complete the search. Check credentials, connection, and quota, then rerun.") from error
    return [Patent(normalize_patent_id(row.publication_number), row.title,
                   datetime.strptime(str(row.event_date), "%Y%m%d").date(),
                   tuple(row.inventor_names or ()), tuple(row.assignees or ())) for row in records]
