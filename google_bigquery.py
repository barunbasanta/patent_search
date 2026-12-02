"""One bounded BigQuery patent search per reporting run."""
from datetime import datetime
import re

from patent_search import GOOGLE, ID_PATTERN, Patent, tokens

QUERY = r"""
CREATE TEMP FUNCTION name_key(value STRING) AS ((
  SELECT STRING_AGG(part, ' ' ORDER BY part)
  FROM UNNEST(REGEXP_EXTRACT_ALL(
    REGEXP_REPLACE(NORMALIZE_AND_CASEFOLD(value, NFKD), r'\p{M}', ''),
    r'[a-z0-9]+'
  )) AS part
));
SELECT publication_number, publication_date,
       (SELECT text FROM UNNEST(title_localized) ORDER BY IF(language = 'en', 0, 1) LIMIT 1) AS title,
       IF(ARRAY_LENGTH(inventor) > 0, inventor,
          ARRAY(SELECT h.name FROM UNNEST(inventor_harmonized) AS h WHERE h.name IS NOT NULL)) AS inventors,
       IF(ARRAY_LENGTH(assignee) > 0, assignee,
          ARRAY(SELECT h.name FROM UNNEST(assignee_harmonized) AS h WHERE h.name IS NOT NULL)) AS assignees
FROM `patents-public-data.patents.publications`
WHERE publication_date BETWEEN @start AND @end
AND (
  EXISTS(SELECT 1 FROM UNNEST(inventor) AS n WHERE name_key(n) IN UNNEST(@names))
  OR EXISTS(SELECT 1 FROM UNNEST(inventor_harmonized) AS n WHERE name_key(n.name) IN UNNEST(@names))
)
"""


def parse_row(row, start, end):
    pid = re.sub(r"[-\s]", "", row.publication_number or "").upper()
    if not ID_PATTERN.fullmatch(pid) or re.fullmatch(r"US\d+", pid):
        return None
    try:
        day = datetime.strptime(str(row.publication_date), "%Y%m%d").date()
    except ValueError:
        return None
    if not start <= day <= end:
        return None
    return Patent(pid, day, row.title or "", ", ".join(filter(None, row.assignees or ())),
                  tuple(filter(None, row.inventors or ())), f"{GOOGLE}/patent/{pid}/en",
                  document_verified=True, sources={"Google Patents Public Datasets (BigQuery)"})


def search(roster, start, end, settings):
    from google.cloud import bigquery
    from google.oauth2 import service_account

    project = settings["project"]
    limit = int(settings.get("maximum_bytes_billed", 30 * 1024**3))
    if limit <= 0:
        raise ValueError("BigQuery maximum_bytes_billed must be positive.")
    credentials = service_account.Credentials.from_service_account_info(
        dict(settings["service_account"]), scopes=["https://www.googleapis.com/auth/bigquery"],
    )
    aliases = sorted({" ".join(tokens(n)) for f in roster for n in f.search_names()})
    config = bigquery.QueryJobConfig(
        use_query_cache=False, maximum_bytes_billed=limit,
        query_parameters=[
            bigquery.ScalarQueryParameter("start", "INT64", int(start.strftime("%Y%m%d"))),
            bigquery.ScalarQueryParameter("end", "INT64", int(end.strftime("%Y%m%d"))),
            bigquery.ArrayQueryParameter("names", "STRING", aliases),
        ],
    )
    with bigquery.Client(project=project, credentials=credentials, location="US") as client:
        job = client.query(QUERY, job_config=config, timeout=30)
        try:
            return [p for row in job.result(timeout=120) if (p := parse_row(row, start, end))]
        except TimeoutError:
            job.cancel()
            raise ValueError("BigQuery timed out and the query was cancelled.") from None
