"""Compare completed live search results with an optional Excel benchmark."""
from io import BytesIO
import re

from openpyxl import load_workbook


def patent_key(value):
    return re.sub(r"[-\s]", "", str(value)).upper()


def benchmark_ids(content, year):
    workbook = load_workbook(BytesIO(content), read_only=True, data_only=True)
    try:
        sheet = workbook["Patents By Faculty"] if "Patents By Faculty" in workbook.sheetnames else workbook.active
        header = None
        ids = set()
        for row in sheet.values:
            if header is None:
                labels = [str(value or "").strip().casefold() for value in row]
                if "patent id" in labels:
                    header = labels
                    id_col = labels.index("patent id")
                    year_col = labels.index("year published or granted") if "year published or granted" in labels else None
                continue
            if len(row) <= id_col or not row[id_col]:
                continue
            if year_col is not None and (len(row) <= year_col or str(row[year_col]).strip() != str(year)):
                continue
            ids.add(patent_key(row[id_col]))
        if not ids:
            raise ValueError(f"No benchmark patent IDs for {year} were found. Use the formatted workbook for that year.")
        return ids
    finally:
        workbook.close()


def compare_ids(live, reference):
    return live & reference, live - reference, reference - live
