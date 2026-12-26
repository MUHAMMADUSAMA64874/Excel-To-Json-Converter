"""Read uploads and prepare one strict JSON document for preview and download."""

from datetime import date, time
import json
import math

import pandas as pd


def _json_cell(value):
    if pd.isna(value) or (isinstance(value, float) and not math.isfinite(value)):
        return None
    if isinstance(value, (date, time)):
        return value.isoformat()
    return value


def convert_upload(upload, *, preserve_text=False):
    """Return the original table and its JSON export, or raise before showing success."""
    upload.seek(0)
    # In text mode only genuinely blank cells are missing. Preserve literal
    # codes such as NA and leading zeros without stringifying Excel numbers.
    options = {"dtype": object, "keep_default_na": False, "na_values": [""]} if preserve_text else {}
    if upload.name.lower().endswith(".csv"):
        table = pd.read_csv(upload, encoding="utf-8-sig", **options)
    else:
        table = pd.read_excel(upload, **options)

    # Excel headers can be numbers or dates. JSON object keys must be strings.
    table.columns = table.columns.map(str)
    if not table.columns.is_unique:
        raise ValueError("Column names must be unique when converted to text.")

    records = table.to_dict(orient="records")
    for record in records:
        for name, value in record.items():
            record[name] = _json_cell(value)
    return table, json.dumps(records, ensure_ascii=False, allow_nan=False, indent=2)
