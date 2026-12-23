import csv
import io
import json
import logging
import os
import re
import sys
from datetime import datetime

import gspread
import requests
from google.oauth2.service_account import Credentials


# -----------------------------------------------------------------------------
# BTL CONFIGURATION
# -----------------------------------------------------------------------------
CARD_ID = 7568
SPREADSHEET_ID = "1_j4elUFI1l9y4obsuV3jMttrUkQwLRtUnhOkJkt5tlY"
WORKSHEET_NAME = "sheet1"
CHUNK_SIZE = 4000

METABASE_URL = os.environ.get("METABASE_URL", "").strip().rstrip("/")
METABASE_API_KEY = os.environ.get("METABASE_API_KEY", "").strip()
GOOGLE_SERVICE_ACCOUNT_JSON = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()

DATE_HEADERS = {
    "createddate",
    "meetingscheduledate",
    "meetingdonedate",
    "orderclosuredate",
}
NUMERIC_HEADERS = {"monthlybill", "leadscore"}
SCORE_RANGE_HEADERS = {"leadscorerange"}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)


def normalize_header(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value).strip().lower())


def require_config() -> None:
    missing = []
    if not METABASE_URL:
        missing.append("METABASE_URL")
    if not METABASE_API_KEY:
        missing.append("METABASE_API_KEY")
    if not GOOGLE_SERVICE_ACCOUNT_JSON:
        missing.append("GOOGLE_SERVICE_ACCOUNT_JSON")
    if missing:
        raise RuntimeError("Missing GitHub Actions secret(s): " + ", ".join(missing))


def fetch_metabase_csv() -> str:
    url = f"{METABASE_URL}/api/card/{CARD_ID}/query/csv"
    headers = {
        "X-API-Key": METABASE_API_KEY,
        "Accept": "text/csv",
    }

    logging.info("Requesting Metabase saved question %s", CARD_ID)
    response = requests.post(
        url,
        headers=headers,
        json={"format_rows": False},
        timeout=(30, 1800),
    )

    if not response.ok:
        # Do not print request headers or credentials.
        body = (response.text or "")[:1500]
        raise RuntimeError(
            f"Metabase export failed: HTTP {response.status_code}. "
            f"Response: {body}"
        )

    content = response.content.decode("utf-8-sig", errors="replace")
    if not content.strip():
        raise RuntimeError("Metabase returned an empty CSV response; Google Sheet was not changed.")

    return content


def parse_csv(csv_text: str):
    reader = csv.reader(io.StringIO(csv_text))
    parsed = [row for row in reader if row and any(str(cell).strip() for cell in row)]

    if len(parsed) < 2:
        raise RuntimeError(
            "Metabase CSV contains a header but no data rows; "
            "Google Sheet was not changed."
        )

    headers = [str(x).strip() for x in parsed[0]]
    normalized = [normalize_header(x) for x in headers]

    if not any(h in {"leadid", "lead_id"} for h in normalized):
        raise RuntimeError(
            "CSV validation failed: expected a Lead ID column. "
            f"Received headers: {headers}"
        )

    if not any(h in {"createddate", "created_date"} for h in normalized):
        raise RuntimeError(
            "CSV validation failed: expected a created_date column. "
            f"Received headers: {headers}"
        )

    width = len(headers)
    data_rows = []
    for row_number, row in enumerate(parsed[1:], start=2):
        if len(row) > width:
            raise RuntimeError(
                f"CSV row {row_number} has {len(row)} cells but header has {width}."
            )
        if len(row) < width:
            row = row + [""] * (width - len(row))
        data_rows.append(row)

    if not data_rows:
        raise RuntimeError("No BTL data rows found; Google Sheet was not changed.")

    return headers, normalized, data_rows


def parse_ist_datetime_to_sheets_serial(value: str):
    """Convert the timestamp's displayed wall-clock value to a Sheets serial.

    The SQL query already adds +05:30. We therefore preserve the timestamp's
    displayed clock time and do not apply another timezone conversion here.
    """
    value = str(value).strip()
    if not value:
        return ""

    candidate = value.replace("Z", "+00:00")
    try:
        parsed = datetime.fromisoformat(candidate)
    except ValueError as exc:
        raise ValueError(f"Could not parse IST date/time value {value!r}") from exc

    # Preserve the displayed time from the SQL output (already shifted to IST).
    if parsed.tzinfo is not None:
        parsed = parsed.replace(tzinfo=None)

    sheets_epoch = datetime(1899, 12, 30)
    return (parsed - sheets_epoch).total_seconds() / 86400.0


def parse_numeric(value: str):
    value = str(value).strip()
    if value == "":
        return ""
    try:
        number = float(value.replace(",", ""))
        if number.is_integer():
            return int(number)
        return number
    except ValueError:
        # Keep unexpected non-numeric values rather than silently discarding them.
        return value


def clean_score_range(value: str) -> str:
    """Unwrap SQL's Excel-safe expression so Sheets stores a plain text range."""
    value = str(value).strip()
    if value.startswith('="') and value.endswith('"') and len(value) >= 3:
        return value[2:-1]
    return value


def prepare_sheet_values(headers, normalized_headers, rows):
    prepared = [headers]

    for row in rows:
        output_row = []
        for header_key, value in zip(normalized_headers, row):
            if value is None:
                output_row.append("")
            elif header_key in DATE_HEADERS:
                output_row.append(parse_ist_datetime_to_sheets_serial(value))
            elif header_key in NUMERIC_HEADERS:
                output_row.append(parse_numeric(value))
            elif header_key in SCORE_RANGE_HEADERS:
                output_row.append(clean_score_range(value))
            else:
                output_row.append(str(value))
        prepared.append(output_row)

    return prepared


def column_letter(column_number: int) -> str:
    result = ""
    while column_number:
        column_number, remainder = divmod(column_number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def connect_google_sheet():
    try:
        service_account_info = json.loads(GOOGLE_SERVICE_ACCOUNT_JSON)
    except json.JSONDecodeError as exc:
        raise RuntimeError(
            "GOOGLE_SERVICE_ACCOUNT_JSON is not valid JSON. Paste the complete service-account JSON into the GitHub secret."
        ) from exc

    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    credentials = Credentials.from_service_account_info(
        service_account_info,
        scopes=scopes,
    )
    client = gspread.authorize(credentials)
    spreadsheet = client.open_by_key(SPREADSHEET_ID)

    try:
        worksheet = spreadsheet.worksheet(WORKSHEET_NAME)
    except gspread.WorksheetNotFound as exc:
        available = [ws.title for ws in spreadsheet.worksheets()]
        raise RuntimeError(
            f"Worksheet {WORKSHEET_NAME!r} was not found. Existing tabs: {available}"
        ) from exc

    return worksheet


def write_to_google_sheet(headers, rows):
    worksheet = connect_google_sheet()
    total_rows = len(rows)
    total_columns = len(headers)

    logging.info(
        "Writing %s BTL data rows and %s columns to spreadsheet tab %s",
        total_rows - 1,
        total_columns,
        WORKSHEET_NAME,
    )

    # Data has already been fetched and validated before the old sheet is cleared.
    worksheet.clear()
    worksheet.resize(rows=total_rows, cols=total_columns)

    for start in range(0, total_rows, CHUNK_SIZE):
        chunk = rows[start : start + CHUNK_SIZE]
        start_row = start + 1
        end_row = start + len(chunk)
        worksheet.update(
            range_name=f"A{start_row}",
            values=chunk,
            value_input_option="RAW",
        )
        logging.info("Uploaded sheet rows %s to %s", start_row, end_row)

    # Format IST timestamp columns as real date-time values in Google Sheets.
    for index, header_key in enumerate([normalize_header(h) for h in headers], start=1):
        letter = column_letter(index)
        if header_key in DATE_HEADERS and total_rows >= 2:
            worksheet.format(
                f"{letter}2:{letter}{total_rows}",
                {
                    "numberFormat": {
                        "type": "DATE_TIME",
                        "pattern": "yyyy-mm-dd hh:mm:ss",
                    }
                },
            )
        elif header_key in SCORE_RANGE_HEADERS and total_rows >= 2:
            # Keep ranges such as 2-5 as text, never as dates.
            worksheet.format(
                f"{letter}2:{letter}{total_rows}",
                {"numberFormat": {"type": "TEXT"}},
            )

    worksheet.freeze(rows=1)
    logging.info(
        "SUCCESS: Question %s refreshed Google Sheet tab %s with %s data rows.",
        CARD_ID,
        WORKSHEET_NAME,
        total_rows - 1,
    )


def main():
    require_config()
    csv_text = fetch_metabase_csv()
    headers, normalized_headers, data_rows = parse_csv(csv_text)
    sheet_values = prepare_sheet_values(headers, normalized_headers, data_rows)

    logging.info("CSV validated: %s columns, %s data rows", len(headers), len(data_rows))
    write_to_google_sheet(headers, sheet_values)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        logging.exception("BTL sync failed: %s", exc)
        sys.exit(1)
