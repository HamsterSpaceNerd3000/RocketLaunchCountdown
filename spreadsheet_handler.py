"""Fetch and parse the shared Google Sheets CSV export."""

import csv
import io
import re
import time

from urllib.parse import (
    urlparse,
    parse_qs
)

import requests

from timeline_handler import parse_timeline


CELL = re.compile(
    r"^([A-Z]+)([1-9][0-9]*)$",
    re.I
)

RANGE = re.compile(
    r"^([A-Z]+[1-9][0-9]*):"
    r"([A-Z]+[1-9][0-9]*)$",
    re.I
)

SHEET = re.compile(
    r"^/spreadsheets/d/([a-zA-Z0-9_-]+)"
)


# ============================================================
# CELL COORDINATES
# ============================================================

def coordinates(ref):

    match = CELL.fullmatch(ref)

    if not match:
        raise ValueError(
            f"Invalid cell reference: {ref}"
        )

    col = 0

    for char in match.group(1).upper():

        col = (
            col * 26
            + ord(char)
            - 64
        )

    return (
        int(match.group(2)) - 1,
        col - 1
    )


# ============================================================
# CSV RETRIEVAL
# ============================================================

def fetch_sheet(config):

    url = str(
        config.get("spreadsheet_link", "")
    ).strip()

    if not url:

        raise ValueError(
            "Spreadsheet link not configured"
        )

    parsed = urlparse(url)

    match = SHEET.match(
        parsed.path
    )

    if (
        parsed.scheme != "https"
        or parsed.netloc != "docs.google.com"
        or not match
    ):

        raise ValueError(
            "Invalid Google Sheets URL"
        )

    spreadsheet_id = match.group(1)

    gid = str(
        config.get("sheet_gid", "")
    ).strip()

    # If no GID is configured, use the GID in the URL.
    if not gid:

        query = parse_qs(
            parsed.query
        )

        fragment = parse_qs(
            parsed.fragment
        )

        gid = (
            fragment.get("gid", [""])[0]
            or query.get("gid", [""])[0]
            or "0"
        )

    if not gid.isdigit():

        raise ValueError(
            "Spreadsheet GID must be numeric"
        )

    export_url = (
        "https://docs.google.com/"
        f"spreadsheets/d/{spreadsheet_id}/export"
    )

    params = {
        "format": "csv",
        "gid": gid,

        # Unique value for every request.
        "_": time.time_ns()
    }

    headers = {
        "Cache-Control": "no-cache, no-store",
        "Pragma": "no-cache",
        "Accept": "text/csv"
    }

    response = requests.get(
        export_url,
        params=params,
        headers=headers,
        timeout=(5, 10)
    )

    response.raise_for_status()

    content_type = response.headers.get(
        "Content-Type", ""
    ).lower()

    content = response.content.decode(
        "utf-8-sig"
    )

    # Google can return a login page instead of CSV.
    if (
        "text/html" in content_type
        or content.lstrip().lower().startswith(
            ("<!doctype html", "<html")
        )
    ):

        raise ValueError(
            "Google returned an HTML page instead of CSV. "
            "Check spreadsheet sharing permissions."
        )

    grid = list(
        csv.reader(
            io.StringIO(content)
        )
    )

    if not grid or not any(
        any(cell.strip() for cell in row)
        for row in grid
    ):

        raise ValueError(
            "Spreadsheet returned no data"
        )

    return grid


# ============================================================
# CELL AND RANGE EXTRACTION
# ============================================================

def extract_values(grid, reference):

    reference = str(
        reference
    ).strip().upper()

    if not reference:
        return []

    match = RANGE.fullmatch(
        reference
    )

    if match:

        r1, c1 = coordinates(
            match.group(1)
        )

        r2, c2 = coordinates(
            match.group(2)
        )

    elif CELL.fullmatch(reference):

        r1, c1 = coordinates(
            reference
        )

        r2, c2 = r1, c1

    else:

        raise ValueError(
            f"Invalid cell reference: {reference}"
        )

    if r1 > r2 or c1 > c2:

        raise ValueError(
            f"Invalid cell range: {reference}"
        )

    values = []

    for row in range(
        r1,
        min(r2 + 1, len(grid))
    ):

        for col in range(
            c1,
            min(c2 + 1, len(grid[row]))
        ):

            value = str(
                grid[row][col]
            ).strip()

            if value:
                values.append(value)

    return values


# ============================================================
# MAIN SPREADSHEET LOADER
# ============================================================

def load_sheet_data(config):

    try:

        # Only one network request is made.
        grid = fetch_sheet(config)

    except (
        requests.RequestException,
        ValueError
    ) as exc:

        return {
            "error": f"Spreadsheet sync failed: {exc}"
        }

    result = {
        "weather": "N/A",
        "range": "N/A",
        "vehicle": "N/A",
        "concerns": "No Data",
        "warnings": []
    }

    # Parse timeline independently of status cell settings.
    result["timeline"] = parse_timeline(
        grid
    )

    targets = {
        "weather": config.get(
            "weather_sheet_cell", ""
        ),

        "range": config.get(
            "range_sheet_cell", ""
        ),

        "vehicle": config.get(
            "vehicle_sheet_cell", ""
        ),

        "concerns": config.get(
            "concerns_sheet_cell", ""
        )
    }

    for key, reference in targets.items():

        try:

            values = extract_values(
                grid,
                reference
            )

        except ValueError as exc:

            result["warnings"].append(
                f"{key}: {exc}"
            )

            continue

        if not values:
            continue

        if key == "concerns":

            result[key] = ", ".join(
                values
            )

        else:

            result[key] = values[0]

    return result