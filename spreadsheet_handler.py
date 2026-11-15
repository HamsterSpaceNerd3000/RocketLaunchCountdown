"""Fetch a Google Sheets CSV export once and extract configured cells."""
import csv
import io
import re
from urllib.parse import urlparse
import requests

CELL=re.compile(r'^([A-Z]+)([1-9][0-9]*)$',re.I)
RANGE = re.compile(
    r'^([A-Z]+[1-9][0-9]*):([A-Z]+[1-9][0-9]*)$',
    re.I
)
SHEET=re.compile(r'^/spreadsheets/d/([a-zA-Z0-9_-]+)')

def load_sheet_data(config):
    url=str(config.get('spreadsheet_link','')).strip()
    if not url: return {'error':'Spreadsheet link not configured'}
    parsed=urlparse(url)
    match=SHEET.match(parsed.path)
    if parsed.scheme!='https' or parsed.netloc!='docs.google.com' or not match:
        return {'error':'Invalid Google Sheets URL'}
    gid=str(config.get('sheet_gid','0')).strip() or '0'
    if not gid.isdigit(): return {'error':'Spreadsheet GID must be numeric'}
    targets={k:config.get(f'{k}_sheet_cell','') for k in ('weather','range','vehicle','concerns')}
    for cell in targets.values():
        if str(cell).strip() and not (
            CELL.fullmatch(str(cell).strip())
            or RANGE.fullmatch(str(cell).strip())
        ):
            return {'error':f'Invalid cell reference: {cell}'}
    export=f'https://docs.google.com/spreadsheets/d/{match.group(1)}/export'
    try:
        response=requests.get(export,params={'format':'csv','gid':gid},timeout=5)
        response.raise_for_status()
        grid=list(csv.reader(io.StringIO(response.text)))
    except requests.RequestException as exc:
        return {'error':f'Spreadsheet sync failed: {exc}'}
    result={'weather':'N/A','range':'N/A','vehicle':'N/A','concerns':'No Data'}
    
    def coordinates(ref):
        m = CELL.fullmatch(ref)

        col = 0
        for char in m.group(1).upper():
            col = col * 26 + ord(char) - 64

        return int(m.group(2)) - 1, col - 1


    for key, cell in targets.items():
        ref = str(cell).strip().upper()

        if not ref:
            continue

        match = RANGE.fullmatch(ref)

        if match:
            r1, c1 = coordinates(match.group(1))
            r2, c2 = coordinates(match.group(2))

        elif CELL.fullmatch(ref):
            r1, c1 = coordinates(ref)
            r2, c2 = r1, c1

        else:
            continue

        if r1 > r2 or c1 > c2:
            return {'error': f'Invalid cell range: {cell}'}

        values = []

        for row in range(r1, r2 + 1):
            if row >= len(grid):
                continue

            for col in range(c1, c2 + 1):
                if col < len(grid[row]):
                    value = grid[row][col].strip()

                    if value:
                        values.append(value)

        if values:
            if key == 'concerns':
                result[key] = ', '.join(values)
            else:
                result[key] = values[0]

    return result