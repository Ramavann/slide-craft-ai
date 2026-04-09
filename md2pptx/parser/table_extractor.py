"""Extract and parse markdown pipe-delimited tables."""

import re
from md2pptx.models import MarkdownTable


def is_separator_row(line: str) -> bool:
    return bool(re.match(r'^\s*\|[\s:*-]+(\|[\s:*-]+)*\|\s*$', line))


def parse_table_row(line: str) -> list[str]:
    line = line.strip()
    if line.startswith('|'):
        line = line[1:]
    if line.endswith('|'):
        line = line[:-1]
    return [cell.strip() for cell in line.split('|')]


def is_numeric(val: str) -> bool:
    cleaned = re.sub(r'[,$%€£₹\s]', '', val)
    cleaned = cleaned.replace('B', '').replace('M', '').replace('K', '').replace('T', '')
    cleaned = cleaned.replace('GW', '').replace('MW', '').replace('kWh', '')
    cleaned = cleaned.strip()
    if not cleaned or cleaned in ('N/A', 'n/a', '-', '—', 'TBD', ''):
        return False
    try:
        float(cleaned)
        return True
    except ValueError:
        return False


def detect_numeric_columns(headers: list[str], rows: list[list[str]]) -> list[int]:
    """Find columns that are predominantly numeric."""
    if not rows:
        return []
    numeric_cols = []
    for col_idx in range(len(headers)):
        numeric_count = 0
        total = 0
        for row in rows:
            if col_idx < len(row):
                val = row[col_idx]
                if val.strip() and val.strip() not in ('N/A', '-', '—'):
                    total += 1
                    if is_numeric(val):
                        numeric_count += 1
        if total > 0 and numeric_count / total >= 0.5:
            numeric_cols.append(col_idx)
    return numeric_cols


def extract_tables(text: str) -> list[MarkdownTable]:
    """Extract all markdown tables from text."""
    tables = []
    lines = text.split('\n')
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if '|' in line and i + 1 < len(lines) and is_separator_row(lines[i + 1]):
            headers = parse_table_row(line)
            i += 2  # skip separator
            rows = []
            while i < len(lines) and '|' in lines[i] and lines[i].strip():
                row = parse_table_row(lines[i])
                # Pad or trim to match header count
                while len(row) < len(headers):
                    row.append('')
                row = row[:len(headers)]
                rows.append(row)
                i += 1
            numeric_cols = detect_numeric_columns(headers, rows)
            tables.append(MarkdownTable(
                headers=headers,
                rows=rows,
                numeric_columns=numeric_cols,
            ))
        else:
            i += 1
    return tables
