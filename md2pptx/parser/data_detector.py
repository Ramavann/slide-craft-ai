"""Detect chart-worthy numerical data patterns in text."""

import re


def extract_numerical_mentions(text: str) -> list[str]:
    """Extract significant numerical values from text."""
    patterns = [
        r'\$[\d,.]+[BMKTbmkt]?\b',                  # Currency: $6.6B, $109.1B
        r'[\d,.]+%',                                  # Percentages: 200%, 7%
        r'(?:USD|EUR|INR|₹|€|£)\s?[\d,.]+[BMKTbmkt]?',  # Currency with symbol
        r'\b\d{1,3}(?:,\d{3})+\b',                   # Large numbers: 77,000
        r'\b\d+\.?\d*\s?(?:GW|MW|kWh|TWh|Mt|bn|mn)\b',  # Units
        r'\b(?:FY|CY)\s?\d{2,4}\b',                  # Fiscal years
    ]
    mentions = []
    for pattern in patterns:
        matches = re.findall(pattern, text)
        mentions.extend(matches)
    return list(set(mentions))


def find_time_series(text: str) -> list[dict]:
    """Find year-value patterns suitable for line/bar charts."""
    series = []
    # Pattern: year followed by numeric value
    pattern = r'(?:(?:FY|CY|Year)?\s*(?:20\d{2}|19\d{2}))\s*[:\-–]?\s*([\d,.]+[BMKTbmkt%]?)'
    for match in re.finditer(pattern, text):
        series.append({
            'year': re.search(r'((?:FY\s?)?(?:20\d{2}|19\d{2}))', match.group()).group(),
            'value': match.group(1),
        })
    return series


def find_comparison_data(text: str) -> list[dict]:
    """Find entity-value pairs for comparison charts."""
    comparisons = []
    # Pattern: Name: value or Name - value
    pattern = r'([A-Z][A-Za-z\s&]+):\s*([\d,.]+[BMKTbmkt%]?)'
    for match in re.finditer(pattern, text):
        comparisons.append({
            'entity': match.group(1).strip(),
            'value': match.group(2),
        })
    return comparisons


def parse_numeric_value(val: str) -> float:
    """Convert string like '$6.6B' or '200%' to float."""
    val = val.strip()
    val = re.sub(r'[$€£₹,\s]', '', val)
    multiplier = 1
    if val.endswith('%'):
        val = val[:-1]
    elif val.upper().endswith('T'):
        val = val[:-1]
        multiplier = 1_000_000_000_000
    elif val.upper().endswith('B') or val.upper().endswith('BN'):
        val = val.rstrip('BNbn')
        multiplier = 1_000_000_000
    elif val.upper().endswith('M') or val.upper().endswith('MN'):
        val = val.rstrip('MNmn')
        multiplier = 1_000_000
    elif val.upper().endswith('K'):
        val = val[:-1]
        multiplier = 1_000
    # Strip unit suffixes
    val = re.sub(r'[A-Za-z]+$', '', val).strip()
    try:
        return float(val) * multiplier
    except (ValueError, TypeError):
        return 0.0
