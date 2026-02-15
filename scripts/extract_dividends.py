#!/usr/bin/env python3
"""
Fidelity 1099-DIV Dividend Transaction Extractor

Extracts dividend and distribution transactions from Fidelity Tax Reporting
Statements using word-level position extraction for accurate column mapping.

Handles:
- Box 1a: Total Ordinary Dividends
- Box 1b: Qualified Dividends
- Box 7: Foreign Tax Paid
- Box 11: Exempt-Interest Dividends
- Box 12: Private Activity Bond Interest

Key features:
- Handles !C prefix (CORRECTED entries) with/without space
- Uses x-position column mapping for accurate value extraction
- Tracks symbols correctly using separator lines (dashes)
- Handles various symbol formats including ISIN numbers

Usage:
    python extract_dividends.py <pdf_path> [--output <xlsx_path>]
"""

import re
import sys
from datetime import datetime
from pathlib import Path
from collections import defaultdict

try:
    import pdfplumber
except ImportError:
    print("Error: pdfplumber required. Install with: pip install pdfplumber")
    sys.exit(1)


# Regex patterns
# Standard format: "DESCRIPTION,SYMBOL,CUSIP" (3 fields)
# Examples:
#   CHUBB LIMITED COM NPV ISIN #CH0044328745,CB,H1467J104
#   ANALOG DEVICES INC COM USD0.16 2/3,ADI,032654105
#   YUM! BRANDS INC,YUM,988498101
#   3M CO,MMM,88579Y101
#   DANONE ADR-EA CNV INTO 1/5 EUR0.25(CBK),DANOY,23636T100
SYMBOL_PATTERN_3FIELD = re.compile(
    r'^([A-Z0-9][A-Z0-9 &\-\.\'#/\*!()\$]+?)'  # Description (can start with digit, allows !, (), $)
    r',([A-Z]{1,5}),'                           # Symbol (1-5 uppercase letters)
    r'([A-Z0-9]{9})$'                           # CUSIP (9 alphanumeric)
)

# Alternative format: "DESCRIPTION,CUSIP" (2 fields, no symbol)
# Examples:
#   ALLERGAN PLC. COM USD0.0001 *EXCHANGED,G0177J108
#   AON PLC COM USD0.01 CL A *EXCHANGED FOR,G0408V102
#   UNILEVER NV EUR0.16(NEW YORK SHARES),904784709
SYMBOL_PATTERN_2FIELD = re.compile(
    r'^([A-Z][A-Z0-9 &\-\.\'\*#/()\$]+)'  # Description (allows parentheses, $)
    r',([A-Z0-9]{9})$'                     # CUSIP
)

# Date pattern that handles !C prefix with or without space
# Matches: "01/10/20", "!C 02/11/20", "!C02/11/20"
# Must be followed by whitespace and amounts (not more date digits like 03/30/2021)
DATE_PATTERN = re.compile(r'^!?C?\s*(\d{2}/\d{2}/\d{2})(?:\s|$)')

# Separator line pattern (dashes separating symbol groups)
SEPARATOR_PATTERN = re.compile(r'^[\- ]+$')

# Subtotals line pattern
SUBTOTALS_PATTERN = re.compile(r'^Subtotals?\s', re.IGNORECASE)

# Page footer pattern to exclude
FOOTER_PATTERN = re.compile(r'Pages?\s+\d+\s+of\s+\d+', re.IGNORECASE)

# Column x-position boundaries for dividend sections
# Calibrated from actual Fidelity 1099 2020 format:
#   1a header at x=124, values at x~130
#   1b header at x=344, values at x~363
#   11 header at x=486 (Exempt Interest), values at x~500+
#   12 header at x=573 (Private Activity)
#   7 header at x=702 (Foreign Tax), values at x~709+
COLUMN_BOUNDARIES = {
    'box_1a': (100, 200),           # Ordinary Dividends - x~130
    'box_1b': (340, 420),           # Qualified Dividends - x~363
    'box_11': (480, 575),           # Exempt-Interest Dividends
    'box_12': (575, 700),           # Private Activity Bond Interest
    'box_7': (700, 800),            # Foreign Tax Paid
}


def parse_amount(s):
    """Parse amount string to float, handling commas and parentheses."""
    if not s:
        return 0.0
    s = s.strip()
    # Handle negative amounts in parentheses
    if s.startswith('(') and s.endswith(')'):
        s = '-' + s[1:-1]
    return float(s.replace(',', ''))


def is_dividend_section(text):
    """Check if current page contains dividend section (not capital gains)."""
    # Must have dividend section header
    if "Dividends and Distributions" not in text:
        return False
    # Exclude pages that are primarily Capital Gains sections
    # These have "Total Capital Gains Distributions Detail" header near top
    lines = text.split('\n')[:25]  # Check first 25 lines
    for line in lines:
        if "Total Capital Gains Distributions Detail" in line:
            return False
        if "Capital Gain Distr" in line and "2a" in line:
            return False
    return True


def extract_dividends_from_pdf(pdf_path):
    """
    Extract all dividend transactions from a Fidelity 1099 PDF.

    Uses text-based symbol tracking with word-level x-position mapping
    for accurate column assignment.

    Returns:
        Tuple of (list of dividend transactions, dict of totals)
    """
    transactions = []
    totals = defaultdict(float)

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages):
            text = page.extract_text() or ""

            # Only process dividend sections
            if not is_dividend_section(text):
                continue

            # Parse text lines for symbol and date info
            lines = text.split('\n')

            # Track current symbol - reset at start of each page
            current_symbol = None
            current_description = None
            current_cusip = None

            # Get words with positions for value extraction
            words = page.extract_words()
            if not words:
                continue

            # Group words by y position (use smaller tolerance for precision)
            y_tolerance = 3
            word_by_y = defaultdict(list)
            for word in words:
                y_key = round(word['top'] / y_tolerance) * y_tolerance
                word_by_y[y_key].append(word)

            # Create a mapping from text lines to y positions by finding dates
            line_y_map = {}
            sorted_ys = sorted(word_by_y.keys())

            for y_key in sorted_ys:
                line_words = sorted(word_by_y[y_key], key=lambda w: w['x0'])
                line_text = ' '.join(w['text'] for w in line_words)

                # Skip footer lines
                if FOOTER_PATTERN.search(line_text):
                    continue

                # Try to match this to a text line by date
                for i, tline in enumerate(lines):
                    if i in line_y_map:
                        continue
                    # Check for date match
                    date_match = DATE_PATTERN.match(tline.strip())
                    if date_match:
                        date_str = date_match.group(1)
                        if date_str in line_text:
                            line_y_map[i] = y_key
                            break

            # Process each text line
            for i, line in enumerate(lines):
                line_stripped = line.strip()
                if not line_stripped:
                    continue

                # Check for separator line (dashes) - reset symbol context
                if SEPARATOR_PATTERN.match(line_stripped):
                    current_symbol = None
                    current_description = None
                    current_cusip = None
                    continue

                # Skip subtotals lines
                if SUBTOTALS_PATTERN.match(line_stripped):
                    continue

                # Skip footer lines
                if FOOTER_PATTERN.search(line_stripped):
                    continue

                # Check for symbol line (try 3-field pattern first, then 2-field)
                symbol_match = SYMBOL_PATTERN_3FIELD.match(line_stripped)
                if symbol_match:
                    current_description = symbol_match.group(1).strip()
                    current_symbol = symbol_match.group(2).strip()
                    current_cusip = symbol_match.group(3).strip()
                    continue

                # Try 2-field pattern (no symbol, just description and CUSIP)
                symbol_match_2 = SYMBOL_PATTERN_2FIELD.match(line_stripped)
                if symbol_match_2:
                    current_description = symbol_match_2.group(1).strip()
                    current_cusip = symbol_match_2.group(2).strip()
                    # Derive symbol from CUSIP for exchanged securities
                    current_symbol = current_cusip[:4]  # Use first 4 chars of CUSIP as placeholder
                    continue

                # Check for date line (dividend entry)
                date_match = DATE_PATTERN.match(line_stripped)
                if not date_match:
                    continue

                if not current_symbol:
                    continue

                date_str = date_match.group(1)
                is_corrected = line_stripped.startswith('!C')

                # Find the corresponding word line for value extraction
                y_key = line_y_map.get(i)

                # Initialize amounts
                amounts = {
                    'box_1a': 0.0,
                    'box_1b': 0.0,
                    'box_11': 0.0,
                    'box_12': 0.0,
                    'box_7': 0.0,
                }

                if y_key is not None:
                    # Extract amounts by x-position
                    line_words = word_by_y[y_key]

                    # Skip if this looks like a footer line
                    line_text = ' '.join(w['text'] for w in line_words)
                    if FOOTER_PATTERN.search(line_text):
                        continue

                    for word in line_words:
                        x = word['x0']
                        text = word['text']

                        # Skip non-numeric values (dates, symbols, etc.)
                        if not re.match(r'^[\d,.\-()]+$', text):
                            continue

                        try:
                            val = parse_amount(text)
                        except ValueError:
                            continue

                        # Skip zero values
                        if val == 0:
                            continue

                        # Map to box based on x-position
                        bounds = COLUMN_BOUNDARIES
                        if bounds['box_1a'][0] <= x < bounds['box_1a'][1]:
                            amounts['box_1a'] = val
                        elif bounds['box_1b'][0] <= x < bounds['box_1b'][1]:
                            amounts['box_1b'] = val
                        elif bounds['box_11'][0] <= x < bounds['box_11'][1]:
                            amounts['box_11'] = val
                        elif bounds['box_12'][0] <= x < bounds['box_12'][1]:
                            amounts['box_12'] = val
                        elif bounds['box_7'][0] <= x < bounds['box_7'][1]:
                            amounts['box_7'] = val
                else:
                    # Fallback: parse from text line
                    parts = line_stripped.split()
                    numeric_vals = []
                    for part in parts:
                        if part.startswith('!C') or '/' in part:  # Skip dates
                            continue
                        try:
                            val = parse_amount(part)
                            if val > 0:
                                numeric_vals.append(val)
                        except ValueError:
                            continue

                    # Typically first value is box 1a, second is box 1b
                    if len(numeric_vals) >= 1:
                        amounts['box_1a'] = numeric_vals[0]
                    if len(numeric_vals) >= 2:
                        amounts['box_1b'] = numeric_vals[1]

                # Only add if we have some amounts
                if any(v != 0 for v in amounts.values()):
                    transaction = {
                        'date': date_str,
                        'symbol': current_symbol,
                        'description': current_description,
                        'cusip': current_cusip,
                        'corrected': is_corrected,
                        'box_1a_ordinary': amounts['box_1a'],
                        'box_1b_qualified': amounts['box_1b'],
                        'box_11_exempt_interest': amounts['box_11'],
                        'box_12_private_activity': amounts['box_12'],
                        'box_7_foreign_tax': amounts['box_7'],
                        'page': page_num + 1,
                    }
                    transactions.append(transaction)

                    # Update totals
                    for key, val in amounts.items():
                        totals[key] += val

    return transactions, dict(totals)


def summarize_by_symbol(transactions):
    """Group transactions by symbol and sum amounts."""
    by_symbol = defaultdict(lambda: defaultdict(float))

    for t in transactions:
        sym = t['symbol']
        by_symbol[sym]['box_1a'] += t['box_1a_ordinary']
        by_symbol[sym]['box_1b'] += t['box_1b_qualified']
        by_symbol[sym]['box_11'] += t['box_11_exempt_interest']
        by_symbol[sym]['box_12'] += t['box_12_private_activity']
        by_symbol[sym]['box_7'] += t['box_7_foreign_tax']
        by_symbol[sym]['count'] += 1

    return dict(by_symbol)


def summarize_by_month(transactions):
    """Group transactions by month."""
    by_month = defaultdict(lambda: defaultdict(float))

    for t in transactions:
        try:
            date = datetime.strptime(t['date'], '%m/%d/%y')
            month_key = date.strftime('%Y-%m')
        except ValueError:
            month_key = 'Unknown'

        by_month[month_key]['box_1a'] += t['box_1a_ordinary']
        by_month[month_key]['box_1b'] += t['box_1b_qualified']
        by_month[month_key]['box_11'] += t['box_11_exempt_interest']
        by_month[month_key]['box_12'] += t['box_12_private_activity']
        by_month[month_key]['box_7'] += t['box_7_foreign_tax']

    return dict(by_month)


def main():
    if len(sys.argv) < 2:
        print("Usage: extract_dividends.py <pdf_path> [--output <xlsx_path>]")
        sys.exit(1)

    pdf_path = sys.argv[1]

    print(f"Extracting dividends from: {pdf_path}")
    transactions, totals = extract_dividends_from_pdf(pdf_path)

    print(f"\n=== DIVIDEND EXTRACTION SUMMARY ===\n")
    print(f"Total transactions: {len(transactions)}")
    print(f"\nBox Totals:")
    print(f"  Box 1a (Ordinary Dividends):     ${totals.get('box_1a', 0):,.2f}")
    print(f"  Box 1b (Qualified Dividends):    ${totals.get('box_1b', 0):,.2f}")
    print(f"  Box 11 (Exempt Interest):        ${totals.get('box_11', 0):,.2f}")
    print(f"  Box 12 (Private Activity):       ${totals.get('box_12', 0):,.2f}")
    print(f"  Box 7 (Foreign Tax Paid):        ${totals.get('box_7', 0):,.2f}")

    # Show corrected entries
    corrected = [t for t in transactions if t['corrected']]
    if corrected:
        print(f"\nCorrected (!C) entries: {len(corrected)}")

    by_symbol = summarize_by_symbol(transactions)
    print(f"\nUnique symbols: {len(by_symbol)}")

    # Show specific entries as validation
    for test_sym in ['AGNC', 'CB', 'CHUBB']:
        entries = [t for t in transactions if t['symbol'] == test_sym]
        if entries:
            print(f"\n=== {test_sym} Entries ({len(entries)} total) ===")
            for t in entries[:5]:
                corrected_flag = " [CORRECTED]" if t['corrected'] else ""
                print(f"  {t['date']}: 1a=${t['box_1a_ordinary']:.2f}, 1b=${t['box_1b_qualified']:.2f}{corrected_flag}")

    return transactions, totals


if __name__ == "__main__":
    main()
