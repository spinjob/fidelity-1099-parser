#!/usr/bin/env python3
"""
Fidelity 1099-B Sales Transaction Extractor

Extracts sales transactions from Fidelity Tax Reporting Statements and
categorizes them by 1099-B section:
- Box A: Short-term basis reported to IRS
- Box B: Short-term basis NOT reported to IRS
- Box D: Long-term basis reported to IRS
- Box E: Long-term basis NOT reported to IRS

Usage:
    python extract_sales.py <pdf_path> [--output <xlsx_path>]
"""

import re
import sys
from datetime import datetime
from pathlib import Path

try:
    import pdfplumber
except ImportError:
    print("Error: pdfplumber required. Install with: pip install pdfplumber")
    sys.exit(1)


# Regex patterns for parsing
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

# Separator line pattern (dashes separating symbol groups)
SEPARATOR_PATTERN = re.compile(r'^[\- ]+$')

# Sale patterns - handles Sale, Cash In Lieu, Merger, Redemption, Exchange
SALE_PATTERN = re.compile(
    r'^(Sale|Cash In Lieu|Merger|Redemption|Exchange)\s+'
    r'([\d,.]+)\s+'           # Quantity
    r'(\d{2}/\d{2}/\d{2})\s+' # Date Acquired
    r'(\d{2}/\d{2}/\d{2})\s+' # Date Sold
    r'([\d,.]+)\s+'           # Proceeds
    r'([\d,.]+)'              # Cost Basis
    r'(?:\([a-z]\))?',        # Optional wash sale indicator
    re.IGNORECASE
)

# Unknown basis pattern (no cost basis column)
UNKNOWN_BASIS_PATTERN = re.compile(
    r'^(Sale|Cash In Lieu|Merger|Redemption|Exchange)\s+'
    r'([\d,.]+)\s+'           # Quantity
    r'(\d{2}/\d{2}/\d{2})\s+' # Date Acquired (often "Various")
    r'(\d{2}/\d{2}/\d{2})\s+' # Date Sold
    r'([\d,.]+)$',            # Proceeds only
    re.IGNORECASE
)

# Unknown term pattern - has "Unknown" for date acquired and cost basis
# Format: "Cash In Lieu 0.946 Unknown 03/04/20 28.44 Unknown"
UNKNOWN_TERM_PATTERN = re.compile(
    r'^(Sale|Cash In Lieu|Merger|Redemption|Exchange)\s+'
    r'([\d,.]+)\s+'           # Quantity
    r'Unknown\s+'             # Date Acquired is "Unknown"
    r'(\d{2}/\d{2}/\d{2})\s+' # Date Sold
    r'([\d,.]+)\s+'           # Proceeds
    r'Unknown',               # Cost Basis is "Unknown"
    re.IGNORECASE
)

# Section header patterns - case insensitive, allow for spacing variations
SECTION_HEADERS = {
    'short_term_box_a': re.compile(r'Short-term transactions.*basis.*reported to the IRS.*Box A', re.IGNORECASE),
    'short_term_box_b': re.compile(r'Short-term transactions.*basis.*NOT.*reported.*Box B', re.IGNORECASE),
    'long_term_box_d': re.compile(r'Long-term transactions.*basis.*reported to the IRS.*Box D', re.IGNORECASE),
    'long_term_box_e': re.compile(r'Long-term transactions.*basis.*NOT.*reported.*Box E', re.IGNORECASE),
    'unknown_term': re.compile(r'Transactions.*basis.*not reported.*Term\s*is\s*Unknown', re.IGNORECASE),
}

# Alternative section headers (for different Fidelity formats)
ALT_SECTION_HEADERS = {
    'short_term_box_a': re.compile(r'Short-term transactions for which basis is reported to the IRS', re.IGNORECASE),
    'short_term_box_b': re.compile(r'Short-term transactions for which basis is not reported to the IRS', re.IGNORECASE),
    'long_term_box_d': re.compile(r'Long-term transactions for which basis is reported to the IRS', re.IGNORECASE),
    'long_term_box_e': re.compile(r'Long-term transactions for which basis is not reported to the IRS', re.IGNORECASE),
    'unknown_term': re.compile(r'Term\s*is\s*Unknown.*Box B or E', re.IGNORECASE),
}


def parse_amount(s):
    """Parse amount string to float, handling commas."""
    if not s:
        return 0.0
    return float(s.replace(',', ''))


def parse_date(date_str):
    """Parse MM/DD/YY date string to datetime."""
    try:
        return datetime.strptime(date_str, '%m/%d/%y')
    except ValueError:
        return None


def extract_sales_from_pdf(pdf_path):
    """
    Extract all sales transactions from a Fidelity 1099 PDF.

    Returns:
        dict with keys for each section containing list of transactions
    """
    transactions = {
        'short_term_box_a': [],
        'short_term_box_b': [],
        'long_term_box_d': [],
        'long_term_box_e': [],
        'unknown_term': [],
    }

    current_section = None
    current_symbol = None
    current_description = None
    current_cusip = None

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages):
            text = page.extract_text() or ""
            lines = text.split('\n')

            for line in lines:
                line = line.strip()
                if not line:
                    continue

                # Check for separator line (dashes) - reset symbol context
                if SEPARATOR_PATTERN.match(line):
                    current_symbol = None
                    current_description = None
                    current_cusip = None
                    continue

                # Check for section headers
                for section_key, pattern in SECTION_HEADERS.items():
                    if pattern.search(line):
                        current_section = section_key
                        break
                else:
                    # Try alternative headers
                    for section_key, pattern in ALT_SECTION_HEADERS.items():
                        if pattern.search(line):
                            current_section = section_key
                            break

                # Check for symbol line (try 3-field pattern first, then 2-field)
                symbol_match = SYMBOL_PATTERN_3FIELD.match(line)
                if symbol_match:
                    current_description = symbol_match.group(1).strip()
                    current_symbol = symbol_match.group(2).strip()
                    current_cusip = symbol_match.group(3).strip()
                    continue

                # Try 2-field pattern (no symbol, just description and CUSIP)
                symbol_match_2 = SYMBOL_PATTERN_2FIELD.match(line)
                if symbol_match_2:
                    current_description = symbol_match_2.group(1).strip()
                    current_cusip = symbol_match_2.group(2).strip()
                    # Derive symbol from CUSIP for exchanged securities
                    current_symbol = current_cusip[:4]  # Use first 4 chars of CUSIP as placeholder
                    continue

                # Skip if we're not in a sales section
                if not current_section or not current_symbol:
                    continue

                # Try to match sale pattern
                sale_match = SALE_PATTERN.match(line)
                if sale_match:
                    trans_type = sale_match.group(1)
                    quantity = parse_amount(sale_match.group(2))
                    date_acquired = sale_match.group(3)
                    date_sold = sale_match.group(4)
                    proceeds = parse_amount(sale_match.group(5))
                    cost_basis = parse_amount(sale_match.group(6))
                    gain_loss = proceeds - cost_basis

                    transaction = {
                        'symbol': current_symbol,
                        'description': current_description,
                        'cusip': current_cusip,
                        'type': trans_type,
                        'quantity': quantity,
                        'date_acquired': date_acquired,
                        'date_sold': date_sold,
                        'proceeds': proceeds,
                        'cost_basis': cost_basis,
                        'gain_loss': gain_loss,
                        'section': current_section,
                        'page': page_num + 1,
                    }
                    transactions[current_section].append(transaction)
                    continue

                # Try unknown term pattern first (has "Unknown" for date acquired and cost basis)
                unknown_term_match = UNKNOWN_TERM_PATTERN.match(line)
                if unknown_term_match:
                    trans_type = unknown_term_match.group(1)
                    quantity = parse_amount(unknown_term_match.group(2))
                    date_sold = unknown_term_match.group(3)
                    proceeds = parse_amount(unknown_term_match.group(4))

                    transaction = {
                        'symbol': current_symbol,
                        'description': current_description,
                        'cusip': current_cusip,
                        'type': trans_type,
                        'quantity': quantity,
                        'date_acquired': 'Unknown',
                        'date_sold': date_sold,
                        'proceeds': proceeds,
                        'cost_basis': None,  # Unknown
                        'gain_loss': None,
                        'section': current_section,
                        'page': page_num + 1,
                    }
                    transactions[current_section].append(transaction)
                    continue

                # Try unknown basis pattern
                unknown_match = UNKNOWN_BASIS_PATTERN.match(line)
                if unknown_match:
                    trans_type = unknown_match.group(1)
                    quantity = parse_amount(unknown_match.group(2))
                    date_acquired = unknown_match.group(3)
                    date_sold = unknown_match.group(4)
                    proceeds = parse_amount(unknown_match.group(5))

                    transaction = {
                        'symbol': current_symbol,
                        'description': current_description,
                        'cusip': current_cusip,
                        'type': trans_type,
                        'quantity': quantity,
                        'date_acquired': date_acquired,
                        'date_sold': date_sold,
                        'proceeds': proceeds,
                        'cost_basis': None,  # Unknown basis
                        'gain_loss': None,
                        'section': current_section,
                        'page': page_num + 1,
                    }
                    transactions[current_section].append(transaction)

    return transactions


def summarize_by_section(transactions):
    """Generate summary statistics by 1099-B section."""
    summary = {}
    for section, trans_list in transactions.items():
        total_proceeds = sum(t['proceeds'] for t in trans_list)
        known_basis = [t for t in trans_list if t['cost_basis'] is not None]
        total_cost = sum(t['cost_basis'] for t in known_basis)
        total_gain = sum(t['gain_loss'] for t in known_basis if t['gain_loss'] is not None)

        summary[section] = {
            'count': len(trans_list),
            'total_proceeds': total_proceeds,
            'total_cost_basis': total_cost,
            'total_gain_loss': total_gain,
        }
    return summary


def main():
    if len(sys.argv) < 2:
        print("Usage: extract_sales.py <pdf_path> [--output <xlsx_path>]")
        sys.exit(1)

    pdf_path = sys.argv[1]

    print(f"Extracting sales from: {pdf_path}")
    transactions = extract_sales_from_pdf(pdf_path)
    summary = summarize_by_section(transactions)

    print("\n=== SALES SUMMARY BY 1099-B SECTION ===\n")

    section_labels = {
        'short_term_box_a': 'Short-Term Box A (basis reported)',
        'short_term_box_b': 'Short-Term Box B (basis NOT reported)',
        'long_term_box_d': 'Long-Term Box D (basis reported)',
        'long_term_box_e': 'Long-Term Box E (basis NOT reported)',
        'unknown_term': 'Unknown Term (basis NOT reported)',
    }

    total_proceeds = 0
    total_gain = 0

    for section, label in section_labels.items():
        s = summary.get(section, {'count': 0, 'total_proceeds': 0, 'total_cost_basis': 0, 'total_gain_loss': 0})
        print(f"{label}:")
        print(f"  Transactions: {s['count']}")
        print(f"  Proceeds:     ${s['total_proceeds']:,.2f}")
        print(f"  Cost Basis:   ${s['total_cost_basis']:,.2f}")
        print(f"  Gain/Loss:    ${s['total_gain_loss']:,.2f}")
        print()
        total_proceeds += s['total_proceeds']
        total_gain += s['total_gain_loss']

    print(f"TOTAL PROCEEDS: ${total_proceeds:,.2f}")
    print(f"TOTAL GAIN/LOSS: ${total_gain:,.2f}")

    return transactions, summary


if __name__ == "__main__":
    main()
