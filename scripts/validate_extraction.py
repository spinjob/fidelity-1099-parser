#!/usr/bin/env python3
"""
Fidelity 1099 Extraction Validator

Extracts summary totals from Fidelity Tax Reporting Statement PDFs and
compares them against transaction-level extractions to verify accuracy.

Usage:
    python validate_extraction.py <pdf_path>

Or import and use programmatically:
    from validate_extraction import validate_extraction
    results = validate_extraction(pdf_path, sales, dividends, div_totals)
"""

import re
import sys
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

try:
    import pdfplumber
except ImportError:
    print("Error: pdfplumber required. Install with: pip install pdfplumber")
    sys.exit(1)


@dataclass
class ValidationResult:
    """Result of a single validation check."""
    field: str
    expected: float
    actual: float
    difference: float
    passed: bool

    def __str__(self):
        status = "✓" if self.passed else "✗"
        if self.passed:
            return f"  {status} {self.field}: ${self.actual:,.2f}"
        else:
            return f"  {status} {self.field}: Expected ${self.expected:,.2f}, Got ${self.actual:,.2f} (diff: ${self.difference:,.2f})"


@dataclass
class ValidationReport:
    """Complete validation report."""
    sales_results: List[ValidationResult]
    dividend_results: List[ValidationResult]
    all_passed: bool

    def __str__(self):
        lines = ["=== VALIDATION REPORT ===\n"]

        lines.append("SALES (1099-B):")
        for r in self.sales_results:
            lines.append(str(r))

        lines.append("\nDIVIDENDS (1099-DIV):")
        for r in self.dividend_results:
            lines.append(str(r))

        lines.append("")
        if self.all_passed:
            lines.append("✓ ALL VALIDATIONS PASSED")
        else:
            failed = sum(1 for r in self.sales_results + self.dividend_results if not r.passed)
            lines.append(f"✗ {failed} VALIDATION(S) FAILED")

        return "\n".join(lines)


def extract_summary_from_pdf(pdf_path: str) -> Tuple[Dict[str, float], Dict[str, float]]:
    """
    Extract summary totals from Fidelity 1099 PDF.

    Returns:
        Tuple of (sales_summary, dividend_summary) dictionaries
    """
    sales_summary = {
        'short_term_box_a_proceeds': 0.0,
        'short_term_box_a_cost': 0.0,
        'short_term_box_a_gain': 0.0,
        'short_term_box_b_proceeds': 0.0,
        'long_term_box_d_proceeds': 0.0,
        'long_term_box_d_cost': 0.0,
        'long_term_box_d_gain': 0.0,
        'long_term_box_e_proceeds': 0.0,
        'unknown_term_proceeds': 0.0,
        'total_proceeds': 0.0,
    }

    dividend_summary = {
        'box_1a': 0.0,  # Ordinary dividends
        'box_1b': 0.0,  # Qualified dividends
        'box_7': 0.0,   # Foreign tax paid
        'box_11': 0.0,  # Exempt interest
        'box_12': 0.0,  # Private activity bond
    }

    with pdfplumber.open(pdf_path) as pdf:
        # Usually summary is on first few pages
        for page in pdf.pages[:5]:
            text = page.extract_text() or ""

            # Extract 1099-B summary
            # Pattern: "Short-termtransactionsforwhichbasisisreportedtotheIRS 148,449.62 150,546.58 0.00 0.00 -2,096.96"

            # Short-term Box A
            match = re.search(
                r'Short-term\s*transactions\s*for\s*which\s*basis\s*is\s*reported\s*to\s*the\s*IRS'
                r'\s+([\d,]+\.?\d*)\s+([\d,]+\.?\d*)\s+[\d,]+\.?\d*\s+[\d,]+\.?\d*\s+(-?[\d,]+\.?\d*)',
                text, re.IGNORECASE
            )
            if match:
                sales_summary['short_term_box_a_proceeds'] = float(match.group(1).replace(',', ''))
                sales_summary['short_term_box_a_cost'] = float(match.group(2).replace(',', ''))
                sales_summary['short_term_box_a_gain'] = float(match.group(3).replace(',', ''))

            # Long-term Box D
            match = re.search(
                r'Long-term\s*transactions\s*for\s*which\s*basis\s*is\s*reported\s*to\s*the\s*IRS'
                r'\s+([\d,]+\.?\d*)\s+([\d,]+\.?\d*)\s+[\d,]+\.?\d*\s+[\d,]+\.?\d*\s+(-?[\d,]+\.?\d*)',
                text, re.IGNORECASE
            )
            if match:
                sales_summary['long_term_box_d_proceeds'] = float(match.group(1).replace(',', ''))
                sales_summary['long_term_box_d_cost'] = float(match.group(2).replace(',', ''))
                sales_summary['long_term_box_d_gain'] = float(match.group(3).replace(',', ''))

            # Short-term Box B (basis NOT reported)
            match = re.search(
                r'Short-term\s*transactions\s*for\s*which\s*basis\s*is\s*not\s*reported\s*to\s*the\s*IRS'
                r'\s+([\d,]+\.?\d*)',
                text, re.IGNORECASE
            )
            if match:
                sales_summary['short_term_box_b_proceeds'] = float(match.group(1).replace(',', ''))

            # Long-term Box E (basis NOT reported)
            match = re.search(
                r'Long-term\s*transactions\s*for\s*which\s*basis\s*is\s*not\s*reported\s*to\s*the\s*IRS'
                r'\s+([\d,]+\.?\d*)',
                text, re.IGNORECASE
            )
            if match:
                sales_summary['long_term_box_e_proceeds'] = float(match.group(1).replace(',', ''))

            # Unknown term
            match = re.search(
                r'Transactions\s*for\s*which\s*basis\s*is\s*not\s*reported.*Term\s*is\s*Unknown'
                r'\s+([\d,]+\.?\d*)',
                text, re.IGNORECASE
            )
            if match:
                sales_summary['unknown_term_proceeds'] = float(match.group(1).replace(',', ''))

            # Extract 1099-DIV summary
            # Pattern: "1a Total Ordinary Dividends..............................................................................66,483.05"

            # Box 1a - Ordinary Dividends
            match = re.search(r'1a\s+Total\s+Ordinary\s+Dividends[.\s]+([\d,]+\.?\d*)', text, re.IGNORECASE)
            if match:
                dividend_summary['box_1a'] = float(match.group(1).replace(',', ''))

            # Box 1b - Qualified Dividends
            match = re.search(r'1b\s+Qualified\s+Dividends[.\s]+([\d,]+\.?\d*)', text, re.IGNORECASE)
            if match:
                dividend_summary['box_1b'] = float(match.group(1).replace(',', ''))

            # Box 7 - Foreign Tax Paid (from dividend section, not misc)
            # Look for the one that's NOT 0.00
            matches = re.findall(r'7\s+Foreign\s+Tax\s+Paid[.\s]+([\d,]+\.?\d*)', text, re.IGNORECASE)
            for m in matches:
                val = float(m.replace(',', ''))
                if val > 0:
                    dividend_summary['box_7'] = val
                    break

            # Box 11 - Exempt Interest Dividends
            match = re.search(r'11\s+(?:Exempt[- ]?Interest|Tax[- ]?Exempt)\s+Dividends?[.\s]+([\d,]+\.?\d*)', text, re.IGNORECASE)
            if match:
                dividend_summary['box_11'] = float(match.group(1).replace(',', ''))

            # Box 12 - Private Activity Bond Interest
            # Format: "12 Specified Private Activity Bond Interest Dividends..........................................5,118.94"
            match = re.search(r'12\s+Specified\s+Private\s+Activity\s+Bond\s+Interest\s+Dividends[.\s]+([\d,]+\.?\d*)', text, re.IGNORECASE)
            if match:
                dividend_summary['box_12'] = float(match.group(1).replace(',', ''))

    # Calculate total proceeds
    sales_summary['total_proceeds'] = (
        sales_summary['short_term_box_a_proceeds'] +
        sales_summary['short_term_box_b_proceeds'] +
        sales_summary['long_term_box_d_proceeds'] +
        sales_summary['long_term_box_e_proceeds'] +
        sales_summary['unknown_term_proceeds']
    )

    return sales_summary, dividend_summary


def validate_extraction(
    pdf_path: str,
    sales: Dict[str, List],
    dividends: List[Dict],
    div_totals: Dict[str, float],
    tolerance: float = 0.02
) -> ValidationReport:
    """
    Validate extracted transactions against PDF summary totals.

    Args:
        pdf_path: Path to the Fidelity 1099 PDF
        sales: Extracted sales transactions by section
        dividends: List of extracted dividend transactions
        div_totals: Extracted dividend totals by box
        tolerance: Allowed difference for floating point comparison (default $0.02)

    Returns:
        ValidationReport with detailed results
    """
    # Extract expected values from PDF summary
    expected_sales, expected_div = extract_summary_from_pdf(pdf_path)

    # Calculate actual sales totals from transactions
    actual_sales = {
        'short_term_box_a_proceeds': sum(t['proceeds'] for t in sales.get('short_term_box_a', [])),
        'short_term_box_a_cost': sum(t['cost_basis'] for t in sales.get('short_term_box_a', []) if t['cost_basis']),
        'short_term_box_a_gain': sum(t['gain_loss'] for t in sales.get('short_term_box_a', []) if t['gain_loss'] is not None),
        'short_term_box_b_proceeds': sum(t['proceeds'] for t in sales.get('short_term_box_b', [])),
        'long_term_box_d_proceeds': sum(t['proceeds'] for t in sales.get('long_term_box_d', [])),
        'long_term_box_d_cost': sum(t['cost_basis'] for t in sales.get('long_term_box_d', []) if t['cost_basis']),
        'long_term_box_d_gain': sum(t['gain_loss'] for t in sales.get('long_term_box_d', []) if t['gain_loss'] is not None),
        'long_term_box_e_proceeds': sum(t['proceeds'] for t in sales.get('long_term_box_e', [])),
        'unknown_term_proceeds': sum(t['proceeds'] for t in sales.get('unknown_term', [])),
    }
    actual_sales['total_proceeds'] = sum(
        actual_sales[k] for k in [
            'short_term_box_a_proceeds', 'short_term_box_b_proceeds',
            'long_term_box_d_proceeds', 'long_term_box_e_proceeds',
            'unknown_term_proceeds'
        ]
    )

    # Build sales validation results
    sales_results = []
    sales_checks = [
        ('Short-Term Box A Proceeds', 'short_term_box_a_proceeds'),
        ('Short-Term Box A Cost Basis', 'short_term_box_a_cost'),
        ('Short-Term Box A Gain/Loss', 'short_term_box_a_gain'),
        ('Long-Term Box D Proceeds', 'long_term_box_d_proceeds'),
        ('Long-Term Box D Cost Basis', 'long_term_box_d_cost'),
        ('Long-Term Box D Gain/Loss', 'long_term_box_d_gain'),
        ('Unknown Term Proceeds', 'unknown_term_proceeds'),
        ('Total Proceeds', 'total_proceeds'),
    ]

    for label, key in sales_checks:
        expected = expected_sales.get(key, 0)
        actual = actual_sales.get(key, 0)
        diff = abs(expected - actual)
        passed = diff <= tolerance

        # Skip checks where expected is 0 (section may not exist in this PDF)
        if expected == 0 and actual == 0:
            continue

        sales_results.append(ValidationResult(
            field=label,
            expected=expected,
            actual=actual,
            difference=diff,
            passed=passed
        ))

    # Build dividend validation results
    dividend_results = []
    div_checks = [
        ('Box 1a Ordinary Dividends', 'box_1a'),
        ('Box 1b Qualified Dividends', 'box_1b'),
        ('Box 7 Foreign Tax Paid', 'box_7'),
        ('Box 11 Exempt Interest', 'box_11'),
        ('Box 12 Private Activity Bond', 'box_12'),
    ]

    for label, key in div_checks:
        expected = expected_div.get(key, 0)
        actual = div_totals.get(key, 0)
        diff = abs(expected - actual)
        passed = diff <= tolerance

        # Skip checks where expected is 0
        if expected == 0 and actual == 0:
            continue

        dividend_results.append(ValidationResult(
            field=label,
            expected=expected,
            actual=actual,
            difference=diff,
            passed=passed
        ))

    all_passed = all(r.passed for r in sales_results + dividend_results)

    return ValidationReport(
        sales_results=sales_results,
        dividend_results=dividend_results,
        all_passed=all_passed
    )


def main():
    """Run validation on a PDF file."""
    if len(sys.argv) < 2:
        print("Usage: validate_extraction.py <pdf_path>")
        sys.exit(1)

    pdf_path = sys.argv[1]

    # Import extraction functions
    from extract_sales import extract_sales_from_pdf
    from extract_dividends import extract_dividends_from_pdf

    print(f"Validating: {pdf_path}\n")

    # Extract transactions
    print("Extracting sales transactions...")
    sales = extract_sales_from_pdf(pdf_path)

    print("Extracting dividend transactions...")
    dividends, div_totals = extract_dividends_from_pdf(pdf_path)

    # Validate
    print("\nRunning validation...\n")
    report = validate_extraction(pdf_path, sales, dividends, div_totals)

    print(report)

    return report.all_passed


if __name__ == "__main__":
    success = main()
    sys.exit(0 if success else 1)
