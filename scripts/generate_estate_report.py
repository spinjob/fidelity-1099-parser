#!/usr/bin/env python3
"""
Estate Accounting Report Generator

Generates an Excel spreadsheet for estate accounting from Fidelity 1099 PDFs,
designed for auditor review with clear navigation and built-in validation.

Uses auditor terminology:
- Total Income (dividends + interest)
- Total Disbursements (sales proceeds)
- Net Changes in Fair Market Value (realized gain/loss)

Sheet Structure (in tab order):
1. START HERE       - Instructions and navigation guide
2. Reconciliation   - Formula-based validation against 1099 summary totals
3. Annual Summary   - High-level totals by 1099 box/section
4. Monthly Detail   - Monthly breakdown for abbreviated reporting
5. Monthly by Symbol- Monthly breakdown by symbol for drill-down
6. Sales Detail     - Individual 1099-B sales transactions
7. Dividend Detail  - Individual 1099-DIV dividend transactions

Usage:
    python generate_estate_report.py <pdf_path> <output_xlsx>
"""

import sys
from datetime import datetime
from pathlib import Path
from collections import defaultdict

try:
    import pdfplumber
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError as e:
    print(f"Error: Required package missing. Install with: pip install pdfplumber openpyxl")
    print(f"Missing: {e}")
    sys.exit(1)

# Import extraction and validation functions
from extract_sales import extract_sales_from_pdf, summarize_by_section
from extract_dividends import extract_dividends_from_pdf, summarize_by_month
from validate_extraction import validate_extraction, extract_summary_from_pdf


def create_header_style():
    """Create consistent header styling."""
    return {
        'font': Font(bold=True, color='FFFFFF'),
        'fill': PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid'),
        'alignment': Alignment(horizontal='center', vertical='center', wrap_text=True),
    }


def apply_header_style(cell):
    """Apply header styling to a cell."""
    style = create_header_style()
    cell.font = style['font']
    cell.fill = style['fill']
    cell.alignment = style['alignment']


def create_start_here_sheet(wb, pdf_path, sales_count, dividend_count):
    """
    Create the START HERE sheet with instructions for auditors.
    This is the first sheet they see when opening the workbook.
    """
    ws = wb.create_sheet("1. START HERE")

    # Styling
    title_font = Font(bold=True, size=16)
    section_font = Font(bold=True, size=12, color='4472C4')
    instruction_font = Font(size=11)
    highlight_fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')

    # Title
    ws['A1'] = "FIDELITY 1099 ESTATE ACCOUNTING REPORT"
    ws['A1'].font = title_font
    ws.merge_cells('A1:F1')

    # Source info
    ws['A3'] = "Source Document:"
    ws['A3'].font = Font(bold=True)
    ws['B3'] = Path(pdf_path).name
    ws['B3'].font = Font(italic=True)

    ws['A4'] = "Generated:"
    ws['A4'].font = Font(bold=True)
    ws['B4'] = datetime.now().strftime('%Y-%m-%d %H:%M')

    ws['A5'] = "Transactions Extracted:"
    ws['A5'].font = Font(bold=True)
    ws['B5'] = f"{sales_count} sales, {dividend_count} dividends"

    # Navigation Guide
    row = 7
    ws.cell(row=row, column=1, value="HOW TO USE THIS WORKBOOK")
    ws.cell(row=row, column=1).font = section_font
    ws.merge_cells(f'A{row}:F{row}')

    instructions = [
        ("", ""),
        ("Step 1: Verify Data Integrity", ""),
        ("   → Go to '2. Reconciliation' sheet", "Confirms extracted totals match the 1099 summary"),
        ("   → Check that all fields show '✓ PASS'", "Any failures indicate extraction issues"),
        ("", ""),
        ("Step 2: Review Annual Totals", ""),
        ("   → Go to '3. Annual Summary' sheet", "High-level view of all 1099-B and 1099-DIV totals"),
        ("   → Compare against Form 1099 summary page", "Should match exactly if reconciliation passed"),
        ("", ""),
        ("Step 3: Review Monthly Breakdown (Abbreviated Format)", ""),
        ("   → Go to '4. Monthly Detail' sheet", "Total Income, Disbursements, Net FMV Changes by month"),
        ("   → Go to '5. Monthly by Symbol' sheet", "Same columns broken down by security symbol"),
        ("   → Use for auditor abbreviated reporting", "Per auditor requirements"),
        ("", ""),
        ("Step 4: Drill Into Transactions (as needed)", ""),
        ("   → '6. Sales Detail' sheet", "Individual sale transactions with 1099-B section"),
        ("   → '7. Dividend Detail' sheet", "Individual dividend payments by 1099-DIV box"),
    ]

    row += 1
    for instruction, description in instructions:
        ws.cell(row=row, column=1, value=instruction)
        ws.cell(row=row, column=1).font = instruction_font
        if description:
            ws.cell(row=row, column=4, value=description)
            ws.cell(row=row, column=4).font = Font(italic=True, color='666666')
        row += 1

    # Key definitions
    row += 1
    ws.cell(row=row, column=1, value="1099-B BOX DEFINITIONS (Sales)")
    ws.cell(row=row, column=1).font = section_font
    ws.merge_cells(f'A{row}:F{row}')
    row += 1

    box_defs = [
        ("Box A (Short-Term)", "Held ≤1 year, basis reported to IRS"),
        ("Box B (Short-Term)", "Held ≤1 year, basis NOT reported to IRS"),
        ("Box D (Long-Term)", "Held >1 year, basis reported to IRS"),
        ("Box E (Long-Term)", "Held >1 year, basis NOT reported to IRS"),
        ("Unknown Term", "Holding period and/or basis unknown"),
    ]

    for box, desc in box_defs:
        ws.cell(row=row, column=1, value=box)
        ws.cell(row=row, column=1).font = Font(bold=True)
        ws.cell(row=row, column=3, value=desc)
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="1099-DIV BOX DEFINITIONS (Dividends)")
    ws.cell(row=row, column=1).font = section_font
    ws.merge_cells(f'A{row}:F{row}')
    row += 1

    div_defs = [
        ("Box 1a", "Total Ordinary Dividends (includes 1b)"),
        ("Box 1b", "Qualified Dividends (subset of 1a, lower tax rate)"),
        ("Box 7", "Foreign Tax Paid (potential credit)"),
        ("Box 11", "Exempt-Interest Dividends (tax-free)"),
        ("Box 12", "Private Activity Bond Interest (AMT preference)"),
    ]

    for box, desc in div_defs:
        ws.cell(row=row, column=1, value=box)
        ws.cell(row=row, column=1).font = Font(bold=True)
        ws.cell(row=row, column=3, value=desc)
        row += 1

    # Adjust column widths
    ws.column_dimensions['A'].width = 35
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 50

    return ws


def create_reconciliation_sheet(wb, pdf_path, sales, dividends):
    """
    Create Reconciliation sheet with Excel formulas to verify transaction totals
    match the PDF summary values. This is the auditor's first verification step.
    """
    ws = wb.create_sheet("2. Reconciliation")

    # Extract expected values from PDF summary
    expected_sales, expected_div = extract_summary_from_pdf(pdf_path)

    # Styling
    header_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    pass_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    fail_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

    # Title
    ws['A1'] = "DATA RECONCILIATION"
    ws['A1'].font = Font(bold=True, size=16)
    ws.merge_cells('A1:E1')

    ws['A2'] = "Verifies extracted transaction totals match Fidelity 1099 summary values"
    ws['A2'].font = Font(italic=True, size=10)
    ws.merge_cells('A2:E2')

    # Column headers
    headers = ['Field', '1099 Summary', 'Calculated', 'Variance', 'Status']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        apply_header_style(cell)

    # ========== SALES (1099-B) SECTION ==========
    ws['A6'] = "FORM 1099-B (SALES TRANSACTIONS)"
    ws['A6'].font = Font(bold=True, size=12)
    ws['A6'].fill = header_fill
    ws.merge_cells('A6:E6')

    # Sales validation formulas
    # Column K in Sales Detail = '1099-B Section', Column H = Proceeds, Column I = Cost Basis, Column J = Gain/Loss
    sales_validations = [
        ('Short-Term Box A - Proceeds', 'short_term_box_a_proceeds',
         '=SUMIF(\'6. Sales Detail\'!K:K,"Short-Term Box A",\'6. Sales Detail\'!H:H)'),
        ('Short-Term Box A - Cost Basis', 'short_term_box_a_cost',
         '=SUMIF(\'6. Sales Detail\'!K:K,"Short-Term Box A",\'6. Sales Detail\'!I:I)'),
        ('Short-Term Box A - Gain/Loss', 'short_term_box_a_gain',
         '=SUMIF(\'6. Sales Detail\'!K:K,"Short-Term Box A",\'6. Sales Detail\'!J:J)'),
        ('Long-Term Box D - Proceeds', 'long_term_box_d_proceeds',
         '=SUMIF(\'6. Sales Detail\'!K:K,"Long-Term Box D",\'6. Sales Detail\'!H:H)'),
        ('Long-Term Box D - Cost Basis', 'long_term_box_d_cost',
         '=SUMIF(\'6. Sales Detail\'!K:K,"Long-Term Box D",\'6. Sales Detail\'!I:I)'),
        ('Long-Term Box D - Gain/Loss', 'long_term_box_d_gain',
         '=SUMIF(\'6. Sales Detail\'!K:K,"Long-Term Box D",\'6. Sales Detail\'!J:J)'),
        ('Unknown Term - Proceeds', 'unknown_term_proceeds',
         '=SUMIF(\'6. Sales Detail\'!K:K,"Unknown Term (Box B/E)",\'6. Sales Detail\'!H:H)'),
        ('TOTAL PROCEEDS', 'total_proceeds',
         '=SUM(\'6. Sales Detail\'!H:H)'),
    ]

    row = 7
    for label, key, formula in sales_validations:
        expected_val = expected_sales.get(key, 0)
        if expected_val == 0:
            continue

        is_total = label.startswith('TOTAL')
        ws.cell(row=row, column=1, value=label)
        if is_total:
            ws.cell(row=row, column=1).font = Font(bold=True)

        ws.cell(row=row, column=2, value=expected_val).number_format = '#,##0.00'
        ws.cell(row=row, column=3, value=formula).number_format = '#,##0.00'
        ws.cell(row=row, column=4, value=f'=ABS(B{row}-C{row})').number_format = '#,##0.00'
        ws.cell(row=row, column=5, value=f'=IF(D{row}<=0.02,"✓ PASS","✗ FAIL")')

        row += 1

    # ========== DIVIDENDS (1099-DIV) SECTION ==========
    row += 1
    ws.cell(row=row, column=1, value="FORM 1099-DIV (DIVIDENDS & DISTRIBUTIONS)")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=1).fill = header_fill
    ws.merge_cells(f'A{row}:E{row}')
    row += 1

    # Dividend validation formulas
    # Dividend Detail columns: F=Box 1a, G=Box 1b, H=Box 11, I=Box 12, J=Box 7
    div_validations = [
        ('Box 1a - Ordinary Dividends', 'box_1a',
         '=SUM(\'7. Dividend Detail\'!F:F)'),
        ('Box 1b - Qualified Dividends', 'box_1b',
         '=SUM(\'7. Dividend Detail\'!G:G)'),
        ('Box 7 - Foreign Tax Paid', 'box_7',
         '=SUM(\'7. Dividend Detail\'!J:J)'),
        ('Box 11 - Exempt-Interest Dividends', 'box_11',
         '=SUM(\'7. Dividend Detail\'!H:H)'),
        ('Box 12 - Private Activity Bond Interest', 'box_12',
         '=SUM(\'7. Dividend Detail\'!I:I)'),
    ]

    for label, key, formula in div_validations:
        expected_val = expected_div.get(key, 0)
        if expected_val == 0:
            continue

        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=2, value=expected_val).number_format = '#,##0.00'
        ws.cell(row=row, column=3, value=formula).number_format = '#,##0.00'
        ws.cell(row=row, column=4, value=f'=ABS(B{row}-C{row})').number_format = '#,##0.00'
        ws.cell(row=row, column=5, value=f'=IF(D{row}<=0.02,"✓ PASS","✗ FAIL")')
        row += 1

    # ========== OVERALL STATUS ==========
    row += 2
    ws.cell(row=row, column=1, value="RECONCILIATION RESULT")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=1).fill = header_fill
    ws.merge_cells(f'A{row}:E{row}')
    row += 1

    ws.cell(row=row, column=1, value="Checks Passed:")
    ws.cell(row=row, column=2, value=f'=COUNTIF(E7:E{row-2},"✓ PASS")')
    row += 1

    ws.cell(row=row, column=1, value="Checks Failed:")
    ws.cell(row=row, column=2, value=f'=COUNTIF(E7:E{row-3},"✗ FAIL")')
    row += 1

    row += 1
    ws.cell(row=row, column=1, value="OVERALL STATUS:")
    ws.cell(row=row, column=1).font = Font(bold=True, size=14)
    overall_formula = f'=IF(COUNTIF(E7:E{row-5},"✗ FAIL")=0,"✓ ALL DATA RECONCILED","✗ RECONCILIATION FAILED - REVIEW REQUIRED")'
    overall_cell = ws.cell(row=row, column=2, value=overall_formula)
    overall_cell.font = Font(bold=True, size=14)
    ws.merge_cells(f'B{row}:E{row}')

    # ========== TRANSACTION COUNTS ==========
    row += 2
    ws.cell(row=row, column=1, value="EXTRACTION STATISTICS")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=1).fill = header_fill
    ws.merge_cells(f'A{row}:E{row}')
    row += 1

    ws.cell(row=row, column=1, value="Sales Transactions Extracted:")
    ws.cell(row=row, column=2, value="=COUNTA('6. Sales Detail'!A:A)-1")
    row += 1

    ws.cell(row=row, column=1, value="Dividend Transactions Extracted:")
    ws.cell(row=row, column=2, value="=COUNTA('7. Dividend Detail'!A:A)-1")

    # Adjust column widths
    ws.column_dimensions['A'].width = 38
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 12

    return ws


def create_annual_summary_sheet(wb, sales_summary, dividend_totals):
    """Create annual summary sheet with totals by 1099 section/box."""
    ws = wb.create_sheet("3. Annual Summary")

    header_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')

    # Title
    ws['A1'] = "ANNUAL SUMMARY"
    ws['A1'].font = Font(bold=True, size=16)
    ws.merge_cells('A1:D1')

    ws['A2'] = "Totals by Form 1099 category - compare against year-end statement"
    ws['A2'].font = Font(italic=True, size=10)
    ws.merge_cells('A2:D2')

    # ========== SALES (1099-B) ==========
    ws['A4'] = "FORM 1099-B: PROCEEDS FROM BROKER TRANSACTIONS"
    ws['A4'].font = Font(bold=True, size=12)
    ws['A4'].fill = header_fill
    ws.merge_cells('A4:D4')

    headers = ['Category', 'Proceeds', 'Cost Basis', 'Gain/Loss']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=5, column=col, value=header)
        apply_header_style(cell)

    section_labels = [
        ('short_term_box_a', 'Short-Term, Basis Reported (Box A)'),
        ('short_term_box_b', 'Short-Term, Basis NOT Reported (Box B)'),
        ('long_term_box_d', 'Long-Term, Basis Reported (Box D)'),
        ('long_term_box_e', 'Long-Term, Basis NOT Reported (Box E)'),
        ('unknown_term', 'Unknown Term (Box B/E)'),
    ]

    row = 6
    total_proceeds = 0
    total_cost = 0
    total_gain = 0

    for section_key, label in section_labels:
        s = sales_summary.get(section_key, {'total_proceeds': 0, 'total_cost_basis': 0, 'total_gain_loss': 0})
        if s['total_proceeds'] == 0 and s['total_cost_basis'] == 0:
            continue

        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=2, value=s['total_proceeds']).number_format = '#,##0.00'
        ws.cell(row=row, column=3, value=s['total_cost_basis']).number_format = '#,##0.00'
        ws.cell(row=row, column=4, value=s['total_gain_loss']).number_format = '#,##0.00'

        total_proceeds += s['total_proceeds']
        total_cost += s['total_cost_basis']
        total_gain += s['total_gain_loss']
        row += 1

    # Totals row
    ws.cell(row=row, column=1, value="TOTAL 1099-B")
    ws.cell(row=row, column=1).font = Font(bold=True)
    ws.cell(row=row, column=2, value=total_proceeds).number_format = '#,##0.00'
    ws.cell(row=row, column=2).font = Font(bold=True)
    ws.cell(row=row, column=3, value=total_cost).number_format = '#,##0.00'
    ws.cell(row=row, column=3).font = Font(bold=True)
    ws.cell(row=row, column=4, value=total_gain).number_format = '#,##0.00'
    ws.cell(row=row, column=4).font = Font(bold=True)

    # ========== DIVIDENDS (1099-DIV) ==========
    row += 3
    ws.cell(row=row, column=1, value="FORM 1099-DIV: DIVIDENDS AND DISTRIBUTIONS")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=1).fill = header_fill
    ws.merge_cells(f'A{row}:D{row}')
    row += 1

    headers = ['Box', 'Description', 'Amount', '']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=header)
        apply_header_style(cell)
    row += 1

    div_boxes = [
        ('box_1a', '1a', 'Total Ordinary Dividends'),
        ('box_1b', '1b', 'Qualified Dividends (included in 1a)'),
        ('box_11', '11', 'Exempt-Interest Dividends'),
        ('box_12', '12', 'Private Activity Bond Interest (AMT)'),
        ('box_7', '7', 'Foreign Tax Paid'),
    ]

    for key, box_num, desc in div_boxes:
        val = dividend_totals.get(key, 0)
        if val == 0:
            continue

        ws.cell(row=row, column=1, value=f"Box {box_num}")
        ws.cell(row=row, column=1).font = Font(bold=True)
        ws.cell(row=row, column=2, value=desc)
        ws.cell(row=row, column=3, value=val).number_format = '#,##0.00'
        row += 1

    # Adjust column widths
    ws.column_dimensions['A'].width = 40
    ws.column_dimensions['B'].width = 40
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 18

    return ws


def create_monthly_detail_sheet(wb, dividends, sales):
    """
    Create monthly detail sheet using auditor terminology:
    - Total Income (dividends + interest)
    - Total Disbursements (sales proceeds)
    - Net Changes in Fair Market Value (gain/loss)

    Designed for abbreviated reporting format per auditor requirements.
    """
    ws = wb.create_sheet("4. Monthly Detail")

    header_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')

    # Title
    ws['A1'] = "MONTHLY DETAIL"
    ws['A1'].font = Font(bold=True, size=16)
    ws.merge_cells('A1:G1')

    ws['A2'] = "Abbreviated reporting format: Total Income, Disbursements, and FMV Changes by month"
    ws['A2'].font = Font(italic=True, size=10)
    ws.merge_cells('A2:G2')

    # Build monthly data
    monthly_data = defaultdict(lambda: {
        'dividend_income': 0,
        'interest_income': 0,
        'foreign_tax': 0,
        'total_disbursements': 0,
        'fmv_change': 0,
    })

    # Process dividends
    for t in dividends:
        try:
            date = datetime.strptime(t['date'], '%m/%d/%y')
            month_key = date.strftime('%Y-%m')
        except ValueError:
            month_key = 'Unknown'

        # Dividend income = Box 1a minus exempt interest
        dividend_portion = t['box_1a_ordinary'] - t['box_11_exempt_interest'] - t['box_12_private_activity']
        monthly_data[month_key]['dividend_income'] += max(0, dividend_portion)
        # Interest income = Box 11 + Box 12
        monthly_data[month_key]['interest_income'] += t['box_11_exempt_interest'] + t['box_12_private_activity']
        monthly_data[month_key]['foreign_tax'] += t['box_7_foreign_tax']

    # Process sales
    for section, trans_list in sales.items():
        for t in trans_list:
            try:
                date = datetime.strptime(t['date_sold'], '%m/%d/%y')
                month_key = date.strftime('%Y-%m')
            except ValueError:
                month_key = 'Unknown'

            monthly_data[month_key]['total_disbursements'] += t['proceeds']
            if t['gain_loss'] is not None:
                monthly_data[month_key]['fmv_change'] += t['gain_loss']

    # Headers - using auditor terminology
    headers = ['Month', 'Dividend Income', 'Interest Income', 'Total Income',
               'Total Disbursements', 'Net FMV Change', 'Foreign Tax Paid']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        apply_header_style(cell)

    # Data rows
    row = 5
    totals = {k: 0 for k in ['dividend_income', 'interest_income', 'foreign_tax',
                              'total_disbursements', 'fmv_change']}

    for month in sorted(monthly_data.keys()):
        data = monthly_data[month]
        total_income = data['dividend_income'] + data['interest_income']

        ws.cell(row=row, column=1, value=month)
        ws.cell(row=row, column=2, value=data['dividend_income']).number_format = '#,##0.00'
        ws.cell(row=row, column=3, value=data['interest_income']).number_format = '#,##0.00'
        ws.cell(row=row, column=4, value=total_income).number_format = '#,##0.00'
        ws.cell(row=row, column=5, value=data['total_disbursements']).number_format = '#,##0.00'
        ws.cell(row=row, column=6, value=data['fmv_change']).number_format = '#,##0.00'
        ws.cell(row=row, column=7, value=data['foreign_tax']).number_format = '#,##0.00'

        for key in totals:
            totals[key] += data[key]
        row += 1

    # Totals row
    row += 1
    total_income_annual = totals['dividend_income'] + totals['interest_income']

    ws.cell(row=row, column=1, value="ANNUAL TOTAL")
    ws.cell(row=row, column=1).font = Font(bold=True)
    ws.cell(row=row, column=2, value=totals['dividend_income']).number_format = '#,##0.00'
    ws.cell(row=row, column=2).font = Font(bold=True)
    ws.cell(row=row, column=3, value=totals['interest_income']).number_format = '#,##0.00'
    ws.cell(row=row, column=3).font = Font(bold=True)
    ws.cell(row=row, column=4, value=total_income_annual).number_format = '#,##0.00'
    ws.cell(row=row, column=4).font = Font(bold=True)
    ws.cell(row=row, column=5, value=totals['total_disbursements']).number_format = '#,##0.00'
    ws.cell(row=row, column=5).font = Font(bold=True)
    ws.cell(row=row, column=6, value=totals['fmv_change']).number_format = '#,##0.00'
    ws.cell(row=row, column=6).font = Font(bold=True)
    ws.cell(row=row, column=7, value=totals['foreign_tax']).number_format = '#,##0.00'
    ws.cell(row=row, column=7).font = Font(bold=True)

    # Column definitions
    row += 3
    ws.cell(row=row, column=1, value="COLUMN DEFINITIONS (Auditor Terminology):")
    ws.cell(row=row, column=1).font = Font(bold=True)
    row += 1
    definitions = [
        ("Dividend Income", "Box 1a ordinary dividends minus exempt interest (Box 11, 12)"),
        ("Interest Income", "Tax-exempt interest (Box 11) + Private activity bond interest (Box 12)"),
        ("Total Income", "Dividend Income + Interest Income (per auditor abbreviated format)"),
        ("Total Disbursements", "Sales proceeds from all 1099-B transactions"),
        ("Net FMV Change", "Net changes in fair market value (realized gain/loss from sales)"),
        ("Foreign Tax Paid", "Box 7 - may be claimed as credit or deduction"),
    ]
    for term, definition in definitions:
        ws.cell(row=row, column=1, value=term)
        ws.cell(row=row, column=1).font = Font(bold=True)
        ws.cell(row=row, column=2, value=definition)
        ws.merge_cells(f'B{row}:G{row}')
        row += 1

    # Adjust column widths
    ws.column_dimensions['A'].width = 18
    for col in range(2, 8):
        ws.column_dimensions[get_column_letter(col)].width = 18

    return ws


def create_monthly_by_symbol_sheet(wb, dividends, sales):
    """
    Create monthly detail by symbol sheet showing income and disbursements
    broken down by symbol within each month.

    Uses same auditor terminology as Monthly Detail sheet.
    """
    ws = wb.create_sheet("5. Monthly by Symbol")

    header_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    month_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')

    # Title
    ws['A1'] = "MONTHLY DETAIL BY SYMBOL"
    ws['A1'].font = Font(bold=True, size=16)
    ws.merge_cells('A1:H1')

    ws['A2'] = "Income, Disbursements, and FMV Changes by symbol within each month"
    ws['A2'].font = Font(italic=True, size=10)
    ws.merge_cells('A2:H2')

    # Build data by month and symbol
    monthly_symbol_data = defaultdict(lambda: defaultdict(lambda: {
        'description': '',
        'dividend_income': 0,
        'interest_income': 0,
        'foreign_tax': 0,
        'total_disbursements': 0,
        'fmv_change': 0,
    }))

    # Process dividends
    for t in dividends:
        try:
            date = datetime.strptime(t['date'], '%m/%d/%y')
            month_key = date.strftime('%Y-%m')
        except ValueError:
            month_key = 'Unknown'

        symbol = t['symbol']
        data = monthly_symbol_data[month_key][symbol]
        data['description'] = t['description']

        # Dividend income = Box 1a minus exempt interest
        dividend_portion = t['box_1a_ordinary'] - t['box_11_exempt_interest'] - t['box_12_private_activity']
        data['dividend_income'] += max(0, dividend_portion)
        # Interest income = Box 11 + Box 12
        data['interest_income'] += t['box_11_exempt_interest'] + t['box_12_private_activity']
        data['foreign_tax'] += t['box_7_foreign_tax']

    # Process sales
    for section, trans_list in sales.items():
        for t in trans_list:
            try:
                date = datetime.strptime(t['date_sold'], '%m/%d/%y')
                month_key = date.strftime('%Y-%m')
            except ValueError:
                month_key = 'Unknown'

            symbol = t['symbol']
            data = monthly_symbol_data[month_key][symbol]
            if not data['description']:
                data['description'] = t['description']

            data['total_disbursements'] += t['proceeds']
            if t['gain_loss'] is not None:
                data['fmv_change'] += t['gain_loss']

    # Headers
    headers = ['Month', 'Symbol', 'Description', 'Dividend Income', 'Interest Income',
               'Total Income', 'Total Disbursements', 'Net FMV Change', 'Foreign Tax']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        apply_header_style(cell)

    # Data rows
    row = 5
    grand_totals = {
        'dividend_income': 0,
        'interest_income': 0,
        'foreign_tax': 0,
        'total_disbursements': 0,
        'fmv_change': 0,
    }

    for month in sorted(monthly_symbol_data.keys()):
        symbols_data = monthly_symbol_data[month]

        # Month subtotals
        month_totals = {k: 0 for k in grand_totals.keys()}

        # Sort symbols alphabetically
        for symbol in sorted(symbols_data.keys()):
            data = symbols_data[symbol]
            total_income = data['dividend_income'] + data['interest_income']

            ws.cell(row=row, column=1, value=month)
            ws.cell(row=row, column=2, value=symbol)
            ws.cell(row=row, column=3, value=data['description'][:40] if data['description'] else '')
            ws.cell(row=row, column=4, value=data['dividend_income']).number_format = '#,##0.00'
            ws.cell(row=row, column=5, value=data['interest_income']).number_format = '#,##0.00'
            ws.cell(row=row, column=6, value=total_income).number_format = '#,##0.00'
            ws.cell(row=row, column=7, value=data['total_disbursements']).number_format = '#,##0.00'
            ws.cell(row=row, column=8, value=data['fmv_change']).number_format = '#,##0.00'
            ws.cell(row=row, column=9, value=data['foreign_tax']).number_format = '#,##0.00'

            # Update month totals
            for key in month_totals:
                month_totals[key] += data[key]

            row += 1

        # Month subtotal row
        month_total_income = month_totals['dividend_income'] + month_totals['interest_income']
        ws.cell(row=row, column=1, value=f"{month} SUBTOTAL")
        ws.cell(row=row, column=1).font = Font(bold=True)
        ws.cell(row=row, column=1).fill = month_fill
        for col in range(2, 10):
            ws.cell(row=row, column=col).fill = month_fill
        ws.cell(row=row, column=4, value=month_totals['dividend_income']).number_format = '#,##0.00'
        ws.cell(row=row, column=4).font = Font(bold=True)
        ws.cell(row=row, column=5, value=month_totals['interest_income']).number_format = '#,##0.00'
        ws.cell(row=row, column=5).font = Font(bold=True)
        ws.cell(row=row, column=6, value=month_total_income).number_format = '#,##0.00'
        ws.cell(row=row, column=6).font = Font(bold=True)
        ws.cell(row=row, column=7, value=month_totals['total_disbursements']).number_format = '#,##0.00'
        ws.cell(row=row, column=7).font = Font(bold=True)
        ws.cell(row=row, column=8, value=month_totals['fmv_change']).number_format = '#,##0.00'
        ws.cell(row=row, column=8).font = Font(bold=True)
        ws.cell(row=row, column=9, value=month_totals['foreign_tax']).number_format = '#,##0.00'
        ws.cell(row=row, column=9).font = Font(bold=True)

        # Update grand totals
        for key in grand_totals:
            grand_totals[key] += month_totals[key]

        row += 2  # Blank row between months

    # Grand total row
    grand_total_income = grand_totals['dividend_income'] + grand_totals['interest_income']
    ws.cell(row=row, column=1, value="ANNUAL TOTAL")
    ws.cell(row=row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=row, column=4, value=grand_totals['dividend_income']).number_format = '#,##0.00'
    ws.cell(row=row, column=4).font = Font(bold=True, size=12)
    ws.cell(row=row, column=5, value=grand_totals['interest_income']).number_format = '#,##0.00'
    ws.cell(row=row, column=5).font = Font(bold=True, size=12)
    ws.cell(row=row, column=6, value=grand_total_income).number_format = '#,##0.00'
    ws.cell(row=row, column=6).font = Font(bold=True, size=12)
    ws.cell(row=row, column=7, value=grand_totals['total_disbursements']).number_format = '#,##0.00'
    ws.cell(row=row, column=7).font = Font(bold=True, size=12)
    ws.cell(row=row, column=8, value=grand_totals['fmv_change']).number_format = '#,##0.00'
    ws.cell(row=row, column=8).font = Font(bold=True, size=12)
    ws.cell(row=row, column=9, value=grand_totals['foreign_tax']).number_format = '#,##0.00'
    ws.cell(row=row, column=9).font = Font(bold=True, size=12)

    # Adjust column widths
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 30
    for col in range(4, 10):
        ws.column_dimensions[get_column_letter(col)].width = 16

    return ws


def create_sales_detail_sheet(wb, transactions):
    """Create detailed sales transactions sheet."""
    ws = wb.create_sheet("6. Sales Detail")

    headers = [
        'Symbol', 'Description', 'CUSIP', 'Type', 'Quantity',
        'Date Acquired', 'Date Sold', 'Proceeds', 'Cost Basis',
        'Gain/Loss', '1099-B Section'
    ]

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        apply_header_style(cell)

    section_labels = {
        'short_term_box_a': 'Short-Term Box A',
        'short_term_box_b': 'Short-Term Box B',
        'long_term_box_d': 'Long-Term Box D',
        'long_term_box_e': 'Long-Term Box E',
        'unknown_term': 'Unknown Term (Box B/E)',
    }

    row = 2
    for section in ['short_term_box_a', 'short_term_box_b', 'long_term_box_d', 'long_term_box_e', 'unknown_term']:
        for t in transactions.get(section, []):
            ws.cell(row=row, column=1, value=t['symbol'])
            ws.cell(row=row, column=2, value=t['description'])
            ws.cell(row=row, column=3, value=t['cusip'])
            ws.cell(row=row, column=4, value=t['type'])
            ws.cell(row=row, column=5, value=t['quantity']).number_format = '#,##0.0000'
            ws.cell(row=row, column=6, value=t['date_acquired'])
            ws.cell(row=row, column=7, value=t['date_sold'])
            ws.cell(row=row, column=8, value=t['proceeds']).number_format = '#,##0.00'
            if t['cost_basis'] is not None:
                ws.cell(row=row, column=9, value=t['cost_basis']).number_format = '#,##0.00'
            else:
                ws.cell(row=row, column=9, value='UNKNOWN')
            if t['gain_loss'] is not None:
                ws.cell(row=row, column=10, value=t['gain_loss']).number_format = '#,##0.00'
            ws.cell(row=row, column=11, value=section_labels.get(section, section))
            row += 1

    # Auto-size columns
    col_widths = [10, 35, 12, 12, 12, 12, 12, 14, 14, 14, 22]
    for col, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    return ws


def create_dividend_detail_sheet(wb, transactions):
    """Create detailed dividend transactions sheet."""
    ws = wb.create_sheet("7. Dividend Detail")

    headers = [
        'Date', 'Symbol', 'Description', 'CUSIP', 'Corrected',
        'Box 1a Ordinary', 'Box 1b Qualified', 'Box 11 Exempt',
        'Box 12 PAB', 'Box 7 Foreign Tax'
    ]

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        apply_header_style(cell)

    row = 2
    for t in transactions:
        ws.cell(row=row, column=1, value=t['date'])
        ws.cell(row=row, column=2, value=t['symbol'])
        ws.cell(row=row, column=3, value=t['description'])
        ws.cell(row=row, column=4, value=t['cusip'])
        ws.cell(row=row, column=5, value='Yes' if t['corrected'] else '')
        ws.cell(row=row, column=6, value=t['box_1a_ordinary']).number_format = '#,##0.00'
        ws.cell(row=row, column=7, value=t['box_1b_qualified']).number_format = '#,##0.00'
        ws.cell(row=row, column=8, value=t['box_11_exempt_interest']).number_format = '#,##0.00'
        ws.cell(row=row, column=9, value=t['box_12_private_activity']).number_format = '#,##0.00'
        ws.cell(row=row, column=10, value=t['box_7_foreign_tax']).number_format = '#,##0.00'
        row += 1

    # Auto-size columns
    col_widths = [10, 10, 35, 12, 10, 14, 14, 14, 14, 14]
    for col, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    return ws


def extract_year_and_account(pdf_path):
    """
    Extract year and last 4 digits of account number from Fidelity 1099 PDF filename.

    Expected filename patterns:
    - 2020-Executor-9147-Consolidated-Form-1099.pdf -> (2020, 9147)
    - 2020-Trust-Under-Agreement-9431-Consolidated-Form-1099.pdf -> (2020, 9431)
    - Y97-127622_2020-Individual-7622-Consolidated-Form-1099.pdf -> (2020, 7622)

    Returns:
        Tuple of (year, account_last4) or (None, None) if not found
    """
    import re
    filename = Path(pdf_path).stem

    # Try to find 4-digit year (2019-2030 range)
    year_match = re.search(r'(20[12]\d)', filename)
    year = year_match.group(1) if year_match else None

    # Try to find last 4 digits of account - usually right before "Consolidated"
    # Pattern: look for 4-digit number that appears to be account suffix
    # Common patterns: "-9147-", "-9431-", "-7622-"
    account_match = re.search(r'-(\d{4})-(?:Consolidated|Form)', filename)
    if not account_match:
        # Try alternate pattern: account number at end before extension
        account_match = re.search(r'(\d{4})(?:-Consolidated|-Form|\.pdf)', filename)

    account = account_match.group(1) if account_match else None

    return year, account


def generate_normalized_output_path(pdf_path, output_dir=None):
    """
    Generate normalized output filename: YYYY-XXXX-Estate-Report.xlsx

    Args:
        pdf_path: Path to the source PDF
        output_dir: Optional output directory (defaults to same as PDF)

    Returns:
        Normalized output path
    """
    year, account = extract_year_and_account(pdf_path)

    if year and account:
        filename = f"{year}-{account}-Estate-Report.xlsx"
    else:
        # Fallback: use PDF stem with -Estate-Report suffix
        filename = Path(pdf_path).stem + "-Estate-Report.xlsx"

    if output_dir:
        return Path(output_dir) / filename
    else:
        return Path(pdf_path).parent / filename


def generate_report(pdf_path, output_path=None):
    """Generate complete estate report from Fidelity 1099 PDF."""
    # Auto-generate normalized output path if not provided
    if output_path is None:
        output_path = generate_normalized_output_path(pdf_path)

    print(f"Processing: {pdf_path}")

    # Extract data
    print("  Extracting sales transactions...")
    sales = extract_sales_from_pdf(pdf_path)
    sales_summary = summarize_by_section(sales)

    print("  Extracting dividend transactions...")
    dividends, dividend_totals = extract_dividends_from_pdf(pdf_path)

    # Count transactions
    sales_count = sum(len(sales.get(section, [])) for section in
                      ['short_term_box_a', 'short_term_box_b', 'long_term_box_d',
                       'long_term_box_e', 'unknown_term'])
    dividend_count = len(dividends)

    # Create workbook
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet

    # Create sheets in order (they appear in tab order of creation)
    print("  Creating START HERE sheet...")
    create_start_here_sheet(wb, pdf_path, sales_count, dividend_count)

    print("  Creating Reconciliation sheet...")
    create_reconciliation_sheet(wb, pdf_path, sales, dividends)

    print("  Creating Annual Summary sheet...")
    create_annual_summary_sheet(wb, sales_summary, dividend_totals)

    print("  Creating Monthly Detail sheet...")
    create_monthly_detail_sheet(wb, dividends, sales)

    print("  Creating Monthly by Symbol sheet...")
    create_monthly_by_symbol_sheet(wb, dividends, sales)

    print("  Creating Sales Detail sheet...")
    create_sales_detail_sheet(wb, sales)

    print("  Creating Dividend Detail sheet...")
    create_dividend_detail_sheet(wb, dividends)

    # Save
    print(f"  Saving to: {output_path}")
    wb.save(output_path)

    # Print summary
    print(f"\n=== REPORT GENERATED ===")
    print(f"Sales transactions: {sales_count}")
    print(f"Dividend transactions: {dividend_count}")
    print(f"Output: {output_path}")

    # Validate extraction against PDF summary totals
    print("\n  Validating extraction against PDF summary...")
    validation = validate_extraction(pdf_path, sales, dividends, dividend_totals)
    print(f"\n{validation}")

    return validation.all_passed


def main():
    if len(sys.argv) < 2:
        print("Usage: generate_estate_report.py <pdf_path> [output_xlsx]")
        print("  If output_xlsx not provided, generates YYYY-XXXX-Estate-Report.xlsx")
        sys.exit(1)

    pdf_path = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) >= 3 else None

    generate_report(pdf_path, output_path)


if __name__ == "__main__":
    main()
