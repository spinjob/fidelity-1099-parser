# Fidelity 1099 Column Position Reference

This document describes the x-position column boundaries used for extracting values from Fidelity Tax Reporting Statements using pdfplumber word extraction.

## Capital Gains Exclusion (CRITICAL)

Pages with "Total Capital Gains Distributions Detail" header must be EXCLUDED from dividend extraction. These are Box 2a (Capital Gain Distributions), not Box 1a (Ordinary Dividends).

```python
def is_dividend_section(text):
    if "Dividends and Distributions" not in text:
        return False
    lines = text.split('\n')[:25]  # Check first 25 lines
    for line in lines:
        if "Total Capital Gains Distributions Detail" in line:
            return False  # This is a capital gains page!
        if "Capital Gain Distr" in line and "2a" in line:
            return False
    return True
```

**Failure mode**: Without this check, Box 1a totals will be over-reported by the amount of capital gains distributions (often $2,000-$3,000+).

## Dividend Section Column Positions

The "Dividends and Distributions" section uses these x-position boundaries (calibrated from 2020 Fidelity statements):

| Box | Description | X Start | X End | Actual Header X | Notes |
|-----|-------------|---------|-------|-----------------|-------|
| 1a | Ordinary Dividends | 100 | 200 | x=124 | Values appear at x~130 |
| 1b | Qualified Dividends | 340 | 420 | x=344 | Values appear at x~363 |
| 11 | Exempt-Interest Dividends | 480 | 575 | x=486 | Municipal bond interest |
| 12 | Private Activity Bond | 575 | 700 | x=573 | Subject to AMT |
| 7 | Foreign Tax Paid | 700 | 800 | x=702 | Rightmost column |

### Calibration Notes

1. **Box 7 boundary**: Start at x >= 700 to avoid capturing values from adjacent columns.

2. **Column detection**: Use header x-positions to calibrate. Headers for each box appear in a line like:
   ```
   "Date 1a Total Dividend Short-Term 1b Qualified 5 Section 199A 11 Exempt Interest 12 Specified Private Activity 7 Foreign"
   ```

3. **Year variations**: Different tax years may have slightly different x-positions. Always validate against known totals.

## Symbol Line Patterns

### Standard 3-Field Format: `DESCRIPTION,SYMBOL,CUSIP`

```python
SYMBOL_PATTERN_3FIELD = re.compile(
    r'^([A-Z0-9][A-Z0-9 &\-\.\'#/\*!]+?)'  # Description (can start with digit like "3M", allows !)
    r',([A-Z]{1,5}),'                       # Symbol (1-5 uppercase letters)
    r'([A-Z0-9]{9})$'                       # CUSIP (9 alphanumeric)
)
```

Examples:
- `CHUBB LIMITED COM NPV ISIN #CH0044328745,CB,H1467J104`
- `ANALOG DEVICES INC COM USD0.16 2/3,ADI,032654105`
- `YUM! BRANDS INC,YUM,988498101`
- `3M CO,MMM,88579Y101`

### 2-Field Format: `DESCRIPTION,CUSIP` (no symbol)

```python
SYMBOL_PATTERN_2FIELD = re.compile(
    r'^([A-Z][A-Z0-9 &\-\.\'\*#/()\$]+)'  # Description (allows parentheses, $)
    r',([A-Z0-9]{9})$'                     # CUSIP
)
```

Examples (exchanged/delisted securities):
- `ALLERGAN PLC. COM USD0.0001 *EXCHANGED,G0177J108`
- `AON PLC COM USD0.01 CL A *EXCHANGED FOR,G0408V102`
- `UNILEVER NV EUR0.16(NEW YORK SHARES),904784709`

## Corrected Entry Handling

Entries with `!C` prefix indicate CORRECTED transactions. The prefix may appear:
- With space: `!C 02/11/20 39.63`
- Without space: `!C02/11/20 39.63`

The date pattern must require whitespace after to avoid matching footer dates like `03/30/2021`:
```python
DATE_PATTERN = re.compile(r'^!?C?\s*(\d{2}/\d{2}/\d{2})(?:\s|$)')
```

## Symbol Group Separators

Each symbol's transactions are separated by dashed lines:
```
- - - - - - - - - - - - - - - - - - - - - - - - -
```

Reset symbol context when encountering separator lines to prevent transactions from being associated with the wrong symbol.

## Page Footer Exclusion

Exclude page footers from extraction:
```python
FOOTER_PATTERN = re.compile(r'Pages?\s+\d+\s+of\s+\d+', re.IGNORECASE)
```

Footer format: `03/30/2021 9020006892 Pages 15 of 66`

## Calibration Process

To calibrate column positions for a new document:

1. Extract words with positions:
   ```python
   words = page.extract_words()
   for w in words:
       print(f"x={w['x0']:.0f} text={w['text']}")
   ```

2. Identify column headers and note their x-positions

3. Find numeric values and map to appropriate columns

4. Validate extracted totals against 1099 summary page

5. Adjust boundaries as needed to match expected totals

## Validation

The final page of the dividends section contains totals:
```
TOTALS 66,483.05 3,858.92 724.87 60,424.90 1,474.36 50,060.60 5,118.94 645.51
```

Compare extracted totals against these values to verify accuracy.
