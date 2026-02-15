# IRS Form 1099 Box Reference

Quick reference for 1099-B and 1099-DIV box meanings as they appear on Fidelity Tax Reporting Statements.

## Form 1099-B: Proceeds from Broker Transactions

### Short-Term Transactions (Held ≤ 1 Year)

| Box | Description | Fidelity Section Header |
|-----|-------------|------------------------|
| A | Basis reported to IRS | "Short-Term Transactions for Which Basis Is Reported to the IRS" |
| B | Basis NOT reported to IRS | "Short-Term Transactions for Which Basis Is NOT Reported to the IRS" |

### Long-Term Transactions (Held > 1 Year)

| Box | Description | Fidelity Section Header |
|-----|-------------|------------------------|
| D | Basis reported to IRS | "Long-Term Transactions for Which Basis Is Reported to the IRS" |
| E | Basis NOT reported to IRS | "Long-Term Transactions for Which Basis Is NOT Reported to the IRS" |

### Transaction Types

| Type | Description |
|------|-------------|
| Sale | Standard security sale |
| Cash In Lieu | Cash received instead of fractional shares (mergers, splits) |
| Merger | Corporate merger transaction |
| Redemption | Security redemption |
| Exchange | Security exchange |

## Form 1099-DIV: Dividends and Distributions

| Box | Description | Tax Treatment |
|-----|-------------|---------------|
| 1a | Total Ordinary Dividends | Taxable as ordinary income |
| 1b | Qualified Dividends | Lower capital gains rates |
| 2a | Total Capital Gain Distributions | Long-term capital gains |
| 2b | Unrecaptured Sec. 1250 Gain | 25% max rate (real estate) |
| 2c | Section 1202 Gain | Qualified small business stock |
| 2d | Collectibles (28%) Gain | 28% max rate |
| 3 | Nondividend Distributions | Return of capital |
| 4 | Federal Income Tax Withheld | Already withheld |
| 5 | Section 199A Dividends | QBI deduction eligible |
| 6 | Investment Expenses | Deductible expenses |
| 7 | Foreign Tax Paid | Foreign tax credit eligible |
| 11 | Exempt-Interest Dividends | Tax-exempt municipal bond interest |
| 12 | Private Activity Bond Interest | Subject to AMT |

## Fidelity Section Headers

### Dividends Section

Look for: `"2020 Dividends and Distributions"` (year varies)

Column headers typically include:
- "Ordinary Dividends (includes 1b and 5)"
- "Qualified Dividends"
- "Exempt Interest Dividends"
- "Private Activity Bond Interest"
- "Foreign Tax Paid"

### Sales Section

Look for these section markers:
- "Summary of 2020 Proceeds From Broker and Barter Exchange Transactions"
- "Short-Term Transactions for Which Basis Is Reported to the IRS; Report on Form 8949"
- "Long-Term Transactions for Which Basis Is Reported to the IRS; Report on Form 8949"

## Validation Totals

Fidelity provides summary totals that can be used for validation:

1. **1099-B Summary**: Located in "Summary of 2020 Proceeds From Broker and Barter Exchange Transactions"
   - Total proceeds by section (A, B, D, E)
   - Total cost basis
   - Total gain/loss

2. **1099-DIV Summary**: Located at end of dividend section
   - Box 1a total
   - Box 1b total
   - Box 11 total
   - Box 12 total
   - Box 7 total (may need scaling if multiple payers)

Always validate extracted totals against these summary figures.
