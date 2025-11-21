# GL Variance Analyzer

Automated period-over-period variance analysis for monthly/quarterly GL close. Compares your current period trial balance against prior period, budget, and prior year -- flags anything that moves more than it should.

Built because I got tired of manually vlookup-ing two trial balances together every month and eyeballing the differences.

## What It Does

- Imports GL trial balance exports (CSV or Excel) for current and comparison periods
- Matches accounts and calculates dollar and percentage variances
- Flags material variances based on configurable thresholds (default: 10% or $5,000)
- Handles the favorable/unfavorable logic correctly (revenue up = good, expense up = bad)
- Generates an Excel variance report with conditional formatting, sparklines, and drill-down
- Optionally emails the report to your distribution list

## Requirements

- PowerShell 5.1+
- ImportExcel module (`Install-Module ImportExcel`) or Excel COM automation
- Excel with macros enabled (for the VBA formatting piece)

## Quick Start

```powershell
# Basic run - current vs prior period
.\src\Get-GLVariance.ps1 -CurrentPeriodFile ".\data\TB_202401.csv" -PriorPeriodFile ".\data\TB_202312.csv" -OutputPath ".\output\Variance_Jan2024.xlsx"

# With budget comparison and custom thresholds
.\src\Get-GLVariance.ps1 -CurrentPeriodFile ".\data\TB_202401.csv" -PriorPeriodFile ".\data\TB_202312.csv" -BudgetFile ".\data\Budget_2024.csv" -MaterialityPct 5 -MaterialityAmt 10000

# Build the summary rollup
.\src\Build-VarianceSummary.ps1 -VarianceFile ".\output\Variance_Jan2024.xlsx" -OutputPath ".\output\Summary_Jan2024.xlsx"

# Email it out
.\src\Send-VarianceReport.ps1 -ReportPath ".\output\Variance_Jan2024.xlsx" -SummaryPath ".\output\Summary_Jan2024.xlsx"
```

After generating the Excel output, open it and run the VBA macros (`FormatVarianceReport`, `AddSparklines`, etc.) to apply the formatting. Or record a macro to call them all in sequence.

## File Layout

```
src/
  Get-GLVariance.ps1       # Main variance calculation engine
  Build-VarianceSummary.ps1 # Category rollups and top variances
  VarianceFormatter.bas     # VBA module - import into your workbook
  Send-VarianceReport.ps1   # Email distribution
  Config.psd1               # Thresholds, mappings, preferences
```

## Input Format

Your GL export CSVs should have at minimum:
- `AccountNumber` or `Account` - the GL account code
- `AccountName` or `Description` - account description
- `Balance` or `Amount` - the period-end balance (or net activity)

The script tries to auto-detect column names and normalize them. If your ERP exports something weird, you might need to tweak the `Import-GLData` function.

## Materiality Thresholds

Default thresholds flag a variance as material if it exceeds **either**:
- 10% change from comparison period
- $5,000 absolute dollar change

You can override at the command line or in `Config.psd1` to set thresholds by account category (e.g., tighter thresholds for revenue accounts, looser for miscellaneous expense).

## Variance Logic

- **Revenue/Income accounts** (credit-normal): Actual > Prior/Budget = **Favorable**
- **Expense/COGS accounts** (debit-normal): Actual > Prior/Budget = **Unfavorable**
- **Percentage calc**: (Actual - Comparison) / |Comparison| * 100
- Zero comparison balance: percentage shows as "N/A" rather than dividing by zero

## Notes

- The VBA module needs to be imported into your output workbook manually (Alt+F11 > Import File) or you can add it to your PERSONAL.XLSB
- Tested against SAP, Oracle, and NetSuite GL exports but YMMV with column mapping
- The email piece assumes you have SMTP relay access or an Exchange connection
