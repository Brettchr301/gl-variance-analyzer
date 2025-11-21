@{
    # Default materiality thresholds
    # A variance is flagged if it exceeds EITHER the % or $ threshold
    DefaultMaterialityPct = 10
    DefaultMaterialityAmt = 5000

    # Category-specific overrides (tighter for revenue, looser for misc)
    CategoryThresholds = @{
        Revenue   = @{ Pct = 5;  Amt = 10000 }
        COGS      = @{ Pct = 8;  Amt = 7500  }
        OpEx      = @{ Pct = 10; Amt = 5000  }
        Payroll   = @{ Pct = 5;  Amt = 3000  }
        Other     = @{ Pct = 15; Amt = 10000 }
    }

    # Account number ranges to category mapping
    # Adjust these to match your chart of accounts
    AccountCategories = @{
        Revenue = @{ Start = "4000"; End = "4999" }
        COGS    = @{ Start = "5000"; End = "5999" }
        OpEx    = @{ Start = "6000"; End = "7999" }
        Payroll = @{ Start = "6100"; End = "6199" }   # subset of OpEx, checked first
        Other   = @{ Start = "8000"; End = "9999" }
    }

    # Credit-normal account ranges (revenues, liabilities, equity)
    # Everything else assumed debit-normal
    CreditNormalRanges = @(
        @{ Start = "2000"; End = "3999" }  # liabilities & equity
        @{ Start = "4000"; End = "4999" }  # revenue
    )

    # Report formatting
    ReportSettings = @{
        CompanyName     = "ACME Holdings LLC"
        ReportTitle     = "GL Variance Analysis"
        DecimalPlaces   = 0          # round to whole dollars in report
        ShowAllAccounts = $false     # only show accounts with activity
        IncludeChart    = $true
    }

    # Email distribution
    EmailSettings = @{
        SMTPServer  = "smtp.company.com"
        SMTPPort    = 587
        UseSSL      = $true
        From        = "gl-reports@company.com"
        To          = @(
            "controller@company.com"
            "accounting-team@company.com"
        )
        CC          = @(
            "cfo@company.com"
        )
        Subject     = "GL Variance Analysis - {Period}"   # {Period} gets replaced
    }

    # Column name mappings - maps your GL export headers to standard names
    # Add your ERP's column names here
    ColumnMappings = @{
        AccountNumber = @("AccountNumber", "Account", "AcctNo", "GL_Account", "ACCOUNT_NUM")
        AccountName   = @("AccountName", "Description", "AcctName", "GL_Description", "ACCOUNT_DESC")
        Balance       = @("Balance", "Amount", "EndBal", "Net_Balance", "BALANCE_AMT", "Ending Balance")
    }
}
