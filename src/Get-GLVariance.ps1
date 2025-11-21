<#
.SYNOPSIS
    GL period-over-period variance analysis.
.EXAMPLE
    .\Get-GLVariance.ps1 -CurrentPeriodFile "TB_202401.csv" -PriorPeriodFile "TB_202312.csv"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$CurrentPeriodFile,
    [Parameter(Mandatory)][string]$PriorPeriodFile,
    [string]$BudgetFile,
    [string]$OutputPath = ".\output\VarianceReport_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx",
    [decimal]$MaterialityPct = 10,
    [decimal]$MaterialityAmt = 5000
)

$cfgPath = Join-Path $PSScriptRoot "Config.psd1"
$cfg = if (Test-Path $cfgPath) { Import-PowerShellDataFile $cfgPath } else { $null }

# column name candidates for auto-detect
$colMap = if ($cfg) { $cfg.ColumnMappings } else {
    @{
        AccountNumber = @("AccountNumber","Account","AcctNo","GL_Account","ACCOUNT_NUM")
        AccountName   = @("AccountName","Description","AcctName","GL_Description","ACCOUNT_DESC")
        Balance       = @("Balance","Amount","EndBal","Net_Balance","BALANCE_AMT","Ending Balance")
    }
}

function Import-GLData([string]$Path) {
    if (!(Test-Path $Path)) { throw "Not found: $Path" }

    $ext = [IO.Path]::GetExtension($Path).ToLower()
    $raw = switch ($ext) {
        ".csv" { Import-Csv $Path }
        { $_ -in ".xlsx",".xls" } {
            if (Get-Module -ListAvailable ImportExcel) { Import-Excel $Path }
            else { Import-ExcelViaCOM $Path }
        }
        default { throw "Bad format: $ext" }
    }
    if (!$raw -or $raw.Count -eq 0) { throw "Empty: $Path" }

    $hdrs = $raw[0].PSObject.Properties.Name
    $ac = $hdrs | Where-Object { $_.Trim() -in $colMap.AccountNumber } | Select-Object -First 1
    $nm = $hdrs | Where-Object { $_.Trim() -in $colMap.AccountName }   | Select-Object -First 1
    $bl = $hdrs | Where-Object { $_.Trim() -in $colMap.Balance }       | Select-Object -First 1

    if (!$ac) { throw "No account col in $Path. Got: $($hdrs -join ', ')" }
    if (!$bl) { throw "No balance col in $Path. Got: $($hdrs -join ', ')" }
    if (!$nm) { Write-Host "  Warn: no name column, descriptions blank" -ForegroundColor Yellow }

    Write-Host "  Cols: Acct='$ac' Name='$nm' Bal='$bl'" -ForegroundColor Gray

    $raw | ForEach-Object {
        $b = $_.$bl
        if ($b -is [string]) {
            $b = $b -replace '[$,]',''
            if ($b -match '^\((.+)\)$') { $b = "-$($Matches[1])" }
        }
        [PSCustomObject]@{
            AccountNumber = $_.$ac.ToString().Trim()
            AccountName   = if ($nm) { $_.$nm.ToString().Trim() } else { "" }
            Balance       = [decimal]$b
        }
    } | Where-Object { $_.AccountNumber -match '^\d' }
}

function Import-ExcelViaCOM([string]$Path) {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    try {
        $wb = $xl.Workbooks.Open((Resolve-Path $Path).Path)
        $sh = $wb.Sheets.Item(1)
        $ur = $sh.UsedRange
        $rc = $ur.Rows.Count; $cc = $ur.Columns.Count
        $h = 1..$cc | ForEach-Object { $sh.Cells.Item(1,$_).Text }
        2..$rc | ForEach-Object {
            $r = $_; $o = @{}
            1..$cc | ForEach-Object { $o[$h[$_-1]] = $sh.Cells.Item($r,$_).Text }
            [PSCustomObject]$o
        }
        $wb.Close($false)
    } finally {
        $xl.Quit()
        [Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
    }
}

function Test-CreditNormal([string]$AccountNumber) {
    $ranges = if ($cfg) { $cfg.CreditNormalRanges } else {
        @( @{Start="2000";End="3999"}, @{Start="4000";End="4999"} )
    }
    $pfx = ($AccountNumber -replace '[^0-9]','').Substring(0, [Math]::Min(4, ($AccountNumber -replace '[^0-9]','').Length))
    foreach ($r in $ranges) {
        if ($pfx -ge $r.Start -and $pfx -le $r.End) { return $true }
    }
    $false
}

function Get-AccountCategory([string]$AccountNumber) {
    $cats = if ($cfg) { $cfg.AccountCategories } else {
        @{
            Revenue=@{Start="4000";End="4999"}; COGS=@{Start="5000";End="5999"}
            OpEx=@{Start="6000";End="7999"}; Other=@{Start="8000";End="9999"}
        }
    }
    $pfx = ($AccountNumber -replace '[^0-9]','')
    if ($pfx.Length -ge 4) { $pfx = $pfx.Substring(0,4) }

    if ($cats.ContainsKey("Payroll")) {
        $pr = $cats["Payroll"]
        if ($pfx -ge $pr.Start -and $pfx -le $pr.End) { return "Payroll" }
    }
    foreach ($k in $cats.Keys) {
        if ($k -eq "Payroll") { continue }
        $rng = $cats[$k]
        if ($pfx -ge $rng.Start -and $pfx -le $rng.End) { return $k }
    }
    "Other"
}

function Compare-Periods([array]$Cur, [array]$Comp, [string]$Label = "Prior Period") {
    $lookup = @{}
    $Comp | ForEach-Object { $lookup[$_.AccountNumber] = $_ }

    # merge all account numbers
    $all = @{}
    $Cur  | ForEach-Object { $all[$_.AccountNumber] = $_ }
    $Comp | ForEach-Object { if (!$all.ContainsKey($_.AccountNumber)) { $all[$_.AccountNumber] = $_ } }

    $all.Keys | Sort-Object | ForEach-Object {
        $an = $_
        $c = $Cur  | Where-Object { $_.AccountNumber -eq $an } | Select-Object -First 1
        $p = $lookup[$an]
        $cb = if ($c) { $c.Balance } else { [decimal]0 }
        $pb = if ($p) { $p.Balance } else { [decimal]0 }
        $nm = if ($c) { $c.AccountName } else { $p.AccountName }
        $dv = $cb - $pb
        $pv = if ([Math]::Abs($pb) -gt 0) { ($dv / [Math]::Abs($pb)) * 100 } else { $null }
        $cn = Test-CreditNormal $an

        $fav = ""
        if ($dv -ne 0) {
            $fav = if ($cn) {
                if ($dv -gt 0) {"Favorable"} else {"Unfavorable"}
            } else {
                if ($dv -lt 0) {"Favorable"} else {"Unfavorable"}
            }
        }

        [PSCustomObject]@{
            AccountNumber     = $an
            AccountName       = $nm
            Category          = Get-AccountCategory $an
            CurrentBalance    = $cb
            ComparisonBalance = $pb
            ComparisonLabel   = $Label
            DollarVariance    = $dv
            PctVariance       = if ($null -ne $pv) { [Math]::Round($pv,2) } else { $null }
            PctDisplay        = if ($null -ne $pv) { "{0:N2}%" -f $pv } else { "N/A" }
            Favorability      = $fav
            IsCreditNormal    = $cn
            IsNewAccount      = ($null -eq $p)
            IsClosedAccount   = ($null -eq $c)
        }
    }
}

function Get-MaterialVariances([array]$Vars, [decimal]$TPct = $MaterialityPct, [decimal]$TAmt = $MaterialityAmt) {
    $Vars | Where-Object { $_.DollarVariance -ne 0 } | Where-Object {
        $cp = $TPct; $ca = $TAmt
        if ($cfg -and $cfg.CategoryThresholds.ContainsKey($_.Category)) {
            $cp = $cfg.CategoryThresholds[$_.Category].Pct
            $ca = $cfg.CategoryThresholds[$_.Category].Amt
        }
        [Math]::Abs($_.DollarVariance) -ge $ca -or
            $(if ($null -ne $_.PctVariance) { [Math]::Abs($_.PctVariance) } else { 999 }) -ge $cp
    }
}

function Export-VarianceReport([array]$All, [array]$Mat, [array]$Bud, [string]$Path) {
    $dir = Split-Path $Path -Parent
    if ($dir -and !(Test-Path $dir)) { New-Item -ItemType Directory $dir -Force | Out-Null }

    if (Get-Module -ListAvailable ImportExcel) {
        Write-Host "Exporting via ImportExcel..." -ForegroundColor Cyan
        $sel = $All | Select-Object AccountNumber,AccountName,Category,CurrentBalance,ComparisonBalance,DollarVariance,PctDisplay,Favorability
        $sel | Export-Excel -Path $Path -WorksheetName "Period Variance" -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium2

        if ($Mat -and $Mat.Count -gt 0) {
            $Mat | Sort-Object { [Math]::Abs($_.DollarVariance) } -Descending |
                Select-Object AccountNumber,AccountName,Category,CurrentBalance,ComparisonBalance,DollarVariance,PctDisplay,Favorability |
                Export-Excel -Path $Path -WorksheetName "Material Variances" -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium4 -Append
        }
        if ($Bud -and $Bud.Count -gt 0) {
            $Bud | Select-Object AccountNumber,AccountName,Category,CurrentBalance,
                @{N="BudgetBalance";E={$_.ComparisonBalance}},DollarVariance,PctDisplay,Favorability |
                Export-Excel -Path $Path -WorksheetName "Budget Variance" -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium6 -Append
        }
    } else {
        Write-Host "Falling back to COM..." -ForegroundColor Yellow
        Export-ViaCOM $All $Mat $Bud $Path
    }
    Write-Host "  Saved: $Path" -ForegroundColor Green
}

function Export-ViaCOM([array]$All, [array]$Mat, [array]$Bud, [string]$Path) {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    try {
        $wb = $xl.Workbooks.Add()
        $sh = $wb.Sheets.Item(1); $sh.Name = "Period Variance"
        $hdr = @("Account #","Account Name","Category","Current","Prior","$ Variance","% Variance","Fav/Unfav")
        for ($i = 0; $i -lt $hdr.Count; $i++) {
            $sh.Cells.Item(1,$i+1) = $hdr[$i]
            $sh.Cells.Item(1,$i+1).Font.Bold = $true
        }
        $r = 2
        foreach ($v in $All) {
            $sh.Cells.Item($r,1) = $v.AccountNumber
            $sh.Cells.Item($r,2) = $v.AccountName
            $sh.Cells.Item($r,3) = $v.Category
            $sh.Cells.Item($r,4) = $v.CurrentBalance
            $sh.Cells.Item($r,5) = $v.ComparisonBalance
            $sh.Cells.Item($r,6) = $v.DollarVariance
            $sh.Cells.Item($r,7) = $v.PctDisplay
            $sh.Cells.Item($r,8) = $v.Favorability
            $r++
        }
        $sh.Columns.AutoFit() | Out-Null
        $sh.Range("D2:F$r").NumberFormat = "#,##0"

        $fp = Join-Path (Resolve-Path (Split-Path $Path -Parent)).Path (Split-Path $Path -Leaf)
        $wb.SaveAs($fp, 51)
    } finally {
        $wb.Close($false); $xl.Quit()
        [Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
    }
}

# ---- run ----

Write-Host "`n$("="*60)"
Write-Host "  GL Variance Analyzer" -ForegroundColor Cyan
Write-Host "  $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
Write-Host "$("="*60)`n"

Write-Host "[1/4] Importing..." -ForegroundColor White
Write-Progress -Activity "GL Variance" -Status "Import" -PercentComplete 10
Write-Host "  Current: $CurrentPeriodFile"
$cur = Import-GLData $CurrentPeriodFile
Write-Host "    $($cur.Count) accounts" -ForegroundColor Gray
Write-Host "  Prior: $PriorPeriodFile"
$pri = Import-GLData $PriorPeriodFile
Write-Host "    $($pri.Count) accounts" -ForegroundColor Gray

$bud = $null
if ($BudgetFile) {
    Write-Host "  Budget: $BudgetFile"
    $bud = Import-GLData $BudgetFile
    Write-Host "    $($bud.Count) accounts" -ForegroundColor Gray
}

Write-Host "`n[2/4] Variances..." -ForegroundColor White
Write-Progress -Activity "GL Variance" -Status "Calc" -PercentComplete 40
$pVar = Compare-Periods $cur $pri "Prior Period"
Write-Host "  $($pVar.Count) comparisons" -ForegroundColor Gray

$bVar = @()
if ($bud) {
    $bVar = Compare-Periods $cur $bud "Budget"
    Write-Host "  $($bVar.Count) budget comparisons" -ForegroundColor Gray
}

Write-Host "`n[3/4] Flagging material..." -ForegroundColor White
Write-Progress -Activity "GL Variance" -Status "Material" -PercentComplete 70
$mat = @(Get-MaterialVariances $pVar)
$nFav = @($mat | Where-Object Favorability -eq "Favorable").Count
$nUnf = @($mat | Where-Object Favorability -eq "Unfavorable").Count
Write-Host "  Material: $($mat.Count) (Fav: $nFav / Unfav: $nUnf)" -ForegroundColor Yellow

if ($mat.Count -gt 0) {
    Write-Host "  Top 5:" -ForegroundColor Gray
    $mat | Sort-Object { [Math]::Abs($_.DollarVariance) } -Descending |
        Select-Object -First 5 | ForEach-Object {
            $c = if ($_.Favorability -eq "Favorable") {"Green"} else {"Red"}
            Write-Host ("    {0} {1}: `${2:N0} ({3})" -f $_.AccountNumber,$_.AccountName,$_.DollarVariance,$_.PctDisplay) -ForegroundColor $c
        }
}

Write-Host "`n[4/4] Export..." -ForegroundColor White
Write-Progress -Activity "GL Variance" -Status "Export" -PercentComplete 90
Export-VarianceReport $pVar $mat $bVar $OutputPath
Write-Progress -Activity "GL Variance" -Completed

Write-Host "`nDone. Run VBA macros for formatting." -ForegroundColor Green
Write-Host "  Report: $OutputPath`n"
