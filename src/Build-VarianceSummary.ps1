# Build-VarianceSummary.ps1 - category rollups + top movers from variance detail
# run after Get-GLVariance.ps1

param(
    [Parameter(Mandatory)][string]$VarianceFile,
    [string]$OutputPath,
    [string[]]$AdditionalPeriodFiles
)

$cfgPath = Join-Path $PSScriptRoot "Config.psd1"
$cfg = if (Test-Path $cfgPath) { Import-PowerShellDataFile $cfgPath } else { $null }

if (!$OutputPath) {
    $bn = [IO.Path]::GetFileNameWithoutExtension($VarianceFile)
    $OutputPath = Join-Path (Split-Path $VarianceFile -Parent) "${bn}_Summary.xlsx"
}

Write-Host "Building summary from $VarianceFile" -ForegroundColor Cyan

if (!(Get-Module -ListAvailable ImportExcel)) {
    Write-Host "Need ImportExcel module. Install-Module ImportExcel -Scope CurrentUser" -ForegroundColor Red
    exit 1
}

$data = Import-Excel -Path $VarianceFile -WorksheetName "Period Variance"
if (!$data -or $data.Count -eq 0) { Write-Host "No data!" -ForegroundColor Red; exit 1 }
Write-Host "  $($data.Count) rows" -ForegroundColor Gray

# ---- category rollup ----

function Build-CatSummary([array]$D) {
    $grp = $D | Group-Object Category
    $sum = $grp | ForEach-Object {
        $g = $_.Group
        $tc = ($g | Measure-Object CurrentBalance -Sum).Sum
        $tp = ($g | Measure-Object ComparisonBalance -Sum).Sum
        $tv = ($g | Measure-Object DollarVariance -Sum).Sum
        $pv = if ([Math]::Abs($tp) -gt 0) { ($tv/[Math]::Abs($tp))*100 } else { $null }
        [PSCustomObject]@{
            Category         = $_.Name
            AccountCount     = $g.Count
            CurrentTotal     = [Math]::Round($tc,0)
            PriorTotal       = [Math]::Round($tp,0)
            TotalVariance    = [Math]::Round($tv,0)
            VariancePct      = if ($pv) { [Math]::Round($pv,2) } else { $null }
            PctDisplay       = if ($pv) { "{0:N1}%" -f $pv } else { "N/A" }
            FavorableItems   = @($g | Where-Object Favorability -eq "Favorable").Count
            UnfavorableItems = @($g | Where-Object Favorability -eq "Unfavorable").Count
        }
    }

    # sort logical order, anything extra at end
    $ord = @("Revenue","COGS","Payroll","OpEx","Other")
    $sorted = $ord | ForEach-Object { $c = $_; $sum | Where-Object Category -eq $c } |
        Where-Object { $_ }
    $sorted += $sum | Where-Object { $_.Category -notin $ord }
    $sorted
}

# ---- trend builder ----

function Build-Trend([array]$CurData, [string[]]$Files) {
    if (!$Files -or $Files.Count -eq 0) { return $null }
    Write-Host "  Trend from $($Files.Count) period(s)..." -ForegroundColor Gray

    $periods = $Files | Where-Object { Test-Path $_ } | ForEach-Object {
        $pd = Import-Excel -Path $_ -WorksheetName "Period Variance" -ErrorAction SilentlyContinue
        if ($pd) { @{ File=[IO.Path]::GetFileNameWithoutExtension($_); Data=$pd } }
    }
    if ($periods.Count -eq 0) { return $null }

    $CurData | ForEach-Object {
        $a = $_
        $t = [ordered]@{
            AccountNumber  = $a.AccountNumber
            AccountName    = $a.AccountName
            CurrentBalance = $a.CurrentBalance
        }
        $periods | ForEach-Object {
            $m = $_.Data | Where-Object AccountNumber -eq $a.AccountNumber | Select-Object -First 1
            $t[$_.File] = if ($m) { $m.CurrentBalance } else { 0 }
        }
        [PSCustomObject]$t
    }
}

# ---- main ----

$catSum = Build-CatSummary $data

Write-Host "`nCategory Summary:" -ForegroundColor Cyan
Write-Host ("-"*80)
$catSum | ForEach-Object {
    $vc = if ($_.TotalVariance -ge 0) {"White"} else {"Red"}
    Write-Host ("{0,-12} | Accts: {1,4} | Var: {2,12:N0} ({3,6}) | F:{4} U:{5}" -f `
        $_.Category,$_.AccountCount,$_.TotalVariance,$_.PctDisplay,$_.FavorableItems,$_.UnfavorableItems) -ForegroundColor $vc
}
$gv = ($catSum | Measure-Object TotalVariance -Sum).Sum
Write-Host ("-"*80)
Write-Host ("TOTAL: {0:N0}" -f $gv) -ForegroundColor Yellow

# top 10
Write-Host "`nTop 10:" -ForegroundColor Cyan
$top = $data | Where-Object { $_.DollarVariance -ne 0 } |
    Sort-Object { [Math]::Abs($_.DollarVariance) } -Descending |
    Select-Object -First 10 AccountNumber,AccountName,Category,DollarVariance,PctDisplay,Favorability

$i = 1
$top | ForEach-Object {
    $c = if ($_.Favorability -eq "Favorable") {"Green"} else {"Red"}
    Write-Host ("  {0,2}. {1} {2}: `${3:N0} ({4}) [{5}]" -f $i,$_.AccountNumber,$_.AccountName,$_.DollarVariance,$_.PctDisplay,$_.Favorability) -ForegroundColor $c
    $i++
}

$trend = if ($AdditionalPeriodFiles) { Build-Trend $data $AdditionalPeriodFiles } else { $null }

# ---- export ----
Write-Host "`nExporting..." -ForegroundColor White
$catSum | Export-Excel -Path $OutputPath -WorksheetName "Category Summary" -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium2
$top | Export-Excel -Path $OutputPath -WorksheetName "Top 10 Variances" -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium4 -Append
if ($trend) {
    $trend | Export-Excel -Path $OutputPath -WorksheetName "Trend Analysis" -AutoSize -FreezeTopRow -BoldTopRow -Append
}
Write-Host "Saved: $OutputPath`n" -ForegroundColor Green
