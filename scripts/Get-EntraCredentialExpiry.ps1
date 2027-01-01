
param(
    [string]$InputFile = "sample-data/applications.json",
    [string]$OutputFile = "reports/credential-expiry-report.csv",
    [int]$CriticalDays = 7,
    [int]$HighDays = 15,
    [int]$WarningDays = 30
)

$ErrorActionPreference = "Stop"

# Validate threshold configuration
if ($CriticalDays -lt 0 -or
    $HighDays -lt $CriticalDays -or
    $WarningDays -lt $HighDays) {
    throw "Invalid thresholds. Expected: 0 <= CriticalDays <= HighDays <= WarningDays."
}

# Resolve project paths
$ProjectRoot = Split-Path $PSScriptRoot -Parent

$InputPath = Join-Path $ProjectRoot $InputFile
$ReportPath = Join-Path $ProjectRoot $OutputFile

# Validate input file
if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
    throw "Input file not found: $InputPath"
}

# Load JSON data
try {
    $Applications = @(
        Get-Content -LiteralPath $InputPath -Raw |
        ConvertFrom-Json -ErrorAction Stop
    )
}
catch {
    throw "Invalid JSON input: $($_.Exception.Message)"
}

if ($Applications.Count -eq 0) {
    throw "Input JSON contains no application records."
}

$Today = (Get-Date).Date

# Process application credentials
$Results = foreach ($App in $Applications) {

    $ExpiryDate = [datetime]::MinValue
    $DaysRemaining = $null
    $ProcessingIssue = $null

    $RawExpiryDate = [string]$App.ExpiryDate

    if ([string]::IsNullOrWhiteSpace($RawExpiryDate)) {
        $Status = "Unknown"
        $ProcessingIssue = "Missing expiry date"
    }
    elseif (-not [datetime]::TryParseExact(
        $RawExpiryDate,
        "yyyy-MM-dd",
        [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::None,
        [ref]$ExpiryDate
    )) {
        $Status = "Unknown"
        $ProcessingIssue = "Invalid expiry date format"
    }
    else {
        $ExpiryDate = $ExpiryDate.Date
        $DaysRemaining = ($ExpiryDate - $Today).Days

        $Status = if ($DaysRemaining -lt 0) {
            "Expired"
        }
        elseif ($DaysRemaining -le $CriticalDays) {
            "Critical"
        }
        elseif ($DaysRemaining -le $HighDays) {
            "High"
        }
        elseif ($DaysRemaining -le $WarningDays) {
            "Warning"
        }
        else {
            "Healthy"
        }
    }

    [PSCustomObject]@{
        ApplicationName = $App.ApplicationName
        ApplicationId   = $App.ApplicationId
        CredentialType  = $App.CredentialType
        CredentialName  = $App.CredentialName
        ExpiryDate      = if ($DaysRemaining -ne $null) {
            $ExpiryDate.ToString("yyyy-MM-dd")
        } else { $RawExpiryDate }
        DaysRemaining   = $DaysRemaining
        Owner           = $App.Owner
        Status          = $Status
        ProcessingIssue = $ProcessingIssue
    }
}

# Generate output directory
$ReportDirectory = Split-Path $ReportPath -Parent

New-Item -ItemType Directory -Path $ReportDirectory -Force |
    Out-Null

# Export results
$Results |
    Export-Csv -Path $ReportPath -NoTypeInformation

# Display summary
Write-Host "`nEnterprise Credential Expiry Report" -ForegroundColor Cyan

$Results |
    Group-Object Status |
    Select-Object Name, Count |
    Format-Table -AutoSize

Write-Host "Total records processed: $($Results.Count)"
Write-Host "Report generated: $ReportPath" -ForegroundColor Green
