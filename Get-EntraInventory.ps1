[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidatePattern('^[0-9a-fA-F-]{36}$')]
    [string]$TenantId,

    [string]$OutputDirectory = "reports",

    [switch]$SkipOwners,

    [ValidateRange(1, 3650)]
    [int]$CriticalDays = 7,

    [ValidateRange(1, 3650)]
    [int]$HighDays = 30,

    [ValidateRange(1, 3650)]
    [int]$WarningDays = 60,

    [ValidateRange(1, 3650)]
    [int]$UpcomingDays = 90
)

$ErrorActionPreference = "Stop"

if (-not ($CriticalDays -le $HighDays -and
          $HighDays -le $WarningDays -and
          $WarningDays -le $UpcomingDays)) {
    throw "Expiry thresholds must be in ascending order: CriticalDays <= HighDays <= WarningDays <= UpcomingDays."
}

# 1. Project paths and output configuration
$ProjectRoot = $PSScriptRoot

if ([System.IO.Path]::IsPathRooted($OutputDirectory)) {
    $ReportPath = $OutputDirectory
}
else {
    $ReportPath = Join-Path $ProjectRoot $OutputDirectory
}

if (-not (Test-Path $ReportPath)) {
    New-Item -Path $ReportPath -ItemType Directory -Force | Out-Null
}

$ApplicationCsv = Join-Path $ReportPath "entra-application-inventory.csv"
$ServicePrincipalCsv = Join-Path $ReportPath "entra-service-principal-inventory.csv"
$CredentialCsv = Join-Path $ReportPath "entra-credential-inventory.csv"
$OwnerCsv = Join-Path $ReportPath "entra-owner-inventory.csv"
$CredentialJson = Join-Path $ReportPath "entra-credential-inventory.json"
$ErrorLog = Join-Path $ReportPath "inventory-errors.log"

if (Test-Path $ErrorLog) {
    Remove-Item $ErrorLog -Force
}

# 2. Load Microsoft Graph modules
$RequiredModules = @(
    "Microsoft.Graph.Authentication",
    "Microsoft.Graph.Applications",
    "Microsoft.Graph.Users"
)

foreach ($Module in $RequiredModules) {
    if (-not (Get-Module -ListAvailable -Name $Module)) {
        throw "Required module '$Module' is not installed. Install it using Install-Module."
    }
    Import-Module $Module -ErrorAction Stop
}

# 3. Connect to Microsoft Graph
Write-Host "`nConnecting to Microsoft Graph..." -ForegroundColor Cyan

# User.Read.All is used to resolve User owner IDs into profile details.
# If profile access is unavailable, owner IDs are still recorded and inventory continues.
$Scopes = @(
    "Application.Read.All",
    "User.Read.All"
)

Connect-MgGraph -TenantId $TenantId -Scopes $Scopes -NoWelcome -ErrorAction Stop

$Context = Get-MgContext
if (-not $Context) {
    throw "Microsoft Graph authentication context could not be established."
}
if ($Context.TenantId -ne $TenantId) {
    throw "Connected tenant does not match the TenantId supplied to the script."
}
if ($Context.AuthType -ne "Delegated") {
    throw "This version of the script expects delegated authentication."
}
if ($Context.Scopes -notcontains "Application.Read.All") {
    throw "Application.Read.All permission is missing from the Graph session."
}

Write-Host "Connected successfully." -ForegroundColor Green
Write-Host "Tenant ID: $($Context.TenantId)"
Write-Host "Account:   $($Context.Account)"
Write-Host "Auth type: $($Context.AuthType)"

# 4. Initialize inventory collections
$ApplicationRecords = New-Object 'System.Collections.Generic.List[object]'
$ServicePrincipalRecords = New-Object 'System.Collections.Generic.List[object]'
$CredentialRecords = New-Object 'System.Collections.Generic.List[object]'
$OwnerRecords = New-Object 'System.Collections.Generic.List[object]'

# 5. Helper functions
function Write-InventoryError {
    param([string]$Message)

    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $ErrorLog -Value "[$Timestamp] $Message"
    Write-Warning $Message
}

function Get-ObjectProperty {
    param(
        [object]$InputObject,
        [string]$PropertyName
    )

    if ($null -eq $InputObject) {
        return $null
    }

    # First check standard PowerShell object properties
    $Property = $InputObject.PSObject.Properties[$PropertyName]

    if ($null -ne $Property) {
        return $Property.Value
    }

    # Then check Microsoft Graph AdditionalProperties
    $AdditionalProperties = $InputObject.AdditionalProperties

    if ($null -ne $AdditionalProperties) {

        if ($AdditionalProperties -is [System.Collections.IDictionary]) {

            if (@($AdditionalProperties.Keys) -contains $PropertyName) {
                return $AdditionalProperties[$PropertyName]
            }
        }
    }

    return $null
}
function Get-ExpiryDetails {
    param(
        [AllowNull()]
        [object]$ExpiryDate
    )

    if ($null -eq $ExpiryDate -or
        [string]::IsNullOrWhiteSpace([string]$ExpiryDate)) {

        return [PSCustomObject]@{
            DaysRemaining = $null
            ExpiryStatus  = "Unknown"
        }
    }

    try {
        $ExpiryUtc = ([datetimeoffset]::Parse(
            [string]$ExpiryDate
        )).UtcDateTime.Date

        $TodayUtc = [datetime]::UtcNow.Date

        $Days = ($ExpiryUtc - $TodayUtc).Days
    }
    catch {
        return [PSCustomObject]@{
            DaysRemaining = $null
            ExpiryStatus  = "Unknown"
        }
    }

    $Status = switch ($true) {
        ($Days -lt 0)                  { "Expired"; break }
        ($Days -le $CriticalDays)      { "Critical"; break }
        ($Days -le $HighDays)          { "High"; break }
        ($Days -le $WarningDays)       { "Warning"; break }
        ($Days -le $UpcomingDays)      { "Upcoming"; break }
        default                        { "Healthy" }
    }

    [PSCustomObject]@{
        DaysRemaining = $Days
        ExpiryStatus  = $Status
    }
}

function Get-DirectoryObjectOwners {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet("Application", "ServicePrincipal")]
        [string]$ObjectType,

        [Parameter(Mandatory = $true)]
        [string]$ObjectId
    )

    try {
        if ($ObjectType -eq "Application") {
            $Owners = @(
                Get-MgApplicationOwner -ApplicationId $ObjectId -All -ErrorAction Stop
            )
        }
        else {
            $Owners = @(
                Get-MgServicePrincipalOwner -ServicePrincipalId $ObjectId -All -ErrorAction Stop
            )
        }

        if ($Owners.Count -eq 0) {
            return [PSCustomObject]@{
                Status = "NoOwners"
                Owners = @()
                Error  = $null
            }
        }

        return [PSCustomObject]@{
            Status = "Found"
            Owners = $Owners
            Error  = $null
        }
    }
    catch {
        $Message = "Owner relationship lookup failed for $ObjectType [$ObjectId]: $($_.Exception.Message)"
        Write-InventoryError -Message $Message

        return [PSCustomObject]@{
            Status = "Failed"
            Owners = @()
            Error  = $_.Exception.Message
        }
    }
}
function Export-InventoryCsv {
    param(
        [object[]]$Data,
        [string]$Path,
        [string[]]$Headers
    )

    if ($null -ne $Data -and $Data.Count -gt 0) {
        $Data | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8
    }
    else {
        # Preserve the expected column headers even when there are no records.
        Set-Content -Path $Path -Value ('"' + ($Headers -join '","') + '"') -Encoding UTF8
    }
}

# 6. Process application and service principal inventory
function Add-DirectoryObjectInventory {
    param(
        [Parameter(Mandatory = $true)]
        [object]$DirectoryObject,

        [Parameter(Mandatory = $true)]
        [ValidateSet("Application", "ServicePrincipal")]
        [string]$ObjectType
    )

    $ObjectId = [string](Get-ObjectProperty $DirectoryObject "Id")
    $AppId = [string](Get-ObjectProperty $DirectoryObject "AppId")
    $DisplayName = [string](Get-ObjectProperty $DirectoryObject "DisplayName")
    $SignInAudience = [string](Get-ObjectProperty $DirectoryObject "SignInAudience")

    if ([string]::IsNullOrWhiteSpace($DisplayName)) {
        $DisplayName = "(Unnamed application)"
    }

    $OwnerCount = 0
    $OwnerLookupStatus = "NotRequested"
    $OwnerNames = @()
    $OwnerEmails = @()

    if (-not $SkipOwners) {
        $OwnerResult = Get-DirectoryObjectOwners -ObjectType $ObjectType -ObjectId $ObjectId
        $OwnerLookupStatus = $OwnerResult.Status
        $OwnerCount = @($OwnerResult.Owners).Count

        foreach ($Owner in $OwnerResult.Owners) {
            $OwnerId = [string](Get-ObjectProperty $Owner "Id")
            $ODataType = [string](Get-ObjectProperty $Owner "@odata.type")

            $OwnerName = $null
            $OwnerEmail = $null
            $OwnerUPN = $null
            $OwnerResolutionStatus = "NotResolved"
            $OwnerType = "DirectoryObject"

            if ($ODataType -match "microsoft\.graph\.user") {
                $OwnerType = "User"

                if ([string]::IsNullOrWhiteSpace($OwnerId)) {
                    $OwnerResolutionStatus = "MissingObjectId"
                }
                elseif (@($Context.Scopes) -contains "User.Read.All") {
                    try {
                        $User = Get-MgUser -UserId $OwnerId `
                            -Property "id,displayName,mail,userPrincipalName" `
                            -ErrorAction Stop

                        $OwnerName = [string]$User.DisplayName
                        $OwnerEmail = [string]$User.Mail
                        $OwnerUPN = [string]$User.UserPrincipalName

                        if ([string]::IsNullOrWhiteSpace($OwnerEmail)) {
                            $OwnerEmail = $OwnerUPN
                        }

                        if ([string]::IsNullOrWhiteSpace($OwnerName) -and
                            [string]::IsNullOrWhiteSpace($OwnerEmail)) {
                            $OwnerResolutionStatus = "ResolvedWithoutProfileDetails"
                        }
                        else {
                            $OwnerResolutionStatus = "Resolved"
                        }
                    }
                    catch {
                        $ErrorMessage = $_.Exception.Message
                        if ($ErrorMessage -match "403|Forbidden|Authorization_RequestDenied|Insufficient privileges") {
                            $OwnerResolutionStatus = "AccessDenied"
                        }
                        else {
                            $OwnerResolutionStatus = "ResolutionFailed"
                        }

                        Write-InventoryError "Could not resolve User owner [$OwnerId] for $ObjectType [$ObjectId]. Status: $OwnerResolutionStatus. $ErrorMessage"
                    }
                }
                else {
                    $OwnerResolutionStatus = "MissingUserReadAllScope"
                }
            }
            elseif ($ODataType -match "microsoft\.graph\.group") {
                $OwnerType = "Group"
                $OwnerResolutionStatus = "GroupDetailsNotResolved"
            }
            elseif ($ODataType -match "microsoft\.graph\.servicePrincipal") {
                $OwnerType = "ServicePrincipal"
                $OwnerResolutionStatus = "ServicePrincipalDetailsNotResolved"
            }
            elseif (-not [string]::IsNullOrWhiteSpace($ODataType)) {
                $OwnerType = $ODataType -replace "^#microsoft\.graph\.", ""
                $OwnerResolutionStatus = "UnsupportedOwnerType"
            }

            if (-not [string]::IsNullOrWhiteSpace($OwnerName)) {
                $OwnerNames += $OwnerName
            }
            if (-not [string]::IsNullOrWhiteSpace($OwnerEmail)) {
                $OwnerEmails += $OwnerEmail
            }

            $OwnerRecords.Add([PSCustomObject]@{
                ObjectType            = $ObjectType
                DirectoryObjectId     = $ObjectId
                ApplicationName       = $DisplayName
                ApplicationId         = $AppId
                OwnerId               = $OwnerId
                OwnerName             = $OwnerName
                OwnerEmail            = $OwnerEmail
                OwnerUPN              = $OwnerUPN
                OwnerType             = $OwnerType
                OwnerResolutionStatus = $OwnerResolutionStatus
            })
        }
    }

    $OwnerNameText = ($OwnerNames | Select-Object -Unique) -join "; "
    $OwnerEmailText = ($OwnerEmails | Select-Object -Unique) -join "; "

    $DirectoryRecord = [PSCustomObject]@{
        ObjectType         = $ObjectType
        DirectoryObjectId  = $ObjectId
        ApplicationName    = $DisplayName
        ApplicationId      = $AppId
        SignInAudience     = $SignInAudience
        OwnerCount         = $OwnerCount
        OwnerLookupStatus  = $OwnerLookupStatus
    }

    if ($ObjectType -eq "Application") {
        $ApplicationRecords.Add($DirectoryRecord)
    }
    else {
        $ServicePrincipalRecords.Add($DirectoryRecord)
    }

    # Read credentials from this directory object and attach its owner metadata.
    $PasswordCredentials = Get-ObjectProperty $DirectoryObject "PasswordCredentials"
    $KeyCredentials = Get-ObjectProperty $DirectoryObject "KeyCredentials"

    foreach ($Credential in @($PasswordCredentials)) {
        if ($null -eq $Credential) { continue }

        $StartDate = Get-ObjectProperty $Credential "StartDateTime"
        $ExpiryDate = Get-ObjectProperty $Credential "EndDateTime"
        $ExpiryDetails = Get-ExpiryDetails -ExpiryDate $ExpiryDate

        $CredentialRecords.Add([PSCustomObject]@{
            ObjectType         = $ObjectType
            DirectoryObjectId  = $ObjectId
            ApplicationName    = $DisplayName
            ApplicationId      = $AppId
            CredentialId       = Get-ObjectProperty $Credential "KeyId"
            CredentialType     = "Secret"
            CredentialName     = Get-ObjectProperty $Credential "DisplayName"
            StartDate          = $StartDate
            ExpiryDate         = $ExpiryDate
            DaysRemaining      = $ExpiryDetails.DaysRemaining
            ExpiryStatus       = $ExpiryDetails.ExpiryStatus
            Owner              = $OwnerNameText
            OwnerEmail         = $OwnerEmailText
            OwnerCount         = $OwnerCount
            OwnerLookupStatus  = $OwnerLookupStatus
        })
    }

    foreach ($Credential in @($KeyCredentials)) {
        if ($null -eq $Credential) { continue }

        $StartDate = Get-ObjectProperty $Credential "StartDateTime"
        $ExpiryDate = Get-ObjectProperty $Credential "EndDateTime"
        $ExpiryDetails = Get-ExpiryDetails -ExpiryDate $ExpiryDate

        $CredentialRecords.Add([PSCustomObject]@{
            ObjectType         = $ObjectType
            DirectoryObjectId  = $ObjectId
            ApplicationName    = $DisplayName
            ApplicationId      = $AppId
            CredentialId       = Get-ObjectProperty $Credential "KeyId"
            CredentialType     = "Certificate"
            CredentialName     = Get-ObjectProperty $Credential "DisplayName"
            StartDate          = $StartDate
            ExpiryDate         = $ExpiryDate
            DaysRemaining      = $ExpiryDetails.DaysRemaining
            ExpiryStatus       = $ExpiryDetails.ExpiryStatus
            Owner              = $OwnerNameText
            OwnerEmail         = $OwnerEmailText
            OwnerCount         = $OwnerCount
            OwnerLookupStatus  = $OwnerLookupStatus
        })
    }
}

# 7. Retrieve application registrations
Write-Host "`nRetrieving application registrations..." -ForegroundColor Cyan

try {
    $Applications = @(
        Get-MgApplication -All `
            -Property "id,appId,displayName,signInAudience,passwordCredentials,keyCredentials" `
            -ErrorAction Stop
    )

    foreach ($Application in $Applications) {
        Add-DirectoryObjectInventory -DirectoryObject $Application -ObjectType "Application"
    }

    Write-Host "Application registrations processed: $($Applications.Count)" -ForegroundColor Green
}
catch {
    Write-InventoryError "Application retrieval failed: $($_.Exception.Message)"
    throw
}

# 8. Retrieve enterprise applications / service principals
Write-Host "`nRetrieving enterprise applications..." -ForegroundColor Cyan

try {
    $ServicePrincipals = @(
        Get-MgServicePrincipal -All `
            -Property "id,appId,displayName,signInAudience,passwordCredentials,keyCredentials" `
            -ErrorAction Stop
    )

    foreach ($ServicePrincipal in $ServicePrincipals) {
        Add-DirectoryObjectInventory -DirectoryObject $ServicePrincipal -ObjectType "ServicePrincipal"
    }

    Write-Host "Enterprise applications processed: $($ServicePrincipals.Count)" -ForegroundColor Green
}
catch {
    Write-InventoryError "Service principal retrieval failed: $($_.Exception.Message)"
    throw
}

# 9. Build combined directory object collection and owner summary
$AllDirectoryRecords = @($ApplicationRecords.ToArray()) + @($ServicePrincipalRecords.ToArray())

$ObjectsWithoutOwners = 0
$ObjectsWithOwnerErrors = 0

if (-not $SkipOwners) {
    $ObjectsWithoutOwners = @(
        $AllDirectoryRecords | Where-Object { $_.OwnerLookupStatus -eq "NoOwners" }
    ).Count

    $ObjectsWithOwnerErrors = @(
        $AllDirectoryRecords | Where-Object { $_.OwnerLookupStatus -eq "Failed" }
    ).Count

    $OwnersWithResolutionErrors = @(
        $OwnerRecords | Where-Object {
            $_.OwnerResolutionStatus -notin @("Resolved", "ResolvedWithoutProfileDetails")
        }
    ).Count
}

# 10. Export CSV and JSON reports
Export-InventoryCsv -Data $ApplicationRecords.ToArray() -Path $ApplicationCsv -Headers @(
    "ObjectType","DirectoryObjectId","ApplicationName","ApplicationId","SignInAudience","OwnerCount","OwnerLookupStatus"
)
Export-InventoryCsv -Data $ServicePrincipalRecords.ToArray() -Path $ServicePrincipalCsv -Headers @(
    "ObjectType","DirectoryObjectId","ApplicationName","ApplicationId","SignInAudience","OwnerCount","OwnerLookupStatus"
)
Export-InventoryCsv -Data $CredentialRecords.ToArray() -Path $CredentialCsv -Headers @(
    "ObjectType","DirectoryObjectId","ApplicationName","ApplicationId","CredentialId","CredentialType","CredentialName","StartDate","ExpiryDate","DaysRemaining","ExpiryStatus","Owner","OwnerEmail","OwnerCount","OwnerLookupStatus"
)

if (-not $SkipOwners) {
    Export-InventoryCsv -Data $OwnerRecords.ToArray() -Path $OwnerCsv -Headers @(
        "ObjectType","DirectoryObjectId","ApplicationName","ApplicationId","OwnerId","OwnerName","OwnerEmail","OwnerUPN","OwnerType","OwnerResolutionStatus"
    )
}

$CredentialRecords.ToArray() |
    ConvertTo-Json -Depth 10 |
    Set-Content -Path $CredentialJson -Encoding UTF8

# 11. Display execution summary
Write-Host "`n============================================" -ForegroundColor Cyan
Write-Host " Microsoft Entra Inventory Summary" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "Tenant ID:                 $TenantId"
Write-Host "Application registrations: $($ApplicationRecords.Count)"
Write-Host "Enterprise applications:   $($ServicePrincipalRecords.Count)"
Write-Host "Total directory objects:   $($AllDirectoryRecords.Count)"
Write-Host "Credentials discovered:    $($CredentialRecords.Count)"

if (-not $SkipOwners) {
    Write-Host "Owner records discovered:  $($OwnerRecords.Count)"
    Write-Host "Objects without owners:    $ObjectsWithoutOwners"
    Write-Host "Owner lookup failures:     $ObjectsWithOwnerErrors"
    Write-Host "Owner resolution issues:   $OwnersWithResolutionErrors"
}
else {
    Write-Host "Owner lookup:              Skipped"
}

Write-Host "============================================" -ForegroundColor Cyan
Write-Host "`nReports generated:" -ForegroundColor Green
Write-Host $ApplicationCsv
Write-Host $ServicePrincipalCsv
Write-Host $CredentialCsv
Write-Host $CredentialJson
if (-not $SkipOwners) { Write-Host $OwnerCsv }

if (Test-Path $ErrorLog) {
    Write-Host "`nSome operations reported errors. Review:" -ForegroundColor Yellow
    Write-Host $ErrorLog
}

Write-Host "`nInventory collection completed." -ForegroundColor Green
