<#
.SYNOPSIS
Exports available Microsoft 365 licence counts to a CSV file.

.DESCRIPTION
Connects to Microsoft Graph and retrieves all
subscribed licence SKUs within the tenant.

Selected licences are excluded from reporting.
The remaining licence counts are displayed in
the console and exported to a timestamped CSV
file under the ScriptOutput folder for reporting
and auditing purposes.

.INPUTS
None.

.OUTPUTS
CSV file in .\ScriptOutput folder

.NOTES
Author: Brian Bargholz
Date: 2026-06-30
#>

[CmdletBinding()]
param()

# Ensure the script is running in PowerShell 7
if ($PSVersionTable.PSEdition -eq 'Desktop') {

    $Pwsh = Get-Command pwsh -ErrorAction SilentlyContinue

    if (-not $Pwsh) {
        throw "PowerShell 7 is not installed. Please install PowerShell 7 and rerun this script."
    }

    Write-Host "PowerShell $($PSVersionTable.PSEdition) detected. Restarting script in PowerShell 7..." -ForegroundColor Yellow

    & pwsh `
        -NoProfile `
        -ExecutionPolicy Bypass `
        -File $PSCommandPath

    exit
}

# Print Intro
$help = Get-Help $MyInvocation.MyCommand.Path
Write-Host $help.Synopsis
Write-Host "Ensure you have PIM before using this script." -ForegroundColor Cyan

# Check and install modules if not present
if ($null -eq (Get-Module -ListAvailable -Name Microsoft.Graph)) {
    Write-Output "Installing Microsoft.Graph module..."
    Install-Module Microsoft.Graph -Scope CurrentUser -Force
}

# Create output folder if required
$OutputFolder = ".\ScriptOutput"

if (-not (Test-Path $OutputFolder)) {
    New-Item -Path $OutputFolder -ItemType Directory | Out-Null
}

# Connect to Microsoft Graph
try {
    Connect-MgGraph -NoWelcome -ErrorAction Stop
}
catch {
    Write-Error "Failed to connect to Microsoft Graph: $($_.Exception.Message)"
    Read-Host "Press Enter to close"
    return
}

$ExcludedLicenses = @(
    'Microsoft_Intune_Advanced_Analytics'
    'MCOPSTN2'
    'VIRTUAL_AGENT_USL'
    'POWER_BI_PRO'
    'Microsoft_Teams_Rooms_Pro'
    'PBI_PREMIUM_PER_USER_ADDON'
    'Power_Virtual_Agents'
    'TVM_Premium_Add_on'
    'MCOCAP'
    'FLOW_BUSINESS_PROCESS'
    'POWERAUTOMATE_ATTENDED_RPA'
    'WINDOWS_STORE'
    'PHONESYSTEM_VIRTUALUSER'
    'POWERAPPS_PER_APP_NEW'
    'FLOW_FREE'
    'POWERAPPS_DEV'
    'CCIBOTS_PRIVPREV_VIRAL'
    'POWERAPPS_VIRAL'
    'Power_Pages_vTrial_for_Makers'
    'SPZA_IW'
    'Dynamics_365_Customer_Service_Enterprise_viral_trial'
    'STREAM'
    'MCOPSTNC'
    'PROJECTESSENTIALS'
    'MCOPSTN_5'
    'POWER_BI_STANDARD'
)

try {
    $Results = Get-MgSubscribedSku -ErrorAction Stop | ForEach-Object {
        [PSCustomObject]@{
            SkuPartNumber = $_.SkuPartNumber
            SkuId         = $_.SkuId
            Total         = $_.PrepaidUnits.Enabled
            Consumed      = $_.ConsumedUnits
            Available     = $_.PrepaidUnits.Enabled - $_.ConsumedUnits
        }
    }
}
catch {
    Write-Error "Failed to retrieve licences: $($_.Exception.Message)"
    Read-Host "Press Enter to close"
    return
}

$FilteredResults = $Results |
    Where-Object {
        $_.SkuPartNumber -notin $ExcludedLicenses
    } |
    Sort-Object Available

if (-not $FilteredResults) {
    Write-Output "No licence information found."
    Read-Host "Press Enter to close"
    return
}

# Display Results
$FilteredResults | Format-Table SkuPartNumber, Total, Consumed, Available -AutoSize

# Generate Output File
$Timestamp = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
$OutputFile = ".\ScriptOutput\Licences-$Timestamp.csv"

# Export Results
try {
    $FilteredResults |
        Export-Csv `
            -Path $OutputFile `
            -NoTypeInformation
}
catch {
    Write-Error "Failed to export results: $($_.Exception.Message)"
    Read-Host "Press Enter to close"
    return
}

Write-Host ""
Write-Host "Report saved to:" -ForegroundColor Green
Write-Host $OutputFile

Read-Host "Press Enter to close"