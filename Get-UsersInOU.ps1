<#
.SYNOPSIS
Gets users from an Active Directory OU and saves them to a CSV file.

.DESCRIPTION
Prompts for an Active Directory Organizational Unit
path and retrieves all users contained within that OU.

The UserPrincipalName of each user is collected and
exported to a CSV file for reporting purposes.

The output location can be specified using the
-Path parameter. If no path is supplied, the file
will be created in the same folder as the script.

.INPUTS
OU path entered by the user.

.OUTPUTS
CSV file containing UserPrincipalNames.

.PARAMETER Path
Specifies where the Users.csv file should be saved.

.NOTES
Author: Brian Bargholz
Date: 2026-06-17
#>

[CmdletBinding()]
param(
    [string]$Path
)

# Print Intro
$help = Get-Help $MyInvocation.MyCommand.Path
Write-Host $help.Synopsis
Write-Host "Ensure you have PIM before using this script." -ForegroundColor Cyan

# Verify ActiveDirectory module exists
if ($null -eq (Get-Module -ListAvailable -Name ActiveDirectory)) {
    Write-Error "The ActiveDirectory module is not installed."
    Read-Host "Press Enter to close"
    return
}

Import-Module ActiveDirectory

# Default Path
if (-not $Path) {
    $Path = Join-Path $PSScriptRoot "Users.csv"
}
else {
    $Path = Join-Path $Path "Users.csv"
}

Write-Host "This script takes an OU path in AD and exports User Principal Names."
Write-Host "Please enter the OU Path of the users. Do not include the domain DN." -ForegroundColor Yellow
Write-Host "Example: Users/Victoria" -ForegroundColor Cyan

# Get domain DN
try {
    $DomainDN = (Get-ADDomain).DistinguishedName
}
catch {
    Write-Error "Failed to retrieve Active Directory domain information."
    Read-Host "Press Enter to close"
    return
}

# Validate OU
while ($true) {

    $OUPath = Read-Host "Enter OU Path"
    $OUPath = $OUPath.Trim()

    if ([string]::IsNullOrWhiteSpace($OUPath)) {
        Write-Output "Please enter an OU path."
        continue
    }

    # Enables input like Users/Victoria
    if ($OUPath -match '[\\/]') {
        $Parts = $OUPath -split "[/\\]"
        $ReversedParts = [System.Collections.ArrayList]$Parts
        [void]$ReversedParts.Reverse()

        $OUPath = ($ReversedParts | ForEach-Object {
            "OU=$_"
        }) -join ","
    }
    elseif ($OUPath -notlike 'OU=*') {
        $OUPath = "OU=$OUPath"
    }

    $FullDN = "$OUPath,$DomainDN"

    try {
        $null = Get-ADOrganizationalUnit `
            -Identity $FullDN `
            -ErrorAction Stop

        break
    }
    catch {
        Write-Output "Invalid OU path: $FullDN"
        continue
    }
}

# Retrieve users
try {
    $Users = Get-ADUser `
        -SearchBase $FullDN `
        -Filter * `
        -Properties UserPrincipalName |
        Select-Object UserPrincipalName
}
catch {
    Write-Error "Failed to retrieve users: $($_.Exception.Message)"
    Read-Host "Press Enter to close"
    return
}

if (-not $Users) {
    Write-Output "No users found in the specified OU."
    Read-Host "Press Enter to close"
    return
}

# Display Results
$Users | Format-Table -AutoSize

# Export Results
try {
    $Users | Export-Csv `
        -Path $Path `
        -NoTypeInformation
}
catch {
    Write-Error "Failed to export results: $($_.Exception.Message)"
    Read-Host "Press Enter to close"
    return
}

Write-Host ""
Write-Host "Report saved to:" -ForegroundColor Green
Write-Host $Path

