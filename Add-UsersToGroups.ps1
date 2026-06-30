<#
.SYNOPSIS
Adds all entered users to all entered Entra ID groups.

.DESCRIPTION
To add users to groups, first enter one user
per line. Users can be entered using either
their email address or username format
(first.last).

When finished entering users, press Enter with
nothing typed to move on to entering groups.

Groups must be Azure / Entra ID groups and
cannot be synchronized on-premises groups.

.INPUTS
None.

.OUTPUTS
None.

.NOTES
Author: Brian Bargholz
Date: 2026-06-17
#>

[CmdletBinding()]
param()

# Print Intro
$help = Get-Help $MyInvocation.MyCommand.Path
Write-Host $help.Synopsis
Write-Host "Ensure you have PIM before using this script." -ForegroundColor Cyan

# Check and install modules if not present
if ($null -eq (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
    Write-Output "Installing Microsoft.Graph.Users module..."
    Install-Module Microsoft.Graph.Users -Scope CurrentUser -Force
}

if ($null -eq (Get-Module -ListAvailable -Name Microsoft.Graph.Groups)) {
    Write-Output "Installing Microsoft.Graph.Groups module..."
    Install-Module Microsoft.Graph.Groups -Scope CurrentUser -Force
}

# Connect
Write-Output "Connecting to Microsoft Graph..."
Connect-MgGraph -Scopes "Group.ReadWrite.All","User.Read.All" -NoWelcome

# User ID and Group ID Arrays
$Users = @()
$Groups = @()

Write-Output "Enter emails one at a time. Press Enter with nothing typed to continue."

# Input Users
while ($true) {

    $UserInput = Read-Host "Enter an email"
    $UserInput = $UserInput.Trim()

    if ($UserInput -eq "" -and $Users.Count -ge 1) {
        break
    }
    elseif ($UserInput -eq "") {
        Write-Output "At least one email must be entered (Ctrl+C to exit)"
        continue
    }
    elseif ($UserInput -notlike "*@*") {
        $UserInput += "@domain.ca"
    }

    try {
        $FoundUser = Get-MgUser -Filter "userPrincipalName eq '$UserInput'" -ErrorAction Stop
    }
    catch {
        Write-Error "Failed to lookup user: $($_.Exception.Message)"
        continue
    }

    if ($FoundUser) {

        if ($Users -notcontains $FoundUser.Id) {
            Write-Output "Found: $($FoundUser.DisplayName)"
            $Users += $FoundUser.Id
        }
        else {
            Write-Output "Duplicate email ignored: $UserInput"
        }
    }
    else {
        Write-Output "User not found: $UserInput"
    }
}

Write-Output "Enter groups one at a time. Press Enter with nothing typed to continue."

# Input Groups
while ($true) {

    $GroupInput = Read-Host "Enter a group"
    $GroupInput = $GroupInput.Trim()

    if ($GroupInput -eq "" -and $Groups.Count -ge 1) {
        break
    }
    elseif ($GroupInput -eq "") {
        Write-Output "At least one group must be entered (Ctrl+C to exit)"
        continue
    }

    try {
        $FoundGroup = Get-MgGroup -Filter "displayName eq '$GroupInput'" -ErrorAction Stop
    }
    catch {
        Write-Error "Failed to lookup group: $($_.Exception.Message)"
        continue
    }

    if ($FoundGroup) {

        if ($FoundGroup.OnPremisesSyncEnabled) {
            Write-Output "On-prem group $($FoundGroup.DisplayName) skipped"
            continue
        }

        if ($Groups -notcontains $FoundGroup.Id) {
            Write-Output "Found: $($FoundGroup.DisplayName)"
            $Groups += $FoundGroup.Id
        }
        else {
            Write-Output "Duplicate group ignored: $GroupInput"
        }
    }
    else {
        Write-Output "Group not found: $GroupInput"
    }
}

# Display users and groups to confirm
while ($true) {

    $UserNames = @()
    $GroupNames = @()

    try {

        foreach ($UserID in $Users) {
            $UserNames += (Get-MgUser -UserId $UserID -ErrorAction Stop).DisplayName
        }

        foreach ($GroupID in $Groups) {
            $GroupNames += (Get-MgGroup -GroupId $GroupID -ErrorAction Stop).DisplayName
        }
    }
    catch {
        Write-Error "Failed to build confirmation list: $($_.Exception.Message)"
        return
    }

    $Confirm = Read-Host (
        "Confirm adding " +
        ($UserNames -join ", ") +
        " to " +
        ($GroupNames -join ", ") +
        "? (Y/N)"
    )

    if ($Confirm -match '^[Yy]$') {
        break
    }
    elseif ($Confirm -match '^[Nn]$') {
        return
    }
}

# Add users to groups
foreach ($UserID in $Users) {

    foreach ($GroupID in $Groups) {

        try {

            $User = (Get-MgUser -UserId $UserID -ErrorAction Stop).DisplayName
            $Group = (Get-MgGroup -GroupId $GroupID -ErrorAction Stop).DisplayName

            New-MgGroupMember `
                -GroupId $GroupID `
                -DirectoryObjectId $UserID `
                -ErrorAction Stop

            Write-Host "Added user $User to group $Group" -ForegroundColor Green
        }
        catch {

            $ErrorMessage = $_.Exception.Message

            if ($ErrorMessage -match "already exist") {
                Write-Host "$User is already in $Group" -ForegroundColor Yellow
            }
            else {
                Write-Host "Unexpected error for user $User in $Group" -ForegroundColor Red
                Write-Host $ErrorMessage -ForegroundColor Red
            }

            continue
        }
    }
}

pause