<#
.SYNOPSIS
Adds all entered users to all entered shared mailboxes.

.DESCRIPTION
To add users to mailboxes, first type out the users,
pressing Enter between each one. You can use their
email or the shortened version
(first.last vs. first.last@domain.ca).

Then move on to shared mailboxes by pressing Enter
with nothing typed. Enter each mailbox one at a time.

The script grants Full Access and Send As permissions
without enabling automapping.

.INPUTS
None.

.OUTPUTS
None.

.NOTES
Author: Brian Bargholz
Date: 2026-06-18
Written by Brian Bargholz
#>

[CmdletBinding()]
param()

# Print Intro
$help = Get-Help $MyInvocation.MyCommand.Path
Write-Host $help.Synopsis
Write-Host "Ensure you have PIM before using this script." -ForegroundColor Cyan

if ($null -eq (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Write-Output "Installing ExchangeOnlineManagement module..."
    Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber
}

# Connect to services
Write-Output "Connecting to Exchange Online..."
Connect-ExchangeOnline -ShowBanner:$false | Out-Null

$Users = @()

# Prompt for users
while ($true) {

    $UserInput = Read-Host "Enter User Emails (press Enter in between)"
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
        $FoundUser = Get-EXORecipient `
            -Identity $UserInput `
            -ErrorAction Stop
    }
    catch {
        Write-Output "User not found: $UserInput"
        continue
    }

    if ($Users -notcontains $FoundUser.PrimarySmtpAddress) {

        Write-Output "Found: $($FoundUser.PrimarySmtpAddress)"
        $Users += $FoundUser.PrimarySmtpAddress
    }
    else {
        Write-Output "Duplicate email ignored: $UserInput"
    }
}

# Prompt for mailboxes
$Mailboxes = @()

while ($true) {

    $MailboxInput = Read-Host "Enter shared mailbox emails (press Enter in between)"
    $MailboxInput = $MailboxInput.Trim()

    if ($MailboxInput -eq "" -and $Mailboxes.Count -ge 1) {
        break
    }
    elseif ($MailboxInput -eq "") {
        Write-Output "At least one mailbox must be entered (Ctrl+C to exit)"
        continue
    }
    elseif ($MailboxInput -notlike "*@*") {
        $MailboxInput += "@domain.ca"
    }

    try {
        $FoundMailbox = Get-EXORecipient `
            -Identity $MailboxInput `
            -ErrorAction Stop
    }
    catch {
        Write-Output "Mailbox not found: $MailboxInput"
        continue
    }

    if ($Mailboxes -notcontains $FoundMailbox.PrimarySmtpAddress) {

        Write-Output "Found: $($FoundMailbox.PrimarySmtpAddress)"
        $Mailboxes += $FoundMailbox.PrimarySmtpAddress
    }
    else {
        Write-Output "Duplicate mailbox ignored: $MailboxInput"
    }
}

# Confirm changes
while ($true) {

    Write-Host ""
    Write-Host "Users to add:" -ForegroundColor Cyan

    $Users | ForEach-Object {
        Write-Host " - $_"
    }

    Write-Host ""
    Write-Host "Target shared mailboxes:" -ForegroundColor Cyan

    $Mailboxes | ForEach-Object {
        Write-Host " - $_"
    }

    Write-Host ""

    $Confirm = Read-Host "Confirm adding these users to these mailboxes? (Y/N)"

    if ($Confirm -match '^[Yy]$') {
        break
    }
    elseif ($Confirm -match '^[Nn]$') {
        Write-Host "Cancelled. No changes made." -ForegroundColor Yellow
        return
    }
    else {
        Write-Output "Please enter Y or N."
        continue
    }
}

# Add Full Access and Send As permissions
foreach ($Mailbox in $Mailboxes) {

    foreach ($User in $Users) {

        Write-Host "Checking permissions for user: $User" -ForegroundColor Cyan

        # Check existing Full Access permissions
        try {

            $FullAccessPermissions = Get-MailboxPermission `
                -Identity $Mailbox `
                -ErrorAction Stop |
                ForEach-Object {
                    [PSCustomObject]@{
                        User         = $_.User.ToString()
                        AccessRights = ($_.AccessRights -join ", ")
                    }
                }
        }
        catch {
            Write-Host "Failed to retrieve Full Access permissions on $Mailbox." -ForegroundColor Red
            Write-Host $_.Exception.Message -ForegroundColor Yellow
            continue
        }

        $FullAccess = $FullAccessPermissions | Where-Object {
            $_.User -like "*$User*" -and
            $_.AccessRights -like "*FullAccess*"
        }

        if ($FullAccess) {

            Write-Host "$User already has Full Access on $Mailbox." -ForegroundColor Yellow
        }
        else {

            try {

                Add-MailboxPermission `
                    -Identity $Mailbox `
                    -User $User `
                    -AccessRights FullAccess `
                    -AutoMapping:$false `
                    -ErrorAction Stop

                Write-Host "Added Full Access for $User on $Mailbox." -ForegroundColor Green
            }
            catch {

                Write-Host "Failed to add Full Access for $User on $Mailbox." -ForegroundColor Red
                Write-Host $_.Exception.Message -ForegroundColor Yellow
            }
        }

        # Check existing Send As permissions
        try {

            $SendAsPermissions = Get-RecipientPermission `
                -Identity $Mailbox `
                -ErrorAction Stop |
                ForEach-Object {
                    [PSCustomObject]@{
                        Trustee      = $_.Trustee.ToString()
                        AccessRights = ($_.AccessRights -join ", ")
                    }
                }
        }
        catch {
            Write-Host "Failed to retrieve Send As permissions on $Mailbox." -ForegroundColor Red
            Write-Host $_.Exception.Message -ForegroundColor Yellow
            continue
        }

        $SendAs = $SendAsPermissions | Where-Object {
            $_.Trustee -like "*$User*" -and
            $_.AccessRights -like "*SendAs*"
        }

        if ($SendAs) {

            Write-Host "$User already has Send As on $Mailbox." -ForegroundColor Yellow
        }
        else {

            try {

                Add-RecipientPermission `
                    -Identity $Mailbox `
                    -Trustee $User `
                    -AccessRights SendAs `
                    -Confirm:$false `
                    -ErrorAction Stop

                Write-Host "Added Send As for $User on $Mailbox." -ForegroundColor Green
            }
            catch {

                Write-Host "Failed to add Send As for $User on $Mailbox." -ForegroundColor Red
                Write-Host $_.Exception.Message -ForegroundColor Yellow
            }
        }
    }
}

Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue

Write-Host ""
Write-Host "Permission assignment complete." -ForegroundColor Green

pause