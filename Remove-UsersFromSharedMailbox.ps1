<#
.SYNOPSIS
Removes all entered users from all entered shared mailboxes.

.DESCRIPTION
To remove users from mailboxes, first type out the users,
pressing Enter between each one. You can use their email
or the shortened version
(first.last vs. first.last@domain.ca).

Then move on to shared mailboxes by pressing Enter with
nothing typed. Enter each mailbox one at a time.

The script removes Full Access and Send As permissions.

.INPUTS
None.

.OUTPUTS
None.

.NOTES
Author: Brian Bargholz
Date: 2026-06-18
#>

[CmdletBinding()]
param()

# Print Intro
$help = Get-Help $MyInvocation.MyCommand.Path
Write-Host $help.Synopsis
Write-Host "Ensure you have PIM before using this script." -ForegroundColor Cyan

if ($null -eq (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Write-Output "Installing ExchangeOnlineManagement module..."
    Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force
}

# Connect to Exchange Online
Write-Output "Connecting to Exchange Online..."
Connect-ExchangeOnline -ShowBanner:$false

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

    if ($FoundMailbox.RecipientTypeDetails -ne "SharedMailbox") {
        Write-Output "$MailboxInput exists but is not a shared mailbox."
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

# Confirm Changes
while ($true) {

    Write-Host ""
    Write-Host "Users to remove:" -ForegroundColor Cyan

    $Users | ForEach-Object {
        Write-Host " - $_"
    }

    Write-Host ""
    Write-Host "Target shared mailboxes:" -ForegroundColor Cyan

    $Mailboxes | ForEach-Object {
        Write-Host " - $_"
    }

    Write-Host ""

    $Confirm = Read-Host "Confirm removing these users from these mailboxes? (Y/N)"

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

# Remove Full Access and Send As permissions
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

            try {

                Remove-MailboxPermission `
                    -Identity $Mailbox `
                    -User $User `
                    -AccessRights FullAccess `
                    -Confirm:$false `
                    -WarningAction SilentlyContinue `
                    -ErrorAction Stop | Out-Null

                Write-Host "Removed Full Access for $User on $Mailbox." -ForegroundColor Green
            }
            catch {

                Write-Host "Failed to remove Full Access for $User on $Mailbox." -ForegroundColor Red
                Write-Host $_.Exception.Message -ForegroundColor Yellow
            }
        }
        else {

            Write-Host "$User does not have Full Access on $Mailbox." -ForegroundColor Yellow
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

            try {

                Remove-RecipientPermission `
                    -Identity $Mailbox `
                    -Trustee $User `
                    -AccessRights SendAs `
                    -Confirm:$false `
                    -WarningAction SilentlyContinue `
                    -ErrorAction Stop | Out-Null

                Write-Host "Removed Send As for $User on $Mailbox." -ForegroundColor Green
            }
            catch {

                Write-Host "Failed to remove Send As for $User on $Mailbox." -ForegroundColor Red
                Write-Host $_.Exception.Message -ForegroundColor Yellow
            }
        }
        else {

            Write-Host "$User does not have Send As on $Mailbox." -ForegroundColor Yellow
        }
    }
}

Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue

Write-Host ""
Write-Host "Permission removal complete." -ForegroundColor Green

pause