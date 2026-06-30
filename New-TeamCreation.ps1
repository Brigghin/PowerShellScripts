<#
.SYNOPSIS
This script creates a new team in M365 and sets sensitivity lables

.DESCRIPTION
The script first prompts for the type of team (restricted to the 
current corporate team types) and then based on if its a project
team or another team, will ask for the additional required details
before moving on to requesting the owners.

When adding owners, type one owners email in at a time and press
enter inbetween, then with nothing typed press enter to continue. 
You are also able to type just the username (first.last) at
this stage. After this step the script then created the team
setting all nessicary settings including hiding the 
team email from the GAL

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

# Ensure the script is running in PowerShell 7
if ($PSVersionTable.PSEdition -eq 'Desktop') {

    # Check if PowerShell 7 (pwsh) is installed
    $Pwsh = Get-Command pwsh -ErrorAction SilentlyContinue

    if (-not $Pwsh) {
        throw "PowerShell 7 is not installed. Please install PowerShell 7 and rerun this script."
    }

    Write-Host "PowerShell $PSVersionTable.PSEdition detected. Restarting script in PowerShell 7..." -ForegroundColor Yellow

    # Relaunch the current script in PowerShell 7
    & pwsh `
        -NoProfile `
        -ExecutionPolicy Bypass `
        -File $PSCommandPath

    # Exit the Windows PowerShell session
    exit
}

# Print Intro
$help = Get-Help $MyInvocation.MyCommand.Path
Write-Host $help.Synopsis
Write-Host "Ensure you have PIM before using this script." -ForegroundColor Cyan

# Check and install MicrosoftTeams module if not present
if ($null -eq (Get-Module -ListAvailable -Name MicrosoftTeams)) {
    Write-Output "Installing MicrosoftTeams module..."
    Install-Module MicrosoftTeams -Scope CurrentUser -Force
}
if ($null -eq (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Write-Output "Installing ExchangeOnlineManagement module..."
    Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force
}
if ($null -eq (Get-Module -ListAvailable -Name PnP.powershell)) {
    Write-Output "Installing PnP.PowerShell module..."
    Install-Module PnP.PowerShell -Scope CurrentUser -Force
}

# Connect to services
Write-Output "Connecting to Exchange Online..."
Connect-ExchangeOnline -ShowBanner:$false | Out-Null

Write-Output "Connecting to Microsoft Teams..."
Connect-MicrosoftTeams | Out-Null

Write-Output "Connecting to IPPSSession..."
Connect-IPPSSession | Out-Null

while ($true) {
    #Prompt for team type
    $Teams = "Project","Committee","Social","Unit","Branch","Division","NonPPMO", "Process"
    $TeamType = Read-Host "Enter Team Type ($($Teams -join ", "))"

    # Generate naming based on type
    if ($TeamType -eq "Project") {
        while ($true) {
            $ProjectNumber = Read-Host "Enter Project Number"
            if ($ProjectNumber) {
                break
            } else {
                write-host "Please enter a valid project number"
                continue
            }
        }
        $DisplayName = "$ProjectNumber (Project)"
        $MailNickName = "Team.Project$ProjectNumber"
        $Description = " "   # PPMO sets this later
        break

    } #Check to see if one of the other team types was entered
    elseif ($TeamType -in $Teams){
        $BaseName = Read-Host "Enter Team Name"
        $Acronym = Read-Host "Enter Email Acronym"
        switch ($TeamType) {
                "Committee" {
                    $DisplayName = "$BaseName (Committee)"
                    $MailNickName = "Team.$Acronym`Committee"
                }
                "Social" {
                    $DisplayName = "$BaseName (Social)"
                    $MailNickName = "Team.$Acronym`Social"
                }
                "Unit" {
                    $DisplayName = "$BaseName (Unit)"
                    $MailNickName = "Team.$Acronym`Unit"
                }
                "Branch" {
                    $DisplayName = "$BaseName (Branch)"
                    $MailNickName = "Team.$Acronym`Branch"
                }
                "Division" {
                    $DisplayName = "$BaseName (Division)"
                    $MailNickName = "Team.$Acronym`Division"
                }
                "NonPPMO" {
                    $DisplayName = "$BaseName (Non PPMO Project)"
                    $MailNickName = "Team.$Acronym`NonPPMO"
                }
                "Process" {
                    $DisplayName = "$BaseName (Process)"
                    $MailNickName = "Team.$Acronym`Process"
                }
        }
        $Description = "$TeamType Team - $BaseName"
        break
    } else {
        Write-Host "Please enter a valid team type"
        continue
    }
}

$owners = @()
# Prompt for owners
while ($true) {
    $input = Read-Host "Enter Owner Emails (press enter in between)"
    $input = $input.Trim()

    if ($input -eq "" -and $owners.Count -ge 1) {
        break
    }
    elseif ($input -eq "") {
        Write-Output "At least one email must be entered (Ctrl+C to exit)"
        continue
    }
    #enables typing in names like "first.last"
    elseif ($input -notlike "*@*") {
        $input += "@domain.ca"
    }

    #Checks to make sure user exists
    $foundUser = $(Get-EXORecipient -Identity $input -ErrorAction SilentlyContinue)


    if ($foundUser) {
        if ($Owners -notcontains $foundUser.PrimarySmtpAddress) {
            #Prints out the user display name instead of the ID
            Write-Output "Found: $($foundUser.PrimarySmtpAddress)"
            #Adds ID to array 
            $Owners += $foundUser.PrimarySmtpAddress
        }
        else {
            Write-Output "Duplicate email ignored: $input"
        }
    }
    else {
        Write-Output "User not found: $input"
    }
}
 
#Sensitiviy lables and their IDs
$Sensitivitylables = @{
    "ProtectedA" = "874c84e5-db08-4981-b25d-487f39d575ac"
    "ProtectedB" = "cbe4d081-bf53-451f-9fbe-6360e08fc4b6"
    "ProtectedC" = "ea446607-e00b-4ee3-9387-f4a2eac22a70"
    "Public" = "98f3535c-f67b-4617-9160-44e156b9b87b" 
    "None" = "0"
}

 while ($true){
     $Sensitivityentry = Read-Host "Enter sensitivity level ($($Sensitivitylables.Keys -join ", "))"
     # Generate naming based on type
     if ($Sensitivityentry -in $Sensitivitylables.Keys) {
        $SensitivitylabelID = $Sensitivitylables[$Sensitivityentry]
        break
    } else {
        Write-Host "Please enter a valid sensitivity level"
        continue
    }
}



$PrimaryOwner = $Owners[0]

#Output summary
Write-Host "`nCreating Team with:"
Write-Host "Display Name: $DisplayName"
Write-Host "Mail Nick Name: $MailNickName"
Write-Host "Owner(s): $($Owners -join ", ")"
Write-Host "Sensitivity Level: $Sensitivityentry"
Write-Host "`nPlease Wait"

# Create Team
try {
    $team = New-Team `
        -DisplayName $DisplayName `
        -Visibility Private `
        -MailNickName $MailNickName `
        -Owner $PrimaryOwner `
        -Description $Description `
        -WarningAction SilentlyContinue `
        -ErrorAction Stop 
    do {
        Start-Sleep -Seconds 5
        $check = Get-Team -GroupId $team.GroupId -ErrorAction SilentlyContinue
    } until ($check)
    Set-Team `
    -GroupId $team.GroupId `
    -AllowGuestDeleteChannels $false `
    -AllowCreateUpdateChannels $false `
    -AllowDeleteChannels $false `
    -AllowAddRemoveApps $false `
    -AllowCreateUpdateRemoveTabs $false `
    -AllowCreateUpdateRemoveConnectors $false `
    -AllowCreatePrivateChannels $false `
    -AllowUserEditMessages $true `
    -AllowUserDeleteMessages $false `
    -AllowOwnerDeleteMessages $true `
    -AllowTeamMentions $true `
    -AllowChannelMentions $true `
    -ErrorAction Stop `
    -WarningAction SilentlyContinue | Out-Null
    # Add additional owners
    if ($Owners.Count -gt 1) {
        foreach ($owner in $Owners[1..($Owners.Count-1)]) {
            Add-TeamUser -GroupId $team.GroupId -User $owner -Role Owner
        }
    }
    # Hide from Outlook

    Set-UnifiedGroup -Identity $team.GroupId `
        -HiddenFromExchangeClientsEnabled:$true 

    Write-Host "Team created successfully." -ForegroundColor Green
    Write-Host "GroupId: $($team.GroupId)"

    if ($Sensitivityentry -ne "None") {
        Write-Host "Now setting sensitivity label..."
        Write-Host "URL: https://domain.sharepoint.com/sites/$MailNickName"

        #Section to set sensitivty label.

        Write-Output "Connecting to PnPOnline..."
        Connect-PnPOnline `
            -Url "https://domain.sharepoint.com/sites/$MailNickName" `
            -Interactive `
            -ClientID 33c1664f-63ec-4b33-9e29-aa2dab264887

        Set-PnPList `
            -Identity "Documents" `
            -DefaultSensitivityLabelForLibrary $SensitivitylabelID
        Write-Output "Label set successfully" -ForegroundColor Green
    }  
} catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
}
pause