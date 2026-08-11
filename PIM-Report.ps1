#region Configuration
# Azure AD Microsoft Graph connection details
$clientId = '<your-client-id>'
$thumbprint = '<your-thumbprint>'
$TenantId = '<your-tenant-id>'

# Azure Automation variable name for the email SPN secret
$AutomationVar_EmailSecret = '<automation-variable-name-for-email-secret>'

# App (client) ID used for token-based email sending
$EmailClientId = '<email-spn-application-id>'

# Report output settings
$ReportOutputDirectory = 'C:\Temp'
$ReportFilePrefix = 'PIM-Report'

# Sender email address (must have Graph send-mail permission)
$FromAddress = '<sender@yourdomain.com>'

# Report recipient email addresses
$ToAddress1 = '<recipient1@yourdomain.com>'
$ToAddress2 = '<recipient2@yourdomain.com>'
$ToAddress3 = '<recipient3@yourdomain.com>'

Connect-MgGraph `
    -ClientId $clientId `
    -TenantId $TenantId `
    -CertificateThumbprint $thumbprint

# File setup
$date = Get-Date -Format "MMMM-dd-yyyy_HH-mm-ss"
$FileName = "$ReportFilePrefix-$date.xlsx"
$FilePath = Join-Path $ReportOutputDirectory $FileName
#endregion

#Recursive function to get the users in nested groups
function Get-GroupUsersForReport {
    param(
        [string]$GroupId,
        [string]$PIMGroupName,
        [string]$AssignmentType
    )

    $Results = @()

    # Check for eligible members of a PIM-enabled group
    $EligibleGroupMembers = Get-MgIdentityGovernancePrivilegedAccessGroupEligibilitySchedule `
        -Filter "groupId eq '$GroupId'" `
        -All `
        -ErrorAction SilentlyContinue |
        Where-Object { $_.AccessId -eq "member" }

    #If there is an eligible group with members then find members
    if ($EligibleGroupMembers.Count -gt 0) {

        foreach ($EligibleMember in $EligibleGroupMembers) {

            $PrincipalId = $EligibleMember.PrincipalId

            if ($User = Get-MgUser -UserId $PrincipalId -ErrorAction SilentlyContinue) {

                $Results += [PSCustomObject]@{
                    "User Account"    = $User.UserPrincipalName
                    "Group Name"      = $PIMGroupName
                    "Assignment Type" = $AssignmentType
                }
            }
            #If there are groups in the eligible groups, recurse to find the members
            elseif ($NestedGroup = Get-MgGroup -GroupId $PrincipalId -ErrorAction SilentlyContinue) {

                $Results += Get-GroupUsersForReport `
                    -GroupId $NestedGroup.Id `
                    -PIMGroupName $PIMGroupName `
                    -AssignmentType $AssignmentType
            }
            #Find any service principals
            elseif ($ServicePrincipal = Get-MgServicePrincipal -ServicePrincipalId $PrincipalId -ErrorAction SilentlyContinue) {

                $Results += [PSCustomObject]@{
                    "User Account"    = $ServicePrincipal.DisplayName
                    "Group Name"      = $PIMGroupName
                    "Assignment Type" = $AssignmentType
                }
            }
            else {
                #Fallback in case an object exists that is outside a user, group, or service principal
                $Results += [PSCustomObject]@{
                    "User Account"    = $PrincipalId
                    "Group Name"      = $PIMGroupName
                    "Assignment Type" = $AssignmentType
                }
            }
        }
    }
    else {

        # Find regular Entra groups
        $Members = Get-MgGroupMember -GroupId $GroupId -All -ErrorAction SilentlyContinue

        foreach ($Member in $Members) {

            if ($User = Get-MgUser -UserId $Member.Id -ErrorAction SilentlyContinue) {

                $Results += [PSCustomObject]@{
                    "User Account"    = $User.UserPrincipalName
                    "Group Name"      = $PIMGroupName
                    "Assignment Type" = $AssignmentType
                }
            }
            #If groups in regular groups, recurse to find the members
            elseif ($NestedGroup = Get-MgGroup -GroupId $Member.Id -ErrorAction SilentlyContinue) {

                $Results += Get-GroupUsersForReport `
                    -GroupId $NestedGroup.Id `
                    -PIMGroupName $PIMGroupName `
                    -AssignmentType $AssignmentType
            }
            #Check for service principals
            elseif ($ServicePrincipal = Get-MgServicePrincipal -ServicePrincipalId $Member.Id -ErrorAction SilentlyContinue) {

                $Results += [PSCustomObject]@{
                    "User Account"    = $ServicePrincipal.DisplayName
                    "Group Name"      = $PIMGroupName
                    "Assignment Type" = $AssignmentType
                }
            }
            else {
                #Fallback in case an object exists that is outside a user, group, or service principal
                $Results += [PSCustomObject]@{
                    "User Account"    = $Member.Id
                    "Group Name"      = $PIMGroupName
                    "Assignment Type" = $AssignmentType
                }
            }
        }
    }

    return $Results
}

function Get-SafeExcelWorksheetName {
    param(
        [string]$Name,
        [hashtable]$UsedNames
    )

    $WorksheetName = $Name -replace '[\\\/\?\*\[\]:]', '-'

    if ($WorksheetName.Length -gt 31) {
        $WorksheetName = $WorksheetName.Substring(0,31)
    }

    if (-not $WorksheetName) {
        $WorksheetName = "Enterprise App"
    }

    $OriginalName = $WorksheetName
    $Counter = 1

    while ($UsedNames.ContainsKey($WorksheetName)) {

        $Suffix = "-$Counter"
        $MaxBaseLength = 31 - $Suffix.Length

        if ($OriginalName.Length -gt $MaxBaseLength) {
            $WorksheetName = $OriginalName.Substring(0,$MaxBaseLength) + $Suffix
        }
        else {
            $WorksheetName = $OriginalName + $Suffix
        }

        $Counter++
    }

    $UsedNames[$WorksheetName] = $true

    return $WorksheetName
}

function Resolve-PIMPrincipalForReport {
    param(
        [string]$PrincipalId
    )

    if ($User = Get-MgUser -UserId $PrincipalId -ErrorAction SilentlyContinue) {

        return New-Object PSObject -Property @{
            "User Account" = $User.UserPrincipalName
            "Display Name" = $User.DisplayName
            "Object Type"  = "User"
        }
    }

    elseif ($Group = Get-MgGroup -GroupId $PrincipalId -ErrorAction SilentlyContinue) {

        return New-Object PSObject -Property @{
            "User Account" = $Group.DisplayName
            "Display Name" = $Group.DisplayName
            "Object Type"  = "Group"
        }
    }

    elseif ($ServicePrincipal = Get-MgServicePrincipal -ServicePrincipalId $PrincipalId -ErrorAction SilentlyContinue) {

        return New-Object PSObject -Property @{
            "User Account" = $ServicePrincipal.DisplayName
            "Display Name" = $ServicePrincipal.DisplayName
            "Object Type"  = "Service Principal"
        }
    }

    else {

        return New-Object PSObject -Property @{
            "User Account" = $PrincipalId
            "Display Name" = $PrincipalId
            "Object Type"  = "Unknown"
        }
    }
}

function Get-AppRoleDisplayName {
    param(
        $EnterpriseApp,
        $AppRoleId
    )

    $RoleName = "Default Access"

    if ($AppRoleId -and $AppRoleId -ne "00000000-0000-0000-0000-000000000000") {

        $MatchedRole = $EnterpriseApp.AppRoles |
            Where-Object {
                $_.Id -eq $AppRoleId
            } |
            Select-Object -First 1

        if ($MatchedRole) {
            $RoleName = $MatchedRole.DisplayName
        }
        else {
            $RoleName = $AppRoleId
        }
    }

    return $RoleName
}

#Find all active assignments
$ActiveAssignments = Get-MgRoleManagementDirectoryRoleAssignment -All

#Find all Eligible assignments
$EligibleAssignments = Get-MgRoleManagementDirectoryRoleEligibilitySchedule -All

#Get all PIM roles
$RoleDefinitions = Get-MgRoleManagementDirectoryRoleDefinition -All

# Get a total list of the active and eligible assignments
$UsedRoleIds = @(
    $ActiveAssignments.RoleDefinitionId
    $EligibleAssignments.RoleDefinitionId
) |
Where-Object { $_ } |
Sort-Object -Unique

#Compares the entire list of roles to the list of active and eligible assignments
#to find the list of roles with active/ eligible assignments
$Roles = $RoleDefinitions |
    Where-Object { $_.Id -in $UsedRoleIds }


foreach ($Role in $Roles) {
    $RoleResults = @()

    # Active role assignments

    #Finding the active assignments for the specific role
    $RoleActiveAssignments = $ActiveAssignments |
        Where-Object { $_.RoleDefinitionId -eq $Role.Id }

    foreach ($Assignment in $RoleActiveAssignments) {

        $PrincipalId = $Assignment.PrincipalId

        #If the assignment belongs to a user
        if ($User = Get-MgUser -UserId $PrincipalId -ErrorAction SilentlyContinue) {

            $RoleResults += [PSCustomObject]@{
                "User Account"    = $User.UserPrincipalName
                "Group Name"      = ""
                "Assignment Type" = "Active"
            }
        }
        #If the assignment belongs to a group, recurse
        elseif ($Group = Get-MgGroup -GroupId $PrincipalId -ErrorAction SilentlyContinue) {

            $RoleResults += Get-GroupUsersForReport `
                -GroupId $Group.Id `
                -PIMGroupName $Group.DisplayName `
                -AssignmentType "Active"
        }
        #If the assignment belongs to a service principal
        elseif ($ServicePrincipal = Get-MgServicePrincipal -ServicePrincipalId $PrincipalId -ErrorAction SilentlyContinue) {

            $RoleResults += [PSCustomObject]@{
                "User Account"    = $ServicePrincipal.DisplayName
                "Group Name"      = ""
                "Assignment Type" = "Active"
            }
        }
        else {

            $RoleResults += [PSCustomObject]@{
                "User Account"    = $PrincipalId
                "Group Name"      = ""
                "Assignment Type" = "Active"
            }
        }
    }

    # Eligible role assignments    

    #Finding the eligible assignments for the specific role
    $RoleEligibleAssignments = $EligibleAssignments |
        Where-Object { $_.RoleDefinitionId -eq $Role.Id }

    foreach ($Assignment in $RoleEligibleAssignments) {

        $PrincipalId = $Assignment.PrincipalId

        #If the assignment belongs to a user
        if ($User = Get-MgUser -UserId $PrincipalId -ErrorAction SilentlyContinue) {

            $RoleResults += [PSCustomObject]@{
                "User Account"    = $User.UserPrincipalName
                "Group Name"      = ""
                "Assignment Type" = "Eligible"
            }
        }
        #If the assignment belongs to a group, recurse
        elseif ($Group = Get-MgGroup -GroupId $PrincipalId -ErrorAction SilentlyContinue) {

            $RoleResults += Get-GroupUsersForReport `
                -GroupId $Group.Id `
                -PIMGroupName $Group.DisplayName `
                -AssignmentType "Eligible"
        }
        #If the assignment belongs to a service principal
        elseif ($ServicePrincipal = Get-MgServicePrincipal -ServicePrincipalId $PrincipalId -ErrorAction SilentlyContinue) {

            $RoleResults += [PSCustomObject]@{
                "User Account"    = $ServicePrincipal.DisplayName
                "Group Name"      = ""
                "Assignment Type" = "Eligible"
            }
        }
        else {
            $RoleResults += [PSCustomObject]@{
                "User Account"    = $PrincipalId
                "Group Name"      = ""
                "Assignment Type" = "Eligible"
            }
        }
    }

    Write-Host ($Role.DisplayName)

    if ($RoleResults.Count -gt 0) {
        Write-Host ($Role.DisplayName)

        # Find users who are eligible through a PIM group
        $EligibleViaPIMGroupUsers = $RoleResults |
        Where-Object {
            $_."Assignment Type" -eq "Eligible" -and
            $_."Group Name" -ne ""
        } |
        Select-Object -ExpandProperty "User Account" -Unique

        # Remove direct Active assignments where the user also exists as Eligible via a PIM group
        $RoleResults = $RoleResults |
        Where-Object {
            -not (
                $_."Assignment Type" -eq "Active" -and
                $_."Group Name" -eq "" -and
                $EligibleViaPIMGroupUsers -contains $_."User Account"
            )
        }

        # Excel worksheet names cannot contain these characters: \ / ? * [ ] :
        $WorksheetName = $Role.DisplayName -replace '[\\\/\?\*\[\]:]', '-'

        # Excel worksheet names have a max length of 31 characters
        if ($WorksheetName.Length -gt 31) {
            $WorksheetName = $WorksheetName.Substring(0,31)
        }

        # Sort Eligible first, then Active, then alphabetically by User Account
        $RoleResults = $RoleResults |
            Sort-Object `
                @{Expression={ $_."Assignment Type" -eq "Active" }},
                "User Account" `
            -Unique

        $RoleResults |
            Export-Excel `
                -Path $FilePath `
                -WorksheetName $WorksheetName `
                -Append `
                -AutoSize `
                -BoldTopRow `
                -FreezeTopRow
    }
}

#Section below is to get any PIM groups that are for enterprise apps

$EnterpriseAppWorksheetNames = @{}

# Get all Enterprise Applications, excluding anything with AZ-SPN in the display name
$EnterpriseApps = Get-MgServicePrincipal -All |
    Where-Object {
        $_.DisplayName -notlike "*AZ-SPN*"
    } |
    Sort-Object DisplayName

#go through all enterprise apps and looks for groups
foreach ($EnterpriseApp in $EnterpriseApps) {

    $EnterpriseAppResults = @()

    $AppAssignments = Get-MgServicePrincipalAppRoleAssignedTo `
        -ServicePrincipalId $EnterpriseApp.Id `
        -All `
        -ErrorAction SilentlyContinue

    if (-not $AppAssignments) {
        continue
    }

    # Only groups assigned to the Enterprise App where the group name contains PIM
    $PIMGroupAssignments = $AppAssignments |
        Where-Object {
            $_.PrincipalType -eq "Group" -and
            $_.PrincipalDisplayName -like "*PIM*"
        }

    if (-not $PIMGroupAssignments) {
        continue
    }

    #Go through each PIM groups for the specific enterprise app and pull out the needed info
    foreach ($PIMGroupAssignment in $PIMGroupAssignments) {

        $PIMGroupId = $PIMGroupAssignment.PrincipalId
        $PIMGroupName = $PIMGroupAssignment.PrincipalDisplayName

        $AppRoleName = Get-AppRoleDisplayName `
            -EnterpriseApp $EnterpriseApp `
            -AppRoleId $PIMGroupAssignment.AppRoleId

        # Active PIM group assignments
        $ActivePIMAssignments = Get-MgIdentityGovernancePrivilegedAccessGroupAssignmentSchedule `
            -Filter "groupId eq '$PIMGroupId'" `
            -All `
            -ErrorAction SilentlyContinue |
            Where-Object {
                $_.AccessId -eq "member"
            }

        foreach ($ActivePIMAssignment in $ActivePIMAssignments) {

            $ResolvedPrincipal = Resolve-PIMPrincipalForReport `
                -PrincipalId $ActivePIMAssignment.PrincipalId

            $EnterpriseAppResults += New-Object PSObject -Property @{
                "Enterprise App"  = $EnterpriseApp.DisplayName
                "App Role"        = $AppRoleName
                "Group name"      = $PIMGroupName
                "User Account"    = $ResolvedPrincipal."User Account"
                "Assignment Type" = "Active"
            }
        }

        # Eligible PIM group assignments
        $EligiblePIMAssignments = Get-MgIdentityGovernancePrivilegedAccessGroupEligibilitySchedule `
            -Filter "groupId eq '$PIMGroupId'" `
            -All `
            -ErrorAction SilentlyContinue |
            Where-Object {
                $_.AccessId -eq "member"
            }

        foreach ($EligiblePIMAssignment in $EligiblePIMAssignments) {

            $ResolvedPrincipal = Resolve-PIMPrincipalForReport `
                -PrincipalId $EligiblePIMAssignment.PrincipalId

            $EnterpriseAppResults += New-Object PSObject -Property @{
                "Enterprise App"  = $EnterpriseApp.DisplayName
                "App Role"        = $AppRoleName
                "Group name"      = $PIMGroupName
                "User Account"    = $ResolvedPrincipal."User Account"
                "Assignment Type" = "Eligible"
            }
        }
    }

    #Assuming some results are found
    if ($EnterpriseAppResults.Count -gt 0) {

        $WorksheetName = Get-SafeExcelWorksheetName `
            -Name $EnterpriseApp.DisplayName `
            -UsedNames $EnterpriseAppWorksheetNames

        # Find users who are Eligible through a PIM group
        $EligibleViaPIMGroupUsers = $EnterpriseAppResults |
            Where-Object {
                $_."Assignment Type" -eq "Eligible" -and
                $_."Group name" -ne ""
            } |
            Select-Object -ExpandProperty "User Account" -Unique

        # Remove direct Active assignments where the same user also exists as Eligible through a PIM group
        # This only applies if direct Active rows exist with blank Group name
        $EnterpriseAppResults = $EnterpriseAppResults |
            Where-Object {
                -not (
                    $_."Assignment Type" -eq "Active" -and
                    $_."Group name" -eq "" -and
                    $EligibleViaPIMGroupUsers -contains $_."User Account"
                )
            }

        $EnterpriseAppResults = $EnterpriseAppResults |
            Sort-Object `
                "Group name",
                @{Expression={ $_."Assignment Type" -eq "Active" }},
                "User Account" `
            -Unique

        $EnterpriseAppResults |
            Select-Object `
                "Enterprise App",
                "App Role",
                "User Account",
                "Group name",
                "Assignment Type" |
            Export-Excel `
                -Path $FilePath `
                -WorksheetName $WorksheetName `
                -Append `
                -AutoSize `
                -BoldTopRow `
                -FreezeTopRow

        Write-Host "  Added worksheet: $WorksheetName"
    }
}

## Token Auth ##
$client_id = $EmailClientId
$client_secret = Get-AutomationVariable -Name $AutomationVar_EmailSecret

## Connection to MS GRAPH API ##
# DO NOT CHANGE ANYTHING BELOW THIS LINE
$request = @{
        Method = 'POST'
        URI    = "https://login.microsoftonline.com/$tenantid/oauth2/v2.0/token"
        body   = @{
            grant_type    = "client_credentials"
            scope         = "https://graph.microsoft.com/.default"
            client_id     = $client_id
            client_secret = $client_secret
        }
    }

$token = (Invoke-RestMethod @request)

### Email ###

$headers = @{
    "Authorization" = "Bearer $($token.access_token)"
    "Content-type"  = "application/json"
}

# Provide the sender and recipient email address
$fromAddress = $FromAddress
$toAddresses = @($ToAddress1, $ToAddress2, $ToAddress3)

# Specify the email subject and the message
$mailSubject = 'PIM Report'
$mailMessage = '<HTML><Body><p>Hello,<br><br>This is an automated email to notify you that the Roles and Administrators assignments report has been generated. Please refer to the attached file for details.<br>If you have any questions, please contact your IT team.<br><br>Thank you.</p></Body></HTML>'

$attachment= $FilePath
$fileName=(Get-Item -Path $attachment).name
$base64string = [Convert]::ToBase64String([IO.File]::ReadAllBytes($attachment))

# DO NOT CHANGE ANYTHING BELOW THIS LINE
# Build the Microsoft Graph API request
$Params = @{
    "URI"         = "https://graph.microsoft.com/v1.0/users/$fromAddress/sendMail"
    "Headers"     = $headers
    "Method"      = "POST"
    "ContentType" = 'application/json'
    "Body" = (@{
        "message" = @{
        "subject" = $mailSubject
        "body"    = @{
            "contentType" = 'HTML' 
            "content"     = $mailMessage
        } 
        "toRecipients" = @(
            $toAddresses | ForEach-Object {
                @{
                    "emailAddress" = @{
                        "address" = $_
                    }
                }
            }
        )
        "attachments" = @(      
            @{      
            "@odata.type" = "#microsoft.graph.fileAttachment"
            "name" = $fileName
            "contentType" = "text/plain"
            "contentBytes" = $base64string          
            }        
        )
        }
    }) | ConvertTo-JSON -Depth 10
}
# Send the message
Invoke-RestMethod @params -Verbose
