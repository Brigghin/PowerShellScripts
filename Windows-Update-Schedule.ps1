#region Configuration

# Azure Graph Connection Details
$clientId   = '<client-id>'
$thumbprint = '<thumbprint>'
$tenantId = '<tenant-id>'

# Azure Automation variable name for the Intune app registration client ID
$AutomationVar_IntuneClientId = '<automation-variable-name>'

# Azure Automation variable name for the Intune app registration certificate thumbprint
$AutomationVar_IntuneCertThumb = '<automation-variable-name>'

# Azure Automation variable name for the email service principal client secret
$AutomationVar_SendEmailSecret = '<automation-variable-name>'

# Client ID of the service principal used to send email via Microsoft Graph
$client_id = '<client-id>'

# Power Automate webhook URL to display message in teams channel
$WebhookUrl = '<webhook-url>'

# Timezone for the report-generated timestamp
$ReportTimeZone = '<timezone>'

# Sender address for the notification email
$fromAddress = '<sender@domain.com>'

# Recipients for the notification email
$toAddress1 = '<recipient1@domain.com>'
$toAddress2 = '<recipient2@domain.com>'
$toAddress3 = '<recipient3@domain.com>'

# Subject line for the notification email
$mailSubject = '<email-subject>'

# Organization details used in the email footer
$OrgTeamName = '<team-name>'
$OrgName     = '<organization-name>'

Connect-MgGraph `
    -ClientId $clientId `
    -TenantId $tenantId `
    -CertificateThumbprint $thumbprint

# Function to handle Graph paging
function Get-AllGraphItems {
    param(
        [string]$Uri
    )

    $AllItems = @()
    $NextUri = $Uri

    do {
        try {
            $Response = Invoke-MgGraphRequest `
                -Method GET `
                -Uri $NextUri

            if ($Response.value) {
                $AllItems += $Response.value
            }

            $NextUri = $Response.'@odata.nextLink'
        }
        catch {
            throw "Failed to retrieve Graph data from $NextUri. $($_.Exception.Message)"
        }
    }
    while ($NextUri)

    return $AllItems
}

# Get Windows quality update catalog items
$UpdateCatalogUri = "https://graph.microsoft.com/beta/deviceManagement/windowsUpdateCatalogItems/microsoft.graph.windowsQualityUpdateCatalogItem"

try {
    $Updates = Get-AllGraphItems -Uri $UpdateCatalogUri
}
catch {
    throw "Failed to retrieve Windows quality update catalog items. $($_.Exception.Message)"
}

if (-not $Updates) {
    throw "No Windows quality update catalog items were returned from Graph."
}

# Get current month and previous month in the display name format used by Microsoft
$CurrentMonth = Get-Date -Format 'yyyy.MM'
$PreviousMonth = (Get-Date).AddMonths(-1).ToString('yyyy.MM')

# Try to find current month's monthly B SecurityUpdate first
$CurrentSecurityUpdate = $Updates |
    Where-Object {
        $_.displayName -like "*$CurrentMonth*" -and
        $_.displayName -like "*B SecurityUpdate*" -and
        $_.classification -eq "security" -and
        $_.qualityUpdateCadence -eq "monthly"
    } |
    Sort-Object releaseDateTime -Descending |
    Select-Object -First 1

# Fall back to previous month if the current month update has not been released yet
if (-not $CurrentSecurityUpdate) {
    Write-Output "No $CurrentMonth monthly B SecurityUpdate was found. Falling back to $PreviousMonth."

    $CurrentSecurityUpdate = $Updates |
        Where-Object {
            $_.displayName -like "*$PreviousMonth*" -and
            $_.displayName -like "*B SecurityUpdate*" -and
            $_.classification -eq "security" -and
            $_.qualityUpdateCadence -eq "monthly"
        } |
        Sort-Object releaseDateTime -Descending |
        Select-Object -First 1
}

# Final fallback to latest monthly B SecurityUpdate if current and previous month both fail
if (-not $CurrentSecurityUpdate) {
    Write-Output "No current or previous month monthly B SecurityUpdate was found. Falling back to the latest monthly B SecurityUpdate."

    $CurrentSecurityUpdate = $Updates |
        Where-Object {
            $_.displayName -like "*B SecurityUpdate*" -and
            $_.classification -eq "security" -and
            $_.qualityUpdateCadence -eq "monthly"
        } |
        Sort-Object releaseDateTime -Descending |
        Select-Object -First 1
}

if (-not $CurrentSecurityUpdate) {
    throw "No monthly B SecurityUpdate could be found in the Windows update catalog."
}

# Use the update release date as the base date for the schedule
$ReleaseDate = Get-Date $CurrentSecurityUpdate.releaseDateTime

# Get only Windows Autopatch Ring1, Ring2, and Ring3 policies
try {
    $AutopatchRingPolicies = Get-MgDeviceManagementDeviceConfiguration |
        Where-Object {
            $_.DisplayName -like "*Windows Autopatch*" -and
            (
                $_.DisplayName -like "*Ring1*" -or
                $_.DisplayName -like "*Ring2*" -or
                $_.DisplayName -like "*Ring3*"
            )
        } |
        Select-Object DisplayName, Id
}
catch {
    throw "Failed to retrieve Intune device configuration policies. $($_.Exception.Message)"
}

if (-not $AutopatchRingPolicies) {
    throw "No Windows Autopatch Ring1, Ring2, or Ring3 policies were found."
}

#Get ring deployment information for ring 1, 2, 3
$RingSchedule = @()

foreach ($RingPolicy in $AutopatchRingPolicies) {
    try {
        $Policy = Invoke-MgGraphRequest `
            -Method GET `
            -Uri "https://graph.microsoft.com/beta/deviceManagement/deviceConfigurations/$($RingPolicy.Id)"
    }
    catch {
        throw "Failed to retrieve full policy data for $($RingPolicy.DisplayName). $($_.Exception.Message)"
    }

    $RingName = $null
    $RingNumber = $null

    if ($Policy.displayName -like "*Ring1*") {
        $RingName = "Ring1"
        $RingNumber = 1
    }
    elseif ($Policy.displayName -like "*Ring2*") {
        $RingName = "Ring2"
        $RingNumber = 2
    }
    elseif ($Policy.displayName -like "*Ring3*") {
        $RingName = "Ring3"
        $RingNumber = 3
    }
    else {
        continue
    }

    $QualityDeferralDays = $Policy.qualityUpdatesDeferralPeriodInDays

    if ($null -eq $QualityDeferralDays) {
        $QualityDeferralDays = 0
    }

    $GoalCompletionDays = $Policy.deadlineGracePeriodInDays

    if ($null -eq $GoalCompletionDays) {
        $GoalCompletionDays = 0
    }

    $FirstDeploymentDate = $ReleaseDate.AddDays($QualityDeferralDays)
    $GoalCompletionDate = $FirstDeploymentDate.AddDays($GoalCompletionDays)

    $RingSchedule += [pscustomobject]@{
        RingName              = $RingName
        RingNumber            = $RingNumber
        PolicyName            = $Policy.displayName
        QualityDeferralDays   = $QualityDeferralDays
        GoalCompletionDays    = $GoalCompletionDays
        FirstDeploymentDate   = $FirstDeploymentDate
        GoalCompletionDate    = $GoalCompletionDate
    }
}

$RingSchedule = $RingSchedule |
    Sort-Object RingNumber

#Format the ring deployment info for use in the update email/ webhook
$ScheduleRows = foreach ($Ring in $RingSchedule)
{
@"
<tr>
    <td>$($Ring.RingName)</td>
    <td>$($Ring.FirstDeploymentDate.ToString('MMMM dd, yyyy'))</td>
    <td>$($Ring.GoalCompletionDate.ToString('MMMM dd, yyyy'))</td>
</tr>
"@
}

$ScheduleRowsHtml = $ScheduleRows -join "`r`n"

$LocalTime = [System.TimeZoneInfo]::ConvertTimeBySystemTimeZoneId(
    (Get-Date),
    $ReportTimeZone
)

$LocalTimeString = $LocalTime.ToString('MM/dd/yy h:mm tt')

# Send webhook notification
$WebhookPayload = @{
    reportGenerated = $LocalTimeString
    currentUpdate   = $CurrentSecurityUpdate.displayName

    ring1FirstDeployment = ($RingSchedule | Where-Object RingName -eq "Ring1").FirstDeploymentDate.ToString('MMMM dd, yyyy')
    ring1GoalCompletion  = ($RingSchedule | Where-Object RingName -eq "Ring1").GoalCompletionDate.ToString('MMMM dd, yyyy')

    ring2FirstDeployment = ($RingSchedule | Where-Object RingName -eq "Ring2").FirstDeploymentDate.ToString('MMMM dd, yyyy')
    ring2GoalCompletion  = ($RingSchedule | Where-Object RingName -eq "Ring2").GoalCompletionDate.ToString('MMMM dd, yyyy')

    ring3FirstDeployment = ($RingSchedule | Where-Object RingName -eq "Ring3").FirstDeploymentDate.ToString('MMMM dd, yyyy')
    ring3GoalCompletion  = ($RingSchedule | Where-Object RingName -eq "Ring3").GoalCompletionDate.ToString('MMMM dd, yyyy')
}

Write-Output ($WebhookPayload | ConvertTo-Json -Depth 5)

Invoke-RestMethod `
    -Uri $WebhookUrl `
    -Method POST `
    -ContentType "application/json" `
    -Body ($WebhookPayload | ConvertTo-Json -Depth 5)

## Token Auth ##
$client_secret = Get-AutomationVariable -Name $AutomationVar_SendEmailSecret

$request = @{
    Method = 'POST'
    URI = "https://login.microsoftonline.com/$tenantid/oauth2/v2.0/token"
    body = @{
        grant_type = "client_credentials"
        scope = "https://graph.microsoft.com/.default"
        client_id = $client_id
        client_secret = $client_secret
    }
}

$token = Invoke-RestMethod @request

$headers = @{
    Authorization = "Bearer $($token.access_token)"
    "Content-type" = "application/json"
}

#Message HTML
$mailMessage = @"
<html>
<head>
<style>
body {
    font-family: Segoe UI, Arial, sans-serif;
    background-color: #f4f6f8;
    margin: 0;
    padding: 20px;
    color: #333333;
}

.container {
    max-width: 900px;
    margin: 0 auto;
    background-color: #ffffff;
    border: 1px solid #d9d9d9;
    border-radius: 8px;
    overflow: hidden;
}

.header {
    background-color: #0078D4;
    color: white;
    padding: 20px 30px;
}

.header h1 {
    margin: 0;
    font-size: 24px;
}

.content {
    padding: 30px;
}

.section-title {
    font-size: 18px;
    font-weight: bold;
    color: #0078D4;
    border-bottom: 2px solid #e5e5e5;
    padding-bottom: 8px;
    margin-bottom: 15px;
}

.summary-box {
    background-color: #f8f9fa;
    border-left: 4px solid #0078D4;
    padding: 15px;
    margin: 15px 0;
}

.highlight {
    color: #0078D4;
    font-weight: bold;
}

table {
    border-collapse: collapse;
    width: 100%;
    margin-top: 15px;
}

th {
    background-color: #0078D4;
    color: white;
    padding: 10px;
    text-align: left;
}

td {
    border: 1px solid #d9d9d9;
    padding: 10px;
}

.footer {
    background-color: #f8f9fa;
    padding: 20px 30px;
    font-size: 12px;
    color: #666666;
}
</style>
</head>

<body>

<div class="container">

    <div class="header">
        <h1>Windows Autopatch Quality Update Schedule</h1>
    </div>

    <div class="content">

        <div class="section-title">
            Windows Autopatch Summary
        </div>

        <div class="summary-box">
            As of <b>$LocalTimeString</b>, the current Windows quality update is
            <span class="highlight">$($CurrentSecurityUpdate.displayName)</span>.
        </div>

        <div class="section-title">
            Quality Update Schedule
        </div>

        <table>
            <thead>
                <tr>
                    <th>Deployment Ring</th>
                    <th>First Deployment</th>
                    <th>Goal Completion Date</th>
                </tr>
            </thead>
            <tbody>
                $ScheduleRowsHtml
            </tbody>
        </table>

        <div class="summary-box">
            Deployment dates are calculated using the configured Windows Autopatch update ring deferral settings.
        </div>

    </div>

    <div class="footer">
        <b>$OrgTeamName</b><br>
        $OrgName
    </div>

</div>

</body>
</html>
"@

$Params = @{
    URI = "https://graph.microsoft.com/v1.0/users/$fromAddress/sendMail"
    Headers = $headers
    Method = "POST"
    ContentType = "application/json"
    Body = (@{
        message = @{
            subject = $mailSubject

            body = @{
                contentType = "HTML"
                content     = $mailMessage
            }

            toRecipients = @(
                @{
                    emailAddress = @{
                        address = $toAddress1
                    }
                },
                @{
                    emailAddress = @{
                        address = $toAddress2
                    }
                },
                @{
                    emailAddress = @{
                        address = $toAddress3
                    }
                }
            )
        }
    }) | ConvertTo-Json -Depth 10
}

Invoke-RestMethod @Params -Verbose
