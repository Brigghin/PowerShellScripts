#region Configuration
# Azure AD Microsoft Graph connection details
$clientId   = '<your-client-id>'
$thumbprint = '<your-thumbprint>'
$TenantId = '<your-tenant-id>'

# Azure Automation variable name for the email SPN secret
$AutomationVar_EmailSecret = '<automation-variable-name-for-email-secret>'

# App (client) ID used for token-based email sending
$EmailClientId = '<email-spn-application-id>'

# Regex pattern that matches your managed device names
$DeviceNamePattern = '<device-name-regex>'

# SharePoint site host path (e.g. 'tenant.sharepoint.com:/sites/SiteName')
$SharePointSitePath = '<tenant.sharepoint.com:/sites/SiteName>'

# Folder path inside the SharePoint drive where the report is uploaded
$ReportFolderPath = '<Documentation/Your Report Folder>'

# Power Automate webhook URL
$WebhookUrl = '<power-automate-webhook-url>'

# Sender email address (must have Graph send-mail permission)
$FromAddress = '<sender@yourdomain.com>'

# Report recipient email addresses
$ToAddress1 = '<recipient1@yourdomain.com>'
$ToAddress2 = '<recipient2@yourdomain.com>'
$ToAddress3 = '<recipient3@yourdomain.com>'

# Windows time zone ID for report timestamp display
$LocalTimeZone = '<Windows-Time-Zone-ID>'

# Organisation name shown in the email footer
$OrgName = '<Your Organisation Name>'

Connect-MgGraph `
    -ClientId $clientId `
    -TenantId $TenantId `
    -CertificateThumbprint $thumbprint

# File setup
$date = Get-Date -Format "MMMM-dd-yyyy_HH-mm-ss"
$FileName = "Windows-Version-Report-$date.xlsx"
$FilePath = Join-Path $env:TEMP $FileName

# Build mapping
$BuildMap = @{
    "10.0.19045" = "Windows 10 22H2"
    "10.0.22631" = "Windows 11 23H2"
    "10.0.26100" = "Windows 11 24H2"
    "10.0.26200" = "Windows 11 25H2"
}

#Get all Intune managed devices
try
{
    $Devices = Get-MgDeviceManagementManagedDevice -All |
               Where-Object DeviceName -match $DeviceNamePattern
}
catch
{
    throw "Failed to retrieve Intune devices. $($_.Exception.Message)"
}

if (-not $Devices)
{
    throw "No matching devices found."
}

$Total = $Devices.Count

#Create the Summary Report
$OverallDeviceReport = $Devices |
    Group-Object OsVersion |
    Sort-Object Name -Descending |
    Select-Object `
        @{
            Name = 'WindowsVersion'
            Expression = {
                $Build = ($_.Name -split '\.')[0..2] -join '.'

                if ($BuildMap.ContainsKey($Build))
                {
                    $BuildMap[$Build]
                }
                else
                {
                    'Unknown'
                }
            }
        },
        @{
            Name = 'Build'
            Expression = {
                $_.Name
            }
        },
        Count,
        @{
            Name = 'Percent'
            Expression = {
                "{0:N2}%" -f (($_.Count / $Total) * 100)
            }
        }


#Function to get all requested graph items
function Get-AllGraphItems {
    param(
        [string]$Uri
    )

    $AllItems = @()
    $NextUri = $Uri

    do {
        $Response = Invoke-MgGraphRequest `
            -Method GET `
            -Uri $NextUri

        if ($Response.value) {
            $AllItems += $Response.value
        }

        $NextUri = $Response.'@odata.nextLink'
    }
    while ($NextUri)

    return $AllItems
}

#Date four months ago to provide a starting range for updates
$LookbackDate = (Get-Date).AddMonths(-4).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")

$UpdateCatalogUri = "https://graph.microsoft.com/beta/deviceManagement/windowsUpdateCatalogItems/microsoft.graph.windowsQualityUpdateCatalogItem?`$filter=classification eq 'security' and releaseDateTime gt $LookbackDate"

$Updates = Get-AllGraphItems -Uri $UpdateCatalogUri

$CurrentMonth = Get-Date -Format 'yyyy.MM'
$PreviousMonth = (Get-Date).AddMonths(-1).ToString('yyyy.MM')

#Finding this months security update
$CurrentSecurityUpdate = $Updates |
    Where-Object {
        $_.displayName -like "*$CurrentMonth*" -and
        $_.displayName -like "*B SecurityUpdate*" -and
        $_.classification -eq "security" -and
        $_.qualityUpdateCadence -eq "monthly"
    } |
    Sort-Object releaseDateTime -Descending |
    Select-Object -First 1

#Fall back if ran before patch Tuesday
if (-not $CurrentSecurityUpdate)
{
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

# Build list of Windows releases that actually exist in the report
$UniqueBuilds = $OverallDeviceReport |
    ForEach-Object {
        $BuildParts = $_.Build -split '\.'

        [pscustomobject]@{
            WindowsVersion = $_.WindowsVersion
            BuildNumber    = $BuildParts[2]
        }
    } |
    Sort-Object BuildNumber -Unique

$BuildSummary = @()

#Get a list of associated builds for the update
foreach ($Version in $UniqueBuilds)
{
    $BuildNumber = $Version.BuildNumber -as [int]

    $MatchingRevision = $CurrentSecurityUpdate.productRevisions |
        Where-Object {
            ($_.osBuild.buildNumber -as [int]) -eq $BuildNumber
        } |
        Select-Object -First 1

    if ($MatchingRevision)
    {
        $BuildSummary += "$($Version.WindowsVersion) - $($MatchingRevision.knowledgeBaseArticle.articleId) - Build $($MatchingRevision.osBuild.buildNumber).$($MatchingRevision.osBuild.updateBuildRevision)"
    }
}

$BuildSummaryHtml = $BuildSummary -join "<br>"

#Build a list of update versions
$TargetBuilds = foreach ($Revision in $CurrentSecurityUpdate.productRevisions)
{
    [pscustomobject]@{
        BuildNumber = $Revision.osBuild.buildNumber
        TargetUBR = $Revision.osBuild.updateBuildRevision
    }
}

$InstalledDevices = 0
#Loop though the devices in Intune to create update stats
foreach ($Device in $Devices)
{
    $OsVersionParts = $Device.OsVersion -split '\.'

    if ($OsVersionParts.Count -lt 4)
    {
        continue
    }

    $DeviceBuildNumber = $OsVersionParts[2] -as [int]
    $DeviceUBR = $OsVersionParts[3] -as [int]

    $MatchingTargetBuild = $TargetBuilds |
        Where-Object {
            $_.BuildNumber -eq $DeviceBuildNumber
        } |
        Select-Object -First 1

    if ($MatchingTargetBuild)
    {
        if ($DeviceUBR -ge $MatchingTargetBuild.TargetUBR)
        {
            $InstalledDevices++
        }
    }
}

if ($Total -gt 0)
{
    $InstalledPercent = "{0:N2}" -f (($InstalledDevices / $Total) * 100)
}
else
{
    $InstalledPercent = "0.00"
}

# Create Summary worksheet
$OverallDeviceReport |
    Export-Excel `
        -Path $FilePath `
        -WorksheetName 'Summary' `
        -AutoSize `
        -BoldTopRow `
        -FreezeTopRow

# Create one worksheet per OS version
foreach ($VersionGroup in ($Devices | Group-Object OsVersion))
{
    $WorksheetName = $VersionGroup.Name -replace '[\\\/\?\*\[\]:]', '-'

    if ($WorksheetName.Length -gt 31)
    {
        $WorksheetName = $WorksheetName.Substring(0,31)
    }

    $VersionGroup.Group |
        Sort-Object DeviceName |
        Select-Object `
            DeviceName,
            Manufacturer,
            Model,
            UserPrincipalName,
            OperatingSystem,
            OsVersion,
            LastSyncDateTime |
        Export-Excel `
            -Path $FilePath `
            -WorksheetName $WorksheetName `
            -Append `
            -AutoSize `
            -BoldTopRow `
            -FreezeTopRow
}

# Get Site
$Site = Invoke-MgGraphRequest `
    -Method GET `
    -Uri "https://graph.microsoft.com/v1.0/sites/$SharePointSitePath"

$SiteId = $Site.id

# Get Document Library
$Drive = Invoke-MgGraphRequest `
    -Method GET `
    -Uri "https://graph.microsoft.com/v1.0/sites/$SiteId/drive"

$DriveId = $Drive.id

# Read Excel file
$FileBytes = Get-Content -Path $FilePath -Encoding Byte -Raw

# Upload to the Windows Version Report folder
$UploadResult = Invoke-MgGraphRequest `
    -Method PUT `
    -Uri "https://graph.microsoft.com/v1.0/drives/$DriveId/root:/$ReportFolderPath/$($FileName):/content" `
    -Body $FileBytes `
    -ContentType "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

$ReportUrl = $UploadResult.webUrl


$LocalTime = [System.TimeZoneInfo]::ConvertTimeBySystemTimeZoneId(
    (Get-Date),
    $LocalTimeZone
)

$LocalTimeString = $LocalTime.ToString('MM/dd/yy h:mm tt')

# Build Windows Version Summary text for Teams card
$WindowsVersionSummary = (
    $OverallDeviceReport |
    ForEach-Object {
        "$($_.WindowsVersion) | $($_.Build) | $($_.Count) | $($_.Percent)"
    }
) -join "`n"

# Webhook payload
$WebhookBody = @{
    reportGenerated      = $LocalTimeString
    currentUpdate        = $CurrentSecurityUpdate.displayName
    installedPercent     = $InstalledPercent
    installedDevices     = $InstalledDevices
    totalDevices         = $Total
    associatedBuilds     = ($BuildSummary -join "`n")
    windowsVersionSummary = $WindowsVersionSummary
    reportUrl             = $ReportUrl
}

# Send to Power Automate
Invoke-RestMethod `
    -Uri $WebhookUrl `
    -Method POST `
    -ContentType 'application/json' `
    -Body ($WebhookBody | ConvertTo-Json -Depth 10)

## Token Auth ##
$client_id     = $EmailClientId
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
$toAddress1  = $ToAddress1
$toAddress2  = $ToAddress2
$toAddress3  = $ToAddress3

# Specify the email subject and the message
$mailSubject = 'Windows Version Report'
$SummaryHtml = $OverallDeviceReport |
    ConvertTo-Html -Fragment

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
    max-width: 800px;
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

.section {
    margin-bottom: 25px;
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

.footer {
    background-color: #f8f9fa;
    padding: 20px 30px;
    font-size: 12px;
    color: #666666;
}

.builds {
    margin-top: 10px;
    padding-left: 10px;
}

table {
    border-collapse: collapse;
    width: 100%;
}

td {
    padding: 4px 0;
}
</style>
</head>

<body>

<div class="container">

    <div class="header">
        <h1>Windows Update Compliance Report</h1>
    </div>

    <div class="content">

        <div class="section">
            <div class="section-title">
                Windows Autopatch Summary
            </div>

            <div class="summary-box">
                As of <b>$LocalTimeString</b>, Windows Autopatch has successfully installed
                <span class="highlight">$($CurrentSecurityUpdate.displayName)</span>
                on <span class="highlight">$InstalledPercent%</span> of devices
                ($InstalledDevices of $Total devices).
            </div>

            <b>Associated Builds</b>

            <div class="builds">
                $BuildSummaryHtml
            </div>

        </div>

        <div class="section">
            <div class="section-title">
                Windows Version Summary
            </div>

            $SummaryHtml
        </div>

        <div class="section">
            <div class="summary-box">
                Please refer to the attached Excel file for device-level details. For a more detailed summary, please refer to <a href="https://intune.microsoft.com/#view/Microsoft_Intune_Enrollment/ReportingMenu/~/windowsQualityUpdatesReactView">Windows quality updates report.</a>
            </div>

            If you have any questions, please contact the IT Infrastructure team.
        </div>

    </div>

    <div class="footer">
        <b>IT Infrastructure</b><br>
        $OrgName
    </div>

</div>

</body>
</html>
"@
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
        @{
            "emailAddress" = @{
            "address" = $toAddress1
            }
        },
        @{
            "emailAddress" = @{
            "address" = $toAddress2
            }
        },
        @{
            "emailAddress" = @{
            "address" = $toAddress3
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