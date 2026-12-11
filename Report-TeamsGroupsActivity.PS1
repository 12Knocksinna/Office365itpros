# Report-TeamsGroupsActivity.PS1
# A script to check the activity of Microsoft 365 Groups and Teams and report the groups and teams that might be deleted because they're not used.
# We check the group mailbox to see what the last time a conversation item was added to the Inbox folder. 
# Another check sees whether a low number of items exist in the mailbox, which would show that it's not being used.
# We also check the group document library in SharePoint Online to see whether it exists or has been used in the last 180 days.
# And we check Teams usage data to figure out if any chatting is happening.

# This version uses the Microsoft Graph PowerShell SDK.

# GitHub link: https://github.com/12Knocksinna/Office365itpros/blob/master/Report-TeamsGroupsActivity.PS1
# See https://office365itpros.com/2022/03/14/microsoft-365-groups-teams-activity-report/ for more information
#
# =======
# Needs the following Graph application permissions:
# Group.ReadBasic.All, Reports.Read.All, User.Read.All, GroupMember.Read.All, Sites.Read.All, Organization.Read.All (or Directory.Read.All)
# Requires Member.Read.Hidden if any of the groups have hidden members
#
# V6.0 11-Dec-2026
#+-------------------------- Functions etc. -------------------------

Function Get-TeamsStats {
# Function to retrieve per-team usage stats so that there's no need for the admin to download the report. The output is a hash table that
# we check for Teams data

$TempFile = [System.IO.Path]::GetTempFileName()
Remove-Item -Path $TempFile -ErrorAction SilentlyContinue

$Uri = "https://graph.microsoft.com/v1.0/reports/getTeamsTeamActivityDetail(period='D180')"
Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputFilePath $TempFile
# Get-MgReportTeamActivityDetail -Period D180 -Outfile $TempFile -ErrorAction SilentlyContinue
[array]$TeamsData = Import-Csv -Path $TempFile -ErrorAction SilentlyContinue 
If ($TeamsData.count -eq 0) {
    Write-Host "No Teams usage data found - continuing without Teams data"
    Return $Null
} Else {
    Remove-Item -Path $TempFile -ErrorAction SilentlyContinue
}

$PerTeamStats = [System.Collections.Generic.List[Object]]::new() 
$TeamsDataHash = @{}
ForEach ($Team in $TeamsData) {
    If (!([string]::IsNullOrWhiteSpace($Team.'Last Activity Date'))) {
        $DaysSinceActive = (New-Timespan -Start ($Team.'Last Activity Date' -as [datetime]) -End ($Team.'Report Refresh date' -as [datetime])).Days
        $LastActiveDate = Get-Date ($Team.'Last Activity Date') -format dd-MMM-yyyy 
    } Else { 
        $DaysSinceActive = "> 180"
        $LastActiveDate = "More than 180 days ago" 
    }
    $ReportLine  = [PSCustomObject] @{   
        Team            = $Team.'Team Name'
        Privacy         = $Team.'Team Type'
        TeamId          = $Team.'Team Id'
        LastActivity    = $LastActiveDate
        ReportPeriod    = $Team.'Report Period'
        DaysSinceActive = $DaysSinceActive
        ActiveUsers     = $Team.'Active Users'
        Posts           = $Team.'Post Messages'
        ChannelMessages = $Team.'Channel Messages'
        Replies         = $Team.'Reply Messages'
        Urgent          = $Team.'Urgent Messages'
        Mentions        = $Team.Mentions
        Guests          = $Team.Guests
        ActiveChannels  = $Team.'Active Channels'
        ActiveGuests    = $Team.'Active external users'
        Reactions       = $Team.Reactions 
    }
    $PerTeamStats.Add($ReportLine)
    # Update hash file
    $DataLine  = [PSCustomObject] @{  
        Id              = $Team.'Team Id'
        DisplayName     = $Team.'Team Name'
        Privacy         = $Team.'Team Type'
        Posts           = $Team.'Post Messages'
        Replies         = $Team.'Reply Messages'
        Messages        = $Team.'Channel messages'
        LastActivity    = $LastActiveDate
        DaysSinceActive = $DaysSinceActive 
    }    
    $TeamsDataHash.Add([string]$Team.'Team Id', $DataLine)
} #end ForEach
   $TeamsDataHash
}

Function Get-M365GroupsWithBatch {
    [CmdletBinding()]
    Param (
        [Parameter()]
        [ValidateRange(1, 999)]
        [int]$PageSize = 500
    )

    # Function to fetch Microsoft 365 Groups using JSON batching
    $Filter = "groupTypes/any(c:c eq 'Unified')"
    $Properties = "id,displayName,createdDateTime,renewedDateTime,visibility,description,assignedLabels,resourceBehaviorOptions,ResourceProvisioningOptions"
    $InitialUrl = "/groups?`$filter=$([System.Uri]::EscapeDataString($Filter))&`$select=$([System.Uri]::EscapeDataString($Properties))&`$top=$PageSize"
    $PendingUrls = [System.Collections.Generic.Queue[string]]::new()
    $PendingUrls.Enqueue($InitialUrl)
    $Groups = [System.Collections.Generic.List[Object]]::new()
    $RequestId = 0

    While ($PendingUrls.Count -gt 0) {
        $RequestId++
        $PageUrl = $PendingUrls.Dequeue()
        $BatchBody = @{
            requests = @(
                @{
                    id     = [string]$RequestId
                    method = "GET"
                    url    = $PageUrl
                }
            )
        }

        Try {
            $BatchResponse = Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/`$batch" `
                -Body ($BatchBody | ConvertTo-Json -Depth 5) -ContentType "application/json" -ErrorAction Stop
        } Catch {
            Throw ("Microsoft Graph group batch request failed: {0}" -f $_.Exception.Message)
        }

        $PageResponse = @($BatchResponse.responses | Where-Object { [string]$_.id -eq [string]$RequestId } | Select-Object -First 1)
        If ($PageResponse.Count -eq 0) {
            Throw ("Microsoft Graph batch response did not contain request {0}." -f $RequestId)
        }

        $StatusCode = [int]$PageResponse[0].status
        If ($StatusCode -lt 200 -or $StatusCode -ge 300) {
            $ErrorMessage = $PageResponse[0].body.error.message
            If ([string]::IsNullOrWhiteSpace($ErrorMessage)) {
                $ErrorMessage = "No error details were returned."
            }
            Throw ("Microsoft Graph group request failed with HTTP {0}: {1}" -f $StatusCode, $ErrorMessage)
        }

        foreach ($Group in @($PageResponse[0].body.value)) {
            If ($null -ne $Group) {
                $Groups.Add($Group)
            }
        }

        $NextLink = $PageResponse[0].body.'@odata.nextLink'
        If ($NextLink) {
            $NextUri = [System.Uri]$NextLink
            If ($NextUri.Host -ne "graph.microsoft.com" -or $NextUri.AbsolutePath -notlike "/v1.0/*") {
                Throw "Microsoft Graph returned an unexpected group pagination URL."
            }
            $PendingUrls.Enqueue($NextUri.PathAndQuery -replace '^/v1\.0', '')
        }
    }

    $Groups.ToArray()
}

Function Format-ElapsedTime {
    [CmdletBinding()]
    Param (
        [Parameter(Mandatory)]
        [timespan]$Duration
    )

    "{0:00}:{1:00}:{2:00}" -f [math]::Floor($Duration.TotalHours), $Duration.Minutes, $Duration.Seconds
}

# --- Start of main script ---
# Connect to the Microsoft Graph using the Microsoft Graph PowerShell SDK. The script needs the following application permissions:
[array]$RequiredApplicationPermissions = "Group.ReadBasic.All", "Reports.Read.All", "User.Read.All", "GroupMember.Read.All", `
    "Sites.Read.All", "Organization.Read.All", "Group-Conversation.Read.All", "ReportSettings.ReadWrite.All", `
    "Team.ReadBasic.All"

# The values for the Entra ID app registration, tenant identifier, and the thumbprint of the certificate uploaded to
# the Entra ID app registration will differ for you. These values are only for demonstration purposes. Make sure that 
# you create an app registration, assign consent for the required application permissions, upload an X.509 
# certificate to the app, and insert the correct values (available from Entra ID) here before attempting to run 
# the script.
$AppId = "a28e1143-88e3-492b-bf82-24c4a47ada63"
$TenantId = "a662313f-14fc-43a2-9a7a-d2e27f4f3478"
$CertificateThumbprint = 'A43876D6692CF5366FE872175B5CE27482774C26'

Connect-MgGraph -NoWelcome -AppId $AppId -TenantId $TenantId -CertificateThumbprint $CertificateThumbprint 

$GraphContext = Get-MgContext

If ($null -eq $GraphContext) {
    throw "Microsoft Graph connection failed."
}

If ($GraphContext.AuthType -ne "AppOnly" -or $GraphContext.TenantId -ne $TenantId -or $GraphContext.ClientId -ne $AppId) {
    throw "Expected an app-only Graph connection for the configured tenant and app."
}

$Version = "V6.0"
Write-Host ("Teams and Groups Activity Report {0} starting up..." -f $Version)
$ProgressPreference = 'SilentlyContinue'

Try {
    $OrgName = (Get-MgOrganization -ErrorAction Stop).displayName 
} Catch {
    throw ("Connected to Graph, but couldn't read organization data. Verify the app's admin-consented application 
    permissions to make sure that they include {0}. {1}" -f ($RequiredApplicationPermissions -join ', '), $($_.Exception.Message))
}

$WarningEmailDate = (Get-Date).AddDays(-365); $Today = (Get-Date)
$TeamsEnabled = $False; $ObsoleteSPOGroups = 0; $ObsoleteEmailGroups = 0; $ArchivedTeams = 0
$WarningEmailDate = (Get-Date).AddDays(-365)
$Headers = @{}
$Headers.Add("ConsistencyLevel", "Eventual")

# Check whether usage report data is obscured. We need clear information, so reset if the data is obscured
$ObfuscationChanged = $false
Try {
    $DisplayConcealedNames = (Get-MgAdminReportSetting -ErrorAction Stop).DisplayConcealedNames
} Catch {
    Write-Output "Unable to read setting for usage data concealment - check app permissions for ReportSettings.ReadWrite.All"
    break
}
If ($DisplayConcealedNames) {
    $Parameters = @{ displayConcealedNames = $False }
    Try {
        Update-MgAdminReportSetting -BodyParameter $Parameters -ErrorAction Stop
        $ObfuscationChanged = $true
    } Catch {
        Write-Host "Unable to update usage data concealment setting - exiting"
        Break
    }
}

$RunDate = Get-Date -format 'dd-MMM-yyyy HH:mm'
$S1 = Get-Date #Start of processing

# Retrieve Teams usage data
Write-Host "Retrieving Teams usage data"
$TeamsUsageHash = Get-TeamsStats

# Get Microsoft 365 Groups
Write-Host "Fetching a list of Microsoft 365 Groups..."
Try {
    [array]$Groups = Get-M365GroupsWithBatch -PageSize 500 | Sort-Object DisplayName
} Catch {
    Write-Host ("Error fetching groups - check that the app has the Group.ReadBasic.All permission. {0}" -f $_.Exception.Message)
    break
}

If ($Groups) {
    Write-Host ("Found {0} Microsoft 365 Groups in the tenant" -f $Groups.Count)
} Else {
    Write-Host "No Microsoft 365 Groups found in the tenant - exiting"
    Return
}
Write-Host "Creating list of SharePoint Online sites associated with Microsoft 365 Groups..."
# Get set of sites assocuated with groups
[array]$SPOSiteData = ForEach ($Group in $Groups) {
        Try {
            $Site = Get-MgGroupSite -GroupId $Group.Id -SiteId root -ErrorAction Stop
            [PSCustomObject]@{
                GroupId     = $Group.Id
                GroupName   = $Group.DisplayName
                SiteId      = $Site.Id
                SiteName    = $Site.DisplayName
                WebUrl      = $Site.WebUrl
            }
        } catch {
            # Group has no accessible SharePoint site
            Write-Host ("No SharePoint Online team site detected for group {0}" -f $Group.displayName)
        }
}

# Get SharePoint site usage data
Write-Host "Retrieving SharePoint Online site usage data..."
$TempFile = [System.IO.Path]::GetTempFileName()
Remove-Item -Path $TempFile -ErrorAction SilentlyContinue
$Uri = "https://graph.microsoft.com/v1.0/reports/getSharePointSiteUsageDetail(period='D180')"
Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputFilePath $TempFile

[array]$SPOUsage = Import-Csv -Path $TempFile -ErrorAction SilentlyContinue
If ($SPOUsage) {
    Write-Host "SharePoint Online usage data successfully retrieved..."
    Remove-Item -Path $TempFile -ErrorAction SilentlyContinue
} Else {
    Write-Host "Cannot retrieve SharePoint Online usage data"
}

# Build hash table to resolve SharePoint site identifier from the group identifier
$SPOSiteLookup = @{}
ForEach ($S in $SPOSiteData) {
    $SPOSiteLookup.Add([string]$S.GroupId, [string]$S.siteId)
}
# And a hash table to resolve SharePoint site URL from the site identifier
$SPOSiteURLLookUp = @{}
ForEach ($S in $SPOSiteData) {
    $SPOSiteURLLookUp.Add([string]$S.siteId, [string]$S.WebUrl)
}
# And a hash table to resolve SharePoint site identifer from the site URL
$SPOSiteIdLookUp = @{}
ForEach ($S in $SPOSiteData) {
    $SPOSiteIdLookUp.Add([string]$S.WebUrl, [string]$S.siteId)
}

# Build hashtable with SharePoint usage information per site
$DataTable = @{} 
ForEach ($Site in $SPOUsage) {
    If ($Site."Root Web Template" -eq "Group") {
        If ([string]::IsNullOrEmpty($Site."Last Activity Date")) { # No activity for this site 
            $LastActivityDate = $Null 
        } Else {
            $LastActivityDate = Get-Date($Site."Last Activity Date") -format g
            $LastActivityDate = $LastActivityDate.Split(" ")[0] 
        }
        $SiteDisplayName = $Site."Owner Display Name".IndexOf("Owners") # Extract site name
        If ($SiteDisplayName -ge 0) {
            $SiteDisplayName = $Site."Owner Display Name".SubString(0,$SiteDisplayName) 
        } Else { 
            $SiteDisplayName = $Site."Owner Display Name" 
        }
        $StorageUsed = [string]([math]::round($Site."Storage Used (Byte)"/1GB,2)) + " GB"
        # Fix inserted here because Microsoft has screwed up the SharePoint site usage API
        #$SiteData = Get-MgSite -SiteId $Site."Site Id" -ErrorAction SilentlyContinue
        # $SiteURL = $SiteData.WebUrl
        $SiteId = $Site."Site Id"
        $SingleSiteData = @{
            'DisplayName'      = $SiteDisplayName
            'SiteId'           = $SiteId
            'LastActivityDate' = $LastActivityDate
            'FileCount'        = $Site."File Count" 
            'StorageUsed'      = $StorageUsed 
        }
        # Update hash table with details of the site
        Try {
            $DataTable.Add([String]$SiteId,$SingleSiteData) 
        } Catch { # Error for some reason - it doesn't make much difference
            Write-Host ("Couldn't add details for site {0} to the DataTable - continuing" -f $SiteDisplayName)
        }
    }
}

$ProgressPreference = 'Continue'

$i = 0
$GroupsList = [System.Collections.Generic.List[Object]]::new()
ForEach ($Group in $Groups) { 
    $i++
    Write-Host ("Processing group {0} {1}/{2}" -f $Group.DisplayName, $i, $Groups.Count)  
    $GroupOwnerEmail = $Null; $OwnerNames = $Null 
    # Get Group Owners
    [array]$GroupOwners = Get-MgGroupOwner -GroupId $Group.Id
    If ($GroupOwners) {        
        $OwnerNames = $GroupOwners.additionalProperties.displayName-join ", " 
        $GroupOwnerEmail = $GroupOwners[0].additionalProperties.mail
    } Else { # ownerless group
        $OwnerNames = "No owners found"
        $GroupOwnerEMail = $null 
    }
    $Visibility  = $Group.Visibility
    $Description = $Group.Description
    $GroupLabel  = $Group.AssignedLabels.DisplayName
    # Get SharePoint site URL
    $SPOSiteId = $SPOSiteLookup[$Group.Id]
    $SPOLastDateActivity = $Null
    $SPOUsageDataAvailable = $false
    # Find the default document library for the site
    Try {
        $Doclib = Get-MgSiteDefaultDrive -SiteId $SPOSiteId -ErrorAction Stop
    } Catch {
        Write-Host ("Error fetching document library for group {0} - continuing" -f $Group.DisplayName)
        $Doclib = $Null
    }

    $SharePointDocLib = $null
    If (($DocLib.id) -and ($DocLib.DriveType -eq "documentLibrary")) { 
        $SiteURL = $SPOSiteURLLookUp[$SPOSiteId]
        $SharePointDocLib = "{0}/{1}" -f $SiteURL, $Doclib.Name
        $ShortSiteId = $SPOSiteId.Split(",")[1]
        $SPOData = $DataTable[$ShortSiteId]
        If ($SPOData) {
            $SPOUsageDataAvailable = $true
            If ($SPOData.LastActivityDate) {
                $SPOLastDateActivity = Get-Date $SPOData.LastActivityDate -format 'dd-MMM-yyyy'
            }
            $SPOStorageUsed = $SPOData.StorageUsed
            $SPOFileCount = $SPOData.FileCount
        } Else {
            $SPOLastDateActivity = $null
            $SPOStorageUsed = "N/A"
            $SPOFileCount = "N/A"
        }
    } Else {  
        $SiteURL = $null
        $SPOData = $null
        $SPOLastDateActivity = $null
        $SPOStorageUsed = "N/A"
        $SPOFileCount = "N/A"
    } 

    # Get Member and Guest member counts
    $Uri = "https://graph.microsoft.com/V1.0/groups/" + $Group.Id + "/Members/Microsoft.Graph.User/`$count?`$filter=UserType eq 'Guest'"
    Try {
        $GuestMemberCount = Invoke-MgGraphRequest -Uri $Uri -Method Get -Headers $Headers -ErrorAction Stop
    } Catch {
        $GuestMemberCount = 0
        Write-Output ("Can't cound the guest members in the {0} group. Check that the app has the GroupMember.Read.All permission" -f $Group.displayName)
    }

    $Uri = "https://graph.microsoft.com/V1.0/groups/" + $Group.Id + "/Members/Microsoft.Graph.User/`$count?`$filter=UserType eq 'Member'"
    Try {
        $GroupMemberCount = Invoke-MgGraphRequest -Uri $Uri -Method Get -Headers $Headers -ErrorAction Stop
    } Catch {
        $GroupMemberCount = 0
        Write-Output ("Unable to count tenant members for the {0} group" -f $Group.displayName)
    }
    
    If ($Group.resourceBehaviorOptions -eq "CalendarMemberReadOnly") {
        $GroupType = "Yammer group" 
    } Else {
        $GroupType = "Outlook group"
    }
    # Update list with group information
    $ReportLine = [PSCustomObject][Ordered]@{
        DisplayName      = $Group.DisplayName
        ObjectId         = $Group.Id
        ManagedBy        = $OwnerNames
        GroupContact     = $GroupOwnerEmail
        GroupMembers     = $GroupMemberCount
        GuestMembers     = $GuestMemberCount
        HasOwners        = [bool]$GroupOwners
        SharePointURL    = $SiteURL
        SharePointDocLib = $SharePointDocLib
        SPOUsageDataAvailable = $SPOUsageDataAvailable
        LastSPOActivity  = $SPOLastDateActivity
        SPOStorageUsed   = $SPOStorageUsed
        SPOFileCount     = $SPOFileCount
        WhenCreated      = Get-Date ($Group.createdDateTime) -format 'dd-MMM-yyyy HH:mm'
        WhenRenewed      = Get-Date ($Group.renewedDateTime) -format 'dd-MMM-yyyy HH:mm'
        Visibility       = $Visibility
        Description      = $Description
        Label            = $GroupLabel 
        GroupType        = $GroupType
    }
    $GroupsList.Add($ReportLine) 
} 

Write-Host "Getting information about team-enabled groups..."
# Get Teams
$TeamsHash = @{}    
Try {
    # Because we have already fetched Microsoft 365 groups, using a client-side filter is the most efficient way 
    # to fetch the set of teams, especially in large tenants. If it's felt necessary to ask the Graph to find the
    # set of teams, use the Get-MgTeam command.
    [array]$Teams = $Groups | Where-Object {$_.ResourceProvisioningOptions -eq 'Team'}
    # [array]$Teams = Get-MgTeam -All -ErrorAction Stop
    Write-Host ("Found {0} Teams out of {1} Microsoft 365 groups" -f $Teams.count, $Groups.count)
} Catch {
    Write-Host "Error fetching Teams from the tenant - continuing without Teams data"
}
# Create hash table for quick look up against Teams
If ($Teams)  {
    $Teams.ForEach( {
        $TeamsHash.Add($_.Id, $_.DisplayName) } )
}

# All groups and teams found...
If (!$Groups.Count) {
    Write-Host "No Microsoft 365 Groups can be found - exiting"; break
}
If (!$Teams.Count) {
    Write-Host "No Teams found in the tenant - continuing..." 
}

$S2 = Get-Date # End of fetching
Clear-Host

$FetchDuration = $S2 - $S1
Write-Host ("Fetching data for {0} Microsoft 365 Groups took {1}" -f $Groups.Count, (Format-ElapsedTime -Duration $FetchDuration))
Write-Host "Now building the report..."

# Set up progress bar and create output list
$GroupNumber = 0
$Report = [System.Collections.Generic.List[Object]]::new() 
[int]$ArchivedTeams = 0

# Main loop
ForEach ($G in $GroupsList ) { 
    $GroupNumber++
    $GroupType = $G.GroupType
    $DisplayName = $G.DisplayName
    $LastItemAddedtoTeamsOutput = $null
    $DaysSinceLastSPOActivity = $null
    $TeamArchived = $false
    $TeamDetails = $null
    $SPOStatus = "SPO: OK"; $MailboxStatus = "Mbx: OK"; $TeamsStatus = "Teams: OK"
    $PSStyle.Progress.View = 'Classic'
    Write-Progress -Activity "Analyzing Microsoft 365 groups" -Status ("Group {0} of {1}: {2}" -f $GroupNumber, $Groups.Count, $DisplayName) `
        -PercentComplete ([math]::Round(100 * $GroupNumber / $Groups.Count)) -ProgressAction Continue

    $ObsoleteReportLine = $DisplayName
    $NumberWarnings = 0;   $NumberofChats = 0;  $TeamsEnabled = $False;  [string]$LastItemAddedtoTeams = "N/A";  $ObsoleteReportLine = $Null
     
    # Group Age
    $GroupAge = (New-TimeSpan -Start $G.WhenCreated -End $Today).Days
    # Team-enabled or not?
    $GroupIsTeamEnabled = $False
    If ($TeamsHash.ContainsKey($G.ObjectId) -eq $True) {
        $GroupIsTeamEnabled = $True
    }

    If ($GroupIsTeamEnabled -eq $False -and $G.GroupType -ne "Yammer group") { 
    # Not a Teams-enabled group and not a Yammer, so check the conversations in the group Inbox.
        Try {  
            $ConversationCount = Get-MgGroupConversationCount -GroupId $G.ObjectId
        } Catch {
            Write-Host ("Can't read conversations from the group mailbox for {0} - continuing." -f $G.DisplayName)
            $ConversationCount = 0
        }
        If ($ConversationCount -eq 0) {
            $LastConversationOutput = "No items found"
            [System.Nullable[datetime]]$LastConversation = $null
        } Else {
            $NewestItem = Get-MgGroupConversation -GroupId $G.ObjectId -Top 1
            $LastConversation = $NewestItem.LastDeliveredDateTime    
            $LastConversationOutput = Get-Date $LastConversation -format 'dd-MMM-yyyy HH:mm'   
        }
    
        If ($LastConversation -le $WarningEmailDate) {
            # Write-Host "Last conversation item created in" $G.DisplayName "was" $LastConversation "-> Obsolete?"
            $ObsoleteReportLine = ("Last Outlook conversation dated {0}." -f $LastConversation)
            $MailboxStatus = "Group Inbox Not Recently Used"
            $ObsoleteEmailGroups++
            $NumberWarnings++ 
        } Else { # Some conversations exist - but if there are fewer than 20, we should flag this...
            If ($ConversationCount -lt 20) {
                $ObsoleteReportLine = $ObsoleteReportLine + "Only " + $ConversationCount + " Outlook conversation item(s) found."
                $MailboxStatus = "Low number of conversations"
                $NumberWarnings++
            }
        }
    } ElseIf ($G.GroupType -eq "Yammer group") { 
        $ConversationCount = 0
        $LastConversation = $null
        $DisplayName = ("{0} (Viva Engage group)" -f $DisplayName)
        $LastConversationOutput = $null
    } Else {
        $LastConversation = $null
        $ConversationCount = 0
        $LastConversationOutput = $null
  } 

# Check for activity in the group's SharePoint site
   $SPOFileCount = 0; $SPOStorageUsed = "N/A"; $SPOLastActivityDate = $null; $DaysSinceLastSPOActivity = $null
    If ($Null -ne $G.SharePointURL) {    
        $SPOFileCount = $G.SPOFileCount
        $SPOStorageUsed = $G.SPOStorageUsed
        $SPOLastActivityDate = $G.LastSPOActivity 
        If ($G.SPOUsageDataAvailable) {
            If ($Null -ne $SPOLastActivityDate) {
                $DaysSinceLastSPOActivity = (New-TimeSpan -Start $SPOLastActivityDate -End $Today).Days 
            } Else {
                $DaysSinceLastSPOActivity = 181
            }
        }
    } Else { # The SharePoint document library URL is blank, so the document library was never created for this group
        $ObsoleteReportLine = $ObsoleteReportLine + " SharePoint document library never created."
        $SPOStatus = "SPO: No document library found" 
    }

    If ($null -ne $DaysSinceLastSPOActivity -and $DaysSinceLastSPOActivity -gt 90) { 
        $ObsoleteSPOGroups++; $ObsoleteReportLine = $ObsoleteReportLine + " No SPO activity detected in the last 90 days." 
        $NumberWarnings++
        $SPOStatus = "SPO: No activity detected in site"
    }   

    # Generate warnings for SPO 
    If ([string]::IsNullOrWhiteSpace($G.SharePointDocLib)) {
        $SPOStatus = "SPO: No accessible document library"
        $NumberWarnings++
    }

    # Write-Host "Processing" $G.DisplayName
    # If the group is team-enabled, find the date of the last Teams conversation compliance record
    $TeamsUsageAvailable = $false
    $TeamsActivityStatus = $null

    If ($GroupIsTeamEnabled) {
        $GroupType = "Teams"
        $TeamsEnabled = $true
        $ThisTeamData = $null

        If ($null -ne $TeamsUsageHash) {
            $ThisTeamData = $TeamsUsageHash[$G.ObjectId]
        }

        If ($null -eq $ThisTeamData) {
            $NumberOfChats = "N/A"
            $DaysSinceLastTeamsActivity = $null
            $LastItemAddedToTeams = $null
            $LastItemAddedToTeamsOutput = $null
            $TeamsActivityStatus = "Usage data unavailable"
            $TeamsStatus = "Teams: Usage data unavailable"
        } Else {
            $TeamsUsageAvailable = $true
            $NumberOfChats = [int]$ThisTeamData.Posts + [int]$ThisTeamData.Replies

            If ([string]::IsNullOrWhiteSpace($ThisTeamData.LastActivity) -or
                $ThisTeamData.LastActivity -eq "More than 180 days ago") {
                $DaysSinceLastTeamsActivity = 181
                $TeamsActivityStatus = "No activity reported in the last 180 days"
                $LastItemAddedToTeams = $null
                $LastItemAddedToTeamsOutput = $null
            } Else {
                $LastActivityDate = Get-Date $ThisTeamData.LastActivity
                $LastItemAddedToTeams = $LastActivityDate
                $LastItemAddedToTeamsOutput = Get-Date $LastActivityDate -Format "dd-MMM-yyyy"
                $DaysSinceLastTeamsActivity = (New-TimeSpan -Start $LastActivityDate -End $Today).Days
            }
        }
    } Else {
        $NumberOfChats = "N/A"
        $DaysSinceLastTeamsActivity = $null
        $LastItemAddedToTeams = $null
        $LastItemAddedToTeamsOutput = $null
    }   

    If ($TeamsUsageAvailable) {
        If ($NumberOfChats -lt 20) {
            $NumberWarnings++
            $TeamsStatus = "Low number of Teams conversations"
        }
        If ($DaysSinceLastTeamsActivity -gt 90) {
            $NumberWarnings++
            If ($TeamsActivityStatus) {
                $TeamsStatus = ("{0}; {1}" -f $TeamsStatus, $TeamsActivityStatus)
            } Else {
                $TeamsStatus = ("{0} last item added {1} days ago" -f $TeamsStatus, $DaysSinceLastTeamsActivity)
            }
        }
    }

   # Discover if team is archived
    If ($TeamsEnabled -eq $True) {
        Try {
            $TeamDetails = Get-MgTeam -TeamId $G.ObjectId -Property Id, DisplayName, IsArchived -ErrorAction Stop
        } Catch {
            $TeamArchived = $null
            Out-Null
        }
        If ([string]::IsNullOrWhitespace($TeamDetails)) {
            Write-Host ("Error reading team details for {0} ({1})" -f $G.displayName, $G.ObjectId)
            Write-Host "Check the Teams admin center for this team - it might be deleted but still shows up in the teams list"
        } Else {
            Switch ($TeamDetails.IsArchived) {
                $False { 
                    $DisplayName = $G.DisplayName 
                }
                $True { 
                    $DisplayName = $G.DisplayName + " (Archived team)" 
                    $TeamArchived = $true
                    $ArchivedTeams++
                }
            }
        }
   }
# End of Processing Teams data

    # Calculate status
    $Status = $MailboxStatus,$SpoStatus,$TeamsStatus -join ", "
    $OverallStatus = "Pass"
    If ($NumberWarnings -gt 1) { $OverallStatus = "Issues"}
    If ($NumberWarnings -gt 2) { $OverallStatus = "Fail" }
    
    # Generate a line for this group and store it in the report
    $ReportLine = [PSCustomObject][Ordered]@{
        GroupName               = $DisplayName
        GroupId                 = $G.ObjectId
        ManagedBy               = $G.ManagedBy
	    ContactEmail            = $G.GroupContact
        Visibility              = $G.Visibility
        Members                 = $G.GroupMembers
        "External Guests"       = $G.GuestMembers
        "Has Owners"            = $G.HasOwners
        Description             = $G.Description
        "Sensitivity Label"     = $G.Label
        "Team Enabled"          = $TeamsEnabled
        "Last Teams message"    = $LastItemAddedtoTeamsOutput
        "Number Teams messages" = $NumberOfChats
        "Days since last Teams activity" = $DaysSinceLastTeamsActivity
        "Teams status"          = $TeamsActivityStatus
        "Team archive status"   = $TeamArchived
        "Last Email Inbox"      = $LastConversationOutput
        "Number Email Inbox"    = $ConversationCount
        "Last SPO Activity"     = $SPOLastActivityDate
        "SPO Storage Used (GB)" = $SPOStorageUsed
        "Number SPO Files"      = $SPOFileCount
	    "SPO Site URL"          = $G.SharePointURL
        "Date Created"          = $G.WhenCreated
        "Days Old"              = $GroupAge       
        NumberWarnings          = $NumberWarnings
        Status                  = $Status
        "Overall Result"        = $OverallStatus 
    }
    $Report.Add($ReportLine)  

# # Debug lines
# $TotalSeconds = [math]::round(($S3-$S2).TotalSeconds,2)
# $SecondsPerGroup = [math]::round(($TotalSeconds/$GroupNumber),2)
# Write-Host "Processed" $GroupNumber "groups in" $TotalSeconds "- Currently processing at" $SecondsPerGroup "seconds per group"
#End of main loop
}

$S3 = Get-Date
Write-Progress -Activity "Analyzing Microsoft 365 groups" -Completed
$OverallElapsed = $S3 - $S1

# All usage data is read, so if necessary, reset tenant obfuscation settings to True
If ($ObfuscationChanged) {
    If ((Get-MgAdminReportSetting).DisplayConcealedNames -eq $False) {
       $Parameters = @{ displayConcealedNames = $True }
       Update-MgAdminReportSetting -BodyParameter $Parameters
    }
}

If ($Teams.Count -gt 0) { # We have some teams, so we can calculate a percentage of Team-enabled groups
    $PercentTeams = ($Teams.Count/$Groups.Count)
    $PercentTeams = ($PercentTeams).tostring("P") }
Else {
    $PercentTeams = "No teams found" 
}

# Create the HTML report
$HtmlReportFile = ((New-Object -ComObject Shell.Application).Namespace('shell:Downloads').Self.Path) + "\GroupsActivityReport.html"
If (Test-Path $HtmlReportFile) {
    Remove-Item $HtmlReportFile -ErrorAction SilentlyContinue
}

$HtmlReportData = foreach ($Line in $Report) {
    $HtmlLine = [ordered]@{}
    foreach ($Property in $Line.PSObject.Properties) {
        $Value = $Property.Value
        If ($Property.Name -in @("Last Teams message", "Last SPO Activity", "Date Created") -and
            -not [string]::IsNullOrWhiteSpace([string]$Value)) {
            $DateFormat = If ($Property.Name -eq "Date Created") { "dd-MMM-yyyy HH:mm" } Else { "dd-MMM-yyyy" }
            $DateValue = [datetime]::ParseExact(
                [string]$Value,
                $DateFormat,
                [System.Globalization.CultureInfo]::CurrentCulture
            )
            $Value = If ($Property.Name -eq "Date Created") {
                $DateValue.ToString("yyyy-MM-ddTHH:mm:ss", [System.Globalization.CultureInfo]::InvariantCulture)
            } Else {
                $DateValue.ToString("yyyy-MM-dd", [System.Globalization.CultureInfo]::InvariantCulture)
            }
        }
        $HtmlLine[$Property.Name] = $Value
    }
    [PSCustomObject]$HtmlLine
}
$ReportJson = ConvertTo-Json -InputObject @($HtmlReportData) -Depth 5 -Compress
$ReportJson = $ReportJson.Replace('<', '\u003c').Replace('>', '\u003e').Replace('&', '\u0026')

$HtmlTemplate = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Microsoft 365 Groups and Teams Activity Dashboard</title>
<style>
:root {
    color-scheme: light;
    font-family: "Segoe UI", Arial, sans-serif;
    color: #202a36;
    background: #f3f6fa;
}
* { box-sizing: border-box; }
body { margin: 0; min-width: 320px; }
header { padding: 28px clamp(18px, 4vw, 56px); color: white; background: #142c4e; }
header h1 { margin: 0 0 8px; font-size: clamp(24px, 3vw, 34px); font-weight: 600; }
header p { margin: 0; color: #d3deec; }
main { max-width: 1500px; margin: auto; padding: 24px clamp(14px, 3vw, 40px) 48px; }
.cards { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 14px; margin-bottom: 20px; }
.card, .panel { background: white; border: 1px solid #dce3ec; border-radius: 10px; box-shadow: 0 2px 8px #172b4d0d; }
.card { padding: 18px; }
.card span { display: block; color: #59697d; font-size: 13px; }
.card strong { display: block; margin-top: 7px; font-size: 28px; }
.panel { margin-bottom: 18px; padding: 18px; }
.panel h2 { margin: 0 0 14px; font-size: 18px; }
.filters { display: grid; grid-template-columns: minmax(220px, 2fr) repeat(4, minmax(150px, 1fr)); gap: 12px; align-items: end; }
label { display: grid; gap: 6px; color: #48586b; font-size: 13px; font-weight: 600; }
input, select, button { font: inherit; }
input, select { width: 100%; min-height: 40px; padding: 8px 10px; border: 1px solid #aebaca; border-radius: 6px; background: white; color: #202a36; }
.status-bar { display: flex; overflow: hidden; min-height: 14px; border-radius: 8px; background: #e8edf3; }
.status-bar span { min-width: 0; transition: width .2s ease; }
.status-legend { display: flex; flex-wrap: wrap; gap: 16px; margin-top: 10px; color: #59697d; font-size: 13px; }
.dot { display: inline-block; width: 9px; height: 9px; margin-right: 5px; border-radius: 50%; }
.pass { background: #218739; }
.issues { background: #cc8500; }
.fail { background: #c23b3b; }
.unknown { background: #76869a; }
.table-wrap { overflow: auto; }
table { width: 100%; border-collapse: collapse; font-size: 13px; }
th, td { padding: 11px 10px; border-bottom: 1px solid #e4e9ef; text-align: left; vertical-align: middle; white-space: nowrap; }
th { position: sticky; top: 0; background: #f5f7fa; color: #46576c; }
th button { padding: 0; border: 0; background: transparent; color: inherit; font-weight: 700; cursor: pointer; }
tbody tr:hover { background: #f7faff; }
.link-button { padding: 0; border: 0; background: transparent; color: #0759a5; text-align: left; cursor: pointer; }
.link-button:hover { text-decoration: underline; }
.badge { display: inline-block; padding: 4px 8px; border-radius: 999px; background: #edf1f5; }
.badge.pass { color: #176b2c; background: #e5f4e9; }
.badge.issues { color: #805300; background: #fff2d6; }
.badge.fail { color: #982d2d; background: #fde8e8; }
.badge.unknown { color: #4d5b6b; background: #edf1f5; }
.table-footer { display: flex; justify-content: space-between; align-items: center; gap: 12px; padding-top: 14px; color: #59697d; font-size: 13px; }
.pager { display: flex; gap: 8px; }
.pager button { padding: 7px 12px; border: 1px solid #aebaca; border-radius: 6px; background: white; cursor: pointer; }
.pager button:disabled { opacity: .45; cursor: default; }
.details { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 12px 20px; margin: 0; }
.details div { min-width: 0; }
.details dt { color: #59697d; font-size: 12px; }
.details dd { margin: 4px 0 0; overflow-wrap: anywhere; }
.details a { color: #0759a5; }
.empty { padding: 28px; color: #59697d; text-align: center; }
footer { color: #657487; font-size: 12px; text-align: center; }
@media (max-width: 760px) {
    .filters { grid-template-columns: 1fr 1fr; }
    .table-footer { align-items: flex-start; flex-direction: column; }
}
@media (max-width: 440px) { .filters { grid-template-columns: 1fr; } }
</style>
</head>
<body>
<header>
    <h1>Microsoft 365 Groups and Teams Activity</h1>
    <p>Generated for __ORG_NAME__ on __RUN_DATE__ · Report Code __VERSION__</p>
</header>
<main>
    <section class="cards" aria-label="Report summary">
        <div class="card"><span>Groups scanned</span><strong id="total-groups">0</strong></div>
        <div class="card"><span>Teams-enabled groups</span><strong id="teams-groups">0</strong></div>
        <div class="card"><span>Archived Teams</span><strong id="archived-teams">0</strong></div>
        <div class="card"><span>Groups with warnings</span><strong id="warning-groups">0</strong></div>
    </section>
    <section class="panel" aria-labelledby="results-heading">
        <h2 id="results-heading">Overall results</h2>
        <div id="status-bar" class="status-bar" role="img" aria-label="Overall result breakdown"></div>
        <div id="status-legend" class="status-legend"></div>
    </section>
    <section class="panel filters" aria-label="Group filters">
        <label>Search groups
            <input id="search" type="search" placeholder="Name, ID, owner, or description">
        </label>
        <label>Overall result
            <select id="result-filter">
                <option value="">All results</option>
                <option>Pass</option><option>Issues</option><option>Fail</option>
            </select>
        </label>
        <label>Teams
            <select id="team-filter">
                <option value="">All groups</option>
                <option value="yes">Teams-enabled</option>
                <option value="no">Not Teams-enabled</option>
            </select>
        </label>
        <label>Team archive status
            <select id="archive-filter">
                <option value="">All archive states</option>
                <option value="archived">Archived</option>
                <option value="active">Not archived</option>
                <option value="unknown">Unknown</option>
            </select>
        </label>
        <label>Group owners
            <select id="owner-filter">
                <option value="">All groups</option>
                <option value="yes">Has owners</option>
                <option value="no">No owners</option>
            </select>
        </label>
    </section>
    <section class="panel" aria-label="Groups table">
        <div class="table-wrap">
            <table>
                <thead><tr>
                    <th><button data-sort="GroupName">Group</button></th>
                    <th><button data-sort="Overall Result">Result</button></th>
                    <th><button data-sort="Team Enabled">Team</button></th>
                    <th><button data-sort="Team archive status">Teams archive status</button></th>
                    <th><button data-sort="Members">Members</button></th>
                    <th><button data-sort="External Guests">Guests</button></th>
                    <th><button data-sort="Number Teams messages">Teams messages</button></th>
                    <th><button data-sort="Last Teams message">Last Teams activity</button></th>
                    <th><button data-sort="Last SPO Activity">Last SharePoint activity</button></th>
                </tr></thead>
                <tbody id="group-rows"></tbody>
            </table>
        </div>
        <div class="table-footer">
            <span id="row-count" aria-live="polite"></span>
            <div class="pager">
                <button id="previous-page" type="button">Previous</button>
                <span id="page-number"></span>
                <button id="next-page" type="button">Next</button>
            </div>
        </div>
    </section>
    <section id="group-details" class="panel" hidden aria-live="polite">
        <h2 id="details-heading">Group details</h2>
        <dl id="details-content" class="details"></dl>
    </section>
    <footer>Report created for __ORG_NAME__ · __GROUP_COUNT__ groups · Teams-enabled: __TEAMS_COUNT__ (__TEAMS_PERCENT__)</footer>
</main>
<script id="report-data" type="application/json">__REPORT_DATA__</script>
<script>
'use strict';
const groups = JSON.parse(document.getElementById('report-data').textContent);
const pageSize = 50;
let currentPage = 0;
let sortKey = 'GroupName';
let sortDirection = 1;
let visibleGroups = [];

const byId = id => document.getElementById(id);
const escapeHtml = value => String(value ?? '').replace(/[&<>"']/g, char => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
}[char]));
const displayValue = value => value === null || value === undefined || value === '' ? '—' : String(value);

function formatReportDate(value, includeTime = false) {
    if (!value) return '—';
    const dateOnly = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
    const date = dateOnly
        ? new Date(Number(dateOnly[1]), Number(dateOnly[2]) - 1, Number(dateOnly[3]))
        : new Date(value);
    if (!Number.isFinite(date.getTime())) return String(value);
    const options = { day: '2-digit', month: 'short', year: 'numeric' };
    if (includeTime) {
        options.hour = '2-digit';
        options.minute = '2-digit';
    }
    return new Intl.DateTimeFormat(undefined, options).format(date);
}

function resultClass(value) {
    const result = String(value || '').toLowerCase();
    return result === 'pass' || result === 'issues' || result === 'fail' ? result : 'unknown';
}

function setSummary() {
    const teams = groups.filter(group => group['Team Enabled'] === true).length;
    const archived = groups.filter(group => group['Team Enabled'] === true && group['Team archive status'] === true).length;
    const warnings = groups.filter(group => Number(group.NumberWarnings) > 0).length;
    byId('total-groups').textContent = groups.length.toLocaleString();
    byId('teams-groups').textContent = teams.toLocaleString();
    byId('archived-teams').textContent = archived.toLocaleString();
    byId('warning-groups').textContent = warnings.toLocaleString();

    const results = ['Pass', 'Issues', 'Fail'];
    const counts = results.map(result => groups.filter(group => group['Overall Result'] === result).length);
    const bar = byId('status-bar');
    const legend = byId('status-legend');
    results.forEach((result, index) => {
        const segment = document.createElement('span');
        segment.className = resultClass(result);
        segment.style.width = groups.length ? `${counts[index] / groups.length * 100}%` : '0%';
        segment.title = `${result}: ${counts[index]}`;
        bar.appendChild(segment);
        const item = document.createElement('span');
        item.innerHTML = `<i class="dot ${resultClass(result)}"></i>${escapeHtml(result)}: ${counts[index].toLocaleString()}`;
        legend.appendChild(item);
    });
}

function getFilteredGroups() {
    const search = byId('search').value.trim().toLocaleLowerCase();
    const result = byId('result-filter').value;
    const team = byId('team-filter').value;
    const archive = byId('archive-filter').value;
    const owners = byId('owner-filter').value;
    const filtered = groups.filter(group => {
        if (result && group['Overall Result'] !== result) return false;
        if (team === 'yes' && group['Team Enabled'] !== true) return false;
        if (team === 'no' && group['Team Enabled'] !== false) return false;
        if (archive === 'archived' && !(group['Team Enabled'] === true && group['Team archive status'] === true)) return false;
        if (archive === 'active' && !(group['Team Enabled'] === true && group['Team archive status'] === false)) return false;
        if (archive === 'unknown' && !(group['Team Enabled'] === true && group['Team archive status'] == null)) return false;
        if (owners === 'yes' && group['Has Owners'] !== true) return false;
        if (owners === 'no' && group['Has Owners'] !== false) return false;
        if (search && !Object.values(group).some(value => String(value ?? '').toLocaleLowerCase().includes(search))) return false;
        return true;
    });

    return filtered.sort((left, right) => {
        const a = left[sortKey];
        const b = right[sortKey];
        if (a == null || a === '') return b == null || b === '' ? 0 : 1;
        if (b == null || b === '') return -1;
        if (['Last Teams message', 'Last SPO Activity', 'Date Created'].includes(sortKey)) {
            const dateA = Date.parse(a);
            const dateB = Date.parse(b);
            if (Number.isFinite(dateA) && Number.isFinite(dateB)) return (dateA - dateB) * sortDirection;
        }
        if (typeof a === 'number' && typeof b === 'number') return (a - b) * sortDirection;
        if (typeof a === 'boolean' && typeof b === 'boolean') return (Number(a) - Number(b)) * sortDirection;
        if (['Members', 'External Guests', 'Number Teams messages'].includes(sortKey)) {
            const numberA = Number(a);
            const numberB = Number(b);
            if (Number.isFinite(numberA) && Number.isFinite(numberB)) return (numberA - numberB) * sortDirection;
        }
        return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' }) * sortDirection;
    });
}

function safeSiteLink(value) {
    if (!value) return '—';
    try {
        const url = new URL(value);
        if (url.protocol === 'https:') {
            return `<a href="${escapeHtml(url.href)}" target="_blank" rel="noopener noreferrer">${escapeHtml(value)}</a>`;
        }
    } catch { }
    return escapeHtml(value);
}

function showDetails(group) {
    const fields = [
        ['Group ID', 'GroupId'], ['Description', 'Description'], ['Managed by', 'ManagedBy'],
        ['Contact email', 'ContactEmail'], ['Visibility', 'Visibility'], ['Teams-enabled', 'Team Enabled'],
        ['Members', 'Members'],
        ['External guests', 'External Guests'], ['Sensitivity label', 'Sensitivity Label'],
        ['Created', 'Date Created'], ['Group age (days)', 'Days Old'],
        ['Teams messages', 'Number Teams messages'], ['Last Teams activity', 'Last Teams message'],
        ['Team archive status', 'Team archive status'], ['Last email inbox activity', 'Last Email Inbox'],
        ['Last SharePoint activity', 'Last SPO Activity'], ['SharePoint storage', 'SPO Storage Used (GB)'],
        ['SharePoint files', 'Number SPO Files'], ['SharePoint site', 'SPO Site URL'],
        ['Status', 'Status'], ['Overall result', 'Overall Result']
    ];
    byId('details-heading').textContent = group.GroupName || 'Group details';
    byId('details-content').innerHTML = fields.map(([label, key]) => {
        const value = group[key];
        let rendered;
        if (key === 'SPO Site URL') {
            rendered = safeSiteLink(value);
        } else if (key === 'Team archive status') {
            const archiveStatus = group['Team Enabled'] !== true ? 'Not applicable'
                : value === true ? 'Archived'
                : value === false ? 'Not archived'
                : 'Unknown';
            rendered = escapeHtml(archiveStatus);
        } else if (['Date Created', 'Last Teams message', 'Last SPO Activity'].includes(key)) {
            rendered = escapeHtml(formatReportDate(value, key === 'Date Created'));
        } else {
            rendered = escapeHtml(displayValue(value));
        }
        return `<div><dt>${escapeHtml(label)}</dt><dd>${rendered}</dd></div>`;
    }).join('');
    byId('group-details').hidden = false;
    byId('group-details').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

function renderTable() {
    visibleGroups = getFilteredGroups();
    const pageCount = Math.max(1, Math.ceil(visibleGroups.length / pageSize));
    currentPage = Math.min(currentPage, pageCount - 1);
    const start = currentPage * pageSize;
    const pageRows = visibleGroups.slice(start, start + pageSize);
    const body = byId('group-rows');

    if (pageRows.length === 0) {
        body.innerHTML = '<tr><td class="empty" colspan="9">No groups match these filters.</td></tr>';
    } else {
        body.innerHTML = pageRows.map((group, index) => {
            const result = group['Overall Result'] || 'Unknown';
            const team = group['Team Enabled'] === true;
            const archived = group['Team archive status'];
            const archiveLabel = !team ? '—' : archived === true ? 'Archived' : archived === false ? 'Not archived' : 'Unknown';
            return `<tr>
                <td><button class="link-button" data-detail="${start + index}">${escapeHtml(group.GroupName || 'Unnamed group')}</button></td>
                <td><span class="badge ${resultClass(result)}">${escapeHtml(result)}</span></td>
                <td>${team ? 'Yes' : 'No'}</td>
                <td>${escapeHtml(archiveLabel)}</td>
                <td>${escapeHtml(displayValue(group.Members))}</td>
                <td>${escapeHtml(displayValue(group['External Guests']))}</td>
                <td>${escapeHtml(displayValue(group['Number Teams messages']))}</td>
                <td>${escapeHtml(formatReportDate(group['Last Teams message']))}</td>
                <td>${escapeHtml(formatReportDate(group['Last SPO Activity']))}</td>
            </tr>`;
        }).join('');
    }

    byId('row-count').textContent = `Showing ${visibleGroups.length ? start + 1 : 0}–${Math.min(start + pageSize, visibleGroups.length)} of ${visibleGroups.length.toLocaleString()} groups`;
    byId('page-number').textContent = `Page ${currentPage + 1} of ${pageCount}`;
    byId('previous-page').disabled = currentPage === 0;
    byId('next-page').disabled = currentPage >= pageCount - 1;
}

function resetAndRender() {
    currentPage = 0;
    renderTable();
}

byId('search').addEventListener('input', resetAndRender);
byId('result-filter').addEventListener('change', resetAndRender);
byId('team-filter').addEventListener('change', resetAndRender);
byId('archive-filter').addEventListener('change', resetAndRender);
byId('owner-filter').addEventListener('change', resetAndRender);
byId('previous-page').addEventListener('click', () => { currentPage--; renderTable(); });
byId('next-page').addEventListener('click', () => { currentPage++; renderTable(); });
byId('group-rows').addEventListener('click', event => {
    const button = event.target.closest('[data-detail]');
    if (button) showDetails(visibleGroups[Number(button.dataset.detail)]);
});
document.querySelectorAll('[data-sort]').forEach(button => {
    button.addEventListener('click', () => {
        const nextKey = button.dataset.sort;
        sortDirection = sortKey === nextKey ? -sortDirection : 1;
        sortKey = nextKey;
        renderTable();
    });
});
setSummary();
renderTable();
</script>
</body>
</html>
'@

$HtmlReport = $HtmlTemplate.
    Replace('__ORG_NAME__', [System.Net.WebUtility]::HtmlEncode([string]$OrgName)).
    Replace('__RUN_DATE__', [System.Net.WebUtility]::HtmlEncode([string]$RunDate)).
    Replace('__VERSION__', [System.Net.WebUtility]::HtmlEncode([string]$Version)).
    Replace('__GROUP_COUNT__', [string]$Groups.Count).
    Replace('__TEAMS_COUNT__', [string]$Teams.Count).
    Replace('__TEAMS_PERCENT__', [System.Net.WebUtility]::HtmlEncode([string]$PercentTeams)).
    Replace('__REPORT_DATA__', $ReportJson)
$HtmlReport | Out-File $HtmlReportFile  -Encoding utf8

$Report | Out-GridView
# Summary note
Clear-Host
Write-Host " "
Write-Host "Results - Teams and Microsoft 365 Groups Activity Report" $Version
Write-Host "-------------------------------------------------------------"
Write-Host ("Number of Microsoft 365 Groups scanned:                          {0}" -f $Groups.Count)
Write-Host ("Potentially obsolete groups (based on document library activity: {0}" -f $ObsoleteSPOGroups)
Write-Host ("Potentially obsolete groups (based on conversation activity):    {0}" -f $ObsoleteEmailGroups)
Write-Host ("Number of Teams-enabled groups:                                  {0}" -f $Teams.Count)
Write-Host ("Number of archived teams:                                        {0}" -f $ArchivedTeams)
Write-Host ("Percentage of Teams-enabled groups:                              {0}" -f $PercentTeams)
Write-Host " "
Write-Host ("Total Elapsed time: {0}" -f (Format-ElapsedTime -Duration $OverallElapsed))

# If the ImportExcel module is available, generate an Excel worksheet. Else generate a CSV file.
If (Get-Module ImportExcel -ListAvailable) {
    $ExcelGenerated = $true
    Import-Module ImportExcel -ErrorAction SilentlyContinue
    $ExcelOutputFile = ((New-Object -ComObject Shell.Application).Namespace('shell:Downloads').Self.Path) + "\TeamsGroupReport.xlsx"
    If (Test-Path $ExcelOutputFile) {
        Remove-Item $ExcelOutputFile -ErrorAction SilentlyContinue
    } 
    $Report | Export-Excel -Path $ExcelOutputFile -WorksheetName "Teams and Groups" -Title ("Teams and Groups Activity Report {0}" -f (Get-Date -format 'dd-MMM-yyyy')) -TitleBold -TableName "TeamsGroups" 
} Else {
    $CSVOutputFile = ((New-Object -ComObject Shell.Application).Namespace('shell:Downloads').Self.Path) + "\TeamsGroupReport.CSV"
    $Report | Export-Csv -Path $CSVOutputFile -NoTypeInformation -Encoding Utf8
}

Write-Host ("An HTML format report is available in {0}" -f $HtmlReportFile)
If ($ExcelGenerated) {
    Write-Host ("Excel worksheet output written to {0}" -f $ExcelOutputFile)
} Else {
    Write-Host ("CSV output file written to {0}" -f $CSVOutputFile)
} 

Write-Host ""
Write-Host "Reporting complete"

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository 
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the needs of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.