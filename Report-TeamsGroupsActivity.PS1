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
#+-------------------------- Functions etc. -------------------------

Function Get-TeamsStats {
# Function to retrieve per-team usage stats so that there's no need for the admin to download the report. The output is a hash table that
# we check for Teams data

$TempFile = [System.IO.Path]::GetTempFileName()
Remove-Item -Path $TempFile -ErrorAction SilentlyContinue

Get-MgReportTeamActivityDetail -Period D180 -Outfile $TempFile -ErrorAction SilentlyContinue
[array]$TeamsData = Import-Csv -Path $TempFile -ErrorAction SilentlyContinue
If ($null -eq $TeamsData ) {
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

Try {
    $OrgName = (Get-MgOrganization -ErrorAction Stop).displayName 
} Catch {
    throw ("Connected to Graph, but couldn't read organization data. Verify the app's admin-consented application 
    permissions to make sure that they include {0}. {1}" -f ($RequiredApplicationPermissions -join ', '), $($_.Exception.Message))
}

$Version = "V6.0"
Write-Host ("Teams and Groups Activity Report {0} starting up..." -f $Version)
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
    [array]$Groups = Get-MgGroup -Filter "groupTypes/any(c:c eq 'Unified')" -All -ErrorAction Stop `
        -Property "id,displayName,createdDateTime,renewedDateTime,visibility,description,assignedLabels,resourceBehaviorOptions" | Sort-Object DisplayName
} Catch {
    Write-Host "Error fetching groups - check that the app has the Group.ReadBasic.All permission"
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
                $SPOLastDateActivity = Get-Date $SPOData.LastActivityDate -format 'dd-MMM-yyyy HH:mm'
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
    [array]$Teams = Get-MgTeam -All -Property CreatedDateTime, Description, DisplayName, Id, IsArchived -ErrorAction Stop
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

Write-Host ("Fetching data for {0} Microsoft 365 Groups took {1} seconds" -f $Groups.Count, (($S2 - $S1).TotalSeconds))

# Set up progress bar and create output list
$ProgDelta = 100/($Groups.Count); $CheckCount = 0; $GroupNumber = 0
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
    $GroupStatus = $DisplayName + " ["+ $GroupNumber +"/" + $Groups.Count + "]"
    Write-Progress -Activity "Analyzing and reporting group" -Status $GroupStatus -PercentComplete $CheckCount
    $CheckCount += $ProgDelta;  $ObsoleteReportLine = $DisplayName
    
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
            [array]$Conversations = Get-MgGroupConversation -GroupId $G.ObjectId -All
        } Catch {
            Write-Host ("Can't read conversations from the group mailbox for {0} - continuing." -f $G.DisplayName)
            $Conversations = $Null
        }
        If ($Conversations.count -eq 0) {
            $LastConversationOutput = "No items found"
            [System.Nullable[datetime]]$LastConversation = $null
            $NumberConversations = 0
        } Else {
            $NewestItem = $Conversations | Sort-Object {$_.LastDeliveredDateTime -as [datetime]} -Descending | Select-Object -First 1
            $NumberConversations = $Conversations.count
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
            If ($NumberConversations -lt 20) {
                $ObsoleteReportLine = $ObsoleteReportLine + "Only " + $NumberConversations + " Outlook conversation item(s) found."
                $MailboxStatus = "Low number of conversations"
                $NumberWarnings++
            }
        }
    } ElseIf ($G.GroupType -eq "Yammer group") { 
        $NumberConversations = "Viva Engage"
        $LastConversation = $null
        $DisplayName = ("{0} (Viva Engage group)" -f $DisplayName)
        $LastConversationOutput = $null
    } Else {
        $LastConversation = $null
        $NumberConversations = "N/A" 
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
            $DaysIndicator = $false
            $TeamsStatus = "Teams: Usage data unavailable"
        } Else {
            $TeamsUsageAvailable = $true
            $NumberOfChats = [int]$ThisTeamData.Posts + [int]$ThisTeamData.Replies

            If ([string]::IsNullOrWhiteSpace($ThisTeamData.LastActivity) -or
                $ThisTeamData.LastActivity -eq "More than 180 days ago") {
                $DaysSinceLastTeamsActivity = 181
                $DaysIndicator = $true
                $LastItemAddedToTeams = $null
                $LastItemAddedToTeamsOutput = $null
            } Else {
                $LastActivityDate = Get-Date $ThisTeamData.LastActivity
                $LastItemAddedToTeams = $LastActivityDate
                $LastItemAddedToTeamsOutput = Get-Date $LastActivityDate -Format "dd-MMM-yyyy"
                $DaysSinceLastTeamsActivity = (New-TimeSpan -Start $LastActivityDate -End $Today).Days
                $DaysIndicator = $false
            }
        }
    } Else {
        $NumberOfChats = "N/A"
        $DaysSinceLastTeamsActivity = $null
        $LastItemAddedToTeams = $null
        $LastItemAddedToTeamsOutput = $null
        $DaysIndicator = $false
    }   

    If ($TeamsUsageAvailable) {
        If ($NumberOfChats -lt 20) {
            $NumberWarnings++
            $TeamsStatus = "Low number of Teams conversations"
        }
        If ($DaysSinceLastTeamsActivity -gt 90) {
            $NumberWarnings++
            $TeamsStatus = ("{0} last item added {1} days ago" -f $TeamsStatus, $DaysSinceLastTeamsActivity)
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
    
    If ($DaysIndicator) {
        $DaysSinceLastTeamsActivityFlag = "No Teams activity data available"
    } Else {
        $DaysSinceLastTeamsActivityFlag = $null
    }

    # Generate a line for this group and store it in the report
    $ReportLine = [PSCustomObject][Ordered]@{
        GroupName               = $DisplayName
        GroupId                 = $G.ObjectId
        ManagedBy               = $G.ManagedBy
	    ContactEmail            = $G.GroupContact
        Visibility              = $G.Visibility
        Members                 = $G.GroupMembers
        "External Guests"       = $G.GuestMembers
        Description             = $G.Description
        "Sensitivity Label"     = $G.Label
        "Team Enabled"          = $TeamsEnabled
        "Last Teams message"    = $LastItemAddedtoTeamsOutput
        "Number Teams messages" = $NumberOfChats
        "Days since last Teams activity" = $DaysSinceLastTeamsActivity
        "Teams status"          = $DaysSinceLastTeamsActivityFlag
        "Team archive status"   = $TeamArchived
        "Last Email Inbox"      = $LastConversationOutput
        "Number Email Inbox"    = $NumberConversations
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

$S3 = Get-Date
$TotalSeconds = [math]::round(($S3-$S2).TotalSeconds,2)
$SecondsPerGroup = [math]::round(($TotalSeconds/$GroupNumber),2)
Write-Host "Processed" $GroupNumber "groups in" $TotalSeconds "- Currently processing at" $SecondsPerGroup "seconds per group"
#End of main loop
}

$OverallElapsed = [math]::round(($S3-$S1).TotalSeconds,2)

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

$HeaderInfo = ("Generated for the {0} tenant on {1}" -f $OrgName, $RunDate)

$HtmlHead="<html>
	   <style>
	   BODY{font-family: Arial; font-size: 8pt;}
	   H1{font-size: 28px; font-family: 'Segoe UI Light','Segoe UI','Lucida Grande',Verdana,Arial,Helvetica,sans-serif;}
	   H2{font-size: 18px; font-family: 'Segoe UI Light','Segoe UI','Lucida Grande',Verdana,Arial,Helvetica,sans-serif;}
	   H3{font-size: 16px; font-family: 'Segoe UI Light','Segoe UI','Lucida Grande',Verdana,Arial,Helvetica,sans-serif;}
	   TABLE{border: 1px solid black; border-collapse: collapse; font-size: 8pt;}
	   TH{border: 1px solid #969595; background: #dddddd; padding: 5px; color: #000000;}
	   TD{border: 1px solid #969595; padding: 5px; }
	   </style>
	   <body>
           <div align=center>
           <p><h1>Microsoft 365 Groups and Teams Activity Report</h1></p>
           <p><h3>Generated for " + $HeaderInfo + "</h3></p></div>"

$HtmlBody = $Report | ConvertTo-Html -Fragment
$HtmlTail = "<p>Report created for: " + $OrgName + "
             </p>
             <p>Number of groups scanned: " + ($Groups.Count) + "</p>" +
             "<p>Number of potentially obsolete groups (based on document library activity): " + $ObsoleteSPOGroups + "</p>" +
             "<p>Number of potentially obsolete groups (based on conversation activity): " + $ObsoleteEmailGroups + "<p>"+
             "<p>Number of Teams-enabled groups    : " + ($Teams.Count) + "</p>" +
             "<p>Percentage of Teams-enabled groups: " + $PercentTeams + "</body></html>" +
             "<p>-----------------------------------------------------------------------------------------------------------------------------"+
             "<p>Microsoft 365 Groups and Teams Activity Report <b>" + $Version + "</b>"	
$HtmlReport = $HtmlHead + $HtmlBody + $HtmlTail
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
Write-Host "Total Elapsed time: " $OverAllElapsed "seconds"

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