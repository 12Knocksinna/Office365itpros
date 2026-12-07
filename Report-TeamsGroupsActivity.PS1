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
[array]$TeamsData = Import-Csv -Path $TemplFile -ErrorAction SilentlyContinue
If ($null -eq $TeamsData ) {
    Write-Host "No Teams usage data found - continuing without Teams data"
    Return $Null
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
# "Group.ReadBasic.All", "Reports.Read.All", "User.Read.All", "GroupMember.Read.All", "Sites.Read.All", "Organization.Read.All")

$AppId = "a28e1143-88e3-492b-bf82-24c4a47ada63"
$TenantId = "a662313f-14fc-43a2-9a7a-d2e27f4f3478"
$CertificateThumbprint = 'Rqm8Q~Wvg46nd53hyP~ugLS.l4maIjfeeQEL2aG9'

Connect-MgGraph -NoWelcome -AppId $AppId -TenantId $TenantId -CertificateThumbprint $CertificateThumbprint 

$WarningEmailDate = (Get-Date).AddDays(-365); $Today = (Get-Date)
$TeamsEnabled = $False; $ObsoleteSPOGroups = 0; $ObsoleteEmailGroups = 0; $ArchivedTeams = 0
$Version = "V6.0"

$RunDate = Get-Date -format 'dd-MMM-yyyy HH:mm'
# Get tenant name and other details
$OrgData = Get-MgOrganization
$OrgName = $OrgData.DisplayName
$HeaderInfo = ("Generated for the {0} tenant on {1}" -f $OrgName, $RunDate)
$CSVFile = "GroupsActivityReport.csv"
$htmlhead="<html>
	   <style>
	   BODY{font-family: Arial; font-size: 8pt;}
	   H1{font-size: 22px; font-family: 'Segoe UI Light','Segoe UI','Lucida Grande',Verdana,Arial,Helvetica,sans-serif;}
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
		
Clear-Host
Write-Host ("Teams and Groups Activity Report {0} starting up..." -f $Version)
# Comment these lines out if you don't want the script to create a temp directory to store its output files
$path = "C:\Temp"
If(!(test-path $path)) {
    New-Item -ItemType Directory -Force -Path $path | Out-Null 
}

$S1 = Get-Date #Start of processing
[Int]$GroupsCount = 0; [int]$TeamsCount = 0

# Retrieve Teams usage data
$TeamsUsageHash = Get-TeamsStats

# Get Microsoft 365 Groups
Write-Host "Fetching Microsoft 365 Groups from the tenant..."
[array]$Groups = Get-MgGroup -Filter "groupTypes/any(c:c eq 'Unified')" -All `
   -Property "id,displayName,createdDateTime,renewedDateTime,visibility,description,assignedLabels,resourceBehaviorOptions" | Sort-Object DisplayName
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
        }
}

# Get SharePoint site usage data
Write-Host "Retrieving SharePoint Online site usage data..."
$TempFile = [System.IO.Path]::GetTempFileName()
Remove-Item -Path $TempFile -ErrorAction SilentlyContinue
$Uri = "https://graph.microsoft.com/v1.0/reports/getSharePointSiteUsageDetail(period='D180')"

Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputFilePath $TempFile
[array]$SPOUsage = Import-Csv -Path $TempFile -ErrorAction SilentlyContinue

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
        }
        Catch { # Error for some reason - it doesn't make much difference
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
    # Find the default document library for the site
    Try {
        $Doclib = Get-MgSiteDefaultDrive -SiteId $SPOSiteId -ErrorAction Stop
    } Catch {
        Write-Host ("Error fetching document library for group {0} - continuing" -f $Group.DisplayName)
        $Doclib = $Null
        Continue
    }

    If (($DocLib.id) -and ($DocLib.DriveType -eq "documentLibrary")) { 
        $SiteURL = $SPOSiteURLLookUp[$SPOSiteId]
        $ShortSiteId = $SPOSiteId.Split(",")[1]
        $SPOData = $DataTable[$ShortSiteId]
        $SPOLastDateActivity = Get-Date ($Doclib.lastModifiedDateTime) -format 'dd-MMM-yyyy HH:mm'
        $SPOStorageUsed = $SPOData.StorageUsed
        $SPOFileCount = $SPOData.FileCount
    } Else {  
        $SiteURL = "Cannot determined site URL"
        $SPOData = $null
        $SPOLastDateActivity = $null
        $SPOStorageUsed = "N/A"
        $SPOFileCount = "N/A"
    } 

   # Get Member and Guest member counts
   $Uri = "https://graph.microsoft.com/V1.0/groups/" + $Group.Id + "/Members/Microsoft.Graph.User/`$count?`$filter=UserType eq 'Guest'"
   $GuestMemberCount = Invoke-MgGraphRequest -Uri $uri -Method Get
   $Uri = "https://graph.microsoft.com/V1.0/groups/" + $Group.Id + "/Members/Microsoft.Graph.User/`$count?`$filter=UserType eq 'Member'"
   $GroupMemberCount = Invoke-MgGraphRequest -Uri $uri -Method Get
   # Update list with group information
   $ReportLine = [PSCustomObject][Ordered]@{
        DisplayName      = $Group.DisplayName
        ObjectId         = $Group.Id
        ManagedBy        = $OwnerNames
        GroupContact     = $GroupOwnerEmail
        GroupMembers     = $GroupMemberCount
        GuestMembers     = $GuestMemberCount
        SharePointURL    = $SiteURL
        SharePointDocLib = ("{0}/{1}" -f $SiteURL, ($Doclib.Name))
        LastSPOActivity  = $SPOLastDateActivity
        SPOStorageUsed   = $SPOStorageUsed
        SPOFileCount     = $SPOFileCount
        WhenCreated      = Get-Date ($Group.createdDateTime) -format 'dd-MMM-yyyy HH:mm'
        WhenRenewed      = Get-Date ($Group.renewedDateTime) -format 'dd-MMM-yyyy HH:mm'
        Visibility       = $Visibility
        Description      = $Description
        Label            = $GroupLabel 
    }
    $GroupsList.Add($ReportLine) 
} 

Write-Host "Getting information about team-enabled groups..."
# Get Teams
Try {
    [array]$Teams = Get-MgTeam -All -ErrorAction Stop
    Write-Host ("Found {0} Teams out of {1} Microsoft 365 groups" -f $Teams.count, $Groups.count)
} Catch {
    Write-Host "Error fetching Teams from the tenant - continuing without Teams data"
}
# Create hash table for quick look up against Teams
$TeamsHash = @{}
$Teams.ForEach( {
   $TeamsHash.Add($_.Id, $_.DisplayName) } )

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
$ReportFile = "c:\temp\GroupsActivityReport.html"

# Main loop
ForEach ($G in $GroupsList ) { #Because we fetched the list of groups with a Graph call, the first thing is to get the group properties
    $GroupNumber++
    $DisplayName = $G.DisplayName
    $SPOStatus = "SPO: OK"; $MailboxStatus = "Mbx: OK"; $TeamsStatus = "Teams: OK"
    $GroupStatus = $DisplayName + " ["+ $GroupNumber +"/" + $Groups.Count + "]"
    Write-Progress -Activity "Analyzing and reporting group" -Status $GroupStatus -PercentComplete $CheckCount
    $CheckCount += $ProgDelta;  $ObsoleteReportLine = $DisplayName
    $NumberWarnings = 0;   $NumberofChats = 0;  $TeamsChatData = $Null;  $TeamsEnabled = $False;  [string]$LastItemAddedtoTeams = "N/A";  $ObsoleteReportLine = $Null
     
    # Group Age
    $GroupAge = (New-TimeSpan -Start $G.WhenCreated -End $Today).Days
# Team-enabled or not?
$GroupIsTeamEnabled = $False
If ($TeamsHash.ContainsKey($G.ObjectId) -eq $True) {$GroupIsTeamEnabled = $True}

 If ($GroupIsTeamEnabled -eq $False) { # Not a Teams-enabled group, so look at the Inbox etc.
 # Fetch information about activity in the Inbox folder of the group mailbox  
 Try {  
   [array]$Data = (Get-ExoMailboxFolderStatistics -Identity $G.ObjectId -IncludeOldestAndNewestITems -FolderScope Inbox -ErrorAction SilentlyContinue) }
   Catch {
      Write-Host ("Can't read information from the group mailbox for {0} - continuing." -f $G.DisplayName)
      $Data = $Null
   }
   If ([string]::IsNullOrEmpty($Data.NewestItemReceivedDate)) {
       $LastConversation = "No items found"
       $NumberConversations = 0
   } Else {
     Try {
        $LastConversation = Get-Date ($Data.NewestItemReceivedDate) -Format 'dd-MMM-yyyy HH:mm'
        $NumberConversations = $Data.ItemsInFolder }
     Catch [System.Management.Automation.ParameterBindingException] {
       # Caused by the Exo cmdlets returning bad dates, so we need to do this...
        [string]$LastDate = $Data.NewestItemReceivedDate[0]
        [datetime]$LastDateConversation = $LastDate
        $LastConversation = Get-Date($LastDateConversation) -format 'dd-MMM-yyyy HH:mm'
        [string]$NumberConversations = $Data.ItemsInfolder[0].toString()
            $Error.Clear()
        } Catch {
            Write-Host "Error converting date values"
     }
   }

    If ($G.resourceBehaviorOptions -eq "CalendarMemberReadOnly") {
     $LastConversation = "Yammer group" }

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
  } # End If
  Else { # It's a team-enabled group, so we don't need to check the mailbox and so populate the values appropriately
     $LastConversation = "Teams-enabled group"
     $NumberConversations = "N/A" 
  } #End Else

# Check for activity in the group's SharePoint site
   $SPOFileCount = 0; $SPOStorageUsed = "N/A"; $SPOLastActivityDate = $Null; $DaysSinceLastSPOActivity = "N/A"
   If ($Null -ne $G.SharePointURL) {    
      If ($Datatable[$G.SharePointURL]) { # Look up hash table to find usage information for the site
        $ThisSiteData = $Datatable[$G.SharePointURL]
        $SPOFileCount = $ThisSiteData.FileCount
        $SPOStorageUsed = $ThisSiteData.StorageUsed
        $SPOLastActivityDate = $ThisSiteData.LastActivityDate 
        If ($Null -ne $SPOLastActivityDate) {
           $DaysSinceLastSPOActivity = (New-TimeSpan -Start $SPOLastActivityDate -End $Today).Days 
        }
   } Else { # The SharePoint document library URL is blank, so the document library was never created for this group
        $ObsoleteSPOGroups++;  
        $ObsoleteReportLine = $ObsoleteReportLine + " SharePoint document library never created." 
       }}
   If ($DaysSinceLastSPOActivity -gt 90) { # No activity in more than 90 days
       $ObsoleteSPOGroups++; $ObsoleteReportLine = $ObsoleteReportLine + " No SPO activity detected in the last 90 days." }   

# Generate warnings for SPO 
   If ($Null -ne $G.SharePointDocLib) {
       $SPOStatus = "Document library never created"
       $NumberWarnings++ }

# Write-Host "Processing" $G.DisplayName
# If the group is team-enabled, find the date of the last Teams conversation compliance record
If ($GroupIsTeamEnabled -eq $True) { # We have a team-enabled group
    $TeamsEnabled = $True; $NumberOfChats = 0; [string]$LastItemAddedToTeams = $Null
    If (-not $TeamsUsageHash.ContainsKey($G.ObjectId)) { # Check do we have Teams usage data stored in a hash table 
    # Nope, so we have to get the data from Exchange Online by looking in the TeamsMessagesData file in the non-IPM root
       Write-Host "Checking Exchange Online for Teams activity data..."
       Try {
        [array]$TeamsChatData = (Get-ExoMailboxFolderStatistics -Identity $G.ObjectId -IncludeOldestAndNewestItems -FolderScope NonIPMRoot -ErrorAction SilentlyContinue | `
          Where-Object {$_.FolderType -eq "TeamsMessagesData" })
           }
       Catch { # Report the error
         Write-Host ("Error fetching Team message data for {0} - continuing" -f $G.DisplayName) 
             }    
       If ($TeamsChatData.ItemsInFolder -gt 0) {
            [datetime]$LastItemAddedtoTeams = $TeamsChatData.NewestItemReceivedDate
            $LastItemAddedtoTeams = Get-Date ($LastItemAddedtoTeams) -Format 'dd-MMM-yyyy HH:mm'
       }
       $NumberOfChats = $TeamsChatData.ItemsInFolder 
    } Else { # Read the data from the Teams usage data
    # Write-Host "Reading from Teams Hash Table for" $ThisTeamData.DisplayName
        $ThisTeamData = $TeamsUsageHash[$G.ObjectId]
        $NumberOfChats = [int]$ThisTeamData.Posts + [int]$ThisTeamData.Replies
        [int]$DaysSinceTeamsActivity = 0; [string]$LastItemAddedToTeams = $null
        If (!([string]::IsNullOrWhitespace($ThisTeamData.LastActivity)) -and ($ThisTeamData.LastActivity -ne 'More than 90 days ago')) {
            [datetime]$LastItemAddedToTeams = [datetime]::ParseExact($ThisTeamData.LastActivity, "dd-MMM-yyyy", $null)
            # [datetime]$LastItemAddedToTeams = $ThisTeamData.LastActivity
            $LastItemAddedToTeams = Get-Date ($LastItemAddedtoTeams) -Format 'dd-MMM-yyyy'
            [int]$DaysSinceTeamsActivity = (New-TimeSpan $LastItemAddedtoTeams).Days
        }
    } #End Else
} # End if
    
#  Increase warnings if Teams activity is low
   If ($NumberOfChats -lt 20) { 
        $NumberWarnings++
        $TeamsStatus = "Low number of Teams conversations" 
    }
    If ($DaysSinceTeamsActivity -gt 90) {
        $NumberWarnings++
        $TeamsStatus = ("{0} last item added {1} days ago" -f $TeamsStatus, $DaysSinceTeamsActivity)
    }

  # If (($TeamsEnabled -eq $True) -and ($NumberOfChats -le 100)) { Write-Host "Team-enabled group" $G.DisplayName "has only" $NumberOfChats "compliance record(s)" }    
   # Discover if team is archived
   If ($TeamsEnabled -eq $True) {
        $Uri = ("https://graph.microsoft.com/v1.0/teams/{0}" -f $G.ObjectId)
        Try {
            $TeamDetails = Get-GraphData -AccessToken $Token -Uri $Uri
        } Catch {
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
          ManagedBy               = $G.ManagedBy
	      ContactEmail            = $G.GroupContact
          Visibility              = $G.Visibility
          Members                 = $G.GroupMembers
          "External Guests"       = $G.GuestMembers
          Description             = $G.Description
          "Sensitivity Label"     = $G.Label
          "Team Enabled"          = $TeamsEnabled
          "Last Teams message"    = $LastItemAddedtoTeams
          "Number Teams messages" = $NumberOfChats
          "Last Email Inbox"      = $LastConversation
          "Number Email Inbox"    = $NumberConversations
          "Last SPO Activity"     = $SPOLastActivityDate
          "SPO Storage Used (GB)" = $SPOStorageUsed
          "Number SPO Files"      = $SPOFileCount
	      "SPO Site URL"          = $G.SharePointURL
          "Date Created"          = $G.WhenCreated
          "Days Old"              = $GroupAge       
           NumberWarnings         = $NumberWarnings
           Status                 = $Status
           "Overall Result"       = $OverallStatus }
   $Report.Add($ReportLine)  

$S3 = Get-Date
$TotalSeconds = [math]::round(($S3-$S2).TotalSeconds,2)
$SecondsPerGroup = [math]::round(($TotalSeconds/$GroupNumber),2)
Write-Host "Processed" $GroupNumber "groups in" $TotalSeconds "- Currently processing at" $SecondsPerGroup "seconds per group"
#End of main loop
}

$OverallElapsed = [math]::round(($S3-$S1).TotalSeconds,2)

If ($TeamsCount -gt 0) { # We have some teams, so we can calculate a percentage of Team-enabled groups
    $PercentTeams = ($TeamsCount/$GroupsCount)
    $PercentTeams = ($PercentTeams).tostring("P") }
Else {
    $PercentTeams = "No teams found" }

# Create the HTML report
$htmlbody = $Report | ConvertTo-Html -Fragment
$htmltail = "<p>Report created for: " + $OrgName + "
             </p>
             <p>Number of groups scanned: " + $GroupsCount + "</p>" +
             "<p>Number of potentially obsolete groups (based on document library activity): " + $ObsoleteSPOGroups + "</p>" +
             "<p>Number of potentially obsolete groups (based on conversation activity): " + $ObsoleteEmailGroups + "<p>"+
             "<p>Number of Teams-enabled groups    : " + $TeamsCount + "</p>" +
             "<p>Percentage of Teams-enabled groups: " + $PercentTeams + "</body></html>" +
             "<p>-----------------------------------------------------------------------------------------------------------------------------"+
             "<p>Microsoft 365 Groups and Teams Activity Report <b>" + $Version + "</b>"	
$htmlreport = $htmlhead + $htmlbody + $htmltail
$htmlreport | Out-File $ReportFile  -Encoding utf8
$Report | Export-CSV -NoTypeInformation $CSVFile -Encoding utf8
$Report | Out-GridView
# Summary note
Clear-Host
Write-Host " "
Write-Host "Results - Teams and Microsoft 365 Groups Activity Report" $Version
Write-Host "-------------------------------------------------------------"
Write-Host ("Number of Microsoft 365 Groups scanned:                          {0}" -f $GroupsCount)
Write-Host ("Potentially obsolete groups (based on document library activity: {0}" -f $ObsoleteSPOGroups)
Write-Host ("Potentially obsolete groups (based on conversation activity):    {0}" -f $ObsoleteEmailGroups)
Write-Host ("Number of Teams-enabled groups:                                  {0}" -f $TeamsCount)
Write-Host ("Number of archived teams:                                        {0}" -f $ArchivedTeams)
Write-Host ("Percentage of Teams-enabled groups:                              {0}" -f $PercentTeams)
Write-Host " "
Write-Host "Total Elapsed time: " $OverAllElapsed "seconds"
Write-Host "Summary report in" $ReportFile "and CSV in" $CSVFile

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com or https://www.practical365.com. See our post about the Microsoft 365 for IT Pros repository 
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the needs of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.