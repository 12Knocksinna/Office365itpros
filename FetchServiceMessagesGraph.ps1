# FetchServiceMessagesGraph.ps1
# Fetch Service Messages from the Microsoft Graph
# https://github.com/12Knocksinna/Office365itpros/blob/master/FetchServiceMessagesGraph.ps1
# Updated 5-Feb-2024 to use the Microsoft Graph PowerShell cmdlets based on the service communications API
# V1.2 17-Dec-2026 - General refresh

Function Get-SafePercentage {
   Param(
      [double]$Numerator,
      [double]$Denominator
   )

   If ($Denominator -eq 0) {
      Return "0%"
   }

   Return ($Numerator/$Denominator).ToString('P')
}

Function Convert-HtmlToText {
   Param([AllowNull()][string]$Html)

   If ([string]::IsNullOrWhiteSpace($Html)) {
      Return ""
   }

   $Text = [regex]::Replace($Html, '(?is)<!--.*?-->', "")
   $Text = [regex]::Replace($Text, '(?is)<(script|style|noscript|head)\b[^>]*>.*?</\1>', "")
   $Text = [regex]::Replace($Text, '(?is)</(address|article|aside|blockquote|div|dl|fieldset|figcaption|figure|footer|form|h[1-6]|header|li|main|nav|ol|p|section|table|tr|ul)>', "`n")
   $Text = [regex]::Replace($Text, '(?is)<(br|hr)\b[^>]*/?>', "`n")
   $Text = [regex]::Replace($Text, '(?is)<[^>]+>', "")
   $Text = [System.Net.WebUtility]::HtmlDecode($Text)
   $Text = $Text.Replace([char]0x00A0, ' ')
   $Text = [regex]::Replace($Text, "`r\n|\r", "`n")
   $Text = [regex]::Replace($Text, "[\t ]+", " ")
   $Text = [regex]::Replace($Text, " *\n *", "`n")
   $Text = [regex]::Replace($Text, "\n{3,}", "`n`n")

   Return $Text.Trim()
}

Connect-MgGraph -NoWelcome -Scopes ServiceMessage.Read.All

$CSVOutputFile = ("{0}\MessageCenterPosts.csv" -f $Pwd)

# Fetch information from Graph
Write-Host "Fetching Microsoft 365 Message Center Notifications..."
[array]$MCPosts = Get-MgServiceAnnouncementMessage -Sort 'LastmodifiedDateTime desc' -All 

If ($MCPosts.Count -eq 0) {
   Write-Host "No Microsoft 365 Message Center posts were returned."
   Break
}

# And Report what we find
Write-Host "Generating a report..."
$Report = [System.Collections.Generic.List[Object]]::new() 
ForEach ($M in $MCPosts) {

   [array]$Services = $M.Services

   If ([string]::IsNullOrEmpty($M.ActionRequiredByDateTime)) { # No action required date
      $ActionRequiredDateDisplay = $null
   }  Else {
      $ActionRequiredDateDisplay = Get-Date($M.ActionRequiredByDateTime) -format "dd-MMM-yyyy"
   }
   # Get age of update
   $Age = New-TimeSpan($M.LastModifiedDateTime)
   $AgeSinceStart = New-TimeSpan($M.StartDateTime)
   # Trim the message text

   $Body = $M | Select-Object -ExpandProperty Body
   $HtmlContent = [string]$Body.Content
   $MCPostText = Convert-HtmlToText -Html $HtmlContent
   
   $ReportLine  = [PSCustomObject] @{          
      MessageId            = $M.Id
      Title                = $M.Title
      Workloads            = ($Services -join ",")
      Category             = $M.category
      'Start Time'         = Get-Date($M.StartDateTime) -format "dd-MMM-yyyy HH:mm"
      'End Time'           = Get-Date($M.EndDateTime) -format "dd-MMM-yyyy HH:mm"
      'Last Update'        = Get-Date($M.LastModifiedDateTime) -format "dd-MMM-yyyy HH:mm"
      'Action Required by' = $ActionRequiredDateDisplay
      'Last Update Date'   = Get-Date($M.LastModifiedDateTime)
      MessageText           = $MCPostText
      Age                   = ("{0} days {1} hours" -f $Age.Days.ToString(), $Age.Hours.ToString())
      IsRead                = $M.ViewPoint.IsRead
      IsDismissed           = $M.ViewPoint.IsDismissed
      MinutesSinceUpdate    = $Age.TotalMinutes
      MinutesSinceStart     = $AgeSinceStart.TotalMinutes
   }
   $Report.Add($ReportLine) } 

$Report | Sort-Object 'Last Update Date' -Descending | `
   Select-Object MessageId, Title, Category, 'Last Update', 'Action Required By', Age | Out-GridView
$Report | Select-Object * -ExcludeProperty 'Last Update Date' | Export-CSV -NoTypeInformation $CSVOutputFile

Clear-Host
# Figure out how many MC posts are for each workload
[int]$TeamsMC = 0; [int]$ExchangeMC = 0; [int]$SharePointMC = 0; [int]$OtherMC = 0
[int]$StreamMC = 0; [int]$PlannerMC = 0; [int]$IntuneMC = 0; [int]$OneDriveMC = 0; [int]$WebAppsMC = 0
[int]$VivaMC = 0; [int]$M365AppsMC = 0; [int]$M365SuiteMC = 0; [int]$DefenderMC = 0
ForEach ($R in $Report) {
   $MatchedWorkload = $false
   ForEach ($Workload in ($R.Workloads -split "," | ForEach-Object { $_.Trim() })) {
      Switch -Wildcard ($Workload) {
         "*Teams*" { $TeamsMC++; $MatchedWorkload = $true }
         "*Exchange*" { $ExchangeMC++; $MatchedWorkload = $true }
         "*SharePoint*" { $SharePointMC++; $MatchedWorkload = $true }
         "*Viva*" { $VivaMC++; $MatchedWorkload = $true }
         "*Microsoft 365 apps*" { $M365AppsMC++; $MatchedWorkload = $true }
         "*Stream*" { $StreamMC++; $MatchedWorkload = $true }
         "*Defender*" { $DefenderMC++; $MatchedWorkload = $true }
         "*Planner*" { $PlannerMC++; $MatchedWorkload = $true }
         "*OneDrive*" { $OneDriveMC++; $MatchedWorkload = $true }
         "*Microsoft 365 suite*" { $M365SuiteMC++; $MatchedWorkload = $true }
         "*Intune*" { $IntuneMC++; $MatchedWorkload = $true }
         "*web*" { $WebAppsMC++; $MatchedWorkload = $true }
      }
   }
   If (-not $MatchedWorkload) {
      $OtherMC++
   }
}

# Figure out delays
$DelayedPosts = $Report | Where-Object {$_.Title -like "*(Updated)*"}
[int]$TeamsDelays = 0; [int]$ExchangeDelays = 0; [int]$SharePointDelays = 0; [int]$OtherDelays = 0
[int]$StreamDelays = 0; [int]$PlannerDelays = 0; [int]$IntuneDelays = 0; [int]$OneDriveDelays = 0; [int]$WebAppsDelays = 0
[int]$VivaDelays = 0; [int]$M365AppsDelays = 0; [int]$M365SuiteDelays = 0; [int]$DefenderDelays = 0
ForEach ($Delay in $DelayedPosts) {
   $MatchedWorkload = $false
   ForEach ($Workload in ($Delay.Workloads -split "," | ForEach-Object { $_.Trim() })) {
      Switch -Wildcard ($Workload) {
         "*Teams*" { $TeamsDelays++; $MatchedWorkload = $true }
         "*Exchange*" { $ExchangeDelays++; $MatchedWorkload = $true }
         "*SharePoint*" { $SharePointDelays++; $MatchedWorkload = $true }
         "*Viva*" { $VivaDelays++; $MatchedWorkload = $true }
         "*Microsoft 365 apps*" { $M365AppsDelays++; $MatchedWorkload = $true }
         "*Stream*" { $StreamDelays++; $MatchedWorkload = $true }
         "*Defender*" { $DefenderDelays++; $MatchedWorkload = $true }
         "*Planner*" { $PlannerDelays++; $MatchedWorkload = $true }
         "*OneDrive*" { $OneDriveDelays++; $MatchedWorkload = $true }
         "*Microsoft 365 suite*" { $M365SuiteDelays++; $MatchedWorkload = $true }
         "*Intune*" { $IntuneDelays++; $MatchedWorkload = $true }
         "*web*" { $WebAppsDelays++; $MatchedWorkload = $true }
      }
   }
   If (-not $MatchedWorkload) {
      $OtherDelays++
   }
}

$PercentDelayed = Get-SafePercentage -Numerator $DelayedPosts.count -Denominator $Report.count
$PercentExchange = Get-SafePercentage -Numerator $ExchangeDelays -Denominator $ExchangeMC
$PercentIntune = Get-SafePercentage -Numerator $IntuneDelays -Denominator $IntuneMC
$PercentM365Apps = Get-SafePercentage -Numerator $M365AppsDelays -Denominator $M365AppsMC
$PercentM365Suite = Get-SafePercentage -Numerator $M365SuiteDelays -Denominator $M365SuiteMC
$PercentWebApps = Get-SafePercentage -Numerator $WebAppsDelays -Denominator $WebAppsMC
$PercentDefender = Get-SafePercentage -Numerator $DefenderDelays -Denominator $DefenderMC
$PercentOneDrive = Get-SafePercentage -Numerator $OneDriveDelays -Denominator $OneDriveMC
$PercentPlanner = Get-SafePercentage -Numerator $PlannerDelays -Denominator $PlannerMC
$PercentSharePoint = Get-SafePercentage -Numerator $SharePointDelays -Denominator $SharePointMC
$PercentStream = Get-SafePercentage -Numerator $StreamDelays -Denominator $StreamMC
$PercentTeams = Get-SafePercentage -Numerator $TeamsDelays -Denominator $TeamsMC
$PercentViva = Get-SafePercentage -Numerator $VivaDelays -Denominator $VivaMC
$PercentOther = Get-SafePercentage -Numerator $OtherDelays -Denominator $OtherMC

Write-Host ""
Write-Host ("{0} message center posts analyzed - report data is available in {1}." -f $MCPosts.count, $CSVOutputFile)
Write-Host ""
Write-Host ("Number of delayed posts: {0} ({1})" -f $DelayedPosts.count, $PercentDelayed)
Write-Host ""
Write-Host "Delayed Posts by Workload"
Write-Host "-------------------------"
Write-Host ""

Write-Host ("Exchange Online           {0} ({1})" -f $ExchangeDelays, $PercentExchange)
Write-Host ("Intune                    {0} ({1})" -f $IntuneDelays, $PercentIntune)
Write-Host ("Microsoft 365 apps        {0} ({1})" -f $M365AppsDelays, $PercentM365Apps)
Write-Host ("Microsoft 365 suite       {0} ({1})" -f $M365SuiteDelays, $PercentM365Suite)
Write-Host ("Microsoft 365 for the web {0} ({1})" -f $WebAppsDelays, $PercentWebApps)
Write-Host ("Microsoft Defender        {0} ({1})" -f $DefenderDelays, $PercentDefender)
Write-Host ("OneDrive for Business     {0} ({1})" -f $OneDriveDelays, $PercentOneDrive)
Write-Host ("Planner                   {0} ({1})" -f $PlannerDelays, $PercentPlanner)
Write-Host ("SharePoint Online         {0} ({1})" -f $SharePointDelays, $PercentSharePoint)
Write-Host ("Stream                    {0} ({1})" -f $StreamDelays, $PercentStream)
Write-Host ("Teams                     {0} ({1})" -f $TeamsDelays, $PercentTeams)
Write-Host ("Viva                      {0} ({1})" -f $VivaDelays, $PercentViva)
Write-Host ("Other workloads           {0} ({1})" -f $OtherDelays, $PercentOther)

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository # https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the need of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.
