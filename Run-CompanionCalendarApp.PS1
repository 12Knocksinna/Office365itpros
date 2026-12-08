#requires -Version 7.0

<#
.SYNOPSIS

A small, read-only Microsoft 365 calendar companion for Windows. Created with the help of Microsoft Copilot to demonstrate 
how PowerShell can use Microsoft Graph and WPF to build an application that displays today's appointments, highlights current 
and upcoming meetings, provides a live countdown, displays time-sensitive Join buttons, hides older completed meetings, 
and minimizes to the Windows notification area. Minimizing the window or clicking its Close button sends the companion to the 
notification area. Use Exit from the notification-area menu to terminate the application.

.DESCRIPTION
    Uses Microsoft Graph with the delegated Calendars.Read and MailboxSettings.Read permissions 
    to display today’s appointments in a WPF window.

.NOTES
    Requires:
      - Windows
      - PowerShell 7 or later, running in STA mode (I used PowerShell 7.7.0 for testing)
      - Microsoft.Graph.Authentication
      - Uses delegated permissions to read the signed-in user's calendar and mailbox settings. The first time you run the script, 
        you will be prompted to sign in to Entra ID.

    The script can run in an interactive PowerShell session connected to Microsoft Graph, or it can be started from a 
    double-clickable .PS1 file. If you want to run it from a double-clickable .PS1 file, make sure that your PowerShell 
    execution policy allows it. You can also create a shortcut to the script and set the target to run PowerShell in STA mode 
    with the script as an argument. For example:

    If necessary, start it with:
      pwsh -STA -File .\CalendarCompanion.ps1

    STA = Single-Threaded Apartment

    V1.0 3-Dec-2026 - Initial version
    V1.1 5-Dec-2026 - Add datestrip
    V1.2 8-Dec-2026 - Make sure that all date comparisons are in UTC
    GitHub Link: https://github.com/12Knocksinna/Office365itpros/blob/master/Run-CompanionCalendarApp.PS1
#>

$ErrorActionPreference = 'Stop'

# Must be on Windows to use WPF
If (-not $IsWindows) {
    throw 'Calendar Companion requires Windows because it uses WPF and Windows Forms.'
}

# Must be running in STA mode to use WPF
If ([Threading.Thread]::CurrentThread.ApartmentState -ne [Threading.ApartmentState]::STA ) {
    throw 'WPF requires STA mode. Start the script with: pwsh -STA -File .\CalendarCompanion.ps1'
}

try {
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
} catch {
    throw 'Microsoft.Graph.Authentication is required. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
}

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# -----------------------------------------------------------------------------
# Configuration
# -----------------------------------------------------------------------------

$script:AutomaticRefresh    = [TimeSpan]::FromMinutes(5)
$script:CountdownRefresh    = [TimeSpan]::FromSeconds(30)
$script:JoinNowLeadTime     = [TimeSpan]::FromMinutes(15)

# -----------------------------------------------------------------------------
# Application state
# -----------------------------------------------------------------------------

$script:Window              = $null
$script:DateHeading         = $null
$script:LastRefreshText     = $null
$script:EventPanel          = $null
$script:RefreshButton       = $null
$script:TrayIcon            = $null
$script:CountdownTimer      = $null
$script:AutomaticTimer      = $null
$script:NextEventStart      = $null
$script:CountdownText       = $null
$script:NextStateChange     = $null
$script:IsRefreshing        = $false
$script:ExitRequested       = $false
$script:TrayTipShown        = $false
$script:ApplicationStarted  = $false
$script:Application         = $null

# -----------------------------------------------------------------------------
# Microsoft Graph
# -----------------------------------------------------------------------------

function Get-OutlookTimeZone {

    # get signed-in user's Outlook time zone using Microsoft Graph. If the request fails, fall back to the local Windows time zone.

    try {
        $TimeZone = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/me/mailboxSettings/timeZone"
        # Graph SDK version
        # Get-MgUserMailboxSetting -UserId $user.Id | Select-Object -ExpandProperty TimeZone
        If ([string]::IsNullOrWhiteSpace($TimeZone.value)) {
            throw "Outlook returned an empty time zone."
        }
        return $TimeZone.value
    } catch {
        Write-Warning ("Unable to retrieve the Outlook time zone: {0}" -f $_.Exception.Message
        )
        # Fall back to the Windows time zone rather than failing to find a timezone from Outlook.
        return [TimeZoneInfo]::Local.Id
    }
}

function Get-CalendarEvents {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [datetime]$Date
    )

    # function to return the calendar events for the selected date, which can change as the user navigates through the calendar.
        
    # Be careful to compare dates properly with explicit UTC timestamps
    $StartLocal = [DateTime]::SpecifyKind($Date.Date, [DateTimeKind]::Unspecified)
    $EndLocal = $StartLocal.AddDays(1)

    $StartUtc = [TimeZoneInfo]::ConvertTimeToUtc($StartLocal, $OutlookTimeZone)
    $EndUtc = [TimeZoneInfo]::ConvertTimeToUtc($EndLocal, $OutlookTimeZone)

    $Start = [Uri]::EscapeDataString($StartUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture))
    $End = [Uri]::EscapeDataString($EndUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture))

    # Graph API filter to find events for the selected date and return the relevant properties. 
    # The filter uses the start and end date/time to find events that occur within the specified range. 
    # The $top parameter limits the number of events returned to 100, and the $orderby parameter sorts the events by their start date/time. 
    #The $select parameter specifies which properties to return for each event.
    $Filter = ('?startDateTime={0}&endDateTime={1}&$top=100&$orderby=start/dateTime&$select={2}' -f
        $Start,$End,'id,subject,start,end,location,isOnlineMeeting,onlineMeeting,isAllDay,isCancelled')

    $Uri =  ("https://graph.microsoft.com/v1.0/me/calendarView{0}" -f $Filter)
           
    $Headers = @{Prefer = 'outlook.timezone="{0}"' -f $script:GraphTimeZone}
    # Debug line
    Write-Host ('Graph calendar range: {0:yyyy-MM-dd HH:mm:ss} through {1:yyyy-MM-dd HH:mm:ss}' -f
       $StartLocal, $EndLocal) -ForegroundColor Yellow
    Write-Host "Graph URI: $Uri" -ForegroundColor DarkGray

    $GraphTimer = [System.Diagnostics.Stopwatch]::StartNew()
    $Results = [System.Collections.Generic.List[object]]::new()
    $NextLink = $Uri

    do {
        $Response = Invoke-MgGraphRequest -Method GET -Uri $NextLink -Headers $Headers 
        Foreach ($Item in $Response.value) {
            [void]$Results.Add(
                [pscustomobject]@{
                    Id          = [string]$Item.id
                    Subject     = [string]$Item.subject
                    Start       = [datetime]$Item.start.dateTime
                    End         = [datetime]$Item.end.dateTime
                    Location    = [string]$Item.location.displayName
                    IsAllDay    = [bool]$Item.isAllDay
                    IsCancelled = [bool]$Item.isCancelled
                    JoinUrl     = [string]$Item.onlineMeeting.joinUrl
                }
            )
        }

        $NextLink = $Response.'@odata.nextLink'
    }
    while ($NextLink)

    $GraphTimer.Stop()
    # This is a debugging output to tell us how long the Graph request took and how many events were returned. 
    # This is useful for troubleshooting and performance monitoring, but you don't need to output the information.
    Write-Host ('Graph request: {0:N2} seconds; {1} event(s)' -f $GraphTimer.Elapsed.TotalSeconds, $Results.Count )
    Write-Host "Events returned by Microsoft Graph:" -ForegroundColor Cyan

    Foreach ($ReturnedEvent in $Results) {
        $State = if ($ReturnedEvent.IsCancelled) { ' [canceled]' } else { '' }
        Write-Host ('{0:HH:mm}  {1}{2}' -f $ReturnedEvent.Start, $ReturnedEvent.Subject, $State )
    }

    Write-Host ''

    return $Results
}

# -----------------------------------------------------------------------------
# Window helpers
# -----------------------------------------------------------------------------

function Show-CalendarWindow {

    if ($null -eq $script:Window) {
        return
    }

    $script:Window.Show()
    $script:Window.ShowInTaskbar = $true
    $script:Window.WindowState = [Windows.WindowState]::Normal

    [void]$script:Window.Activate()

    $script:Window.Topmost = $true
    $script:Window.Topmost = $false

    [void]$script:Window.Focus()
}
function Send-CalendarWindowToTray {

    if ($null -eq $script:Window) {
        return
    }

    $script:Window.ShowInTaskbar = $false
    $script:Window.WindowState = [Windows.WindowState]::Minimized
}

function Stop-CalendarCompanion {

    $script:ExitRequested = $true

    if ($null -ne $script:CountdownTimer) {
        $script:CountdownTimer.Stop()
    }

    if ($null -ne $script:AutomaticTimer) {
        $script:AutomaticTimer.Stop()
    }

    if ($null -ne $script:TrayIcon) {
        $script:TrayIcon.Visible = $false
    }

    if ($null -ne $script:Window) {
        $script:Window.Close()
    }

    if ($null -ne $script:Application) {
        $script:Application.Shutdown()
    }
}

function Get-OutlookLocalNow {
    [TimeZoneInfo]::ConvertTime([DateTimeOffset]::UtcNow,$script:OutlookTimeZone).DateTime
}

# -----------------------------------------------------------------------------
# Countdown and state transitions
# -----------------------------------------------------------------------------

function Update-Countdown {
    $Now = Get-OutlookLocalNow

    # Rebuild the calendar at the next start or end boundary. This promotes the
    # new current meeting and next meeting without waiting for the five-minute
    # automatic refresh.
    If ($null -ne $script:NextStateChange -and $Now -ge $script:NextStateChange -and -not $script:IsRefreshing) {
        Update-Calendar -Reason 'meeting state changed'
        return
    }

    If ($null -eq $script:NextEventStart -or $null -eq $script:CountdownText) {
        return
    }

    $Remaining = $script:NextEventStart - $Now

    if ($Remaining.TotalSeconds -le 0) {
        $script:CountdownText.Text = 'Starting now'
        return
    }

    if ($Remaining.TotalHours -ge 1) {
        $Hours   = [Math]::Floor($Remaining.TotalHours)
        $Minutes = $Remaining.Minutes
        $HourText = if ($Hours -eq 1) { '1 hr' } else { "$Hours hrs" }

        if ($Minutes -gt 0) {
            $script:CountdownText.Text =
                "Starts in $HourText $Minutes min"
        } Else {
            $script:CountdownText.Text = "Starts in $HourText"
        }
    } Else {
        $Minutes = [Math]::Ceiling($Remaining.TotalMinutes)

        If ($Minutes -le 1) {
            $script:CountdownText.Text = 'Starts in 1 min'
        } Else {
            $script:CountdownText.Text = "Starts in $Minutes min"
        }
    }
}

# -----------------------------------------------------------------------------
# Event control factory
# -----------------------------------------------------------------------------

function New-EventControl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [pscustomobject]$CalendarEvent,

        [Parameter(Mandatory)]
        [datetime]$Now,

        [switch]$IsCurrent,
        [switch]$IsNext,
        [switch]$IsPrevious
    )

    $Border = [Windows.Controls.Border]::new()
    $Border.BorderBrush = 'LightGray'
    $Border.BorderThickness = 1
    $Border.CornerRadius = 5
    $Border.Padding = 8
    $Border.Margin = '0,0,0,8'

    if ($IsCurrent) {
        $Border.Background = '#E6F4EA'
        $Border.BorderBrush = '#34A853'
        $Border.BorderThickness = 2
    }
    elseif ($IsNext) {
        $Border.Background = '#E8F0FE'
        $Border.BorderBrush = '#4285F4'
        $Border.BorderThickness = 2
    }
    elseif ($IsPrevious) {
        $Border.Background = '#F3F4F6'
        $Border.BorderBrush = '#D1D5DB'
    }

    $Panel = [Windows.Controls.StackPanel]::new()

    $Time = [Windows.Controls.TextBlock]::new()
    if ($CalendarEvent.IsAllDay) {
        $Time.Text = 'All day'
    }
    else {
        $Time.Text = '{0:HH:mm} - {1:HH:mm}' -f
            $CalendarEvent.Start,
            $CalendarEvent.End
    }
    $Time.Foreground = 'DimGray'
    [void]$Panel.Children.Add($Time)

    $Subject = [Windows.Controls.TextBlock]::new()
    $Subject.Text = if ($CalendarEvent.Subject) {
        $CalendarEvent.Subject
    }
    else {
        '(No subject)'
    }
    $Subject.FontWeight = 'SemiBold'
    $Subject.FontSize = 14
    $Subject.TextWrapping = 'Wrap'

    if ($IsPrevious) {
        $Subject.Foreground = 'Gray'
    }

    [void]$Panel.Children.Add($Subject)

    if ($IsCurrent -or $IsNext -or $IsPrevious) {
        $StateText = [Windows.Controls.TextBlock]::new()
        $StateText.Margin = '0,3,0,0'
        $StateText.FontWeight = 'SemiBold'

        if ($IsCurrent) {
            $StateText.Text = 'In progress'
            $StateText.Foreground = '#188038'
        }
        elseif ($IsNext) {
            $StateText.Text = 'Next meeting'
            $StateText.Foreground = '#1A73E8'
        }
        else {
            $StateText.Text = 'Previous meeting'
            $StateText.Foreground = 'Gray'
        }

        [void]$Panel.Children.Add($StateText)
    }

    if ($IsNext) {
        $Countdown = [Windows.Controls.TextBlock]::new()
        $Countdown.FontWeight = 'SemiBold'
        $Countdown.Foreground = '#1A73E8'
        $Countdown.Margin = '0,4,0,0'
        [void]$Panel.Children.Add($Countdown)

        $script:NextEventStart = $CalendarEvent.Start
        $script:CountdownText  = $Countdown
    }

    if ($CalendarEvent.Location) {
        $Location = [Windows.Controls.TextBlock]::new()
        $Location.Text = $CalendarEvent.Location
        $Location.Foreground = 'DimGray'
        $Location.Margin = '0,3,0,0'
        $Location.TextWrapping = 'Wrap'
        [void]$Panel.Children.Add($Location)
    }

    # Before the 15-minute join window, retain an ordinary Join button. From
    # 15 minutes before the start until the event ends, promote it to Join Now.
    # Completed meetings do not get a Join button.
    if ($CalendarEvent.JoinUrl -and $Now -lt $CalendarEvent.End) {
        $Button = [Windows.Controls.Button]::new()
        $Button.HorizontalAlignment = 'Left'
        $Button.Margin = '0,8,0,0'
        $Button.Padding = '12,4'
        $Button.Tag = $CalendarEvent.JoinUrl

        $InsideJoinWindow = (
            -not $CalendarEvent.IsAllDay -and
            $Now -ge $CalendarEvent.Start.Subtract($script:JoinNowLeadTime)
        )

        if ($InsideJoinWindow) {
            $Button.Content = 'Join Now'
            $Button.FontWeight = 'SemiBold'
            $Button.Background = '#1A73E8'
            $Button.Foreground = 'White'
        }
        else {
            $Button.Content = 'Join'
        }

        $Button.Add_Click({
            param($AppSender, $AppEventArgs)
            Start-Process -FilePath ([string]$AppSender.Tag)
        })

        [void]$Panel.Children.Add($Button)
    }

    $Border.Child = $Panel
    return $Border
}

# -----------------------------------------------------------------------------
# Calendar refresh and rendering
# -----------------------------------------------------------------------------

function Update-Calendar {
    [CmdletBinding()]
    param(
        [string]$Reason = 'manual refresh'
    )

    if ($script:IsRefreshing) {
        return
    }

    $script:IsRefreshing = $true
    $RefreshTimer = [System.Diagnostics.Stopwatch]::StartNew()

    $script:RefreshButton.IsEnabled = $false
    $script:RefreshButton.Content = 'Refreshing...'

    # Force WPF to show the status before the synchronous Graph request.
    If ($script:Window.IsVisible) {
        $script:Window.Dispatcher.Invoke([Windows.Threading.DispatcherPriority]::Render, [Action]{}
    )
}
    try {
        [array]$Events = Get-CalendarEvents -Date $script:SelectedDate
        $Now = Get-OutlookLocalNow
        $ViewingToday = ($script:SelectedDate.Date -eq $Now.Date)

        $ActiveEvents = @($Events | Where-Object { -not $_.IsCancelled } | Sort-Object Start, End  )

        $TimedEvents = @($ActiveEvents | Where-Object { -not $_.IsAllDay } )

        # Show all-day events, current meetings, all future meetings, and only
        # the most recently completed meeting. Older completed events disappear.

        If ($ViewingToday) {
           $NextEvent = $TimedEvents |
            Where-Object { $_.Start -gt $Now } | Sort-Object Start, End | Select-Object -First 1

            $PreviousEvent = $TimedEvents | Where-Object { $_.End -le $Now } | Sort-Object End -Descending
              | Select-Object -First 1

            $DisplayEvents = @($ActiveEvents | Where-Object {
                $_.IsAllDay -or $_.End -gt $Now -or ($null -ne $PreviousEvent -and $_.Id -eq $PreviousEvent.Id) } |
            Sort-Object @{ Expression = { If ($_.IsAllDay) { 0 } Else { 1 }}}, Start, End )
       } Else {

          # When browsing another day, show everything for that day.
          $NextEvent = $null
          $PreviousEvent = $null

          $DisplayEvents = @($ActiveEvents | Sort-Object @{Expression = {If ($_.IsAllDay) { 0 } Else { 1 }}}, Start, End )
       }

        $script:EventPanel.Children.Clear()
        $script:NextEventStart  = $null 
        $script:CountdownText   = $null
        $script:NextStateChange = $null
        $script:DateHeading.Text = $script:SelectedDate.ToString('dddd, MMMM d')

        If ($DisplayEvents.Count -eq 0) {
            $Text = [Windows.Controls.TextBlock]::new()
            $Text.Text = 'Nothing else on the calendar.'
            $Text.FontSize = 14
            [void]$script:EventPanel.Children.Add($Text)
        } Else {
            ForEach ($CalendarEvent in $DisplayEvents) {
                $IsCurrent = ($ViewingToday -and -not $CalendarEvent.IsAllDay -and $Now -ge $CalendarEvent.Start -and $Now -lt $CalendarEvent.End)
                $IsNext = ($ViewingToday -and $null -ne $NextEvent -and $CalendarEvent.Id -eq $NextEvent.Id)
                $IsPrevious = ($ViewingToday -and $null -ne $PreviousEvent -and $CalendarEvent.Id -eq $PreviousEvent.Id)

                $Control = New-EventControl -CalendarEvent $CalendarEvent -Now $Now -IsCurrent:$IsCurrent -IsNext:$IsNext -IsPrevious:$IsPrevious

                [void]$script:EventPanel.Children.Add($Control)
            }
            Update-Countdown
        }

        # Refresh at the earliest future start or end boundary so highlighting,
        # visibility, and Join Now state are promoted promptly.
        $Boundaries = @(
            ForEach ($CalendarEvent in $TimedEvents) {
                $JoinWindowStart = $CalendarEvent.Start.Subtract($script:JoinNowLeadTime)
                If ($JoinWindowStart -gt $Now) {
                    $JoinWindowStart
                }
                If ($CalendarEvent.Start -gt $Now) {
                    $CalendarEvent.Start
                }
                If ($CalendarEvent.End -gt $Now) {
                    $CalendarEvent.End
                }
            }
        )

        $script:NextStateChange = $Boundaries | Sort-Object | Select-Object -First 1

        $script:LastRefreshText.Text = 'Updated {0:HH:mm}' -f (Get-Date)
        $script:LastRefreshText.Foreground = 'DimGray'

        # Debug line to show how many events are being displayed and how many are active. This is useful for troubleshooting and performance monitoring, but you don't need to output the information.
        Write-Host ('Calendar refresh ({0}): showing {1} of {2} active event(s)' -f $Reason, $DisplayEvents.Count, $ActiveEvents.Count )
    } Catch {
        $script:LastRefreshText.Text = 'Refresh failed {0:HH:mm}' -f (Get-Date)
        $script:LastRefreshText.Foreground = 'Firebrick'

        If ($script:EventPanel.Children.Count -eq 0) {
            $ErrorText = [Windows.Controls.TextBlock]::new()
            $ErrorText.Text = ("Unable to retrieve calendar events. {0}" -f $_.Exception.Message)            
            $ErrorText.Foreground = 'Firebrick'
            $ErrorText.TextWrapping = 'Wrap'
            [void]$script:EventPanel.Children.Add($ErrorText)
        }
        Write-Warning ('Calendar refresh failed: {0}' -f $_.Exception.Message)
    }
    finally {
        $RefreshTimer.Stop()
        $script:RefreshButton.Content = 'Refresh'
        $script:RefreshButton.IsEnabled = $true
        $script:IsRefreshing = $false
        Write-Host ('Calendar refresh: {0:N2} seconds' -f $RefreshTimer.Elapsed.TotalSeconds)
    }
}

# -----------------------------------------------------------------------------
# UI and notification-area initialization
# -----------------------------------------------------------------------------

function Update-DateStrip {

    $script:DateStrip.Children.Clear()

    for ($i = 0; $i -lt 7; $i++) {

        $Date = $script:StripStartDate.AddDays($i)
        $Button = New-Object System.Windows.Controls.Button
        $Button.Tag = $Date
        $Button.Margin = '1'
        $Button.Padding = '1'
        $Button.BorderThickness = '1'
        $Button.Cursor = 'Hand'

        #
        # Stack the weekday name above the date
        #
        $Content = New-Object System.Windows.Controls.StackPanel
        $Content.HorizontalAlignment = 'Center'

        $DayName = New-Object System.Windows.Controls.TextBlock
        $DayName.Text = $Date.ToString('ddd')
        $DayName.FontSize = 9
        $DayName.HorizontalAlignment = 'Center'

        $DayNumber = New-Object System.Windows.Controls.TextBlock
        $DayNumber.Text = $Date.Day.ToString()
        $DayNumber.FontSize = 15
        $DayNumber.FontWeight = 'SemiBold'
        $DayNumber.HorizontalAlignment = 'Center'

        [void]$Content.Children.Add($DayName)
        [void]$Content.Children.Add($DayNumber)

        $Button.Content = $Content

        #
        # Highlight the selected date
        #
        if ($Date.Date -eq $script:SelectedDate.Date) {
            $Button.Background = 'DodgerBlue'
            $Button.Foreground = 'White'
            $Button.BorderBrush = 'DodgerBlue'
        }
        else {
            $Button.Background = 'Transparent'
            $Button.Foreground = 'Black'
            $Button.BorderBrush = 'Transparent'
        }

        #
        # Select this date when clicked
        #
        $Button.Add_Click({
            $script:SelectedDate = ([DateTime]$this.Tag).Date
            Update-DateStrip
            Update-Calendar -Reason 'date selected'
        })

        [void]$script:DateStrip.Children.Add($Button)
    }

   $script:MonthHeading.Text = $script:SelectedDate.ToString('MMMM yyyy')
   $script:DateHeading.Text = $script:SelectedDate.ToString('dddd, MMMM d')
}

function Start-CalendarCompanion {
    [CmdletBinding()]
    param()

    $script:Application = [Windows.Application]::Current

    If ($null -eq $script:Application) {
        $script:Application = [Windows.Application]::new() 
    }

    $script:Application.ShutdownMode = [Windows.ShutdownMode]::OnExplicitShutdown

    Connect-MgGraph -Scopes 'Calendars.Read', 'MailboxSettings.Read' -NoWelcome

    # This line is only necessary if using the Microsoft Graph PowerShell SDK.
    # $Script:User = Get-MgUser -UserId (Get-MgContext).Account

    # Get the time zone that Outlook uses for the signed-in user. This is used to request calendar events in the correct time zone.
    $script:GraphTimeZone = Get-OutlookTimeZone
    $script:OutlookTimeZone = [TimeZoneInfo]::FindSystemTimeZoneById($script:GraphTimeZone)
    # Write-Host ("Outlook time zone: {0}" -f $script:GraphTimeZone)

    $Xaml = @"
<Window
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    Title="PowerShell Calendar Companion"
    Height="620"
    Width="400"
    MinHeight="420"
    MinWidth="340"
    WindowStartupLocation="CenterScreen"
    ResizeMode="CanResizeWithGrip"
    ShowInTaskbar="True">

    <DockPanel Margin="12">

    <!-- Calendar navigation area -->
    <StackPanel DockPanel.Dock="Top" Margin="0,0,0,12">

    <!-- Month heading and navigation buttons -->
    <Grid Margin="0,0,0,5">
    <Grid.ColumnDefinitions>
    <ColumnDefinition Width="Auto" />
    <ColumnDefinition Width="*" />
    <ColumnDefinition Width="Auto" />
    </Grid.ColumnDefinitions>

    <Button
    Name="PreviousDateButton"
    Grid.Column="0"
    Content="&lt;"
    Width="28"
    Height="26"
    Padding="0"
    FontSize="14"
    ToolTip="Previous dates" />

    <TextBlock
    Name="MonthHeading"
    Grid.Column="1"
    HorizontalAlignment="Center"
    VerticalAlignment="Center"
    FontSize="14"
    FontWeight="SemiBold" />

    <Button
    Name="NextDateButton"
    Grid.Column="2"
    Content="&gt;"
    Width="28"
    Height="26"
    Padding="0"
    FontSize="14"
    ToolTip="Next dates" />
    </Grid>

    <!-- Seven-day date strip -->
    <UniformGrid
    Name="DateStrip"
    Columns="7"
    Rows="1"
    Margin="0,2,0,8" />

 <!-- Selected date and refresh controls -->
    <Grid>
    <Grid.ColumnDefinitions>
    <ColumnDefinition Width="*" />
    <ColumnDefinition Width="Auto" />
    </Grid.ColumnDefinitions>

    <TextBlock
    Name="DateHeading"
    Grid.Column="0"
    FontSize="20"
    FontWeight="SemiBold"
    VerticalAlignment="Center" />

    <StackPanel
    Grid.Column="1"
    Margin="10,0,0,0">

    <Button
    Name="RefreshButton"
    Content="Refresh"
    Padding="12,5" />

    <TextBlock
    Name="LastRefreshText"
    Text="Not refreshed yet"
    FontSize="11"
    Foreground="DimGray"
    HorizontalAlignment="Center"
    Margin="0,3,0,0" />

    </StackPanel>
    </Grid>

    </StackPanel>

    <!-- Calendar events -->
    <ScrollViewer VerticalScrollBarVisibility="Auto">
    <StackPanel Name="EventPanel" />
    </ScrollViewer>

 </DockPanel>
</Window>
"@

    $Reader = [System.Xml.XmlNodeReader]::new([xml]$Xaml)
    $script:Window = [Windows.Markup.XamlReader]::Load($Reader)

    $script:DateHeading     = $script:Window.FindName('DateHeading')
    $script:LastRefreshText = $script:Window.FindName('LastRefreshText')
    $script:EventPanel      = $script:Window.FindName('EventPanel')
    $script:RefreshButton   = $script:Window.FindName('RefreshButton')
    $script:DateStrip          = $script:Window.FindName('DateStrip')
    $script:MonthHeading       = $script:Window.FindName('MonthHeading')
    $script:PreviousDateButton = $script:Window.FindName('PreviousDateButton')
    $script:NextDateButton     = $script:Window.FindName('NextDateButton')

    $script:SelectedDate  = (Get-OutlookLocalNow).Date
    $script:StripStartDate = (Get-OutlookLocalNow).Date.AddDays(-3)

    Update-DateStrip

    $script:PreviousDateButton.Add_Click({
        $script:SelectedDate = $script:SelectedDate.AddDays(-1)
        $script:StripStartDate = $script:SelectedDate.AddDays(-3)
        Update-DateStrip
        Update-Calendar -Reason 'previous date'
    })
    
    $script:NextDateButton.Add_Click({
        $script:SelectedDate = $script:SelectedDate.AddDays(1)
        $script:StripStartDate = $script:SelectedDate.AddDays(-3)

        Update-DateStrip
        Update-Calendar -Reason 'next date'

    })

    $script:RefreshButton.Add_Click({
        Update-Calendar -Reason 'manual refresh'
    })

    # Countdown/state timer: local UI updates plus immediate promotion at event
    # start and end boundaries.
    $script:CountdownTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:CountdownTimer.Interval = $script:CountdownRefresh
    $script:CountdownTimer.Add_Tick({
        Update-Countdown
    })

    # Separate five-minute timer for calendar changes made in Outlook.
    $script:AutomaticTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:AutomaticTimer.Interval = $script:AutomaticRefresh
    $script:AutomaticTimer.Add_Tick({Update-Calendar -Reason 'automatic refresh' })

    # Notification-area icon.

    $script:TrayIcon = [System.Windows.Forms.NotifyIcon]::new()
    $script:TrayIcon.Icon = [System.Drawing.SystemIcons]::Application
    $script:TrayIcon.Text = 'PowerShell Calendar Companion'

    # Build the notification-area menu.

    $TrayMenu = [System.Windows.Forms.ContextMenuStrip]::new()
    $OpenItem = [System.Windows.Forms.ToolStripMenuItem]::new('Open Calendar')  
    $RefreshItem = [System.Windows.Forms.ToolStripMenuItem]::new('Refresh')
    $ExitItem = [System.Windows.Forms.ToolStripMenuItem]::new('Exit')

    $OpenItem.Add_Click({Show-CalendarWindow})
    $RefreshItem.Add_Click({Update-Calendar -Reason 'notification-area refresh'})
    $ExitItem.Add_Click({Stop-CalendarCompanion})

    [void]$TrayMenu.Items.Add($OpenItem)
    [void]$TrayMenu.Items.Add($RefreshItem)
    [void]$TrayMenu.Items.Add([System.Windows.Forms.ToolStripSeparator]::new())
    [void]$TrayMenu.Items.Add($ExitItem)

    # Restore the window by double-clicking the notification icon.

    $script:TrayIcon.Add_DoubleClick({Show-CalendarWindow})

# Explicitly display the menu on a right-button release. This avoids relying on NotifyIcon.ContextMenuStrip to
# display the menu automatically.

    $script:TrayIcon.Add_MouseUp({
    param($AppSender, $AppEventArgs)

    If ($AppEventArgs.Button -eq [System.Windows.Forms.MouseButtons]::Right) {
        $TrayMenu.Show([System.Windows.Forms.Cursor]::Position)
    }
})

    $script:TrayIcon.Visible = $true

    # Closing or minimizing hides the window. Exit is available from the tray
    # menu so the notification-area process remains deliberate and predictable.
    $script:Window.Add_Closing({
    param($AppSender, $AppEventArgs)

    if (-not $script:ExitRequested) {

        $AppEventArgs.Cancel = $true
        Send-CalendarWindowToTray

        If (-not $script:TrayTipShown) {
            $script:TrayIcon.BalloonTipTitle = 'PowerShell Calendar Companion'
            $script:TrayIcon.BalloonTipText = 'PowerShell Calendar Companion is still running in the notification area.'
            $script:TrayIcon.BalloonTipIcon = [System.Windows.Forms.ToolTipIcon]::Info
            $script:TrayIcon.ShowBalloonTip(3000)
            $script:TrayTipShown = $true
        }
    }
})

    $script:Window.Add_StateChanged({

    If ($script:Window.WindowState -eq [Windows.WindowState]::Minimized) {

        $script:Window.ShowInTaskbar = $false

        If (-not $script:TrayTipShown) {
            $script:TrayIcon.BalloonTipTitle = 'PowerShell Calendar Companion'
            $script:TrayIcon.BalloonTipText = 'PowerShell Calendar Companion is still running in the notification area.'
            $script:TrayIcon.BalloonTipIcon = [System.Windows.Forms.ToolTipIcon]::Info
            $script:TrayIcon.ShowBalloonTip(3000)
            $script:TrayTipShown = $true
        }
    }
})

    # Waiting for ContentRendered makes Refreshing... and the initial request
    # visible instead of delaying the first appearance of the window.
    $script:Window.Add_ContentRendered({
        If (-not $script:ApplicationStarted) {
            $script:ApplicationStarted = $true
            Update-Calendar -Reason 'initial load'
            $script:CountdownTimer.Start()
            $script:AutomaticTimer.Start()
        }
    })

try {
    $script:Window.Show()
    [void]$script:Application.Run()
}
finally {
    if ($null -ne $script:CountdownTimer) {
        $script:CountdownTimer.Stop()
    }

    if ($null -ne $script:AutomaticTimer) {
        $script:AutomaticTimer.Stop()
    }

    if ($null -ne $script:TrayIcon) {
        $script:TrayIcon.Visible = $false
        $script:TrayIcon.Dispose()
    }

    if ($null -ne $TrayMenu) {
        $TrayMenu.Dispose()
    }
}
   
}

# And off we go...
Start-CalendarCompanion

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com or https://www.petri.com. See our post about the Microsoft 365 for IT Pros repository # https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the need of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.