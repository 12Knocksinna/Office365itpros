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

    V1.0 3-Dec-2026
    GitHub Link: https://github.com/12Knocksinna/Office365itpros/blob/master/Run-CompanionCalendarApp.PS1
#>

$ErrorActionPreference = 'Stop'

# Must be on Windows to use WPF
If (-not $IsWindows) {
    throw 'Calendar Companion requires Windows because it uses WPF and Windows Forms.'
}

# Must be running in STA mode to use WPF
if ([Threading.Thread]::CurrentThread.ApartmentState -ne [Threading.ApartmentState]::STA ) {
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
$script:Application = $null

# -----------------------------------------------------------------------------
# Microsoft Graph
# -----------------------------------------------------------------------------

function Get-OutlookTimeZone {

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
    param()

    # function to return the calendar events for today. The function uses Microsoft Graph to get the events for the signed-in user. 
    # The function returns a list of custom objects with the following properties:
        
    $Today    = (Get-Date).Date
    $Tomorrow = $Today.AddDays(1)

    $Start = [Uri]::EscapeDataString($Today.ToString('yyyy-MM-ddTHH:mm:ss'))
    $End = [Uri]::EscapeDataString($Tomorrow.ToString('yyyy-MM-ddTHH:mm:ss'))
    $Filter = "?startDateTime=$Start&endDateTime=$End&`$top=100&`$orderby=start/dateTime&`$select=id,subject,start,end,location,isOnlineMeeting,onlineMeeting,isAllDay,isCancelled"

    $Uri =  ("https://graph.microsoft.com/v1.0/me/calendarView{0}" -f $Filter)
           
    $Headers = @{Prefer = 'outlook.timezone="{0}"' -f $script:GraphTimeZone}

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
    $script:Window.WindowState =
        [Windows.WindowState]::Normal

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
    $script:Window.WindowState =
        [Windows.WindowState]::Minimized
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

# -----------------------------------------------------------------------------
# Countdown and state transitions
# -----------------------------------------------------------------------------

function Update-Countdown {
    $Now = Get-Date

    # Rebuild the calendar at the next start or end boundary. This promotes the
    # new current meeting and next meeting without waiting for the five-minute
    # automatic refresh.
    If (
        $null -ne $script:NextStateChange -and
        $Now -ge $script:NextStateChange -and
        -not $script:IsRefreshing
    ) {
        Update-Calendar -Reason 'meeting state changed'
        return
    }

    if (
        $null -eq $script:NextEventStart -or
        $null -eq $script:CountdownText
    ) {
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

        if ($Minutes -le 1) {
            $script:CountdownText.Text = 'Starts in 1 min'
        }
        else {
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
  if ($script:Window.IsVisible) {

    $script:Window.Dispatcher.Invoke(
        [Windows.Threading.DispatcherPriority]::Render,
        [Action]{}
    )
}
    try {
        $Events = @(Get-CalendarEvents)
        $Now = Get-Date

        $ActiveEvents = @($Events | Where-Object { -not $_.IsCancelled } | Sort-Object Start, End  )

        $TimedEvents = @($ActiveEvents | Where-Object { -not $_.IsAllDay } )

        $NextEvent = $TimedEvents |  Where-Object { $_.Start -gt $Now } | Sort-Object Start, End | Select-Object -First 1

        $PreviousEvent = $TimedEvents | Where-Object { $_.End -le $Now } | Sort-Object End -Descending | Select-Object -First 1

        # Show all-day events, current meetings, all future meetings, and only
        # the most recently completed meeting. Older completed events disappear.
        $DisplayEvents = @( $ActiveEvents | Where-Object {
                    $_.IsAllDay -or
                    $_.End -gt $Now -or
                    ( $null -ne $PreviousEvent -and $_.Id -eq $PreviousEvent.Id)
                } |  Sort-Object  @{ Expression = { if ($_.IsAllDay) { 0 } else { 1 } } },Start, End
        )

        $script:EventPanel.Children.Clear()
        $script:NextEventStart  = $null 
        $script:CountdownText   = $null
        $script:NextStateChange = $null
        $script:DateHeading.Text = Get-Date -Format 'dddd, MMMM d'

        if ($DisplayEvents.Count -eq 0) {
            $Text = [Windows.Controls.TextBlock]::new()
            $Text.Text = 'Nothing else on the calendar.'
            $Text.FontSize = 14
            [void]$script:EventPanel.Children.Add($Text)
        }
        else {
            foreach ($CalendarEvent in $DisplayEvents) {
                $IsCurrent = (
                    -not $CalendarEvent.IsAllDay -and
                    $Now -ge $CalendarEvent.Start -and
                    $Now -lt $CalendarEvent.End
                )

                $IsNext = (
                    $null -ne $NextEvent -and
                    $CalendarEvent.Id -eq $NextEvent.Id
                )

                $IsPrevious = (
                    $null -ne $PreviousEvent -and
                    $CalendarEvent.Id -eq $PreviousEvent.Id
                )

                $Control = New-EventControl -CalendarEvent $CalendarEvent -Now $Now -IsCurrent:$IsCurrent -IsNext:$IsNext -IsPrevious:$IsPrevious

                [void]$script:EventPanel.Children.Add($Control)
            }

            Update-Countdown
        }

        # Refresh at the earliest future start or end boundary so highlighting,
        # visibility, and Join Now state are promoted promptly.
        $Boundaries = @(
            foreach ($CalendarEvent in $TimedEvents) {
                $JoinWindowStart =
                    $CalendarEvent.Start.Subtract($script:JoinNowLeadTime)

                if ($JoinWindowStart -gt $Now) {
                    $JoinWindowStart
                }
                if ($CalendarEvent.Start -gt $Now) {
                    $CalendarEvent.Start
                }
                if ($CalendarEvent.End -gt $Now) {
                    $CalendarEvent.End
                }
            }
        )

        $script:NextStateChange = $Boundaries |
            Sort-Object |
            Select-Object -First 1

        $script:LastRefreshText.Text =
            'Updated {0:HH:mm}' -f (Get-Date)
        $script:LastRefreshText.Foreground = 'DimGray'

        Write-Host (
            'Calendar refresh ({0}): showing {1} of {2} active event(s)' -f
            $Reason,
            $DisplayEvents.Count,
            $ActiveEvents.Count
        )
    }
    catch {
        $script:LastRefreshText.Text =
            'Refresh failed {0:HH:mm}' -f (Get-Date)
        $script:LastRefreshText.Foreground = 'Firebrick'

        if ($script:EventPanel.Children.Count -eq 0) {
            $ErrorText = [Windows.Controls.TextBlock]::new()
            $ErrorText.Text = (
                "Unable to retrieve calendar events. {0}" -f
                $_.Exception.Message
            )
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

        Write-Host (
            'Calendar refresh: {0:N2} seconds' -f
            $RefreshTimer.Elapsed.TotalSeconds
        )
    }
}

# -----------------------------------------------------------------------------
# UI and notification-area initialization
# -----------------------------------------------------------------------------

function Start-CalendarCompanion {
    [CmdletBinding()]
    param()

    $script:Application = [Windows.Application]::new()

    # Hiding or closing the WPF window must not terminate the
    # application. Exit is controlled by the notification-area menu.
    $script:Application.ShutdownMode = [Windows.ShutdownMode]::OnExplicitShutdown

    Connect-MgGraph -Scopes 'Calendars.Read', 'MailboxSettings.Read' -NoWelcome

    # This line is only necessary if using the Microsoft Graph PowerShell SDK.
    # $Script:User = Get-MgUser -UserId (Get-MgContext).Account

    # Get the time zone that Outlook uses for the signed-in user. This is used to request calendar events in the correct time zone.
    $script:GraphTimeZone = Get-OutlookTimeZone
    # Write-Host ("Outlook time zone: {0}" -f $script:GraphTimeZone)

    $Xaml = @"
<Window
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    Title="PowerShell Calendar Companion"
    Height="560"
    Width="400"
    MinHeight="360"
    MinWidth="340"
    WindowStartupLocation="CenterScreen"
    ResizeMode="CanResizeWithGrip"
    ShowInTaskbar="True">

    <DockPanel Margin="12">
        <Grid DockPanel.Dock="Top" Margin="0,0,0,12">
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

            <StackPanel Grid.Column="1" Margin="10,0,0,0">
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

    $script:RefreshButton.Add_Click({
        Update-Calendar -Reason 'manual refresh'
    })

    # Countdown/state timer: local UI updates plus immediate promotion at event
    # start and end boundaries.
    $script:CountdownTimer =
        [Windows.Threading.DispatcherTimer]::new()
    $script:CountdownTimer.Interval = $script:CountdownRefresh
    $script:CountdownTimer.Add_Tick({
        Update-Countdown
    })

    # Separate five-minute timer for calendar changes made in Outlook.
    $script:AutomaticTimer =
        [Windows.Threading.DispatcherTimer]::new()
    $script:AutomaticTimer.Interval = $script:AutomaticRefresh
    $script:AutomaticTimer.Add_Tick({
        Update-Calendar -Reason 'automatic refresh'
    })

# Notification-area icon.
# Notification-area icon.

$script:TrayIcon = [System.Windows.Forms.NotifyIcon]::new()
$script:TrayIcon.Icon =
    [System.Drawing.SystemIcons]::Application
$script:TrayIcon.Text =
    'PowerShell Calendar Companion'

# Build the notification-area menu.

$TrayMenu =
    [System.Windows.Forms.ContextMenuStrip]::new()

$OpenItem =
    [System.Windows.Forms.ToolStripMenuItem]::new(
        'Open Calendar'
    )

$RefreshItem =
    [System.Windows.Forms.ToolStripMenuItem]::new(
        'Refresh'
    )

$ExitItem =
    [System.Windows.Forms.ToolStripMenuItem]::new(
        'Exit'
    )

$OpenItem.Add_Click({
    Show-CalendarWindow
})

$RefreshItem.Add_Click({
    Update-Calendar -Reason 'notification-area refresh'
})

$ExitItem.Add_Click({
    Stop-CalendarCompanion
})

[void]$TrayMenu.Items.Add($OpenItem)
[void]$TrayMenu.Items.Add($RefreshItem)

[void]$TrayMenu.Items.Add(
    [System.Windows.Forms.ToolStripSeparator]::new()
)

[void]$TrayMenu.Items.Add($ExitItem)

# Restore the window by double-clicking the notification icon.

$script:TrayIcon.Add_DoubleClick({
    Show-CalendarWindow
})

# Explicitly display the menu on a right-button release.
# This avoids relying on NotifyIcon.ContextMenuStrip to
# display the menu automatically.

$script:TrayIcon.Add_MouseUp({
    param($AppSender, $AppEventArgs)

    if (
        $AppEventArgs.Button -eq
        [System.Windows.Forms.MouseButtons]::Right
    ) {
        $TrayMenu.Show(
            [System.Windows.Forms.Cursor]::Position
        )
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

        if (-not $script:TrayTipShown) {

            $script:TrayIcon.BalloonTipTitle =
                'PowerShell Calendar Companion'

            $script:TrayIcon.BalloonTipText =
                'PowerShell Calendar Companion is still running in the notification area.'

            $script:TrayIcon.BalloonTipIcon =
                [System.Windows.Forms.ToolTipIcon]::Info

            $script:TrayIcon.ShowBalloonTip(3000)
            $script:TrayTipShown = $true
        }
    }
})

$script:Window.Add_StateChanged({

    if (
        $script:Window.WindowState -eq
        [Windows.WindowState]::Minimized
    ) {

        $script:Window.ShowInTaskbar = $false

        if (-not $script:TrayTipShown) {

            $script:TrayIcon.BalloonTipTitle =
                'PowerShell Calendar Companion'

            $script:TrayIcon.BalloonTipText =
                'PowerShell Calendar Companion is still running in the notification area.'

            $script:TrayIcon.BalloonTipIcon =
                [System.Windows.Forms.ToolTipIcon]::Info

            $script:TrayIcon.ShowBalloonTip(3000)

            $script:TrayTipShown = $true
        }
    }
})

    # Waiting for ContentRendered makes Refreshing... and the initial request
    # visible instead of delaying the first appearance of the window.
    $script:Window.Add_ContentRendered({
        if (-not $script:ApplicationStarted) {
            $script:ApplicationStarted = $true
            Update-Calendar -Reason 'initial load'
            $script:CountdownTimer.Start()
            $script:AutomaticTimer.Start()
        }
    })

   try {

    # Display the main window before starting the application
    # message loop. OnExplicitShutdown decouples application
    # lifetime from window visibility.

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