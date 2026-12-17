# Report-MessageCenterPostsViaRSS.PS1
# Finds recent Microsoft 365 Message Center posts and emails the matching posts from the signed-in user account to
# a selected address for a DL containing people who want to know about MC posts.

# V1.0 17-Dec-2026
# GitHub link: https://github.com/12Knocksinna/Office365itpros/blob/master/Report-MessageCenterPostsViaRSS.PS1

# By default, the script reads the message post repository managed by Merril Fernando, but it could read others (if you change the code)
# The default lookback is the last seven days. This could be changed to generate a report based on whatever period you want.

Param (
    [string]$FeedUrl = "https://mc.merill.net/rss.xml",
    [int]$Days = 7,
    [switch]$NoSend
)

$RequiredTags = @("user impact", "new feature", "admin impact")
$Threshold = (Get-Date).ToUniversalTime().AddDays(-$Days)

Function ConvertTo-PlainText {
    Param([AllowNull()][string]$Text)

    If ([string]::IsNullOrWhiteSpace($Text)) {
        Return ""
    }

    $PlainText = [regex]::Replace($Text, "<[^>]+>", " ")
    $PlainText = [System.Net.WebUtility]::HtmlDecode($PlainText)
    Return ($PlainText -replace "\s+", " ").Trim()
}

Function Get-Html {
    Param([AllowNull()][string]$Text)
    Return [System.Security.SecurityElement]::Escape([string]$Text)
    # Helper function to return escaped version of text
}

Function Format-MessageCenterDate {
    Param([AllowNull()]$Date)

    If ($null -eq $Date -or [string]::IsNullOrWhiteSpace([string]$Date)) {
        Return ""
    }

    Try {
        $ParsedDate = [datetimeoffset]::Parse([string]$Date).UtcDateTime
        Return $ParsedDate.ToString("dd-MMM-yyyy HH:mm", [cultureinfo]::InvariantCulture)
    } Catch {
        Try {
            $ParsedDate = [datetime]::Parse([string]$Date).ToUniversalTime()
            Return $ParsedDate.ToString("dd-MMM-yyyy HH:mm", [cultureinfo]::InvariantCulture)
        } Catch {
            Return [string]$Date
        }
    }
}

Function Get-ArticleMeta {
    Param(
        [string]$Html,
        [string]$Name
    )

    $Match = [regex]::Match(
        $Html,
        '<meta\s+(?:property|name)="' + [regex]::Escape($Name) + '"\s+content="([^"]*)"',
        [Text.RegularExpressions.RegexOptions]::IgnoreCase
    )
    If ($Match.Success) {
        Return [System.Net.WebUtility]::HtmlDecode($Match.Groups[1].Value)
    }
    Return ""
}

# Start processing...
Write-Host ("Downloading Message Center RSS feed from {0}" -f $FeedUrl)
Try {
    $Response = Invoke-WebRequest -Uri $FeedUrl -UseBasicParsing -ErrorAction Stop
    [xml]$FeedXml = $Response.Content
} Catch {
    Throw "Unable to download RSS feed: $($_.Exception.Message)"
}

$RecentFeedItems = [System.Collections.Generic.List[Object]]::new()
ForEach ($Item in @($FeedXml.rss.channel.item)) {
    Try {
        $FeedDate = [datetimeoffset]::Parse([string]$Item.pubDate).UtcDateTime
    } Catch {
        Continue
    }

    If ($FeedDate -ge $Threshold) {
        $RecentFeedItems.Add([PSCustomObject]@{
            Title = [string]$Item.title
            Link = [string]$Item.link
            FeedDate = $FeedDate
            RssDescription = ConvertTo-PlainText ([string]$Item.description)
        })
    }
}

If ($RecentFeedItems.Count -eq 0) {
    Write-Host ("No feed items found in the last {0} days." -f $Days)
    Return
}

$Matches = [System.Collections.Generic.List[Object]]::new()
$Progress = 0
ForEach ($FeedItem in $RecentFeedItems) {
    $Progress++
    Write-Progress -Activity "Reading Message Center posts" -Status $FeedItem.Title `
        -PercentComplete (($Progress / $RecentFeedItems.Count) * 100)

    Try {
        $PostHtml = (Invoke-WebRequest -Uri $FeedItem.Link -UseBasicParsing -ErrorAction Stop).Content
    } Catch {
        Write-Warning ("Unable to read {0}: {1}" -f $FeedItem.Link, $_.Exception.Message)
        Continue
    }

    $Tags = @(
        [regex]::Matches($PostHtml, '<meta\s+(?:property|name)="article:tag"\s+content="([^"]*)"', `
            [Text.RegularExpressions.RegexOptions]::IgnoreCase) |
            ForEach-Object { [System.Net.WebUtility]::HtmlDecode($_.Groups[1].Value).Trim() }
    )

    # Article tag metadata can use property or name. The normalised tags keep matching case-insensitive.
    $MatchingTags = @(
        $Tags | Where-Object {
            $RequiredTags -contains $_.ToLowerInvariant()
        }
    )
    If ($MatchingTags.Count -eq 0) {
        Continue
    }

    $Published = Get-ArticleMeta -Html $PostHtml -Name "article:published_time"
    $Modified = Get-ArticleMeta -Html $PostHtml -Name "article:modified_time"

    $Summary = ""
    $SummaryMatch = [regex]::Match($PostHtml,'(?is)<h3[^>]*>\s*Summary\s*</h3>\s*(.*?)<h3',[Text.RegularExpressions.RegexOptions]::IgnoreCase)
    If ($SummaryMatch.Success) {
        $Summary = ConvertTo-PlainText $SummaryMatch.Groups[1].Value
    }
    If ([string]::IsNullOrWhiteSpace($Summary)) {
        $Summary = Get-ArticleMeta -Html $PostHtml -Name "description"
        If ([string]::IsNullOrWhiteSpace($Summary)) {
            $Summary = Get-ArticleMeta -Html $PostHtml -Name "og:description"
        }
        $Summary = [System.Net.WebUtility]::HtmlDecode($Summary)
    }
    If ([string]::IsNullOrWhiteSpace($Summary)) {
        $Summary = $FeedItem.RssDescription
    }

    $Matches.Add([PSCustomObject]@{
        Title = $FeedItem.Title
        Link = $FeedItem.Link
        Tags = $Tags
        MatchingTags = $MatchingTags
        Published = $Published
        Modified = $Modified
        FeedDate = $FeedItem.FeedDate
        Summary = $Summary
    })
}
Write-Progress -Activity "Reading Message Center posts" -Completed

$Matches = @($Matches | Sort-Object FeedDate -Descending)
Write-Host ("Found {0} matching post(s)." -f $Matches.Count)

$Rows = [System.Collections.Generic.List[string]]::new()
ForEach ($Post in $Matches) {
    $DateText = $Post.Modified
    If ([string]::IsNullOrWhiteSpace($DateText)) {
        $DateText = $Post.Published
    }
    If ([string]::IsNullOrWhiteSpace($DateText)) {
        $DateText = $Post.FeedDate
    }
    $DateText = Format-MessageCenterDate $DateText

    $TagBadges = [System.Collections.Generic.List[string]]::new()
    ForEach ($Tag in $Post.MatchingTags) {
        Switch ($Tag.ToLowerInvariant()) {
            "user impact" {
                $TagBadges.Add(('<span style="display:inline-block;background:#0078d4;color:#ffffff;border-radius:3px;padding:2px 7px;margin:0 6px 2px 0;font-weight:600;">{0}</span>' -f (Get-Html $Tag)))
            }
            "new feature" {
                $TagBadges.Add(('<span style="display:inline-block;background:#107c10;color:#ffffff;border-radius:3px;padding:2px 7px;margin:0 6px 2px 0;font-weight:600;">{0}</span>' -f (Get-Html $Tag)))
            }
            "admin impact" {
                $TagBadges.Add(('<span style="display:inline-block;background:#d83b01;color:#ffffff;border-radius:3px;padding:2px 7px;margin:0 6px 2px 0;font-weight:600;">{0}</span>' -f (Get-Html $Tag)))
            }
        }
    }

    $Rows.Add(@"
<section style="margin:0 0 20px 0">
  <h3 style="margin:0 0 5px 0"><a href="$(Get-Html $Post.Link)">$(Get-Html $Post.Title)</a></h3>
  <div><b>Tagged as:</b> $($TagBadges -join " ")</div>
  <div><b>Published/updated:</b> $(Get-Html $DateText)</div>
  <p style="margin:6px 0 0 0">$(Get-Html $Post.Summary)</p>
</section>
"@)
}

$HtmlBody = @"
<html>
<body style="font-family:Segoe UI,Arial,sans-serif">
  <h2>Microsoft 365 Message Center posts — impact, feature, or admin tags</h2>
  <p>Posts with RSS dates in the last $Days days: $($Matches.Count) matching post(s). Range starts $(Get-Html (Format-MessageCenterDate $Threshold)).</p>
  $($Rows -join "`n")
</body>
</html>
"@

$Matches | Select-Object Title, Link, @{N="Tagged as";E={$_.MatchingTags -join ", "}},
    @{N="Published";E={If ([string]::IsNullOrWhiteSpace([string]$_.Published)) {Format-MessageCenterDate $_.FeedDate} Else {Format-MessageCenterDate $_.Published}}},
    @{N="Modified";E={If ([string]::IsNullOrWhiteSpace([string]$_.Modified)) {Format-MessageCenterDate $_.FeedDate} Else {Format-MessageCenterDate $_.Modified}}},
    Summary |
    Format-Table -Wrap -AutoSize

If ($NoSend) {
    Write-Host "NoSend specified; email not sent."
    Return
}

Try {
    Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users.Actions -ErrorAction Stop
    $Context = Get-MgContext
    If ($null -eq $Context -or [string]::IsNullOrWhiteSpace($Context.Account)) {
        Connect-MgGraph -Scopes "User.Read", "Mail.Send" -NoWelcome
        $Context = Get-MgContext
    }
    # Update this address to make sure that it sends to the right recipient
    $Recipient = "AdminsUpdateDL@office365itpros.com"
    # Message is sent using signed-in user. If you run this script in app-only mode, the sender can be any
    # valid mailbox in the tenant, subject to RBAC for Applications scoping
    $MailSender = (Get-Mgcontext).Account
    If ([string]::IsNullOrWhiteSpace($MailSender)) {
        Throw "The signed-in Microsoft Graph account could not be determined."
    }

    $Message = @{
        subject = "Microsoft 365 Message Center posts — last $Days days"
        body = @{
            contentType = "HTML"
            content = $HtmlBody
        }
        toRecipients = @(
            @{
                emailAddress = @{ address = $Recipient }
            }
        )
    }
    $Params = @{
        message = $Message
        saveToSentItems = $true
    }

    Send-MgUserMail -UserId $MailSender -BodyParameter $Params
    Write-Host ("Sent the Message Center Posts report to {0}." -f $Recipient)
} Catch {
    Throw "Unable to send Microsoft Graph email: $($_.Exception.Message)"
}

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository 
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the needs of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.