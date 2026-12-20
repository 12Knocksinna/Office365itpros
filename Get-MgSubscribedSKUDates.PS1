# Get-MgSubscribedSKUDates.PS1
# An enhancement to the standard Get-MgSubscribedSKU cmdlet to add renewal dates to the output
#
# V1.0 1-June-2023
# GitHub Link: https://github.com/12Knocksinna/Office365itpros/blob/master/Get-MgSubscribedSKUDates.PS1
# See https://office365itpros.com/2023/07/06/microsoft-365-subscriptions-ps/ for an article

# Directory.Read.All will do too, but LicenseAssignment.Read.All is the lowest privilege permission to read SKUs. Organization.Read.All is
# needed to read subscriptions
$Context = Get-MgContext
$RequiredScopes = @('LicenseAssignment.Read.All', 'Organization.Read.All')
$ContextScopes = @()
If ($Context) {
    $ContextScopes = @($Context.Scopes | ForEach-Object { ($_ -split '/')[-1] })
}
$MissingScopes = @($RequiredScopes | Where-Object { $_ -notin $ContextScopes })
If (-not $Context -or $MissingScopes.Count -gt 0) {
    Connect-MgGraph -NoWelcome -Scopes $RequiredScopes
}

[array]$Skus = Get-MgSubscribedSku
$SkuReport = [System.Collections.Generic.List[Object]]::new()
ForEach ($Sku in $Skus) {
    $DataLine = [PSCustomObject][Ordered]@{
        SkuPartNumber = $Sku.SkuPartNumber
        SkuId         = $Sku.SkuId
        ActiveUnits   = $Sku.PrepaidUnits.Enabled
        WarningUnits  = $Sku.PrepaidUnits.Warning
        ConsumedUnits = $Sku.ConsumedUnits 
    }
    $SkuReport.Add($Dataline)
}

# Get the renewal data
# $Uri = "https://graph.microsoft.com/V1.0/directory/subscriptions"
# [array]$SkuData = Invoke-MgGraphRequest -Uri $Uri -Method Get
[array]$SKUData = Get-MgDirectorySubscription
# Remove any non-enabled entries
$SkuData = $SkuData | Where-Object { $_.Status -eq 'Enabled' }

# Put the renewal information into a hash table
$SkuHash = @{}
ForEach ($SubscriptionGroup in ($SkuData | Group-Object -Property SkuId)) {
    $RenewalDate = $SubscriptionGroup.Group.nextLifecycleDateTime |
        Where-Object { $null -ne $_ } |
        Sort-Object |
        Select-Object -First 1
    If ($RenewalDate) {
        $SkuHash[[string]$SubscriptionGroup.Name] = $RenewalDate
    }
}
# Update the report with the renewal information
ForEach ($R in $SkuReport) {
    $DaysToRenew = $null
    $SkuRenewalDate = $SkuHash[[string]$R.SkuId]
    If ($SkuRenewalDate) {
        $RenewalDateTime = [datetimeoffset]::Parse([string]$SkuRenewalDate)
        $FormattedRenewalDate = $RenewalDateTime.ToString('dd-MMM-yyyy HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
        $RenewalDate = $RenewalDateTime.Date
        $DaysToRenew = ($RenewalDate - (Get-Date).Date).Days
    } Else {
        $FormattedRenewalDate = $null
    }
    $R | Add-Member -NotePropertyName "Renewal date" -NotePropertyValue $FormattedRenewalDate -Force
    $R | Add-Member -NotePropertyName "Days to renewal" -NotePropertyValue $DaysToRenew -Force
}
$SkuReport | Format-Table SkuPartNumber, ActiveUnits, WarningUnits, ConsumedUnits, "Renewal date", "Days to renewal" -AutoSize

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository 
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the needs of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.