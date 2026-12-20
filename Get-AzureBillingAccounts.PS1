
#Requires -Version 7.0
#Requires -Modules Az.Accounts, Az.Billing, Microsoft.Graph.Authentication

<#
.SYNOPSIS
    Reports Microsoft 365 billing accounts and subscriptions.

.DESCRIPTION
    Combines Azure Billing account and subscription information
    with Microsoft Graph commercial subscription data.

    Matches subscriptions using:
        Azure Billing subscription name
        Microsoft Graph commerceSubscriptionId

    Includes:
        - MCA and MOSA billing accounts
        - MOSA tenant-owned subscriptions
        - Microsoft 365 admin center subscriptions
        - Confirmed and assumed trial classifications
        - Known subscription replacement relationships
        - Unmatched billing subscriptions
        - Pagination for both APIs
        - CSV export

.PARAMETER AzureSubscriptionId
    Azure subscription ID used to establish the Azure context.

.PARAMETER OutputFile
    Path for the CSV report.
#>

param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [guid]$AzureSubscriptionId,

    [Parameter(Mandatory = $false)]
    [string]$OutputFile = "M365BillingSubscriptions.csv"
)

# Connect to Azure and Microsoft Graph

Connect-MgGraph -Scopes "Organization.Read.All" |  Out-Null
$TenantData = Get-MgOrganization
Set-AzContext -SubscriptionId $AzureSubscriptionId -Tenant $TenantData.Id | Out-Null
$User = (Get-MgContext).Account

Connect-AzAccount -SubscriptionId $AzureSubscriptionId -Tenant $TenantData.Id  -AccountId $User |  Out-Null

# Confirm the Azure context
$AzContext = Get-AzContext

Write-Host "Azure subscription: $($AzContext.Subscription.Name)"
Write-Host "Subscription ID: $($AzContext.Subscription.Id)"

# Known subscription replacement relationships.
# These relationships are manually confirmed.
# Do not infer replacements from matching SKUs.

$ReplacementMap = @{

    '53d3eb35-95d4-426c-8627-98b3358d1a35' = @{
        Status    = 'Replaced'
        RelatedId = '6c9db852-519d-4617-af38-ed8725c63cd1'
        Notes     = 'Expired Teams EEA subscription; replaced by a new subscription.'
    }

    '6c9db852-519d-4617-af38-ed8725c63cd1' = @{
        Status    = 'Replacement'
        RelatedId = '53d3eb35-95d4-426c-8627-98b3358d1a35'
        Notes     = 'Replacement for the expired Teams EEA subscription.'
    }
}

# Retrieve billing accounts


# ------------------------------------------------------------
# Known subscription replacement relationships
# ------------------------------------------------------------

$ReplacementMap = @{

    '53d3eb35-95d4-426c-8627-98b3358d1a35' = @{
        Status    = 'Replaced'
        RelatedId = '6c9db852-519d-4617-af38-ed8725c63cd1'
        Notes     = 'Expired Teams EEA subscription; replaced by a new subscription.'
    }

    '6c9db852-519d-4617-af38-ed8725c63cd1' = @{
        Status    = 'Replacement'
        RelatedId = '53d3eb35-95d4-426c-8627-98b3358d1a35'
        Notes     = 'Replacement for the expired Teams EEA subscription.'
    }
}

# ------------------------------------------------------------
# Helper: Retrieve paginated Azure Billing results
# ------------------------------------------------------------

function Get-BillingApiResults {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $Results = [System.Collections.Generic.List[object]]::new()

    $NextUri = $Path

    while ($NextUri) {

        $Response = Invoke-AzRestMethod `
            -Method GET `
            -Path $NextUri `
            -ErrorAction Stop

        if ($Response.StatusCode -ne 200) {
            throw "Azure Billing API returned HTTP $($Response.StatusCode): $($Response.Content)"
        }

        $Data = $Response.Content | ConvertFrom-Json

        foreach ($Item in $Data.value) {
            $Results.Add($Item)
        }

        $NextUri = $Data.nextLink
    }

    return $Results.ToArray()
}

# ------------------------------------------------------------
# Retrieve all accessible billing accounts
# ------------------------------------------------------------

$Path = "/providers/Microsoft.Billing/billingAccounts" +
        "?api-version=2024-04-01&includeAll=true"

[array]$BillingAccounts = Get-BillingApiResults -Path $Path

Write-Host "`nRetrieved $($BillingAccounts.Count) billing accounts"

$BillingAccounts |
    Select-Object name,
        @{N='DisplayName'; E={$_.properties.displayName}},
        @{N='AgreementType'; E={$_.properties.agreementType}},
        @{N='AccountType'; E={$_.properties.accountType}} |
    Format-Table -AutoSize

# ------------------------------------------------------------
# Retrieve Microsoft Graph commercial subscriptions
# ------------------------------------------------------------

$Uri = "https://graph.microsoft.com/beta/directory/subscriptions"

$GraphSubscriptions = [System.Collections.Generic.List[object]]::new()

do {

    $Response = Invoke-MgGraphRequest `
        -Method GET `
        -Uri $Uri

    foreach ($Subscription in $Response.value) {
        $GraphSubscriptions.Add($Subscription)
    }

    $Uri = $Response.'@odata.nextLink'

}
while ($Uri)

Write-Host "Retrieved $($GraphSubscriptions.Count) Graph subscriptions"

# Build Graph lookup

$GraphLookup = @{}

foreach ($Subscription in $GraphSubscriptions) {

    if ($Subscription.commerceSubscriptionId) {

        $Id = [string]$Subscription.commerceSubscriptionId

        $GraphLookup[$Id] = $Subscription
    }
}

# ------------------------------------------------------------
# Retrieve billing subscriptions for each account
# ------------------------------------------------------------

$BillingData = [System.Collections.Generic.List[object]]::new()

foreach ($Account in $BillingAccounts) {

    $BillingAccountId = [string]$Account.name
    $Properties = $Account.properties

    Write-Host "`nProcessing $($Properties.displayName)"
    Write-Host "Account: $BillingAccountId"
    Write-Host "Agreement: $($Properties.agreementType)"
    Write-Host "Type: $($Properties.accountType)"

    $Path = "/providers/Microsoft.Billing/billingAccounts/" +
            "$BillingAccountId/billingSubscriptions" +
            "?api-version=2024-04-01"

    if ($Properties.agreementType -eq 'MicrosoftOnlineServicesProgram') {
        $Path += "&includeTenantSubscriptions=true"
    }

    try {

        [array]$Subscriptions = Get-BillingApiResults -Path $Path

        Write-Host "Subscriptions retrieved: $($Subscriptions.Count)"
    }
    catch {

        Write-Warning "Unable to retrieve subscriptions for $BillingAccountId : $_"

        continue
    }

    foreach ($Subscription in $Subscriptions) {

        $BillingData.Add([PSCustomObject]@{

            BillingAccountId   = $BillingAccountId
            BillingAccount     = $Properties.displayName
            AgreementType      = $Properties.agreementType
            AccountType        = $Properties.accountType

            SubscriptionId     = [string]$Subscription.name
            Subscription       = $Subscription
        })
    }
}

# ------------------------------------------------------------
# MOSA deduplication
# ------------------------------------------------------------

# Identify subscription IDs returned by tenant-level MOSA accounts.

$TenantMosaIds = [System.Collections.Generic.HashSet[string]]::new(
    [System.StringComparer]::OrdinalIgnoreCase
)

foreach ($Item in $BillingData) {

    if (
        $Item.AgreementType -eq 'MicrosoftOnlineServicesProgram' -and
        $Item.AccountType -eq 'Tenant'
    ) {

        [void]$TenantMosaIds.Add($Item.SubscriptionId)
    }
}

# Retain:
#   1. All tenant-level MOSA subscriptions.
#   2. Individual MOSA subscriptions not present in tenant-level MOSA.
#   3. All MCA subscriptions.

$FilteredBillingData = [System.Collections.Generic.List[object]]::new()

$DuplicateCount = 0

foreach ($Item in $BillingData) {

    $IsIndividualMosa = (
        $Item.AgreementType -eq 'MicrosoftOnlineServicesProgram' -and
        $Item.AccountType -eq 'Individual'
    )

    if (
        $IsIndividualMosa -and
        $TenantMosaIds.Contains($Item.SubscriptionId)
    ) {

        $DuplicateCount++

        continue
    }

    $FilteredBillingData.Add($Item)
}

Write-Host "`nMOSA duplicate associations removed: $DuplicateCount"

# ------------------------------------------------------------
# Build combined report
# ------------------------------------------------------------

$Report = [System.Collections.Generic.List[object]]::new()

$MatchedIds = [System.Collections.Generic.HashSet[string]]::new(
    [System.StringComparer]::OrdinalIgnoreCase
)

foreach ($Item in $FilteredBillingData) {

    $SubscriptionId = $Item.SubscriptionId

    $GraphSubscription = $null

    if ($GraphLookup.ContainsKey($SubscriptionId)) {

        $GraphSubscription = $GraphLookup[$SubscriptionId]

        [void]$MatchedIds.Add($SubscriptionId)
    }

    $Properties = $Item.Subscription.properties

    $MatchStatus = if ($GraphSubscription) {
        'Matched'
    }
    else {
        'Billing only'
    }

    $Report.Add([PSCustomObject]@{

        BillingAccount          = $Item.BillingAccount
        BillingAccountId        = $Item.BillingAccountId
        AgreementType           = $Item.AgreementType
        AccountType             = $Item.AccountType

        BillingSubscriptionId   = $SubscriptionId
        BillingDisplayName      = $Properties.displayName
        ProductType             = $Properties.productType
        BillingStatus           = $Properties.status

        SkuPartNumber           = $GraphSubscription.skuPartNumber
        SkuId                   = $GraphSubscription.skuId
        CommerceSubscriptionId  = $GraphSubscription.commerceSubscriptionId
        GraphStatus             = $GraphSubscription.status
        TotalLicenses           = $GraphSubscription.totalLicenses
        IsTrial                 = $GraphSubscription.isTrial
        CreatedDateTime         = $GraphSubscription.createdDateTime
        NextLifecycleDateTime   = $GraphSubscription.nextLifecycleDateTime

        MatchStatus             = $MatchStatus
    })
}

# ------------------------------------------------------------
# Add Graph subscriptions without matching billing records
# ------------------------------------------------------------

foreach ($Subscription in $GraphSubscriptions) {

    $SubscriptionId = [string]$Subscription.commerceSubscriptionId

    if (-not $MatchedIds.Contains($SubscriptionId)) {

        $Report.Add([PSCustomObject]@{

            BillingAccount          = $null
            BillingAccountId        = $null
            AgreementType           = $null
            AccountType             = $null

            BillingSubscriptionId   = $null
            BillingDisplayName      = $null
            ProductType             = $null
            BillingStatus           = $null

            SkuPartNumber           = $Subscription.skuPartNumber
            SkuId                   = $Subscription.skuId
            CommerceSubscriptionId  = $SubscriptionId
            GraphStatus             = $Subscription.status
            TotalLicenses           = $Subscription.totalLicenses
            IsTrial                 = $Subscription.isTrial
            CreatedDateTime         = $Subscription.createdDateTime
            NextLifecycleDateTime   = $Subscription.nextLifecycleDateTime

            MatchStatus             = 'Microsoft 365 admin center'
        })
    }
}

# ------------------------------------------------------------
# Add renewal and replacement information
# ------------------------------------------------------------

foreach ($Record in $Report) {

    $SubscriptionId = if ($Record.CommerceSubscriptionId) {
        [string]$Record.CommerceSubscriptionId
    }
    else {
        [string]$Record.BillingSubscriptionId
    }

    $RenewalStatus = 'Not identified'
    $RenewalNotes = $null
    $RelatedSubscriptionId = $null

    if ($ReplacementMap.ContainsKey($SubscriptionId)) {

        $Replacement = $ReplacementMap[$SubscriptionId]

        $RenewalStatus = $Replacement.Status
        $RenewalNotes = $Replacement.Notes
        $RelatedSubscriptionId = $Replacement.RelatedId
    }

    $Record | Add-Member -NotePropertyMembers @{

        RenewalStatus         = $RenewalStatus
        RenewalNotes          = $RenewalNotes
        RelatedSubscriptionId = $RelatedSubscriptionId
    }
}

# ------------------------------------------------------------
# Classify trial subscriptions
# ------------------------------------------------------------

foreach ($Record in $Report) {

    $TrialStatus = 'Not identified'
    $TrialNotes = $null

    if ($Record.IsTrial -eq $true) {

        $TrialStatus = 'Confirmed trial'

        $TrialNotes = 'Microsoft Graph identifies this subscription as a trial.'
    }
    elseif (
        [string]::IsNullOrWhiteSpace($Record.BillingStatus) -and
        $Record.MatchStatus -eq 'Microsoft 365 admin center'
    ) {

        $TrialStatus = 'Assumed trial'

        $TrialNotes = 'No matching Azure Billing subscription was identified.'
    }
    elseif (
        $null -ne $Record.CommerceSubscriptionId -and
        $Record.IsTrial -eq $false
    ) {

        $TrialStatus = 'Not a trial'

        $TrialNotes = 'Microsoft Graph identifies this subscription as non-trial.'
    }

    $Record | Add-Member -NotePropertyMembers @{

        TrialStatus = $TrialStatus
        TrialNotes  = $TrialNotes
    }
}

# ------------------------------------------------------------
# Export report
# ------------------------------------------------------------

$OutputDirectory = Split-Path -Path $OutputFile -Parent

if (
    $OutputDirectory -and
    -not (Test-Path -LiteralPath $OutputDirectory)
) {

    New-Item `
        -Path $OutputDirectory `
        -ItemType Directory `
        -Force |
        Out-Null
}

$Report |
    Sort-Object BillingAccount, SkuPartNumber, BillingDisplayName |
    Export-Csv `
        -Path $OutputFile `
        -NoTypeInformation `
        -Encoding utf8

# ------------------------------------------------------------
# Summary
# ------------------------------------------------------------

Write-Host "`nSubscription matching summary"

$Report |
    Group-Object BillingAccount, MatchStatus |
    Select-Object Name, Count |
    Format-Table -AutoSize

Write-Host "`nTrial classification"

$Report |
    Group-Object TrialStatus |
    Select-Object Name, Count |
    Format-Table -AutoSize

Write-Host "`nKnown subscription replacements"

$Report |
    Where-Object RenewalStatus -ne 'Not identified' |
    Select-Object BillingAccount,
        SkuPartNumber,
        GraphStatus,
        RenewalStatus,
        RelatedSubscriptionId,
        RenewalNotes |
    Format-Table -AutoSize

Write-Host "`nUnmatched active subscriptions"

$Report |
    Where-Object {
        $_.MatchStatus -ne 'Matched' -and
        (
            $_.BillingStatus -eq 'Active' -or
            $_.GraphStatus -eq 'Enabled'
        )
    } |
    Select-Object BillingAccount,
        BillingDisplayName,
        ProductType,
        SkuPartNumber,
        MatchStatus,
        TrialStatus |
    Format-Table -AutoSize

Write-Host "`nTotal report records: $($Report.Count)"
Write-Host "Report exported to $OutputFile"


# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository 
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the needs of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.