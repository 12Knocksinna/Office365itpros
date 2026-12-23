# Report-AppsAndServicePrincipals.PS1
# A script (or runbook) to scan service principals and registered applications in an Entra ID (Azure AD) tenant
# and produce a report about their configuration, owners, permissions, and last sign-in activity.

# V1.0 21-Oct-2025
# V1.1 19-Aug-2026      Fix a few bugs!
# V1.2 22-Dec-2026      Bulletproof a few sections and make sure that the right scopes are used
# V1.3 22-Dec-2026      Make sure managed identities are not logged as not belonging to a tenant. 
#                       Make sure that app registrations without a valid owning tenant are logged as being owned by the tenant.
# V1.4 23-Dec-2026      Added administrator priority section to email

# GitHub link: https://github.com/12Knocksinna/Office365itpros/blob/master/Report-AppsAndServicePrincipals.PS1
# Associated article: https://practical365.com/service-principal-analysis-report/

# Use app-only mode to connect to Microsoft Graph or make sure that the signed in account holds one of the roles
# mentioned in https://learn.microsoft.com/en-us/graph/api/serviceprincipal-list-approleassignments
# Requires the Microsoft.Graph module

# If running interactively, don't use an elevated PowerShell (admin) session as you'll run into WAM problems 

# Build details for the service principal and application risk review section.
Function Format-RiskItem {
    param([string]$Name, [string]$OwningTenant, [string]$Details)

    If ([string]::IsNullOrWhiteSpace($OwningTenant)) { $OwningTenant = "Not available" }
    "<b>{0}</b> (Owning tenant: <b>{1}</b>) {2}" -f `
        [System.Net.WebUtility]::HtmlEncode($Name),
        [System.Net.WebUtility]::HtmlEncode($OwningTenant),
        [System.Net.WebUtility]::HtmlEncode($Details)
}

[array]$RequiredScopes = "RoleAssignmentSchedule.Read.Directory", "Application.Read.All", "CrossTenantInformation.ReadBasic.All", `
    "Mail.Send", "User.ReadBasic.All", "AuditLog.Read.All"
$Interactive = $false
$AppOnly = $false

# This section connects to Microsoft Graph using either app-only mode or interactive mode, depending on the context in which the script is run. 
# Make sure to adjust the app-only settings for your tenant.
# It also checks for the required permissions and sets up the environment for fetching service principal and application data.
$AppId = '562b6538-de32-4d6f-90c4-580f74ae9efd'
$TenantId = 'a662313f-14fc-43a2-9a7a-d2e27f4f3478'
$Thumbprint = '8CD4AD070C7447BA767EAB5DA659A02E6411BB80'

# Determine if we're interactive or in Azure Automation (or other non-interactive) context
If ([Environment]::UserInteractive) {
    # We're running interactively...
    Clear-Host
    Write-Host "Script running interactively... connecting to the Graph" -ForegroundColor Yellow
    Try {
        Connect-MgGraph -NoWelcome -Scopes $RequiredScopes -ErrorAction Stop
    } Catch {
        Throw "Interactive Microsoft Graph authentication failed: $($_.Exception.Message)"
    }
    If (-not (Get-MgContext)) {
        Throw "Interactive Microsoft Graph authentication did not establish a usable context"
    }
    $Interactive = $true
    # Email address to use when sending email from interactive session
    $MsgFrom = (Get-MgContext).Account
} Else {
    Write-Output "Executing the runbook to create the last service principal and app registration report..."

    Try {
        Connect-MgGraph -AppId $AppId -TenantId $TenantId -CertificateThumbprint $Thumbprint -NoWelcome -ErrorAction Stop
    } Catch {
        Write-Warning "Certificate authentication failed; attempting managed identity authentication: $($_.Exception.Message)"
        Try {
            Connect-MgGraph -Identity -NoWelcome -ErrorAction Stop
        } Catch {
            Throw "Managed identity Microsoft Graph authentication failed: $($_.Exception.Message)"
        }
    }

    $GraphContext = Get-MgContext
    If (-not $GraphContext) {
        Throw "Microsoft Graph authentication did not establish a usable context"
    }

    $AppOnly = $GraphContext.AuthType -eq "AppOnly"
    If ($AppOnly) {
        Write-Output "Connected to Microsoft Graph in app-only mode"
    }
    # Email address to use for app-only Azure Automation or runbook connections
    $MsgFrom = "no-reply@office365itpros.com"
}

# Check that we have the right permissions - in Azure Automation or app-onlu mode, we assume that the automation account has the right permissions
If ($Interactive) {
    [int]$RequiredScopesCount = $RequiredScopes.Count
    [string[]]$CurrentScopes = (Get-MgContext).Scopes
    [string[]]$RequiredScopes = $RequiredScopes

    $CheckScopes =[object[]][Linq.Enumerable]::Intersect($RequiredScopes,$CurrentScopes)
    If ($CheckScopes.Count -ne $RequiredScopesCount ) { 
        Write-Host ("To run this script, you need to connect to Microsoft Graph with the following scopes: {0}" -f $RequiredScopes) -ForegroundColor Red
        Disconnect-Graph
        Break
    }
}

# Get tenant name and host domain
$Organization = @(Get-MgOrganization -Property DisplayName, VerifiedDomains | Select-Object -First 1)[0]
$TenantName = [string]$Organization.DisplayName
[array]$VerifiedDomains = @($Organization.VerifiedDomains)
$HostDomain = [string](($VerifiedDomains | Where-Object {
    $_.IsDefault -eq $true -or [string]$_.IsDefault -eq "True"
} | Select-Object -First 1 -ExpandProperty Name))
If ([string]::IsNullOrWhiteSpace($HostDomain)) {
    $HostDomain = [string](($VerifiedDomains | Where-Object {
        $_.IsInitial -eq $true -or [string]$_.IsInitial -eq "True"
    } | Select-Object -First 1 -ExpandProperty Name))
}
If ([string]::IsNullOrWhiteSpace($HostDomain)) {
    $HostDomain = [string]($VerifiedDomains | Select-Object -First 1 -ExpandProperty Name)
}
If ([string]::IsNullOrWhiteSpace($HostDomain)) {
    $HostDomain = "Unknown"
}
$HostDomain = $HostDomain.Trim()
$script:HostDomain = $HostDomain
Write-Verbose ("Host domain selected for managed identities: {0}" -f $script:HostDomain)

# Set up to run
# Known Traitorware apps list - see https://huntresslabs.github.io/rogueapps/
[array]$TraitorWareApps = "em client", "perfectdata software", "newsletter software supermailer", "cloudsponge", "rclone"

# High-priority permissions that we should flag if found in apps
[array]$HighPriorityPermissions = "User.Read.All", "User.ReadWrite.All", "Mail.ReadWrite", "Mail.Read", "Files.Read.All", "Files.ReadWrite.All",`
    "Calendars.ReadWrite", "Mail.Send", "User.Export.All", "Directory.Read.All", "Exchange.ManageAsApp", "Directory.ReadWrite.All", `
    "Sites.ReadWrite.All", "Domain.ReadWrite.All", "Sites.Read.All", "Sites.FullControl.All", "Sites.Manage.All", `
    "Application.ReadWrite.All", "AppRoleAssignment.ReadWrite.All", "Group.ReadWrite.All", "Group.Read.All", `
    "RoleManagement.ReadWrite.Directory", "Mail-Advanced.ReadWrite.All", "Mail-Advanced.ReadWrite.Shared"

$currentDate = Get-Date

Write-Output "Fetching details of app roles (permissions)"
$GraphApp = Get-MgServicePrincipal -Filter "AppId eq '00000003-0000-0000-c000-000000000000'"
# Populate hash table with Graph permissions
$GraphRoles = @{}
ForEach ($Role in $GraphApp.AppRoles) { $GraphRoles.Add([string]$Role.Id, [string]$Role.Value) }
# Populate hash table with Exchange Online permissions
$ExoPermissions = @{}
$ExoApp = Get-MgServicePrincipal -Filter "AppId eq '00000002-0000-0ff1-ce00-000000000000'"
ForEach ($Role in $ExoApp.AppRoles) { $ExoPermissions.Add([string]$Role.Id, [string]$Role.Value) }
$O365Permissions = @{}
$O365API = Get-MgServicePrincipal -Filter "DisplayName eq 'Office 365 Management APIs'"
ForEach ($Role in $O365API.AppRoles) { $O365Permissions.Add([string]$Role.Id, [string]$Role.Value) }
$AzureADPermissions = @{}
$AzureAD = Get-MgServicePrincipal -Filter "DisplayName eq 'Windows Azure Active Directory'"
ForEach ($Role in $AzureAD.AppRoles) { $AzureADPermissions.Add([string]$Role.Id, [string]$Role.Value) }
$TeamsPermissions = @{}
$TeamsApp = Get-MgServicePrincipal -Filter "DisplayName eq 'Skype and Teams Tenant Admin API'"
ForEach ($Role in $TeamsApp.AppRoles) { $TeamsPermissions.Add([string]$Role.Id, [string]$Role.Value) }
$RightsManagementPermissions = @{}
$RightsManagementApp = Get-MgServicePrincipal -Filter "DisplayName eq 'Microsoft Rights Management Services'"
ForEach ($Role in $RightsManagementApp.AppRoles) { $RightsManagementPermissions.Add([string]$Role.Id, [string]$Role.Value) }

Write-Output "Fetching service principal sign-in activity records"
Try {
    [array]$SPSignInLogs = Get-MgBetaReportServicePrincipalSignInActivity -All 
    $SpSignInHash = @{}
    ForEach ($LogEntry in $SPSignInLogs) {
        $SpSignInHash.Add([string]$LogEntry.AppId, [string]$LogEntry.LastSignInActivity.LastSignInDateTime.DateTime)
    }
} Catch {
    Write-Error "Failed to retrieve service principal sign-in activity logs: $_"
    Return
}

# Define email address for message with report attachment - make sure to change this to the appropriate address for your tenant
$DestinationEmailAddress = "Customer.Services@office365itpros.com"

Write-Host "Finding user details..."
Try {
    [array]$Users = Get-MgUser -Filter "usertype eq 'Member' and AccountEnabled eq true" -All -Property Id, displayName, userPrincipalName -PageSize 999 
} Catch {
    Write-Error "Failed to retrieve users: $_"
    Return
}
# Build hash tables for user display names and UPNs to use for matching against app names
$UserHash = @{}
$UPNHash = @{}
# Sometimes have multiple users with same display name, so get unique list
[array]$UserDisplayNames = $Users | Sort-Object displayName -Unique
ForEach ($User in $Users) {
    $UserUpnStr = ($User.userPrincipalName -as [string])
    $UserDisplayStr = ($User.DisplayName -as [string])
    If (![string]::IsNullOrWhiteSpace($UserUpnStr) -and ![string]::IsNullOrWhiteSpace($UserDisplayStr)) {
        $UpnKey = $UserUpnStr.ToLower()
        If (!$UPNHash.ContainsKey($upnKey)) {
            $UPNHash.Add($UpnKey, $UserDisplayStr.ToLower())
        }
    }
}
# Also trim any (xxx) suffixes from display names and add lowercase versions for matching
ForEach ($User in $UserDisplayNames) {
    $originalDisplayName = ($User.displayName -as [string]).Trim()
    If ([string]::IsNullOrWhiteSpace($originalDisplayName)) { continue }
    $OriginalKey = $originalDisplayName.ToLower()
    $ProcessedKey = ($originalDisplayName.Split('(')[0].Trim().ToLower())
    $UserUPN = ($User.userPrincipalName -as [string]).ToLower()
    If (!$UserHash.ContainsKey($OriginalKey)) { $UserHash.Add($OriginalKey, $UserUPN) }
    If ($OriginalKey -ne $ProcessedKey -and !$UserHash.ContainsKey($ProcessedKey)) { $UserHash.Add($ProcessedKey, $UserUPN) }
}

Write-Host "Finding service principals..."
[Array]$ServicePrincipals = Get-MgServicePrincipal -All  `
    -Property Id, appId, displayName, Owners, appDisplayName, AppDescription, AppOwnerOrganizationId, AppRoles, AppRoleAssignments, `
    Oauth2PermissionGrants, keyCredentials, VerifiedPublisher, ServicePrincipalType, createdDateTime, KeyCredentials, passwordCredentials, signInAudience

If (!$ServicePrincipals) {
    Write-Output "No service principals found"
    break
} Else {
    $ServicePrincipals = $ServicePrincipals | Sort-Object AppDisplayName
    Write-Output ("{0} service principals found" -f $ServicePrincipals.Count)  
}

[array]$SPOHelperApps = 'e8544c39-3d08-4840-b1c0-f6c93c5abba9', '30cc345a-d9f5-4592-bc5a-3f81ee9ca7d9', '30edea6c-ee9e-4374-bd7f-7230b94badd9'
# Remove SharePoint helper apps https://learn.microsoft.com/en-us/answers/questions/1187017/sharepoint-online-client-extensibility-web-applica
$ServicePrincipals = $ServicePrincipals | Where-Object { $_.Id -notin $SPOHelperApps }

$AppReport = [System.Collections.Generic.List[Object]]::new()

[int]$i=0
ForEach ($SP in $ServicePrincipals) {
    $i++
    If ($Interactive) {
        Write-Progress -Activity "Examining application $i of $($ServicePrincipals.Count): $($SP.DisplayName)" -PercentComplete (($i / $ServicePrincipals.Count) * 100)    
    }
    $AppOwners = $null; $AppOwnersString = $null; $AppRedirectUris = $null; $AppIdentifierUris = $null; $App = $null; $AppName = $null
    $AppTenantName = "Not available"
    $AppLookupFailed = $false
    $AppId = $SP.AppId
    Try {
        # Check if an app registration exists for this service principal
        [array]$MatchingApps = Get-MgApplication -filter "appId eq '$AppId'" `
            -Property Id, displayName, AppId, Notes, CreateDateTime, Owners, VerifiedPublisher, Tags, AppRoles, PublisherDomain, passwordCredentials, KeyCredentials, SignInAudience, Web -ErrorAction Stop 
        $App = $MatchingApps | Select-Object -First 1
    } Catch {
        $StatusCode = $null
        If ($_.Exception.Response) {
            $StatusCode = $_.Exception.Response.StatusCode.value__
        }
        $ErrorCode = If ($_.ErrorDetails) { $_.ErrorDetails.Message } Else { $null }
        If ($StatusCode -eq 404 -or $ErrorCode -match 'Request_ResourceNotFound') {
            $App = $null
        } Else {
            Write-Warning "Failed to retrieve app registration for $($SP.DisplayName) ($AppId): $($_.Exception.Message)"
            $App = $null
            $AppLookupFailed = $true
        }
    }

    $isApp = $null -ne $App
    If (-not $isApp) {
        # No app registration found or lookup failed; use service principal details for the fallback name and date
        $CreatedDateTime = Get-Date $SP.additionalProperties['createdDateTime'] -Format "dd-MMM-yyyy HH:mm"
        $AppName = $SP.DisplayName
    }

    If ($isApp) {
        $AppOwnersString = $null
        Try {
            [array]$AppOwners = Get-MgApplicationOwner -ApplicationId $App.Id -All  
            If ($AppOwners) {
                $AppOwnersString = $AppOwners.additionalProperties.displayName -join "; "            
            }
        } Catch {
            $AppOwnersString = "No owners found"
        }
        $AppIdentifierUris = $App.IdentifierUris -join ";"
        $AppRedirectUris = $App.Web.RedirectUris -join ";"
        If ($App.CreatedDateTime) {
            $CreatedDateTime = Get-Date $App.CreatedDateTime -Format "dd-MMM-yyyy HH:mm"
        } Else {
            $CreatedDateTime = Get-Date $SP.additionalProperties['createdDateTime'] -Format "dd-MMM-yyyy HH:mm"
        }
        $AppName = $App.DisplayName
    }
     
    # Make sure that we have an application name
    If (!($AppName)) {
        $AppName = $SP.DisplayName
    }

    # Checks for potentially suspicious apps - idea from https://www.bleepingcomputer.com/news/security/find-hidden-malicious-oauth-apps-in-microsoft-365-using-cazadora/
    # Check for TraitorWare apps
    $appNameStr = ($AppName -as [string])
    If ($appNameStr -and ($TraitorWareApps -contains $appNameStr.ToLower())) {
        $TraitorWareAppWarning = "[!] Potential TraitorWare App"
    }  else {
        $TraitorWareAppWarning = $null
    }
    # Flag app names composed entirely of non-alphanumeric characters
    If ($appNameStr -and ($appNameStr -notmatch '[A-Za-z0-9]')) {
        $NonAlnumNameWarning = "[!] App name contains no alphanumeric characters"
    } Else {
        $NonAlnumNameWarning = $null
    }
    # Check if app has "test" in the name
    If ($appNameStr -and ($appNameStr.ToLower() -like "*test*")) {
        $TestAppWarning = "[!] App name contains 'test'"
    } Else {
        $TestAppWarning = $null
    }
    # Look for ProofPoint MACT campaign 1445 https://www.proofpoint.com/us/blog/cloud-security/revisiting-mact-malicious-applications-credible-cloud-tenants
    # http://localhost:7823/access/
    if ($AppRedirectUris -like "*http://localhost:7823/access/*") {
        $MACT1445Warning = "[!] App has ProofPoint MACT 1445 redirect URI"
    } Else {
        $MACT1445Warning = $null
    }

    # Check for apps named after account display names or user principal names
    $appNameKey = ($AppName -as [string]).ToLower()
    If ($UserHash.ContainsKey($appNameKey) -or $UPNHash.ContainsKey($appNameKey)) {
        $UserMatchWarning = "[!] App name matches user"
    } Else {
        $UserMatchWarning = $null
    }

    # Get Application role (permission) assignments
    $PermissionsOutput = $null; $Permissions = $null
    [array]$AppRoles = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $SP.Id
    If ($AppRoles) {
        [array]$Permissions = @()
        ForEach ($AppRole in $AppRoles) { 
            [string]$Permission = $null
            Switch ($AppRole.ResourceDisplayName) {
                "Microsoft Graph" { 
                [string]$Permission = $GraphRoles[$AppRole.AppRoleId] }
                "Office 365 Exchange Online" {
                [string]$Permission = $ExoPermissions[$AppRole.AppRoleId] }
                "Office 365 Management APIs" {
                [string]$Permission = $O365Permissions[$AppRole.AppRoleId] }
                "Windows Azure Active Directory" {
                [string]$Permission = $AzureADPermissions[$AppRole.AppRoleId] }
                "Skype and Teams Tenant Admin API" {
                [string]$Permission = $TeamsPermissions[$AppRole.AppRoleId] }
                "Microsoft Rights Management Services" {
                [string]$Permission = $RightsManagementPermissions[$AppRole.AppRoleId] }
            }
            If ([string]::IsNullOrWhiteSpace($Permission)) {
                $Permission = "{0}: unknown app role {1}" -f $AppRole.ResourceDisplayName, $AppRole.AppRoleId
            }
            $Permissions += $Permission
        }
        [string]$PermissionsOutput = $Permissions -join ", "
    }

    [array]$HighPermissionsFound = @()
    ForEach ($Permission in $Permissions) {
        If ($HighPriorityPermissions -contains $Permission) {
            $HighPermissionsFound += $Permission
        }
    }
    # Check the application permissions against high-priority list
    If ($HighPermissionsFound) {
        $HighPermissionsFoundOutput = "[!] High-priority permissions: " + ($HighPermissionsFound -join ", ")
    } Else {
        $HighPermissionsFoundOutput = $null
    }
            
    # Get delegated (OAuth2) permission grants
    [array]$OAuth2PermissionsOutput = $null;  [array]$OAuth2PermissionGrants = $null
    [array]$OAuth2PermissionGrants = Get-MgServicePrincipalOauth2PermissionGrant -ServicePrincipalId $SP.Id
    If ($OAuth2PermissionGrants) {
        [array]$OAuth2PermissionsOutput = $null; [string]$OAuth2PermissionsFormatted = $Null; [array]$OAuth2Permissions = $null;
        ForEach ($PermissionGrant in $OAuth2PermissionGrants) {
            $OAuth2Permissions = $PermissionGrant.Scope.trim()    
            [array]$ScopeTokens = @()
            $ScopeTokens = $OAuth2Permissions -split ' ' | Where-Object { $_ }             
            [string]$OAuth2PermissionsFormatted = $ScopeTokens -join ", "
            If ($PermissionGrant.ConsentType -eq 'AllPrincipals') {
                $OAuth2PermissionsFormatted = $OAuth2PermissionsFormatted + " (Admin)"
            } Else {
                $OAuth2PermissionsFormatted = $OAuth2PermissionsFormatted + " (User)"
            }
            $OAuth2PermissionsOutput += $OAuth2PermissionsFormatted
        }
    }

    If ($SP.ServicePrincipalType -eq "ManagedIdentity") {
        $AppTenantName = [string]$script:HostDomain
        If ([string]::IsNullOrWhiteSpace($AppTenantName)) {
            $AppTenantName = "Unknown"
        }
    } ElseIf ($isApp) {
        $AppTenantName = $TenantName
    } ElseIf ($SP.AppOwnerOrganizationId) {
        If ($SP.AppOwnerOrganizationId -eq $TenantId) { #Resolve tenant name
            $AppTenantName = $TenantName 
        } Else {
            $LookUpId = $SP.AppOwnerOrganizationId.toString()
            Try {
                $ExternalTenantData = Find-MgTenantRelationshipTenantInformationByTenantId -TenantId $LookUpId -ErrorAction Stop
                $AppTenantName = $ExternalTenantData.DisplayName
            } Catch {
                $err = $_
                $AppTenantName = 'Unknown'
                Write-Warning "Could not retrieve tenant details for $LookUpId : $($err.Exception.Message)"
            }
        }
    }

    Switch ($SP.SignInAudience) {
        "AzureADMyOrg" { 
            $SignInAudience = "Only this tenant" 
        }
        "AzureADMultipleOrgs" { 
            $SignInAudience = "Accounts from any Entra ID tenant" 
        }
        "AzureADandPersonalMicrosoftAccount" { 
            $SignInAudience = "Accounts from any Entra ID tenant and personal Microsoft accounts" 
        }
        "PersonalMicrosoftAccount" { 
            $SignInAudience = "Personal Microsoft accounts only" 
        }
        Default { $SignInAudience = $SP.SignInAudience }
    }

    # Find service principal last sign-in activity
    $DaysSinceLastSignIn = $null; $SPLastActivityDateTime = $null
    $SPLastSignInDateTime = if ($SpSignInHash.ContainsKey($SP.AppId)) { $SpSignInHash[$SP.AppId] } else { $null }
    If ($SPLastSignInDateTime) {
        Write-Verbose ("Raw sign-in date string for {0}: {1}" -f $SP.DisplayName, $SPLastSignInDateTime)
        $signInDateParsed = Get-Date $SPLastSignInDateTime
        Write-Verbose ("Parsed sign-in date: {0}" -f $signInDateParsed)
        $SPLastActivityDateTime = Get-Date $signInDateParsed -Format "dd-MMM-yyyy HH:mm"
        Write-Verbose ("Current date: {0}" -f $currentDate)
        $TimeSpan = New-TimeSpan -Start $signInDateParsed -End $currentDate
        Write-Verbose ("Computed timespan: {0} days" -f $TimeSpan.Days)
        $DaysSinceLastSignIn = [int]$TimeSpan.Days
    } Else {
        $SPLastActivityDateTime = "Never"
        Write-Verbose ("Service Principal {0} has never signed in" -f $SP.DisplayName)
    }   

    # Check password credentials (app secrets)
    $PasswordOutput = $null; $PasswordReportOutput = $null; [int]$ValidAppPwd = 0
    If ($App.PasswordCredentials) {
        [array]$PasswordOutput = @()
        ForEach ($AppPwd in $App.PasswordCredentials) {
            If ($AppPwd.EndDateTime -gt (Get-Date).AddDays(30)) {
                $ValidAppPwd++
                $PasswordOutput += ("[OK] App Password {0} valid. End date {1}" -f $AppPwd.Hint, (Get-Date $AppPwd.EndDateTime -Format "dd-MMM-yyyy HH:mm"))   
            } Else {
                $PasswordOutput += ("[!] App Password {0} EXPIRED or expiring SOON! End date {1}" -f $AppPwd.Hint, (Get-Date $AppPwd.EndDateTime -Format "dd-MMM-yyyy HH:mm"))       
            }
            $PasswordReportOutput = $PasswordOutput -join "; "
        }
    }

    # Check X.509 cert credentials
    $CertOutput = $null; $CertReportOutput = $null; [int]$ValidAppCert = 0
    If ($App.KeyCredentials) {
        [array]$CertOutput = @()
        ForEach ($AppCert in $App.KeyCredentials) {
            # Could add code to report on certs if needed
            If ($AppCert.EndDateTime -gt (Get-Date).AddDays(30)) {
                $ValidAppCert++
                $CertOutput += ("[OK] App Cert {0} valid. End date {1}" -f $AppCert.DisplayName, (Get-Date $AppCert.EndDateTime -Format "dd-MMM-yyyy HH:mm"))
            }  Else {  
                $CertOutput += ("[!] App Cert {0} EXPIRED or expiring SOON! End date {1}" -f $AppCert.DisplayName, (Get-Date $AppCert.EndDateTime -Format "dd-MMM-yyyy HH:mm"))
            }   
            $CertReportOutput = $CertOutput -join "; "
        }
    }       

    If ($SP.AppRoleAssignmentRequired) {
        $AccessAllowedToApp = "Assigned users only"
    } Else {
        $AccessAllowedToApp = "All users"
    }

     If ($SP.Tags -contains "HideApp") { 
        $AppUserVisibility="Hidden" 
    } Else { 
        $AppUserVisibility="Visible"
    }

    # Check when service principal was created to highlight any created in the last 10 days
    $SPCreatedDateTimeOutput = $null
    $SPCreatedDate = Get-Date $SP.additionalProperties['createdDateTime']
    If ($SPCreatedDate -gt (Get-Date).AddDays(-10)) {
        $SPCreatedDateTimeOutput = "[!] (Newly created service principal) " + (Get-Date $SPCreatedDate -Format "dd-MMM-yyyy HH:mm") 
    } Else {
        $SPCreatedDateTimeOutput = Get-Date $SPCreatedDate -Format "dd-MMM-yyyy HH:mm"
    }

    $AppReportLine = [PSCustomObject]@{
        AppName                         = $AppName
        AppType                         = If ($isApp) { "App registration" } ElseIf ($AppLookupFailed) { "App lookup failed" } Else { 'Service principal' }
        AppDescription                  = If ($isApp) { $App.Notes } ElseIf ($AppLookupFailed) { "App registration lookup failed" } Else { $SP.Description }
        AppOwners                       = $AppOwnersString
        AppCreatedDateTime              = $CreatedDateTime
        'App Access'                    = $AccessAllowedToApp
        'App Visibility'                = $AppUserVisibility
        'Service Principal last used'   = $SPLastActivityDateTime
        'Days since last sign-in'       = If ($null -ne $DaysSinceLastSignIn) { $DaysSinceLastSignIn } Else { "Never" }
        'App Passwords'                 = If ($PasswordReportOutput) { $PasswordReportOutput } Else { "No app passwords" }
        'Valid App Passwords'           = $ValidAppPwd
        'Invalid App Passwords'         = $App.PasswordCredentials.Count - $ValidAppPwd
        'App Certificates'              = If ($CertReportOutput) { $CertReportOutput } Else { "No app certificates" }
        'Valid App Certificates'        = $ValidAppCert
        'Invalid App Certificates'      = $App.KeyCredentials.Count - $ValidAppCert
        AppIdentifierUris               = $AppIdentifierUris
        AppRedirectUris                 = $AppRedirectUris
        'Sign in audience'              = $SignInAudience
        'Application permissions'       = $PermissionsOutput
        'High-priority permissions'     = $HighPermissionsFoundOutput
        'Delegated permissions'         = $OAuth2PermissionsOutput -join "`n"
        'Owning tenant'                 = $AppTenantName
        'App Publisher Domain'          = $App.PublisherDomain
        'Verified Publisher'            = $SP.VerifiedPublisher.DisplayName
        AppId                           = If ($App) { $App.AppId } Else { $SP.AppId }
        AppObjectId                     = If ($App) { $App.Id } Else { $null }
        'Service principal id'          = $SP.Id
        'Service Principal Type'        = $SP.ServicePrincipalType
        'TraitorWare App Warning'       = $TraitorWareAppWarning
        'Non-Alphanumeric Name Warning' = $NonAlnumNameWarning
        'Test App Name Warning'         = $TestAppWarning
        'MACT 1445 Warning'             = $MACT1445Warning
        'User Match warning'            = $UserMatchWarning
        'Service Principal Created Date' =  $SPCreatedDateTimeOutput 
    }
    $AppReport.Add($AppReportLine)
}

$AppReport = $AppReport | Sort-Object AppName
$AppReport | Out-GridView -Title 'Service Principal Report'

# Get some statistics
$TotalSPsNotUsed = $AppReport | Where-Object { $_.'Service Principal last used' -eq "Never" } | Measure-Object | Select-Object -ExpandProperty Count
$PercentSPsNotUsed = ($TotalSPsNotUsed / $AppReport.Count).ToString('P')
$TotalApps = $AppReport | Where-Object { $_.AppType -eq "App registration" } | Measure-Object | Select-Object -ExpandProperty Count
$TotalManagedIdentities = $AppReport | Where-Object { $_.'Service Principal Type' -eq "ManagedIdentity" } | Measure-Object | Select-Object -ExpandProperty Count
$TotalLegacySPs = $AppReport | Where-Object { $_.'Service Principal Type' -eq "Legacy" } | Measure-Object | Select-Object -ExpandProperty Count
$TotalAppsNoValidPasswords = $AppReport | Where-Object { $_.AppType -eq 'App registration' -and $_.'Valid App Passwords' -eq 0 -and $_.'App Passwords' -ne "No app passwords" } | Measure-Object | Select-Object -ExpandProperty Count
$TotalAppsNoValidCertificates = $AppReport | Where-Object { $_.AppType -eq 'App registration' -and $_.'Valid App Certificates' -eq 0 -and $_.'App Certificates' -ne "No app certificates" } | Measure-Object | Select-Object -ExpandProperty Count
$TotalAppsNoValidPasswordsOrCertificates = $AppReport | `
    Where-Object { $_.AppType -eq 'App registration' -and $_.'Valid App Passwords' -eq 0 -and $_.'App Certificates' -ne "No app certificates" -and $_.'Valid App Certificates' -eq 0 } | Measure-Object | Select-Object -ExpandProperty Count
$TotalAppsWithHighPriorityPermissions = $AppReport | Where-Object { $_.AppType -eq 'App registration' -and $_.'High-priority permissions' -ne $null } | Measure-Object | Select-Object -ExpandProperty Count
$TotalSPsWithHighPriorityPermissions = $AppReport | Where-Object { $_.AppType -eq 'Service Principal' -and $_.'High-priority permissions' -ne $null } | Measure-Object | Select-Object -ExpandProperty Count
$TotalAppsWithWarnings = $AppReport | Where-Object {
    $_.AppType -eq "App registration" -and (
        $_.'TraitorWare App Warning' -or
        $_.'Non-Alphanumeric Name Warning' -or
        $_.'Test App Name Warning' -or
        $_.'MACT 1445 Warning'
    )
} | Measure-Object | Select-Object -ExpandProperty Count
$TotalMicrosoftSPs = $AppReport | Where-Object { $_.AppType -eq 'Service Principal' -and $_.'Owning tenant' -like "*microsoft*" } | Measure-Object | Select-Object -ExpandProperty Count
$PercentMicrosoftSPs = ($TotalMicrosoftSPs / $AppReport.Count).ToString('P')    
$PercentAppswithHighPriorityPermissions = ($TotalAppsWithHighPriorityPermissions / $TotalApps).ToString('P')
$ServicePrincipalsSignedInLast2Years = $AppReport | Where-Object { $_.'Days since last sign-in' -ne "Never" -and $_.'Days since last sign-in' -le 730 } | Measure-Object | Select-Object -ExpandProperty Count
$PercentServicePrincipalsSignedInLast2Years = ($ServicePrincipalsSignedInLast2Years / $AppReport.Count).ToString('P')
[array]$NewServicePrincipals = $AppReport | Where-Object { $_.'Service Principal Created Date' -like "*Newly created service principal*" } 

# Build administrator priority details for the end-of-report email.
$WarningApps = @($AppReport | Where-Object {$_.AppType -eq "App registration" -and ($_.'TraitorWare App Warning' -or $_.'Non-Alphanumeric Name Warning' -or
        $_.'Test App Name Warning' -or $_.'MACT 1445 Warning') })
$WarningAppDetails = @(
    ForEach ($WarningApp in $WarningApps) {
        [array]$Warnings = @(
            $WarningApp.'TraitorWare App Warning',
            $WarningApp.'Non-Alphanumeric Name Warning',
            $WarningApp.'Test App Name Warning',
            $WarningApp.'MACT 1445 Warning'
        ) | Where-Object { $_ }

        "<b>{0}</b>: {1}<br>" -f `
            [System.Net.WebUtility]::HtmlEncode([string]$WarningApp.AppName),
            [System.Net.WebUtility]::HtmlEncode([string]($Warnings -join "; "))
    }
) -join ""
If ([string]::IsNullOrWhiteSpace($WarningAppDetails)) { $WarningAppDetails = "None detected" }

$HighPriorityAppDetails = @(
    ForEach ($HighPriorityApp in ($AppReport | Where-Object { $_.AppType -eq 'App registration' -and $_.'High-priority permissions' })) {
        [array]$PermissionDetails = @()
        If ($HighPriorityApp.'Application permissions') {
            [array]$ApplicationPermissions = @($HighPriorityApp.'Application permissions' -split ',\s*' |
                Where-Object { $HighPriorityPermissions -contains $_ })
            If ($ApplicationPermissions) {
                $PermissionDetails += "Application: " + ($ApplicationPermissions -join ", ")
            }
        }
        If ($HighPriorityApp.'Delegated permissions') {
            [array]$DelegatedPermissions = @()
            ForEach ($DelegatedPermission in ($HighPriorityApp.'Delegated permissions' -replace "`n", ", " -split ',\s*')) {
                $DelegatedPermissionName = $DelegatedPermission -replace ' \(Admin\)| \(User\)$', ''
                If ($HighPriorityPermissions -contains $DelegatedPermissionName) {
                    $DelegatedPermissions += $DelegatedPermission
                }
            }
            If ($DelegatedPermissions) {
                $PermissionDetails += "Delegated: " + ($DelegatedPermissions -join ", ")
            }
        }
        If ($PermissionDetails) {
            "<b>{0}</b>: {1}<br>" -f `
                [System.Net.WebUtility]::HtmlEncode([string]$HighPriorityApp.AppName),
                [System.Net.WebUtility]::HtmlEncode([string]($PermissionDetails -join "; "))
        }
    }
) -join ""
If ([string]::IsNullOrWhiteSpace($HighPriorityAppDetails)) { $HighPriorityAppDetails = "None detected" }

$HighPrioritySPItems = @($AppReport | Where-Object { $_.AppType -eq 'Service Principal' -and $_.'High-priority permissions' })
$HighPriorityNonMicrosoftSPItems = @($HighPrioritySPItems | Where-Object {
    $_.'Service Principal Type' -ne "ManagedIdentity" -and
    [string]$_.'Owning tenant' -notmatch '(?i)microsoft'
})
$HighPriorityManagedIdentityItems = @($HighPrioritySPItems | Where-Object { $_.'Service Principal Type' -eq "ManagedIdentity" })
$HighPriorityMicrosoftSPItems = @($HighPrioritySPItems | Where-Object {
    $_.'Service Principal Type' -ne "ManagedIdentity" -and
    [string]$_.'Owning tenant' -match '(?i)microsoft'
})

$FormatHighPrioritySPItems = {
    param([array]$Items)
    @(
        ForEach ($HighPrioritySP in $Items) {
            $OwningTenant = [string]$HighPrioritySP.'Owning tenant'
            If ([string]::IsNullOrWhiteSpace($OwningTenant)) { $OwningTenant = "Not available" }
            "<b>{0}</b> ({1}); Last access date: {2}; Application permissions: {3}<br>" -f `
                [System.Net.WebUtility]::HtmlEncode([string]$HighPrioritySP.AppName),
                [System.Net.WebUtility]::HtmlEncode($OwningTenant),
                [System.Net.WebUtility]::HtmlEncode([string]$HighPrioritySP.'Service Principal last used'),
                [System.Net.WebUtility]::HtmlEncode([string]$HighPrioritySP.'Application permissions')
        }
    ) -join ""
}

$HighPriorityNonMicrosoftSPDetails = & $FormatHighPrioritySPItems $HighPriorityNonMicrosoftSPItems
$HighPriorityManagedIdentityDetails = & $FormatHighPrioritySPItems $HighPriorityManagedIdentityItems
$HighPriorityMicrosoftSPDetails = & $FormatHighPrioritySPItems $HighPriorityMicrosoftSPItems
$HighPrioritySPDetails = "<b style='font-size:18px;text-decoration:underline'>Non-Microsoft service principals</b><br><b>Other</b><br>" +
    $(If ([string]::IsNullOrWhiteSpace($HighPriorityNonMicrosoftSPDetails)) { "<i>None detected</i><br>" } Else { $HighPriorityNonMicrosoftSPDetails }) +
    "<br><br>" +
    $(If ($HighPriorityManagedIdentityDetails) { "<b style='font-size:18px;text-decoration:underline'>Managed identities</b><br>" + $HighPriorityManagedIdentityDetails } Else { "<b style='font-size:18px;text-decoration:underline'>Managed identities</b><br><i>None detected</i>" }) +
    "<br><br><b style='font-size:18px;text-decoration:underline'>Microsoft service principals</b><br>" +
    $(If ([string]::IsNullOrWhiteSpace($HighPriorityMicrosoftSPDetails)) { "<i>None detected</i>" } Else { $HighPriorityMicrosoftSPDetails })

$NewServicePrincipalDetails = @(
    ForEach ($NewServicePrincipal in $NewServicePrincipals) {
        $OwningTenant = [string]$NewServicePrincipal.'Owning tenant'
        If ([string]::IsNullOrWhiteSpace($OwningTenant)) { $OwningTenant = "Not available" }
        If ($NewServicePrincipal.'Service Principal Type' -eq "ManagedIdentity") {
            $Ownership = "Managed identity (tenant: " + $OwningTenant + ")"
        } ElseIf ($OwningTenant -match '(?i)microsoft') {
            $Ownership = "Microsoft"
        } Else {
            $Ownership = "Other tenant: " + $OwningTenant
        }
        "<b>{0}</b> ({1})<br>" -f `
            [System.Net.WebUtility]::HtmlEncode([string]$NewServicePrincipal.AppName),
            [System.Net.WebUtility]::HtmlEncode($Ownership)
    }
) -join ""
If ([string]::IsNullOrWhiteSpace($NewServicePrincipalDetails)) { $NewServicePrincipalDetails = "None detected" }
$LegacySPNames = @($AppReport | Where-Object { $_.'Service Principal Type' -eq "Legacy" } | ForEach-Object { $_.AppName }) -join "; "
If ([string]::IsNullOrWhiteSpace($LegacySPNames)) { $LegacySPNames = "None detected" }
$NonMicrosoftNeverUsedItems = @($AppReport | Where-Object {
        $_.AppType -eq 'Service Principal' -and
        $_.'Service Principal Type' -ne "ManagedIdentity" -and
        $_.'Service Principal last used' -eq "Never" -and
        ![string]::IsNullOrWhiteSpace([string]$_.'Owning tenant') -and
        [string]$_.'Owning tenant' -ne $TenantName -and
        [string]$_.'Owning tenant' -ne $HostDomain -and
        [string]$_.'Owning tenant' -notmatch '(?i)microsoft'
    })
$NonMicrosoftNeverUsed = $NonMicrosoftNeverUsedItems.Count
$NonMicrosoftNeverUsedDetails = @(
    ForEach ($NeverUsedItem in $NonMicrosoftNeverUsedItems) {
        "<b>{0}</b> (Owning tenant: {1})<br>" -f `
            [System.Net.WebUtility]::HtmlEncode([string]$NeverUsedItem.AppName),
            [System.Net.WebUtility]::HtmlEncode([string]$NeverUsedItem.'Owning tenant')
    }
) -join ""
If ([string]::IsNullOrWhiteSpace($NonMicrosoftNeverUsedDetails)) { $NonMicrosoftNeverUsedDetails = "None detected" }

$NonMicrosoftOrUnverified = @(
    ForEach ($Item in $AppReport) {
        $Unverified = [string]::IsNullOrWhiteSpace([string]$Item.'Verified Publisher')
        $OwningTenant = [string]$Item.'Owning tenant'
        $NonMicrosoft = $OwningTenant -and
            $OwningTenant -ne $TenantName -and
            $OwningTenant -ne $HostDomain -and
            $OwningTenant -notmatch '(?i)microsoft'
        If ($NonMicrosoft -or $Unverified) {
            $PublisherStatus = If ($Unverified) { "Unverified or not reported" } Else { [string]$Item.'Verified Publisher' }
            Format-RiskItem -Name ([string]$Item.AppName) -OwningTenant $OwningTenant -Details ("Verified publisher: {0}" -f $PublisherStatus)
        }
    }
) -join "<br>"
If ([string]::IsNullOrWhiteSpace($NonMicrosoftOrUnverified)) { $NonMicrosoftOrUnverified = "None detected" }

$GrantedHighPriorityApps = @(
    ForEach ($Item in $AppReport) {
        If ($Item.'High-priority permissions' -and $Item.'Application permissions') {
            Format-RiskItem -Name ([string]$Item.AppName) -OwningTenant ([string]$Item.'Owning tenant') -Details ([string]$Item.'Application permissions')
        }
    }
) -join "<br>"
If ([string]::IsNullOrWhiteSpace($GrantedHighPriorityApps)) { $GrantedHighPriorityApps = "None detected" }

$NoSignIn365 = @(
    ForEach ($Item in $AppReport) {
        If ($Item.'Days since last sign-in' -eq "Never" -or
            ($Item.'Days since last sign-in' -is [int] -and $Item.'Days since last sign-in' -ge 365)) {
            Format-RiskItem -Name ([string]$Item.AppName) -OwningTenant ([string]$Item.'Owning tenant') -Details ("Days since last sign-in: {0}" -f $Item.'Days since last sign-in')
        }
    }
) -join "<br>"
If ([string]::IsNullOrWhiteSpace($NoSignIn365)) { $NoSignIn365 = "None detected" }

$NoSignIn730 = @(
    ForEach ($Item in $AppReport) {
        If ($Item.'Days since last sign-in' -eq "Never" -or
            ($Item.'Days since last sign-in' -is [int] -and $Item.'Days since last sign-in' -ge 730)) {
            Format-RiskItem -Name ([string]$Item.AppName) -OwningTenant ([string]$Item.'Owning tenant') -Details ("Days since last sign-in: {0}" -f $Item.'Days since last sign-in')
        }
    }
) -join "<br>"
If ([string]::IsNullOrWhiteSpace($NoSignIn730)) { $NoSignIn730 = "None detected" }

$CredentialRiskDetails = @(
    ForEach ($Item in $AppReport) {
        [array]$CredentialRisks = @()
        If ([string]$Item.'App Passwords' -match '\[!\]') { $CredentialRisks += "password: " + $Item.'App Passwords' }
        If ([string]$Item.'App Certificates' -match '\[!\]') { $CredentialRisks += "certificate: " + $Item.'App Certificates' }
        If ($CredentialRisks) {
            Format-RiskItem -Name ([string]$Item.AppName) -OwningTenant ([string]$Item.'Owning tenant') -Details ($CredentialRisks -join "; ")
        }
    }
) -join "<br>"
If ([string]::IsNullOrWhiteSpace($CredentialRiskDetails)) { $CredentialRiskDetails = "None detected" }

$NoOwnerOrPurpose = @(
    ForEach ($Item in $AppReport) {
        $NoOwner = [string]::IsNullOrWhiteSpace([string]$Item.AppOwners) -or $Item.AppOwners -eq "No owners found"
        $NoPurpose = [string]::IsNullOrWhiteSpace([string]$Item.AppDescription)
        If ($NoOwner -and $NoPurpose) {
            Format-RiskItem -Name ([string]$Item.AppName) -OwningTenant ([string]$Item.'Owning tenant') -Details "No owner and no business purpose"
        }
    }
) -join "<br>"
If ([string]::IsNullOrWhiteSpace($NoOwnerOrPurpose)) { $NoOwnerOrPurpose = "None detected" }

$NewWithUnexpectedConsentOrPermissions = @(
    ForEach ($Item in $NewServicePrincipals) {
        If ($Item.'Application permissions' -or $Item.'Delegated permissions' -or
            $Item.'TraitorWare App Warning' -or $Item.'MACT 1445 Warning') {
            $ApplicationPermissions = If ($Item.'Application permissions') { [string]$Item.'Application permissions' } Else { "None" }
            $DelegatedPermissions = If ($Item.'Delegated permissions') { [string]$Item.'Delegated permissions' } Else { "None" }
            Format-RiskItem -Name ([string]$Item.AppName) -OwningTenant ([string]$Item.'Owning tenant') -Details ("Application permissions: {0}; Delegated permissions: {1}" -f $ApplicationPermissions, $DelegatedPermissions)
        }
    }
) -join "<br>"
If ([string]::IsNullOrWhiteSpace($NewWithUnexpectedConsentOrPermissions)) { $NewWithUnexpectedConsentOrPermissions = "None detected" }

Write-Output ""
Write-Output "Service Principals Report Summary"
Write-Output "---------------------------------"
Write-Output ("Total service principals:                                            {0}" -f $AppReport.Count)
Write-Output ("Total Microsoft-owned service principals:                            {0} ({1})" -f $TotalMicrosoftSPs, $PercentMicrosoftSPs)
Write-Output ("Total non-Microsoft service principals:                              {0}" -f ($AppReport.Count - $TotalMicrosoftSPs))
Write-Output ("Total app registrations:                                             {0}" -f $TotalApps) 
Write-Output ("Total managed identities:                                            {0}" -f $TotalManagedIdentities)
Write-Output ("Total legacy service principals:                                     {0}" -f $TotalLegacySPs)
Write-Output ("Total service principals signed in within last 2 years:              {0} ({1})" -f $ServicePrincipalsSignedInLast2Years, $PercentServicePrincipalsSignedInLast2Years)
Write-Output ("Total service principals never used:                                 {0} ({1})" -f $TotalSPsNotUsed, $PercentSPsNotUsed)
Write-Output ("Total app registrations with no valid app passwords:                 {0}" -f $TotalAppsNoValidPasswords)
Write-Output ("Total app registrations with no valid app certificates:              {0}" -f $TotalAppsNoValidCertificates)
Write-Output ("Total app registrations with no valid app passwords or certificates: {0} " -f $TotalAppsNoValidPasswordsOrCertificates)
Write-Output ("Total app registrations with high-priority permissions:              {0} ({1})" -f $TotalAppsWithHighPriorityPermissions, $PercentAppswithHighPriorityPermissions)
Write-Output ("Total service principals with high-priority permissions:             {0}" -f $TotalSPsWithHighPriorityPermissions)
Write-Output ("Total app registrations with warnings:                               {0}" -f $TotalAppsWithWarnings)
Write-Output ("Total newly created service principals (last 10 days):               {0}" -f $NewServicePrincipals.Count)
Write-Output ("Newly created service principals:                                    {0}" -f ($NewServicePrincipals.AppName -join ", "))
Write-Output ""

Write-Output "Service principals by owning tenant"
Write-Output "-----------------------------------"
$AppReport | Group-Object -Property 'Owning tenant' | Sort-Object Count -Descending | ForEach-Object {
    Write-Output ("{0,-40} {1,5}" -f $_.Name, $_.Count)
}
Write-Output ""

If (Get-Module ImportExcel -ListAvailable) {
    $ExcelGenerated = $true
    Import-Module ImportExcel -ErrorAction SilentlyContinue
    $ExcelOutputFile = ((New-Object -ComObject Shell.Application).Namespace('shell:Downloads').Self.Path) + "\TenantAppReport.xlsx"
    If (Test-Path $ExcelOutputFile) {
        Remove-Item $ExcelOutputFile -ErrorAction SilentlyContinue
    } 
    $AppReport | Export-Excel -Path $ExcelOutputFile -WorksheetName "Service Principals" -Title ("Service Principals Report {0}" -f (Get-Date -format 'dd-MMM-yyyy')) -TitleBold -TableName "ServicePrincipals" 
    $AttachmentFile = $ExcelOutputFile
} Else {
    $CSVOutputFile = ((New-Object -ComObject Shell.Application).Namespace('shell:Downloads').Self.Path) + "\TenantAppReport.CSV"
    $AppReport | Export-Csv -Path $CSVOutputFile -NoTypeInformation -Encoding Utf8
    $AttachmentFile = $CSVOutputFile
}

If ($ExcelGenerated) {
    Write-Output ("Excel worksheet output written to {0}" -f $ExcelOutputFile)
} Else {
    Write-Output ("CSV output file written to {0}" -f $CSVOutputFile)
} 

# Send the spreadsheet as an email attachment
$EncodedAttachmentFile = [Convert]::ToBase64String([IO.File]::ReadAllBytes($AttachmentFile))
$AttachmentContentType = If ($ExcelGenerated) {
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
} Else {
    'text/csv'
}
$MsgAttachments = @(
    @{
        '@odata.type' = '#microsoft.graph.fileAttachment'
        Name = (Split-Path $AttachmentFile -Leaf)
        ContentBytes = $EncodedAttachmentFile
        ContentType = $AttachmentContentType
    }
)

# Build the array of a single TO recipient detailed in a hash table - change this to the appropriate recipient for your tenant
$ToRecipient = @{}
$ToRecipient.Add("emailAddress",@{'address'=$DestinationEmailAddress})
[array]$MsgTo = $ToRecipient
# Define the message subject
$MsgSubject = "Important: Service Principals Analysis Report"
# Create the HTML content
$HtmlMsg = "<html><body><p>The output file for the <b>Service Principals Analysis Report</b> is attached to this message. Please review the information at your convenience</p>"

# Add administrator action priorities with report-derived values and priority highlighting.
$HtmlWarningAppDetails = $WarningAppDetails
$HtmlHighPriorityAppDetails = $HighPriorityAppDetails
$HtmlHighPrioritySPDetails = $HighPrioritySPDetails
$HtmlNewServicePrincipalNames = $NewServicePrincipalDetails
$HtmlLegacySPNames = [System.Net.WebUtility]::HtmlEncode([string]$LegacySPNames)

$HtmlMsg += "<h2 style='font-size:18px;text-decoration:underline'>Recommended administrator action priorities</h2>"
$HtmlMsg += "<table border='1' cellpadding='5' cellspacing='0' style='border-collapse:collapse;'>"
$HtmlMsg += "<tr><th align='left'>Priority</th><th align='left'>Finding</th><th align='left'>Administrator action</th></tr>"
$HtmlMsg += ("<tr style='background-color:#F8CBAD'><td><b>Critical review</b></td><td><span style='font-size:18px;text-decoration:underline'><b>{0} app registrations with warnings</b></span><br>{1}</td><td>Show the application names and specific warnings. Escalate immediately if they involve suspicious credentials, consent, or redirect URIs.</td></tr>" -f $TotalAppsWithWarnings, $HtmlWarningAppDetails)
$HtmlMsg += ("<tr style='background-color:#FCE4D6'><td><b>High</b></td><td><span style='font-size:18px;text-decoration:underline'><b>{0} app registrations with high-priority permissions</b></span><br>{1}</td><td>Identify applications with permissions such as Mail.Read, Mail.Send, Files.Read.All, Sites.FullControl.All, or RoleManagement.ReadWrite.Directory. Distinguish application from delegated permissions and review actual grants.</td></tr>" -f $TotalAppsWithHighPriorityPermissions, $HtmlHighPriorityAppDetails)
$HtmlMsg += ("<tr style='background-color:#FCE4D6'><td><b>High</b></td><td><span style='font-size:18px;text-decoration:underline'><b>{0} service principals with high-priority permissions</b></span><br>{1}</td><td>Examine non-Microsoft applications first, especially those with application permissions and recent sign-in activity.</td></tr>" -f $TotalSPsWithHighPriorityPermissions, $HtmlHighPrioritySPDetails)
$HtmlMsg += ("<tr style='background-color:#FFF2CC'><td><b>Medium</b></td><td><span style='font-size:18px;text-decoration:underline'><b>{0} app registrations without valid passwords or certificates</b></span></td><td>Check whether they are intended to use credentials. Some may be public clients, use federated credentials, or have no need for authentication secrets. Flag only those that require credentials.</td></tr>" -f $TotalAppsNoValidPasswordsOrCertificates)
$HtmlMsg += ("<tr style='background-color:#FFF2CC'><td><b>Medium</b></td><td><span style='font-size:18px;text-decoration:underline'><b>{0} service principals never used</b> ({1} non-Microsoft)</span><br>{2}</td><td>Identify non-Microsoft service principals with no successful sign-in and no documented business purpose. Treat them as cleanup candidates, not automatic deletion targets.</td></tr>" -f $TotalSPsNotUsed, $NonMicrosoftNeverUsed, $NonMicrosoftNeverUsedDetails)
$HtmlMsg += ("<tr style='background-color:#FFF2CC'><td><b>Medium</b></td><td><span style='font-size:18px;text-decoration:underline'><b>{0} service principals created in the last 10 days</b></span><br>{1}</td><td>Check creator, owner, permissions, consent, and expected deployment activity.</td></tr>" -f $NewServicePrincipals.Count, $HtmlNewServicePrincipalNames)
$HtmlMsg += ("<tr style='background-color:#E2F0D9'><td><b>Low</b></td><td><span style='font-size:18px;text-decoration:underline'><b>{0} legacy service principals</b></span><br>{1}</td><td>Identify their purpose and whether they depend on obsolete authentication methods.</td></tr>" -f $TotalLegacySPs, $HtmlLegacySPNames)
$HtmlMsg += "</table>"

$HtmlMsg += "<h2 style='font-size:18px;text-decoration:underline'>Service principal and application risk review</h2>"
$HtmlMsg += "<table border='1' cellpadding='5' cellspacing='0' style='border-collapse:collapse;'>"
$HtmlMsg += "<tr><th align='left'>Risk</th><th align='left'>Detected items</th></tr>"
$HtmlMsg += ("<tr style='background-color:#F8CBAD'><td><span style='font-size:18px;text-decoration:underline'><b>Non-Microsoft publisher or unverified publisher</b></span></td><td>{0}</td></tr>" -f $NonMicrosoftOrUnverified)
$HtmlMsg += ("<tr style='background-color:#FCE4D6'><td><span style='font-size:18px;text-decoration:underline'><b>High-priority application permissions actually granted</b></span></td><td>{0}</td></tr>" -f $GrantedHighPriorityApps)
$HtmlMsg += ("<tr style='background-color:#FFF2CC'><td><span style='font-size:18px;text-decoration:underline'><b>No successful sign-in for 365 days or more</b></span></td><td>{0}</td></tr>" -f $NoSignIn365)
$HtmlMsg += ("<tr style='background-color:#FFF2CC'><td><span style='font-size:18px;text-decoration:underline'><b>No successful sign-in for 730 days or more</b></span></td><td>{0}</td></tr>" -f $NoSignIn730)
$HtmlMsg += ("<tr style='background-color:#F8CBAD'><td><span style='font-size:18px;text-decoration:underline'><b>Expired credentials or credentials expiring within 30 days</b></span></td><td>{0}</td></tr>" -f $CredentialRiskDetails)
$HtmlMsg += ("<tr style='background-color:#FFF2CC'><td><span style='font-size:18px;text-decoration:underline'><b>No documented owner or business purpose</b></span></td><td>{0}</td></tr>" -f $NoOwnerOrPurpose)
$HtmlMsg += ("<tr style='background-color:#F8CBAD'><td><span style='font-size:18px;text-decoration:underline'><b>Newly created application with unexpected consent or permissions</b></span></td><td>{0}</td></tr>" -f $NewWithUnexpectedConsentOrPermissions)
$HtmlMsg += "</table>"

# Add the summary content at the end of the report sections.
$HtmlMsg += "<h2 style='font-size:18px;text-decoration:underline'>Service Principals Analysis Summary</h2>"
$HtmlMsg += "<table border='1' cellpadding='5' cellspacing='0' style='border-collapse:collapse;table-layout:fixed;width:650px;'>"
$HtmlMsg += "<colgroup><col style='width:auto;'><col style='width:140px;'></colgroup>"
$HtmlMsg += "<tr><th align='left'>Metric</th><th align='left'>Value</th></tr>"
$HtmlMsg += ("<tr><td>Total service principals:</td><td>{0}</td></tr>" -f $AppReport.Count)
$HtmlMsg += ("<tr><td>Total Microsoft-owned service principals:</td><td>{0} ({1})</td></tr>" -f $TotalMicrosoftSPs, $PercentMicrosoftSPs)
$HtmlMsg += ("<tr><td>Total non-Microsoft service principals:</td><td>{0}</td></tr>" -f ($AppReport.Count - $TotalMicrosoftSPs))
$HtmlMsg += ("<tr><td>Total app registrations:</td><td>{0}</td></tr>" -f $TotalApps)
$HtmlMsg += ("<tr><td>Total managed identities:</td><td>{0}</td></tr>" -f $TotalManagedIdentities)
$HtmlMsg += ("<tr><td>Total legacy service principals:</td><td>{0}</td></tr>" -f $TotalLegacySPs)
$HtmlMsg += ("<tr><td>Total service principals signed in within last 2 years:</td><td>{0} ({1})</td></tr>" -f $ServicePrincipalsSignedInLast2Years, $PercentServicePrincipalsSignedInLast2Years)
$HtmlMsg += ("<tr><td>Total service principals never used:</td><td>{0} ({1})</td></tr>" -f $TotalSPsNotUsed, $PercentSPsNotUsed)
$HtmlMsg += ("<tr><td>Total app registrations with no valid app passwords:</td><td>{0}</td></tr>" -f $TotalAppsNoValidPasswords)
$HtmlMsg += ("<tr><td>Total app registrations with no valid app certificates:</td><td>{0}</td></tr>" -f $TotalAppsNoValidCertificates)
$HtmlMsg += ("<tr><td>Total app registrations with no valid app passwords or certificates:</td><td>{0}</td></tr>" -f $TotalAppsNoValidPasswordsOrCertificates)
$HtmlMsg += ("<tr><td>Total app registrations with high-priority permissions:</td><td>{0} ({1})</td></tr>" -f $TotalAppsWithHighPriorityPermissions, $PercentAppswithHighPriorityPermissions)
$HtmlMsg += ("<tr><td>Total service principals with high-priority permissions:</td><td>{0}</td></tr>" -f $TotalSPsWithHighPriorityPermissions)
$HtmlMsg += ("<tr><td>Total app registrations with warnings:</td><td>{0}</td></tr>" -f $TotalAppsWithWarnings)
$HtmlMsg += ("<tr><td>Total newly created service principals (last 10 days):</td><td>{0}</td></tr>" -f $NewServicePrincipals.Count)
$HtmlNewServicePrincipalSummary = [System.Net.WebUtility]::HtmlEncode([string]($NewServicePrincipals.AppName -join ", "))
$HtmlMsg += ("<tr><td>Newly created service principals:</td><td>{0}</td></tr>" -f $HtmlNewServicePrincipalSummary)
$HtmlMsg += "</table>"

$ReportGeneratedAt = [System.Net.WebUtility]::HtmlEncode((Get-Date -Format "dd-MMM-yyyy HH:mm:ss K"))
$HtmlMsg += "<p style='margin-top:20px;border-top:1px solid #999;padding-top:8px;color:#555;font-size:12px;'>"
$HtmlMsg += ("<b>Disclaimer:</b> These results were generated on {0}. Administrators should check individual service principals and applications, including their owners, permissions, credentials, sign-in activity, and business purpose, before deciding what action to take." -f $ReportGeneratedAt)
$HtmlMsg += "</p></body></html>"

# Construct the message body 	
$MsgBody = @{}
$MsgBody.Add('Content', "$($HtmlMsg)")
$MsgBody.Add('ContentType','html')
# Build the parameters to submit the message
$Message = @{}
$Message.Add('subject', $MsgSubject)
$Message.Add('toRecipients', $MsgTo)
$Message.Add('body', $MsgBody)
$Message.Add("attachments", $MsgAttachments)

$EmailParameters = @{}
$EmailParameters.Add('message', $Message)
$EmailParameters.Add('saveToSentItems', $true)
$EmailParameters.Add('isDeliveryReceiptRequested', $true)

# Send the message
Try {
    Send-MgUserMail -UserId $MsgFrom -BodyParameter $EmailParameters -ErrorAction Stop
    Write-Output ("Service Principals analysis report emailed to {0}" -f $ToRecipient.emailAddress.address)
    Write-Output "Reporting completed and results have been shared!"
} Catch {
    Write-Output "Unable to send email"
    Write-Output $_.Exception.Message
}

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the needs of your organization. Never run any code downloaded from 
# the Internet without first validating the code in a non-production environment.