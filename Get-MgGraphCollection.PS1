function Get-MgGraphCollection {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [string]$Uri,

        [ValidateRange(0, 10)]
        [int]$MaximumRetries = 5
    )

    # A function to retrieve data using Graph API issued by the Invoke-MgGraphRequest cmdlet from the Microsoft Graph PowerShell SDK.
    # The function handles pagination and basic Graph throttling. If you don't want to use the Graph PowerShell SDK, replace Invoke-MgGraphRequest
    # with Invoke-RestMethod.

    # V1.0 16-Dec-2026
    # GitHub link: https://github.com/12Knocksinna/Office365itpros/blob/master/Get-MgGraphCollection.PS1

    # Usage
    # $Uri = "https://graph.microsoft.com/V1.0/groups?&`$select=id, DisplayName&`$top=200"
    # [array]$Data = Get-MgGraphCollection -Uri $Uri

    $Headers = @{"consistencylevel" = "eventual"}
    $Data = [System.Collections.Generic.List[Object]]::new()

    While ($Uri) {
        $RetryCount = 0

        While ($true) {
            try {
                $Result = Invoke-MgGraphRequest -Uri $Uri -Method Get -OutputType PSObject -Headers $Headers -ErrorAction Stop
                break
            } catch {
                $Response = $_.Exception.Response
                $StatusCode = $null

                If ($null -ne $Response -and $null -ne $Response.StatusCode) {
                    $StatusCode = [int]$Response.StatusCode
                }

                If ($StatusCode -notin @(429, 503, 504) -or $RetryCount -ge $MaximumRetries) {
                    throw
                }

                $RetryCount++
                $RetryAfterSeconds = $null
                $RetryAfterValue = $null
                $Headers = $Response.Headers

                If ($Headers -is [System.Collections.IDictionary]) {
                    ForEach ($HeaderName in $Headers.Keys) {
                        If ([string]$HeaderName -ieq 'Retry-After') {
                            $RetryAfterValue = $Headers[$HeaderName]
                            break
                        }
                    }
                } ElseIf ($null -ne $Headers) {
                    $RetryAfterHeader = $Headers.RetryAfter

                    If ($null -ne $RetryAfterHeader -and $null -ne $RetryAfterHeader.Delta) {
                        $RetryAfterSeconds = [math]::Ceiling($RetryAfterHeader.Delta.TotalSeconds)
                    } ElseIf ($null -ne $RetryAfterHeader -and $null -ne $RetryAfterHeader.Date) {
                        $RetryAfterSeconds = [math]::Ceiling(
                            ($RetryAfterHeader.Date - [datetimeoffset]::UtcNow).TotalSeconds
                        )
                    } Else {
                        $RetryAfterValue = $Headers.'Retry-After'
                    }
                }

                If ($null -eq $RetryAfterSeconds -and $null -ne $RetryAfterValue) {
                    $RetryAfterValue = @($RetryAfterValue)[0]
                    $ParsedSeconds = 0

                    If ([int]::TryParse([string]$RetryAfterValue, [ref]$ParsedSeconds)) {
                        $RetryAfterSeconds = $ParsedSeconds
                    } Else {
                        $RetryAfterDate = [datetimeoffset]::MinValue
                        If ([datetimeoffset]::TryParse([string]$RetryAfterValue, [ref]$RetryAfterDate)) {
                            $RetryAfterSeconds = [math]::Ceiling(
                                ($RetryAfterDate - [datetimeoffset]::UtcNow).TotalSeconds
                            )
                        }
                    }
                }

                If ($null -eq $RetryAfterSeconds -or $RetryAfterSeconds -lt 1) {
                    $RetryAfterSeconds = [math]::Min(60, [math]::Pow(2, $RetryCount))
                }

                Write-Warning (
                    "Microsoft Graph returned HTTP {0}; retrying in {1} second(s), attempt {2} of {3}." -f
                    $StatusCode, $RetryAfterSeconds, $RetryCount, $MaximumRetries
                )
                Start-Sleep -Seconds $RetryAfterSeconds
            }
        }

        ForEach ($Item in @($Result.Value)) {
            If ($null -ne $Item) {
                $Data.Add($Item)
            }
        }

        $Uri = $Result.'@odata.nextLink'
    }

    return $Data.ToArray()
}

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository 
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the needs of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.