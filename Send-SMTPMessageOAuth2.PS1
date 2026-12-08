# Send-SMTPMessageOAuth2.PS1
# Example of how to use OAuth 2.0 to send an email message using SMTP AUTH with a certificate-based Entra ID app registration.
# An Exchange service principal must be created in the tenant and granted the Application SMTP.SendAsApp permission. 
# The app registration must be configured to use a certificate for authentication.
# 
# V1.0 1-Dec-2026

# GitHub Link: https://github.com/12Knocksinna/Office365itpros/blob/master/Send-SMTPMessageOAuth2.PS1

function Send-SmtpCommand {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [System.IO.StreamWriter]$Writer,

        [Parameter(Mandatory = $true)]
        [System.IO.StreamReader]$Reader,

        [Parameter(Mandatory = $true)]
        [string]$Command,

        [Parameter(Mandatory = $true)]
        [int[]]$ExpectedCode,

        [switch]$Sensitive
    )

    if ($Sensitive) {
        Write-Verbose "C: AUTH XOAUTH2 <token removed>"
    }
    else {
        Write-Verbose "C: $Command"
    }

    $Writer.WriteLine($Command)
    $Writer.Flush()

    $Response = Read-SmtpResponse -Reader $Reader

    foreach ($Line in $Response.Lines) {
        Write-Verbose "S: $Line"
    }

    If ($Response.Code -notin $ExpectedCode) {
        throw "SMTP command failed with response $($Response.Code): $($Response.Text)"
    }

    return $Response
}

function Protect-SmtpData {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [string]$Text
    )

    # Make sure that lines sent to SMTP are terminated with CRLF, as required by the SMTP protocol. Normalize line endings to CRLF.

    # Normalize line endings to the CRLF sequence required by SMTP.
    $NormalizedText = $Text -replace "`r`n", "`n"
    $NormalizedText = $NormalizedText -replace "`r", "`n"
    $NormalizedText = $NormalizedText -replace "`n", "`r`n"

    # Dot-stuff lines beginning with a period.
    $Lines = $NormalizedText -split "`r`n", -1

    For ($i = 0; $i -lt $Lines.Count; $i++) {
        if ($Lines[$i].StartsWith(".")) {
            $Lines[$i] = "." + $Lines[$i]
        }
    }

    return $Lines -join "`r`n"
}

function Read-SmtpResponse {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [System.IO.StreamReader]$Reader
    )

    # Read the SMTP response from the server, handling multi-line responses as defined in RFC 5321.
    $ResponseLines = New-Object "System.Collections.Generic.List[string]"

    $FirstLine = $Reader.ReadLine()

    If ($null -eq $FirstLine) {
        throw "The SMTP server closed the connection unexpectedly."
    }

    $ResponseLines.Add($FirstLine)

    If ($FirstLine -notmatch '^(?<Code>\d{3})(?<Separator>[- ])') {
        throw "The SMTP server returned an invalid response: $FirstLine"
    }

    $ResponseCode = [int]$Matches.Code
    $Separator = $Matches.Separator

    If ($Separator -eq "-") {
        do {
            $Line = $Reader.ReadLine()

            If ($null -eq $Line) {
                throw "The SMTP server closed a multiline response unexpectedly."
            }

            $ResponseLines.Add($Line)
        }
        until ($Line -match "^$ResponseCode ")
    }

    return [PSCustomObject]@{
        Code  = $ResponseCode
        Lines = [string[]]$ResponseLines
        Text  = $ResponseLines -join [Environment]::NewLine
    }
}

function ConvertTo-Base64Url {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [byte[]]$InputBytes
    )

    # Convert the input bytes to standard Base64 encoding.

    $Base64 = [Convert]::ToBase64String($InputBytes)

    # Convert standard Base64 to Base64url encoding.
    $Base64Url = $Base64.TrimEnd("=")
    $Base64Url = $Base64Url.Replace("+", "-")
    $Base64Url = $Base64Url.Replace("/", "_")

    return $Base64Url
}

function Get-OAuthAccessToken {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [string]$TenantId,

        [Parameter(Mandatory = $true)]
        [string]$ClientId,

        [Parameter(Mandatory = $true)]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]
        $Certificate
    )

    # Get an OAuth 2.0 access token from Entra ID using a certificate-based client assertion. The access token is
    # for Exchange Online

    If (-not $Certificate.HasPrivateKey) {
        throw "Certificate '$($Certificate.Thumbprint)' does not have a private key."
    }

    $CurrentTime = [DateTimeOffset]::UtcNow
    $NotBefore = $CurrentTime.AddMinutes(-5).ToUnixTimeSeconds()
    $Expires = $CurrentTime.AddMinutes(10).ToUnixTimeSeconds()
    $JwtId = [Guid]::NewGuid().ToString()

    $TokenEndpoint = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"

    #  Entra ID uses the certificate thumbprint in the x5t
    # property to identify the certificate used to sign the assertion.
    $CertificateHash = $Certificate.GetCertHash()
    $CertificateThumbprint = ConvertTo-Base64Url -InputBytes $CertificateHash

        $JwtHeader = [ordered]@{
        alg = "RS256"
        typ = "JWT"
        x5t = $CertificateThumbprint
    }

    $JwtPayload = [ordered]@{
        aud = $TokenEndpoint
        exp = $Expires
        iss = $ClientId
        jti = $JwtId
        nbf = $NotBefore
        sub = $ClientId
    }

    $HeaderJson = $JwtHeader | ConvertTo-Json -Compress
    $PayloadJson = $JwtPayload | ConvertTo-Json -Compress

    $HeaderBytes = [Text.Encoding]::UTF8.GetBytes($HeaderJson)
    $PayloadBytes = [Text.Encoding]::UTF8.GetBytes($PayloadJson)

    $EncodedHeader = ConvertTo-Base64Url -InputBytes $HeaderBytes
    $EncodedPayload = ConvertTo-Base64Url -InputBytes $PayloadBytes

    $UnsignedAssertion = "$EncodedHeader.$EncodedPayload"
    $UnsignedAssertionBytes = [Text.Encoding]::UTF8.GetBytes(
        $UnsignedAssertion
    )

    $RsaPrivateKey = $null

    Try {
        $RsaPrivateKey = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Certificate)
        If ($null -eq $RsaPrivateKey) {
            throw "Certificate '$($Certificate.Thumbprint)' does not have an accessible RSA private key."
        }
        $SignatureBytes = $RsaPrivateKey.SignData($UnsignedAssertionBytes,[Security.Cryptography.HashAlgorithmName]::SHA256,`
            [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    } Catch {
        throw "Failed to sign the OAuth client assertion. $($_.Exception.Message)"
    } Finally {
        If ($null -ne $RsaPrivateKey) {
            $RsaPrivateKey.Dispose()
        }
    }

    $EncodedSignature = ConvertTo-Base64Url -InputBytes $SignatureBytes
    $ClientAssertion = "$UnsignedAssertion.$EncodedSignature"

    $RequestBody = @{
        client_id             = $ClientId
        client_assertion      = $ClientAssertion
        client_assertion_type = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer"
        grant_type            = "client_credentials"
        scope                 = "https://outlook.office365.com/.default"
    }

    Try {
        $TokenResponse = Invoke-RestMethod -Method Post -Uri $TokenEndpoint -Body $RequestBody -ContentType "application/x-www-form-urlencoded"
    } Catch {
        $ErrorDetails = $_.ErrorDetails.Message
        If ([string]::IsNullOrWhiteSpace($ErrorDetails)) {
            $ErrorDetails = $_.Exception.Message
        }
        throw "Failed to obtain an OAuth access token. $ErrorDetails"
    }
    If ([string]::IsNullOrWhiteSpace($TokenResponse.access_token)) {
        throw "Microsoft Entra ID returned no access token."
    }

    return $TokenResponse.access_token
}

function ConvertTo-MimeEncodedWord {

    [CmdletBinding()]
    param (
        [AllowEmptyString()]
        [string]$Text
    )

    # Convert a string to an RFC 2047 MIME encoded-word using UTF-8 and Base64 encoding.
    If ([string]::IsNullOrEmpty($Text)) {
        return ""
    }

    # ASCII text does not need MIME encoded-word encoding.
    If ($Text -notmatch '[^\x00-\x7F]') {
        return $Text
    }

    # Encode non-ASCII text as an RFC 2047 UTF-8 Base64 encoded-word.
    $Bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
    $Base64 = [System.Convert]::ToBase64String($Bytes)

    return "=?UTF-8?B?$Base64?="
}

function Send-OAuthSmtpMessage {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [string]$Server,

        [Parameter(Mandatory = $true)]
        [ValidateRange(1, 65535)]
        [int]$Port,

        [Parameter(Mandatory = $true)]
        [string]$AccessToken,

        [Parameter(Mandatory = $true)]
        [string]$FromAddress,

        [string]$FromName,

        [Parameter(Mandatory = $true)]
        [string]$ToAddress,

        [Parameter(Mandatory = $true)]
        [string]$Subject,

        [Parameter(Mandatory = $true)]
        [string]$Body
    )

    # Send an email message using SMTP AUTH with OAuth 2.0 access token authentication. 
   
    $TlsStream = $null
    $Reader = $null
    $Writer = $null

    # Copilot recommended code to block header injection through the subject/display name and SMTP
    # command injection through the addresses.
    ForEach ($field in @{
        FromAddress = $FromAddress
        ToAddress   = $ToAddress
        FromName    = $FromName
        Subject     = $Subject}.GetEnumerator()) {
        If ($field.Value -match '[\r\n]') {
            throw "$($field.Key) must not contain CR or LF characters."
        }
    }

    try {
        #
        # Establish the initial SMTP connection.
        #

        $TcpClient = New-Object System.Net.Sockets.TcpClient
        $TcpClient.ReceiveTimeout = 30000
        $TcpClient.SendTimeout = 30000

        Write-Verbose "Connecting to ${Server}:$Port"

        $TcpClient.Connect($Server, $Port)
        $NetworkStream = $TcpClient.GetStream()

        $Reader = New-Object System.IO.StreamReader(
            $NetworkStream,
            [System.Text.Encoding]::ASCII,
            $false,
            1024,
            $true
        )

        $Writer = New-Object System.IO.StreamWriter(
            $NetworkStream,
            [System.Text.Encoding]::ASCII,
            1024,
            $true
        )

        $Writer.NewLine = "`r`n"
        $Writer.AutoFlush = $true

        $Greeting = Read-SmtpResponse -Reader $Reader

        ForEach ($Line in $Greeting.Lines) {
            Write-Verbose "S: $Line"
        }

        If ($Greeting.Code -ne 220) {
            throw "Unexpected SMTP greeting: $($Greeting.Text)"
        }

        $ClientName = [System.Net.Dns]::GetHostName()

        $EhloResponse = Send-SmtpCommand -Writer $Writer -Reader $Reader -Command "EHLO $ClientName" -ExpectedCode 250

        if ($EhloResponse.Text -notmatch '(?im)^250[ -]STARTTLS\s*$') {
            throw "The SMTP server did not advertise STARTTLS."
        }

        $null = Send-SmtpCommand -Writer $Writer -Reader $Reader -Command "STARTTLS" -ExpectedCode 220

        #
        # The existing reader and writer can't be used after STARTTLS.
        #

        $Reader.Dispose()
        $Writer.Dispose()

        $Reader = $null
        $Writer = $null

        #
        # Upgrade the connection to TLS.
        #

        $TlsStream = New-Object System.Net.Security.SslStream($NetworkStream,$false)
        $TlsStream.AuthenticateAsClient( $Server, $null, [System.Security.Authentication.SslProtocols]::Tls12, $true)

        If (-not $TlsStream.IsAuthenticated -or -not $TlsStream.IsEncrypted) {
            throw "The TLS connection couldn't be authenticated and encrypted."
        }

        Write-Verbose "TLS established using $($TlsStream.SslProtocol)."

        $Reader = New-Object System.IO.StreamReader($TlsStream,[System.Text.Encoding]::ASCII,$false,1024,$true)
        $Writer = New-Object System.IO.StreamWriter($TlsStream, [System.Text.Encoding]::ASCII, 1024, $true)

        $Writer.NewLine = "`r`n"
        $Writer.AutoFlush = $true

        #
        # RFC 3207 requires EHLO to be issued again after STARTTLS.
        #

        $SecureEhloResponse = Send-SmtpCommand -Writer $Writer -Reader $Reader -Command "EHLO $ClientName" -ExpectedCode 250

        If ($SecureEhloResponse.Text -notmatch '(?im)^250[ -].*AUTH.*XOAUTH2' ) {
            throw "The SMTP server did not advertise XOAUTH2 authentication."
        }

      # Construct the XOAUTH2 initial client response.
        #
        # Decoded format:
        #
        # user=sender@example.com^Aauth=Bearer token^A^A
        #
        # ^A represents ASCII character 0x01.
        #

        $ControlA = [char]1

        $OAuthString = ("user=$FromAddress" + $ControlA + "auth=Bearer $AccessToken" + $ControlA + $ControlA )

        $OAuthBytes = [System.Text.Encoding]::UTF8.GetBytes($OAuthString)

        $OAuthBase64 = [System.Convert]::ToBase64String($OAuthBytes)

        $null = Send-SmtpCommand -Writer $Writer -Reader $Reader -Command "AUTH XOAUTH2 $OAuthBase64" -ExpectedCode 235 -Sensitive

        #
        # Construct the MIME message.
        #

        $MessageIdDomain = $FromAddress.Split("@")[-1]
        $MessageGuid = [Guid]::NewGuid().ToString()
        $MessageId = "<$MessageGuid@$MessageIdDomain>"

        $Date = [datetime]::Now.ToString("ddd, dd MMM yyyy HH:mm:ss zzz",[Globalization.CultureInfo]::InvariantCulture)

        $EncodedSubject = ConvertTo-MimeEncodedWord -Text $Subject

        Write-Verbose "Original subject: [$Subject]"
        Write-Verbose "Encoded subject:  [$EncodedSubject]"

        $EncodedFromName = ConvertTo-MimeEncodedWord -Text $FromName

        If ([string]::IsNullOrWhiteSpace($EncodedFromName)) {
            $FromHeader = $FromAddress
        } Else {
            $FromHeader = "$EncodedFromName <$FromAddress>"
        }

        $NormalizedBody = $Body -replace "`r`n", "`n"
        $NormalizedBody = $NormalizedBody -replace "`r", "`n"
        $NormalizedBody = $NormalizedBody -replace "`n", "`r`n"

        $BodyBytes = [System.Text.Encoding]::UTF8.GetBytes($NormalizedBody)

        $BodyBase64 = [System.Convert]::ToBase64String($BodyBytes,[System.Base64FormattingOptions]::InsertLineBreaks)

        $MimeLines = @(
            "From: $FromHeader"
            "To: $ToAddress"
            "Subject: $EncodedSubject"
            "Date: $Date"
            "Message-ID: $MessageId"
            "MIME-Version: 1.0"
            'Content-Type: text/html; charset="utf-8"'
            "Content-Transfer-Encoding: base64"
            ""
            $BodyBase64
        )

        $MimeMessage = $MimeLines -join "`r`n"

        $ProtectedMessage = Protect-SmtpData -Text $MimeMessage

        #
        # Submit the SMTP envelope and MIME message.
        #

        $null = Send-SmtpCommand -Writer $Writer -Reader $Reader -Command "MAIL FROM:<$FromAddress>" -ExpectedCode 250

        $null = Send-SmtpCommand -Writer $Writer -Reader $Reader -Command "RCPT TO:<$ToAddress>" -ExpectedCode @(250, 251)

        $null = Send-SmtpCommand -Writer $Writer -Reader $Reader -Command "DATA" -ExpectedCode 354

        Write-Verbose "C: <MIME message content>"

        $Writer.Write($ProtectedMessage)
        $Writer.Write("`r`n.`r`n")
        $Writer.Flush()

        $DataResponse = Read-SmtpResponse -Reader $Reader

        ForEach ($Line in $DataResponse.Lines) {
            Write-Verbose "S: $Line"
        }

        If ($DataResponse.Code -ne 250) {
            throw (
                "Exchange Online rejected the message: {0}" -f
                $DataResponse.Text
            )
        }

        $Result = [PSCustomObject]@{
            Status        = "Submitted"
            Sender        = $FromAddress
            Recipient     = $ToAddress
            Subject       = $Subject
            MessageId     = $MessageId
            SmtpResponse  = $DataResponse.Text
            SubmissionUtc = [datetime]::UtcNow
        }

        #
        # A QUIT failure does not invalidate a successful submission.
        #

        try {
            $null = Send-SmtpCommand `
                -Writer $Writer `
                -Reader $Reader `
                -Command "QUIT" `
                -ExpectedCode 221
        } Catch {
            Write-Verbose (
                "The SMTP QUIT command did not complete: {0}" -f
                $_.Exception.Message
            )
        }
        return $Result
    } Finally {
        #
        # The outer try/finally guarantees cleanup while allowing the
        # original SMTP exception to return to the calling code.
        #

        if ($null -ne $Writer) {
            $Writer.Dispose()
        }

        if ($null -ne $Reader) {
            $Reader.Dispose()
        }

        if ($null -ne $TlsStream) {
            $TlsStream.Dispose()
        }

        if ($null -ne $NetworkStream) {
            $NetworkStream.Dispose()
        }

        if ($null -ne $TcpClient) {
            $TcpClient.Dispose()
        }
    }
}

# Start of processing

# Define the application ID, tenant ID, and certificate thumbprint for the Entra ID app registration.
# These values will be diffreent for your environment. You can create an app registration in the Entra admin center
# and configure it to use a certificate for authentication.
$Appid = '0f1c5455-2664-4023-9c52-5c924ffc7bfb'
$TenantId = 'a662313f-14fc-43a2-9a7a-d2e27f4f3478'
$CertificateThumbprint = 'F4532E24BB68AFE640597EF0248BCEA83FBFE20B'

# Values for the sender of the message and the recipient.
# Any valid SMTP address can be used for the recipient. The sender must be a mailbox in the tenant that comes within
# the management scope assigned to the Entra ID app. It can be a shared mailbox or a user mailbox.
$MsgFrom = "customer.services@office365itpros.com"
$Recipient = "AdminDL@office365itpros.com"

# Check that the certificate exists and exit if unavailable
$CertificatePath = "Cert:\CurrentUser\My\$CertificateThumbprint"
try {
    $Certificate = Get-Item -LiteralPath $CertificatePath -ErrorAction Stop
} catch {
    throw "Certificate '$CertificateThumbprint' was not found in CurrentUser\My. $($_.Exception.Message)"
}

# Get the OAuth 2.0 access token using the certificate-based authentication.
$AccessToken = Get-OAuthAccessToken -TenantId $TenantId -ClientId $AppId -Certificate $Certificate

# Send an email using the access token and SMTP.

# Read in HTML content for the message we want to send.
$MsgBody = (Get-Content -Path ".\Message.html" -Raw)

# And submit the message for processing
$Result = Send-OAuthSmtpMessage -Server "smtp.office365.com" -Port 587 -AccessToken $AccessToken -FromAddress $MsgFrom -FromName "Customer Services" `
    -ToAddress $Recipient -Subject "SMTP OAuth 2.0 test" -Body $MsgBody

$Result

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com or https://www.practical365.com. See our post about the Office 365 for IT Pros repository # https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the need of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.