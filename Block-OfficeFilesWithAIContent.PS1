# Block-OfficeFilesWithAIContent.PS1
# An example script to explore how an organization might block Office files detected to have an AI provenance marker
# blocked from going outside the organization by assigning a sensitivity label that can be detected by a DLP policy.

# The marker is detected by unpacking an Office file into a ZIP and examining it for the GUID that marks if Copilot
# generated or amended text in the file. This can only be done for DOCX, PPTX, and XLSX file, and only if those files
# are not already protected by a sensitivity label with encryption. See https://office365itpros.com/2026/12/15/office-provenance-markers/ 
# for a description of how to find the AI marker in a file.

# V1.0 15-Dec-2026
# GitHub link: https://github.com/12Knocksinna/Office365itpros/blob/master/Block-OfficeFilesWithAIContent.PS1

# Application Permissions used: 
#        Sites.ReadWrite.All - Needed to update list items (fields) to track provenance marker
#        Files.ReadWrite.All
#        SensitivityLabel.Read

function Get-OfficeAIProvenance {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [string]$Path
    )

    $ExpectedNamespace = 'http://schemas.microsoft.com/office/2026/docMark'
    $ExpectedGuid = 'c2f089d2-d641-48cb-ae63-2130e4736fe2'
    $FilePath = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).Path
    $Archive = [System.IO.Compression.ZipFile]::OpenRead($FilePath)
    $MarkerPresent = $false
    $MarkerGuid = $null
    $MarkerLocation = $null

    try {
        ForEach ($Entry in $Archive.Entries) {

            if ($Entry.FullName -notlike '*.xml') {
                continue
            }

            $Reader = [System.IO.StreamReader]::new($Entry.Open())

            try {
                $Content = $Reader.ReadToEnd()

                if ($Content -notlike "*$ExpectedNamespace*") {
                    continue
                }

                [xml]$Xml = $Content
                $Marker = $Xml.SelectSingleNode("//*[local-name()='mark' and namespace-uri()='$ExpectedNamespace']")

                if ($null -ne $Marker) {
                    ForEach ($Child in $Marker.ChildNodes) {

                        If ($Child.LocalName -eq $ExpectedGuid -and
                            $Child.NamespaceURI -eq $ExpectedNamespace) {

                            $MarkerPresent = $true
                            $MarkerGuid = $Child.LocalName
                            $MarkerLocation = $Entry.FullName
                            break
                        }
                    }
                }

                if ($MarkerPresent) {
                    break
                }
            }
            finally {
               $Reader.Dispose()
            }
        }
    }
    finally {
       $Archive.Dispose()
    }

    [PSCustomObject]@{
        FileName       = $FilePath
        MarkerPresent  = $MarkerPresent
        MarkerGuid     = $MarkerGuid
        MarkerLocation = $MarkerLocation
    }
}
function Get-DriveItems {
    [CmdletBinding()]
    param (
        [Parameter()]
        $DriveId,
        [Parameter()]
        $FolderId
    )
    # Get the set of items for a folder and its immediate children (folder traversal gets other folders)
    # have to use a Graph API request to get archive status
    $Uri = ("https://graph.microsoft.com/V1.0/drives/{0}/items/{1}/children" -f $DriveId, $FolderId)
    [array]$Data = @()
    Do {
        Try {
            $Result = Invoke-MgGraphRequest -Uri $Uri -Method Get -OutputType PSObject -ErrorAction Stop
        } Catch {
            Write-Host "Can't read files from the folder - exiting"
            Break
        }
        $Data += $Result.Value
        $Uri = $Result.'@odata.nextLink'
    } While ($Uri)

    #[array]$Data = Get-MgDriveItemChild -DriveId $DriveId -DriveItemId $FolderId -All
    # Split the data into files and folders
    [array]$Folders = $Data | Where-Object {$_.folder.childcount -gt 0} | Sort-Object Name
    $Global:TotalFolders = $TotalFolders + $Folders.Count
    # Find the set of files, excluding archived files
    [array]$UnfilteredFiles = $Data | Where-Object {$null -ne $_.file.mimetype -and $null -eq $_.file.archiveStatus} 

    # Drop files that don't have an extension that we can process
    [array]$Files = $UnfilteredFiles | Where-Object {[System.IO.Path]::GetExtension($_.Name).TrimStart('.') -in $Global:ValidFileTypes} | Sort-Object Name

    # Create a list of files that need to be checked for the AI Provenance marker
    $FilesToMark = [System.Collections.Generic.List[Object]]::new()
    # Process the files to check if it has an AI provenance marker
    Write-Host "Checking files to check their AI provenance status..."
    ForEach ($File in $Files) { 
        $DaysSinceLastScan = [double]::PositiveInfinity
        # Check the value of the AIProvenance columns
        $Item = Get-MgDriveItemListItem -DriveId $Drive.Id -DriveItemId $File.Id -ExpandProperty "fields"

        $AIProvenance = $Item.Fields.AdditionalProperties['AIProvenance']
        $AIProvenanceDateTime = $Item.Fields.AdditionalProperties['AIProvenanceScanDateTime']
        $AIProvenanceVersion = $Item.Fields.AdditionalProperties['AIProvenanceScannedVersion']

        If ($AIProvenanceDateTime) {
            $DaysSinceLastScan = ($CheckDateTime - [datetime]$AIProvenanceDateTime).TotalDays
        }
        
        $FileToMark = $false
        Switch ($AIProvenance) {
            $null {
                # File was never scanned, so scan for the AI Provenance marker
                $FileToMark = $true
            }
            "Not Scanned" {
                # Likely a newly uploaded file
                $FileToMark = $True
            }
            "Error" {
                # Error occured during last scan, so rescan
                $FileToMark = $true
            }
            "Detected" {
                # AI Provenance Marker is present. Office does not remove the marker, so don't do anything
            }
            "Protected" {
                # File is protected by a sensitivity label with encryption, so don't do anything
            }
            "Scanned" {
                # File was previously scanned, so check to see if we should scan again
                If ($DaysSinceLastScan -ge $DateThresholdForCheck){
                    $FileToMark = $true
                }
            }
        }

        If ($FileToMark) {
            $FileLine = [PSCustomObject]@{
                Name                    = $File.Name
                Id                      = $File.Id
                Folder                  = $File.parentreference.name
                Author                  = $File.createdby.user.displayname
                AuthorEmail             = $File.createdby.user.email
                CreatedDateTime         = $File.CreatedDateTime
                LastModifiedDateTime    = $File.LastModifiedDateTime 
                Size                    = (FormatFileSize $File.Size)
                AIProvenance            = $AIProvenance
                AIProvenanceDateTime    = $AIProvenanceDateTime
                AIProvenanceVersion     = $AIProvenanceVersion
                etag                    = $File.ETag
            }
            $FilesToMark.Add($FileLine)
        }
    }

    Write-Host "Checking files for AI provenance marker..."
    ForEach ($MarkedFile in $FilesToMark) {

        $AIMarkerPresent = $false; $UpdateMetadata = $false

        # Check if the file has a sensitivity label. If it has, we can't do anything
        $SensitivityLabelInfo = $Null; $Status = $false; $PresentSensitivityLabelId = $null
          
        $Uri = ("https://graph.microsoft.com/V1.0/sites/{0}/drive/items/{1}/extractSensitivityLabels" -f $Site.Id, $MarkedFile.id)
        Try {
            [array]$SensitivityLabelInfo = Invoke-MgGraphRequest -Uri $Uri -Method POST -ErrorAction Stop
            If ($SensitivityLabelInfo) {
                $PresentSensitivityLabelId = $SensitivityLabelInfo.labels.sensitivityLabelId
            }
        } Catch {
            Write-Host ("Error reading sensitivity label data from file {0}" -f $MarkedFile.Name) -ForegroundColor Yellow
        } 

        $SLProtectionThisFile = $false
        If ($null -ne $PresentSensitivityLabelId) {
            $SLProtectionThisFile = $SLProtection[$PresentSensitivityLabelId]
        }

        If ($PresentSensitivityLabelId -and $SLProtectionThisFile -eq $true) {
            # A sensitivity label with encryption is present, so set the provenance status and go on.
            $AIProvenance = "Protected"
            $AIProvenanceDateTime = Get-Date 
            $AIProvenanceVersion = $MarkedFile.ETag
            $Status = $true
            $UpdateMetadata = $true
        } Else {
            # Download the file to check. Preserve the original file extension when creating a temporary file name
            $Extension = [System.IO.Path]::GetExtension($MarkedFile.Name)
            $TempFile = Join-Path $env:TEMP ([System.IO.Path]::GetRandomFileName() + $Extension)

            # Avoid problems with Get-MgDriveItemContent when downloading the file from SharePoint by using
            # the Graph API request
            $ProgressPreference = 'SilentlyContinue'
            # Get-MgDriveItemContent -DriveId $Drive.Id -DriveItemId $File.Id -OutFile $TempFile -ErrorAction Stop
            $Uri = "https://graph.microsoft.com/v1.0/drives/$($Drive.Id)/items/$($MarkedFile.Id)/content"
            Try {
                Write-Host ("Downloading file to check marker {0}" -f $MarkedFile.Name)
                Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputFilePath $TempFile -ErrorAction Stop
            } Catch {
                Write-Error ("Unable to download {0} to {1} to check AI marker" -f $MarkedFile.Name, $TempFile)
                Continue
            }
            # Check for the AI Provenance marker
            $Result = Get-OfficeAIProvenance -Path $TempFile
            If ($Result.MarkerGuid -eq 'c2f089d2-d641-48cb-ae63-2130e4736fe2' ) {
                $AIMarkerPresent = $true
                Write-Host ("AI Provenance Marker found for file {0}" -f $MarkedFile.Name)
            } Else {
                $AIProvenance = "Not Detected"
                $AIProvenanceDateTime = Get-Date
                $AIProvenanceVersion = $MarkedFile.ETag
                $UpdateMetadata = $true
            }
            Remove-Item -Path $Tempfile -ErrorAction SilentlyContinue

            If ($AIMarkerPresent) {
                # Update the sensitivity label so that DLP block works
                Write-Host ("Assigning sensitivity label to {0}" -f $MarkedFile.Name)
                $Uri = ("https://graph.microsoft.com/v1.0/drives/{0}/items/{1}/assignSensitivityLabel" -f $DriveId, $MarkedFile.Id)
                Try {
                    Invoke-MgGraphRequest -Method "POST" -Uri $Uri -Body $AssignmentPayload -OutputType PSObject -ErrorAction Stop
                    $Status = $true # set so that we report the update
                    $AIProvenance = "Detected"
                    $AIProvenanceDateTime = Get-Date 
                    $AIProvenanceVersion = $MarkedFile.ETag
                    $PresentSensitivityLabelId = $AILabelId
                    $UpdateMetadata = $true
                } Catch {
                    $Error[0].Exception.Message
                    Write-Host ("Failed to assign sensitivity label to file {0}" -f $MarkedFile.Name ) -ForegroundColor Red
                }
            }
        }

        If ($UpdateMetadata) {
            # Save the result of a completed marker scan or an encrypted-label check.
            $Fields = @{
                AIProvenance               = $AIProvenance
                AIProvenanceScanDateTime   = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
                AIProvenanceScannedVersion = $MarkedFile.ETag
            }
            Write-Host "Updating SharePoint metadata..."
            Try {
                Update-MgDriveItemListItemField -DriveId $DriveId -DriveItemId $MarkedFile.Id -BodyParameter $Fields -ErrorAction Stop | Out-Null
            } Catch {
                Write-Error ("Failed to update SharePoint metadata for file {0}" -f $MarkedFile.Name)
            }
        }
    
        If ($Status -eq $true) { 
            $ReportLine = [PSCustomObject]@{
                FileName                        = $MarkedFile.Name
                Folder                          = $MarkedFile.Folder
                Size                            = $MarkedFile.Size
                Created                         = $MarkedFile.CreatedDateTime
                Author                          = $MarkedFile.Author
                AuthorEmail                     = $MarkedFile.AuthorEmail
                LastModified                    = $MarkedFile.LastModifiedDateTime
                'Current sensitivity label Id'  = $SLHash[$PresentSensitivityLabelId]
                AIProvenance                    = $AIProvenance
            }
            $ReportData.Add($ReportLine)
        }
}

    # Process the folders
    ForEach ($Folder in $Folders) {
        Write-Host ("Processing folder {0} ({1} files/size {2})" -f $Folder.Name, $Folder.folder.childcount, (FormatFileSize $Folder.Size))
        Get-DriveItems -Drive $DriveId -FolderId $Folder.Id
    }
}

function FormatFileSize {
    # Format File Size nicely
    param (
            [parameter(Mandatory = $true)]
            $InFileSize
        ) 
    
    If ($InFileSize -lt 1KB) { # Format the size of a document
        $FileSize = $InFileSize.ToString() + " B" 
    } 
    ElseIf ($InFileSize -lt 1MB) {
        $FileSize = $InFileSize / 1KB
        $FileSize = ("{0:n2}" -f $FileSize) + " KB"
    } 
    Elseif ($InFileSize -lt 1GB) {
        $FileSize = $InFileSize / 1MB
        $FileSize = ("{0:n2}" -f $FileSize) + " MB" 
    }
    Elseif ($InFileSize -ge 1GB) {
        $FileSize = $InFileSize / 1GB
        $FileSize = ("{0:n2}" -f $FileSize) + " GB" 
    }
    Return $FileSize
} 

# Script variables
# ----------------
# App used to run the script. Make sure to update these variables to reflect the details of the Entra ID app registrayion
# used to run the script.
$AppId = '282eb7dc-9c47-4f13-9620-d8471178b8ad'
$TenantId = 'a662313f-14fc-43a2-9a7a-d2e27f4f3478'
$CertificateThumbprint = '32C9529B1FFD08BCD483A5D98807E47A472C5318'

# The immutable identifier of the sensitivity label to apply to files where the AI Provenance Marker is found
$Global:AILabelId = '5e465bba-39d1-421d-a33a-9a8019b4334f'
$Global:AILabelDisplayName = 'File with AI content set'
# Request body to use when assigning labels
$Global:AssignmentPayload = @{}
$AssignmentPayload.Add("AssignmentMethod", "Auto")
$AssignmentPayload.Add("Justification", "AI Provenance Marker found")
$AssignmentPayload.Add("SensitivityLabelId", $AILabelId)
# Valid Office file types to check
[array]$Global:ValidfileTypes = "docx", "pptx", "xlsx"
[int]$Global:TotalFolders = 0
# Current date and time for check whether file needs to be scanned again
[datetime]$Global:CheckDateTime = Get-Date
# Threshold for number of days requiring a scan
[int]$Global:DateThresholdForCheck = 30

# Array of sites to check. You will have to define the target sites for your tenant in this array.
[array]$TargetSites = "https://office365itpros.sharepoint.com/sites/FileUploads/"

# Connect to the Graph with an app that can apply sensitivity labels to files
Connect-MgGraph -noWelcome -AppId $AppId -TenantId $TenantId -CertificateThumbPrint $CertificateThumbprint

Write-Host "Starting up... finding sensitivity labels"
[array]$SensitivityLabels = Get-MgSecurityDataSecurityAndGovernanceSensitivityLabel | Sort-Object Priority

$Global:SLHash = @{}
ForEach ($SL in $SensitivityLabels) {
    $SLHash.Add($SL.Id, $SL.Name)
}
$Global:SLProtection = @{}
ForEach ($SL in $SensitivityLabels) {
    $SLProtection.Add($SL.Id, $SL.HasProtection)
}

$Global:ReportData = [System.Collections.Generic.List[Object]]::new()
  
Write-Host "Checking files in target sites for AI provenance markers..."
ForEach ($Uri in $TargetSites) {
    $SiteUri = [System.Uri]::new($Uri)
    $SiteHost = $SiteUri.Host
    $SiteRelativePath = $SiteUri.AbsolutePath.TrimEnd('/')
    $SiteId = "{0}:{1}" -f $SiteHost, $SiteRelativePath
    Try {
        $Site = Get-MgSite -SiteId $SiteId -ErrorAction Stop
    } Catch {
        Write-Error ("Can't retrieve site details for {0}" -f $Uri)
        Break
    }
    If  ($null -eq $Site) {
        Write-Host ("Can't find target site {0}" -f $uri)
        Break
    }
    # We have a site, now get the drive for the default document library
    Try {
        $Drive = Get-MgSiteDefaultDrive -SiteId $Site.Id -ErrorAction Stop
    } Catch {
        Write-Error ("Can't find the default document library for {0}" -f $Site.displayName)
        Break
    }
   
    # Get the items in the root, including child folders
    Write-Host "Fetching file information..."
    Get-DriveItems -Drive $Drive.Id -FolderId "root"
}

# Generate output report file
If (Get-Module ImportExcel -ListAvailable) {
    $ExcelGenerated = $True
    Import-Module ImportExcel -ErrorAction SilentlyContinue
    $ExcelOutputFile = ((New-Object -ComObject Shell.Application).Namespace('shell:Downloads').Self.Path) + "\AI Marker Detection.xlsx"
    Remove-Item $ExcelOutputFile -ErrorAction SilentlyContinue
    $ReportData | Export-Excel -Path $ExcelOutputFile -WorksheetName "AI Provenance Marker Detection" -Title ("AI Provenance Detection {0}" -f (Get-Date -format 'dd-MMM-yyyy')) -TitleBold -TableName "AIProvenanceDetection" 
} Else {
    $CSVOutputFile = ((New-Object -ComObject Shell.Application).Namespace('shell:Downloads').Self.Path) + "\AI Marker Detection.CSV"
    Remove-Item $CSVOutputFile -ErrorAction SilentlyContinue
    $ReportData | Export-Csv -Path $CSVOutputFile -NoTypeInformation -Encoding Utf8 
}

If ($ExcelGenerated) {
    Write-Host ("An Excel worksheet containing the AI Provenance Detection Report is available in {0}" -f $ExcelOutputFile)
} Else {
    Write-Host ("A CSV file containing the AI Provenance Detection Report is available in {0}" -f $CSVOutputFile)
}

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository 
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the needs of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.