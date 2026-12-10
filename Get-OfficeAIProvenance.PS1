# Get-AIProvenance.PS1
# Example of how to check an Office (Word, Excel, or PowerPoint) file for the presence of an AI provenance
# marker inserted by Office when Copilot creates or inserts content into the file. The marker is a GUID found
# in the file metadata. The script works by running the function to examine the metadata to locate the 
# file marker with Guid value 'c2f089d2-d641-48cb-ae63-2130e4736fe2'

# Get-OfficeAIProvenance -Path "C:\Temp\AITest3.docx"

# V1.0 10-Dec-2026
# GitHub link: https://github.com/12Knocksinna/Office365itpros/blob/master/Get-OfficeAIProvenance.PS1
# Article link: https::/office365itpros.com/2026/12/14/office-provenance-markers/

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

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository 
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the needs of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.