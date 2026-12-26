# UpdateOffice365PowerShellModules.PS1
# Mentioned in Chapter 4 of Office 365 for IT Pros
# V2.0 4-Dec-2022
# V2.1 9-Apr-2023
# V2.2 28-Apr-2023
# V2.3 9-Jul-2023 include support for Microsoft Graph PowerShell SDK V2.0
# V2.4 12-Aug-2023 Make sure that everything works well for PowerShell V5 and V7
# V2.5 25-Oct-2024 Add check for admin rights and PowerShell 7
# V3.0 23-Dec-2026 Various fixed to make the code more robust

# Github link: https://github.com/12Knocksinna/Office365itpros/blob/master/UpdateOffice365PowerShellModules.PS1
# Very simple script to check for updates to a defined set of PowerShell modules used to manage Office 365 services
# If an update for a module is found, it is downloaded and applied.
# Once all modules are checked for updates, we remove older versions that might be present on the workstation. V2.1 improves the processing of Microsoft Graph SDK sub-modules
#  

# Check that we have administrator rights to install and update modules
$IsAdmin = ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
If (!$IsAdmin) {
    Write-Host "You must be signed in as an administrator to update modules" -ForegroundColor Red
    Break
}
If ($Host.Version.Major -lt 7) {
    Write-Host ("Current version is {0}. This script requires PowerShell 7" -f $Host.Version) -ForegroundColor Red
    Break
}

# Define the set of modules installed and updated from the PowerShell Gallery that we want to maintain - edit this set of modules to include the modules 
# you want to process.
[int]$InstalledModules = 0; [int]$UpdatedModules = 0; [int]$RemovedModules = 0
$O365Modules = @("Az.Accounts", "Az.Automation", "AIPService", "Az.Keyvault", "MicrosoftTeams", "Microsoft.Graph", "Microsoft.Graph.Beta", "ExchangeOnlineManagement", "Microsoft.Online.Sharepoint.PowerShell", "ORCA",  "Pnp.PowerShell", "Microsoft365DSC", "MSAL.PS", "WhiteboardAdmin", "ImportExcel", "Maester", "Microsoft.Entra", "Microsoft.Entra.Beta", "MSIdentityTools")
Write-Host ("Starting up and preparing to process these modules: {0}" -f ($O365Modules -join ", ")) -foregroundcolor Yellow

# We're installing from the PowerShell Gallery so make sure that it's trusted
Set-PSRepository -Name PsGallery -InstallationPolicy Trusted

Function Get-SemanticModuleVersion {
    param([object]$Version)
    Try {
        [System.Management.Automation.SemanticVersion][string]$Version
    } Catch {
        [System.Management.Automation.SemanticVersion]"0.0.0"
    }
}

Function Get-LatestInstalledModule {
    param([string]$Name)
    [array]$Versions = Get-InstalledModule -Name $Name -AllVersions -ErrorAction SilentlyContinue
    If (!$Versions) { return $null }
    $Versions | Sort-Object @{
        Expression = { Get-SemanticModuleVersion $_.Version }
        Descending = $true
    } | Select-Object -First 1
}

# Check and update all modules to make sure that we're at the latest version
ForEach ($Module in $O365Modules) {
   Write-Host "Checking and updating module" $Module
   Try {
     $CurrentModule = Find-Module -Name $Module -ErrorAction Stop
   } Catch {
     Write-Warning ("Could not find or query {0} in the PowerShell Gallery: {1}" -f $Module, $_.Exception.Message)
     continue
   }
   If ($CurrentModule) {
     [string]$CurrentVersion = $CurrentModule.Version
     Write-Host ("Current version of the {0} module in the PowerShell Gallery is {1}" -f $Module, $CurrentVersion)
   } Else {
     Write-Warning ("Could not find {0} in the PowerShell Gallery; skipping update" -f $Module)
     continue
   }

   $PCModule = Get-LatestInstalledModule -Name $Module

   If (!($PCModule)) { 
   # No version of the module found. It's in our list, so we install it.
     Write-Host ("No module found on this PC for {0}" -f $Module)
     Write-Host ("Installing module {0}..." -f $Module)  -foregroundcolor Yellow
     Try {
       Install-Module $Module -Scope AllUsers -Confirm:$False -AllowClobber -Force -SkipPublisherCheck -ErrorAction Stop
       $InstalledModules++
     } Catch {
       Write-Warning ("Failed to install {0}: {1}" -f $Module, $_.Exception.Message)
     }
   }

   If ($PCModule) {
      [string]$PCVersion = $PCModule.Version
      If ((Get-SemanticModuleVersion $PCVersion) -ge (Get-SemanticModuleVersion $CurrentVersion)) {
        Write-Host ("Latest version of {0} is installed on this PC - no need to update" -f $Module) 
      } Else {
        Write-Host ("Updating {0} module to version {1}" -f $Module, $CurrentVersion) -foregroundcolor Yellow
        Remove-Module $Module -ErrorAction SilentlyContinue
        Try {
          Switch ($Module) {
            "Maester" { # see https://maester.dev/blog/the-end-of-code-signing/ for Maester issue, so skip the publisher check
              Uninstall-Module $Module -RequiredVersion $PCVersion -Force -ErrorAction Stop
              Update-Module $Module -Force -Confirm:$False -Scope AllUsers -AllowPreRelease -ErrorAction Stop
            }
            "Pnp.PowerShell" {
              Uninstall-Module $Module -RequiredVersion $PCVersion -Force -ErrorAction Stop
              Install-Module $Module -Force -Confirm:$False -Scope AllUsers -SkipPublisherCheck -ErrorAction Stop
            }
            "MSIdentityTools" {
              Uninstall-Module $Module -RequiredVersion $PCVersion -Force -ErrorAction Stop
              Install-Module $Module -Force -Confirm:$False -Scope AllUsers -SkipPublisherCheck -ErrorAction Stop
            }
            default {
              Update-Module $Module -Force -Confirm:$False -Scope AllUsers -ErrorAction Stop
            }
          }
          $UpdatedModules++
        } Catch {
          Write-Warning ("Failed to update {0}: {1}" -f $Module, $_.Exception.Message)
        }
      } # End if 
    }
} # End ForEach Module

# Microsoft Graph sub-modules are updated separately from the Microsoft.Graph and Microsoft.Graph.Beta
# wrapper modules. Include Graph sub-modules already installed after the configured module update pass.
Write-Host "Checking installed Microsoft Graph sub-modules..."
[array]$GraphModules = Get-InstalledModule | Where-Object {$_.Name -Like "Microsoft.Graph.*" -or $_.Name -Like "Microsoft.Graph.Beta.*"} | Select-Object -ExpandProperty Name -Unique
ForEach ($GraphModule in $GraphModules) {
    Write-Host ("Checking and updating Microsoft Graph sub-module {0}" -f $GraphModule)
    Try {
        $GalleryModule = Find-Module -Name $GraphModule -ErrorAction Stop
    } Catch {
        Write-Warning ("Could not find or query {0} in the PowerShell Gallery: {1}" -f $GraphModule, $_.Exception.Message)
        continue
    }
    If (!$GalleryModule) {
        Write-Warning ("Could not find {0} in the PowerShell Gallery; skipping update" -f $GraphModule)
        continue
    }
    [string]$GalleryVersion = $GalleryModule.Version
    $PCModule = Get-LatestInstalledModule -Name $GraphModule

    If (!$PCModule) {
        Write-Host ("Installing Microsoft Graph sub-module {0}..." -f $GraphModule) -ForegroundColor Yellow
        Try {
            Install-Module $GraphModule -Scope AllUsers -Confirm:$False -AllowClobber -Force -ErrorAction Stop
            $InstalledModules++
        } Catch {
            Write-Warning ("Failed to install {0}: {1}" -f $GraphModule, $_.Exception.Message)
        }
        continue
    }

    [string]$PCVersion = $PCModule.Version
    If ((Get-SemanticModuleVersion $PCVersion) -ge (Get-SemanticModuleVersion $GalleryVersion)) {
        Write-Host ("Latest version of {0} is installed on this PC - no need to update" -f $GraphModule)
    } Else {
        Write-Host ("Updating {0} module" -f $GraphModule) -ForegroundColor Yellow
        Remove-Module $GraphModule -ErrorAction SilentlyContinue
        Try {
            Update-Module $GraphModule -Force -Confirm:$False -Scope AllUsers -ErrorAction Stop
            $UpdatedModules++
        } Catch {
            Write-Warning ("Failed to update {0}: {1}" -f $GraphModule, $_.Exception.Message)
        }
    }
}

# Check and remove older versions of the modules from the PC
Write-Host "Beginning clean-up phase..."
$ModulesToProcess = $O365Modules + $GraphModules | Sort-Object -Unique

ForEach ($Module in $ModulesToProcess) {
   Write-Host "Checking for older versions of" $Module
   [array]$AllVersions = Get-InstalledModule -Name $Module -AllVersions -ErrorAction SilentlyContinue
   If ($AllVersions) {
     $VersionsBySemanticVersion = $AllVersions | Sort-Object @{
       Expression = {
          try {
           [System.Management.Automation.SemanticVersion][string]$_.Version
         } catch {
           [System.Management.Automation.SemanticVersion]"0.0.0"
         }
       }
       Descending = $true
     }
     $MostRecentVersion = [string]$VersionsBySemanticVersion[0].Version
     [datetime]$MostRecentVersionDate = $VersionsBySemanticVersion[0].PublishedDate
     $PublishedDate = Get-Date $MostRecentVersionDate -Format g
     Write-Host ("Most recent version of {0} is {1} published on {2}" -f $Module, $MostRecentVersion, $PublishedDate)
     If ($AllVersions.Count -gt 1 ) { # More than a single version installed
       ForEach ($Version in $AllVersions) {
         If ([string]$Version.Version -ne $MostRecentVersion) {
           Write-Host ("Uninstalling version {0} of module {1}" -f $Version.Version, $Module) -ForegroundColor Red
           Try {
             Uninstall-Module -Name $Module -RequiredVersion $Version.Version -Force -ErrorAction Stop
             $RemovedModules++
           } Catch {
             Write-Warning ("Failed to uninstall version {0} of {1}: {2}" -f $Version.Version, $Module, $_.Exception.Message)
           }
         }
       }
     } Else {
        Write-Host ("No earlier versions of {0} module to remove" -f $Module)
     } # End check for more than one version
  } #End If
} #End ForEach

Write-Host ("Installed modules: {0} Updated modules: {1}  Removed old versions of modules: {2}" -f $InstalledModules, $UpdatedModules, $RemovedModules)

# An example script used to illustrate a concept. More information about the topic can be found in the Microsoft 365 for IT Pros eBook https://gum.co/O365IT/
# and/or a relevant article on https://office365itpros.com. See our post about the Microsoft 365 for IT Pros repository 
# https://office365itpros.com/office-365-github-repository/ for information about the scripts we write.

# Do not use our scripts in production until you are satisfied that the code meets the need of your organization. Never run any code downloaded from the Internet without
# first validating the code in a non-production environment.