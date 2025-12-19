<#
.SYNOPSIS

    DIB-MV - Gibt eine Liste aller Outlook-Ordner vom Typ Kontakt aus

.DESCRIPTION
 
    Gibt eine Liste aller Outlook-Ordner vom Typ Kontakt aus.

        .\dibmv_list-outlook-folders.ps1
 
    Version:        1.0
    Author:         Dirk Heitzmann, creativeit.eu (dibmv-ps-scripts.development@creativeit.eu)
    Creation Date:  2023-01-29
    License:        GNU AGPLv3
  
.EXAMPLE

    .\PS> .\dibmv_list-outlook-folders.ps1
        - Connect to Outlook
        - List SubFolder-Object from Outlook
           ...
           dirk.heitzmann@...\Kontakte_IV-Langenselbold
           ...
    
.LINK
    Latest version: https://github.com/dirkheitzmann/dib-mv-anwendungen/IV-Scripts

#>


function List-SubMailFolders($base, $path, $maxdepth) {
    
    $depth = $maxdepth - 1
    
    Write-Verbose "####### folders"
    Write-Verbose $base | select name
    Write-Verbose "#######"
    
    foreach ($folder in $base) {
        $subpath = "$path\$($folder.name)"
        Write-Verbose "... Processing $($folder.name) ($($folder.DefaultMessageClass))"
        Write-Verbose "--- $subpath"

        if ($folder.DefaultMessageClass -eq "IPM.Contact") {
            Write-Verbose "$($folder.name) - is IPM.Contact"
            Write-Host "   $($subpath.Substring(1))"
        }

        if ($folder.folders.count -gt 0) {
            Write-Verbose ".. more subfolders found - $($folder.name)"
            if ($depth -lt 0) {
                return
            } else {
                List-SubMailFolders  -base $folder.folders -maxdepth $depth -path $subpath
            }
        } else {
            Write-Verbose ".. no more subfolders found - $($folder.name)"
        }
    }
}

## Connect to Outlook
write-host "- Connect to Outlook" -ForegroundColor yellow
$ol = New-Object -ComObject Outlook.Application
$sess = $ol.Session
$folders = $sess.folders

## Get subfolder with Contacts
write-host "- List SubFolder-Object from Outlook" -ForegroundColor yellow
List-SubMailFolders -base $folders -maxdepth 10 -path ""
