<#
.SYNOPSIS
    DIB-MV - Kontakte mit Filter nach Funktion nach Outlook Kontakt-Ordner exportieren

.DESCRIPTION
 
    Das Skript laedt Kontakte entsprechend des angegebenen Filters auf die Funktion im Verein/Verband.
    Diese Kontakte werden dann in den angegebenen Kontakte-Unterordner in Outlook importiert.

        .\dibmv_import-to-outlook-folder.ps1 -ServerURL "https://[URL-zur-DIB-MV]" `
                                             -DIBUser [USER] -DIBPass [PASSWORD]   `
                                             -FolderPath "[USER-EMail/Kontakte]"    `
                                             -DIBFunction 1
 

	ServerURL                		Mandatory       
        URL zur DIB-MV

    DIBUser                         Mandatory
        Anmeldename bei DIB MV

    DIBPass                         Mandatory
        Entsprechendes Passwort

    DIBFunction = "_*"              Optional
    
        Filter zur Auswahl der Funktionen
            _*      Kontakte mit Funktion (Standard)
            1       Erste Vorsitzende der Ortsvereine

    FolderPath                      Mandatory

        Outlook-Ordner fuer den Import der Kontakte
        Trenner fuer Unterordner ist "/".
        
        Beispiele:
            "Public Folders - [Outlook-Email-Adresse]\All Public Folders\Imkerverein"
    
    MaxDepth                        Optional
    
        Maximale Suchtiefe bei Ordnersuche
        Standard ist 10.
  

    Version:        1.0
    Author:         Dirk Heitzmann, creativeit.eu (dibmv-ps-scripts.development@creativeit.eu)
    Creation Date:  2023-01-29
    License:        GNU AGPLv3
        
.EXAMPLE

	.\dibmv_import-to-outlook-folder.ps1 -ServerURL "https://hessen.meinverband.online" `
										 -DIBUser [USER] -DIBPass [PASSWORD]   `
										 -FolderPath "dirk.heit...@...\Kontakte_IV-Langenselbold"    `

    Alle Kontaktdaten der Funktionsträger des Ortvereins werden in den Kontaktordner "FolderPath" importiert.

	.\dibmv_import-to-outlook-folder.ps1 -ServerURL "https://[URL-zur-DIB-MV]" `
										-DIBUser [USER] -DIBPass [PASSWORD]   `
										-FolderPath "[USER-EMail/Kontakte" 
										-DIBFunction "*"

    Die Kontaktdaten aller Mitglieder des Ortvereins werden in den Kontaktordner "FolderPath" importiert.

#>
Param(
# DIB-MV Connect
  [Parameter(Mandatory=$true)]
  [string]$ServerURL,
  [Parameter(Mandatory=$true)]
  [string]$DIBUser,
  [Parameter(Mandatory=$true)]
  [string]$DIBPass,
  [Parameter(Mandatory=$false)]
  [string]$DIBFunction = "_*",
  [Parameter(Mandatory=$true)]
  [string]$FolderPath,
  [Parameter(Mandatory=$false)]
  [string]$MaxDepth = 10
)


######## FUNCTIONS

function Get-SubMailFolder($sess, $folderpath, $maxdepth) {

	Write-Verbose "# $maxdepth - $folderpath"

	$folderlist = $folderpath.Split('\')
	
	if ($folderlist.count -gt 1) {
		if ($maxdepth -eq 1){
			write-error "error: maxdepth reached"
			#exit 3
		}
		$subfolderpath = $folderpath.replace($folderlist[0] + "\","")
		$depth = $maxdepth - 1
        Get-SubMailFolder -sess $sess.folders[$folderlist[0]] -folderpath $subfolderpath -maxdepth $depth
	} else {
		return $sess.folders[$folderlist[0]]
    }
}

function Add-Contact {
	Param(
		$folder,
		$user,
		$ContactProperty = "Account",
		$CsvProperty = "Account"
	)

	Write-Verbose "--- User $($user.Account)"

	# Get contact, if exist
	$contact = $folder.Items | ? { $_.Account -eq $user.Account }
	# Add new contact, if not exist
	if (-not $contact) { 
		Write-Verbose "-   is new user "
		$contact = $folder.Items.Add()
	}
	
	# Which properties do we have in Csv
	#$props = $user | gm -MemberType NoteProperty
	$props = $contact | gm -MemberType Property
	$props
	
	# Set new values
	foreach ($prop in $props){
		$propname = $prop.name
		Write-Verbose "-   working on $propname"
		Write-Verbose "    is $($user.$propname)"
		Write-Verbose "    is $($contact.$propname)"
		Write-Verbose "    tf $(($user.$propname).length -gt 0)"

		if ( ( $prop.Definition.Contains("string") -or   `
			   $prop.Definition.Contains("date") ) -and  `
			 ($user.$propname).length -gt 0 ) {
			$contact.$propname = $user.$propname
		}
    }
	# Save contact
    $contact.Save()
}


######## MAIN

#### Get the data
write-host "# Get the data" -foregroundcolor yellow

## prepare

# Default headers
$dibmvheader0 = @{}
$dibmvheader0.Add("content-type", "application/x-www-form-urlencoded")


## Login/Auth
write-host "  - Login/Auth"

$body = @{}
$body.Add("ENDFORM_CHECK_VALID_BEGIN","1")
$body.Add("LOGIN[data][user_name]",$DIBUser)
$body.Add("LOGIN[data][pwd]",$DIBPass)
$body.Add("LOGIN[control][create,auth]","create,auth")
$body.Add("ENDFORM_CHECK_VALID_END","1")

$reqUrl = "$ServerURL/index.php/account/create/auth"
$aresp = Invoke-WebRequest $reqUrl -Method POST -SessionVariable dibmv -Headers $dibmvheader0 -body $body -UseBasicParsing

if ($aresp.StatusCode -eq 200) { 
	Write-Verbose "v SUCCESS"
} else {
	Write-Verbose "v ERROR"; Write-Verbose $aresp
	write-error "ERROR - Connect zu DIB-MV"
}


## Filter
write-host "  - Set Filter"

$body = @{}
$body.Add("ENDFORM_CHECK_VALID_BEGIN","1")
$body.Add("KEEP_VISIBLE_STEP","1")
$body.Add("iv_verein/list/mitglied_obj_intern[data][verein_funktion/verein_funktion]","$DIBFunction")
$body.Add("ENDFORM_CHECK_VALID_END","1")

$reqUrl = "$ServerURL/intern.php/iv_verein/modify/verein"
$fresp = Invoke-WebRequest $reqUrl -Method POST -WebSession $dibmv -Headers $dibmvheader0 -body $body -UseBasicParsing

if ($aresp.StatusCode -eq 200) { 
	Write-Verbose "v SUCCESS"
} else {
	Write-Verbose "v ERROR"; Write-Verbose $fresp
	write-error "ERROR - Filter setzen bei DIB-MV"
}


## Get Export
write-host "  - Get Export"

$reqUrl = "$ServerURL/intern.php/iv_verein/modify/verein?action=list,csv"
$eresp = Invoke-WebRequest $reqUrl -Method GET -WebSession $dibmv -Headers $dibmvheader0 -body $body -UseBasicParsing

if ($aresp.StatusCode -eq 200) { 
	Write-Verbose "v SUCCESS"
} else {
	Write-Verbose "v ERROR"; Write-Verbose $eresp
	write-error "ERROR - Export aus DIB-MV laden"
}


#### Mapping
write-host ""
write-host "# Prepare the mapping" -ForeGroundColor Yellow

## Convert response to CSV
write-host "  - Convert Export to MS CSV"

# Replacing - Linefeeds, etc. with Placeholder
$csvtmp = $eresp.content.replace("""`n""","###NEWLINE###").Replace("`n","###LF###")
# Replacing - Set temporary delimiter
$csvtmp = $csvtmp.Replace(""";""","""|""").Replace("""","")
# Replacing - Respective placeholder to CRLF
$csvtmp = $csvtmp.replace("###NEWLINE###","`r`n")

# Write temporary CSV File
$csvtmp | out-file .\dibmv-export.tmp
# Import to Object using temporary delimiter
$dibcsv = import-csv .\dibmv-export.tmp -delimiter "|"

write-host "    Converted $($dibcsv.Count) contacts"

write-host "  - Map CSV-Contacts to Outlook-Contacts"
$outlooktmp = @()
foreach ($dibc in $dibcsv) {

	$newRow = New-Object PsObject -Property @{      `
		"FileAs"				 = "$($dibc.lastname), $($dibc.firstname)"  ; `
		"LastName"               = $dibc.lastname   ; `
		"FirstName"              = $dibc.firstname  ; `
		"Title"                  = $dibc.titel      ; `
		"HomeAddressPostalCode"  = $dibc.postal     ; `
		"HomeAddressCity"        = $dibc.city       ; `
		"HomeAddressStreet"      = $dibc.street     ; `
		"HomeAddressState"		 = $dibc.state      ; `
		"Birthday"               = $dibc.geb_datum  ; `
		"Gender"                 = $dibc.gender     ; `
		"HomeTelephoneNumber"    = $dibc.phone      ; `
		"Home2TelephoneNumber"   = $dibc.phone_2    ; `
		"HomeFaxNumber"          = $dibc.fax        ; `
		"MobileTelephoneNumber"  = $dibc.mobil      ; `
		"Email1Address"          = $dibc.email      ; `
		"Email1Type"             = "SMTP"           ; `
		#"Email1DisplayName"      = $dibc.lastname + ", " + $dibc.firstname + " (" + $dibc.verein_name + ")"  ; 
		"Email1DisplayName"      = $dibc.lastname + ", " + $dibc.firstname  ; `
		"WebPage"                = $dibc.www                       ; `
		"CompanyName"            = $dibc.verein_name               ; `
		"Anniversary"            = $dibc.datum_eintritt            ; `
		"Account"                = $dibc.user_name                 ; `
		"Profession"             = $dibc.beruf      ; `
        "User1"                  = $dibc.mitglied_art              ; `
		"User2"                  = $dibc.mitglied_status_verband   ; `
		"User3"                  = $dibc.voelker                   ; `
		"User4"                  = $dibc.mitglied_comment          ; `
		"Hobby"                  = $dibc.ehrungen                  ; `
		"GovernmentIDNumber"     = $dibc.dib_user_kennung          ; `
		"OrganizationalIDNumber" = $dibc.verein_nr + $dibc.mitglied_nr.PadLeft(5, "0") ; `
		"Nickname"               = $dibc.dib_user_kennung + " / " + $dibc.verein_nr + $dibc.mitglied_nr.PadLeft(5, "0") 
		"OfficeLocation"         = $dibc.betriebsnummer            ; `
		"BusinessAddressState"   = $dibc.kreis_name ; `
		"Keywords"               = $dibc.orgname  + " / " +  $dibc.kreis_name   ; `
	    #"JobTitle"				 = $DIBFunction # FUNCTION
	}
	$outlooktmp += $newRow
}


#### Update Subfolder with contacts
write-host ""
write-host "# Update Outlook-Subfolder with contacts" -ForeGroundColor Yellow

## Connect to Outlook
write-host "  - Connect to Outlook"
$ol = New-Object -ComObject Outlook.Application

## Get subfolder with Contacts
write-host "  - Get SubFolder-Object from Outlook"
$subFolder = Get-SubMailFolder -sess $ol.Session -folderpath $FolderPath -maxdepth $MaxDepth

write-host "  - Update/Add Contact in Outlook-Folder"
foreach ($user in $outlooktmp) {

	write-host "    . $($user.Account)"
	Add-Contact -folder $subFolder -user $user 

}

#### DONE
write-host ""
write-host "# DONE" -ForeGroundColor Yellow


