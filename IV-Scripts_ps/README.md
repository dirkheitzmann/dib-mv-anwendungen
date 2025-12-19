# Anwendungen und Skripts rund um die Mitgliederverwaltung

Die Mitgliederverwaltung DIB-MV wird vom Deutschen Imkerbund für die 
Landesverbände und Imkervereine bereitgestellt.

## DIB-MV nach Outlook (Powershell)

Diese Windows-Powershell Scripts helfen die Kontaktdaten der Mitglieder nach
Outlook zu übertragen.

Beim Export der Daten werden die "normalen" Aufrufe der Webseite nachvollzogen.
Die API der DIB-MV wird nicht verwendet,


WICHTIG:
	Generelll übernimmt jeder, der Daten exportiert und selbst verwaltet oder 
	ablegt, auch die Verantwortung für den Schutz (Datenschutz).


## Anwendung

### 1. Welche Kontakt-Ordner habe ich in Outlook ?

Hierfür gibt es das Skript "dibmv_list-outlook-folders.ps1".
Wichtig: Zuerst bitte Outlook starten.

Also, Microsoft Outlook starten und ggfs. einen neuen Kontakt Ordner anlegen.

Nach dem Öffnen einer Powershell und dem Wechsel in den entsprechenden Skript-
Ordner danach dann, kann das Skript wie folgt aufgerufen werden.
    
	.\PS> .\dibmv_list-outlook-folders.ps1
	
Das Skript verbindet sich zum Outlook und listet alle Kontakt-Ordner auf.

        - Connect to Outlook
        - List SubFolder-Object from Outlook
           ...
           dirk.heitzmann@...\Kontakte_IV-Langenselbold
           ...

### 2. Import der Kontakte nach Outlook

Das Skript .\dibmv_import-to-outlook-folder.ps1 exportiert im ersten Schritt 
die Daten aus der DIB-MV. 
Ohne Angabe eines Filters mit "-DIBFunction" werden nur Mitglieder mit einer
Funktion im Verein exportiert. Mit "-DIBFunction \*" werden alle Mitglieder
exportiert.

Die exportierten Kontakte werden dann in den angegebenen Kontakte-Unterordner 
in Outlook importiert.

Also, Microsoft Outlook starten und in einer Powershell das Skript wie folgt 
aufrufen:

    .\PS> .\dibmv_import-to-outlook-folder.ps1  `
			-ServerURL "https://hessen.meinverband.online"  `
			-DIBUser [USER] -DIBPass [PASSWORD]  `
			-FolderPath "[Kontakt-Pfad aus Schritt 1]"  `
			-DIBFunction "*"

Nun sollten die Kontakte nach und nach verarbeitet werden.

## Releases

### 1.1

