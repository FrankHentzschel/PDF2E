<#
.SYNOPSIS
  Veröffentlicht eine Programmversion (PDF2E, XL2E, TXT2E) oder den Starter
  auf dem Webspace (FTPS). Die Starter ab 1.3.0 holen sie beim nächsten Start.

.DESCRIPTION
  Neue Version:
    1. In der Master-Mappe Alt+F8 > VersionsdateiSchreiben (Programm) bzw.
       StarterVersionsdateiSchreiben (Starter). Das speichert die Mappe und
       schreibt <Produkt>.version.txt daneben.
    2. .\Veroeffentlichen.ps1 -Produkt PDF2E -Ordner C:\Work\PDF2E\Master
  Rückschritt / andere schon veröffentlichte Version vorgeben:
       .\Veroeffentlichen.ps1 -Produkt PDF2E -Version 1.38.0
  Nur anzeigen, was im Web gilt:
       .\Veroeffentlichen.ps1 -Produkt PDF2E -Anzeigen

  Ablauf: Prüfsumme (HMAC-SHA256 mit Schluessel.txt) berechnen, zuerst
  <Produkt>_<Version>.bin, danach <Produkt>.version.txt hochladen (so sieht
  kein Starter eine Versionsdatei, deren Mappe fehlt), dann über HTTPS
  nachladen und vergleichen. Jede veröffentlichte Versionsdatei wird unter
  Archiv\<Kanal>\ aufbewahrt; daraus kommt sie beim Rückschritt.

  Dateien neben diesem Skript:
    Veroeffentlichen.ini  Einstellungen (FtpHost, FtpBenutzer, FtpPfad, WebUrl, Kanal)
    Schluessel.txt        geheimer Schlüssel (64 Hex-Zeichen, wie im Starter). Nie weitergeben!
    ftp.cred.xml          FTP-Kennwort, beim ersten Lauf abgefragt (nur für diesen
                          Windows-Benutzer lesbar, Windows-Datenschutz/DPAPI)
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][ValidateSet('PDF2E', 'XL2E', 'TXT2E', 'Start')][string]$Produkt,
    [string]$Ordner = (Get-Location).Path,
    [string]$Mappe,
    [string]$Version,
    [string]$Kanal,
    [switch]$Anzeigen
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Lies-KeyValue([string]$text) {
    $d = @{}
    foreach ($z in ($text -split "`r?`n")) {
        $z = $z.Trim()
        if ($z -eq '' -or $z.StartsWith('#') -or $z.StartsWith(';')) { continue }
        $p = $z.IndexOf('=')
        if ($p -gt 0) { $d[$z.Substring(0, $p).Trim()] = $z.Substring($p + 1).Trim() }
    }
    return $d
}

function Hex([byte[]]$b) { return (($b | ForEach-Object { $_.ToString('x2') }) -join '') }

function Hmac([byte[]]$schluessel, [byte[]]$daten) {
    $h = New-Object System.Security.Cryptography.HMACSHA256 (, $schluessel)
    try { return Hex($h.ComputeHash($daten)) } finally { $h.Dispose() }
}

function Ftp-Anfrage([string]$pfad, [string]$methode) {
    $uri = "ftp://$($ini.FtpHost)$pfad"
    $r = [System.Net.FtpWebRequest]::Create($uri)
    $r.Method = $methode
    $r.Credentials = $cred.GetNetworkCredential()
    $r.EnableSsl = $true          # explizites FTPS (AUTH TLS)
    $r.UsePassive = $true
    $r.UseBinary = $true
    $r.KeepAlive = $false
    return $r
}

function Ftp-Hochladen([string]$pfad, [byte[]]$daten) {
    $r = Ftp-Anfrage $pfad ([System.Net.WebRequestMethods+Ftp]::UploadFile)
    $r.ContentLength = $daten.Length
    $s = $r.GetRequestStream()
    try { $s.Write($daten, 0, $daten.Length) } finally { $s.Close() }
    $antwort = $r.GetResponse()
    $antwort.Close()
}

function Ftp-OrdnerAnlegen([string]$pfad) {
    try {
        $r = Ftp-Anfrage $pfad ([System.Net.WebRequestMethods+Ftp]::MakeDirectory)
        $r.GetResponse().Close()
    } catch { }   # existiert schon
}

function Web-Laden([string]$url) {
    $u = "$url" + '?z=' + (Get-Date -Format 'yyyyMMddHHmmss')
    $wc = New-Object System.Net.WebClient
    $wc.Headers.Add('Cache-Control', 'no-cache')
    try { return $wc.DownloadData($u) } finally { $wc.Dispose() }
}

# --- Einstellungen ------------------------------------------------------------
$basis = $PSScriptRoot
$iniPfad = Join-Path $basis 'Veroeffentlichen.ini'
if (-not (Test-Path $iniPfad)) { throw "Einstellungsdatei fehlt: $iniPfad" }
$ini = Lies-KeyValue (Get-Content $iniPfad -Raw)
foreach ($k in 'FtpHost', 'FtpBenutzer', 'WebUrl', 'Kanal') {
    if (-not $ini[$k]) { throw "In $iniPfad fehlt '$k='." }
}
if (-not $ini.FtpPfad) { $ini.FtpPfad = '/' }
if ($Kanal) { $ini.Kanal = $Kanal }
$ftpOrdner = ($ini.FtpPfad.TrimEnd('/') + '/' + $ini.Kanal)
$webOrdner = ($ini.WebUrl.TrimEnd('/') + '/' + $ini.Kanal)

$schluesselPfad = Join-Path $basis 'Schluessel.txt'
if (-not (Test-Path $schluesselPfad)) { throw "Schlüsseldatei fehlt: $schluesselPfad" }
$schluesselHex = (Get-Content $schluesselPfad -Raw).Trim()
if ($schluesselHex -notmatch '^[0-9a-fA-F]{64}$') { throw 'Schluessel.txt muss genau 64 Hex-Zeichen enthalten.' }
$schluessel = [byte[]]::new(32)
for ($i = 0; $i -lt 32; $i++) { $schluessel[$i] = [Convert]::ToByte($schluesselHex.Substring($i * 2, 2), 16) }

$archiv = Join-Path (Join-Path $basis 'Archiv') $ini.Kanal
New-Item -ItemType Directory -Force -Path $archiv | Out-Null

# --- Nur anzeigen ---------------------------------------------------------------
if ($Anzeigen) {
    $t = [Text.Encoding]::ASCII.GetString((Web-Laden "$webOrdner/$Produkt.version.txt"))
    Write-Host "Im Web gilt ($webOrdner/$Produkt.version.txt):" -ForegroundColor Cyan
    Write-Host $t
    Write-Host 'Archivierte Versionen:' -ForegroundColor Cyan
    Get-ChildItem $archiv -Filter "$($Produkt)_*.version.txt" | Sort-Object Name | ForEach-Object { '  ' + $_.Name }
    return
}

# --- FTP-Kennwort ---------------------------------------------------------------
$credPfad = Join-Path $basis 'ftp.cred.xml'
if (Test-Path $credPfad) {
    $cred = Import-Clixml $credPfad
} else {
    $cred = Get-Credential -UserName $ini.FtpBenutzer -Message 'FTP-Kennwort für den Webspace (wird für diesen Windows-Benutzer verschlüsselt gespeichert)'
    if (-not $cred) { throw 'Abgebrochen.' }
    $cred | Export-Clixml $credPfad
}

$binName = $null
if ($Version) {
    # --- Rückschritt: archivierte Versionsdatei erneut vorgeben -----------------
    $archivDatei = Join-Path $archiv "$($Produkt)_$Version.version.txt"
    if (-not (Test-Path $archivDatei)) { throw "Version $Version von $Produkt wurde in diesem Kanal nicht veröffentlicht (fehlt: $archivDatei)." }
    $versionsText = Get-Content $archivDatei -Raw
    $vd = Lies-KeyValue $versionsText
    $binName = $vd.Datei
    Write-Host "Prüfe $webOrdner/$binName ..."
    $bytes = Web-Laden "$webOrdner/$binName"
    if ((Hmac $schluessel $bytes) -ne $vd.Pruefsumme) { throw "$binName im Web passt nicht zur archivierten Prüfsumme. Bitte die Version neu veröffentlichen." }
} else {
    # --- Neue Version ------------------------------------------------------------
    $quellVd = Join-Path $Ordner "$Produkt.version.txt"
    if (-not (Test-Path $quellVd)) { throw "Versionsdatei fehlt: $quellVd`nIn der Master-Mappe zuerst Alt+F8 > VersionsdateiSchreiben ausführen." }
    $q = Lies-KeyValue (Get-Content $quellVd -Raw)
    $Version = $q.Version
    if (-not $Version) { throw "In $quellVd fehlt Version=." }
    if (-not $Mappe) { $Mappe = Join-Path $Ordner $q.Datei }
    if (-not (Test-Path $Mappe)) { throw "Mappe fehlt: $Mappe" }
    $bytes = [IO.File]::ReadAllBytes($Mappe)
    if ($q.Groesse -and [long]$q.Groesse -ne $bytes.Length) {
        throw "Die Mappe wurde nach dem Schreiben der Versionsdatei noch einmal gespeichert (Größe $($bytes.Length) statt $($q.Groesse)). Bitte das Makro erneut ausführen."
    }
    $pruef = Hmac $schluessel $bytes
    $groesse = $bytes.Length
    $signatur = Hmac $schluessel ([Text.Encoding]::ASCII.GetBytes("$Version|$groesse|$pruef"))
    $binName = "$($Produkt)_$Version.bin"
    $versionsText = "# veroeffentlicht $(Get-Date -Format 'yyyy-MM-dd HH:mm') von $env:USERNAME`r`n" +
                    "Version=$Version`r`nDatei=$binName`r`nGroesse=$groesse`r`nPruefsumme=$pruef`r`nSignatur=$signatur`r`n"

    $archivDatei = Join-Path $archiv "$($Produkt)_$Version.version.txt"
    if (Test-Path $archivDatei) {
        $alt = Lies-KeyValue (Get-Content $archivDatei -Raw)
        if ($alt.Pruefsumme -ne $pruef) {
            $a = Read-Host "Version $Version wurde schon mit anderem Inhalt veröffentlicht. Trotzdem überschreiben? (j/n)"
            if ($a -ne 'j') { throw 'Abgebrochen. Bitte eine neue Versionsnummer vergeben.' }
        }
    }

    Write-Host "Lade $binName hoch ($([math]::Round($groesse / 1KB)) KB) ..."
    Ftp-OrdnerAnlegen $ftpOrdner
    Ftp-Hochladen "$ftpOrdner/$binName" $bytes
    [IO.File]::WriteAllText($archivDatei, $versionsText, [Text.Encoding]::UTF8)
}

# --- Versionsdatei hochladen und prüfen ------------------------------------------
Write-Host "Setze $Produkt.version.txt auf Version $Version ..."
$vdBytes = [Text.Encoding]::UTF8.GetBytes($versionsText)
Ftp-Hochladen "$ftpOrdner/$Produkt.version.txt" $vdBytes

$webText = [Text.Encoding]::UTF8.GetString((Web-Laden "$webOrdner/$Produkt.version.txt")).TrimStart([char]0xFEFF)
$web = Lies-KeyValue $webText
$soll = Lies-KeyValue $versionsText
if ($web.Version -ne $soll.Version -or $web.Pruefsumme -ne $soll.Pruefsumme) {
    throw "Kontrolle fehlgeschlagen: Im Web steht Version '$($web.Version)'. Evtl. Zwischenspeicher des Webservers, in einer Minute mit -Anzeigen prüfen."
}
$webBytes = Web-Laden "$webOrdner/$binName"
if ((Hmac $schluessel $webBytes) -ne $soll.Pruefsumme) { throw "Kontrolle fehlgeschlagen: $binName im Web hat eine andere Prüfsumme." }

Write-Host "Fertig: $Produkt $Version gilt ab dem nächsten Start für alle Starter im Kanal $($ini.Kanal)." -ForegroundColor Green
