<#
.SYNOPSIS
  Veröffentlicht eine Programmversion (PDF2E, XL2E, TXT2E) oder den Starter
  auf dem Webspace (FTPS), unterschrieben mit Deinem privaten Schlüssel.
  Die Starter ab 1.4.0 des betreffenden Kunden holen sie beim nächsten Start.

.DESCRIPTION
  Jeder Kunde hat einen eigenen Kanal (Ordner mit Zufallsnamen auf dem Webspace).
  Die Kanäle stehen mit Klarnamen in Kanaele.txt (nur auf Deinem PC):
      Gessner=k-7m2x9q4w8v3n5b6c
      Krug=k-...
  Neuen Kunden anlegen (erzeugt den Kanalnamen, zeigt den Eintrag für den Starter):
       .\Veroeffentlichen.ps1 -NeuerKunde Gessner

  Neue Version:
    1. In der Master-Mappe Alt+F8 > VersionsdateiSchreiben (Programm) bzw.
       StarterVersionsdateiSchreiben (Starter). Das speichert die Mappe und
       schreibt <Produkt>.version.txt daneben.
    2. .\Veroeffentlichen.ps1 -Produkt TXT2E -Ordner C:\Work\TXT2E\Master -Kunde Gessner
       Mehrere Kunden: -Kunde Gessner,Krug   Alle Kunden aus Kanaele.txt: -Kunde alle
  Rückschritt / andere schon veröffentlichte Version vorgeben:
       .\Veroeffentlichen.ps1 -Produkt TXT2E -Version 1.35.6 -Kunde Gessner
  Nur anzeigen, was im Web gilt:
       .\Veroeffentlichen.ps1 -Produkt TXT2E -Kunde Gessner -Anzeigen
  Statt -Kunde geht auch -Kanal <Kanalname> (z. B. für den Testkanal).

  Ablauf je Kanal: zuerst <Produkt>_<Version>.bin, danach <Produkt>.version.txt
  hochladen (so sieht kein Starter eine Versionsdatei, deren Mappe fehlt), dann
  über HTTPS nachladen und vergleichen. Jede veröffentlichte Versionsdatei wird
  unter Archiv\<Kanal>\ aufbewahrt; daraus kommt sie beim Rückschritt.

  Dateien neben diesem Skript:
    Veroeffentlichen.ini         Einstellungen (FtpHost, FtpBenutzer, FtpPfad, WebUrl)
    Kanaele.txt                  Kunde=Kanal, je Zeile
    PrivaterSchluessel.dat       von SchluesselErzeugen.ps1, mit Kennwort verschlüsselt.
                                 NIE weitergeben, nicht ins Repo, nicht in ein ZIP.
    OeffentlicherSchluessel.txt  zur Kontrolle (muss zum Starter passen)
    ftp.cred.xml                 FTP-Kennwort, beim ersten Lauf abgefragt (nur für diesen
                                 Windows-Benutzer lesbar, Windows-Datenschutz/DPAPI)
#>
[CmdletBinding()]
param(
    [ValidateSet('PDF2E', 'XL2E', 'TXT2E', 'Start')][string]$Produkt,
    [string]$Ordner = (Get-Location).Path,
    [string]$Mappe,
    [string]$Version,
    [string[]]$Kunde,
    [string]$Kanal,
    [string]$NeuerKunde,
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

function Sha256Hex([byte[]]$daten) {
    $h = [System.Security.Cryptography.SHA256]::Create()
    try { return Hex($h.ComputeHash($daten)) } finally { $h.Dispose() }
}

function Klartext([Security.SecureString]$s) {
    $p = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($s)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($p) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($p) }
}

# Privaten Schlüssel aus PrivaterSchluessel.dat laden (Kennwort wird abgefragt)
function Privater-Schluessel([string]$pfad) {
    if (-not (Test-Path $pfad)) { throw "Privater Schlüssel fehlt: $pfad`nEinmalig SchluesselErzeugen.ps1 ausführen bzw. die Sicherung (USB-Stick/Passwort-Manager) hierher kopieren." }
    $z = (Get-Content $pfad) | Where-Object { $_.Trim() -ne '' }
    if ($z[0].Trim() -ne 'PDF2E-SCHLUESSELDATEI-1') { throw "$pfad ist keine Schlüsseldatei von SchluesselErzeugen.ps1." }
    $salz = [Convert]::FromBase64String($z[1]); $iv = [Convert]::FromBase64String($z[2]); $geheim = [Convert]::FromBase64String($z[3])
    $kennwort = Klartext (Read-Host 'Kennwort des privaten Schlüssels' -AsSecureString)
    $kdf = New-Object Security.Cryptography.Rfc2898DeriveBytes($kennwort, $salz, 200000)
    $aes = [Security.Cryptography.Aes]::Create()
    $aes.Key = $kdf.GetBytes(32); $aes.IV = $iv
    try { $klar = $aes.CreateDecryptor().TransformFinalBlock($geheim, 0, $geheim.Length) }
    catch { throw 'Kennwort falsch (oder Schlüsseldatei beschädigt).' }
    $t = [Text.Encoding]::UTF8.GetString($klar)
    if (-not $t.StartsWith('PDF2E-PRIVATER-SCHLUESSEL-1')) { throw 'Kennwort falsch (oder Schlüsseldatei beschädigt).' }
    $d = Lies-KeyValue $t
    $p = New-Object System.Security.Cryptography.RSAParameters
    foreach ($k in 'Modulus', 'Exponent', 'D', 'P', 'Q', 'DP', 'DQ', 'InverseQ') { $p.$k = [Convert]::FromBase64String($d[$k]) }
    $rsa = New-Object System.Security.Cryptography.RSACng
    $rsa.ImportParameters($p)
    return $rsa
}

# Öffentlicher Schlüssel als BCRYPT_RSAPUBLIC_BLOB (Hex), wie im Starter
function Oeffentlich-Hex($rsa) {
    $p = $rsa.ExportParameters($false)
    $blob = New-Object System.Collections.Generic.List[byte]
    foreach ($z in 0x31415352, ($p.Modulus.Length * 8), $p.Exponent.Length, $p.Modulus.Length, 0, 0) { $blob.AddRange([BitConverter]::GetBytes([int]$z)) }
    $blob.AddRange($p.Exponent); $blob.AddRange($p.Modulus)
    return Hex($blob.ToArray())
}

# Text, über den signiert wird; muss zu SignaturOk im Starter passen
function Signatur-Text([string]$name, [string]$version, [long]$groesse, [string]$sha) {
    return "Starter-Signatur-1|$($name.ToUpper())|$version|$groesse|$($sha.ToLower())"
}

function Signieren($rsa, [string]$text) {
    $b = [Text.Encoding]::ASCII.GetBytes($text)
    $sig = $rsa.SignData($b, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    if (-not $rsa.VerifyData($b, $sig, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)) { throw 'Selbstkontrolle der Signatur fehlgeschlagen.' }
    return Hex($sig)
}

function Signatur-Pruefen($rsa, [hashtable]$vd, [string]$name) {
    $b = [Text.Encoding]::ASCII.GetBytes((Signatur-Text $name $vd.Version ([long]$vd.Groesse) $vd.Sha256))
    $s = $vd.Signatur
    if (-not $s -or $s.Length % 2) { return $false }
    $sig = [byte[]]::new($s.Length / 2)
    for ($i = 0; $i -lt $sig.Length; $i++) { $sig[$i] = [Convert]::ToByte($s.Substring($i * 2, 2), 16) }
    return $rsa.VerifyData($b, $sig, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
}

function Neuer-Kanalname {
    $zeichen = 'abcdefghijkmnpqrstuvwxyz23456789'
    $b = [byte[]]::new(16)
    [Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($b)
    return 'k-' + (($b | ForEach-Object { $zeichen[$_ % $zeichen.Length] }) -join '')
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
    try {
        $antwort = $r.GetResponse()
        $antwort.Close()
    } catch [System.Net.WebException] {
        $st = $_.Exception.Response
        if ($st -and [int]$st.StatusCode -eq 530) {
            Remove-Item $credPfad -ErrorAction SilentlyContinue
            throw "FTP-Anmeldung abgelehnt (530). Benutzer '$($ini.FtpBenutzer)' oder Kennwort falsch. Das gespeicherte Kennwort wurde gelöscht, beim nächsten Lauf wird es neu abgefragt."
        }
        throw
    }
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
foreach ($k in 'FtpHost', 'FtpBenutzer', 'WebUrl') {
    if (-not $ini[$k]) { throw "In $iniPfad fehlt '$k='." }
}
if (-not $ini.FtpPfad) { $ini.FtpPfad = '/' }
$kanalPfad = Join-Path $basis 'Kanaele.txt'
$kanaele = [ordered]@{}
if (Test-Path $kanalPfad) { (Lies-KeyValue (Get-Content $kanalPfad -Raw)).GetEnumerator() | Sort-Object Name | ForEach-Object { $kanaele[$_.Name] = $_.Value } }

# --- Neuer Kunde -------------------------------------------------------------------
if ($NeuerKunde) {
    if ($kanaele.Keys | Where-Object { $_ -eq $NeuerKunde }) { throw "Kunde '$NeuerKunde' steht schon in Kanaele.txt (Kanal $($kanaele[$NeuerKunde]))." }
    if ($NeuerKunde -notmatch '^[\w\-]+$') { throw 'Kundenname bitte nur mit Buchstaben, Ziffern, - und _.' }
    $k = Neuer-Kanalname
    Add-Content -Path $kanalPfad -Value "$NeuerKunde=$k" -Encoding UTF8
    Write-Host "Kunde $NeuerKunde angelegt, Kanal $k (in Kanaele.txt)." -ForegroundColor Green
    Write-Host "Im Starter des Kunden bei 'Update-URL' eintragen:  $k"
    Write-Host 'Bevor dort etwas ankommt, die Programmversion und den Starter in diesen Kanal veröffentlichen.'
    return
}

if (-not $Produkt) { throw 'Bitte -Produkt angeben (PDF2E, XL2E, TXT2E oder Start).' }
$ziele = @()
if ($Kanal) { $ziele += [pscustomobject]@{ Kunde = $Kanal; Kanal = $Kanal } }
foreach ($kd in $Kunde) {
    if ($kd -eq 'alle') {
        if ($kanaele.Count -eq 0) { throw "Kanaele.txt ist leer oder fehlt ($kanalPfad)." }
        foreach ($e in $kanaele.GetEnumerator()) { $ziele += [pscustomobject]@{ Kunde = $e.Name; Kanal = $e.Value } }
    } elseif ($kanaele.Contains($kd)) {
        $ziele += [pscustomobject]@{ Kunde = $kd; Kanal = $kanaele[$kd] }
    } else {
        throw "Kunde '$kd' steht nicht in Kanaele.txt. Bekannt: $($kanaele.Keys -join ', '). Neu anlegen mit -NeuerKunde $kd."
    }
}
if ($ziele.Count -eq 0) { throw 'Bitte -Kunde <Name> (oder -Kunde alle) angeben, oder -Kanal <Kanalname>.' }
$ziele = $ziele | Sort-Object Kanal -Unique

# --- Nur anzeigen ---------------------------------------------------------------
if ($Anzeigen) {
    foreach ($z in $ziele) {
        $webOrdner = ($ini.WebUrl.TrimEnd('/') + '/' + $z.Kanal)
        Write-Host "$($z.Kunde): $webOrdner/$Produkt.version.txt" -ForegroundColor Cyan
        try { Write-Host ([Text.Encoding]::UTF8.GetString((Web-Laden "$webOrdner/$Produkt.version.txt"))) } catch { Write-Host "  nicht abrufbar: $($_.Exception.Message)" }
        $archiv = Join-Path (Join-Path $basis 'Archiv') $z.Kanal
        if (Test-Path $archiv) {
            Write-Host '  Archivierte Versionen:'
            Get-ChildItem $archiv -Filter "$($Produkt)_*.version.txt" | Sort-Object Name | ForEach-Object { '    ' + $_.Name }
        }
    }
    return
}

# --- Schlüssel und Mappe -----------------------------------------------------------
$rsa = Privater-Schluessel (Join-Path $basis 'PrivaterSchluessel.dat')
$pubPfad = Join-Path $basis 'OeffentlicherSchluessel.txt'
if (Test-Path $pubPfad) {
    if ((Get-Content $pubPfad -Raw).Trim() -ne (Oeffentlich-Hex $rsa)) { throw "PrivaterSchluessel.dat passt nicht zu OeffentlicherSchluessel.txt. Falsche Sicherung kopiert?" }
}

$neu = $null
if (-not $Version) {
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
    $sha = Sha256Hex $bytes
    $groesse = $bytes.Length
    $signatur = Signieren $rsa (Signatur-Text $Produkt $Version $groesse $sha)
    $binName = "$($Produkt)_$Version.bin"
    $neu = "# veroeffentlicht $(Get-Date -Format 'yyyy-MM-dd HH:mm') von $env:USERNAME`r`n" +
           "Version=$Version`r`nDatei=$binName`r`nGroesse=$groesse`r`nSha256=$sha`r`nSignatur=$signatur`r`n"
}

# --- FTP-Kennwort ---------------------------------------------------------------
$credPfad = Join-Path $basis 'ftp.cred.xml'
if (Test-Path $credPfad) {
    $cred = Import-Clixml $credPfad
} else {
    $kw = Read-Host "FTP-Kennwort für $($ini.FtpBenutzer) (wird für diesen Windows-Benutzer verschlüsselt gespeichert)" -AsSecureString
    $cred = New-Object System.Management.Automation.PSCredential($ini.FtpBenutzer, $kw)
    $cred | Export-Clixml $credPfad
}

# --- Je Kanal hochladen und prüfen ---------------------------------------------------
foreach ($z in $ziele) {
    $ftpOrdner = ($ini.FtpPfad.TrimEnd('/') + '/' + $z.Kanal)
    $webOrdner = ($ini.WebUrl.TrimEnd('/') + '/' + $z.Kanal)
    $archiv = Join-Path (Join-Path $basis 'Archiv') $z.Kanal
    New-Item -ItemType Directory -Force -Path $archiv | Out-Null
    $archivDatei = Join-Path $archiv "$($Produkt)_$Version.version.txt"
    Write-Host ''
    Write-Host "== $($z.Kunde) ($($z.Kanal)) ==" -ForegroundColor Cyan

    if ($neu) {
        $versionsText = $neu
        $soll = Lies-KeyValue $versionsText
        if (Test-Path $archivDatei) {
            $alt = Lies-KeyValue (Get-Content $archivDatei -Raw)
            if ($alt.Sha256 -and $alt.Sha256 -ne $soll.Sha256) {
                $a = Read-Host "Version $Version wurde für $($z.Kunde) schon mit anderem Inhalt veröffentlicht. Trotzdem überschreiben? (j/n)"
                if ($a -ne 'j') { Write-Host 'Übersprungen.'; continue }
            }
        }
        Write-Host "Lade $($soll.Datei) hoch ($([math]::Round($bytes.Length / 1KB)) KB) ..."
        Ftp-OrdnerAnlegen $ftpOrdner
        Ftp-Hochladen "$ftpOrdner/$($soll.Datei)" $bytes
        [IO.File]::WriteAllText($archivDatei, $versionsText, [Text.Encoding]::UTF8)
    } else {
        # Rückschritt: archivierte Versionsdatei erneut vorgeben
        if (-not (Test-Path $archivDatei)) { Write-Host "Version $Version von $Produkt wurde für $($z.Kunde) nicht veröffentlicht (fehlt: $archivDatei). Übersprungen." -ForegroundColor Yellow; continue }
        $versionsText = Get-Content $archivDatei -Raw
        $soll = Lies-KeyValue $versionsText
        if (-not $soll.Sha256) { Write-Host "Die archivierte Version $Version stammt aus der Zeit vor Starter 1.4.0 (ohne Signatur). Bitte neu veröffentlichen. Übersprungen." -ForegroundColor Yellow; continue }
        if (-not (Signatur-Pruefen $rsa $soll $Produkt)) { throw "Die archivierte Versionsdatei $archivDatei ist nicht mit Deinem Schlüssel unterschrieben." }
        Write-Host "Prüfe $webOrdner/$($soll.Datei) ..."
        if ((Sha256Hex (Web-Laden "$webOrdner/$($soll.Datei)")) -ne $soll.Sha256) { throw "$($soll.Datei) im Web passt nicht zur archivierten Prüfsumme. Bitte die Version neu veröffentlichen." }
    }

    Write-Host "Setze $Produkt.version.txt auf Version $Version ..."
    Ftp-Hochladen "$ftpOrdner/$Produkt.version.txt" ([Text.Encoding]::UTF8.GetBytes($versionsText))

    $web = Lies-KeyValue ([Text.Encoding]::UTF8.GetString((Web-Laden "$webOrdner/$Produkt.version.txt")).TrimStart([char]0xFEFF))
    if ($web.Version -ne $soll.Version -or $web.Sha256 -ne $soll.Sha256 -or -not (Signatur-Pruefen $rsa $web $Produkt)) {
        throw "Kontrolle fehlgeschlagen: Im Web steht Version '$($web.Version)'. Evtl. Zwischenspeicher des Webservers, in einer Minute mit -Anzeigen prüfen."
    }
    if ((Sha256Hex (Web-Laden "$webOrdner/$($soll.Datei)")) -ne $soll.Sha256) { throw "Kontrolle fehlgeschlagen: $($soll.Datei) im Web hat eine andere Prüfsumme." }
    Write-Host "Fertig: $Produkt $Version gilt ab dem nächsten Start für $($z.Kunde)." -ForegroundColor Green
}
