<#
.SYNOPSIS
  Erzeugt EINMALIG das Schlüsselpaar für das Internet-Update (ab Starter 1.4.0).

.DESCRIPTION
  - PrivaterSchluessel.dat  privater Schlüssel, mit Deinem Kennwort verschlüsselt
                            (AES-256, Schlüssel aus dem Kennwort per PBKDF2).
                            Nur damit lassen sich Versionen unterschreiben.
                            NIE ins Repo, in ein ZIP, auf den Webspace oder per Mail.
  - OeffentlicherSchluessel.txt  öffentlicher Schlüssel als Hex-Text. Darf jeder
                            sehen. Gehört in den Starter-Code (Konstante
                            OEFFENTLICHER_SCHLUESSEL in modStarter.bas).

  Sicherung gegen Verlust (wichtig):
    PrivaterSchluessel.dat auf einen USB-Stick UND in Deinen Passwort-Manager
    (als Dateianhang) kopieren, das Kennwort in den Passwort-Manager.
    Geht beides verloren, braucht es ein neues Schlüsselpaar und einen neuen
    Starter auf jedem Platz (von Hand bzw. über den Update-Ordner).

  Aufruf:  .\SchluesselErzeugen.ps1
#>
[CmdletBinding()]
param([switch]$Ueberschreiben)

$ErrorActionPreference = 'Stop'
$basis = $PSScriptRoot
$privPfad = Join-Path $basis 'PrivaterSchluessel.dat'
$pubPfad = Join-Path $basis 'OeffentlicherSchluessel.txt'

if ((Test-Path $privPfad) -and -not $Ueberschreiben) {
    throw "Es gibt schon einen privaten Schlüssel ($privPfad). Ein neuer macht alle bisherigen Starter für das Internet-Update unbrauchbar. Nur mit -Ueberschreiben, und dann den neuen öffentlichen Schlüssel in jeden Starter bringen."
}

function Klartext([Security.SecureString]$s) {
    $p = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($s)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($p) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($p) }
}

$k1 = Klartext (Read-Host 'Kennwort für den privaten Schlüssel (mind. 12 Zeichen)' -AsSecureString)
$k2 = Klartext (Read-Host 'Kennwort wiederholen' -AsSecureString)
if ($k1 -ne $k2) { throw 'Die Kennwörter stimmen nicht überein.' }
if ($k1.Length -lt 12) { throw 'Das Kennwort muss mindestens 12 Zeichen haben.' }

$rsa = New-Object System.Security.Cryptography.RSACng 2048
$p = $rsa.ExportParameters($true)

# Privater Schlüssel: Parameter als Text, verschlüsselt mit AES-256 (PBKDF2, 200000 Runden)
$text = "PDF2E-PRIVATER-SCHLUESSEL-1`n" +
        "Modulus=$([Convert]::ToBase64String($p.Modulus))`n" +
        "Exponent=$([Convert]::ToBase64String($p.Exponent))`n" +
        "D=$([Convert]::ToBase64String($p.D))`n" +
        "P=$([Convert]::ToBase64String($p.P))`n" +
        "Q=$([Convert]::ToBase64String($p.Q))`n" +
        "DP=$([Convert]::ToBase64String($p.DP))`n" +
        "DQ=$([Convert]::ToBase64String($p.DQ))`n" +
        "InverseQ=$([Convert]::ToBase64String($p.InverseQ))`n"
$salz = New-Object byte[] 16
$iv = New-Object byte[] 16
$zufall = [Security.Cryptography.RandomNumberGenerator]::Create()
$zufall.GetBytes($salz); $zufall.GetBytes($iv)
$kdf = New-Object Security.Cryptography.Rfc2898DeriveBytes($k1, $salz, 200000)
$aes = [Security.Cryptography.Aes]::Create()
$aes.Key = $kdf.GetBytes(32); $aes.IV = $iv
$klar = [Text.Encoding]::UTF8.GetBytes($text)
$geheim = $aes.CreateEncryptor().TransformFinalBlock($klar, 0, $klar.Length)
$datei = "PDF2E-SCHLUESSELDATEI-1`r`n" + [Convert]::ToBase64String($salz) + "`r`n" + [Convert]::ToBase64String($iv) + "`r`n" + [Convert]::ToBase64String($geheim) + "`r`n"
[IO.File]::WriteAllText($privPfad, $datei, [Text.Encoding]::ASCII)

# Öffentlicher Schlüssel als BCRYPT_RSAPUBLIC_BLOB (für BCryptImportKeyPair im Starter):
# Magic "RSA1", Bitlänge, Länge Exponent, Länge Modulus, 0, 0 (je 4 Byte, Little Endian), dann Exponent, Modulus
$blob = New-Object System.Collections.Generic.List[byte]
foreach ($z in 0x31415352, 2048, $p.Exponent.Length, $p.Modulus.Length, 0, 0) { $blob.AddRange([BitConverter]::GetBytes([int]$z)) }
$blob.AddRange($p.Exponent); $blob.AddRange($p.Modulus)
$hex = (($blob.ToArray() | ForEach-Object { $_.ToString('x2') }) -join '')
[IO.File]::WriteAllText($pubPfad, $hex + "`r`n", [Text.Encoding]::ASCII)

Write-Host ''
Write-Host "Fertig." -ForegroundColor Green
Write-Host "Privater Schlüssel:    $privPfad"
Write-Host "Öffentlicher Schlüssel: $pubPfad"
Write-Host ''
Write-Host 'Jetzt:' -ForegroundColor Cyan
Write-Host '  1. PrivaterSchluessel.dat auf USB-Stick und in den Passwort-Manager kopieren, Kennwort in den Passwort-Manager.'
Write-Host '  2. Den Inhalt von OeffentlicherSchluessel.txt an Claude schicken (er ist nicht geheim),'
Write-Host '     damit er in den Starter-Code kommt. Zum Sofort-Test in modStarter.bas eintragen:'
Write-Host "     Private Const OEFFENTLICHER_SCHLUESSEL As String = `"$hex`""
