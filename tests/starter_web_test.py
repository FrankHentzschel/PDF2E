"""Starter-Web-Update: Starter (VBA) und Veroeffentlichen.ps1 passen zusammen (ab Starter 1.4.0).

- UPDATE_BASIS im Starter = WebUrl in Veroeffentlichen.ini
- kein HMAC-Schlüssel mehr im Starter, kein gemeinsamer Standardkanal
- OEFFENTLICHER_SCHLUESSEL ist leer oder ein gültiger BCRYPT_RSAPUBLIC_BLOB (RSA-2048)
- Signatur-Text im Starter und im Skript gleich aufgebaut
- Durchspiel (wenn das Python-Paket cryptography da ist): Schlüsselblob wie
  SchluesselErzeugen.ps1 bauen, wie Veroeffentlichen.ps1 signieren, wie der
  Starter prüfen; veränderte Version/Größe/Prüfsumme/Produkt muss scheitern.
"""
import os
import re
import struct
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOOLS = os.path.join(ROOT, "tools", "veroeffentlichen")
vba = open(os.path.join(ROOT, "src", "starter", "modStarter.bas"), encoding="cp1252").read()
ps = open(os.path.join(TOOLS, "Veroeffentlichen.ps1"), encoding="utf-8-sig").read()
erz = open(os.path.join(TOOLS, "SchluesselErzeugen.ps1"), encoding="utf-8-sig").read()
ini = open(os.path.join(TOOLS, "Veroeffentlichen.ini"), encoding="utf-8").read()

fehler = []
basis = re.search(r'UPDATE_BASIS As String = "([^"]+)"', vba).group(1).rstrip("/")
web = re.search(r"^WebUrl=(.+)$", ini, re.M).group(1).strip().rstrip("/")
if basis != web:
    fehler.append(f"UPDATE_BASIS {basis} passt nicht zu WebUrl {web}")
for alt in ("SCHLUESSEL_HEX", "UPDATE_URL_STANDARD", "Hmac(", "HMAC_FLAG"):
    if alt in vba:
        fehler.append(f"Starter enthält noch {alt}")
if re.search(r"^Kanal=", ini, re.M):
    fehler.append("Veroeffentlichen.ini enthält noch einen gemeinsamen Kanal")
if "Schluessel.txt" in ps.replace("OeffentlicherSchluessel.txt", "") or "HMACSHA256" in ps:
    fehler.append("Veroeffentlichen.ps1 nutzt noch den HMAC-Schlüssel")


def blob_lesen(h):
    b = bytes.fromhex(h)
    magic, bits, cexp, cmod, p1, p2 = struct.unpack("<6I", b[:24])
    if magic != 0x31415352 or bits != 2048 or cmod != 256 or p1 or p2 or len(b) != 24 + cexp + cmod:
        raise ValueError("kein RSA-2048-Public-Blob")
    return int.from_bytes(b[24:24 + cexp], "big"), int.from_bytes(b[24 + cexp:], "big")


pub = re.search(r'OEFFENTLICHER_SCHLUESSEL As String = "([^"]*)"', vba).group(1)
if pub:
    try:
        blob_lesen(pub)
    except ValueError as e:
        fehler.append(f"OEFFENTLICHER_SCHLUESSEL: {e}")
if len(pub) > 900:
    fehler.append("OEFFENTLICHER_SCHLUESSEL zu lang für eine VBA-Zeile")

vba_text = 'SIGNATUR_PRAEFIX & UCase$(name) & "|" & d("Version") & "|" & d("Groesse") & "|" & LCase$(d("Sha256"))'
if vba_text not in vba or 'SIGNATUR_PRAEFIX As String = "Starter-Signatur-1|"' not in vba:
    fehler.append("Signatur-Text im Starter geändert?")
if '"Starter-Signatur-1|$($name.ToUpper())|$version|$groesse|$($sha.ToLower())"' not in ps:
    fehler.append("Signatur-Text im Skript geändert?")
for ps_text, name in ((ps, "Veroeffentlichen.ps1"), (erz, "SchluesselErzeugen.ps1")):
    if "0x31415352" not in ps_text:
        fehler.append(f"{name}: Blob-Kopf RSA1 fehlt")

try:
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.asymmetric import padding, rsa
    from cryptography.exceptions import InvalidSignature
except ImportError:
    rsa = None

if rsa:
    k = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    n = k.public_key().public_numbers()
    e = n.e.to_bytes((n.e.bit_length() + 7) // 8, "big")
    m = n.n.to_bytes(256, "big")
    blob = (struct.pack("<6I", 0x31415352, 2048, len(e), len(m), 0, 0) + e + m).hex()
    if len(blob) > 900:
        fehler.append("Blob zu lang für eine VBA-Zeile")
    exp, mod = blob_lesen(blob)
    pk = rsa.RSAPublicNumbers(exp, mod).public_key()

    def text(name, v, g, sha):
        return f"Starter-Signatur-1|{name.upper()}|{v}|{g}|{sha.lower()}".encode("ascii")

    sha = "ab" * 32
    sig = k.sign(text("TXT2E", "1.35.6", 123456, sha), padding.PKCS1v15(), hashes.SHA256())
    pk.verify(sig, text("TXT2E", "1.35.6", 123456, sha.upper()), padding.PKCS1v15(), hashes.SHA256())
    for falsch in (("TXT2E", "1.35.7", 123456, sha), ("TXT2E", "1.35.6", 123457, sha),
                   ("TXT2E", "1.35.6", 123456, "cd" * 32), ("PDF2E", "1.35.6", 123456, sha),
                   ("Start", "1.35.6", 123456, sha)):
        try:
            pk.verify(sig, text(*falsch), padding.PKCS1v15(), hashes.SHA256())
            fehler.append(f"Signatur gilt fälschlich auch für {falsch}")
        except InvalidSignature:
            pass

if fehler:
    print("FEHLER\n  " + "\n  ".join(fehler))
    sys.exit(1)
print("OK      Starter und Veroeffentlichen.ps1 passen zusammen" + ("" if rsa else " (ohne Krypto-Durchspiel)"))
