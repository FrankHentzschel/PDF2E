"""Starter-Web-Update: Starter (VBA) und Veroeffentlichen.ps1 passen zusammen.

- Kanal in UPDATE_URL_STANDARD = Kanal in Veroeffentlichen.ini
- SCHLUESSEL_HEX hat 64 Hex-Zeichen
- Signatur-Text im Starter und im Skript gleich aufgebaut ("Version|Groesse|Pruefsumme")
"""
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
vba = open(os.path.join(ROOT, "src", "starter", "modStarter.bas"), encoding="cp1252").read()
ps = open(os.path.join(ROOT, "tools", "veroeffentlichen", "Veroeffentlichen.ps1"), encoding="utf-8-sig").read()
ini = open(os.path.join(ROOT, "tools", "veroeffentlichen", "Veroeffentlichen.ini"), encoding="utf-8").read()

fehler = []
url = re.search(r'UPDATE_URL_STANDARD As String = "([^"]+)"', vba).group(1)
kanal = re.search(r"^Kanal=(.+)$", ini, re.M).group(1).strip()
web = re.search(r"^WebUrl=(.+)$", ini, re.M).group(1).strip().rstrip("/")
if url.rstrip("/") != f"{web}/{kanal}":
    fehler.append(f"UPDATE_URL_STANDARD {url} passt nicht zu WebUrl/Kanal {web}/{kanal}")
key = re.search(r'SCHLUESSEL_HEX As String = "([^"]*)"', vba).group(1)
if not re.fullmatch(r"[0-9a-f]{64}", key):
    fehler.append("SCHLUESSEL_HEX muss 64 Hex-Zeichen (klein) haben")
if 'd("Version") & "|" & d("Groesse") & "|" & LCase$(d("Pruefsumme"))' not in vba:
    fehler.append("Signatur-Text im Starter geändert?")
if '"$Version|$groesse|$pruef"' not in ps:
    fehler.append("Signatur-Text im Skript geändert?")
if fehler:
    print("FEHLER\n  " + "\n  ".join(fehler))
    sys.exit(1)
print("OK      Starter und Veroeffentlichen.ps1 passen zusammen")
