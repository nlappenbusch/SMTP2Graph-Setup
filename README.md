# SMTP2Graph Setup-Pack

Wiederverwendbare Skripte und Anleitung um SMTP2Graph (https://www.smtp2graph.com) bei einem M365-Kunden zu installieren als Replacement fuer klassisches SMTP-Relay via Exchange Online.

**Anwendungsfall:** Legacy-Apps die nur Plain-SMTP koennen (Webshops, ERP-Systeme, Drucker, Multifunktions-Geraete, etc.) sollen Mails ueber Microsoft 365 versenden, ohne dass die App OAuth2 oder XOAUTH2 unterstuetzen muss.

## Wie es funktioniert

```
Legacy-App (SMTP-AUTH)
    │
    │ Plain-SMTP mit User+Passwort
    ▼
SMTP2Graph (auf Kunden-Server, Windows-Service)
    │
    │ Cert-Auth via App-Registration mit Mail.Send-Permission
    ▼
Microsoft Graph API (sendMail)
    │
    │ Im Auftrag von erlaubter Service-Mailbox
    ▼
Exchange Online → Empfaenger
```

**Vorteile gegenueber direktem SMTP-Submission:**
- Legacy-App braucht keine OAuth2-Unterstuetzung
- Keine User-Mailbox-Lizenz fuer den Relay-Account (App-Auth statt User-Auth)
- Mail.Send-Permission ist via ApplicationAccessPolicy auf wenige Service-Mailboxen scoped
- Cert-basierte Auth (laenger gueltig, kein Secret-Renewal-Stress)
- TLS, IP-Whitelist, FROM-Whitelist, Rate-Limiting, Brute-Force-Schutz auf SMTP-Server-Ebene konfigurierbar

## Voraussetzungen

**M365-Tenant beim Kunden:**
- Global Administrator oder Application Administrator + Exchange Admin
- Sender-Mailbox(en) existieren (z.B. Shared Mailboxes, kostet keine Lizenz)

**Ziel-Server (auf dem SMTP2Graph laeuft):**
- Windows Server 2019+ oder Windows 10/11
- PowerShell 7+ (nicht 5.1, siehe Troubleshooting)
- Administrator-Rechte
- Outbound HTTPS zu graph.microsoft.com erreichbar
- Inbound Port 25 (oder anderer SMTP-Port) erreichbar fuer die Legacy-App

**Workstation des Admins:**
- PowerShell 7+ (fuer Skripte 01 und 02)
- Microsoft.Graph und ExchangeOnlineManagement-Module installierbar
- Browser-Zugang zum Tenant fuer Admin-Auth

## Quick-Start (empfohlener Weg)

Auf der Admin-Workstation:

```powershell
cd C:\path\to\SMTP2Graph-Setup-Pack
.\00-Setup.ps1
```

Der Wizard fragt nur was er braucht und ruft Skript 01/02/03 fuer dich auf. Er
erkennt selbst wo du gerade bist (state in `setup-state.json`):

1. **Erster Run (Workstation):** Wizard fragt Servername, ruft Skript 01.
2. **PS-Session schliessen, neue oeffnen, `.\00-Setup.ps1` wieder:** Wizard erkennt Schritt 1 done, ruft Skript 02.
3. **PFX + setup-state.json zum Ziel-Server kopieren, dort `.\00-Setup.ps1`:** Wizard erkennt Schritt 2 done, ruft Skript 03.

Self-Elevation: wenn du den Wizard versehentlich in PowerShell 5.1 startest, re-launcht er
sich selbst in `pwsh` (PowerShell 7). Bei fehlenden Parametern fragt er interaktiv.

## Skript-Reihenfolge (Manuelle Variante)

Wer ohne Wizard arbeiten will:

| Schritt | Skript | Wo ausfuehren | Was passiert |
|---|---|---|---|
| 1 | `01-EntraAppReg.ps1` | Workstation | App-Registration in Entra, Cert (5 Jahre), Mail.Send Permission, Admin Consent |
| 2 | `02-ExchangePolicy.ps1` | Workstation (NEUE PS-Session) | Distribution Group, ApplicationAccessPolicy, Verifikation |
| 3 | `03-ServerInstall.ps1` | Ziel-Server (RDP) | SMTP2Graph-Binary, PFX->PEM, config.yml, NSSM-Service, Firewall |

Die drei Skripte funktionieren auch eigenstaendig: ohne Parameter aufgerufen
fragen sie interaktiv nach allem was fehlt. Mit Parametern fuer unattended
Deployments oder Pipeline-Use.

Zwischen Schritt 1 und 2: **PowerShell-Session neu starten** (Microsoft.Graph und ExchangeOnlineManagement haben DLL-Versionskonflikte, siehe Troubleshooting).

Zwischen Schritt 2 und 3: **PFX-Datei + Passwort sicher zum Ziel-Server transferieren** (RDP-Clipboard oder Network-Share mit ACL).

Nach Schritt 3: **30-60 Minuten warten** bis ApplicationAccessPolicy propagiert ist, dann Test-Send.

## Testen

Skript 03 bietet am Ende einen direkten Test-Send an. Standalone laeuft das ueber:

```powershell
.\Test-SmtpRelay.ps1
```

Das Skript holt sich SMTP-User/Passwort/FROM-Adresse automatisch aus `setup-state.json`
oder `config.yml`, macht einen Raw-SMTP-Dialog (kein TLS-Workaround noetig) und observiert
optional die service-stderr.log fuer 30s nach Graph-API-Antwort.

Erwartetes Verhalten kurz nach Setup:
- SMTP-Dialog inkl. AUTH erfolgreich (`235 Authentication successful`)
- `250 OK queued` am Ende von DATA
- service-stderr.log zeigt aber `Access denied` von Graph - **das ist normal**, ApplicationAccessPolicy braucht bis 60min Cache-Refresh

Nach Ablauf des Lags: gleiche Tests, dann sollte Mail tatsaechlich beim Empfaenger ankommen.

## Stolperfallen die der Pack vermeidet

1. **Encoding-Probleme:** Alle Skripte und Doku-Files mit ASCII-only / UTF-8-BOM. Keine deutschen Sonderzeichen in Code-Pfaden.
2. **PowerShell 5.1 vs 7:** Microsoft.Graph 2.x braucht .NET Core/5+, in PS5.1 kommt es zu `TypeLoadException` bei `GetTokenAsync`. Skripte fordern PS7 explizit ab.
3. **DLL-Konflikt Graph + ExchangeOnline:** wenn beide Module in derselben Session geladen sind, schlaegt MSAL fehl mit `Method not found` (verschiedene Versionen von `Microsoft.Identity.Client.dll`). Loesung: Skript 01 (Graph) und Skript 02 (EXO) in separaten PS-Sessions.
4. **Connect-ExchangeOnline-Fallback:** Bei MSAL-Broker-Bug funktioniert Standard-Auth nicht. Skript versucht Device-Code-Flow als Fallback.
5. **Conditional Access:** Manche Tenants blocken EXO-Management von non-compliant Devices. Skript zeigt klare Fehlermeldung mit Loesungs-Optionen.
6. **PFX-Passwort verloren:** Skript 01 generiert ein wiederherstellbares Passwort und speichert es in `credentials.txt`. Falls Re-Run, kann neu exportiert werden.
7. **config.yml-Pfad:** SMTP2Graph erwartet die Config standardmaessig in `%ProgramData%\SMTP2Graph\config.yml`, nicht im Programm-Verzeichnis. Skript 03 platziert sie korrekt.
8. **PEM-Konvertierung ohne openssl:** Skript 03 nutzt PowerShell-7-native `ExportPkcs8PrivateKey()` statt openssl-Binary-Dependency.
9. **ApplicationAccessPolicy-Lag:** Microsoft braucht bis zu 60min bis die Policy im Graph-Runtime-Cache aktiv ist. Skript 02 wartet und retried automatisch beim Verifikations-Test.
10. **Idempotenz:** Alle drei Skripte koennen mehrfach laufen ohne Duplikate. Cert wird nur einmal erstellt, App wird wiederverwendet, Service wird gestoppt+neu installiert wenn schon da.
11. **.NET SmtpClient TLS-Anforderung:** `System.Net.Mail.SmtpClient` verlangt STARTTLS bevor es AUTH PLAIN/LOGIN sendet. SMTP2Graph mit `allowInsecureAuth: true` akzeptiert auch ohne. Fuer Tests aus PowerShell-7: nativer SMTP-Dialog via TcpClient (siehe Doku).
12. **Sender-Mailbox muss existieren:** ApplicationAccessPolicy verweigert Zugriff wenn die Sender-Mailbox nicht im Tenant ist. Skript 02 macht Pre-Check und gibt klare Fehlermeldung.

## Was der Wizard pro Kunde abfragt

`.\00-Setup.ps1` ist parameter-frei, Skripte muessen NICHT angepasst werden. Der Wizard fragt:

| Schritt | Eingabe | Beispiel |
|---|---|---|
| 1 | Servername des Relay-Hosts | `RELAY-SRV-01` |
| 2 | Kunden-Domain fuer Sender-Group | `kunde.tld` |
| 2 | Erlaubte Sender-Mailboxen (mehrzeilig) | `printer@kunde.tld`, `no-reply@kunde.tld` |
| 3 | SMTP-AUTH Username fuer Legacy-App | `smtp-relay-user` |
| 3 | SMTP-AUTH Passwort (oder leer = auto-generiert) | `<starkes Passwort>` |
| 3 | TO-Adresse fuer Test-Send (eigene Test-Adresse!) | `dein-test@example.com` |

Alle anderen Werte (TenantId, AppId, Cert-Thumbprint, PFX-Passwort) werden automatisch
aus dem State / credentials.txt gezogen.

Wer ohne Wizard arbeiten will: jedes Einzel-Skript hat einen vollen `param()`-Block
mit Defaults. Aufrufbeispiele in der jeweiligen `.SYNOPSIS`/`.EXAMPLE`-Header-Doku.

## Dateien im Setup-Pack

| Datei | Zweck |
|---|---|
| `00-Setup.ps1` | Master-Wizard (Quick-Start) |
| `01-EntraAppReg.ps1` | Schritt 1: Entra App-Reg + Cert + Mail.Send |
| `02-ExchangePolicy.ps1` | Schritt 2: Dist-Group + ApplicationAccessPolicy |
| `03-ServerInstall.ps1` | Schritt 3: Server-Install + Service + Firewall |
| `Test-SmtpRelay.ps1` | Standalone Test-Send (Raw-SMTP-Dialog + Log-Watch) |
| `Diag-SenderMailbox.ps1` | Diagnose bei `ErrorInvalidUser` (Mailbox/Domain/Tenant) |
| `README.md` | dieses File |
| `troubleshooting.md` | 20 Fehler-Patterns mit Loesungen |
| `setup-state.json` | Wizard-Zwischenstand (wird automatisch erzeugt) |
| `out/` | Cert-Exporte + credentials.txt (nach Schritt 1) |

## Uebergabe an Kunde

Nach erfolgreichem Setup wird auf dem Ziel-Server automatisch erzeugt:

```
C:\ProgramData\SMTP2Graph\Legacy-App-mail-config.txt
```

Enthaelt SMTP-Server / Port / Username / Passwort / From-Adressen / Backend-Details.
Sicher an Kunden oder Hersteller der Legacy-App weitergeben (Passwort-Manager / 1Password).

## Troubleshooting

Siehe `troubleshooting.md` fuer alle bekannten Fehler-Patterns mit Loesungen.

## Renewal

- **Cert:** laeuft nach 5 Jahren ab. Reminder im Cert-Monitoring-System eintragen (Datum aus `credentials.txt`).
- **Cert-Renewal-Prozedur:** Skript 01 nochmal mit `-ForceRecreate` ausfuehren, dann Skript 03 nochmal um neue PEM auf Server zu deployen.

---

Erstellt: 22.05.2026 von Nils Lappenbusch (igeeks AG)
Basis: SMTP2Graph 1.x, Microsoft.Graph 2.36, ExchangeOnlineManagement 3.9
