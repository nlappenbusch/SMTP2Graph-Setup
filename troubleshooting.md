# SMTP2Graph Troubleshooting

Sammlung aller Fehler-Patterns die bei den ersten produktiven Setups aufgetreten sind, mit Loesung. Pro Pattern: Symptom, Ursache, Diagnose, Fix.

---

## 1. PowerShell 5.1 - Microsoft.Graph TypeLoadException

**Symptom**
```
Connect-MgGraph : Could not load type 'Microsoft.Identity.Client.AuthenticationResult'
  from assembly 'Microsoft.Identity.Client'
Method 'GetTokenAsync' in type '...' from assembly '...' does not have an implementation.
```

**Ursache**
Microsoft.Graph 2.x ist gegen .NET Core / .NET 5+ gebaut. PowerShell 5.1 laeuft auf .NET Framework 4.x. Die mitgelieferten MSAL-DLLs sind nicht kompatibel.

**Fix**
PowerShell 7+ installieren (winget install Microsoft.PowerShell oder https://aka.ms/powershell).
Skripte pruefen `$PSVersionTable.PSVersion.Major -ge 7` am Start.

---

## 2. DLL-Konflikt Microsoft.Graph vs ExchangeOnlineManagement

**Symptom**
Nach erfolgreichem `Connect-MgGraph` im selben PS-Fenster:
```
Connect-ExchangeOnline : Method not found:
  'Microsoft.Identity.Client.PublicClientApplicationBuilder
   Microsoft.Identity.Client.PublicClientApplicationBuilder.WithBroker(Boolean)'
```

oder umgekehrt:
```
Connect-MgGraph : Type 'Microsoft.Identity.Client.IPublicClientApplication'
  exists in both assemblies
```

**Ursache**
Beide Module bringen eigene Versionen von `Microsoft.Identity.Client.dll` mit. Wer zuerst geladen wird, gewinnt. Das zweite Modul versucht eine Methode aufzurufen die in der schon geladenen DLL-Version nicht existiert.

**Fix**
**Niemals beide Module in derselben PS-Session laden.**
- Skript 01 (Graph) in PS-Session A
- PS-Session A schliessen
- Skript 02 (EXO) in frischer PS-Session B starten

Skript 02 prueft am Start ob `Microsoft.Graph*` schon geladen ist und bricht ab.

---

## 3. MSAL RuntimeBroker NullReferenceException

**Symptom**
```
Connect-ExchangeOnline : One or more errors occurred. (Object reference
  not set to an instance of an object.)
   at Microsoft.Identity.Client.Broker.RuntimeBroker...
```

**Ursache**
MSAL versucht Windows-WAM-Broker zu nutzen. Auf manchen Maschinen ist der Broker buggy (alte WebView2 Runtime, fehlende Windows-Updates, oder ConditionalAccess greift).

**Fix**
Connect-ExchangeOnline mit Device-Code-Flow:
```powershell
Connect-ExchangeOnline -Device
```

oder neuere Syntax:
```powershell
Connect-ExchangeOnline -UseDeviceAuthentication
```

Skript 02 versucht automatisch drei Auth-Methoden in dieser Reihenfolge:
1. Standard (`Connect-ExchangeOnline -UserPrincipalName ...`)
2. Device-Auth (`-Device`)
3. ShowProgress=$false als Workaround fuer Display-Bugs

---

## 4. Conditional Access blockiert EXO-Verbindung

**Symptom**
```
AADSTS50005: User tried to log in to a device from a platform
  (Windows) that's currently not supported through Conditional Access policy.
```

oder
```
AADSTS53003: Access has been blocked by Conditional Access policies.
```

**Ursache**
Tenant hat CA-Policy "Block EXO Management von non-compliant / non-Intune-managed Devices". Admin-Workstation erfuellt Compliance nicht.

**Fix-Optionen**
- Workstation in Intune einrollen + compliant werden
- Admin-User in CA-Policy-Excludes aufnehmen (temporaer)
- Cloud-PC / Azure-VM nutzen die compliant ist
- Break-Glass-Account ohne CA verwenden

---

## 5. ApplicationAccessPolicy Replication Lag

**Symptom**
Nach erfolgreichem `New-ApplicationAccessPolicy`:
- `Test-ApplicationAccessPolicy` sagt "Granted"
- Aber Graph-API `sendMail` antwortet:
  ```
  Access to OData is disabled.
  ErrorAccessDenied: Access is denied. Check credentials and try again.
  ```

Auch wenn alles (App-Id, Cert, Group-Membership) verifiziert ist.

**Ursache**
ApplicationAccessPolicy braucht bis zu **60 Minuten** bis der Microsoft-Graph-Runtime-Cache die Policy uebernimmt. `Test-ApplicationAccessPolicy` testet gegen die EXO-Datenbank, aber `sendMail` geht ueber Graph-Runtime - der Cache laeuft asynchron.

**Fix**
Geduld. Nach `New-ApplicationAccessPolicy` mindestens 30-60min warten bevor erster Test-Send.

Microsoft offizielle Aussage: bis 60min sind normal, in seltenen Faellen bis 2h.

Wenn nach 2h immer noch "Access denied":
- Test-ApplicationAccessPolicy nochmal pruefen (mit `-AppId` und `-Identity`)
- Group-Membership pruefen: `Get-DistributionGroupMember -Identity <Group>` enthaelt Sender-Mailbox?
- ApplicationAccessPolicy via `Get-ApplicationAccessPolicy` nochmal mit korrekter `AppId` checken (App-ObjectId vs App-ClientId verwechselt?)

---

## 6. config.yml im falschen Pfad

**Symptom**
SMTP2Graph startet, aber Service crasht sofort wieder. Event Log:
```
Error: ENOENT: no such file or directory, open 'C:\ProgramData\SMTP2Graph\config.yml'
```

**Ursache**
SMTP2Graph sucht config.yml standardmaessig in `--baseDir` (Default: `%ProgramData%\SMTP2Graph`), **nicht** im Programm-Verzeichnis `C:\Program Files\SMTP2Graph\`.

**Fix**
config.yml unter `C:\ProgramData\SMTP2Graph\config.yml` ablegen (Skript 03 macht das automatisch).

Falls man bewusst woanders haben will: NSSM-Service mit Argument `--baseDir "C:\anderer\pfad"` starten.

---

## 7. appauth.key fehlt (PFX nicht zu PEM konvertiert)

**Symptom**
```
Error: ENOENT: no such file or directory, open 'C:\Program Files\SMTP2Graph\appauth.key'
```
oder
```
Error: error:0909006C:PEM routines:get_name:no start line
```

**Ursache**
SMTP2Graph kann mit PFX nichts anfangen, braucht den Private Key als PEM (PKCS#8 / RSA).

**Fix - PowerShell 7 nativ (kein openssl noetig)**
```powershell
$pfx = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new(
    "C:\path\to\auth.pfx",
    "PfxPasswort",
    [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable
)
$keyBytes = $pfx.GetRSAPrivateKey().ExportPkcs8PrivateKey()
$keyB64   = [Convert]::ToBase64String($keyBytes, [Base64FormattingOptions]::InsertLineBreaks)
$pem      = "-----BEGIN PRIVATE KEY-----`n$keyB64`n-----END PRIVATE KEY-----"
Set-Content -Path "C:\Program Files\SMTP2Graph\appauth.key" -Value $pem -Encoding ASCII
```

**Fix - mit openssl (falls vorhanden)**
```cmd
openssl pkcs12 -in auth.pfx -nocerts -nodes -out appauth.key
```

Skript 03 macht das PS-native und braucht kein openssl.

---

## 8. Placeholder im config.yml nicht ersetzt

**Symptom**
Service crasht mit:
```
Error: Certificate thumbprint not found in store
```
oder
```
SMTP-AUTH fails for user '<smtp-relay-user>'
```

**Ursache**
config.yml enthaelt noch `<CERT-THUMBPRINT>` oder `<SMTP-AUTH-PASSWORD>` als String.

**Fix**
Skript 03 ersetzt alle Placeholder. Falls manuelles config:
```powershell
$config = Get-Content $configPath -Raw
$config = $config -replace '<CERT-THUMBPRINT>', $thumbprint
$config = $config -replace '<SMTP-AUTH-PASSWORD>', $password
Set-Content -Path $configPath -Value $config -Encoding UTF8
```

---

## 9. PFX-Passwort vergessen / verloren

**Symptom**
```
Exception calling ".ctor" with "3" argument(s):
  "Das angegebene Netzwerkkennwort ist falsch."
```
- Re-Run von Skript 03 schlaegt fehl
- credentials.txt ist leer / weg
- PFX kann nicht entschluesselt werden

**Fix - Skript 03 Auto-Fallback (seit v1.1)**
Bei falschem Passwort fragt Skript 03 zweimal interaktiv nach. Wenn beide Versuche fehlschlagen
(oder leer gelassen wird), sucht es im LocalMachine\My und CurrentUser\My nach einem
SMTP2Graph-Cert mit privatem Schluessel. Falls gefunden, bietet es einen Re-Export mit
neuem Passwort an:
- Alte PFX wird nach `appauth.pfx.bak-<timestamp>` gesichert
- Neues Passwort wird vom User abgefragt oder auto-generiert
- Neue PFX wird mit dem Cert aus dem Store geschrieben
- `setup-state.json` (falls vorhanden) wird mit dem neuen Passwort aktualisiert
- Skript laeuft normal weiter

Voraussetzung: Cert muss noch im Windows-Cert-Store sein (z.B. auf der Workstation, wo Skript 01
gelaufen ist, oder auf dem Server falls PFX dort importiert wurde).

**Fix - Skript 01 mit -ForceRecreate**
```powershell
.\01-EntraAppReg.ps1 -ForceRecreate
```
Generiert neues Cert + neues PFX-Passwort, schreibt in credentials.txt.
**Achtung:** alte CertId muss in Entra-App-Reg entfernt werden, sonst sind beide aktiv.

**Fix - Manuelles Re-Export**
Wenn das Cert im LocalMachine-Store noch da ist (mit Exportable-Flag):
```powershell
$cert = Get-ChildItem Cert:\LocalMachine\My\<thumbprint>
$newPwd = ConvertTo-SecureString "NeuesPasswort!" -AsPlainText -Force
Export-PfxCertificate -Cert $cert -FilePath "C:\path\auth.pfx" -Password $newPwd
```
Neues Passwort dann in Skript 03 verwenden.

---

## 10. .NET SmtpClient verweigert AUTH ohne TLS

**Symptom**
PowerShell `Send-MailMessage` an SMTP2Graph (Port 25, ohne TLS):
```
The SMTP server requires a secure connection or the client was not authenticated.
The server response was: 5.7.0 Authentication required
```

**Ursache**
`System.Net.Mail.SmtpClient` (Basis von Send-MailMessage) sendet `AUTH LOGIN`/`AUTH PLAIN` **nur ueber TLS**. Wenn der Server kein STARTTLS bietet, schickt der Client AUTH gar nicht und der Server antwortet mit "Auth required".

**Fix-Optionen**

**(A) SMTP2Graph mit `allowInsecureAuth: true`** (default in unserer config.yml)
Dann akzeptiert SMTP2Graph AUTH PLAIN ueber unverschluesselte Verbindung.
**Aber:** .NET SmtpClient sendet trotzdem kein AUTH ueber Plain-Connection.

**(B) Test mit raw SMTP-TCP-Dialog (zuverlaessig)**
```powershell
$client = New-Object System.Net.Sockets.TcpClient("localhost", 25)
$stream = $client.GetStream()
$reader = New-Object System.IO.StreamReader($stream)
$writer = New-Object System.IO.StreamWriter($stream)
$writer.AutoFlush = $true
$writer.NewLine   = "`r`n"

$reader.ReadLine()  # 220 Banner
$writer.WriteLine("EHLO test")
do { $line = $reader.ReadLine(); $line } while ($line -match "^250-")
$writer.WriteLine("AUTH LOGIN")
$reader.ReadLine()  # 334 VXNlcm5hbWU6
$writer.WriteLine([Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("<smtp-relay-user>")))
$reader.ReadLine()  # 334 UGFzc3dvcmQ6
$writer.WriteLine([Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("<password>")))
$reader.ReadLine()  # 235 Authentication successful
$writer.WriteLine("MAIL FROM:<sender@kunde.tld>")
$reader.ReadLine()
$writer.WriteLine("RCPT TO:<empfaenger@example.com>")
$reader.ReadLine()
$writer.WriteLine("DATA")
$reader.ReadLine()
$writer.WriteLine("From: sender@kunde.tld")
$writer.WriteLine("To: empfaenger@example.com")
$writer.WriteLine("Subject: Test")
$writer.WriteLine("")
$writer.WriteLine("Test-Mail aus PS")
$writer.WriteLine(".")
$reader.ReadLine()  # 250 OK queued
$writer.WriteLine("QUIT")
$client.Close()
```

**(C) Send-MailMessage MIT TLS** (wenn SMTP2Graph STARTTLS hat)
config.yml:
```yaml
receive:
  secure: true            # STARTTLS aktivieren
  tls:
    keyPath:  C:\...\smtp-server.key
    certPath: C:\...\smtp-server.crt
```

---

## 11. Encoding-Probleme mit Sonderzeichen

**Symptom**
- Scripts zeigen `ï»¿` am Anfang
- Umlaute werden zu `Ã¤` / `â€"`
- "Token not recognized" beim Einlesen

**Ursache**
PowerShell 5.1 liest Files ohne BOM als Windows-1252. UTF-8-ohne-BOM-Files werden falsch dekodiert.

**Fix**
- Skripte mit **UTF-8-BOM** speichern (VSCode unten rechts auf "UTF-8" klicken, "UTF-8 with BOM" auswaehlen)
- Oder noch besser: **ASCII-only** schreiben, keine Umlaute, kein "smart quote" (`"` / `'` / `–`)

Unser Setup-Pack ist bewusst ASCII-only damit es ueberall laeuft.

---

## 12. Sender-Mailbox existiert nicht im Tenant

**Symptom A - Graph-Fehler in service-stderr.log / app-log**
```json
{"error":"{\"code\":\"ErrorInvalidUser\",\"message\":\"The requested user 'sender@kunde.tld' is invalid.\"}"}
```

**Symptom B - klassischer Mailbox-Fehler**
```
Mailbox not found for sender address sender@kunde.tld
```
oder
```
The specified object was not found in the store.
```

**Ursache**
ApplicationAccessPolicy + Graph-API verlangen dass die Sender-Mailbox im Tenant existiert (als UserMailbox, SharedMailbox oder Mail-Contact mit eigener Mailbox).

`ErrorInvalidUser` ist der typische Graph-Fehler wenn die Adresse zwar formal syntaktisch korrekt ist, aber im Azure-AD/Exchange-Backend nicht aufloest.

**Fix**
- Im EXO-Admin pruefen: `Get-Mailbox sender@kunde.tld`
- Wenn fehlt: Shared Mailbox erstellen (`New-Mailbox -Shared -Name printshop -DisplayName "PrintShop" -PrimarySmtpAddress sender@kunde.tld`)
- Shared Mailbox kostet keine Lizenz solange < 50GB

Skript 02 macht Pre-Check und bricht ab wenn Mailbox fehlt.

---

## 13. NSSM-Service startet nicht / stoppt sofort

**Symptom**
- `nssm start SMTP2Graph` gibt OK zurueck
- Aber `Get-Service SMTP2Graph` zeigt Status "Stopped"
- Event Viewer (Application Log) zeigt Exit-Code

**Diagnose**
```powershell
# Service-Konfig auslesen
nssm dump SMTP2Graph

# Stdout/Stderr-Log einrichten (falls noch nicht):
nssm set SMTP2Graph AppStdout "C:\ProgramData\SMTP2Graph\service.log"
nssm set SMTP2Graph AppStderr "C:\ProgramData\SMTP2Graph\service.err"
Restart-Service SMTP2Graph
Get-Content C:\ProgramData\SMTP2Graph\service.err -Tail 50
```

**Haeufige Ursachen**
- `appauth.key` fehlt (siehe #7)
- config.yml syntax error → YAML-Validator: https://www.yamllint.com/
- Port 25 schon belegt (`Get-NetTCPConnection -LocalPort 25`)
- Cert-Thumbprint im config.yml stimmt nicht (siehe #8)
- Service-Account hat keine Read-Permission auf `appauth.key`

**Fix**
NSSM-Service laeuft als `LocalSystem` standardmaessig. Wenn das nicht reicht:
```powershell
nssm set SMTP2Graph ObjectName ".\smtp2graph-svc" "PasswortDesAccounts"
```

---

## 13b. NSSM-Download von nssm.cc fehlgeschlagen (503)

**Symptom**
```
Invoke-WebRequest: 503 Service Temporarily Unavailable  nginx/1.15.5
```

**Ursache**
nssm.cc ist immer wieder mal nicht erreichbar (kleines Hobby-Projekt, kein CDN).

**Fix - Skript 03 Auto-Fallback (seit v1.1)**
Skript 03 probiert in dieser Reihenfolge:
1. https://nssm.cc/release/nssm-2.24.zip (primary)
2. https://downloads.sourceforge.net/project/nssm.mirror/nssm-2.24.zip (SourceForge-Mirror)
3. https://web.archive.org/web/2024if_/https://nssm.cc/release/nssm-2.24.zip (Wayback)

Wenn alle drei fehlschlagen, fragt das Skript interaktiv nach einem lokalen Pfad zur nssm-2.24.zip
(z.B. von einer anderen Maschine kopiert).

**Manueller Fix**
NSSM von beliebiger Quelle ziehen, ZIP nach `$env:TEMP\nssm.zip` legen, Skript nochmal starten -
es ueberspringt den Download wenn die ZIP schon da ist (Logik in Schleife mit Test-Path).

---

## 13c. AADSTS700027 - Cert nicht in App-Reg registriert

**Symptom**
```
invalid_client: Error(s): 700027
AADSTS700027: The certificate with identifier used to sign the client assertion
is not registered on application.
[Reason - The key was not found.,
 Thumbprint of key used by client: '<THUMBPRINT>',
 ... see configured keys for app Id '<APPID>']
```

**Ursache**
- config.yml verweist auf Cert-Thumbprint X
- Aber in der Entra-App-Registration ist nur Cert-Thumbprint Y hinterlegt
- Passiert haeufig nach:
  - PFX-Re-Export-Fallback in Skript 03 (nimmt erstbestes SMTP2Graph-Cert im Store, nicht zwingend das in der Cloud registrierte)
  - Cert-Renewal ohne `-ForceRecreate` in Skript 01
  - Multiple Certs im LocalMachine\My mit Subject "SMTP2Graph"

**Diagnose**
```powershell
# Welcher Thumbprint steht in config.yml?
Select-String "thumbprint:" "C:\ProgramData\SMTP2Graph\config.yml"

# Welcher Thumbprint laeuft tatsaechlich (im Fehler-Log)?
# Steht in der AADSTS700027-Meldung als "Thumbprint of key used by client: '...'"

# Welche Certs sind in der App-Reg?
# Azure Portal -> App registrations -> <App> -> Certificates & secrets
# Oder via Graph:
Get-MgApplication -Filter "appId eq '<APPID>'" |
    Select-Object -ExpandProperty KeyCredentials |
    Select-Object DisplayName, @{N='Thumbprint'; E={[System.BitConverter]::ToString($_.CustomKeyIdentifier) -replace '-'}}
```

**Fix - Public-Part des aktuellen Certs uploaden**
```powershell
$thumb = "<THUMBPRINT-aus-config.yml>"
$cert = Get-Item Cert:\LocalMachine\My\$thumb
if (-not $cert) { $cert = Get-Item Cert:\CurrentUser\My\$thumb }
Export-Certificate -Cert $cert -FilePath "C:\Temp\smtp2graph-current.cer" -Force
```
Dann das .cer im Azure Portal hochladen:
Microsoft Entra → App registrations → <App> → Certificates & secrets → Upload certificate

Cert-Upload wirkt sofort, kein Replication-Lag.

**Alternative - Skript 01 mit -ForceRecreate**
Sauberer Neustart: alte Certs in Entra werden geloescht, neues Cert erzeugt + registriert.
Dann muss aber auch die PFX neu zum Server transferiert und Skript 03 neu laufen.

---

## 14. SMTP2Graph Binary Download schlaegt fehl

**Symptom**
```
Invoke-WebRequest : The remote name could not be resolved: 'github.com'
```
oder
```
Could not establish trust relationship for the SSL/TLS secure channel
```

**Ursache**
- Firewall blockt HTTPS zu github.com
- TLS 1.2 nicht aktiv auf der Maschine
- Proxy konfiguriert aber nicht in PS bekannt

**Fix**

TLS 1.2 erzwingen:
```powershell
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
```

Proxy konfigurieren:
```powershell
[System.Net.WebRequest]::DefaultWebProxy = New-Object System.Net.WebProxy("http://proxy.kunde.local:8080", $true)
[System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultCredentials
```

Fallback: Binary von anderer Maschine ziehen, per RDP-Clipboard / File-Share auf den Server bringen, dann Skript 03 mit `-LocalBinaryPath "C:\path\smtp2graph.exe"` aufrufen.

---

## 15. Mail bleibt in SMTP2Graph-Queue haengen

**Symptom**
- AUTH ok, MAIL FROM/RCPT TO/DATA alles 250
- aber Mail kommt nie an
- service.log zeigt:
  ```
  Failed to send mail via Graph: Access is denied. Check credentials.
  ```

**Diagnose-Checkliste**

1. **Sender erlaubt?**
   ```powershell
   Test-ApplicationAccessPolicy -Identity sender@kunde.tld -AppId <AppId>
   # AccessCheckResult: Granted
   ```

2. **Cert greift?**
   - Thumbprint in config.yml == Thumbprint in Entra-App-Reg?
   - Cert noch gueltig (`Get-AzureADApplicationKeyCredential` oder Portal)?

3. **Mail.Send Permission grantiert?**
   - Entra-Portal → App → API Permissions
   - Grant admin consent fuer Mail.Send
   - Status "Granted for <Tenant>" muss gruen sein

4. **Replication-Lag (siehe #5)** → mind. 30min warten

5. **Sender-Adresse in `allowedFrom` und `users.allowedFrom`?**
   config.yml beide Stellen pruefen.

---

## 16. Cert in Cert:\CurrentUser vs Cert:\LocalMachine

**Symptom**
- Skript 01 schreibt Cert in `Cert:\CurrentUser\My`
- Skript 03 sucht in `Cert:\LocalMachine\My` → findet es nicht

**Ursache**
`New-SelfSignedCertificate` Default ist `-CertStoreLocation Cert:\CurrentUser\My`. Service laeuft aber als LocalSystem und liest aus LocalMachine-Store.

**Fix**
Skript 01 erstellt Cert explizit in `Cert:\LocalMachine\My` und exportiert PFX direkt. Die PEM die Skript 03 baut, liegt dann ohnehin als File vor und braucht keinen Store-Lookup mehr.

Wenn Cert versehentlich in CurrentUser steckt:
```powershell
$cert = Get-Item Cert:\CurrentUser\My\<thumbprint>
Move-Item Cert:\CurrentUser\My\<thumbprint> Cert:\LocalMachine\My\
```

---

## 17. Mehrere Certs mit gleichem Subject

**Symptom**
Skript 01 -ForceRecreate haengt Cert nur an, alte bleiben drin. Entra-App-Reg hat dann 3-4 Certs, unklar welcher in Verwendung ist.

**Diagnose**
```powershell
Get-ChildItem Cert:\LocalMachine\My | Where-Object Subject -match "SMTP2Graph"
```

**Fix**
Vor `-ForceRecreate` manuell aufraeumen:
```powershell
Get-ChildItem Cert:\LocalMachine\My | Where-Object { $_.Subject -match "SMTP2Graph - <SERVERNAME>" } | Remove-Item
```

Im Entra-Portal: App → Certificates & secrets → alte Certs loeschen die nicht mehr aktiv sind.

---

## 18. allowInsecureAuth funktioniert nicht obwohl gesetzt

**Symptom**
config.yml:
```yaml
receive:
  secure: false
  allowInsecureAuth: true
```
trotzdem antwortet Server mit `530 Must issue STARTTLS first`.

**Ursache**
`allowInsecureAuth` ist nur wirksam wenn `secure: false`. Wenn jemand `secure: true` UND `allowInsecureAuth: true` setzt, gewinnt `secure: true`.

**Fix**
Konsistent halten:
- Test/Internal: `secure: false`, `allowInsecureAuth: true`, `requireAuth: true`
- Prod mit eigener TLS: `secure: true`, TLS-Pfade gesetzt

---

## 19. Firewall blockt Port 25 inbound

**Symptom**
- Telnet vom Legacy-App-Host auf Server-IP:25 timed out
- Lokal auf dem SMTP2Graph-Server klappt's

**Diagnose**
```powershell
# Lokal auf SMTP2Graph-Server pruefen ob Service tatsaechlich lauscht:
Get-NetTCPConnection -LocalPort 25 -State Listen

# Vom Client-Host:
Test-NetConnection -ComputerName relay-srv-01.kunde.local -Port 25
```

**Fix**
Firewall-Rule (Skript 03 macht das automatisch):
```powershell
New-NetFirewallRule -DisplayName "SMTP2Graph Inbound" `
                    -Direction Inbound `
                    -Protocol TCP `
                    -LocalPort 25 `
                    -Action Allow
```

Falls Edge-Firewall davor: dort auch oeffnen, plus ggf. IP-Whitelist auf Legacy-App-IP einschraenken.

---

## 20. SDP-Worklog-Reminder

**Hinweis - kein technischer Fehler, aber wichtig**

Setup-Aufwand auf den entsprechenden Request buchen:
```powershell
# Beispiel:
Book-SdpWorklog -RequestId <TICKET-NR> -Hours 4.5 -Description "SMTP2Graph Setup <SERVERNAME>"
```

Cert-Renewal-Datum in das Cert-Monitoring-Tool eintragen (5 Jahre nach Skript-01-Run).

---

## Test-Send Quick-Reference

**(A) Send-MailMessage (nur wenn TLS aktiv)**
```powershell
$cred = New-Object PSCredential("<smtp-relay-user>", (ConvertTo-SecureString "PASSWORD" -AsPlainText -Force))
Send-MailMessage -SmtpServer relay-srv-01 -Port 25 `
                 -From "sender@kunde.tld" `
                 -To "empfaenger@example.com" `
                 -Subject "Test" -Body "Hello" `
                 -Credential $cred -UseSsl
```

**(B) Raw SMTP-Dialog (immer)**
Siehe Pattern in #10.

**(C) curl (auf dem Server)**
```bash
curl -v --url "smtp://localhost:25" `
     --mail-from "sender@kunde.tld" `
     --mail-rcpt "empfaenger@example.com" `
     --user "<smtp-relay-user>:PASSWORD" `
     --upload-file message.txt
```
wobei `message.txt`:
```
From: sender@kunde.tld
To: empfaenger@example.com
Subject: Test

Hello
```

---

Erstellt: 22.05.2026 von Nils Lappenbusch (igeeks AG)
Basis: SMTP2Graph 1.x, Microsoft.Graph 2.36, ExchangeOnlineManagement 3.9
