<#
.SYNOPSIS
    SMTP2Graph Setup Schritt 3 von 3: Installation auf Ziel-Server.

    Auf dem Server der SMTP2Graph hosten soll:
    - SMTP2Graph-Binary herunterladen (latest from GitHub)
    - PFX laden + zu PEM konvertieren (PowerShell-7-native, kein openssl noetig)
    - config.yml mit konkreten Werten erzeugen (nach %ProgramData% wegen baseDir)
    - NSSM (Non-Sucking Service Manager) herunterladen + Windows-Service installieren
    - Windows-Firewall fuer SMTP-Port oeffnen
    - Verifikation + Uebergabe-Doku fuer Legacy-App-Konfiguration

.VORAUSSETZUNGEN
    - PowerShell 7+
    - Administrator-Rechte
    - Internetzugang fuer Binary-Downloads (github.com, nssm.cc)
    - PFX-Datei aus Schritt 1 unter C:\Program Files\SMTP2Graph\appauth.pfx
    - Credentials aus Schritt 1 (Thumbprint, PFX-Passwort, TenantId, AppId)

.PARAMETER TenantId
    M365 Tenant-Id (GUID) aus credentials.txt von Schritt 1.

.PARAMETER AppId
    Application (Client) Id aus credentials.txt.

.PARAMETER PfxPassword
    PFX-Passwort fuer den Import des Private-Keys (aus credentials.txt).

.PARAMETER InstallDir
    Installations-Verzeichnis. Default "C:\Program Files\SMTP2Graph".

.PARAMETER BaseDir
    SMTP2Graph braucht baseDir fuer config.yml und mailroot.
    Default "C:\ProgramData\SMTP2Graph" (SMTP2Graph-Convention).

.PARAMETER SmtpPort
    Inbound-SMTP-Port. Default 25.

.PARAMETER AllowedFromList
    Sender-Adressen die in der config.yml als allowedFrom-Liste eingetragen werden.

.PARAMETER SmtpAuthUser
    SMTP-AUTH Username fuer Legacy-App. Default "smtp-relay-user".

.EXAMPLE
    .\03-ServerInstall.ps1 `
        -TenantId "<TENANT-GUID>" `
        -AppId "<APP-CLIENT-GUID>" `
        -PfxPassword "<PFX-Passwort aus credentials.txt>" `
        -AllowedFromList @("printer@kunde.tld","no-reply@kunde.tld") `
        -SmtpAuthUser "smtp-relay-user"
#>
param(
    [string]$TenantId,
    [string]$AppId,
    [string]$PfxPassword,
    [string]$InstallDir       = "C:\Program Files\SMTP2Graph",
    [string]$BaseDir          = "C:\ProgramData\SMTP2Graph",
    [int]   $SmtpPort         = 25,
    [string[]]$AllowedFromList,
    [string]$SmtpAuthUser,
    [string]$SmtpAuthPassword
)

$ErrorActionPreference = "Stop"

# ------------------------------------------------------------------
# Self-Elevation: wenn in PS 5.1, re-launch in pwsh (PS 7+)
# ------------------------------------------------------------------
if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host "Aktuelle PS-Version: $($PSVersionTable.PSVersion) - benoetigt wird 7+." -ForegroundColor Yellow
    $pwsh = Get-Command pwsh -ErrorAction SilentlyContinue
    if (-not $pwsh) {
        Write-Host "pwsh (PowerShell 7) ist nicht installiert." -ForegroundColor Red
        Write-Host "  Installation: winget install --id Microsoft.PowerShell" -ForegroundColor Yellow
        throw "PowerShell 7 fehlt."
    }
    Write-Host "Re-launching in pwsh..." -ForegroundColor Cyan
    $argList = @("-NoLogo","-NoProfile","-File", $PSCommandPath)
    foreach ($k in $PSBoundParameters.Keys) {
        $v = $PSBoundParameters[$k]
        if ($v -is [array])      { $argList += "-$k"; $argList += ($v -join ",") }
        elseif ($v -is [switch]) { if ($v.IsPresent) { $argList += "-$k" } }
        else                     { $argList += "-$k"; $argList += "$v" }
    }
    & $pwsh.Source @argList
    exit $LASTEXITCODE
}

# Array-Re-Split nach Re-Launch
if ($AllowedFromList -and $AllowedFromList.Count -eq 1 -and $AllowedFromList[0] -match ',') {
    $AllowedFromList = $AllowedFromList[0].Split(',') | ForEach-Object { $_.Trim() }
}

# Admin-Check
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    throw "Dieses Skript braucht Administrator-Rechte. Bitte PowerShell als Admin starten."
}

# ------------------------------------------------------------------
# Interaktive Eingabe falls Parameter fehlen
# ------------------------------------------------------------------
Write-Host ""
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  SMTP2Graph Setup - Schritt 3 von 3: Server-Installation" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host ""

# Versuche credentials.txt zu finden (vom Workstation-Run kopiert)
$credsFile = $null
$candidates = @(
    (Join-Path $PSScriptRoot "out"),
    $PSScriptRoot,
    $InstallDir
) | Where-Object { Test-Path $_ }
foreach ($d in $candidates) {
    $f = Get-ChildItem -Path $d -Filter "*_credentials.txt" -ErrorAction SilentlyContinue |
         Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($f) { $credsFile = $f; break }
}

if ($credsFile) {
    Write-Host "Credentials-Datei gefunden: $($credsFile.FullName)" -ForegroundColor Green
    $credsText = Get-Content $credsFile.FullName -Raw
    if (-not $TenantId)    { if ($credsText -match "TenantId:\s+([0-9a-f-]+)")        { $TenantId = $Matches[1] } }
    if (-not $AppId)       { if ($credsText -match "AppId / ClientId:\s+([0-9a-f-]+)") { $AppId    = $Matches[1] } }
    if (-not $PfxPassword) { if ($credsText -match "PFX-Passwort:\s+(\S+)")            { $PfxPassword = $Matches[1] } }
    Write-Host "  -> TenantId: $TenantId" -ForegroundColor DarkGray
    Write-Host "  -> AppId:    $AppId" -ForegroundColor DarkGray
    Write-Host "  -> PFX-Pwd:  ********" -ForegroundColor DarkGray
    Write-Host ""
}

if (-not $TenantId) {
    Write-Host "TenantId (GUID, siehe credentials.txt aus Schritt 1)" -ForegroundColor Yellow
    $TenantId = Read-Host "  TenantId"
}
if (-not $AppId) {
    Write-Host "AppId (Application/Client-ID, siehe credentials.txt)" -ForegroundColor Yellow
    $AppId = Read-Host "  AppId"
}
if (-not $PfxPassword) {
    Write-Host "PFX-Passwort (aus credentials.txt)" -ForegroundColor Yellow
    $secure = Read-Host "  PFX-Passwort" -AsSecureString
    $PfxPassword = [System.Net.NetworkCredential]::new("", $secure).Password
}
if (-not $AllowedFromList -or $AllowedFromList.Count -eq 0) {
    Write-Host "Erlaubte FROM-Adressen fuer den SMTP-Relay (gleiche Liste wie in Schritt 2)" -ForegroundColor Yellow
    Write-Host "Eine pro Zeile, leere Zeile zum Beenden" -ForegroundColor DarkGray
    $fromList = @()
    while ($true) {
        $line = Read-Host "  Adresse #$($fromList.Count + 1)"
        if ([string]::IsNullOrWhiteSpace($line)) { break }
        $fromList += $line.Trim()
    }
    if ($fromList.Count -eq 0) { throw "Keine Adresse angegeben." }
    $AllowedFromList = $fromList
}
if (-not $SmtpAuthUser) {
    Write-Host "SMTP-AUTH Username fuer Legacy-App (z.B. 'smtp-relay-user' oder kunden-spezifisch)" -ForegroundColor Yellow
    $SmtpAuthUser = Read-Host "  SMTP-User"
    if ([string]::IsNullOrWhiteSpace($SmtpAuthUser)) { throw "Kein SMTP-User angegeben." }
}
if (-not $SmtpAuthPassword) {
    Write-Host "SMTP-AUTH Passwort fuer Legacy-App (wird in config.yml geschrieben + an Kunde uebergeben)" -ForegroundColor Yellow
    Write-Host "Leer lassen fuer auto-generiertes 24-Zeichen-Passwort" -ForegroundColor DarkGray
    $secure = Read-Host "  SMTP-Passwort" -AsSecureString
    $SmtpAuthPassword = [System.Net.NetworkCredential]::new("", $secure).Password
    if ([string]::IsNullOrWhiteSpace($SmtpAuthPassword)) {
        $bytes = New-Object byte[] 18
        [Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($bytes)
        $SmtpAuthPassword = [Convert]::ToBase64String($bytes).Replace('+','A').Replace('/','B').Replace('=','')
        Write-Host "  -> Auto-generiertes Passwort: $SmtpAuthPassword" -ForegroundColor Green
    }
}
Write-Host ""

#region 1. Vorbereitung
Write-Host "==> 1. Verzeichnisse pruefen..." -ForegroundColor Cyan
foreach ($d in @($InstallDir, $BaseDir)) {
    if (-not (Test-Path $d)) {
        New-Item -ItemType Directory -Path $d -Force | Out-Null
        Write-Host "    Created: $d" -ForegroundColor Gray
    }
}

$pfxPath = Join-Path $InstallDir "appauth.pfx"
$keyPath = Join-Path $InstallDir "appauth.key"
$crtPath = Join-Path $InstallDir "appauth.crt"

# Robust gegen "PFX passt nicht zum Passwort": Die PFX MUSS aus demselben Schritt-1-Lauf
# stammen wie die gelesene credentials.txt (gleiche AppId + gleiches PFX-Passwort).
# Darum immer die *_private.pfx aus dem credentials-Ordner uebernehmen und eine evtl.
# veraltete appauth.pfx ueberschreiben. Das verhindert den Mismatch auf jeder Station.
if ($credsFile) {
    $credDir = Split-Path -Parent $credsFile.FullName
    $matchedPfx = Get-ChildItem -Path $credDir -Filter "*_private.pfx" -ErrorAction SilentlyContinue |
                  Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $matchedPfx) {
        $matchedPfx = Get-ChildItem -Path $credDir -Filter "*.pfx" -ErrorAction SilentlyContinue |
                      Sort-Object LastWriteTime -Descending | Select-Object -First 1
    }
    if ($matchedPfx) {
        attrib -r $pfxPath 2>$null
        Copy-Item -Path $matchedPfx.FullName -Destination $pfxPath -Force
        Write-Host "    PFX passend zur credentials.txt uebernommen: $($matchedPfx.Name)" -ForegroundColor Green
    }
}

if (-not (Test-Path $pfxPath)) {
    throw "PFX-Datei nicht gefunden unter $pfxPath und keine *_private.pfx neben der credentials.txt. Bitte den kompletten out\-Ordner (PFX + credentials.txt) von der Workstation rueberkopieren."
}
Write-Host "    OK PFX: $pfxPath" -ForegroundColor Green
#endregion

#region 2. SMTP2Graph Binary (Windows-Standalone-ZIP)
Write-Host "==> 2. SMTP2Graph Binary herunterladen..." -ForegroundColor Cyan
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

# Binary in $InstallDir suchen (rekursiv, falls schon entpackt)
# Im v1.1.5-ZIP heisst es 'smtp2graph-win-x64.exe' und liegt in 'dist/'.
# Aeltere/andere Releases koennten 'smtp2graph.exe' heissen.
function Find-Smtp2GraphBinary {
    param([string]$Root)
    if (-not (Test-Path $Root)) { return $null }
    $patterns = @("smtp2graph.exe", "smtp2graph-win*.exe", "smtp2graph*.exe")
    foreach ($p in $patterns) {
        $candidate = Get-ChildItem -Path $Root -Filter $p -Recurse -ErrorAction SilentlyContinue |
                     Where-Object { $_.Name -notmatch "^nssm" } |
                     Select-Object -First 1
        if ($candidate) { return $candidate.FullName }
    }
    return $null
}

$binaryPath = Find-Smtp2GraphBinary -Root $InstallDir

if ($binaryPath) {
    Write-Host "    Binary existiert bereits: $binaryPath" -ForegroundColor DarkGray
} else {
    try {
        $rel = Invoke-RestMethod -Uri "https://api.github.com/repos/SMTP2Graph/SMTP2Graph/releases/latest"

        # Bevorzugt smtp2graph-win-x64.zip (Standalone), Fallback SMTP2Graph-setup.zip
        $asset = $rel.assets | Where-Object { $_.name -match '^smtp2graph-win-x64.*\.zip$' } | Select-Object -First 1
        if (-not $asset) {
            $asset = $rel.assets | Where-Object { $_.name -like "*win-x64*.zip" } | Select-Object -First 1
        }
        if (-not $asset) {
            $asset = $rel.assets | Where-Object { $_.name -like "*setup*.zip" } | Select-Object -First 1
        }
        if (-not $asset) { throw "Kein passendes Windows-Asset im Release gefunden." }

        $zipDest = Join-Path $env:TEMP $asset.name
        Write-Host "    Lade: $($asset.name) ($([math]::Round($asset.size/1MB,1)) MB)..." -ForegroundColor DarkGray
        Invoke-WebRequest -Uri $asset.browser_download_url -OutFile $zipDest -UseBasicParsing
        Write-Host "    Download fertig, entpacke nach $InstallDir..." -ForegroundColor DarkGray

        # ZIP entpacken (Expand-Archive ist PS-nativ)
        Expand-Archive -Path $zipDest -DestinationPath $InstallDir -Force

        # Binary nach dem Entpacken suchen
        $binaryPath = Find-Smtp2GraphBinary -Root $InstallDir
        if (-not $binaryPath) {
            # Auch in Untergruppen schauen falls ZIP eine Subfolder-Struktur hat
            $extracted = Get-ChildItem -Path $InstallDir -Directory | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($extracted) {
                $binaryPath = Find-Smtp2GraphBinary -Root $extracted.FullName
            }
        }

        if (-not $binaryPath) {
            throw "smtp2graph.exe nach Entpacken nicht gefunden. ZIP-Inhalt manuell pruefen unter $InstallDir."
        }
        Write-Host "    OK Binary: $binaryPath" -ForegroundColor Green

        # Aufraeumen
        try { Remove-Item $zipDest -Force -ErrorAction SilentlyContinue } catch {}
    } catch {
        throw "Download fehlgeschlagen: $($_.Exception.Message). Manuell von https://github.com/SMTP2Graph/SMTP2Graph/releases/latest, dann ZIP nach $InstallDir entpacken und Skript nochmal ausfuehren."
    }
}
#endregion

#region 3. PFX -> PEM (PowerShell-7-native)
Write-Host "==> 3. PFX in PEM konvertieren..." -ForegroundColor Cyan
$pfxBytes = [System.IO.File]::ReadAllBytes($pfxPath)

function Try-LoadPfx {
    param([byte[]]$Bytes, [string]$Pwd)
    $sec = ConvertTo-SecureString $Pwd -AsPlainText -Force
    return New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(
        $Bytes, $sec,
        [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable
    )
}

function Find-MatchingCertInStore {
    param([string]$AppDisplayHint)
    # Sucht nach SMTP2Graph-Cert im LocalMachine + CurrentUser Store
    $stores = @("Cert:\LocalMachine\My", "Cert:\CurrentUser\My")
    foreach ($s in $stores) {
        $candidates = Get-ChildItem $s -ErrorAction SilentlyContinue |
            Where-Object {
                ($_.Subject -match "SMTP2Graph") -and
                $_.HasPrivateKey -and
                $_.NotAfter -gt (Get-Date)
            } | Sort-Object NotAfter -Descending
        if ($candidates) {
            return $candidates | Select-Object -First 1
        }
    }
    return $null
}

$cert = $null
$attempts = 0
$maxAttempts = 2

while (-not $cert -and $attempts -lt $maxAttempts) {
    $attempts++
    try {
        $cert = Try-LoadPfx -Bytes $pfxBytes -Pwd $PfxPassword
    } catch {
        if ($_.Exception.Message -notmatch "Netzwerkkennwort|network password|password is incorrect|wrong password") {
            throw "Unerwarteter Fehler beim PFX-Laden: $($_.Exception.Message)"
        }
        Write-Host "    PFX-Passwort passt nicht zur Datei $pfxPath" -ForegroundColor Red
        if ($attempts -lt $maxAttempts) {
            Write-Host "    Versuch $attempts von $maxAttempts. Korrektes Passwort eingeben (oder leer fuer Fallback):" -ForegroundColor Yellow
            $secure = Read-Host "    PFX-Passwort" -AsSecureString
            $tryPwd = [System.Net.NetworkCredential]::new("", $secure).Password
            if ([string]::IsNullOrWhiteSpace($tryPwd)) {
                # Leer -> direkt zu Fallback
                break
            }
            $PfxPassword = $tryPwd
        }
    }
}

# Fallback: Cert noch im Store? Re-Export anbieten
if (-not $cert) {
    Write-Host ""
    Write-Host "    PFX-Passwort kann nicht ermittelt werden." -ForegroundColor Red
    Write-Host "    Suche nach SMTP2Graph-Cert im Windows-Cert-Store..." -ForegroundColor Yellow

    $storeCert = Find-MatchingCertInStore
    if ($storeCert) {
        Write-Host ""
        Write-Host "    Cert im Store gefunden:" -ForegroundColor Green
        Write-Host "      Subject:    $($storeCert.Subject)" -ForegroundColor DarkGray
        Write-Host "      Thumbprint: $($storeCert.Thumbprint)" -ForegroundColor DarkGray
        Write-Host "      NotAfter:   $($storeCert.NotAfter.ToString('yyyy-MM-dd'))" -ForegroundColor DarkGray
        Write-Host "      Store:      $($storeCert.PSParentPath -replace '^.*::','')" -ForegroundColor DarkGray
        Write-Host ""
        Write-Host "    PFX neu exportieren mit frischem Passwort?" -ForegroundColor Yellow
        $confirm = Read-Host "    [J/n]"
        if ($confirm -notmatch "^[nN]") {
            # Neues Passwort generieren oder erfragen
            Write-Host "    Neues Passwort eingeben (leer = auto-generiert):" -ForegroundColor Yellow
            $secure = Read-Host "    Neues PFX-Passwort" -AsSecureString
            $newPwd = [System.Net.NetworkCredential]::new("", $secure).Password
            if ([string]::IsNullOrWhiteSpace($newPwd)) {
                $newPwd = "SMTP2Graph-$(Get-Random -Maximum 999999999)!"
                Write-Host "    Auto-generiert: $newPwd" -ForegroundColor Green
            }

            # Alte PFX wegsichern (falls jemand sie spaeter noch braucht)
            $backupPath = "$pfxPath.bak-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
            Copy-Item -Path $pfxPath -Destination $backupPath -Force
            Write-Host "    Alte PFX gesichert nach: $backupPath" -ForegroundColor DarkGray

            # Neuer Export
            $newSecure = ConvertTo-SecureString $newPwd -AsPlainText -Force
            Export-PfxCertificate -Cert $storeCert -FilePath $pfxPath -Password $newSecure -Force | Out-Null
            Write-Host "    Neue PFX geschrieben: $pfxPath" -ForegroundColor Green

            # Neuer Load-Versuch
            $pfxBytes = [System.IO.File]::ReadAllBytes($pfxPath)
            $cert = Try-LoadPfx -Bytes $pfxBytes -Pwd $newPwd
            $PfxPassword = $newPwd

            # State aktualisieren falls vorhanden (Wizard-Use-Case)
            $stateFile = Join-Path $PSScriptRoot "setup-state.json"
            if (Test-Path $stateFile) {
                try {
                    $st = Get-Content $stateFile -Raw | ConvertFrom-Json
                    $st.PfxPassword = $newPwd
                    $st | ConvertTo-Json -Depth 5 | Set-Content -Path $stateFile -Encoding UTF8
                    Write-Host "    setup-state.json aktualisiert." -ForegroundColor DarkGray
                } catch {}
            }

            # WICHTIG: aus dem Store exportiertes Cert ist nicht zwingend in der App-Reg!
            $publicCer = Join-Path $InstallDir "appauth-public.cer"
            Export-Certificate -Cert $storeCert -FilePath $publicCer -Force | Out-Null
            Write-Host ""
            Write-Host "    !!! ACHTUNG - Cert-App-Reg-Sync pruefen !!!" -ForegroundColor Red
            Write-Host "    Das aus dem Store geladene Cert (Thumbprint $($storeCert.Thumbprint))" -ForegroundColor Yellow
            Write-Host "    ist evtl. NICHT in der Entra-App-Registration registriert." -ForegroundColor Yellow
            Write-Host ""
            Write-Host "    Falls nach Test-Send 'AADSTS700027' kommt:" -ForegroundColor Yellow
            Write-Host "      1. $publicCer in Azure Portal hochladen" -ForegroundColor Gray
            Write-Host "         Microsoft Entra -> App registrations -> <App>" -ForegroundColor Gray
            Write-Host "         -> Certificates & secrets -> Upload certificate" -ForegroundColor Gray
            Write-Host "      2. Test-Send wiederholen (kein Replication-Lag bei Cert-Upload)" -ForegroundColor Gray
            Write-Host ""
        }
    } else {
        Write-Host "    Kein SMTP2Graph-Cert im Store gefunden." -ForegroundColor Red
        Write-Host ""
        Write-Host "    Optionen:" -ForegroundColor Yellow
        Write-Host "    1. PFX auf Workstation neu generieren:" -ForegroundColor White
        Write-Host "         .\00-Setup.ps1 -Reset      (Wizard von vorne)" -ForegroundColor Gray
        Write-Host "         oder:" -ForegroundColor Gray
        Write-Host "         .\01-EntraAppReg.ps1 -ForceRecreate" -ForegroundColor Gray
        Write-Host "    2. PFX vom urspruenglichen Workstation-Run nochmal kopieren" -ForegroundColor White
        throw "Kein gueltiges PFX-Passwort, kein Cert im Store fuer Re-Export."
    }
}

if (-not $cert) {
    throw "PFX konnte nicht geladen werden."
}

$thumbprint = $cert.Thumbprint
Write-Host "    Thumbprint: $thumbprint" -ForegroundColor Green

# Private Key (PKCS#8 PEM)
$rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
$keyBytes = $rsa.ExportPkcs8PrivateKey()
$keyB64 = [Convert]::ToBase64String($keyBytes, [Base64FormattingOptions]::InsertLineBreaks)
$keyPem = "-----BEGIN PRIVATE KEY-----`n$keyB64`n-----END PRIVATE KEY-----"

# Helper: bestehende, evtl. gehaertete/ReadOnly-Datei vor dem Schreiben entsperren.
# Repariert Hinterlassenschaften aelterer Laeufe (z.B. SYSTEM-only-ACL, ReadOnly),
# damit Re-Runs nie wieder an "Access denied" scheitern. SID-basiert -> locale-unabhaengig.
function Unlock-FileForWrite([string]$Path) {
    if (-not (Test-Path $Path)) { return }
    try { attrib -r -s -h $Path 2>$null | Out-Null } catch {}
    try { takeown /f $Path 2>$null | Out-Null } catch {}
    try { icacls $Path /reset 2>$null | Out-Null } catch {}
    try { icacls $Path /grant "*S-1-5-32-544:F" "$($env:USERNAME):F" 2>$null | Out-Null } catch {}
}

Unlock-FileForWrite $keyPath
[System.IO.File]::WriteAllText($keyPath, $keyPem)

# Cert (Public) in PEM
$certBytes = $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert)
$certB64 = [Convert]::ToBase64String($certBytes, [Base64FormattingOptions]::InsertLineBreaks)
$certPem = "-----BEGIN CERTIFICATE-----`n$certB64`n-----END CERTIFICATE-----"
Unlock-FileForWrite $crtPath
[System.IO.File]::WriteAllText($crtPath, $certPem)

# ACL haerten (SID statt Name -> locale-unabhaengig: S-1-5-18=SYSTEM, S-1-5-32-544=Administratoren)
icacls $keyPath /inheritance:r 2>&1 | Out-Null
icacls $keyPath /grant:r "*S-1-5-18:F" "*S-1-5-32-544:F" 2>&1 | Out-Null
Write-Host "    OK PEM-Dateien erstellt + ACL gehaertet" -ForegroundColor Green
#endregion

#region 4. SMTP-AUTH-Passwort generieren + config.yml
Write-Host "==> 4. config.yml erstellen unter $BaseDir..." -ForegroundColor Cyan

function New-StrongPassword {
    param([int]$Length = 32)
    -join ((33..126) | Get-Random -Count $Length | ForEach-Object {[char]$_})
}
# Nur generieren wenn nicht via Parameter / Read-Host gesetzt
if ([string]::IsNullOrWhiteSpace($SmtpAuthPassword)) {
    $SmtpAuthPassword = New-StrongPassword -Length 32
}
$smtpPwd = $SmtpAuthPassword

$configPath = Join-Path $BaseDir "config.yml"

$allowedFromYaml = ($AllowedFromList | ForEach-Object { "    - $_" }) -join "`n"
$userAllowedFromYaml = ($AllowedFromList | ForEach-Object { "        - $_" }) -join "`n"

$configContent = @"
# yaml-language-server: `$schema=https://raw.githubusercontent.com/SMTP2Graph/SMTP2Graph/main/config.schema.json
#
# SMTP2Graph Configuration
# Tenant: $TenantId
# App: $AppId
# Generiert: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')

mode: full

send:
  appReg:
    tenant: $TenantId
    id: $AppId
    certificate:
      thumbprint: $thumbprint
      privateKeyPath: $($keyPath -replace '\\','\\')
  retryLimit: 5
  retryInterval: 5

receive:
  port: $SmtpPort
  listenAddress: 0.0.0.0
  secure: false
  maxSize: 50m
  banner: $($env:COMPUTERNAME) SMTP2Graph

  requireAuth: true
  allowInsecureAuth: true

  users:
    - username: $SmtpAuthUser
      password: $smtpPwd
      allowedFrom:
$userAllowedFromYaml

  allowedFrom:
$allowedFromYaml

  rateLimit:
    duration: 60
    limit: 200

  authLimit:
    duration: 60
    limit: 10
"@

Unlock-FileForWrite $configPath
Set-Content -Path $configPath -Value $configContent -Encoding UTF8

# ACL auf config.yml (enthaelt Passwort!) - SID statt Name -> locale-unabhaengig
icacls $configPath /inheritance:r 2>&1 | Out-Null
icacls $configPath /grant:r "*S-1-5-18:F" "*S-1-5-32-544:F" 2>&1 | Out-Null
Write-Host "    OK config.yml: $configPath" -ForegroundColor Green
Write-Host "    SMTP-AUTH-Passwort: $smtpPwd" -ForegroundColor Yellow
#endregion

#region 5. NSSM + Service
Write-Host "==> 5. NSSM + Windows-Service einrichten..." -ForegroundColor Cyan
$nssmDir = Join-Path $InstallDir "nssm"
$nssmExe = Join-Path $nssmDir "nssm.exe"

if (-not (Test-Path $nssmExe)) {
    $nssmZip = Join-Path $env:TEMP "nssm.zip"
    # nssm.cc ist oefter nicht erreichbar; downloads.sourceforge.net liefert teils
    # eine HTML-Mirror-Auswahlseite statt der ZIP. Daher: archive.org zuerst (stabil),
    # dann nssm.cc, dann der DIREKTE sourceforge-Mirror-Host (kein Redirect-Splash).
    $nssmUrls = @(
        "https://web.archive.org/web/2024if_/https://nssm.cc/release/nssm-2.24.zip",
        "https://nssm.cc/release/nssm-2.24.zip",
        "https://master.dl.sourceforge.net/project/nssm.mirror/nssm-2.24.zip?viasf=1"
    )

    # Prueft, ob eine Datei wirklich ein ZIP ist (Magic Bytes "PK" = 0x50 0x4B).
    # Verhindert, dass eine HTML-Mirror-/Fehlerseite (>100KB) faelschlich als ZIP gilt.
    function Test-IsZip([string]$Path) {
        if (-not (Test-Path $Path)) { return $false }
        if ((Get-Item $Path).Length -lt 100KB) { return $false }
        try {
            $fs = [System.IO.File]::OpenRead($Path)
            try {
                $b0 = $fs.ReadByte(); $b1 = $fs.ReadByte()
                return ($b0 -eq 0x50 -and $b1 -eq 0x4B)
            } finally { $fs.Dispose() }
        } catch { return $false }
    }

    $downloaded = $false
    foreach ($url in $nssmUrls) {
        Write-Host "    Versuche NSSM-Download von: $url" -ForegroundColor DarkGray
        try {
            Invoke-WebRequest -Uri $url -OutFile $nssmZip -UseBasicParsing -MaximumRedirection 5 -ErrorAction Stop
            if (Test-IsZip $nssmZip) {
                $downloaded = $true
                Write-Host "    OK gueltige ZIP von $url" -ForegroundColor Green
                break
            } else {
                Write-Host "    Antwort ist keine gueltige ZIP (vermutlich Mirror-/HTML-Seite) - naechste Quelle" -ForegroundColor Yellow
                Remove-Item $nssmZip -Force -ErrorAction SilentlyContinue
            }
        } catch {
            Write-Host "    Fehlgeschlagen ($($_.Exception.Message.Trim().Split([Environment]::NewLine)[0]))" -ForegroundColor Yellow
        }
    }
    if (-not $downloaded) {
        Write-Host ""
        Write-Host "    NSSM konnte von keiner Quelle als gueltige ZIP geladen werden." -ForegroundColor Red
        Write-Host "    Manueller Workaround:" -ForegroundColor Yellow
        Write-Host "      1. Auf anderer Maschine herunterladen: https://nssm.cc/release/nssm-2.24.zip" -ForegroundColor Gray
        Write-Host "      2. ZIP nach $env:TEMP\nssm.zip kopieren (oder Pfad unten angeben)" -ForegroundColor Gray
        Write-Host "      3. Skript nochmal starten" -ForegroundColor Gray
        Write-Host ""
        $localPath = Read-Host "    Pfad zur lokal vorhandenen nssm-2.24.zip (leer = abbrechen)"
        if (-not [string]::IsNullOrWhiteSpace($localPath) -and (Test-Path $localPath)) {
            Copy-Item -Path $localPath -Destination $nssmZip -Force
            if (Test-IsZip $nssmZip) {
                $downloaded = $true
                Write-Host "    OK Lokale ZIP uebernommen" -ForegroundColor Green
            } else {
                throw "Angegebene Datei ist keine gueltige ZIP (PK-Header fehlt): $localPath"
            }
        } else {
            throw "NSSM-Download fehlgeschlagen, keine lokale ZIP angegeben."
        }
    }

    $nssmExtract = Join-Path $env:TEMP "nssm-extract"
    Remove-Item $nssmExtract -Recurse -Force -ErrorAction SilentlyContinue
    try {
        Expand-Archive -Path $nssmZip -DestinationPath $nssmExtract -Force -ErrorAction Stop
    } catch {
        throw "Entpacken der NSSM-ZIP fehlgeschlagen ($nssmZip - beschaedigt/keine ZIP). Loeschen und neu laden: Remove-Item '$nssmZip'"
    }
    $found = Get-ChildItem $nssmExtract -Recurse -Filter "nssm.exe" |
        Where-Object { $_.FullName -like "*win64*" } | Select-Object -First 1
    if (-not $found) { throw "NSSM x64 binary nicht gefunden." }
    New-Item -ItemType Directory -Path $nssmDir -Force | Out-Null
    Copy-Item $found.FullName -Destination $nssmExe -Force
    Remove-Item $nssmZip,$nssmExtract -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "    OK NSSM: $nssmExe" -ForegroundColor Green
}

# Existing service entfernen (idempotent)
$existing = Get-Service -Name "SMTP2Graph" -ErrorAction SilentlyContinue
if ($existing) {
    Stop-Service -Name "SMTP2Graph" -Force -ErrorAction SilentlyContinue
    & $nssmExe remove SMTP2Graph confirm 2>&1 | Out-Null
    Start-Sleep -Seconds 2
}

# Service installieren mit baseDir
& $nssmExe install SMTP2Graph $binaryPath "--baseDir=`"$BaseDir`"" | Out-Null
& $nssmExe set SMTP2Graph Start SERVICE_AUTO_START | Out-Null
& $nssmExe set SMTP2Graph AppStdout (Join-Path $InstallDir "service-stdout.log") | Out-Null
& $nssmExe set SMTP2Graph AppStderr (Join-Path $InstallDir "service-stderr.log") | Out-Null
& $nssmExe set SMTP2Graph AppRotateFiles 1 | Out-Null
& $nssmExe set SMTP2Graph AppRotateBytes 10485760 | Out-Null
& $nssmExe set SMTP2Graph Description "SMTP2Graph - SMTP relay to Microsoft 365 Graph API" | Out-Null

& $nssmExe start SMTP2Graph | Out-Null
Start-Sleep -Seconds 3

$svc = Get-Service -Name SMTP2Graph
Write-Host "    Service Status: $($svc.Status)" -ForegroundColor $(if ($svc.Status -eq "Running") { "Green" } else { "Red" })
#endregion

#region 6. Firewall
Write-Host "==> 6. Windows-Firewall fuer Port $SmtpPort oeffnen..." -ForegroundColor Cyan
$ruleName = "SMTP2Graph - SMTP $SmtpPort"
if (-not (Get-NetFirewallRule -DisplayName $ruleName -ErrorAction SilentlyContinue)) {
    New-NetFirewallRule `
        -DisplayName $ruleName `
        -Direction Inbound -Action Allow `
        -Protocol TCP -LocalPort $SmtpPort `
        -Profile Domain,Private `
        -Description "SMTP2Graph inbound on port $SmtpPort" | Out-Null
    Write-Host "    OK Firewall-Regel erstellt" -ForegroundColor Green
} else {
    Write-Host "    Firewall-Regel existiert bereits." -ForegroundColor DarkGray
}
#endregion

#region 7. Verifikation + Uebergabe-Doku
Write-Host "==> 7. Verifikation..." -ForegroundColor Cyan
$test = Test-NetConnection -ComputerName localhost -Port $SmtpPort -InformationLevel Quiet -WarningAction SilentlyContinue
if ($test) {
    Write-Host "    OK Port $SmtpPort lauscht lokal" -ForegroundColor Green
} else {
    Write-Host "    WARNUNG: Port $SmtpPort lauscht nicht." -ForegroundColor Yellow
    Write-Host "    Logs pruefen: $InstallDir\service-stderr.log und $BaseDir\logs\" -ForegroundColor DarkGray
}

# Uebergabe-Datei
$handoverPath = Join-Path $BaseDir "Legacy-App-mail-config.txt"
$handoverLines = @()
$handoverLines += "========================================================"
$handoverLines += "SMTP2Graph - Konfiguration fuer Legacy-App"
$handoverLines += "========================================================"
$handoverLines += "Erstellt:           $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
$handoverLines += "Server (intern):    $($env:COMPUTERNAME)"
$handoverLines += ""
$handoverLines += "SMTP-Einstellungen fuer die Legacy-App"
$handoverLines += "  Host:             $($env:COMPUTERNAME)"
$handoverLines += "  Port:             $SmtpPort"
$handoverLines += "  Encryption:       None (STARTTLS optional)"
$handoverLines += "  Auth-Methode:     SMTP AUTH (PLAIN/LOGIN)"
$handoverLines += "  Username:         $SmtpAuthUser"
$handoverLines += "  Password:         $smtpPwd"
$handoverLines += ""
$handoverLines += "Erlaubte From-Adressen"
foreach ($f in $AllowedFromList) { $handoverLines += "  - $f" }
$handoverLines += ""
$handoverLines += "Limits"
$handoverLines += "  Max Connections:  200/Minute"
$handoverLines += "  Max Auth-Fails:   10/Minute (Brute-Force-Schutz)"
$handoverLines += "  Max Message-Size: 50 MB"
$handoverLines += ""
$handoverLines += "Backend"
$handoverLines += "  Microsoft Graph API (Mail.Send) -> Exchange Online"
$handoverLines += "  TenantId:         $TenantId"
$handoverLines += "  AppId:            $AppId"
$handoverLines += "  Cert-Thumbprint:  $thumbprint"
$handoverLines += "  Cert NotAfter:    $($cert.NotAfter.ToString('yyyy-MM-dd HH:mm'))"
$handoverLines += ""
$handoverLines += "WICHTIG"
$handoverLines += "  Passwort sicher uebertragen (1Password / Passwort-Manager)"
$handoverLines += "  ApplicationAccessPolicy braucht bis zu 60min Replikations-Zeit"
$handoverLines += "  Erste Test-Mail erst nach ~1h nach Policy-Erstellung"
$handoverLines += "========================================================"

Set-Content -Path $handoverPath -Value ($handoverLines -join "`r`n") -Encoding UTF8

# ----- Ausfuehrliche Setup-Dokumentation (Markdown) -----
$senderDomain = if ($AllowedFromList -and $AllowedFromList.Count -gt 0 -and $AllowedFromList[0] -match '@(.+)$') { $matches[1] } else { '<kunden-domain>' }
$mailboxRows  = ($AllowedFromList | ForEach-Object { "| $_ |" }) -join "`r`n"
$docPath = Join-Path $BaseDir ("SMTP2Graph-Dokumentation_{0}_{1}.md" -f $env:COMPUTERNAME, (Get-Date -Format 'yyyy-MM-dd'))
$doc = @"
# SMTP2Graph - Setup-Dokumentation

Server:   $($env:COMPUTERNAME)
Erstellt: $(Get-Date -Format 'yyyy-MM-dd HH:mm')
Dienst:   SMTP2Graph ($($svc.Status))

## 1. Credentials / Zugangsdaten

### SMTP-Relay (fuer die Legacy-App)

| Feld | Wert |
|---|---|
| Host | $($env:COMPUTERNAME) |
| Port | $SmtpPort |
| Verschluesselung | None (STARTTLS optional) |
| Auth | SMTP AUTH (PLAIN/LOGIN) |
| Username | $SmtpAuthUser |
| Passwort | $smtpPwd |

### Backend (Microsoft 365 / Graph)

| Feld | Wert |
|---|---|
| TenantId | $TenantId |
| AppId (Client) | $AppId |
| Cert-Thumbprint | $thumbprint |
| Cert gueltig bis | $($cert.NotAfter.ToString('yyyy-MM-dd')) |
| Graph-Permission | Mail.Send (Application) |
| Scope | ApplicationAccessPolicy (RestrictAccess) auf Gruppe smtp2graph-senders@$senderDomain |

Hinweis: Passwort und Zertifikat sind sensibel - nur ueber Passwort-Manager / verschluesselt weitergeben.

## 2. Konfigurierte Absender (Postfaecher)

Nur diese Postfaecher duerfen ueber den Relay als FROM senden
(Mitglieder der Security-Group smtp2graph-senders@$senderDomain):

| Postfach |
|---|
$mailboxRows

Absender hinzufuegen / entfernen (EXO-PowerShell; danach bis 60min Replikation):

    Add-DistributionGroupMember    -Identity smtp2graph-senders@$senderDomain -Member neu@$senderDomain
    Remove-DistributionGroupMember -Identity smtp2graph-senders@$senderDomain -Member alt@$senderDomain

Zusaetzlich die FROM-Adresse in der config.yml (Abschnitt allowedFrom) ergaenzen und Dienst neu starten.

## 3. Dienst und Pfade

| Was | Pfad / Wert |
|---|---|
| Windows-Dienst | SMTP2Graph (Autostart) |
| Binary | $binaryPath |
| Config | $configPath |
| Key / Cert | $InstallDir\appauth.key , $InstallDir\appauth.crt |
| Service-Logs | $InstallDir\service-stdout.log , service-stderr.log |
| SMTP2Graph-Logs | $BaseDir\logs\ |

Dienst-Steuerung:

    Restart-Service SMTP2Graph
    Get-Service SMTP2Graph

## 4. Limits

- Max Connections: 200/Minute
- Max Auth-Fehler: 10/Minute (Brute-Force-Schutz)
- Max Message-Size: 50 MB

## 5. Renewal

- Zertifikat laeuft am $($cert.NotAfter.ToString('yyyy-MM-dd')) ab (5 Jahre Gueltigkeit).
- Erneuern: 01-EntraAppReg.ps1 -ForceRecreate (Workstation), dann 03-ServerInstall.ps1 erneut (deployt neue PEM auf den Server).
"@
Unlock-FileForWrite $docPath
Set-Content -Path $docPath -Value $doc -Encoding UTF8
# Doku enthaelt Passwort -> ACL haerten (SID, locale-unabhaengig)
icacls $docPath /inheritance:r 2>&1 | Out-Null
icacls $docPath /grant:r "*S-1-5-18:F" "*S-1-5-32-544:F" 2>&1 | Out-Null

Write-Host ""
Write-Host "====================================================" -ForegroundColor Cyan
Write-Host "   Schritt 3 von 3 FERTIG - Server-Installation" -ForegroundColor Cyan
Write-Host "====================================================" -ForegroundColor Cyan

Write-Host ""
Write-Host "Service:        SMTP2Graph ($($svc.Status))" -ForegroundColor Green
Write-Host "Port:           $SmtpPort"
Write-Host "Auth-User:      $SmtpAuthUser" -ForegroundColor Green
Write-Host "Auth-Password:  $smtpPwd" -ForegroundColor Yellow
Write-Host ""
Write-Host "Uebergabe-Doku: $handoverPath" -ForegroundColor Green
Write-Host "Service-Logs:   $InstallDir\service-stdout.log" -ForegroundColor DarkGray
Write-Host "                $InstallDir\service-stderr.log" -ForegroundColor DarkGray
Write-Host "SMTP2Graph-Logs: $BaseDir\logs\" -ForegroundColor DarkGray
Write-Host ""
Write-Host "TEST (in ~30-60min nach Policy-Erstellung, sonst noch Replikations-Lag):" -ForegroundColor Yellow
Write-Host "  Siehe troubleshooting.md, Section 'Test-Send aus PowerShell'" -ForegroundColor DarkGray
Write-Host "====================================================" -ForegroundColor Cyan
#endregion

#region 8. Optionaler Test-Send
$testScript = Join-Path $PSScriptRoot "Test-SmtpRelay.ps1"
if (Test-Path $testScript) {
    Write-Host ""
    Write-Host "Test-Send jetzt direkt ausfuehren?" -ForegroundColor Yellow
    Write-Host "  (Vor Ablauf des ApplicationAccessPolicy-Lag von 30-60min wird der SMTP-Dialog" -ForegroundColor DarkGray
    Write-Host "   funktionieren, aber Graph-API gibt evtl. 'Access denied' zurueck - das ist OK)" -ForegroundColor DarkGray
    $doTest = Read-Host "  [J/n]"
    if ($doTest -notmatch "^[nN]") {
        Write-Host "  Empfaenger-Adresse fuer Test-Mail (eigene Test-Adresse, kein Kunden-Postfach):" -ForegroundColor Yellow
        $rcpt = Read-Host "  TO"
        if (-not [string]::IsNullOrWhiteSpace($rcpt)) {
            try {
                & $testScript `
                    -SmtpHost "localhost" `
                    -SmtpPort $SmtpPort `
                    -SmtpUser $SmtpAuthUser `
                    -SmtpPassword $SmtpAuthPassword `
                    -From $AllowedFromList[0] `
                    -To $rcpt `
                    -InstallDir $InstallDir `
                    -BaseDir $BaseDir `
                    -WatchLog
            } catch {
                Write-Host ""
                Write-Host "Test-Send fehlgeschlagen: $($_.Exception.Message)" -ForegroundColor Red
                Write-Host "Manueller Re-Test: .\Test-SmtpRelay.ps1" -ForegroundColor Yellow
            }
        } else {
            Write-Host "  Kein Empfaenger angegeben - Test uebersprungen." -ForegroundColor Yellow
        }
    } else {
        Write-Host ""
        Write-Host "Test uebersprungen. Spaeter manuell:" -ForegroundColor DarkGray
        Write-Host "  .\Test-SmtpRelay.ps1" -ForegroundColor Gray
    }
}
#endregion

# NSSM und andere native Tools hinterlassen oft $LASTEXITCODE != 0 auch bei Erfolg.
# Wenn wir hier ankommen, ist alles ok -> Exit-Code explizit auf 0 setzen.
$global:LASTEXITCODE = 0
exit 0
