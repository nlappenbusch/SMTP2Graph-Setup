<#
.SYNOPSIS
    SMTP2Graph Master-Setup-Wizard. Fragt was er braucht und ruft Skript 01/02/03 auf.

.DESCRIPTION
    Einstiegspunkt fuer SMTP2Graph-Installation. Statt drei Skripte einzeln aufzurufen,
    laeuft hier alles ueber einen Wizard. Speichert Zwischenstand in setup-state.json
    so dass nach erforderlichem PS-Session-Wechsel und Server-Transfer einfach
    weitergemacht werden kann.

.PARAMETER Step
    Manuell springen: 1 (Workstation App-Reg), 2 (Workstation EXO), 3 (Server).
    Ohne -Step: Wizard detektiert aus setup-state.json wo's weitergeht.

.PARAMETER Reset
    setup-state.json loeschen und von vorne anfangen.

.EXAMPLE
    .\00-Setup.ps1
    Wizard ohne Parameter - fragt was zu tun ist.

.EXAMPLE
    .\00-Setup.ps1 -Step 3
    Direkt auf Schritt 3 springen (z.B. auf dem Ziel-Server).

.NOTES
    Pro Schritt:
    - Schritt 1 (Workstation): Entra App-Reg, Cert, Mail.Send
    - Schritt 2 (NEUE Workstation-Session): Dist-Group, ApplicationAccessPolicy
    - Schritt 3 (Ziel-Server): Binary, PEM, config.yml, NSSM-Service, Firewall

    Zwischen Schritt 2 und 3: setup-state.json + PFX zum Ziel-Server kopieren.
#>
param(
    [ValidateSet(0,1,2,3)]
    [int]$Step = 0,
    [switch]$Reset
)

$ErrorActionPreference = "Stop"

# ------------------------------------------------------------------
# Self-Elevation auf PS 7
# ------------------------------------------------------------------
if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host "Aktuelle PS-Version: $($PSVersionTable.PSVersion) - benoetigt wird 7+." -ForegroundColor Yellow
    $pwsh = Get-Command pwsh -ErrorAction SilentlyContinue
    if (-not $pwsh) {
        Write-Host "pwsh (PowerShell 7) ist nicht installiert." -ForegroundColor Red
        Write-Host "  Installation:  winget install --id Microsoft.PowerShell" -ForegroundColor Yellow
        Write-Host "  Oder direkter Download:  https://aka.ms/powershell" -ForegroundColor Yellow
        throw "PowerShell 7 fehlt."
    }
    Write-Host "Re-launching in pwsh..." -ForegroundColor Cyan
    $argList = @("-NoLogo","-NoProfile","-File", $PSCommandPath)
    foreach ($k in $PSBoundParameters.Keys) {
        $v = $PSBoundParameters[$k]
        if ($v -is [switch]) { if ($v.IsPresent) { $argList += "-$k" } }
        else                 { $argList += "-$k"; $argList += "$v" }
    }
    & $pwsh.Source @argList
    exit $LASTEXITCODE
}

$ScriptDir  = $PSScriptRoot
$StateFile  = Join-Path $ScriptDir "setup-state.json"
$OutDir     = Join-Path $ScriptDir "out"
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }

if ($Reset -and (Test-Path $StateFile)) {
    Remove-Item $StateFile -Force
    Write-Host "setup-state.json geloescht." -ForegroundColor Yellow
}

function Read-State {
    if (Test-Path $StateFile) {
        return Get-Content $StateFile -Raw | ConvertFrom-Json
    }
    return [PSCustomObject]@{
        Step1Done = $false; Step2Done = $false; Step3Done = $false
        AppDisplayName = $null; ServerName = $null
        TenantId = $null; AppId = $null
        CertThumbprint = $null; CertNotAfter = $null
        PfxPath = $null; PfxPassword = $null
        CredentialsFile = $null
        SenderGroupDomain = $null
        AllowedMailboxes = @()
        SmtpAuthUser = $null
        SmtpAuthPassword = $null
        CreatedAt = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
        Notes = ""
    }
}

function Write-State {
    param($State)
    # AllowedMailboxes immer als Array serialisieren (ConvertTo-Json
    # macht aus einem ein-elementigen Array sonst einen einzelnen String).
    if ($State.AllowedMailboxes) {
        $State.AllowedMailboxes = @($State.AllowedMailboxes)
    }
    $json = $State | ConvertTo-Json -Depth 5
    # PowerShell 5.x serialisiert ein-elementige Arrays manchmal trotzdem als String.
    # Pruefen und reparieren falls noetig.
    if ($State.AllowedMailboxes -and $State.AllowedMailboxes.Count -eq 1) {
        $single = $State.AllowedMailboxes[0]
        # Regex: ersetze '"AllowedMailboxes": "wert"' durch '"AllowedMailboxes": ["wert"]'
        $escaped = [Regex]::Escape($single)
        $json = $json -replace "(`"AllowedMailboxes`":\s*)`"$escaped`"", "`$1[`"$single`"]"
    }
    Set-Content -Path $StateFile -Value $json -Encoding UTF8
}

function Show-Header {
    param([string]$Title)
    Write-Host ""
    Write-Host "==========================================================" -ForegroundColor Cyan
    Write-Host "  $Title" -ForegroundColor Cyan
    Write-Host "==========================================================" -ForegroundColor Cyan
}

function Ask {
    param([string]$Prompt, [string]$Default)
    if ($Default) {
        $r = Read-Host "$Prompt [$Default]"
        if ([string]::IsNullOrWhiteSpace($r)) { return $Default } else { return $r }
    } else {
        return Read-Host $Prompt
    }
}

function Ask-Mailbox-List {
    param([string[]]$Existing)
    if ($Existing -and $Existing.Count -gt 0) {
        Write-Host "Bisherige Liste:" -ForegroundColor DarkGray
        $Existing | ForEach-Object { Write-Host "  - $_" -ForegroundColor DarkGray }
        $r = Read-Host "Beibehalten? [J/n]"
        if ($r -notmatch "^[nN]") { return $Existing }
    }
    Write-Host "Mailbox-Adressen eingeben (eine pro Zeile, leer = fertig):" -ForegroundColor Yellow
    $list = @()
    while ($true) {
        $line = Read-Host "  #$($list.Count + 1)"
        if ([string]::IsNullOrWhiteSpace($line)) { break }
        $list += $line.Trim()
    }
    return $list
}

# ------------------------------------------------------------------
# Schritt-Detection
# ------------------------------------------------------------------
$state = Read-State

if ($Step -eq 0) {
    if (-not $state.Step1Done)      { $Step = 1 }
    elseif (-not $state.Step2Done)  { $Step = 2 }
    elseif (-not $state.Step3Done)  { $Step = 3 }
    else {
        Show-Header "SMTP2Graph Setup - bereits abgeschlossen"
        Write-Host "Alle drei Schritte sind erledigt." -ForegroundColor Green
        Write-Host "Status-Datei: $StateFile" -ForegroundColor DarkGray
        Write-Host ""
        Write-Host "Optionen:" -ForegroundColor Yellow
        Write-Host "  .\00-Setup.ps1 -Reset            # Wizard von vorne starten" -ForegroundColor Gray
        Write-Host "  .\00-Setup.ps1 -Step 1           # Schritt 1 nochmal (ggf. -ForceRecreate)" -ForegroundColor Gray
        Write-Host "  .\00-Setup.ps1 -Step 3           # Server-Install nochmal" -ForegroundColor Gray
        return
    }
}

# ------------------------------------------------------------------
# Schritt 1: Entra App-Registration (auf Workstation)
# ------------------------------------------------------------------
if ($Step -eq 1) {
    Show-Header "Schritt 1 von 3 - Entra App-Registration"
    Write-Host "Was passiert: Self-Signed-Cert + App-Reg in Entra + Mail.Send-Permission + Admin Consent." -ForegroundColor DarkGray
    Write-Host "Voraussetzungen: Global Admin / App Admin im Ziel-Tenant." -ForegroundColor DarkGray
    Write-Host ""

    $state.ServerName     = Ask "Servername der den SMTP-Relay hosten wird (z.B. RELAY-SRV-01)" $state.ServerName
    $state.AppDisplayName = "SMTP2Graph - $($state.ServerName)"
    Write-Host "  -> AppDisplayName: $($state.AppDisplayName)" -ForegroundColor Green
    Write-Host ""

    Write-State $state

    # Skript 01 aufrufen
    $script1 = Join-Path $ScriptDir "01-EntraAppReg.ps1"
    & $script1 -AppDisplayName $state.AppDisplayName -CertPathRoot $OutDir
    # NSSM/native Tools setzen LASTEXITCODE oft auch bei Erfolg.
    # Wir vertrauen auf Exceptions (durch $ErrorActionPreference="Stop") statt Exit-Codes.

    # Werte aus credentials.txt auslesen und in State schreiben
    $credsFile = Get-ChildItem -Path $OutDir -Filter "*_credentials.txt" |
                 Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($credsFile) {
        $txt = Get-Content $credsFile.FullName -Raw
        if ($txt -match "TenantId:\s+([0-9a-f-]+)")            { $state.TenantId       = $Matches[1] }
        if ($txt -match "AppId / ClientId:\s+([0-9a-f-]+)")    { $state.AppId          = $Matches[1] }
        if ($txt -match "Thumbprint:\s+([0-9A-F]+)")           { $state.CertThumbprint = $Matches[1] }
        if ($txt -match "NotAfter:\s+(\S+\s+\S+)")             { $state.CertNotAfter   = $Matches[1] }
        if ($txt -match "PFX \(Private\):\s+(.+?)$")           { $state.PfxPath        = $Matches[1].Trim() }
        if ($txt -match "PFX-Passwort:\s+(\S+)")               { $state.PfxPassword    = $Matches[1] }
        $state.CredentialsFile = $credsFile.FullName
    }

    $state.Step1Done = $true
    Write-State $state

    Show-Header "Schritt 1 fertig"
    Write-Host "Naechster Schritt:" -ForegroundColor Yellow
    Write-Host "  1. Diese PS-Session SCHLIESSEN (DLL-Konflikt mit EXO!)" -ForegroundColor White
    Write-Host "  2. NEUE PowerShell 7 oeffnen" -ForegroundColor White
    Write-Host "  3. cd $ScriptDir" -ForegroundColor White
    Write-Host "  4. .\00-Setup.ps1" -ForegroundColor White
    Write-Host ""
    Write-Host "(Der Wizard erkennt automatisch dass Schritt 1 done ist und macht bei 2 weiter.)" -ForegroundColor DarkGray
    return
}

# ------------------------------------------------------------------
# Schritt 2: Exchange Policy (auf Workstation, NEUE Session)
# ------------------------------------------------------------------
if ($Step -eq 2) {
    Show-Header "Schritt 2 von 3 - Exchange Distribution Group + AccessPolicy"
    Write-Host "Was passiert: Mail-enabled Security Group + ApplicationAccessPolicy fuer Mail.Send-Scope." -ForegroundColor DarkGray
    Write-Host ""

    if (Get-Module Microsoft.Graph*) {
        Write-Host "Microsoft.Graph-Module sind in dieser Session noch geladen!" -ForegroundColor Red
        Write-Host "Bitte schliesse diese Session und oeffne eine NEUE PowerShell." -ForegroundColor Red
        throw "PS-Session-Wechsel noetig."
    }

    if (-not $state.AppId) {
        $state.AppId = Ask "AppId aus Schritt 1 (Application/Client-ID)" $state.AppId
    }

    $state.SenderGroupDomain = Ask "Kunden-Domain fuer Sender-Group (z.B. kunde.tld)" $state.SenderGroupDomain
    $state.AllowedMailboxes  = Ask-Mailbox-List $state.AllowedMailboxes
    Write-State $state

    $script2 = Join-Path $ScriptDir "02-ExchangePolicy.ps1"
    & $script2 -AppId $state.AppId -SenderGroupDomain $state.SenderGroupDomain -AllowedMailboxes $state.AllowedMailboxes
    # Auf Exceptions vertrauen (NSSM/native Tools setzen LASTEXITCODE oft auch bei Erfolg)

    $state.Step2Done = $true
    Write-State $state

    Show-Header "Schritt 2 fertig"
    Write-Host "Naechster Schritt - TRANSFER zum Ziel-Server:" -ForegroundColor Yellow
    Write-Host "  Diese Dateien sicher zum Ziel-Server '$($state.ServerName)' kopieren:" -ForegroundColor White
    Write-Host "    - $($state.PfxPath)" -ForegroundColor Cyan
    Write-Host "    - $StateFile" -ForegroundColor Cyan
    Write-Host "    - $($state.CredentialsFile)" -ForegroundColor Cyan
    Write-Host "    - 00-Setup.ps1, 03-ServerInstall.ps1 (das ganze Setup-Pack-Verzeichnis)" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "  Auf dem Ziel-Server (als Administrator):" -ForegroundColor White
    Write-Host "    .\00-Setup.ps1" -ForegroundColor Green
    Write-Host ""
    Write-Host "  Der Wizard springt automatisch zu Schritt 3." -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "  WICHTIG: Erst 30-60 Minuten warten nach Schritt 2 bevor erster Test-Send!" -ForegroundColor Yellow
    Write-Host "  (ApplicationAccessPolicy braucht so lange bis Microsoft-Graph-Cache aktiv ist)" -ForegroundColor Yellow
    return
}

# ------------------------------------------------------------------
# Schritt 3: Server-Installation (auf Ziel-Server)
# ------------------------------------------------------------------
if ($Step -eq 3) {
    Show-Header "Schritt 3 von 3 - SMTP2Graph Server-Installation"
    Write-Host "Was passiert: Binary + PEM-Konvertierung + config.yml + NSSM-Service + Firewall." -ForegroundColor DarkGray
    Write-Host ""

    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) {
        throw "Schritt 3 braucht Administrator-Rechte. Bitte PowerShell als Admin starten."
    }

    # Wenn State leer ist (z.B. neuer Server ohne Wizard-Vorhistorie):
    if (-not $state.TenantId)     { $state.TenantId     = Ask "TenantId (GUID, aus credentials.txt)" $state.TenantId }
    if (-not $state.AppId)        { $state.AppId        = Ask "AppId (GUID, aus credentials.txt)"    $state.AppId }
    if (-not $state.PfxPassword)  {
        $sec = Read-Host "PFX-Passwort (aus credentials.txt)" -AsSecureString
        $state.PfxPassword = [System.Net.NetworkCredential]::new("", $sec).Password
    }
    if (-not $state.AllowedMailboxes -or $state.AllowedMailboxes.Count -eq 0) {
        $state.AllowedMailboxes = Ask-Mailbox-List @()
    }
    $state.SmtpAuthUser = Ask "SMTP-AUTH Username fuer Legacy-App (z.B. smtp-relay-user oder kundenspezifisch)" $state.SmtpAuthUser

    if (-not $state.SmtpAuthPassword) {
        Write-Host "SMTP-AUTH Passwort fuer Legacy-App" -ForegroundColor Yellow
        Write-Host "  Leer lassen fuer auto-generiertes 32-Zeichen-Passwort" -ForegroundColor DarkGray
        $sec = Read-Host "  Passwort" -AsSecureString
        $tmp = [System.Net.NetworkCredential]::new("", $sec).Password
        if ([string]::IsNullOrWhiteSpace($tmp)) {
            # Skript 03 generiert dann selbst eins
            $state.SmtpAuthPassword = $null
        } else {
            $state.SmtpAuthPassword = $tmp
        }
    }

    Write-State $state

    # PFX-Datei muss auf dem Server liegen - mit mehreren Auto-Detect-Quellen
    $defaultPfxDest = "C:\Program Files\SMTP2Graph\appauth.pfx"
    if (-not (Test-Path $defaultPfxDest)) {
        Write-Host "PFX-Datei fehlt unter $defaultPfxDest - suche Quelle..." -ForegroundColor Yellow

        # Such-Reihenfolge: State-Pfad, out/-Verzeichnis, ScriptRoot direkt, uebliche Drop-Pfade
        $candidates = @()
        if ($state.PfxPath -and (Test-Path $state.PfxPath)) { $candidates += $state.PfxPath }
        $searchDirs = @($OutDir, $ScriptDir, "C:\Temp", "C:\temp") | Where-Object { Test-Path $_ }
        foreach ($d in $searchDirs) {
            $found = Get-ChildItem -Path $d -Filter "*.pfx" -ErrorAction SilentlyContinue |
                     Sort-Object LastWriteTime -Descending
            foreach ($f in $found) { $candidates += $f.FullName }
        }

        $src = $null
        if ($candidates.Count -gt 0) {
            $autoFound = $candidates | Select-Object -First 1
            Write-Host "  Gefunden: $autoFound" -ForegroundColor Green
            if ($candidates.Count -gt 1) {
                Write-Host "  Weitere Kandidaten:" -ForegroundColor DarkGray
                $candidates | Select-Object -Skip 1 -First 5 | ForEach-Object {
                    Write-Host "    - $_" -ForegroundColor DarkGray
                }
            }
            $confirm = Read-Host "  Diese PFX verwenden? [J/n]"
            if ($confirm -notmatch "^[nN]") {
                $src = $autoFound
            }
        }

        if (-not $src) {
            $src = Ask "Pfad zur PFX (z.B. C:\Temp\auth.pfx oder UNC-Pfad)" $state.PfxPath
            if (-not (Test-Path $src)) { throw "PFX-Quelle nicht gefunden: $src" }
        }

        if (-not (Test-Path "C:\Program Files\SMTP2Graph")) {
            New-Item -ItemType Directory -Path "C:\Program Files\SMTP2Graph" -Force | Out-Null
        }
        Copy-Item -Path $src -Destination $defaultPfxDest -Force
        Write-Host "  PFX kopiert: $src -> $defaultPfxDest" -ForegroundColor Green
    }

    $script3 = Join-Path $ScriptDir "03-ServerInstall.ps1"
    $args = @{
        TenantId         = $state.TenantId
        AppId            = $state.AppId
        PfxPassword      = $state.PfxPassword
        AllowedFromList  = $state.AllowedMailboxes
        SmtpAuthUser     = $state.SmtpAuthUser
    }
    if ($state.SmtpAuthPassword) { $args.SmtpAuthPassword = $state.SmtpAuthPassword }

    & $script3 @args
    # Auf Exceptions vertrauen (NSSM/native Tools setzen LASTEXITCODE oft auch bei Erfolg)

    $state.Step3Done = $true
    Write-State $state

    Show-Header "Setup KOMPLETT"
    Write-Host "Alle drei Schritte sind erledigt." -ForegroundColor Green
    Write-Host ""
    Write-Host "WICHTIG vor produktivem Einsatz:" -ForegroundColor Yellow
    Write-Host "  - ApplicationAccessPolicy braucht bis zu 60min bis Mail.Send funktioniert" -ForegroundColor White
    Write-Host "  - Test-Send: siehe troubleshooting.md, Quick-Reference" -ForegroundColor White
    Write-Host "  - Handover-Doku fuer Legacy-App: C:\ProgramData\SMTP2Graph\Legacy-App-mail-config.txt" -ForegroundColor White
    Write-Host ""
    Write-Host "Renewal-Reminder eintragen: Cert laeuft am $($state.CertNotAfter) ab." -ForegroundColor Yellow
    return
}
