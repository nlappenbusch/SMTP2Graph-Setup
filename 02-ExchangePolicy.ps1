<#
.SYNOPSIS
    SMTP2Graph Setup Schritt 2 von 3: Distribution Group + ApplicationAccessPolicy.

    Im Ziel-M365-Tenant:
    - Mail-enabled Security Group fuer erlaubte Sender-Mailboxen
    - ApplicationAccessPolicy scoped die App auf nur diese Mailboxen
    - Verifikation per Test-ApplicationAccessPolicy

    Idempotent: kann mehrfach laufen ohne Duplikate.

.VORAUSSETZUNGEN
    - NEUE PowerShell 7+ Session (Microsoft.Graph aus Schritt 1 nicht mehr geladen!)
    - ExchangeOnlineManagement PowerShell-Modul (wird automatisch installiert wenn fehlt)
    - Global Admin oder Exchange Administrator Rechte
    - Sender-Mailboxen muessen vor diesem Skript existieren

.PARAMETER AppId
    Application (Client) ID aus Schritt 1 (siehe credentials.txt).

.PARAMETER SenderGroupAlias
    Alias fuer die Security Group. Default "smtp2graph-senders".

.PARAMETER SenderGroupDomain
    Domain fuer die Group SMTP-Adresse. z.B. "kunde.tld"

.PARAMETER AllowedMailboxes
    Liste der Mailbox-Adressen die als Sender erlaubt sein sollen.

.EXAMPLE
    .\02-ExchangePolicy.ps1 `
        -AppId "<APP-CLIENT-GUID>" `
        -SenderGroupDomain "kunde.tld" `
        -AllowedMailboxes @("printer@kunde.tld","no-reply@kunde.tld")

.NOTES
    Microsoft sagt: ApplicationAccessPolicy braucht bis zu 1 Stunde bis sie im Graph-Runtime
    aktiv ist. Test-ApplicationAccessPolicy bestaetigt zwar sofort, aber der echte
    Mail.Send-Call kann noch ~60min lang "Access to mailbox denied" zurueckgeben.

    Naechster Schritt nach erfolgreichem Lauf: 03-ServerInstall.ps1 auf Ziel-Server.
#>
param(
    [string]  $AppId,
    [string]  $SenderGroupAlias  = "smtp2graph-senders",
    [string]  $SenderGroupDomain,
    [string[]]$AllowedMailboxes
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
        if ($v -is [array]) {
            $argList += "-$k"; $argList += ($v -join ",")
        } elseif ($v -is [switch]) {
            if ($v.IsPresent) { $argList += "-$k" }
        } else {
            $argList += "-$k"; $argList += "$v"
        }
    }
    & $pwsh.Source @argList
    exit $LASTEXITCODE
}

# Bei Re-Launch kommen Arrays als Komma-String zurueck - hier wieder splitten
if ($AllowedMailboxes -and $AllowedMailboxes.Count -eq 1 -and $AllowedMailboxes[0] -match ',') {
    $AllowedMailboxes = $AllowedMailboxes[0].Split(',') | ForEach-Object { $_.Trim() }
}

# ------------------------------------------------------------------
# Check ob Microsoft.Graph noch in der Session ist -> DLL-Konflikt
# ------------------------------------------------------------------
if (Get-Module Microsoft.Graph*) {
    throw "Microsoft.Graph-Module sind in dieser Session geladen. Bitte NEUE PowerShell-Session oeffnen und Skript dort starten. (DLL-Konflikt mit ExchangeOnlineManagement)"
}

# ------------------------------------------------------------------
# Interaktive Eingabe falls Parameter fehlen
# ------------------------------------------------------------------
Write-Host ""
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  SMTP2Graph Setup - Schritt 2 von 3: Exchange Policy" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host ""

# AppId aus credentials.txt im Schwesterverzeichnis "out" autodetekten
if (-not $AppId) {
    $outDir = Join-Path $PSScriptRoot "out"
    $credsFile = $null
    if (Test-Path $outDir) {
        $credsFile = Get-ChildItem -Path $outDir -Filter "*_credentials.txt" -ErrorAction SilentlyContinue |
                     Sort-Object LastWriteTime -Descending | Select-Object -First 1
    }
    if ($credsFile) {
        $found = (Get-Content $credsFile.FullName | Select-String -Pattern "AppId / ClientId:\s+([0-9a-f-]+)" | ForEach-Object { $_.Matches[0].Groups[1].Value }) | Select-Object -First 1
        if ($found) {
            Write-Host "AppId in $($credsFile.Name) gefunden: $found" -ForegroundColor Green
            $confirm = Read-Host "  Verwenden? [J/n]"
            if ($confirm -notmatch "^[nN]") { $AppId = $found }
        }
    }
    if (-not $AppId) {
        Write-Host "AppId (Application/Client-ID aus Schritt 1, siehe credentials.txt)" -ForegroundColor Yellow
        $AppId = Read-Host "  AppId"
    }
    if ([string]::IsNullOrWhiteSpace($AppId)) { throw "Keine AppId angegeben." }
    Write-Host ""
}

if (-not $SenderGroupDomain) {
    Write-Host "Kunden-Domain fuer Sender-Group (z.B. 'kunde.tld')" -ForegroundColor Yellow
    $SenderGroupDomain = Read-Host "  Domain"
    if ([string]::IsNullOrWhiteSpace($SenderGroupDomain)) { throw "Keine Domain angegeben." }
    Write-Host ""
}

if (-not $AllowedMailboxes -or $AllowedMailboxes.Count -eq 0) {
    Write-Host "Erlaubte Sender-Mailboxen (eine pro Zeile, leere Zeile zum Beenden)" -ForegroundColor Yellow
    Write-Host "Beispiel: printer@kunde.tld" -ForegroundColor DarkGray
    $mboxList = @()
    while ($true) {
        $line = Read-Host "  Mailbox #$($mboxList.Count + 1)"
        if ([string]::IsNullOrWhiteSpace($line)) { break }
        $mboxList += $line.Trim()
    }
    if ($mboxList.Count -eq 0) { throw "Keine Mailbox angegeben." }
    $AllowedMailboxes = $mboxList
    Write-Host "  -> $($AllowedMailboxes.Count) Mailbox(en) registriert" -ForegroundColor Green
    Write-Host ""
}

#region Helper
function Ensure-Module {
    param([Parameter(Mandatory)][string]$Name, [string]$MinVersion = "0.0.0")
    Write-Host "  - Pruefe Modul '$Name'..." -ForegroundColor Gray
    $m = Get-Module -ListAvailable -Name $Name | Sort-Object Version -Descending | Select-Object -First 1
    if (-not $m -or ([version]$m.Version -lt [version]$MinVersion)) {
        Write-Host "  - Installiere PowerShell-Modul '$Name'..." -ForegroundColor Yellow
        Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
    } else {
        Write-Host "  - Modul '$Name' (v$($m.Version)) vorhanden." -ForegroundColor Green
    }
}

function Connect-EXOWithFallback {
    Write-Host "==> Verbinde zu Exchange Online..." -ForegroundColor Cyan

    $hasUseDeviceAuth = (Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('UseDeviceAuthentication')
    $hasDevice        = (Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('Device')

    $methods = @(
        @{ Name = "Standard (Interactive Browser)";    Available = $true;             Action = { Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop } },
        @{ Name = "Device-Code (UseDeviceAuthentication)"; Available = $hasUseDeviceAuth; Action = { Connect-ExchangeOnline -UseDeviceAuthentication -ShowBanner:$false -ErrorAction Stop } },
        @{ Name = "Device-Code (Device)";              Available = $hasDevice;        Action = { Connect-ExchangeOnline -Device -ShowBanner:$false -ErrorAction Stop } }
    )

    foreach ($m in $methods) {
        if (-not $m.Available) { continue }
        try {
            Write-Host "  - Versuche $($m.Name)..." -ForegroundColor Gray
            & $m.Action
            Write-Host "  - Verbunden via $($m.Name)." -ForegroundColor Green
            return
        } catch {
            Write-Host "  - $($m.Name) failed: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
    throw "Connect-ExchangeOnline mit allen Methoden fehlgeschlagen. Update-Module ExchangeOnlineManagement -Force in neuer Session, oder Conditional Access pruefen."
}
#endregion

#region Vorbereitung
Write-Host "==> Pruefe/Installiere ExchangeOnlineManagement..." -ForegroundColor Cyan
Ensure-Module -Name "ExchangeOnlineManagement" -MinVersion "3.0.0"
Import-Module ExchangeOnlineManagement -ErrorAction Stop

Connect-EXOWithFallback
#endregion

#region Mailbox-Pre-Check
Write-Host "==> Pruefe Existenz der AllowedMailboxes..." -ForegroundColor Cyan
$validMailboxes = @()
$missingMailboxes = @()
foreach ($mb in $AllowedMailboxes) {
    $exists = Get-Recipient -Identity $mb -ErrorAction SilentlyContinue
    if ($exists) {
        Write-Host "  - $mb : gefunden ($($exists.RecipientType))" -ForegroundColor Green
        $validMailboxes += $mb
    } else {
        Write-Host "  - $mb : NICHT GEFUNDEN" -ForegroundColor Yellow
        $missingMailboxes += $mb
    }
}

if ($missingMailboxes.Count -gt 0) {
    Write-Host ""
    Write-Host "  FEHLENDE Mailboxen ($($missingMailboxes.Count)):" -ForegroundColor Yellow
    $missingMailboxes | ForEach-Object { Write-Host "    - $_" -ForegroundColor Yellow }
    Write-Host ""
    Write-Host "  Vorschlag - als Shared Mailbox erstellen:" -ForegroundColor Yellow
    foreach ($m in $missingMailboxes) {
        $local = ($m -split '@')[0]
        $name = $local -replace '[-_]',' '
        $name = (Get-Culture).TextInfo.ToTitleCase($name)
        Write-Host "    New-Mailbox -Shared -Name '$name' -PrimarySmtpAddress $m" -ForegroundColor DarkGray
    }
    Write-Host ""
    $response = Read-Host "Mit gefundenen Mailboxen fortfahren? (J/N)"
    if ($response -notmatch '^[jJyY]') {
        Write-Host "Abgebrochen. Bitte zuerst fehlende Mailboxen anlegen." -ForegroundColor Yellow
        Disconnect-ExchangeOnline -Confirm:$false | Out-Null
        return
    }
}

if ($validMailboxes.Count -eq 0) {
    Disconnect-ExchangeOnline -Confirm:$false | Out-Null
    throw "Keine validen Mailboxen vorhanden."
}
#endregion

#region Distribution Group (idempotent, mit Polling)
Write-Host "==> Pruefe/Erstelle Distribution Group fuer Sender-Scope..." -ForegroundColor Cyan
$groupSmtp = "$SenderGroupAlias@$SenderGroupDomain"
$grp = Get-DistributionGroup -Identity $groupSmtp -ErrorAction SilentlyContinue
if (-not $grp) {
    $grp = New-DistributionGroup `
        -Name "SMTP2Graph-Allowed-Senders" `
        -Alias $SenderGroupAlias `
        -Type Security `
        -PrimarySmtpAddress $groupSmtp `
        -Members $validMailboxes
    Write-Host "    Security Group $groupSmtp erstellt mit $($validMailboxes.Count) Mitgliedern." -ForegroundColor Green

    Write-Host "    Polle auf Replikation (max 60s)..." -ForegroundColor DarkGray
    $waited = 0
    while ($waited -lt 60) {
        Start-Sleep -Seconds 5
        $waited += 5
        $check = Get-DistributionGroup -Identity $groupSmtp -ErrorAction SilentlyContinue
        if ($check) {
            Write-Host "    Group repliziert nach ${waited}s." -ForegroundColor Green
            break
        }
        Write-Host "    Warte... (${waited}s)" -ForegroundColor DarkGray
    }
} else {
    Write-Host "    Security Group existiert bereits." -ForegroundColor DarkGray
    $currentMembers = Get-DistributionGroupMember -Identity $groupSmtp | Select-Object -ExpandProperty PrimarySmtpAddress
    foreach ($mb in $validMailboxes) {
        if ($currentMembers -notcontains $mb) {
            Add-DistributionGroupMember -Identity $groupSmtp -Member $mb -ErrorAction SilentlyContinue
            Write-Host "    Mitglied $mb hinzugefuegt." -ForegroundColor Green
        }
    }
}
#endregion

#region ApplicationAccessPolicy (idempotent)
Write-Host "==> Pruefe/Erstelle ApplicationAccessPolicy..." -ForegroundColor Cyan
$existingPolicies = Get-ApplicationAccessPolicy -ErrorAction SilentlyContinue |
    Where-Object { $_.AppId -eq $AppId }

if ($existingPolicies) {
    Write-Host "    Policy fuer AppId $AppId existiert bereits ($($existingPolicies.Count) Eintraege)." -ForegroundColor DarkGray
} else {
    $retry = 0
    while ($retry -lt 6) {
        try {
            New-ApplicationAccessPolicy `
                -AppId $AppId `
                -PolicyScopeGroupId $groupSmtp `
                -AccessRight RestrictAccess `
                -Description "Limit SMTP2Graph app to allowed service mailboxes" -ErrorAction Stop | Out-Null
            Write-Host "    ApplicationAccessPolicy neu erstellt." -ForegroundColor Green
            break
        } catch {
            $retry++
            if ($retry -lt 6) {
                Write-Host "    Versuch $retry/6 fehlgeschlagen (Group evtl. noch nicht repliziert): $($_.Exception.Message)" -ForegroundColor Yellow
                Start-Sleep -Seconds 10
            } else { throw }
        }
    }
}
#endregion

#region Verifikation
Write-Host "==> Verifikation der Policy:" -ForegroundColor Cyan
foreach ($mb in $validMailboxes) {
    try {
        $r = Test-ApplicationAccessPolicy -AppId $AppId -Identity $mb -ErrorAction Stop
        $color = if ($r.AccessCheckResult -in @("Granted","Gewährt","Gewahrt")) { "Green" } else { "Red" }
        Write-Host "    Allowed $mb : $($r.AccessCheckResult)" -ForegroundColor $color
    } catch {
        Write-Host "    $mb : Test fehlgeschlagen ($($_.Exception.Message))" -ForegroundColor Yellow
    }
}

# Negativ-Test
try {
    $testNonMember = "admin@$SenderGroupDomain"
    $r = Test-ApplicationAccessPolicy -AppId $AppId -Identity $testNonMember -ErrorAction Stop
    $color = if ($r.AccessCheckResult -in @("Denied","Verweigert")) { "Green" } else { "Red" }
    Write-Host "    $testNonMember (Negativ-Test, erwartet Denied) : $($r.AccessCheckResult)" -ForegroundColor $color
} catch {
    Write-Host "    Negativ-Test nicht moeglich (Adresse $testNonMember existiert evtl. nicht)" -ForegroundColor DarkGray
}
#endregion

#region Ausgabe
Write-Host ""
Write-Host "====================================================" -ForegroundColor Cyan
Write-Host "   Schritt 2 von 3 FERTIG - Exchange-Side" -ForegroundColor Cyan
Write-Host "====================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Distribution Group: $groupSmtp" -ForegroundColor Green
Write-Host "Erlaubte Mailboxen ($($validMailboxes.Count)):" -ForegroundColor Green
$validMailboxes | ForEach-Object { Write-Host "  - $_" }
if ($missingMailboxes.Count -gt 0) {
    Write-Host ""
    Write-Host "FEHLENDE Mailboxen (zuerst erstellen bevor sie in Policy genutzt werden):" -ForegroundColor Yellow
    $missingMailboxes | ForEach-Object { Write-Host "  - $_" -ForegroundColor Yellow }
}

Write-Host ""
Write-Host "WICHTIG - Replikations-Lag:" -ForegroundColor Yellow
Write-Host "  Test-ApplicationAccessPolicy bestaetigt die Policy sofort," -ForegroundColor Gray
Write-Host "  aber der echte Mail.Send-Call kann bis zu 60min lang noch" -ForegroundColor Gray
Write-Host "  'Access to mailbox denied' zurueckgeben. Das ist normal." -ForegroundColor Gray
Write-Host "  Erst nach 30-60min ist die Policy im Graph-Runtime-Cache aktiv." -ForegroundColor Gray

Write-Host ""
Write-Host "NAECHSTER SCHRITT:" -ForegroundColor Yellow
Write-Host "  1. PFX-Datei aus Schritt 1 sicher zu Ziel-Server transferieren" -ForegroundColor Gray
Write-Host "  2. Auf Ziel-Server: 03-ServerInstall.ps1 als Administrator starten" -ForegroundColor Gray

Disconnect-ExchangeOnline -Confirm:$false | Out-Null
Write-Host "====================================================" -ForegroundColor Cyan
#endregion
