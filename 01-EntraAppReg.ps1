<#
.SYNOPSIS
    SMTP2Graph Setup Schritt 1 von 3: Entra App-Registration mit Cert + Mail.Send.

    Erstellt im Ziel-M365-Tenant:
    - Self-Signed Zertifikat (5 Jahre Gueltigkeit)
    - App-Registration "SMTP2Graph - <Servername>"
    - Mail.Send Application-Permission (Microsoft Graph)
    - Admin Consent
    - Exportiert Public-Cert, PFX und Credentials-File zur Weitergabe an Schritt 2 + 3

    Idempotent: kann mehrfach laufen. Mit -ForceRecreate werden alte Artefakte zuerst geloescht.

.VORAUSSETZUNGEN
    - PowerShell 7+ (NICHT 5.1)
    - Microsoft.Graph PowerShell-Modul (wird automatisch installiert wenn fehlt)
    - Global Admin / Application Administrator Rechte im Ziel-Tenant
    - Internetzugang zu graph.microsoft.com

.PARAMETER AppDisplayName
    Anzeige-Name der App-Registration. Konvention: "SMTP2Graph - <Servername>".

.PARAMETER CertPathRoot
    Lokales Verzeichnis fuer Cert-Exporte (CER, PFX) und Credentials-TXT.

.PARAMETER CertValidYears
    Gueltigkeit des Self-Signed-Certs. Default 5 Jahre.

.PARAMETER ForceRecreate
    Wenn gesetzt: bestehende App + Cert(s) mit gleichem Namen werden geloescht und neu erstellt.

.EXAMPLE
    .\01-EntraAppReg.ps1 -AppDisplayName "SMTP2Graph - <SERVERNAME>"

.EXAMPLE
    .\01-EntraAppReg.ps1 -AppDisplayName "SMTP2Graph - <SERVERNAME>" -ForceRecreate

.NOTES
    Naechster Schritt nach erfolgreichem Lauf: 02-ExchangePolicy.ps1
    in einer NEUEN PowerShell-Session starten (DLL-Konflikt vermeiden).
#>
param(
    [string]$AppDisplayName,
    [string]$CertPathRoot,
    [int]   $CertValidYears  = 5,
    [switch]$ForceRecreate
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
        if ($v -is [switch]) { if ($v.IsPresent) { $argList += "-$k" } }
        else                 { $argList += "-$k"; $argList += "$v" }
    }
    & $pwsh.Source @argList
    exit $LASTEXITCODE
}

# ------------------------------------------------------------------
# Interaktive Eingabe falls Parameter fehlen
# ------------------------------------------------------------------
Write-Host ""
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  SMTP2Graph Setup - Schritt 1 von 3: Entra App-Reg" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host ""

if (-not $AppDisplayName -or $AppDisplayName -like "*<*>*") {
    Write-Host "Wie soll die App-Registration in Entra heissen?" -ForegroundColor Yellow
    Write-Host "Konvention: 'SMTP2Graph - <Servername>'  (z.B. 'SMTP2Graph - RELAY-SRV-01')" -ForegroundColor DarkGray
    $serverName = Read-Host "  Servername"
    if ([string]::IsNullOrWhiteSpace($serverName)) { throw "Kein Servername angegeben." }
    $AppDisplayName = "SMTP2Graph - $serverName"
    Write-Host "  -> AppDisplayName: $AppDisplayName" -ForegroundColor Green
    Write-Host ""
}

if (-not $CertPathRoot) {
    $default = Join-Path $PSScriptRoot "out"
    Write-Host "Wohin sollen Cert-Files (PFX, CER, credentials.txt) abgelegt werden?" -ForegroundColor Yellow
    $in = Read-Host "  Pfad [$default]"
    $CertPathRoot = if ([string]::IsNullOrWhiteSpace($in)) { $default } else { $in }
    Write-Host "  -> CertPathRoot: $CertPathRoot" -ForegroundColor Green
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
#endregion

#region Vorbereitung
Write-Host "==> Pruefe/Installiere benoetigte Module..." -ForegroundColor Cyan
Ensure-Module -Name "Microsoft.Graph.Authentication" -MinVersion "2.0.0"
Ensure-Module -Name "Microsoft.Graph.Applications"   -MinVersion "2.0.0"

Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Import-Module Microsoft.Graph.Applications   -ErrorAction Stop

if (-not (Test-Path $CertPathRoot)) {
    New-Item -ItemType Directory -Path $CertPathRoot -Force | Out-Null
}
#endregion

#region Graph-Login
Write-Host "==> Verbinde zu Microsoft Graph..." -ForegroundColor Cyan
try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}

Connect-MgGraph -Scopes @(
    "Application.ReadWrite.All",
    "Directory.AccessAsUser.All",
    "AppRoleAssignment.ReadWrite.All"
) -NoWelcome -ErrorAction Stop

$ctx = Get-MgContext
if (-not $ctx) { throw "Microsoft Graph Verbindung fehlgeschlagen." }
$tenantId = $ctx.TenantId

$org = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/organization").value | Select-Object -First 1
$defaultDomain = ($org.verifiedDomains | Where-Object { $_.isDefault }).name

Write-Host "    TenantId:      $tenantId" -ForegroundColor DarkGray
Write-Host "    DefaultDomain: $defaultDomain" -ForegroundColor DarkGray
#endregion

#region ForceRecreate Cleanup
if ($ForceRecreate) {
    Write-Host "==> ForceRecreate aktiv: loesche bestehende App + Certs..." -ForegroundColor Magenta

    $existingApps = (Invoke-MgGraphRequest -Method GET `
        -Uri "https://graph.microsoft.com/v1.0/applications?`$filter=displayName eq '$AppDisplayName'").value
    foreach ($a in $existingApps) {
        Write-Host "  - Loesche App '$($a.displayName)' (Id: $($a.id))..." -ForegroundColor Yellow
        Invoke-MgGraphRequest -Method DELETE -Uri "https://graph.microsoft.com/v1.0/applications/$($a.id)"
    }

    $oldCerts = Get-ChildItem "Cert:\CurrentUser\My" | Where-Object { $_.Subject -eq "CN=$AppDisplayName" }
    foreach ($c in $oldCerts) {
        Write-Host "  - Loesche Cert (Thumbprint: $($c.Thumbprint))..." -ForegroundColor Yellow
        Remove-Item "Cert:\CurrentUser\My\$($c.Thumbprint)" -Force
    }

    $patterns = @(
        (Join-Path $CertPathRoot "$($AppDisplayName -replace '\s|/','_')_*.cer"),
        (Join-Path $CertPathRoot "$($AppDisplayName -replace '\s|/','_')_*.pfx"),
        (Join-Path $CertPathRoot "$($AppDisplayName -replace '\s|/','_')_*.txt")
    )
    Get-ChildItem -Path $patterns -ErrorAction SilentlyContinue | ForEach-Object {
        Write-Host "  - Loesche Datei: $($_.FullName)" -ForegroundColor Yellow
        Remove-Item $_.FullName -Force
    }

    Write-Host "  - Cleanup abgeschlossen. Warte 5s fuer Backend-Sync..." -ForegroundColor Green
    Start-Sleep -Seconds 5
}
#endregion

#region Zertifikat (idempotent)
Write-Host "==> Pruefe ob Zertifikat bereits existiert..." -ForegroundColor Cyan
$existingCert = Get-ChildItem "Cert:\CurrentUser\My" |
    Where-Object {
        $_.Subject -eq "CN=$AppDisplayName" -and
        $_.NotAfter -gt (Get-Date).AddDays(30)
    } | Sort-Object NotAfter -Descending | Select-Object -First 1

if ($existingCert) {
    $cert = $existingCert
    $thumbprint = $cert.Thumbprint
    Write-Host "    Bestehendes Cert gefunden, Thumbprint: $thumbprint" -ForegroundColor Green
    $certIsNew = $false
} else {
    Write-Host "==> Erstelle Self-Signed Zertifikat ($CertValidYears Jahre Gueltigkeit)..." -ForegroundColor Cyan
    $cert = New-SelfSignedCertificate `
        -Subject "CN=$AppDisplayName" `
        -CertStoreLocation "Cert:\CurrentUser\My" `
        -KeyExportPolicy Exportable `
        -KeySpec Signature `
        -KeyLength 2048 -KeyAlgorithm RSA -HashAlgorithm SHA256 `
        -NotAfter (Get-Date).AddYears($CertValidYears)
    if (-not $cert) { throw "Zertifikat konnte nicht erstellt werden." }
    $thumbprint = $cert.Thumbprint
    Write-Host "    Neues Cert erstellt, Thumbprint: $thumbprint" -ForegroundColor Green
    $certIsNew = $true
}

$cerFile = Join-Path $CertPathRoot "$($AppDisplayName -replace '\s|/','_')_public.cer"
$pfxFile = Join-Path $CertPathRoot "$($AppDisplayName -replace '\s|/','_')_private.pfx"

if ($certIsNew -or -not (Test-Path $cerFile)) {
    Export-Certificate -Cert $cert -FilePath $cerFile -Force | Out-Null
}

# PFX immer mit bekanntem Passwort exportieren (auch bei bestehender Datei)
$pfxPwdPlain = "SMTP2Graph-$(Get-Random -Maximum 999999)!"
$pfxSecure   = ConvertTo-SecureString $pfxPwdPlain -AsPlainText -Force
Export-PfxCertificate -Cert $cert -FilePath $pfxFile -Password $pfxSecure -Force | Out-Null
Write-Host "    PFX-Passwort: $pfxPwdPlain" -ForegroundColor Yellow
#endregion

#region App-Registrierung (idempotent)
Write-Host "==> Pruefe ob App-Registration bereits existiert..." -ForegroundColor Cyan
$existingApps = (Invoke-MgGraphRequest -Method GET `
    -Uri "https://graph.microsoft.com/v1.0/applications?`$filter=displayName eq '$AppDisplayName'").value
$existingApp = $existingApps | Select-Object -First 1

$graphAppId = "00000003-0000-0000-c000-000000000000"
$graphSpLookup = (Invoke-MgGraphRequest -Method GET `
    -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$graphAppId'").value | Select-Object -First 1
$mailSendRole = $graphSpLookup.appRoles | Where-Object { $_.value -eq "Mail.Send" -and $_.allowedMemberTypes -contains "Application" }

$requiredResourceAccess = @(
    @{
        resourceAppId  = $graphAppId
        resourceAccess = @(@{ id = $mailSendRole.id; type = "Role" })
    }
)

$keyCredential = @{
    displayName   = "$AppDisplayName-cert"
    type          = "AsymmetricX509Cert"
    usage         = "Verify"
    key           = $cert.RawData
    startDateTime = $cert.NotBefore.ToUniversalTime().ToString("o")
    endDateTime   = $cert.NotAfter.ToUniversalTime().ToString("o")
}

if ($existingApp) {
    Write-Host "    App existiert bereits, AppId: $($existingApp.appId)" -ForegroundColor Green
    $app = [PSCustomObject]@{ AppId = $existingApp.appId; Id = $existingApp.id }

    # Cert-Match per displayName + endDateTime
    $appKeys = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/applications/$($app.Id)").keyCredentials
    $certEndUtc = $cert.NotAfter.ToUniversalTime()
    $hasOurCert = $false
    foreach ($k in $appKeys) {
        if ($k.displayName -eq "$AppDisplayName-cert") {
            try {
                $kEnd = [datetime]::Parse($k.endDateTime).ToUniversalTime()
                if ([Math]::Abs(($kEnd - $certEndUtc).TotalSeconds) -lt 60) { $hasOurCert = $true; break }
            } catch { $hasOurCert = $true; break }
        }
    }
    if (-not $hasOurCert) {
        Write-Host "  - Cert noch nicht in App registriert. Aktualisiere..." -ForegroundColor Yellow
        # Raw-Graph-PATCH braucht 'key' als Base64-String. $cert.RawData ist byte[] und
        # wuerde via ConvertTo-Json zu einem JSON-Array -> 400 "StartArray ... PrimitiveValue expected".
        $keyCredentialB64 = @{
            displayName   = "$AppDisplayName-cert"
            type          = "AsymmetricX509Cert"
            usage         = "Verify"
            key           = [Convert]::ToBase64String($cert.RawData)
            startDateTime = $cert.NotBefore.ToUniversalTime().ToString("o")
            endDateTime   = $cert.NotAfter.ToUniversalTime().ToString("o")
        }
        Invoke-MgGraphRequest -Method PATCH -Uri "https://graph.microsoft.com/v1.0/applications/$($app.Id)" `
            -Body (@{ keyCredentials = @($keyCredentialB64) } | ConvertTo-Json -Depth 10) | Out-Null
        Write-Host "  - Cert in App registriert." -ForegroundColor Green
    }

    # Mail.Send in RequiredResourceAccess
    $appResAccess = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/applications/$($app.Id)").requiredResourceAccess
    $hasMailSend = $appResAccess | Where-Object {
        $_.resourceAppId -eq $graphAppId -and ($_.resourceAccess | Where-Object { $_.id -eq $mailSendRole.id })
    }
    if (-not $hasMailSend) {
        Invoke-MgGraphRequest -Method PATCH -Uri "https://graph.microsoft.com/v1.0/applications/$($app.Id)" `
            -Body (@{ requiredResourceAccess = $requiredResourceAccess } | ConvertTo-Json -Depth 10) | Out-Null
    }
} else {
    Write-Host "==> Erstelle App-Registration '$AppDisplayName'..." -ForegroundColor Cyan
    $app = New-MgApplication `
        -DisplayName $AppDisplayName `
        -SignInAudience "AzureADMyOrg" `
        -RequiredResourceAccess $requiredResourceAccess `
        -KeyCredentials @($keyCredential)
    if (-not $app) { throw "App-Registrierung fehlgeschlagen." }
    Write-Host "    AppId: $($app.AppId), ObjectId: $($app.Id)" -ForegroundColor Green
}

# Service Principal sicherstellen
$spApp = (Invoke-MgGraphRequest -Method GET `
    -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$($app.AppId)'").value | Select-Object -First 1
if (-not $spApp) {
    $spNew = New-MgServicePrincipal -AppId $app.AppId
    $spApp = [PSCustomObject]@{ id = $spNew.Id }
}
Write-Host "    ServicePrincipalId: $($spApp.id)" -ForegroundColor Green
#endregion

#region Admin Consent (Mail.Send)
Write-Host "==> Pruefe/Erteile Admin Consent fuer Mail.Send..." -ForegroundColor Cyan
$adminConsentGranted = $false
try {
    $existingAssignments = (Invoke-MgGraphRequest -Method GET `
        -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($spApp.id)/appRoleAssignments").value
    $hasMailSendAssignment = $existingAssignments | Where-Object { $_.appRoleId -eq $mailSendRole.id -and $_.resourceId -eq $graphSpLookup.id }

    if ($hasMailSendAssignment) {
        Write-Host "    Mail.Send Consent existiert bereits." -ForegroundColor DarkGray
        $adminConsentGranted = $true
    } else {
        $body = @{
            principalId = $spApp.id
            resourceId  = $graphSpLookup.id
            appRoleId   = $mailSendRole.id
        } | ConvertTo-Json
        Invoke-MgGraphRequest -Method POST `
            -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($spApp.id)/appRoleAssignments" `
            -Body $body -ErrorAction Stop | Out-Null
        Write-Host "    Mail.Send Consent erteilt." -ForegroundColor Green
        $adminConsentGranted = $true
    }
} catch {
    Write-Host "    WARNUNG: Consent fehlgeschlagen. URL fuer manuelle Erteilung:" -ForegroundColor Yellow
    Write-Host "    https://login.microsoftonline.com/$tenantId/adminconsent?client_id=$($app.AppId)" -ForegroundColor Yellow
}
#endregion

#region Credentials-File schreiben
$txtFile = Join-Path $CertPathRoot "$($AppDisplayName -replace '\s|/','_')_credentials.txt"
$consentText = if ($adminConsentGranted) { "erteilt" } else { "AUSSTEHEND - URL: https://login.microsoftonline.com/$tenantId/adminconsent?client_id=$($app.AppId)" }

$txtLines = @()
$txtLines += "========================================================"
$txtLines += "SMTP2Graph - Entra App Registration"
$txtLines += "========================================================"
$txtLines += "Erstellt:           $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
$txtLines += ""
$txtLines += "TENANT"
$txtLines += "TenantId:           $tenantId"
$txtLines += "Default Domain:     $defaultDomain"
$txtLines += ""
$txtLines += "APP"
$txtLines += "DisplayName:        $AppDisplayName"
$txtLines += "AppId / ClientId:   $($app.AppId)"
$txtLines += "ObjectId:           $($app.Id)"
$txtLines += "ServicePrincipalId: $($spApp.id)"
$txtLines += ""
$txtLines += "CERT"
$txtLines += "Thumbprint:         $thumbprint"
$txtLines += "NotAfter:           $($cert.NotAfter.ToString('yyyy-MM-dd HH:mm'))"
$txtLines += "CER (Public):       $cerFile"
$txtLines += "PFX (Private):      $pfxFile"
$txtLines += "PFX-Passwort:       $pfxPwdPlain"
$txtLines += "Cert-Store (lokal): Cert:\CurrentUser\My"
$txtLines += ""
$txtLines += "PERMISSION"
$txtLines += "Microsoft Graph:    Mail.Send (Application)"
$txtLines += "Admin Consent:      $consentText"
$txtLines += ""
$txtLines += "NAECHSTE SCHRITTE"
$txtLines += "1. NEUE PowerShell-Session oeffnen (Microsoft.Graph + ExchangeOnlineManagement"
$txtLines += "   im gleichen Process haben DLL-Konflikt)"
$txtLines += "2. 02-ExchangePolicy.ps1 starten mit den AllowedMailboxes des Kunden"
$txtLines += "3. Nach Lauf von 02: PFX-Datei zu Ziel-Server transferieren"
$txtLines += "4. Auf Ziel-Server 03-ServerInstall.ps1 starten"
$txtLines += ""
$txtLines += "WICHTIG"
$txtLines += "- PFX-Passwort und Public/Private-Files sicher aufbewahren"
$txtLines += "- Cert laeuft am $($cert.NotAfter.ToString('yyyy-MM-dd')) ab - Renewal-Reminder setzen"
$txtLines += "========================================================"

Set-Content -Path $txtFile -Value ($txtLines -join "`r`n") -Encoding UTF8
#endregion

#region Ausgabe
Write-Host ""
Write-Host "====================================================" -ForegroundColor Cyan
Write-Host "   Schritt 1 von 3 FERTIG - Entra App-Registration" -ForegroundColor Cyan
Write-Host "====================================================" -ForegroundColor Cyan

$result = [PSCustomObject]@{
    TenantId              = $tenantId
    DefaultDomain         = $defaultDomain
    AppDisplayName        = $AppDisplayName
    ApplicationId         = $app.AppId
    ApplicationObjectId   = $app.Id
    ServicePrincipalId    = $spApp.id
    CertificateThumbprint = $thumbprint
    CertNotAfter          = $cert.NotAfter
    CerFile               = $cerFile
    PfxFile               = $pfxFile
    PfxPassword           = $pfxPwdPlain
    AdminConsentGranted   = $adminConsentGranted
    CredentialsFile       = $txtFile
}
$result | Format-List

if (-not $adminConsentGranted) {
    Write-Host "Admin Consent manuell erteilen:" -ForegroundColor Yellow
    Write-Host "  https://login.microsoftonline.com/$tenantId/adminconsent?client_id=$($app.AppId)" -ForegroundColor Green
}

Write-Host ""
Write-Host "NAECHSTER SCHRITT:" -ForegroundColor Yellow
Write-Host "  1. Diese PowerShell-Session SCHLIESSEN" -ForegroundColor Gray
Write-Host "  2. NEUE PowerShell 7 Session oeffnen" -ForegroundColor Gray
Write-Host "  3. .\02-ExchangePolicy.ps1 starten mit den AllowedMailboxes des Kunden" -ForegroundColor Gray

Disconnect-MgGraph | Out-Null
Write-Host "====================================================" -ForegroundColor Cyan
#endregion
