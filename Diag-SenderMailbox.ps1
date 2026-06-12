<#
.SYNOPSIS
    Diagnose-Skript wenn Graph-API "ErrorInvalidUser" zurueckgibt.
    Prueft ob die Sender-Adresse als Mailbox im richtigen Tenant existiert.

.PARAMETER SenderAddress
    Die Mailbox-Adresse aus der Fehlermeldung (z.B. info@kunde.tld).

.PARAMETER ExpectedTenantId
    Optional: TenantId aus config.yml. Wird mit der EXO-Connection verglichen.

.EXAMPLE
    .\Diag-SenderMailbox.ps1 -SenderAddress info@kunde.tld

.EXAMPLE
    .\Diag-SenderMailbox.ps1 -SenderAddress info@kunde.tld -ExpectedTenantId "<TENANT-GUID>"
#>
param(
    [Parameter(Mandatory=$true)]
    [string]$SenderAddress,

    [string]$ExpectedTenantId
)

$ErrorActionPreference = "Stop"

if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host "Bitte in PowerShell 7+ starten. pwsh installieren via:" -ForegroundColor Yellow
    Write-Host "  winget install --id Microsoft.PowerShell" -ForegroundColor Gray
    throw "PS 7 fehlt."
}

if (Get-Module Microsoft.Graph*) {
    throw "Microsoft.Graph-Module sind geladen. Bitte NEUE PS-Session oeffnen (DLL-Konflikt)."
}

# Modul sicherstellen
$m = Get-Module -ListAvailable ExchangeOnlineManagement | Sort-Object Version -Descending | Select-Object -First 1
if (-not $m) {
    Write-Host "Installiere ExchangeOnlineManagement..." -ForegroundColor Yellow
    Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber
}
Import-Module ExchangeOnlineManagement -ErrorAction Stop

# Domain extrahieren
$domain = $SenderAddress.Split('@')[1]

Write-Host ""
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  Diagnose: $SenderAddress (Domain: $domain)" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host ""

Write-Host "==> Verbinde zu Exchange Online..." -ForegroundColor Cyan
try {
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
} catch {
    try { Connect-ExchangeOnline -Device -ShowBanner:$false -ErrorAction Stop } catch {
        throw "EXO-Verbindung fehlgeschlagen: $($_.Exception.Message)"
    }
}

$conn = Get-ConnectionInformation | Select-Object -First 1
$actualTenantId = $conn.TenantId
$actualUser     = $conn.UserPrincipalName
Write-Host "    Verbunden als: $actualUser" -ForegroundColor Gray
Write-Host "    Tenant:        $actualTenantId" -ForegroundColor Gray
Write-Host ""

# 1) Tenant-Match
if ($ExpectedTenantId -and $actualTenantId -ne $ExpectedTenantId) {
    Write-Host "PROBLEM 1: Tenant-Mismatch" -ForegroundColor Red
    Write-Host "  config.yml TenantId: $ExpectedTenantId" -ForegroundColor Yellow
    Write-Host "  EXO verbunden zu:    $actualTenantId" -ForegroundColor Yellow
    Write-Host "  -> App-Reg sitzt in einem anderen Tenant als der Admin den du gerade nutzt." -ForegroundColor Gray
    Write-Host ""
}

# 2) Accepted Domain?
Write-Host "==> Pruefe ob Domain '$domain' im Tenant verified ist..." -ForegroundColor Cyan
$accepted = Get-AcceptedDomain -ErrorAction SilentlyContinue | Where-Object DomainName -eq $domain
if (-not $accepted) {
    Write-Host "  PROBLEM 2: Domain '$domain' ist KEINE Accepted Domain in diesem Tenant." -ForegroundColor Red
    Write-Host "  -> Entweder gehoert die Domain zu einem anderen Tenant" -ForegroundColor Gray
    Write-Host "     oder sie wurde nicht verified (DNS-TXT/MX-Eintrag fehlt)." -ForegroundColor Gray
    Write-Host ""
    Write-Host "  Vorhandene Accepted Domains (Auszug):" -ForegroundColor DarkGray
    Get-AcceptedDomain | Select-Object -First 10 | ForEach-Object {
        Write-Host "    - $($_.DomainName) [$($_.DomainType)]" -ForegroundColor DarkGray
    }
} else {
    Write-Host "  OK: $domain ist verified ($($accepted.DomainType))" -ForegroundColor Green
}
Write-Host ""

# 3) Mailbox-Suche
Write-Host "==> Suche Mailbox/Recipient '$SenderAddress'..." -ForegroundColor Cyan

$mbx = $null
try {
    $mbx = Get-Mailbox -Identity $SenderAddress -ErrorAction SilentlyContinue
} catch {}

if ($mbx) {
    Write-Host "  OK Mailbox gefunden:" -ForegroundColor Green
    Write-Host "    Type:               $($mbx.RecipientTypeDetails)" -ForegroundColor Gray
    Write-Host "    PrimarySmtpAddress: $($mbx.PrimarySmtpAddress)" -ForegroundColor Gray
    Write-Host "    DisplayName:        $($mbx.DisplayName)" -ForegroundColor Gray
    Write-Host "    Alias:              $($mbx.Alias)" -ForegroundColor Gray
    Write-Host ""
    Write-Host "    -> Mailbox existiert. ErrorInvalidUser sollte hier eigentlich nicht kommen." -ForegroundColor Yellow
    Write-Host "    -> Pruefen: Test-ApplicationAccessPolicy + ist die App in der zugewiesenen Group?" -ForegroundColor Yellow
} else {
    # Vielleicht Mail-Contact / MailUser?
    $rec = Get-Recipient -Identity $SenderAddress -ErrorAction SilentlyContinue
    if ($rec) {
        Write-Host "  Recipient gefunden, aber KEINE Mailbox:" -ForegroundColor Yellow
        Write-Host "    Type:               $($rec.RecipientTypeDetails)" -ForegroundColor Gray
        Write-Host "    PrimarySmtpAddress: $($rec.PrimarySmtpAddress)" -ForegroundColor Gray
        Write-Host ""
        Write-Host "  -> Graph kann ueber MailContact/MailUser/DistributionGroup nicht 'sendMail' aufrufen." -ForegroundColor Red
        Write-Host "  -> Loesung: echte Mailbox erstellen (UserMailbox oder SharedMailbox)" -ForegroundColor Yellow
    } else {
        # Adresse koennte als secondary smtp existieren - per E-Mail-Address suchen
        $secondary = Get-Recipient -Filter "EmailAddresses -like 'smtp:$SenderAddress'" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($secondary) {
            Write-Host "  Adresse '$SenderAddress' existiert als SECONDARY Alias von:" -ForegroundColor Yellow
            Write-Host "    Primary:  $($secondary.PrimarySmtpAddress)" -ForegroundColor Gray
            Write-Host "    Type:     $($secondary.RecipientTypeDetails)" -ForegroundColor Gray
            Write-Host ""
            Write-Host "  -> Graph sendMail will die PRIMARY-Adresse als Sender." -ForegroundColor Red
            Write-Host "  -> Loesung: $($secondary.PrimarySmtpAddress) als Sender benutzen," -ForegroundColor Yellow
            Write-Host "             oder alias zur Primary machen (Set-Mailbox -PrimarySmtpAddress)." -ForegroundColor Yellow
        } else {
            Write-Host "  KEIN Recipient mit Adresse '$SenderAddress' gefunden." -ForegroundColor Red
            Write-Host ""
            Write-Host "  Optionen:" -ForegroundColor Yellow
            Write-Host "   A) Shared Mailbox erstellen (kostet keine Lizenz):" -ForegroundColor White
            Write-Host "      New-Mailbox -Shared -Name '<DisplayName>' \" -ForegroundColor Gray
            Write-Host "                  -DisplayName '<DisplayName>' \" -ForegroundColor Gray
            Write-Host "                  -PrimarySmtpAddress $SenderAddress" -ForegroundColor Gray
            Write-Host ""
            Write-Host "   B) Andere existierende Mailbox als Sender verwenden" -ForegroundColor White
            Write-Host "      und config.yml + ApplicationAccessPolicy entsprechend anpassen." -ForegroundColor Gray
            Write-Host ""
            Write-Host "   C) Falsche Tenant-Connection?" -ForegroundColor White
            Write-Host "      Disconnect-ExchangeOnline -Confirm:`$false" -ForegroundColor Gray
            Write-Host "      Connect-ExchangeOnline -UserPrincipalName admin@<richtigerTenant>" -ForegroundColor Gray
        }
    }
}

Write-Host ""
Disconnect-ExchangeOnline -Confirm:$false | Out-Null
Write-Host "Diagnose fertig." -ForegroundColor Cyan
