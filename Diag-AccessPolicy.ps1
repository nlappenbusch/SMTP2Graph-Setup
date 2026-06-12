<#
.SYNOPSIS
    End-to-End-Diagnose der ApplicationAccessPolicy-Strecke fuer SMTP2Graph.

.DESCRIPTION
    Prueft alle Bausteine die zwischen "SMTP2Graph hat Mail" und "Graph akzeptiert
    sendMail" liegen:
      1. EXO-Verbindung im richtigen Tenant
      2. ApplicationAccessPolicy fuer die AppId (existiert? eindeutig?)
      3. Referenzierte Group (existiert? eindeutig? richtiger Typ?)
      4. Sender-Mailboxen (existieren? in Group?)
      5. Test-ApplicationAccessPolicy je Sender (Granted vs Denied)
      6. Optional via Graph: ServicePrincipal + Mail.Send-Permission-Grant

    Output: pro Pruefpunkt OK/PROBLEM mit Erklaerung.

.PARAMETER AppId
    Application (Client) ID aus config.yml / credentials.txt.

.PARAMETER SenderAddresses
    Liste der Sender-Adressen die getestet werden sollen.
    Auto-Detect aus setup-state.json wenn nicht angegeben.

.PARAMETER WithGraph
    Optional: zusaetzlich via Graph-API ServicePrincipal + AppRole-Grants pruefen.
    Braucht ZUSAETZLICHE PS-Session (Microsoft.Graph + EXO sind DLL-inkompatibel).

.EXAMPLE
    .\Diag-AccessPolicy.ps1
    Liest AppId und Sender aus setup-state.json, macht alle EXO-Checks.

.EXAMPLE
    .\Diag-AccessPolicy.ps1 -AppId <APPID> -SenderAddresses @("a@kunde.tld","b@kunde.tld")

.EXAMPLE
    .\Diag-AccessPolicy.ps1 -WithGraph
    Vollstaendiger End-to-End-Check inkl. Graph-Side.
#>
param(
    [string]  $AppId,
    [string[]]$SenderAddresses,
    [switch]  $WithGraph
)

$ErrorActionPreference = "Stop"

if ($PSVersionTable.PSVersion.Major -lt 7) {
    $pwsh = Get-Command pwsh -ErrorAction SilentlyContinue
    if (-not $pwsh) { throw "PowerShell 7+ benoetigt." }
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

# ------------------------------------------------------------------
# Defaults aus setup-state.json
# ------------------------------------------------------------------
$stateFile = Join-Path $PSScriptRoot "setup-state.json"
if (Test-Path $stateFile) {
    try {
        $state = Get-Content $stateFile -Raw | ConvertFrom-Json
        if (-not $AppId -and $state.AppId) { $AppId = $state.AppId }
        if (-not $SenderAddresses -and $state.AllowedMailboxes) {
            $SenderAddresses = @($state.AllowedMailboxes)
        }
    } catch {}
}

if (-not $AppId) { $AppId = Read-Host "AppId (Application Client ID)" }
if (-not $SenderAddresses -or $SenderAddresses.Count -eq 0) {
    Write-Host "Sender-Adressen (eine pro Zeile, leer = fertig):" -ForegroundColor Yellow
    $list = @()
    while ($true) {
        $l = Read-Host "  #$($list.Count + 1)"
        if ([string]::IsNullOrWhiteSpace($l)) { break }
        $list += $l.Trim()
    }
    $SenderAddresses = $list
}

# Status-Sammler
$results = @()
function Add-Result {
    param([string]$Phase, [string]$Status, [string]$Detail)
    $script:results += [PSCustomObject]@{ Phase = $Phase; Status = $Status; Detail = $Detail }
    $color = switch ($Status) { "OK" { "Green" } "WARN" { "Yellow" } "PROBLEM" { "Red" } default { "Gray" } }
    Write-Host ("  [{0,-7}] {1,-40} {2}" -f $Status, $Phase, $Detail) -ForegroundColor $color
}

Write-Host ""
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  ApplicationAccessPolicy End-to-End-Diagnose" -ForegroundColor Cyan
Write-Host "  AppId: $AppId" -ForegroundColor DarkGray
Write-Host "  Sender: $($SenderAddresses -join ', ')" -ForegroundColor DarkGray
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host ""

# ------------------------------------------------------------------
# 1. EXO-Connection (DLL-Konflikt vermeiden)
# ------------------------------------------------------------------
if (Get-Module Microsoft.Graph*) {
    throw "Microsoft.Graph-Module geladen. Bitte NEUE PS-Session ohne Graph oeffnen."
}

$m = Get-Module -ListAvailable ExchangeOnlineManagement | Sort-Object Version -Descending | Select-Object -First 1
if (-not $m) {
    Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber
}
Import-Module ExchangeOnlineManagement -ErrorAction Stop

Write-Host "==> Verbinde zu Exchange Online..." -ForegroundColor Cyan
try {
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop | Out-Null
} catch {
    Connect-ExchangeOnline -Device -ShowBanner:$false -ErrorAction Stop | Out-Null
}
$conn = Get-ConnectionInformation | Select-Object -First 1
Add-Result "EXO Connection" "OK" "Tenant: $($conn.TenantId) als $($conn.UserPrincipalName)"
Write-Host ""

# ------------------------------------------------------------------
# 2. ApplicationAccessPolicy fuer diese AppId
# ------------------------------------------------------------------
Write-Host "==> Pruefe ApplicationAccessPolicy(s) fuer AppId..." -ForegroundColor Cyan
$allPolicies = Get-ApplicationAccessPolicy -ErrorAction SilentlyContinue
$ourPolicies = @($allPolicies | Where-Object { $_.AppId -eq $AppId })

if ($ourPolicies.Count -eq 0) {
    Add-Result "Policy existiert" "PROBLEM" "Keine ApplicationAccessPolicy fuer AppId $AppId gefunden!"
    Write-Host ""
    Write-Host "  -> Loesung: Skript 02 ausfuehren um Policy zu erstellen" -ForegroundColor Yellow
} elseif ($ourPolicies.Count -gt 1) {
    Add-Result "Policy eindeutig" "WARN" "$($ourPolicies.Count) Policies fuer diese AppId - das kann sich gegenseitig blockieren"
    foreach ($p in $ourPolicies) {
        Add-Result "  Policy" "WARN" "Identity=$($p.Identity); AccessRight=$($p.AccessRight); Scope=$($p.ScopeIdentity)"
    }
} else {
    $policy = $ourPolicies[0]
    Add-Result "Policy existiert" "OK" "Identity: $($policy.Identity)"
    Add-Result "AccessRight" "OK" $policy.AccessRight
    Add-Result "ScopeName" "OK" $policy.ScopeName
    Add-Result "ScopeIdentity" "OK" $policy.ScopeIdentity
}
Write-Host ""

# ------------------------------------------------------------------
# 3. Group-Existenz und Eindeutigkeit
# ------------------------------------------------------------------
if ($ourPolicies.Count -ge 1) {
    foreach ($policy in $ourPolicies) {
        $scopeName = $policy.ScopeName
        $scopeId   = $policy.ScopeIdentity

        Write-Host "==> Pruefe referenzierte Group '$scopeName'..." -ForegroundColor Cyan

        # Recipient mit dieser GUID
        $recById = $null
        try {
            $recById = Get-Recipient -Identity $scopeId -ErrorAction SilentlyContinue
        } catch {}

        if (-not $recById) {
            Add-Result "Group existiert (by GUID)" "PROBLEM" "ScopeIdentity '$scopeId' nicht aufloesbar!"
        } else {
            Add-Result "Group existiert (by GUID)" "OK" "$($recById.PrimarySmtpAddress) [$($recById.RecipientTypeDetails)]"
            $recipientType = $recById.RecipientTypeDetails
            if ($recipientType -notmatch "MailUniversalSecurityGroup|MailUniversalDistributionGroup") {
                Add-Result "Group-Typ" "WARN" "$recipientType - sollte Mail-enabled Security Group sein"
            } else {
                Add-Result "Group-Typ" "OK" $recipientType
            }
        }

        # Pruefe ob es Duplikate mit dem gleichen Namen gibt
        $sameName = @(Get-Recipient -Filter "DisplayName -eq '$scopeName'" -ErrorAction SilentlyContinue)
        if ($sameName.Count -gt 1) {
            Add-Result "Group-Name eindeutig" "WARN" "$($sameName.Count) Recipients mit DisplayName '$scopeName'"
            foreach ($r in $sameName) {
                Add-Result "  Dup" "WARN" "$($r.PrimarySmtpAddress) [$($r.RecipientTypeDetails)] GUID=$($r.ExchangeObjectId)"
            }
        } elseif ($sameName.Count -eq 1) {
            Add-Result "Group-Name eindeutig" "OK" "Genau ein Recipient mit DisplayName '$scopeName'"
        }

        # 4. Group-Mitglieder
        if ($recById) {
            Write-Host ""
            Write-Host "==> Group-Mitglieder von '$($recById.PrimarySmtpAddress)':" -ForegroundColor Cyan
            try {
                $members = Get-DistributionGroupMember -Identity $scopeId -ErrorAction Stop
                if ($members) {
                    foreach ($mem in $members) {
                        Add-Result "  Member" "OK" "$($mem.PrimarySmtpAddress) [$($mem.RecipientTypeDetails)]"
                    }
                } else {
                    Add-Result "Group-Members" "PROBLEM" "Group hat KEINE Mitglieder - Policy laeuft ins Leere!"
                }
            } catch {
                Add-Result "Group-Members" "WARN" "Get-DistributionGroupMember fehlgeschlagen: $($_.Exception.Message)"
            }
        }
        Write-Host ""
    }
}

# ------------------------------------------------------------------
# 5. Sender-Mailboxen einzeln pruefen
# ------------------------------------------------------------------
Write-Host "==> Pruefe Sender-Adressen einzeln..." -ForegroundColor Cyan
foreach ($sender in $SenderAddresses) {
    Write-Host ""
    Write-Host "  --- $sender ---" -ForegroundColor White

    # Existiert die Mailbox?
    $mbx = Get-Mailbox -Identity $sender -ErrorAction SilentlyContinue
    if (-not $mbx) {
        $rec = Get-Recipient -Identity $sender -ErrorAction SilentlyContinue
        if ($rec) {
            Add-Result "Mailbox existiert" "PROBLEM" "Ist '$($rec.RecipientTypeDetails)', keine Mailbox - Graph kann nicht senden"
        } else {
            Add-Result "Mailbox existiert" "PROBLEM" "'$sender' nicht im Tenant"
        }
        continue
    }
    Add-Result "Mailbox existiert" "OK" "$($mbx.RecipientTypeDetails) - PrimarySmtp: $($mbx.PrimarySmtpAddress)"

    if ($mbx.PrimarySmtpAddress -ne $sender) {
        Add-Result "Sender == PrimarySmtp" "WARN" "'$sender' ist Alias, Primary ist '$($mbx.PrimarySmtpAddress)' - Graph kann nur ueber Primary senden"
    } else {
        Add-Result "Sender == PrimarySmtp" "OK" $mbx.PrimarySmtpAddress
    }

    # In Group?
    $inGroup = $false
    if ($ourPolicies.Count -ge 1) {
        foreach ($p in $ourPolicies) {
            try {
                $members = Get-DistributionGroupMember -Identity $p.ScopeIdentity -ErrorAction Stop
                if ($members | Where-Object { $_.PrimarySmtpAddress -eq $mbx.PrimarySmtpAddress }) {
                    $inGroup = $true
                    break
                }
            } catch {}
        }
        if ($inGroup) {
            Add-Result "Member der Policy-Group" "OK" ""
        } else {
            Add-Result "Member der Policy-Group" "PROBLEM" "Mailbox ist in KEINER der Policy-Groups - Policy hat keinen Effekt fuer diese Mailbox"
        }
    }

    # Test-ApplicationAccessPolicy (Localisierung beachten: Granted/Gewährt/Concedido/...)
    try {
        $test = Test-ApplicationAccessPolicy -Identity $mbx.PrimarySmtpAddress -AppId $AppId -ErrorAction Stop
        # Positive Kandidaten in verschiedenen Sprachen
        $grantedTerms = @("Granted","Gewährt","Gewaehrt","Concedido","Accordé","Concesso","Verleend","Beviljad")
        $isGranted = $grantedTerms | Where-Object { $test.AccessCheckResult -eq $_ }
        if ($isGranted) {
            Add-Result "Test-AccessPolicy" "OK" "$($test.AccessCheckResult) (EXO-Datenbank)"
        } else {
            Add-Result "Test-AccessPolicy" "PROBLEM" "$($test.AccessCheckResult) - Sender wird auch nach Lag abgelehnt"
        }
    } catch {
        Add-Result "Test-AccessPolicy" "WARN" $_.Exception.Message
    }
}

Disconnect-ExchangeOnline -Confirm:$false | Out-Null
Write-Host ""

# ------------------------------------------------------------------
# 6. Optional: Graph-Side Checks
# ------------------------------------------------------------------
if ($WithGraph) {
    Write-Host "==> Graph-Side Checks..." -ForegroundColor Cyan
    Write-Host "    (eigene PS-Session faellig wegen DLL-Konflikt EXO/Graph)" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "    Bitte in einer NEUEN PowerShell 7 ausfuehren:" -ForegroundColor Yellow
    Write-Host ""
    $cmd = @"
Import-Module Microsoft.Graph.Authentication
Connect-MgGraph -Scopes "Application.Read.All","Directory.Read.All" -NoWelcome

`$appId = "$AppId"

# ServicePrincipal fuer die App
`$sp = (Invoke-MgGraphRequest -Method GET ``
    -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '`$appId'").value | Select-Object -First 1

if (-not `$sp) {
    Write-Host "  PROBLEM: Kein ServicePrincipal fuer AppId `$appId" -ForegroundColor Red
} else {
    Write-Host "  OK ServicePrincipal: `$(`$sp.id) (`$(`$sp.displayName))" -ForegroundColor Green

    # Mail.Send Permission gewaehrt?
    `$grants = (Invoke-MgGraphRequest -Method GET ``
        -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/`$(`$sp.id)/appRoleAssignments").value

    `$graphSpId = (Invoke-MgGraphRequest -Method GET ``
        -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '00000003-0000-0000-c000-000000000000'").value[0].id

    `$mailSendGrant = `$grants | Where-Object { `$_.resourceId -eq `$graphSpId }
    if (`$mailSendGrant) {
        Write-Host "  OK Admin Consent fuer Mail.Send erteilt" -ForegroundColor Green
    } else {
        Write-Host "  PROBLEM: Mail.Send NICHT als appRole zugewiesen" -ForegroundColor Red
    }

    # Cert-Thumbprints registriert
    `$app = (Invoke-MgGraphRequest -Method GET ``
        -Uri "https://graph.microsoft.com/v1.0/applications?`$filter=appId eq '`$appId'").value | Select-Object -First 1
    Write-Host ""
    Write-Host "  Registrierte Cert-Thumbprints in App-Reg:" -ForegroundColor Cyan
    foreach (`$kc in `$app.keyCredentials) {
        `$thumb = [System.BitConverter]::ToString(`$kc.customKeyIdentifier) -replace '-'
        Write-Host "    - `$thumb (EndDate: `$(`$kc.endDateTime), DisplayName: `$(`$kc.displayName))" -ForegroundColor Gray
    }
}

Disconnect-MgGraph | Out-Null
"@
    Write-Host $cmd -ForegroundColor Gray
    Write-Host ""
}

# ------------------------------------------------------------------
# Zusammenfassung
# ------------------------------------------------------------------
Write-Host ""
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  Zusammenfassung" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

$problems = $results | Where-Object Status -eq "PROBLEM"
$warns    = $results | Where-Object Status -eq "WARN"
$oks      = $results | Where-Object Status -eq "OK"

Write-Host ("  OK:      {0,3}" -f $oks.Count)      -ForegroundColor Green
Write-Host ("  WARN:    {0,3}" -f $warns.Count)    -ForegroundColor Yellow
Write-Host ("  PROBLEM: {0,3}" -f $problems.Count) -ForegroundColor Red

if ($problems.Count -eq 0 -and $warns.Count -eq 0) {
    Write-Host ""
    Write-Host "  Alles sauber - der Access-denied-Fehler muss Replication-Lag sein." -ForegroundColor Green
    Write-Host "  30-60min warten und nochmal testen." -ForegroundColor Green
} elseif ($problems.Count -eq 0) {
    Write-Host ""
    Write-Host "  Konfiguration funktional, aber Warnings beachten (siehe oben)." -ForegroundColor Yellow
} else {
    Write-Host ""
    Write-Host "  Probleme gefunden - Access-denied ist KEIN Replication-Lag." -ForegroundColor Red
    Write-Host "  Erst Probleme oben fixen, dann erneut testen." -ForegroundColor Red
}
Write-Host ""

$global:LASTEXITCODE = 0
exit 0
