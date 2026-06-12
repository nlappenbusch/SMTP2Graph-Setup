<#
.SYNOPSIS
    Test-Send fuer SMTP2Graph-Setup. Raw-SMTP-Dialog (kein .NET SmtpClient-Workaround noetig).

.DESCRIPTION
    - Liest Default-Werte aus setup-state.json / config.yml / credentials.txt im Setup-Pack-Verzeichnis
    - Fehlende Werte werden interaktiv abgefragt
    - Macht einen vollstaendigen SMTP-Dialog (EHLO/AUTH/MAIL FROM/RCPT TO/DATA/QUIT)
    - Pruegt jeden Server-Response auf 2xx/4xx/5xx und interpretiert die haeufigsten Codes
    - Watched optional service-stderr.log fuer Graph-API-Antwort (Replication-Lag-Detection)

.PARAMETER SmtpHost
    Default: localhost (Test direkt auf dem SMTP2Graph-Server).

.PARAMETER SmtpPort
    Default: 25.

.PARAMETER SmtpUser / SmtpPassword
    Auto-detect aus setup-state.json. Sonst interaktiv.

.PARAMETER From
    FROM-Adresse. Auto-detect aus setup-state.AllowedMailboxes[0]. Sonst interaktiv.

.PARAMETER To
    RCPT-TO-Adresse. Wenn nicht angegeben, wird interaktiv gefragt.

.PARAMETER WatchLog
    Wenn $true: nach Test-Send wird die service-stderr.log fuer 30s observiert um Graph-Response zu sehen.

.EXAMPLE
    .\Test-SmtpRelay.ps1
    Holt alle Defaults aus dem State, fragt nur bei fehlenden Werten.

.EXAMPLE
    .\Test-SmtpRelay.ps1 -SmtpHost relay-srv-01 -To empfaenger@example.com -WatchLog
    Test gegen Remote-Server, eigene Empfaengeradresse, mit Log-Beobachtung.
#>
param(
    [string]$SmtpHost = "localhost",
    [int]   $SmtpPort = 25,
    [string]$SmtpUser,
    [string]$SmtpPassword,
    [string]$From,
    [string]$To,
    [switch]$WatchLog,
    [string]$BaseDir  = "C:\ProgramData\SMTP2Graph",
    [string]$InstallDir = "C:\Program Files\SMTP2Graph"
)

$ErrorActionPreference = "Stop"

# ------------------------------------------------------------------
# Self-Elevation auf PS 7 (TcpClient + StreamReader brauchen modernes .NET)
# ------------------------------------------------------------------
if ($PSVersionTable.PSVersion.Major -lt 7) {
    $pwsh = Get-Command pwsh -ErrorAction SilentlyContinue
    if (-not $pwsh) { throw "PowerShell 7+ benoetigt." }
    $argList = @("-NoLogo","-NoProfile","-File", $PSCommandPath)
    foreach ($k in $PSBoundParameters.Keys) {
        $v = $PSBoundParameters[$k]
        if ($v -is [switch]) { if ($v.IsPresent) { $argList += "-$k" } }
        else                 { $argList += "-$k"; $argList += "$v" }
    }
    & $pwsh.Source @argList
    exit $LASTEXITCODE
}

Write-Host ""
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  SMTP2Graph Test-Send" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host ""

# ------------------------------------------------------------------
# Defaults aus setup-state.json oder config.yml lesen
# ------------------------------------------------------------------
$stateFile = Join-Path $PSScriptRoot "setup-state.json"
if (Test-Path $stateFile) {
    try {
        $state = Get-Content $stateFile -Raw | ConvertFrom-Json
        if (-not $SmtpUser     -and $state.SmtpAuthUser)     { $SmtpUser     = $state.SmtpAuthUser }
        if (-not $SmtpPassword -and $state.SmtpAuthPassword) { $SmtpPassword = $state.SmtpAuthPassword }
        if (-not $From -and $state.AllowedMailboxes) {
            # ConvertFrom-Json macht bei nur einem Element kein Array - explizit casten
            $mboxes = @($state.AllowedMailboxes)
            if ($mboxes.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($mboxes[0])) {
                $From = $mboxes[0]
            }
        }
        Write-Host "Defaults aus setup-state.json geladen." -ForegroundColor DarkGray
    } catch {
        Write-Host "setup-state.json nicht lesbar: $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

# Fallback: config.yml lesen (auf dem Server)
$configPath = Join-Path $BaseDir "config.yml"
if ((-not $SmtpUser -or -not $SmtpPassword -or -not $From) -and (Test-Path $configPath)) {
    $cfg = Get-Content $configPath -Raw
    if (-not $SmtpUser -and $cfg -match "(?ms)users:\s*-\s*username:\s*(\S+)") {
        $SmtpUser = $Matches[1]
    }
    if (-not $SmtpPassword -and $cfg -match "(?ms)users:\s*-\s*username:\s*\S+\s*\r?\n\s*password:\s*(\S+)") {
        $SmtpPassword = $Matches[1]
    }
    if (-not $From -and $cfg -match "(?ms)allowedFrom:\s*\r?\n\s*-\s*(\S+)") {
        $From = $Matches[1]
    }
    Write-Host "Defaults aus config.yml ergaenzt." -ForegroundColor DarkGray
}

# Interaktive Eingabe falls weiter unklar
if (-not $SmtpUser) { $SmtpUser = Read-Host "SMTP-AUTH Username" }
if (-not $SmtpPassword) {
    $sec = Read-Host "SMTP-AUTH Password" -AsSecureString
    $SmtpPassword = [System.Net.NetworkCredential]::new("", $sec).Password
}
if (-not $From -or $From -notmatch "^[^@\s]+@[^@\s]+\.[^@\s]+$") {
    if ($From) {
        Write-Host "Aus dem State geladenes FROM '$From' ist kein gueltiges Mail-Format." -ForegroundColor Yellow
    }
    $From = Read-Host "FROM-Adresse (eine der allowedFrom-Adressen aus config.yml)"
    if ($From -notmatch "^[^@\s]+@[^@\s]+\.[^@\s]+$") {
        throw "FROM '$From' ist kein gueltiges Mail-Format. Abbruch."
    }
}
if (-not $To) {
    Write-Host "TO-Adresse (Empfaenger der Test-Mail) eingeben:" -ForegroundColor Yellow
    $To = Read-Host "  TO"
}
if ($To -notmatch "^[^@\s]+@[^@\s]+\.[^@\s]+$") {
    throw "TO '$To' ist kein gueltiges Mail-Format. Abbruch."
}

Write-Host ""
Write-Host "Test-Parameter:" -ForegroundColor Yellow
Write-Host "  Server:  $SmtpHost`:$SmtpPort"
Write-Host "  User:    $SmtpUser"
Write-Host "  From:    $From"
Write-Host "  To:      $To"
Write-Host ""

# ------------------------------------------------------------------
# Raw SMTP-Dialog
# ------------------------------------------------------------------
function Send-Cmd {
    param($Writer, $Reader, [string]$Cmd, [string]$Phase, [int]$ExpectedCode = 250)
    if ($Cmd) {
        Write-Host "  >>> $Cmd" -ForegroundColor DarkGray
        $Writer.WriteLine($Cmd)
    }
    $response = ""
    do {
        $line = $Reader.ReadLine()
        if ($null -eq $line) { throw "Server hat Verbindung geschlossen ($Phase)" }
        Write-Host "  <<< $line" -ForegroundColor DarkCyan
        $response += "$line`n"
    } while ($line -match "^\d{3}-")
    if ($line -notmatch "^$ExpectedCode") {
        throw "Phase '$Phase' fehlgeschlagen. Erwartet ${ExpectedCode}xx, bekommen: $line"
    }
    return $response
}

Write-Host "==> Verbinde zu $SmtpHost`:$SmtpPort..." -ForegroundColor Cyan
$client = New-Object System.Net.Sockets.TcpClient
try {
    $client.ConnectAsync($SmtpHost, $SmtpPort).Wait(5000) | Out-Null
    if (-not $client.Connected) { throw "Connect-Timeout" }
} catch {
    throw "Connect zu $SmtpHost`:$SmtpPort fehlgeschlagen: $($_.Exception.Message)"
}

$stream = $client.GetStream()
$stream.ReadTimeout  = 10000
$stream.WriteTimeout = 10000
$reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::ASCII)
$writer = New-Object System.IO.StreamWriter($stream, [System.Text.Encoding]::ASCII)
$writer.AutoFlush = $true
$writer.NewLine   = "`r`n"

try {
    # Banner
    Send-Cmd -Writer $writer -Reader $reader -Cmd $null -Phase "BANNER" -ExpectedCode 220 | Out-Null

    # EHLO
    Send-Cmd -Writer $writer -Reader $reader -Cmd "EHLO smtp2graph-test" -Phase "EHLO" -ExpectedCode 250 | Out-Null

    # AUTH LOGIN
    Write-Host "  >>> AUTH LOGIN" -ForegroundColor DarkGray
    $writer.WriteLine("AUTH LOGIN")
    $line = $reader.ReadLine(); Write-Host "  <<< $line" -ForegroundColor DarkCyan
    if ($line -notmatch "^334") { throw "AUTH LOGIN nicht akzeptiert: $line" }

    $userB64 = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes($SmtpUser))
    Write-Host "  >>> $userB64 (Username, base64)" -ForegroundColor DarkGray
    $writer.WriteLine($userB64)
    $line = $reader.ReadLine(); Write-Host "  <<< $line" -ForegroundColor DarkCyan
    if ($line -notmatch "^334") { throw "AUTH Username nicht akzeptiert: $line" }

    $pwdB64 = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes($SmtpPassword))
    Write-Host "  >>> ******** (Password, base64)" -ForegroundColor DarkGray
    $writer.WriteLine($pwdB64)
    $line = $reader.ReadLine(); Write-Host "  <<< $line" -ForegroundColor DarkCyan
    if ($line -notmatch "^235") {
        if ($line -match "^535") {
            throw "SMTP AUTH fehlgeschlagen (535): Username/Password stimmt nicht mit config.yml ueberein. Pruefe SmtpAuthUser und SmtpAuthPassword."
        }
        throw "AUTH fehlgeschlagen: $line"
    }
    Write-Host "  AUTH OK" -ForegroundColor Green

    # MAIL FROM
    Send-Cmd -Writer $writer -Reader $reader -Cmd "MAIL FROM:<$From>" -Phase "MAIL FROM" -ExpectedCode 250 | Out-Null

    # RCPT TO
    Send-Cmd -Writer $writer -Reader $reader -Cmd "RCPT TO:<$To>" -Phase "RCPT TO" -ExpectedCode 250 | Out-Null

    # DATA
    Send-Cmd -Writer $writer -Reader $reader -Cmd "DATA" -Phase "DATA" -ExpectedCode 354 | Out-Null

    # Body
    $msgId = "<smtp2graph-test-$(Get-Date -Format 'yyyyMMddHHmmss')@$($env:COMPUTERNAME)>"
    $body  = @(
        "From: $From",
        "To: $To",
        "Subject: SMTP2Graph Test - $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')",
        "Date: $((Get-Date).ToString('r'))",
        "Message-ID: $msgId",
        "MIME-Version: 1.0",
        "Content-Type: text/plain; charset=utf-8",
        "",
        "Dies ist ein automatischer Test-Versand von SMTP2Graph.",
        "",
        "  Server:       $($env:COMPUTERNAME)",
        "  SMTP-Host:    $SmtpHost`:$SmtpPort",
        "  SMTP-User:    $SmtpUser",
        "  FROM:         $From",
        "  TO:           $To",
        "  Zeitpunkt:    $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')",
        "",
        "Wenn diese Mail ankommt, funktioniert die ganze Strecke:",
        "Legacy-App -> SMTP2Graph -> Graph API -> Exchange Online -> Empfaenger.",
        ""
    ) -join "`r`n"

    foreach ($l in $body.Split("`r`n")) {
        if ($l -ne "") {
            $writer.WriteLine($l)
        } else {
            $writer.WriteLine("")
        }
    }
    $writer.WriteLine(".")
    $line = $reader.ReadLine()
    Write-Host "  <<< $line" -ForegroundColor DarkCyan
    if ($line -notmatch "^250") { throw "DATA-Ende nicht akzeptiert: $line" }

    # QUIT
    $writer.WriteLine("QUIT")
    try { $reader.ReadLine() | Out-Null } catch {}

    Write-Host ""
    Write-Host "==> SMTP-Dialog erfolgreich abgeschlossen!" -ForegroundColor Green
    Write-Host "    Message-ID: $msgId" -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "Hinweis: '250 OK queued' heisst nur, dass SMTP2Graph die Mail" -ForegroundColor Yellow
    Write-Host "         angenommen hat. Der eigentliche Graph-API-Call passiert" -ForegroundColor Yellow
    Write-Host "         asynchron - siehe service-stderr.log fuer Erfolg/Fehler." -ForegroundColor Yellow

} finally {
    $writer.Close()
    $reader.Close()
    $client.Close()
}

# ------------------------------------------------------------------
# Optional: Log-Beobachtung (zeigt ob Graph-API erfolgreich war)
# ------------------------------------------------------------------
function Read-LogTail {
    param([string]$Path, [int]$MaxBytes = 20000)
    if (-not (Test-Path $Path)) { return "" }
    $stream = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    $startSeek = [Math]::Max(0, $stream.Length - $MaxBytes)
    $stream.Seek($startSeek, 'Begin') | Out-Null
    $r = New-Object System.IO.StreamReader($stream)
    $content = $r.ReadToEnd()
    $r.Close()
    $stream.Close()
    return $content
}

function Read-LogDelta {
    param([string]$Path, [long]$StartMark)
    $stream = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    $stream.Seek($StartMark, 'Begin') | Out-Null
    $r = New-Object System.IO.StreamReader($stream)
    $content = $r.ReadToEnd()
    $r.Close()
    $stream.Close()
    return $content
}

if ($WatchLog -or (Test-Path (Join-Path $InstallDir "service-stderr.log"))) {
    $stderrLog = Join-Path $InstallDir "service-stderr.log"
    $stdoutLog = Join-Path $InstallDir "service-stdout.log"
    $appLog    = $null

    # SMTP2Graph eigene Logs (im BaseDir\logs\) - die haben oft mehr Detail
    $logsDir = Join-Path $BaseDir "logs"
    if (Test-Path $logsDir) {
        $appLog = Get-ChildItem $logsDir -Filter "*.log" -ErrorAction SilentlyContinue |
                  Sort-Object LastWriteTime -Descending | Select-Object -First 1
    }

    if (Test-Path $stderrLog) {
        Write-Host ""
        Write-Host "==> Beobachte Logs fuer 30 Sekunden..." -ForegroundColor Cyan
        Write-Host "    stderr: $stderrLog" -ForegroundColor DarkGray
        if ($appLog) { Write-Host "    app:    $($appLog.FullName)" -ForegroundColor DarkGray }
        Write-Host ""

        $stderrMark = (Get-Item $stderrLog).Length
        $appMark    = if ($appLog) { $appLog.Length } else { 0 }
        $appPath    = if ($appLog) { $appLog.FullName } else { $null }

        $deadline = (Get-Date).AddSeconds(30)
        $resolved = $false
        $accumDelta = ""

        while ((Get-Date) -lt $deadline) {
            Start-Sleep -Seconds 2
            $newDelta = ""

            $currentStderrLen = (Get-Item $stderrLog).Length
            if ($currentStderrLen -gt $stderrMark) {
                $delta = Read-LogDelta -Path $stderrLog -StartMark $stderrMark
                $newDelta += $delta
                $stderrMark = $currentStderrLen
            }
            if ($appPath -and (Test-Path $appPath)) {
                $currentAppLen = (Get-Item $appPath).Length
                if ($currentAppLen -gt $appMark) {
                    $delta = Read-LogDelta -Path $appPath -StartMark $appMark
                    $newDelta += $delta
                    $appMark = $currentAppLen
                }
            }

            if ($newDelta) {
                $accumDelta += $newDelta
                $newDelta.Split("`n") | ForEach-Object {
                    if ($_.Trim()) { Write-Host "  | $($_.TrimEnd())" -ForegroundColor DarkGray }
                }
            }
        }

        Write-Host ""
        # Pattern-Analyse nach 30s mit gesamter Delta
        if ($accumDelta -match "AADSTS700027|certificate.*not registered on application|key was not found") {
            Write-Host "  -> Cert NICHT in der Entra-App-Reg registriert (AADSTS700027)" -ForegroundColor Red
            $thumbMatch = [Regex]::Match($accumDelta, "Thumbprint of key used by client: '([0-9A-Fa-f]+)'")
            $appMatch   = [Regex]::Match($accumDelta, "for app Id '([0-9a-f-]+)'")
            if ($thumbMatch.Success) {
                Write-Host "     Verwendeter Cert-Thumbprint: $($thumbMatch.Groups[1].Value)" -ForegroundColor Yellow
            }
            if ($appMatch.Success) {
                Write-Host "     Betroffene AppId:            $($appMatch.Groups[1].Value)" -ForegroundColor Yellow
            }
            Write-Host "     Loesung:" -ForegroundColor Yellow
            Write-Host "      1. Public-Cer aus dem Store exportieren:" -ForegroundColor Gray
            if ($thumbMatch.Success) {
                $t = $thumbMatch.Groups[1].Value
                Write-Host "         `$c = Get-Item Cert:\LocalMachine\My\$t" -ForegroundColor Gray
                Write-Host "         Export-Certificate -Cert `$c -FilePath C:\Temp\smtp2graph.cer -Force" -ForegroundColor Gray
            }
            Write-Host "      2. .cer in Azure Portal hochladen:" -ForegroundColor Gray
            Write-Host "         Microsoft Entra -> App registrations -> <App>" -ForegroundColor Gray
            Write-Host "         -> Certificates & secrets -> Upload certificate" -ForegroundColor Gray
            Write-Host "      3. Test-Send wiederholen (kein Replication-Lag bei Cert-Upload)" -ForegroundColor Gray
            Write-Host "     Details: troubleshooting.md #13c" -ForegroundColor DarkGray
            $resolved = $true
        }
        elseif ($accumDelta -match "Access.*[Dd]enied|access_denied|ErrorAccessDenied|Forbidden|403") {
            Write-Host "  -> ACCESS DENIED detektiert" -ForegroundColor Red
            Write-Host "     Wahrscheinliche Ursachen:" -ForegroundColor Yellow
            Write-Host "      - ApplicationAccessPolicy noch nicht propagiert (30-60min warten)" -ForegroundColor Gray
            Write-Host "      - Sender-Mailbox nicht in Distribution Group" -ForegroundColor Gray
            Write-Host "      - Cert-Thumbprint stimmt nicht (config.yml vs Entra-App-Reg)" -ForegroundColor Gray
            $resolved = $true
        }
        elseif ($accumDelta -match "successfully sent|sent successfully|202.*Accepted|sent to graph|message accepted") {
            Write-Host "  -> Graph-API hat Mail akzeptiert" -ForegroundColor Green
            Write-Host "     Posteingang von $To pruefen (kann 1-2min dauern)" -ForegroundColor Green
            $resolved = $true
        }
        elseif ($accumDelta -match "ErrorMailboxNotFound|Mailbox not found|MailboxNotFound") {
            Write-Host "  -> MAILBOX NICHT GEFUNDEN" -ForegroundColor Red
            Write-Host "     Sender-Adresse '$From' existiert nicht als Mailbox im Tenant" -ForegroundColor Yellow
            $resolved = $true
        }
        elseif ($accumDelta -match "InvalidAuthenticationToken|AuthenticationFailed|invalid_client") {
            Write-Host "  -> AUTH zur Graph-API fehlgeschlagen" -ForegroundColor Red
            Write-Host "     Cert/AppId stimmt nicht, oder Admin-Consent fehlt" -ForegroundColor Yellow
            $resolved = $true
        }
        elseif ($accumDelta -match "Failed to send|error:|\[error\]") {
            Write-Host "  -> Fehler im Log, aber kein bekanntes Muster:" -ForegroundColor Red
            Write-Host ""
            Write-Host "  --- Letzte 40 Zeilen $stderrLog ---" -ForegroundColor Yellow
            Get-Content $stderrLog -Tail 40 | ForEach-Object { Write-Host "  $_" -ForegroundColor DarkGray }
            if ($appPath) {
                Write-Host ""
                Write-Host "  --- Letzte 40 Zeilen $($appLog.Name) ---" -ForegroundColor Yellow
                Get-Content $appPath -Tail 40 | ForEach-Object { Write-Host "  $_" -ForegroundColor DarkGray }
            }
            $resolved = $true
        }

        if (-not $resolved) {
            Write-Host "  Keine eindeutige Antwort innerhalb 30s." -ForegroundColor Yellow
            Write-Host "  Manueller Check:" -ForegroundColor Gray
            Write-Host "    Get-Content '$stderrLog' -Tail 30 -Wait" -ForegroundColor Gray
            if ($appPath) { Write-Host "    Get-Content '$appPath' -Tail 30 -Wait" -ForegroundColor Gray }
        }
    }
}

Write-Host ""
Write-Host "----------------------------------------------------------" -ForegroundColor Cyan
Write-Host "Naechste Schritte:" -ForegroundColor Cyan
Write-Host "  1. Posteingang von $To pruefen (ggf. Junk/Spam)" -ForegroundColor Gray
Write-Host "  2. Bei 'Access denied': 30-60min warten und nochmal" -ForegroundColor Gray
Write-Host "  3. Bei anderen Fehlern: troubleshooting.md #15" -ForegroundColor Gray
Write-Host "----------------------------------------------------------" -ForegroundColor Cyan

$global:LASTEXITCODE = 0
exit 0
