@echo off
REM ==================================================================
REM  MJ Dashboard - local backend (single file)
REM  Double-click. It reads Outlook on THIS PC (read-only: no email is
REM  ever changed or deleted) and serves the live dashboard page over
REM  http://localhost (no certificate, no prompts). Keep the black
REM  window open while you use it. No admin rights needed.
REM ==================================================================
setlocal
set "MJ_SELF=%~f0"
set "MJ_WORK=%TEMP%\MJ_Dashboard"
set "MJ_OUT=%~dp0."
set "MJ_URL=https://r3u-software.github.io/mj-dashboard/"
if not exist "%MJ_WORK%" mkdir "%MJ_WORK%"

echo Unpacking...
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$t=[IO.File]::ReadAllText($env:MJ_SELF,[Text.Encoding]::UTF8);$n='backend.ps1';$a=$t.IndexOf('::BEGIN '+$n);if($a -lt 0){exit 3};$a=$t.IndexOf([char]10,$a)+1;$b=$t.IndexOf('::END '+$n,$a);[IO.File]::WriteAllText((Join-Path $env:MJ_WORK $n),$t.Substring($a,$b-$a),(New-Object Text.UTF8Encoding($true)))"
if errorlevel 1 goto unpackfail
if not exist "%MJ_WORK%\backend.ps1" goto unpackfail

echo Starting backend (32-bit PowerShell)...
C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -NoProfile -File "%MJ_WORK%\backend.ps1" -CsvFolder "%MJ_OUT%" -DashboardUrl "%MJ_URL%"

if errorlevel 2 goto retry64
if errorlevel 1 goto scanfail
goto end

:retry64
echo.
echo Retrying with 64-bit PowerShell...
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -ExecutionPolicy Bypass -NoProfile -File "%MJ_WORK%\backend.ps1" -CsvFolder "%MJ_OUT%" -DashboardUrl "%MJ_URL%" -FinalAttempt
if errorlevel 1 goto scanfail
goto end

:unpackfail
echo.
echo ERROR: could not unpack the files. Make sure this .bat was not edited or cut short.
pause
exit /b 1

:scanfail
echo.
echo The backend reported an error. See the message above.
pause
exit /b 1

:end
exit /b 0
::BEGIN backend.ps1
param(
    [switch]$FinalAttempt,
    [int]$Port = 47615,
    [string]$CsvFolder = "",
    [string]$DashboardUrl = "",
    [string]$AllowOrigin = "https://r3u-software.github.io",
    [int]$SyncSeconds = 30,
    [switch]$NoBrowser,
    # opt-in: open the hosted dashboard on start (off by default - the page finds the backend by itself)
    [switch]$OpenBrowser,
    # serve HTTPS with a self-signed cert instead of plain http://localhost (asks Windows once to trust it)
    [switch]$Https,
    # developer switches (not used by the .bat): fake mailbox / skip the trust-store prompt
    [switch]$Demo,
    [switch]$SkipTrust,
    # optional: full path of "TCS Lookup Lists.xlsx" (suppliers, resolutions) - otherwise looked for next to the .bat
    [string]$TcsLists = ""
)

# ==================================================================
#  MJ Dashboard - local backend (READ-ONLY: it never changes, moves
#  or deletes any email)
#
#  The dashboard page lives on GitHub Pages (HTTPS). This script runs
#  on your PC, reads Outlook, and answers the page over plain HTTP on
#  http://localhost:<Port>. Browsers treat localhost as a secure origin,
#  so an HTTPS page may call it: no certificate, no Windows prompt,
#  no admin rights.
#  (-Https: serves a self-signed certificate instead, stored for the
#  current user only; Windows asks once to trust it.)
#  - Scans the Inbox (and subfolders) of every mailbox in the Outlook
#    profile, whole mailbox, no date limit
#  - Every SyncSeconds (30) after the first scan it asks Outlook for
#    mail that arrived since, and the page adds it without a rescan
#  - Only the allowed dashboard origin can read from it, and every
#    data request needs the PAIRING CODE shown in this window (other
#    pages on the same github.io address cannot guess it) plus the
#    per-run token
# ==================================================================

# ------------------------ SETTINGS (edit here) ---------------------

# Shared mailboxes NOT already showing in your Outlook folder list.
# Example: $SHARED_MAILBOXES = @("cgd.support@cummins.com")
$SHARED_MAILBOXES = @()

# Folders that are never scanned
$SKIP_FOLDERS = @("Deleted Items", "Junk Email", "Junk E-mail", "Drafts", "Sent Items", "Outbox",
                  "Conflicts", "Sync Issues", "Local Failures", "Server Failures", "RSS Feeds")

$CERT_SUBJECT = "CN=MJ Dashboard Local"
$VERSION = "2.3"
$LOOKBACK_DAYS = 7
# Outlook item classes that count as "email": 43 mail, 53 meeting request, 54/55/56 meeting
# accepted/declined/tentative, 46 delivery report (bounces). Meeting invites arrive as 53, not 43.
$MAIL_CLASSES = @(43, 53, 54, 55, 56, 46)

# -------------------------------------------------------------------

if ([string]::IsNullOrWhiteSpace($CsvFolder)) { $CsvFolder = $PSScriptRoot }
$CsvFolder = $CsvFolder.Trim().TrimEnd('"').TrimEnd('\')

$inv = [System.Globalization.CultureInfo]::InvariantCulture
$startedAt = Get-Date
$token = [Guid]::NewGuid().ToString("N")
$runId = [Guid]::NewGuid().ToString("N").Substring(0, 8)
$allowedOrigins = @($AllowOrigin -split ',' | ForEach-Object { $_.Trim().TrimEnd('/') } | Where-Object { $_ })

# ------------------------- pairing code ----------------------------
# The browser only tells us the ORIGIN (https://r3u-software.github.io),
# which every GitHub Pages site of that account shares. So the origin
# check alone cannot tell the dashboard apart from those other sites.
# A random code, shown only in this window, proves the request comes
# from the page the user typed it into. New code on every start.
$PAIR_ALPHABET = "ABCDEFGHJKMNPQRSTUVWXYZ23456789"   # no 0/O, 1/I/L: easy to read and type
$PAIR_MAX_WRONG = 20                                    # then a new code is made (stops guessing)
$script:pairWrong = 0
function New-PairCode {
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    $b = New-Object byte[] 1
    $sb = New-Object System.Text.StringBuilder
    $limit = 256 - (256 % $PAIR_ALPHABET.Length)
    while ($sb.Length -lt 8) {
        $rng.GetBytes($b)
        if ($b[0] -ge $limit) { continue }
        [void]$sb.Append($PAIR_ALPHABET[$b[0] % $PAIR_ALPHABET.Length])
    }
    $rng.Dispose()
    return $sb.ToString()
}
function Normalize-Pair([string]$s) { return ([string]$s).ToUpperInvariant() -replace '[^A-Z0-9]', '' }
function Show-PairCode([string]$note) {
    $shown = $script:pairCode.Substring(0, 4) + "-" + $script:pairCode.Substring(4)
    Write-Host ""
    Write-Host "  ============================================="
    if ($note) { Write-Host ("  " + $note) }
    Write-Host ("  PAIRING CODE:   " + $shown)
    Write-Host "  Type this code in the dashboard page when it asks."
    Write-Host "  Do not share it. It changes every time you start this."
    Write-Host "  ============================================="
    Write-Host ""
}
$script:pairCode = New-PairCode

$status = [ordered]@{
    state     = "starting"
    message   = "Starting"
    current   = ""
    processed = 0
    total     = 0
    mailboxes = @()
    startedAt = $startedAt.ToString("yyyy-MM-ddTHH:mm:ss")
    updatedAt = ""
    runId     = $runId
    token     = $token
    port      = $Port
    syncSeq   = 0
    syncTotal = 0
    syncedAt  = ""
    syncEvery = $SyncSeconds
    demo      = [bool]$Demo
}

$script:allRows = New-Object System.Collections.ArrayList
$script:newRows = New-Object System.Collections.ArrayList
$script:known = New-Object 'System.Collections.Generic.HashSet[string]'
$script:seq = 0
$script:storeIds = @{}
$script:folderCounts = @{}
$script:lastRelaunch = [DateTime]::MinValue
$script:listener = $null
$script:cert = $null
$script:lastPump = [DateTime]::MinValue
$script:csvName = ""

# ---------------------------- JSON helpers -------------------------
$jsonEval = [System.Text.RegularExpressions.MatchEvaluator]{
    param($m)
    $c = [int][char]$m.Value
    if ($c -eq 34) { return '\"' }
    if ($c -eq 92) { return '\\' }
    return ('\u{0:x4}' -f $c)
}
function Json-Str($v) {
    if ($null -eq $v) { return '""' }
    return '"' + [System.Text.RegularExpressions.Regex]::Replace([string]$v, '[\\"\x00-\x1f  ]', $jsonEval) + '"'
}
function Rows-ToJson($list) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('[')
    $first = $true
    foreach ($r in $list) {
        if (-not $first) { [void]$sb.Append(',') }
        $first = $false
        [void]$sb.Append('{"Subject":' + (Json-Str $r.Subject) + ',"SenderName":' + (Json-Str $r.SenderName) + ',"SenderEmail":' + (Json-Str $r.SenderEmail) + ',"Received":' + (Json-Str $r.Received) + ',"Mailbox":' + (Json-Str $r.Mailbox) + ',"Folder":' + (Json-Str $r.Folder) + ',"EntryID":' + (Json-Str $r.EntryID) + '}')
    }
    [void]$sb.Append(']')
    return $sb.ToString()
}

# Spreadsheet apps run a cell that starts with = + - @ (or tab / CR) as a
# formula, so an email subject like "=HYPERLINK(...)" could do harm when the
# CSV is opened. A leading apostrophe makes it plain text.
function Csv-Safe($v) {
    $t = [string]$v
    if ($t -match '^[=+\-@\t\r]') { return "'" + $t }
    return $t
}

# ------------------------ certificate (no admin) -------------------
function Ensure-Cert {
    $my = New-Object System.Security.Cryptography.X509Certificates.X509Store("My", "CurrentUser")
    $my.Open("ReadWrite")
    $cert = $null
    foreach ($c in $my.Certificates) {
        if ($c.Subject -eq $CERT_SUBJECT -and $c.HasPrivateKey -and $c.NotAfter -gt (Get-Date).AddDays(30)) { $cert = $c }
    }
    $my.Close()

    if (-not $cert) {
        Write-Host "First run: creating the local HTTPS certificate..."
        try {
            $cert = New-SelfSignedCertificate -Subject $CERT_SUBJECT -FriendlyName "MJ Dashboard local backend" `
                -CertStoreLocation "Cert:\CurrentUser\My" -KeyAlgorithm RSA -KeyLength 2048 `
                -KeyExportPolicy NonExportable -KeySpec KeyExchange `
                -Provider "Microsoft Enhanced RSA and AES Cryptographic Provider" `
                -KeyUsage DigitalSignature, KeyEncipherment -NotAfter (Get-Date).AddYears(5) `
                -TextExtension @("2.5.29.17={text}DNS=localhost&IPAddress=127.0.0.1")
        } catch {
            Fail ("Could not create the HTTPS certificate: " + $_.Exception.Message)
        }
    }

    if (-not $SkipTrust) {
        $root = New-Object System.Security.Cryptography.X509Certificates.X509Store("Root", "CurrentUser")
        $root.Open("ReadWrite")
        $trusted = $root.Certificates.Find("FindByThumbprint", $cert.Thumbprint, $false).Count -gt 0
        if (-not $trusted) {
            Write-Host ""
            Write-Host "Windows will now ask you ONCE to trust the MJ Dashboard certificate."
            Write-Host "Click YES. It is stored for your user only - no administrator rights needed."
            try {
                $pub = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(, $cert.RawData)
                $root.Add($pub)
            } catch {
                $root.Close()
                Fail "The certificate was not trusted (the Windows prompt was declined or blocked by policy). Run again and click Yes."
            }
        }
        $root.Close()
    }
    return $cert
}

# ------------------------------ HTTPS server -----------------------
# HttpListener needs administrator rights for HTTPS, so this uses a plain
# TcpListener on 127.0.0.1 + SslStream instead. It is polled (Pump-Http)
# from the scan loop, so everything stays on one thread (Outlook COM is
# single-threaded).
function Send-Resp($ssl, [int]$code, [string]$reason, [string]$ctype, [string]$text, [string]$origin) {
    $body = [System.Text.Encoding]::UTF8.GetBytes($text)
    $h = "HTTP/1.1 $code $reason`r`nContent-Type: $ctype; charset=utf-8`r`nContent-Length: $($body.Length)`r`nCache-Control: no-store`r`nConnection: close`r`nX-Content-Type-Options: nosniff`r`n"
    if ($origin -and ($allowedOrigins -contains $origin)) {
        $h += "Access-Control-Allow-Origin: $origin`r`nVary: Origin`r`nAccess-Control-Allow-Methods: GET, OPTIONS`r`nAccess-Control-Allow-Headers: *`r`nAccess-Control-Allow-Private-Network: true`r`nAccess-Control-Max-Age: 600`r`n"
    }
    $hb = [System.Text.Encoding]::ASCII.GetBytes($h + "`r`n")
    $ssl.Write($hb, 0, $hb.Length)
    if ($body.Length -gt 0) {
        $off = 0
        while ($off -lt $body.Length) {
            $n = [Math]::Min(65536, $body.Length - $off)
            $ssl.Write($body, $off, $n)
            $off += $n
        }
    }
    $ssl.Flush()
}

function Get-Query([string]$qs) {
    $q = @{}
    foreach ($pair in ($qs -split '&')) {
        if (-not $pair) { continue }
        $kv = $pair -split '=', 2
        $k = [Uri]::UnescapeDataString($kv[0])
        $v = ""
        if ($kv.Count -gt 1) { $v = [Uri]::UnescapeDataString($kv[1]) }
        $q[$k] = $v
    }
    return $q
}

function Status-Json {
    $status.updatedAt = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
    return (ConvertTo-Json -InputObject $status -Depth 6 -Compress)
}

function Route-Request($ssl, [string]$method, [string]$target, $hdr) {
    $origin = [string]$hdr["origin"]
    $path = $target
    $qs = ""
    $i = $target.IndexOf('?')
    if ($i -ge 0) { $path = $target.Substring(0, $i); $qs = $target.Substring($i + 1) }
    $q = Get-Query $qs
    $json = "application/json"
    $hostOk = ([string]$hdr["host"] -in @("localhost:$Port", "127.0.0.1:$Port"))

    if (-not $hostOk) { Send-Resp $ssl 400 "Bad Request" "text/plain" "Bad host" ""; return }

    if ($method -eq "OPTIONS") {
        if ($allowedOrigins -contains $origin) { Send-Resp $ssl 204 "No Content" "text/plain" "" $origin }
        else { Send-Resp $ssl 403 "Forbidden" "text/plain" "Origin not allowed" "" }
        return
    }
    if ($method -ne "GET") { Send-Resp $ssl 405 "Method Not Allowed" "text/plain" "" ""; return }

    if ($path -eq "/" -and -not $origin) {
        Send-Resp $ssl 200 "OK" "text/html" "<!doctype html><title>MJ Dashboard backend</title><body style='font-family:Segoe UI,sans-serif;padding:32px'><h2>MJ Dashboard backend is running</h2><p>Go back to the dashboard tab. If it asks for a pairing code, copy it from the black MJ Dashboard backend window.</p></body>" ""
        return
    }
    if ($path -eq "/ping") {
        Send-Resp $ssl 200 "OK" $json ('{"ok":true,"app":"mj-dashboard-backend","version":' + (Json-Str $VERSION) + ',"runId":"' + $runId + '"}') $origin
        return
    }
    if ($allowedOrigins -notcontains $origin) {
        Send-Resp $ssl 403 "Forbidden" $json '{"error":"origin not allowed"}' ""
        return
    }
    # every data endpoint (status, rows, new, open) needs the pairing code
    $given = Normalize-Pair ([string]$q["pair"])
    if ($given -ne $script:pairCode) {
        $err = "pair-required"
        if ($given) {
            $err = "pair-wrong"
            $script:pairWrong++
            if ($script:pairWrong -ge $PAIR_MAX_WRONG) {
                $script:pairWrong = 0
                $script:pairCode = New-PairCode
                Show-PairCode "Too many wrong codes were tried, so here is a NEW code."
            }
        }
        Send-Resp $ssl 401 "Unauthorized" $json ('{"error":"' + $err + '","runId":"' + $runId + '"}') $origin
        return
    }
    if ($path -eq "/status") {
        Send-Resp $ssl 200 "OK" $json (Status-Json) $origin
        return
    }
    if ([string]$q["token"] -ne $token) {
        Send-Resp $ssl 403 "Forbidden" $json '{"error":"wrong token - reload the dashboard"}' $origin
        return
    }
    switch ($path) {
        "/rows" {
            Send-Resp $ssl 200 "OK" $json ('{"runId":"' + $runId + '","seq":' + $script:seq + ',"rows":' + (Rows-ToJson $script:allRows) + '}') $origin
        }
        "/new" {
            $after = 0
            [void][int]::TryParse([string]$q["after"], [ref]$after)
            $list = New-Object System.Collections.ArrayList
            foreach ($r in $script:newRows) { if ($r.Seq -gt $after) { [void]$list.Add($r) } }
            Send-Resp $ssl 200 "OK" $json ('{"runId":"' + $runId + '","seq":' + $script:seq + ',"syncedAt":' + (Json-Str $status.syncedAt) + ',"rows":' + (Rows-ToJson $list) + '}') $origin
        }
        "/open" {
            $res = Open-Mail ([string]$q["id"]) ([string]$q["mb"])
            Send-Resp $ssl 200 "OK" $json ('{"ok":' + $(if ($res.ok) { 'true' } else { 'false' }) + ',"msg":' + (Json-Str $res.msg) + '}') $origin
        }
        "/tcs/mail" {
            $res = Get-TcsMail ([string]$q["id"]) ([string]$q["mb"])
            if ($res.ok) { Send-Resp $ssl 200 "OK" $json $res.json $origin }
            else { Send-Resp $ssl 200 "OK" $json ('{"ok":false,"msg":' + (Json-Str $res.msg) + '}') $origin }
        }
        "/tcs/lists" {
            Send-Resp $ssl 200 "OK" $json (Get-TcsLists ([string]$q["src"])) $origin
        }
        default { Send-Resp $ssl 404 "Not Found" $json '{"error":"not found"}' $origin }
    }
}

function Handle-Client($client) {
    $ssl = $null
    try {
        $client.ReceiveTimeout = 3000
        $client.SendTimeout = 15000
        if ($script:cert) {
            $ssl = New-Object System.Net.Security.SslStream($client.GetStream(), $false)
            $ssl.AuthenticateAsServer($script:cert, $false, [System.Security.Authentication.SslProtocols]::Tls12, $false)
        } else {
            $ssl = $client.GetStream()
        }

        $buf = New-Object byte[] 4096
        $text = ""
        while ($text.IndexOf("`r`n`r`n") -lt 0 -and $text.Length -lt 16384) {
            $n = $ssl.Read($buf, 0, $buf.Length)
            if ($n -le 0) { break }
            $text += [System.Text.Encoding]::ASCII.GetString($buf, 0, $n)
        }
        if ($text.IndexOf("`r`n`r`n") -lt 0) { return }
        $lines = $text -split "`r`n"
        $rl = $lines[0] -split ' '
        if ($rl.Count -lt 2) { return }
        $hdr = @{}
        for ($k = 1; $k -lt $lines.Count; $k++) {
            $c = $lines[$k].IndexOf(':')
            if ($c -gt 0) { $hdr[$lines[$k].Substring(0, $c).Trim().ToLower()] = $lines[$k].Substring($c + 1).Trim() }
        }
        Route-Request $ssl $rl[0] $rl[1] $hdr
    } catch {
        # aborted / timed-out connection (browsers open spare sockets) - ignore
        if ($Demo) { Write-Host ('[conn] ' + $_.Exception.GetType().Name + ': ' + $_.Exception.Message + ' / ' + $_.Exception.InnerException.Message) }
    } finally {
        try { if ($ssl) { $ssl.Close() } } catch { }
        try { $client.Close() } catch { }
    }
}

function Pump-Http([switch]$Force) {
    if (-not $script:listener) { return }
    if (-not $Force -and ([DateTime]::Now - $script:lastPump).TotalMilliseconds -lt 200) { return }
    $n = 0
    while ($n -lt 8 -and $script:listener.Pending()) {
        $n++
        Handle-Client ($script:listener.AcceptTcpClient())
    }
    $script:lastPump = [DateTime]::Now
}

function Push-Status { Pump-Http }

function Fail($msg) {
    Write-Host ""
    Write-Host ("ERROR: " + $msg)
    $status.state = "error"
    $status.message = $msg
    # stay up a few seconds so the dashboard can fetch the message
    $until = (Get-Date).AddSeconds(4)
    while ($script:listener -and (Get-Date) -lt $until) { Pump-Http -Force; Start-Sleep -Milliseconds 200 }
    exit 1
}

# ------------------------------ Outlook ----------------------------
$senderCache = @{}
function Get-SenderSmtp($mail) {
    try {
        $key = [string]$mail.SenderEmailAddress
        if ($key -and $senderCache.ContainsKey($key)) { return $senderCache[$key] }
        $smtp = ""
        if ($mail.SenderEmailType -eq "EX") {
            $ae = $mail.Sender
            if ($ae) {
                $exu = $ae.GetExchangeUser()
                if ($exu) { $smtp = [string]$exu.PrimarySmtpAddress }
            }
        } else {
            $smtp = $key
        }
        if ($key) { $senderCache[$key] = $smtp }
        return $smtp
    } catch { }
    return ""
}

# Returns a working Outlook namespace. If Outlook was closed after the scan,
# this starts it again (used by "Open in Outlook").
function Get-OutlookNs([switch]$Force) {
    $ErrorActionPreference = "Stop"
    $script:restarted = $false
    $script:coldStart = $false
    if (-not $Force) {
        try { $null = $script:ns.CurrentUser.Name; return $script:ns } catch { }
    }
    $script:coldStart = -not [bool](Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:ol) } catch { }
    $script:ol = New-Object -ComObject Outlook.Application
    $script:ns = $script:ol.GetNamespace("MAPI")
    try { $script:ns.Logon("", "", $false, $false) } catch { }
    $script:restarted = $true
    return $script:ns
}

function Get-MailItem($nsx, [string]$id, [string]$mb) {
    try {
        if ($script:storeIds.ContainsKey($mb)) { return $nsx.GetItemFromID($id, $script:storeIds[$mb]) }
        return $nsx.GetItemFromID($id)
    } catch { return $null }
}

# The Inbox of every mailbox (own + shared)
function Get-Targets($nsx) {
    $targets = New-Object System.Collections.ArrayList
    $seen = @{}
    $found = New-Object System.Collections.ArrayList
    foreach ($store in $nsx.Stores) {
        try { [void]$found.Add(@([string]$store.DisplayName, $store.GetDefaultFolder(6))) } catch { }
    }
    foreach ($addr in $SHARED_MAILBOXES) {
        try {
            $rcp = $nsx.CreateRecipient($addr)
            [void]$rcp.Resolve()
            if ($rcp.Resolved) { [void]$found.Add(@($addr, $nsx.GetSharedDefaultFolder($rcp, 6))) }
        } catch { }
    }
    foreach ($f in $found) {
        try { $id = [string]$f[1].EntryID } catch { continue }
        if ($seen.ContainsKey($id)) { continue }
        $seen[$id] = $true
        [void]$targets.Add([PSCustomObject]@{ Mailbox = $f[0]; Folder = $f[1] })
    }
    return , $targets
}

function Walk-Folders($fld, $mailbox, $path, $out) {
    $name = [string]$fld.Name
    if ($SKIP_FOLDERS -contains $name) { return }
    if ($path) { $fpath = $path + "\" + $name } else { $fpath = $name }
    [void]$out.Add([PSCustomObject]@{ Mailbox = $mailbox; Path = $fpath; Folder = $fld })
    try { foreach ($sub in $fld.Folders) { Walk-Folders $sub $mailbox $fpath $out } } catch { }
}

function New-Row($itm, $mailbox, $path) {
    return [PSCustomObject]@{
        Subject     = [string]$itm.Subject
        SenderName  = [string]$itm.SenderName
        SenderEmail = (Get-SenderSmtp $itm)
        Received    = $itm.ReceivedTime.ToString("yyyy-MM-dd HH:mm")
        Mailbox     = $mailbox
        Folder      = $path
        EntryID     = [string]$itm.EntryID
        Seq         = 0
    }
}

function Open-Mail([string]$id, [string]$mb) {
    $ok = $false
    $msg = "Could not open this email."
    try {
        if ($Demo) { return @{ ok = $false; msg = "Demo mode: there is no real Outlook email behind this row." } }
        if ($id -notmatch '^[0-9A-Fa-f]{10,600}$') { return @{ ok = $false; msg = "This email has no valid Outlook ID." } }
        $item = $null
        $nsx = $null
        try { $nsx = Get-OutlookNs } catch { $nsx = $null; $msg = "Could not start Outlook: " + $_.Exception.Message }
        if ($nsx) {
            $item = Get-MailItem $nsx $id $mb
            if (-not $item -and -not $script:restarted) {
                # connection may be stale (Outlook was closed): reconnect once and try again
                try { $nsx = Get-OutlookNs -Force; $item = Get-MailItem $nsx $id $mb } catch { $item = $null; $msg = "Could not start Outlook: " + $_.Exception.Message }
            }
            if (-not $item -and $script:restarted -and $script:coldStart) {
                # Outlook was just started: give it time to load the mailboxes
                $deadline = (Get-Date).AddSeconds(45)
                while (-not $item -and (Get-Date) -lt $deadline) {
                    Start-Sleep -Milliseconds 1500
                    $item = Get-MailItem $nsx $id $mb
                }
            }
        }
        if ($item) {
            $item.Display(); $ok = $true; $msg = ""
            try { $item.GetInspector.Activate() } catch { }
        }
        elseif ($nsx) { $msg = "Outlook could not find that email. It may have been moved or deleted." }
    } catch { $msg = "Outlook error: " + $_.Exception.Message }
    return @{ ok = $ok; msg = $msg }
}

# ------------- TCS report: read one email, its pictures, PDFs, TIFs, Excel, Word, TXT -------------
# Read-only. Pictures/PDF/TIF pages are read with the text recognition that is built into Windows
# (no install, no admin). Attachments are saved to a temp folder, read, then deleted.
$TCS_MAX_PAGES = 4        # pages read per PDF / TIF file
$TCS_MAX_PICS = 24        # pictures + pages per email (this email plus its earlier thread mails)
$TCS_MAX_THREAD = 6       # earlier mails of the same thread that are searched for attachments
$script:ocrState = $null
$script:ocrEngine = $null
$script:asTaskOp = $null
$script:asTaskAct = $null
$script:ocrNote = ""

function Init-Ocr {
    if ($null -ne $script:ocrState) { return $script:ocrState }
    $script:ocrState = $false
    try {
        Add-Type -AssemblyName System.Runtime.WindowsRuntime
        Add-Type -AssemblyName System.Drawing
        $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
        $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType = WindowsRuntime]
        $null = [Windows.Storage.StorageFile, Windows.Foundation, ContentType = WindowsRuntime]
        $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
        try { $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime] } catch { }
        $m = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
        $script:asTaskOp = $m | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
        $script:asTaskAct = $m | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
        $script:ocrEngine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
        if ($script:ocrEngine) { $script:ocrState = $true } else { $script:ocrNote = "Windows text recognition has no language installed, so pictures show without text." }
    } catch {
        $script:ocrState = $false
        $script:ocrNote = "Windows text recognition is not available on this PC, so pictures and PDFs show without text."
    }
    try { Add-Type -AssemblyName System.Drawing } catch { }
    return $script:ocrState
}
function Await-Op($op, [Type]$type) { $t = $script:asTaskOp.MakeGenericMethod($type).Invoke($null, @($op)); [void]$t.Wait(-1); return $t.Result }
function Await-Act($act) { $t = $script:asTaskAct.Invoke($null, @($act)); [void]$t.Wait(-1) }

function Ocr-Png([byte[]]$png) {
    if (-not $script:ocrState) { return "" }
    try {
        $ms = New-Object System.IO.MemoryStream(, $png)
        $ras = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($ms)
        $dec = Await-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($ras)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bmp = Await-Op ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $r = Await-Op ($script:ocrEngine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
        $t = [string]$r.Text
        $ms.Dispose()
        if ($t.Length -gt 8000) { $t = $t.Substring(0, 8000) }
        return $t
    } catch { return "" }
}

# One page or picture -> @{cap, src (small JPEG for the viewer), ocr (text read from it), ft}
function Pack-Image($img, [string]$cap, [string]$ft) {
    if ($img.Width -lt 120 -or $img.Height -lt 40 -or ($img.Width * $img.Height) -lt 25000) { $script:tcsSmall++; return $null }
    $w = [int]$img.Width; $h = [int]$img.Height
    $max = 9000
    if ($script:ocrEngine) { try { $max = [Math]::Min(9000, [int][Windows.Media.Ocr.OcrEngine]::MaxImageDimension - 10) } catch { } }
    $base = New-Object System.Drawing.Bitmap($w, $h)
    $g = [System.Drawing.Graphics]::FromImage($base)
    $g.Clear([System.Drawing.Color]::White)
    $g.DrawImage($img, 0, 0, $w, $h)
    $g.Dispose()
    $ocrBmp = $base
    if ([Math]::Max($w, $h) -gt $max) {
        $s = $max / [double][Math]::Max($w, $h)
        $ocrBmp = New-Object System.Drawing.Bitmap($base, [int][Math]::Round($w * $s), [int][Math]::Round($h * $s))
    }
    $ms = New-Object System.IO.MemoryStream
    $ocrBmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $ocr = Ocr-Png $ms.ToArray()
    $ms.Dispose()
    if ($ocrBmp -ne $base) { $ocrBmp.Dispose() }
    $sc = [Math]::Min(1.0, 1500.0 / [double][Math]::Max($w, $h))
    $nw = [int][Math]::Max(1, [Math]::Round($w * $sc)); $nh = [int][Math]::Max(1, [Math]::Round($h * $sc))
    $small = New-Object System.Drawing.Bitmap($nw, $nh)
    $g2 = [System.Drawing.Graphics]::FromImage($small)
    $g2.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g2.DrawImage($base, 0, 0, $nw, $nh)
    $g2.Dispose()
    $codec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' } | Select-Object -First 1
    $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
    $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]70)
    $ms2 = New-Object System.IO.MemoryStream
    $small.Save($ms2, $codec, $ep)
    $b64 = [Convert]::ToBase64String($ms2.ToArray())
    $ms2.Dispose(); $small.Dispose(); $base.Dispose()
    return [PSCustomObject]@{ cap = $cap; src = ('data:image/jpeg;base64,' + $b64); ocr = $ocr; ft = $ft }
}

function Read-PictureFile([string]$path, [string]$name, $pics, $notes) {
    $ext = [IO.Path]::GetExtension($name).ToLower()
    if ($ext -eq '.pdf') {
        if (-not $script:ocrState -and -not ("Windows.Data.Pdf.PdfDocument" -as [type])) { [void]$notes.Add("$name was not shown: this Windows cannot draw PDF pages."); return }
        try {
            $f = Await-Op ([Windows.Storage.StorageFile]::GetFileFromPathAsync($path)) ([Windows.Storage.StorageFile])
            $doc = Await-Op ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($f)) ([Windows.Data.Pdf.PdfDocument])
            $total = [int]$doc.PageCount
            $n = [Math]::Min($total, $TCS_MAX_PAGES)
            for ($i = 0; $i -lt $n; $i++) {
                if ($pics.Count -ge $TCS_MAX_PICS) { break }
                $pg = $doc.GetPage($i)
                $ras = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
                $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
                $opt.DestinationWidth = 1700
                Await-Act ($pg.RenderToStreamAsync($ras, $opt))
                $ras.Seek(0)
                $st = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($ras)
                $img = [System.Drawing.Image]::FromStream($st)
                $p = Pack-Image $img ("$name, page " + ($i + 1) + " of $total") "PDF"
                if ($p) { [void]$pics.Add($p) }
                $img.Dispose(); $st.Dispose(); $pg.Dispose()
            }
            if ($total -gt $n) { [void]$notes.Add("$name has $total pages, the first $n are shown.") }
        } catch { [void]$notes.Add("$name could not be read: " + $_.Exception.Message) }
        return
    }
    try {
        $img = [System.Drawing.Image]::FromFile($path)
        try {
            if ($ext -eq '.tif' -or $ext -eq '.tiff') {
                $dim = New-Object System.Drawing.Imaging.FrameDimension($img.FrameDimensionsList[0])
                $total = [int]$img.GetFrameCount($dim)
                $n = [Math]::Min($total, $TCS_MAX_PAGES)
                for ($i = 0; $i -lt $n; $i++) {
                    if ($pics.Count -ge $TCS_MAX_PICS) { break }
                    [void]$img.SelectActiveFrame($dim, $i)
                    $p = Pack-Image $img ("$name, page " + ($i + 1) + " of $total") "TIF"
                    if ($p) { [void]$pics.Add($p) }
                }
                if ($total -gt $n) { [void]$notes.Add("$name has $total pages, the first $n are shown.") }
            } else {
                if ($pics.Count -lt $TCS_MAX_PICS) {
                    $p = Pack-Image $img $name "IMG"
                    if ($p) { [void]$pics.Add($p) }
                }
            }
        } finally { $img.Dispose() }
    } catch { [void]$notes.Add("$name could not be read as a picture.") }
}

# ---- Excel / Word / text attachments -> plain text (no Office needed) ----
function Zip-Text($zip, [string]$entry) {
    $e = $zip.GetEntry($entry)
    if (-not $e) { return "" }
    $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
    try { return $sr.ReadToEnd() } finally { $sr.Close() }
}
function Read-XlsxText([string]$path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
    try {
        $ss = New-Object System.Collections.ArrayList
        $sx = Zip-Text $zip "xl/sharedStrings.xml"
        foreach ($m in [regex]::Matches($sx, '<si>(.*?)</si>', 'Singleline')) {
            $t = ([regex]::Matches($m.Groups[1].Value, '<t[^>]*>(.*?)</t>', 'Singleline') | ForEach-Object { $_.Groups[1].Value }) -join ''
            [void]$ss.Add([System.Net.WebUtility]::HtmlDecode($t))
        }
        $out = New-Object System.Text.StringBuilder
        $k = 0
        foreach ($e in ($zip.Entries | Where-Object { $_.FullName -match '^xl/worksheets/sheet\d+\.xml$' } | Sort-Object FullName | Select-Object -First 3)) {
            $k++
            [void]$out.AppendLine("--- sheet $k ---")
            $xml = Zip-Text $zip $e.FullName
            $rows = 0
            foreach ($rm in [regex]::Matches($xml, '<row[^>]*>(.*?)</row>', 'Singleline')) {
                $rows++; if ($rows -gt 300) { break }
                $cells = New-Object System.Collections.ArrayList
                foreach ($cm in [regex]::Matches($rm.Groups[1].Value, '<c ([^>]*?)(?:/>|>(.*?)</c>)', 'Singleline')) {
                    $attr = $cm.Groups[1].Value; $inner = $cm.Groups[2].Value
                    $v = ""
                    $vm = [regex]::Match($inner, '<v>(.*?)</v>', 'Singleline')
                    if ($attr -match 't="s"' -and $vm.Success) { $ix = [int]$vm.Groups[1].Value; if ($ix -lt $ss.Count) { $v = $ss[$ix] } }
                    elseif ($attr -match 't="inlineStr"') { $v = [System.Net.WebUtility]::HtmlDecode((([regex]::Matches($inner, '<t[^>]*>(.*?)</t>', 'Singleline') | ForEach-Object { $_.Groups[1].Value }) -join '')) }
                    elseif ($vm.Success) { $v = [System.Net.WebUtility]::HtmlDecode($vm.Groups[1].Value) }
                    [void]$cells.Add($v)
                }
                [void]$out.AppendLine(($cells -join "`t"))
            }
        }
        return $out.ToString()
    } finally { $zip.Dispose() }
}
function Read-DocxText([string]$path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
    try {
        $x = Zip-Text $zip "word/document.xml"
        $x = $x -replace '</w:p>', "`n" -replace '<w:tab/>', "`t" -replace '<w:br/>', "`n" -replace '<[^>]+>', ''
        return [System.Net.WebUtility]::HtmlDecode($x)
    } finally { $zip.Dispose() }
}

# attachments of a mail (and, one level down, of mails attached to it): pictures, PDF, TIF, Excel, Word, text, attached .msg
function Read-MailAttachments($atts, [string]$dir, $pics, $texts, $notes, $names, [int]$depth, [string]$tag = "") {
    $n = 0
    foreach ($att in $atts) {
        $n++
        $name = ""
        try { $name = [string]$att.FileName } catch { continue }
        if (-not $name) { continue }
        if ($tag) { [void]$names.Add("   " + $tag + ": " + $name) }
        elseif ($depth -eq 0) { [void]$names.Add($name) }
        else { [void]$names.Add("   inside attached mail: " + $name) }
        $atype = 1
        try { $atype = [int]$att.Type } catch { }
        if ($atype -eq 5 -and [IO.Path]::GetExtension($name).ToLower() -ne '.msg') { $name = $name + ".msg" }   # attached Outlook item
        $safe = ("d" + $depth + "_" + $n.ToString("00") + "_" + ($name -replace '[^\w\.\- ]', '_'))
        $fp = Join-Path $dir $safe
        try { $att.SaveAsFile($fp) } catch { [void]$notes.Add("$name could not be saved from Outlook."); continue }
        $ext = [IO.Path]::GetExtension($name).ToLower()
        if ($ext -in @('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff', '.pdf')) {
            # replies repeat the same inline pictures in every mail of a thread: read each one once
            $hash = ""
            try { $hash = [BitConverter]::ToString([System.Security.Cryptography.MD5]::Create().ComputeHash([IO.File]::ReadAllBytes($fp))) } catch { }
            if ($hash -and $script:tcsSeen.ContainsKey($hash)) { $script:tcsDup++; continue }
            if ($hash) { $script:tcsSeen[$hash] = 1 }
            Read-PictureFile $fp $name $pics $notes
        } elseif ($ext -in @('.txt', '.csv', '.log', '.eml')) {
            $t = [IO.File]::ReadAllText($fp); if ($t.Length -gt 20000) { $t = $t.Substring(0, 20000) }
            [void]$texts.Add([PSCustomObject]@{ cap = $name; ft = "TXT"; text = $t })
        } elseif ($ext -eq '.xlsx') {
            try { $t = Read-XlsxText $fp; if ($t.Length -gt 20000) { $t = $t.Substring(0, 20000) }; [void]$texts.Add([PSCustomObject]@{ cap = $name; ft = "XLS"; text = $t }) } catch { [void]$notes.Add("$name could not be read.") }
        } elseif ($ext -eq '.docx') {
            try { $t = Read-DocxText $fp; if ($t.Length -gt 20000) { $t = $t.Substring(0, 20000) }; [void]$texts.Add([PSCustomObject]@{ cap = $name; ft = "DOC"; text = $t }) } catch { [void]$notes.Add("$name could not be read.") }
        } elseif ($ext -in @('.xls', '.doc')) {
            [void]$notes.Add("$name is an old Office format. Save it as .xlsx or .docx to read it here.")
        } elseif ($ext -eq '.msg' -and $depth -lt 2) {
            $inner = $null
            try { $inner = $script:ns.OpenSharedItem($fp) } catch { $inner = $null }
            if ($inner) {
                try {
                    $bt = [string]$inner.Body; if ($bt.Length -gt 20000) { $bt = $bt.Substring(0, 20000) }
                    [void]$texts.Add([PSCustomObject]@{ cap = ("Attached mail: " + [string]$inner.Subject); ft = "MSG"; text = ($inner.Subject + "`n" + $bt) })
                    Read-MailAttachments $inner.Attachments $dir $pics $texts $notes $names ($depth + 1) $tag
                } catch { }
                try { $inner.Close(1) } catch { }
            } else { [void]$notes.Add("$name (an attached email) could not be opened.") }
        }
    }
}

# earlier / later mails of the same conversation (pictures and TIFs are often only on those)
function Get-ThreadItems($item, [int]$max) {
    $out = New-Object System.Collections.ArrayList
    $seen = @{}
    try { $seen[[string]$item.EntryID] = 1 } catch { }
    $conv = $null
    try { $conv = $item.GetConversation() } catch { $conv = $null }
    if ($conv) {
        try {
            $q = New-Object System.Collections.Queue
            foreach ($r in $conv.GetRootItems()) { $q.Enqueue($r) }
            $guard = 0
            while ($q.Count -gt 0 -and $guard -lt 80) {
                $guard++
                $it = $q.Dequeue()
                $eid = ""; try { $eid = [string]$it.EntryID } catch { }
                if ($eid -and -not $seen.ContainsKey($eid)) {
                    $seen[$eid] = 1
                    $cls = 0; try { $cls = [int]$it.Class } catch { }
                    if ($cls -eq 43) { [void]$out.Add($it) }
                }
                try { foreach ($c in $conv.GetChildren($it)) { $q.Enqueue($c) } } catch { }
            }
        } catch { }
    }
    if ($out.Count -eq 0) {
        # no conversation view on this store: look for the same topic in the mail's folder and in Sent Items
        try {
            $topic = [string]$item.ConversationTopic
            if ($topic) {
                $flt = "[ConversationTopic] = '" + $topic.Replace("'", "''") + "'"
                $flds = New-Object System.Collections.ArrayList
                try { [void]$flds.Add($item.Parent) } catch { }
                try { [void]$flds.Add($item.Parent.Store.GetDefaultFolder(5)) } catch { }
                foreach ($fld in $flds) {
                    try {
                        foreach ($it in $fld.Items.Restrict($flt)) {
                            $eid = ""; try { $eid = [string]$it.EntryID } catch { }
                            if ($eid -and -not $seen.ContainsKey($eid)) { $seen[$eid] = 1; [void]$out.Add($it) }
                            if ($out.Count -ge 40) { break }
                        }
                    } catch { }
                }
            }
        } catch { }
    }
    $withAtt = @($out | Where-Object { try { $_.Attachments.Count -gt 0 } catch { $false } })
    $sorted = @($withAtt | Sort-Object { try { [datetime]$_.ReceivedTime } catch { try { [datetime]$_.SentOn } catch { [datetime]::MinValue } } } -Descending)
    return @($sorted | Select-Object -First $max)
}

function Read-ThreadAttachments($item, [string]$dir, $pics, $texts, $notes, $names) {
    $tn = 0; $tm = 0
    try {
        foreach ($ti in (Get-ThreadItems $item $TCS_MAX_THREAD)) {
            if ($pics.Count -ge $TCS_MAX_PICS) { break }
            $tn++
            $tw = ""; try { $tw = ([datetime]$ti.ReceivedTime).ToString("dd MMM yyyy") } catch { }
            $tt = ""; try { $tt = ([string]$ti.SenderName) } catch { }
            $tag = "earlier mail " + $tw
            $pb = $pics.Count; $xb = $texts.Count
            $td = Join-Path $dir ("t" + $tn); New-Item -ItemType Directory -Force $td | Out-Null
            try { Read-MailAttachments $ti.Attachments $td $pics $texts $notes $names 1 $tag } catch { }
            for ($k = $pb; $k -lt $pics.Count; $k++) { $pics[$k].cap = "[" + $tag + ", " + $tt + "] " + $pics[$k].cap }
            for ($k = $xb; $k -lt $texts.Count; $k++) { $texts[$k].cap = "[" + $tag + "] " + $texts[$k].cap }
            if ($pics.Count -gt $pb -or $texts.Count -gt $xb) { $tm++ }
        }
    } catch { }
    if ($tm -gt 0) { [void]$notes.Add("Also read the attachments of $tm other mail(s) in this thread. Their pictures are marked 'earlier mail'.") }
    elseif ($tn -eq 0) { [void]$notes.Add("No other mail in this thread has attachments that Outlook could return.") }
}

function Get-TcsMail([string]$id, [string]$mb) {
    $res = @{ ok = $false; msg = "Could not read this email." }
    $dir = Join-Path $env:TEMP ("MJ_Dashboard\tcs_" + [Guid]::NewGuid().ToString("N").Substring(0, 8))
    try {
        $pics = New-Object System.Collections.ArrayList
        $texts = New-Object System.Collections.ArrayList
        $notes = New-Object System.Collections.ArrayList
        $names = New-Object System.Collections.ArrayList
        [void](Init-Ocr)
        if ($script:ocrNote) { [void]$notes.Add($script:ocrNote) }
        New-Item -ItemType Directory -Force $dir | Out-Null
        $subj = ""; $from = ""; $when = ""; $body = ""

        if ($Demo) {
            # a drawn "invoice" picture so the whole picture-reading path can be tried without Outlook
            $bm = New-Object System.Drawing.Bitmap(1100, 420)
            $gr = [System.Drawing.Graphics]::FromImage($bm); $gr.Clear([System.Drawing.Color]::White)
            $ft = New-Object System.Drawing.Font("Arial", 22)
            $lines = @("Document Information   Record ID: 5474328", "Supplier Code 16584   Hitachi Construction Machinery (Australia)", "Voucher Number 8723985   Invoice Number SI2143461", "PO No 5637375   Entered By: af16m", "TOTAL AUD 1,640.80")
            for ($k = 0; $k -lt $lines.Count; $k++) { $gr.DrawString($lines[$k], $ft, [System.Drawing.Brushes]::Black, 20, 20 + $k * 70) }
            $gr.Dispose()
            $dp = Join-Path $dir "demo_invoice.png"; $bm.Save($dp, [System.Drawing.Imaging.ImageFormat]::Png); $bm.Dispose()
            [void]$names.Add("demo_invoice.png")
            Read-PictureFile $dp "demo_invoice.png" $pics $notes
            $subj = "FW: Demo - REVERSAL VO# 8723985"; $from = "Demo Sender"; $when = (Get-Date).ToString("dd MMM yyyy HH:mm")
            $body = "Please help to reverse VO# 8723985. Incorrect PO quantity allocation.`r`n`r`nInvoice SI2143461 was processed against the wrong line.`r`nThanks, MJ"
        } else {
            if ($id -notmatch '^[0-9A-Fa-f]{10,600}$') { return @{ ok = $false; msg = "This email has no valid Outlook ID." } }
            $nsx = $null; $item = $null
            try { $nsx = Get-OutlookNs } catch { return @{ ok = $false; msg = "Could not start Outlook: " + $_.Exception.Message } }
            $item = Get-MailItem $nsx $id $mb
            if (-not $item -and -not $script:restarted) { try { $nsx = Get-OutlookNs -Force; $item = Get-MailItem $nsx $id $mb } catch { } }
            if (-not $item) { return @{ ok = $false; msg = "Outlook could not find that email. It may have been moved or deleted." } }
            $subj = [string]$item.Subject
            $from = [string]$item.SenderName
            try { $when = $item.ReceivedTime.ToString("dd MMM yyyy HH:mm") } catch { }
            $body = [string]$item.Body
            $script:tcsSmall = 0
            $script:tcsSeen = @{}
            $script:tcsDup = 0
            Read-MailAttachments $item.Attachments $dir $pics $texts $notes $names 0
            Read-ThreadAttachments $item $dir $pics $texts $notes $names
            if ($script:tcsDup -gt 0) { [void]$notes.Add("$($script:tcsDup) repeated picture(s) from the thread were shown once.") }
            if ($script:tcsSmall -gt 0) { [void]$notes.Add("$($script:tcsSmall) small image(s) such as logos were skipped.") }
            if ($pics.Count -ge $TCS_MAX_PICS) { [void]$notes.Add("The limit of $TCS_MAX_PICS pictures per email was reached; later pages were not read.") }
            $lk = @([regex]::Matches($body, 'https?://[^\s>)]*(?:sharepoint\.com|1drv\.ms|onedrive\.live\.com)') | ForEach-Object { $_.Value } | Select-Object -Unique)
            if ($lk.Count -gt 0) { [void]$notes.Add("This email links to $($lk.Count) OneDrive or SharePoint file(s) instead of attaching them. The backend cannot download links: open them in Outlook.") }
        }
        if ($body.Length -gt 14000) { $body = $body.Substring(0, 14000) }
        $body = ($body -replace '<mailto:[^>]*>', '' -replace '<https?://[^>]*>', '' -replace '\r\n', "`n" -replace '[ \t]+\n', "`n" -replace '\n{3,}', "`n`n").Trim()

        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('{"ok":true,"subj":' + (Json-Str $subj) + ',"from":' + (Json-Str $from) + ',"when":' + (Json-Str $when) + ',"body":' + (Json-Str $body))
        [void]$sb.Append(',"atts":[' + (($names | ForEach-Object { Json-Str $_ }) -join ',') + ']')
        [void]$sb.Append(',"pics":[')
        $first = $true
        foreach ($p in $pics) {
            if (-not $first) { [void]$sb.Append(',') }; $first = $false
            [void]$sb.Append('{"cap":' + (Json-Str $p.cap) + ',"ft":' + (Json-Str $p.ft) + ',"src":' + (Json-Str $p.src) + ',"ocr":' + (Json-Str $p.ocr) + '}')
        }
        foreach ($t in $texts) {
            if (-not $first) { [void]$sb.Append(',') }; $first = $false
            [void]$sb.Append('{"cap":' + (Json-Str $t.cap) + ',"ft":' + (Json-Str $t.ft) + ',"text":' + (Json-Str $t.text) + '}')
        }
        [void]$sb.Append('],"notes":[' + (($notes | ForEach-Object { Json-Str $_ }) -join ',') + ']}')
        return @{ ok = $true; json = $sb.ToString() }
    } catch {
        return @{ ok = $false; msg = "Could not read this email: " + $_.Exception.Message }
    } finally {
        try { if (Test-Path $dir) { Remove-Item -Recurse -Force $dir -ErrorAction SilentlyContinue } } catch { }
    }
}


# ---- supplier / resolution lists (an .xlsx kept on THIS PC, never in the public repo) ----
function Read-XlsxGrid([string]$path, [string[]]$want) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
    $out = @{}
    try {
        $ss = New-Object System.Collections.ArrayList
        foreach ($m in [regex]::Matches((Zip-Text $zip "xl/sharedStrings.xml"), '<si>(.*?)</si>', 'Singleline')) {
            $t = ([regex]::Matches($m.Groups[1].Value, '<t[^>]*>(.*?)</t>', 'Singleline') | ForEach-Object { $_.Groups[1].Value }) -join ''
            [void]$ss.Add([System.Net.WebUtility]::HtmlDecode($t))
        }
        $rels = @{}
        foreach ($m in [regex]::Matches((Zip-Text $zip "xl/_rels/workbook.xml.rels"), '<Relationship [^>]*?>', 'Singleline')) {
            $id = [regex]::Match($m.Value, 'Id="([^"]+)"').Groups[1].Value
            $tg = [regex]::Match($m.Value, 'Target="([^"]+)"').Groups[1].Value
            $rels[$id] = $tg.TrimStart('/')
        }
        foreach ($m in [regex]::Matches((Zip-Text $zip "xl/workbook.xml"), '<sheet [^>]*?>', 'Singleline')) {
            $nm = [System.Net.WebUtility]::HtmlDecode([regex]::Match($m.Value, 'name="([^"]+)"').Groups[1].Value)
            if ($want -notcontains $nm) { continue }
            $rid = [regex]::Match($m.Value, 'r:id="([^"]+)"').Groups[1].Value
            $tg = [string]$rels[$rid]
            if ($tg -notmatch '^xl/') { $tg = "xl/" + $tg }
            $xml = Zip-Text $zip $tg
            $rows = New-Object System.Collections.ArrayList
            foreach ($rm in [regex]::Matches($xml, '<row[^>]*>(.*?)</row>', 'Singleline')) {
                $cells = @{}
                $maxc = -1
                foreach ($cm in [regex]::Matches($rm.Groups[1].Value, '<c ([^>]*?)(?:/>|>(.*?)</c>)', 'Singleline')) {
                    $attr = $cm.Groups[1].Value; $inner = $cm.Groups[2].Value
                    $col = [regex]::Match($attr, 'r="([A-Z]+)\d+"').Groups[1].Value
                    if (-not $col) { continue }
                    $ci = 0; foreach ($ch in $col.ToCharArray()) { $ci = $ci * 26 + ([int]$ch - 64) }
                    $ci--
                    $v = ""
                    $vm = [regex]::Match($inner, '<v>(.*?)</v>', 'Singleline')
                    if ($attr -match 't="s"' -and $vm.Success) { $ix = [int]$vm.Groups[1].Value; if ($ix -lt $ss.Count) { $v = $ss[$ix] } }
                    elseif ($attr -match 't="inlineStr"') { $v = [System.Net.WebUtility]::HtmlDecode((([regex]::Matches($inner, '<t[^>]*>(.*?)</t>', 'Singleline') | ForEach-Object { $_.Groups[1].Value }) -join '')) }
                    elseif ($vm.Success) { $v = [System.Net.WebUtility]::HtmlDecode($vm.Groups[1].Value) }
                    $cells[$ci] = $v
                    if ($ci -gt $maxc) { $maxc = $ci }
                }
                $arr = New-Object string[] ($maxc + 1)
                for ($i = 0; $i -le $maxc; $i++) { if ($cells.ContainsKey($i)) { $arr[$i] = [string]$cells[$i] } else { $arr[$i] = "" } }
                [void]$rows.Add($arr)
            }
            $out[$nm] = $rows
        }
    } finally { $zip.Dispose() }
    return $out
}

# download the list from a "anyone with the link" Google Drive file (link pasted on the report page; nothing is stored in the repo)
function Get-DriveList([string]$src) {
    $m = [regex]::Match($src, '/d/([A-Za-z0-9_-]{20,90})')
    if (-not $m.Success) { $m = [regex]::Match($src, '[?&]id=([A-Za-z0-9_-]{20,90})') }
    if (-not $m.Success -and $src -match '^[A-Za-z0-9_-]{20,90}$') { $id = $src } elseif ($m.Success) { $id = $m.Groups[1].Value } else { return $null }
    $tmp = Join-Path $env:TEMP "MJ_Dashboard\TCS Lookup Lists (Drive).xlsx"
    try {
        New-Item -ItemType Directory -Force (Split-Path $tmp) | Out-Null
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $wc = New-Object Net.WebClient
        $wc.DownloadFile("https://drive.google.com/uc?export=download&id=" + $id, $tmp)
        $b = [IO.File]::ReadAllBytes($tmp)
        if ($b.Length -gt 4 -and $b[0] -eq 0x50 -and $b[1] -eq 0x4B) { return $tmp }
        $script:driveErr = "The Drive link did not give an Excel file. In Drive, open the file, press Share and set General access to Anyone with the link."
    } catch { $script:driveErr = "Could not download from Drive: " + $_.Exception.Message }
    return $null
}

function Get-TcsLists([string]$src) {
    $script:driveErr = ""
    $name = "TCS Lookup Lists.xlsx"
    $cands = @()
    if ($TcsLists) { $cands += $TcsLists }
    $cands += (Join-Path $CsvFolder $name)
    $cands += (Join-Path (Join-Path $CsvFolder "TCS Processing Error") $name)
    try { $cands += (Join-Path (Join-Path (Split-Path $CsvFolder -Parent) "TCS Processing Error") $name) } catch { }
    # the Google Drive copy (Drive for desktop mounts "My Drive" on a drive letter or in the user folder)
    $sub = "R3U Projects\MJ Dashboard\TCS Processing Error\" + $name
    $cands += (Join-Path $env:USERPROFILE ("My Drive\" + $sub))
    $cands += (Join-Path $env:USERPROFILE ("Google Drive\My Drive\" + $sub))
    foreach ($dl in [char[]]"GHIJKLMNOPQRSTUVWXYZ") { $cands += ($dl + ":\My Drive\" + $sub) }
    $cands += (Join-Path $env:USERPROFILE ("Downloads\" + $name))
    $path = $null
    if ($src) { $path = Get-DriveList $src }
    if (-not $path) {
        # default link: a one-line text file "TCS list link.txt" (the Drive file link) next to the .bat, so the link never goes to the public repo
        $lcs = @($cands | Where-Object { $_ } | ForEach-Object { Join-Path (Split-Path $_ -Parent) "TCS list link.txt" } | Select-Object -Unique)
        $lf = $lcs | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
        if ($lf) {
            $ln = $null
            try { $ln = Get-Content -LiteralPath $lf -ErrorAction Stop | Where-Object { $_ -and $_.Trim() -and -not $_.Trim().StartsWith('#') } | Select-Object -First 1 } catch { }
            if ($ln) { $path = Get-DriveList ([string]$ln).Trim() }
        }
    }
    if (-not $path) { $path = $cands | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) } | Select-Object -First 1 }
    if (-not $path) {
        $why = $script:driveErr
        if (-not $why) { $why = "No supplier list found. Save a text file named 'TCS list link.txt' next to the .bat with the Drive file link on one line, or press 'Supplier list: Drive link...'." }
        return '{"found":false,"error":' + (Json-Str $why) + '}'
    }
    try {
        $g = Read-XlsxGrid $path @("Suppliers", "Resolutions", "Errors", "TCS processors", "Resolved by")
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('{"found":true,"path":' + (Json-Str $path))
        foreach ($pair in @(@("suppliers", "Suppliers"), @("resolutions", "Resolutions"), @("errors", "Errors"), @("procs", "TCS processors"), @("by", "Resolved by"))) {
            [void]$sb.Append(',"' + $pair[0] + '":[')
            $first = $true; $skip = $true
            if ($g.ContainsKey($pair[1])) {
                foreach ($r in $g[$pair[1]]) {
                    if ($skip) { $skip = $false; continue }   # header row
                    if (-not $first) { [void]$sb.Append(',') }; $first = $false
                    [void]$sb.Append('[' + (($r | ForEach-Object { Json-Str $_ }) -join ',') + ']')
                }
            }
            [void]$sb.Append(']')
        }
        [void]$sb.Append('}')
        return $sb.ToString()
    } catch { return '{"found":false,"error":' + (Json-Str $_.Exception.Message) + '}' }
}

# ------------------- auto-refresh: pick up new mail ----------------
function Add-NewRow($row) {
    if ($row.EntryID -and -not $script:known.Add($row.EntryID)) { return $false }
    $script:seq++
    $row.Seq = $script:seq
    [void]$script:allRows.Add($row)
    [void]$script:newRows.Add($row)
    return $true
}

function Sync-NewMail {
    $added = 0
    if ($Demo) {
        $subs = @("Payment advice 4500", "Invoice INV-7781 query", "Automatic reply: Out of office", "Statement of account", "PO 90012 confirmation")
        for ($k = 0; $k -lt (Get-Random -Minimum 1 -Maximum 4); $k++) {
            $row = [PSCustomObject]@{
                Subject = ($subs | Get-Random); SenderName = "Demo Sender"; SenderEmail = "demo@example.com"
                Received = (Get-Date).ToString("yyyy-MM-dd HH:mm"); Mailbox = "Demo mailbox"; Folder = "Inbox"
                EntryID = ([Guid]::NewGuid().ToString("N") + "00000000"); Seq = 0
            }
            if (Add-NewRow $row) { $added++ }
        }
    } else {
        $cycle = Get-Date
        try {
            # Outlook was closed: start it again (in the background) so auto-sync keeps working.
            # Retried at most once a minute while Outlook is still loading.
            $wasClosed = -not [bool](Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)
            if ($wasClosed) {
                if (([DateTime]::Now - $script:lastRelaunch).TotalSeconds -lt 60) { return }
                $script:lastRelaunch = [DateTime]::Now
                Write-Host ("{0}  Outlook is closed - starting it again..." -f (Get-Date -Format "HH:mm:ss"))
                $nsx = Get-OutlookNs -Force
                $script:folderCounts.Clear()   # re-check every folder once it is back
                Start-Sleep -Seconds 5
            } else {
                $nsx = Get-OutlookNs
            }
            # Outlook can download mail late (account catching up, was offline) and the email keeps its
            # ORIGINAL received time, so "since the last check" would miss it. Instead: when a folder's
            # item count changed, look back $LOOKBACK_DAYS days and keep whatever is not known yet.
            $cutoff = $cycle.AddDays(-$LOOKBACK_DAYS)   # no Restrict(): its date text is parsed by Windows regional settings
            $folders = New-Object System.Collections.ArrayList
            foreach ($t in (Get-Targets $nsx)) { Walk-Folders $t.Folder $t.Mailbox "" $folders }
            foreach ($f in $folders) {
                Pump-Http
                try {
                    $key = $f.Mailbox + "|" + $f.Path
                    $cnt = [int]$f.Folder.Items.Count
                    if ($script:folderCounts.ContainsKey($key) -and $script:folderCounts[$key] -eq $cnt) { continue }
                    $items = $f.Folder.Items
                    $items.Sort("[ReceivedTime]", $true)
                    $itm = $items.GetFirst()
                    while ($itm) {
                        try {
                            if ($itm.ReceivedTime -lt $cutoff) { break }
                            if (($MAIL_CLASSES -contains [int]$itm.Class) -and -not $script:known.Contains([string]$itm.EntryID)) {
                                if (Add-NewRow (New-Row $itm $f.Mailbox $f.Path)) { $added++ }
                            }
                        } catch { }
                        $itm = $items.GetNext()
                    }
                    $script:folderCounts[$key] = $cnt
                } catch { }
            }
        } catch {
            Write-Host ("Auto-refresh skipped: " + $_.Exception.Message)
            return
        }
    }
    $status.syncSeq = $script:seq
    $status.syncTotal = $status.syncTotal + $added
    $status.syncedAt = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
    if ($added -gt 0) { Write-Host ("{0}  {1} new email(s) synced" -f (Get-Date -Format "HH:mm:ss"), $added) }
}

# =============================== START ===============================
Write-Host "MJ Dashboard backend v$VERSION"

# 1. certificate (only with -Https)
if ($Https) { $script:cert = Ensure-Cert }

# 2. Outlook (exit code 2 = let the .bat retry with 64-bit PowerShell)
if (-not $Demo) {
    try {
        $ol = New-Object -ComObject Outlook.Application
    } catch {
        if (-not $FinalAttempt) { exit 2 }
        Fail "Could not start Outlook. Open Outlook once, then run again."
    }
    $ns = $ol.GetNamespace("MAPI")
}

# 3. local web server (before the scan, so the page can show live progress)
try {
    $l = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
    $l.Start()
    $script:listener = $l
} catch {
    Write-Host ("ERROR: port $Port is busy. The backend is probably already running in another window - close that one first.")
    exit 1
}
Write-Host ("Listening on " + $(if ($script:cert) { "https" } else { "http" }) + "://localhost:$Port (this PC only)")
Show-PairCode ""

# 4. open the hosted dashboard only if asked (-OpenBrowser); avoids a duplicate tab when started from the page
if ($DashboardUrl -and $OpenBrowser -and -not $NoBrowser) { try { Start-Process $DashboardUrl } catch { } }

try {
    if ($Demo) {
        $status.mailboxes = @("Demo mailbox")
        $status.state = "scanning"; $status.message = "Reading emails"; $status.total = 600
        $subs = @("Payment advice 4500", "Invoice INV-7781 query", "Automatic reply: Out of office", "Statement of account", "PO 90012 confirmation",
                  "Remittance for June", "Weekly newsletter - 20% off", "Accepted: Supplier review meeting", "Overdue invoice reminder", "Bank details change request")
        $demoRows = New-Object System.Collections.ArrayList
        for ($k = 0; $k -lt 600; $k++) {
            [void]$demoRows.Add([PSCustomObject]@{
                Subject = ($subs[$k % $subs.Count] + " " + (1000 + $k)); SenderName = "Sender " + ($k % 17); SenderEmail = "sender" + ($k % 17) + "@example.com"
                Received = (Get-Date).AddDays(-($k % 90)).AddHours(-($k % 9)).ToString("yyyy-MM-dd HH:mm"); Mailbox = "Demo mailbox"; Folder = "Inbox"
                EntryID = ("{0:x40}" -f $k); Seq = 0 })
            if ($k % 50 -eq 0) { $status.processed = $k; Pump-Http -Force; Start-Sleep -Milliseconds 250 }
        }
        foreach ($r in $demoRows) { [void]$script:known.Add($r.EntryID) }
        $sorted = @($demoRows | Sort-Object Received -Descending)
        $processed = 600
    } else {
        $targets = Get-Targets $ns
        if ($targets.Count -eq 0) { Fail "No mailbox Inbox found in this Outlook profile." }

        $status.mailboxes = @($targets | ForEach-Object { $_.Mailbox })
        $status.message = "Counting emails"
        Push-Status

        # ---- first pass: count emails so the progress bar is real ----
        $records = New-Object System.Collections.ArrayList
        $script:grandTotal = 0

        function Collect-Folder($fld, $mailbox, $path) {
            $name = [string]$fld.Name
            if ($SKIP_FOLDERS -contains $name) { return }
            if ($path) { $fpath = $path + "\" + $name } else { $fpath = $name }

            $items = $null
            $cnt = 0
            try { $items = $fld.Items; $cnt = [int]$items.Count } catch { $items = $null; $cnt = 0 }

            if ($items -and $cnt -gt 0) {
                [void]$records.Add([PSCustomObject]@{ Mailbox = $mailbox; Path = $fpath; Items = $items; Count = $cnt })
                $script:grandTotal += $cnt
            }
            if (-not $script:storeIds.ContainsKey($mailbox)) { try { $script:storeIds[$mailbox] = [string]$fld.StoreID } catch { } }
            $status.current = $mailbox + " > " + $fpath
            $status.total = $script:grandTotal
            Push-Status

            try { foreach ($sub in $fld.Folders) { Collect-Folder $sub $mailbox $fpath } } catch { }
        }

        foreach ($t in $targets) { Collect-Folder $t.Folder $t.Mailbox "" }

        $total = $script:grandTotal
        Write-Host ("Found {0} emails across {1} mailbox(es). Collecting..." -f $total, $targets.Count)

        $status.state = "scanning"
        $status.message = "Reading emails"
        $status.total = $total
        Push-Status

        # ---- second pass: collect every email ----
        $script:lastSync = Get-Date
        $processed = 0
        $lastPush = Get-Date

        foreach ($rec in $records) {
            $status.current = $rec.Mailbox + " > " + $rec.Path
            foreach ($itm in $rec.Items) {
                $processed++
                try {
                    if ($MAIL_CLASSES -contains [int]$itm.Class) {
                        $row = New-Row $itm $rec.Mailbox $rec.Path
                        [void]$script:allRows.Add($row)
                        if ($row.EntryID) { [void]$script:known.Add($row.EntryID) }
                    }
                } catch { }

                if (([DateTime]::Now - $lastPush).TotalMilliseconds -ge 250) {
                    $status.processed = $processed
                    Pump-Http
                    Write-Host ("`rScanning: {0} / {1} emails" -f $processed, $total) -NoNewline
                    $lastPush = Get-Date
                }
            }
        }
        $sorted = @($script:allRows | Sort-Object Received -Descending)
    }

    # ---- finish ----
    $script:allRows.Clear()
    foreach ($r in $sorted) { [void]$script:allRows.Add($r) }

    $csvName = ""
    if (-not $Demo -and $sorted.Count -gt 0) {
        $csvName = "EmailSubjects_" + (Get-Date -Format "yyyyMMdd_HHmmss") + ".csv"
        try { $sorted | Select-Object @{n='Subject';e={Csv-Safe $_.Subject}}, @{n='SenderName';e={Csv-Safe $_.SenderName}}, @{n='SenderEmail';e={Csv-Safe $_.SenderEmail}}, Received, @{n='Mailbox';e={Csv-Safe $_.Mailbox}}, @{n='Folder';e={Csv-Safe $_.Folder}}, EntryID | Export-Csv -Path (Join-Path $CsvFolder $csvName) -NoTypeInformation -Encoding UTF8 }
        catch { $csvName = ""; Write-Host ("Could not save the CSV: " + $_.Exception.Message) }
    }
    $status.csv = $csvName
    $status.csvFolder = $CsvFolder
    $status.processed = $processed
    $status.current = ""
    $status.syncedAt = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
    $status.message = "Done"
    $status.state = "done"

    $elapsed = ((Get-Date) - $startedAt).TotalSeconds
    Write-Host ""
    Write-Host ("DONE. {0} emails collected in {1:N0}s." -f $sorted.Count, $elapsed)
    if ($csvName) { Write-Host ("Saved: " + (Join-Path $CsvFolder $csvName)) }
    Write-Host ""
    Write-Host "Keep this window open: the dashboard reads from it, 'Open in Outlook' uses it,"
    Write-Host "and it checks for new mail every $SyncSeconds seconds. Close it (or press Ctrl+C) when finished."
    Show-PairCode "Dashboard asking for a code? Use this one:"

    # ---- serve + auto-refresh until the window is closed ----
    $script:lastSync = if ($script:lastSync) { $script:lastSync } else { Get-Date }
    $nextSync = (Get-Date).AddSeconds($SyncSeconds)
    while ($true) {
        Pump-Http -Force
        if ((Get-Date) -ge $nextSync) {
            Sync-NewMail
            $nextSync = (Get-Date).AddSeconds($SyncSeconds)
        }
        Start-Sleep -Milliseconds 100
    }
}
catch {
    Fail ("Scan stopped: " + $_.Exception.Message)
}
finally {
    try { if ($script:listener) { $script:listener.Stop() } } catch { }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ol) } catch { }
}
::END backend.ps1
