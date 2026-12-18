<#
.SYNOPSIS
  Prints one number for a status bar: Teams chats with unread messages, or
  unread mail in your Outlook Focused inbox. Made for RSB's `text` widget, but
  any bar that runs a command and shows its first line will do.

.DESCRIPTION
  Teams (default): GET /me/chats?$expand=lastMessagePreview
    A chat counts as unread when its last message is newer than
    viewpoint.lastMessageReadDateTime, was not sent by you, is a real message
    (not a system event) and the chat is not hidden. The 200 most recently
    active chats are checked.

  Mail (-Mode mail): unread messages in the inbox's Focused tab
    (inferenceClassification eq 'focused'). With -AllInbox: the whole inbox
    (mailFolder.unreadItemCount).

  Output: the count; "sign in" when there is no usable sign-in; nothing and
  exit code 1 on a network or API error (RSB then shows "--").

  Sign-in: delegated Chat.Read + Mail.ReadBasic, Microsoft identity platform,
  browser sign-in (authorization code + PKCE, localhost redirect) or device
  code. By default it uses Microsoft's public client "Microsoft Graph Command
  Line Tools", so no app registration is needed unless your organisation
  requires one (see README). Only the refresh token is kept, encrypted with
  Windows DPAPI for the current user, in %USERPROFILE%\.m365-unread\token-<app id>.dat.

.EXAMPLE
  .\m365-unread.ps1 -Login            # once: sign in in your browser
  .\m365-unread.ps1                   # unread Teams chats
  .\m365-unread.ps1 -Mode mail        # unread Focused mail
  .\m365-unread.ps1 -Logout           # forget the stored token
#>
param(
    [ValidateSet('teams', 'mail', 'meeting')] [string]$Mode = 'teams',
    [switch]$AllInbox,
    [switch]$Login,
    [switch]$DeviceCode,
    [switch]$Logout,
    # Your own app registration (public client), if your organisation needs one.
    [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e',   # Microsoft Graph Command Line Tools
    # Your tenant ID or domain, to sign in to one organisation only.
    [string]$Tenant = 'organizations'
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)   # meeting subjects can be any language
Add-Type -AssemblyName System.Web
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Authority = "https://login.microsoftonline.com/$Tenant/oauth2/v2.0"
$Graph     = 'https://graph.microsoft.com'
$Scope     = "$Graph/Chat.Read $Graph/Mail.ReadBasic $Graph/Calendars.ReadBasic offline_access"   # asked for at sign-in
$UseScope  = switch ($Mode) {
    'mail'    { "$Graph/Mail.ReadBasic offline_access" }
    'meeting' { "$Graph/Calendars.ReadBasic offline_access" }
    default   { "$Graph/Chat.Read offline_access" }
}
$SoonMinutes = 15   # a meeting this close wins over the one you're in
$MaxSubject  = 24   # characters of the meeting subject shown on the bar
# Not under AppData: Windows gives packaged apps (some terminals and editors) a
# private copy of it, so a sign-in there would be invisible to the bar.
$Dir       = Join-Path $env:USERPROFILE '.m365-unread'
# One file per app: a refresh token only works with the app that issued it.
$TokenFile = Join-Path $Dir "token-$ClientId.dat"
$MaxPages  = 4   # 50 chats a page, most recent first

function Save-RefreshToken([string]$rt) {
    if (-not (Test-Path $Dir)) { New-Item -ItemType Directory -Path $Dir | Out-Null }
    # ConvertFrom-SecureString without a key = DPAPI, current user scope.
    # Write to a temp file and swap it in, so a widget refreshing at the same
    # moment never reads a half-written file.
    $tmp = "$TokenFile.$PID.tmp"
    ConvertTo-SecureString $rt -AsPlainText -Force | ConvertFrom-SecureString | Set-Content -Path $tmp -Encoding ASCII
    for ($try = 0; ; $try++) {
        try { Move-Item -Path $tmp -Destination $TokenFile -Force -ErrorAction Stop; return }
        catch {
            # Another widget is reading the file this instant: wait and retry.
            if ($try -ge 4) { Remove-Item $tmp -ErrorAction SilentlyContinue; throw }
            Start-Sleep -Milliseconds 200
        }
    }
}

function Read-RefreshToken {
    if (-not (Test-Path $TokenFile)) { return $null }
    for ($try = 0; ; $try++) {
        try {
            $ss = Get-Content $TokenFile -Raw | ForEach-Object { $_.Trim() } | ConvertTo-SecureString
            return [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss))
        } catch {
            if ($try -ge 2) { throw }
            Start-Sleep -Milliseconds 300   # the other widget may be swapping the file in
        }
    }
}

function Get-JwtClaim([string]$jwt, [string]$name) {
    $p = $jwt.Split('.')[1].Replace('-', '+').Replace('_', '/')
    switch ($p.Length % 4) { 2 { $p += '==' } 3 { $p += '=' } }
    ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($p)) | ConvertFrom-Json).$name
}

function Get-OAuthError($errorRecord) {
    try { return ($errorRecord.ErrorDetails.Message | ConvertFrom-Json) } catch { return $null }
}

# ---- Sign out ----
if ($Logout) {
    Remove-Item $TokenFile -ErrorAction SilentlyContinue
    'Signed out: stored token removed.'
    exit 0
}

# ---- Browser sign-in: authorization code + PKCE, one-shot localhost listener ----
if ($Login) {
    $l = [Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback, 0); $l.Start()
    $port = $l.LocalEndpoint.Port; $l.Stop()
    $redirect = "http://localhost:$port/"
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create()
    $b = New-Object byte[] 32; $rng.GetBytes($b)
    $b64u = { param($x) [Convert]::ToBase64String($x).TrimEnd('=').Replace('+', '-').Replace('/', '_') }
    $verifier  = & $b64u $b
    $challenge = & $b64u ([Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::ASCII.GetBytes($verifier)))
    $rng.GetBytes($b); $state = & $b64u $b
    $authUrl = "$Authority/authorize?client_id=$ClientId&response_type=code&redirect_uri=$([Uri]::EscapeDataString($redirect))" +
               "&scope=$([Uri]::EscapeDataString($Scope))&code_challenge=$challenge&code_challenge_method=S256&state=$state&prompt=select_account"

    $http = [Net.HttpListener]::new(); $http.Prefixes.Add($redirect); $http.Start()
    Write-Host 'Opening your browser to sign in to Microsoft (Teams chats, mail and calendar, read-only)...' -ForegroundColor Cyan
    Write-Host 'If no browser window appears, open this link:'
    Write-Host $authUrl
    Start-Process $authUrl
    $task = $http.GetContextAsync()
    if (-not $task.Wait([TimeSpan]::FromMinutes(10))) { $http.Stop(); Write-Host 'Sign-in timed out.' -ForegroundColor Red; exit 1 }
    $ctx = $task.Result
    $q = [Web.HttpUtility]::ParseQueryString($ctx.Request.Url.Query)
    $ok = $q['code'] -and $q['state'] -eq $state
    $html = if ($ok) { 'Signed in. You can close this tab.' } else { "Sign-in failed: $([Net.WebUtility]::HtmlEncode($q['error_description']))" }
    $bytes = [Text.Encoding]::UTF8.GetBytes("<html><body style='font-family:sans-serif'><p>$html</p></body></html>")
    $ctx.Response.ContentType = 'text/html; charset=utf-8'
    $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length); $ctx.Response.Close(); $http.Stop()
    if (-not $ok) { Write-Host "Sign-in failed: $($q['error']) - $($q['error_description'])" -ForegroundColor Red; exit 1 }
    try {
        $t = Invoke-RestMethod -Method Post -Uri "$Authority/token" -Body @{
            grant_type = 'authorization_code'; client_id = $ClientId; code = $q['code']
            redirect_uri = $redirect; code_verifier = $verifier; scope = $Scope
        }
    } catch {
        Write-Host "Token exchange failed: $($_.ErrorDetails.Message)" -ForegroundColor Red; exit 1
    }
    Save-RefreshToken $t.refresh_token
    Write-Host 'Signed in. Your bar picks this up at its next refresh.' -ForegroundColor Green
    exit 0
}

# ---- Device-code sign-in (for when a localhost redirect is not possible) ----
if ($DeviceCode) {
    $dc = Invoke-RestMethod -Method Post -Uri "$Authority/devicecode" -Body @{ client_id = $ClientId; scope = $Scope }
    Write-Host ''
    Write-Host $dc.message -ForegroundColor Cyan
    Write-Host ''
    $deadline = (Get-Date).AddSeconds([int]$dc.expires_in)
    $interval = [int]$dc.interval
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds $interval
        try {
            $t = Invoke-RestMethod -Method Post -Uri "$Authority/token" -Body @{
                grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
                client_id   = $ClientId
                device_code = $dc.device_code
            }
            Save-RefreshToken $t.refresh_token
            Write-Host 'Signed in. Your bar picks this up at its next refresh.' -ForegroundColor Green
            exit 0
        } catch {
            $err = Get-OAuthError $_
            if ($err.error -eq 'authorization_pending') { continue }
            if ($err.error -eq 'slow_down') { $interval += 5; continue }
            Write-Host "Sign-in failed: $($err.error) - $($err.error_description)" -ForegroundColor Red
            exit 1
        }
    }
    Write-Host 'Sign-in timed out. Run with -DeviceCode again.' -ForegroundColor Red
    exit 1
}

# ---- Bar mode: print one line ----
$rt = Read-RefreshToken
if (-not $rt) { 'sign in'; exit 0 }

try {
    $t = Invoke-RestMethod -Method Post -Uri "$Authority/token" -TimeoutSec 15 -Body @{
        grant_type    = 'refresh_token'
        client_id     = $ClientId
        refresh_token = $rt
        scope         = $UseScope
    }
} catch {
    $err = Get-OAuthError $_
    if ($err.error -eq 'invalid_grant' -or $err.error -eq 'interaction_required') { 'sign in'; exit 0 }
    exit 1   # network trouble: the bar shows --
}
if ($t.refresh_token) {
    try { Save-RefreshToken $t.refresh_token } catch { }   # the stored token still works; try again next refresh
}
$hdr = @{ Authorization = "Bearer $($t.access_token)" }

if ($Mode -eq 'meeting') {
    # Meetings from 4 h ago (to catch the one you're in) to 24 h ahead, times in UTC.
    $now  = [DateTimeOffset]::UtcNow
    $from = $now.AddHours(-4).ToString('yyyy-MM-ddTHH:mm:ssZ')
    $to   = $now.AddHours(24).ToString('yyyy-MM-ddTHH:mm:ssZ')
    $u = "$Graph/v1.0/me/calendarView?startDateTime=$from&endDateTime=$to&`$orderby=start/dateTime" +
         "&`$top=50&`$select=subject,start,end,isAllDay,isCancelled,showAs,responseStatus"
    $h = @{ Authorization = "Bearer $($t.access_token)"; Prefer = 'outlook.timezone="UTC"' }
    $events = (Invoke-RestMethod -Uri $u -Headers $h -TimeoutSec 15).value | Where-Object {
        -not $_.isAllDay -and -not $_.isCancelled -and $_.showAs -ne 'free' -and
        $_.responseStatus.response -ne 'declined'
    } | ForEach-Object {
        [pscustomobject]@{
            Subject = if ($_.subject) { $_.subject.Trim() } else { '(no subject)' }
            Start   = [DateTimeOffset]::Parse($_.start.dateTime + 'Z')
            End     = [DateTimeOffset]::Parse($_.end.dateTime + 'Z')
        }
    } | Where-Object { $_.End -gt $now }

    $current = $events | Where-Object { $_.Start -le $now } | Select-Object -First 1
    $next    = $events | Where-Object { $_.Start -gt $now } | Sort-Object Start | Select-Object -First 1
    function Get-Short([string]$s) { if ($s.Length -gt $MaxSubject) { $s.Substring(0, $MaxSubject - 1).TrimEnd() + [char]0x2026 } else { $s } }
    function Get-Span([TimeSpan]$ts) {
        $m = [int][Math]::Ceiling($ts.TotalMinutes)
        if ($m -lt 60) { "${m}m" } else { '{0}h {1:00}m' -f [int][Math]::Floor($m / 60), ($m % 60) }
    }

    if ($next -and ($next.Start - $now).TotalMinutes -le $SoonMinutes) {
        "$(Get-Short $next.Subject) in $(Get-Span ($next.Start - $now))"
    } elseif ($current) {
        "Now: $(Get-Short $current.Subject), $(Get-Span ($current.End - $now)) left"
    } elseif ($next) {
        $left = $next.Start - $now
        if ($left.TotalHours -lt 2) { "$(Get-Short $next.Subject) in $(Get-Span $left)" }
        else { "$(Get-Short $next.Subject) at $($next.Start.ToLocalTime().ToString('HH:mm'))" }
    } else {
        ''   # nothing in the next 24 h: RSB hides the widget
    }
    exit 0
}

if ($Mode -eq 'mail') {
    if ($AllInbox) {
        $f = Invoke-RestMethod -Uri "$Graph/v1.0/me/mailFolders/inbox?`$select=unreadItemCount" -Headers $hdr -TimeoutSec 15
        "$($f.unreadItemCount)"
    } else {
        $u = "$Graph/v1.0/me/mailFolders/inbox/messages?`$filter=isRead eq false and inferenceClassification eq 'focused'&`$count=true&`$top=1&`$select=id"
        $r = Invoke-RestMethod -Uri $u -Headers $hdr -TimeoutSec 15
        "$($r.'@odata.count')"
    }
    exit 0
}

$me     = Get-JwtClaim $t.access_token 'oid'
$url    = "$Graph/v1.0/me/chats?`$expand=lastMessagePreview&`$orderby=lastMessagePreview/createdDateTime%20desc&`$top=50"
$unread = 0

for ($page = 0; $page -lt $MaxPages -and $url; $page++) {
    $r = Invoke-RestMethod -Uri $url -Headers $hdr -TimeoutSec 15
    foreach ($c in $r.value) {
        $m = $c.lastMessagePreview
        if (-not $m -or $m.isDeleted -or $m.messageType -ne 'message') { continue }
        if ($c.viewpoint.isHidden) { continue }
        if ($m.from.user.id -eq $me) { continue }
        $readAt = if ($c.viewpoint.lastMessageReadDateTime) { [DateTimeOffset]$c.viewpoint.lastMessageReadDateTime } else { [DateTimeOffset]::MinValue }
        if ([DateTimeOffset]$m.createdDateTime -gt $readAt) { $unread++ }
    }
    $url = $r.'@odata.nextLink'
}

"$unread"
