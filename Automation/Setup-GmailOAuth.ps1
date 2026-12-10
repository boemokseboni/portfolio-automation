<#
.SYNOPSIS
    One-time setup: connect the portfolio reports to Gmail with OAuth (send-only).

.DESCRIPTION
    1. Reads the Desktop-app client file you downloaded from Google Cloud
       (client_secret*.json in this folder).
    2. Opens your browser so you can sign in to Google and approve ONE permission:
       "Send email on your behalf" (scope: gmail.send).
    3. Receives Google's answer on a temporary local address on this computer only
       (http://127.0.0.1), using PKCE and a state check so the answer can't be faked.
    4. Saves the client details and refresh token ENCRYPTED in gmail.token.xml.
       Windows encrypts it with your account, so it only works for you, on this laptop.
    5. Sends you a test email.

.EXAMPLE
    .\Setup-GmailOAuth.ps1
#>
param(
    [string]$TokenFile = (Join-Path $PSScriptRoot 'gmail.token.xml')
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
. (Join-Path $PSScriptRoot 'Gmail-Send.ps1')

$settings = Get-Content (Join-Path $PSScriptRoot 'settings.json') -Raw | ConvertFrom-Json
$account  = $settings.Email.From

# ---- 1. Client file from Google Cloud ----
$clientFile = Get-ChildItem -Path $PSScriptRoot -Filter 'client_secret*.json' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $clientFile) { throw 'No client_secret*.json file found in the Automation folder. Download it from Google Cloud (Clients > your Desktop client > Download JSON) and save it here.' }
$client = (Get-Content $clientFile.FullName -Raw | ConvertFrom-Json).installed
if (-not $client) { throw "$($clientFile.Name) is not a Desktop app client. In Google Cloud, create the client with Application type = Desktop app." }

# ---- 2. PKCE + state (protect the sign-in answer) ----
$rand = New-Object byte[] 32
[System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($rand)
$verifier  = ConvertTo-Base64Url $rand
$challenge = ConvertTo-Base64Url ([System.Security.Cryptography.SHA256]::Create().ComputeHash([System.Text.Encoding]::ASCII.GetBytes($verifier)))
$state     = [guid]::NewGuid().ToString('N')

# ---- 3. Temporary local listener for Google's answer ----
$port     = Get-Random -Minimum 49152 -Maximum 65000
$redirect = "http://127.0.0.1:$port/"
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add($redirect)
$listener.Start()

$scope = 'https://www.googleapis.com/auth/gmail.send'
$query = [ordered]@{
    client_id             = $client.client_id
    redirect_uri          = $redirect
    response_type         = 'code'
    scope                 = $scope
    access_type           = 'offline'
    prompt                = 'consent'
    code_challenge        = $challenge
    code_challenge_method = 'S256'
    state                 = $state
    login_hint            = $account
}
$authUrl = 'https://accounts.google.com/o/oauth2/v2/auth?' + (($query.Keys | ForEach-Object { $_ + '=' + [uri]::EscapeDataString([string]$query[$_]) }) -join '&')

Write-Host ''
Write-Host 'Opening your browser to sign in to Google...' -ForegroundColor Cyan
Write-Host "Sign in as $account and allow 'Send email on your behalf'."
Write-Host "If you see 'Google hasn't verified this app': click Advanced, then 'Go to ... (unsafe)'. It's your own app."
Write-Host 'Waiting up to 5 minutes...'
Start-Process $authUrl

try {
    $task = $listener.GetContextAsync()
    if (-not $task.Wait([TimeSpan]::FromMinutes(5))) { throw 'Timed out waiting for the Google sign-in (5 minutes). Run the setup again.' }
    $ctx         = $task.Result
    $code        = $ctx.Request.QueryString['code']
    $oauthError  = $ctx.Request.QueryString['error']
    $returnState = $ctx.Request.QueryString['state']
    $headline    = $(if ($code) { 'Connected. You can close this tab and go back to PowerShell.' } else { 'Sign-in did not finish. Go back to PowerShell for details.' })
    $page  = [System.Text.Encoding]::UTF8.GetBytes("<html><body style='font-family:Segoe UI,Arial,sans-serif;padding:40px'><h2>$headline</h2></body></html>")
    $ctx.Response.ContentType     = 'text/html; charset=utf-8'
    $ctx.Response.ContentLength64 = $page.Length
    $ctx.Response.OutputStream.Write($page, 0, $page.Length)
    $ctx.Response.OutputStream.Close()
}
finally { $listener.Stop() }

if ($oauthError) { throw "Google returned an error: $oauthError" }
if ($returnState -ne $state) { throw 'Security check failed (state did not match). Run the setup again.' }
if (-not $code) { throw 'Google did not return an authorization code.' }

# ---- 4. Swap the one-time code for tokens ----
$tok = Invoke-RestMethod -Method Post -Uri 'https://oauth2.googleapis.com/token' -TimeoutSec 20 -Body @{
    code          = $code
    client_id     = $client.client_id
    client_secret = $client.client_secret
    redirect_uri  = $redirect
    grant_type    = 'authorization_code'
    code_verifier = $verifier
}
if (-not $tok.refresh_token) { throw 'Google did not return a refresh token. Remove the app at myaccount.google.com/permissions and run the setup again.' }

[pscustomobject]@{
    Account      = $account
    ClientId     = $client.client_id
    ClientSecret = (ConvertTo-SecureString $client.client_secret -AsPlainText -Force)
    RefreshToken = (ConvertTo-SecureString $tok.refresh_token -AsPlainText -Force)
    Scope        = $tok.scope
    CreatedBy    = "$env:USERDOMAIN\$env:USERNAME"
    Created      = (Get-Date).ToString('yyyy-MM-dd HH:mm')
} | Export-Clixml -Path $TokenFile

Write-Host ''
Write-Host "Saved encrypted token to $(Split-Path $TokenFile -Leaf)." -ForegroundColor Green
Write-Host "Permission granted: $($tok.scope)"

# ---- 5. Test email ----
Send-GmailApiMessage -TokenFile $TokenFile -From $account -To $settings.Email.To `
    -Subject 'Portfolio reports: Gmail connected' `
    -HtmlBody '<p style="font-family:Segoe UI,Arial,sans-serif">Your portfolio reports can now send email. This connection can only <b>send</b> mail; it cannot read your inbox.</p>'
Write-Host "Test email sent to $($settings.Email.To). Check your inbox." -ForegroundColor Green
Write-Host ''
Write-Host 'Next:'
Write-Host '  1. In settings.json, under Email, change "Enabled": false to true.'
Write-Host "  2. Delete $($clientFile.Name) from this folder. Its details are now stored encrypted, so the plain copy isn't needed."
