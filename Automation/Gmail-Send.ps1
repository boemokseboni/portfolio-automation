<#
    Gmail-Send.ps1 - shared helper functions (dot-sourced by the other scripts).

    Sends email through the Gmail API using OAuth: a refresh token, stored encrypted in
    gmail.token.xml, is swapped for a short-lived access token each time we send.
    The token only carries the gmail.send scope: it can send mail as you and nothing else.
#>

function ConvertTo-Base64Url([byte[]]$Bytes) {
    return [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
}

function ConvertFrom-SecureToPlain([securestring]$Secure) {
    $ptr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($Secure)
    try { return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr) }
    finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr) }
}

function Get-GmailAccessToken([string]$TokenFile) {
    if (-not (Test-Path $TokenFile)) { throw "Gmail token file not found: $TokenFile. Run Setup-GmailOAuth.ps1 first." }
    $t = Import-Clixml $TokenFile   # only decrypts for the same Windows user on the same computer
    $body = @{
        client_id     = $t.ClientId
        client_secret = (ConvertFrom-SecureToPlain $t.ClientSecret)
        refresh_token = (ConvertFrom-SecureToPlain $t.RefreshToken)
        grant_type    = 'refresh_token'
    }
    try {
        $r = Invoke-RestMethod -Method Post -Uri 'https://oauth2.googleapis.com/token' -Body $body -TimeoutSec 20
    }
    catch {
        throw "Google refused the saved token (it may have been revoked or expired). Run Setup-GmailOAuth.ps1 again. Details: $($_.Exception.Message)"
    }
    return $r.access_token
}

function Send-GmailApiMessage {
    param(
        [Parameter(Mandatory)] [string]$TokenFile,
        [Parameter(Mandatory)] [string]$From,
        [Parameter(Mandatory)] [string]$To,
        [Parameter(Mandatory)] [string]$Subject,
        [Parameter(Mandatory)] [string]$HtmlBody,
        [string]$AttachmentPath
    )
    $token    = Get-GmailAccessToken -TokenFile $TokenFile
    $nl       = "`r`n"
    $boundary = 'part_' + [guid]::NewGuid().ToString('N')
    $subj64   = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($Subject))
    $html64   = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($HtmlBody), [Base64FormattingOptions]::InsertLineBreaks)

    $mime  = "From: $From$nl"
    $mime += "To: $To$nl"
    $mime += "Subject: =?UTF-8?B?${subj64}?=$nl"
    $mime += "MIME-Version: 1.0$nl"
    $mime += "Content-Type: multipart/mixed; boundary=`"$boundary`"$nl$nl"
    $mime += "--$boundary$nl"
    $mime += "Content-Type: text/html; charset=`"UTF-8`"$nl"
    $mime += "Content-Transfer-Encoding: base64$nl$nl"
    $mime += "$html64$nl"
    if ($AttachmentPath -and (Test-Path $AttachmentPath)) {
        $name  = Split-Path $AttachmentPath -Leaf
        $file64 = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($AttachmentPath), [Base64FormattingOptions]::InsertLineBreaks)
        $mime += "--$boundary$nl"
        $mime += "Content-Type: application/pdf; name=`"$name`"$nl"
        $mime += "Content-Disposition: attachment; filename=`"$name`"$nl"
        $mime += "Content-Transfer-Encoding: base64$nl$nl"
        $mime += "$file64$nl"
    }
    $mime += "--$boundary--$nl"

    $payload = @{ raw = (ConvertTo-Base64Url ([System.Text.Encoding]::UTF8.GetBytes($mime))) } | ConvertTo-Json -Compress
    Invoke-RestMethod -Method Post -Uri 'https://gmail.googleapis.com/gmail/v1/users/me/messages/send' `
        -Headers @{ Authorization = "Bearer $token" } -ContentType 'application/json' -Body $payload -TimeoutSec 60 | Out-Null
}
