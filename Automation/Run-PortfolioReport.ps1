<#
.SYNOPSIS
    Portfolio report: Daily, Weekly or Monthly dashboard.

.DESCRIPTION
    1. Reads Fidelity's Accounts_History.csv and rebuilds positions, cash and deposits
       the same way Section 1 of the R model does.
    2. Gets prices from Yahoo for your holdings, the benchmark, the market pulse funds
       and your watchlist.
    3. Works out the period change ("today", "this week" or "last month") and what each
       holding added or subtracted.
    4. Builds "Action items" (things you can act on) and "Good to know" (moves and what
       they mean for you), judged against your own weight bands.
    5. Weekly and Monthly: look-through sector split vs. the world market, US/international
       and Core/Satellite split, market pulse, watchlist, money in.
    6. Saves an HTML dashboard and a PDF copy in Automation\Reports (synced by OneDrive),
       sends a short ntfy push, and emails the dashboard when email is switched on.
    7. Runs a read-only access check and writes one audit-log line per run.

.PARAMETER Mode
    Daily, Weekly (default) or Monthly.
.PARAMETER NoNotify
    Skip the phone push and email. Use while testing.
.PARAMETER NoPdf
    Skip making the PDF.
.PARAMETER Open
    Open the finished dashboard in your browser.
.PARAMETER OnlyOnFirstBusinessDay
    Used by the monthly scheduled task: exit quietly unless today is the first
    weekday of the month.

.EXAMPLE
    .\Run-PortfolioReport.ps1 -Mode Weekly -NoNotify -Open

.NOTES
    Location: <Investing Portfolio>\Automation\Run-PortfolioReport.ps1
    Written for Windows PowerShell 5.1 (also works in PowerShell 7).
#>
[CmdletBinding()]
param(
    [ValidateSet('Daily', 'Weekly', 'Monthly')]
    [string]$Mode = 'Weekly',
    [switch]$NoNotify,
    [switch]$NoPdf,
    [switch]$Open,
    [switch]$OnlyOnFirstBusinessDay,
    [switch]$Redact
)
# Redact = public-safe copy: every dollar amount is replaced with a placeholder BEFORE the
# file is written (the real numbers never reach the file). No push, no email.
if ($Redact) { $NoNotify = [switch]$true }

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$startTime = Get-Date
$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$UA  = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'

# ---------------------------------------------------------------------------
# Monthly task guard: only run on the first weekday of the month
# ---------------------------------------------------------------------------
if ($OnlyOnFirstBusinessDay) {
    $today = (Get-Date).Date
    $first = $today.AddDays(1 - $today.Day)
    while ([int]$first.DayOfWeek -eq 0 -or [int]$first.DayOfWeek -eq 6) { $first = $first.AddDays(1) }
    if ($today -ne $first) { exit 0 }
}

# ---------------------------------------------------------------------------
# Paths and settings
# ---------------------------------------------------------------------------
$AutomationDir = $PSScriptRoot
$ProjectDir    = Split-Path $AutomationDir -Parent
$LogDir        = Join-Path $AutomationDir 'Logs'
$ReportDir     = Join-Path $AutomationDir 'Reports'
foreach ($d in @($LogDir, $ReportDir)) {
    if (-not (Test-Path $d)) { New-Item -ItemType Directory -Path $d | Out-Null }
}
$LogFile    = Join-Path $LogDir 'report_log.csv'
$settings   = Get-Content (Join-Path $AutomationDir 'settings.json') -Raw | ConvertFrom-Json
$CsvPath    = Join-Path $ProjectDir $settings.HistoryCsv
$SectorFile = Join-Path $AutomationDir 'sectors.csv'
$WatchFile  = Join-Path $AutomationDir 'watchlist.csv'

$status = 'Success'; $errMsg = ''; $notified = $false; $pdfMade = $false; $emailed = $false
$csvModified = ''; $latestTxn = ''; $holdingCount = 0; $actionCount = 0; $knowCount = 0
$htmlPath = ''; $pdfPath = ''; $emailError = ''

# Light colour palette (email clients ignore dark-mode CSS, so one palette everywhere)
$C = @{
    bg = '#eef1f5'; card = '#ffffff'; ink = '#1c2330'; muted = '#677186'; line = '#e3e7ee'
    up = '#13804b'; down = '#c2362f'; accent = '#2b5fd9'; chip = '#eef0f4'; world = '#b7c0cf'
    okbg = '#e6f5ec'; okink = '#16643c'; infobg = '#eef3fd'; infoink = '#23407f'
    actbg = '#fff4e0'; actink = '#8a5a00'; warn = '#c98a00'; core = '#5d6f8f'; sat = '#c9a24a'
}

# ---------------------------------------------------------------------------
# Formatting helpers
# ---------------------------------------------------------------------------
function HtmlEnc([string]$s) { return [System.Net.WebUtility]::HtmlEncode($s) }
function Css([double]$x) { return $x.ToString('0.##', $Inv) }
$Placeholder = '$8,888.88'
function Format-Money([double]$x) {
    if ($Redact) { if ($x -lt 0) { return '-' + $Placeholder }; return $Placeholder }
    if ($x -lt 0) { return ('-${0:N2}' -f [math]::Abs($x)) }
    return ('${0:N2}' -f $x)
}
function Format-SignedMoney([double]$x) {
    if ($Redact) { if ($x -lt 0) { return '-' + $Placeholder }; return '+' + $Placeholder }
    if ($x -lt 0) { return ('-${0:N2}' -f [math]::Abs($x)) }
    return ('+${0:N2}' -f $x)
}
function Format-Pct($x) {
    if ($null -eq $x) { return 'n/a' }
    return ('{0:+0.00;-0.00;0.00}%' -f [double]$x)
}
function Get-ChangeColor($x) {
    if ($null -eq $x) { return $C.muted }
    if ([double]$x -lt 0) { return $C.down }
    return $C.up
}
function Join-Words([string[]]$Words) {
    $w = @($Words | Where-Object { $_ })
    if ($w.Count -eq 0) { return '' }
    if ($w.Count -eq 1) { return $w[0] }
    return (($w[0..($w.Count - 2)] -join ', ') + ' and ' + $w[$w.Count - 1])
}

# ---------------------------------------------------------------------------
# Data helpers
# ---------------------------------------------------------------------------
function ConvertTo-Number([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return $null }
    $clean = $s.Trim() -replace '[\$,]', ''
    $n = 0.0
    if ([double]::TryParse($clean, [System.Globalization.NumberStyles]::Float, $Inv, [ref]$n)) { return $n }
    return $null
}

function Read-FidelityHistory([string]$Path) {
    $lines = @(Get-Content -Path $Path -Encoding UTF8)
    $headerIdx = -1
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match 'Run Date') { $headerIdx = $i; break }
    }
    if ($headerIdx -lt 0) { throw "Could not find the 'Run Date' header row in $Path" }
    $lines[$headerIdx] = $lines[$headerIdx] -replace '^[^"A-Za-z]+', ''
    $rows = $lines[$headerIdx..($lines.Count - 1)] | ConvertFrom-Csv
    foreach ($r in $rows) {
        $d = "$($r.'Run Date')".Trim()
        if ($d -notmatch '^\d{2}/\d{2}/\d{4}$') { continue }
        $acct = "$($r.Account)".Trim()
        [pscustomobject]@{
            Date    = [datetime]::ParseExact($d, 'MM/dd/yyyy', $Inv)
            Account = $(if ($acct -like 'Core*') { 'Core' } else { 'Satellite' })
            Action  = "$($r.Action)".Trim()
            Symbol  = "$($r.Symbol)".Trim()
            Qty     = ConvertTo-Number $r.Quantity
            Amount  = ConvertTo-Number $r.'Amount ($)'
        }
    }
}

function Get-PriceHistory([string]$Ticker, [string]$Range) {
    $url  = "https://query1.finance.yahoo.com/v8/finance/chart/$Ticker" + "?range=$Range&interval=1d"
    $resp = Invoke-RestMethod -Uri $url -Headers @{ 'User-Agent' = $UA } -TimeoutSec 20
    $res  = $resp.chart.result[0]
    $stamps = @($res.timestamp)
    $closes = @($res.indicators.quote[0].close)
    $points = for ($i = 0; $i -lt $stamps.Count; $i++) {
        if ($null -ne $closes[$i]) {
            [pscustomobject]@{
                Date  = ([datetimeoffset]::FromUnixTimeSeconds([long]$stamps[$i])).LocalDateTime.Date
                Close = [double]$closes[$i]
            }
        }
    }
    $points = @($points)
    if ($points.Count -eq 0) { throw "No price history returned for $Ticker" }
    [pscustomobject]@{ Ticker = $Ticker; Price = [double]$res.meta.regularMarketPrice; Points = $points }
}

function Get-PeriodBounds($Px, [string]$PeriodMode) {
    # Returns the start and end price for the report period, or $null if not enough data.
    $p = @($Px.Points); $n = $p.Count
    switch ($PeriodMode) {
        'Daily' {
            if ($n -lt 2) { return $null }
            return [pscustomobject]@{ Start = $p[$n - 2].Close; StartDate = $p[$n - 2].Date; End = $Px.Price; EndDate = $p[$n - 1].Date }
        }
        'Weekly' {
            if ($n -lt 6) { return $null }
            return [pscustomobject]@{ Start = $p[$n - 6].Close; StartDate = $p[$n - 6].Date; End = $Px.Price; EndDate = $p[$n - 1].Date }
        }
        'Monthly' {
            $thisMonth = (Get-Date).Date.AddDays(1 - (Get-Date).Day)
            $lastMonth = $thisMonth.AddMonths(-1)
            $endPt   = @($p | Where-Object { $_.Date -lt $thisMonth }) | Select-Object -Last 1
            $startPt = @($p | Where-Object { $_.Date -lt $lastMonth }) | Select-Object -Last 1
            if (-not $endPt -or -not $startPt) { return $null }
            return [pscustomobject]@{ Start = $startPt.Close; StartDate = $startPt.Date; End = $endPt.Close; EndDate = $endPt.Date }
        }
    }
}

function Get-ChangePct($Bounds) {
    if (-not $Bounds -or -not $Bounds.Start) { return $null }
    return ($Bounds.End / $Bounds.Start - 1) * 100
}

function Test-FolderAccess([string]$Folder) {
    $roots = @($env:OneDrive, $env:OneDriveConsumer, $env:OneDriveCommercial) | Where-Object { $_ } | Select-Object -Unique
    $inOneDrive = $false
    foreach ($root in $roots) {
        if ($Folder.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { $inOneDrive = $true }
    }
    $broadGroups = @('Everyone', 'BUILTIN\Users', 'NT AUTHORITY\Authenticated Users')
    $entries = @(foreach ($a in (Get-Acl -Path $Folder).Access) {
        [pscustomobject]@{
            Identity = $a.IdentityReference.Value
            Rights   = $a.FileSystemRights.ToString()
            Type     = $a.AccessControlType.ToString()
        }
    })
    [pscustomobject]@{
        InOneDrive  = $inOneDrive
        Entries     = $entries
        BroadAccess = @($entries | Where-Object { $broadGroups -contains $_.Identity -and $_.Type -eq 'Allow' })
    }
}

# ---------------------------------------------------------------------------
# Sector helpers
# ---------------------------------------------------------------------------
$SectorNames = @{
    'technology' = 'Technology'; 'financial_services' = 'Financials'; 'financial services' = 'Financials'
    'healthcare' = 'Health care'; 'consumer_cyclical' = 'Consumer cyclical'; 'consumer cyclical' = 'Consumer cyclical'
    'communication_services' = 'Communication'; 'communication services' = 'Communication'
    'industrials' = 'Industrials'; 'consumer_defensive' = 'Consumer defensive'; 'consumer defensive' = 'Consumer defensive'
    'energy' = 'Energy'; 'utilities' = 'Utilities'; 'realestate' = 'Real estate'; 'real estate' = 'Real estate'
    'basic_materials' = 'Materials'; 'basic materials' = 'Materials'
}
function Get-SectorName([string]$Raw) {
    $k = $Raw.Trim().ToLower()
    if ($SectorNames.ContainsKey($k)) { return $SectorNames[$k] }
    return $Raw
}

function Get-YahooSectors([string[]]$Tickers) {
    # Yahoo needs a session cookie plus a "crumb" token for this data. Fragile by nature,
    # so every failure falls back to the saved sectors.csv.
    $out = @{}
    $session = New-Object Microsoft.PowerShell.Commands.WebRequestSession
    try { Invoke-WebRequest -Uri 'https://fc.yahoo.com' -UseBasicParsing -WebSession $session -Headers @{ 'User-Agent' = $UA } -TimeoutSec 15 | Out-Null } catch { }
    $crumb = [string](Invoke-RestMethod -Uri 'https://query2.finance.yahoo.com/v1/test/getcrumb' -WebSession $session -Headers @{ 'User-Agent' = $UA } -TimeoutSec 15)
    if ([string]::IsNullOrWhiteSpace($crumb) -or $crumb.Length -gt 50) { throw 'Yahoo did not return an access token for sector data.' }
    foreach ($t in $Tickers) {
        try {
            $url = "https://query2.finance.yahoo.com/v10/finance/quoteSummary/$($t)" + '?modules=topHoldings,assetProfile&crumb=' + [uri]::EscapeDataString($crumb)
            $r   = Invoke-RestMethod -Uri $url -WebSession $session -Headers @{ 'User-Agent' = $UA } -TimeoutSec 20
            $res = $r.quoteSummary.result[0]
            $weights = @{}
            foreach ($o in @($res.topHoldings.sectorWeightings | Where-Object { $_ })) {
                foreach ($prop in $o.PSObject.Properties) {
                    $v = [double]$prop.Value.raw * 100
                    if ($v -gt 0) { $weights[(Get-SectorName $prop.Name)] = $v }
                }
            }
            if ($weights.Count -eq 0 -and $res.assetProfile.sector) {
                $weights[(Get-SectorName $res.assetProfile.sector)] = 100.0
            }
            if ($weights.Count -gt 0) {
                $sum = 0.0
                foreach ($v in $weights.Values) { $sum += $v }
                $norm = @{}
                foreach ($k in @($weights.Keys)) { $norm[$k] = $weights[$k] / $sum * 100 }
                $out[$t] = $norm
            }
        } catch { }
    }
    return $out
}

# ---------------------------------------------------------------------------
# HTML building blocks (inline styles and tables so Gmail shows it correctly)
# ---------------------------------------------------------------------------
$Font = 'font-family:-apple-system,Segoe UI,Roboto,Helvetica,Arial,sans-serif;'

function Open-Panel([string]$Title, [string]$Hint) {
    $s = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + $C.card + ';border:1px solid ' + $C.line + ';border-radius:14px;margin:0 0 12px 0;border-collapse:separate"><tr><td style="padding:16px;' + $Font + '">'
    $s += '<div style="font-size:16px;font-weight:700;color:' + $C.ink + ';margin:0 0 4px 0">' + (HtmlEnc $Title) + '</div>'
    if ($Hint) { $s += '<div style="font-size:12px;color:' + $C.muted + ';margin:0 0 12px 0">' + (HtmlEnc $Hint) + '</div>' }
    return $s
}
$PanelEnd = '</td></tr></table>'

function Get-Bar([double]$Pct, [string]$Color, [int]$Height = 8) {
    $p = [math]::Max(0, [math]::Min(100, $Pct))
    $cell = 'height:' + $Height + 'px;font-size:0;line-height:0;'
    $s = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;background:' + $C.chip + '"><tr>'
    if ($p -ge 0.5) { $s += '<td style="' + $cell + 'width:' + (Css $p) + '%;background:' + $Color + '">&nbsp;</td>' }
    if ($p -lt 99.5) { $s += '<td style="' + $cell + '">&nbsp;</td>' }
    return ($s + '</tr></table>')
}

function Get-SplitBar($Parts) {
    # $Parts: list of @{ Pct; Color }
    $s = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;margin:6px 0"><tr>'
    foreach ($p in $Parts) {
        if ($p.Pct -ge 0.5) { $s += '<td style="height:12px;font-size:0;line-height:0;width:' + (Css $p.Pct) + '%;background:' + $p.Color + '">&nbsp;</td>' }
    }
    return ($s + '</tr></table>')
}

function Get-Legend($Parts) {
    $s = '<div style="font-size:12px;color:' + $C.muted + ';margin:0 0 8px 0">'
    foreach ($p in $Parts) {
        $s += '<span style="display:inline-block;margin-right:14px"><span style="display:inline-block;width:10px;height:10px;background:' + $p.Color + ';border-radius:2px;margin-right:5px"></span>' + (HtmlEnc $p.Label) + '</span>'
    }
    return ($s + '</div>')
}

function New-ReportItem([string]$Title, [string[]]$Pairs) {
    $lines = for ($i = 0; $i -lt $Pairs.Count; $i += 2) {
        if ($Pairs[$i + 1]) { [pscustomobject]@{ L = $Pairs[$i]; T = $Pairs[$i + 1] } }
    }
    return [pscustomobject]@{ Title = $Title; Lines = @($lines) }
}

function Get-ItemHtml($Item, [string]$Bg, [string]$Ink) {
    $s = '<div style="background:' + $Bg + ';border-radius:10px;padding:12px;margin:0 0 10px 0;font-size:14px;color:' + $C.ink + '">'
    $s += '<div style="font-weight:700;color:' + $Ink + ';margin:0 0 6px 0">' + (HtmlEnc $Item.Title) + '</div>'
    foreach ($l in $Item.Lines) {
        $s += '<div style="margin:4px 0"><span style="font-size:12px;font-weight:700;color:' + $C.muted + '">' + (HtmlEnc $l.L) + ':</span> ' + (HtmlEnc $l.T) + '</div>'
    }
    return ($s + '</div>')
}

function Get-StatCard([string]$Label, [string]$Value, [string]$ValueColor, [string]$Sub) {
    return '<td valign="top" style="width:33%;padding:0 4px"><div style="background:' + $C.card + ';border:1px solid ' + $C.line + ';border-radius:12px;padding:12px;' + $Font + '">' +
        '<div style="font-size:12px;color:' + $C.muted + '">' + (HtmlEnc $Label) + '</div>' +
        '<div style="font-size:18px;font-weight:700;color:' + $ValueColor + ';margin-top:2px">' + (HtmlEnc $Value) + '</div>' +
        '<div style="font-size:12px;color:' + $C.muted + '">' + (HtmlEnc $Sub) + '</div></div></td>'
}

function Convert-HtmlToPdf([string]$HtmlFile, [string]$PdfFile) {
    $edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") |
            Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $edge) { throw 'Microsoft Edge was not found, so no PDF was made.' }
    if (Test-Path $PdfFile) { Remove-Item $PdfFile -Force }
    $profileDir = Join-Path $env:TEMP 'portfolio-report-edge'
    $uri = ([System.Uri]$HtmlFile).AbsoluteUri
    $edgeArgs = '--headless --disable-gpu --no-first-run --no-pdf-header-footer --user-data-dir="' + $profileDir + '" --print-to-pdf="' + $PdfFile + '" "' + $uri + '"'
    Start-Process -FilePath $edge -ArgumentList $edgeArgs -Wait -WindowStyle Hidden
    for ($i = 0; $i -lt 20 -and -not (Test-Path $PdfFile); $i++) { Start-Sleep -Milliseconds 500 }
    if (-not (Test-Path $PdfFile)) { throw 'Edge did not produce the PDF.' }
}

function Send-Ntfy([string]$Title, [string]$Message, [string]$Priority = 'default') {
    $uri   = "$($settings.Notify.NtfyServer.TrimEnd('/'))/$($settings.Notify.NtfyTopic)"
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Message)
    Invoke-RestMethod -Method Post -Uri $uri -Body $bytes -ContentType 'text/plain; charset=utf-8' `
        -Headers @{ Title = $Title; Priority = $Priority; Tags = 'chart_with_upwards_trend' } | Out-Null
}
function Test-NotifyReady {
    return ($settings.Notify.Enabled -and -not $NoNotify -and
            $settings.Notify.NtfyTopic -and $settings.Notify.NtfyTopic -ne 'CHANGE-ME')
}

$GmailHelper = Join-Path $AutomationDir 'Gmail-Send.ps1'
if (Test-Path $GmailHelper) {
    try { . $GmailHelper } catch { Write-Host "Could not load Gmail-Send.ps1 (run Unblock-File on it): $($_.Exception.Message)" -ForegroundColor Yellow }
}

function Send-ReportEmail([string]$Subject, [string]$HtmlBody, [string]$Attachment) {
    # Preferred: Gmail API with OAuth (send-only token from Setup-GmailOAuth.ps1)
    $tokenPath = Join-Path $AutomationDir 'gmail.token.xml'
    if ((Test-Path $tokenPath) -and (Get-Command Send-GmailApiMessage -ErrorAction SilentlyContinue)) {
        $attach = $(if ($settings.Email.AttachPdf) { $Attachment } else { '' })
        Send-GmailApiMessage -TokenFile $tokenPath -From $settings.Email.From -To $settings.Email.To -Subject $Subject -HtmlBody $HtmlBody -AttachmentPath $attach
        return
    }
    # Fallback: SMTP with an App Password credential file
    $credPath = Join-Path $AutomationDir $settings.Email.CredentialFile
    if (-not (Test-Path $credPath)) { throw "Email is switched on but neither gmail.token.xml nor $($settings.Email.CredentialFile) was found." }
    $mail = @{
        SmtpServer = $settings.Email.SmtpServer
        Port       = [int]$settings.Email.Port
        UseSsl     = $true
        Credential = (Import-Clixml $credPath)
        From       = $settings.Email.From
        To         = $settings.Email.To
        Subject    = $Subject
        Body       = $HtmlBody
        BodyAsHtml = $true
        Encoding   = [System.Text.Encoding]::UTF8
    }
    if ($settings.Email.AttachPdf -and $Attachment -and (Test-Path $Attachment)) { $mail.Attachments = $Attachment }
    Send-MailMessage @mail -WarningAction SilentlyContinue
}

# ===========================================================================
# Main
# ===========================================================================
try {
    $actions = New-Object System.Collections.Generic.List[object]
    $know    = New-Object System.Collections.Generic.List[object]
    $notes   = New-Object System.Collections.Generic.List[string]

    $phrase = @{ Daily = 'today'; Weekly = 'this week'; Monthly = 'last month' }[$Mode]
    $range  = @{ Daily = '1mo'; Weekly = '1mo'; Monthly = '3mo' }[$Mode]

    # ---- 1. Fidelity history ----
    if (-not (Test-Path $CsvPath)) { throw "History CSV not found at $CsvPath" }
    $csvItem       = Get-Item $CsvPath
    $csvModified   = $csvItem.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
    $history       = @(Read-FidelityHistory -Path $CsvPath)
    if ($history.Count -eq 0) { throw 'No dated transaction rows were found in the CSV.' }
    $latestTxnDate = ($history | Sort-Object Date -Descending | Select-Object -First 1).Date
    $latestTxn     = $latestTxnDate.ToString('yyyy-MM-dd')
    $csvAgeDays    = ((Get-Date) - $csvItem.LastWriteTime).TotalDays

    # ---- 2. Positions, cash, deposits (mirrors R model Section 1) ----
    $mm = @($settings.MoneyMarketSymbols)
    $positions = @($history |
        Where-Object { $_.Symbol -ne '' -and ($mm -notcontains $_.Symbol) -and $null -ne $_.Qty } |
        Group-Object Account, Symbol |
        ForEach-Object {
            [pscustomobject]@{
                Account = $_.Group[0].Account
                Ticker  = $_.Group[0].Symbol
                Shares  = [math]::Round(($_.Group | Measure-Object Qty -Sum).Sum, 3)
            }
        })
    foreach ($n in @($positions | Where-Object { $_.Shares -lt 0 })) {
        $actions.Add((New-ReportItem "Data problem: negative shares for $($n.Ticker)" @(
            'Why it matters', 'The CSV is missing older trades, so your positions and totals are wrong.',
            'What you can do', 'Re-download Accounts_History.csv from Fidelity starting from your first trade (06/03/2026).')))
    }
    $positions = @($positions | Where-Object { $_.Shares -gt 0 })

    $cashRows = @($history | Where-Object {
        $isShareMove  = ($_.Action -match '^(TRANSFERRED|EXCHANGED)') -and $_.Symbol -ne ''
        $isMmReinvest = ($_.Action -match '^REINVESTMENT') -and ($mm -contains $_.Symbol)
        (-not $isShareMove) -and (-not $isMmReinvest) -and ($null -ne $_.Amount)
    })
    $cashByAccount = [ordered]@{}
    foreach ($g in ($cashRows | Group-Object Account | Sort-Object Name)) {
        $cashByAccount[$g.Name] = [math]::Round(($g.Group | Measure-Object Amount -Sum).Sum, 2)
    }
    $cashTotal = 0.0
    foreach ($v in $cashByAccount.Values) { $cashTotal += $v }

    $deposits       = @($history | Where-Object { $_.Action -match 'Electronic Funds Transfer' -and $null -ne $_.Amount })
    $totalDeposited = [double](($deposits | Measure-Object Amount -Sum).Sum)

    # ---- 3. Prices ----
    $pulseList = @($settings.MarketPulse)
    $watch = @()
    if (Test-Path $WatchFile) { $watch = @(Import-Csv $WatchFile | Where-Object { $_.Ticker -and $_.Ticker.Trim() }) }

    $tickers = @($positions.Ticker) + @($settings.BenchmarkTicker)
    if ($Mode -ne 'Daily') { $tickers += @($pulseList.Ticker) + @($watch | ForEach-Object { $_.Ticker.Trim().ToUpper() }) }
    $tickers = @($tickers | Where-Object { $_ } | Select-Object -Unique)

    $prices = @{}; $bounds = @{}
    foreach ($t in $tickers) {
        try {
            $prices[$t] = Get-PriceHistory -Ticker $t -Range $range
            $bounds[$t] = Get-PeriodBounds -Px $prices[$t] -PeriodMode $Mode
        }
        catch {
            if (@($positions.Ticker) -contains $t) {
                $actions.Add((New-ReportItem "Couldn't get a price for $t" @(
                    'Why it matters', "It's left out of this report's totals.",
                    'What you can do', 'Usually a temporary hiccup at Yahoo. If it repeats in the next report, check the run log.')))
            }
        }
    }

    # ---- 4. Holdings ----
    $bands = $settings.WeightBands
    $holdings = @(foreach ($p in $positions) {
        $px = $prices[$p.Ticker]
        if (-not $px) { continue }
        $b = $bounds[$p.Ticker]
        [pscustomobject]@{
            Account   = $p.Account
            Ticker    = $p.Ticker
            Shares    = $p.Shares
            Price     = $px.Price
            Value     = $p.Shares * $px.Price
            ChgPct    = (Get-ChangePct $b)
            ChgDollar = $(if ($b) { $p.Shares * ($b.End - $b.Start) } else { $null })
            StartVal  = $(if ($b) { $p.Shares * $b.Start } else { $null })
            WeightPct = 0.0
            Band      = $bands.($p.Ticker)
            Status    = 'none'
        }
    })
    $holdingCount = $holdings.Count
    if ($holdingCount -eq 0) { throw 'No priced holdings, so there is nothing to report.' }

    $investedTotal = [double](($holdings | Measure-Object Value -Sum).Sum)
    $near = [double]$settings.Alerts.NearBandPoints
    foreach ($h in $holdings) {
        $h.WeightPct = $h.Value / $investedTotal * 100
        if ($h.Band) {
            if ($h.WeightPct -gt $h.Band.Max) { $h.Status = 'above' }
            elseif ($h.WeightPct -lt $h.Band.Min) { $h.Status = 'below' }
            elseif (($h.Band.Max - $h.WeightPct) -lt $near) { $h.Status = 'nearmax' }
            elseif ($h.Band.Min -gt 0 -and ($h.WeightPct - $h.Band.Min) -lt $near) { $h.Status = 'nearmin' }
            else { $h.Status = 'inside' }
        }
    }

    $totalValue        = $investedTotal + $cashTotal
    $gainVsDeposits    = $totalValue - $totalDeposited
    $gainVsDepositsPct = $(if ($totalDeposited -ne 0) { $gainVsDeposits / $totalDeposited * 100 } else { $null })

    $periodRows  = @($holdings | Where-Object { $null -ne $_.ChgDollar })
    $periodDollar = [double](($periodRows | Measure-Object ChgDollar -Sum).Sum)
    $periodStart  = [double](($periodRows | Measure-Object StartVal -Sum).Sum)
    $periodPct    = $(if ($periodStart -gt 0) { $periodDollar / $periodStart * 100 } else { $null })
    $benchT       = $settings.BenchmarkTicker
    $benchB       = $bounds[$benchT]
    $benchPct     = Get-ChangePct $benchB

    if ($benchB) { $pStart = $benchB.StartDate; $pEnd = $benchB.EndDate }
    else { $pEnd = (Get-Date).Date; $pStart = $pEnd.AddDays(-7) }

    switch ($Mode) {
        'Daily'   { $kicker = 'Daily report';   $titleText = $pEnd.ToString('dddd, MMM d, yyyy') }
        'Weekly'  { $kicker = 'Weekly report';  $titleText = $pStart.ToString('MMM d') + ' to ' + $pEnd.ToString('MMM d, yyyy') }
        'Monthly' { $kicker = 'Monthly report'; $titleText = $pEnd.ToString('MMMM yyyy') }
    }

    if ($latestTxnDate -gt $pStart) {
        $notes.Add("You traded or deposited during this period, so the $phrase change uses your current share counts and is approximate.")
    }

    # ---- 5. Action items ----
    foreach ($h in $holdings) {
        if (-not $h.Band) {
            $actions.Add((New-ReportItem "Add a weight band for $($h.Ticker)" @(
                'Why it matters', "Without a band there's no rule to judge $($h.Ticker) against.",
                'What you can do', 'Add it under WeightBands in settings.json, matching your R model (Section 5a).')))
        }
        elseif ($h.Status -eq 'above') {
            $actions.Add((New-ReportItem ("{0} is above its {1}% max (now {2:N1}%)" -f $h.Ticker, $h.Band.Max, $h.WeightPct) @(
                'Why it matters', "Your portfolio leans on $($h.Ticker) more than your plan allows, so its ups and downs count for more than you intended.",
                'What you can do', "Usually fixed with deposits rather than selling: your R model's buy plan points new money at holdings below target. Check it before your next deposit.")))
        }
        elseif ($h.Status -eq 'below') {
            $actions.Add((New-ReportItem ("{0} is below its {1}% min (now {2:N1}%)" -f $h.Ticker, $h.Band.Min, $h.WeightPct) @(
                'Why it matters', "You hold less $($h.Ticker) than your plan calls for.",
                'What you can do', "Your R model's buy plan will lean new deposits toward $($h.Ticker). Check it before your next deposit.")))
        }
    }
    foreach ($k in $cashByAccount.Keys) {
        if ($cashByAccount[$k] -ge $settings.Alerts.IdleCashDollars) {
            $actions.Add((New-ReportItem ("{0} has {1} waiting to be invested" -f $k, (Format-Money $cashByAccount[$k])) @(
                'Why it matters', "Uninvested cash doesn't grow with the market.",
                'What you can do', "Invest it using your R model's deposit split, or leave it if you're holding it on purpose.")))
        }
    }
    if ($csvAgeDays -gt $settings.Alerts.CsvStaleDays) {
        $actions.Add((New-ReportItem ("Your Fidelity data is {0:N0} days old" -f $csvAgeDays) @(
            'Why it matters', "Positions, cash and deposits only update when you download a new CSV, so recent trades or deposits won't show.",
            'What you can do', 'Download Accounts_History.csv from Fidelity into the Fidelity Account Orders folder.')))
    }
    elseif ($Mode -eq 'Monthly' -and $csvAgeDays -gt 3) {
        $actions.Add((New-ReportItem "Download this month's Fidelity CSV" @(
            'Why it matters', 'This report and your R model both read that file, and it was last saved ' + $csvItem.LastWriteTime.ToString('MMM d') + '.',
            'What you can do', 'Download Accounts_History.csv from Fidelity into the Fidelity Account Orders folder.')))
    }

    # ---- 6. Good to know ----
    $moveLimit = [double]$settings.Alerts.MovePct.$Mode
    foreach ($h in ($holdings | Sort-Object { [math]::Abs([double]$_.ChgPct) } -Descending)) {
        if ($null -eq $h.ChgPct -or [math]::Abs($h.ChgPct) -lt $moveLimit) { continue }
        $dir      = $(if ($h.ChgPct -ge 0) { 'rose' } else { 'fell' })
        $effect   = $(if ($h.ChgPct -ge 0) { 'added' } else { 'cost you' })
        $overall  = $(if ($periodPct -ge 0) { 'rose' } else { 'fell' })
        $shareTot = [math]::Abs($h.ChgDollar) / $totalValue * 100
        $impact = "It's {0:N1}% of your portfolio, so the move {1} {2}, about {3:N1}% of your total value. Your holdings overall {4} {5:N2}% {6}." -f `
            $h.WeightPct, $effect, (Format-Money ([math]::Abs($h.ChgDollar))), $shareTot, $overall, [math]::Abs([double]$periodPct), $phrase
        $context = ''
        if ($h.Band -and $h.Band.Max -le 10) {
            $context = "Its $($h.Band.Max)% cap is what keeps one holding's swings small for the portfolio as a whole."
        }
        if (-not $h.Band) { $todo = "There's no band set for it in settings.json, so there's no rule to compare against." }
        elseif ($h.Status -eq 'above' -or $h.Status -eq 'below') { $todo = 'See Action items: it is outside its band.' }
        else { $todo = "No. Your model's rule is to act when a holding leaves its band, and $($h.Ticker) is still inside its $($h.Band.Min) to $($h.Band.Max)% band." }
        $know.Add((New-ReportItem ("{0} {1} {2:N2}% {3}" -f $h.Ticker, $dir, [math]::Abs($h.ChgPct), $phrase) @(
            'What it means for you', $impact, 'Context', $context, 'Anything to do?', $todo)))
    }
    foreach ($h in $holdings) {
        if ($h.Status -eq 'nearmax') {
            $know.Add((New-ReportItem ("{0} is close to its {1}% max (now {2:N1}%)" -f $h.Ticker, $h.Band.Max, $h.WeightPct) @(
                'What it means for you', "If $($h.Ticker) keeps rising faster than your other holdings, it will pass $($h.Band.Max)% on its own, without you buying more.",
                'Anything to do?', "Not yet. If it crosses $($h.Band.Max)%, it moves to Action items, and your R model's buy plan would point new deposits elsewhere.")))
        }
        elseif ($h.Status -eq 'nearmin') {
            $know.Add((New-ReportItem ("{0} is close to its {1}% min (now {2:N1}%)" -f $h.Ticker, $h.Band.Min, $h.WeightPct) @(
                'What it means for you', "$($h.Ticker)'s share is at the low edge of what your plan allows.",
                'Anything to do?', "Not yet. If it drops below $($h.Band.Min)%, your R model's buy plan would lean new deposits toward $($h.Ticker).")))
        }
    }

    # ---- 7. Sectors (Weekly and Monthly) ----
    $sectorList = @(); $sectorCallout = ''; $sectorAsOf = ''; $sectorSource = ''
    if ($Mode -ne 'Daily') {
        $blend = $settings.Sectors.WorldBlend
        $blendTickers = @($blend.PSObject.Properties.Name)
        $rows = @()
        if (Test-Path $SectorFile) { $rows = @(Import-Csv $SectorFile) }
        $need = @(@($holdings.Ticker) + $blendTickers | Select-Object -Unique)
        $refresh = @(foreach ($t in $need) {
            $tr = @($rows | Where-Object { $_.Ticker -eq $t })
            if ($tr.Count -eq 0 -or $tr[0].Source -like 'Seed*') { $t; continue }
            $asOfDate = [datetime]::MinValue
            $formats  = [string[]]@('yyyy-MM-dd', 'M/d/yyyy', 'MM/dd/yyyy', 'M/d/yy')
            if (-not [datetime]::TryParseExact("$($tr[0].AsOf)".Trim(), $formats, $Inv, [System.Globalization.DateTimeStyles]::None, [ref]$asOfDate)) { $t; continue }
            $age = ((Get-Date) - $asOfDate).TotalDays
            if ($age -gt $settings.Sectors.RefreshDays) { $t }
        })
        if ($refresh.Count -gt 0) {
            try {
                $fresh = Get-YahooSectors -Tickers $refresh
                if ($fresh.Count -gt 0) {
                    $stamp = (Get-Date).ToString('yyyy-MM-dd')
                    $rows = @($rows | Where-Object { -not $fresh.ContainsKey($_.Ticker) })
                    foreach ($t in $fresh.Keys) {
                        foreach ($s in $fresh[$t].Keys) {
                            $rows += [pscustomobject]@{ Ticker = $t; Sector = $s; Weight = ([double]$fresh[$t][$s]).ToString('0.##', $Inv); AsOf = $stamp; Source = 'Yahoo Finance' }
                        }
                    }
                    $rows | Sort-Object Ticker, Sector | Export-Csv -Path $SectorFile -NoTypeInformation
                }
                if ($fresh.Count -lt $refresh.Count) { $notes.Add('Some sector data could not be refreshed from Yahoo, so the saved copy was used for those funds.') }
            }
            catch { $notes.Add('Sector data could not be refreshed from Yahoo this time, so the saved copy was used.') }
        }

        $secMap = @{}
        foreach ($r in $rows) {
            if (-not $secMap.ContainsKey($r.Ticker)) { $secMap[$r.Ticker] = @{} }
            $secMap[$r.Ticker][$r.Sector] = [double]::Parse($r.Weight, $Inv)
        }
        $usedRows = @($rows | Where-Object { @($holdings.Ticker) -contains $_.Ticker })
        if ($usedRows.Count -gt 0) {
            $sectorAsOf   = ($usedRows | Sort-Object AsOf | Select-Object -First 1).AsOf
            $sectorSource = (@($usedRows | Select-Object -ExpandProperty Source -Unique)) -join '; '
        }

        $you = @{}; $contrib = @{}
        foreach ($h in $holdings) {
            $w = $h.WeightPct / 100
            if ($secMap.ContainsKey($h.Ticker)) {
                foreach ($s in $secMap[$h.Ticker].Keys) {
                    $pts = $w * $secMap[$h.Ticker][$s]
                    $you[$s] = [double]$you[$s] + $pts
                    if (-not $contrib.ContainsKey($s)) { $contrib[$s] = New-Object System.Collections.Generic.List[object] }
                    $contrib[$s].Add([pscustomobject]@{ Ticker = $h.Ticker; Pts = $pts })
                }
            }
            else { $you['Unclassified'] = [double]$you['Unclassified'] + $h.WeightPct }
        }
        $world = @{}; $blendSum = 0.0
        foreach ($bt in $blendTickers) { if ($secMap.ContainsKey($bt)) { $blendSum += [double]$blend.$bt } }
        foreach ($bt in $blendTickers) {
            if (-not $secMap.ContainsKey($bt) -or $blendSum -eq 0) { continue }
            foreach ($s in $secMap[$bt].Keys) { $world[$s] = [double]$world[$s] + ([double]$blend.$bt / $blendSum) * $secMap[$bt][$s] }
        }
        $allSec = @(@($you.Keys) + @($world.Keys) | Select-Object -Unique)
        $secRows = @(foreach ($s in $allSec) {
            [pscustomobject]@{ Sector = $s; You = [double]$you[$s]; World = [double]$world[$s]; Diff = [double]$you[$s] - [double]$world[$s] }
        })
        $sectorList = @($secRows | Sort-Object You -Descending)

        if ($sectorList.Count -gt 0 -and $world.Count -gt 0) {
            $over = $sectorList | Sort-Object Diff -Descending | Select-Object -First 1
            if ($over.Diff -ge 3) {
                $top = @($contrib[$over.Sector] | Sort-Object Pts -Descending | Where-Object { $_.Pts -ge 0.5 })
                $parts = @()
                for ($i = 0; $i -lt $top.Count; $i++) {
                    if ($i -eq 0) { $parts += ('{0:N0} points come from {1}' -f $top[$i].Pts, $top[$i].Ticker) }
                    else { $parts += ('{0:N0} from {1}' -f $top[$i].Pts, $top[$i].Ticker) }
                }
                $sectorCallout = "Tilted toward $($over.Sector): about {0:N0}% vs. about {1:N0}% for the world." -f $over.You, $over.World
                if ($parts.Count -gt 0) { $sectorCallout += ' Roughly ' + (Join-Words $parts) + '.' }
            }
            else { $sectorCallout = 'Close to the world market: no sector is more than 3 points above it.' }
            $missing = @($sectorList | Where-Object { $_.World -ge 1 -and $_.You -lt 0.5 } | ForEach-Object { $_.Sector })
            $under   = @($sectorList | Where-Object { $_.Diff -le -1 } | Sort-Object Diff | Select-Object -First 2 | ForEach-Object { $_.Sector.ToLower() })
            if ($missing.Count -gt 0) { $sectorCallout += ' Not represented at all: ' + (Join-Words $missing) + '.' }
            else { $sectorCallout += ' You own every sector.' }
            if ($under.Count -gt 0) { $sectorCallout += ' The biggest gaps below the world are ' + (Join-Words $under) + '.' }
        }
    }

    # ---- 8. Access check ----
    $access = Test-FolderAccess -Folder $ProjectDir
    if ($access.BroadAccess.Count -gt 0) {
        $actions.Add((New-ReportItem 'Broad access to your project folder' @(
            'Why it matters', ('These groups can open your financial files: ' + (($access.BroadAccess.Identity | Select-Object -Unique) -join ', ') + '.'),
            'What you can do', 'Tighten the folder permissions (covered in Phase 2).')))
    }
    $actionCount = $actions.Count
    $knowCount   = $know.Count

    # ---- 9. Build the dashboard ----
    $sb = New-Object System.Text.StringBuilder
    function Add([string]$s) { [void]$sb.Append($s) }

    Add ('<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>' + (HtmlEnc "$kicker - $titleText") + '</title>')
    Add '<style>@page { margin: 10mm; } * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }</style></head>'
    Add ('<body style="margin:0;padding:0;background:' + $C.bg + ';' + $Font + 'color:' + $C.ink + '">')
    Add ('<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + $C.bg + '"><tr><td align="center" style="padding:20px 10px">')
    Add '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:640px"><tr><td>'

    # Public-preview banner (redacted copies only)
    if ($Redact) {
        Add ('<div style="background:' + $C.ink + ';color:#ffffff;border-radius:10px;padding:10px 14px;font-size:13px;margin:0 0 12px 0;' + $Font + '"><b>Public preview.</b> Dollar amounts are placeholders; the real values are not in this file. Percentages, tickers and layout are real.</div>')
    }

    # Header
    Add ('<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + $C.card + ';border:1px solid ' + $C.line + ';border-radius:14px;margin:0 0 12px 0;border-collapse:separate"><tr><td style="padding:18px;' + $Font + '">')
    Add ('<div style="font-size:12px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;color:' + $C.accent + '">' + (HtmlEnc $kicker) + '</div>')
    Add ('<div style="font-size:22px;font-weight:700;margin:4px 0 2px 0">' + (HtmlEnc $titleText) + '</div>')
    Add ('<div style="font-size:13px;color:' + $C.muted + '">Data: ' + (HtmlEnc (Split-Path $CsvPath -Leaf)) + ' &middot; latest transaction ' + (HtmlEnc $latestTxnDate.ToString('MMM d')) + '</div>')
    Add ('<div style="font-size:34px;font-weight:700;margin:12px 0 0 0">' + (HtmlEnc (Format-Money $totalValue)) + '</div>')
    Add ('<div style="font-weight:600;color:' + (Get-ChangeColor $periodPct) + '">' + (HtmlEnc ((Format-SignedMoney $periodDollar) + ' (' + (Format-Pct $periodPct) + ') ' + $phrase)) + '</div>')
    Add $PanelEnd

    # Stat cards
    $diffPts = $(if ($null -ne $periodPct -and $null -ne $benchPct) { $periodPct - $benchPct } else { $null })
    $diffTxt = $(if ($null -ne $diffPts) { ('{0:+0.00;-0.00;0.00} pts' -f $diffPts) } else { 'n/a' })
    $cashSub = (@($cashByAccount.Keys | ForEach-Object { $_ + ' ' + (Format-Money $cashByAccount[$_]) }) -join ' / ')
    Add '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 12px 0"><tr>'
    Add (Get-StatCard "vs. $benchT" $diffTxt (Get-ChangeColor $diffPts) "$benchT $(Format-Pct $benchPct)")
    Add (Get-StatCard 'Gain vs deposits' (Format-Pct $gainVsDepositsPct) (Get-ChangeColor $gainVsDepositsPct) ("$(Format-Money $gainVsDeposits) on $(Format-Money $totalDeposited)"))
    Add (Get-StatCard 'Cash waiting' (Format-Money $cashTotal) $C.ink $cashSub)
    Add '</tr></table>'

    # Action items
    Add (Open-Panel 'Action items' 'Only things you can or should do something about.')
    if ($actions.Count -eq 0) {
        Add ('<div style="background:' + $C.okbg + ';color:' + $C.okink + ';border-radius:10px;padding:12px;font-size:14px"><b>Nothing to do ' + (HtmlEnc $phrase) + ' &#10003;</b><br>All holdings are inside their bands, cash is under the $' + [int]$settings.Alerts.IdleCashDollars + ' alert limit, and your Fidelity data is up to date.</div>')
    }
    foreach ($a in $actions) { Add (Get-ItemHtml $a $C.actbg $C.actink) }
    Add $PanelEnd

    # Good to know
    Add (Open-Panel 'Good to know' 'What moved and what it means for you. No action needed unless it says so.')
    if ($know.Count -eq 0) { Add ('<div style="font-size:14px;color:' + $C.muted + '">Quiet period: no big moves and nothing near the edge of its band.</div>') }
    foreach ($k in $know) { Add (Get-ItemHtml $k $C.infobg $C.infoink) }
    Add $PanelEnd

    # Holdings
    Add (Open-Panel 'Holdings' '')
    foreach ($h in ($holdings | Sort-Object Value -Descending)) {
        $barColor = switch ($h.Status) { 'above' { $C.down } 'below' { $C.down } 'nearmax' { $C.warn } 'nearmin' { $C.warn } default { $C.accent } }
        $bandTxt  = $(if ($h.Band) { " &middot; band $($h.Band.Min)&ndash;$($h.Band.Max)%" } else { ' &middot; no band set' })
        $chgTxt   = $(if ($null -ne $h.ChgPct) { (Format-Pct $h.ChgPct) + ' &middot; ' + (HtmlEnc (Format-SignedMoney $h.ChgDollar)) } else { 'n/a' })
        Add ('<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-top:1px solid ' + $C.line + '"><tr>')
        Add ('<td valign="middle" style="width:70px;padding:10px 0;' + $Font + '"><div style="font-weight:700">' + (HtmlEnc $h.Ticker) + '</div><div style="font-size:11px;color:' + $C.muted + '">' + (HtmlEnc $h.Account) + '</div></td>')
        Add ('<td valign="middle" style="padding:10px 10px;' + $Font + '"><div style="font-size:12px;color:' + $C.muted + ';margin-bottom:5px">' + ('{0:N1}%' -f $h.WeightPct) + $bandTxt + '</div>' + (Get-Bar $h.WeightPct $barColor 8) + '</td>')
        Add ('<td valign="middle" align="right" style="width:120px;padding:10px 0;' + $Font + '"><div style="font-size:14px">' + (HtmlEnc (Format-Money $h.Value)) + '</div><div style="font-size:12px;color:' + (Get-ChangeColor $h.ChgPct) + '">' + $chgTxt + '</div></td>')
        Add '</tr></table>'
    }
    Add ('<div style="font-size:12px;color:' + $C.muted + ';margin-top:8px">Bar = share of your invested money (0 to 100%). Blue: inside band. Amber: near the edge. Red: outside.</div>')
    Add $PanelEnd

    if ($Mode -ne 'Daily') {
        # Sector split
        if ($sectorList.Count -gt 0) {
            Add (Open-Panel 'Sector split' 'What your funds actually own underneath, compared with the whole world stock market.')
            Add (Get-Legend @(@{ Color = $C.accent; Label = 'You' }, @{ Color = $C.world; Label = 'World market' }))
            $maxSec = [double](($sectorList | ForEach-Object { [math]::Max($_.You, $_.World) } | Measure-Object -Maximum).Maximum)
            if ($maxSec -le 0) { $maxSec = 1 }
            foreach ($s in $sectorList) {
                $dColor = $(if ($s.Diff -ge 0) { $C.up } else { $C.down })
                Add '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 6px 0"><tr>'
                Add ('<td valign="middle" style="width:130px;font-size:13px;' + $Font + '">' + (HtmlEnc $s.Sector) + '<div style="font-size:11px;color:' + $C.muted + '">' + ('{0:N1}% vs {1:N1}%' -f $s.You, $s.World) + '</div></td>')
                Add ('<td valign="middle" style="padding:0 8px">' + (Get-Bar ($s.You / $maxSec * 100) $C.accent 7) + '<div style="height:3px;font-size:0;line-height:0">&nbsp;</div>' + (Get-Bar ($s.World / $maxSec * 100) $C.world 7) + '</td>')
                Add ('<td valign="middle" align="right" style="width:50px;font-size:12px;font-weight:700;color:' + $dColor + ';' + $Font + '">' + ('{0:+0.0;-0.0;0.0}' -f $s.Diff) + '</td>')
                Add '</tr></table>'
            }
            if ($sectorCallout) { Add ('<div style="background:' + $C.chip + ';border-radius:10px;padding:10px 12px;font-size:13px;margin-top:10px">' + (HtmlEnc $sectorCallout) + '</div>') }
            Add ('<div style="font-size:11px;color:' + $C.muted + ';margin-top:8px">Sector data: ' + (HtmlEnc $sectorSource) + ', as of ' + (HtmlEnc $sectorAsOf) + '. World market = VTI and VXUS blended ' + (HtmlEnc (($blendTickers | ForEach-Object { '{0:N0}% {1}' -f ([double]$blend.$_ * 100), $_ }) -join ' / ')) + '. Providers group companies slightly differently, so treat these as close estimates.</div>')
            Add $PanelEnd
        }

        # Where your money is
        $regionTotals = @{}
        foreach ($h in $holdings) {
            $rg = $settings.Regions.($h.Ticker)
            if (-not $rg) { $rg = 'Unassigned' }
            $regionTotals[$rg] = [double]$regionTotals[$rg] + $h.WeightPct
        }
        $acctTotals = @{}
        foreach ($h in $holdings) { $acctTotals[$h.Account] = [double]$acctTotals[$h.Account] + $h.WeightPct }
        $regionColors = @{ 'US' = $C.accent; 'International' = $C.world; 'Unassigned' = $C.warn }
        $acctColors   = @{ 'Core' = $C.core; 'Satellite' = $C.sat }
        $rParts = @($regionTotals.Keys | Sort-Object { -$regionTotals[$_] } | ForEach-Object { @{ Pct = $regionTotals[$_]; Color = $(if ($regionColors[$_]) { $regionColors[$_] } else { $C.muted }); Label = ('{0} {1:N1}%' -f $_, $regionTotals[$_]) } })
        $aParts = @($acctTotals.Keys | Sort-Object { -$acctTotals[$_] } | ForEach-Object { @{ Pct = $acctTotals[$_]; Color = $(if ($acctColors[$_]) { $acctColors[$_] } else { $C.muted }); Label = ('{0} {1:N1}%' -f $_, $acctTotals[$_]) } })
        Add (Open-Panel 'Where your money is' '')
        Add (Get-SplitBar $rParts); Add (Get-Legend $rParts)
        Add (Get-SplitBar $aParts); Add (Get-Legend $aParts)
        if ($regionTotals.ContainsKey('Unassigned')) { Add ('<div style="font-size:12px;color:' + $C.muted + '">Unassigned: add the ticker under Regions in settings.json.</div>') }
        Add $PanelEnd

        # Market pulse
        Add (Open-Panel 'Market pulse' "How the broad markets did $phrase, for context. Filled in automatically.")
        Add '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">'
        foreach ($m in $pulseList) {
            $mp = Get-ChangePct $bounds[$m.Ticker]
            Add ('<tr><td style="padding:7px 0;border-top:1px solid ' + $C.line + ';font-size:14px;' + $Font + '">' + (HtmlEnc $m.Label) + ' <span style="color:' + $C.muted + ';font-size:12px">' + (HtmlEnc $m.Ticker) + '</span></td><td align="right" style="padding:7px 0;border-top:1px solid ' + $C.line + ';font-size:14px;font-weight:600;color:' + (Get-ChangeColor $mp) + ';' + $Font + '">' + (Format-Pct $mp) + '</td></tr>')
        }
        Add '</table>'
        Add $PanelEnd

        # Watchlist (only if it has tickers)
        if ($watch.Count -gt 0) {
            Add (Open-Panel 'Your watchlist' 'Edit watchlist.csv to change this list.')
            Add '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">'
            foreach ($w in $watch) {
                $wt = $w.Ticker.Trim().ToUpper()
                $wpx = $prices[$wt]; $wp = Get-ChangePct $bounds[$wt]
                $priceTxt = $(if ($wpx) { Format-Money $wpx.Price } else { 'no price' })
                Add ('<tr><td style="padding:7px 0;border-top:1px solid ' + $C.line + ';font-size:14px;' + $Font + '"><b>' + (HtmlEnc $wt) + '</b> <span style="color:' + $C.muted + ';font-size:12px">' + (HtmlEnc $w.Note) + '</span></td><td align="right" style="padding:7px 0;border-top:1px solid ' + $C.line + ';font-size:14px;' + $Font + '">' + (HtmlEnc $priceTxt) + ' <span style="font-weight:600;color:' + (Get-ChangeColor $wp) + '">' + (Format-Pct $wp) + '</span></td></tr>')
            }
            Add '</table>'
            Add $PanelEnd
        }
    }

    # Money in
    switch ($Mode) {
        'Daily'   { $depFrom = $pStart.AddDays(1); $depTo = $pEnd }
        'Weekly'  { $depFrom = $pStart; $depTo = $pEnd }
        'Monthly' { $depTo = (Get-Date).Date.AddDays(-(Get-Date).Day); $depFrom = $depTo.AddDays(1 - $depTo.Day) }
    }
    $periodDeposits = @($deposits | Where-Object { $_.Date -ge $depFrom -and $_.Date -le $depTo } | Sort-Object Date)
    Add (Open-Panel 'Money in' '')
    Add '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">'
    if ($periodDeposits.Count -eq 0) { Add ('<tr><td style="padding:7px 0;font-size:14px;color:' + $C.muted + ';' + $Font + '">No deposits ' + (HtmlEnc $phrase) + '.</td><td></td></tr>') }
    foreach ($d in $periodDeposits) {
        Add ('<tr><td style="padding:7px 0;border-top:1px solid ' + $C.line + ';font-size:14px;' + $Font + '">' + (HtmlEnc ($d.Date.ToString('MMM d') + ' - deposit to ' + $d.Account)) + '</td><td align="right" style="padding:7px 0;border-top:1px solid ' + $C.line + ';font-size:14px;' + $Font + '">' + (HtmlEnc (Format-Money $d.Amount)) + '</td></tr>')
    }
    Add ('<tr><td style="padding:7px 0;border-top:1px solid ' + $C.line + ';font-size:14px;font-weight:700;' + $Font + '">Total deposited to date</td><td align="right" style="padding:7px 0;border-top:1px solid ' + $C.line + ';font-size:14px;font-weight:700;' + $Font + '">' + (HtmlEnc (Format-Money $totalDeposited)) + '</td></tr>')
    Add '</table>'
    Add $PanelEnd

    if ($Mode -eq 'Monthly') {
        Add (Open-Panel 'Rebalance plan' 'From your R model.')
        Add ('<div style="font-size:14px;color:' + $C.muted + '">Coming in Phase 3: your R model''s target weights, buy plan and deposit split will appear here each month.</div>')
        Add $PanelEnd
    }

    # Footer
    Add ('<div style="font-size:12px;color:' + $C.muted + ';text-align:center;margin-top:14px;line-height:1.5">')
    foreach ($n in $notes) { Add ('Note: ' + (HtmlEnc $n) + '<br>') }
    Add ('Fidelity CSV saved ' + (HtmlEnc $csvModified) + '. Prices from Yahoo Finance. ')
    Add ('Project folder syncs to OneDrive: ' + $(if ($access.InOneDrive) { 'yes' } else { 'no' }) + '.<br>')
    Add ('Generated ' + (HtmlEnc $startTime.ToString('ddd MMM d, yyyy h:mm tt')) + ' by Run-PortfolioReport.ps1</div>')
    Add '</td></tr></table></td></tr></table></body></html>'
    $html = $sb.ToString()

    # ---- 10. Save outputs ----
    $stamp    = $startTime.ToString('yyyy-MM-dd')
    $baseName = '{0}_report_{1}' -f $Mode.ToLower(), $stamp
    if ($Redact) {
        $baseName += '_public'
        # Blur the placeholders for the look; the real numbers were never written.
        $html = $html.Replace($Placeholder, '<span style="filter:blur(5px)">' + $Placeholder + '</span>')
    }
    $htmlPath = Join-Path $ReportDir ($baseName + '.html')
    $pdfPath  = Join-Path $ReportDir ($baseName + '.pdf')
    $html | Set-Content -Path $htmlPath -Encoding UTF8
    if (-not $Redact) {
        $holdings | Select-Object Account, Ticker, Shares, Price, Value, WeightPct, ChgPct, ChgDollar, Status |
            Export-Csv -Path (Join-Path $ReportDir ($baseName + '_holdings.csv')) -NoTypeInformation
    }

    if (-not $NoPdf) {
        try { Convert-HtmlToPdf -HtmlFile $htmlPath -PdfFile $pdfPath; $pdfMade = $true }
        catch { Write-Host "PDF not made: $($_.Exception.Message)" -ForegroundColor Yellow }
    }

    # ---- 11. Deliver ----
    $subject = "$Mode Portfolio Report - $titleText"
    if ($settings.Email.Enabled -and -not $NoNotify) {
        try {
            $attach = $(if ($pdfMade) { $pdfPath } else { '' })
            Send-ReportEmail -Subject $subject -HtmlBody $html -Attachment $attach
            $emailed = $true
        }
        catch {
            $emailError = $_.Exception.Message
            Write-Host "Email not sent: $emailError" -ForegroundColor Yellow
        }
    }

    if (Test-NotifyReady) {
        $msg = '{0}: {1} {2} vs {3} {4}.' -f $kicker, (Format-Pct $periodPct), $phrase, $benchT, (Format-Pct $benchPct)
        if ($settings.Notify.IncludeDollarAmounts) { $msg += ' Value ' + (Format-Money $totalValue) + '.' }
        if ($actionCount -eq 0) { $msg += ' Nothing to do.' } else { $msg += " $actionCount action item(s)." }
        if ($knowCount -gt 0) { $msg += " $knowCount good-to-know." }
        if ($emailError -and $emailError -like '*Setup-GmailOAuth*') { $msg += ' EMAIL FAILED: Gmail connection expired, run Setup-GmailOAuth.ps1 again.' }
        if ($emailed) { $msg += ' Full report in your email.' }
        else { $msg += ' Full report: OneDrive > Analytics Projects > Investing Portfolio > Automation > Reports.' }
        $prio = $(if ($actionCount -gt 0) { 'high' } else { 'default' })
        Send-Ntfy -Title "Portfolio $($Mode.ToLower()) report" -Message $msg -Priority $prio
        $notified = $true
    }

    # ---- 12. Console summary ----
    Write-Host ''
    Write-Host ("{0}: {1}" -f $kicker, $titleText) -ForegroundColor Cyan
    Write-Host ("  Value {0}   {1} ({2}) {3}   {4} {5}" -f (Format-Money $totalValue), (Format-SignedMoney $periodDollar), (Format-Pct $periodPct), $phrase, $benchT, (Format-Pct $benchPct))
    Write-Host ("  Action items: {0}   Good to know: {1}" -f $actionCount, $knowCount)
    foreach ($n in $notes) { Write-Host "  Note: $n" -ForegroundColor DarkGray }
    Write-Host "  Dashboard: $htmlPath"
    if ($pdfMade) { Write-Host "  PDF:       $pdfPath" }
    Write-Host ("  Phone push: {0}   Email: {1}" -f $(if ($notified) { 'sent' } else { 'not sent' }), $(if ($emailed) { 'sent' } else { 'off / not sent' }))
    Write-Host ''
    if ($Open) { Invoke-Item $htmlPath }
}
catch {
    $status = 'Failed'
    $errMsg = $_.Exception.Message
    Write-Host "RUN FAILED: $errMsg" -ForegroundColor Red
    Write-Host ("  at line {0}" -f $_.InvocationInfo.ScriptLineNumber) -ForegroundColor DarkGray
    if (Test-NotifyReady) {
        try { Send-Ntfy -Title "Portfolio $($Mode.ToLower()) report FAILED" -Message "The $Mode report failed: $errMsg" -Priority 'high'; $notified = $true } catch { }
    }
}
finally {
    [pscustomobject]@{
        RunTime          = $startTime.ToString('yyyy-MM-dd HH:mm:ss')
        Mode             = $(if ($Redact) { "$Mode-Public" } else { $Mode })
        RunAs            = "$env:USERDOMAIN\$env:USERNAME"
        Computer         = $env:COMPUTERNAME
        Status           = $status
        DurationSec      = [math]::Round(((Get-Date) - $startTime).TotalSeconds, 1)
        DataFileSaved    = $csvModified
        LatestTxn        = $latestTxn
        Holdings         = $holdingCount
        ActionItems      = $actionCount
        GoodToKnow       = $knowCount
        PdfMade          = $pdfMade
        EmailSent        = $emailed
        NotificationSent = $notified
        Error            = $errMsg
    } | Export-Csv -Path $LogFile -NoTypeInformation -Append
}

if ($status -eq 'Failed') { exit 1 }
