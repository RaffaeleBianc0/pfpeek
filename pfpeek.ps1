<#
.SYNOPSIS
    Portfolio performance report for Powershell terminal.

.DESCRIPTION
           __               _
     _ __ / _|_ __  ___ ___| |__
    | '_ \  _| '_ \/ -_) -_) / /
    | .__/_| | .__/\___\___|_\_\
    |_|      |_|

    Retrieves real-time and historical financial data from Yahoo Finance or local CSV exports, calculates portfolio performance metrics, and renders sparkline charts and tables.

    FEATURES:
        * Real-time and historical portfolio tracking.
        * Automatic integration with Directa Trading CSV export.
        * Adaptive console layout.
        * Braille-based sparkline charts for intraday and long-term performance.
        * Comprehensive financial metrics including XIRR/MWRR, expenses, and trades breakdown.
        * Yahoo Finance responses are cached in pfpeek-yahoo-cache.xml beside
          the script for the configured refresh interval. Manual refresh downloads
          again when the cache file or an individual cached response is over
          30 seconds old.
        * Amounts are masked on startup unless hideAmounts is explicitly false.
        * Portfolio metrics and quote quality saved to pfpeek-history.tsv.
          Existing pfpeek-log.tsv files are left untouched; rename one to
          pfpeek-history.tsv before starting to continue its history.
        * EUR conversion for foreign-currency quotes; intraday FX and manual
          asset cost conversions use the latest rate, not acquisition-time FX.
          Exported prices use EUR; QuoteCurrency records the original currency.
        * Returns cover CSV transactions only; extra manual assets without
          transactions are excluded. Purchase/sale P/L excludes separately
          recorded commissions, which are reported in the expense summary.
        * TWRR/MWRR are unavailable when funding must be inferred, cash becomes
          negative, transaction types are unsupported, or quotes are missing.
        * Data problems are flagged in the header (red: errors, yellow: warnings,
          cyan: notes only); press H to open a window that explains each cause,
          effect and fix with an example. Press Q to quit; Esc goes back or quits.
        * The window title summarizes today's change (amount optional, see
          $showValuesInTitle), data time and an icon for data problems.
        * Allocation by category or ticker with percentage or fixed EUR targets,
          coloured categories, percentage drift, amounts to buy/sell and a
          buy-only plan (key A, then C; inverted grey while entering the contribution).
        * Benchmark comparison (default VWCE.MI, or a weighted mix): returns over
          1M, 6M, YTD, 1Y and since start, plus the value the same deposits and
          withdrawals would have today (key B). Portfolio commissions and taxes
          are excluded by adding them back as uninvested cash. Benchmark flows
          use the last close before each transaction day.
        * Allocation and benchmark views display their available shortcuts.
          Active shortcuts use inverted grey with their initial in white.
          The benchmark view connects and overlays time-weighted portfolio
          performance (green above the benchmark, red below) and the benchmark
          in white; P selects the chart period.
        * CSV/JSON snapshots (key E or -Export) saved as
          exported\pfpeek-export-yyyyMMdd-HHmmss.*, and one-off report (-Once).
        * Optional settings file, so the script does not need to be edited.

    KEYS:
        R refresh now         P chart period (All, 1Y, YTD, 6M, 1M)
        S sort positions      M hide/show amounts
        A allocation          B benchmark
        E export CSV+JSON     H help
        Q quit                Esc back / quit

    COMMAND LINE:
        .\pfpeek.ps1                      interactive report
        .\pfpeek.ps1 -Once                print the report once and exit
        .\pfpeek.ps1 -Export csv          save a snapshot and exit (csv or json)
        .\pfpeek.ps1 -ConfigPath x.json   use another settings file
        Unattended runs exit with code 1 if data cannot be downloaded or saved.

    SETTINGS FILE (pfpeek.config.json):
        csvPath, manualTransactionsCsv, useCsvPortfolio, tickerSuffix,
        manualAssets, assetsSorting, refreshMinutes, startDate, logFolder,
        exportFolder, showValuesInTitle, hideAmounts, targets, tolerancePoints,
        contribution, benchmark, categoryOverrides. All optional; they override
        the script values. categoryOverrides maps Yahoo tickers to EQTY, BOND,
        MMKT, COMM or CRYP and takes precedence over automatic classification.
        Targets accept "85%" for percentages, and "1234"
        for fixed EUR amounts. Mixed targets use percentages of total holdings;
        their sum need not equal the current portfolio value.

    WHAT'S NEW IN v2.22:
        * Connect benchmark and portfolio chart points into continuous lines.

.NOTES
    AUTHOR:      Raffaele Bianco, GitHub Copilot, Claude, Gemini
    VERSION:     2.22 (2026-12-29)
    BLOG POST:   https://www.raffaelebianco.it/blog/p/pfpeek/
    GITHUB REPO: https://github.com/RaffaeleBianc0/pfpeek
#>

[CmdletBinding()]
param(
    [switch]$CoreOnly,
    # Print the report once and exit.
    [switch]$Once,
    # Save a snapshot and exit (add -Once to also print the report).
    [ValidateSet("csv", "json")][string]$Export,
    # Settings file; default: pfpeek.config.json in the script folder.
    [string]$ConfigPath
)


# === CONFIGURATION STARTS HERE =============================================

# Portfolio source:
#   $true  -> rebuilds it by reading the "Movimenti" CSV export from Directa Trading
#   $false -> uses the static $manualAssets list below
$useCsvPortfolio = $true

# --- Option A: Portfolio from CSV (used if $useCsvPortfolio = $true) ---
# - If $csvPath is specified, that exact file is used.
# - If $csvPath is $null, the script automatically searches for the most recent
#   "Movimenti*.csv" file in the script directory (or current directory).
$csvPath = $null        # e.g. "C:\Path\Movimenti_J1234_20-7-2026.csv"
$tickerSuffix = ".MI"   # Market suffix to add to the tickers read from the CSV (Directa exports them without suffix)

# --- Option A: Manual transactions injected alongside the CSV ones ---
# Use this to add transactions that were never tracked in the Directa CSV export
# (e.g., assets bought on another broker/exchange). Read from a CSV file with the
# SAME columns/format/delimiter (";") as the Directa "Movimenti" export (Italian
# number formatting for Quantita/ImportoEuro/ImportoDivisa, e.g. "1.234,56", and
# dates in "dd-MM-yyyy" format - no header/footer boilerplate, just the column
# header row followed by the transaction rows).
# NOTE: Ticker here must NOT have $tickerSuffix appended (it's added automatically,
# just like for CSV-sourced tickers), unless the asset doesn't need one (e.g. BTC-USD).
#   - If $manualTransactionsCSV is specified, that exact file is used.
#   - If $manualTransactionsCSV is $null/empty, "movimentiAggiuntivi.csv" in the
#     script directory (or current directory) is used; if it doesn't exist yet,
#     it's created automatically with just the header row, may be useful for the future.
$manualTransactionsCSV = ""   # e.g., "C:\Path\movimentiExtra.csv"

# --- Option A: Extra assets added to the ones read from CSV ---
# --- Option B: Manual portfolio ---
$manualAssets = @(
    # @{ Ticker = "XD9U.MI"; AvgCost = 172.55; Qty = 49.00 }
    # @{ Ticker = "EXUS.MI"; AvgCost = 33.27;  Qty = 156.00 }
    # @{ Ticker = "EIMI.MI"; AvgCost = 34.64;  Qty = 43.00 }
    # @{ Ticker = "VWCE.MI"; AvgCost = 163.63; Qty = 1000.00 }
    # @{ Ticker = "XGLE.MI"; AvgCost = 207.00; Qty = 200.00 }
    # @{ Ticker = "WGLD.MI"; AvgCost = 261.57; Qty = 3.00 }
    # @{ Ticker = "XEON.MI"; AvgCost = 144.22; Qty = 35.00 }
    @{ Ticker = "BTC-USD"; AvgCost = 91755.98; Qty = 0.001197 }
)

$assetsSorting = "VWCE.MI", "SWDA.MI", "XD9U.MI", "EXUS.MI", "EIMI.MI", "XGLE.MI", "WGLD.MI", "XEON.MI", "BTC-USD"

# Refresh interval in minutes.
$refreshCountdown = 15
$configuredCsvPath = $csvPath

$refreshIntervalMinutes = 0
if (-not [int]::TryParse([string]$refreshCountdown, [ref]$refreshIntervalMinutes) -or $refreshIntervalMinutes -lt 1) {
    throw "Configuration error: refreshCountdown must be a positive whole number of minutes."
}
$refreshCountdown = $refreshIntervalMinutes
$minWidth = 40

# Custom start date for the overall chart
# (put your first investment date here, or leave empty to use the oldest date read from the CSV):
$startDateConfig = "03/08/2024"

# History folder (if $null, pfpeek-history.tsv is saved in the same folder as the script):
$logFolder = $null   # Common alternative: $env:TEMP

# Day change amount in the window title, which is also visible in the taskbar and while
# screen sharing. $false shows only the day change percentage.
$showValuesInTitle = $true

# === CONFIGURATION ENDS HERE ===============================================

$script:DirectaCsvHeaderFields = @(
    "DataOperazione", "DataValuta", "TipoOperazione", "Ticker", "Isin",
    "Protocollo", "Descrizione", "Quantita", "ImportoEuro", "ImportoDivisa",
    "Divisa", "RiferimentoOrdine"
)

$script:lastGoodQuotes = @{}
$script:yahooResponseCache = [System.Collections.Concurrent.ConcurrentDictionary[string,object]]::new()
$script:yahooCacheMinutes = $refreshCountdown
$script:yahooWebSession = $null
$script:yahooCrumb = $null
$script:dataIssues = [ordered]@{}

function Get-VisibleLength {
    param([AllowNull()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return 0 }
    return ([regex]::Replace($Text, "\x1b\[[0-9;]*[a-zA-Z]", "")).Length
}

function Format-NumberLocalized {
    param($Value, $Decimals = 2)
    if ($null -eq $Value) { return "" }
    $formatted = ([double]$Value).ToString(("F" + $Decimals), [System.Globalization.CultureInfo]::InvariantCulture)
    return $formatted.Replace(".", ",")
}

function Format-QtyLocalized {
    param($Value)
    if ($null -eq $Value) { return "" }
    if ($Value -is [double] -or $Value -is [single]) {
        $Value = [decimal]::Parse($Value.ToString("R", [System.Globalization.CultureInfo]::InvariantCulture), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture)
    }
    return ([decimal]$Value).ToString("0.############################", [System.Globalization.CultureInfo]::GetCultureInfo("it-IT"))
}

function Get-IntradayTimelineLayout {
    param([ValidateRange(6, 32767)][int]$TargetWidth)

    $points = @(
        [pscustomobject]@{ Label = "Prev"; Hour = 9; Min = 0; IsPrev = $true }
        [pscustomobject]@{ Label = "09"; Hour = 9; Min = 0; IsPrev = $false }
        [pscustomobject]@{ Label = "10"; Hour = 10; Min = 0; IsPrev = $false }
        [pscustomobject]@{ Label = "11"; Hour = 11; Min = 0; IsPrev = $false }
        [pscustomobject]@{ Label = "12"; Hour = 12; Min = 0; IsPrev = $false }
        [pscustomobject]@{ Label = "13"; Hour = 13; Min = 0; IsPrev = $false }
        [pscustomobject]@{ Label = "14"; Hour = 14; Min = 0; IsPrev = $false }
        [pscustomobject]@{ Label = "15"; Hour = 15; Min = 0; IsPrev = $false }
        [pscustomobject]@{ Label = "16"; Hour = 16; Min = 0; IsPrev = $false }
        [pscustomobject]@{ Label = "17"; Hour = 17; Min = 0; IsPrev = $false }
        [pscustomobject]@{ Label = "17:30"; Hour = 17; Min = 30; IsPrev = $false }
    )

    $minuteLabelsFit = $true
    $previousEnd = -1
    $hasPreviousLabel = $false
    foreach ($point in $points) {
        if (-not $point.IsPrev -and $point.Hour -eq 9 -and $point.Min -eq 0) { continue }
        $label = if ($point.IsPrev -or ($point.Hour -eq 17 -and $point.Min -eq 30)) {
            $point.Label
        }
        else {
            "{0:00}:{1:00}" -f $point.Hour, $point.Min
        }

        $percent = if ($point.IsPrev) {
            0.0
        }
        else {
            $totalMinutesStart = 9 * 60
            $totalMinutesEnd = (17 * 60) + 30
            $currentMinutes = $point.Hour * 60 + $point.Min
            0.12 + (0.88 * (($currentMinutes - $totalMinutesStart) / ($totalMinutesEnd - $totalMinutesStart)))
        }
        $consoleX = [int][math]::Round($percent * ($TargetWidth - 1))
        $startPos = [math]::Max(0, $consoleX - [int]($label.Length / 2))
        if ($startPos + $label.Length -gt $TargetWidth) { $startPos = $TargetWidth - $label.Length }
        if ($hasPreviousLabel -and $startPos -le ($previousEnd + 1)) {
            $minuteLabelsFit = $false
            break
        }
        $previousEnd = $startPos + $label.Length - 1
        $hasPreviousLabel = $true
    }

    $labels = [System.Collections.Generic.List[object]]::new()
    foreach ($point in $points) {
        if (-not $point.IsPrev -and $point.Hour -eq 9 -and $point.Min -eq 0) { continue }
        $label = if ($point.IsPrev -or ($point.Hour -eq 17 -and $point.Min -eq 30)) {
            $point.Label
        }
        elseif ($minuteLabelsFit) {
            "{0:00}:{1:00}" -f $point.Hour, $point.Min
        }
        else {
            "{0:00}" -f $point.Hour
        }
        $percent = if ($point.IsPrev) {
            0.0
        }
        else {
            $totalMinutesStart = 9 * 60
            $totalMinutesEnd = (17 * 60) + 30
            $currentMinutes = $point.Hour * 60 + $point.Min
            0.12 + (0.88 * (($currentMinutes - $totalMinutesStart) / ($totalMinutesEnd - $totalMinutesStart)))
        }
        $consoleX = [int][math]::Round($percent * ($TargetWidth - 1))
        $startPos = [math]::Max(0, $consoleX - [int]($label.Length / 2))
        if ($startPos + $label.Length -gt $TargetWidth) { $startPos = $TargetWidth - $label.Length }
        $labels.Add([pscustomobject]@{ Label = $label; Start = $startPos })
    }

    return [pscustomobject]@{
        UsesMinuteLabels = $minuteLabelsFit
        Labels           = $labels.ToArray()
    }
}

function Test-YahooQuote {
    param($Quote)
    if ($null -eq $Quote) { return $false }
    foreach ($property in @("regularMarketPrice", "regularMarketPreviousClose")) {
        $value = $Quote.$property
        if ($null -eq $value -or $value -isnot [ValueType]) { return $false }
        $number = [double]$value
        if ([double]::IsNaN($number) -or [double]::IsInfinity($number) -or $number -le 0) { return $false }
    }
    return -not [string]::IsNullOrWhiteSpace([string]$Quote.currency)
}

function Get-YahooCacheKey {
    param([string]$Url)
    return ($Url -replace '&(?:crumb|period2)=[^&]*', '')
}

function Get-CachedYahooResponse {
    param([string]$Url, [datetime]$Now = (Get-Date))
    if (-not $Url -or $null -eq $script:yahooResponseCache) { return $null }
    $key = Get-YahooCacheKey $Url
    $entry = $null
    if (-not $script:yahooResponseCache.TryGetValue($key, [ref]$entry)) { return $null }
    if ($null -eq $entry -or $null -eq $entry.Data -or $entry.FetchedAt -isnot [datetime]) { return $null }
    $age = $Now - $entry.FetchedAt
    if ($age.TotalSeconds -lt 0 -or $age.TotalMinutes -ge $script:yahooCacheMinutes) { return $null }
    return $entry
}

function Test-YahooCacheResponse {
    param([string]$Url, $Response)
    if ($Url -match '/v7/finance/quote\?symbols=([^&]+)') {
        $quotes = @($Response.quoteResponse.result)
        foreach ($symbol in ([uri]::UnescapeDataString($Matches[1]) -split ',')) {
            $matching = @($quotes | Where-Object { $_.symbol -eq $symbol -and (Test-YahooQuote $_) })
            if ($matching.Count -eq 0) { return $false }
        }
        return $true
    }
    if ($Url -match '/v8/finance/chart/') {
        $result = @($Response.chart.result)[0]
        if ($null -eq $result -or @($result.timestamp).Count -eq 0) { return $false }
        foreach ($price in @($result.indicators.quote[0].close)) {
            if ($null -ne $price -and $price -is [ValueType] -and [double]$price -gt 0 -and
                -not [double]::IsInfinity([double]$price)) { return $true }
        }
    }
    return $false
}

function Import-YahooResponseCache {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return }
    try {
        $entries = Import-Clixml -LiteralPath $Path -ErrorAction Stop
        foreach ($entry in $entries) {
            if ($entry.Key -isnot [string] -or $entry.FetchedAt -isnot [datetime] -or $null -eq $entry.Data) {
                throw "Invalid cache entry."
            }
            $script:yahooResponseCache[$entry.Key] = $entry
        }
    }
    catch {
        $script:yahooResponseCache.Clear()
        Write-Warning "Cannot read Yahoo cache '$Path': $($_.Exception.Message). Data will be downloaded again."
    }
}

function Reset-YahooCacheForManualRefresh {
    param([string]$Path, [datetime]$Now = (Get-Date))

    $file = Get-Item -LiteralPath $Path -ErrorAction SilentlyContinue
    if ($null -eq $file -or ($Now.ToUniversalTime() - $file.LastWriteTimeUtc).TotalSeconds -gt 30) {
        $script:yahooResponseCache.Clear()
        return
    }
    foreach ($item in $script:yahooResponseCache.GetEnumerator()) {
        $entry = $item.Value
        if ($null -eq $entry -or $entry.FetchedAt -isnot [datetime] -or
            ($Now - $entry.FetchedAt).TotalSeconds -gt 30 -or $entry.FetchedAt -gt $Now) {
            $removed = $null
            [void]$script:yahooResponseCache.TryRemove($item.Key, [ref]$removed)
        }
    }
}

function Export-YahooResponseCache {
    param([string]$Path)
    $temporary = "$Path.$([guid]::NewGuid().ToString('N')).tmp"
    $backup = "$temporary.bak"
    try {
        $entries = @($script:yahooResponseCache.GetEnumerator() | ForEach-Object {
                if ($null -ne (Get-CachedYahooResponse -Url $_.Key)) { $_.Value }
            })
        if ($entries.Count -eq 0) { return }
        Export-Clixml -LiteralPath $temporary -InputObject $entries -Depth 30 -ErrorAction Stop
        if ([System.IO.File]::Exists($Path)) { [System.IO.File]::Replace($temporary, $Path, $backup) }
        else { [System.IO.File]::Move($temporary, $Path) }
    }
    catch {
        Write-Warning "Cannot save Yahoo cache '$Path': $($_.Exception.Message)."
    }
    finally {
        if ([System.IO.File]::Exists($temporary)) { [System.IO.File]::Delete($temporary) }
        if ([System.IO.File]::Exists($backup)) { [System.IO.File]::Delete($backup) }
    }
}

function Resolve-QuoteSnapshot {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$FreshQuotes,
        [Parameter(Mandatory = $true)][object[]]$Assets,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Cache,
        [datetime]$FetchedAt = (Get-Date),
        [datetime]$QuoteFetchedAt = $FetchedAt
    )

    $resolvedQuotes = @{}
    $staleQuotes = @{}
    $missingQuotes = [System.Collections.Generic.List[string]]::new()
    foreach ($asset in $Assets) {
        $ticker = [string]$asset.Ticker
        if ($FreshQuotes.Contains($ticker) -and (Test-YahooQuote $FreshQuotes[$ticker])) {
            $quote = $FreshQuotes[$ticker]
            $Cache[$ticker] = [pscustomobject]@{ Quote = $quote; FetchedAt = $QuoteFetchedAt }
            $resolvedQuotes[$ticker] = $quote
        }
        elseif ($Cache.Contains($ticker) -and (Test-YahooQuote $Cache[$ticker].Quote)) {
            $cachedQuote = $Cache[$ticker]
            $resolvedQuotes[$ticker] = $cachedQuote.Quote
            $age = $FetchedAt - [datetime]$cachedQuote.FetchedAt
            $staleQuotes[$ticker] = [pscustomobject]@{
                Quote      = $cachedQuote.Quote
                FetchedAt  = $cachedQuote.FetchedAt
                AgeSeconds = [math]::Max(0, $age.TotalSeconds)
            }
        }
        else {
            $missingQuotes.Add($ticker)
        }
    }

    return [pscustomobject]@{
        Quotes  = $resolvedQuotes
        Stale   = $staleQuotes
        Missing = $missingQuotes.ToArray()
    }
}

function Get-YahooResponseStatusCode {
    param([Parameter(Mandatory = $true)][System.Management.Automation.ErrorRecord]$ErrorRecord)
    $response = $ErrorRecord.Exception.Response
    if ($null -eq $response) { return $null }
    $statusCode = $response.PSObject.Properties["StatusCode"]
    if ($null -eq $statusCode) { return $null }
    return [int]$statusCode.Value
}

function Get-YahooRequestFailureSummary {
    param([Parameter(Mandatory = $true)][System.Management.Automation.ErrorRecord]$ErrorRecord)
    $statusCode = Get-YahooResponseStatusCode -ErrorRecord $ErrorRecord
    if ($statusCode -eq 429) { return "HTTP 429 rate limit" }
    if ($statusCode -eq 401 -or $statusCode -eq 403) { return "HTTP $statusCode authorization/consent failure" }
    if ($null -ne $statusCode) { return "HTTP $statusCode" }
    return $ErrorRecord.Exception.Message
}

function Get-CurrencySpecification {
    param([string]$Currency)
    if ($Currency -ceq "GBp") { return [pscustomobject]@{ Code = "GBP"; Scale = 0.01 } }
    if ($Currency -cnotmatch '^[A-Z]{3}$') { throw "Unsupported quote currency '$Currency'." }
    return [pscustomobject]@{ Code = $Currency; Scale = 1.0 }
}

function Get-YahooEuroExchangeRate {
    param([string]$Currency, [long]$StartUnix, [long]$NowUnix, $WebSession)

    $spec = Get-CurrencySpecification $Currency
    if ($spec.Code -eq "EUR") {
        return [pscustomobject]@{ Current = $spec.Scale; Previous = $spec.Scale; Timestamps = [long[]]@(); Rates = [double[]]@(); Scale = $spec.Scale }
    }
    $symbol = "$($spec.Code)EUR=X"
    $encoded = [uri]::EscapeDataString($symbol)
    $url = "https://query2.finance.yahoo.com/v8/finance/chart/${encoded}?period1=$StartUnix&period2=$NowUnix&interval=1d"
    $response = Invoke-YahooRequestWithRetry -CacheUrl $url -Request {
        Invoke-RestMethod -Uri $url -WebSession $WebSession -Method Get -TimeoutSec 10 -ErrorAction Stop
    }
    $result = $response.chart.result[0]
    if ($null -eq $result -or $null -eq $result.meta.regularMarketPrice) {
        throw "Missing current or previous EUR exchange rate for $Currency."
    }
    $current = [double]$result.meta.regularMarketPrice
    $previousRate = $result.meta.previousClose
    if ($null -eq $previousRate) {
        $dayUrl = "https://query2.finance.yahoo.com/v8/finance/chart/${encoded}?range=1d&interval=2m"
        $dayResponse = Invoke-YahooRequestWithRetry -CacheUrl $dayUrl -Request {
            Invoke-RestMethod -Uri $dayUrl -WebSession $WebSession -Method Get -TimeoutSec 10 -ErrorAction Stop
        }
        $previousRate = $dayResponse.chart.result[0].meta.chartPreviousClose
    }
    if ($null -eq $previousRate) { throw "Missing previous EUR exchange rate for $Currency." }
    $previous = [double]$previousRate
    if ($current -le 0 -or $previous -le 0 -or [double]::IsNaN($current) -or [double]::IsNaN($previous) -or
        [double]::IsInfinity($current) -or [double]::IsInfinity($previous)) {
        throw "Invalid EUR exchange rate for $Currency."
    }
    $times = [System.Collections.Generic.List[long]]::new()
    $rates = [System.Collections.Generic.List[double]]::new()
    $closes = $result.indicators.quote[0].close
    for ($i = 0; $i -lt @($result.timestamp).Count; $i++) {
        $rate = $closes[$i]
        if ($null -eq $rate -or $rate -isnot [ValueType]) { continue }
        $rate = [double]$rate
        if ($rate -le 0 -or [double]::IsNaN($rate) -or [double]::IsInfinity($rate)) { continue }
        $times.Add([long]$result.timestamp[$i])
        $rates.Add($rate * $spec.Scale)
    }
    if ($times.Count -eq 0) { throw "No historical EUR exchange rates for $Currency." }
    return [pscustomobject]@{
        Current = $current * $spec.Scale
        Previous = $previous * $spec.Scale
        Timestamps = $times.ToArray()
        Rates = $rates.ToArray()
        Scale = $spec.Scale
    }
}

function Convert-HistoryToEuro {
    param([long[]]$Timestamps, [double[]]$Prices, $ExchangeRate)
    if ($Timestamps.Count -ne $Prices.Count) { throw "Historical price and timestamp counts differ." }
    $converted = [double[]]::new($Prices.Count)
    for ($i = 0; $i -lt $Prices.Count; $i++) {
        $rate = if ($ExchangeRate.Timestamps.Count -eq 0) {
            $ExchangeRate.Scale
        } else {
            $index = Find-LastTimestampIndex -Timestamps $ExchangeRate.Timestamps -Target $Timestamps[$i]
            if ($index -ge 0) { $ExchangeRate.Rates[$index] } else { [double]::NaN }
        }
        $converted[$i] = $Prices[$i] * $rate
    }
    return , $converted
}

function Invoke-YahooRequestWithRetry {
    param(
        [Parameter(Mandatory = $true)][scriptblock]$Request,
        [string]$CacheUrl,
        [ValidateRange(1, 5)][int]$MaxAttempts = 3
    )

    $cached = Get-CachedYahooResponse -Url $CacheUrl
    if ($null -ne $cached) { return $cached.Data }
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            $response = & $Request
            if ($CacheUrl -and (Test-YahooCacheResponse -Url $CacheUrl -Response $response)) {
                $key = Get-YahooCacheKey $CacheUrl
                $script:yahooResponseCache[$key] = [pscustomobject]@{ Key = $key; FetchedAt = Get-Date; Data = $response }
            }
            return $response
        }
        catch {
            $statusCode = Get-YahooResponseStatusCode -ErrorRecord $_
            $isTransient = $null -eq $statusCode -or $statusCode -eq 408 -or $statusCode -eq 429 -or $statusCode -ge 500
            if (-not $isTransient -or $attempt -eq $MaxAttempts) { throw }

            $delaySeconds = [int][math]::Min(8, [math]::Pow(2, $attempt - 1))
            if ($statusCode -eq 429) {
                $response = $_.Exception.Response
                $headers = if ($null -ne $response) { $response.PSObject.Properties["Headers"] } else { $null }
                $retryAfter = if ($null -ne $headers -and $null -ne $headers.Value) { $headers.Value["Retry-After"] } else { $null }
                $retryAfterSeconds = 0
                if ([int]::TryParse([string]$retryAfter, [ref]$retryAfterSeconds)) {
                    $delaySeconds = [int][math]::Min(8, [math]::Max(1, $retryAfterSeconds))
                }
                else {
                    $retryAfterDate = [datetime]::MinValue
                    if ([datetime]::TryParse([string]$retryAfter, [ref]$retryAfterDate)) {
                        $delaySeconds = [int][math]::Min(8, [math]::Max(1, [math]::Ceiling(($retryAfterDate - (Get-Date)).TotalSeconds)))
                    }
                }
            }
            Start-Sleep -Seconds $delaySeconds
        }
    }
}

function Get-SegmentLayout {
    param(
        [string[]]$Segments,
        [int]$ConsoleWidth = [int]::MaxValue,
        [string]$Separator = "  ",
        [string]$ContinuationIndent = "  ",
        [bool[]]$BreaksBefore = $null
    )

    $lines = [System.Collections.Generic.List[string]]::new()
    $breaks = if ($null -ne $BreaksBefore) { [bool[]]$BreaksBefore.Clone() } else { New-Object bool[] ($Segments.Count) }
    $currentLine = $null
    $currentLength = 0
    $separatorLength = Get-VisibleLength $Separator
    $indentLength = Get-VisibleLength $ContinuationIndent

    for ($i = 0; $i -lt $Segments.Count; $i++) {
        $segment = $Segments[$i]
        if ([string]::IsNullOrEmpty($segment)) { continue }
        $segmentLength = Get-VisibleLength $segment

        if ($null -eq $currentLine) {
            $currentLine = $segment
            $currentLength = $segmentLength
            continue
        }

        $wrapBefore = if ($null -ne $BreaksBefore) {
            $i -lt $breaks.Count -and $breaks[$i]
        }
        else {
            ($currentLength + $separatorLength + $segmentLength) -gt $ConsoleWidth
        }

        if ($wrapBefore) {
            if ($null -eq $BreaksBefore) { $breaks[$i] = $true }
            $lines.Add($currentLine)
            $currentLine = $ContinuationIndent + $segment
            $currentLength = $indentLength + $segmentLength
        }
        else {
            $currentLine += $Separator + $segment
            $currentLength += $separatorLength + $segmentLength
        }
    }

    if ($null -ne $currentLine) { $lines.Add($currentLine) }
    return [pscustomobject]@{
        Lines        = $lines.ToArray()
        BreaksBefore = $breaks
    }
}

function Get-WrappedSegmentLines {
    param(
        [string[]]$Segments,
        [int]$ConsoleWidth,
        [string]$Separator = "  ",
        [string]$ContinuationIndent = "  "
    )
    $layout = Get-SegmentLayout -Segments $Segments -ConsoleWidth $ConsoleWidth -Separator $Separator -ContinuationIndent $ContinuationIndent
    return , $layout.Lines
}

function Get-SegmentBreaksBefore {
    param(
        [string[]]$Segments,
        [int]$ConsoleWidth,
        [string]$Separator = "  ",
        [string]$ContinuationIndent = "  "
    )
    $layout = Get-SegmentLayout -Segments $Segments -ConsoleWidth $ConsoleWidth -Separator $Separator -ContinuationIndent $ContinuationIndent
    return , $layout.BreaksBefore
}

function Get-LinesFromBreaks {
    param(
        [string[]]$Segments,
        [bool[]]$BreaksBefore,
        [string]$Separator = "  ",
        [string]$ContinuationIndent = "  "
    )
    $layout = Get-SegmentLayout -Segments $Segments -BreaksBefore $BreaksBefore -Separator $Separator -ContinuationIndent $ContinuationIndent
    return , $layout.Lines
}

function Test-ItalianNumber {
    param([string]$Text)
    return $Text.Trim() -match '^[+-]?(?:(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?|,\d+)$'
}

function ConvertTo-ItalianDouble {
    param([AllowNull()][string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) { return 0.0 }
    $clean = $Text.Trim().Replace(".", "").Replace(",", ".")
    $value = 0.0
    if (-not (Test-ItalianNumber $Text) -or -not [double]::TryParse(
            $clean,
            [System.Globalization.NumberStyles]::Any,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [ref]$value
        ) -or [double]::IsNaN($value) -or [double]::IsInfinity($value)) {
        throw "Invalid Italian-formatted number: '$Text'."
    }
    return $value
}

function ConvertTo-ItalianDecimal {
    param([AllowNull()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return [decimal]0 }
    $clean = $Text.Trim().Replace(".", "").Replace(",", ".")
    $value = [decimal]0
    if (-not (Test-ItalianNumber $Text) -or -not [decimal]::TryParse($clean, [System.Globalization.NumberStyles]::Number, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$value)) {
        throw "Invalid Italian-formatted decimal: '$Text'."
    }
    return $value
}

function ConvertFrom-DirectaCsvLines {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$Lines,
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [switch]$NormalizeDateSeparators
    )

    $headerIndex = -1
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        if ($Lines[$i].TrimStart([char]0xFEFF) -match '^Data operazione;') {
            $headerIndex = $i
            break
        }
    }
    if ($headerIndex -lt 0) {
        throw "Header 'Data operazione' not found in CSV: $Path"
    }

    $dataLines = @()
    $lineNumbers = [System.Collections.Generic.List[int]]::new()
    for ($i = $headerIndex + 1; $i -lt $Lines.Count; $i++) {
        if ($Lines[$i].Trim().Length -eq 0) { continue }
        $dataLines += $Lines[$i]
        $lineNumbers.Add($i + 1)
    }
    if ($dataLines.Count -eq 0) { return , @() }

    $transactions = @($dataLines | ConvertFrom-Csv -Delimiter ";" -Header $script:DirectaCsvHeaderFields)
    $row = -1
    foreach ($transaction in $transactions) {
        $row++
        try {
            if ($NormalizeDateSeparators) {
                $transaction.DataOperazione = $transaction.DataOperazione -replace '/', '-'
                $transaction.DataValuta = $transaction.DataValuta -replace '/', '-'
            }
            $date = [datetime]::MinValue
            if (-not [datetime]::TryParseExact($transaction.DataOperazione, "dd-MM-yyyy", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$date)) {
                throw "Invalid operation date '$($transaction.DataOperazione)' (expected dd-MM-yyyy)."
            }
            if ([string]::IsNullOrWhiteSpace($transaction.TipoOperazione)) {
                throw "Missing operation type on $($transaction.DataOperazione)."
            }
            switch -Wildcard ($transaction.TipoOperazione) {
                { $_ -in "Acquisto", "Vendita" } {
                    if ([string]::IsNullOrWhiteSpace($transaction.Ticker) -or [string]::IsNullOrWhiteSpace($transaction.Quantita)) {
                        throw "Trade on $($transaction.DataOperazione) requires a ticker and quantity."
                    }
                    if ((ConvertTo-ItalianDouble $transaction.Quantita) -le 0) { throw "Invalid trade quantity on $($transaction.DataOperazione)." }
                }
                { $_ -in "Acquisto", "Vendita", "Commissioni", "Rit. etf", "Conferimento con bonifico", "Prelievo bonifico" -or $_ -like "Bollo portafoglio titoli*" } {
                    if ([string]::IsNullOrWhiteSpace($transaction.ImportoEuro)) { throw "Missing EUR amount on $($transaction.DataOperazione)." }
                    $amount = ConvertTo-ItalianDouble $transaction.ImportoEuro
                    if ([double]::IsNaN($amount) -or [double]::IsInfinity($amount)) { throw "Invalid EUR amount on $($transaction.DataOperazione)." }
                }
            }
        }
        catch {
            throw "Line $($lineNumbers[$row]) of '$Path': $($_.Exception.Message)`nRow content: $($dataLines[$row])"
        }
    }
    return , $transactions
}

function Resolve-DirectaCsvPath {
    param(
        [string]$ConfiguredPath,
        [Parameter(Mandatory = $true)]
        [string]$SearchDirectory,
        [string]$AdditionalTransactionsPath
    )

    if (-not [string]::IsNullOrWhiteSpace($ConfiguredPath)) { return $ConfiguredPath }
    $defaultExtraPath = [System.IO.Path]::GetFullPath((Join-Path $SearchDirectory "movimentiAggiuntivi.csv"))
    $excludedPath = if (-not [string]::IsNullOrWhiteSpace($AdditionalTransactionsPath)) {
        [System.IO.Path]::GetFullPath($AdditionalTransactionsPath)
    } else {
        $defaultExtraPath
    }
    $latestCsv = Get-ChildItem -Path $SearchDirectory -Filter "Movimenti*.csv" -File -ErrorAction Stop |
    Where-Object {
        -not [string]::Equals($_.FullName, $excludedPath, [System.StringComparison]::OrdinalIgnoreCase) -and
        -not [string]::Equals($_.FullName, $defaultExtraPath, [System.StringComparison]::OrdinalIgnoreCase)
    } |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1
    if ($null -eq $latestCsv) {
        throw "No 'Movimenti*.csv' file found in '$SearchDirectory' and no configured CSV path was provided."
    }
    return $latestCsv.FullName
}

function Get-YahooTicker {
    param([string]$Ticker, [string]$Suffix)
    if ($Ticker -match '(\.[A-Za-z0-9]+|-[A-Za-z]{3})$' -or [string]::IsNullOrEmpty($Suffix)) { return $Ticker }
    return "$Ticker$Suffix"
}

function Get-PortfolioPositions {
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Transactions)

    $datedTrades = [System.Collections.Generic.List[object]]::new()
    $index = 0
    foreach ($transaction in $Transactions) {
        if ($transaction.TipoOperazione -ne "Acquisto" -and $transaction.TipoOperazione -ne "Vendita") { continue }
        $date = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($transaction.DataOperazione, "dd-MM-yyyy", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$date)) {
            throw "Invalid trade date '$($transaction.DataOperazione)' for '$($transaction.Ticker)'."
        }
        if ([string]::IsNullOrWhiteSpace($transaction.Ticker)) { throw "Trade on $($transaction.DataOperazione) has no ticker." }
        $quantity = ConvertTo-ItalianDecimal $transaction.Quantita
        if ($quantity -le 0) { throw "Trade for '$($transaction.Ticker)' on $($transaction.DataOperazione) has an invalid quantity." }
        $amount = [math]::Abs((ConvertTo-ItalianDouble $transaction.ImportoEuro))
        $datedTrades.Add([pscustomobject]@{ Transaction = $transaction; Date = $date; Index = $index; Quantity = $quantity; Amount = $amount })
        $index++
    }

    $positions = @{}
    foreach ($trade in ($datedTrades | Sort-Object Date, Index)) {
        $ticker = $trade.Transaction.Ticker
        if (-not $positions.ContainsKey($ticker)) {
            $positions[$ticker] = @{ BoughtQty = [decimal]0; SoldQty = [decimal]0; Qty = [decimal]0; Cost = 0.0; RealizedGain = 0.0 }
        }
        $position = $positions[$ticker]
        if ($trade.Transaction.TipoOperazione -eq "Acquisto") {
            $position.BoughtQty += $trade.Quantity
            $position.Qty += $trade.Quantity
            $position.Cost += $trade.Amount
        }
        else {
            if ($trade.Quantity -gt $position.Qty) {
                throw "Sale of '$ticker' on $($trade.Transaction.DataOperazione) exceeds the reconstructed quantity; check transaction history and same-day order."
            }
            $soldCost = $position.Cost * ([double]$trade.Quantity / [double]$position.Qty)
            $position.RealizedGain += $trade.Amount - $soldCost
            $position.SoldQty += $trade.Quantity
            $position.Qty -= $trade.Quantity
            $position.Cost -= $soldCost
            if ($position.Qty -eq 0) { $position.Cost = 0.0 }
        }
    }
    return $positions
}

function Get-TransactionSummary {
    param([Parameter(Mandatory = $true)][object[]]$Transactions)

    $summary = [ordered]@{
        BuyCount         = 0
        SellCount        = 0
        Commissions      = 0.0
        StampDuty        = 0.0
        WithholdingTaxes = 0.0
        Deposited        = 0.0
        Withdrawn        = 0.0
    }
    foreach ($transaction in $Transactions) {
        switch -Wildcard ($transaction.TipoOperazione) {
            "Acquisto" { $summary.BuyCount++ }
            "Vendita" { $summary.SellCount++ }
            "Commissioni" { $summary.Commissions += ConvertTo-ItalianDouble $transaction.ImportoEuro }
            "Bollo portafoglio titoli*" { $summary.StampDuty += ConvertTo-ItalianDouble $transaction.ImportoEuro }
            "Rit. etf" { $summary.WithholdingTaxes += ConvertTo-ItalianDouble $transaction.ImportoEuro }
            "Conferimento con bonifico" { $summary.Deposited += ConvertTo-ItalianDouble $transaction.ImportoEuro }
            "Prelievo bonifico" { $summary.Withdrawn += ConvertTo-ItalianDouble $transaction.ImportoEuro }
        }
    }
    return [pscustomobject]$summary
}

function Get-CostRatio {
    param(
        [double]$TotalGainAllTime,
        [double]$TotalRealizedGain,
        [double]$TotalExpenses,
        [double]$TotalDeposited,
        [double]$TotalCost
    )

    if ($TotalDeposited -ne 0) {
        if ($TotalGainAllTime -le 0 -or $TotalRealizedGain -le 0) { return $null }
        return ($TotalExpenses / $TotalRealizedGain) * 100
    }
    if ($TotalCost -ne 0) { return ($TotalExpenses / $TotalCost) * 100 }
    return $null
}

function ConvertTo-PortfolioSideFlows {
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$InvestorFlows)

    $byDate = @{}
    foreach ($flow in $InvestorFlows) {
        $date = $flow.Date.Date
        $key = $date.ToString("yyyyMMdd", [System.Globalization.CultureInfo]::InvariantCulture)
        if (-not $byDate.ContainsKey($key)) {
            $byDate[$key] = [pscustomobject]@{ Date = $date; Amount = 0.0 }
        }
        $portfolioAmount = if ($flow.Type -eq "Cost") { $flow.Amount } else { - $flow.Amount }
        $byDate[$key].Amount += $portfolioAmount
    }
    return , @($byDate.Values | Sort-Object Date)
}

function Add-PortfolioLogEntry {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$Stats,
        [Parameter(Mandatory = $true)]
        [string]$Timestamp
    )

    $expectedHeader = @("Timestamp", "LogLevel") + @($Stats.Keys)
    if (-not (Test-Path -LiteralPath $Path)) {
        Set-Content -LiteralPath $Path -Value ($expectedHeader -join "`t") -Encoding UTF8 -ErrorAction Stop
    }
    else {
        $existingLines = @(Get-Content -LiteralPath $Path -Encoding UTF8 -ErrorAction Stop)
        if ($existingLines.Count -eq 0) {
            Set-Content -LiteralPath $Path -Value ($expectedHeader -join "`t") -Encoding UTF8 -ErrorAction Stop
        }
        else {
            $existingHeader = $existingLines[0].Split([char]9)
            if (($existingHeader -join "`t") -ne ($expectedHeader -join "`t")) {
                if ($existingHeader.Count -gt $expectedHeader.Count) {
                    throw "Portfolio log schema has more columns than the current writer supports."
                }
                for ($columnIndex = 0; $columnIndex -lt $existingHeader.Count; $columnIndex++) {
                    if ($existingHeader[$columnIndex] -ne $expectedHeader[$columnIndex]) {
                        throw "Portfolio log schema mismatch at column $($columnIndex + 1): expected '$($expectedHeader[$columnIndex])', found '$($existingHeader[$columnIndex])'."
                    }
                }

                $updatedLines = [System.Collections.Generic.List[string]]::new()
                $updatedLines.Add(($expectedHeader -join "`t"))
                for ($lineIndex = 1; $lineIndex -lt $existingLines.Count; $lineIndex++) {
                    $fields = [System.Collections.Generic.List[string]]::new()
                    $fields.AddRange([string[]]$existingLines[$lineIndex].Split([char]9))
                    if ($fields.Count -gt $expectedHeader.Count) {
                        throw "Portfolio log row $($lineIndex + 1) has more fields than the current header."
                    }
                    while ($fields.Count -lt $expectedHeader.Count) { $fields.Add("") }
                    $updatedLines.Add(($fields -join "`t"))
                }

                $directory = Split-Path -Parent $Path
                if ([string]::IsNullOrWhiteSpace($directory)) { $directory = (Get-Location).Path }
                $migrationPath = Join-Path $directory ([System.IO.Path]::GetRandomFileName())
                try {
                    Set-Content -LiteralPath $migrationPath -Value $updatedLines.ToArray() -Encoding UTF8 -ErrorAction Stop
                    Move-Item -LiteralPath $migrationPath -Destination $Path -Force -ErrorAction Stop
                }
                finally {
                    if (Test-Path -LiteralPath $migrationPath) {
                        Remove-Item -LiteralPath $migrationPath -Force -ErrorAction SilentlyContinue
                    }
                }
            }
        }
    }
    $line = (@($Timestamp, "INFO") + @($Stats.Values)) -join "`t"
    Add-Content -LiteralPath $Path -Value $line -Encoding UTF8 -ErrorAction Stop
}

function Find-LastTimestampIndex {
    param([long[]]$Timestamps, [long]$Target)
    $low = 0
    $high = $Timestamps.Count - 1
    $result = -1
    while ($low -le $high) {
        $mid = $low + [int][math]::Floor(($high - $low) / 2)
        if ($Timestamps[$mid] -le $Target) { $result = $mid; $low = $mid + 1 }
        else { $high = $mid - 1 }
    }
    return $result
}

function Find-NearestSortedIndex {
    param(
        [Parameter(Mandatory = $true)]
        [long[]]$Timestamps,
        [Parameter(Mandatory = $true)]
        [double]$Target
    )

    if ($Timestamps.Count -eq 0) { return -1 }

    $low = 0
    $high = $Timestamps.Count - 1
    while ($low -le $high) {
        $mid = $low + [int][math]::Floor(($high - $low) / 2)
        if ($Timestamps[$mid] -eq $Target) { return $mid }
        if ($Timestamps[$mid] -lt $Target) {
            $low = $mid + 1
        }
        else {
            $high = $mid - 1
        }
    }

    if ($high -lt 0) { return 0 }
    if ($low -ge $Timestamps.Count) { return $Timestamps.Count - 1 }
    $beforeDiff = [math]::Abs([double]$Timestamps[$high] - $Target)
    $afterDiff = [math]::Abs([double]$Timestamps[$low] - $Target)
    if ($beforeDiff -le $afterDiff) { return $high }
    return $low
}

function Find-LastCheckpointIndex {
    param(
        [Parameter(Mandatory = $true)]
        [object[]]$Checkpoints,
        [Parameter(Mandatory = $true)]
        [long]$Target
    )

    $low = 0
    $high = $Checkpoints.Count - 1
    $result = -1
    while ($low -le $high) {
        $mid = $low + [int][math]::Floor(($high - $low) / 2)
        if ([long]$Checkpoints[$mid].DateUnix -le $Target) {
            $result = $mid
            $low = $mid + 1
        }
        else {
            $high = $mid - 1
        }
    }
    return $result
}

function Get-AlignedHistoricalPrices {
    param(
        [Parameter(Mandatory = $true)]
        [long[]]$TargetTimestamps,
        [Parameter(Mandatory = $true)]
        [long[]]$SourceTimestamps,
        [Parameter(Mandatory = $true)]
        [double[]]$SourcePrices,
        [double]$FallbackPrice = 0.0
    )

    $aligned = [double[]]::new($TargetTimestamps.Count)
    $sourceCount = [math]::Min($SourceTimestamps.Count, $SourcePrices.Count)
    $sourceIndex = 0
    $lastPrice = $FallbackPrice

    for ($targetIndex = 0; $targetIndex -lt $TargetTimestamps.Count; $targetIndex++) {
        while ($sourceIndex -lt $sourceCount -and $SourceTimestamps[$sourceIndex] -le $TargetTimestamps[$targetIndex]) {
            $lastPrice = $SourcePrices[$sourceIndex]
            $sourceIndex++
        }
        $aligned[$targetIndex] = $lastPrice
    }
    return , $aligned
}

function New-IndependentWebRequestSession {
    param(
        [Parameter(Mandatory = $true)]
        [Microsoft.PowerShell.Commands.WebRequestSession]$SourceSession,
        [Parameter(Mandatory = $true)]
        [uri]$CookieUri
    )

    $session = New-Object Microsoft.PowerShell.Commands.WebRequestSession
    $userAgent = $SourceSession.Headers["User-Agent"]
    if ($userAgent) { $session.Headers.Add("User-Agent", $userAgent) }
    foreach ($cookie in $SourceSession.Cookies.GetCookies($CookieUri)) {
        $session.Cookies.Add($CookieUri, $cookie)
    }
    return $session
}

function Start-RunspaceScript {
    param(
        [Parameter(Mandatory = $true)]
        [System.Management.Automation.Runspaces.RunspacePool]$RunspacePool,
        [Parameter(Mandatory = $true)]
        [scriptblock]$ScriptBlock,
        [Parameter(Mandatory = $true)]
        [hashtable]$Parameters
    )

    $pipeline = [powershell]::Create()
    try {
        $pipeline.RunspacePool = $RunspacePool
        [void]$pipeline.AddScript($ScriptBlock).AddParameters($Parameters)
        $handle = $pipeline.BeginInvoke()
        return [pscustomobject]@{ Pipe = $pipeline; Handle = $handle }
    }
    catch {
        $pipeline.Dispose()
        throw
    }
}

function Get-XirrRobust {
    param([Parameter(Mandatory = $true)][object[]]$Cashflows)

    if ($Cashflows.Count -lt 2) { return $null }
    $sorted = @($Cashflows | Sort-Object Date)
    $hasPositive = @($sorted | Where-Object { $_.Amount -gt 0 }).Count -gt 0
    $hasNegative = @($sorted | Where-Object { $_.Amount -lt 0 }).Count -gt 0
    if (-not $hasPositive -or -not $hasNegative) { return $null }

    $baseDate = $sorted[0].Date
    $amountScale = [math]::Max(1.0, ($sorted | ForEach-Object { [math]::Abs([double]$_.Amount) } | Measure-Object -Sum).Sum)
    $npvTolerance = $amountScale * 1e-10

    function Get-XirrNpv([double]$Rate) {
        if ($Rate -le -1.0) { return [double]::NaN }
        $sum = 0.0
        foreach ($cashflow in $sorted) {
            $days = ($cashflow.Date - $baseDate).TotalDays
            $sum += $cashflow.Amount / [math]::Pow((1.0 + $Rate), ($days / 365.0))
        }
        return $sum
    }

    $guesses = @(-0.99, -0.5, -0.1, 0.0, 0.01, 0.05, 0.1, 0.15, 0.2, 0.3, 0.5, 1.0, 2.0, 5.0)
    foreach ($guess in $guesses) {
        $rate = [double]$guess
        for ($iteration = 0; $iteration -lt 200; $iteration++) {
            $npv = Get-XirrNpv $rate
            if ([double]::IsNaN($npv) -or [double]::IsInfinity($npv)) { break }
            $epsilon = 0.00001
            $npvEpsilon = Get-XirrNpv ($rate + $epsilon)
            $derivative = ($npvEpsilon - $npv) / $epsilon
            if ([double]::IsNaN($derivative) -or [math]::Abs($derivative) -lt 1e-12) { break }

            $newRate = $rate - $npv / $derivative
            if ([double]::IsNaN($newRate) -or [double]::IsInfinity($newRate) -or $newRate -le -0.999 -or $newRate -ge 100) { break }
            if ([math]::Abs($newRate - $rate) -lt 1e-10) {
                if ([math]::Abs((Get-XirrNpv $newRate)) -le $npvTolerance) { return $newRate }
                break
            }
            $rate = $newRate
        }
    }

    $low = -0.99
    $high = 10.0
    $npvLow = Get-XirrNpv $low
    $npvHigh = Get-XirrNpv $high
    if ([double]::IsNaN($npvLow) -or [double]::IsNaN($npvHigh) -or $npvLow * $npvHigh -ge 0) { return $null }

    for ($iteration = 0; $iteration -lt 100; $iteration++) {
        $mid = ($low + $high) / 2.0
        $npvMid = Get-XirrNpv $mid
        if ([double]::IsNaN($npvMid) -or [double]::IsInfinity($npvMid)) { return $null }
        if ([math]::Abs($npvMid) -le $npvTolerance) { return $mid }

        if ($npvLow * $npvMid -lt 0) {
            $high = $mid
            $npvHigh = $npvMid
        }
        else {
            $low = $mid
            $npvLow = $npvMid
        }
    }
    return $null
}

function Get-QtyHistory {
    param([object[]]$Transactions)

    $parsed = [System.Collections.Generic.List[PSCustomObject]]::new()
    $transactionIndex = 0
    foreach ($transaction in $Transactions) {
        if ($transaction.TipoOperazione -ne "Acquisto" -and $transaction.TipoOperazione -ne "Vendita") { continue }
        if ([string]::IsNullOrWhiteSpace($transaction.Ticker)) { continue }
        $date = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($transaction.DataOperazione, "dd-MM-yyyy", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$date)) { continue }
        $quantity = ConvertTo-ItalianDecimal $transaction.Quantita
        $delta = if ($transaction.TipoOperazione -eq "Acquisto") { $quantity } else { - $quantity }
        $parsed.Add([pscustomobject]@{ Ticker = $transaction.Ticker; Date = $date; Delta = $delta; Index = $transactionIndex })
        $transactionIndex++
    }

    $history = @{}
    $running = @{}
    foreach ($transaction in ($parsed | Sort-Object Date, Index)) {
        if (-not $running.ContainsKey($transaction.Ticker)) { $running[$transaction.Ticker] = [decimal]0 }
        $running[$transaction.Ticker] += $transaction.Delta
        if (-not $history.ContainsKey($transaction.Ticker)) {
            $history[$transaction.Ticker] = [System.Collections.Generic.List[PSCustomObject]]::new()
        }
        $timestamp = (New-Object DateTimeOffset ($transaction.Date)).ToUnixTimeSeconds()
        $history[$transaction.Ticker].Add([pscustomobject]@{ DateUnix = $timestamp; Qty = $running[$transaction.Ticker] })
    }
    return $history
}

function Get-CashHistory {
    param([object[]]$Transactions)

    $history = [System.Collections.Generic.List[PSCustomObject]]::new()
    $index = 0
    foreach ($transaction in $Transactions) {
        $date = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($transaction.DataOperazione, "dd-MM-yyyy", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$date)) { continue }
        $amount = ConvertTo-ItalianDouble $transaction.ImportoEuro
        switch -Wildcard ($transaction.TipoOperazione) {
            "Conferimento con bonifico" { $delta = [math]::Abs($amount); $type = "External" }
            "Prelievo bonifico" { $delta = - [math]::Abs($amount); $type = "External" }
            "Commissioni" { $delta = - [math]::Abs($amount); $type = "Cost" }
            "Bollo portafoglio titoli*" { $delta = - [math]::Abs($amount); $type = "Cost" }
            "Rit. etf" { $delta = - [math]::Abs($amount); $type = "Cost" }
            "Acquisto" { $delta = - [math]::Abs($amount); $type = "Internal" }
            "Vendita" { $delta = [math]::Abs($amount); $type = "Internal" }
            default { continue }
        }
        $timestamp = (New-Object DateTimeOffset ($date)).ToUnixTimeSeconds()
        $history.Add([pscustomobject]@{ DateUnix = $timestamp; Delta = $delta; Type = $type; Index = $index })
        $index++
    }

    $sorted = @($history | Sort-Object DateUnix, Index)
    if ($sorted.Count -gt 0) {
        $firstTimestamp = $sorted[0].DateUnix
        $sameDayPoints = @($sorted | Where-Object { $_.DateUnix -eq $firstTimestamp })
        $hasExternalOnFirstDate = @($sameDayPoints | Where-Object { $_.Type -eq "External" })
        if ($hasExternalOnFirstDate.Count -eq 0) {
            $netFirstDayDelta = ($sameDayPoints | Measure-Object -Property Delta -Sum).Sum
            if ($netFirstDayDelta -lt 0) {
                $sorted = @([pscustomobject]@{ DateUnix = $firstTimestamp; Delta = - $netFirstDayDelta; Type = "External"; Index = -1; Inferred = $true }) + $sorted
            }
        }
    }

    $runningBalance = 0.0
    foreach ($point in $sorted) {
        $runningBalance += $point.Delta
        $point | Add-Member -MemberType NoteProperty -Name Balance -Value $runningBalance -Force
    }
    return , [System.Collections.Generic.List[PSCustomObject]]$sorted
}

function Get-CashBalanceAtUnix {
    param($TargetUnix, $CashHistory)
    if (-not $CashHistory -or $CashHistory.Count -eq 0) { return 0.0 }
    $index = Find-LastCheckpointIndex -Checkpoints $CashHistory -Target $TargetUnix
    if ($index -lt 0) { return 0.0 }
    return $CashHistory[$index].Balance
}

function Get-QtyAtUnix {
    param($TickerHistory, $TargetUnix)
    if (-not $TickerHistory -or $TickerHistory.Count -eq 0) { return 0.0 }
    $index = Find-LastCheckpointIndex -Checkpoints $TickerHistory -Target $TargetUnix
    if ($index -lt 0) { return 0.0 }
    return $TickerHistory[$index].Qty
}

function Get-HistoricalPortfolioValue {
    param($TargetUnix, $QtyHistory, $PriceSeriesByTicker, $TickerSuffix, $CashHistory)

    $total = 0.0
    foreach ($rawTicker in $QtyHistory.Keys) {
        $quantity = Get-QtyAtUnix $QtyHistory[$rawTicker] $TargetUnix
        if ($quantity -le 0) { continue }
        $fullTicker = Get-YahooTicker -Ticker $rawTicker -Suffix $TickerSuffix
        if (-not $PriceSeriesByTicker.ContainsKey($fullTicker)) { return $null }
        $series = $PriceSeriesByTicker[$fullTicker]
        $index = Find-LastTimestampIndex -Timestamps $series.Timestamps -Target $TargetUnix
        if ($index -lt 0 -or $index -ge $series.Closes.Count) { return $null }
        $price = [double]$series.Closes[$index]
        if ([double]::IsNaN($price) -or [double]::IsInfinity($price) -or $price -le 0) { return $null }
        $total += $price * [double]$quantity
    }
    return ($total + (Get-CashBalanceAtUnix $TargetUnix $CashHistory))
}

function Get-PortfolioReturns {
    param($Cashflows, $QtyHistory, $PriceSeriesByTicker, $TickerSuffix, $WindowStartUnix, $EndValue, $EndDate, $CashHistory, [bool]$Available = $true, [bool]$TwrrAvailable = $true)

    $twrr = $null
    $mwrr = $null
    if ($Available) {
        $external = @($Cashflows | Where-Object { $_.Type -ne "Cost" })
        if ($TwrrAvailable) { $twrr = Get-TwrrRobust $external $QtyHistory $PriceSeriesByTicker $TickerSuffix $WindowStartUnix $EndValue $EndDate $CashHistory }
        $mwrrFlows = $external + @([pscustomobject]@{ Date = $EndDate; Amount = $EndValue })
        $mwrr = Get-XirrRobust $mwrrFlows
    }
    return [pscustomobject]@{ TWRR = $twrr; MWRR = $mwrr }
}

function Get-TwrrRobust {
    param($ExternalFlows, $QtyHistory, $PriceSeriesByTicker, $TickerSuffix, $WindowStartUnix, $EndValue, $EndDate, $CashHistory)

    if ($CashHistory -and $CashHistory.Count -gt 0 -and $CashHistory[0].DateUnix -gt $WindowStartUnix) {
        $WindowStartUnix = $CashHistory[0].DateUnix
    }
    $periodStartValue = Get-HistoricalPortfolioValue $WindowStartUnix $QtyHistory $PriceSeriesByTicker $TickerSuffix $CashHistory
    if ($null -eq $periodStartValue -or $periodStartValue -le 0) {
        $startText = [DateTimeOffset]::FromUnixTimeSeconds([int64]$WindowStartUnix).LocalDateTime.ToString('dd/MM/yyyy')
        $reason = if ($null -eq $periodStartValue) { "Historical prices are missing for the start date $startText." }
        else { "The reconstructed portfolio value on the start date $startText is zero or negative ($periodStartValue)." }
        Add-TwrrIssue $reason
        return $null
    }
    $periodStartDate = ([DateTimeOffset]::FromUnixTimeSeconds([int64]$WindowStartUnix)).LocalDateTime.Date
    $cumulativeFactor = 1.0
    $sortedFlows = ConvertTo-PortfolioSideFlows -InvestorFlows @($ExternalFlows | Where-Object { $_.Type -ne "Cost" })

    foreach ($flow in $sortedFlows) {
        $flowUnix = (New-Object DateTimeOffset ($flow.Date)).ToUnixTimeSeconds()
        if ($flowUnix -le $WindowStartUnix -or $flow.Date -gt $EndDate.Date) { continue }
        $valueAtFlow = if ($flow.Date -eq $EndDate.Date) { $EndValue } else {
            Get-HistoricalPortfolioValue $flowUnix $QtyHistory $PriceSeriesByTicker $TickerSuffix $CashHistory
        }
        if ($null -eq $valueAtFlow) {
            Add-TwrrIssue "Historical prices are missing on $($flow.Date.ToString('dd/MM/yyyy')), the date of a deposit or withdrawal."
            return $null
        }
        $valueBeforeFlow = $valueAtFlow - $flow.Amount
        $ratio = if ($periodStartValue -ne 0) { $valueBeforeFlow / $periodStartValue } else { [double]::NaN }
        $cumulativeFactor *= $ratio
        $periodStartValue = $valueAtFlow
        if ($periodStartValue -le 0) {
            Add-TwrrIssue "After the deposits/withdrawals of $($flow.Date.ToString('dd/MM/yyyy')) the portfolio is worth zero or less ($periodStartValue), so returns before and after that day cannot be linked."
            return $null
        }
    }

    if ($periodStartValue -le 0) {
        Add-TwrrIssue "The portfolio value after the last deposit/withdrawal is zero or negative ($periodStartValue)."
        return $null
    }
    $cumulativeFactor *= ($EndValue / $periodStartValue)
    if ($cumulativeFactor -le 0) {
        Add-TwrrIssue "The current total value compared with the previous one gives an impossible (zero or negative) return factor: $cumulativeFactor."
        return $null
    }
    $totalDays = ($EndDate - $periodStartDate).TotalDays
    if ($totalDays -le 0) { return ($cumulativeFactor - 1.0) }
    return ([math]::Pow($cumulativeFactor, 365.0 / $totalDays) - 1.0)
}

function Clear-DataIssues {
    $script:dataIssues = [ordered]@{}
}

# Issues are keyed so that redraws (e.g. on resize) replace an entry instead of duplicating it.
# The most severe entry decides the color of the on-screen hint and the icon in the window title.
function Add-DataIssue {
    param(
        [Parameter(Mandatory = $true)][string]$Key,
        [ValidateSet("Error", "Warning", "Note")][string]$Severity = "Warning",
        [Parameter(Mandatory = $true)][string]$Title,
        [Parameter(Mandatory = $true)][string]$Cause,
        [Parameter(Mandatory = $true)][string]$Effect,
        [Parameter(Mandatory = $true)][string]$Fix,
        [Parameter(Mandatory = $true)][string]$Example
    )

    if ($null -eq $script:dataIssues) { Clear-DataIssues }
    $script:dataIssues[$Key] = [pscustomobject]@{
        Severity = $Severity; Title = $Title; Cause = $Cause; Effect = $Effect; Fix = $Fix; Example = $Example
    }
}

function Get-DataIssues {
    if ($null -eq $script:dataIssues) { return }
    foreach ($severity in "Error", "Warning", "Note") {
        $script:dataIssues.Values | Where-Object { $_.Severity -eq $severity }
    }
}

function Get-HighestIssueSeverity {
    $first = @(Get-DataIssues) | Select-Object -First 1
    if ($null -ne $first) { return $first.Severity }
    return $null
}

function Get-SeverityStyle {
    param([string]$Severity)
    switch ($Severity) {
        "Error" { return [pscustomobject]@{ Color = [ConsoleColor]::Red; Ansi = 91; Icon = [string][char]0x274C; Hint = "Press H to read errors" } }
        "Warning" { return [pscustomobject]@{ Color = [ConsoleColor]::Yellow; Ansi = 93; Icon = [string][char]0x26A0; Hint = "Press H to read warnings" } }
        "Note" { return [pscustomobject]@{ Color = [ConsoleColor]::Cyan; Ansi = 96; Icon = [string][char]0x2139; Hint = "Press H to read notes" } }
    }
}

function Get-ReportHeader {
    param([string]$Title, [int]$Width, [string]$Severity, [string]$Countdown)

    $esc = [char]27
    $style = Get-SeverityStyle $Severity
    $hint = if ($style) { $style.Hint } else { "Press H to read help" }
    $color = if ($style) { $style.Ansi } else { 90 }
    $coloredHint = "${esc}[${color}m" + ($hint -replace ' H ', " ${esc}[97mH${esc}[${color}m ") + "${esc}[0m"
    $prefix = ""
    $status = if ($Countdown) { " ($Countdown)" } else { "" }
    if ($Title.Length + $status.Length + 1 + $hint.Length -lt $Width) {
        $prefix = "${esc}[97m${Title}${esc}[0m${esc}[90m${status}${esc}[0m "
    }
    elseif ($Title.Length + 1 + $hint.Length -lt $Width) {
        $prefix = "${esc}[97m${Title}${esc}[0m "
    }
    return "$prefix$coloredHint"
}

# Asset table cells: a non-zero value below 0.01 would show as "0,00" or as a long decimal
# (small crypto quantities) that breaks the column layout.
function Format-TableCell {
    param([double]$Value, [string]$Text)
    $absolute = [math]::Abs($Value)
    if ($absolute -gt 1e-9 -and $absolute -lt 0.01) { return "0,0~" }
    return $Text
}

# Self-contained on purpose: its source is also injected into the help window process.
function Write-IssueReport {
    param([object[]]$Issues, [int]$Width = 100)

    $textWidth = [math]::Max(40, [math]::Min($Width - 1, 100))
    function Write-Block([string]$Label, [string]$Text, [string]$Color) {
        Write-Host ""
        Write-Host "  $Label" -ForegroundColor White
        foreach ($line in ($Text -split "`r?`n")) {
            $current = ""
            foreach ($word in ($line -split ' ')) {
                if ($current.Length -gt 0 -and ($current.Length + 1 + $word.Length) -gt ($textWidth - 6)) {
                    Write-Host "      $current" -ForegroundColor $Color
                    $current = $word
                }
                elseif ($current.Length -gt 0) { $current += " $word" }
                else { $current = $word }
            }
            Write-Host "      $current" -ForegroundColor $Color
        }
    }

    $number = 0
    foreach ($issue in $Issues) {
        $number++
        $color = switch ($issue.Severity) { "Error" { "Red" } "Warning" { "Yellow" } default { "Cyan" } }
        Write-Host ""
        Write-Host ("=" * $textWidth) -ForegroundColor DarkGray
        Write-Host " [$number/$($Issues.Count)] $($issue.Severity.ToUpper()): $($issue.Title)" -ForegroundColor $color
        Write-Host ("=" * $textWidth) -ForegroundColor DarkGray
        Write-Block "CAUSE" $issue.Cause "Gray"
        Write-Block "EFFECT" $issue.Effect "Gray"
        Write-Block "HOW TO FIX" $issue.Fix "Green"
        # Examples are printed unwrapped so that CSV rows and settings can be copied as they are.
        Write-Host ""
        Write-Host "  EXAMPLE" -ForegroundColor White
        foreach ($line in ($issue.Example -split "`r?`n")) { Write-Host "      $line" -ForegroundColor Cyan }
    }
    Write-Host ""
}

# Opens the explanation of all current issues in a new console window.
# Returns $true when it had to use the current console instead, so the caller must redraw.
function Show-IssueHelp {
    param(
        [scriptblock]$Launcher = {
            param($FilePath, $Arguments)
            Start-Process -FilePath $FilePath -ArgumentList $Arguments -ErrorAction Stop
        }
    )

    $issues = @(Get-DataIssues)
    $keyText = "`n KEYS`n`n    " + ($script:keyHelp -join "`n    ") + "`n"

    if ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows) {
        $dataPath = Join-Path ([System.IO.Path]::GetTempPath()) ("pfpeek-help-" + [guid]::NewGuid().ToString("N") + ".json")
        try {
            ConvertTo-Json -InputObject $issues -Depth 3 | Set-Content -LiteralPath $dataPath -Encoding UTF8 -ErrorAction Stop
            $viewer = "function Write-IssueReport {`n$(${function:Write-IssueReport})`n}`n" +
                "`$dataPath = '$([System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($dataPath))'`n" +
                "`$keyText = '$([System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($keyText))'`n" + @'
$Host.UI.RawUI.WindowTitle = "pfpeek - help"
$issues = Get-Content -LiteralPath $dataPath -Raw -Encoding UTF8 | ConvertFrom-Json
Remove-Item -LiteralPath $dataPath -Force -ErrorAction SilentlyContinue
Write-IssueReport -Issues @($issues) -Width $Host.UI.RawUI.WindowSize.Width
Write-Host $keyText
Write-Host "Scroll up to read everything. Press Enter or Esc to close this window." -ForegroundColor White
try { [Console]::SetWindowPosition(0, 0) } catch { }
do { $key = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown").VirtualKeyCode } until ($key -in 13, 27)
'@
            $hostPath = (Get-Process -Id $PID).Path
            if ([System.IO.Path]::GetFileNameWithoutExtension($hostPath) -notin "powershell", "pwsh") { $hostPath = "powershell.exe" }
            $encoded = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($viewer))
            & $Launcher $hostPath @("-NoLogo", "-NoProfile", "-EncodedCommand", $encoded)
            return $false
        }
        catch {
            Remove-Item -LiteralPath $dataPath -Force -ErrorAction SilentlyContinue
        }
    }

    Clear-Host
    Write-IssueReport -Issues $issues -Width $Host.UI.RawUI.WindowSize.Width
    Write-Host $keyText
    Write-Host "Press any key to go back to the report." -ForegroundColor White
    $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    return $true
}

function Get-AppTitle {
    param(
        [double]$DayChange,
        [double]$DayChangePct,
        [bool]$ShowValues,
        [string]$Severity,
        [datetime]$Updated
    )

    # Round first so that a tiny move is shown as flat; adding 0.0 turns "-0,00" into "0,00".
    $pct = [math]::Round($DayChangePct, 2) + 0.0
    $dot = if ($pct -gt 0) { 0x1F7E2 } elseif ($pct -lt 0) { 0x1F534 } else { 0x26AA }
    $sign = if ($pct -gt 0) { "+" } else { "" }
    $title = "pfpeek $([char]::ConvertFromUtf32($dot)) $sign$(Format-NumberLocalized $pct 2)%"
    if ($ShowValues) {
        $change = [math]::Round($DayChange, 2) + 0.0
        $changeSign = if ($change -gt 0) { "+" } else { "" }
        $title += " ($changeSign$(Format-NumberLocalized $change 2) EUR)"
    }
    $title += " @ $($Updated.ToString('HH:mm'))"
    if ($Severity) { $title += " $((Get-SeverityStyle $Severity).Icon)" }
    return $title
}

function Set-AppTitle {
    param([string]$Title)
    try { $Host.UI.RawUI.WindowTitle = $Title }
    catch { Write-Verbose "This host does not allow changing the window title: $_" }
}

function Read-ConsoleCommand {
    $command = $null
    try {
        while ([Console]::KeyAvailable) {
            $key = [Console]::ReadKey($true).Key
            $mapped = switch ([string]$key) {
                "Escape" { "Exit" }
                "Q" { "Quit" }
                "H" { "Help" }
                "R" { "Refresh" }
                "P" { "Period" }
                "S" { "Sort" }
                "M" { "Mask" }
                "A" { "Allocation" }
                "B" { "Benchmark" }
                "C" { "Contribution" }
                "E" { "Export" }
            }
            if ($mapped -eq "Quit" -or ($mapped -and $command -notin "Exit", "Quit")) { $command = $mapped }
        }
    }
    catch { return $null } # redirected input or a host without keyboard access
    return $command
}

function Set-ClassicProgressView {
    if ($PSVersionTable.PSVersion.Major -lt 7 -and $PSStyle -and $PSStyle.Progress) {
        $script:originalProgressView = $PSStyle.Progress.View
        $PSStyle.Progress.View = "Classic"
    }
}

function Restore-ProgressView {
    if ($null -ne $script:originalProgressView) { $PSStyle.Progress.View = $script:originalProgressView }
}

# Blocking problem: explain it, wait for a key and stop.
function Stop-WithIssue {
    param([string]$Title, [string]$Cause, [string]$Fix, [string]$Example, [string]$Effect = "pfpeek cannot continue and will close.")

    $width = 100
    try { $width = $Host.UI.RawUI.WindowSize.Width } catch { }
    Write-IssueReport -Width $width -Issues @([pscustomobject]@{
            Severity = "Error"; Title = $Title; Cause = $Cause; Effect = $Effect; Fix = $Fix; Example = $Example
        })
    if (-not $script:batchMode) {
        Write-Host "Press any key to exit." -ForegroundColor White
        try { $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown") } catch { }
    }
    Restore-ProgressView
    exit 1
}

# Explains why the transaction history is not good enough to compute TWRR/MWRR.
function Add-TransactionHistoryIssues {
    param($CashHistory, [object[]]$UnsupportedOperations, [string]$ExtraCsvPath)

    $italian = [System.Globalization.CultureInfo]::GetCultureInfo("it-IT")
    $extraName = if ($ExtraCsvPath) { Split-Path $ExtraCsvPath -Leaf } else { "movimentiAggiuntivi.csv" }
    $effect = "TWRR and MWRR are shown as N/A. Positions, P/L and charts are not affected."

    $inferred = @($CashHistory | Where-Object { $_.Inferred })
    if ($inferred.Count -gt 0) {
        $date = [DateTimeOffset]::FromUnixTimeSeconds([int64]$inferred[0].DateUnix).LocalDateTime
        $amount = $inferred[0].Delta.ToString("0.00", $italian)
        Add-DataIssue -Key "inferred-funding" -Severity Error `
            -Title "The initial deposit is missing from your transactions" `
            -Cause "The first day in your CSV files ($($date.ToString('dd/MM/yyyy'))) spends EUR $amount, but no deposit ('Conferimento con bonifico') is recorded on or before that day. The Directa export probably does not go back to when you first funded the account." `
            -Effect $effect `
            -Fix "Add the missing bank transfer(s) to $extraName, using the real date and amount (on or before $($date.ToString('dd/MM/yyyy'))). pfpeek reads the file again at the next refresh." `
            -Example "Add this line to $extraName (at least EUR $amount):`n$($date.ToString('dd-MM-yyyy'));$($date.ToString('dd-MM-yyyy'));Conferimento con bonifico;;;;Initial deposit;;$amount;;EUR;"
    }

    for ($i = 0; $i -lt @($CashHistory).Count; $i++) {
        $point = $CashHistory[$i]
        if (($i -eq @($CashHistory).Count - 1 -or $CashHistory[$i + 1].DateUnix -ne $point.DateUnix) -and $point.Balance -lt -0.01) {
            $date = [DateTimeOffset]::FromUnixTimeSeconds([int64]$point.DateUnix).LocalDateTime
            $shortfall = (-$point.Balance).ToString("0.00", $italian)
            Add-DataIssue -Key "negative-cash" -Severity Error `
                -Title "Your transactions spend more money than was deposited" `
                -Cause "At the end of $($date.ToString('dd/MM/yyyy')) the reconstructed cash balance is EUR -$shortfall (first day below zero). A deposit or a sale is probably missing, or a purchase appears twice." `
                -Effect $effect `
                -Fix "Compare the movements up to $($date.ToString('dd/MM/yyyy')) with your Directa statement. Add the missing ones to $extraName, or remove the duplicated ones." `
                -Example "If a deposit is missing, add to ${extraName}:`n$($date.ToString('dd-MM-yyyy'));$($date.ToString('dd-MM-yyyy'));Conferimento con bonifico;;;;Missing deposit;;$shortfall;;EUR;"
            break
        }
    }

    $unsupported = @($UnsupportedOperations | Where-Object { $null -ne $_ })
    if ($unsupported.Count -gt 0) {
        $rows = @($unsupported | Select-Object -First 10 | ForEach-Object { "- $($_.DataOperazione): '$($_.TipoOperazione)', EUR $($_.ImportoEuro)" })
        if ($unsupported.Count -gt 10) { $rows += "- ... and $($unsupported.Count - 10) more" }
        Add-DataIssue -Key "unsupported-operations" -Severity Error `
            -Title "Some CSV rows have an operation type that pfpeek does not know" `
            -Cause "These rows are ignored because their 'Tipo operazione' is not supported:`n$($rows -join "`n")" `
            -Effect $effect `
            -Fix "If a row is equivalent to a supported type, change its 'Tipo operazione' in the CSV. Supported types: Acquisto, Vendita, Commissioni, Rit. etf, Bollo portafoglio titoli, Conferimento con bonifico, Prelievo bonifico." `
            -Example "A money transfer to your bank account must be written as:`n01-02-2025;03-02-2025;Prelievo bonifico;;;;Transfer to bank;;-500,00;;EUR;"
    }
}

function Add-TwrrIssue {
    param([string]$Reason)
    Add-DataIssue -Key "twrr-calculation" -Title "TWRR could not be calculated" -Cause $Reason `
        -Effect "TWRR is shown as N/A. The other values are not affected." `
        -Fix "Check that all deposits, withdrawals and trades around the indicated date are in your CSV files, with correct dates and amounts. If historical prices are missing, wait for the next refresh." `
        -Example "A deposit row in movimentiAggiuntivi.csv:`n03-08-2024;03-08-2024;Conferimento con bonifico;;;;Deposit;;1000,00;;EUR;"
}

function Set-RefreshCountdownDisplay {
    param(
        [datetime]$Deadline,
        [switch]$Clear,
        [scriptblock]$CursorWriter
    )

    $title = if (-not [string]::IsNullOrEmpty($script:renderedTitle)) {
        $script:renderedTitle
    }
    else {
        "Portfolio performance $((Get-Date).ToString('dd/MM/yyyy HH:mm'))"
    }
    $text = ""
    if (-not $Clear) {
        $remaining = $Deadline - (Get-Date)
        if ($remaining.TotalSeconds -lt 0) { $remaining = [TimeSpan]::Zero }
        $minutes = [int][math]::Floor($remaining.TotalMinutes)
        $seconds = $remaining.Seconds
        $text = "refreshing data in {0:00}m{1:00}s" -f $minutes, $seconds
    }

    try {
        if ($null -ne $CursorWriter) {
            & $CursorWriter
            return
        }
        $rawUi = $Host.UI.RawUI
        $windowSize = $rawUi.WindowSize
        $windowPosition = $rawUi.WindowPosition
        $cursorPosition = $rawUi.CursorPosition
        $severity = Get-HighestIssueSeverity
        $header = Get-ReportHeader -Title $title -Width $windowSize.Width -Severity $severity -Countdown $text
        $paddingLength = [math]::Max(0, $windowSize.Width - 1 - (Get-VisibleLength $header))
        $x = $windowPosition.X
        $y = $windowPosition.Y
        $rawUi.CursorPosition = New-Object System.Management.Automation.Host.Coordinates($x, $y)
        Write-Host $header -NoNewline
        Write-Host (" " * $paddingLength) -NoNewline
        $rawUi.CursorPosition = $cursorPosition
    }
    catch {
        if (-not $script:refreshProgressFallbackWarned) {
            Write-Warning "This PowerShell host cannot position console text; showing the refresh countdown as a progress overlay instead."
            $script:refreshProgressFallbackWarned = $true
        }
        if ($Clear) {
            Write-Progress -Id 2 -Activity "Waiting for next refresh" -Completed
        }
        else {
            $totalSeconds = $refreshCountdown * 60
            $remainingSeconds = [math]::Max(0, [int][math]::Ceiling(($Deadline - (Get-Date)).TotalSeconds))
            $percent = [int](100 * ($totalSeconds - $remainingSeconds) / $totalSeconds)
            $severity = Get-HighestIssueSeverity
            if ($severity) { $text += " - $((Get-SeverityStyle $severity).Hint)" }
            Write-Progress -Id 2 -Activity "Waiting for next refresh" -Status $text -PercentComplete $percent
        }
    }
}

function Get-ConsoleDimensions {
    if ($script:fixedDimensions) { return $script:fixedDimensions }
    try {
        $size = $Host.UI.RawUI.WindowSize
        if ($size.Width -gt 0 -and $size.Height -gt 0) {
            return [pscustomobject]@{ Width = $size.Width; Height = $size.Height }
        }
    }
    catch {
        if (-not $script:resizeDetectionWarningShown) {
            Write-Warning "This PowerShell host cannot detect console resizing; automatic redraw is unavailable."
            $script:resizeDetectionWarningShown = $true
        }
    }
    return $null
}

function Wait-ForRefresh {
    param(
        [datetime]$Deadline,
        [scriptblock]$OnResize,
        [scriptblock]$DimensionProvider = { Get-ConsoleDimensions },
        [scriptblock]$KeyProvider = { Read-ConsoleCommand },
        [scriptblock]$OnHelp = { Show-IssueHelp },
        [scriptblock]$OnCommand = { param($Command) Invoke-ViewCommand $Command }
    )

    $lastObservedSize = if ($script:lastRenderedConsoleWidth -gt 0 -and $script:lastRenderedConsoleHeight -gt 0) {
        [pscustomobject]@{ Width = $script:lastRenderedConsoleWidth; Height = $script:lastRenderedConsoleHeight }
    }
    else {
        & $DimensionProvider
    }
    while ((Get-Date) -lt $Deadline) {
        $currentSize = & $DimensionProvider
        if ($null -ne $currentSize -and (
                $null -eq $lastObservedSize -or
                $currentSize.Width -ne $lastObservedSize.Width -or
                $currentSize.Height -ne $lastObservedSize.Height
            )) {
            if ($null -ne $OnResize) {
                Clear-Host
                if ($currentSize.Width -lt $minWidth) {
                    Show-ConsoleSizeWarning -RequiredWidth $minWidth -RequiredHeight $currentSize.Height
                }
                $currentSize = & $DimensionProvider
                if ($null -eq $currentSize) {
                    throw "Unable to determine console dimensions after resizing."
                }
                if ($currentSize.Width -ge $minWidth) {
                    $script:isResizeRedraw = $true
                    try {
                        & $OnResize | Out-Host
                    }
                    finally {
                        $script:isResizeRedraw = $false
                    }
                }
            }
            $lastObservedSize = & $DimensionProvider
        }
        Set-RefreshCountdownDisplay -Deadline $Deadline
        # Poll the keyboard several times per countdown tick so H and Esc react promptly.
        for ($tick = 0; $tick -lt 5 -and (Get-Date) -lt $Deadline; $tick++) {
            $command = & $KeyProvider
            $redraw = $false
            if ($command -eq "Help") { $redraw = [bool](& $OnHelp) }
            elseif ($command) {
                $editingContribution = $command -eq "Contribution" -and $script:viewMode -eq "Allocation"
                try {
                    if ($editingContribution) {
                        $script:editingContribution = $true
                        if ($null -ne $OnResize) {
                            $script:isResizeRedraw = $true
                            try { & $OnResize | Out-Host }
                            finally { $script:isResizeRedraw = $false }
                        }
                    }
                    $action = & $OnCommand $command
                }
                finally { if ($editingContribution) { $script:editingContribution = $false } }
                if ($action -eq "Exit" -or $action -eq "Refresh") {
                    Set-RefreshCountdownDisplay -Clear
                    return ($action -eq "Exit")
                }
                $redraw = $action -eq "Redraw"
            }
            if ($redraw -and $null -ne $OnResize) {
                Clear-Host
                $script:isResizeRedraw = $true
                try { & $OnResize | Out-Host }
                finally { $script:isResizeRedraw = $false }
                Set-RefreshCountdownDisplay -Deadline $Deadline
            }
            Start-Sleep -Milliseconds 200
        }
    }
    Set-RefreshCountdownDisplay -Clear
    return $false
}

function Show-ConsoleSizeWarning {
    param(
        [int]$RequiredWidth,
        [int]$RequiredHeight
    )

    while ($true) {
        $size = Get-ConsoleDimensions
        if ($null -eq $size) {
            throw "Unable to determine console dimensions while waiting for a resize."
        }
        if ($size.Width -ge $RequiredWidth -and $size.Height -ge $RequiredHeight) {
            Clear-Host
            return
        }

        Clear-Host
        $rawUi = $Host.UI.RawUI
        $windowSize = $rawUi.WindowSize
        $windowPosition = $rawUi.WindowPosition
        $minimumLabel = if ($windowSize.Width -lt 28) { "Min: " } else { "Minimum: " }
        $currentLabel = if ($windowSize.Width -lt 28) { "Now: " } else { "Current: " }
        $rowCount = [math]::Min(3, $windowSize.Height)
        $firstRow = [int][math]::Floor(($windowSize.Height - $rowCount) / 2)
        $drawDimensionLine = {
            param([int]$Row, [string]$Label, [int]$Width, [int]$Height, [ConsoleColor]$WidthColor, [ConsoleColor]$HeightColor)
            $widthText = [string]$Width
            $heightText = [string]$Height
            $lineLength = $Label.Length + $widthText.Length + 3 + $heightText.Length
            $x = $windowPosition.X + [math]::Max(0, [int][math]::Floor(($windowSize.Width - $lineLength) / 2))
            $rawUi.CursorPosition = New-Object System.Management.Automation.Host.Coordinates($x, ($windowPosition.Y + $firstRow + $Row))
            Write-Host $Label -ForegroundColor DarkGray -NoNewline
            Write-Host $widthText -ForegroundColor $WidthColor -NoNewline
            Write-Host " x " -ForegroundColor DarkGray -NoNewline
            Write-Host $heightText -ForegroundColor $HeightColor -NoNewline
        }

        & $drawDimensionLine 0 $minimumLabel $RequiredWidth $RequiredHeight White White
        if ($rowCount -ge 2) {
            $currentWidthColor = if ($size.Width -lt $RequiredWidth) { [ConsoleColor]::Red } else { [ConsoleColor]::Green }
            $currentHeightColor = if ($size.Height -lt $RequiredHeight) { [ConsoleColor]::Red } else { [ConsoleColor]::Green }
            & $drawDimensionLine 1 $currentLabel $size.Width $size.Height $currentWidthColor $currentHeightColor
        }
        if ($rowCount -ge 3) {
            $prompt = "Resize the console to continue"
            $promptX = $windowPosition.X + [math]::Max(0, [int][math]::Floor(($windowSize.Width - $prompt.Length) / 2))
            $rawUi.CursorPosition = New-Object System.Management.Automation.Host.Coordinates($promptX, ($windowPosition.Y + $firstRow + 2))
            Write-Host $prompt -ForegroundColor DarkGray -NoNewline
        }
        if ((Read-ConsoleCommand) -in "Exit", "Quit") {
            Clear-Host
            exit
        }
        Start-Sleep -Seconds 1
    }
}

# --- CONFIGURATION FILE ------------------------------------------------------

$script:assetCategories = "EQTY", "BOND", "MMKT", "COMM", "CRYP"
$script:categoryOverrides = @{}

# Reads pfpeek.config.json. Problems that make the file unusable throw; a wrong optional section
# (targets, benchmark) or an unknown key is reported in Warnings and ignored.
function Import-PfPeekConfig {
    param([Parameter(Mandatory = $true)][string]$Path)

    $json = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    if ($null -eq $json -or $json -isnot [System.Management.Automation.PSCustomObject]) { throw "The file must contain a JSON object: { ... }" }
    $baseDirectory = Split-Path -Parent ([System.IO.Path]::GetFullPath($Path))
    $settings = @{}
    $warnings = [System.Collections.Generic.List[string]]::new()

    foreach ($property in $json.PSObject.Properties) {
        $name = $property.Name
        $value = $property.Value
        if ($name.StartsWith("_") -or $null -eq $value) { continue }
        switch ($name) {
            { $_ -in "csvPath", "manualTransactionsCsv", "logFolder", "exportFolder" } {
                if (-not [string]::IsNullOrWhiteSpace([string]$value)) {
                    $expanded = [Environment]::ExpandEnvironmentVariables([string]$value)
                    if (-not [System.IO.Path]::IsPathRooted($expanded)) { $expanded = Join-Path $baseDirectory $expanded }
                    $settings[$name] = $expanded
                }
            }
            { $_ -in "tickerSuffix", "startDate" } { $settings[$name] = [string]$value }
            { $_ -in "useCsvPortfolio", "showValuesInTitle", "hideAmounts" } {
                if ($value -isnot [bool]) { throw "'$name' must be true or false (without quotes)." }
                $settings[$name] = $value
            }
            "refreshMinutes" {
                $minutes = 0
                if (-not [int]::TryParse([string]$value, [ref]$minutes) -or $minutes -lt 1) { throw "'refreshMinutes' must be a positive whole number." }
                $settings[$name] = $minutes
            }
            { $_ -in "tolerancePoints", "contribution" } {
                $number = 0.0
                if (-not [double]::TryParse([string]$value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$number) -or
                    [double]::IsNaN($number) -or [double]::IsInfinity($number) -or $number -lt 0) {
                    throw "'$name' must be a number not below zero."
                }
                $settings[$name] = $number
            }
            "assetsSorting" { $settings[$name] = [string[]]@($value) }
            "manualAssets" {
                $settings[$name] = @(@($value) | ForEach-Object { @{ Ticker = [string]$_.ticker; AvgCost = $_.avgCost; Qty = $_.qty } })
            }
            "targets" {
                try { $settings[$name] = ConvertTo-TargetTable -Value $value }
                catch { $warnings.Add("'targets' is ignored: $($_.Exception.Message)") }
            }
            "benchmark" {
                try { $settings[$name] = ConvertTo-BenchmarkWeights -Value $value }
                catch { $warnings.Add("'benchmark' is ignored: $($_.Exception.Message)") }
            }
            "categoryOverrides" {
                try {
                    if ($value -isnot [System.Management.Automation.PSCustomObject]) { throw "it must be an object mapping tickers to categories." }
                    $overrides = @{}
                    foreach ($entry in $value.PSObject.Properties) {
                        if ([string]::IsNullOrWhiteSpace($entry.Name) -or $entry.Value -isnot [string] -or $entry.Value -notin $script:assetCategories) {
                            throw "each ticker must map to EQTY, BOND, MMKT, COMM or CRYP."
                        }
                        $overrides[$entry.Name.Trim()] = $entry.Value.ToUpperInvariant()
                    }
                    $settings[$name] = $overrides
                }
                catch { $warnings.Add("'categoryOverrides' is ignored: $($_.Exception.Message)") }
            }
            default { $warnings.Add("'$name' is not a known setting.") }
        }
    }
    return [pscustomobject]@{ Settings = $settings; Warnings = $warnings.ToArray() }
}

# Turns { "name": percentage } into an ordered table, requiring a total of 100.
function ConvertTo-PercentTable {
    param($Value)

    if ($Value -isnot [System.Management.Automation.PSCustomObject]) { throw "it must be an object such as { `"EQTY`": 80, `"MMKT`": 20 }." }
    $table = [ordered]@{}
    $total = 0.0
    foreach ($property in $Value.PSObject.Properties) {
        $percent = 0.0
        if (-not [double]::TryParse([string]$property.Value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$percent) -or
            [double]::IsNaN($percent) -or [double]::IsInfinity($percent) -or $percent -lt 0) {
            throw "the percentage of '$($property.Name)' is not a valid number."
        }
        $table[$property.Name] = $percent
        $total += $percent
    }
    if ($table.Count -eq 0 -or [math]::Abs($total - 100) -gt 0.01) { throw "the percentages add up to $total instead of 100." }
    return $table
}

function ConvertTo-TargetTable {
    param($Value)

    if ($Value -isnot [System.Management.Automation.PSCustomObject]) { throw "it must be an object of percentage or EUR targets." }
    $table = [ordered]@{}
    $percentTotal = 0.0
    $hasAmount = $false
    foreach ($property in $Value.PSObject.Properties) {
        $raw = $property.Value
        $isPercent = $raw -isnot [string] -or $raw.Trim().EndsWith("%")
        $text = if ($isPercent -and $raw -is [string]) { $raw.Trim().TrimEnd('%') } else { [string]$raw }
        $number = 0.0
        if ($raw -is [bool] -or -not [double]::TryParse($text, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$number) -or
            [double]::IsNaN($number) -or [double]::IsInfinity($number) -or $number -lt 0) {
            throw "the target of '$($property.Name)' must be a non-negative percentage or EUR amount."
        }
        if ($isPercent) { $table[$property.Name] = $number; $percentTotal += $number }
        else { $table[$property.Name] = $number.ToString("R", [System.Globalization.CultureInfo]::InvariantCulture); $hasAmount = $true }
    }
    if ($table.Count -eq 0 -or $percentTotal -gt 100.01 -or (-not $hasAmount -and [math]::Abs($percentTotal - 100) -gt 0.01)) {
        throw "percentage-only targets must add up to 100; mixed percentage targets cannot exceed 100."
    }
    $categoryCount = @($table.Keys | Where-Object { $_ -in $script:assetCategories }).Count
    if ($categoryCount -ne 0 -and $categoryCount -ne $table.Count) {
        throw "use either categories ($($script:assetCategories -join ', ')) or tickers, not both."
    }
    return $table
}

function ConvertTo-BenchmarkWeights {
    param($Value)

    if ($Value -is [string]) {
        if ([string]::IsNullOrWhiteSpace($Value)) { return [ordered]@{} }
        return [ordered]@{ $Value.Trim() = 100.0 }
    }
    return ConvertTo-PercentTable -Value $Value
}

# --- ALLOCATION --------------------------------------------------------------

# Holdings: objects with Ticker, Category, Value and Price. Trade > 0 means buy, < 0 means sell.
function Get-AllocationPlan {
    param(
        [object[]]$Holdings,
        [System.Collections.IDictionary]$Targets,
        [double]$Tolerance = 2,
        [double]$Contribution = 0
    )

    $total = 0.0
    foreach ($holding in $Holdings) { $total += [double]$holding.Value }
    $hasTargets = $null -ne $Targets -and $Targets.Count -gt 0
    $byTicker = $hasTargets -and @($Targets.Keys | Where-Object { $_ -notin $script:assetCategories }).Count -gt 0
    $property = if ($byTicker) { "Ticker" } else { "Category" }

    $keys = [System.Collections.Generic.List[string]]::new()
    if ($hasTargets) { foreach ($key in $Targets.Keys) { $keys.Add($key) } }
    foreach ($holding in $Holdings) { if (@($keys) -notcontains $holding.$property) { $keys.Add($holding.$property) } }

    $rows = foreach ($key in $keys) {
        $members = @($Holdings | Where-Object { $_.$property -eq $key })
        $value = 0.0
        foreach ($member in $members) { $value += [double]$member.Value }
        $current = if ($total -gt 0) { $value / $total * 100 } else { 0.0 }
        $targetSetting = if ($hasTargets -and @($Targets.Keys) -contains $key) { $Targets[$key] } else { 0.0 }
        $fixedTarget = $targetSetting -is [string]
        $targetAmount = if ($fixedTarget) { [double]::Parse($targetSetting, [System.Globalization.CultureInfo]::InvariantCulture) } else { [double]$targetSetting * $total / 100 }
        $target = if (-not $hasTargets) { $null } elseif ($fixedTarget -and $total -gt 0) { $targetAmount / $total * 100 } elseif ($fixedTarget) { 0.0 } else { [double]$targetSetting }
        $drift = if ($hasTargets) { $current - $target } else { $null }
        $trade = 0.0
        if ($hasTargets -and ([math]::Abs($drift) -gt $Tolerance -or ($total -eq 0 -and $targetAmount -gt 0))) { $trade = $targetAmount - $value }
        $units = $null
        if ($trade -ne 0 -and $members.Count -eq 1 -and [double]$members[0].Price -gt 0) {
            $units = $trade / [double]$members[0].Price
            # Exchange-traded assets are bought in whole units; crypto (e.g. BTC-USD) is not.
            $units = if ($members[0].Ticker -match '-[A-Z]{3}$') { [math]::Round($units, 6) } else { [math]::Truncate($units) }
        }
        [pscustomobject]@{
            Key = $key; Value = $value; CurrentPct = $current; TargetPct = $target; TargetAmount = $targetAmount; FixedTarget = $fixedTarget; Drift = $drift
            Trade = $trade; Units = $units; BuyOnly = 0.0
        }
    }
    $rows = @($rows)

    $minimumContribution = $null
    $hasFixedTargets = $hasTargets -and @($Targets.Values | Where-Object { $_ -is [string] }).Count -gt 0
    $unallocated = 0.0
    if ($hasTargets) {
        if (-not $hasFixedTargets -and $total -gt 0) {
            $minimumContribution = 0.0
            foreach ($row in $rows) {
                if ($row.Value -le 0) { continue }
                if ($row.TargetPct -le 0) { $minimumContribution = $null; break }
                $minimumContribution = [math]::Max($minimumContribution, $row.Value / ($row.TargetPct / 100) - $total)
            }
        }
        if ($Contribution -gt 0) {
            $deficits = @($rows | ForEach-Object {
                $goal = if ($_.FixedTarget) { $_.TargetAmount } else { $_.TargetPct / 100 * ($total + $Contribution) }
                [math]::Max(0, $goal - $_.Value)
            })
            $deficitTotal = ($deficits | Measure-Object -Sum).Sum
            $allocated = if ($hasFixedTargets) { [math]::Min($Contribution, $deficitTotal) } else { $Contribution }
            for ($i = 0; $i -lt $rows.Count; $i++) {
                if ($deficitTotal -gt 0) { $rows[$i].BuyOnly = $allocated * $deficits[$i] / $deficitTotal }
            }
            if ($deficitTotal -le 0) { $allocated = 0.0 }
            $unallocated = $Contribution - $allocated
        }
    }
    return [pscustomobject]@{
        Mode = $property; HasTargets = $hasTargets; HasFixedTargets = $hasFixedTargets; Total = $total; Rows = $rows
        MinimumContribution = $minimumContribution; Unallocated = $unallocated
    }
}

# --- BENCHMARK ---------------------------------------------------------------

function Get-CostNeutralCashHistory {
    param($CashHistory)

    $refunded = 0.0
    $adjusted = foreach ($point in $CashHistory) {
        if ($point.Type -eq "Cost") { $refunded -= [double]$point.Delta }
        [pscustomobject]@{ DateUnix = $point.DateUnix; Balance = [double]$point.Balance + $refunded }
    }
    return , @($adjusted)
}

# Builds one index (starting at 100) from several price series, rebalanced to the weights every day.
function Get-BenchmarkIndex {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Series,
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$Weights
    )

    $pricesByTicker = @{}
    $days = @{}
    foreach ($ticker in $Weights.Keys) {
        $prices = @{}
        for ($i = 0; $i -lt $Series[$ticker].Timestamps.Count; $i++) {
            $price = [double]$Series[$ticker].Closes[$i]
            if ([double]::IsNaN($price) -or $price -le 0) { continue }
            $day = [DateTimeOffset]::FromUnixTimeSeconds([long]$Series[$ticker].Timestamps[$i]).LocalDateTime.Date
            $prices[$day] = $price
            $days[$day] = $true
        }
        $pricesByTicker[$ticker] = $prices
    }

    $timestamps = [System.Collections.Generic.List[long]]::new()
    $levels = [System.Collections.Generic.List[double]]::new()
    $latest = @{}
    $previous = $null
    $level = 100.0
    foreach ($day in ($days.Keys | Sort-Object)) {
        foreach ($ticker in $Weights.Keys) {
            if ($pricesByTicker[$ticker].ContainsKey($day)) { $latest[$ticker] = $pricesByTicker[$ticker][$day] }
        }
        if ($latest.Count -lt $Weights.Count) { continue }
        if ($null -ne $previous) {
            $change = 0.0
            foreach ($ticker in $Weights.Keys) { $change += [double]$Weights[$ticker] / 100 * ($latest[$ticker] / $previous[$ticker] - 1) }
            $level *= 1 + $change
        }
        $previous = $latest.Clone()
        # 09:00, so that a lookup at midnight returns the previous close, as for the portfolio.
        $timestamps.Add(([DateTimeOffset]($day.AddHours(9))).ToUnixTimeSeconds())
        $levels.Add($level)
    }
    return [pscustomobject]@{ Timestamps = $timestamps.ToArray(); Levels = $levels.ToArray() }
}

function Get-PeriodStart {
    param([string]$Period, [datetime]$Today)
    switch ($Period) {
        "1M" { return $Today.AddMonths(-1) }
        "6M" { return $Today.AddMonths(-6) }
        "YTD" { return (New-Object DateTime $Today.Year, 1, 1) }
        "1Y" { return $Today.AddYears(-1) }
    }
    return $null
}

# First index of the chart for a period: the last point before the start, so the change covers it all.
function Get-PeriodStartIndex {
    param([long[]]$Timestamps, [string]$Period, [datetime]$Today)

    $start = Get-PeriodStart -Period $Period -Today $Today
    if ($null -eq $start -or $Timestamps.Count -lt 2) { return 0 }
    $index = Find-LastTimestampIndex -Timestamps $Timestamps -Target (([DateTimeOffset]$start).ToUnixTimeSeconds())
    return [math]::Max(0, [math]::Min($index, $Timestamps.Count - 2))
}

# Portfolio TWRR (not annualized) against the benchmark over the same days.
function Get-BenchmarkPeriods {
    param($Index, $Cashflows, $QtyHistory, $PriceSeriesByTicker, $TickerSuffix, $CashHistory, [double]$EndValue, [datetime]$EndDate, [bool]$Available = $true)

    if (-not $CashHistory -or $CashHistory.Count -eq 0 -or $Index.Levels.Count -eq 0) { return }
    $firstUnix = [long]$CashHistory[0].DateUnix
    $external = @($Cashflows | Where-Object { $_.Type -ne "Cost" })
    # A period that cannot be computed is just shown as N/A, without adding a new issue.
    $savedIssues = $script:dataIssues
    foreach ($period in "1M", "6M", "YTD", "1Y", "All") {
        $start = Get-PeriodStart -Period $period -Today $EndDate
        $startUnix = if ($null -eq $start) { $firstUnix } else { [math]::Max($firstUnix, ([DateTimeOffset]$start).ToUnixTimeSeconds()) }
        $startDate = [DateTimeOffset]::FromUnixTimeSeconds($startUnix).LocalDateTime.Date
        $portfolioReturn = $null
        if ($Available) {
            $script:dataIssues = [ordered]@{}
            $annual = Get-TwrrRobust $external $QtyHistory $PriceSeriesByTicker $TickerSuffix $startUnix $EndValue $EndDate $CashHistory
            $days = ($EndDate - $startDate).TotalDays
            if ($null -ne $annual) {
                $portfolioReturn = if ($days -gt 0) { [math]::Pow(1 + $annual, $days / 365.0) - 1 } else { $annual }
            }
        }
        $benchmarkReturn = $null
        $startIndex = Find-LastTimestampIndex -Timestamps $Index.Timestamps -Target $startUnix
        if ($startIndex -ge 0) { $benchmarkReturn = $Index.Levels[$Index.Levels.Count - 1] / $Index.Levels[$startIndex] - 1 }
        [pscustomobject]@{ Period = $period; From = $startDate; Portfolio = $portfolioReturn; Benchmark = $benchmarkReturn }
    }
    $script:dataIssues = $savedIssues
}

function Get-BenchmarkPerformanceSeries {
    param($Index, $Cashflows, $QtyHistory, $PriceSeriesByTicker, $TickerSuffix, $CashHistory,
        [double]$EndValue, [datetime]$EndDate, [string]$Period, [bool]$Available = $true)

    if (-not $Available -or -not $CashHistory -or $Index.Levels.Count -eq 0) { return $null }
    $startUnix = [long]$CashHistory[0].DateUnix
    $periodStart = Get-PeriodStart -Period $Period -Today $EndDate.Date
    if ($null -ne $periodStart) { $startUnix = [math]::Max($startUnix, ([datetimeoffset]$periodStart).ToUnixTimeSeconds()) }
    $startDate = [datetimeoffset]::FromUnixTimeSeconds($startUnix).LocalDateTime.Date
    if ($startDate -gt $EndDate.Date) { return $null }
    $baseIndex = Find-LastTimestampIndex -Timestamps $Index.Timestamps -Target $startUnix
    $baseValue = Get-HistoricalPortfolioValue $startUnix $QtyHistory $PriceSeriesByTicker $TickerSuffix $CashHistory
    if ($baseIndex -lt 0 -or $null -eq $baseValue -or $baseValue -le 0) { return $null }
    $baseBenchmark = [double]$Index.Levels[$baseIndex]
    if ($baseBenchmark -le 0) { return $null }

    $groupedFlows = ConvertTo-PortfolioSideFlows -InvestorFlows @($Cashflows | Where-Object { $_.Type -ne "Cost" })
    $flows = @($groupedFlows | Where-Object { $_.Date -gt $startDate -and $_.Date -le $EndDate.Date })
    $dates = @($startDate, $EndDate.Date) + @($flows | ForEach-Object { $_.Date }) +
        @($Index.Timestamps | ForEach-Object { [datetimeoffset]::FromUnixTimeSeconds([long]$_).LocalDateTime.Date } |
            Where-Object { $_ -gt $startDate -and $_ -lt $EndDate.Date })
    $dates = @($dates | Sort-Object -Unique)
    $points = [System.Collections.Generic.List[object]]::new()
    $factor = 1.0
    $flowIndex = 0
    foreach ($date in $dates) {
        while ($flowIndex -lt $flows.Count -and $flows[$flowIndex].Date -le $date) {
            $flow = $flows[$flowIndex]
            $flowUnix = ([datetimeoffset]$flow.Date).ToUnixTimeSeconds()
            $flowValue = if ($flow.Date -eq $EndDate.Date) { $EndValue } else {
                Get-HistoricalPortfolioValue $flowUnix $QtyHistory $PriceSeriesByTicker $TickerSuffix $CashHistory
            }
            if ($null -eq $flowValue -or $flowValue -le 0) { return $null }
            $factor *= ($flowValue - $flow.Amount) / $baseValue
            if ($factor -le 0 -or [double]::IsNaN($factor) -or [double]::IsInfinity($factor)) { return $null }
            $baseValue = $flowValue
            $flowIndex++
        }
        $unix = ([datetimeoffset]$date).ToUnixTimeSeconds()
        $value = if ($date -eq $EndDate.Date -and $date -ne $startDate) { $EndValue } else {
            Get-HistoricalPortfolioValue $unix $QtyHistory $PriceSeriesByTicker $TickerSuffix $CashHistory
        }
        $benchmarkIndex = if ($date -eq $EndDate.Date -and $date -ne $startDate) { $Index.Levels.Count - 1 } else {
            Find-LastTimestampIndex -Timestamps $Index.Timestamps -Target $unix
        }
        if ($null -eq $value -or $value -le 0 -or $benchmarkIndex -lt 0) { return $null }
        $points.Add([pscustomobject]@{
            Timestamp = $unix
            Portfolio = $factor * $value / $baseValue - 1
            Benchmark = [double]$Index.Levels[$benchmarkIndex] / $baseBenchmark - 1
        })
    }
    return , $points.ToArray()
}

function Get-BenchmarkComparisonColor {
    param($Portfolio, $Benchmark)

    $code = if ($null -ne $Portfolio -and $null -ne $Benchmark -and $Portfolio -gt $Benchmark) { 92 }
    elseif ($null -ne $Portfolio -and $null -ne $Benchmark -and $Portfolio -lt $Benchmark) { 91 }
    else { 97 }
    return "$([char]27)[${code}m"
}

function Get-BenchmarkChart {
    param([object[]]$Points, [int]$Width, [int]$Height = 4)

    if (@($Points).Count -lt 2 -or $Width -lt 4 -or $Height -lt 1) { return @("  Chart unavailable: insufficient historical data.") }
    $minimum = ($Points | ForEach-Object { $_.Portfolio; $_.Benchmark } | Measure-Object -Minimum).Minimum
    $maximum = ($Points | ForEach-Object { $_.Portfolio; $_.Benchmark } | Measure-Object -Maximum).Maximum
    $range = $maximum - $minimum
    if ($range -eq 0) { $maximum += 0.5; $range = 1.0 }
    $gridHeight = $Height * 4
    $gridWidth = $Width * 2
    $portfolioGrid = [byte[]]::new($Width * $Height)
    $benchmarkGrid = [byte[]]::new($Width * $Height)
    $grids = @($portfolioGrid, $benchmarkGrid)
    $portfolioColors = [string[]]::new($Width)
    $dots = @(@(1, 2, 4, 64), @(8, 16, 32, 128))
    $previousRows = @(0, 0)
    $left = 0
    for ($x = 0; $x -lt $gridWidth; $x++) {
        $time = [double]$Points[0].Timestamp + ([double]$Points[-1].Timestamp - [double]$Points[0].Timestamp) * $x / ($gridWidth - 1)
        while ($left + 1 -lt $Points.Count -and $Points[$left + 1].Timestamp -le $time) { $left++ }
        $portfolio = [double]$Points[$left].Portfolio
        $benchmark = [double]$Points[$left].Benchmark
        if ($left + 1 -lt $Points.Count -and $Points[$left + 1].Timestamp -gt $Points[$left].Timestamp) {
            $fraction = ($time - [double]$Points[$left].Timestamp) / ([double]$Points[$left + 1].Timestamp - [double]$Points[$left].Timestamp)
            $portfolio += $fraction * ([double]$Points[$left + 1].Portfolio - $portfolio)
            $benchmark += $fraction * ([double]$Points[$left + 1].Benchmark - $benchmark)
        }
        $column = [int][math]::Floor($x / 2.0)
        $portfolioColors[$column] = Get-BenchmarkComparisonColor $portfolio $benchmark
        $rows = @(
            [int][math]::Round(($maximum - $portfolio) / $range * ($gridHeight - 1))
            [int][math]::Round(($maximum - $benchmark) / $range * ($gridHeight - 1))
        )
        for ($series = 0; $series -lt 2; $series++) {
            if ($x -eq 0) { $previousRows[$series] = $rows[$series] }
            $distance = [math]::Abs($rows[$series] - $previousRows[$series])
            $direction = [math]::Sign($rows[$series] - $previousRows[$series])
            for ($offset = 0; $offset -le $distance; $offset++) {
                $plotX = if ($x -gt 0 -and $offset * 2 -lt $distance) { $x - 1 } else { $x }
                $plotY = $previousRows[$series] + $offset * $direction
                $cell = [int][math]::Floor($plotY / 4.0) * $Width + [int][math]::Floor($plotX / 2.0)
                $grids[$series][$cell] = $grids[$series][$cell] -bor $dots[$plotX % 2][$plotY % 4]
            }
            $previousRows[$series] = $rows[$series]
        }
    }
    $white = "$([char]27)[97m"
    $reset = "$([char]27)[0m"
    $lines = for ($row = 0; $row -lt $Height; $row++) {
        $line = [System.Text.StringBuilder]::new()
        [void]$line.Append("  ")
        for ($column = 0; $column -lt $Width; $column++) {
            $cell = $row * $Width + $column
            $mask = $portfolioGrid[$cell] -bor $benchmarkGrid[$cell]
            if ($mask -eq 0) { [void]$line.Append(" "); continue }
            # A console cell has one foreground colour; overlapping curves use benchmark white.
            $color = if ($benchmarkGrid[$cell] -ne 0) { $white } else { $portfolioColors[$column] }
            [void]$line.Append($color).Append([char](0x2800 + $mask)).Append($reset)
        }
        $line.ToString()
    }
    return , @($lines)
}

# What the same deposits and withdrawals would be worth today if invested in the benchmark.
function Get-BenchmarkSameFlows {
    param($Index, $Cashflows, [datetime]$EndDate)

    $external = @($Cashflows | Where-Object { $_.Type -ne "Cost" })
    if ($external.Count -eq 0 -or $Index.Levels.Count -eq 0) { return $null }
    $units = 0.0
    foreach ($flow in $external) {
        $flowUnix = ([DateTimeOffset]($flow.Date.Date)).ToUnixTimeSeconds()
        $i = Find-LastTimestampIndex -Timestamps $Index.Timestamps -Target $flowUnix
        if ($i -lt 0) { return $null }
        $units += - [double]$flow.Amount / $Index.Levels[$i]
    }
    $value = $units * $Index.Levels[$Index.Levels.Count - 1]
    $mwrr = Get-XirrRobust -Cashflows ($external + @([pscustomobject]@{ Date = $EndDate; Amount = $value }))
    return [pscustomobject]@{ Value = $value; MWRR = $mwrr }
}

# Daily EUR prices of one benchmark component (adjusted close, so that dividends are included).
function Get-YahooEuroDailySeries {
    param([string]$Ticker, [long]$StartUnix, [long]$NowUnix, $WebSession)

    $url = "https://query2.finance.yahoo.com/v8/finance/chart/$([uri]::EscapeDataString($Ticker))?period1=$StartUnix&period2=$NowUnix&interval=1d"
    $response = Invoke-YahooRequestWithRetry -CacheUrl $url -Request {
        Invoke-RestMethod -Uri $url -WebSession $WebSession -Method Get -TimeoutSec 10 -ErrorAction Stop
    }
    $result = $response.chart.result[0]
    $closes = $result.indicators.adjclose[0].adjclose
    if ($null -eq $closes) { $closes = $result.indicators.quote[0].close }
    $times = [System.Collections.Generic.List[long]]::new()
    $prices = [System.Collections.Generic.List[double]]::new()
    for ($i = 0; $i -lt @($result.timestamp).Count; $i++) {
        if ($null -eq $closes[$i] -or [double]$closes[$i] -le 0) { continue }
        $times.Add([long]$result.timestamp[$i])
        $prices.Add([double]$closes[$i])
    }
    if ($times.Count -lt 2) { throw "No price history for $Ticker." }
    $rate = Get-YahooEuroExchangeRate -Currency $result.meta.currency -StartUnix $StartUnix -NowUnix $NowUnix -WebSession $WebSession
    return @{ Timestamps = $times.ToArray(); Closes = (Convert-HistoryToEuro -Timestamps $times.ToArray() -Prices $prices.ToArray() -ExchangeRate $rate) }
}

# --- EXPORT ------------------------------------------------------------------

function Export-PfPeekSnapshot {
    param(
        [Parameter(Mandatory = $true)]$Snapshot,
        [Parameter(Mandatory = $true)][ValidateSet("csv", "json")][string]$Format,
        [Parameter(Mandatory = $true)][string]$Directory
    )

    if (-not (Test-Path -LiteralPath $Directory)) { [void][System.IO.Directory]::CreateDirectory($Directory) }
    $path = Join-Path ([System.IO.Path]::GetFullPath((Resolve-Path -LiteralPath $Directory).ProviderPath)) "pfpeek-export-$($Snapshot.Timestamp.ToString('yyyyMMdd-HHmmss')).$Format"
    $timestamp = $Snapshot.Timestamp.ToString('yyyy-MM-dd HH:mm:ss')

    if ($Format -eq "json") {
        $copy = $Snapshot | Select-Object *
        $copy.Timestamp = $timestamp
        $content = ConvertTo-Json -InputObject $copy -Depth 5
    }
    else {
        # ";" and decimal comma, like the Directa export, so that an Italian Excel opens it directly.
        $italian = [System.Globalization.CultureInfo]::GetCultureInfo("it-IT")
        $number = { param($v) if ($null -eq $v) { "" } else { ([double]$v).ToString("0.########", $italian) } }
        $columns = "Ticker", "Name", "Category", "Quantity", "AvgCost", "Price", "Currency", "QuoteCurrency", "Value", "WeightPct", "Cost", "PL", "PLPct", "DayChange", "DayChangePct", "Stale"
        $totals = $Snapshot.Totals
        $rows = @($Snapshot.Positions) + @([pscustomobject]@{
                Ticker = "TOTAL"; Value = $totals.Value; WeightPct = 100; Cost = $totals.Cost; PL = $totals.PL; PLPct = $totals.PLPct
                DayChange = $totals.DayChange; DayChangePct = $totals.DayChangePct
            })
        $table = foreach ($row in $rows) {
            $record = [ordered]@{ Timestamp = $timestamp }
            foreach ($column in $columns) {
                $cell = $row.$column
                $record[$column] = if ($cell -is [string] -or $cell -is [bool]) { [string]$cell } else { & $number $cell }
            }
            $isTotal = $row.Ticker -eq "TOTAL"
            $record.TWRRPct = if ($isTotal) { & $number $totals.TWRRPct } else { "" }
            $record.MWRRPct = if ($isTotal) { & $number $totals.MWRRPct } else { "" }
            $record.Issues = if ($isTotal) { @($Snapshot.Issues | Where-Object { $_.Severity -ne "Note" } | ForEach-Object { "$($_.Severity): $($_.Title)" }) -join " | " } else { "" }
            [pscustomobject]$record
        }
        $content = ($table | ConvertTo-Csv -Delimiter ";" -NoTypeInformation) -join "`r`n"
    }
    [System.IO.File]::WriteAllText($path, $content, (New-Object System.Text.UTF8Encoding($true)))
    return $path
}

# --- INTERACTIVE COMMANDS ----------------------------------------------------

$script:periodNames = "All", "1Y", "YTD", "6M", "1M"
$script:sortNames = "Default", "Value", "P/L %", "Day %"

function Reset-ViewState {
    $script:viewMode = "Report"
    $script:periodIndex = 0
    $script:sortIndex = 0
    $script:hideAmounts = $true
    $script:contribution = 0.0
    $script:editingContribution = $false
    $script:statusMessage = ""
    $script:lastSnapshot = $null
}
Reset-ViewState

function Format-Amount {
    param($Value, $Decimals = 2)
    if ($script:hideAmounts) { return "***" }
    return Format-NumberLocalized $Value $Decimals
}

function Get-SortedPortfolio {
    param([object[]]$Portfolio, [string]$SortName)
    switch ($SortName) {
        "Value" { return $Portfolio | Sort-Object Value -Descending }
        "P/L %" { return $Portfolio | Sort-Object GainPct -Descending }
        "Day %" { return $Portfolio | Sort-Object DayChangePct -Descending }
    }
    return $Portfolio
}

# Applies a key press and tells the waiting loop what to do: "Exit", "Refresh", "Redraw" or nothing.
function Invoke-ViewCommand {
    param([string]$Command)

    $script:statusMessage = ""
    switch ($Command) {
        "Quit" { return "Exit" }
        "Exit" {
            # Esc goes back from a secondary view first.
            if ($script:viewMode -ne "Report") { $script:viewMode = "Report"; return "Redraw" }
            return "Exit"
        }
        "Refresh" { $script:manualRefreshRequested = $true; return "Refresh" }
        "Period" {
            $script:periodIndex = ($script:periodIndex + 1) % $script:periodNames.Count
            if ($script:viewMode -ne "Benchmark") { $script:viewMode = "Report" }
            return "Redraw"
        }
        "Sort" { $script:sortIndex = ($script:sortIndex + 1) % $script:sortNames.Count; $script:viewMode = "Report"; return "Redraw" }
        "Mask" { $script:hideAmounts = -not $script:hideAmounts; return "Redraw" }
        { $_ -in "Allocation", "Benchmark" } {
            $script:viewMode = if ($script:viewMode -eq $Command) { "Report" } else { $Command }
            return "Redraw"
        }
        "Contribution" {
            if ($script:viewMode -ne "Allocation") { return $null }
            $answer = Read-Host "`nNew money to invest in EUR (empty to clear)"
            $amount = 0.0
            if ([string]::IsNullOrWhiteSpace($answer)) { $script:contribution = 0.0 }
            elseif ([double]::TryParse(($answer -replace ',', '.'), [System.Globalization.NumberStyles]::AllowDecimalPoint, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$amount)) { $script:contribution = $amount }
            else { $script:statusMessage = "'$answer' is not an amount. Type digits only, e.g. 1500 or 1500,50." }
            return "Redraw"
        }
        "Export" {
            if ($null -eq $script:lastSnapshot) { return $null }
            try {
                $saved = foreach ($format in "csv", "json") {
                    Export-PfPeekSnapshot -Snapshot $script:lastSnapshot -Format $format -Directory $script:exportDirectory
                }
                $script:statusMessage = "Saved $(@($saved)[0]) (and .json)"
            }
            catch { $script:statusMessage = "Export failed: $($_.Exception.Message)" }
            return "Redraw"
        }
    }
    return $null
}

$script:keyHelp = @(
    "R  refresh data now"
    "P  period of the historical chart (All, 1Y, YTD, 6M, 1M)"
    "S  sort positions (Default, Value, P/L %, Day %)"
    "M  hide / show amounts"
    "A  allocation and rebalancing (C inside it: new money to invest)"
    "B  benchmark comparison"
    "E  export a CSV and JSON snapshot to the 'exported' folder (amounts are never hidden in files)"
    "H  this help"
    "Q  quit from any view"
    "Esc  back to the report, or quit"
)

# Shortcut keys are white, Esc is red, and selected choices use inverted grey.
function Get-KeyLegend {
    param([int]$Width = 120, [string]$View = "Report")

    $gray = "$([char]27)[90m"
    $lightGray = "$([char]27)[37m"
    $inverse = "$gray$([char]27)[7m"
    $normal = "$([char]27)[27m$gray"
    $white = "$([char]27)[97m"
    $red = "$([char]27)[91m"
    $word = {
        param([string]$Label, [bool]$Active)
        if ($Active) { "$white$Label$gray" } else { "$white$($Label.Substring(0, 1))$gray$($Label.Substring(1))" }
    }
    $choices = {
        param([string]$Label, [string[]]$Names, [int]$Selected)
        $values = for ($i = 0; $i -lt $Names.Count; $i++) {
            $name = $Names[$i].Replace(" ", "")
            if ($i -eq $Selected) { "$inverse$name$normal" } else { "$lightGray$name$gray" }
        }
        "$(& $word $Label $false): $($values -join ' ')"
    }

    $activeKey = "$([char]27)[97;100m"
    $defaultBackground = "$([char]27)[49m"
    $mask = if ($script:hideAmounts) { "${activeKey}M${defaultBackground}${inverse}ask${normal}" } else { & $word "Mask" $false }
    $contribution = if ($script:editingContribution) { "${activeKey}C${defaultBackground}${inverse}ontribution${normal}" } else { & $word "Contribution" $false }
    $quit = & $word "Quit" $false
    $common = @((& $word "Export" $false), (& $word "Help" $false))
    $items = if ($View -eq "Report") {
        @(
            (& $choices "Period" $script:periodNames $script:periodIndex)
            (& $choices "Sort" $script:sortNames $script:sortIndex)
            $mask
            (& $word "Refresh" $false)
            (& $word "Allocation" $false)
            (& $word "Benchmark" $false)
        ) + $common + $quit
    }
    elseif ($View -eq "BenchmarkCompact") {
        @("${red}Esc$gray back", (& $choices "Period" $script:periodNames $script:periodIndex), $quit)
    }
    else {
        @(
            "${red}Esc$gray back"
            if ($View -eq "Benchmark") { & $choices "Period" $script:periodNames $script:periodIndex }
            (& $word "Allocation" ($View -eq "Allocation"))
            (& $word "Benchmark" ($View -eq "Benchmark"))
            if ($View -eq "Allocation") { $contribution }
            $mask
            (& $word "Refresh" $false)
        ) + $common + $quit
    }

    $lines = [System.Collections.Generic.List[string]]::new()
    $line = ""
    $length = 0
    foreach ($item in $items) {
        $itemLength = ($item -replace "\x1b\[[0-9;]*m", "").Length
        if ($length -gt 0 -and $length + 2 + $itemLength -ge $Width) {
            $lines.Add("$gray$line$([char]27)[0m")
            $line = ""
            $length = 0
        }
        if ($length -gt 0) { $line += "  "; $length += 2 }
        $line += $item
        $length += $itemLength
    }
    if ($line.Length -gt 0) { $lines.Add("$gray$line$([char]27)[0m") }

    return , $lines.ToArray()
}

# Green for gains/purchases, red for losses/sales, unchanged when zero or unknown.
function Add-TrendColor {
    param([string]$Text, $Value)

    if ($null -eq $Value -or $Value -eq 0) { return $Text }
    $code = if ($Value -gt 0) { 92 } else { 91 }
    return "$([char]27)[${code}m$Text$([char]27)[0m"
}

function Get-CategoryStyle {
    param([string]$Category)
    $esc = [char]27
    switch ($Category) {
        "COMM" { return @{ Label = " COMM "; Color = "$esc[43;30m"; Foreground = "$esc[33m" } }
        "MMKT" { return @{ Label = " MMKT "; Color = "$esc[100;97m"; Foreground = "$esc[37m" } }
        "BOND" { return @{ Label = " BOND "; Color = "$esc[44;97m"; Foreground = "$esc[94m" } }
        "CRYP" { return @{ Label = " CRYP "; Color = "$esc[46;97m"; Foreground = "$esc[96m" } }
        "EQTY" { return @{ Label = " EQTY "; Color = "$esc[41;97m"; Foreground = "$esc[91m" } }
    }
}

function Get-AssetCategory {
    param([string]$Ticker, [string]$Name, [string]$QuoteType)

    if ($script:categoryOverrides.ContainsKey($Ticker)) { return Get-CategoryStyle $script:categoryOverrides[$Ticker] }
    $t = $Ticker.ToUpperInvariant()
    $n = $Name.ToUpperInvariant()
    if ($QuoteType -eq "CRYPTOCURRENCY") { return Get-CategoryStyle "CRYP" }
    if ($t -match "GLD" -or $n -match "GOLD|COMMODITY|PHYSICAL") { return Get-CategoryStyle "COMM" }
    if ($t -match "XEON|LEON" -or $n -match "OVERNIGHT|LIQUIDITY|MONEY MARKET") { return Get-CategoryStyle "MMKT" }
    if ($t -match "EM35" -or $n -match "BOND|TREASURY|GOVT|CORP|OBBL") { return Get-CategoryStyle "BOND" }
    if ($t -match 'BITCOIN|BTC|(^|[-.])ETH([-.:]|$)' -or $n -match "BITCOIN|BTC|ETHEREUM|CRYPTO") { return Get-CategoryStyle "CRYP" }
    return Get-CategoryStyle "EQTY"
}

function Format-AllocationKey {
    param([string]$Key, [string]$Mode, [int]$Width = 10)

    $style = if ($Mode -eq "Category") { Get-CategoryStyle $Key }
    if ($style) {
        return "$($style.Color)$($style.Label)$([char]27)[0m" + (" " * [math]::Max(0, $Width - $style.Label.Length))
    }
    return $Key.PadRight($Width)
}

# Text of the allocation and benchmark views.
function Get-AllocationView {
    param($Plan, [double]$Tolerance, [double]$Contribution, [int]$Width = [int]::MaxValue)

    $signed = { param($v) $s = if ($v -gt 0) { "+" } else { "" }; "$s$(Format-NumberLocalized $v 1)" }
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("")
    $white = "$([char]27)[97m"
    $reset = "$([char]27)[0m"
    $lines.Add(("  {0,-10} {1,14} {2,8} {3,14} {4,7}  {5}" -f $Plan.Mode, "Value EUR", "Now", "Target", "Drift", "Action"))
    foreach ($row in ($Plan.Rows | Sort-Object CurrentPct -Descending)) {
        $target = ""; $drift = ""; $action = ""; $unitText = ""
        # Pad before colouring: the colour codes would otherwise count in the column width.
        $driftCell = "{0,7}" -f ""
        if ($Plan.HasTargets) {
            $target = if ($row.FixedTarget) { "EUR $(Format-Amount $row.TargetAmount)" } else { "$(Format-NumberLocalized $row.TargetPct 1)%" }
            $drift = "$(& $signed $row.Drift)%"
            # Same colour as the action; no colour within the tolerance.
            $driftCell = Add-TrendColor ("{0,7}" -f $drift) $row.Trade
            $action = "$([char]27)[92m$([char]0x2713)${reset} ok"
            if ($row.Trade -ne 0) {
                $verb = if ($row.Trade -gt 0) { "buy " } else { "sell" }
                $action = "$verb EUR $(Format-Amount ([math]::Abs($row.Trade)))"
                if ($null -ne $row.Units -and $row.Units -ne 0 -and -not $script:hideAmounts) { $unitText = " (about $([math]::Abs($row.Units)) units)" }
            }
        }
        $key = Format-AllocationKey -Key $row.Key -Mode $Plan.Mode
        $prefix = "  {0} {1,14} {2,8} {3,14} {4}  " -f $key, (Format-Amount $row.Value), "$(Format-NumberLocalized $row.CurrentPct 1)%", $target, $driftCell
        if ((Get-VisibleLength ($prefix + $action + $unitText)) -lt $Width) { $action += $unitText }
        $lines.Add($prefix + (Add-TrendColor $action $row.Trade))
    }
    $lines.Add(("  ${white}TOTAL${reset}      {0,14}" -f (Format-Amount $Plan.Total)))
    $lines.Add("")
    if (-not $Plan.HasTargets) {
        $lines.Add("  No targets set. Add them to pfpeek.config.json, then restart:")
        $lines.Add('    { "targets": { "EQTY": "80%", "MMKT": "20%" } }       by category')
        $lines.Add('    { "targets": { "XD9U.MI": "1234", "EXUS.MI": "40%" } }  by ticker')
    }
    else {
        $lines.Add("  Tolerance: ${white}$(Format-NumberLocalized $Tolerance 1)${reset} points. Actions exclude commissions and taxes.")
        if ($Plan.HasFixedTargets) { $lines.Add("  EUR targets are fixed; percentage targets use the total holdings value.") }
        elseif ($null -eq $Plan.MinimumContribution) { $lines.Add("  Something held has a target of 0: the targets cannot be reached without selling.") }
        else { $lines.Add("  New money needed to reach the targets without selling: EUR $(Format-Amount $Plan.MinimumContribution)") }
        if ($Contribution -gt 0) {
            $lines.Add("")
            $lines.Add("  Buy-only plan for EUR ${white}$(Format-Amount $Contribution)${reset}:")
            foreach ($row in ($Plan.Rows | Where-Object { $_.BuyOnly -ge 0.01 } | Sort-Object BuyOnly -Descending)) {
                $lines.Add(("    {0} {1}" -f (Format-AllocationKey -Key $row.Key -Mode $Plan.Mode), (Add-TrendColor ("buy EUR {0,12}" -f (Format-Amount $row.BuyOnly)) 1)))
            }
            if ($Plan.Unallocated -ge 0.01) { $lines.Add("    Unallocated: EUR $(Format-Amount $Plan.Unallocated)") }
        }
        else { $lines.Add("  Press ${white}C${reset} to see how to split new money without selling.") }
    }
    return , $lines.ToArray()
}

function Get-BenchmarkView {
    param([System.Collections.IDictionary]$Weights, [object[]]$Periods, $SameFlows, [double]$PortfolioValue, $PortfolioMwrr, [string[]]$ChartLines)

    $percent = {
        param($v)
        if ($null -eq $v) { return "N/A" }
        $p = [math]::Round($v * 100, 2) + 0.0
        $s = if ($p -gt 0) { "+" } else { "" }
        "$s$(Format-NumberLocalized $p 2)%"
    }
    # Sign after rounding, so that "0,00%" is not coloured.
    $returnCell = {
        param($v, [string]$Format = "{0}")
        $sign = if ($null -ne $v) { [math]::Round($v * 100, 2) }
        Add-TrendColor ($Format -f (& $percent $v)) $sign
    }
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("")
    if ($null -eq $Weights -or $Weights.Count -eq 0) {
        $lines.Add('  No benchmark set. Example for pfpeek.config.json: { "benchmark": "VWCE.MI" }')
        return , $lines.ToArray()
    }
    $lines.Add("  Benchmark: $([char]27)[97m" + (@($Weights.Keys | ForEach-Object { "$(Format-NumberLocalized $Weights[$_] 0)% $_" }) -join " + ") + "$([char]27)[0m")
    $lines.Add("")
    foreach ($line in $ChartLines) { $lines.Add($line) }
    if ($null -ne $ChartLines -and $ChartLines.Count -gt 0) { $lines.Add("") }
    if (@($Periods).Count -eq 0) {
        $lines.Add("  Not available: benchmark prices or transactions are missing (press H).")
        return , $lines.ToArray()
    }
    $lines.Add(("  {0,-6} {1,-12} {2,10} {3,10} {4,10}" -f "Period", "From", "Portfolio", "Benchmark", "Diff pts"))
    foreach ($row in $Periods) {
        $difference = "N/A"
        $points = $null
        if ($null -ne $row.Portfolio -and $null -ne $row.Benchmark) {
            $points = [math]::Round(($row.Portfolio - $row.Benchmark) * 100, 2) + 0.0
            $difference = $(if ($points -gt 0) { "+" } else { "" }) + (Format-NumberLocalized $points 2)
        }
        $lines.Add(("  {0,-6} {1,-12} {2} {3} {4}" -f $row.Period, $row.From.ToString('dd/MM/yyyy'), (& $returnCell $row.Portfolio "{0,10}"), (& $returnCell $row.Benchmark "{0,10}"), (Add-TrendColor ("{0,10}" -f $difference) $points)))
    }
    $lines.Add("")
    $lines.Add("  Returns are time-weighted (deposits and withdrawals neutralized) and not annualized.")
    if ($null -ne $SameFlows) {
        $lines.Add("")
        $lines.Add("  Same deposits and withdrawals invested in the benchmark:")
        $reset = "$([char]27)[0m"
        $benchmarkLabel = "$([char]27)[97mBenchmark value today:${reset}"
        $portfolioLabel = "$(Get-BenchmarkComparisonColor $PortfolioValue $SameFlows.Value)Your value today:${reset}"
        $lines.Add("    $benchmarkLabel EUR $(Format-Amount $SameFlows.Value)   MWRR $(& $returnCell $SameFlows.MWRR) annual")
        $lines.Add("    $portfolioLabel      EUR $(Format-Amount $PortfolioValue)   MWRR $(& $returnCell $PortfolioMwrr) annual")
        $gap = [math]::Round($PortfolioValue - $SameFlows.Value, 2)
        $lines.Add("    Difference:            $(Add-TrendColor "EUR $(Format-Amount $gap)" $gap)")
        $lines.Add("  Costs excluded from both; refunded costs remain in cash.")
    }
    return , $lines.ToArray()
}

if ($CoreOnly) { return }

$batchMode = $Once -or [bool]$Export
$script:batchMode = $batchMode

# --- SETTINGS FROM pfpeek.config.json (they override the values at the top of this file) ---
$scriptDirectory = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$targets = $null
$tolerancePoints = 2.0
$benchmarkWeights = [ordered]@{ "VWCE.MI" = 100.0 }
$exportFolder = $null
$configWarnings = @()
$configFile = if ($ConfigPath) { $ConfigPath } else { Join-Path $scriptDirectory "pfpeek.config.json" }
if ($ConfigPath -or (Test-Path -LiteralPath $configFile)) {
    try { $config = Import-PfPeekConfig -Path $configFile }
    catch {
        Stop-WithIssue -Title "The configuration file cannot be used" `
            -Cause "'$configFile': $($_.Exception.Message)" `
            -Fix "Correct the file, or delete it to use the settings at the top of pfpeek.ps1. Use double quotes, dot as decimal separator and double backslashes in paths." `
            -Example '{ "refreshMinutes": 10, "csvPath": "C:\\Data\\Movimenti.csv" }'
    }
    $configWarnings = $config.Warnings
    $s = $config.Settings
    if ($s.ContainsKey("csvPath")) { $csvPath = $s.csvPath; $configuredCsvPath = $s.csvPath }
    if ($s.ContainsKey("manualTransactionsCsv")) { $manualTransactionsCSV = $s.manualTransactionsCsv }
    if ($s.ContainsKey("useCsvPortfolio")) { $useCsvPortfolio = $s.useCsvPortfolio }
    if ($s.ContainsKey("tickerSuffix")) { $tickerSuffix = $s.tickerSuffix }
    if ($s.ContainsKey("manualAssets")) { $manualAssets = $s.manualAssets }
    if ($s.ContainsKey("assetsSorting")) { $assetsSorting = $s.assetsSorting }
    if ($s.ContainsKey("refreshMinutes")) { $refreshCountdown = $s.refreshMinutes }
    if ($s.ContainsKey("startDate")) { $startDateConfig = $s.startDate }
    if ($s.ContainsKey("logFolder")) { $logFolder = $s.logFolder }
    if ($s.ContainsKey("exportFolder")) { $exportFolder = $s.exportFolder }
    if ($s.ContainsKey("showValuesInTitle")) { $showValuesInTitle = $s.showValuesInTitle }
    if ($s.ContainsKey("hideAmounts")) { $script:hideAmounts = $s.hideAmounts }
    if ($s.ContainsKey("targets")) { $targets = $s.targets }
    if ($s.ContainsKey("tolerancePoints")) { $tolerancePoints = $s.tolerancePoints }
    if ($s.ContainsKey("contribution")) { $script:contribution = $s.contribution }
    if ($s.ContainsKey("benchmark")) { $benchmarkWeights = $s.benchmark }
    if ($s.ContainsKey("categoryOverrides")) { $script:categoryOverrides = $s.categoryOverrides }
}
$script:yahooCacheMinutes = $refreshCountdown
$yahooCachePath = Join-Path $scriptDirectory "pfpeek-yahoo-cache.xml"
Import-YahooResponseCache -Path $yahooCachePath

if ($batchMode) {
    # Unattended runs never wait for a resize: use at least the minimum size.
    $batchWidth = 120
    $batchHeight = 50
    try {
        if ($Host.UI.RawUI.WindowSize.Width -gt 0) {
            $batchWidth = $Host.UI.RawUI.WindowSize.Width
            $batchHeight = [math]::Max($batchHeight, $Host.UI.RawUI.WindowSize.Height)
        }
    }
    catch { Write-Verbose "No console window: using a default size." }
    if (-not $Once) { $batchHeight = 200 }
    $script:fixedDimensions = [pscustomobject]@{ Width = [math]::Max($minWidth, $batchWidth); Height = $batchHeight }
}

# --- MINIMUM CONSOLE SIZE CHECK ---
$consoleWidth = $minWidth
try {
    if ($Host.UI.RawUI.WindowSize.Width) { $consoleWidth = $Host.UI.RawUI.WindowSize.Width }
}
catch {
    if (-not $batchMode) { throw "Configuration error: pfpeek requires an interactive PowerShell host with console window dimensions. $_" }
}
if ($batchMode) { $consoleWidth = $script:fixedDimensions.Width }
if ($consoleWidth -lt $minWidth) {
    $startupSize = Get-ConsoleDimensions
    if ($null -eq $startupSize) { throw "Unable to determine console dimensions while waiting for a resize." }
    Show-ConsoleSizeWarning -RequiredWidth $minWidth -RequiredHeight $startupSize.Height
    $startupSize = Get-ConsoleDimensions
    if ($null -eq $startupSize) { throw "Unable to determine console dimensions after resizing." }
    $consoleWidth = $startupSize.Width
}

# --- LOG FOLDER WRITE ACCESS CHECK ---
$targetLogDir = if ($null -ne $logFolder -and $logFolder.Trim() -ne "") {
    $logFolder
}
else {
    if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
}

if (-not (Test-Path $targetLogDir)) {
    try {
        [void][System.IO.Directory]::CreateDirectory($targetLogDir)
    }
    catch {
        Stop-WithIssue -Title "The log folder cannot be created" `
            -Cause "Creating '$targetLogDir' failed: $($_.Exception.Message)" `
            -Fix "Set `$logFolder at the top of pfpeek.ps1 to a folder you can write to, or leave it `$null to use the script folder." `
            -Example '$logFolder = $env:TEMP'
    }
}

try {
    $testFile = Join-Path $targetLogDir ([System.IO.Path]::GetRandomFileName())
    [System.IO.File]::WriteAllText($testFile, "test")
    [System.IO.File]::Delete($testFile)
}
catch {
    Stop-WithIssue -Title "The log folder is not writable" `
        -Cause "pfpeek cannot write files in '$targetLogDir': $($_.Exception.Message)" `
        -Fix "Give your user write permission on the folder, or set `$logFolder at the top of pfpeek.ps1 to another folder." `
        -Example '$logFolder = $env:TEMP'
}

# --- PROGRESS TRACKING ---
function Show-Progress {
    param (
        [int]$Current,
        [int]$Total,
        [string]$Activity = "Processing",
        [string]$Highlight = $null
    )

    if ($Total -le 0) { return }

    $percentComplete = [int][math]::Min(100, [math]::Max(0, ($Current / $Total) * 100))
    $status = "$Current/$Total"
    if ($Highlight) { $status += " $Highlight" }

    Write-Progress -Id 1 -Activity $Activity -Status $status -PercentComplete $percentComplete
    if ($Current -ge $Total) {
        Write-Progress -Id 1 -Activity $Activity -Completed
    }
}

# Auto-incrementing wrapper around Show-Progress: keeps step numbering sequential
# and lets us report more granular, descriptive sub-steps as they actually happen.
# $Highlight (optional) is appended to the activity text in white, e.g. a filename.
function Step-Progress ($Activity, $Highlight = $null) {
    $script:currentStep++
    Show-Progress $script:currentStep $totalSteps $Activity $Highlight
}

# --- STEP 1: INITIALIZING & PREREQUISITES CHECK ---
$totalSteps = 3
$script:currentStep = 0

# 1. PowerShell Version Check (Requires PS 5.1+, works on both Windows PowerShell and PowerShell 7+)
Set-ClassicProgressView
Step-Progress "Checking PowerShell version"
$psVer = $PSVersionTable.PSVersion
if ($psVer.Major -lt 5 -or ($psVer.Major -eq 5 -and $psVer.Minor -lt 1)) {
    Stop-WithIssue -Title "This PowerShell version is too old" `
        -Cause "You are running PowerShell $psVer; pfpeek requires 5.1 or later." `
        -Fix "Install the latest PowerShell and run the script with it." `
        -Example "winget install Microsoft.PowerShell`npwsh -File .\pfpeek.ps1"
}

# $IsWindows exists only on PowerShell 6+ (Core). On Windows PowerShell 5.1 ("Desktop" edition)
# it is always Windows, since that edition only runs on Windows.
$IsWindowsHost = if ($PSVersionTable.PSEdition -eq 'Desktop') { $true } else { $IsWindows }

# 2. Console Color / ANSI Escape Sequences Support Check
Step-Progress "Enabling console colors (ANSI)"
if ($IsWindowsHost) {
    $MemberSignature = '[DllImport("kernel32.dll", SetLastError=true)] public static extern IntPtr GetStdHandle(int nStdHandle);' +
    '[DllImport("kernel32.dll", SetLastError=true)] public static extern bool GetConsoleMode(IntPtr hConsoleHandle, out uint lpMode);' +
    '[DllImport("kernel32.dll", SetLastError=true)] public static extern bool SetConsoleMode(IntPtr hConsoleHandle, uint dwMode);'
    $Type = "Win32.Win32Console" -as [type]
    if (-not $Type) {
        $Type = Add-Type -MemberDefinition $MemberSignature -Name "Win32Console" -Namespace "Win32" -PassThru
    }
    $StdOutHandle = $Type::GetStdHandle(-11) # STD_OUTPUT_HANDLE
    $Mode = 0
    if ($Type::GetConsoleMode($StdOutHandle, [ref]$Mode)) {
        $Mode = $Mode -bor 4 # ENABLE_VIRTUAL_TERMINAL_PROCESSING
        if (-not $Type::SetConsoleMode($StdOutHandle, $Mode)) {
            Write-Warning "WARNING: Failed to enable Virtual Terminal Processing (ANSI colors might not render correctly)."
            Write-Warning "Please use Windows Terminal for the best visual experience: https://aka.ms/terminal"
        }
    }
}

# 3. Braille Character & UTF-8 Console Output Encoding Check
Step-Progress "Checking UTF-8 / Braille rendering support"
try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    $testBraille = [char]0x28FF
    if ([string]::IsNullOrEmpty($testBraille) -or $testBraille -eq '?') {
        throw "Failed to map Braille Unicode range."
    }
}
catch {
    Stop-WithIssue -Title "The console cannot display the charts" `
        -Cause "UTF-8 / Braille output could not be enabled: $($_.Exception.Message)" `
        -Fix "Use Windows Terminal (https://aka.ms/terminal) or choose a TrueType font with Braille characters, such as Cascadia Code (https://www.nerdfonts.com)." `
        -Example "Windows Terminal > Settings > Profile > Appearance > Font face: Cascadia Code"
}

# --------------------------------------------------

$script:exportDirectory = if ($exportFolder) { $exportFolder } else { Join-Path $targetLogDir "exported" }
$batchExitCode = 0

$originalTitle = $null
try { $originalTitle = $Host.UI.RawUI.WindowTitle } catch { }
Set-AppTitle "pfpeek $([char]::ConvertFromUtf32(0x26AA)) loading..."

# finally restores the window title, also on Ctrl+C.
try {
while ($true) {
    if ($script:manualRefreshRequested) {
        Reset-YahooCacheForManualRefresh -Path $yahooCachePath
        $script:manualRefreshRequested = $false
    }
    # Nothing to rewrite before the first report: the console still shows the user's own text.
    if (-not $batchMode -and $script:renderedTitle) { Set-RefreshCountdownDisplay -Clear }

    # Reset progress for each refresh cycle; startup prerequisites run only once.
    $totalSteps = if ($useCsvPortfolio) { 8 } else { 5 }
    $script:currentStep = 0

    # Re-read dimensions in case the console was resized while the script was waiting.
    try {
        if ($batchMode) { $consoleWidth = $script:fixedDimensions.Width }
        elseif ($Host.UI.RawUI.WindowSize.Width) { $consoleWidth = $Host.UI.RawUI.WindowSize.Width }
    }
    catch {
        Stop-WithIssue -Title "The console size cannot be read" `
            -Cause "pfpeek needs an interactive console window: $($_.Exception.Message)" `
            -Fix "Run the script in Windows Terminal or a PowerShell console, not in ISE or with redirected output." `
            -Example "pwsh -File .\pfpeek.ps1"
    }
    if ($consoleWidth -lt $minWidth) {
        $currentSize = Get-ConsoleDimensions
        if ($null -eq $currentSize) { throw "Unable to determine console dimensions while waiting for a resize." }
        Show-ConsoleSizeWarning -RequiredWidth $minWidth -RequiredHeight $currentSize.Height
        continue
    }

    Clear-DataIssues
    if (@($configWarnings).Count -gt 0) {
        Add-DataIssue -Key "config" -Title "Some settings in the configuration file are ignored" `
            -Cause (@($configWarnings | ForEach-Object { "- $_" }) -join "`n") `
            -Effect "The values at the top of pfpeek.ps1 (or the defaults) are used instead." `
            -Fix "Correct $configFile and restart pfpeek. pfpeek.config.sample.json shows every setting." `
            -Example '{ "targets": { "EQTY": 80, "MMKT": 20 }, "benchmark": { "VWCE.MI": 80, "XEON.MI": 20 } }'
    }

    # --- STEP 2: BUILD PORTFOLIO (FROM CSV OR MANUAL) ---
    $positions = @{}
    $closedTickers = @()
    $cashHistory = @()
    $cashflows = @()
    $qtyHistory = @{}
    $manualOnlyTickers = @()
    $currentCashValue = 0.0
    $returnsHaveCompleteTransactions = $false
    if ($useCsvPortfolio) {
        Step-Progress "Locating Directa CSV export file"

        $searchDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
        $manualCsvPath = if (-not [string]::IsNullOrWhiteSpace($manualTransactionsCSV)) {
            $manualTransactionsCSV
        } else {
            Join-Path $searchDir "movimentiAggiuntivi.csv"
        }
        try {
            $csvPath = Resolve-DirectaCsvPath -ConfiguredPath $configuredCsvPath -SearchDirectory $searchDir -AdditionalTransactionsPath $manualCsvPath
        }
        catch {
            Stop-WithIssue -Title "No Directa transactions file found" `
                -Cause "$($_.Exception.Message)" `
                -Fix "Download the 'Movimenti' CSV from Directa into '$searchDir', or set `$csvPath to its full path. To work without a CSV, set `$useCsvPortfolio = `$false and fill `$manualAssets." `
                -Example '$csvPath = "C:\Users\me\Downloads\Movimenti_J1234_20-7-2026.csv"'
        }
        if (-not (Test-Path $csvPath)) {
            Stop-WithIssue -Title "The configured CSV file does not exist" `
                -Cause "`$csvPath points to '$csvPath', which was not found." `
                -Fix "Correct `$csvPath at the top of pfpeek.ps1, or set it to `$null to pick the newest Movimenti*.csv automatically." `
                -Example '$csvPath = $null'
        }
        if ([string]::Equals([System.IO.Path]::GetFullPath($csvPath), [System.IO.Path]::GetFullPath($manualCsvPath), [System.StringComparison]::OrdinalIgnoreCase)) {
            Stop-WithIssue -Title "The same CSV is used twice" `
                -Cause "Both the Directa export and the additional-transactions file point to '$csvPath'." `
                -Fix "Use two different files: `$csvPath for the Directa export, `$manualTransactionsCSV (or movimentiAggiuntivi.csv) for your extra rows." `
                -Example '$manualTransactionsCSV = ""'
        }

        $csvRowExample = "Data operazione;Data valuta;Tipo operazione;Ticker;Isin;Protocollo;Descrizione;Quantità;Importo euro;Importo Divisa;Divisa;Riferimento ordine`n03-08-2024;06-08-2024;Acquisto;VWCE;IE00BK5BQT80;;Buy;2;-240,00;;EUR;"

        Step-Progress "Parsing CSV transactions" (Split-Path $csvPath -Leaf)

        try {
            $movimenti = ConvertFrom-DirectaCsvLines -Lines @(Get-Content -Path $csvPath -Encoding UTF8) -Path $csvPath
        }
        catch {
            Stop-WithIssue -Title "The Directa CSV cannot be read" `
                -Cause "$($_.Exception.Message)" `
                -Fix "Download the 'Movimenti' export again from Directa, or correct the indicated row. Dates are dd-MM-yyyy and numbers use a comma as decimal separator." `
                -Example $csvRowExample
        }

        # 3b. Locate (or create) the manual transactions CSV, and merge its rows in.
        # Same column layout/format/delimiter as the Directa export, so it's parsed
        # with the exact same $csvHeaderFields and flows through the same aggregation
        # logic below as the CSV-sourced movimenti.
        if (-not (Test-Path $manualCsvPath)) {
            try {
                # Same header text as the Directa export, so the file can also be
                # opened/edited/appended to with the same conventions as a "real" one.
                $manualCsvHeaderLine = "Data operazione;Data valuta;Tipo operazione;Ticker;Isin;Protocollo;Descrizione;Quantità;Importo euro;Importo Divisa;Divisa;Riferimento ordine"
                $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
                [System.IO.File]::WriteAllText($manualCsvPath, "$manualCsvHeaderLine`r`n", $utf8NoBom)
            }
            catch {
                Stop-WithIssue -Title "The additional-transactions file cannot be created" `
                    -Cause "Creating '$manualCsvPath' failed: $($_.Exception.Message)" `
                    -Fix "Check the folder permissions, or set `$manualTransactionsCSV to a writable path." `
                    -Example '$manualTransactionsCSV = "C:\Users\me\Documents\movimentiAggiuntivi.csv"'
            }
        }

        try {
            $manualTransactions = ConvertFrom-DirectaCsvLines `
                -Lines @(Get-Content -Path $manualCsvPath -Encoding UTF8) `
                -Path $manualCsvPath `
                -NormalizeDateSeparators
        }
        catch {
            Stop-WithIssue -Title "Your additional-transactions CSV has a wrong row" `
                -Cause "$($_.Exception.Message)" `
                -Fix "Correct the indicated row. It needs the same columns as the Directa export, separated by ';', dates dd-MM-yyyy and a comma as decimal separator." `
                -Example $csvRowExample
        }
        if ($manualTransactions.Count -gt 0) { $movimenti = @($movimenti) + @($manualTransactions) }

        Step-Progress "Aggregating portfolio positions"

        # Commissions are reported separately because the CSV does not reliably
        # identify whether a commission belongs to a purchase or a sale.
        try {
            $positions = Get-PortfolioPositions -Transactions $movimenti
        }
        catch {
            Stop-WithIssue -Title "Your trades are inconsistent" `
                -Cause "$($_.Exception.Message)" `
                -Fix "A sale usually fails because the matching purchase is missing (for example bought before the export period, or transferred from another broker). Add that purchase to movimentiAggiuntivi.csv with an earlier date." `
                -Example $csvRowExample
        }

        # 5. Build $assets from CSV positions
        $assets = @()
        foreach ($ticker in $positions.Keys) {
            $p = $positions[$ticker]
            if ($p.Qty -le 0) { continue }
            $avgCost = $p.Cost / [double]$p.Qty
            $assets += @{
                Ticker  = Get-YahooTicker -Ticker $ticker -Suffix $tickerSuffix
                RawTicker = $ticker
                AvgCost = $avgCost
                Qty     = $p.Qty
            }
        }

        # 6. Also consider the assets specified in $manualAssets, adding any ticker not
        # already present from the CSV (a ticker already held is left as reconstructed
        # from the CSV transactions, which is the more accurate/up-to-date source).
        $csvTickersSet = @{}
        $manualOnlyTickers = [System.Collections.Generic.List[string]]::new()
        foreach ($a in $assets) { $csvTickersSet[$a.Ticker] = $true }
        foreach ($manualAsset in $manualAssets) {
            if (-not $csvTickersSet.ContainsKey($manualAsset.Ticker)) {
                $assets += @{ Ticker = $manualAsset.Ticker; AvgCost = $manualAsset.AvgCost; Qty = $manualAsset.Qty }
                $csvTickersSet[$manualAsset.Ticker] = $true
                $manualOnlyTickers.Add($manualAsset.Ticker)
            }
        }

        if ($assets.Count -eq 0) {
            Stop-WithIssue -Title "There is nothing to show" `
                -Cause "All positions in '$csvPath' are closed (or there are no trades), and `$manualAssets adds none." `
                -Fix "Check that the CSV is your latest export, or add holdings to `$manualAssets." `
                -Example '$manualAssets = @( @{ Ticker = "VWCE.MI"; AvgCost = 120.50; Qty = 10 } )'
        }
    }
    else {
        Step-Progress "Loading manual portfolio configuration"
        $assets = @($manualAssets | ForEach-Object { @{ Ticker = $_.Ticker; AvgCost = $_.AvgCost; Qty = $_.Qty } })
    }

    foreach ($asset in $assets) {
        $quantity = [double]$asset.Qty
        $averageCost = [double]$asset.AvgCost
        if ([string]::IsNullOrWhiteSpace([string]$asset.Ticker) -or
            $quantity -le 0 -or $averageCost -lt 0 -or [double]::IsNaN($quantity) -or [double]::IsInfinity($quantity) -or
            [double]::IsNaN($averageCost) -or [double]::IsInfinity($averageCost)) {
            Stop-WithIssue -Title "A portfolio entry is invalid" `
                -Cause "Entry with ticker '$($asset.Ticker)' has quantity '$($asset.Qty)' and average cost '$($asset.AvgCost)'." `
                -Fix "Every entry in `$manualAssets needs a ticker, a positive quantity and a non-negative average cost (dot as decimal separator)." `
                -Example '@{ Ticker = "BTC-USD"; AvgCost = 91755.98; Qty = 0.001197 }'
        }
    }

    # 7. Sort $assets according to the $assetsSorting sequence (not $manualAssets, which is
    # only the static/extra portfolio definition). Tickers not listed in $assetsSorting are
    # placed at the bottom, in their original (CSV aggregation / manual list) order.
    $sortingOrderMap = @{}
    for ($i = 0; $i -lt $assetsSorting.Count; $i++) {
        $sortingOrderMap[$assetsSorting[$i]] = $i
    }
    $assets = @($assets | Sort-Object -Property @{ Expression = {
                if ($sortingOrderMap.ContainsKey($_.Ticker)) { $sortingOrderMap[$_.Ticker] } else { 99999 }
            } 
        })



    # --- PORTFOLIO METRICS (available only when using Directa CSV export) ---
    $csvMetricsAvailable = $useCsvPortfolio
    if ($csvMetricsAvailable) {
        Step-Progress "Computing portfolio metrics"

        $transactionSummary = Get-TransactionSummary -Transactions $movimenti
        $buyCount = $transactionSummary.BuyCount
        $sellCount = $transactionSummary.SellCount
        $totalCommissions = [math]::Abs($transactionSummary.Commissions)
        $totalStampDuty = [math]::Abs($transactionSummary.StampDuty)
        $totalWithholdingTaxes = [math]::Abs($transactionSummary.WithholdingTaxes)
        $totalExpensesSustained = $totalCommissions + $totalStampDuty + $totalWithholdingTaxes

        $totalDeposited = $transactionSummary.Deposited
        $totalWithdrawn = [math]::Abs($transactionSummary.Withdrawn)

        $totalTickersTraded = $positions.Keys.Count
        $totalOpenPositions = $assets.Count
        $totalClosedPositions = @($positions.Keys | Where-Object { $positions[$_].BoughtQty -gt 0 -and $positions[$_].Qty -eq 0 }).Count

        $totalRealizedGain = 0.0
        foreach ($ticker in $positions.Keys) {
            $totalRealizedGain += $positions[$ticker].RealizedGain
        }

        $buyDates = [System.Collections.Generic.List[datetime]]::new()
        $allTradeDates = [System.Collections.Generic.List[datetime]]::new()
        foreach ($m in $movimenti) {
            if ($m.TipoOperazione -eq 'Acquisto' -or $m.TipoOperazione -eq 'Vendita') {
                $d = [DateTime]::MinValue
                if ([DateTime]::TryParseExact($m.DataOperazione, "dd-MM-yyyy", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) {
                    $allTradeDates.Add($d)
                    if ($m.TipoOperazione -eq 'Acquisto') { $buyDates.Add($d) }
                }
            }
        }
    
        if ($startDateConfig) {
            $parsedStartDate = [DateTime]::MinValue
            $startDateNormalized = $startDateConfig.Replace('/', '-')
            if ([DateTime]::TryParseExact($startDateNormalized, "dd-MM-yyyy", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsedStartDate)) {
                $firstInvestmentDate = $parsedStartDate
            }
            else {
                $firstInvestmentDate = if ($buyDates.Count -gt 0) { ($buyDates | Sort-Object)[0] } else { $null }
            }
        }
        else {
            $firstInvestmentDate = if ($buyDates.Count -gt 0) { ($buyDates | Sort-Object)[0] } else { $null }
        }
        $latestTradeDate = if ($allTradeDates.Count -gt 0) { ($allTradeDates | Sort-Object -Descending)[0] } else { $null }

        # Align $startDateConfig with the oldest transaction found in the CSV when left
        # empty, so the "since" chart/metrics always match the actual investment history.
        if (-not $startDateConfig -and $firstInvestmentDate) {
            $startDateConfig = $firstInvestmentDate.ToString('dd/MM/yyyy')
        }

        # 1. Breakdown investment duration into "y M d", "M d", or "d"
        $investmentDurationFormatted = "0d"
        if ($firstInvestmentDate) {
            $todayDate = [DateTime]::Today
            if ($todayDate -ge $firstInvestmentDate) {
                $years = $todayDate.Year - $firstInvestmentDate.Year
                $months = $todayDate.Month - $firstInvestmentDate.Month
                $days = $todayDate.Day - $firstInvestmentDate.Day

                if ($days -lt 0) {
                    $months--
                    $prevMonth = $todayDate.AddMonths(-1)
                    $days += [DateTime]::DaysInMonth($prevMonth.Year, $prevMonth.Month)
                }
                if ($months -lt 0) {
                    $years--
                    $months += 12
                }

                if ($years -gt 0) {
                    $investmentDurationFormatted = "${years}y ${months}m ${days}d"
                }
                elseif ($firstInvestmentDate.Year -lt $todayDate.Year -or $months -gt 0) {
                    $investmentDurationFormatted = "${months}m ${days}d"
                }
                else {
                    $investmentDurationFormatted = "${days}d"
                }
            }
        }

        # ============================================================
        # CORRECTED CASHFLOW EXTRACTION FOR MWRR
        # ============================================================
        # IMPORTANT: Cash flows are from the INVESTOR's perspective:
        #   - Deposits (Conferimenti): NEGATIVE (money leaves investor)
        #   - Withdrawals (Prelievi): POSITIVE (money returns to investor)
        #   - Costs are internal: reflected in cash, not extra investor flows.
        #   - Final value includes holdings and remaining cash.
        # ============================================================
        $cashflows = New-Object System.Collections.Generic.List[PSCustomObject]

        foreach ($m in $movimenti) {
            $d = [DateTime]::MinValue
            if (-not [DateTime]::TryParseExact($m.DataOperazione, "dd-MM-yyyy", 
                    [System.Globalization.CultureInfo]::InvariantCulture, 
                    [System.Globalization.DateTimeStyles]::None, [ref]$d)) { 
                continue 
            }
        
            $amount = ConvertTo-ItalianDouble $m.ImportoEuro
        
            switch -Wildcard ($m.TipoOperazione) {
                # NEGATIVE: money OUT from investor (deposits into portfolio)
                # Type "External": true external flow between investor and portfolio.
                "Conferimento con bonifico" {
                    $cashflows.Add([PSCustomObject]@{ Date = $d; Amount = - [math]::Abs($amount); Type = "External" })
                }
                # POSITIVE: money IN to investor (withdrawals from portfolio)
                # Type "External": true external flow between investor and portfolio.
                "Prelievo bonifico" {
                    $cashflows.Add([PSCustomObject]@{ Date = $d; Amount = [math]::Abs($amount); Type = "External" })
                }
                # NEGATIVE: costs (fees, stamp duty, taxes)
                # Type "Cost": money leaves the account directly (not a deposit into
                # it), so for TWRR it must NOT be sign-flipped like an external flow.
                "Commissioni" {
                    $cashflows.Add([PSCustomObject]@{ Date = $d; Amount = - [math]::Abs($amount); Type = "Cost" })
                }
                "Bollo portafoglio titoli*" {
                    $cashflows.Add([PSCustomObject]@{ Date = $d; Amount = - [math]::Abs($amount); Type = "Cost" })
                }
                "Rit. etf" {
                    $cashflows.Add([PSCustomObject]@{ Date = $d; Amount = - [math]::Abs($amount); Type = "Cost" })
                }
                # INTERNAL OPERATIONS (no net cash impact - excluded from XIRR)
                "Acquisto" { continue }
                "Vendita" { continue }
                default { continue }
            }
        }

        # Sort cashflows by date
        $cashflows = [System.Collections.Generic.List[PSCustomObject]]($cashflows | Sort-Object Date)

        # Quantity-history for every raw CSV ticker (needed to reconstruct true
        # historical position sizes for TWRR - see Get-TwrrRobust above), and the
        # list of tickers that have since been FULLY closed out (sold to zero) but
        # still need their own historical price series fetched, since they
        # contributed real value to the portfolio for part of the period and are
        # NOT included in $assets (which only holds currently open positions).
        $qtyHistory = Get-QtyHistory $movimenti
        $cashHistory = Get-CashHistory $movimenti
        $inferredCash = @($cashHistory | Where-Object { $_.Inferred }).Count -gt 0
        $unsupportedOperations = @($movimenti | Where-Object {
                $_.TipoOperazione -notin @("Acquisto", "Vendita", "Commissioni", "Rit. etf", "Conferimento con bonifico", "Prelievo bonifico") -and
                $_.TipoOperazione -notlike "Bollo portafoglio titoli*"
            })
        $negativeDailyCash = $false
        for ($i = 0; $i -lt $cashHistory.Count; $i++) {
            if (($i -eq $cashHistory.Count - 1 -or $cashHistory[$i + 1].DateUnix -ne $cashHistory[$i].DateUnix) -and $cashHistory[$i].Balance -lt -0.01) {
                $negativeDailyCash = $true
                break
            }
        }
        $returnsHaveCompleteTransactions = -not $inferredCash -and -not $negativeDailyCash -and $unsupportedOperations.Count -eq 0
        Add-TransactionHistoryIssues -CashHistory $cashHistory -UnsupportedOperations $unsupportedOperations -ExtraCsvPath $manualCsvPath
        $closedTickers = @($positions.Keys | Where-Object { $positions[$_].Qty -eq 0 -and $positions[$_].BoughtQty -gt 0 } | ForEach-Object { Get-YahooTicker -Ticker $_ -Suffix $tickerSuffix })
        # ============================================================
    }



    # 2. ROBUST PARSING OF CONFIG DATE
    $dateParsed = [DateTime]::MinValue
    if (-not [DateTime]::TryParseExact($startDateConfig, "dd/MM/yyyy", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$dateParsed)) {
        Stop-WithIssue -Title "The start date is not valid" `
            -Cause "`$startDateConfig is '$startDateConfig'; the expected format is dd/MM/yyyy." `
            -Fix "Correct `$startDateConfig at the top of pfpeek.ps1, or leave it empty to use your first purchase date." `
            -Example '$startDateConfig = "03/08/2024"'
    }
    $customStartUnix = (New-Object DateTimeOffset ($dateParsed)).ToUnixTimeSeconds()
    $historyStartUnix = if ($useCsvPortfolio -and $cashHistory.Count -gt 0) {
        [long][math]::Min($customStartUnix, [long]$cashHistory[0].DateUnix)
    } else { $customStartUnix }
    $nowUnix = (New-Object DateTimeOffset ([DateTime]::UtcNow)).ToUnixTimeSeconds()

    $tickers = (@($assets | ForEach-Object { [uri]::EscapeDataString($_.Ticker) })) -join ","

    # Initialize web session
    $userAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    if ($null -eq $script:yahooWebSession) {
        $script:yahooWebSession = New-Object Microsoft.PowerShell.Commands.WebRequestSession
        $script:yahooWebSession.Headers.Add("User-Agent", $userAgent)
    }
    $webSession = $script:yahooWebSession

    # --- DATA INTERPOLATION FUNCTION (Simplified Linear Interpolation) ---
    function Invoke-InterpolateData ($originalValues, $targetSize) {
        if ($originalValues.Count -lt 2) {
            return , ([double]$originalValues[0]) * $targetSize
        }
    
        $interpolated = [double[]]::new($targetSize)
        $origCount = $originalValues.Count

        for ($i = 0; $i -lt $targetSize; $i++) {
            # NOTE: $i/$targetSize/$origCount are all [int]. When the division below
            # comes out exact (e.g. at i=0 or i=targetSize-1), PowerShell keeps the
            # result as [int] instead of promoting it to [double]. [math]::Floor()/
            # ::Ceiling() are then called with an ambiguous Int32 argument and, per a
            # known PowerShell overload-resolution quirk, silently pick the [decimal]
            # overload instead of the [double] one - poisoning $weight as [decimal].
            # Multiplying that decimal $weight by a [double] delta later then throws
            # "Value was either too large or too small for a Decimal" whenever the
            # delta is huge/NaN/Infinity. Forcing every step to explicit [double]
            # avoids the ambiguous overload entirely, so no decimal ever appears here.
            $percent = [double]$i / [double]($targetSize - 1)
            $exactIdx = $percent * [double]($origCount - 1)

            $lowIdx = [int][math]::Floor([double]$exactIdx)
            $highIdx = [int][math]::Ceiling([double]$exactIdx)
            $weight = [double]$exactIdx - [double]$lowIdx

            $lowVal = [double]$originalValues[$lowIdx]
            $highVal = [double]$originalValues[$highIdx]

            $interpolated[$i] = $lowVal + ($highVal - $lowVal) * $weight
        }
        return $interpolated
    }

    # --- BRAILLE SPARKLINE CHART GENERATOR ---
    function Get-BrailleSparkline ($values, $height = 10, $targetWidth, $visibleRatio = $null, [switch]$Filled) {
        # Beyond plain type-filtering, floating-point NaN/Infinity values (e.g. gaps
        # in historical price data) must also be dropped here: they are still a
        # [valueType] so the old filter let them through, and once inside they
        # propagate through interpolation/min/max/normalization until [math]::Round()
        # tries to cast a NaN to [Int32] and crashes. Filtering them out here means
        # the sparkline simply skips/interpolates over the gap instead of crashing.
        $validValues = @($values | Where-Object {
                if ($_ -isnot [valueType]) { return $false }
                if ($_ -is [double] -or $_ -is [single]) {
                    return -not ([double]::IsNaN($_) -or [double]::IsInfinity($_))
                }
                return $true
            })
        if ($validValues.Count -eq 0) { return "  [No data available to render chart]" }

        $logicalWidth = $targetWidth * 2
    
        $colsToPlot = $logicalWidth
        if ($null -ne $visibleRatio) {
            $colsToPlot = [int][math]::Round($visibleRatio * $logicalWidth)
            if ($colsToPlot -lt 2) { $colsToPlot = 2 }
            if ($colsToPlot -gt $logicalWidth) { $colsToPlot = $logicalWidth }
        }

        $resizedValues = Invoke-InterpolateData -originalValues $validValues -targetSize $colsToPlot

        $min = ($resizedValues | Measure-Object -Minimum).Minimum
        $max = ($resizedValues | Measure-Object -Maximum).Maximum
        $range = $max - $min
        if ($range -eq 0) { $range = 1 }

        $gridHeight = [int]($height * 4)
        $grid = [byte[]]::new($gridHeight * $logicalWidth)

        for ($col = 0; $col -lt $colsToPlot; $col++) {
            $norm = ([double]$resizedValues[$col] - [double]$min) / [double]$range
            # Defensive clamp: guards against any residual NaN/Infinity slipping
            # through (e.g. from an extreme overflow during interpolation) so
            # [math]::Round() never receives a value it can't cast to [Int32].
            if ([double]::IsNaN($norm) -or [double]::IsInfinity($norm)) { $norm = 0.5 }
            $targetY = [int][math]::Round($norm * ($gridHeight - 1))
        
            if ($Filled) {
                for ($row = 0; $row -le $targetY; $row++) {
                    $grid[$row * $logicalWidth + $col] = 1
                }
            }
            else {
                $grid[$targetY * $logicalWidth + $col] = 1
            }
        }

        $brailleRows = [string[]]::new($height)
        for ($r = ($height - 1); $r -ge 0; $r--) {
            $sb = [System.Text.StringBuilder]::new($targetWidth)
            $idx0 = $r * 4
            $idx1 = $r * 4 + 1
            $idx2 = $r * 4 + 2
            $idx3 = $r * 4 + 3

            for ($c = 0; $c -lt $logicalWidth; $c += 2) {
                $c1 = $c
                $c2 = $c + 1

                $p1 = if ($grid[$idx3 * $logicalWidth + $c1] -eq 1) { 1 } else { 0 }
                $p2 = if ($grid[$idx2 * $logicalWidth + $c1] -eq 1) { 2 } else { 0 }
                $p3 = if ($grid[$idx1 * $logicalWidth + $c1] -eq 1) { 4 } else { 0 }
                $p4 = if ($grid[$idx3 * $logicalWidth + $c2] -eq 1) { 8 } else { 0 }
                $p5 = if ($grid[$idx2 * $logicalWidth + $c2] -eq 1) { 16 } else { 0 }
                $p6 = if ($grid[$idx1 * $logicalWidth + $c2] -eq 1) { 32 } else { 0 }
                $p7 = if ($grid[$idx0 * $logicalWidth + $c1] -eq 1) { 64 } else { 0 }
                $p8 = if ($grid[$idx0 * $logicalWidth + $c2] -eq 1) { 128 } else { 0 }

                $codeOffset = $p1 + $p2 + $p3 + $p4 + $p5 + $p6 + $p7 + $p8
                $null = $sb.Append([char](0x2800 + $codeOffset))
            }
            $brailleRows[($height - 1) - $r] = $sb.ToString()
        }
        return $brailleRows
    }

    # --- TIMELINE GENERATORS ---
    function Get-TimelineRow ($timestamps, $targetWidth) {
        if ($null -eq $timestamps -or $timestamps.Count -lt 2) { return " " * $targetWidth }
        $origCount = $timestamps.Count
        $timelineChars = [char[]](" " * $targetWidth)
        $useMonth = $targetWidth -ge 60

        for ($origIdx = 0; $origIdx -lt $origCount; $origIdx++) {
            $epoch = New-Object DateTime 1970, 1, 1, 0, 0, 0, ([DateTimeKind]::Utc)
            $date = $epoch.AddSeconds($timestamps[$origIdx]).ToLocalTime()

            if ($date.DayOfWeek -eq [DayOfWeek]::Monday) {
                $percent = $origIdx / ($origCount - 1)
                $consoleX = [int][math]::Round($percent * ($targetWidth - 1))

                $dayStr = if ($useMonth) { "$($date.Day)/$($date.Month)" } else { $date.Day.ToString() }
                $len = $dayStr.Length
                $startPos = [math]::Max(0, $consoleX - [int]($len / 2))
            
                if ($startPos + $len -le $targetWidth) {
                    $canWrite = $true
                    for ($k = 0; $k -lt $len; $k++) {
                        if ($timelineChars[$startPos + $k] -ne ' ') { $canWrite = $false; break }
                    }
                    if ($canWrite) {
                        for ($k = 0; $k -lt $len; $k++) { $timelineChars[$startPos + $k] = $dayStr[$k] }
                    }
                }
            }
        }
        return -join $timelineChars
    }

    function Get-IntradayTimelineRow ($targetWidth) {
        $timelineChars = [char[]](" " * $targetWidth)
        $layout = Get-IntradayTimelineLayout -TargetWidth $targetWidth
        foreach ($point in $layout.Labels) {
            $canWrite = $true
            for ($k = 0; $k -lt $point.Label.Length; $k++) {
                if ($timelineChars[$point.Start + $k] -ne ' ') { $canWrite = $false; break }
            }
            if ($canWrite) {
                for ($k = 0; $k -lt $point.Label.Length; $k++) { $timelineChars[$point.Start + $k] = $point.Label[$k] }
            }
        }
        return -join $timelineChars
    }

    function Get-YearlyTimelineRow ($timestamps, $targetWidth) {
        if ($null -eq $timestamps -or $timestamps.Count -lt 2) { return " " * $targetWidth }

        $timelineChars = [char[]](" " * $targetWidth)
        $epoch = New-Object DateTime 1970, 1, 1, 0, 0, 0, ([DateTimeKind]::Utc)
    
        $monthlyPoints = New-Object System.Collections.Generic.List[PSCustomObject]
        $lastMonthKey = ""

        for ($i = 0; $i -lt $timestamps.Count; $i++) {
            $date = $epoch.AddSeconds($timestamps[$i]).ToLocalTime()
            $monthKey = $date.ToString("MM/yy")
            if ($monthKey -ne $lastMonthKey) {
                $monthlyPoints.Add([PSCustomObject]@{ Index = $i; Label = $monthKey })
                $lastMonthKey = $monthKey
            }
        }

        if ($monthlyPoints.Count -eq 0) { return " " * $targetWidth }

        $requiredSpace = 8
        $maxLabelsAllowed = [math]::Max(1, [int][math]::Floor($targetWidth / $requiredSpace))
        $step = if ($monthlyPoints.Count -gt $maxLabelsAllowed) { [int][math]::Ceiling($monthlyPoints.Count / $maxLabelsAllowed) } else { 1 }

        for ($idx = 0; $idx -lt $monthlyPoints.Count; $idx += $step) {
            $point = $monthlyPoints[$idx]
            $percent = $point.Index / ($timestamps.Count - 1)
            $consoleX = [int][math]::Round($percent * ($targetWidth - 1))
        
            $lbl = $point.Label
            $startPos = [math]::Max(0, $consoleX - [int]($lbl.Length / 2))
            if ($startPos + $lbl.Length -gt $targetWidth) { $startPos = $targetWidth - $lbl.Length }

            $canWrite = $true
            for ($k = 0; $k -lt $lbl.Length; $k++) {
                if ($timelineChars[$startPos + $k] -ne ' ') { $canWrite = $false; break }
            }
            if ($canWrite) {
                for ($k = 0; $k -lt $lbl.Length; $k++) { $timelineChars[$startPos + $k] = $lbl[$k] }
            }
        }
        return -join $timelineChars
    }

    # --- YAHOO CRUMB RETRIEVAL (with GDPR consent fallback, no browser login required) ---
    # Helper: extract the value="" of an <input> tag identified by its name="" attribute,
    # regardless of the order in which the HTML attributes appear.
    function Get-HtmlInputValue {
        param([string]$Html, [string]$Name)
        $tagPattern = "<input\b[^>]*name\s*=\s*[""']$Name[""'][^>]*>"
        $tagMatch = [regex]::Match($Html, $tagPattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if (-not $tagMatch.Success) { return $null }
        $valMatch = [regex]::Match($tagMatch.Value, "value\s*=\s*[""']([^""']*)[""']", [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($valMatch.Success) { return $valMatch.Groups[1].Value }
        return $null
    }

    # Strategy 1 ("basic"): works out-of-the-box for most US-based IPs.
    function Get-YahooCrumbBasic {
        param($WebSession, [System.Collections.Generic.List[string]]$Diagnostics)
        try {
            $null = Invoke-YahooRequestWithRetry -Request {
                Invoke-WebRequest -Uri "https://fc.yahoo.com" -WebSession $WebSession -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
            }
        }
        catch { $Diagnostics.Add("Basic session bootstrap: $(Get-YahooRequestFailureSummary -ErrorRecord $_)") }
        try {
            $resp = Invoke-YahooRequestWithRetry -Request {
                Invoke-WebRequest -Uri "https://query2.finance.yahoo.com/v1/test/getcrumb" -WebSession $WebSession -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
            }
            $c = $resp.Content.Trim()
            if ($c -and $c -notmatch "Too Many Requests") { return $c }
            if ($c -match "Too Many Requests") { $Diagnostics.Add("Basic crumb endpoint returned a rate-limit response.") }
            else { $Diagnostics.Add("Basic crumb endpoint returned an empty response.") }
        }
        catch { $Diagnostics.Add("Basic crumb request: $(Get-YahooRequestFailureSummary -ErrorRecord $_)") }
        return $null
    }

    # Strategy 2 ("consent/GDPR"): required for most EU-based IPs (including Italy) the first
    # time a fresh session hits Yahoo, since the "basic" flow gets silently redirected to the
    # cookie-consent page instead of receiving usable cookies. This replicates - purely over
    # HTTP, with no browser and no Yahoo account needed - what happens when a person manually
    # accepts Yahoo's cookie banner.
    function Get-YahooCrumbConsent {
        param($WebSession, [System.Collections.Generic.List[string]]$Diagnostics)
        try {
            $consentResp = Invoke-YahooRequestWithRetry -Request {
                Invoke-WebRequest -Uri "https://guce.yahoo.com/consent" -WebSession $WebSession -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
            }
            $html = $consentResp.Content

            $csrfToken = Get-HtmlInputValue -Html $html -Name "csrfToken"
            $sessionId = Get-HtmlInputValue -Html $html -Name "sessionId"
            if (-not $csrfToken -or -not $sessionId) {
                $Diagnostics.Add("Consent page did not contain the expected CSRF/session fields.")
                return $null
            }

            $bodyString = "agree=agree&agree=agree" +
            "&consentUUID=default" +
            "&sessionId=$([uri]::EscapeDataString($sessionId))" +
            "&csrfToken=$([uri]::EscapeDataString($csrfToken))" +
            "&originalDoneUrl=$([uri]::EscapeDataString('https://finance.yahoo.com/'))" +
            "&namespace=yahoo"

            $null = Invoke-WebRequest -Uri "https://consent.yahoo.com/v2/collectConsent?sessionId=$sessionId" `
                -WebSession $WebSession -Method Post -Body $bodyString -ContentType "application/x-www-form-urlencoded" `
                -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
            $null = Invoke-YahooRequestWithRetry -Request {
                Invoke-WebRequest -Uri "https://guce.yahoo.com/copyConsent?sessionId=$sessionId" `
                    -WebSession $WebSession -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
            }

            $resp = Invoke-YahooRequestWithRetry -Request {
                Invoke-WebRequest -Uri "https://query2.finance.yahoo.com/v1/test/getcrumb" -WebSession $WebSession -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
            }
            $c = $resp.Content.Trim()
            if ($c -and $c -notmatch "Too Many Requests") { return $c }
            if ($c -match "Too Many Requests") { $Diagnostics.Add("Consent crumb endpoint returned a rate-limit response.") }
            else { $Diagnostics.Add("Consent crumb endpoint returned an empty response.") }
        }
        catch { $Diagnostics.Add("Consent flow: $(Get-YahooRequestFailureSummary -ErrorRecord $_)") }
        return $null
    }

    function Get-YahooCrumb {
        param($WebSession)
        $diagnostics = [System.Collections.Generic.List[string]]::new()
        $c = Get-YahooCrumbBasic -WebSession $WebSession -Diagnostics $diagnostics
        if (-not $c) { $c = Get-YahooCrumbConsent -WebSession $WebSession -Diagnostics $diagnostics }
        return [pscustomobject]@{ Crumb = $c; Diagnostics = $diagnostics.ToArray() }
    }

    # --- FETCH DATA WITH TIMEOUT AND TRY/CATCH ---
    try {
        $quoteCacheUrl = "https://query2.finance.yahoo.com/v7/finance/quote?symbols=$tickers"
        $cachedQuoteResponse = Get-CachedYahooResponse -Url $quoteCacheUrl
        Step-Progress $(if ($cachedQuoteResponse) { "Using cached Yahoo Finance data" } else { "Connecting to Yahoo Finance" })

        $crumbResult = if ($cachedQuoteResponse) {
            [pscustomobject]@{ Crumb = $null; Diagnostics = @() }
        } elseif ($script:yahooCrumb) {
            [pscustomobject]@{ Crumb = $script:yahooCrumb; Diagnostics = @() }
        } else {
            Get-YahooCrumb -WebSession $webSession
        }
        $crumb = $crumbResult.Crumb
        if ($crumb) { $script:yahooCrumb = $crumb }
        $liveQuoteFailure = $null
        if (-not $crumb -and -not $cachedQuoteResponse) {
            $diagnosticSummary = if ($crumbResult.Diagnostics.Count -gt 0) { $crumbResult.Diagnostics -join " | " } else { "No usable response from either strategy." }
            if ($script:lastGoodQuotes.Count -eq 0) {
                throw "Unable to obtain a Yahoo Finance session token (crumb): $diagnosticSummary"
            }
            $liveQuoteFailure = "Yahoo Finance refused to open a session: $diagnosticSummary"
        }
        if ($crumbResult.Diagnostics.Count -gt 0) {
            Write-Verbose "Yahoo crumb retrieval diagnostics: $($crumbResult.Diagnostics -join ' | ')"
        }

        Step-Progress "Downloading real-time quotes"

        $freshQuotesBySymbol = @{}
        if ($cachedQuoteResponse) {
            foreach ($quote in $cachedQuoteResponse.Data.quoteResponse.result) {
                if ($quote.symbol) { $freshQuotesBySymbol[$quote.symbol] = $quote }
            }
        }
        elseif ($crumb) {
            $encodedCrumb = [uri]::EscapeDataString($crumb)
            $apiUrl = "$quoteCacheUrl&crumb=$encodedCrumb"
            try {
                $response = Invoke-YahooRequestWithRetry -CacheUrl $apiUrl -Request {
                    Invoke-RestMethod -Uri $apiUrl -WebSession $webSession -Method Get -TimeoutSec 10
                }
                foreach ($quote in $response.quoteResponse.result) {
                    if ($quote.symbol) { $freshQuotesBySymbol[$quote.symbol] = $quote }
                }
            }
            catch {
                $statusCode = Get-YahooResponseStatusCode -ErrorRecord $_
                if ($statusCode -eq 401 -or $statusCode -eq 403) {
                    $script:yahooCrumb = $null
                    $script:yahooWebSession = $null
                }
                if ($script:lastGoodQuotes.Count -eq 0) { throw }
                $failureSummary = Get-YahooRequestFailureSummary -ErrorRecord $_
                $liveQuoteFailure = "The live quote request failed: $failureSummary"
            }
        }
        $quoteCacheEntry = Get-CachedYahooResponse -Url $quoteCacheUrl
        $quoteDataTime = if ($quoteCacheEntry) { $quoteCacheEntry.FetchedAt } else { Get-Date }
        $quoteSnapshot = Resolve-QuoteSnapshot -FreshQuotes $freshQuotesBySymbol -Assets $assets -Cache $script:lastGoodQuotes -QuoteFetchedAt $quoteDataTime
        $quotesBySymbol = $quoteSnapshot.Quotes
        $staleQuoteInfo = $quoteSnapshot.Stale
        $missingQuotes = $quoteSnapshot.Missing
        if ($quotesBySymbol.Count -eq 0) {
            throw "Yahoo Finance returned no fresh quotes and no cached quotes are available."
        }

        Step-Progress "Downloading historical & intraday data"

        # 3. PARALLEL DOWNLOAD OF HISTORICAL DATA VIA RUNSPACE POOL
        # (ForEach-Object -Parallel is a PowerShell 7+ only feature; a runspace pool
        #  works identically on Windows PowerShell 5.1 and PowerShell 7+, out of the box.)
        $today = [DateTime]::Today
        $startTime = (New-Object DateTimeOffset ($today.AddHours(9))).ToUnixTimeSeconds()
        $endTime = (New-Object DateTimeOffset ($today.AddHours(17).AddMinutes(30))).ToUnixTimeSeconds()
        $intradaySteps = 271
        $stepInterval = ($endTime - $startTime) / ($intradaySteps - 1)

        $assetWorkerScript = {
            param($asset, $webSession, $customStartUnix, $nowUnix, $today, $dateParsed, $startTime, $stepInterval, $intradaySteps, $retryHelpers, $cachedHistory, $yahooCache, $cacheMinutes)

            . ([scriptblock]::Create($retryHelpers))
            if ($null -ne $yahooCache) { $script:yahooResponseCache = $yahooCache; $script:yahooCacheMinutes = $cacheMinutes }

            $ticker = $asset.Ticker
            $avgCost = $asset.AvgCost

            $res = @{
                Ticker           = $ticker
                Currency         = $null
                HistoricalCloses = $null
                GlobalTimestamps = $null
                CustomCloses     = $null
                CustomTimestamps = $null
                AlignedIntraday  = $null
                HistoryFromCache = $false
                Warnings         = [System.Collections.Generic.List[string]]::new()
            }

            function Invoke-SafeRest ($uri) {
                try {
                    return Invoke-YahooRequestWithRetry -CacheUrl $uri -Request {
                        return Invoke-RestMethod -Uri $uri -WebSession $webSession -Method Get -TimeoutSec 10 -ErrorAction Stop
                    }
                }
                catch {
                    $res.Warnings.Add("Request failed for ${ticker}: $($_.Exception.Message)")
                    return $null
                }
            }

            # --- CUSTOM HISTORY ---
            if ($null -ne $cachedHistory) {
                $res.Currency = $cachedHistory.Currency
                $res.CustomTimestamps = $cachedHistory.Timestamps
                $res.CustomCloses = $cachedHistory.Closes
                $res.HistoryFromCache = $true
            }
            else {
                $historyStartUnix = $customStartUnix - (7 * 86400)
                $encodedTicker = [uri]::EscapeDataString($ticker)
                $customChartUrl = "https://query2.finance.yahoo.com/v8/finance/chart/${encodedTicker}?period1=$historyStartUnix&period2=$nowUnix&interval=1d"
                $customChartRes = Invoke-SafeRest $customChartUrl
            }
            if ($null -eq $cachedHistory -and $customChartRes -and $customChartRes.chart.result) {
                $res.Currency = $customChartRes.chart.result[0].meta.currency
                $res.CustomTimestamps = $customChartRes.chart.result[0].timestamp
                $cCloses = $customChartRes.chart.result[0].indicators.quote[0].close
                if (@($res.CustomTimestamps).Count -ne @($cCloses).Count) {
                    $res.Warnings.Add("Historical price and timestamp counts differ for $ticker.")
                    $res.CustomTimestamps = $null
                } else {
                    $cleanedC = [double[]]::new(@($cCloses).Count)
                    $lastValidC = [double]::NaN
                    for ($closeIndex = 0; $closeIndex -lt $cleanedC.Count; $closeIndex++) {
                        $p = $cCloses[$closeIndex]
                        if ($null -ne $p -and $p -is [valueType] -and [double]$p -gt 0 -and -not [double]::IsInfinity([double]$p)) { $lastValidC = [double]$p }
                        $cleanedC[$closeIndex] = $lastValidC
                    }
                    $res.CustomCloses = $cleanedC
                }
            }

            # --- INTRADAY ---
            $encodedTicker = [uri]::EscapeDataString($ticker)
            $intraUrl = "https://query2.finance.yahoo.com/v8/finance/chart/${encodedTicker}?range=1d&interval=2m"
            $intraRes = Invoke-SafeRest $intraUrl
        
            $intraPoints = @{}
            if ($intraRes -and $intraRes.chart.result) {
                $intraTimes = $intraRes.chart.result[0].timestamp
                $intraCloses = $intraRes.chart.result[0].indicators.quote[0].close
                if ($intraTimes) {
                    for ($k = 0; $k -lt $intraTimes.Count; $k++) {
                        $t = $intraTimes[$k]
                        $p = $intraCloses[$k]
                        if ($null -ne $p -and $p -is [valueType]) { $intraPoints[$t] = [double]$p }
                    }
                }
            }
            $sortedIntradayTimes = @($intraPoints.Keys | Sort-Object)
            $intradayIndex = 0

            $alignedIntraday = [double[]]::new($intradaySteps)
            $prevClosePrice = [double]::NaN
            if ($intraRes -and $intraRes.chart.result) {
                if (-not $res.Currency) { $res.Currency = $intraRes.chart.result[0].meta.currency }
                if ($null -ne $intraRes.chart.result[0].meta.chartPreviousClose) {
                    $prevClosePrice = [double]$intraRes.chart.result[0].meta.chartPreviousClose
                }
            }
            $alignedIntraday[0] = $prevClosePrice
            $lastKnownIntraPrice = $prevClosePrice

            for ($step = 1; $step -lt $intradaySteps; $step++) {
                $targetTimestamp = $startTime + (($step - 1) * $stepInterval)
                if ($targetTimestamp -gt $nowUnix) {
                    # Future hour: no real data can exist yet, leave it empty instead of
                    # forward-filling the last known price (which drew a flat, misleading
                    # line from "now" to the end of the day).
                    $alignedIntraday[$step] = [double]::NaN
                    continue
                }
                while ($intradayIndex + 1 -lt $sortedIntradayTimes.Count -and
                    [math]::Abs([double]$sortedIntradayTimes[$intradayIndex + 1] - $targetTimestamp) -lt
                    [math]::Abs([double]$sortedIntradayTimes[$intradayIndex] - $targetTimestamp)) {
                    $intradayIndex++
                }
                if ($sortedIntradayTimes.Count -gt 0) {
                    $bestKey = $sortedIntradayTimes[$intradayIndex]
                    if ([math]::Abs([double]$bestKey - $targetTimestamp) -lt 600) {
                        $lastKnownIntraPrice = $intraPoints[$bestKey]
                    }
                }
                $alignedIntraday[$step] = $lastKnownIntraPrice
            }
            $res.AlignedIntraday = $alignedIntraday

            return $res
        }

        # Run the worker script block once per asset, in parallel, via a runspace pool.
        # Tickers in $closedTickers (fully sold out, so no longer in $assets) ride
        # along on the SAME pool/worker: they still need their own historical price
        # series so Get-TwrrRobust can reconstruct what the portfolio was actually
        # worth while those positions were still open (see $qtyHistory above). They
        # don't need real-time quotes, just the "custom" history the worker already
        # fetches, so a synthetic AvgCost=0 asset is enough.
        $throttleLimit = [math]::Max(1, [math]::Min(8, $assets.Count + $closedTickers.Count))
        $runspacePool = $null
        $pendingJobs = [System.Collections.Generic.List[object]]::new()
        $downloadFailures = [System.Collections.Generic.List[string]]::new()
        try {
            $runspacePool = [runspacefactory]::CreateRunspacePool(1, $throttleLimit)
            $runspacePool.Open()

            $commonWorkerParameters = @{
                customStartUnix = $historyStartUnix
                nowUnix         = $nowUnix
                today           = $today
                dateParsed      = $dateParsed
                startTime       = $startTime
                stepInterval    = $stepInterval
                intradaySteps   = $intradaySteps
                retryHelpers    = "function Test-YahooQuote {`n$(${function:Test-YahooQuote})`n}`nfunction Get-YahooCacheKey {`n$(${function:Get-YahooCacheKey})`n}`nfunction Get-CachedYahooResponse {`n$(${function:Get-CachedYahooResponse})`n}`nfunction Test-YahooCacheResponse {`n$(${function:Test-YahooCacheResponse})`n}`nfunction Get-YahooResponseStatusCode {`n$(${function:Get-YahooResponseStatusCode})`n}`nfunction Invoke-YahooRequestWithRetry {`n$(${function:Invoke-YahooRequestWithRetry})`n}"
                yahooCache      = $script:yahooResponseCache
                cacheMinutes    = $script:yahooCacheMinutes
            }
            foreach ($asset in $assets) {
                $workerParameters = $commonWorkerParameters.Clone()
                $workerParameters.asset = $asset
                $workerParameters.cachedHistory = $null
                $workerParameters.webSession = New-IndependentWebRequestSession `
                    -SourceSession $webSession -CookieUri ([uri]"https://query2.finance.yahoo.com")
                $pendingJobs.Add((Start-RunspaceScript -RunspacePool $runspacePool -ScriptBlock $assetWorkerScript -Parameters $workerParameters))
            }
            foreach ($closedTicker in $closedTickers) {
                $workerParameters = $commonWorkerParameters.Clone()
                $workerParameters.asset = @{ Ticker = $closedTicker; AvgCost = 0.0 }
                $workerParameters.cachedHistory = $null
                $workerParameters.webSession = New-IndependentWebRequestSession `
                    -SourceSession $webSession -CookieUri ([uri]"https://query2.finance.yahoo.com")
                $pendingJobs.Add((Start-RunspaceScript -RunspacePool $runspacePool -ScriptBlock $assetWorkerScript -Parameters $workerParameters))
            }

            $parallelResults = foreach ($job in $pendingJobs) {
                try {
                    $job.Pipe.EndInvoke($job.Handle)
                }
                catch {
                    $downloadFailures.Add("A background download task failed: $($_.Exception.Message)")
                }
            }
        }
        finally {
            foreach ($job in $pendingJobs) {
                try {
                    if (-not $job.Handle.IsCompleted) { $job.Pipe.Stop() }
                }
                catch {
                    $downloadFailures.Add("A background download task could not be stopped: $($_.Exception.Message)")
                }
                finally {
                    $job.Pipe.Dispose()
                }
            }
            if ($null -ne $runspacePool) {
                try { $runspacePool.Close() } finally { $runspacePool.Dispose() }
            }
        }

        $exchangeRates = [System.Collections.Generic.Dictionary[string,object]]::new([System.StringComparer]::Ordinal)
        $currencyByTicker = @{}
        foreach ($asset in $assets) {
            if ($quotesBySymbol.ContainsKey($asset.Ticker)) {
                $currencyByTicker[$asset.Ticker] = [string]$quotesBySymbol[$asset.Ticker].currency
            }
        }
        $conversionFailures = @{}
        foreach ($r in $parallelResults) {
            $currency = if ($currencyByTicker.ContainsKey($r.Ticker)) { $currencyByTicker[$r.Ticker] } else { [string]$r.Currency }
            if ([string]::IsNullOrWhiteSpace($currency)) {
                $downloadFailures.Add("Yahoo did not report the currency of $($r.Ticker), so its historical prices cannot be converted to EUR.")
                continue
            }
            $currencyByTicker[$r.Ticker] = $currency
        }
        foreach ($currency in $currencyByTicker.Values) {
            if (-not $exchangeRates.ContainsKey($currency)) {
                try {
                    $exchangeRates[$currency] = Get-YahooEuroExchangeRate -Currency $currency -StartUnix ($historyStartUnix - 7 * 86400) -NowUnix $nowUnix -WebSession $webSession
                }
                catch {
                    $conversionFailures[$currency] = $_.Exception.Message
                    $exchangeRates[$currency] = $null
                }
            }
        }
        if ($conversionFailures.Count -gt 0) {
            $currencyList = @($conversionFailures.Keys | ForEach-Object { "- ${_}: $($conversionFailures[$_])" })
            Add-DataIssue -Key "exchange-rates" -Severity Error -Title "Some exchange rates to euro are unavailable" `
                -Cause "Yahoo Finance did not provide the exchange rate for:`n$($currencyList -join "`n")" `
                -Effect "Assets in these currencies cannot be valued in EUR: they are left out of the totals and TWRR/MWRR may show N/A." `
                -Fix "Usually temporary: wait for the next refresh or restart pfpeek. You can check the pair on https://finance.yahoo.com." `
                -Example "For US dollars the Yahoo symbol is USDEUR=X:`nhttps://finance.yahoo.com/quote/USDEUR=X"
        }
        $missingQuoteList = [System.Collections.Generic.List[string]]::new()
        foreach ($ticker in $missingQuotes) { $missingQuoteList.Add($ticker) }
        foreach ($asset in $assets) {
            if (-not $quotesBySymbol.ContainsKey($asset.Ticker)) { continue }
            $currency = [string]$quotesBySymbol[$asset.Ticker].currency
            if (-not $exchangeRates.ContainsKey($currency) -or $null -eq $exchangeRates[$currency]) {
                [void]$quotesBySymbol.Remove($asset.Ticker)
                if ($staleQuoteInfo.ContainsKey($asset.Ticker)) { [void]$staleQuoteInfo.Remove($asset.Ticker) }
                if (-not $missingQuoteList.Contains($asset.Ticker)) { $missingQuoteList.Add($asset.Ticker) }
                continue
            }
            $rate = $exchangeRates[$currency]
            $convertedQuote = $quotesBySymbol[$asset.Ticker].PSObject.Copy()
            $convertedQuote.regularMarketPrice = [double]$convertedQuote.regularMarketPrice * $rate.Current
            $convertedQuote.regularMarketPreviousClose = [double]$convertedQuote.regularMarketPreviousClose * $rate.Previous
            $quotesBySymbol[$asset.Ticker] = $convertedQuote
            if (-not $useCsvPortfolio -or $manualOnlyTickers -contains $asset.Ticker) {
                $asset.AvgCost = [double]$asset.AvgCost * $rate.Current
            }
        }
        $missingQuotes = $missingQuoteList.ToArray()

        if ($missingQuotes.Count -gt 0) {
            $reason = if ($liveQuoteFailure) { " $liveQuoteFailure" } else { "" }
            Add-DataIssue -Key "missing-quotes" -Severity Error -Title "No price for: $($missingQuotes -join ', ')" `
                -Cause "Yahoo Finance returned no usable quote (or no EUR exchange rate) for $($missingQuotes -join ', '), and no earlier price is stored from this session.$reason" `
                -Effect "These positions are left out of the totals, so Value, P/L and Day change are incomplete; TWRR and MWRR show N/A." `
                -Fix "Check that the symbol exists on https://finance.yahoo.com. Tickers from the CSV get the suffix '$tickerSuffix'; in `$manualAssets write the complete Yahoo symbol. If the symbol is correct, wait for the next refresh." `
                -Example "@{ Ticker = `"VWCE.MI`"; AvgCost = 120.50; Qty = 10 }    # VWCE on Borsa Italiana"
        }
        if ($staleQuoteInfo.Count -gt 0) {
            $rows = @($staleQuoteInfo.Keys | Sort-Object | ForEach-Object {
                    $age = [TimeSpan]::FromSeconds([double]$staleQuoteInfo[$_].AgeSeconds)
                    "- ${_}: price from $([math]::Ceiling($age.TotalMinutes)) minute(s) ago"
                })
            $reason = if ($liveQuoteFailure) { $liveQuoteFailure } else { "Yahoo Finance did not return these symbols in the latest request." }
            Add-DataIssue -Key "stale-quotes" -Title "Some prices are old (not updated at this refresh)" `
                -Cause "$reason`nThe last price received earlier is used instead:`n$($rows -join "`n")" `
                -Effect "Value, P/L and Day change of these assets may differ from the market." `
                -Fix "Check your internet connection; pfpeek retries at the next refresh. If it keeps happening, restart it to open a new Yahoo session." `
                -Example "Test the connection from PowerShell:`nTest-NetConnection query2.finance.yahoo.com -Port 443"
        }
        $customData = @{}
        $rawCustomData = @{}
        $intradayData = @{}
        $globalTimestamps = $null
        $yearlyTimestamps = $null
        $customTimestamps = $null
        # Per-ticker (open AND closed) historical price series, each keeping its
        # own timestamps - used by Get-TwrrRobust to reconstruct true historical
        # portfolio values. Unlike $customData/$customTimestamps below (which only
        # cover currently-open tickers and collapse onto a single shared timeline
        # for the on-screen "since" chart), this is the accurate, per-ticker basis.
        $priceSeriesByTicker = @{}

        foreach ($r in $parallelResults) {
            foreach ($warning in $r.Warnings) { $downloadFailures.Add($warning) }
            $t = $r.Ticker
            if (-not $currencyByTicker.ContainsKey($t)) { continue }
            $rate = $exchangeRates[$currencyByTicker[$t]]
            if ($null -eq $rate) { continue }
            if ($r.AlignedIntraday) {
                $intradayData[$t] = [double[]]@($r.AlignedIntraday | ForEach-Object { [double]$_ * $rate.Current })
                $intradayData[$t][0] = [double]$r.AlignedIntraday[0] * $rate.Previous
            }
            if ($r.CustomCloses -and $r.CustomTimestamps) {
                $convertedHistory = Convert-HistoryToEuro -Timestamps $r.CustomTimestamps -Prices $r.CustomCloses -ExchangeRate $rate
                $priceSeriesByTicker[$t] = @{ Timestamps = $r.CustomTimestamps; Closes = $convertedHistory }
                $rawCustomData[$t] = $priceSeriesByTicker[$t]
            }

            if (-not $globalTimestamps -and $r.GlobalTimestamps) { $globalTimestamps = $r.GlobalTimestamps }
            if (-not $yearlyTimestamps -and $r.YearlyTimestamps) { $yearlyTimestamps = $r.YearlyTimestamps }
        }

        $referenceSeries = $null
        foreach ($asset in $assets) {
            if ($rawCustomData.ContainsKey($asset.Ticker) -and
                ($null -eq $referenceSeries -or $rawCustomData[$asset.Ticker].Timestamps.Count -gt $referenceSeries.Timestamps.Count)) {
                $referenceSeries = $rawCustomData[$asset.Ticker]
            }
        }
        if ($null -ne $referenceSeries) {
            $customTimestamps = [long[]]@($referenceSeries.Timestamps | Where-Object { $_ -ge $customStartUnix })
            foreach ($asset in $assets) {
                if ($rawCustomData.ContainsKey($asset.Ticker)) {
                    $series = $rawCustomData[$asset.Ticker]
                    $customData[$asset.Ticker] = Get-AlignedHistoricalPrices `
                        -TargetTimestamps $customTimestamps `
                        -SourceTimestamps ([long[]]$series.Timestamps) `
                        -SourcePrices ([double[]]$series.Closes) `
                        -FallbackPrice ([double]$asset.AvgCost)
                }
            }
        }

        $benchmarkIndex = $null
        if ($useCsvPortfolio -and $benchmarkWeights.Count -gt 0 -and $cashHistory.Count -gt 0) {
            try {
                $benchmarkStart = [math]::Min($customStartUnix, [long]$cashHistory[0].DateUnix) - 10 * 86400
                $benchmarkSeries = @{}
                foreach ($ticker in $benchmarkWeights.Keys) {
                    $benchmarkSeries[$ticker] = Get-YahooEuroDailySeries -Ticker $ticker -StartUnix $benchmarkStart -NowUnix $nowUnix -WebSession $webSession
                }
                $benchmarkIndex = Get-BenchmarkIndex -Series $benchmarkSeries -Weights $benchmarkWeights
            }
            catch {
                Add-DataIssue -Key "benchmark" -Title "The benchmark prices could not be downloaded" `
                    -Cause "$($benchmarkWeights.Keys -join ', '): $($_.Exception.Message)" `
                    -Effect "The benchmark view (key B) is not available. The report is not affected." `
                    -Fix "Check the symbol on https://finance.yahoo.com and the 'benchmark' setting, or wait for the next refresh." `
                    -Example '{ "benchmark": "VWCE.MI" }'
            }
        }

        if ($downloadFailures.Count -gt 0) {
            $rows = @($downloadFailures | Select-Object -First 10 | ForEach-Object { "- $_" })
            if ($downloadFailures.Count -gt 10) { $rows += "- ... and $($downloadFailures.Count - 10) more" }
            Add-DataIssue -Key "downloads" -Title "Some Yahoo Finance downloads failed" `
                -Cause ($rows -join "`n") `
                -Effect "The charts of the affected assets may be missing or flat, and TWRR may show N/A." `
                -Fix "Usually a temporary network or Yahoo rate-limit problem: wait for the next refresh. If one ticker always fails, check its symbol on https://finance.yahoo.com." `
                -Example "https://finance.yahoo.com/quote/VWCE.MI"
        }

        $portfolioPrevCloseValue = 0
        foreach ($asset in $assets) {
            $quote = if ($quotesBySymbol.ContainsKey($asset.Ticker)) { $quotesBySymbol[$asset.Ticker] } else { $null }
            if ($quote) {
                $prevPrice = [double]$quote.regularMarketPreviousClose
                $portfolioPrevCloseValue += ($prevPrice * [double]$asset.Qty)
            }
        }

        Export-YahooResponseCache -Path $yahooCachePath
    }
    catch {
        $retryTime = (Get-Date).AddMinutes($refreshCountdown).ToString('HH:mm')
        Add-DataIssue -Key "refresh-failed" -Severity Error -Title "Data could not be downloaded from Yahoo Finance" `
            -Cause "$($_.Exception.Message)" `
            -Effect "No report can be shown. pfpeek keeps running and retries at $retryTime." `
            -Fix "Check your internet connection, proxy or firewall. If Yahoo answers 'Too Many Requests', wait a few minutes before restarting." `
            -Example "Test the connection from PowerShell:`nTest-NetConnection query2.finance.yahoo.com -Port 443"
        $script:renderedTitle = "Portfolio performance $((Get-Date).ToString('dd/MM/yyyy HH:mm'))"
        $renderFailure = {
            Write-Host "$script:renderedTitle " -ForegroundColor White -NoNewline
            $style = Get-SeverityStyle (Get-HighestIssueSeverity)
            Write-Host $style.Hint -ForegroundColor $style.Color
            Write-Host "No data to show: the download failed. Next attempt at $retryTime."
            $size = Get-ConsoleDimensions
            if ($null -ne $size) {
                $script:lastRenderedConsoleWidth = $size.Width
                $script:lastRenderedConsoleHeight = $size.Height
            }
        }
        if ($batchMode) {
            Write-IssueReport -Issues @(Get-DataIssues) -Width $consoleWidth
            $batchExitCode = 1
            break
        }
        Set-AppTitle "pfpeek $([char]::ConvertFromUtf32(0x26AA)) no data, retry at $retryTime $((Get-SeverityStyle 'Error').Icon)"
        Clear-Host
        & $renderFailure
        if (Wait-ForRefresh -Deadline (Get-Date).AddMinutes($refreshCountdown) -OnResize $renderFailure) { break }
        continue
    }

    Step-Progress "Rendering output"

    $renderScreen = {
        # --- DYNAMIC CONSOLE DIMENSIONS CALCULATION ---
        $consoleHeight = 40
        $renderSize = Get-ConsoleDimensions
        if ($null -ne $renderSize) {
            $consoleWidth = $renderSize.Width
            $consoleHeight = $renderSize.Height
        }
        if ($consoleWidth -lt $minWidth) {
            Show-ConsoleSizeWarning -RequiredWidth $minWidth -RequiredHeight $consoleHeight
            $renderSize = Get-ConsoleDimensions
            if ($null -eq $renderSize) { throw "Unable to determine console dimensions after resizing." }
            $consoleWidth = $renderSize.Width
            $consoleHeight = $renderSize.Height
        }
        $compactLayout = $false
        $script:lastRenderedConsoleWidth = $consoleWidth
        $script:lastRenderedConsoleHeight = $consoleHeight
        $targetChartWidth = $consoleWidth - 2

        # Minimum height for each chart (in rows) to keep them readable/significant
        $minChartHeight = 3

        # Custom Portfolio Calculations
        $portfolioCustom = [System.Collections.Generic.List[double]]::new()
        $customCount = $customData.Values | ForEach-Object { $_.Count } | Measure-Object -Min
        $minCustom = $customCount.Minimum

        $missingCustomTickers = @($assets | Where-Object { -not $customData.ContainsKey($_.Ticker) } | ForEach-Object { $_.Ticker })
        if ($missingCustomTickers.Count -gt 0) {
            Add-DataIssue -Key "custom-chart" -Title "No price history for: $($missingCustomTickers -join ', ')" `
                -Cause "Yahoo Finance returned no daily prices since $startDateConfig for these assets." `
                -Effect "In the 'since $startDateConfig' chart they count as a constant value (your average cost), so the chart is flatter than reality." `
                -Fix "Wait for the next refresh. If it persists, check on https://finance.yahoo.com that the symbol has historical data." `
                -Example "https://finance.yahoo.com/quote/VWCE.MI/history"
        }

        # TWRR draws on $priceSeriesByTicker, which covers every ticker EVER traded
        # (open positions AND ones since fully closed out) - not just $assets - since
        # closed positions still contributed real value while they were held.
        $allTradedFullTickers = @($positions.Keys | Where-Object { $positions[$_].BoughtQty -gt 0 } | ForEach-Object { Get-YahooTicker -Ticker $_ -Suffix $tickerSuffix })
        $missingTwrrTickers = @($allTradedFullTickers | Where-Object { -not $priceSeriesByTicker.ContainsKey($_) })
        $skipTwrrDueToMissingData = $false
        if ($missingTwrrTickers.Count -gt 0) {
            Add-DataIssue -Key "twrr-history" -Title "TWRR needs price history that is missing" `
                -Cause "No daily prices since $startDateConfig for: $($missingTwrrTickers -join ', ') (held now or sold later). TWRR values the portfolio at past dates, so it needs every traded asset." `
                -Effect "TWRR is shown as N/A instead of a misleading number." `
                -Fix "Wait for the next refresh. Delisted or renamed assets may have no history on Yahoo: check the symbol on https://finance.yahoo.com." `
                -Example "https://finance.yahoo.com/quote/VWCE.MI/history"
            $skipTwrrDueToMissingData = $true
        }

        if ($minCustom -gt 0) {
            for ($idx = 0; $idx -lt $minCustom; $idx++) {
                $idxValue = 0
                foreach ($asset in $assets) {
                    $priceOnIdx = if ($customData.ContainsKey($asset.Ticker)) { $customData[$asset.Ticker][$idx] } else { $asset.AvgCost }
                    $idxValue += ($priceOnIdx * [double]$asset.Qty)
                }
                $portfolioCustom.Add($idxValue)
            }
        }
        else {
            $portfolioCustom.Add(0.0)
        }

        # Intraday Portfolio Calculations
        $portfolioIntraday = [double[]]::new($intradaySteps)
        for ($step = 0; $step -lt $intradaySteps; $step++) {
            $stepValue = 0
            foreach ($asset in $assets) {
                $priceAtStep = if ($intradayData.ContainsKey($asset.Ticker)) { $intradayData[$asset.Ticker][$step] } else { $asset.AvgCost }
                $stepValue += ($priceAtStep * [double]$asset.Qty)
            }
            $portfolioIntraday[$step] = $stepValue
        }

        $localNowUnix = (New-Object DateTimeOffset ([DateTime]::Now)).ToUnixTimeSeconds()
        $currentStepLimit = [int][math]::Floor(($localNowUnix - $startTime) / $stepInterval) + 1
        $currentStepLimit = [math]::Max(1, [math]::Min($currentStepLimit, $intradaySteps - 1))

        $portfolioIntradayFiltered = $portfolioIntraday[0..$currentStepLimit]
        $intradayRatio = $currentStepLimit / ($intradaySteps - 1)

        # Real-time Metrics
        $portfolio = [System.Collections.Generic.List[object]]::new()
        $totalCost = 0
        $totalValue = 0
        $returnValue = 0
        $totalDayChange = 0

        foreach ($asset in $assets) {
            $quote = if ($quotesBySymbol.ContainsKey($asset.Ticker)) { $quotesBySymbol[$asset.Ticker] } else { $null }
            if (-not $quote) { continue }

            $currentPrice = [double]$quote.regularMarketPrice
            $prevClose = [double]$quote.regularMarketPreviousClose
            $displayName = if ($quote.longName) { $quote.longName } elseif ($quote.shortName) { $quote.shortName } else { $asset.Ticker }

            $cost = [double]$asset.AvgCost * [double]$asset.Qty
            $value = $currentPrice * [double]$asset.Qty
            $gain = $value - $cost
            $gainPct = if ($cost -ne 0) { ($gain / $cost) * 100 } else { 0 }

            $dayChangePerShare = $currentPrice - $prevClose
            $dayChangeTotal = $dayChangePerShare * [double]$asset.Qty
            $dayChangePct = if ($prevClose -ne 0) { ($dayChangePerShare / $prevClose) * 100 } else { 0 }

            $totalCost += $cost
            $totalValue += $value
            if ($csvMetricsAvailable -and $manualOnlyTickers -notcontains $asset.Ticker) { $returnValue += $value }
            $totalDayChange += $dayChangeTotal

            $portfolio.Add([PSCustomObject]@{
                    Ticker         = $asset.Ticker
                    Name           = $displayName
                    QuoteType      = [string]$quote.quoteType
                    CurrentPrice   = $currentPrice
                    AvgCost        = $asset.AvgCost
                    Qty            = $asset.Qty
                    Value          = $value
                    Gain           = $gain
                    GainPct        = $gainPct
                    DayChangeTotal = $dayChangeTotal
                    DayChangePct   = $dayChangePct
                })
        }

        $totalChange = $totalValue - $totalCost
        $totalChangePct = if ($totalCost -ne 0) { ($totalChange / $totalCost) * 100 } else { 0 }
        $totalDayChangePct = if (($totalValue - $totalDayChange) -ne 0) { ($totalDayChange / ($totalValue - $totalDayChange)) * 100 } else { 0 }

        $mwrr = $null
        $twrr = $null
        if ($csvMetricsAvailable) {
            $currentCashValue = Get-CashBalanceAtUnix ((New-Object DateTimeOffset ([DateTime]::Today)).ToUnixTimeSeconds()) $cashHistory
            $returnsAvailable = $returnsHaveCompleteTransactions -and $missingQuotes.Count -eq 0
            $returns = Get-PortfolioReturns -Cashflows $cashflows -QtyHistory $qtyHistory -PriceSeriesByTicker $priceSeriesByTicker `
                -TickerSuffix $tickerSuffix -WindowStartUnix $customStartUnix -EndValue ($returnValue + $currentCashValue) `
                -EndDate ([DateTime]::Today) -CashHistory $cashHistory -Available $returnsAvailable -TwrrAvailable (-not $skipTwrrDueToMissingData)
            $twrr = $returns.TWRR
            $mwrr = $returns.MWRR
            if ($returnsAvailable -and $null -eq $mwrr) {
                Add-DataIssue -Key "mwrr-calculation" -Title "MWRR could not be calculated" `
                    -Cause "The deposits, withdrawals and current value do not give a solvable rate of return (for example there is no deposit, or everything has the same sign)." `
                    -Effect "MWRR is shown as N/A." `
                    -Fix "Check that your deposits and withdrawals are all in the CSV files." `
                    -Example "03-08-2024;03-08-2024;Conferimento con bonifico;;;;Deposit;;1000,00;;EUR;"
            }
        }

        # --- CONSOLE PRINTING (BUFFERED OUTPUT TO PREVENT FLICKER) ---
        $ESC = [char]27
        $Green = "$ESC[92m"
        $Red = "$ESC[91m"
        $Gray = "$ESC[90m"
        $White = "$ESC[97m"
        $Orange = "$ESC[33m"
        $Reset = "$ESC[0m"

        function Get-TrendColor ($val) {
            if ($val -gt 0) { return $Green } elseif ($val -lt 0) { return $Red } else { return $Gray }
        }

        function Get-TrendArrow ($val) {
            if ($val -gt 0) { return [char]0x2191 } elseif ($val -lt 0) { return [char]0x2193 } else { return [char]0x2192 }
        }

        # --- ADAPTIVE LAYOUT HELPERS (no truncation, no label/data split) ---

        function Write-WrappedSegments {
            param(
                [System.Text.StringBuilder]$OutputBuffer,
                [string[]]$Segments,
                [int]$ConsoleWidth,
                [string]$Separator = "  ",
                [string]$ContinuationIndent = "  "
            )

            $lines = Get-WrappedSegmentLines -Segments $Segments -ConsoleWidth $ConsoleWidth -Separator $Separator -ContinuationIndent $ContinuationIndent
            foreach ($line in $lines) {
                $null = $OutputBuffer.AppendLine($line)
            }
        }

        # Fixed footprint reserved on the right of every asset block for the sparkline: a constant
        # width (independent of any per-asset text) plus one column of spacing before it. Keeping
        # this constant - rather than deriving it from P/L text length - is what lets the text
        # wrapping and the graph height agree on the same row count.
        $script:AssetGraphWidth = 9
        $script:AssetGraphGap = 1

        function Get-AssetSparklineLayout {
            param([int]$ConsoleWidth)

            # No fixed console-width bands here: the sparkline is always considered enabled, with an
            # unset (dynamic) height. The real height/width - and whether the sparkline ends up
            # disabled after all - is decided purely from measured content (each asset's actual
            # ticker+description length, and the resulting wrapped line count) by the iterative
            # sizing pass and the fallback disable check further down, so it adapts to any console
            # width and any asset name length instead of a hardcoded width->height mapping.
            return [pscustomobject]@{
                Enabled     = -not $script:hideAssetGraphs
                GraphWidth  = $script:AssetGraphWidth
                GraphGap    = $script:AssetGraphGap
                GraphHeight = $null
            }
        }

        # Gets the number of text rows Segments will wrap to once GraphReservedWidth columns are
        # permanently reserved on the right (so the caller can size the sparkline to match).
        function Get-WrappedSegmentRowCount {
            param(
                [string[]]$Segments,
                [int]$ConsoleWidth,
                [string]$Separator = "  ",
                [string]$ContinuationIndent = "  ",
                [int]$GraphReservedWidth = 0
            )

            $textAreaWidth = [math]::Max(1, $ConsoleWidth - $GraphReservedWidth)
            $lines = Get-WrappedSegmentLines -Segments $Segments -ConsoleWidth $textAreaWidth -Separator $Separator -ContinuationIndent $ContinuationIndent
            return [math]::Max(1, $lines.Count)
        }

        # Wraps text Segments exactly like Write-WrappedSegments (a-capo only on whole label+value
        # blocks, never mid-block), but always reserves GraphWidth + GraphGap columns on the right
        # for a sparkline. Because wrapping itself is computed against the narrower text area, the
        # text can never collide with the graph column regardless of console width. The graph's
        # height must equal the resulting row count - call Get-WrappedSegmentRowCount first to size
        # GraphRows accordingly.
        function Write-WrappedSegmentsWithRightGraph {
            param(
                [System.Text.StringBuilder]$OutputBuffer,
                [string[]]$Segments,
                [int]$ConsoleWidth,
                [string]$Separator = "  ",
                [string]$ContinuationIndent = "  ",
                [string[]]$GraphRows,
                [int]$GraphWidth = $script:AssetGraphWidth,
                [int]$GraphGap = $script:AssetGraphGap,
                [int]$GraphColumnStart = 0,
                [string]$GraphColor,
                [string]$Reset,
                [int]$GraphStartLine = 0,
                # Optional shared break points (see Get-SegmentBreaksBefore/Get-LinesFromBreaks). When
                # provided, the same line breaks decided for the whole asset table are replayed here
                # instead of re-measuring against ConsoleWidth, so the printed output matches the row
                # count/graph height already computed for this asset - and lines up with every other
                # asset row in the table instead of wrapping independently.
                [bool[]]$BreaksBefore = $null
            )

            $graphEnabled = $GraphWidth -gt 0
            $textAreaWidth = if ($graphEnabled) { [math]::Max(1, $GraphColumnStart - 1) } else { $ConsoleWidth }
            $lines = if ($null -ne $BreaksBefore) {
                Get-LinesFromBreaks -Segments $Segments -BreaksBefore $BreaksBefore -Separator $Separator -ContinuationIndent $ContinuationIndent
            }
            else {
                Get-WrappedSegmentLines -Segments $Segments -ConsoleWidth $textAreaWidth -Separator $Separator -ContinuationIndent $ContinuationIndent
            }
            if ($lines.Count -eq 0) { $lines = @("") }

            $renderRowCount = if ($graphEnabled) { [math]::Max($lines.Count, $GraphRows.Count + $GraphStartLine) } else { $lines.Count }

            for ($i = 0; $i -lt $renderRowCount; $i++) {
                $textLine = if ($i -lt $lines.Count) { $lines[$i] } else { "" }

                if ($graphEnabled -and $i -ge $GraphStartLine) {
                    $graphRowIndex = $i - $GraphStartLine
                    $graphRow = if ($graphRowIndex -lt $GraphRows.Count) { $GraphRows[$graphRowIndex] } else { [string]([char]0x2800) * $GraphWidth }
                    $textVisLen = Get-VisibleLength $textLine
                    $padToGraphColumn = [math]::Max($GraphGap, $GraphColumnStart - $textVisLen)
                    $coloredGraph = "${GraphColor}${graphRow}${Reset}"
                    $null = $OutputBuffer.AppendLine("$textLine$(' ' * $padToGraphColumn)$coloredGraph")
                }
                else {
                    $null = $OutputBuffer.AppendLine($textLine)
                }
            }
        }

        # --- PORTFOLIO METRICS SUMMARY STRINGS (computed here, before the chart-height sizing
        # below, so Get-WrappedSegmentRowCount can measure their real wrapped row count instead of
        # the sizing logic having to guess it from console-width bands alone) ---
        if ($csvMetricsAvailable) {

            $totalGainAllTime = $returnValue + $currentCashValue + $totalWithdrawn - $totalDeposited
            $costRatio = Get-CostRatio -TotalGainAllTime $totalGainAllTime -TotalRealizedGain $totalRealizedGain `
                -TotalExpenses $totalExpensesSustained -TotalDeposited $totalDeposited -TotalCost $totalCost
            $costRatioStr = if ($null -ne $costRatio) { "$(Format-NumberLocalized $costRatio 2)%" } else { "N/A" }
            $firstInvestStr = if ($firstInvestmentDate) { $firstInvestmentDate.ToString('dd/MM/yyyy') } else { "N/A" }
            $latestTradeStr = if ($latestTradeDate) { $latestTradeDate.ToString('dd/MM/yyyy') } else { "N/A" }

            $totExpStr = Format-Amount $totalExpensesSustained
            $totComStr = Format-Amount $totalCommissions
            $totStampStr = Format-Amount $totalStampDuty
            $totTaxStr = Format-Amount $totalWithholdingTaxes
            $totDepStr = Format-Amount $totalDeposited
            $totWithStr = Format-Amount $totalWithdrawn

            $m2 = "${Gray}Trades:${Reset} ${White}${buyCount} buy & ${sellCount} sell${Reset}"
            $m3 = "${Gray}Positions:${Reset} ${White}${totalOpenPositions} open & ${totalClosedPositions} closed${Reset}"
            $m4 = "${Gray}First invest:${Reset} ${White}${firstInvestStr}${Reset} (${White}${investmentDurationFormatted} ago${Reset})"
            $m5 = "${Gray}Latest buy/sell:${Reset} ${White}${latestTradeStr}${Reset}"
            $m6 = "${Gray}Deposited:${Reset} ${White}$totDepStr${Reset}  ${Gray}Withdrawn:${Reset} ${White}$totWithStr${Reset}"

            $realizedGainSign = if ($totalRealizedGain -lt 0) { "-" } else { "" }
            $realizedGainStr = $realizedGainSign + (Format-Amount ([math]::Abs($totalRealizedGain)))
            $realizedGainColor = Get-TrendColor $totalRealizedGain
            $m7 = "Realized: ${realizedGainColor}$(Get-TrendArrow $totalRealizedGain) ${realizedGainStr}${Reset}"

            $m8 = "Expenses: ${Orange}$totExpStr${Reset} (${Orange}${costRatioStr} ${Gray}of realized${Reset})"
            $m9 = "${Gray}CG taxes${Reset} ${Orange}$totTaxStr${Reset} + ${Gray}Commissions${Reset} ${Orange}$totComStr${Reset} + ${Gray}Stamp duty${Reset} ${Orange}$totStampStr${Reset}"
        }



        # --- LOG APPEND: TSV log with header row creation if missing ---
        if (-not $script:isResizeRedraw) {
            try {
                $logPath = Join-Path $targetLogDir "pfpeek-history.tsv"
                $ic = [System.Globalization.CultureInfo]::InvariantCulture

                $logStats = [ordered]@{
                    TotalValue        = $totalValue.ToString('F2', $ic)
                    TotalCost         = $totalCost.ToString('F2', $ic)
                    TotalChange       = $totalChange.ToString('F2', $ic)
                    TotalChangePct    = $totalChangePct.ToString('F2', $ic)
                    TotalDayChange    = $totalDayChange.ToString('F2', $ic)
                    TotalDayChangePct = $totalDayChangePct.ToString('F2', $ic)
                    StaleQuoteTickers = (@($staleQuoteInfo.Keys | Sort-Object) -join ',')
                    MissingQuoteTickers = ($missingQuotes -join ',')
                    TWRRPct           = if ($csvMetricsAvailable -and $null -ne $twrr) { ($twrr * 100).ToString('F2', $ic) } else { "" }
                    MWRRPct           = if ($csvMetricsAvailable -and $null -ne $mwrr) { ($mwrr * 100).ToString('F2', $ic) } else { "" }
                    ExpensesTotal     = if ($csvMetricsAvailable) { $totalExpensesSustained.ToString('F2', $ic) } else { "" }
                    ExpensesOfGainPct = if ($csvMetricsAvailable -and $null -ne $costRatio) { $costRatio.ToString('F2', $ic) } else { "" }
                    Commissions       = if ($csvMetricsAvailable) { $totalCommissions.ToString('F2', $ic) } else { "" }
                    StampDuty         = if ($csvMetricsAvailable) { $totalStampDuty.ToString('F2', $ic) } else { "" }
                    CapitalGainTaxes  = if ($csvMetricsAvailable) { $totalWithholdingTaxes.ToString('F2', $ic) } else { "" }
                    BuyTrades         = if ($csvMetricsAvailable) { $buyCount } else { "" }
                    SellTrades        = if ($csvMetricsAvailable) { $sellCount } else { "" }
                    OpenPositions     = if ($csvMetricsAvailable) { $totalOpenPositions } else { $assets.Count }
                    ClosedPositions   = if ($csvMetricsAvailable) { $totalClosedPositions } else { "" }
                    FirstInvestDate   = if ($csvMetricsAvailable -and $firstInvestmentDate) { $firstInvestmentDate.ToString('dd/MM/yyyy') } else { "" }
                    LatestTradeDate   = if ($csvMetricsAvailable -and $latestTradeDate) { $latestTradeDate.ToString('dd/MM/yyyy') } else { "" }
                    DaysInvested      = if ($csvMetricsAvailable) { $investmentDurationFormatted } else { "" }
                    Deposited         = if ($csvMetricsAvailable) { $totalDeposited.ToString('F2', $ic) } else { "" }
                    Withdrawn         = if ($csvMetricsAvailable) { $totalWithdrawn.ToString('F2', $ic) } else { "" }
                    RealizedGain      = if ($csvMetricsAvailable) { $totalRealizedGain.ToString('F2', $ic) } else { "" }
                }

                $logTimestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
                Add-PortfolioLogEntry -Path $logPath -Stats $logStats -Timestamp $logTimestamp
            }
            catch {
                Add-DataIssue -Key "log-write" -Title "The log file could not be written" `
                    -Cause "Writing '$logPath' failed: $($_.Exception.Message)" `
                    -Effect "The values of this refresh are not saved in the history log." `
                    -Fix "Close programs that keep the file open (for example Excel), check the permissions, or change `$logFolder." `
                    -Example '$logFolder = $env:TEMP'
            }
        }

        # --- SNAPSHOT (for exports), ALLOCATION AND BENCHMARK ---
        $holdings = @(foreach ($item in $portfolio) {
                [pscustomobject]@{
                    Ticker   = $item.Ticker
                    Category = (Get-AssetCategory $item.Ticker $item.Name $item.QuoteType).Label.Trim()
                    Value    = $item.Value
                    Price    = $item.CurrentPrice
                }
            })
        $plan = Get-AllocationPlan -Holdings $holdings -Targets $targets -Tolerance $tolerancePoints -Contribution $script:contribution

        $periodRows = @()
        $sameFlows = $null
        $returnEndValue = $returnValue + $currentCashValue
        $benchmarkCashHistory = Get-CostNeutralCashHistory -CashHistory $cashHistory
        $refundedCosts = if ($benchmarkCashHistory.Count -gt 0) { $benchmarkCashHistory[-1].Balance - $cashHistory[-1].Balance } else { 0.0 }
        $benchmarkPortfolioValue = $returnEndValue + $refundedCosts
        $benchmarkPortfolioMwrr = $null
        if ($null -ne $benchmarkIndex) {
            $periodRows = @(Get-BenchmarkPeriods -Index $benchmarkIndex -Cashflows $cashflows -QtyHistory $qtyHistory `
                    -PriceSeriesByTicker $priceSeriesByTicker -TickerSuffix $tickerSuffix -CashHistory $benchmarkCashHistory `
                    -EndValue $benchmarkPortfolioValue -EndDate ([DateTime]::Today) -Available ($returnsAvailable -and -not $skipTwrrDueToMissingData))
            if ($returnsAvailable) {
                $sameFlows = Get-BenchmarkSameFlows -Index $benchmarkIndex -Cashflows $cashflows -EndDate ([DateTime]::Today)
                $benchmarkPortfolioMwrr = Get-XirrRobust -Cashflows (@($cashflows | Where-Object { $_.Type -ne "Cost" }) + @([pscustomobject]@{ Date = [DateTime]::Today; Amount = $benchmarkPortfolioValue }))
            }
        }

        $script:lastSnapshot = [pscustomobject]@{
            Timestamp  = Get-Date
            Totals     = [pscustomobject]@{
                Value = $totalValue; Cost = $totalCost; PL = $totalChange; PLPct = $totalChangePct
                DayChange = $totalDayChange; DayChangePct = $totalDayChangePct
                TWRRPct = if ($null -ne $twrr) { $twrr * 100 } else { $null }
                MWRRPct = if ($null -ne $mwrr) { $mwrr * 100 } else { $null }
                Deposited = $totalDeposited; Withdrawn = $totalWithdrawn; Expenses = $totalExpensesSustained; RealizedGain = $totalRealizedGain
            }
            Positions  = @(for ($i = 0; $i -lt $portfolio.Count; $i++) {
                    $item = $portfolio[$i]
                    [pscustomobject]@{
                        Ticker = $item.Ticker; Name = $item.Name; Category = $holdings[$i].Category
                        Quantity = [double]$item.Qty; AvgCost = [double]$item.AvgCost; Price = $item.CurrentPrice
                        Currency = "EUR"; QuoteCurrency = [string]$currencyByTicker[$item.Ticker]
                        Value = $item.Value; WeightPct = if ($totalValue -ne 0) { $item.Value / $totalValue * 100 } else { 0 }
                        Cost = [double]$item.AvgCost * [double]$item.Qty; PL = $item.Gain; PLPct = $item.GainPct
                        DayChange = $item.DayChangeTotal; DayChangePct = $item.DayChangePct
                        Stale = [bool]($staleQuoteInfo -and $staleQuoteInfo.ContainsKey($item.Ticker))
                    }
                })
            Allocation = $plan.Rows
            Benchmark  = [pscustomobject]@{
                Weights = $benchmarkWeights
                Periods = @($periodRows | ForEach-Object { [pscustomobject]@{ Period = $_.Period; From = $_.From.ToString('yyyy-MM-dd'); Portfolio = $_.Portfolio; Benchmark = $_.Benchmark } })
                SameFlows = $sameFlows
            }
            Issues     = @(Get-DataIssues | Select-Object Severity, Title, Cause)
        }

        if ($script:viewMode -eq "Benchmark") {
            $chartPeriod = $script:periodNames[$script:periodIndex]
            $chartPoints = Get-BenchmarkPerformanceSeries -Index $benchmarkIndex -Cashflows $cashflows -QtyHistory $qtyHistory `
                -PriceSeriesByTicker $priceSeriesByTicker -TickerSuffix $tickerSuffix -CashHistory $benchmarkCashHistory `
                -EndValue $benchmarkPortfolioValue -EndDate ([datetime]::Today) -Period $chartPeriod `
                -Available ($returnsAvailable -and -not $skipTwrrDueToMissingData)
            $hasChart = $null -ne $chartPoints -and $chartPoints.Count -ge 2
            $chartColor = if ($hasChart) { Get-BenchmarkComparisonColor $chartPoints[-1].Portfolio $chartPoints[-1].Benchmark } else { $White }
            $script:renderedTitle = "Benchmark comparison $((Get-Date).ToString('dd/MM/yyyy HH:mm'))"
            $severity = Get-HighestIssueSeverity
            $header = Get-ReportHeader -Title $script:renderedTitle -Width $consoleWidth -Severity $severity
            $viewLegend = Get-KeyLegend -Width $consoleWidth -View "Benchmark"
            $fullLines = Get-BenchmarkView -Weights $benchmarkWeights -Periods $periodRows -SameFlows $sameFlows `
                -PortfolioValue $benchmarkPortfolioValue -PortfolioMwrr $benchmarkPortfolioMwrr
            $statusRows = if ($script:statusMessage) { 1 } else { 0 }
            $chartFixedRows = if ($hasChart) { 3 } else { 2 }
            $contentBudget = [math]::Max(0, $consoleHeight - 3 - $viewLegend.Count - $statusRows)
            $compact = @($fullLines | Where-Object { (Get-VisibleLength $_) -ge $consoleWidth }).Count -gt 0 -or
                ($fullLines.Count + $chartFixedRows + 1) -gt $contentBudget
            $compactRows = @()
            if ($compact) {
                $viewLegend = Get-KeyLegend -Width $consoleWidth -View "BenchmarkCompact"
                $contentBudget = [math]::Max(0, $consoleHeight - 3 - $viewLegend.Count - $statusRows)
                $compactRows = @(if ($periodRows.Count -eq 0) { "Benchmark data unavailable." }
                    foreach ($row in $periodRows) {
                        $portfolioPct = if ($null -eq $row.Portfolio) { "N/A" } else { "$(Format-NumberLocalized ($row.Portfolio * 100) 2)%" }
                        $benchmarkPct = if ($null -eq $row.Benchmark) { "N/A" } else { "$(Format-NumberLocalized ($row.Benchmark * 100) 2)%" }
                        "$($row.Period): $portfolioPct / $benchmarkPct"
                    }
                    if ($null -ne $sameFlows) {
                        "  ${White}Benchmark value today:${Reset} EUR $(Format-Amount $sameFlows.Value)"
                        "  $(Get-BenchmarkComparisonColor $benchmarkPortfolioValue $sameFlows.Value)Your value today:${Reset} EUR $(Format-Amount $benchmarkPortfolioValue)"
                    })
                $maxRows = [math]::Max(0, $contentBudget - $chartFixedRows - 1)
                if ($compactRows.Count -gt $maxRows) {
                    $compactRows = if ($maxRows -gt 1) { @($compactRows | Select-Object -First ($maxRows - 1)) + @("... enlarge for more") }
                    elseif ($maxRows -eq 1) { @("... enlarge for more") } else { @() }
                }
            }
            $fixedContentRows = if ($compact) { $compactRows.Count } else { $fullLines.Count }
            $chartHeight = [math]::Max(1, $contentBudget - $fixedContentRows - $chartFixedRows)
            $chartRows = Get-BenchmarkChart -Points $chartPoints -Width ($consoleWidth - 3) -Height $chartHeight
            $chartLines = @("  ${chartColor}Portfolio${Reset} / ${White}Benchmark${Reset} ($chartPeriod)") + $chartRows
            if ($hasChart) {
                $chartFrom = [datetimeoffset]::FromUnixTimeSeconds($chartPoints[0].Timestamp).LocalDateTime.ToString("dd/MM/yyyy")
                $chartTo = [datetimeoffset]::FromUnixTimeSeconds($chartPoints[-1].Timestamp).LocalDateTime.ToString("dd/MM/yyyy")
                $chartLines += "  $chartFrom - $chartTo"
            }
            $viewLines = if ($compact) { $chartLines + @("") + $compactRows } else {
                Get-BenchmarkView -Weights $benchmarkWeights -Periods $periodRows -SameFlows $sameFlows `
                    -PortfolioValue $benchmarkPortfolioValue -PortfolioMwrr $benchmarkPortfolioMwrr -ChartLines $chartLines
            }
            $screenLines = [System.Collections.Generic.List[string]]::new()
            $screenLines.Add($header)
            foreach ($line in @($viewLines | Select-Object -First $contentBudget)) {
                if ((Get-VisibleLength $line) -ge $consoleWidth) {
                    $plain = $line -replace "\x1b\[[0-9;]*m", ""
                    $screenLines.Add($plain.Substring(0, $consoleWidth - 4) + "...")
                } else { $screenLines.Add($line) }
            }
            if ($script:statusMessage) {
                $status = $script:statusMessage
                if ($status.Length -ge $consoleWidth) { $status = $status.Substring(0, $consoleWidth - 4) + "..." }
                $screenLines.Add("${Gray}${status}${Reset}")
            }
            while ($screenLines.Count -lt $consoleHeight - $viewLegend.Count - 2) { $screenLines.Add("") }
            $screenLines.Add("")
            $screenLines.Add("=" * $consoleWidth)
            foreach ($line in $viewLegend) { $screenLines.Add($line) }
            if (-not $script:batchMode) { Clear-Host }
            Write-Host ("$ESC[2J$ESC[H" + ($screenLines -join "`n")) -NoNewline
            Set-AppTitle (Get-AppTitle -DayChange $totalDayChange -DayChangePct $totalDayChangePct `
                    -ShowValues ($showValuesInTitle -and -not $script:hideAmounts) -Severity $severity -Updated $dataTime)
            return
        }

        if ($script:viewMode -eq "Allocation") {
            $viewName = "Portfolio allocation"
            $viewLines = Get-AllocationView -Plan $plan -Tolerance $tolerancePoints -Contribution $script:contribution -Width $consoleWidth
            $script:renderedTitle = "$viewName $((Get-Date).ToString('dd/MM/yyyy HH:mm'))"
            $severity = Get-HighestIssueSeverity
            $header = Get-ReportHeader -Title $script:renderedTitle -Width $consoleWidth -Severity $severity
            $viewLegend = Get-KeyLegend -Width $consoleWidth -View $script:viewMode
            $overwideView = @($viewLines | Where-Object { (Get-VisibleLength $_) -ge $consoleWidth }).Count -gt 0
            if ($overwideView -or ($viewLines.Count + $viewLegend.Count + 5) -gt $consoleHeight) {
                $compactLines = [System.Collections.Generic.List[string]]::new()
                $compactLines.Add($viewName)
                if (-not $plan.HasTargets) { $compactLines.Add("No targets set.") }
                foreach ($row in $plan.Rows) {
                    $rowText = "$(Format-AllocationKey -Key $row.Key -Mode $plan.Mode -Width 0): $(Format-NumberLocalized $row.CurrentPct 1)%"
                    if ($plan.HasTargets) {
                        $targetText = if ($row.FixedTarget) { "EUR $(Format-Amount $row.TargetAmount)" } else { "$(Format-NumberLocalized $row.TargetPct 1)%" }
                        $rowText += " / $targetText target"
                    }
                    $compactLines.Add($rowText)
                }
                $contributionText = if ($script:editingContribution) {
                    "${ESC}[97;100mC${ESC}[49m${Gray}${ESC}[7montribution${ESC}[27m"
                } else { "${White}C${Gray}ontribution" }
                $viewLegend = @("${ESC}[91mEsc${Gray} back  ${White}Q${Gray}uit  ${contributionText}${Reset}")
                $availableViewRows = [math]::Max(1, $consoleHeight - 4 - $viewLegend.Count)
                $hiddenViewRows = $compactLines.Count -gt $availableViewRows
                $viewLines = @($compactLines | Select-Object -First ($availableViewRows - [int]$hiddenViewRows) | ForEach-Object {
                        if ((Get-VisibleLength $_) -ge $consoleWidth) {
                            $plain = $_ -replace "\x1b\[[0-9;]*m", ""
                            $plain.Substring(0, $consoleWidth - 4) + "..."
                        } else { $_ }
                    })
                if ($hiddenViewRows) { $viewLines += "... enlarge for more" }
            }
            $viewText = "$ESC[2J$ESC[H$header`n" + ($viewLines -join "`n") +
                "`n" + ("=" * $consoleWidth) + "`n" + ($viewLegend -join "`n")
            if ($script:statusMessage) {
                $viewStatus = $script:statusMessage
                if ($viewStatus.Length -ge $consoleWidth) { $viewStatus = $viewStatus.Substring(0, $consoleWidth - 4) + "..." }
                $viewText += "`n$viewStatus"
            }
            if (-not $script:batchMode) { Clear-Host }
            Write-Host $viewText -NoNewline
            Set-AppTitle (Get-AppTitle -DayChange $totalDayChange -DayChangePct $totalDayChangePct `
                    -ShowValues ($showValuesInTitle -and -not $script:hideAmounts) -Severity $severity -Updated $dataTime)
            return
        }

        $portfolio = @(Get-SortedPortfolio -Portfolio $portfolio.ToArray() -SortName $script:sortNames[$script:sortIndex])

        # Fixed footprint values for the per-asset sparkline: see $script:AssetGraphWidth /
        # $script:AssetGraphGap declared with Get-AssetSparklineLayout above. The actual width/height
        # used is decided further below, only once the table's line count is known (see Pass 1/1b).
        $assetGraphLayoutProbe = Get-AssetSparklineLayout -ConsoleWidth $consoleWidth
        $assetGraphGap = $assetGraphLayoutProbe.GraphGap

        $maxTitleWidth = 0
        foreach ($item in $portfolio) {
            $category = Get-AssetCategory $item.Ticker $item.Name $item.QuoteType
            $title = "$($category.Color)$($category.Label)$Reset ${White}$($item.Ticker) ${Reset}$($item.Name)${Reset}"
            $maxTitleWidth = [math]::Max($maxTitleWidth, (Get-VisibleLength $title))
        }

        $maxSingleSegmentLen = 0

        # --- Pass 1: build every asset's Segments (text only - no wrapping/graph sizing yet). ---
        $assetSegmentsByItem = [System.Collections.Generic.List[object]]::new()

        foreach ($item in $portfolio) {
            $weight = ($item.Value / $totalValue) * 100
            $gainColor = Get-TrendColor $item.Gain
            $dcColor = Get-TrendColor $item.DayChangeTotal

            $cat = Get-AssetCategory $item.Ticker $item.Name $item.QuoteType
            $labelFormatted = "$($cat.Color)$($cat.Label)$Reset"

            $qtyStr = if ($script:hideAmounts) { "***" } else { Format-TableCell $item.Qty (Format-QtyLocalized $item.Qty) }
            $avgCostStr = Format-TableCell $item.AvgCost (Format-NumberLocalized $item.AvgCost 2)
            $priceStr = Format-TableCell $item.CurrentPrice (Format-NumberLocalized $item.CurrentPrice 2)
            $valStr = if ($script:hideAmounts) { "***" } else { Format-TableCell $item.Value (Format-NumberLocalized $item.Value 2) }
            $weightStr = Format-TableCell $weight (Format-NumberLocalized $weight 2)

            $gainPctSign = if ($item.GainPct -gt 0) { "+" } else { "" }
            $dayPctSign = if ($item.DayChangePct -gt 0) { "+" } else { "" }
            $gainSign = if ($item.Gain -lt 0) { "-" } else { "" }
            $daySign = if ($item.DayChangeTotal -lt 0) { "-" } else { "" }

            $gainStr = if ($script:hideAmounts) { "***" } else { Format-TableCell $item.Gain ($gainSign + (Format-NumberLocalized ([math]::Abs($item.Gain)) 2)) }
            $gainPctStr = Format-TableCell $item.GainPct ($gainPctSign + (Format-NumberLocalized $item.GainPct 2))
            $dayStr = if ($script:hideAmounts) { "***" } else { Format-TableCell $item.DayChangeTotal ($daySign + (Format-NumberLocalized ([math]::Abs($item.DayChangeTotal)) 2)) }
            $dayPctStr = Format-TableCell $item.DayChangePct ($dayPctSign + (Format-NumberLocalized $item.DayChangePct 2))

            $graphColor = Get-TrendColor $item.DayChangeTotal

            $titleLine = "$labelFormatted ${White}$($item.Ticker) ${Reset}$($item.Name)${Reset}"
            $rawGainText = "{0} {1,9} ({2,6}%)" -f (Get-TrendArrow $item.Gain), $gainStr, $gainPctStr
            $rawDayText = "{0} {1,8} ({2,6}%)" -f (Get-TrendArrow $item.DayChangeTotal), $dayStr, $dayPctStr
            $gainFormatted = "{0,-21}" -f $rawGainText
            $dayFormatted = "{0,-21}" -f $rawDayText
            $coloredGain = "${gainColor}${gainFormatted}${Reset}"
            $coloredDay = "${dcColor}${dayFormatted}${Reset}"

            $titleWidth = Get-VisibleLength $titleLine
            if ($titleWidth -lt $maxTitleWidth) {
                $titleLine += " " * ($maxTitleWidth - $titleWidth)
            }

            $assetSegments = @(
                $titleLine
                (" ${Gray}Qty:${Reset} {0,4}  ${Gray}Avg:${Reset} {1,8}  ${Gray}Price:${Reset} {2,8}" -f $qtyStr, $avgCostStr, $priceStr)
                (" ${Gray}Value:${Reset} ${White}{0,9} ({1,5}%)${Reset}" -f $valStr, $weightStr)
                " ${Gray}P/L:${Reset} $coloredGain"
                " ${Gray}Day:${Reset} $coloredDay"
            )

            for ($segmentIndex = 0; $segmentIndex -lt $assetSegments.Count; $segmentIndex++) {
                $seg = $assetSegments[$segmentIndex]
                if ($segmentIndex -eq 0) { continue }
                $segLen = Get-VisibleLength $seg
                if ($segLen -gt $maxSingleSegmentLen) { $maxSingleSegmentLen = $segLen }
            }

            $assetSegmentsByItem.Add([pscustomobject]@{
                    Segments   = $assetSegments
                    GraphGap   = $assetGraphGap
                    GraphColor = $graphColor
                    Item       = $item
                })
        }

        $assetSegmentCount = if ($assetSegmentsByItem.Count -gt 0) { $assetSegmentsByItem[0].Segments.Count } else { 0 }

        # Share break points across ticker rows so columns stay aligned while each module remains
        # independently movable to the next line.
        function Get-GlobalBreaksBefore {
            param(
                [object[]]$Entries,
                [int]$TextWidth,
                [int]$SegmentCount
            )
            $breaks = New-Object bool[] ($SegmentCount)
            foreach ($entry in $Entries) {
                $itemBreaksBefore = Get-SegmentBreaksBefore -Segments $entry.Segments -ConsoleWidth $TextWidth -Separator "   " -ContinuationIndent "  "
                for ($breakIdx = 0; $breakIdx -lt $itemBreaksBefore.Count; $breakIdx++) {
                    if ($itemBreaksBefore[$breakIdx]) { $breaks[$breakIdx] = $true }
                }
            }
            return , $breaks
        }

        # Use the graph's minimum width so the text can use as much of the console as possible.
        # Every complete segment (title or labeled value) stays on one line unless the next
        # segment would exceed the available width.
        if ($assetGraphLayoutProbe.Enabled) {
            $globalGraphWidth = $script:AssetGraphWidth
            $textWidth = [math]::Max(1, $consoleWidth - $globalGraphWidth - $assetGraphGap)
            $globalBreaksBefore = Get-GlobalBreaksBefore -Entries $assetSegmentsByItem -TextWidth $textWidth -SegmentCount $assetSegmentCount
            $breakCount = (@($globalBreaksBefore) | Where-Object { $_ }).Count
            $lineCount = 1 + $breakCount
            $graphStartLine = if ($assetSegmentCount -gt 1 -and $globalBreaksBefore[1]) { 1 } else { 0 }
            $globalGraphHeight = [math]::Max(1, $lineCount - $graphStartLine)
        }
        else {
            # No sparkline at all: wrap against the full console width.
            $globalGraphHeight = 0
            $globalBreaksBefore = Get-GlobalBreaksBefore -Entries $assetSegmentsByItem -TextWidth $consoleWidth -SegmentCount $assetSegmentCount
            $graphStartLine = 0
        }

        if (-not $assetGraphLayoutProbe.Enabled) { $globalGraphWidth = 0 }

        $layoutLineCount = 1 + (@($globalBreaksBefore) | Where-Object { $_ }).Count
        if ($layoutLineCount -gt 2) {
            # Omit the combined Qty/Avg/Price block before allowing the ticker layout to use a third line.
            foreach ($entry in $assetSegmentsByItem) {
                $entry.Segments = @($entry.Segments[0], $entry.Segments[2], $entry.Segments[3], $entry.Segments[4])
            }
            $assetSegmentCount = if ($assetSegmentsByItem.Count -gt 0) { $assetSegmentsByItem[0].Segments.Count } else { 0 }

            $maxSingleSegmentLen = 0
            foreach ($entry in $assetSegmentsByItem) {
                for ($segmentIndex = 1; $segmentIndex -lt $entry.Segments.Count; $segmentIndex++) {
                    $segmentLen = Get-VisibleLength $entry.Segments[$segmentIndex]
                    if ($segmentLen -gt $maxSingleSegmentLen) { $maxSingleSegmentLen = $segmentLen }
                }
            }

            $textWidth = if ($assetGraphLayoutProbe.Enabled) {
                [math]::Max(1, $consoleWidth - $globalGraphWidth - $assetGraphGap)
            }
            else {
                $consoleWidth
            }
            $globalBreaksBefore = Get-GlobalBreaksBefore -Entries $assetSegmentsByItem -TextWidth $textWidth -SegmentCount $assetSegmentCount
            $layoutLineCount = 1 + (@($globalBreaksBefore) | Where-Object { $_ }).Count
            if ($assetGraphLayoutProbe.Enabled) {
                $graphStartLine = if ($assetSegmentCount -gt 1 -and $globalBreaksBefore[1]) { 1 } else { 0 }
                $globalGraphHeight = [math]::Max(1, $layoutLineCount - $graphStartLine)
            }
        }

        # --- Pass 2: replay the SAME break points for every asset (Get-LinesFromBreaks), so all rows
        # share an identical line structure, using the sparkline height/width already decided above. ---
        $assetRenderInfos = [System.Collections.Generic.List[object]]::new()

        foreach ($entry in $assetSegmentsByItem) {
            $wrappedTextLines = Get-LinesFromBreaks -Segments $entry.Segments -BreaksBefore $globalBreaksBefore -Separator "   " -ContinuationIndent "  "
            if ($wrappedTextLines.Count -eq 0) { $wrappedTextLines = @("") }

            $assetRenderInfos.Add([pscustomobject]@{
                    Segments         = $entry.Segments
                    GraphWidth       = $globalGraphWidth
                    GraphGap         = $entry.GraphGap
                    GraphHeight      = $globalGraphHeight
                    WrappedTextLines = $wrappedTextLines
                    GraphColor       = $entry.GraphColor
                    Item             = $entry.Item
                })
        }

        $maxTextWidth = 0
        foreach ($renderInfo in $assetRenderInfos) {
            for ($lineIndex = $graphStartLine; $lineIndex -lt $renderInfo.WrappedTextLines.Count; $lineIndex++) {
                $line = $renderInfo.WrappedTextLines[$lineIndex]
                $lineLen = Get-VisibleLength $line
                if ($lineLen -gt $maxTextWidth) { $maxTextWidth = $lineLen }
            }
        }
        $graphColumnStart = if ($maxTextWidth -gt 0) { $maxTextWidth + $script:AssetGraphGap } else { 0 }

        # Clamp the graph column so that text + gap + graph never exceeds $consoleWidth: without
        # this, some combinations of console width and metric values pushed the
        # printed line width past the console's actual width, causing the terminal to auto-wrap
        # mid-line (splitting braille glyphs and injecting stray newlines into the sparkline).
        # Write-WrappedSegmentsWithRightGraph re-wraps each asset's text against the (possibly
        # narrower) clamped column, so this only ever adds text lines - it never truncates or
        # overlaps the graph.
        $maxGraphWidthUsed = 0
        foreach ($renderInfo in $assetRenderInfos) {
            if ($renderInfo.GraphWidth -gt $maxGraphWidthUsed) { $maxGraphWidthUsed = $renderInfo.GraphWidth }
        }
        if ($maxGraphWidthUsed -gt 0) {
            $maxAllowedGraphColumnStart = $consoleWidth - $script:AssetGraphGap - $maxGraphWidthUsed
            if ($graphColumnStart -gt $maxAllowedGraphColumnStart) {
                $graphColumnStart = [math]::Max(1, $maxAllowedGraphColumnStart)
            }
        }

        # Whole segments (individual label/value pairs) are never split, so the graph column
        # can never start before the widest single segment ends - otherwise that segment alone
        # would overflow into (or past) the graph, wrapping the terminal mid-line. If honoring
        # that minimum would leave no usable room for even the narrowest sparkline, drop the
        # per-asset graphs entirely for this render instead of printing a garbled line.
        $minRequiredGraphColumnStart = $maxSingleSegmentLen + 1
        if ($maxGraphWidthUsed -gt 0 -and ($minRequiredGraphColumnStart + $script:AssetGraphGap + $script:AssetGraphWidth) -gt $consoleWidth) {
            foreach ($renderInfo in $assetRenderInfos) { $renderInfo.GraphWidth = 0 }
            $graphColumnStart = 0
        }
        elseif ($graphColumnStart -lt $minRequiredGraphColumnStart) {
            $graphColumnStart = $minRequiredGraphColumnStart
            $maxAllowedGraphWidth = [math]::Max(0, $consoleWidth - $graphColumnStart - $script:AssetGraphGap)
            foreach ($renderInfo in $assetRenderInfos) {
                if ($renderInfo.GraphWidth -gt $maxAllowedGraphWidth) { $renderInfo.GraphWidth = $maxAllowedGraphWidth }
            }
        }

        $missingIntradayTickers = @($assets | Where-Object {
                -not $intradayData.ContainsKey($_.Ticker) -or
                @($intradayData[$_.Ticker] | Where-Object { -not [double]::IsNaN([double]$_) }).Count -eq 0
            } | ForEach-Object { $_.Ticker })
        if ($missingIntradayTickers.Count -gt 0) {
            Add-DataIssue -Key "intraday" -Title "No price data for today for: $($missingIntradayTickers -join ', ')" `
                -Cause "Yahoo Finance returned no prices during today's session for these assets (market closed, holiday, very illiquid asset or failed download)." `
                -Effect "Their small 'today' graph is empty and the 'Performance today' chart is incomplete." `
                -Fix "Nothing to do on a closed market. Otherwise wait for the next refresh." `
                -Example "https://finance.yahoo.com/quote/VWCE.MI"
        }
        $foreignCurrencies = @($currencyByTicker.Values | Where-Object { $_ -cne "EUR" } | Sort-Object -Unique)
        if ($foreignCurrencies.Count -gt 0) {
            $foreignTickers = @($assets | Where-Object { $currencyByTicker[$_.Ticker] -and $currencyByTicker[$_.Ticker] -cne "EUR" } | ForEach-Object { "$($_.Ticker) ($($currencyByTicker[$_.Ticker]))" })
            Add-DataIssue -Key "currency" -Severity Note -Title "How foreign currencies are converted to euros" `
                -Cause "These assets are quoted in another currency: $($foreignTickers -join ', ')." `
                -Effect "'Intraday FX' means the exchange rate during the day. pfpeek does not follow it: every point of today's chart is converted with the latest exchange rate (only the starting point uses the previous close rate), so the chart does not show how the currency moved hour by hour.`nFor assets listed in `$manualAssets, the average cost you typed is also converted at today's rate, not at the rate of the day you bought: their P/L ignores currency gains or losses since the purchase." `
                -Fix "Nothing is broken. For an exact P/L of an asset in `$manualAssets, record the purchase in movimentiAggiuntivi.csv with the euros you really paid (plus the matching deposit) and remove it from `$manualAssets." `
                -Example "15-01-2025;17-01-2025;Conferimento con bonifico;;;;Deposit for BTC;;104,50;;EUR;`n15-01-2025;17-01-2025;Acquisto;BTC-USD;;;Bought elsewhere;0,001197;-104,50;;EUR;"
        }
        if ($csvMetricsAvailable -and $totalCommissions -gt 0) {
            Add-DataIssue -Key "commissions" -Severity Note -Title "Commissions are not included in the P/L of each position" `
                -Cause "The Directa CSV does not say which purchase or sale a commission belongs to." `
                -Effect "P/L of the positions is slightly better than the real one. Commissions are shown in the expense summary at the bottom." `
                -Fix "Nothing to do." `
                -Example "P/L 100,00 with commissions of 5,00 means a net result of 95,00."
        }
        if ($csvMetricsAvailable -and $manualOnlyTickers.Count -gt 0) {
            Add-DataIssue -Key "manual-assets" -Severity Note -Title "TWRR and MWRR exclude: $($manualOnlyTickers -join ', ')" `
                -Cause "These assets come from `$manualAssets and have no transactions (dates and amounts), which returns require." `
                -Effect "They are included in Value and P/L, but not in TWRR and MWRR." `
                -Fix "To include them, record their purchases in movimentiAggiuntivi.csv (with the matching deposits) and remove them from `$manualAssets." `
                -Example "15-01-2025;17-01-2025;Conferimento con bonifico;;;;Deposit for BTC;;104,50;;EUR;`n15-01-2025;17-01-2025;Acquisto;BTC-USD;;;Bought elsewhere;0,001197;-104,50;;EUR;"
        }

        if ($script:forceCompactReport) {
            $script:renderedTitle = "Portfolio performance $((Get-Date).ToString('dd/MM/yyyy HH:mm'))"
            $severity = Get-HighestIssueSeverity
            $lines = [System.Collections.Generic.List[string]]::new()
            $lines.Add((Get-ReportHeader -Title $script:renderedTitle -Width $consoleWidth -Severity $severity))
            $dayAmount = if ($script:hideAmounts) { "***" } else { Format-NumberLocalized $totalDayChange 2 }
            $dayPercent = Format-NumberLocalized $totalDayChangePct 2
            $lines.Add("Daily: $(Get-TrendColor $totalDayChange)$dayAmount ($dayPercent%)$Reset")

            $assetLines = [System.Collections.Generic.List[string]]::new()
            foreach ($item in $portfolio) {
                $category = Get-AssetCategory $item.Ticker $item.Name $item.QuoteType
                $amount = if ($script:hideAmounts) { "***" } else { Format-NumberLocalized $item.DayChangeTotal 2 }
                $percent = Format-NumberLocalized $item.DayChangePct 2
                $assetLines.Add("$($category.Foreground)$($item.Ticker)${Reset}  Day: $(Get-TrendColor $item.DayChangeTotal)$amount ($percent%)${Reset}")
            }
            foreach ($asset in $assets) {
                if (@($portfolio | Where-Object { $_.Ticker -eq $asset.Ticker }).Count -eq 0) {
                    $category = Get-AssetCategory $asset.Ticker $asset.Ticker
                    $assetLines.Add("$($category.Foreground)$($asset.Ticker)${Reset}  Day: N/A")
                }
            }

            $legendLines = if ($script:batchMode) { @() } else { @(Get-KeyLegend -Width $consoleWidth) }
            $remaining = $consoleHeight - 1 - $lines.Count - $assetLines.Count
            $minimumHeight = $lines.Count + $assetLines.Count + 2
            if ($remaining -lt 1) {
                Show-ConsoleSizeWarning -RequiredWidth $minWidth -RequiredHeight $minimumHeight
                & $renderScreen
                return
            }
            $showLegend = ($remaining -ge (1 + $legendLines.Count)) -and
                (@($legendLines | Where-Object { (Get-VisibleLength $_) -ge $consoleWidth }).Count -eq 0)
            if ($legendLines.Count -gt 0) {
                $firstLegend = [regex]::Replace($legendLines[0], "\x1b\[[0-9;]*m", "")
                if ($firstLegend -notmatch "Period:.*Sort:") { $showLegend = $false }
            }
            if ($showLegend) { $remaining -= $legendLines.Count }
            $chartHeight = [math]::Min(3, $remaining)
            foreach ($row in @(Get-BrailleSparkline -values $portfolioIntradayFiltered -height $chartHeight -targetWidth $targetChartWidth -visibleRatio $intradayRatio)) {
                $lines.Add(" $(Get-TrendColor $totalDayChange)$row$Reset")
            }
            foreach ($line in $assetLines) { $lines.Add($line) }
            if ($showLegend) { foreach ($line in $legendLines) { $lines.Add($line) } }
            $tooWide = @($lines | Where-Object { (Get-VisibleLength $_) -ge $consoleWidth })
            if ($tooWide.Count -gt 0) {
                $needed = ($tooWide | ForEach-Object { Get-VisibleLength $_ } | Measure-Object -Maximum).Maximum + 1
                Show-ConsoleSizeWarning -RequiredWidth $needed -RequiredHeight $minimumHeight
                & $renderScreen
                return
            }
            $outputText = "$ESC[2J$ESC[H" + ($lines -join "`n")
            if ($script:batchMode) {
                if (-not $Once) { return }
                $outputText = $outputText.Replace("$ESC[2J$ESC[H", "")
            }
            else { Clear-Host }
            $script:lastRenderedConsoleWidth = $consoleWidth
            $script:lastRenderedConsoleHeight = $consoleHeight
            Write-Host $outputText -NoNewline
            Set-AppTitle (Get-AppTitle -DayChange $totalDayChange -DayChangePct $totalDayChangePct `
                    -ShowValues ($showValuesInTitle -and -not $script:hideAmounts) -Severity $severity -Updated $dataTime)
            return
        }

        # --- FIXED ROWS & CHART HEIGHT CALCULATION ---
        # The asset table has already been laid out above using the exact same wrapping/break logic
        # used by the renderer below. Reserve its REAL number of printed lines instead of estimating
        # from console-width bands. Each asset also gets one blank separator line after it.
        $fixedRows = 0
        # Graphs block:
        $fixedRows += 4 # Performance today header + Prev/Now + timeline + separator
        if (-not $compactLayout) { $fixedRows += 3 } # Performance since header + timeline + separator
        # Summary block:
        $fixedRows += 2 # Minimum, when console is wide enough and $useCsvPortfolio=$false
        if ($csvMetricsAvailable) {
            if ($compactLayout) {
                $fixedRows += 1
            }
            else {
            # Measured (not guessed) row count: replays the exact same wrapping the E-bis section
            # further below will use to print $m2..$m9, so the reserved space always matches reality
            # - including when it wraps to more than 1 line per group at narrow console widths.
            $summaryGroup1Rows = Get-WrappedSegmentRowCount -Segments @(" $m2", $m3, $m4, $m5, $m6) -ConsoleWidth $consoleWidth -Separator "  " -ContinuationIndent " "
            $summaryGroup2Rows = Get-WrappedSegmentRowCount -Segments @(" $m7", "  $m8", "= $m9") -ConsoleWidth $consoleWidth -Separator " " -ContinuationIndent "                       "
            $fixedRows += $summaryGroup1Rows + $summaryGroup2Rows
            }
        }
        elseif (-not $csvMetricsAvailable) {
            if ($consoleWidth -lt 95 ) { $fixedRows += 1 }
        }
        # Assets table block: use the actual final row count from the shared break points.
        $assetRowsPerItem = if ($assetRenderInfos.Count -gt 0) {
            [math]::Max(1, @($assetRenderInfos[0].WrappedTextLines).Count)
        }
        else {
            0
        }
        $omitAssetSeparators = $false
        if ($assets.Count -gt 0) {
            $fixedRows += $assets.Count * ($assetRowsPerItem + 1)
        }
        # Some space for elaborated PS Prompts at the bottom of the screen:
        $fixedRows += 2
        # Footer: the separator takes the place of the last blank asset row, the legend is extra.
        $legendLines = if ($script:batchMode) { @() } else { Get-KeyLegend -Width $consoleWidth }
        $fixedRows += $legendLines.Count

        $availableHeightForCharts = $consoleHeight - $fixedRows
        if ($assets.Count -gt 0 -and $availableHeightForCharts -lt (2 * $minChartHeight)) {
            $fixedRows -= $assets.Count
            $omitAssetSeparators = $true
            if (-not $script:batchMode) { $fixedRows += 1 }
            $availableHeightForCharts = $consoleHeight - $fixedRows
        }
        $calculatedChartHeight = [math]::Max($minChartHeight, [int][math]::Floor($availableHeightForCharts / 2))

        # Period of the historical chart (key P)
        $periodName = $script:periodNames[$script:periodIndex]
        $chartTimestamps = $customTimestamps
        $chartValues = $portfolioCustom
        if ($periodName -ne "All" -and $null -ne $customTimestamps -and $customTimestamps.Count -eq $portfolioCustom.Count) {
            $first = Get-PeriodStartIndex -Timestamps $customTimestamps -Period $periodName -Today ([DateTime]::Today)
            $chartTimestamps = [long[]]@($customTimestamps[$first..($customTimestamps.Count - 1)])
            $chartValues = [System.Collections.Generic.List[double]]::new()
            for ($i = $first; $i -lt $portfolioCustom.Count; $i++) { $chartValues.Add($portfolioCustom[$i]) }
        }

        # Chart Generation with Dynamic Height
        $intradayChartRows = Get-BrailleSparkline -values $portfolioIntradayFiltered -height $calculatedChartHeight -targetWidth $targetChartWidth -visibleRatio $intradayRatio
        $intradayTimelineRow = Get-IntradayTimelineRow -targetWidth $targetChartWidth

        $customChartRows = Get-BrailleSparkline -values $chartValues -height $calculatedChartHeight -targetWidth $targetChartWidth -Filled
        $customTimelineRow = if ($periodName -in "1M") { Get-TimelineRow -timestamps $chartTimestamps -targetWidth $targetChartWidth }
        else { Get-YearlyTimelineRow -timestamps $chartTimestamps -targetWidth $targetChartWidth }

        $outputBuffer = [System.Text.StringBuilder]::new()

        $null = $outputBuffer.Append("$ESC[2J$ESC[H")

        # A. INTRADAY Chart Block
        $script:renderedTitle = "Portfolio performance $((Get-Date).ToString('dd/MM/yyyy HH:mm'))"
        # The hint placeholder is filled in at the end, once all issues are known.
        $hintPlaceholder = "{pfpeek-issue-hint}"
        $null = $outputBuffer.AppendLine($hintPlaceholder)

        $intraFirstVal = $portfolioPrevCloseValue
        $intraLastVal = if ($portfolioIntradayFiltered.Count -gt 0) { $portfolioIntradayFiltered[-1] } else { 0 }
        $intraChartColor = Get-TrendColor $totalDayChange

        # Prepend "+" to positive percentage values, remove "+" from positive absolute values
        $intraChangePct = $totalDayChangePct
        $pctSign = if ($intraChangePct -gt 0) { "+" } elseif ($intraChangePct -lt 0) { "" } else { "" }
        $pctColor = Get-TrendColor $intraChangePct
        $pctFormatted = "$pctColor$pctSign$(Format-NumberLocalized $intraChangePct 2)%$Reset"
        $cleanPctStr = "$pctSign$(Format-NumberLocalized $intraChangePct 2)%"

        $intraDelta = $totalDayChange
        $deltaColor = Get-TrendColor $intraDelta
        $deltaSign = if ($intraDelta -lt 0) { "-" } else { "+" }
        $deltaValueStr = $deltaSign + (Format-NumberLocalized ([math]::Abs($intraDelta)) 2)

        $cleanNowStr = "Now: " + $deltaValueStr + " (" + $cleanPctStr + ")"

        if ($script:hideAmounts) {
            $deltaValueStr = "***"
            $cleanNowStr = "Now: " + $deltaValueStr + " (" + $cleanPctStr + ")"
        }
        $labelPrev = "Prev: " + (Format-Amount $intraFirstVal)
        $labelNow = "Now: " + "${deltaColor}${deltaValueStr}${Reset}" + " (" + $pctFormatted + ")"

        $consoleXNow = [int][math]::Round($intradayRatio * ($targetChartWidth - 1))
        $startNow = $consoleXNow - [int]($cleanNowStr.Length / 2)

        $maxStartNow = $targetChartWidth - $cleanNowStr.Length
        if ($startNow -gt $maxStartNow) { $startNow = $maxStartNow }

        $minStartNow = $labelPrev.Length + 2
        if ($startNow -lt $minStartNow) { $startNow = $minStartNow }

        $spacesCount = $startNow - $labelPrev.Length
        if ($spacesCount -lt 1) { $spacesCount = 1 }

        $headerValuesLine = $labelPrev + (" " * $spacesCount) + $labelNow
        $null = $outputBuffer.AppendLine(" ${Reset}${headerValuesLine}${Reset}")

        foreach ($row in $intradayChartRows) {
            $null = $outputBuffer.AppendLine(" ${intraChartColor}${row}${Reset}")
        }
        $null = $outputBuffer.AppendLine(" ${Gray}${intradayTimelineRow}${Reset}")
        $null = $outputBuffer.AppendLine("-" * $consoleWidth)

        # D. Custom Historical Chart Block
        if (-not $compactLayout) {
            $periodText = if ($periodName -eq "All") { "since ${startDateConfig}" } else { "- last $periodName" -replace 'last YTD', 'year to date' }
            $null = $outputBuffer.AppendLine("${White}Current holdings at historical prices $periodText${Reset}")
            $cFirstVal = if ($chartValues.Count -gt 0) { $chartValues[0] } else { 0 }
            $cLastVal = if ($chartValues.Count -gt 0) { $chartValues[-1] } else { 0 }
            $cChartColor = Get-TrendColor ($cLastVal - $cFirstVal)

            foreach ($row in $customChartRows) {
                $null = $outputBuffer.AppendLine(" ${cChartColor}${row}${Reset}")
            }
            $null = $outputBuffer.AppendLine(" ${Gray}${customTimelineRow}${Reset}")
            $null = $outputBuffer.AppendLine("=" * $consoleWidth)
        }

        # E. Summary Row
        $dcColor = Get-TrendColor $totalDayChange
        $tcColor = Get-TrendColor $totalChange

        if ($csvMetricsAvailable -and $null -ne $twrr) {
            $twrrColor = Get-TrendColor $twrr
            $twrrPctVal = $twrr * 100
            $twrrSign = if ($twrrPctVal -gt 0) { "+" } else { "" }
            $twrrStr = "TWRR: ${twrrColor}${twrrSign}$(Format-NumberLocalized $twrrPctVal 2)% ${Reset}annual"
        }
        elseif ($csvMetricsAvailable) {
            $twrrStr = "TWRR: N/A"
        } else {
            $twrrStr = ""
        }

        if ($csvMetricsAvailable -and $null -ne $mwrr) {
            $mwrrColor = Get-TrendColor $mwrr
            $mwrrPctVal = $mwrr * 100
            $mwrrSign = if ($mwrrPctVal -gt 0) { "+" } else { "" }
            $mwrrStr = "MWRR: ${mwrrColor}${mwrrSign}$(Format-NumberLocalized $mwrrPctVal 2)% ${Reset}annual"
        }
        elseif ($csvMetricsAvailable) {
            $mwrrStr = "MWRR: N/A"
        } else {
            $mwrrStr = ""
        }

        $totDayChangeSign = if ($totalDayChange -lt 0) { "-" } else { "" }
        $totDayChangePctSign = if ($totalDayChangePct -gt 0) { "+" } else { "" }
        $totChangeSign = if ($totalChange -lt 0) { "-" } else { "" }
        $totChangePctSign = if ($totalChangePct -gt 0) { "+" } else { "" }

        $totDayChangeStr = $totDayChangeSign + (Format-Amount ([math]::Abs($totalDayChange)))
        $totDayChangePctStr = $totDayChangePctSign + (Format-NumberLocalized $totalDayChangePct 2)
        $totChangeStr = $totChangeSign + (Format-Amount ([math]::Abs($totalChange)))
        $totChangePctStr = $totChangePctSign + (Format-NumberLocalized $totalChangePct 2)
        $totValueStr = Format-Amount $totalValue
        $totCostStr = Format-Amount $totalCost

        $s1 = "Day change: ${dcColor}$(Get-TrendArrow $totalDayChange) $totDayChangeStr ($totDayChangePctStr%)$Reset"
        $s2 = $twrrStr
        $s3 = $mwrrStr
        $s4 = "P/L: ${tcColor}$(Get-TrendArrow $totalChange) $totChangeStr ($totChangePctStr%)${Reset} = ${Gray}Value EUR ${White}$totValueStr${Reset} - ${Gray}Cost EUR ${White}$totCostStr${Reset}"

        if ($compactLayout) {
            Write-WrappedSegments -OutputBuffer $outputBuffer -Segments @(" $s1") -ConsoleWidth $consoleWidth -Separator " " -ContinuationIndent ""
        }
        else {
            Write-WrappedSegments -OutputBuffer $outputBuffer -Segments @(" $s1 ", " $s2 ", " $s3 ", " $s4", "$s5") -ConsoleWidth $consoleWidth -Separator " " -ContinuationIndent ""

            # E-bis. Portfolio Metrics (Responsive layout)
            if ($csvMetricsAvailable) {
                Write-WrappedSegments -OutputBuffer $outputBuffer -Segments @(" $m2", $m3, $m4, $m5, $m6) -ConsoleWidth $consoleWidth -Separator "  " -ContinuationIndent " "
                Write-WrappedSegments -OutputBuffer $outputBuffer -Segments @(" $m7", "  $m8", "= $m9") -ConsoleWidth $consoleWidth -Separator " " -ContinuationIndent "                       "
            }
        }


        $null = $outputBuffer.AppendLine("-" * $consoleWidth)

        foreach ($renderInfo in $assetRenderInfos) {
            $graphRows = @()
            if ($renderInfo.GraphWidth -gt 0) {
                $graphRows = @([string]([char]0x2800) * $renderInfo.GraphWidth) * $renderInfo.GraphHeight
                if ($intradayData.ContainsKey($renderInfo.Item.Ticker)) {
                    # Only consider steps up to "now" (same $currentStepLimit used for the main
                    # portfolio chart), and pass the matching $intradayRatio so the plotted
                    # portion of the graph stops exactly at the current hour, leaving the
                    # remaining (future) hours blank instead of stretching known data across
                    # the full width.
                    $knownSoFar = @($intradayData[$renderInfo.Item.Ticker][0..$currentStepLimit] | Where-Object { -not [double]::IsNaN($_) })
                    if ($knownSoFar.Count -gt 1) {
                        $renderedRows = @(Get-BrailleSparkline -values $knownSoFar -height $renderInfo.GraphHeight -targetWidth $renderInfo.GraphWidth -visibleRatio $intradayRatio)
                        if ($renderedRows.Count -gt 0) { $graphRows = $renderedRows }
                    }
                }
            }

            Write-WrappedSegmentsWithRightGraph -OutputBuffer $outputBuffer -Segments $renderInfo.Segments -ConsoleWidth $consoleWidth -Separator "   " -ContinuationIndent "  " -GraphRows $graphRows -GraphWidth $renderInfo.GraphWidth -GraphGap $renderInfo.GraphGap -GraphColumnStart $graphColumnStart -GraphColor $renderInfo.GraphColor -Reset $Reset -GraphStartLine $graphStartLine -BreaksBefore $globalBreaksBefore

            if (-not $omitAssetSeparators) { $null = $outputBuffer.AppendLine("") }
        }

        if (-not $script:batchMode) {
            if (-not $omitAssetSeparators) { $outputBuffer.Length -= [Environment]::NewLine.Length }
            $null = $outputBuffer.AppendLine("=" * $consoleWidth)
            if ($script:statusMessage) {
                $status = $script:statusMessage
                if ($status.Length -ge $consoleWidth) { $status = $status.Substring(0, $consoleWidth - 1) }
                $null = $outputBuffer.AppendLine("${Gray}$status${Reset}")
            }
            else {
                foreach ($line in $legendLines) { $null = $outputBuffer.AppendLine($line) }
            }
        }

        $severity = Get-HighestIssueSeverity
        $header = Get-ReportHeader -Title $script:renderedTitle -Width $consoleWidth -Severity $severity
        $outputText = $outputBuffer.ToString().Replace($hintPlaceholder, $header)
        $requiredHeight = [math]::Max(1, [regex]::Matches($outputText, "`n").Count + 1)
        $requiredWidth = [math]::Max($minWidth, $consoleWidth)
        $currentSize = Get-ConsoleDimensions
        if ($null -eq $currentSize) { throw "Unable to determine console dimensions before rendering." }
        $overwide = @($outputText -split "`r?`n" | Where-Object { (Get-VisibleLength $_) -gt $consoleWidth }).Count -gt 0
        if (-not $script:batchMode -and ($currentSize.Width -lt $requiredWidth -or $currentSize.Height -lt $requiredHeight -or $overwide)) {
            $oldRedraw = $script:isResizeRedraw
            $script:isResizeRedraw = $true
            try {
                if (-not $script:hideAssetGraphs) { $script:hideAssetGraphs = $true }
                else { $script:forceCompactReport = $true }
                & $renderScreen
            }
            finally {
                $script:hideAssetGraphs = $false
                $script:forceCompactReport = $false
                $script:isResizeRedraw = $oldRedraw
            }
            return
        }
        $script:lastRenderedConsoleWidth = $currentSize.Width
        $script:lastRenderedConsoleHeight = $currentSize.Height
        if ($script:batchMode) {
            if (-not $Once) { return }
            # Print after the prompt instead of clearing the screen.
            $outputText = $outputText.Replace("$ESC[2J$ESC[H", "")
        }
        # Clear only now, so the previous report stays on screen while data is refreshing.
        else { Clear-Host }
        Write-Host $outputText -NoNewline
        Set-AppTitle (Get-AppTitle -DayChange $totalDayChange -DayChangePct $totalDayChangePct `
                -ShowValues ($showValuesInTitle -and -not $script:hideAmounts) -Severity (Get-HighestIssueSeverity) -Updated $dataTime)
    }

    $dataTime = $quoteDataTime
    & $renderScreen
    if ($batchMode) {
        if ($Export) {
            try {
                if ($null -eq $script:lastSnapshot) { throw "No data to export." }
                $saved = Export-PfPeekSnapshot -Snapshot $script:lastSnapshot -Format $Export -Directory $script:exportDirectory
                Write-Host "Snapshot saved to $saved"
            }
            catch {
                Write-Warning "Export failed: $($_.Exception.Message)"
                $batchExitCode = 1
            }
        }
        foreach ($issue in @(Get-DataIssues | Where-Object { $_.Severity -ne "Note" })) {
            Write-Host "$($issue.Severity.ToUpper()): $($issue.Title)" -ForegroundColor (Get-SeverityStyle $issue.Severity).Color
        }
        break
    }
    if (Wait-ForRefresh -Deadline (Get-Date).AddMinutes($refreshCountdown) -OnResize $renderScreen) { break }
}
}
finally {
    Restore-ProgressView
    if ($null -ne $originalTitle) { Set-AppTitle $originalTitle }
}
if ($batchExitCode -ne 0) { exit $batchExitCode }
