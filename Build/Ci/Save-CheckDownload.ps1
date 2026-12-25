<#
.SYNOPSIS
Downloads one file for a check and retries while its server is unavailable.
.DESCRIPTION
HTTP 5xx, 429 and 408 responses, connection errors and broken transfers are retried with growing pauses for a few
minutes. Any other response, a file above the size limit and a wrong hash fail at once.
A file with an expected hash is kept in the folder named by OFFICEIMO_DOWNLOAD_CACHE, when that is set, and is used
from there only after its hash was checked again. Works in Windows PowerShell 5.1 and PowerShell 7.
.PARAMETER Uri
Address of the file. GitHub release files are read through the GitHub API when GITHUB_TOKEN is set.
.PARAMETER DestinationPath
File to write. An existing file is replaced.
.PARAMETER Sha256
Expected SHA-256. Without it the file is neither verified nor cached.
.PARAMETER MaximumBytes
Largest accepted size.
.PARAMETER RetryDelaySeconds
Pause before each retry. A longer Retry-After response is honoured up to two minutes.
.EXAMPLE
./Build/Ci/Save-CheckDownload.ps1 -Uri https://example.com/a.zip -DestinationPath a.zip -Sha256 $hash
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [uri] $Uri,
    [Parameter(Mandatory)] [string] $DestinationPath,
    [ValidatePattern('^([0-9a-fA-F]{64})?$')] [string] $Sha256 = '',
    [ValidateRange(1, [long]::MaxValue)] [long] $MaximumBytes = 512MB,
    [int[]] $RetryDelaySeconds = @(5, 10, 20, 40, 60, 60)
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Net.Http
if ($PSVersionTable.PSVersion.Major -lt 6) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
}

function Test-Transient([Exception] $Exception) {
    for ($current = $Exception; $current; $current = $current.InnerException) {
        if ($current -is [Net.Http.HttpRequestException] -or $current -is [IO.IOException] -or
            $current -is [OperationCanceledException] -or $current -is [Net.WebException]) { return $true }
    }
    $false
}

# Makes one attempt. Returns nothing on success, or why it is worth another attempt.
function Save-Response([uri] $Address, [string] $Path, [long] $Limit) {
    $request = [Net.Http.HttpRequestMessage]::new([Net.Http.HttpMethod]::Get, $Address)
    $null = $request.Headers.TryAddWithoutValidation('User-Agent', 'OfficeIMO-checks')
    if ($Address.Host -eq 'api.github.com') {
        $accept = if ($Address.AbsolutePath -like '*/releases/assets/*') { 'application/octet-stream' } else { 'application/vnd.github+json' }
        $null = $request.Headers.TryAddWithoutValidation('Accept', $accept)
        # The client drops this header when GitHub redirects to its storage.
        if ($env:GITHUB_TOKEN) { $null = $request.Headers.TryAddWithoutValidation('Authorization', "Bearer $env:GITHUB_TOKEN") }
    }
    $file = [IO.File]::Create($Path)
    $response = $null
    try {
        try {
            $response = $client.SendAsync($request, [Net.Http.HttpCompletionOption]::ResponseHeadersRead).GetAwaiter().GetResult()
            $status = [int] $response.StatusCode
            if ($status -ge 500 -or $status -eq 429 -or $status -eq 408) {
                # The header holds either seconds or a date.
                $after = $response.Headers.RetryAfter
                $wait = if (-not $after) { 0 } elseif ($after.Delta) { $after.Delta.TotalSeconds } elseif ($after.Date) { ($after.Date - [DateTimeOffset]::UtcNow).TotalSeconds } else { 0 }
                return [pscustomobject] @{ Reason = "HTTP $status"; Wait = [int] [Math]::Max(0, [Math]::Min(120, $wait)) }
            }
            if ($status -lt 200 -or $status -gt 299) { throw "$Address returned HTTP $status." }
            $length = $response.Content.Headers.ContentLength
            if ($length -gt $Limit) { throw "$Address declares $length bytes, above the limit of $Limit." }
            $stream = $response.Content.ReadAsStreamAsync().GetAwaiter().GetResult()
            $buffer = [byte[]]::new(1MB)
            $total = 0L
            while ($true) {
                $read = $stream.ReadAsync($buffer, 0, $buffer.Length)
                if (-not $read.Wait(60000)) { return [pscustomobject] @{ Reason = 'the transfer stalled'; Wait = 0 } }
                if ($read.Result -eq 0) { break }
                $total += $read.Result
                if ($total -gt $Limit) { throw "$Address is above the limit of $Limit bytes." }
                $file.Write($buffer, 0, $read.Result)
            }
            if ($null -ne $length -and $total -ne $length) { return [pscustomobject] @{ Reason = "received $total of $length bytes"; Wait = 0 } }
        } catch {
            if (-not (Test-Transient $_.Exception)) { throw }
            return [pscustomobject] @{ Reason = $_.Exception.GetBaseException().Message; Wait = 0 }
        }
    } finally {
        if ($response) { $response.Dispose() }
        $file.Dispose()
        $request.Dispose()
    }
}

function Save-WithRetry([uri] $Address, [string] $Path, [long] $Limit) {
    for ($attempt = 0; ; $attempt++) {
        $failure = Save-Response $Address $Path $Limit
        if (-not $failure) { return }
        if ($attempt -ge $RetryDelaySeconds.Count) { throw "$Address is unavailable after $($attempt + 1) attempts: $($failure.Reason)" }
        $delay = [Math]::Max($RetryDelaySeconds[$attempt], $failure.Wait)
        Write-Warning "$Address failed ($($failure.Reason)). Retrying in $delay seconds."
        Start-Sleep -Seconds $delay
    }
}

function Get-Sha256([string] $Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash }

$DestinationPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($DestinationPath)
$null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $DestinationPath)
$cached = if ($Sha256 -and $env:OFFICEIMO_DOWNLOAD_CACHE) { Join-Path $env:OFFICEIMO_DOWNLOAD_CACHE $Sha256.ToLowerInvariant() }
if ($cached -and (Test-Path -LiteralPath $cached) -and (Get-Sha256 $cached) -eq $Sha256) {
    $length = (Get-Item -LiteralPath $cached).Length
    if ($length -gt $MaximumBytes) { throw "$Uri has $length bytes, above the limit of $MaximumBytes." }
    Copy-Item -LiteralPath $cached -Destination $DestinationPath -Force
    Write-Host "Using the cached copy of $Uri"
    return
}

$partial = "$DestinationPath.partial"
$client = [Net.Http.HttpClient]::new()
$client.Timeout = [TimeSpan]::FromSeconds(90)
try {
    $source = $Uri
    if ($env:GITHUB_TOKEN -and "$Uri" -match '^https://github\.com/([^/]+/[^/]+)/releases/download/([^/]+)/[^/]+$') {
        # The API serves the same file without the release page's download gateway.
        Save-WithRetry "https://api.github.com/repos/$($Matches[1])/releases/tags/$($Matches[2])" $partial 8MB
        $assets = @((Get-Content -LiteralPath $partial -Raw -Encoding UTF8 | ConvertFrom-Json).assets | Where-Object { $_.browser_download_url -ceq "$Uri" })
        if ($assets.Count -ne 1) { throw "Release file not found: $Uri" }
        $source = $assets[0].url
    }
    Save-WithRetry $source $partial $MaximumBytes
    if ($Sha256) {
        $actual = Get-Sha256 $partial
        if ($actual -ne $Sha256) { throw "$Uri has SHA-256 $actual instead of $Sha256." }
    }
    Move-Item -LiteralPath $partial -Destination $DestinationPath -Force
} finally {
    $client.Dispose()
    Remove-Item -LiteralPath $partial -Force -ErrorAction SilentlyContinue
}
if ($cached) {
    $null = New-Item -ItemType Directory -Force -Path $env:OFFICEIMO_DOWNLOAD_CACHE
    Copy-Item -LiteralPath $DestinationPath -Destination $cached -Force
}
