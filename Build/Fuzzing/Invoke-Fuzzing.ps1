#Requires -Version 7.2
<#
.SYNOPSIS
    Runs the OfficeIMO parser fuzz targets, each for a time budget.

.DESCRIPTION
    Publishes Sources/OfficeIMO.Fuzzing, instruments the OfficeIMO engine assemblies with SharpFuzz, builds seed
    corpora from the repository's fixtures and runs every selected target.

    Two engines are available:
    - Local (default, any OS): the harness's in-process coverage-guided fuzzer. A hang or process crash
      (stack overflow) saves the input and the run restarts for the rest of the target's budget.
    - LibFuzzer (Linux): libfuzzer-dotnet drives the same targets. Pass -LibFuzzerDotnet with the path to a
      libfuzzer-dotnet binary built with clang -fsanitize=fuzzer.

    Everything is written under -OutputPath: the published harness, seed corpora, the growing queue and findings.
    Nothing is written to the repository. Findings are inputs that raised an exception outside the parser's
    contract, hung, or crashed the process; each has a .txt file with the exception and stack.

.EXAMPLE
    ./Build/Fuzzing/Invoke-Fuzzing.ps1 -OutputPath /tmp/officeimo-fuzz -Seconds 600 -Parallel 4

.EXAMPLE
    ./Build/Fuzzing/Invoke-Fuzzing.ps1 -OutputPath /tmp/officeimo-fuzz -Target pdf-load,pdf-text -Seconds 3600
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string] $OutputPath,

    [string[]] $Target = @('all'),

    [ValidateRange(10, 604800)]
    [int] $Seconds = 300,

    [ValidateRange(1, 64)]
    [int] $Parallel = 2,

    [ValidateRange(1, 600)]
    [int] $TimeoutSeconds = 10,

    [ValidateSet('Local', 'LibFuzzer')]
    [string] $Engine = 'Local',

    [string] $LibFuzzerDotnet,

    # Managed heap limit per fuzzing process. Exceeding it raises OutOfMemoryException, reported as a finding.
    [ValidateRange(256, 65536)]
    [int] $MemoryLimitMB = 2048,

    [switch] $NoInstrument,

    [switch] $RefreshCorpus,

    [switch] $SkipBuild
)

$ErrorActionPreference = 'Stop'
$repository = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$project = Join-Path $repository 'Sources/OfficeIMO.Fuzzing/OfficeIMO.Fuzzing.csproj'
$sharpFuzzVersion = '2.3.0'
# PowerShell path semantics, so ~ and PSDrive paths resolve before the repository check.
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
$bin = Join-Path $OutputPath 'bin'
$tools = Join-Path $OutputPath 'tools'
$seeds = Join-Path $OutputPath 'seeds'
$harness = Join-Path $bin 'OfficeIMO.Fuzzing.dll'

if ($OutputPath.StartsWith($repository, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Use an -OutputPath outside the repository; corpora and findings must not land in the checkout."
}
New-Item -ItemType Directory -Force -Path $OutputPath | Out-Null

if (-not $SkipBuild) {
    Write-Host "Publishing the fuzz harness to $bin"
    & dotnet publish $project -c Release -o $bin -m:2 -nologo -v:q
    if ($LASTEXITCODE -ne 0) { throw "dotnet publish failed ($LASTEXITCODE)." }

    if (-not $NoInstrument) {
        $sharpfuzz = Join-Path $tools ($IsWindows ? 'sharpfuzz.exe' : 'sharpfuzz')
        if (-not (Test-Path $sharpfuzz)) {
            & dotnet tool install SharpFuzz.CommandLine --version $sharpFuzzVersion --tool-path $tools | Out-Host
            if ($LASTEXITCODE -ne 0) { throw "Installing SharpFuzz.CommandLine $sharpFuzzVersion failed." }
        }
        # Instrument the engines, not the harness or third-party assemblies.
        $assemblies = Get-ChildItem $bin -Filter 'OfficeIMO.*.dll' | Where-Object Name -ne 'OfficeIMO.Fuzzing.dll'
        foreach ($assembly in $assemblies) {
            $output = & $sharpfuzz $assembly.FullName 2>&1
            if ($LASTEXITCODE -ne 0 -and "$output" -notmatch 'already instrumented') {
                throw "Instrumenting $($assembly.Name) failed: $output"
            }
        }
        Write-Host "Instrumented $($assemblies.Count) OfficeIMO assemblies."
    }
}

if ($RefreshCorpus -or -not (Test-Path $seeds)) {
    Remove-Item $seeds -Recurse -Force -ErrorAction SilentlyContinue
    & dotnet $harness corpus all $repository $seeds | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Building seed corpora failed." }
}

# Accept "a,b" as well as an array, since pwsh -File passes a comma list as one string.
$Target = @($Target | ForEach-Object { $_ -split ',' } | ForEach-Object Trim | Where-Object { $_ })
$known = (& dotnet $harness list) | ForEach-Object { ($_ -split '\s+')[0] }
$selected = if ($Target -contains 'all') { $known } else { $Target }
foreach ($name in $selected) {
    if ($known -notcontains $name) { throw "Unknown target '$name'. Known targets: $($known -join ', ')" }
}

if ($Engine -eq 'LibFuzzer' -and -not ($LibFuzzerDotnet -and (Test-Path $LibFuzzerDotnet))) {
    throw "-Engine LibFuzzer needs -LibFuzzerDotnet pointing at a libfuzzer-dotnet binary."
}

$results = $selected | ForEach-Object -ThrottleLimit $Parallel -Parallel {
    $name = $_
    $harness = $using:harness
    $queue = Join-Path $using:OutputPath "queue/$name"
    $findings = Join-Path $using:OutputPath "findings/$name"
    $seedDirectory = Join-Path $using:seeds $name
    New-Item -ItemType Directory -Force -Path $queue, $findings | Out-Null
    $env:DOTNET_GCHeapHardLimit = '0x{0:X}' -f ([int64]$using:MemoryLimitMB * 1MB)
    $deadline = [DateTime]::UtcNow.AddSeconds($using:Seconds)
    $restarts = 0
    $completed = $false
    $log = Join-Path $findings 'fuzz.log'

    while (($remaining = [int]($deadline - [DateTime]::UtcNow).TotalSeconds) -gt 5) {
        if ($using:Engine -eq 'LibFuzzer') {
            # libfuzzer-dotnet starts --target_path with at most one argument, so a small script names the target.
            $wrapper = Join-Path $findings 'target.sh'
            $quoted = $harness -replace "'", "'\''"
            Set-Content -Path $wrapper -Value "#!/bin/sh`nexec dotnet '$quoted' 'libfuzzer:$name'`n"
            & chmod +x $wrapper
            & $using:LibFuzzerDotnet "--target_path=$wrapper" "-timeout=$($using:TimeoutSeconds)" `
                "-max_total_time=$remaining" "-rss_limit_mb=$($using:MemoryLimitMB + 1024)" "-artifact_prefix=$findings/" `
                $queue $seedDirectory *>> $log
            $code = $LASTEXITCODE
            if ($code -eq 0) { $completed = $true; break }
        } else {
            & dotnet $harness run $name --queue $queue --seeds $seedDirectory --findings $findings `
                --seconds $remaining --timeout-seconds $using:TimeoutSeconds *>> $log
            $code = $LASTEXITCODE
            if ($code -eq 0) { $completed = $true; break }
            if ($code -ne 3) {
                # The process died (stack overflow, native crash): keep the input that was running.
                $current = Join-Path $findings '.current-input'
                if (Test-Path $current) {
                    $hash = (Get-FileHash $current -Algorithm SHA1).Hash.ToLowerInvariant().Substring(0, 16)
                    Copy-Item $current (Join-Path $findings "crash-process-exit$code-$hash.bin") -Force
                    Set-Content (Join-Path $findings "crash-process-exit$code-$hash.txt") "Process exited with code $code while running this input. See fuzz.log."
                }
            }
        }
        $restarts++
    }

    [pscustomobject]@{
        Target   = $name
        Seconds  = $using:Seconds
        Restarts = $restarts
        # False when no run reached the end of its time budget, for example a driver that fails to start.
        Completed = $completed
        # Local findings are crash-*.bin and hang-*.bin; libFuzzer writes crash-, timeout-, oom- and slow-unit- files.
        Findings = @(Get-ChildItem $findings -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match '^(crash|hang|timeout|oom|slow-unit)-' -and $_.Extension -ne '.txt' }).Count
        Corpus   = @(Get-ChildItem $queue -File -ErrorAction SilentlyContinue).Count
    }
}

$results | Sort-Object Target | Format-Table -AutoSize | Out-Host
Write-Host "Findings are under $(Join-Path $OutputPath 'findings'). Reproduce one with:"
Write-Host "  dotnet $harness repro <target> <file>"
if (($results | Measure-Object -Property Findings -Sum).Sum -gt 0) { exit 1 }
$failed = @($results | Where-Object { -not $_.Completed })
if ($failed.Count -gt 0) {
    Write-Host "No run finished for $($failed.Target -join ', '); see fuzz.log under their findings folders."
    exit 1
}
