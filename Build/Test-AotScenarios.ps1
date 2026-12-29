[CmdletBinding()]
param(
    [string] $RepositoryRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path,
    [string] $RuntimeIdentifier = '',
    [ValidateSet('Debug', 'Release')]
    [string] $Configuration = 'Release',
    [string] $JsonOutputPath = '',
    [string[]] $Scenario = @(),
    [ValidateSet('', 'net10.0')]
    [string] $TargetFramework = '',
    [ValidateSet('all', 'all-libraries', 'libraries', 'iwork', 'surfaces', 'tool', 'studio')]
    [string] $ScenarioGroup = 'all',
    # Skips the managed analyzers for the shared libraries. Use it only when another check analyzes OfficeIMO.slnx.
    # The smoke applications keep their analyzers, and the native compiler still reports its own warnings.
    [switch] $LibrariesAnalyzedSeparately
)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false

if ([string]::IsNullOrWhiteSpace($RuntimeIdentifier)) {
    $architecture = switch ([System.Runtime.InteropServices.RuntimeInformation]::ProcessArchitecture) {
        'Arm64' { 'arm64' }
        default { 'x64' }
    }
    $RuntimeIdentifier = if ($IsWindows) {
        "win-$architecture"
    } elseif ($IsMacOS) {
        "osx-$architecture"
    } else {
        "linux-$architecture"
    }
}

$scenarios = @(
    [ordered]@{ id = 'production-libraries'; group = 'all-libraries'; title = 'Ordinary production library coverage: fully rooted libraries plus bounded Google adapter'; project = 'Sources/OfficeIMO.All.AotSmoke/OfficeIMO.All.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'word'; group = 'libraries'; title = 'Word dictionary template binding, save, and reload'; project = 'Sources/OfficeIMO.Word.AotSmoke/OfficeIMO.Word.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'excel'; group = 'libraries'; title = 'Excel DataReader, typed, and generic-only dictionary table create, save, and reload'; project = 'Sources/OfficeIMO.Excel.AotSmoke/OfficeIMO.Excel.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'powerpoint'; group = 'libraries'; title = 'PowerPoint chart and generic-only dictionary table create, duplicate, save, and reload'; project = 'Sources/OfficeIMO.PowerPoint.AotSmoke/OfficeIMO.PowerPoint.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'security'; group = 'libraries'; title = 'Optional security provider CMS and XML DSig signing and verification'; project = 'Sources/OfficeIMO.Security.AotSmoke/OfficeIMO.Security.AotSmoke.csproj' },
    [ordered]@{ id = 'provenance-c2pa'; group = 'libraries'; title = 'Optional C2PA adapter provider-unavailable process boundary'; project = 'Sources/OfficeIMO.Provenance.C2pa.AotSmoke/OfficeIMO.Provenance.C2pa.AotSmoke.csproj' },
    [ordered]@{ id = 'markdown'; group = 'libraries'; title = 'Markdown fluent composition and rendering'; project = 'Sources/OfficeIMO.Markdown.AotSmoke/OfficeIMO.Markdown.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'csv'; group = 'libraries'; title = 'CSV parse and schema inspection'; project = 'Sources/OfficeIMO.Csv.AotSmoke/OfficeIMO.Csv.AotSmoke.csproj' },
    [ordered]@{ id = 'yaml'; group = 'libraries'; title = 'YAML serializer with generated metadata, aliases, merge keys, document nodes and the configuration provider'; project = 'Sources/OfficeIMO.Yaml.AotSmoke/OfficeIMO.Yaml.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'toml'; group = 'libraries'; title = 'TOML serializer with generated metadata, sections, inline tables, arrays of tables, document sections and the configuration provider'; project = 'Sources/OfficeIMO.Toml.AotSmoke/OfficeIMO.Toml.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'reader-csv'; group = 'libraries'; title = 'Reader CSV normalized extraction'; project = 'Sources/OfficeIMO.Reader.Csv.AotSmoke/OfficeIMO.Reader.Csv.AotSmoke.csproj' },
    [ordered]@{ id = 'reader-iwork'; group = 'iwork'; title = 'iWork source and Reader native-fixture extraction, formulas, diagnostics, JSON and limits'; project = 'Sources/OfficeIMO.Reader.IWork.AotSmoke/OfficeIMO.Reader.IWork.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'iwork-conversion'; group = 'iwork'; title = 'iWork editable conversion and native Keynote creation'; project = 'Sources/OfficeIMO.IWork.AotSmoke/OfficeIMO.IWork.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'iwork-pdf'; group = 'iwork'; title = 'Composed iWork PDF workflows, portable fonts and atomic rejection'; project = 'Sources/OfficeIMO.Workflows.IWork.AotSmoke/OfficeIMO.Workflows.IWork.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'reader-all'; group = 'surfaces'; title = 'Reader all-formats registration and representative extraction'; project = 'Sources/OfficeIMO.Reader.All.AotSmoke/OfficeIMO.Reader.All.AotSmoke.csproj'; targetFramework = 'net10.0' },
    [ordered]@{ id = 'html-pdf-image'; group = 'surfaces'; title = 'HTML to SVG, PNG, and searchable PDF'; project = 'Sources/OfficeIMO.Html.AotSmoke/OfficeIMO.Html.AotSmoke.csproj' },
    [ordered]@{ id = 'officeimo-tool'; group = 'tool'; title = 'Unified production CLI startup and command discovery'; project = 'Sources/OfficeIMO.Tool/OfficeIMO.Tool.csproj'; targetFramework = 'net10.0'; aotValidation = $true; runArguments = @('--help') },
    [ordered]@{ id = 'studio-engine-library'; group = 'studio'; title = 'Studio engine shared library: open, render, rotate, undo, redo and save through its C interface'; project = 'Sources/OfficeIMO.Studio.Native/OfficeIMO.Studio.Native.csproj'; targetFramework = 'net10.0'; nativeLibrary = 'OfficeIMOStudioEngine'; journey = 'Sources/OfficeIMO.Studio.Native/Test-NativeEngine.ps1'; fixtures = @(
        'Sources/OfficeIMO.Pdf.Tests/Pdf/Fixtures/Interoperability/openpreserve-high-resolution-image.pdf',
        'Sources/OfficeIMO.TestAssets/MultilingualLayout/latin-0-native.pdf',
        'Sources/OfficeIMO.Pdf.Tests/Pdf/Fixtures/Interoperability/openpreserve-pdfa1b-text.pdf'
    ); blockedBlankPageFixtures = @('Sources/OfficeIMO.Pdf.Tests/Pdf/Fixtures/Interoperability/openpreserve-pdfa1b-text.pdf') }
)

if (@($scenarios | Where-Object { $_.group -notin @('all-libraries', 'libraries', 'iwork', 'surfaces', 'tool', 'studio') }).Count -gt 0) {
    throw 'Every NativeAOT scenario must belong to a supported CI group.'
}
if ($Scenario.Count -gt 0) {
    $unknown = @($Scenario | Where-Object { $_ -notin $scenarios.id })
    if ($unknown.Count -gt 0) { throw "Unknown NativeAOT scenarios: $($unknown -join ', ')" }
    $scenarios = @($scenarios | Where-Object { $_.id -in $Scenario })
}
if ($ScenarioGroup -ne 'all') {
    $scenarios = @($scenarios | Where-Object { $_.group -eq $ScenarioGroup })
}
if ($TargetFramework) {
    $scenarios = @($scenarios | Where-Object { $_.targetFramework -eq $TargetFramework })
}
if ($scenarios.Count -eq 0) {
    throw 'The requested NativeAOT scenario selection is empty.'
}

$analyzedProjects = @(if ($LibrariesAnalyzedSeparately) {
    ([xml] (Get-Content -LiteralPath (Join-Path $RepositoryRoot 'OfficeIMO.slnx') -Raw)).SelectNodes('//Project/@Path') |
        ForEach-Object { [System.IO.Path]::GetFileNameWithoutExtension($_.Value.Replace('\', '/')) }
})

$artifactRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("OfficeIMO-AotValidation-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $artifactRoot -Force | Out-Null
$parallelBuilds = [Math]::Min(4, [Environment]::ProcessorCount)
$results = [System.Collections.Generic.List[object]]::new()
$failures = [System.Collections.Generic.List[string]]::new()

function Remove-AotArtifactDirectory {
    param(
        [Parameter(Mandatory)]
        [string] $Path
    )

    if (-not [System.IO.Directory]::Exists($Path)) {
        return
    }

    $maximumAttempts = 10
    for ($attempt = 1; $attempt -le $maximumAttempts; $attempt++) {
        try {
            [System.IO.Directory]::Delete($Path, $true)
            return
        } catch [System.IO.IOException] {
            if ($attempt -eq $maximumAttempts) {
                throw
            }

            # Windows can retain the just-executed native image briefly while
            # antivirus and process teardown release their file handles.
            Start-Sleep -Milliseconds (100 * $attempt)
        } catch [System.UnauthorizedAccessException] {
            if ($attempt -eq $maximumAttempts) {
                throw
            }

            Start-Sleep -Milliseconds (100 * $attempt)
        }
    }
}

try {
    foreach ($scenarioDefinition in $scenarios) {
        $projectPath = Join-Path $RepositoryRoot $scenarioDefinition.project
        $executableSha256 = $null
        $runOutput = @()
        $runExit = $null
        $publishPath = Join-Path $artifactRoot $scenarioDefinition.id
        $sdkArtifactsPath = Join-Path $artifactRoot ($scenarioDefinition.id + '-sdk')

        Write-Host "[$($scenarioDefinition.id)] restore and publish NativeAOT in isolated SDK state" -ForegroundColor Cyan
        # Keep each isolated graph in foreground compiler processes so completed
        # scenarios do not leave build servers competing with the next publisher.
        $sharedArguments = @($projectPath, '--configuration', $Configuration, '--runtime', $RuntimeIdentifier, '--artifacts-path', $sdkArtifactsPath,
            '--disable-build-servers', '-nodeReuse:false', '-p:UseSharedCompilation=false')
        if ($scenarioDefinition.targetFramework) {
            $sharedArguments += @('--framework', [string] $scenarioDefinition.targetFramework)
        }
        if ($scenarioDefinition.aotValidation) {
            $sharedArguments += '-p:AotValidation=true'
        }
        if ($LibrariesAnalyzedSeparately) {
            $sharedArguments += '-p:OfficeIMOAnalyzedSeparately=true'
        }

        # Compile the libraries side by side. The native compiler needs most of a runner's memory,
        # so it runs in its own command after the parallel build processes have exited.
        $publishOutput = [System.Collections.Generic.List[string]]::new()
        foreach ($command in @(
                @('build', "-m:$parallelBuilds"),
                @('publish', '-m:1', '--no-build', '--output', $publishPath))) {
            & dotnet $command[0] @sharedArguments @($command | Select-Object -Skip 1) 2>&1 | ForEach-Object {
                $publishLine = [string] $_
                $publishOutput.Add($publishLine)
                # Preserve compiler progress and diagnostics even if the runner exits
                # before this publish can produce its final JSON receipt.
                Write-Host $publishLine
            }
            if ($LASTEXITCODE -ne 0) { break }
        }
        $publishExit = $LASTEXITCODE
        $diagnosticCodes = @([regex]::Matches(($publishOutput -join "`n"), '\b(?:IL|NETSDK|CS)\d{4}\b') |
            ForEach-Object Value | Sort-Object -Unique)

        if ($publishExit -eq 0) {
            $projectName = [System.IO.Path]::GetFileNameWithoutExtension($projectPath)
            if ($scenarioDefinition.nativeLibrary) {
                # A shared library has no entry point: a host drives its exported C interface instead.
                $extension = if ($RuntimeIdentifier -like 'win-*') { '.dll' } elseif ($RuntimeIdentifier -like 'osx-*') { '.dylib' } else { '.so' }
                $executablePath = Join-Path $publishPath ($scenarioDefinition.nativeLibrary + $extension)
                $executableSha256 = (Get-FileHash -LiteralPath $executablePath -Algorithm SHA256).Hash
                Write-Host "[$($scenarioDefinition.id)] drive the native library through its C interface" -ForegroundColor Cyan
                $runOutput = @()
                $runExit = 0
                foreach ($fixture in $scenarioDefinition.fixtures) {
                    $fixtureName = [System.IO.Path]::GetFileNameWithoutExtension($fixture)
                    $journeyArguments = @('-NoLogo', '-NoProfile', '-File', (Join-Path $RepositoryRoot $scenarioDefinition.journey),
                        '-Library', $executablePath, '-Pdf', (Join-Path $RepositoryRoot $fixture),
                        '-WorkDirectory', (Join-Path $artifactRoot ($scenarioDefinition.id + '-journey-' + $fixtureName)))
                    if ($fixture -in $scenarioDefinition.blockedBlankPageFixtures) {
                        $journeyArguments += @('-ExpectedBlankPageInsertion', 'Blocked')
                    }
                    $runOutput += "Fixture: $fixture"
                    $runOutput += @(& ([Environment]::ProcessPath) @journeyArguments 2>&1)
                    if ($LASTEXITCODE -ne 0) { $runExit = $LASTEXITCODE }
                }
            } else {
                $executablePath = Join-Path $publishPath ($projectName + $(if ($RuntimeIdentifier -like 'win-*') { '.exe' } else { '' }))
                $executableSha256 = (Get-FileHash -LiteralPath $executablePath -Algorithm SHA256).Hash
                Write-Host "[$($scenarioDefinition.id)] execute native binary" -ForegroundColor Cyan
                $runArguments = @($scenarioDefinition.runArguments)
                $runOutput = @(& $executablePath @runArguments 2>&1)
                $runExit = $LASTEXITCODE
            }
            $status = if ($runExit -eq 0) { 'passed' } else { 'runtime-failed' }
            $runOutput | ForEach-Object { Write-Host $_ }

            if ($LibrariesAnalyzedSeparately) {
                # A library outside the solution would compile here without analyzers and be analyzed nowhere else.
                $unanalyzed = @(Get-ChildItem -LiteralPath (Join-Path $sdkArtifactsPath 'obj') -Directory |
                    Where-Object { $_.Name -like 'OfficeIMO*' -and $_.Name -notlike '*.AotSmoke' -and $_.Name -notin $analyzedProjects } |
                    ForEach-Object Name)
                if ($unanalyzed.Count -gt 0) {
                    $failures.Add("$($scenarioDefinition.id): add these projects to OfficeIMO.slnx so their code is analyzed: $($unanalyzed -join ', ')")
                }
            }
        } else {
            $status = 'publish-blocked'
            $publishOutput | Where-Object { $_ -match '\b(?:IL|NETSDK|CS)\d{4}\b|:\s+error\s+' } | Select-Object -Unique | ForEach-Object { Write-Host $_ -ForegroundColor Yellow }
        }

        if ($status -ne 'passed') {
            $failures.Add("$($scenarioDefinition.id): expected a passing native publish and execution, got $status")
        }

        $results.Add([pscustomobject] [ordered]@{
            id = $scenarioDefinition.id
            title = $scenarioDefinition.title
            status = $status
            diagnosticCodes = $diagnosticCodes
            targetFramework = [string] $scenarioDefinition.targetFramework
            publishExitCode = $publishExit
            runExitCode = $runExit
            executableSha256 = $executableSha256
            runOutput = @($runOutput | ForEach-Object { [string] $_ })
        })

        # NativeAOT SDK state can be several gigabytes for the broad Reader and
        # rendering graphs. Each result is complete once its executable exits,
        # so release that scenario before starting the next one instead of
        # making the final linker compete with every previous publish.
        foreach ($scenarioArtifactPath in @($publishPath, $sdkArtifactsPath, (Join-Path $artifactRoot ($scenarioDefinition.id + '-journey')))) {
            Remove-AotArtifactDirectory -Path $scenarioArtifactPath
        }
    }

    $results | Format-Table id, status, @{ Name = 'diagnostics'; Expression = { $_.diagnosticCodes -join ', ' } } -AutoSize

    if (-not [string]::IsNullOrWhiteSpace($JsonOutputPath)) {
        $resolvedOutputPath = [System.IO.Path]::GetFullPath($JsonOutputPath)
        New-Item -ItemType Directory -Path (Split-Path -Parent $resolvedOutputPath) -Force | Out-Null
        [ordered]@{
            schemaVersion = 1
            runtimeIdentifier = $RuntimeIdentifier
            configuration = $Configuration
            scenarioGroup = $ScenarioGroup
            scenarioCount = $results.Count
            scenarios = @($results)
        } | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $resolvedOutputPath -Encoding utf8
        Write-Host "Wrote $resolvedOutputPath" -ForegroundColor Green
    }

    if ($failures.Count -gt 0) {
        throw "NativeAOT validation did not match the documented contract:`n- $($failures -join "`n- ")"
    }
} finally {
    Remove-AotArtifactDirectory -Path $artifactRoot
}
