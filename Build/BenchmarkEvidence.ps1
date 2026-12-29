function Write-BenchmarkEvidenceResult {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string] $Path,
        [Parameter(Mandatory)]
        [object] $InputObject
    )

    $benchmarkJsonType = [Type]::GetType('PowerForge.BenchmarkJson, PowerForge', $true)
    $writeMethod = $benchmarkJsonType.GetMethods() |
        Where-Object { $_.Name -eq 'Write' -and $_.IsGenericMethodDefinition } |
        Select-Object -First 1
    if ($null -eq $writeMethod) {
        throw 'PowerForge.BenchmarkJson.Write<T> is unavailable.'
    }

    $value = $InputObject.PSObject.BaseObject
    $closedMethod = $writeMethod.MakeGenericMethod($value.GetType())
    $arguments = [object[]] @([string] $Path, $value)
    $null = $closedMethod.Invoke($null, $arguments)
}

# BenchmarkDotNet job of the standard profile: one launch, 5 warmups and 15 measured iterations per case, keeping
# every sample. The publish policy needs at least 3 warmups and 10 samples for a confidence interval of the median.
function Get-StandardBenchmarkJobArguments {
    @('--launchCount', '1', '--warmupCount', '5', '--iterationCount', '15', '--outliers', 'DontRemove')
}

# Version and SHA-256 of the restored package of every compared library, as publish-policy metadata
# (benchmark.package.<package> and benchmark.package.<package>.sha256). The version comes from the project's restore
# result, so a library that resolved to another version than the declared one is recorded as it ran.
# A library that is part of .NET has no package: it is recorded as version 'runtime' with the hash of its assembly in the
# shared framework that runs the benchmark, and the environment names that framework's version.
function Get-BenchmarkPackageProvenance {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string] $AssetsPath,
        [Parameter(Mandatory)]
        [string] $Framework,
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]] $Libraries
    )

    if (-not (Test-Path -LiteralPath $AssetsPath -PathType Leaf)) {
        throw "The restore result '$AssetsPath' was not found; restore the benchmark project first."
    }
    $assets = Get-Content -LiteralPath $AssetsPath -Raw -Encoding UTF8 | ConvertFrom-Json -AsHashtable
    $packageFolders = @($assets['packageFolders'].Keys)
    # The packages restored for this framework only; other frameworks of the project may resolve other versions.
    $targetKey = @($assets['targets'].Keys | Where-Object { $_ -eq $Framework -or $_.StartsWith("$Framework/", [StringComparison]::Ordinal) } | Select-Object -First 1)
    if ($targetKey.Count -eq 0) {
        throw "The restore result '$AssetsPath' has no $Framework target."
    }
    $target = $assets['targets'][$targetKey[0]]
    $metadata = [ordered]@{}
    foreach ($library in $Libraries) {
        $package = [string] $library.Package
        $key = 'benchmark.package.' + $package.ToLowerInvariant()
        if ($library.Version -eq 'runtime') {
            $metadata[$key] = 'runtime'
            $metadata[$key + '.sha256'] = (Get-FileHash -LiteralPath (Get-BenchmarkRuntimeAssemblyPath -Framework $Framework -Name $package) -Algorithm SHA256).Hash.ToLowerInvariant()
            continue
        }
        $restored = @($target.Keys | Where-Object {
                ($_ -split '/', 2)[0] -ieq $package -and $target[$_]['type'] -eq 'package'
            })
        if ($restored.Count -ne 1) { continue }
        $version = ($restored[0] -split '/', 2)[1]
        $metadata[$key] = $version
        $relative = [string] $assets['libraries'][$restored[0]]['path']
        $nupkg = $null
        foreach ($folder in $packageFolders) {
            $candidate = Join-Path (Join-Path $folder $relative) ('{0}.{1}.nupkg' -f $package.ToLowerInvariant(), $version.ToLowerInvariant())
            if (Test-Path -LiteralPath $candidate -PathType Leaf) { $nupkg = $candidate; break }
        }
        if ($null -ne $nupkg) {
            $metadata[$key + '.sha256'] = (Get-FileHash -LiteralPath $nupkg -Algorithm SHA256).Hash.ToLowerInvariant()
        }
    }
    $metadata
}

# The assembly of a .NET shared framework library. The host runs the newest installed patch of the target framework.
function Get-BenchmarkRuntimeAssemblyPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string] $Framework,
        [Parameter(Mandatory)]
        [string] $Name
    )

    $prefix = 'Microsoft.NETCore.App ' + $Framework.Substring('net'.Length) + '.'
    $runtime = dotnet --list-runtimes |
        Where-Object { $_.StartsWith($prefix, [StringComparison]::Ordinal) -and $_ -match '^\S+ (?<version>\d+\.\d+\.\d+) \[(?<folder>.+)\]$' } |
        ForEach-Object { [pscustomobject]@{ Version = [version] $Matches.version; Folder = $Matches.folder } } |
        Sort-Object Version -Descending | Select-Object -First 1
    if ($null -eq $runtime) { throw "No stable $Framework runtime is installed." }
    $path = Join-Path $runtime.Folder $runtime.Version.ToString() "$Name.dll"
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "The $Framework runtime has no '$Name' assembly." }
    $path
}

# Creates the same argv arrays used by execution and side-effect-free planning.
function Get-BenchmarkOutputValidation {
    <#
    .SYNOPSIS
    Reads the output validations a benchmark run recorded, each with the parameter values of the variant it covers.
    .DESCRIPTION
    A record names the benchmark whose process wrote it. The BenchmarkDotNet report beside it has the parameter values
    of that benchmark. A record without a benchmark name covers every variant of its library and case. A passed check of a
    benchmark that no report has is left out with a warning, so it cannot vouch for other variants; a failed one is kept.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string] $Path,
        [Parameter(Mandatory)]
        [string] $ArtifactsPath
    )

    $parametersByName = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::Ordinal)
    foreach ($report in Get-ChildItem -LiteralPath $ArtifactsPath -Recurse -File -Filter '*-report-full*.json') {
        foreach ($benchmark in (Get-Content -LiteralPath $report.FullName -Raw -Encoding UTF8 | ConvertFrom-Json -Depth 100).Benchmarks) {
            $parameters = [ordered]@{}
            foreach ($pair in ([string] $benchmark.Parameters) -split '&' | Where-Object { $_ }) {
                $name, $value = $pair -split '=', 2
                $parameters[$name] = $value
            }
            $parametersByName[[string] $benchmark.FullName] = $parameters
        }
    }

    foreach ($line in Get-Content -LiteralPath $Path -Encoding UTF8 | Where-Object { $_.Trim() }) {
        $record = $line | ConvertFrom-Json
        $validation = [ordered]@{ library = $record.library; case = $record.case; status = $record.status; detail = $record.detail }
        $parameters = $null
        if ($record.PSObject.Properties['benchmark'] -and $record.benchmark) {
            if ($parametersByName.TryGetValue([string] $record.benchmark, [ref] $parameters)) {
                if ($parameters.Count -gt 0) { $validation.parameters = $parameters }
            }
            elseif ($record.status -eq 'passed') {
                Write-Warning "No benchmark report has '$($record.benchmark)', so its output check is left out."
                continue
            }
        }
        [pscustomobject] $validation
    }
}

function Get-LibraryComparisonCommands {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object] $Definition,
        [Parameter(Mandatory)]
        [string] $RepositoryRoot,
        [Parameter(Mandatory)]
        [string] $Framework,
        [Parameter(Mandatory)]
        [ValidateSet('diagnostic', 'standard', 'full')]
        [string] $BenchmarkProfile,
        [Parameter(Mandatory)]
        [string] $ArtifactsPath,
        [string] $BuildArtifactsPath,
        [bool] $KeepBenchmarkFiles,
        # MSBuild properties that the caller's accepted library licences require (from the library policy).
        [System.Collections.IDictionary] $BuildProperties = @{},
        [string] $QuestPdfVersion
    )

    $hostArguments = @(
        'run', '-c', 'Release', '-f', $Framework,
        '--project', (Join-Path $RepositoryRoot $Definition.Project)
    )
    if (-not [string]::IsNullOrWhiteSpace($BuildArtifactsPath)) {
        $hostArguments += @('--artifacts-path', [System.IO.Path]::GetFullPath($BuildArtifactsPath))
    }
    $buildArguments = @()
    if (-not [string]::IsNullOrWhiteSpace($QuestPdfVersion)) {
        $buildArguments += "-p:QuestPdfBenchmarkVersion=$QuestPdfVersion"
    }
    foreach ($property in $BuildProperties.GetEnumerator()) {
        $buildArguments += "-p:$($property.Key)=$($property.Value)"
    }
    if ($Definition.Suite -in @('OfficeIMO.Pdf.HtmlGeneration', 'OfficeIMO.Pdf.Html21KiBPayload')) {
        $packagePath = Join-Path (Split-Path -Parent $ArtifactsPath) (
            '{0}-pdfpecker-package.json' -f (Split-Path -Leaf $ArtifactsPath))
        [pscustomobject]@{
            Kind = 'package-evidence'
            FilePath = 'dotnet'
            Arguments = @($hostArguments + @('--', 'html-package-evidence', '--output', $packagePath))
        }
    }
    $runnerArguments = @(if ($null -ne $Definition.RunnerArguments) { $Definition.RunnerArguments })
    $arguments = $hostArguments + $buildArguments + @('--') + $runnerArguments + @(
        '--filter', $Definition.Filter, '--artifacts', $ArtifactsPath,
        '--exporters', 'fulljson',
        # BenchmarkDotNet's own limit of two minutes drops cases when the machine is busy during the build.
        '--buildTimeout', '600'
    )
    if ($KeepBenchmarkFiles) { $arguments += @('--keepFiles', '--generateBinLog') }
    # diagnostic: one BenchmarkDotNet dry pass, never published. standard: enough warmups and samples for the publish
    # policy (median with a confidence interval) in far less time than a full run. full: the workload's own job.
    if ($BenchmarkProfile -eq 'diagnostic') { $arguments += @('--job', 'Dry') }
    elseif ($BenchmarkProfile -eq 'standard') { $arguments += Get-StandardBenchmarkJobArguments }
    elseif ($null -ne $Definition.PSObject.Properties['FullRunArguments']) {
        $arguments += $Definition.FullRunArguments
    }
    [pscustomobject]@{
        Kind = 'measure'
        FilePath = 'dotnet'
        Arguments = $arguments
    }
    if ($Definition.ValidatedSizeEvidence) {
        [pscustomobject]@{
            Kind = 'validate-size'
            FilePath = 'dotnet'
            Arguments = @($hostArguments + $buildArguments + @(
                '--', 'validate', '--json', (Join-Path $ArtifactsPath 'validated-size-evidence.json')
            ))
        }
    }
}

# Captures recheck source cleanliness for every workload, so in-tree output must stay ignored.
function Assert-BenchmarkOutputIgnored {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string] $RepositoryRoot,
        [Parameter(Mandatory)]
        [string[]] $Path
    )

    $sourceRoot = (& git -C $RepositoryRoot rev-parse --show-toplevel).Trim()
    if ($LASTEXITCODE -ne 0) { throw 'Unable to resolve source checkout for output containment.' }
    $comparison = if ($IsWindows) { [StringComparison]::OrdinalIgnoreCase } else { [StringComparison]::Ordinal }
    foreach ($outputPath in $Path) {
        $fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($outputPath)
        # Git resolves existing parent aliases, including the configured repository-root symlinks.
        $existingParent = $fullPath
        while (-not (Test-Path -LiteralPath $existingParent -PathType Container)) {
            $existingParent = Split-Path -Parent $existingParent
        }
        $outputCheckout = & git -C $existingParent rev-parse --show-toplevel 2>$null
        if ($LASTEXITCODE -ne 0 -or -not ([string] $outputCheckout).Trim().Equals($sourceRoot, $comparison)) {
            continue
        }
        $prefix = [string] (& git -C $existingParent rev-parse --show-prefix)
        if ($LASTEXITCODE -ne 0) { throw "Unable to resolve benchmark output '$fullPath'." }
        $relativePath = [System.IO.Path]::GetRelativePath($existingParent, $fullPath)
        $probe = $prefix + $relativePath.Replace('\', '/') + '/.officeimo-benchmark-output-' + [guid]::NewGuid().ToString('N')
        & git -C $sourceRoot check-ignore --quiet -- $probe
        if ($LASTEXITCODE -ne 0) {
            throw "Benchmark output '$fullPath' is inside the source checkout and is not gitignored. Use the default temporary bundle, an external scratch path, or an ignored path such as artifacts/benchmark-bundles."
        }
    }
}

# Copies the part of the website catalog a merge has to evaluate to Destination: the lanes the incoming bundles replace,
# and the lanes the declarations no longer allow, taken out of publication. Lanes of an unpublishable comparison stay as
# unpublished runs, lanes of an undeclared comparison are dropped. Every other lane was evaluated when it was merged and
# keeps the package versions it ran, so a library can be raised without measuring every platform again.
# Returns one object (LaneKey, Reason, Dropped) per withdrawn lane. The results themselves are copied unchanged.
function Save-BenchmarkCatalogToEvaluate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string] $Path,
        [Parameter(Mandatory)]
        [string] $DeclarationPath,
        [Parameter(Mandatory)]
        [string] $Destination,
        [string[]] $ReplacedLane = @()
    )

    $declarations = [PowerForge.BenchmarkJson]::Read[PowerForge.BenchmarkDeclarationDocument]($DeclarationPath)
    $declared = @{}
    foreach ($comparison in @($declarations.Comparisons)) {
        $declared[$comparison.ComparisonId] = $comparison
    }
    $policy = [PowerForge.BenchmarkPublishPolicy]::CreateDefault()
    $restricted = @($declarations.Libraries | Where-Object { -not $_.IsPublishableUnder($policy) } | ForEach-Object Id)
    $declarationService = [PowerForge.BenchmarkDeclarationService]::new()
    $sourceDirectory = Split-Path -Parent $Path
    $catalog = [PowerForge.BenchmarkJson]::Read[PowerForge.BenchmarkEvidenceCatalog]($Path)
    $evaluated = [System.Collections.Generic.List[PowerForge.BenchmarkEvidenceEntry]]::new()
    $withdrawn = foreach ($entry in @($catalog.Entries)) {
        $comparison = $declared[$entry.ComparisonId]
        if ($null -eq $comparison) {
            [pscustomobject]@{ LaneKey = $entry.LaneKey; Dropped = $true; Reason = "comparison '$($entry.ComparisonId)' is no longer declared; the lane is dropped." }
            continue
        }
        $reason = if (-not $entry.Publish) {
            $null
        } elseif ($null -ne $comparison.Eligibility -and -not $comparison.Eligibility.Publishable) {
            $comparison.Eligibility.Reason
        } elseif ($libraries = @($entry.Cells | Where-Object { $_.Publishable -and $_.Library -in $restricted } | ForEach-Object Library | Sort-Object -Unique)) {
            "the licence no longer allows publishing $($libraries -join ', ')."
        } else {
            $result = [PowerForge.BenchmarkJson]::Read[PowerForge.BenchmarkRunResult]((Join-Path $sourceDirectory $entry.ArtifactRelativePath))
            $drift = @($declarationService.CheckDrift($comparison, $declarations.Libraries, $result))
            # PowerForge compares the declared axes; a parameter the comparison no longer varies is a changed case too.
            $removed = @($entry.Cells | ForEach-Object { $_.Parameters.GetEnumerator() } | Group-Object Key | Where-Object {
                    $_.Name -notin $comparison.Axes.Name -and @($_.Group.Value | Sort-Object -Unique).Count -gt 1
                } | ForEach-Object { "Parameter '$($_.Name)' is no longer declared." })
            if ($drift.Count + $removed.Count -gt 0) { "the declaration changed since it ran ($(@($drift.Message) + $removed -join ' '))" }
        }
        if ($reason) { $entry.Publish = $false }
        if ($entry.LaneKey -in $ReplacedLane) {
            $evaluated.Add($entry)
        } elseif ($reason) {
            $evaluated.Add($entry)
            [pscustomobject]@{ LaneKey = $entry.LaneKey; Dropped = $false; Reason = "kept unpublished: $reason" }
        }
    }
    $catalog.Entries = $evaluated.ToArray()
    $catalog.Superseded = @($catalog.Superseded | Where-Object { $_.LaneKey -in $evaluated.LaneKey })

    New-Item -ItemType Directory -Path $Destination -Force | Out-Null
    foreach ($entry in $catalog.Entries) {
        Copy-Item -LiteralPath (Join-Path $sourceDirectory $entry.ArtifactRelativePath) -Destination $Destination
    }
    Write-BenchmarkEvidenceResult -Path (Join-Path $Destination 'index.json') -InputObject $catalog
    $withdrawn
}
