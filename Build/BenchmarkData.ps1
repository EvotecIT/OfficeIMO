# Reads the benchmark data: one JSON file per comparison, compared library and recorded lane under Build/Benchmarks.
# Loading this file performs no work.

$script:BenchmarkDataRoot = Join-Path $PSScriptRoot 'Benchmarks'
$script:BenchmarkRunsRoot = Join-Path $script:BenchmarkDataRoot 'Runs'
$script:BenchmarkListPath = Join-Path $PSScriptRoot '../Website/data/benchmark_areas.json'
$script:BenchmarkCatalogPath = Join-Path $PSScriptRoot '../Website/static/data/benchmarks/evidence/index.json'

function Read-BenchmarkDataFile {
    param([Parameter(Mandatory)] [string] $Path)
    try {
        Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json -Depth 20 -ErrorAction Stop
    } catch {
        throw "$([System.IO.Path]::GetRelativePath((Split-Path -Parent $PSScriptRoot), $Path)) is not valid JSON: $($_.Exception.Message)"
    }
}

function Get-BenchmarkComparisonFiles {
    <#
    .SYNOPSIS
    Returns every comparison file with its id (the file name) and area (the folder), sorted by both.
    #>
    [CmdletBinding()]
    param([string] $Root = $script:BenchmarkDataRoot)

    $files = Get-ChildItem -LiteralPath (Join-Path $Root 'Comparisons') -Recurse -File -Filter '*.json'
    foreach ($file in $files | Sort-Object { $_.Directory.Name }, BaseName -Culture '') {
        [pscustomobject]@{ Id = $file.BaseName; Area = $file.Directory.Name; Path = $file.FullName; Data = Read-BenchmarkDataFile $file.FullName }
    }
}

function Expand-BenchmarkCases {
    <#
    .SYNOPSIS
    Lists the cases a comparison expects: each block's methods with every combination of its parameter values.
    .OUTPUTS
    Strings in the runner's form, "Method|Name=Value&Name=Value".
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)] [object[]] $Blocks)

    foreach ($block in $Blocks) {
        $combinations = @('')
        foreach ($parameter in @($block.parameters.PSObject.Properties | Where-Object { $_ })) {
            $combinations = @(
                foreach ($prefix in $combinations) {
                    foreach ($value in @($parameter.Value)) {
                        ($prefix ? "$prefix&" : '') + "$($parameter.Name)=$value"
                    }
                }
            )
        }
        foreach ($combination in $combinations) {
            foreach ($method in @($block.methods)) { $combination ? "$method|$combination" : $method }
        }
    }
}

function Get-LibraryComparisonDefinitions {
    <#
    .SYNOPSIS
    Returns every library comparison the runner knows, including those that are never published.
    .EXAMPLE
    Get-LibraryComparisonDefinitions -Framework net10.0
    .OUTPUTS
    An ordered dictionary keyed by workload.
    #>
    [CmdletBinding()]
    param([ValidateSet('net10.0')] [string] $Framework = 'net10.0')

    $definitions = [ordered]@{}
    foreach ($file in Get-BenchmarkComparisonFiles) {
        $data = $file.Data
        if ($definitions.Contains($data.workload)) {
            throw "Workload '$($data.workload)' is used by both '$($definitions[$data.workload].ComparisonId)' and '$($file.Id)'."
        }
        $definition = [ordered]@{
            Area = $file.Area
            Title = $data.title
            Libraries = @($data.libraries)
            ExpectedPlatforms = @('windows', 'linux', 'macos')
            PublishRestriction = $data.notPublishable ? $data.notPublishable : 'None'
            CatalogEligible = -not $data.notPublishable
            Project = $data.project
            Filter = $data.filter
            ComparisonId = $file.Id
            Suite = $data.suite
            ExpectedCases = @(Expand-BenchmarkCases -Blocks $data.expectedCases)
        }
        if ($data.recordUnpublished) { $definition.CollectNonPublishedEvidence = $true }
        if ($data.validatedSizeEvidence) { $definition.ValidatedSizeEvidence = $true }
        if ($data.dependencies) { $definition.Dependencies = @($data.dependencies) }
        if ($data.runnerArguments) { $definition.RunnerArguments = @($data.runnerArguments) }
        if ($data.fullRunArguments) { $definition.FullRunArguments = @($data.fullRunArguments) }
        if ($data.frameworks) { $definition.Frameworks = @($data.frameworks) }
        if ($data.methods) {
            $definition.MethodIdentity = @{}
            foreach ($method in $data.methods.PSObject.Properties) {
                $definition.MethodIdentity[$method.Name] = "$($method.Value.library)|$($method.Value.case)"
            }
        }
        $definitions[$data.workload] = [pscustomobject] $definition
    }
    $definitions
}

function Get-BenchmarkVariantValues {
    # Every value a comparison declares, in the form "Name=Value", with the case of each method as "Case=Value".
    param([Parameter(Mandatory)] [object] $Data)

    'Case=Default'
    foreach ($method in @($Data.methods.PSObject.Properties | Where-Object { $_ })) { "Case=$($method.Value.case)" }
    foreach ($block in $Data.expectedCases) {
        foreach ($parameter in @($block.parameters.PSObject.Properties | Where-Object { $_ })) {
            foreach ($value in @($parameter.Value)) { "$($parameter.Name)=$value" }
        }
    }
}

function Get-BenchmarkDataProblems {
    <#
    .SYNOPSIS
    Checks every benchmark data file and returns one message per problem.
    .DESCRIPTION
    Each file must match its schema. Ids and workloads are unique, comparisons name known libraries, areas and tasks,
    and a comparison with a published run has everything visitors read, with a different name for each variant.
    #>
    [CmdletBinding()]
    param(
        [string] $Root = $script:BenchmarkDataRoot,
        # Accepts recorded runs of comparisons that were removed, so a merge can withdraw them.
        [switch] $AllowUndeclaredRuns
    )

    $relative = { param($path) [System.IO.Path]::GetRelativePath($Root, $path).Replace('\', '/') }
    foreach ($kind in @(@{ Folder = 'Comparisons'; Schema = 'comparison' }, @{ Folder = 'Libraries'; Schema = 'library' })) {
        $schema = Join-Path $script:BenchmarkDataRoot "$($kind.Schema).schema.json"
        foreach ($file in Get-ChildItem -LiteralPath (Join-Path $Root $kind.Folder) -Recurse -File -Filter '*.json') {
            $issues = $null
            $valid = Test-Json -Json (Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8) -SchemaFile $schema -ErrorAction SilentlyContinue -ErrorVariable issues
            if (-not $valid) {
                $messages = @($issues | ForEach-Object {
                        $_.Exception.Message -replace '^The JSON is not valid with the schema: ' -replace '^All values fail against the false schema at (.+)$', 'unknown property $1'
                    } | Select-Object -Unique)
                "$(& $relative $file.FullName): $($messages -join '; ')."
            }
        }
    }

    $lists = Read-BenchmarkDataFile $script:BenchmarkListPath
    $names = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($file in Get-ChildItem -LiteralPath (Join-Path $Root 'Libraries') -File -Filter '*.json') {
        $library = Read-BenchmarkDataFile $file.FullName
        if (-not $library.license.expression -and -not $library.license.name) { "$(& $relative $file.FullName): license needs an expression or a name." }
        if ($library.restriction -eq 'acceptance-required' -and -not $library.acceptance) {
            "$(& $relative $file.FullName): it needs 'acceptance' with what the caller supplies."
        }
        foreach ($entry in @($library.declare | Where-Object { $_ })) {
            $listed = @($library.packages | Where-Object id -eq $entry.package | ForEach-Object version)
            if ($listed.Count -and $entry.version -cnotin $listed) { "$(& $relative $file.FullName): '$($entry.id)' declares version $($entry.version), but its package is listed at $($listed -join ' and ')." }
        }
        foreach ($name in @($file.BaseName; $library.name; $library.aliases; $library.declare.id) | Where-Object { $_ } | Sort-Object -Unique) {
            if ($names.ContainsKey($name)) { "$(& $relative $file.FullName): the library name '$name' is already used by '$($names[$name].File)'." }
            else { $names[$name] = [pscustomobject]@{ File = $file.BaseName; Words = @(@($library.declare) + $library | Where-Object { $_ -and ($_.id -eq $name -or $_ -eq $library) -and $_.about -and $_.link }).Count -gt 0 } }
        }
    }
    $runFiles = @(Get-BenchmarkRunFiles)
    $lanes = @{}
    foreach ($file in $runFiles) {
        $path = & $relative $file.Path
        $lane = $file.Data.entry ? $file.Data.entry.laneKey : @($file.Data.superseded)[0].laneKey
        if ($lanes.ContainsKey([string] $lane)) { "${path}: the lane '$lane' is already recorded in $($lanes[[string] $lane])." } else { $lanes[[string] $lane] = $path }
    }
    $recorded = @($runFiles | Where-Object { $_.Data.entry } | ForEach-Object { $_.Data.entry })
    $published = @($recorded | Where-Object publish)
    $ids = @{}
    $workloads = @{}
    foreach ($file in Get-BenchmarkComparisonFiles -Root $Root) {
        $path = & $relative $file.Path
        $data = $file.Data
        if ($ids.ContainsKey($file.Id)) { "${path}: the id '$($file.Id)' is already used by $($ids[$file.Id])." } else { $ids[$file.Id] = $path }
        if ($workloads.ContainsKey([string] $data.workload)) { "${path}: the workload '$($data.workload)' is already used by $($workloads[$data.workload])." }
        else { $workloads[[string] $data.workload] = $path }
        if (@($lists.areas.id) -cnotcontains $file.Area) { "${path}: the area '$($file.Area)' is not in Website/data/benchmark_areas.json." }
        foreach ($library in @($data.libraries) + @($data.dependencies) | Where-Object { $_ }) {
            if (-not $names.ContainsKey($library)) { "${path}: unknown library '$library'; add it under Libraries." }
        }
        foreach ($id in @($data.page.replaces | Where-Object { $_ })) {
            if (Test-Path -LiteralPath (Join-Path $Root "Comparisons/$($file.Area)/$id.json")) { "${path}: page.replaces names '$id', which still exists." }
        }
        # While a merge withdraws lanes, a comparison that may no longer be published still has its old runs.
        $runs = @($published | Where-Object { $_.comparisonId -ceq $file.Id -and -not ($AllowUndeclaredRuns -and $data.notPublishable) })
        if ($runs.Count -eq 0) {
            if (-not $data.page.work -and @($lists.reasons.PSObject.Properties.Name) -cnotcontains $data.page.why) {
                "${path}: page.why must be one of $(@($lists.reasons.PSObject.Properties.Name) -join ', ')."
            }
            continue
        }
        if (-not $data.page.work) { "${path}: it has a published run, so 'page' needs a title, a task and work for visitors."; continue }
        if (@($lists.tasks.id) -cnotcontains $data.page.task) { "${path}: page.task must be one of $(@($lists.tasks.id) -join ', ')." }
        # Lanes that are about to be withdrawn still use the old cases; the merge checks the words again afterwards.
        if ($AllowUndeclaredRuns) { continue }
        # Words for a value nobody measures are a typing mistake or a leftover.
        $known = @(
            Get-BenchmarkVariantValues -Data $data
            foreach ($cell in $runs.cells) {
                "Case=$($cell.case)"
                foreach ($parameter in @($cell.parameters.PSObject.Properties | Where-Object { $_ })) { "$($parameter.Name)=$($parameter.Value)" }
            }
        ) | Sort-Object -Unique -CaseSensitive
        $words = $data.page
        foreach ($parameter in @($words.values.PSObject.Properties | Where-Object { $_ })) {
            foreach ($value in $parameter.Value.PSObject.Properties.Name | Where-Object { $_ -cne '*' -and "$($parameter.Name)=$_" -cnotin $known }) {
                "${path}: page.values has words for $($parameter.Name) '$value', but nothing measures it."
            }
        }
        foreach ($kind in 'modes', 'other') {
            foreach ($value in @($words.$kind.PSObject.Properties | Where-Object { $_ }).Name | Where-Object { $_ -and "Case=$_" -cnotin $known }) {
                "${path}: page.$kind has words for '$value', but nothing measures it."
            }
        }
        $values = @(
            foreach ($cell in $runs.cells | Where-Object publishable) {
                "Case=$($cell.case)"
                foreach ($parameter in @($cell.parameters.PSObject.Properties | Where-Object { $_ })) { "$($parameter.Name)=$($parameter.Value)" }
            }
        ) | Sort-Object -Unique -CaseSensitive
        $has = { param($words, $name) $null -ne $words -and @($words.PSObject.Properties.Name) -ccontains $name }
        # A parameter with one value says nothing about the variants, so the pages leave it out.
        $unnamed = @(
            foreach ($group in $values | Group-Object { ($_ -split '=', 2)[0] } | Where-Object Count -gt 1) {
                foreach ($item in $group.Group) {
                    $name, $value = $item -split '=', 2
                    $words = $data.page.values.$name
                    if (-not ((& $has $words $value) -or (& $has $words '*') -or
                        ($name -ceq 'Case' -and ((& $has $data.page.modes $value) -or (& $has $data.page.other $value))))) {
                        "${path}: no words for $name '$value' in page.values."
                    }
                }
            }
        )
        $unnamed
        if ($unnamed.Count -gt 0) { continue }
        # Variants with the same name would be drawn as one.
        $shown = @{}
        foreach ($cell in $runs.cells | Where-Object publishable) {
            $parameters = @("Case=$($cell.case)"; $cell.parameters.PSObject.Properties | Where-Object { $_ } | ForEach-Object { "$($_.Name)=$($_.Value)" })
            $name = @(
                foreach ($item in $parameters) {
                    $parameter, $value = $item -split '=', 2
                    $words = $data.page.values.$parameter
                    if ($parameter -ceq 'Case' -and (& $has $data.page.modes $value)) { $data.page.modes.$value }
                    elseif ($parameter -ceq 'Case' -and (& $has $data.page.other $value)) { $data.page.other.$value }
                    elseif (& $has $words $value) { $words.$value }
                    elseif (& $has $words '*') { $words.'*'.Replace('{0}', $value) }
                }
            ) -join ', '
            # Libraries can name the same work differently, so only one library's cases can clash.
            $name = "$($cell.library): $name"
            $variant = $parameters -join ', '
            if (-not $shown.ContainsKey($name)) { $shown[$name] = $variant }
            elseif ($shown[$name] -cne $variant) {
                "${path}: '$variant' and '$($shown[$name])' are both shown as '$name'."
                break
            }
        }
    }
    foreach ($library in ($published.cells | Where-Object publishable).library | Sort-Object -Unique) {
        if ($library -ne 'OfficeIMO' -and $names.ContainsKey($library) -and -not $names[$library].Words) {
            "Libraries/$($names[$library].File).json: '$library' is in published results, so it needs 'about' and 'link'."
        }
    }
    if (-not $AllowUndeclaredRuns) {
        Get-BenchmarkUnrecordedResults | ForEach-Object Problem
        foreach ($id in $recorded.comparisonId | Where-Object { -not $ids.ContainsKey($_) } | Sort-Object -Unique) {
            "Runs: results of '$id' are recorded, but no comparison has that id. Keep the file name, or withdraw the runs with Merge-LibraryComparisonBenchmarks.ps1 -WithdrawIneligibleLanes."
        }
    }
}

function Get-BenchmarkRunFiles {
    <#
    .SYNOPSIS
    Returns every recorded lane file: the lane's current catalog entry and the history of the runs it replaced.
    #>
    foreach ($file in Get-ChildItem -LiteralPath $script:BenchmarkRunsRoot -File -Filter '*.json') {
        [pscustomobject]@{ Path = $file.FullName; Data = Read-BenchmarkDataFile $file.FullName }
    }
}

function Get-BenchmarkUnrecordedResults {
    <#
    .SYNOPSIS
    Returns the published result files that no run file knows, with the way to record them.
    .DESCRIPTION
    A merge or a run writes the result files first and the run files last. When it stops in between, the results are
    on disk but not recorded, and building the catalog from the run files would lose them.
    #>
    $folder = Split-Path -Parent $script:BenchmarkCatalogPath
    if (-not (Test-Path -LiteralPath $folder)) { return }
    $recorded = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($file in Get-BenchmarkRunFiles) {
        foreach ($item in @($file.Data.entry) + @($file.Data.superseded) | Where-Object { $_ }) { [void] $recorded.Add([string] $item.resultSha256) }
    }
    $missing = @(Get-ChildItem -LiteralPath $folder -File -Filter '*.json' |
            Where-Object { $_.Name -match '\.([0-9a-f]{64})\.json$' -and -not $recorded.Contains($Matches[1]) })
    if ($missing.Count -eq 0) { return }
    $catalog = (Test-Path -LiteralPath $script:BenchmarkCatalogPath) ? (Read-BenchmarkDataFile $script:BenchmarkCatalogPath).entries : @()
    foreach ($file in $missing) {
        $lane = @($catalog | Where-Object artifactFileName -eq $file.Name).laneKey
        [pscustomobject]@{
            Path = $file.FullName
            Name = $file.Name
            LaneKey = $lane
            Problem = "Runs: the result '$($file.Name)' is not recorded, so a merge or a run stopped early. " + ($lane ?
                'Record it with Build-BenchmarkData.ps1 -RecordResults' :
                'Merge its bundle again with Merge-LibraryComparisonBenchmarks.ps1 -SourcePath <bundle>/index.json') + ', or delete the file to drop it.'
        }
    }
}

function Write-BenchmarkCatalog {
    <#
    .SYNOPSIS
    Builds the evidence catalog (index.json) from the declarations and the recorded lanes.
    .DESCRIPTION
    The entries of the lanes are copied unchanged. A library carries the version its runs measured; a library that was
    never measured carries the declared version.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)] [object] $Declarations,
        [Parameter(Mandatory)] [string] $Path
    )

    $entries = [System.Collections.Generic.SortedDictionary[string, object]]::new([StringComparer]::Ordinal)
    $superseded = [System.Collections.Generic.List[object]]::new()
    foreach ($file in Get-ChildItem -LiteralPath $script:BenchmarkRunsRoot -File -Filter '*.json') {
        $root = [System.Text.Json.JsonDocument]::Parse([System.IO.File]::ReadAllText($file.FullName)).RootElement
        $entry = $root.GetProperty('entry')
        if ($entry.ValueKind -ne 'Null') { $entries[$entry.GetProperty('laneKey').GetString()] = $entry }
        foreach ($old in $root.GetProperty('superseded').EnumerateArray()) { $superseded.Add($old) }
    }
    $measured = @{}
    $lanes = @{}
    foreach ($entry in $entries.Values) {
        $generated = $entry.GetProperty('generatedUtc').GetString()
        foreach ($package in $entry.GetProperty('provenance').GetProperty('packages').EnumerateArray()) {
            $name = $package.GetProperty('name').GetString()
            if (-not $measured.ContainsKey($name) -or [string]::CompareOrdinal($measured[$name].Generated, $generated) -lt 0) {
                $measured[$name] = @{ Generated = $generated; Version = $package.GetProperty('version').GetString() }
            }
        }
        if (-not $entry.GetProperty('publish').GetBoolean()) { continue }
        $key = '{0}/{1}/{2}' -f $entry.GetProperty('comparisonId').GetString(), $entry.GetProperty('framework').GetString(), $entry.GetProperty('platform').GetString()
        if (-not $lanes.ContainsKey($key)) { $lanes[$key] = [System.Collections.Generic.List[object]]::new() }
        $lanes[$key].Add(@{ Profile = $entry.GetProperty('profile').GetString(); Generated = $generated })
    }

    $ordinal = { param([string[]] $values) $list = [System.Collections.Generic.List[string]]::new($values); $list.Sort([StringComparer]::Ordinal); $list }
    $byId = @{}
    foreach ($comparison in $Declarations.comparisons) { $byId[$comparison.comparisonId] = $comparison }
    $comparisons = @(& $ordinal @($byId.Keys) | ForEach-Object { $byId[$_] })
    $platforms = @('windows', 'linux', 'macos')

    $stream = [System.IO.MemoryStream]::new()
    $writer = [System.Text.Json.Utf8JsonWriter]::new($stream)
    $strings = {
        param([string] $name, [object[]] $values)
        $writer.WriteStartArray($name)
        foreach ($value in $values) { $writer.WriteStringValue([string] $value) }
        $writer.WriteEndArray()
    }
    $eligibility = {
        param($comparison)
        $reason = if ($comparison.eligibility) { $comparison.eligibility.reason }
            elseif (@($comparison.libraries).Count -eq 1) { 'Single-library comparison: there is nothing to compare against.' }
        $writer.WriteBoolean('publishable', -not $reason)
        $writer.WriteString('reason', "$reason")
    }
    $writer.WriteStartObject()
    $writer.WriteNumber('schemaVersion', 5)
    & $strings 'expectedPlatforms' $platforms
    & $strings 'areas' (& $ordinal @($comparisons.area | Select-Object -Unique))
    $writer.WritePropertyName('policy')
    # PowerForge's standard publish policy.
    $writer.WriteRawValue('{"minimumWarmups":3,"minimumMeasuredSamples":10,"confidenceLevel":0.95,"publishableProfiles":["standard","full"],"fullProfileRunnerKinds":["benchmarkdotnet"],"publishableRestrictions":["open"],"requireOutputValidation":true,"requireDeclaration":true,"requirePackageHashes":true}')
    $writer.WriteStartArray('libraries')
    foreach ($library in $Declarations.libraries) {
        $run = $measured[$library.package.ToLowerInvariant()]
        $writer.WriteStartObject()
        $writer.WriteString('id', $library.id)
        $writer.WriteString('package', $library.package)
        $writer.WriteString('version', [string] ($run ? $run.Version : $library.version))
        foreach ($name in 'license', 'licenseUrl', 'restriction', 'reason') { $writer.WriteString($name, [string] $library[$name]) }
        $writer.WriteEndObject()
    }
    $writer.WriteEndArray()
    $writer.WriteStartArray('comparisons')
    foreach ($comparison in $comparisons) {
        $writer.WriteStartObject()
        $writer.WriteString('comparisonId', $comparison.comparisonId)
        $writer.WriteString('area', $comparison.area)
        $writer.WriteString('group', '')
        $writer.WriteString('title', $comparison.title)
        $writer.WriteString('subject', $comparison.subject)
        & $strings 'libraries' $comparison.libraries
        $writer.WriteStartArray('axes')
        foreach ($axis in $comparison.axes) {
            $writer.WriteStartObject(); $writer.WriteString('name', $axis.name); & $strings 'values' $axis.values; $writer.WriteEndObject()
        }
        $writer.WriteEndArray()
        & $strings 'cases' $comparison.cases
        $writer.WriteStartArray('cells')
        foreach ($cell in @($comparison.cells | Where-Object { $_ })) {
            $writer.WriteStartObject()
            $writer.WriteString('case', $cell.case)
            $writer.WriteString('library', [string] $cell.library)
            $writer.WriteStartObject('parameters')
            foreach ($parameter in @($cell.parameters.Keys | Where-Object { $_ })) { $writer.WriteString($parameter, $cell.parameters[$parameter]) }
            $writer.WriteEndObject()
            $writer.WriteEndObject()
        }
        $writer.WriteEndArray()
        & $strings 'expectedPlatforms' (& $ordinal $comparison.expectedPlatforms)
        & $strings 'frameworks' (& $ordinal $comparison.frameworks)
        $writer.WriteStartObject('eligibility')
        $writer.WriteBoolean('publishable', $null -eq $comparison.eligibility)
        $writer.WriteString('reason', [string] $comparison.eligibility.reason)
        $writer.WriteEndObject()
        $writer.WriteEndObject()
    }
    $writer.WriteEndArray()
    $writer.WriteStartArray('eligibility')
    foreach ($comparison in $comparisons) {
        $writer.WriteStartObject()
        $writer.WriteString('comparisonId', $comparison.comparisonId)
        & $eligibility $comparison
        $writer.WriteEndObject()
    }
    $writer.WriteEndArray()
    $writer.WriteStartArray('entries')
    foreach ($entry in $entries.Values) { $writer.WriteRawValue($entry.GetRawText()) }
    $writer.WriteEndArray()
    $writer.WriteStartArray('superseded')
    # Sort-Object -Stable keeps the order of a lane's own history.
    foreach ($old in $superseded | Sort-Object -Stable { $_.GetProperty('laneKey').GetString() } -Culture '') { $writer.WriteRawValue($old.GetRawText()) }
    $writer.WriteEndArray()
    $writer.WriteStartArray('availability')
    foreach ($comparison in $comparisons) {
        foreach ($framework in & $ordinal $comparison.frameworks) {
            foreach ($platform in & $ordinal $comparison.expectedPlatforms) {
                $runs = $lanes["$($comparison.comparisonId)/$framework/$platform"]
                $writer.WriteStartObject()
                $writer.WriteString('comparisonId', $comparison.comparisonId)
                $writer.WriteString('framework', $framework)
                $writer.WriteString('platform', $platform)
                $writer.WriteBoolean('available', $null -ne $runs)
                & $strings 'profiles' @(if ($runs) { & $ordinal @($runs.Profile | Select-Object -Unique) })
                if ($runs) { $writer.WriteString('latestUtc', @(& $ordinal @($runs.Generated))[-1]) } else { $writer.WriteNull('latestUtc') }
                $writer.WriteEndObject()
            }
        }
    }
    $writer.WriteEndArray()
    $writer.WriteEndObject()
    $writer.Flush()
    [System.IO.File]::WriteAllBytes($Path, $stream.ToArray())
}

function Save-BenchmarkRuns {
    <#
    .SYNOPSIS
    Writes each lane of a merged catalog to its own file under Build/Benchmarks/Runs and removes the dropped lanes.
    Other recorded lanes are left as they are. With -Lane, only those lanes are written.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)] [string] $CatalogPath,
        [string[]] $DroppedLane = @(),
        [string[]] $Lane
    )

    $fileName = { param([string] $laneKey) ($laneKey -replace '[^A-Za-z0-9._=-]', '.') + '.json' }

    $catalog = [System.Text.Json.JsonDocument]::Parse([System.IO.File]::ReadAllText($CatalogPath)).RootElement
    # Only the whitespace between values is removed, so the file of an unchanged lane stays the same.
    $lanes = @{}
    foreach ($kind in 'entries', 'superseded') {
        foreach ($item in $catalog.GetProperty($kind).EnumerateArray()) {
            $key = $item.GetProperty('laneKey').GetString()
            $text = $item.GetRawText() -replace '("(?:[^"\\]|\\.)*")|\s+', '$1'
            if (-not $lanes.ContainsKey($key)) { $lanes[$key] = @{ entries = 'null'; superseded = [System.Collections.Generic.List[string]]::new() } }
            if ($kind -eq 'entries') { $lanes[$key].entries = $text } else { $lanes[$key].superseded.Add($text) }
        }
    }
    foreach ($key in $lanes.Keys | Where-Object { -not $Lane -or $_ -cin $Lane }) {
        [System.IO.File]::WriteAllText((Join-Path $script:BenchmarkRunsRoot (& $fileName $key)),
            '{"entry":' + $lanes[$key].entries + ',"superseded":[' + ($lanes[$key].superseded -join ',') + "]}`n")
    }
    foreach ($key in $DroppedLane) { Remove-Item -LiteralPath (Join-Path $script:BenchmarkRunsRoot (& $fileName $key)) }
}
