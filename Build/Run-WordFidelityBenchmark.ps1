[CmdletBinding()]
param(
    # Where the benchmark checkout, its fixtures and the results go. It must be outside the repository: the fixtures
    # are third-party documents that are never committed.
    [Parameter(Mandatory)]
    [string] $OutputDirectory,

    # Pdf:       DOCX to PDF, scored against Word's PDF export of the same document.
    # Redlines:  WordDocumentComparer.Compare on base/next pairs, scored against Word's own Compare.
    # AcceptAll: AcceptRevisions on Word redlines, scored against Word's Accept All.
    # RejectAll: RejectRevisions on Word redlines, scored against Word's Reject All.
    # Only Pdf measures the PDF engine. The others render OfficeIMO's DOCX with the same renderer as the reference,
    # so they measure the document model.
    [ValidateSet('Pdf', 'Redlines', 'AcceptAll', 'RejectAll')]
    [string] $Test = 'Pdf',

    # The neurotic_docx_bench commit to score with. Its fixture set v1 pins the dataset revision and checks every
    # file against a SHA-256 manifest, so the commit fixes both the documents and the scorer.
    [ValidatePattern('^[0-9a-f]{40}$')]
    [string] $BenchCommit = 'c68704cee03558c7d5da37354b025a63b375a131',

    # For Pdf: a document set from the benchmark's results/sets folder.
    [string] $Set = 'convert_1000',

    # Renders DOCX for Redlines, AcceptAll and RejectAll. auto uses Microsoft Word on macOS when it is installed, which
    # is how the benchmark made its references; soffice (LibreOffice) gives numbers to compare between runs only.
    [ValidateSet('auto', 'word', 'soffice')]
    [string] $Renderer = 'auto',

    # Word rendering closes every open document and may restart Word when it stops responding, so it refuses to
    # start while Word has documents open unless this is set.
    [switch] $AllowWordRestart,

    # Only the first N documents or pairs; 0 runs them all.
    [ValidateRange(0, 100000)]
    [int] $Limit = 0,

    [ValidateRange(1, 900)]
    [int] $TimeoutSeconds = 180,

    # Parallel scoring jobs. Scoring takes most of the run time.
    [ValidateRange(1, 32)]
    [int] $Jobs = 6,

    # Keep output from an earlier run of the same test and produce only what is missing.
    [switch] $Resume,

    # Produce OfficeIMO's output only; skip rendering and scoring.
    [switch] $SkipScore
)

$ErrorActionPreference = 'Stop'
$repositoryRoot = Split-Path -Parent $PSScriptRoot
$project = Join-Path $repositoryRoot 'Build/WordFidelityBenchmark/OfficeIMO.WordFidelityBenchmark.Tool.csproj'
$benchRepository = 'https://github.com/jandira-tech/neurotic_docx_bench.git'
$lane = 'officeimo-local'

foreach ($tool in 'git', 'uv', 'dotnet') {
    if (-not (Get-Command $tool -ErrorAction SilentlyContinue)) { throw "$tool is required on PATH." }
}

$output = [System.IO.Path]::GetFullPath($OutputDirectory)
$separator = [System.IO.Path]::DirectorySeparatorChar
$repositoryFull = [System.IO.Path]::GetFullPath($repositoryRoot).TrimEnd($separator) + $separator
if (($output.TrimEnd($separator) + $separator).StartsWith($repositoryFull, [StringComparison]::OrdinalIgnoreCase)) {
    throw "The output directory must be outside the repository: $output"
}
New-Item -ItemType Directory -Force -Path $output | Out-Null

function Invoke-Checked([string] $Command, [string[]] $Arguments, [string] $Failure) {
    & $Command @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$Failure (exit code $LASTEXITCODE)." }
}

function Invoke-Bench([string[]] $Arguments, [string] $Failure) {
    Push-Location $bench
    try { Invoke-Checked 'uv' (@('run', 'bench') + $Arguments) $Failure } finally { Pop-Location }
}

# The benchmark at the pinned commit. An existing checkout is reused only when it is at that commit.
$bench = Join-Path $output 'bench'
if (-not (Test-Path -LiteralPath (Join-Path $bench '.git'))) {
    New-Item -ItemType Directory -Force -Path $bench | Out-Null
    Invoke-Checked 'git' @('-C', $bench, 'init', '--quiet') 'git init failed'
    Invoke-Checked 'git' @('-C', $bench, 'remote', 'add', 'origin', $benchRepository) 'git remote add failed'
}
if ((& git -C $bench rev-parse --verify --quiet HEAD) -ne $BenchCommit) {
    Invoke-Checked 'git' @('-C', $bench, 'fetch', '--quiet', '--depth', '1', 'origin', $BenchCommit) "Could not fetch benchmark commit $BenchCommit"
    Invoke-Checked 'git' @('-C', $bench, 'checkout', '--quiet', '--force', 'FETCH_HEAD') "Could not check out benchmark commit $BenchCommit"
}

Push-Location $bench
try {
    Invoke-Checked 'uv' @('sync', '--quiet') 'uv sync failed in the benchmark checkout'
    # The tests draw on files from several fixture groups, so the whole set is fetched (about 2.5 GB the first time).
    # Every file's SHA-256 is checked; files already present with the right bytes are kept, and a file whose bytes
    # differ from the manifest stops the run.
    Invoke-Checked 'uv' @('run', 'bench', 'fixtures', 'get', 'v1') 'The benchmark fixtures could not be fetched and verified'
} finally {
    Pop-Location
}

# The harness's DOCX to PDF scorer accepts only converters listed in its registry, so this checkout's lane is added to the local copy,
# beside the published OfficeIMO entry.
$registry = Join-Path $bench 'bench.registry.yaml'
$registryText = [System.IO.File]::ReadAllText($registry)
if ($registryText -notmatch "(?m)^  - id: $([regex]::Escape($lane))\r?$") {
    # Git may check the file out with CRLF line endings, so the entry follows whichever the file uses.
    $anchor = [regex]::Match($registryText, '(?m)^  - id: officeimo-3\.6\.2(\r?\n)')
    if (-not $anchor.Success) { throw "The benchmark registry has no OfficeIMO entry to place the local lane beside." }
    $newline = $anchor.Groups[1].Value
    $entry = @(
        "  - id: $lane"
        '    vendor: officeimo'
        '    display: "OfficeIMO (local checkout)"'
        '    role: converter'
        '    engine: "OfficeIMO"'
        "    configuration: $lane"
        "    converter_tools: [$lane]"
        '    url: https://github.com/EvotecIT/OfficeIMO'
    ) -join $newline
    [System.IO.File]::WriteAllText($registry, $registryText.Insert($anchor.Index, $entry + $newline), [System.Text.UTF8Encoding]::new($false))
}

$driverFolder = Join-Path $output 'driver'
Invoke-Checked 'dotnet' @('build', $project, '--framework', 'net10.0', '--configuration', 'Release', '--nologo', '--verbosity', 'quiet', '--output', $driverFolder) 'The benchmark driver did not build'
$driver = Join-Path $driverFolder 'OfficeIMO.WordFidelityBenchmark.Tool.dll'

$run = Join-Path $output "runs/$($Test.ToLowerInvariant())"
if (-not $Resume -and (Test-Path -LiteralPath $run)) { Remove-Item -LiteralPath $run -Recurse -Force }
New-Item -ItemType Directory -Force -Path $run | Out-Null

# One thread per scoring job keeps the numeric libraries from oversubscribing the machine.
foreach ($name in 'OMP_NUM_THREADS', 'MKL_NUM_THREADS', 'OPENBLAS_NUM_THREADS', 'VECLIB_MAXIMUM_THREADS', 'NUMEXPR_NUM_THREADS') {
    Set-Item -Path "Env:$name" -Value '1'
}

$usesWord = $Test -ne 'Pdf' -and -not $SkipScore -and ($Renderer -eq 'word' -or ($Renderer -eq 'auto' -and $IsMacOS -and (Test-Path -LiteralPath '/Applications/Microsoft Word.app')))
if ($usesWord -and -not $AllowWordRestart) {
    $open = & osascript -e 'if application "Microsoft Word" is running then tell application "Microsoft Word" to count of documents'
    $count = 0
    if ($LASTEXITCODE -ne 0 -or -not [int]::TryParse("0$open".Trim(), [ref]$count)) {
        throw "Could not ask Microsoft Word how many documents it has open (exit code $LASTEXITCODE). Word rendering closes them and may restart Word; check Word or pass -AllowWordRestart."
    }
    if ($count -gt 0) {
        throw "Microsoft Word has $open document(s) open. Word rendering closes them and may restart Word; close them first or pass -AllowWordRestart."
    }
}

function Get-Failures([string] $Folder) {
    $path = Join-Path $Folder 'generate_failures.json'
    if (Test-Path -LiteralPath $path) { return @(Get-Content -LiteralPath $path -Raw | ConvertFrom-Json) }
    return @()
}

function Write-Summary([System.Collections.Specialized.OrderedDictionary] $Summary) {
    [pscustomobject]$Summary | Format-List
}

# Produces OfficeIMO's DOCX for each item, renders it with the same renderer as the references, and scores each render
# against Word's own PDF. Items carry Key (the reference name), Id (a short unique output name: the renderer shortens
# names over 80 characters), Inputs (DOCX paths) and Reference (Word's PDF).
function Invoke-DocxTest([string] $Mode, [object[]] $Items) {
    $docx = Join-Path $run 'docx'
    $list = Join-Path $run 'documents.tsv'
    $Items | ForEach-Object { (@($_.Id) + $_.Inputs) -join "`t" } | Set-Content -LiteralPath $list -Encoding utf8NoBOM
    Invoke-Checked 'dotnet' @($driver, $Mode, $list, $docx, $run, $TimeoutSeconds) 'OfficeIMO could not produce the documents'
    if ($SkipScore) { Write-Host "DOCX: $docx"; return }

    # A document the renderer cannot open scores 0 like any other missing output, so a failed render is reported in
    # the summary rather than stopping the run. The harness exits with 1 for both document failures and a renderer it
    # cannot start; only a completed run prints its "rendered N ok, M failed" summary, so without it the run stops.
    $render = Join-Path $run 'render'
    Push-Location $bench
    # A wide console keeps each FAIL line on one line, so the checks below can read it.
    $columns = $env:COLUMNS
    $env:COLUMNS = '10000'
    try {
        if ($usesWord) {
            # Word's references show every revision in line. The revisions view belongs to Word, not to the document,
            # and another client of the same Word can leave it on balloons, which adds a markup pane to every page.
            # The benchmark's Word export sets each document to in line revisions right before saving it as PDF.
            $renderOutput = @(& uv run scripts/word_pdf.py --src $docx --out (Join-Path $render 'pdf') --revisions-view inline --no-check-preset --quiet --timeout $TimeoutSeconds 2>&1 | ForEach-Object { "$_" })
        } else {
            $renderOutput = @(& uv run bench render $docx $render --backend $Renderer --jobs $Jobs 2>&1 | ForEach-Object { "$_" })
        }
        $renderExit = $LASTEXITCODE
    } finally {
        $env:COLUMNS = $columns
        Pop-Location
    }
    $renderOutput | Write-Host
    # word_pdf.py exits 2 only for setup and option errors, before any document; a document that failed on its own
    # exits 1 and still scores 0. The harness reports such a setup failure as every document failing, each naming that
    # exit, and exits 1 for a renderer it cannot start, without its summary line.
    if ($usesWord -and $renderExit -eq 2) {
        throw "Word failed its setup before rendering (exit code 2); check that it runs before scoring."
    }
    # Any other failure that left no PDF at all is uv or the script failing to start, not documents that failed.
    if ($usesWord -and $renderExit -ne 0 -and -not (Get-ChildItem -LiteralPath $render -Filter '*.pdf' -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1)) {
        throw "Word rendering could not run (exit code $renderExit)."
    }
    $summary = @($renderOutput | Where-Object { $_ -match '^rendered (\d+) ok, (\d+) failed' }) | Select-Object -Last 1
    if (-not $usesWord -and $renderExit -ne 0 -and -not $summary) {
        throw "The renderer could not run (exit code $renderExit)."
    }
    $setupFailure = @($renderOutput | Where-Object { $_ -match '^\s*FAIL .*: no PDF from word_pdf\.py \(exit 2\)\s*$' })
    if ($setupFailure.Count -gt 0) {
        throw "The $Renderer renderer failed its setup before rendering ($($setupFailure.Count) documents); check that it runs before scoring."
    }

    # bench compare pairs files by name, so each render and its reference are placed side by side under the key.
    $candidates = Join-Path $run 'candidates'
    $references = Join-Path $run 'references'
    foreach ($folder in $candidates, $references) {
        if (Test-Path -LiteralPath $folder) { Remove-Item -LiteralPath $folder -Recurse -Force }
        New-Item -ItemType Directory -Force -Path $folder | Out-Null
    }
    $rendered = 0
    foreach ($item in $Items) {
        Copy-Item -LiteralPath $item.Reference -Destination (Join-Path $references "$($item.Key).pdf")
        $pdf = Get-ChildItem -LiteralPath (Join-Path $render 'pdf') -Filter "$($item.Id)*.pdf" -File -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($pdf) {
            Copy-Item -LiteralPath $pdf.FullName -Destination (Join-Path $candidates "$($item.Key).pdf")
            $rendered++
        }
    }
    $scores = Join-Path $run 'scores.json'
    $perDocument = @{}
    if ($rendered -gt 0) {
        Invoke-Bench @('compare', $candidates, $references, '--jobs', $Jobs, '--json', $scores) 'Scoring failed'
        $perDocument = Get-Content -LiteralPath $scores -Raw | ConvertFrom-Json -AsHashtable
    }
    # Intent to treat: an item OfficeIMO or the renderer could not turn into a PDF scores 0.
    $values = @($perDocument.Values | ForEach-Object { [double]$_ })
    $total = ($values | Measure-Object -Sum).Sum
    Write-Summary ([ordered]@{
            Test       = $Test
            Items      = $Items.Count
            Produced   = $Items.Count - (Get-Failures $run).Count
            Rendered   = $rendered
            Renderer   = $Renderer
            IttMean    = [math]::Round($total / $Items.Count, 2)
            ScoredMean = if ($values.Count) { [math]::Round($total / $values.Count, 2) } else { 0 }
            Scored     = "$($values.Count)/$($Items.Count)"
            Scores     = $scores
        })
}

$word = Join-Path $bench 'corpus/word'
# The benchmark seals a holdout of pairs out of every normal scoring run; they are left out here too.
$holdout = [System.Collections.Generic.HashSet[string]]::new([string[]]@(Get-Content -LiteralPath (Join-Path $word 'pools/holdout.txt') | Where-Object { $_ -and -not $_.StartsWith('#') } | ForEach-Object Trim), [StringComparer]::Ordinal)
$idOf = { param($key) $key.Substring($key.LastIndexOf('_redline_', [StringComparison]::Ordinal) + '_redline_'.Length) }

switch ($Test) {
    'Pdf' {
        $setFile = Join-Path $bench "results/sets/$Set.csv"
        if (-not (Test-Path -LiteralPath $setFile)) { throw "The benchmark has no document set '$Set'." }
        $documents = @(Import-Csv -LiteralPath $setFile)
        if ($Limit -gt 0) { $documents = @($documents | Select-Object -First $Limit) }
        $pdfs = Join-Path $run 'pdf'
        $list = Join-Path $run 'documents.tsv'
        $documents | ForEach-Object { "$($_.stem)`t$(Join-Path $bench $_.docx)" } | Set-Content -LiteralPath $list -Encoding utf8NoBOM
        Invoke-Checked 'dotnet' @($driver, 'pdf', $list, $pdfs, $run, $TimeoutSeconds) 'The conversion run failed'
        if ($SkipScore) { Write-Host "PDFs: $pdfs"; return }

        # Intent to treat: with no PDF at all every document scores 0, and the scorer refuses an empty folder.
        if (-not (Get-ChildItem -LiteralPath $pdfs -Filter '*.pdf' -File -ErrorAction SilentlyContinue | Select-Object -First 1)) {
            Write-Summary ([ordered]@{
                    Test     = "Pdf ($Set)"
                    Items    = $documents.Count
                    Produced = 0
                    IttMean  = 0
                    Median   = 0
                    Scored   = "0/$($documents.Count)"
                    Failures = Join-Path $run 'generate_failures.json'
                })
            return
        }

        # The harness's own DOCX to PDF scorer: it pairs each PDF with the Word PDF beside the listed DOCX.
        $scores = Join-Path $run "docx_to_pdf_$Set.json"
        $arguments = @('docx-to-pdf', '--score-only', '--tool', $lane, '--tool-version', $lane, '--location-to-score', $pdfs, '--origin', 'list')
        foreach ($document in $documents) { $arguments += @('--files-list', $document.docx) }
        $arguments += @('--json', $scores, '--work-dir', (Join-Path $run 'score'), '--jobs', $Jobs)
        Invoke-Bench $arguments 'Scoring failed'
        $result = (Get-Content -LiteralPath $scores -Raw | ConvertFrom-Json).tools.PSObject.Properties | Select-Object -First 1 -ExpandProperty Value
        Write-Summary ([ordered]@{
                Test     = "Pdf ($Set)"
                Items    = $documents.Count
                Produced = $documents.Count - (Get-Failures $run).Count
                IttMean  = [math]::Round([double]$result.mean, 2)
                Median   = [math]::Round([double]$result.median, 2)
                Scored   = "$($result.n_scored)/$($result.itt_n)"
                Scores   = $scores
            })
    }
    'Redlines' {
        # Every pair in the benchmark's three redline pools; the reference is Word's Compare of the same pair.
        $items = foreach ($pool in 'word_based_pairs', 'word_based_randomized_pairs', 'word_redlines_superdoc_pairs') {
            foreach ($row in Import-Csv -LiteralPath (Join-Path $word "pools/$pool.csv")) {
                if ($holdout.Contains($row.key)) { continue }
                [pscustomobject]@{
                    Key       = $row.key
                    Id        = & $idOf $row.key
                    Inputs    = @((Join-Path $word "$($row.base).docx"), (Join-Path $word "$($row.next).docx"))
                    Reference = Join-Path $word $row.pdf
                }
            }
        }
        $items = @($items | Sort-Object Key -Unique)
        if ($Limit -gt 0) { $items = @($items | Select-Object -First $Limit) }
        Invoke-DocxTest 'redline' $items
    }
    default {
        # AcceptAll and RejectAll: Word's own Accept All or Reject All of 400 Word redlines each is the reference, and
        # OfficeIMO starts from the same redlines.
        $action = if ($Test -eq 'AcceptAll') { 'accept_all' } else { 'reject_all' }
        $items = foreach ($row in Import-Csv -LiteralPath (Join-Path $word 'pools/accept_reject_split.csv')) {
            if ($row.action -ne $action -or $holdout.Contains($row.key)) { continue }
            [pscustomobject]@{
                Key       = $row.key
                Id        = & $idOf $row.key
                Inputs    = @(Join-Path $word "$($row.state)/docx/$($row.key).docx")
                Reference = Join-Path $word "$action/pdf/$($row.key).pdf"
            }
        }
        $items = @($items)
        if ($Limit -gt 0) { $items = @($items | Select-Object -First $Limit) }
        Invoke-DocxTest $(if ($Test -eq 'AcceptAll') { 'accept' } else { 'reject' }) $items
    }
}
