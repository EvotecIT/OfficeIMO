param(
    [Parameter(Mandatory)][string] $NativeOutputDirectory,
    [Parameter(Mandatory)][string] $OfficeToolAssembly,
    [Parameter(Mandatory)][string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'NativeRowEditOracle.Common.ps1')

function Invoke-AccessCli([string[]] $CliArguments) {
    $json = & dotnet $tool access @CliArguments
    if ($LASTEXITCODE -ne 0) {
        throw "The Access CLI command '$($CliArguments[0])' failed with exit code $LASTEXITCODE."
    }
    $json | Out-String
}

function Assert-AccessInventory([string] $Json, [string] $Profile, [string] $Hash, [bool] $HasAttachment) {
    $report = $Json | ConvertFrom-Json
    if ($report.schemaVersion -ne 1 -or $report.profile -cne $Profile -or $report.sourceSha256 -cne $Hash -or
        $report.catalogStatus -cne 'Decoded' -or $report.vbaStatus -cne 'Decoded') {
        throw "The Access CLI inventory differs from the native profile or fingerprint for $Profile."
    }

    $table = $report.objects | Where-Object { $_.kind -eq 'table' -and $_.name -eq 'A06Contacts' }
    $indexes = @($table.properties | Where-Object { $_.name -match '^indexes\[\d+\]\.name$' } | ForEach-Object { $_.value })
    if (($indexes -join ',') -cne 'IX_A06Composite,PK_A06Contacts,UX_A06Name') {
        throw 'The Access CLI inventory omitted a qualified native index.'
    }

    foreach ($object in @(
        @{ Kind = 'form'; Name = 'FixtureForm' },
        @{ Kind = 'report'; Name = 'FixtureReport' },
        @{ Kind = 'macro'; Name = 'FixtureMacro' },
        @{ Kind = 'vba-module'; Name = 'FixtureModule' }
    )) {
        if (@($report.objects | Where-Object { $_.kind -eq $object.Kind -and $_.name -eq $object.Name }).Count -ne 1) {
            throw "The Access CLI inventory omitted $($object.Kind) $($object.Name)."
        }
    }

    if ($HasAttachment -and -not ($report.objects | Where-Object { $_.kind -eq 'table' -and $_.name -eq 'A06Assets' })) {
        throw 'The Access CLI inventory omitted the unrelated attachment table.'
    }
    if ($Json.Contains('OfficeIMO updated') -or $Json.Contains('Original synthetic Access attachment.')) {
        throw 'The default Access CLI inventory exposed selected-row or attachment content.'
    }
}

function Assert-AccessComparison($Report, [string] $Profile, [string] $BeforeHash, [string] $AfterHash, [string[]] $Changes) {
    $observed = @($Report.rowChanges | ForEach-Object { '{0}:{1}' -f $_.key, $_.change }) -join ','
    if ($Report.schemaVersion -ne 1 -or $Report.beforeProfile -cne $Profile -or $Report.afterProfile -cne $Profile -or
        $Report.beforeSha256 -cne $BeforeHash -or $Report.afterSha256 -cne $AfterHash -or
        $Report.comparedTable -cne 'A06Contacts' -or $observed -cne ($Changes -join ',')) {
        throw "The Access CLI comparison did not identify precisely the observed row changes for $Profile."
    }

    foreach ($coverage in @($Report.beforeCoverage, $Report.afterCoverage)) {
        if ($coverage.catalogStatus -cne 'Decoded' -or $coverage.vbaStatus -cne 'Decoded') {
            throw "The Access CLI comparison omitted decoded catalog or VBA coverage for $Profile."
        }
    }
}

function Read-XlsxPart($Archive, [string] $Name) {
    $entry = $Archive.GetEntry($Name)
    if (-not $entry) { throw "The workbook omitted expected part $Name." }
    $stream = $entry.Open()
    try {
        $document = [Xml.XmlDocument]::new()
        $document.XmlResolver = $null
        $document.Load($stream)
        return ,$document
    } finally {
        $stream.Dispose()
    }
}

function Get-XlsxCellText($Cell, $SharedStrings) {
    if (-not $Cell) { return }
    $value = $Cell.SelectSingleNode('./*[local-name()="v"]')
    switch ($Cell.GetAttribute('t')) {
        'inlineStr' { return $Cell.SelectSingleNode('./*[local-name()="is"]').InnerText }
        's' { return $SharedStrings[[int]$value.InnerText].InnerText }
        default { if ($value) { return $value.InnerText } }
    }
}

function Assert-AccessWorkbook([string] $Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $workbook = Read-XlsxPart -Archive $archive -Name 'xl/workbook.xml'
        $sheetName = $workbook.SelectSingleNode('//*[local-name()="sheet"]').GetAttribute('name')
        $sheet = Read-XlsxPart -Archive $archive -Name 'xl/worksheets/sheet1.xml'
        $sharedStrings = @()
        if ($archive.GetEntry('xl/sharedStrings.xml')) {
            $shared = Read-XlsxPart -Archive $archive -Name 'xl/sharedStrings.xml'
            $sharedStrings = @($shared.SelectNodes('//*[local-name()="si"]'))
        }
        $rows = @($sheet.SelectNodes('//*[local-name()="row"]'))
        $header = $rows[0]
        $affected = $rows | Where-Object {
            (Get-XlsxCellText -Cell ($_.SelectSingleNode('./*[local-name()="c" and starts-with(@r,"A")]')) -SharedStrings $sharedStrings) -eq '10'
        }
        if ($sheetName -cne 'Data' -or $rows.Count -ne 5 -or -not $affected -or
            (Get-XlsxCellText -Cell ($header.SelectSingleNode('./*[local-name()="c" and @r="E1"]')) -SharedStrings $sharedStrings) -cne 'Label' -or
            (Get-XlsxCellText -Cell ($affected.SelectSingleNode('./*[local-name()="c" and starts-with(@r,"E")]')) -SharedStrings $sharedStrings) -cne 'OfficeIMO updated' -or
            (Get-XlsxCellText -Cell ($affected.SelectSingleNode('./*[local-name()="c" and starts-with(@r,"F")]')) -SharedStrings $sharedStrings) -cne '2147483647') {
            throw 'The XLSX workbook did not contain the expected native row and column values.'
        }
    } finally {
        $archive.Dispose()
    }
}

$sourceRoot = (Resolve-Path -LiteralPath $NativeOutputDirectory).ProviderPath
$tool = (Resolve-Path -LiteralPath $OfficeToolAssembly).ProviderPath
$accessAssembly = Join-Path (Split-Path -Parent $tool) 'OfficeIMO.Access.dll'
$toolHash = Get-Sha256 $tool
$accessAssemblyHash = Get-Sha256 $accessAssembly
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh CLI evidence directory.' }
[IO.Directory]::CreateDirectory($root) | Out-Null
$nativeEvidence = Join-Path $sourceRoot 'independent-indexed-row-edits.json'
$native = Get-Content -LiteralPath $nativeEvidence -Raw | ConvertFrom-Json
$results = foreach ($record in $native.files) {
    $file = [IO.Path]::GetFileName($record.file)
    $source = Join-Path (Join-Path $sourceRoot 'input') $file
    $output = Join-Path (Join-Path $sourceRoot 'officeimo') $file
    $resaved = Join-Path (Join-Path $sourceRoot 'access') ('access-' + $file)

    $hasAttachment = $record.profile -eq 'Ace12'
    Assert-AccessInventory -Json (Invoke-AccessCli @('inspect', $source)) -Profile $record.profile -Hash $record.inputSha256 -HasAttachment $hasAttachment
    $inspection = Invoke-AccessCli @('inspect', $output)
    Assert-AccessInventory -Json $inspection -Profile $record.profile -Hash $record.writerOutputSha256 -HasAttachment $hasAttachment
    if ($inspection -cne (Invoke-AccessCli @('inspect', $output))) {
        throw 'Repeated CLI inspections of the same snapshot emitted different JSON.'
    }

    $edited = Invoke-AccessCli @('compare', $source, $output, '--table', 'A06Contacts') | ConvertFrom-Json
    Assert-AccessComparison -Report $edited -Profile $record.profile -BeforeHash $record.inputSha256 -AfterHash $record.writerOutputSha256 -Changes @('10:modified', '20:modified')
    if (@($edited.objectChanges).Count -ne 0 -or @($edited.addedReferences).Count -ne 0 -or @($edited.removedReferences).Count -ne 0) {
        throw 'The Access CLI reported a structural or dependency change for an unindexed scalar edit.'
    }

    $afterAccess = Invoke-AccessCli @('compare', $output, $resaved, '--table', 'A06Contacts') | ConvertFrom-Json
    Assert-AccessComparison -Report $afterAccess -Profile $record.profile -BeforeHash $record.writerOutputSha256 -AfterHash $record.accessResavedSha256 -Changes @('40:added')

    if ((Get-Sha256 $source) -cne $record.inputSha256 -or (Get-Sha256 $output) -cne $record.writerOutputSha256 -or (Get-Sha256 $resaved) -cne $record.accessResavedSha256) {
        throw 'The Access CLI changed a native verification artifact.'
    }

    [pscustomobject]@{
        profile = $record.profile
        inputSha256 = $record.inputSha256
        writerOutputSha256 = $record.writerOutputSha256
        accessResavedSha256 = $record.accessResavedSha256
        editChanges = @($edited.rowChanges)
        accessResaveChanges = @($afterAccess.rowChanges)
        deterministicInventory = $true
    }
}
if (@($results).Count -eq 0) { throw 'The native receipt contains no files to qualify.' }

$ace12 = $native.files | Where-Object profile -eq 'Ace12'
if (-not $ace12) { throw 'The native receipt must include ACE 12 for the representative table and attachment exports.' }
$representative = Join-Path (Join-Path $sourceRoot 'officeimo') ([IO.Path]::GetFileName($ace12.file))
$csvPath = Join-Path $root 'contacts.csv'
$xlsxPath = Join-Path $root 'contacts.xlsx'
$csvReport = Invoke-AccessCli @('export-table', $representative, '--table', 'A06Contacts', '--output', $csvPath) | ConvertFrom-Json
$xlsxReport = Invoke-AccessCli @('export-table', $representative, '--table', 'A06Contacts', '--output', $xlsxPath) | ConvertFrom-Json
foreach ($export in @($csvReport, $xlsxReport)) {
    if ($export.schemaVersion -ne 1 -or $export.sourceSha256 -cne $ace12.writerOutputSha256 -or $export.rowsWritten -ne 4 -or $export.table -cne 'A06Contacts') {
        throw 'The Access table export report differs from the native row observations.'
    }
}

$csv = @(Import-Csv -LiteralPath $csvPath)
$updatedCsv = $csv | Where-Object Id -eq '10'
$clearedCsv = $csv | Where-Object Id -eq '20'
if ($csv.Count -ne 4 -or $updatedCsv.Label -cne 'OfficeIMO updated' -or $updatedCsv.Amount -cne '2147483647' -or
    $updatedCsv.Token -ine '01234567-89ab-cdef-0123-456789abcdef' -or $clearedCsv.Label -cne '' -or $clearedCsv.Amount -cne '') {
    throw 'The Access CSV export did not preserve the edited and cleared values.'
}
Assert-AccessWorkbook -Path $xlsxPath

$attachments = Join-Path $root 'attachments'
$attachment = Invoke-AccessCli @('export-attachments', $representative, '--table', 'A06Assets', '--column', 'Documents', '--output', $attachments) | ConvertFrom-Json
$expectedAttachment = Join-Path $sourceRoot 'oracle-note.txt'
if ($attachment.schemaVersion -ne 1 -or $attachment.table -cne 'A06Assets' -or $attachment.column -cne 'Documents' -or
    @($attachment.files).Count -ne 1 -or $attachment.files[0].originalName -cne 'oracle-note.txt' -or
    $attachment.files[0].fileName -cne 'attachment-00000001.bin' -or $attachment.totalBytes -ne (Get-Item -LiteralPath $expectedAttachment).Length -or
    $attachment.files[0].sha256 -cne (Get-Sha256 $expectedAttachment) -or
    (Get-Sha256 (Join-Path $attachments 'attachment-00000001.bin')) -cne (Get-Sha256 $expectedAttachment)) {
    throw 'The Access CLI attachment export did not match the independent producer bytes and metadata.'
}
if ((Get-Sha256 $representative) -cne $ace12.writerOutputSha256) {
    throw 'The Access CLI exports changed the representative input.'
}

if ((Get-Sha256 $tool) -cne $toolHash -or (Get-Sha256 $accessAssembly) -cne $accessAssemblyHash) {
    throw 'The CLI or Access assembly changed during verification.'
}

[ordered]@{
    schemaVersion = 1
    toolAssemblySha256 = $toolHash
    accessAssemblySha256 = $accessAssemblyHash
    nativeReceiptSha256 = Get-Sha256 $nativeEvidence
    profiles = @($results)
    csvSha256 = Get-Sha256 $csvPath
    xlsxSha256 = Get-Sha256 $xlsxPath
    attachment = $attachment
} | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $root 'access-cli-workflow.json') -Encoding utf8
$results | Select-Object profile, deterministicInventory
