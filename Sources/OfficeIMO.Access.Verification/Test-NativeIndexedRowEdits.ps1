param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory,
    [ValidateSet('Ace12', 'Ace14', 'Ace16', 'Ace17')]
    [string[]] $Profiles = @('Ace12', 'Ace14', 'Ace16', 'Ace17')
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
if ($env:OS -ne 'Windows_NT') {
    throw 'Independent indexed row-edit qualification requires Windows DAO and Microsoft Access.'
}

. (Join-Path $PSScriptRoot 'NativeRowEditOracle.Common.ps1')
. (Join-Path $PSScriptRoot 'NativeIndexedEditCorpus.ps1')
. (Join-Path $PSScriptRoot 'NativeIndexedEditOracle.ps1')

function Get-NativeHeader([string] $Path) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    '{0}/{1}' -f $bytes[20], $bytes[21]
}

$root = [IO.Path]::GetFullPath($OutputDirectory)
if ($root -notmatch '^[A-Za-z]:[\\/]') { throw 'Use a local drive for the indexed DAO fixtures.' }
if (Test-Path -LiteralPath $root) {
    throw 'Use a fresh output directory. This script only opens owned copies of synthetic fixtures.'
}
$fixtures = Join-Path $PSScriptRoot '../OfficeIMO.Access.Tests/Fixtures/Application'
$manifest = Get-Content -LiteralPath (Join-Path $fixtures 'manifest.json') -Raw | ConvertFrom-Json
$inputs = Join-Path $root 'input'
$outputs = Join-Path $root 'officeimo'
$observations = Join-Path $root 'access'
foreach ($directory in @($inputs, $outputs, $observations)) {
    [IO.Directory]::CreateDirectory($directory) | Out-Null
}
$attachmentPath = Join-Path $root 'oracle-note.txt'
[IO.File]::WriteAllText($attachmentPath, 'Original synthetic Access attachment.')

$expectedHeader = @{ Ace12 = 2; Ace14 = 3; Ace16 = 5; Ace17 = 6 }
$originalRows = @(
    [ordered]@{ Id=10; StableName='Alpha'; GroupNo=1; SortValue=7; Label=$null; Amount=$null; Tiny=1; Small=-7; Balance=0.1d; Occurred=$null; Flag=$false; Token=$null; SingleValue=$null; DoubleValue=$null },
    [ordered]@{ Id=20; StableName='Beta'; GroupNo=1; SortValue=7; Label='To clear'; Amount=9; Tiny=2; Small=7; Balance=0.2d; Occurred=$null; Flag=$true; Token=$null; SingleValue=$null; DoubleValue=$null },
    [ordered]@{ Id=30; StableName='Gamma'; GroupNo=-3; SortValue=99; Label='Untouched'; Amount=30; Tiny=3; Small=8; Balance=2.3d; Occurred=$null; Flag=$false; Token=$null; SingleValue=$null; DoubleValue=$null },
    [ordered]@{ Id=35; StableName='Zeta'; GroupNo=1; SortValue=4; Label='Order witness'; Amount=35; Tiny=4; Small=9; Balance=3.4d; Occurred=$null; Flag=$false; Token=$null; SingleValue=$null; DoubleValue=$null }
)
$editedRows = @(
    [ordered]@{ Id=10; StableName='Alpha'; GroupNo=1; SortValue=7; Label='OfficeIMO updated'; Amount=2147483647; Tiny=255; Small=-32768; Balance=-123.4567d; Occurred='2024-02-29T12:34:56.123'; Flag=$true; Token='01234567-89ab-cdef-0123-456789abcdef'; SingleValue=-0.125; DoubleValue=1.234567890123 },
    [ordered]@{ Id=20; StableName='Beta'; GroupNo=1; SortValue=7; Label=$null; Amount=$null; Tiny=2; Small=7; Balance=0.2d; Occurred=$null; Flag=$false; Token=$null; SingleValue=$null; DoubleValue=$null },
    $originalRows[2],
    $originalRows[3]
)
$appendedRow = [ordered]@{ Id=40; StableName='Delta'; GroupNo=1; SortValue=7; Label='Added by Access'; Amount=40; Tiny=5; Small=6; Balance=4.5d; Occurred=$null; Flag=$true; Token=$null; SingleValue=$null; DoubleValue=$null }
$resavedRows = $editedRows + $appendedRow
$originalIndexOrder = @('1/4', '1/7', '1/7', '-3/99')
$resavedIndexOrder = @('1/4', '1/7', '1/7', '1/7', '-3/99')

$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
$project = Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj'
dotnet build $project -c Release --artifacts-path $build
if ($LASTEXITCODE -ne 0) {
    throw 'Building the indexed row-edit consumer failed.'
}
$probeAssembly = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
$writerAssembly = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.dll'

$engine = $null
$application = $null
try {
    $engine = New-Object -ComObject DAO.DBEngine.120
    $application = New-Object -ComObject Access.Application
    $application.Visible = $false
    $application.AutomationSecurity = 3
    if ([int]$application.AutomationSecurity -ne 3) {
        throw 'Access did not accept ForceDisable.'
    }

    $results = foreach ($profile in ($Profiles | Select-Object -Unique)) {
        $fixtureName = 'objects-ace12.accdb'
        $file = $profile.ToLowerInvariant() + '.accdb'
        $fixture = Join-Path $fixtures $fixtureName
        $expectedHash = ($manifest.files | Where-Object path -eq $fixtureName).sha256
        if ((Get-Sha256 $fixture) -cne $expectedHash) {
            throw "Fixture $fixtureName differs from the checked-in application corpus manifest."
        }

        $source = Join-Path $inputs $file
        $output = Join-Path $outputs $file
        New-NativeIndexedEditInput -Engine $engine -Fixture $fixture -Destination $source -Profile $profile -AttachmentPath $attachmentPath
        $nativeHeader = Get-NativeHeader $source
        if ([int]($nativeHeader.Split('/')[0]) -ne $expectedHeader[$profile]) {
            throw "DAO produced header $nativeHeader instead of physical $profile."
        }

        $original = Get-NativeIndexedObservation -Engine $engine -Path $source -Profile $profile -Expected $originalRows -ExpectedCompositeOrder $originalIndexOrder
        $sourceHash = Get-Sha256 $source
        $written = dotnet $probeAssembly --edit-indexed-rows $source $output
        if ($LASTEXITCODE -ne 0) { throw "The public indexed row-edit API failed for $profile." }
        $managed = $written | ConvertFrom-Json
        $outputHash = Get-Sha256 $output
        if ($managed.profile -cne $profile -or $managed.inputSha256 -cne $sourceHash -or $managed.outputSha256 -cne $outputHash -or (Get-NativeHeader $output) -cne $nativeHeader) {
            throw "The writer changed the physical profile or returned inconsistent hashes for $profile."
        }
        $edited = Get-NativeIndexedObservation -Engine $engine -Path $output -Profile $profile -Expected $editedRows -ExpectedCompositeOrder $originalIndexOrder

        # Give Access its own copies so native reopen and save cannot change the measured input/output artifacts.
        $sourceCopy = Join-Path $observations ('input-' + $file)
        $officeimoCopy = Join-Path $observations ('officeimo-' + $file)
        $accessCopy = Join-Path $observations ('access-' + $file)
        Copy-Item -LiteralPath $source -Destination $sourceCopy
        Copy-Item -LiteralPath $output -Destination $officeimoCopy
        Copy-Item -LiteralPath $output -Destination $accessCopy
        $sourceExports = Get-ApplicationExports -Application $application -Path $sourceCopy -OutputPrefix $sourceCopy
        $officeimoExports = Get-ApplicationExports -Application $application -Path $officeimoCopy -OutputPrefix $officeimoCopy
        Add-NativeIndexedObservationRow -Application $application -Path $accessCopy
        $resavedExports = Get-ApplicationExports -Application $application -Path $accessCopy -OutputPrefix $accessCopy
        $resaved = Get-NativeIndexedObservation -Engine $engine -Path $accessCopy -Profile $profile -Expected $resavedRows -ExpectedCompositeOrder $resavedIndexOrder
        foreach ($name in $sourceExports.Keys) {
            if ($sourceExports[$name] -cne $officeimoExports[$name] -or $sourceExports[$name] -cne $resavedExports[$name]) {
                throw "Independent Access exports differ for $name in $profile."
            }
        }
        if ((Get-NativeHeader $accessCopy) -cne $nativeHeader -or (Get-Sha256 $source) -cne $sourceHash -or (Get-Sha256 $output) -cne $outputHash -or (Get-Sha256 $fixture) -cne $expectedHash) {
            throw "Independent verification changed the source, OfficeIMO output, or resaved profile for $profile."
        }

        [pscustomobject]@{
            file = $file
            profile = $profile
            header = $nativeHeader
            fixtureSha256 = $expectedHash
            inputSha256 = $sourceHash
            writerOutputSha256 = $outputHash
            accessResavedSha256 = Get-Sha256 $accessCopy
            input = $original
            writerOutput = $edited
            accessResaved = $resaved
            daoSeeks = @('PK_A06Contacts', 'UX_A06Name', 'IX_A06Composite')
            accessRejectedCaseEquivalentUniqueKey = $true
            identicalApplicationExportSha256 = $sourceExports
        }
    }

    $repository = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
    $revision = git -C $repository rev-parse HEAD
    if ($LASTEXITCODE -ne 0) { throw 'Could not identify the verification source revision.' }
    $sourceChanges = @(git -C $repository status --porcelain -- Sources/OfficeIMO.Access Sources/OfficeIMO.Access.Verification Sources/OfficeIMO.Core)
    if ($LASTEXITCODE -ne 0) { throw 'Could not identify local changes to the verification source.' }
    $appPath = (Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\MSACCESS.EXE' -ErrorAction SilentlyContinue).'(default)'
    $accessBuild = if ($appPath -and (Test-Path -LiteralPath $appPath)) {
        (Get-Item -LiteralPath $appPath).VersionInfo.FileVersion
    }
    $evidence = [ordered]@{
        schemaVersion = 1
        sourceCommit = $revision
        sourceDirty = $sourceChanges.Count -ne 0
        writerAssemblySha256 = Get-Sha256 $writerAssembly
        accessVersion = $application.Version
        accessBuild = $accessBuild
        daoVersion = $engine.Version
        daoProcessBitness = [IntPtr]::Size * 8
        macroAutomationSecurity = [int]$application.AutomationSecurity
        files = @($results)
    }
    $evidence | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath (Join-Path $root 'independent-indexed-row-edits.json') -Encoding utf8
    $results | Select-Object profile, header, writerOutputSha256, accessResavedSha256
} finally {
    if ($application) {
        $application.Quit(2)
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($application) | Out-Null
    }
    if ($engine) {
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) | Out-Null
    }
}
