param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
if ($env:OS -ne 'Windows_NT') { throw 'Image fixture creation requires Windows and DAO.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh output directory.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'

Add-Type -AssemblyName System.Drawing
function New-LogoPng([string] $Path, [int] $Size, [switch] $Pattern) {
    $image = [Drawing.Bitmap]::new($Size, $Size)
    try {
        $random = [Random]::new(17)
        for ($y = 0; $y -lt $Size; $y++) {
            for ($x = 0; $x -lt $Size; $x++) {
                $color = if ($Pattern) { [Drawing.Color]::FromArgb($random.Next(256), $random.Next(256), $random.Next(256)) }
                    elseif ($x -lt $y) { [Drawing.Color]::Navy } else { [Drawing.Color]::Orange }
                $image.SetPixel($x, $y, $color)
            }
        }
        $image.Save($Path, [Drawing.Imaging.ImageFormat]::Png)
    } finally { $image.Dispose() }
}

function Test-Resources($Engine, $Path, $Image, [switch] $Created, [string] $ExtraImage, [switch] $WithoutTheme, [switch] $ResetIds) {
    $db = Open-AccessFixture $Engine $Path
    try {
        $rows = $db.OpenRecordset('SELECT * FROM MSysResources ORDER BY Id', 4)
        try {
            $expectedRows = @(
                if (!$WithoutTheme) {
                    @{ Id = 1; Name = 'Office Theme'; Extension = 'thmx'; File = 'Office Theme.thmx'
                       Hash = '12A14B1DC49E88E66526FD7CD0BFEFB7A0E6D7325DBCC7D2A2C01CE390980D18' }
                }
                @{ Id = 2 - [int]$ResetIds.IsPresent; Name = 'SalesLogo'; Extension = 'png'
                   File = if ($Created) { 'SalesLogo.png' } else { 'Logo.png' }
                   Hash = (Get-FileHash -LiteralPath $Image).Hash }
                if ($ExtraImage) {
                    @{ Id = 3 - [int]$ResetIds.IsPresent; Name = 'SecondImage'; Extension = 'png'; File = 'Logo.png'
                       Hash = (Get-FileHash -LiteralPath $ExtraImage).Hash }
                }
            )
            foreach ($entry in $expectedRows) {
                $id = $entry.Id
                $name = $entry.Name
                $extension = $entry.Extension
                $type = if ($extension -eq 'png') { 'img' } else { 'thmx' }
                $filename = $entry.File
                if ($rows.EOF -or $rows.Fields.Item('Id').Value -ne $id -or $rows.Fields.Item('Name').Value -cne $name -or
                    $rows.Fields.Item('Type').Value -cne $type -or $rows.Fields.Item('Extension').Value -cne $extension) {
                    throw "Unexpected resource metadata for $id."
                }
                $files = $rows.Fields.Item('Data').Value
                try {
                    if ($files.EOF -or $files.Fields.Item('FileName').Value -cne $filename -or
                        $files.Fields.Item('FileType').Value -cne $extension) { throw "Unexpected attachment for $name." }
                    $field = $files.Fields.Item('FileData')
                    $length = [int]$field.FieldSize()
                    if ($length -le 22 -or $length -gt 1MB) { throw "Unexpected attachment length for $name." }
                    $data = [byte[]]$field.GetChunk(0, $length)
                    $offset = [BitConverter]::ToInt32($data, 0)
                    if ($offset -ne 14 + 2 * $extension.Length -or
                        [Text.Encoding]::Unicode.GetString($data, 12, $offset - 14) -cne $extension) { throw 'Unexpected attachment header.' }
                    $sha = [Security.Cryptography.SHA256]::Create()
                    try { $hash = [BitConverter]::ToString($sha.ComputeHash($data, $offset, $length - $offset)).Replace('-', '') }
                    finally { $sha.Dispose() }
                    if ($hash -cne $entry.Hash) { throw "Changed $name payload." }
                    $files.MoveNext()
                    if (!$files.EOF) { throw "Extra attachment for $name." }
                    [pscustomobject]@{ File = [IO.Path]::GetFileName($Path); Name = $name; Bytes = $length - $offset; Sha256 = $hash }
                } finally { $files.Close() }
                $rows.MoveNext()
            }
            if (!$rows.EOF) { throw 'Extra resource.' }
        } finally { $rows.Close() }
    } finally { $db.Close() }
}

function Add-DaoImage($Engine, $Path, $Name, $Logo) {
    $db = Open-AccessFixture $Engine $Path -Writable -Exclusive
    try {
        $rows = $db.OpenRecordset('MSysResources', 2)
        try {
            $rows.AddNew()
            $rows.Fields.Item('Name').Value = $Name
            $rows.Fields.Item('Type').Value = 'img'
            $rows.Fields.Item('Extension').Value = 'png'
            $files = $rows.Fields.Item('Data').Value
            try {
                $files.AddNew()
                $files.Fields.Item('FileData').LoadFromFile($Logo)
                $files.Update()
            } finally { $files.Close() }
            $rows.Update()
        } finally { $rows.Close() }
    } finally { $db.Close() }
}

$source = Join-Path $root 'shared-image.accdb'
$target = Join-Path $root 'edited.accdb'
$logo = Join-Path $root 'Logo.png'
$pattern = Join-Path $root 'Pattern.png'
New-LogoPng $logo 32
New-LogoPng $pattern 64 -Pattern
Copy-Item -LiteralPath (Join-Path $PSScriptRoot '../OfficeIMO.Access.Tests/Fixtures/Designer/designer-ace12.accdb') -Destination $source
$engine = New-Object -ComObject DAO.DBEngine.120
try {
    $native = Join-Path $root 'native.accdb'
    dotnet $probe --new-shared-png $pattern $native
    if ($LASTEXITCODE) { throw 'New resource catalog creation failed.' }
    $results = @(Test-Resources $engine $native $pattern -Created -WithoutTheme -ResetIds)
    $expanded = Join-Path $root 'expanded.accdb'
    Copy-Item -LiteralPath $native -Destination $expanded
    Add-DaoImage $engine $expanded 'SecondImage' $logo
    $results += Test-Resources $engine $expanded $pattern -Created -WithoutTheme -ResetIds -ExtraImage $logo
    $rewritten = Join-Path $root 'rewritten.accdb'
    $engine.CompactDatabase($expanded, $rewritten)
    $results += Test-Resources $engine $rewritten $pattern -Created -WithoutTheme -ResetIds -ExtraImage $logo

    $created = Join-Path $root 'created.accdb'
    $extended = Join-Path $root 'extended.accdb'
    dotnet $probe --add-shared-png $source $pattern $created
    if ($LASTEXITCODE) { throw 'Shared image creation failed.' }
    $results += Test-Resources $engine $created $pattern -Created
    Copy-Item -LiteralPath $created -Destination $extended
    Add-DaoImage $engine $extended 'SecondImage' $logo
    $results += Test-Resources $engine $extended $pattern -Created -ExtraImage $logo

    # Remove the only entry from a fresh synthetic copy, retaining the catalog and its counters.
    $empty = Join-Path $root 'empty.accdb'
    $first = Join-Path $root 'first.accdb'
    Copy-Item -LiteralPath $source -Destination $empty
    $db = Open-AccessFixture $engine $empty -Writable -Exclusive
    try {
        $rows = $db.OpenRecordset('MSysResources', 2)
        try {
            if ($rows.EOF -or $rows.Fields.Item('Name').Value -cne 'Office Theme') { throw 'Expected the synthetic theme.' }
            $rows.Delete()
        } finally { $rows.Close() }
    } finally { $db.Close() }
    dotnet $probe --add-shared-png $empty $pattern $first
    if ($LASTEXITCODE) { throw 'First image creation failed.' }
    $results += Test-Resources $engine $first $pattern -Created -WithoutTheme
    $continued = Join-Path $root 'continued.accdb'
    Copy-Item -LiteralPath $first -Destination $continued
    Add-DaoImage $engine $continued 'SecondImage' $logo
    $results += Test-Resources $engine $continued $pattern -Created -WithoutTheme -ExtraImage $logo

    $compact = Join-Path $root 'compact.accdb'
    $reset = Join-Path $root 'reset.accdb'
    $engine.CompactDatabase($empty, $compact)
    dotnet $probe --add-shared-png $compact $pattern $reset
    if ($LASTEXITCODE) { throw 'Image creation after compaction failed.' }
    $results += Test-Resources $engine $reset $pattern -Created -WithoutTheme -ResetIds
    $appended = Join-Path $root 'appended.accdb'
    Copy-Item -LiteralPath $reset -Destination $appended
    Add-DaoImage $engine $appended 'SecondImage' $logo
    $results += Test-Resources $engine $appended $pattern -Created -WithoutTheme -ResetIds -ExtraImage $logo
    $replaced = Join-Path $root 'replaced.accdb'
    $replacement = Join-Path $root 'Replacement.png'
    New-LogoPng $replacement 48 -Pattern
    dotnet $probe --replace-shared-png $appended $replacement $replaced
    if ($LASTEXITCODE) { throw 'Image replacement after compaction failed.' }
    $results += Test-Resources $engine $replaced $replacement -Created -WithoutTheme -ResetIds -ExtraImage $logo

    Add-DaoImage $engine $source 'SalesLogo' $logo
    $before = (Get-FileHash -LiteralPath $source).Hash
    $results += Test-Resources $engine $source $logo
    dotnet $probe --replace-shared-png $source $pattern $target
    if ($LASTEXITCODE) { throw 'Shared image replacement failed.' }
    $results += Test-Resources $engine $target $pattern
    if ((Get-FileHash -LiteralPath $source).Hash -ne $before) { throw 'The source changed.' }
    $results | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'images.json') -Encoding UTF8
    $results
} finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) }
