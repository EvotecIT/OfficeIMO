<#
.SYNOPSIS
    Renders the result pictures shown beside the C# samples in the website documentation.

.DESCRIPTION
    A sample whose result is visual carries a marker on the line before its fence:

        <!-- docs-picture: word-tables employees.docx -->

    This script runs each marked sample unchanged, renders the named file with PSWriteOffice
    (the way the showcase pictures are made), trims the empty paper around the content and
    writes Website/static/images/docs/<id>.webp. It then fills in the picture's size on the
    page and records a hash of the code in Website/data/docs_pictures.json.

    -Check compares those hashes without building anything, so a sample that changed without
    a new picture fails.

.PARAMETER Check
    Only verify that every picture belongs to the code on its page.

.PARAMETER SkipRun
    Render the files left by the previous Test-DocsCodeExamples.ps1 run in WorkRoot.

.PARAMETER WorkRoot
    Build and output folder, shared with Test-DocsCodeExamples.ps1.

.EXAMPLE
    ./Build/Update-DocsPictures.ps1
#>
[CmdletBinding()]
param(
    [switch] $Check,
    [switch] $SkipRun,
    [string] $WorkRoot = (Join-Path ([System.IO.Path]::GetTempPath()) 'officeimo-docs-examples')
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
$docsRoot = Join-Path $repoRoot 'Website/content/docs'
$pictureRoot = Join-Path $repoRoot 'Website/static/images/docs'
$recordPath = Join-Path $repoRoot 'Website/data/docs_pictures.json'
$utf8 = [System.Text.UTF8Encoding]::new($false)

function Get-CodeHash([string] $Code) {
    [Convert]::ToHexString([System.Security.Cryptography.SHA256]::HashData([System.Text.Encoding]::UTF8.GetBytes($Code))).ToLowerInvariant()
}

$samples = foreach ($file in Get-ChildItem -LiteralPath $docsRoot -Recurse -Filter '*.md' -File | Sort-Object FullName) {
    $text = [System.IO.File]::ReadAllText($file.FullName).Replace("`r`n", "`n")
    $found = [regex]::Matches($text, '(?ms)^<!--\s*docs-picture:\s*(?<id>[a-z0-9-]+)\s+(?<file>[\w.-]+)\s*-->\n+```csharp\n(?<code>.*?)^```')
    # The sample runner accepts more fence styles, so a marker this script cannot read must not pass unnoticed.
    if ($found.Count -ne [regex]::Matches($text, '<!--\s*docs-picture:').Count) {
        throw "$($file.FullName): put each docs-picture marker directly before a ```````csharp fence."
    }
    foreach ($match in $found) {
        [pscustomobject]@{
            Id = $match.Groups['id'].Value
            File = $match.Groups['file'].Value
            Page = $file.FullName
            Hash = Get-CodeHash $match.Groups['code'].Value
        }
    }
}
$duplicates = @($samples | Group-Object Id | Where-Object Count -gt 1)
if ($duplicates) { throw "Picture ids must be unique: $($duplicates.Name -join ', ')" }

if ($Check) {
    $records = Get-Content -LiteralPath $recordPath -Raw | ConvertFrom-Json -AsHashtable
    $problems = foreach ($sample in $samples) {
        $record = $records[$sample.Id]
        $page = [System.IO.File]::ReadAllText($sample.Page)
        if (-not $record -or $record.code -cne $sample.Hash) { "$($sample.Id): the code changed after the picture was made" }
        elseif (-not (Test-Path -LiteralPath (Join-Path $pictureRoot "$($sample.Id).webp"))) { "$($sample.Id): the picture is missing" }
        elseif ($page -cnotmatch ('src="/images/docs/' + [regex]::Escape($sample.Id) + '\.webp"[^>]*width="' + $record.width + '" height="' + $record.height + '"')) { "$($sample.Id): the page does not show the picture at its size" }
    }
    $problems = @($problems) + @($records.Keys | Where-Object { $_ -cnotin $samples.Id } | ForEach-Object { "${_}: no sample writes this picture" }) |
        Where-Object { $_ }
    if ($problems) { throw "Documentation pictures are out of date. Run Build/Update-DocsPictures.ps1.`n$($problems -join "`n")" }
    Write-Host "Documentation pictures match their samples: $(@($samples).Count)."
    return
}

if (-not $SkipRun) { & (Join-Path $PSScriptRoot 'Test-DocsCodeExamples.ps1') -WorkRoot $WorkRoot }
# The module in this checkout renders the pictures, and it loads its own build output.
dotnet build (Join-Path $repoRoot 'PowerShell/PSWriteOffice/Sources/PSWriteOffice/PSWriteOffice.csproj') -c Debug -f net10.0 --nologo -v quiet
if ($LASTEXITCODE -ne 0) { throw "The PSWriteOffice build failed with exit code $LASTEXITCODE." }
$env:PSWRITEOFFICE_DEVELOPMENT_CONFIGURATION = 'Debug'
Import-Module (Join-Path $repoRoot 'PowerShell/PSWriteOffice/PSWriteOffice.psd1') -Force
New-Item -ItemType Directory -Path $pictureRoot -Force | Out-Null

Add-Type -TypeDefinition @'
public static class DocsPictureContent {
    /// <summary>Left, top, right and bottom of everything that is not paper white.</summary>
    public static int[] Bounds(byte[] rgba, int width, int height) {
        int left = width, top = height, right = -1, bottom = -1;
        for (int y = 0; y < height; y++) {
            for (int x = 0; x < width; x++) {
                int i = 4 * (y * width + x);
                if (rgba[i] > 250 && rgba[i + 1] > 250 && rgba[i + 2] > 250) continue;
                if (x < left) left = x;
                if (x > right) right = x;
                if (y < top) top = y;
                bottom = y;
            }
        }
        return new[] { left, top, right, bottom };
    }
}
'@

# Cuts the paper around the content down to an even margin, so a short sample fills its picture.
function Export-TrimmedPicture([string] $Source, [string] $Destination, [int] $Margin) {
    $image = $null
    if (-not [OfficeIMO.Drawing.OfficeRasterImageDecoder]::TryDecode([System.IO.File]::ReadAllBytes($Source), [ref] $image)) { throw "Could not read $Source." }
    $left, $top, $right, $bottom = [DocsPictureContent]::Bounds($image.GetPixels(), $image.Width, $image.Height)
    if ($right -lt 0) { throw "$Source is empty." }
    $x = [Math]::Max(0, $left - $Margin)
    $y = [Math]::Max(0, $top - $Margin)
    $width = [Math]::Min($image.Width, $right + 1 + $Margin) - $x
    $height = [Math]::Min($image.Height, $bottom + 1 + $Margin) - $y
    $cropped = [OfficeIMO.Drawing.OfficeRasterTransforms]::Crop($image, $x, $y, $width, $height)
    [System.IO.File]::WriteAllBytes($Destination, [OfficeIMO.Drawing.OfficeRasterImageEncoder]::Encode($cropped, 'Webp'))
    @{ Width = $width; Height = $height }
}

$records = [ordered]@{}
foreach ($sample in $samples | Sort-Object Id) {
    $folder = Join-Path $WorkRoot "pictures/$($sample.Id)"
    $document = Join-Path $folder $sample.File
    $extension = [System.IO.Path]::GetExtension($document)
    # The runner leaves the hash of the code it ran, so -SkipRun cannot pair an old document with new code.
    $ranPath = Join-Path $folder 'sample.sha256'
    if (-not (Test-Path -LiteralPath $ranPath) -or [System.IO.File]::ReadAllText($ranPath) -cne $sample.Hash) {
        throw "$($sample.Id): the sample changed since it ran. Run Build/Update-DocsPictures.ps1 without -SkipRun."
    }
    $pages = $document
    if ($extension -in '.md', '.html', '.odt', '.ods', '.odp', '.rtf') {
        $pages = Join-Path $folder 'picture.pdf'
        $options = @{}
        if ($extension -eq '.md') { $options.Options = New-OfficeMarkdownPdfOptions -Theme Modern }
        $null = Convert-OfficeDocument -Path $document -OutputPath $pages @options
    }
    $rendered = Join-Path $folder 'picture.png'
    if ($extension -eq '.png') { $rendered = $document }
    else {
        $picture = @{ Path = $pages; OutputPath = $rendered; Scale = 1.5 }
        switch ([System.IO.Path]::GetExtension($pages)) {
            '.xlsx' { $picture.Sheet = 1; $picture.Options = New-OfficeExcelImageOptions -ShowGridlines:$false }
            '.vsdx' { $picture.Scale = 1 }
            '.pptx' { $picture.Page = 1; $picture.Scale = 1 }
            default { $picture.Page = 1 }
        }
        $null = Export-OfficeDocumentImage @picture
    }

    $destination = Join-Path $pictureRoot "$($sample.Id).webp"
    # A slide is its whole surface. Everything else loses the empty paper around the content.
    $margin = if ($extension -in '.pptx', '.odp') { 100000 } else { 36 }
    $size = Export-TrimmedPicture $rendered $destination $margin
    $records[$sample.Id] = [ordered]@{ code = $sample.Hash; width = $size.Width; height = $size.Height }

    $page = [System.IO.File]::ReadAllText($sample.Page)
    $pattern = '(<img src="/images/docs/' + [regex]::Escape($sample.Id) + '\.webp"[^>]*?) width="\d+" height="\d+"'
    if ($page -cnotmatch $pattern) { throw "$($sample.Page) does not show /images/docs/$($sample.Id).webp." }
    $updated = [regex]::Replace($page, $pattern, "`$1 width=`"$($size.Width)`" height=`"$($size.Height)`"")
    if ($updated -cne $page) { [System.IO.File]::WriteAllText($sample.Page, $updated, $utf8) }
    Write-Host "$($sample.Id): $($size.Width)x$($size.Height), $([math]::Round((Get-Item -LiteralPath $destination).Length / 1KB)) KB"
}

Get-ChildItem -LiteralPath $pictureRoot -Filter '*.webp' | Where-Object BaseName -CNotIn $samples.Id | Remove-Item
[System.IO.File]::WriteAllText($recordPath, ($records | ConvertTo-Json -Depth 4).Replace("`r`n", "`n") + "`n", $utf8)
