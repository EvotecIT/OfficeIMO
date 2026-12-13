#Requires -Version 7.4
param(
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
if (!$IsWindows) { throw 'The independent GDI+ check requires Windows.' }
$root = Join-Path $env:ProgramFiles 'Microsoft Office/root/Office16/ACCWIZ'
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$bin = Join-Path $build 'bin/OfficeIMO.Access.Verification/release'
foreach ($name in 'OfficeIMO.Core', 'OfficeIMO.Access') {
    $assembly = [Reflection.Assembly]::LoadFrom((Join-Path $bin "$name.dll"))
    if ($assembly.Location -ne (Join-Path $bin "$name.dll")) { throw 'Use a fresh PowerShell process.' }
}

Add-Type -AssemblyName System.Drawing
Add-Type -TypeDefinition @'
public static class CompareAccessPixels {
    public static bool Match(byte[] rgba, byte[] bgra) {
        if (rgba.Length != bgra.Length) return false;
        for (int i=0;i<rgba.Length;i+=4)
            if(rgba[i]!=bgra[i+2] || rgba[i+1]!=bgra[i+1] || rgba[i+2]!=bgra[i] || rgba[i+3]!=bgra[i+3]) return false;
        return true;
    }
}
'@

function Get-ImageNode($Node) {
    if (!$Node) { return }
    if ($Node.NativeKind -eq 103 -and $Node.Name) { $Node }
    foreach ($child in $Node.Children) { Get-ImageNode $child }
}

function Test-BitmapPixels($Node, [byte[]] $Bytes) {
    $depth = [BitConverter]::ToUInt16($Bytes, 14)
    $image = $null
    if (!$Node.TryDecodeEmbeddedImage([ref]$image, [Threading.CancellationToken]::None)) {
        throw "Cannot decode $depth-bit image $($Node.Name)."
    }
    # GDI+ requires a BMP file header in front of the native BITMAPINFOHEADER.
    $bmp = [byte[]]::new(14 + $Bytes.Length)
    $bmp[0] = 66
    $bmp[1] = 77
    [BitConverter]::GetBytes($bmp.Length).CopyTo($bmp, 2)
    $offset = if ($depth -eq 24) { 54 } else { 54 + 4 * (1 -shl $depth) }
    [BitConverter]::GetBytes([int]$offset).CopyTo($bmp, 10)
    $Bytes.CopyTo($bmp, 14)
    $stream = [IO.MemoryStream]::new($bmp)
    try {
        $bitmap = [Drawing.Bitmap]::new($stream)
        try {
            if ($bitmap.Width -ne $image.Width -or $bitmap.Height -ne $image.Height) { throw 'Changed image dimensions.' }
            $rect = [Drawing.Rectangle]::new(0, 0, $bitmap.Width, $bitmap.Height)
            $data = $bitmap.LockBits($rect, [Drawing.Imaging.ImageLockMode]::ReadOnly, [Drawing.Imaging.PixelFormat]::Format32bppArgb)
            try {
                if ($data.Stride -ne 4 * $bitmap.Width) { throw 'Unexpected GDI+ row stride.' }
                $raw = [byte[]]::new($data.Stride * $bitmap.Height)
                [Runtime.InteropServices.Marshal]::Copy($data.Scan0, $raw, 0, $raw.Length)
                if (![CompareAccessPixels]::Match($image.GetPixels(), $raw)) { throw "Pixel mismatch in $($Node.Name)." }
                $bitmap.Width * $bitmap.Height
            } finally { $bitmap.UnlockBits($data) }
        } finally { $bitmap.Dispose() }
    } finally { $stream.Dispose() }
}

# Read only installed Office wizard containers. Never open them with Access or execute their code.
$controls = @{ 4 = 0; 8 = 0; 24 = 0 }
$pixels = 0
foreach ($name in 'ACWZLIB.ACCDE', 'ACWZMAIN.ACCDE', 'ACWZTOOL.ACCDE') {
    $path = Join-Path $root $name
    $stream = [IO.File]::OpenRead($path)
    try {
        $options = [OfficeIMO.Access.AccessLoadOptions]@{ MaxMetadataBytes = 32MB }
        $doc = [OfficeIMO.Access.AccessDocument]::Load($stream, $options)
        try {
            foreach ($designer in @($doc.Forms) + @($doc.Reports)) {
                foreach ($node in Get-ImageNode $designer.Definition) {
                    $pictures = @($node.Properties | Where-Object NativeCode -eq 188)
                    if ($pictures.Count -ne 1) { continue }
                    $bytes = $pictures[0].Payload.GetBytes()
                    if ($bytes.Length -lt 40 -or [BitConverter]::ToInt32($bytes, 0) -ne 40 -or
                        [BitConverter]::ToUInt16($bytes, 14) -notin 4,8,24) { continue }
                    $pixels += Test-BitmapPixels $node $bytes
                    $controls[[int][BitConverter]::ToUInt16($bytes, 14)]++
                }
            }
        } finally { $doc.Dispose() }
    } finally { $stream.Dispose() }
}
if ($controls.Values -contains 0) { throw 'Expected 4-bit, 8-bit and 24-bit controls.' }
[pscustomobject]@{ Indexed4 = $controls[4]; Indexed8 = $controls[8]; Bgr24 = $controls[24]; Pixels = $pixels }
