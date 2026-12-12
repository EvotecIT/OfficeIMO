param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
if ($env:OS -ne 'Windows_NT') { throw 'Independent expression verification requires Windows Access.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh output directory.' }
[void][IO.Directory]::CreateDirectory($root)
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
$values = Join-Path $root 'managed.json'
dotnet $probe --expression-values $values
if ($LASTEXITCODE) { throw 'Explicit expression evaluation failed.' }

# No database is opened. Never pass a document, caller input or managed expression source to Eval.
$constants = @(
    'IIf(IsNull(Null),"empty","value")', 'IIf(Null,"yes","no")',
    'Len(Trim("  Stock  "))', 'Null & "x"', 'Null & Null', 'True & "!"',
    'Null + 5', 'Len(Null)', '1 + 2 * 3', 'Year(#12/23/2024#)',
    'Format(#12/23/2024#,"yyyy-mm-dd")', 'Format(125,"0.00")',
    'IIf(125>120,Trim("  Stock  "),"none")'
)
$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 3
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Access automation security unavailable.' }
    $native = New-Object 'object[]' $constants.Length
    for ($i = 0; $i -lt $constants.Length; $i++) {
        $value = $app.Eval($constants[$i])
        if ($value -isnot [DBNull]) { $native[$i] = $value }
    }
    $observed = ConvertTo-Json -InputObject $native -Compress
    $expected = Get-Content -LiteralPath $values -Raw | ConvertFrom-Json
    if ($observed -cne (ConvertTo-Json -InputObject $expected -Compress)) {
        throw "Access values differ from managed results. Access returned $observed"
    }
    [ordered]@{
        accessVersion = $app.Version
        macroAutomationSecurity = $app.AutomationSecurity
        culture = [Globalization.CultureInfo]::CurrentCulture.Name
        values = $native
    } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $root 'access.json') -Encoding utf8
} finally {
    $app.Quit(2)
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) | Out-Null
}
