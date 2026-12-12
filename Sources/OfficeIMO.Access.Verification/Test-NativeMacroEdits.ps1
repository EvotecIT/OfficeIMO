param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
if ($env:OS -ne 'Windows_NT') { throw 'Independent macro verification needs Windows Access and DAO.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic macro evidence.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 3
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Access did not disable active content.' }
    $results = foreach ($name in 'objects-jet4.mdb','objects-ace12.accdb','empty-application-jet4.mdb','empty-application-ace12.accdb') {
        $path = Join-Path $root $name
        $folder = if ($name.StartsWith('empty-')) { 'CodeBehind' } else { 'Application' }
        $fixture = Join-Path $PSScriptRoot "../OfficeIMO.Access.Tests/Fixtures/$folder/$name"
        dotnet $probe --edit-macro $fixture $path
        if ($LASTEXITCODE) { throw "Macro editing failed for $name." }
        $hash = (Get-FileHash -LiteralPath $path).Hash
        $app.OpenCurrentDatabase($path, $true)
        try {
            $added = Join-Path $root "$name-added.txt"
            $app.SaveAsText(4,'NewMacro',$added)
            if ((Get-Content -LiteralPath $added -Raw) -notmatch 'Action ="StopAllMacros"') { throw "New macro missing for $name." }
            $app.DoCmd.Rename('RenamedMacro',4,'NewMacro')
        } finally { $app.CloseCurrentDatabase() }
        $app.OpenCurrentDatabase($path, $true)
        try {
            $renamed = Join-Path $root "$name-renamed.txt"
            $app.SaveAsText(4,'RenamedMacro',$renamed)
            if ((Get-Content -LiteralPath $renamed -Raw) -notmatch 'Action ="StopAllMacros"') { throw "Renamed macro missing for $name." }
            $actions = @()
            if ($folder -eq 'Application') {
                $export = Join-Path $root "$name.txt"
                $app.SaveAsText(4,'FixtureMacro',$export)
                $definitions = Get-Content -LiteralPath $export -Raw
                $actions = [regex]::Matches($definitions, 'Action ="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
                if (($actions -join ',') -cne 'Beep,StopMacro') { throw "Unexpected actions for $name." }
            }
            [ordered]@{ name = $name; sha256 = $hash; renamedAction = "StopAllMacros"; editedActions = $actions }
        } finally { $app.CloseCurrentDatabase() }
    }
    [ordered]@{
        accessVersion = $app.Version
        macroAutomationSecurity = $app.AutomationSecurity
        writerSha256 = (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Access.dll')).Hash
        databases = $results
    } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $root 'macros.json') -Encoding utf8
} finally {
    if ($app) {
        $app.Quit(2)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
}
