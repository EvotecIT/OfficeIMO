param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory,
    [switch] $StorageOnly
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
if ($StorageOnly) {
    . (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
    . (Join-Path $PSScriptRoot 'Test-ScriptStorage.ps1')
    Test-ScriptStorage $root $probe
    Test-ScriptStorage $root $probe -OpaqueSibling
    Test-ScriptStorage $root $probe -OpaqueOnly
    return
}
function Test-NoticeExport([string] $File) {
    $text = Get-Content -LiteralPath $File -Raw
    $tokens = [regex]::Matches($text, '(Action|Argument) ="([^"]*)"') | ForEach-Object { $_.Groups[2].Value }
    if (($tokens -join ',') -cne 'Beep,MsgBox,Ready,0,64,Inventory,StopAllMacros') { throw "Changed message in $File." }
}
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
            Test-NoticeExport $added
            $app.LoadFromText(4,'ImportedNotice',$added)
            $browse = Join-Path $root "$name-browse.txt"
            $app.SaveAsText(4,'BrowseItems',$browse)
            $navigation = [regex]::Matches((Get-Content -LiteralPath $browse -Raw), '(Action|Argument) ="([^"]*)"') | ForEach-Object { $_.Groups[2].Value }
            if (($navigation -join ',') -cne 'Hourglass,-1,ShowAllRecords,GoToPage,1,GoToPage,2,0,GoToPage,3,120,240,FindNext,Hourglass,0') {
                throw "Changed navigation arguments in $name."
            }
            $app.LoadFromText(4,'ImportedBrowse',$browse)
            $expression = Join-Path $root "$name-expression.txt"
            @('Version =196611','ColumnsShown =0','Begin','    Action ="MsgBox"','    Argument ="=1+2"','    Argument ="0"','    Argument ="0"','End') |
                Set-Content -LiteralPath $expression -Encoding ascii
            $app.LoadFromText(4,'ExpressionNotice',$expression)
            $page = Join-Path $root "$name-page-expression.txt"
            @('Version =196611','ColumnsShown =0','Begin','    Action ="GoToPage"','    Argument ="=1+2"','End') |
                Set-Content -LiteralPath $page -Encoding ascii
            $app.LoadFromText(4,'ExpressionPage',$page)
            $app.DoCmd.Rename('RenamedMacro',4,'NewMacro')
        } finally { $app.CloseCurrentDatabase() }
        $app.OpenCurrentDatabase($path, $true)
        try {
            $renamed = Join-Path $root "$name-renamed.txt"
            $app.SaveAsText(4,'RenamedMacro',$renamed)
            Test-NoticeExport $renamed
            $batch = Join-Path $root "$name-batch.txt"
            $app.SaveAsText(4,'BatchNotice',$batch)
            $body = (Get-Content -LiteralPath $batch -Raw) -replace '"\s+"',''
            $tokens = [regex]::Matches($body, '(Action|Argument) ="([^"]*)"') | ForEach-Object { $_.Groups[2].Value }
            if ($tokens.Count -ne 160) { throw "Missing batch actions or arguments in $name." }
            for ($i = 0; $i -lt 32; $i++) {
                $expected = @('MsgBox',('M' * 255),'-1',[string](16 * ($i % 5)),('T' * 255))
                if (($tokens[($i*5)..($i*5+4)] -join ',') -cne ($expected -join ',')) {
                    throw "Changed arguments for batch action $i in $name."
                }
            }
            $actions = @()
            if ($folder -eq 'Application') {
                $export = Join-Path $root "$name.txt"
                $app.SaveAsText(4,'FixtureMacro',$export)
                $definitions = Get-Content -LiteralPath $export -Raw
                $actions = [regex]::Matches($definitions, 'Action ="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
                if (($actions -join ',') -cne 'Beep,StopMacro') { throw "Unexpected actions for $name." }
            }
            [ordered]@{ name = $name; sha256 = $hash; navigation = $navigation; renamedActions = @("Beep","MsgBox","StopAllMacros"); editedActions = $actions }
        } finally { $app.CloseCurrentDatabase() }
        dotnet $probe --check-message $path
        if ($LASTEXITCODE) { throw "Reopening Access message definitions failed for $name." }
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
