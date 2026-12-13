param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
if ($env:OS -ne 'Windows_NT') { throw 'Independent query verification needs Windows DAO.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic query evidence.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'

dotnet $probe --write-query-parameters $root
if ($LASTEXITCODE) { throw 'Writing parameterized queries failed.' }

function Test-ParameterDefinition($Database, $Name, $Kind, $Key, $Value, $Edited, $Retargeted) {
    $query = $Database.QueryDefs.Item($Name)
    try {
        $parameter = if ($Retargeted) { 'LookupKey' } elseif ($Edited) { 'MatchKey' } else { 'Pick' }
        $parameters = $query.Parameters
        $count = if ($Kind -eq 48) { 2 } else { 1 }
        if ($query.Type -ne $Kind -or $parameters.Count -ne $count -or
            $parameters.Item(0).Name -cne $parameter -or $parameters.Item(0).Type -ne $Key -or
            ($count -eq 2 -and ($parameters.Item(1).Name -cne 'AssignValue' -or $parameters.Item(1).Type -ne $Value))) {
            throw "Unexpected parameter declaration in $Name. $($query.SQL)"
        }
        if ($Kind -eq 0 -and ($query.Fields.Count -ne 1 -or $query.Fields.Item(0).Type -ne $Key)) {
            throw "Unexpected result column in $Name."
        }
        # Reparse a synthetic definition through DAO without executing it.
        if (!$query.SQL.Contains("[$parameter]")) { throw "Missing predicate reference in $Name." }
        if ($Retargeted -and $query.SQL -notmatch 'UPDATE Other SET') { throw "Unexpected target in $Name. $($query.SQL)" }
        if (!$Edited) { $query.SQL = $query.SQL }
    } finally {
        $query.Close()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($query)
    }
}

$types = [ordered]@{ Boolean = 1; Byte = 2; Int16 = 3; Int32 = 4; Currency = 5; Single = 6; Double = 7; DateTime = 8; ShortText = 10; Guid = 15 }
function Test-ParameterFiles($Engine, [bool] $Edited) {
    foreach ($file in 'parameters.mdb', 'parameters.accdb') {
        $path = if ($Edited) { "edited-$file" } else { $file }
        $database = Open-AccessFixture $Engine (Join-Path $root $path) -Writable:(!$Edited)
        try {
            if ($database.QueryDefs.Count -ne 130) { throw "Unexpected query count in $file." }
            foreach ($key in $types.Keys) {
                Test-ParameterDefinition $database "Find$key" 0 $types[$key] $null $Edited
                Test-ParameterDefinition $database "Join$key" 0 $types[$key] $null $Edited
                Test-ParameterDefinition $database "Remove$key" 32 $types[$key] $null $Edited
                foreach ($value in $types.Keys) {
                    Test-ParameterDefinition $database "Set$key$value" 48 $types[$key] $types[$value] $Edited
                }
            }
        } finally {
            $database.Close()
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($database)
        }
    }
}
$engine = New-Object -ComObject DAO.DBEngine.120
try {
    Test-ParameterFiles $engine $false
    dotnet $probe --verify-query-parameters $root
    if ($LASTEXITCODE) { throw 'Reopening parameterized definitions failed.' }
    Test-ParameterFiles $engine $true
    foreach ($file in 'parameters.mdb', 'parameters.accdb') {
        $database = Open-AccessFixture $engine (Join-Path $root "changed-$file")
        try {
            Test-ParameterDefinition $database 'RemoveShortText' 32 15 $null $true
            foreach ($key in $types.Keys) {
                foreach ($value in $types.Keys) {
                    Test-ParameterDefinition $database "Set$key$value" 48 $types[$value] $types[$key] $true $true
                }
            }
        } finally {
            $database.Close()
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($database)
        }
    }
} finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) }

'Verified 260 parameterized definitions before and after editing, 200 UPDATE table switches and two DELETE type changes.'
