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

# Inspect definitions only. The saved queries are never opened as recordsets.
function Test-UnionDefinition($Database, $Name, $Expected) {
    $query = $Database.QueryDefs.Item($Name)
    try {
        $sql = ($query.SQL -replace '\s+', ' ' -replace ' DESC ,', ' DESC,').Trim()
        if ($query.Type -ne 128 -or $query.Parameters.Count -ne 0 -or $sql -cne $Expected) {
            throw "Unexpected UNION definition for $Name ($sql)."
        }
        return [ordered]@{ file = [IO.Path]::GetFileName($Database.Name); name = $Name; sql = $sql }
    } finally { $query.Close() }
}

dotnet $probe --ordered-union $root
if ($LASTEXITCODE) { throw 'Ordered UNION creation failed.' }
$dao = New-Object -ComObject DAO.DBEngine.120
try {
    $first = 'SELECT [Items].[Item label], [Items].[Code] FROM [Items]'
    $second = 'SELECT [Archive].[Title], [Archive].[RefId] FROM [Archive]'
    $observations = foreach ($extension in 'mdb','accdb') {
        $db = Open-AccessFixture $dao (Join-Path $root "native.$extension")
        try {
            Test-UnionDefinition $db 'ByTitle' "$first UNION ALL $second UNION $first ORDER BY [Item label] DESC, [Code];"
        } finally { $db.Close() }

        # DAO must also be able to extend a new catalog before any desktop initialization.
        foreach ($kind in 'native','application') {
            $path = Join-Path $root "$kind.$extension"
            $db = Open-AccessFixture $dao $path -Writable -Exclusive
            try {
                $query = $db.CreateQueryDef('AddedByDao', "$first UNION ALL $second UNION ALL $second ORDER BY [Item label], [Code] DESC;")
                $query.Close()
            } finally { $db.Close() }
            $db = Open-AccessFixture $dao $path
            try {
                if ($db.QueryDefs.Count -ne 3) { throw 'DAO did not persist all definitions.' }
                Test-UnionDefinition $db 'ByPosition' "$first UNION ALL $second ORDER BY 2 DESC, 1;"
                Test-UnionDefinition $db 'ByTitle' "$first UNION ALL $second UNION $first ORDER BY [Item label] DESC, [Code];"
                Test-UnionDefinition $db 'AddedByDao' "$first UNION ALL $second UNION ALL $second ORDER BY [Item label], [Code] DESC;"
            } finally { $db.Close() }
        }

        # Produce a separate independent catalog with the same two projections.
        $version = if ($extension -eq 'mdb') { 64 } else { 128 }
        $db = $dao.CreateDatabase((Join-Path $root "producer.$extension"), ';LANGID=0x0409;CP=1252;COUNTRY=0', $version)
        try {
            $db.Execute('CREATE TABLE [Items] ([Item label] TEXT(40), [Code] LONG)', 128)
            $db.Execute('CREATE TABLE [Archive] ([Title] TEXT(40), [RefId] LONG)', 128)
            $sql = "$first UNION ALL $second ORDER BY [Item label]" -replace ' FROM ', "`nFROM "
            $query = $db.CreateQueryDef('ByPosition', "$first UNION ALL $second ORDER BY 2 DESC, [Item label];")
            $query.Close()
            $query = $db.CreateQueryDef('NativeOrder', "$first`nUNION ALL`n$second`nUNION`n$first`nUNION ALL`n$second ORDER BY [Item label], [Code] DESC;")
            $query.Close()
            $query = $db.CreateQueryDef('ByTitle', "$sql DESC, [Code];")
            $query.Close()
        } finally { $db.Close() }
    }

    dotnet $probe --verify-dao-union $root
    if ($LASTEXITCODE) { throw 'Reopening DAO additions in OfficeIMO failed.' }
    dotnet $probe --replace-ordered-union $root
    if ($LASTEXITCODE) { throw 'Replacing DAO and managed definitions failed.' }
    $reopened = foreach ($extension in 'mdb','accdb') {
        $db = Open-AccessFixture $dao (Join-Path $root "edited.$extension")
        try {
            Test-UnionDefinition $db 'ByPosition' "$first UNION ALL $second ORDER BY 2 DESC, 1;"
            Test-UnionDefinition $db 'AddedByDao' "$first UNION $second ORDER BY [Code] DESC, [Item label];"
            Test-UnionDefinition $db 'ByTitle' "$first UNION ALL $second UNION $first ORDER BY [Item label] DESC, [Code];"
            $listing = $db.QueryDefs.Item('Listing')
            try {
                $sql = ($listing.SQL -replace '\s+', ' ').Trim()
                if ($listing.Type -ne 0 -or !$sql.EndsWith('ORDER BY [Items].[Code], [Items].[Item label] DESC;')) {
                    throw "Unexpected SELECT ordering ($sql)."
                }
            } finally { $listing.Close() }
        } finally { $db.Close() }
        $db = Open-AccessFixture $dao (Join-Path $root "replaced.$extension")
        try {
            if ($db.QueryDefs.Count -ne 3) { throw 'Unexpected query catalog size.' }
            Test-UnionDefinition $db 'ByPosition' "$first UNION $second ORDER BY [Item label], 2 DESC;"
            Test-UnionDefinition $db 'ByTitle' "$first UNION $second ORDER BY [Item label];"
            Test-UnionDefinition $db 'NativeOrder' "$first UNION $second UNION ALL $first ORDER BY [Code], [Item label] DESC;"
        } finally { $db.Close() }
    }
    [ordered]@{ dao = $dao.Version; definitions = $observations; replaced = $reopened } |
        ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'ordered.json') -Encoding utf8
} finally {
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($dao) | Out-Null
}
