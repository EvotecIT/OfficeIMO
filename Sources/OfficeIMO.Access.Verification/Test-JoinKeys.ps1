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

dotnet $probe --write-join-keys $root
if ($LASTEXITCODE) { throw 'Writing native joins failed.' }

# Inspect and resave definitions on synthetic tables only. No saved SQL is executed.
$types = [ordered]@{ Byte = 2; Int16 = 3; Int32 = 4; Single = 6; Double = 7; Currency = 5; DateTime = 8; Boolean = 1; Guid = 15; ShortText = 10 }
$engine = New-Object -ComObject DAO.DBEngine.120
try {
    foreach ($file in 'keys.mdb', 'keys.accdb') {
        $database = Open-AccessFixture $engine (Join-Path $root $file) -Writable
        try {
            if ($database.QueryDefs.Count -ne 31) { throw "Unexpected query count in $file." }
            foreach ($type in $types.Keys) {
                foreach ($kind in 'Inner', 'Left', 'Right') {
                    $name = $kind + $type
                    $query = $database.QueryDefs.Item($name)
                    try {
                        $left = "[Parents].[A$type]"
                        $right = "[Children].[B$type]"
                        $sql = "SELECT $left, $right FROM Parents $kind JOIN Children ON $left = $right;"
                        if (($query.SQL -replace '\s+', ' ').Trim() -ne $sql -or $query.Parameters.Count -ne 0 -or
                            $query.Fields.Count -ne 2 -or $query.Fields.Item(0).Name -cne "A$type" -or
                            $query.Fields.Item(1).Name -cne "B$type" -or $query.Fields.Item(0).Type -ne $types[$type] -or
                            $query.Fields.Item(1).Type -ne $types[$type]) {
                            throw "$file $name has unexpected fields or SQL. $($query.SQL)"
                        }
                        if ($type -eq 'ShortText' -and ($query.Fields.Item(0).Size -ne 32 -or $query.Fields.Item(1).Size -ne 80)) {
                            throw "$file $name changed a projected text width."
                        }
                        $query.SQL = $sql
                    } finally {
                        $query.Close()
                        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($query)
                    }
                }
            }
            $query = $database.QueryDefs.Item('Combined')
            try {
                $conditions = foreach ($type in $types.Keys) { "([Parents].[A$type] = [Children].[B$type])" }
                # DAO displays conjunctions in reverse order. Save that exact order
                # and verify it independently when reopening the catalog.
                $prefix = 'SELECT [Parents].[AByte], [Children].[BByte] FROM Parents LEFT JOIN Children ON '
                [array]::Reverse($conditions)
                $sql = $prefix + ($conditions -join ' AND ') + ';'
                if (($query.SQL -replace '\s+', ' ').Trim() -ne $sql -or $query.Fields.Count -ne 2 -or $query.Parameters.Count -ne 0) {
                    throw "Unexpected composite join in $file. $($query.SQL)"
                }
                $query.SQL = $sql
            } finally {
                $query.Close()
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($query)
            }
        } finally {
            $database.Close()
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($database)
        }
    }
} finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) }

dotnet $probe --verify-join-keys $root
if ($LASTEXITCODE) { throw 'Reopening DAO join definitions failed.' }
'Verified 62 join definitions across Jet 4 and ACE 12.'
