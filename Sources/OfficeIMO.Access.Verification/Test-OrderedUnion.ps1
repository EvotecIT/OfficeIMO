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
function Test-QueryDefinition($Database, $Name, $Expected, $Type = 128, $FieldCount = 2) {
    $query = $Database.QueryDefs.Item($Name)
    try {
        $sql = ($query.SQL -replace '\s+', ' ' -replace ' DESC ,', ' DESC,').Trim()
        $query.Fields.Refresh()
        if ($query.Fields.Count -ne $FieldCount -or $query.Type -ne $Type -or $query.Parameters.Count -ne 0 -or $sql -cne $Expected) {
            throw "Unexpected query definition for $Name ($sql)."
        }
        if ($Name -match 'Named(Select|Union)$' -and
            ($query.Fields.Item(1).Name -cne 'Output Code' -or $query.Fields.Item(1).Type -ne 4)) {
            throw "Unexpected output alias or type for $Name."
        }
        if ($Name -match '(ScaledSelect|RatioUnion)$') {
            $output = if ($Name -match 'ScaledSelect$') { 'Scaled' } else { 'Ratio' }
            if ($query.Fields.Item(0).Name -cne $output -or $query.Fields.Item(0).Type -ne 7) {
                throw "Unexpected Double output for $Name."
            }
        }
        if ($Name -match 'Measure(Select|Union)$' -and
            ($query.Fields.Item(0).Name -cne 'Amount' -or $query.Fields.Item(0).Type -ne 5 -or
             $query.Fields.Item(1).Name -cne 'Length' -or $query.Fields.Item(1).Type -ne 7)) {
            throw "Unexpected Currency or Double output for $Name."
        }
        if ($Name -match 'Parts(Select|Union)$' -and
            ($query.Fields.Item(0).Name -cne 'LabelSize' -or $query.Fields.Item(0).Type -ne 4 -or
             $query.Fields.Item(1).Name -cne 'PeriodId' -or $query.Fields.Item(1).Type -ne 3)) {
            throw "Unexpected length or calendar result for $Name."
        }
        if ($Name -match 'Function(Select|Union)$' -and
            ($query.Fields.Item(0).Name -cne 'Magnitude' -or $query.Fields.Item(0).Type -ne 7 -or
             $query.Fields.Item(1).Name -cne 'DirectionValue' -or $query.Fields.Item(1).Type -ne 3)) {
            throw "Unexpected numeric function result for $Name."
        }
        if ($Name -match 'Bucket(Select|Union)$' -and
            ($query.Fields.Item(0).Name -cne 'Bucket' -or $query.Fields.Item(0).Type -ne 4 -or
             $query.Fields.Item(1).Name -cne 'Adjusted' -or $query.Fields.Item(1).Type -ne 7)) {
            throw "Unexpected integer or Double result for $Name."
        }
        if ($Name -eq 'AllRows') {
            $fields = $Database.TableDefs.Item('Items').Fields
            if ($fields.Count -ne $FieldCount) { throw 'Unexpected wildcard source width.' }
            for ($i = 0; $i -lt $FieldCount; $i++) {
                if ($query.Fields.Item($i).Name -cne $fields.Item($i).Name -or
                    $query.Fields.Item($i).Type -ne $fields.Item($i).Type) {
                    throw "Unexpected wildcard field at position $i."
                }
            }
        }
        return [ordered]@{ file = [IO.Path]::GetFileName($Database.Name); name = $Name; fields = $query.Fields.Count; sql = $sql }
    } finally { $query.Close() }
}

function Get-ScalarOrdering($Direction) {
    $arithmetic = if ($Direction) { '\3-[Items].[OffsetValue]+[Items].[Weight]-[Items].[LevelId]' } else { '*[Items].[OffsetValue] Mod 10+1+[Items].[LevelId]-[Items].[Weight]' }
    $scale = if ($Direction) { '+[Items].[Distance]' } else { '*2' }
    $ratio = if ($Direction) { '[Items].[Code]/2' } else { '[Items].[Price]/1000' }
    $amount = if ($Direction) { '*[Items].[Rate]-[Items].[Price]' } else { '+[Items].[Code]/2' }
    $length = if ($Direction) { '*[Items].[Price]-[Items].[LevelId]' } else { '+[Items].[Price]*[Items].[Rate]' }
    $size = if ($Direction) { 'Len(Right(Mid(UCase([Items].[Item label]),2),4))' } else { 'Len(Mid(Left(Trim([Items].[Item label]),8),2,3))' }
    $period = if ($Direction) { 'Minute([Items].[Recorded])' } else { 'Year([Items].[Recorded])' }
    $magnitude = if ($Direction) { 'Abs(Fix([Items].[Price]))' } else { 'Abs([Items].[Price]-[Items].[Code])' }
    $sign = if ($Direction) { 'Int([Items].[Sold])' } else { 'Sgn([Items].[Sold])' }
    $bucket = if ($Direction) { '[Items].[Weight]+[Items].[Rate]\3' } else { '[Items].[Weight]*[Items].[Price] Mod 10' }
    $adjusted = if ($Direction) { '[Items].[Sold]+[Items].[Price] Mod 4+[Items].[Distance]' } else { '[Items].[Sold]*[Items].[LevelId]+[Items].[Distance]/2' }
    $measures = "SELECT [Items].[Price]$amount AS [Amount], [Items].[Distance]$length AS [Length]"
    $keys = 'Recorded','Price','Sold','Token','LevelId','Weight','Rate','Distance','Quantity'
    $columns = ($keys | ForEach-Object { "[Items].[$_]" }) -join ', '
    $projection = "SELECT $columns FROM [Items]"
    $qualified = ($keys | ForEach-Object { "[Items].[$_]$Direction" }) -join ', '
    $combined = ($keys | ForEach-Object { if ($_ -eq 'Recorded') { "1$Direction" } else { "[$_]$Direction" } }) -join ', '
    return [ordered]@{
        ScalarSelect = "SELECT $columns FROM Items ORDER BY $qualified;"
        ScalarUnion = "$projection UNION ALL $projection ORDER BY $combined;"
        ScaledSelect = "SELECT [Items].[Rate]$scale AS Scaled FROM Items ORDER BY [Items].[Rate]$Direction;"
        RatioUnion = "SELECT $ratio AS [Ratio] FROM [Items] UNION ALL SELECT [Items].[Distance] FROM [Items] ORDER BY [Ratio]$Direction;"
        PartsSelect = "SELECT $size AS LabelSize, $period AS PeriodId FROM Items ORDER BY [Items].[Recorded]$Direction;"
        PartsUnion = "SELECT $size AS [LabelSize], $period AS [PeriodId] FROM [Items] UNION ALL SELECT [Items].[Code], [Items].[Weight] FROM [Items] ORDER BY [PeriodId]$Direction, [LabelSize];"
        FunctionSelect = "SELECT $magnitude AS Magnitude, $sign AS DirectionValue FROM Items ORDER BY [Items].[Price]$Direction;"
        FunctionUnion = "SELECT $magnitude AS [Magnitude], $sign AS [DirectionValue] FROM [Items] UNION ALL SELECT [Items].[Distance], [Items].[Weight] FROM [Items] ORDER BY [Magnitude]$Direction, [DirectionValue];"
        BucketSelect = "SELECT $bucket AS Bucket, $adjusted AS Adjusted FROM Items ORDER BY [Items].[Weight]$Direction;"
        BucketUnion = "SELECT $bucket AS [Bucket], $adjusted AS [Adjusted] FROM [Items] UNION ALL SELECT [Items].[Code], [Items].[Distance] FROM [Items] ORDER BY [Bucket]$Direction, [Adjusted];"
        MeasureSelect = "SELECT [Items].[Price]$amount AS Amount, [Items].[Distance]$length AS Length FROM Items ORDER BY [Items].[Price]$Direction;"
        MeasureUnion = "$measures FROM [Items] UNION ALL SELECT [Items].[Price], [Items].[Distance] FROM [Items] ORDER BY [Amount]$Direction, [Length];"
        NamedSelect = "SELECT [Items].[Item label], [Items].[Code]$arithmetic AS [Output Code] FROM Items ORDER BY [Items].[Code]$Direction;"
        NamedUnion = "SELECT [Items].[Item label], [Items].[Code]$arithmetic AS [Output Code] FROM [Items] UNION ALL SELECT [Archive].[Title], [Archive].[RefId] FROM [Archive] ORDER BY [Output Code]$Direction, [Item label];"
    }
}

function Test-ScalarOrdering($Database, $Direction, $Prefix = '') {
    $expected = Get-ScalarOrdering $Direction
    Test-QueryDefinition $Database "${Prefix}ScalarSelect" $expected.ScalarSelect 0 9
    Test-QueryDefinition $Database "${Prefix}ScalarUnion" $expected.ScalarUnion 128 9
    Test-QueryDefinition $Database "${Prefix}ScaledSelect" $expected.ScaledSelect 0 1
    Test-QueryDefinition $Database "${Prefix}RatioUnion" $expected.RatioUnion 128 1
    Test-QueryDefinition $Database "${Prefix}PartsSelect" $expected.PartsSelect 0
    Test-QueryDefinition $Database "${Prefix}PartsUnion" $expected.PartsUnion
    Test-QueryDefinition $Database "${Prefix}FunctionSelect" $expected.FunctionSelect 0
    Test-QueryDefinition $Database "${Prefix}FunctionUnion" $expected.FunctionUnion
    Test-QueryDefinition $Database "${Prefix}BucketSelect" $expected.BucketSelect 0
    Test-QueryDefinition $Database "${Prefix}BucketUnion" $expected.BucketUnion
    Test-QueryDefinition $Database "${Prefix}MeasureSelect" $expected.MeasureSelect 0
    Test-QueryDefinition $Database "${Prefix}MeasureUnion" $expected.MeasureUnion
    Test-QueryDefinition $Database "${Prefix}NamedSelect" $expected.NamedSelect 0
    Test-QueryDefinition $Database "${Prefix}NamedUnion" $expected.NamedUnion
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
            Test-QueryDefinition $db 'ByTitle' "$first UNION ALL $second UNION $first ORDER BY [Item label] DESC, [Code];"
        } finally { $db.Close() }

        # DAO must also be able to extend a new catalog before any desktop initialization.
        foreach ($kind in 'native','application') {
            $path = Join-Path $root "$kind.$extension"
            $db = Open-AccessFixture $dao $path -Writable -Exclusive
            try {
                foreach ($entry in (Get-ScalarOrdering '').GetEnumerator()) {
                    $query = $db.CreateQueryDef("Dao$($entry.Key)", $entry.Value)
                    $query.Close()
                }
                $query = $db.CreateQueryDef('AddedByDao', "$first UNION ALL $second UNION ALL $second ORDER BY [Item label], [Code] DESC;")
                $query.Close()
            } finally { $db.Close() }
            $db = Open-AccessFixture $dao $path
            try {
                if ($db.QueryDefs.Count -ne 33) { throw 'DAO did not persist all definitions.' }
                Test-QueryDefinition $db 'AllRows' 'SELECT * FROM [Items] UNION ALL SELECT * FROM [Items] ORDER BY [Code];' 128 12
                Test-QueryDefinition $db 'AllItems' 'SELECT * FROM Items ORDER BY [Items].[Code];' 0 12
                Test-ScalarOrdering $db ''
                Test-ScalarOrdering $db '' 'Dao'
                Test-QueryDefinition $db 'ByPosition' "$first UNION ALL $second ORDER BY 2 DESC, 1;"
                Test-QueryDefinition $db 'ByTitle' "$first UNION ALL $second UNION $first ORDER BY [Item label] DESC, [Code];"
                Test-QueryDefinition $db 'AddedByDao' "$first UNION ALL $second UNION ALL $second ORDER BY [Item label], [Code] DESC;"
            } finally { $db.Close() }
        }

        # Produce a separate independent catalog with the same two projections.
        $version = if ($extension -eq 'mdb') { 64 } else { 128 }
        $db = $dao.CreateDatabase((Join-Path $root "producer.$extension"), ';LANGID=0x0409;CP=1252;COUNTRY=0', $version)
        try {
            $db.Execute('CREATE TABLE [Items] ([Item label] TEXT(40), [Code] LONG)', 128)
            $db.Execute('CREATE TABLE [Archive] ([Title] TEXT(40), [RefId] LONG)', 128)
            $sql = "$first UNION ALL $second ORDER BY [Item label]" -replace ' FROM ', "`nFROM "
            foreach ($entry in @{AllItems='*'; BracketedItems='[Items].*'; QualifiedItems='Items.*'}.GetEnumerator()) {
                $query = $db.CreateQueryDef($entry.Key, "SELECT $($entry.Value) FROM [Items] ORDER BY [Items].[Code];")
                $query.Close()
            }
            $query = $db.CreateQueryDef('AllRows', "SELECT [Items].* FROM [Items] UNION ALL SELECT * FROM [Archive] UNION SELECT Items.* FROM [Items] ORDER BY [Code];")
            $query.Close()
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
            Test-QueryDefinition $db 'ByPosition' "$first UNION ALL $second ORDER BY 2 DESC, 1;"
            Test-QueryDefinition $db 'AddedByDao' "$first UNION $second ORDER BY [Code] DESC, [Item label];"
            Test-QueryDefinition $db 'ByTitle' "$first UNION ALL $second UNION $first ORDER BY [Item label] DESC, [Code];"
            Test-ScalarOrdering $db ''
            Test-ScalarOrdering $db ' DESC' 'Dao'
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
            if ($db.QueryDefs.Count -ne 7) { throw 'Unexpected query catalog size.' }
            Test-QueryDefinition $db 'AllRows' 'SELECT * FROM [Items] UNION ALL SELECT * FROM [Archive] ORDER BY 2;'
            Test-QueryDefinition $db 'AllItems' 'SELECT [Items].[Item label] FROM Items;' 0 1
            Test-QueryDefinition $db 'BracketedItems' 'SELECT * FROM Items ORDER BY [Items].[Code] DESC;' 0
            Test-QueryDefinition $db 'QualifiedItems' 'SELECT * FROM Archive;' 0
            Test-QueryDefinition $db 'ByPosition' "$first UNION $second ORDER BY [Item label], 2 DESC;"
            Test-QueryDefinition $db 'ByTitle' "$first UNION $second ORDER BY [Item label];"
            Test-QueryDefinition $db 'NativeOrder' "$first UNION $second UNION ALL $first ORDER BY [Code], [Item label] DESC;"
        } finally { $db.Close() }
    }
    [ordered]@{ dao = $dao.Version; definitions = $observations; replaced = $reopened } |
        ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'ordered.json') -Encoding utf8
} finally {
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($dao) | Out-Null
}
