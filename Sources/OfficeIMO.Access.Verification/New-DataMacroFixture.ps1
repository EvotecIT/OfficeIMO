param([Parameter(Mandatory)][string] $OutputDirectory)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh output directory.' }
$source = Join-Path $PSScriptRoot '../OfficeIMO.Access.Tests/Fixtures/Generations/calculated-ace14.accdb'
New-Item -ItemType Directory -Path $root | Out-Null
$path = Join-Path $root 'flags.accdb'
Copy-Item -LiteralPath $source -Destination $path
$engine = New-Object -ComObject DAO.DBEngine.120
try {
    $db = Open-AccessFixture $engine $path -Writable
    try { $db.Execute('CREATE TABLE Groups (Id LONG, Active YESNO, Approved YESNO, DisplayName TEXT(80), ExpectedName TEXT(120), StartAt DATETIME, EndAt DATETIME, Cost CURRENCY, Budget CURRENCY, Reading SINGLE, TargetReading SINGLE, Distance DOUBLE, MaxDistance DOUBLE, LevelCode BYTE, Quantity SHORT)', 128) }
    finally { $db.Close(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) }
    $db = Open-AccessFixture $engine $path
    try {
        $table = $db.TableDefs.Item('Groups')
        if ($table.Fields.Item('Active').Type -ne 1 -or $table.Fields.Item('Id').Type -ne 4 -or
            $table.Fields.Item('Approved').Type -ne 1 -or $table.Fields.Item('DisplayName').Type -ne 10 -or
            $table.Fields.Item('ExpectedName').Type -ne 10) {
            throw 'Unexpected DAO field types.'
        }
        $types = @{ StartAt = 8; EndAt = 8; Cost = 5; Budget = 5; Reading = 6; TargetReading = 6;
            Distance = 7; MaxDistance = 7; LevelCode = 2; Quantity = 3 }
        foreach ($field in $types.Keys) {
            if ($table.Fields.Item($field).Type -ne $types[$field]) { throw "Unexpected DAO type for $field." }
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($table)
    } finally { $db.Close(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) }
    [ordered]@{
        schemaVersion = 1
        producer = 'Microsoft DAO'
        engineVersion = $engine.Version
        license = 'MIT (synthetic OfficeIMO fixtures)'
        source = 'Generations/calculated-ace14.accdb'
        sourceSha256 = (Get-FileHash -LiteralPath $source).Hash.ToLowerInvariant()
        files = @([ordered]@{
            path = 'flags.accdb'
            sha256 = (Get-FileHash -LiteralPath $path).Hash.ToLowerInvariant()
            length = (Get-Item -LiteralPath $path).Length
            daoObservation = 'Empty Groups table with Long Id, Yes/No Active and Approved, Short Text DisplayName and ExpectedName, Date/Time StartAt and EndAt, Currency Cost and Budget, Single Reading and TargetReading, Double Distance and MaxDistance, Byte LevelCode and Integer Quantity. No data macros authored or executed.'
        })
    } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $root 'manifest.json') -Encoding utf8
} finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) }
