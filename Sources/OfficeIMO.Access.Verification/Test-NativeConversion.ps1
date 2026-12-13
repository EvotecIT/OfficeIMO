param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
if ($env:OS -ne 'Windows_NT') { throw 'Independent conversion verification needs Windows Access and DAO.' }
function Add-CompanyAndReadId($Database) {
    $Database.Execute("INSERT INTO Companies (Title) VALUES ('Access')", 128)
    $record = $Database.OpenRecordset("SELECT Id FROM Companies WHERE Title = 'Access'", 4)
    try { return [int]$record.Fields.Item('Id').Value }
    finally {
        $record.Close()
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($record) | Out-Null
    }
}

$root = [IO.Path]::GetFullPath($OutputDirectory)
if ($root -notmatch '^[A-Za-z]:[\\/]') { throw 'Use a local drive for the DAO fixtures.' }
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic conversion evidence.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
$dao = $null
$app = $null
try {
    $dao = New-Object -ComObject DAO.DBEngine.120
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $app.AutomationSecurity = 3
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Access rejected ForceDisable.' }
    $binary = Join-Path $root 'short-binary.mdb'
    $db = $dao.CreateDatabase($binary, ';LANGID=0x0409;CP=1252;COUNTRY=0', 64)
    try {
        $db.Execute('CREATE TABLE Blobs (Id LONG, Payload BINARY(8))', 128)
    } finally {
        $db.Close()
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
    }
    dotnet $probe --reject-binary-conversion $binary (Join-Path $root 'short-binary.accdb')
    if ($LASTEXITCODE) { throw 'Binary field conversion guard failed.' }
    $cases = @(
        @{ source = 'mdb'; target = 'accdb'; version = 64; header = 2; caption = $false },
        @{ source = 'accdb'; target = 'mdb'; version = 128; header = 1; caption = $false },
        @{ source = 'accdb'; target = 'mdb'; version = 128; header = 1; caption = $true }
    )
    $results = foreach ($case in $cases) {
        $prefix = if ($case.caption) { 'caption' } else { 'tables' }
        $source = Join-Path $root "$prefix-input.$($case.source)"
        $output = Join-Path $root "$prefix-output.$($case.target)"
        $resaved = Join-Path $root "$prefix-access.$($case.target)"
        $db = $dao.CreateDatabase($source, ';LANGID=0x0409;CP=1252;COUNTRY=0', $case.version)
        try {
            $db.Execute('CREATE TABLE Companies (Id COUNTER CONSTRAINT CompanyPK PRIMARY KEY, Title TEXT(40))', 128)
            $db.Execute('CREATE TABLE Orders (Id LONG CONSTRAINT OrderPK PRIMARY KEY, CompanyId LONG CONSTRAINT OrderedBy REFERENCES Companies(Id), Cost CURRENCY)', 128)
            $db.Execute("INSERT INTO Companies (Title) VALUES ('Alpha')", 128)
            $db.Execute("INSERT INTO Companies (Title) VALUES ('Deleted')", 128)
            $db.Execute('DELETE FROM Companies WHERE Id = 2', 128)
            $db.Execute('INSERT INTO Orders (Id, CompanyId, Cost) VALUES (10, 1, 125.4525)', 128)
            $db.TableDefs.Item('Companies').Fields.Item('Title').Required = $true
            if ($case.caption) {
                $field = $db.TableDefs.Item('Companies').Fields.Item('Title')
                $field.Properties.Append($field.CreateProperty('Caption', 10, 'Company title'))
                [Runtime.InteropServices.Marshal]::FinalReleaseComObject($field) | Out-Null
            }
        } finally {
            $db.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
        }

        $hash = (Get-FileHash -LiteralPath $source).Hash
        $json = dotnet $probe --convert-tables $source $output
        if ($LASTEXITCODE) { throw "Conversion failed for $source." }
        $report = $json | ConvertFrom-Json
        if ($report.HasLoss -ne $case.caption -or ($case.caption -and 'access.conversion.loss.caption' -notin $report.Diagnostics.Code)) {
            throw 'Unexpected loss report.'
        }
        if ([IO.File]::ReadAllBytes($output)[20] -ne $case.header -or (Get-FileHash -LiteralPath $source).Hash -cne $hash) {
            throw 'The conversion used the wrong physical profile or changed its input.'
        }
        # DAO consumes the stored counter. Desktop Access can reset it on the first
        # open of a table-only database. Measure both consumers on independent copies.
        foreach ($path in @($source, $output)) {
            $copy = Join-Path $root ('dao-' + [IO.Path]::GetFileName($path))
            Copy-Item -LiteralPath $path -Destination $copy
            $db = Open-AccessFixture $dao $copy -Writable -Exclusive
            try {
                if ((Add-CompanyAndReadId $db) -ne 3) { throw 'The stored AutoNumber counter changed.' }
            } finally {
                $db.Close()
                [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
            }
        }
        $control = Join-Path $root "$prefix-control.$($case.source)"
        Copy-Item -LiteralPath $source -Destination $control
        $app.OpenCurrentDatabase($control, $false)
        try {
            $db = $app.CurrentDb()
            try { $controlId = Add-CompanyAndReadId $db }
            finally {
                $db.Close()
                [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
            }
        } finally { $app.CloseCurrentDatabase() }
        Copy-Item -LiteralPath $output -Destination $resaved
        $app.OpenCurrentDatabase($resaved, $false)
        try {
            $db = $app.CurrentDb()
            try {
                if ($db.TableDefs.Item('Companies').Fields.Item('Title').AllowZeroLength) { throw 'Zero-length policy changed.' }
                if (-not $db.TableDefs.Item('Companies').Fields.Item('Title').Required) { throw 'Required rule changed.' }
                try {
                    $db.Execute('UPDATE Companies SET Title = Null WHERE Id = 1', 128)
                    throw 'Access accepted a null value after conversion.'
                } catch [Runtime.InteropServices.COMException] {
                    if (($_.Exception.HResult -band 0xffff) -ne 3314) { throw }
                }
                $accessId = Add-CompanyAndReadId $db
                if ($accessId -ne $controlId) { throw 'The Access AutoNumber differs from the original database.' }
                try {
                    $db.Execute('INSERT INTO Orders (Id, CompanyId) VALUES (11, 999)', 128)
                    throw 'Access accepted a child of a missing parent.'
                } catch [Runtime.InteropServices.COMException] {
                    if (($_.Exception.HResult -band 0xffff) -ne 3201) { throw }
                }
            } finally {
                $db.Close()
                [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
            }
        } finally { $app.CloseCurrentDatabase() }
        $db = Open-AccessFixture $dao $resaved
        try {
            $orders = $db.OpenRecordset('Orders', 1)
            try {
                $orders.Index = 'OrderedBy'
                $orders.Seek('=', 1)
                if ($orders.NoMatch -or $orders.Fields.Item('Cost').Value -ne [decimal]125.4525) { throw 'Order index or Currency differs.' }
            } finally {
                $orders.Close()
                [Runtime.InteropServices.Marshal]::FinalReleaseComObject($orders) | Out-Null
            }
        } finally {
            $db.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
        }
        dotnet $probe --check-converted-tables $resaved $controlId
        if ($LASTEXITCODE) { throw 'The Access edit did not survive reloading.' }
        [pscustomobject]@{
            inputSha256 = $hash
            outputSha256 = (Get-FileHash -LiteralPath $output).Hash
            resavedSha256 = (Get-FileHash -LiteralPath $resaved).Hash
            daoNextAutoNumber = 3
            accessControlId = $controlId
            accessNextAutoNumber = $accessId
            report = $report
        }
    }
    [ordered]@{
        accessVersion = $app.Version
        daoVersion = $dao.Version
        macroAutomationSecurity = $app.AutomationSecurity
        writerSha256 = (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Access.dll')).Hash
        cases = @($results)
    } | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $root 'conversion.json') -Encoding utf8
    $results | ForEach-Object { $_.report | Select-Object Source, Target, HasLoss }
} finally {
    if ($app) {
        $app.Quit(2)
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) | Out-Null
    }
    if ($dao) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($dao) | Out-Null }
}
