param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
if ($env:OS -ne 'Windows_NT') { throw 'Independent schema verification needs Windows Access and DAO.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic schema evidence.' }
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
    $results = foreach ($case in @(@{ version = 64; ext = 'mdb' }, @{ version = 128; ext = 'accdb' })) {
        $source = Join-Path $root "input.$($case.ext)"
        $output = Join-Path $root "edited.$($case.ext)"
        $desktop = Join-Path $root "desktop.$($case.ext)"
        $db = $dao.CreateDatabase($source, ';LANGID=0x0409;CP=1252;COUNTRY=0', $case.version)
        try {
            $db.Execute('CREATE TABLE Companies (Id LONG CONSTRAINT CompanyPK PRIMARY KEY, Title TEXT(40))', 128)
            $db.Execute("INSERT INTO Companies (Id, Title) VALUES (1, 'Alpha')", 128)
        } finally {
            $db.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
        }
        $hash = (Get-FileHash -LiteralPath $source).Hash
        dotnet $probe --edit-schema $source $output
        if ($LASTEXITCODE -or (Get-FileHash -LiteralPath $source).Hash -cne $hash) { throw 'Schema edit failed or modified the input.' }
        $db = Open-AccessFixture $dao $output
        try {
            if ($db.TableDefs | Where-Object { $_.Name -in @('Obsolete', 'Inventory') }) { throw 'A retired table name remains.' }
            $relation = $db.Relations.Item('CompanyProducts')
            if ($relation.Table -ne 'Companies' -or $relation.ForeignTable -ne 'Products' -or ($relation.Attributes -band 4354) -ne 4352) {
                throw 'Expected an enforced relationship.'
            }
            if ($db.Relations | Where-Object { $_.Name -eq 'Temporary' }) { throw 'A retired relationship remains.' }
            $table = $db.TableDefs.Item('Products')
            if (-not $table.Fields.Item('Code').Required -or $table.Fields.Item('Code').AllowZeroLength -or
                -not $table.Indexes.Item('ProductPK').Primary -or -not $table.Indexes.Item('ByCode').Unique) {
                throw 'Unexpected DAO table definition.'
            }
            if ($table.Fields.Item('Stock').Type -ne 4 -or ($table.Fields | Where-Object { $_.Name -in @('Legacy', 'Retired') })) {
                throw 'A field rename, removal or type change failed.'
            }
            $rows = $db.OpenRecordset('Products', 1)
            try {
                if ($rows.RecordCount -ne 1) { throw 'Native cascade deletion failed.' }
                $rows.Index = 'ByCode'
                $rows.Seek('=', 'Widget')
                if ($rows.NoMatch -or $rows.Fields.Item('Id').Value -ne 20 -or $rows.Fields.Item('Stock').Value -ne 708 -or $rows.Fields.Item('CompanyId').Value -ne 4) { throw 'DAO failed to locate the new row.' }
            } finally {
                $rows.Close()
                [Runtime.InteropServices.Marshal]::FinalReleaseComObject($rows) | Out-Null
            }
        } finally {
            $db.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
        }
        Copy-Item -LiteralPath $output -Destination $desktop
        $app.OpenCurrentDatabase($desktop, $false)
        try {
            $db = $app.CurrentDb()
            try {
                $db.Execute("INSERT INTO Products (CompanyId, Code, Stock) VALUES (4, 'Added', 71000)", 128)
                if ($db.RecordsAffected -ne 1) { throw 'Desktop append failed.' }
                $db.Execute("UPDATE Companies SET Id=7 WHERE Id=4", 128)
                $db.Execute("UPDATE Products SET Stock=Stock WHERE CompanyId=7", 128)
                if ($db.RecordsAffected -ne 2) { throw 'Desktop cascade update failed.' }
                $db.Execute("INSERT INTO Companies (Id, Title) VALUES (2, 'Temporary')", 128)
                $db.Execute("INSERT INTO Products (CompanyId, Code) VALUES (2, 'Temporary')", 128)
                $db.Execute("DELETE FROM Companies WHERE Id=2", 128)
                $db.Execute("UPDATE Products SET Stock=Stock WHERE CompanyId=2", 128)
                if ($db.RecordsAffected -ne 0) { throw 'Desktop cascade delete failed.' }
                try {
                    $db.Execute("INSERT INTO Products (CompanyId, Code) VALUES (9, 'Orphan')", 128)
                    throw 'Access accepted an orphan.'
                } catch [Runtime.InteropServices.COMException] {
                    if (($_.Exception.HResult -band 0xffff) -ne 3201) { throw }
                }
                try {
                    $db.Execute("INSERT INTO Products (CompanyId, Code) VALUES (7, 'Widget')", 128)
                    throw 'Access accepted a duplicate unique value.'
                } catch [Runtime.InteropServices.COMException] {
                    if (($_.Exception.HResult -band 0xffff) -ne 3022) { throw }
                }
            } finally {
                $db.Close()
                [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
            }
        } finally { $app.CloseCurrentDatabase() }
        dotnet $probe --check-schema $desktop
        if ($LASTEXITCODE) { throw 'Desktop changes did not survive.' }
        [pscustomobject]@{
            format = $case.ext
            inputSha256 = $hash
            outputSha256 = (Get-FileHash -LiteralPath $output).Hash
            resavedSha256 = (Get-FileHash -LiteralPath $desktop).Hash
        }
    }
    [ordered]@{
        accessVersion = $app.Version
        daoVersion = $dao.Version
        macroAutomationSecurity = $app.AutomationSecurity
        writerSha256 = (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Access.dll')).Hash
        cases = @($results)
    } | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $root 'schema.json') -Encoding utf8
    $results
} finally {
    if ($app) {
        $app.Quit(2)
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) | Out-Null
    }
    if ($dao) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($dao) | Out-Null }
}
