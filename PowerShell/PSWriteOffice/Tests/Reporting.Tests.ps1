BeforeAll {
    $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '../PSWriteOffice.psd1'
    }
    Import-Module $moduleManifest -Global -ErrorAction Stop
}

Describe 'Report readiness' {
    It 'uses JSON rows for a fresh file, honours WhatIf and refuses replacement' {
        $source = Join-Path $PSScriptRoot '../../../Sources/OfficeIMO.Reporting.Tests/Fixtures/RegionalSales.rdlc'
        $bindings = Join-Path $TestDrive '[sales].json'
        $target = Join-Path $TestDrive 'new.xlsx'
        Set-Content -LiteralPath $bindings -Encoding Ascii -Value '{"datasets":{"Sales":[{"Region":"North","Amount":42}]}}'
        Export-OfficeReport $source $bindings $target -WhatIf
        Test-Path -LiteralPath $target | Should -BeFalse
        { Export-OfficeReport $source $bindings (Join-Path $TestDrive 'new.csv') -WhatIf -ErrorAction Stop } | Should -Throw
        $result = Export-OfficeReport $source $bindings $target -ErrorAction Stop
        $result.PageCount | Should -Be 1
        $result.LengthBytes | Should -Be (Get-Item -LiteralPath $target).Length
        { Export-OfficeReport $source $bindings $target -WhatIf -ErrorAction Stop } | Should -Throw
        $hash = (Get-FileHash -LiteralPath $target).Hash
        { Export-OfficeReport $source $bindings $target -ErrorAction Stop } | Should -Throw
        (Get-FileHash -LiteralPath $target).Hash | Should -Be $hash
    }

    It 'keeps output codes paired with each literal input in a mixed batch' {
        $source = Join-Path $PSScriptRoot '../../../Sources/OfficeIMO.Reporting.Tests/Fixtures/RegionalSales.rdlc'
        $good = Join-Path $TestDrive '[sales].rdlc'
        $invalid = Join-Path $TestDrive 'invalid.rpt'
        Copy-Item -LiteralPath $source -Destination $good
        Set-Content -LiteralPath $invalid -Value 'invalid'
        $results = @(Get-OfficeReportInfo -LiteralPath $good, $invalid -ThrottleLimit 2)
        $results.Count | Should -Be 2
        $ready = $results | Where-Object Path -EQ $good
        $ready.OutputCodes['Pdf'] | Should -Be 'REPORT_ESTATE_DEFINITION_COMPILED'
        $ready.Features['Tablix'] | Should -Be 2
        $blocked = $results | Where-Object Path -EQ $invalid
        $blocked.Finding | Should -Be 'CRYSTAL_CONTAINER_INVALID'
    }
}
