BeforeAll {
    $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '../PSWriteOffice.psd1'
    }
    Import-Module $moduleManifest -Global -ErrorAction Stop
}

Describe 'Report readiness' {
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
