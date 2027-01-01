BeforeAll {
    $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '../PSWriteOffice.psd1'
    }
    Import-Module $moduleManifest -Global -ErrorAction Stop
}

Describe 'Report readiness' {
    It 'exports JSON rows, honours WhatIf and NoClobber, and returns the conversion report' {
        $source = Join-Path $PSScriptRoot '../../../Sources/OfficeIMO.Reporting.Tests/Fixtures/RegionalSales.rdlc'
        $rows = Join-Path $TestDrive '[sales].json'
        $target = Join-Path $TestDrive 'new.xlsx'
        Set-Content -LiteralPath $rows -Encoding Ascii -Value '{"datasets":{"Sales":[{"Region":"North","Amount":42}]}}'
        Export-OfficeReport $source -OutputPath $target -DataPath $rows -WhatIf
        Test-Path -LiteralPath $target | Should -BeFalse
        { Export-OfficeReport $source -OutputPath (Join-Path $TestDrive 'new.txt') -DataPath $rows -ErrorAction Stop } | Should -Throw
        Export-OfficeReport $source -OutputPath $target -DataPath $rows -ReportVariable result -ErrorAction Stop | Should -BeNullOrEmpty
        $result.OutputPath | Should -Be $target
        $hash = (Get-FileHash -LiteralPath $target).Hash
        { Export-OfficeReport $source -OutputPath $target -DataPath $rows -NoClobber -ErrorAction Stop } | Should -Throw
        (Get-FileHash -LiteralPath $target).Hash | Should -Be $hash
    }

    It 'takes rows as objects or by dataset name and writes one file per piped report' {
        $source = Join-Path $PSScriptRoot '../../../Sources/OfficeIMO.Reporting.Tests/Fixtures/RegionalSales.rdlc'
        $sales = [pscustomobject]@{ region = 'North'; Amount = 10.5; Note = 'ignored' }, @{ Region = 'South'; Amount = 7 }
        $csv = Join-Path $TestDrive 'sales.csv'
        Export-OfficeReport -Path $source -OutputPath $csv -Data $sales -ErrorAction Stop
        (Import-Csv -LiteralPath $csv).Region | Should -Be 'North', 'South'
        Export-OfficeReport -Path $source -OutputPath $csv -Data @{ Sales = $sales[0] } -ErrorAction Stop
        @(Import-Csv -LiteralPath $csv).Count | Should -Be 1

        $folder = Join-Path $TestDrive 'Pdf'
        $first = Copy-Item -LiteralPath $source -Destination (Join-Path $TestDrive 'first.rdlc') -PassThru
        $second = Copy-Item -LiteralPath $source -Destination (Join-Path $TestDrive 'second.rdlc') -PassThru
        $saved = @($first, $second | Export-OfficeReport -PassThru -OutputDirectory $folder -Data $sales -ErrorAction Stop)
        $saved.Count | Should -Be 2
        (Get-ChildItem -LiteralPath $folder).Name | Should -Be 'first.pdf', 'second.pdf'
    }

    It 'keeps unreadable Crystal reports in a recursive name search' {
        $folder = New-Item -ItemType Directory -Path (Join-Path $TestDrive '[reports]')
        $nested = New-Item -ItemType Directory -Path (Join-Path $folder.FullName 'Nested')
        [IO.File]::WriteAllBytes((Join-Path $nested.FullName 'Invalid.rpt'), [byte[]](1, 2, 3))
        Set-Content -LiteralPath (Join-Path $nested.FullName 'Other.rdl') -Value '<Report/>'
        @(Get-OfficeReportInfo -Directory $folder.FullName -Find 'Items' -ErrorAction Stop).Count | Should -Be 0
        $reports = @(Get-OfficeReportInfo -Directory $folder.FullName -Find 'Items' -Recurse -ErrorAction Stop)
        $reports.Count | Should -Be 1
        [IO.Path]::GetFileName($reports[0].RelativePath) | Should -Be 'Invalid.rpt'
        $reports[0].References.Count | Should -Be 0
        $reports[0].Blockers['Load'].Count | Should -BeGreaterThan 0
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
        $ready.OutputCodes['Pdf'] | Should -Be 'REPORT_DEFINITION_SUPPORTED'
        $ready.Features['Tablix'] | Should -Be 2
        $blocked = $results | Where-Object Path -EQ $invalid
        $blocked.Finding | Should -Be 'CRYSTAL_CONTAINER_INVALID'
    }
}
