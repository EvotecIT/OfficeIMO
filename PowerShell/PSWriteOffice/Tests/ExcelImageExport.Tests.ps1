BeforeAll {
    $ModuleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '..\PSWriteOffice.psd1'
    }
    Import-Module $ModuleManifest -Global -ErrorAction Stop
}

Describe 'Excel image export cmdlets' {
    It 'does not load a path-based workbook under WhatIf' {
        $inputPath = Join-Path $TestDrive 'invalid-but-existing.xlsx'
        Set-Content -LiteralPath $inputPath -Value 'WhatIf must not invoke the workbook parser.'

        { Export-OfficeDocumentImage -Path $inputPath -Sheet Data -Range A1:B2 -OutputPath (Join-Path $TestDrive 'range.png') -WhatIf } |
            Should -Not -Throw
        { Export-OfficeDocumentImage -Path $inputPath -Sheet Data -Chart Chart1 -OutputPath (Join-Path $TestDrive 'chart.png') -WhatIf } |
            Should -Not -Throw
    }

    It 'creates a nested output directory and reports the saved range image path' {
        $workbookPath = Join-Path $TestDrive 'range.xlsx'
        $outputPath = Join-Path $TestDrive 'range-output\nested\range.png'
        New-OfficeExcel -Path $workbookPath {
            ExcelSheet -Name Data {
                Set-OfficeExcelCell -Address A1 -Value 'Name'
                Set-OfficeExcelCell -Address B1 -Value 'Value'
                Set-OfficeExcelCell -Address A2 -Value 'Alpha'
                Set-OfficeExcelCell -Address B2 -Value 42
            }
        } | Out-Null

        $result = Export-OfficeDocumentImage -PassThru -Path $workbookPath -Sheet Data -Range A1:B2 -OutputPath $outputPath

        Test-Path -LiteralPath $outputPath | Should -BeTrue
        $result.OutputPath | Should -Be ([System.IO.Path]::GetFullPath($outputPath))
    }

    It 'creates a nested output directory and reports the saved chart image path' {
        $workbookPath = Join-Path $TestDrive 'chart.xlsx'
        $outputPath = Join-Path $TestDrive 'chart-output\nested\chart.png'
        $script:exportChartName = $null
        New-OfficeExcel -Path $workbookPath {
            ExcelSheet -Name Data {
                Set-OfficeExcelCell -Address A1 -Value 'Name'
                Set-OfficeExcelCell -Address B1 -Value 'Value'
                Set-OfficeExcelCell -Address A2 -Value 'Alpha'
                Set-OfficeExcelCell -Address B2 -Value 42
                $chart = Add-OfficeExcelChart -Range A1:B2 -Address A4 -Title 'Values' -PassThru
                $script:exportChartName = $chart.Name
            }
        } | Out-Null

        $result = Export-OfficeDocumentImage -PassThru -Path $workbookPath -Sheet Data -Chart $script:exportChartName -OutputPath $outputPath

        Test-Path -LiteralPath $outputPath | Should -BeTrue
        $result.OutputPath | Should -Be ([System.IO.Path]::GetFullPath($outputPath))
    }
}
