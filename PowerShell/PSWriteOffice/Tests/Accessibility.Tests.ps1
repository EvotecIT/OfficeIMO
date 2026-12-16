BeforeAll {
    $ModuleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '..\PSWriteOffice.psd1'
    }
    Import-Module $ModuleManifest -Global -ErrorAction Stop

    function New-MergedWorkbook([string] $Path) {
        $workbook = [OfficeIMO.Excel.ExcelDocument]::Create($Path)
        try {
            $sheet = $workbook.AddSheet('Data')
            [OfficeIMO.Excel.ExcelCellFluent]::Value($sheet.Cell(1, 1), 'Total') | Out-Null
            $sheet.Range('A1:B1').Merge() | Out-Null
            $workbook.Save()
        } finally { $workbook.Dispose() }
    }
}

Describe 'Test-OfficeDocument -Check Accessibility' {
    It 'reports accessibility findings with locations and leaves the input unchanged' {
        $workbook = Join-Path $TestDrive 'merged.xlsx'
        New-MergedWorkbook $workbook
        $hash = (Get-FileHash -LiteralPath $workbook).Hash

        $report = Get-ChildItem -LiteralPath $workbook | Test-OfficeDocument -Check Accessibility

        $report.IsValid | Should -BeTrue
        $merged = @($report.Diagnostics | Where-Object Code -EQ 'accessibility-merged-cells')
        $merged.Count | Should -Be 1
        $merged[0].Location | Should -Be 'Data!A1:B1'
        $merged[0].Severity.ToString() | Should -Be 'Warning'
        (Get-FileHash -LiteralPath $workbook).Hash | Should -Be $hash
    }

    It 'applies the accessibility profile, Quiet thresholds and SARIF output' {
        $workbook = Join-Path $TestDrive 'strict.xlsx'
        New-MergedWorkbook $workbook

        Test-OfficeDocument -Path $workbook -Check Accessibility -Quiet | Should -BeTrue
        Test-OfficeDocument -Path $workbook -Check Accessibility -Quiet -IncludeWarnings | Should -BeFalse
        $strict = Test-OfficeDocument -Path $workbook -Check Accessibility -AccessibilityProfile Strict
        $strict.IsValid | Should -BeFalse
        @($strict.Diagnostics | Where-Object Code -EQ 'accessibility-missing-document-title').Count | Should -Be 1

        $sarif = Test-OfficeDocument -Path $workbook -Check Accessibility -Sarif | ConvertFrom-Json
        $sarif.version | Should -Be '2.1.0'
        $sarif.runs[0].results.ruleId | Should -Contain 'accessibility-merged-cells'
        { Test-OfficeDocument -Path $workbook -Check Structure -Sarif } | Should -Throw '*add Accessibility to -Check*'
        { Test-OfficeDocument -Path $workbook -Check Accessibility -Sarif -Quiet } | Should -Throw -ErrorId 'AmbiguousParameterSet,*'
    }

    It 'reports an unreadable file in a batch and still checks the rest' {
        $broken = Join-Path $TestDrive 'broken.xlsx'
        Set-Content -LiteralPath $broken -Value 'not a workbook'
        $workbook = Join-Path $TestDrive 'batch.xlsx'
        New-MergedWorkbook $workbook

        $reports = @(Test-OfficeDocument -LiteralPath $broken, $workbook -Check Accessibility -ErrorAction SilentlyContinue -ErrorVariable failures)

        $reports.Count | Should -Be 1
        $failures.Count | Should -Be 1
        $failures[0].FullyQualifiedErrorId | Should -BeLike 'validation-read-failed,*'
        $failures[0].TargetObject | Should -Be $broken
    }

    It 'inspects an open document including unsaved edits' {
        $workbook = Join-Path $TestDrive 'open.xlsx'
        New-MergedWorkbook $workbook
        $document = Open-OfficeExcel -Path $workbook
        try {
            $document.Sheets[0].Range('A3:B3').Merge() | Out-Null
            $report = Test-OfficeDocument -Document $document -Check Accessibility
            @($report.Diagnostics | Where-Object Code -EQ 'accessibility-merged-cells').Count | Should -Be 2
        } finally { Close-OfficeExcel -Document $document }
    }
}
