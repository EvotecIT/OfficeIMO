Describe 'Positions count from 1' {
    BeforeAll {
        $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) { $env:PSWRITEOFFICE_MODULE_MANIFEST } else { Join-Path $PSScriptRoot '../PSWriteOffice.psd1' }
        Import-Module $moduleManifest -Global -ErrorAction Stop
    }

    It 'refuses 0 for -<Parameter> of <Command>' -TestCases @(
        @{ Command = 'Set-OfficeOpenDocumentCell'; Parameter = 'Row'; Others = @{ Column = 1; Value = 'x' } }
        @{ Command = 'Set-OfficeOpenDocumentCell'; Parameter = 'Column'; Others = @{ Row = 1; Value = 'x' } }
        @{ Command = 'Move-OfficePowerPointSection'; Parameter = 'Position'; Others = @{ Name = 'x' } }
        @{ Command = 'Set-OfficePowerPointLayoutPlaceholder'; Parameter = 'Level'; Others = @{ Type = 'Body' } }
        @{ Command = 'Get-OfficeNotebookCell'; Parameter = 'Index'; Others = @{} }
        @{ Command = 'Remove-OfficeNotebookCell'; Parameter = 'Index'; Others = @{} }
        @{ Command = 'Move-OfficeNotebookCell'; Parameter = 'Index'; Others = @{ DestinationIndex = 1 } }
        @{ Command = 'Move-OfficeNotebookCell'; Parameter = 'DestinationIndex'; Others = @{ Index = 1 } }
        @{ Command = 'Get-OfficeNotebookOutput'; Parameter = 'Index'; Others = @{} }
        @{ Command = 'Invoke-OfficeNotebook'; Parameter = 'CellIndex'; Others = @{} }
    ) {
        param($Command, $Parameter, $Others)
        $arguments = $Others.Clone()
        $arguments[$Parameter] = 0
        { & $Command @arguments } | Should -Throw -ErrorId "ParameterArgumentValidationError,*"
    }

    It 'writes the first OpenDocument cell and completes the first Markdown task' {
        $book = New-OfficeOpenDocument -Kind Spreadsheet
        $sheet = $book | Add-OfficeOpenDocumentSheet -Name 'Data' -PassThru
        $sheet | Set-OfficeOpenDocumentCell -Row 1 -Column 2 -Value 'B1'
        $sheet.Cell(0, 1).Text | Should -Be 'B1'

        $text = New-OfficeMarkdown | Add-OfficeMarkdownTaskList -Items 'First', 'Second' -Completed 1 -PassThru
        $text.ToMarkdown() | Should -Match '\[x\] First'
        { $text | Add-OfficeMarkdownTaskList -Items 'First' -Completed 0 } | Should -Throw '*start at 1*'
    }

    It 'selects, moves and removes notebook cells by position' {
        $path = Join-Path $TestDrive 'cells.ipynb'
        @{ nbformat = 4; nbformat_minor = 5; metadata = @{}; cells = @('one', 'two', 'three' | ForEach-Object {
            @{ id = $_; cell_type = 'markdown'; metadata = @{}; source = $_ }
        }) } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $path
        $notebook = Open-OfficeNotebook $path
        try {
            ($notebook | Get-OfficeNotebookCell -Index 1).Id | Should -Be 'one'
            { $notebook | Get-OfficeNotebookCell -Index 4 -ErrorAction Stop } | Should -Throw '*from 1 to 3*'
            $notebook | Move-OfficeNotebookCell -Index 3 -DestinationIndex 1
            $notebook | Remove-OfficeNotebookCell -Index 2 -Confirm:$false
            @($notebook | Get-OfficeNotebookCell).Id -join ',' | Should -Be 'three,two'
        } finally { $notebook | Close-OfficeNotebook }
    }
}
