BeforeAll {
    $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) { $env:PSWRITEOFFICE_MODULE_MANIFEST } else { Join-Path $PSScriptRoot '../PSWriteOffice.psd1' }
    Import-Module $moduleManifest -Global -ErrorAction Stop
}

Describe 'Conversion capability discovery' {
    It 'returns native fidelity evidence and intersects exact extensions and IDs' {
        $route = @(Get-OfficeDocumentCapability -Conversion -Id DOCX-PDF -From 'DOCX' -To '.PDF')
        $route | Should -HaveCount 1
        $route[0].Id | Should -Be 'docx-pdf'
        $route[0].PackageId | Should -Be 'OfficeIMO.Word.Pdf'
        $route[0].KnownLimitations | Should -Not -BeNullOrEmpty
        $route[0].SupportEvidence | Should -Not -BeNullOrEmpty
        $route[0].TextFormattingContract | Should -Not -BeNullOrEmpty
        @(Get-OfficeDocumentCapability -Conversion -Id docx-pdf -To docx) | Should -HaveCount 0
        @(Get-OfficeDocumentCapability -Conversion -Id no-such-route) | Should -HaveCount 0
        $families = @(Get-OfficeDocumentCapability -Conversion -From Word -To Pdf)
        $families.Id | Should -Contain 'docx-pdf'
        { Get-OfficeDocumentCapability -Conversion -From no-such-format -ErrorAction Stop } | Should -Throw '*supported format*'
    }

    It 'reports installed executable routes without describing unavailable converters as executable' {
        $executable = @(Get-OfficeDocumentCapability -Conversion -Executable)
        $executable.Id | Should -Contain 'docx-pdf'
        $executable.Id | Should -Contain 'pdf-docx'
        $executable.ConversionSupported | Should -Not -Contain $false
        $executable.ConversionCommand | Should -Not -Contain $null
        $executable.ConversionCommand | Select-Object -Unique | Should -Be 'Convert-OfficeDocument'
        $pdf = @(Get-OfficeDocumentCapability -Conversion -Executable -To Pdf)
        $pdf.Id | Should -Contain 'docx-pdf'
        $pdf.Id | Should -Not -Contain 'pdf-docx'
        @($pdf | Where-Object TargetExtension -NE '.pdf') | Should -HaveCount 0
    }

    It 'discovers the Notebook conversion family across native and imported file extensions' {
        $toPdf = @(Get-OfficeDocumentCapability -Conversion -Executable -From Notebook -To .pdf)
        $toPdf.Id | Should -Contain 'notebook-pdf'
        $toPdf.Id | Should -Contain 'notebook-source-pdf'
        (Get-OfficeDocumentCapability -Conversion -Executable -From .qmd -To Notebook).Id | Should -Be 'notebook-source-ipynb'
        @(Get-OfficeDocumentCapability -Conversion -Id notebook-pdf -From Json) | Should -HaveCount 0
    }

    It 'converts JSON with comments and JSON5 to ordinary data and keeps the source' {
        $comments = Join-Path $TestDrive 'settings.jsonc'
        $json5 = Join-Path $TestDrive 'settings.json5'
        Set-Content -LiteralPath $comments -Value "{ // comment`n`"port`": 8080,`n}"
        Set-Content -LiteralPath $json5 -Value "{ // comment`nport: 0x1F90 }"
        foreach ($source in $comments, $json5) {
            $destination = "$source.yaml"
            Convert-OfficeDocument -Path $source -OutputPath $destination -ErrorAction Stop | Out-Null
            (Get-Content -LiteralPath $destination -Raw).Trim() | Should -Be 'port: 8080'
            { Convert-OfficeDocument -Path $destination -OutputPath $source -ErrorAction Stop } | Should -Throw '*comments*'
            Get-Content -LiteralPath $source -Raw | Should -Match 'comment'
        }
    }

    It 'converts an unsaved notebook passed as -Document' {
        $notebook = New-OfficeJupyter
        try {
            $notebook | Add-OfficeJupyterCell -Kind Markdown -Source '# Unsaved review notes'
            $destination = Join-Path $TestDrive 'notes.md'
            Convert-OfficeDocument -Document $notebook -OutputPath $destination -ErrorAction Stop | Out-Null
            Get-Content -LiteralPath $destination -Raw | Should -Match 'Unsaved review notes'
        } finally { $notebook | Close-OfficeJupyter }
    }

    It 'runs an explicit HTML conversion route for an FB2 ZIP' {
        $source = Join-Path $PSScriptRoot '../../../Sources/OfficeIMO.Fb2.Tests/Fixtures/harbour.fb2.zip'
        $destination = Join-Path $TestDrive 'harbour.html'

        Convert-OfficeDocument -LiteralPath $source -OutputPath $destination -Route 'ebook-fb2-html' -ErrorAction Stop | Out-Null

        Get-Content -LiteralPath $destination -Raw | Should -Match 'Signal received\.'
    }

    It 'accepts pipeline route IDs without mutating canonical rows on repeated queries' {
        $rows = @([pscustomobject]@{ Id = 'docx-pdf' }, [pscustomobject]@{ Id = 'pdf-docx' }) |
            Get-OfficeDocumentCapability -Conversion
        @($rows) | Should -HaveCount 2
        @(Get-OfficeDocumentCapability -Conversion -Id docx-pdf) | Should -HaveCount 1
        @(Get-OfficeDocumentCapability -Conversion -Id docx-pdf) | Should -HaveCount 1
    }

    It 'saves Project reports from one plan as PDF and Excel' {
        $project = New-OfficeProject -Name Delivery -StartDate '2026-11-02 08:00'
        try {
            $project | Add-OfficeProjectTask -Name Build -DurationDays 2
            $view = $project | Get-OfficeProjectView -Kind Gantt
            foreach ($name in 'delivery.pdf', 'delivery.xlsx') {
                ($view | Export-OfficeProjectReport -Path (Join-Path $TestDrive $name) -PassThru).Length | Should -BeGreaterThan 100
            }
        } finally { $project | Close-OfficeProject }
    }
}

Describe 'HTML stylesheet files' {
    BeforeAll {
        $root = Join-Path $TestDrive 'stylesheet-files'
        New-Item -ItemType Directory -Path $root | Out-Null
        Set-Content -LiteralPath (Join-Path $root 'Notes.md') -Value "# Notes`n`nReady."
        Set-Content -LiteralPath (Join-Path $root 'Letter.rtf') -Value '{\rtf1\ansi Ready.\par}'
        New-OfficeWord -Path (Join-Path $root 'Report.docx') { WordParagraph -Text 'Ready.' } | Out-Null
        New-OfficeExcel -Path (Join-Path $root 'Budget.xlsx') { ExcelSheet 'Data' { Set-OfficeExcelCell A1 'Ready.' } } | Out-Null
        New-OfficePowerPoint -Path (Join-Path $root 'Deck.pptx') { PowerPointSlide { PowerPointTextBox -Text 'Ready.' } } | Out-Null
        Convert-OfficeDocument -Path (Join-Path $root 'Report.docx') -OutputPath (Join-Path $root 'Scan.pdf') | Out-Null
    }

    It 'writes the built-in styles of <Source> to a linked .css file next to the page' -ForEach @(
        @{ Source = 'Notes.md'; Options = { New-OfficeMarkdownHtmlOptions -Shell Document -Style Clean -DefaultStyles ExternalFile } }
        @{ Source = 'Letter.rtf'; Options = { New-OfficeRtfHtmlOptions -DefaultStyles ExternalFile } }
        @{ Source = 'Report.docx'; Options = { New-OfficeWordHtmlOptions -DefaultStyles ExternalFile } }
        @{ Source = 'Budget.xlsx'; Options = { New-OfficeExcelHtmlOptions -DefaultStyles ExternalFile } }
        @{ Source = 'Deck.pptx'; Options = { New-OfficePowerPointHtmlOptions -DefaultStyles ExternalFile } }
        @{ Source = 'Scan.pdf'; Options = { New-OfficePdfHtmlOptions -DefaultStyles ExternalFile } }
    ) {
        $name = [IO.Path]::GetFileNameWithoutExtension($Source)
        $folder = Join-Path $root $name
        New-Item -ItemType Directory -Path $folder | Out-Null
        $page = Join-Path $folder "$name.html"

        Convert-OfficeDocument -Path (Join-Path $root $Source) -To Html -OutputPath $page -Options (& $Options) -ErrorAction Stop | Out-Null

        $stylesheet = @(Get-ChildItem -LiteralPath $folder -Filter '*.css')
        $stylesheet | Should -HaveCount 1
        $stylesheet[0].Length | Should -BeGreaterThan 0
        $html = Get-Content -LiteralPath $page -Raw
        $html | Should -Match ('<link[^>]+href="' + [regex]::Escape($stylesheet[0].Name) + '"')
        $html | Should -Not -Match '<style'
    }

    It 'picks the OpenDocument kind of each batch from its sources and refuses a mixed batch' {
        $word = Join-Path $TestDrive 'open-document.docx'; $excel = Join-Path $TestDrive 'open-document.xlsx'
        $output = Join-Path $TestDrive 'open-document'
        New-OfficeWord -Path $word { WordParagraph -Text 'Text' }
        New-OfficeExcel -Path $excel { ExcelSheet 'Data' { Set-OfficeExcelCell -Address A1 -Value 1 } }

        foreach ($source in $word, $excel) { $null = Convert-OfficeDocument -Path $source -To OpenDocument -OutputDirectory $output -ErrorAction Stop }
        (Get-ChildItem -LiteralPath $output -Name | Sort-Object) -join ',' | Should -Be 'open-document.ods,open-document.odt'

        $mixed = Join-Path $TestDrive 'open-document-mixed'
        { Convert-OfficeDocument -Path $word, $excel -To OpenDocument -OutputDirectory $mixed -ErrorAction Stop } | Should -Throw
        Test-Path -LiteralPath $mixed | Should -BeFalse
    }
}
