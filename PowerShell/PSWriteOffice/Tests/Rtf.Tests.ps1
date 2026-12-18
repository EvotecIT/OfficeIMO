BeforeAll {
    $ModuleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '..\PSWriteOffice.psd1'
    }
    Import-Module $ModuleManifest -Global -ErrorAction Stop
}

Describe 'RTF cmdlets' {
    It 'converts HTML to RTF and RTF back to HTML' {
        $rtfPath = Join-Path $TestDrive 'HtmlSource.rtf'
        $htmlPath = Join-Path $TestDrive 'HtmlRoundtrip.html'

        Convert-OfficeDocument -To Rtf -From Html -Text '<h1>Status</h1><p>Ready for HTML bridge</p>' -OutputPath $rtfPath |
            Should -BeOfType OfficeIMO.OfficeConversionReport

        Test-Path -LiteralPath $rtfPath | Should -BeTrue
        $html = Convert-OfficeDocument -To Html -Path $rtfPath -AsString
        $html | Should -Match 'Ready for HTML bridge'

        Convert-OfficeDocument -To Html -Path $rtfPath -OutputPath $htmlPath |
            Should -BeOfType OfficeIMO.OfficeConversionReport
        (Get-Content -LiteralPath $htmlPath -Raw) | Should -Match 'Ready for HTML bridge'
    }

    It 'converts RTF to HTML with the RTF HTML options' {
        $rtfPath = Join-Path $TestDrive 'Options.rtf'
        Set-Content -LiteralPath $rtfPath -Value '{\rtf1\ansi{\info{\title Draft}{\author Ada Lovelace}}Ready for review.\par}'
        $options = New-OfficeRtfHtmlOptions -Title 'Review' -DefaultStyles Link -StylesheetHref 'site.css' -NoMetadata
        $options | Should -BeOfType OfficeIMO.Html.RtfHtmlExportOptions

        $html = Convert-OfficeDocument -Path $rtfPath -To Html -AsString -Options $options

        $html | Should -Match 'Ready for review'
        $html | Should -Match '<title>Review</title>'
        $html | Should -Match '<link[^>]+href="site.css"'
        $html | Should -Not -Match 'Ada Lovelace'
        $default = Convert-OfficeDocument -Path $rtfPath -To Html -AsString
        $default | Should -Match 'Ada Lovelace'
    }

    It 'converts Word to RTF and RTF back to Word' {
        $docPath = Join-Path $TestDrive 'WordSource.docx'
        $rtfPath = Join-Path $TestDrive 'WordSource.rtf'
        $roundtripPath = Join-Path $TestDrive 'WordRoundtrip.docx'

        New-OfficeWord -Path $docPath {
            Add-OfficeWordSection {
                Add-OfficeWordParagraph -Text 'Word RTF bridge'
            }
        } | Out-Null

        Convert-OfficeDocument -To Rtf -Path $docPath -OutputPath $rtfPath |
            Should -BeOfType OfficeIMO.OfficeConversionReport
        Convert-OfficeDocument -To Word -Path $rtfPath -OutputPath $roundtripPath |
            Should -BeOfType OfficeIMO.OfficeConversionReport

        $document = Open-OfficeWord -Path $roundtripPath -ReadOnly
        try {
            ($document.Paragraphs | ForEach-Object Text) -join "`n" | Should -Match 'Word RTF bridge'
        } finally {
            $document.Dispose()
        }
    }

    It 'converts RTF to PDF and PDF back to RTF files' {
        $rtfPath = Join-Path $TestDrive 'PdfSource.rtf'
        $pdfPath = Join-Path $TestDrive 'PdfSource.pdf'
        $roundtripRtf = Join-Path $TestDrive 'PdfRoundtrip.rtf'

        New-OfficeRtf -Path $rtfPath { RtfParagraph 'RTF PDF bridge' }

        Convert-OfficeDocument -To Pdf -Path $rtfPath -OutputPath $pdfPath |
            Should -BeOfType OfficeIMO.OfficeConversionReport
        Test-Path -LiteralPath $pdfPath | Should -BeTrue
        ([System.IO.File]::ReadAllBytes($pdfPath)[0..3] -join ',') | Should -Be '37,80,68,70'

        Convert-OfficeDocument -To Rtf -Path $pdfPath -OutputPath $roundtripRtf |
            Should -BeOfType OfficeIMO.OfficeConversionReport
        (Open-OfficeRtf -Path $roundtripRtf).ToRtf(@{ PreserveSource = $true }) | Should -Match 'RTF PDF bridge'
    }

    It 'creates and reads RTF files through OfficeIMO.Rtf' {
        $path = Join-Path $TestDrive 'Report.rtf'

        $file = New-OfficeRtf -Path $path -PassThru { RtfParagraph 'Summary'; RtfParagraph 'Ready for review' }

        $file | Should -BeOfType System.IO.FileInfo
        Test-Path -LiteralPath $path | Should -BeTrue

        $rtf = Open-OfficeRtf -Path $path
        $rtf.GetType().FullName | Should -Be 'OfficeIMO.Rtf.RtfDocument'
        $rtf.Paragraphs.Count | Should -Be 2
        $rtf.Paragraphs[0].ToPlainText() | Should -Be 'Summary'
        $rtf.ToRtf(@{ PreserveSource = $true }) | Should -Match 'Ready for review'
    }

    It 'replaces text in place and returns the number of replacements' {
        $path = Join-Path $TestDrive 'Tickets.rtf'
        New-OfficeRtf -Path $path { RtfParagraph 'Draft: TICKET-12 and ticket-7' }

        Update-OfficeRtfText -Path $path -Pattern 'TICKET-(\d+)' -Replacement '#$1' -CaseSensitive | Should -Be 1
        Update-OfficeRtfText -LiteralPath $path -Pattern 'draft' -Replacement 'Final' -SimpleMatch | Should -Be 1
        Update-OfficeRtfText -Path $path -Pattern 'missing' -Replacement 'x' -SimpleMatch -WhatIf | Should -BeNullOrEmpty

        $rtf = Open-OfficeRtf -Path $path
        $rtf.Paragraphs[0].ToPlainText() | Should -Be 'Final: #12 and ticket-7'
    }

    It 'replaces text in the document of an editing block' {
        $path = Join-Path $TestDrive 'Block.rtf'
        New-OfficeRtf -Path $path { RtfParagraph 'Status: Draft' }

        Open-OfficeRtf -Path $path {
            $script:counts = @(Update-OfficeRtfText -Pattern 'Draft' -Replacement 'Approved')
        }

        $script:counts | Should -Be @(1)
        (Open-OfficeRtf -Path $path).Paragraphs[0].ToPlainText() | Should -Be 'Status: Approved'
    }

    It 'links a paragraph to a bookmark and returns the paragraph it added' {
        $document = New-OfficeRtf
        try {
            $paragraph = Add-OfficeRtfParagraph -Document $document -Text 'See the summary' -Bold -LinkBookmark 'summary' -PassThru
            $paragraph | Should -BeOfType OfficeIMO.Rtf.RtfParagraph
            [object]::ReferenceEquals($paragraph, $document.Paragraphs[-1]) | Should -BeTrue
            $path = Join-Path $TestDrive 'bookmark-link.rtf'
            Save-OfficeRtf -Document $document -Path $path
            $rtf = [IO.File]::ReadAllText($path)
            $rtf | Should -Match 'HYPERLINK \\\\l "summary"'
            $rtf | Should -Match '\\b\b'
            (Open-OfficeRtf -Path $path).Paragraphs[0].ToPlainText() | Should -Be 'See the summary'
        } finally { $document.Dispose() }

        { Add-OfficeRtfParagraph -Document (New-OfficeRtf) -Text x -Link 'docs/readme.md' } | Should -Throw '*absolute URL*'
    }
}
