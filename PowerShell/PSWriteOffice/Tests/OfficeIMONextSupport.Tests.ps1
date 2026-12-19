BeforeAll {
    $ModuleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '..\PSWriteOffice.psd1'
    }
    Import-Module $ModuleManifest -Global -ErrorAction Stop
    . (Join-Path $PSScriptRoot 'TestHelpers.ps1')
}

Describe 'Expanded OfficeIMO support' {
    It 'detects, structures, chunks, and batch-reads additional text formats' {
        $asciiDocPath = Join-Path $TestDrive 'guide.adoc'
        $latexPath = Join-Path $TestDrive 'paper.tex'
        Set-Content -LiteralPath $asciiDocPath -Encoding UTF8 -Value "= Guide`n`n== Reader`n`nStructured AsciiDoc content."
        Set-Content -LiteralPath $latexPath -Encoding UTF8 -Value '\documentclass{article}\begin{document}\section{Reader}Structured LaTeX content.\end{document}'

        $info = Get-OfficeDocumentInfo -Path $asciiDocPath
        $info.GetType().FullName | Should -Be 'OfficeIMO.OfficeDocumentInfo'
        $info.Detection.GetType().FullName | Should -Be 'OfficeIMO.Reader.ReaderDetectionResult'

        $structured = Read-OfficeDocument -As Structure -Path $asciiDocPath
        $structured.GetType().FullName | Should -Be 'OfficeIMO.Reader.OfficeDocumentStructuredExtractionResult'
        $structured.Records.Count | Should -BeGreaterThan 0

        $hierarchy = Read-OfficeDocument -As Hierarchy -Path $asciiDocPath
        $hierarchy.GetType().FullName | Should -Be 'OfficeIMO.Reader.ReaderChunkHierarchyResult'
        $hierarchy.Chunks.Count | Should -BeGreaterThan 0

        $batch = @(@($asciiDocPath, $latexPath) | Read-OfficeDocument)
        $batch | Should -HaveCount 2
        $batch[0].GetType().FullName | Should -Be 'OfficeIMO.Reader.OfficeDocumentReadResult'

        $reader = New-OfficeDocumentReader -MaxConcurrentReads 2
        $reader.GetType().FullName | Should -Be 'OfficeIMO.Reader.OfficeDocumentReader'
    }

    It 'builds an AsciiDoc file in a content block and edits it in another' {
        $path = Join-Path $TestDrive 'notes.adoc'
        New-OfficeAsciiDoc -Path $path {
            AsciiDocHeading 'Release notes'
            AsciiDocParagraph '= not a title'
        } | Out-Null
        Open-OfficeAsciiDoc -Path $path { AsciiDocParagraph 'Reviewed.' } | Out-Null

        $document = Open-OfficeAsciiDoc -Path $path
        try {
            @($document.Blocks | Where-Object { $_.GetType().Name -eq 'AsciiDocParagraph' }).Count | Should -Be 2
            $document.ToAsciiDoc() | Should -Match '(?m)^== Release notes'
            $document.ToAsciiDoc() | Should -Not -Match '(?m)^= not a title'
        } finally { $document | Close-OfficeAsciiDoc }
    }

    It 'round-trips AsciiDoc and LaTeX through loss-aware Markdown results' {
        $markdown = Open-OfficeMarkdown -Text "# Portable report`n`nA compact conversion contract."
        $asciiDocPath = Join-Path $TestDrive 'portable.adoc'
        $latexPath = Join-Path $TestDrive 'portable.tex'

        $asciiDocResult = $markdown | Convert-OfficeDocument -To AsciiDoc -OutputPath $asciiDocPath -FailOnLoss
        $asciiDocResult.GetType().FullName | Should -Be 'OfficeIMO.OfficeConversionReport'
        $asciiDocResult.HasLoss | Should -BeFalse
        Test-Path -LiteralPath $asciiDocPath | Should -BeTrue
        (Open-OfficeAsciiDoc -Path $asciiDocPath).SyntaxTree.IsLossless | Should -BeTrue
        $asciiDocMarkdown = Convert-OfficeDocument -To Markdown -Path $asciiDocPath -FailOnLoss -AsString
        $asciiDocMarkdown | Should -Match 'Portable report'

        $latexResult = $markdown | Convert-OfficeDocument -To Latex -OutputPath $latexPath -FailOnLoss
        $latexResult.GetType().FullName | Should -Be 'OfficeIMO.OfficeConversionReport'
        $latexResult.HasLoss | Should -BeFalse
        Test-Path -LiteralPath $latexPath | Should -BeTrue
        (Open-OfficeLatex -Path $latexPath).SyntaxTree.IsLossless | Should -BeTrue
        $latexMarkdown = Convert-OfficeDocument -To Markdown -Path $latexPath -FailOnLoss -AsString
        $latexMarkdown | Should -Match 'Portable report'

        $brokenAsciiDocPath = Join-Path $TestDrive 'broken.adoc'
        $brokenAsciiDocOutput = Join-Path $TestDrive 'broken-adoc.md'
        Set-Content -LiteralPath $brokenAsciiDocPath -Encoding UTF8 -Value "----`nunterminated block"
        $failure = { Convert-OfficeDocument -To Markdown -Path $brokenAsciiDocPath -OutputPath $brokenAsciiDocOutput -FailOnLoss -ErrorAction Stop } |
            Should -Throw -PassThru
        $failure.Exception.GetType().FullName | Should -Be 'OfficeIMO.OfficeConversionException'
        $failure.Exception.Report.HasLoss | Should -BeTrue
        $failure.Exception.Report.Diagnostics.Code | Should -Contain 'ADOC001'
        Test-Path -LiteralPath $brokenAsciiDocOutput | Should -BeFalse

        $brokenLatexPath = Join-Path $TestDrive 'broken.tex'
        $brokenLatexOutput = Join-Path $TestDrive 'broken-latex.md'
        Set-Content -LiteralPath $brokenLatexPath -Encoding UTF8 -Value '\textbf{unterminated'
        $failure = { Convert-OfficeDocument -To Markdown -Path $brokenLatexPath -OutputPath $brokenLatexOutput -FailOnLoss -ErrorAction Stop } |
            Should -Throw -PassThru
        $failure.Exception.GetType().FullName | Should -Be 'OfficeIMO.OfficeConversionException'
        $failure.Exception.Report.HasLoss | Should -BeTrue
        $failure.Exception.Report.Diagnostics.Code | Should -Contain 'LATEX001'
        Test-Path -LiteralPath $brokenLatexOutput | Should -BeFalse
    }

    It 'exposes writer modes and line endings as ordinary PowerShell parameters' {
        $asciiSource = Join-Path $TestDrive 'writer-source.adoc'
        $asciiOutput = Join-Path $TestDrive 'writer-output.adoc'
        [System.IO.File]::WriteAllText($asciiSource, "= Title`n`nBody")
        Open-OfficeAsciiDoc -Path $asciiSource |
            Save-OfficeAsciiDoc -Path $asciiOutput -Mode Canonical -LineEnding CRLF
        [System.IO.File]::ReadAllText($asciiOutput) | Should -Match "`r`n"

        $latexSource = Join-Path $TestDrive 'writer-source.tex'
        $latexOutput = Join-Path $TestDrive 'writer-output.tex'
        [System.IO.File]::WriteAllText($latexSource, "\\documentclass{article}`n\\begin{document}`nBody`n\\end{document}")
        Open-OfficeLatex -Path $latexSource |
            Save-OfficeLatex -Path $latexOutput -Mode Canonical -LineEnding LF
        $latexText = [System.IO.File]::ReadAllText($latexOutput)
        $latexText | Should -Match "`n"
        $latexText | Should -Not -Match "`r`n"
    }

    It 'creates and reloads native ODT, ODS, ODP, and ODG packages' {
        $cases = @(
            @{ Kind = 'Text'; Extension = 'odt'; Type = 'OfficeIMO.OpenDocument.OdtDocument' },
            @{ Kind = 'Spreadsheet'; Extension = 'ods'; Type = 'OfficeIMO.OpenDocument.OdsDocument' },
            @{ Kind = 'Presentation'; Extension = 'odp'; Type = 'OfficeIMO.OpenDocument.OdpDocument' },
            @{ Kind = 'Graphics'; Extension = 'odg'; Type = 'OfficeIMO.OpenDocument.OdgDocument' }
        )

        foreach ($case in $cases) {
            $path = Join-Path $TestDrive "native.$($case.Extension)"
            $document = New-OfficeOpenDocument -Kind $case.Kind
            if ($case.Kind -eq 'Graphics') {
                $null = $document.AddPage('Overview')
            }
            $document | Save-OfficeOpenDocument -Path $path -ReportVariable save
            $save.HasLoss | Should -BeFalse
            Test-Path -LiteralPath $path | Should -BeTrue
            (Open-OfficeOpenDocument -Path $path).GetType().FullName | Should -Be $case.Type
        }

        { Open-OfficeOpenDocument -Path $path -LoadOptions @{ MaxInputBytes = 1 } -ErrorAction Stop } |
            Should -Throw '*MaxInputBytes*'
    }

    It 'saves native drawings directly and rejects mismatched drawing extensions before output' {
        $path = Join-Path $TestDrive 'direct.odg'
        $saved = New-OfficeOpenDocument -Kind Graphics -Path $path -PassThru -Content {}
        $saved.FullName | Should -Be $path
        $drawing = Open-OfficeOpenDocument -Path $path
        $drawing.GetType().FullName | Should -Be 'OfficeIMO.OpenDocument.OdgDocument'

        $wrongPath = Join-Path $TestDrive 'drawing.odt'
        { New-OfficeOpenDocument -Kind Graphics -Path $wrongPath -ErrorAction Stop } |
            Should -Throw '*must use the .odg extension*'
        { $drawing | Save-OfficeOpenDocument -Path $wrongPath -ErrorAction Stop } |
            Should -Throw '*must use the .odg extension*'
        Test-Path -LiteralPath $wrongPath | Should -BeFalse

        $whatIfPath = Join-Path $TestDrive 'preview.odg'
        New-OfficeOpenDocument -Kind Graphics -Path $whatIfPath -WhatIf -Content {} | Out-Null
        Test-Path -LiteralPath $whatIfPath | Should -BeFalse
    }

    It 'authors ODT, ODS, and ODP content through PowerShell-native DSL and object surfaces' {
        $textPath = Join-Path $TestDrive 'authored.odt'
        New-OfficeOpenDocument -Kind Text -Path $textPath -Content {
            Add-OfficeOpenDocumentHeading -Text 'Service report' -Level 1
            Add-OfficeOpenDocumentParagraph -Text 'PowerShell-native OpenDocument text.'
        }
        $text = Open-OfficeOpenDocument -Path $textPath
        $text.Paragraphs.Text | Should -Contain 'Service report'
        $text.Paragraphs.Text | Should -Contain 'PowerShell-native OpenDocument text.'

        $spreadsheetPath = Join-Path $TestDrive 'authored.ods'
        New-OfficeOpenDocument -Kind Spreadsheet -Path $spreadsheetPath -Content {
            Add-OfficeOpenDocumentSheet -Name 'Services' -Content {
                Set-OfficeOpenDocumentCell -Row 1 -Column 1 -Value 'Service'
                Set-OfficeOpenDocumentCell -Row 1 -Column 2 -Value 'Healthy'
                Set-OfficeOpenDocumentCell -Row 2 -Column 1 -Value 'Directory'
                Set-OfficeOpenDocumentCell -Row 2 -Column 2 -Value $true
            }
        }
        $spreadsheet = Open-OfficeOpenDocument -Path $spreadsheetPath
        $spreadsheet.GetSheet('Services').Cell(1, 1).Value.AsBoolean() | Should -BeTrue

        $presentationPath = Join-Path $TestDrive 'authored.odp'
        New-OfficeOpenDocument -Kind Presentation -Path $presentationPath -Content {
            Add-OfficeOpenDocumentSlide -Name 'Overview' -Content {
                Add-OfficeOpenDocumentTextBox -Text 'Quarterly review' -Left 1cm -Top 1cm -Width 20cm -Height 3cm
            }
        }
        $presentation = Open-OfficeOpenDocument -Path $presentationPath
        $presentation.Slides | Should -HaveCount 1
        $presentation.Slides[0].Shapes | Should -HaveCount 1

        $objectSpreadsheet = New-OfficeOpenDocument -Kind Spreadsheet
        $sheet = $objectSpreadsheet | Add-OfficeOpenDocumentSheet -Name 'Object' -PassThru
        $cell = $sheet | Set-OfficeOpenDocumentCell -Row 1 -Column 1 -Value 42 -PassThru
        $cell.Value.AsDouble() | Should -Be 42

        $numericValues = @([sbyte]-7, [uint16]8, [uint32]9, [uint64]10)
        for ($column = 0; $column -lt $numericValues.Count; $column++) {
            $numericCell = $sheet | Set-OfficeOpenDocumentCell -Row 2 -Column ($column + 1) -Value $numericValues[$column] -PassThru
            $numericCell.Value.AsDouble() | Should -Be ([double]$numericValues[$column])
        }
    }

    It 'protects OpenDocument destinations and validates conversion extensions' {
        $whatIfPath = Join-Path $TestDrive 'what-if.odt'
        $script:OpenDocumentWhatIfDslRan = $false
        New-OfficeOpenDocument -Kind Text -Path $whatIfPath -WhatIf -Content {
            $script:OpenDocumentWhatIfDslRan = $true
        } | Out-Null
        Test-Path -LiteralPath $whatIfPath | Should -BeFalse
        $script:OpenDocumentWhatIfDslRan | Should -BeFalse

        $script:OpenDocumentInvalidExtensionDslRan = $false
        $invalidDslPath = Join-Path $TestDrive 'invalid-content.ods'
        { New-OfficeOpenDocument -Kind Text -Path $invalidDslPath -Content {
                $script:OpenDocumentInvalidExtensionDslRan = $true
            } -ErrorAction Stop } | Should -Throw '*must use the .odt extension*'
        $script:OpenDocumentInvalidExtensionDslRan | Should -BeFalse

        $signedPath = Join-Path $TestDrive 'signed.odt'
        New-OfficeOpenDocument -Kind Text -Path $signedPath -Content {} | Out-Null
        $stream = [System.IO.File]::Open($signedPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite)
        try {
            $archive = [System.IO.Compression.ZipArchive]::new($stream, [System.IO.Compression.ZipArchiveMode]::Update, $false)
            try {
                $entry = $archive.CreateEntry('META-INF/documentsignatures.xml')
                $writer = [System.IO.StreamWriter]::new($entry.Open())
                try { $writer.Write('<?xml version="1.0"?><signatures/>') } finally { $writer.Dispose() }
            } finally {
                $archive.Dispose()
            }
        } finally {
            $stream.Dispose()
        }

        $signed = Open-OfficeOpenDocument -Path $signedPath
        $signed.Properties.Title = 'Invalidates the preserved signature'
        $rejectedPath = Join-Path $TestDrive 'must-not-exist.odt'
        { $signed | Save-OfficeOpenDocument -Path $rejectedPath -ErrorAction Stop } |
            Should -Throw
        Test-Path -LiteralPath $rejectedPath | Should -BeFalse

        # Asking for the removal is the decision, so it is reported and not refused as loss.
        $odfSaveOptionsType = Get-TestPSWriteOfficeType -AssemblyName 'OfficeIMO.OpenDocument' -TypeName 'OfficeIMO.OpenDocument.OdfSaveOptions' -CommandName 'Save-OfficeOpenDocument'
        $saveOptions = [Activator]::CreateInstance($odfSaveOptionsType)
        $saveOptions.SignatureHandling = 'RemoveInvalidated'
        $unsignedPath = Join-Path $TestDrive 'unsigned.odt'
        $signed | Save-OfficeOpenDocument -Path $unsignedPath -SaveOptions $saveOptions -ReportVariable removal -ErrorAction Stop
        Test-Path -LiteralPath $unsignedPath | Should -BeTrue
        $removal.Diagnostics.Count | Should -BeGreaterThan 0

        $excelPath = Join-Path $TestDrive 'extension-source.xlsx'
        $wrongOutput = Join-Path $TestDrive 'spreadsheet.odt'
        New-OfficeExcel -Path $excelPath { ExcelSheet 'Data' { Set-OfficeExcelCell -Address A1 -Value 'Extension contract' } } | Out-Null
        { Convert-OfficeDocument -Path $excelPath -To Ods -OutputPath $wrongOutput -ErrorAction Stop } |
            Should -Throw '*To and the OutputPath extension must name the same target format*'
        Test-Path -LiteralPath $wrongOutput | Should -BeFalse

        $textPath = Join-Path $TestDrive 'reverse-source.odt'
        $wrongOfficeOutput = Join-Path $TestDrive 'text.xlsx'
        New-OfficeOpenDocument -Kind Text -Path $textPath -Content {} | Out-Null
        { Convert-OfficeDocument -Path $textPath -To Word -OutputPath $wrongOfficeOutput -ErrorAction Stop } |
            Should -Throw '*To and the OutputPath extension must name the same target format*'
        Test-Path -LiteralPath $wrongOfficeOutput | Should -BeFalse

        $wrongNewPath = Join-Path $TestDrive 'new-spreadsheet.odt'
        { New-OfficeOpenDocument -Kind Spreadsheet -Path $wrongNewPath -ErrorAction Stop } |
            Should -Throw '*must use the .ods extension*'
        Test-Path -LiteralPath $wrongNewPath | Should -BeFalse

        $spreadsheet = New-OfficeOpenDocument -Kind Spreadsheet
        $wrongSavePath = Join-Path $TestDrive 'saved-spreadsheet.odt'
        { $spreadsheet | Save-OfficeOpenDocument -Path $wrongSavePath -ErrorAction Stop } |
            Should -Throw '*must use the .ods extension*'
        Test-Path -LiteralPath $wrongSavePath | Should -BeFalse
    }

    It 'round-trips EML, EMLX, MSG, TNEF, and mbox artifacts' {
        $readerOptions = New-OfficeEmailLoadOptions -NoAttachmentContent -PreserveRawSource -MaxAttachmentBytes 25MB
        $readerOptions.IncludeAttachmentContent | Should -BeFalse
        $readerOptions.PreserveRawSource | Should -BeTrue
        $readerOptions.MaxAttachmentBytes | Should -Be 25MB
        $writerOptions = New-OfficeEmailSaveOptions -IncludeBccHeader -Base64LineLength 80
        $writerOptions.IncludeBccHeader | Should -BeTrue
        $mailboxReaderOptions = $readerOptions | New-OfficeEmailMailboxLoadOptions -MaxMessageCount 250
        [object]::ReferenceEquals($mailboxReaderOptions.MessageOptions, $readerOptions) | Should -BeTrue
        $mailboxReaderOptions.MaxMessageCount | Should -Be 250
        $mailboxWriterOptions = $writerOptions | New-OfficeEmailMailboxSaveOptions
        [object]::ReferenceEquals($mailboxWriterOptions.MessageOptions, $writerOptions) | Should -BeTrue
        { New-OfficeEmailSaveOptions -Base64LineLength 78 -ErrorAction Stop } | Should -Throw '*multiple of four*'

        $emailDocumentType = Get-TestPSWriteOfficeType -AssemblyName 'OfficeIMO.Email' -TypeName 'OfficeIMO.Email.EmailDocument' -CommandName 'Save-OfficeEmail'
        $emailAddressType = Get-TestPSWriteOfficeType -AssemblyName 'OfficeIMO.Email' -TypeName 'OfficeIMO.Email.EmailAddress' -CommandName 'Save-OfficeEmail'
        $emailMailboxType = Get-TestPSWriteOfficeType -AssemblyName 'OfficeIMO.Email' -TypeName 'OfficeIMO.Email.EmailMailbox' -CommandName 'Save-OfficeEmailMailbox'
        $emailMailboxEntryType = Get-TestPSWriteOfficeType -AssemblyName 'OfficeIMO.Email' -TypeName 'OfficeIMO.Email.EmailMailboxEntry' -CommandName 'Save-OfficeEmailMailbox'
        $message = $emailDocumentType::Create()
        $message.Subject = 'Native email contract'
        $message.From = [Activator]::CreateInstance($emailAddressType, @('sender@example.test', 'Sender', $null))
        $message.Body.Text = 'OfficeIMO email body'
        $message.Properties['Emlx:Flag:Flagged'] = $true

        $quietEmailPath = Join-Path $TestDrive 'quiet-message.eml'
        @($message | Save-OfficeEmail -Path $quietEmailPath) | Should -HaveCount 0
        Test-Path -LiteralPath $quietEmailPath | Should -BeTrue

        foreach ($extension in 'eml', 'emlx', 'msg', 'dat') {
            $path = Join-Path $TestDrive "message.$extension"
            $format = if ($extension -eq 'dat') { 'Tnef' } else { $null }
            if ($format) {
                $message | Save-OfficeEmail -Path $path -Format $format -ReportVariable result
            } else {
                $message | Save-OfficeEmail -Path $path -ReportVariable result
            }
            $result.GetType().FullName | Should -Be 'OfficeIMO.Email.EmailSaveReport'
            Test-Path -LiteralPath $path | Should -BeTrue
            $reopened = Open-OfficeEmail -Path $path
            $reopened.Subject | Should -Be 'Native email contract'
            if ($extension -eq 'emlx') {
                $reopened.Body.Text | Should -Be 'OfficeIMO email body'
                $reopened.Properties['Emlx:Flag:Flagged'] | Should -BeTrue
                $null = Open-OfficeEmail -Path $path -ReportVariable emlxResult
                $emlxResult.GetType().FullName | Should -Be 'OfficeIMO.Email.EmailLoadReport'
                $emlxResult.Format.ToString() | Should -Be 'Emlx'
            }
        }

        $blocked = $emailDocumentType::Create()
        $blocked.Subject = 'Blocked EMLX journal'
        $blocked.OutlookItemKind = 'Journal'
        $blockedPath = Join-Path $TestDrive 'blocked.emlx'
        { $blocked | Save-OfficeEmail -Path $blockedPath -ErrorAction Stop } |
            Should -Throw '*would lose content*'
        Test-Path -LiteralPath $blockedPath | Should -BeFalse

        $mailbox = $emailMailboxType::Create()
        $mailbox.Messages.Add([Activator]::CreateInstance($emailMailboxEntryType, @($message)))
        $mailboxPath = Join-Path $TestDrive 'mailbox.mbox'
        @($mailbox | Save-OfficeEmailMailbox -Path $mailboxPath) | Should -HaveCount 0
        $mailbox | Save-OfficeEmailMailbox -Path $mailboxPath -ReportVariable mailboxResult
        $mailboxResult.GetType().FullName | Should -Be 'OfficeIMO.Email.EmailSaveReport'
        (Open-OfficeEmailMailbox -Path $mailboxPath).Messages.Count | Should -Be 1
    }

    It 'returns native image export results for Office, HTML, and PDF inputs' {
        $wordPath = Join-Path $TestDrive 'images.docx'
        $excelPath = Join-Path $TestDrive 'images.xlsx'
        $powerPointPath = Join-Path $TestDrive 'images.pptx'
        $pdfPath = Join-Path $TestDrive 'images.pdf'
        New-OfficeWord -Path $wordPath { WordSection { WordParagraph -Text 'Word image' } } | Out-Null
        New-OfficeExcel -Path $excelPath { ExcelSheet 'Data' { Set-OfficeExcelCell -Address A1 -Value 'Excel image' } } | Out-Null
        New-OfficePowerPoint -Path $powerPointPath { PowerPointSlide -Title 'PowerPoint image' } | Out-Null
        New-OfficePdf -Path $pdfPath { PdfParagraph 'PDF image' } | Out-Null

        $quietImagePath = Join-Path $TestDrive 'word-quiet.svg'
        @(Export-OfficeDocumentImage -PassThru -Path $wordPath -OutputPath $quietImagePath -Format Svg) | Should -HaveCount 1
        Test-Path -LiteralPath $quietImagePath | Should -BeTrue

        $results = @(
            Export-OfficeDocumentImage -PassThru -Path $wordPath -OutputPath (Join-Path $TestDrive 'word.svg') -Format Svg
            Export-OfficeDocumentImage -PassThru -Path $excelPath -OutputDirectory (Join-Path $TestDrive 'excel-images') -Format Svg
            Export-OfficeDocumentImage -PassThru -Path $powerPointPath -OutputDirectory (Join-Path $TestDrive 'ppt-images') -Format Svg
            Export-OfficeDocumentImage -PassThru -From Html -Text '<h1>HTML image</h1>' -OutputPath (Join-Path $TestDrive 'html.svg') -Format Svg
            Export-OfficeDocumentImage -PassThru -Path $pdfPath -OutputDirectory (Join-Path $TestDrive 'pdf-images') -Format Svg
            Export-OfficeDocumentImage -PassThru -Path $pdfPath -OutputDirectory (Join-Path $TestDrive 'pdf-webp-images') -Format Webp
        )

        $results.Count | Should -BeGreaterOrEqual 5
        foreach ($result in $results) {
            $result.GetType().FullName | Should -Be 'OfficeIMO.OfficeImageExportResult'
            $result.Bytes.Length | Should -BeGreaterThan 0
        }
        $webp = $results | Where-Object Format -EQ Webp | Select-Object -First 1
        $webp | Should -Not -BeNullOrEmpty
        Test-Path -LiteralPath $webp.OutputPath | Should -BeTrue

        $htmlLines = @('<html><body>', '<h1>Pipeline heading</h1><p>Pipeline body</p>', '</body></html>')
        $pipelineHtmlPath = Join-Path $TestDrive 'pipeline-html.svg'
        $pipelineHtml = @(Export-OfficeDocumentImage -PassThru -Text ($htmlLines -join "`n") -From Html -OutputPath $pipelineHtmlPath -Format Svg)
        $pipelineHtml | Should -HaveCount 1
        $pipelineHtml[0].GetType().FullName | Should -Be 'OfficeIMO.OfficeImageExportResult'
        Test-Path -LiteralPath $pipelineHtmlPath | Should -BeTrue
    }

    It 'writes the requested Word and HTML raster formats and exports Word page batches' {
        $wordPath = Join-Path $TestDrive 'format-images.docx'
        New-OfficeWord -Path $wordPath {
            WordParagraph {
                WordText 'First page'
                WordBreak -BreakType Page
                WordText 'Second page'
            }
        } | Out-Null

        foreach ($format in 'Jpeg', 'Tiff', 'Webp') {
            $extension = if ($format -eq 'Jpeg') { 'jpg' } else { $format.ToLowerInvariant() }
            $wordResult = Export-OfficeDocumentImage -PassThru -Path $wordPath -Page 1 -OutputPath (Join-Path $TestDrive "word.$extension") -Format $format
            $htmlResult = Export-OfficeDocumentImage -PassThru -From Html -Text '<h1>Format contract</h1>' -OutputPath (Join-Path $TestDrive "html.$extension") -Format $format

            foreach ($result in $wordResult, $htmlResult) {
                $result.Format.ToString() | Should -Be $format
                Test-Path -LiteralPath $result.OutputPath | Should -BeTrue
                $bytes = [System.IO.File]::ReadAllBytes($result.OutputPath)
                switch ($format) {
                    Jpeg {
                        ($bytes[0..2] -join ',') | Should -Be '255,216,255'
                    }
                    Tiff {
                        $littleEndian = @($bytes[0], $bytes[1], $bytes[2], $bytes[3]) -join ','
                        $littleEndian -in '73,73,42,0', '77,77,0,42' | Should -BeTrue
                    }
                    Webp {
                        [System.Text.Encoding]::ASCII.GetString($bytes, 0, 4) | Should -Be 'RIFF'
                        [System.Text.Encoding]::ASCII.GetString($bytes, 8, 4) | Should -Be 'WEBP'
                    }
                }
            }
        }

        $batchOptions = New-OfficeWordImageExportOptions -AllowLoss
        $batchFolder = Join-Path $TestDrive 'word-pages'
        $batch = @(Export-OfficeDocumentImage -PassThru -Path $wordPath -Page '1-2' -OutputDirectory $batchFolder -Format Svg -Options $batchOptions)
        $batch | Should -HaveCount 2
        # The default document font varies across runners.
        @($batch | ForEach-Object { $_.Diagnostics } | Where-Object {
            $_.LossKind -ne 'None' -and ($_.LossKind -ne 'Approximation' -or $_.Code -ne [OfficeIMO.OfficeDiagnosticCodes]::FontFamilySubstitution)
        }) | Should -HaveCount 0
        $batch[0].SequenceIndex | Should -Be 0
        $batch[1].SequenceIndex | Should -Be 1
        $batch[0].SequenceCount | Should -Be 2
        $batch[1].SequenceCount | Should -Be 2
        $batch | ForEach-Object { Test-Path -LiteralPath $_.OutputPath | Should -BeTrue }
    }

    It 'releases path-loaded PowerPoint presentations after image export' {
        $powerPointPath = Join-Path $TestDrive 'transient.pptx'
        New-OfficePowerPoint -Path $powerPointPath { PowerPointSlide -Title 'Transient' } | Out-Null

        Export-OfficeDocumentImage -Path $powerPointPath -OutputDirectory (Join-Path $TestDrive 'transient-images') -Format Svg
        Get-OfficeDocumentInfo -Path $powerPointPath -Detailed | Out-Null

        $renamedPath = Join-Path $TestDrive 'transient-renamed.pptx'
        Move-Item -LiteralPath $powerPointPath -Destination $renamedPath
        Test-Path -LiteralPath $renamedPath | Should -BeTrue
    }

    It 'releases path-loaded Office documents after OpenDocument conversion' {
        $wordPath = Join-Path $TestDrive 'convert.docx'
        $excelPath = Join-Path $TestDrive 'convert.xlsx'
        $powerPointPath = Join-Path $TestDrive 'convert.pptx'
        New-OfficeWord -Path $wordPath { WordSection { WordParagraph -Text 'Convert' } } | Out-Null
        New-OfficeExcel -Path $excelPath { ExcelSheet 'Data' { Set-OfficeExcelCell -Address A1 -Value 'Convert' } } | Out-Null
        New-OfficePowerPoint -Path $powerPointPath { PowerPointSlide -Title 'Convert' } | Out-Null

        Convert-OfficeDocument -Path $wordPath -OutputPath (Join-Path $TestDrive 'convert.odt') | Out-Null
        Convert-OfficeDocument -Path $excelPath -OutputPath (Join-Path $TestDrive 'convert.ods') | Out-Null
        Convert-OfficeDocument -Path $powerPointPath -OutputPath (Join-Path $TestDrive 'convert.odp') | Out-Null

        foreach ($source in @($wordPath, $excelPath, $powerPointPath)) {
            $exclusive = [IO.File]::Open($source, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
            $exclusive.Dispose()
        }
        $movedPowerPointPath = Join-Path $TestDrive 'convert-moved.pptx'
        Move-Item -LiteralPath $powerPointPath -Destination $movedPowerPointPath
        Test-Path -LiteralPath $movedPowerPointPath | Should -BeTrue
    }

    It 'returns Word review/comparison and PowerPoint inspection reports' {
        $before = Join-Path $TestDrive 'before.docx'
        $after = Join-Path $TestDrive 'after.docx'
        $redline = Join-Path $TestDrive 'redline.docx'
        $deck = Join-Path $TestDrive 'inspection.pptx'
        New-OfficeWord -Path $before { WordSection { WordParagraph -Text 'Before text' } } | Out-Null
        New-OfficeWord -Path $after { WordSection { WordParagraph -Text 'After text' } } | Out-Null
        New-OfficePowerPoint -Path $deck { PowerPointSlide -Title 'Inspection' } | Out-Null

        $comparison = Compare-OfficeDocument -ReferencePath $before -DifferencePath $after -OutputPath $redline
        $comparison.NativeReport.GetType().FullName | Should -Be 'OfficeIMO.Word.WordComparisonResult'
        Test-Path -LiteralPath $redline | Should -BeTrue
        (Get-OfficeWordReview -Path $redline).GetType().FullName | Should -Be 'OfficeIMO.Word.WordReviewReport'
        (Get-OfficeDocumentInfo -Path $deck -Detailed).Details.GetType().FullName | Should -Be 'OfficeIMO.PowerPoint.PowerPointInspectionReport'
    }

    It 'runs PDF sanitization, XFDF, interaction, overlay, comparison, and rewrite proof' {
        $pdfPath = Join-Path $TestDrive 'advanced.pdf'
        $safePath = Join-Path $TestDrive 'advanced-safe.pdf'
        $overlayPath = Join-Path $TestDrive 'advanced-overlay.svg'
        New-OfficePdf -Path $pdfPath { PdfParagraph 'Advanced PDF proof' } | Out-Null

        $sanitized = Optimize-OfficePdf -Sanitize -PassThru -Path $pdfPath -OutputPath $safePath
        $sanitized.GetType().FullName | Should -Be 'OfficeIMO.OfficeHiddenDataResult'
        $sanitized.Report.Format | Should -Be 'PDF'
        Test-Path -LiteralPath $safePath | Should -BeTrue
        (Export-OfficePdfXfdf -Path $pdfPath) | Should -Match '<xfdf'
        (Get-OfficePdfInteractionMap -Path $pdfPath).GetType().FullName | Should -Be 'OfficeIMO.Pdf.PdfPageInteractionMap'
        (Export-OfficePdfLayoutOverlay -Path $pdfPath -OutputPath $overlayPath -PassThru).GetType().FullName |
            Should -Be 'OfficeIMO.OfficeImageExportResult'
        Test-Path -LiteralPath $overlayPath | Should -BeTrue
        (Compare-OfficeDocument -Visual -ReferencePath $pdfPath -DifferencePath $pdfPath).NativeReport.GetType().FullName |
            Should -Be 'OfficeIMO.Pdf.PdfVisualComparisonReport'
        @((Test-OfficeDocument -Path $pdfPath -Check Structure -Options @{ DifferencePath = $safePath }).NativeReports | ForEach-Object { $_.GetType().FullName }) |
            Should -Contain 'OfficeIMO.Pdf.PdfRewritePreservationReport'

        $formPdfPath = Join-Path $TestDrive 'advanced-form.pdf'
        New-OfficePdf -Path $formPdfPath {
            PdfParagraph 'Advanced PDF form proof'
            PdfFormField -Name 'Reviewer' -Type Text -Value 'Initial'
        } | Out-Null
        $xfdf = Export-OfficePdfXfdf -Path $formPdfPath
        $xfdfLines = @(($xfdf -replace '><', ">`n<") -split "`n")
        $xfdfOutput = Join-Path $TestDrive 'advanced-xfdf.pdf'
        $imported = @($xfdfLines | Import-OfficePdfXfdf -Path $formPdfPath -OutputPath $xfdfOutput -PassThru)
        $imported | Should -HaveCount 1
        try {
            $imported[0].GetType().FullName | Should -Be 'OfficeIMO.Pdf.PdfDocument'
            $imported[0].Read().Text | Should -Match 'Advanced PDF form proof'
        } finally {
            if ($imported[0] -is [IDisposable]) { $imported[0].Dispose() }
        }
        Test-Path -LiteralPath $xfdfOutput | Should -BeTrue

        $xfdfPath = Join-Path $TestDrive 'advanced.xfdf'
        Set-Content -LiteralPath $xfdfPath -Value $xfdf -Encoding UTF8
        $boundedOutput = Join-Path $TestDrive 'bounded-xfdf.pdf'
        $failure = { Import-OfficePdfXfdf -Path $formPdfPath -XfdfPath $xfdfPath -OutputPath $boundedOutput -MaxXfdfSize 8 -ErrorAction Stop } |
            Should -Throw -PassThru
        $failure.Exception.GetType().FullName | Should -Be 'OfficeIMO.OfficeLimitExceededException'
        Test-Path -LiteralPath $boundedOutput | Should -BeFalse

        $pdfReadOptionsType = Get-TestPSWriteOfficeType -AssemblyName 'OfficeIMO.Pdf' -TypeName 'OfficeIMO.Pdf.PdfLoadOptions' -CommandName 'New-OfficePdfVisualComparisonOptions'
        $differenceReadOptions = [Activator]::CreateInstance($pdfReadOptionsType)
        $differenceReadOptions.MaxInputBytes = 1
        { Compare-OfficeDocument -Visual -ReferencePath $pdfPath -DifferencePath $pdfPath -Options (New-OfficePdfVisualComparisonOptions -DifferenceLoadOptions $differenceReadOptions) -ErrorAction Stop } |
            Should -Throw

        $boundedSanitizedOutput = Join-Path $TestDrive 'bounded-sanitized.pdf'
        { Optimize-OfficePdf -Sanitize -PassThru -Path $pdfPath -OutputPath $boundedSanitizedOutput -LoadOptions $differenceReadOptions -ErrorAction Stop } |
            Should -Throw
        Test-Path -LiteralPath $boundedSanitizedOutput | Should -BeFalse

        $boundedPdfImportOutput = Join-Path $TestDrive 'bounded-source-import.pdf'
        { Import-OfficePdfXfdf -Path $formPdfPath -Xfdf $xfdf -OutputPath $boundedPdfImportOutput -ReadOptions $differenceReadOptions -ErrorAction Stop } |
            Should -Throw
        Test-Path -LiteralPath $boundedPdfImportOutput | Should -BeFalse

        { Export-OfficePdfXfdf -Path $formPdfPath -ReadOptions $differenceReadOptions -ErrorAction Stop } |
            Should -Throw

        $rewriteOptionsType = Get-TestPSWriteOfficeType -AssemblyName 'OfficeIMO.Pdf' -TypeName 'OfficeIMO.Pdf.PdfRewritePreservationOptions' -CommandName 'New-OfficePdfRewriteOptions'
        $rewriteOptions = [Activator]::CreateInstance($rewriteOptionsType)
        $rewriteOptions.RewrittenReadOptions = $differenceReadOptions
        { Test-OfficeDocument -Path $pdfPath -Check Structure -Options $rewriteOptions, @{ DifferencePath = $safePath } -ErrorAction Stop } |
            Should -Throw
    }

    It 'builds offline Google Docs and Sheets plans and request batches' {
        $wordPath = Join-Path $TestDrive 'google.docx'
        $excelPath = Join-Path $TestDrive 'google.xlsx'
        New-OfficeWord -Path $wordPath { WordSection { WordParagraph -Text 'Google plan' } } | Out-Null
        New-OfficeExcel -Path $excelPath { ExcelSheet 'Data' { Set-OfficeExcelCell -Address A1 -Value 'Google plan' } } | Out-Null

        (Export-OfficeWordGoogleDocs -Path $wordPath -Mode Plan).GetType().FullName |
            Should -Be 'OfficeIMO.Word.GoogleDocs.GoogleDocsTranslationPlan'
        (Export-OfficeWordGoogleDocs -Path $wordPath -Mode Batch).GetType().FullName |
            Should -Be 'OfficeIMO.Word.GoogleDocs.GoogleDocsBatch'
        (Export-OfficeExcelGoogleSheets -Path $excelPath -Mode Plan).GetType().FullName |
            Should -Be 'OfficeIMO.Excel.GoogleSheets.GoogleSheetsTranslationPlan'
        (Export-OfficeExcelGoogleSheets -Path $excelPath -Mode Batch).GetType().FullName |
            Should -Be 'OfficeIMO.Excel.GoogleSheets.GoogleSheetsBatch'
    }
}
