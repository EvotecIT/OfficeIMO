BeforeAll {
    $ModuleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '..\PSWriteOffice.psd1'
    }
    Import-Module $ModuleManifest -Global -ErrorAction Stop
}

Describe 'Markdown cmdlets' {
    It 'parses Markdown text into a document' {
        $doc = Open-OfficeMarkdown -Text "# Title`n`nHello"
        $doc.GetType().FullName | Should -Be 'OfficeIMO.Markdown.MarkdownDocument'
    }

    It 'supports reader profiles when parsing Markdown' {
        $doc = Open-OfficeMarkdown -Text "---`ntitle: Test`n---`n# Title" -LoadOptions (New-OfficeMarkdownLoadOptions -Profile CommonMark)
        $doc.HasDocumentHeader | Should -BeFalse
    }

    It 'converts objects to Markdown tables' {
        $rows = @(
            [pscustomobject]@{ Name = 'Alpha'; Value = 1 }
            [pscustomobject]@{ Name = 'Beta'; Value = 2 }
        )

        $markdown = $rows | ConvertTo-OfficeMarkdown
        $markdown | Should -Match 'Name'
        $markdown | Should -Match 'Value'
    }

    It 'converts Markdown to HTML' {
        $html = Convert-OfficeDocument -To Html -From Markdown -Text "# Title`n`nHello" -AsString
        $html | Should -Match '<h1'
        $html | Should -Match 'Title'
    }

    It 'converts HTML to Markdown' {
        $markdown = Convert-OfficeDocument -Text '<h1>Title</h1><p>Hello</p>' -From Html -To Markdown -AsString
        $markdown | Should -Match '# Title'
        $markdown | Should -Match 'Hello'
    }

    It 'converts HTML to a Markdown document' {
        $doc = Open-OfficeMarkdown -Text (Convert-OfficeDocument -Text '<h1>Title</h1><p>Hello</p>' -From Html -To Markdown -AsString)
        $doc.GetType().FullName | Should -Be 'OfficeIMO.Markdown.MarkdownDocument'
        $doc.ToMarkdown() | Should -Match '# Title'
    }

    It 'gets heading metadata as PowerShell-friendly objects' {
        $headings = Get-OfficeMarkdownHeading -Text "# Report`n`n## Details`n`n### Deep Dive" -MinLevel 2 -MaxLevel 3

        $headings.Count | Should -Be 2
        $headings[0].Text | Should -Be 'Details'
        $headings[0].Anchor | Should -Be 'details'
        $headings[1].Level | Should -Be 3
    }

    It 'gets the Markdown object tree as PowerShell-friendly nodes' {
        $markdown = @"
# Report

> [!NOTE]
> Remember this.

| Name | Value |
| --- | ---: |
| Alpha | 1 |
"@

        $nodes = Get-OfficeMarkdownNode -Text $markdown
        $nodes[0].Type | Should -Be 'MarkdownDocument'
        $nodes.Type | Should -Contain 'HeadingBlock'
        $nodes.Type | Should -Contain 'CalloutBlock'
        $nodes.Type | Should -Contain 'TableBlock'
        $nodes.Type | Should -Contain 'TableCell'
        ($nodes | Where-Object Type -EQ 'HeadingBlock').Text | Should -Be 'Report'
    }

    It 'filters Markdown object tree nodes by type and depth' {
        $nodes = Get-OfficeMarkdownNode -Text "# Report`n`n## Details" -NodeType '*Heading*' -MaxDepth 1

        $nodes.Count | Should -Be 2
        $nodes.Type | Should -Contain 'HeadingBlock'
        ($nodes | Where-Object Type -EQ 'MarkdownDocument').Count | Should -Be 0
    }

    It 'gets front matter entries from Markdown' {
        $frontMatter = Get-OfficeMarkdownFrontMatter -Text "---`ntitle: Report`nowner: Ops`n---`n# Report"

        $frontMatter.Count | Should -Be 2
        $frontMatter[0].Key | Should -Be 'title'
        $frontMatter[0].Value | Should -Be 'Report'
    }

    It 'gets Markdown tables as PowerShell objects' {
        $markdown = @"
| Name | Value |
| --- | ---: |
| Alpha | 1 |
| Beta | 2 |
"@

        $rows = Get-OfficeMarkdownTable -Text $markdown -As Object

        $rows.Count | Should -Be 2
        $rows[0].Name | Should -Be 'Alpha'
        $rows[0].Value | Should -Be '1'
        $rows[1].Name | Should -Be 'Beta'
    }

    It 'saves converted HTML as Markdown' {
        $path = Join-Path $TestDrive 'converted.md'
        $report = Convert-OfficeDocument -Text '<h1>Title</h1><p>Hello</p>' -From Html -To Markdown -OutputPath $path

        $report.GetType().FullName | Should -Be 'OfficeIMO.OfficeConversionReport'
        $report.OutputPath | Should -Be $path
        (Get-Content -Path $path -Raw) | Should -Match '# Title'
    }

    It 'does not extract HTML data URI images when WhatIf skips saving' {
        $path = Join-Path $TestDrive 'converted-whatif.md'
        $imageDirectory = Join-Path $TestDrive 'images'
        $html = '<p><img alt="Tiny" src="data:image/png;base64,AQID" /></p>'

        Convert-OfficeDocument -Text $html -From Html -To Markdown -OutputPath $path -Options (New-OfficeHtmlMarkdownOptions -ImageExportMode Files -ImageDirectory $imageDirectory) -WhatIf | Out-Null

        Test-Path -LiteralPath $path | Should -BeFalse
        Test-Path -LiteralPath $imageDirectory | Should -BeFalse
    }

    It 'does not extract HTML data URI images from no-output conversions when WhatIf is used' {
        $imageDirectory = Join-Path $TestDrive 'images-no-output'
        $html = '<p><img alt="Tiny" src="data:image/png;base64,AQID" /></p>'

        Convert-OfficeDocument -Text $html -From Html -To Markdown -AsString -Options (New-OfficeHtmlMarkdownOptions -ImageExportMode Files -ImageDirectory $imageDirectory) -WhatIf | Out-Null

        Test-Path -LiteralPath $imageDirectory | Should -BeFalse
    }

    It 'builds Markdown via DSL helpers' {
        $path = Join-Path $TestDrive 'MarkdownDsl.md'
        $rows = @(
            [pscustomobject]@{ Name = 'Alpha'; Value = 1 }
            [pscustomobject]@{ Name = 'Beta'; Value = 2 }
        )

        $file = New-OfficeMarkdown -Path $path {
            MarkdownHeading 'Report' -Level 1
            MarkdownParagraph -Text 'Generated by PSWriteOffice'
            MarkdownParagraph { MarkdownText 'See '; MarkdownText 'the summary' -LinkBookmark summary }
            MarkdownImage 'diagram.png' -AltText 'Architecture' -Width 1in -Height 36pt
            MarkdownDefinitionList ([ordered]@{ RTO = 'Recovery time'; RPO = 'Recovery point' })
            MarkdownList -Items 'One','Two'
            MarkdownTable -InputObject $rows
            MarkdownCode -Language 'powershell' -Text 'Get-Process'
            MarkdownHorizontalRule
        } -PassThru

        $file | Should -BeOfType System.IO.FileInfo
        $content = Get-Content -Path $path -Raw
        $content | Should -Match '# Report'
        $content | Should -Match 'Generated by PSWriteOffice'
        $content | Should -Match ([regex]::Escape('[the summary](#summary)'))
        $content | Should -Match 'width=96'
        $content | Should -Match 'height=48'
        $content | Should -Match 'Recovery time'
        $content | Should -Match 'Recovery point'
        $content.IndexOf('RTO') | Should -BeLessThan $content.IndexOf('RPO')
        $content | Should -Match 'Name'
        $content | Should -Match 'Value'
    }

    It 'publishes an empty Markdown file from an explicit empty content block' {
        $path = Join-Path $TestDrive 'EmptyMarkdown.md'

        $file = New-OfficeMarkdown -Path $path -Content {} -PassThru

        $file | Should -BeOfType System.IO.FileInfo
        Test-Path -LiteralPath $path | Should -BeTrue
        [System.IO.File]::ReadAllText($path) | Should -Be ''
    }

    It 'does not run the Markdown DSL when WhatIf skips saving' {
        $path = Join-Path $TestDrive 'MarkdownWhatIf.md'
        $script:MarkdownWhatIfDslRan = $false

        New-OfficeMarkdown -Path $path -WhatIf {
            $script:MarkdownWhatIfDslRan = $true
            MarkdownParagraph -Text 'Should not run'
        } | Out-Null

        $script:MarkdownWhatIfDslRan | Should -BeFalse
        Test-Path -LiteralPath $path | Should -BeFalse
    }

    It 'supports transposed Markdown tables' {
        $path = Join-Path $TestDrive 'MarkdownTransposedTable.md'
        $rows = @(
            [pscustomobject]@{ Name = 'Alpha'; Value = 1 }
            [pscustomobject]@{ Name = 'Beta'; Value = 2 }
        )

        New-OfficeMarkdown -Path $path {
            MarkdownTable -InputObject $rows -View Transpose
        } | Out-Null

        $content = Get-Content -Path $path -Raw
        $content | Should -Match 'Property'
        $content | Should -Match 'Row1'
        $content | Should -Match 'Row2'
        $content | Should -Match 'Alpha'
        $content | Should -Match 'Beta'
    }

    It 'adds Markdown tables to piped document objects' {
        $doc = Open-OfficeMarkdown -Text '# Seed'
        $rows = @(
            [pscustomobject]@{ Name = 'Alpha'; Value = 1 }
            [pscustomobject]@{ Name = 'Beta'; Value = 2 }
        )

        $table = $doc | MarkdownTable -InputObject $rows -Property Value, Name -PassThru
        $markdown = $doc.ToMarkdown()

        $table | Should -BeOfType OfficeIMO.Markdown.TableBlock
        [object]::ReferenceEquals($table, $doc.Blocks[-1]) | Should -BeTrue
        $table.Headers | Should -Be @('Value', 'Name')
        $markdown | Should -Match 'Alpha'
    }

    It 'adds piped Markdown table rows to a supplied document' {
        $doc = Open-OfficeMarkdown -Text '# Seed'
        $rows = @(
            [pscustomobject]@{ Name = 'Alpha'; Value = 1 }
            [pscustomobject]@{ Name = 'Beta'; Value = 2 }
        )

        $rows | MarkdownTable -Document $doc
        $markdown = $doc.ToMarkdown()

        $markdown | Should -Match 'Alpha'
        $markdown | Should -Match 'Beta'
    }

    It 'adds explicit Markdown table rows to each piped document' {
        $doc1 = Open-OfficeMarkdown -Text '# First'
        $doc2 = Open-OfficeMarkdown -Text '# Second'
        $rows = @(
            [pscustomobject]@{ Name = 'Alpha'; Value = 1 }
            [pscustomobject]@{ Name = 'Beta'; Value = 2 }
        )

        $tables = @(@($doc1, $doc2) | MarkdownTable -InputObject $rows -PassThru)

        $tables.Count | Should -Be 2
        [object]::ReferenceEquals($tables[0], $doc1.Blocks[-1]) | Should -BeTrue
        [object]::ReferenceEquals($tables[1], $doc2.Blocks[-1]) | Should -BeTrue
        ($doc1.ToMarkdown() | Select-String -Pattern 'Alpha' -AllMatches).Matches.Count | Should -Be 1
        ($doc2.ToMarkdown() | Select-String -Pattern 'Alpha' -AllMatches).Matches.Count | Should -Be 1
    }

    It 'returns a live Markdown document when the content block is omitted' {
        $path = Join-Path $TestDrive 'NoSave.md'

        $document = New-OfficeMarkdown -Path $path
        $document | MarkdownHeading -Level 1 -Text 'Draft'

        $document.GetType().FullName | Should -Be 'OfficeIMO.Markdown.MarkdownDocument'
        $document.ToMarkdown() | Should -Match '# Draft'
        Test-Path $path | Should -BeFalse
    }

    It 'builds advanced Markdown blocks via DSL helpers' {
        $path = Join-Path $TestDrive 'MarkdownAdvancedDsl.md'

        New-OfficeMarkdown -Path $path {
            MarkdownFrontMatter -InputObject @{
                title = 'Operations Report'
                tags  = @('ops', 'weekly')
            }
            MarkdownTableOfContents -Title 'Contents' -Placement Top -MinLevel 2 -MaxLevel 3
            MarkdownHeading -Level 1 -Text 'Operations Report'
            MarkdownHeading -Level 2 -Text 'Checklist'
            MarkdownTaskList -Items 'Draft', 'Review', 'Ship' -Completed 2
            MarkdownHeading -Level 2 -Text 'Glossary'
            MarkdownDefinitionList -Definition @{
                SLA = 'Service level agreement'
                SLO = 'Service level objective'
            }
            MarkdownDetails -Summary 'Implementation Notes' {
                MarkdownParagraph -Text 'Hidden by default.'
                MarkdownList -Items 'Thin wrapper', 'Powered by OfficeIMO'
            }
        } | Out-Null

        $content = Get-Content -Path $path -Raw
        $content | Should -Match 'title: "?Operations Report"?'
        $content | Should -Match '## Contents'
        $content | Should -Match '- \[ \] Draft'
        $content | Should -Match '- \[x\] Review'
        $content | Should -Match 'SLA'
        $content | Should -Match '<details>'
    }

    It 'supports advanced Markdown cmdlets against document objects' {
        $doc = Open-OfficeMarkdown -Text '# Seed'

        $frontMatter = $doc | Add-OfficeMarkdownFrontMatter -InputObject @{ title = 'Doc pipeline' } -PassThru
        $heading = $doc | Add-OfficeMarkdownHeading -Level 1 -Text 'Doc pipeline' -PassThru
        $doc | Add-OfficeMarkdownTaskList -Items 'Alpha', 'Beta' -Completed 1
        $doc | Add-OfficeMarkdownDefinitionList -Definition @{ API = 'Application programming interface' }
        $doc | Add-OfficeMarkdownDetails -Summary 'More' { MarkdownParagraph -Text 'Nested block' }

        $frontMatter | Should -BeOfType OfficeIMO.Markdown.FrontMatterBlock
        $heading | Should -BeOfType OfficeIMO.Markdown.HeadingBlock
        $heading.Text | Should -Be 'Doc pipeline'

        $markdown = $doc.ToMarkdown()
        $markdown | Should -Match 'title: "?Doc pipeline"?'
        $markdown | Should -Match '- \[x\] Alpha'
        $markdown | Should -Match 'API'
        $markdown | Should -Match '<details>'
    }
}
