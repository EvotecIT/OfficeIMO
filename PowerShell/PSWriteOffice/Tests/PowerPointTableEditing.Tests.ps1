BeforeAll {
    $manifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '..\PSWriteOffice.psd1'
    }
    Import-Module $manifest -Global -ErrorAction Stop
    . (Join-Path $PSScriptRoot 'TestHelpers.ps1')
}

Describe 'PowerPointTableEditing workflows' {
    BeforeEach {
        $presentation = $null
        $reloaded = $null
        $afterRemoval = $null
        $source = $null
        $target = $null
    }
    AfterEach {
        foreach ($document in @($presentation, $reloaded, $afterRemoval, $source, $target)) {
            if ($null -ne $document) {
                $document.Dispose()
            }
        }
    }

    It 'supports transposed PowerPoint tables' {
        $path = Join-Path $TestDrive 'PowerPointTransposedTable.pptx'
        $presentation = New-OfficePowerPoint -Path $path
        try {
            $slide = $presentation.AddSlide(0, 1)
            $rows = @(
                [PSCustomObject]@{ Region = 'Europe'; Revenue = 21704714 }
                [PSCustomObject]@{ Region = 'Asia'; Revenue = 8774099 }
            )

            Add-OfficePowerPointTable -Slide $slide -InputObject $rows -View Transpose -Left 40 -Top 120 -Width 420 -Height 160 | Out-Null

            $shapeInfo = @(Get-OfficePowerPointShape -Slide $slide | Where-Object Kind -eq 'Table')[0]
            $shapeInfo.RowCount | Should -Be 3
            $shapeInfo.ColumnCount | Should -Be 3
        } finally {
            Close-OfficePowerPoint -Document $presentation
        }
    }

    It 'preserves selected PowerPoint table properties and their order' {
        $path = Join-Path $TestDrive 'PowerPointSelectedProperties.pptx'
        $presentation = New-OfficePowerPoint -Path $path
        try {
            $slide = $presentation.AddSlide(0, 1)
            $rows = @(
                [PSCustomObject]@{ Item = 'Alpha'; Qty = 10 }
                [PSCustomObject]@{ Item = 'Beta'; Qty = 20 }
            )

            $table = Add-OfficePowerPointTable -Slide $slide -InputObject $rows -Property Qty, Item -Left 40 -Top 120 -Width 420 -Height 160 -PassThru

            $shapeInfo = @(Get-OfficePowerPointShape -Slide $slide | Where-Object Kind -eq 'Table')[0]
            $shapeInfo.RowCount | Should -Be 3
            $shapeInfo.ColumnCount | Should -Be 2
            $table.GetCell(0, 0).Text | Should -Be 'Qty'
            $table.GetCell(0, 1).Text | Should -Be 'Item'
            $table.GetCell(1, 0).Text | Should -Be '10'
            $table.GetCell(1, 1).Text | Should -Be 'Alpha'
        } finally {
            Close-OfficePowerPoint -Document $presentation
        }
    }

    It 'finds and modifies existing PowerPoint text boxes and tables' {
        $path = Join-Path $TestDrive 'PowerPointExistingShapeModify.pptx'
        $presentation = New-OfficePowerPoint -Path $path
        try {
            $slide = $presentation.AddSlide(0, 1)
            Add-OfficePowerPointTextBox -Slide $slide -Text 'Draft status' -Left 80 -Top 80 -Width 300 -Height 50 | Out-Null
            $rows = @(
                [PSCustomObject]@{ Metric = 'Risk'; State = 'Open' }
                [PSCustomObject]@{ Metric = 'Quality'; State = 'Ready' }
            )
            Add-OfficePowerPointTable -Slide $slide -InputObject $rows -Left 80 -Top 160 -Width 420 -Height 180 | Out-Null

            $textShape = Get-OfficePowerPointShape -Document $presentation -Text 'Draft status' -Kind TextBox |
                Set-OfficePowerPointShapeText -Text 'Ready status' -PassThru
            $textShape.Text | Should -Be 'Ready status'

            $tableShape = Get-OfficePowerPointShape -Document $presentation -Text 'Risk' -Kind Table | Select-Object -First 1
            $tableShape | Should -Not -BeNullOrEmpty
            $tableShape.Shape.GetCell(1, 0).FillColor = 'FFFF00'
            $row = $tableShape | Add-OfficePowerPointTableRow -TemplateRow 2 -Position 3 -InputObject 'Latency', 'Investigating' -PassThru
            $row.Cells[0].Text | Should -Be 'Latency'
            $row.Cells[1].Text | Should -Be 'Investigating'
            $row.Cells[0].FillColor | Should -Be ([OfficeIMO.OfficeColor]::Parse('FFFF00'))

            $cell = $tableShape | Set-OfficePowerPointTableCell -Row 2 -Column 2 -Text 'Mitigating' -PassThru
            $cell.Text | Should -Be 'Mitigating'

            Save-OfficePowerPoint -Document $presentation
            $presentation.Dispose()
            $presentation = $null
        } finally {
            if ($presentation) {
                Close-OfficePowerPoint -Document $presentation
            }
        }

        $reloaded = Open-OfficePowerPoint -Path $path
        try {
            $readyShape = Get-OfficePowerPointShape -Document $reloaded -Text 'Ready status' -Kind TextBox | Select-Object -First 1
            $readyShape | Should -Not -BeNullOrEmpty

            $updatedTable = Get-OfficePowerPointShape -Document $reloaded -Text 'Mitigating' -Kind Table | Select-Object -First 1
            $updatedTable | Should -Not -BeNullOrEmpty
            $updatedTable.RowCount | Should -Be 4
            $updatedTable.Shape.GetCell(1, 0).Text | Should -Be 'Risk'
            $updatedTable.Shape.GetCell(2, 0).Text | Should -Be 'Latency'
            $updatedTable.Shape.GetCell(2, 0).FillColor | Should -Be ([OfficeIMO.OfficeColor]::Parse('FFFF00'))
            $updatedTable.Shape.GetCell(3, 0).Text | Should -Be 'Quality'
            { $updatedTable | Add-OfficePowerPointTableRow -Position 6 -InputObject 'Rejected' -ErrorAction Stop } | Should -Throw
            $updatedTable.Shape.Rows.Count | Should -Be 4
            $latencyTable = Get-OfficePowerPointShape -Document $reloaded -Text 'Latency' -Kind Table | Select-Object -First 1
            $latencyTable | Should -Not -BeNullOrEmpty
        } finally {
            Close-OfficePowerPoint -Document $reloaded
        }
    }

    It 'creates and updates PowerPoint text and table cells with native rich content' {
        $path = Join-Path $TestDrive 'PowerPointRichTextRuns.pptx'
        $presentation = New-OfficePowerPoint -Path $path
        try {
            $slide = $presentation.AddSlide(0, 1)
            $textBox = PowerPointTextBox -Slide $slide -Content {
                PowerPointText 'Status: '
                PowerPointText 'Ready' -Color SeaGreen -Bold
            } -Left 80 -Top 80 -Width 300 -Height 50 -PassThru
            $textBox.GetType().FullName | Should -Be 'OfficeIMO.PowerPoint.PowerPointTextBox'
            $textBox.Text | Should -Be 'Status: Ready'
            $textBox = $textBox | Set-OfficePowerPointShapeText -Content {
                PowerPointText 'Linked' -Color Crimson -BackgroundColor Yellow -Font Arial -Size 18 -Link 'https://example.org/ppt'
            } -PassThru
            $textBox.Paragraphs[0].Runs[0].Color | Should -Be ([OfficeIMO.OfficeColor]::FromRgb(220, 20, 60))
            $textBox.Paragraphs[0].Runs[0].BackgroundColor | Should -Be ([OfficeIMO.OfficeColor]::Parse('FFFF00'))
            $textBox.Paragraphs[0].Runs[0].Hyperlink.AbsoluteUri | Should -Be 'https://example.org/ppt'
            $textBox = $textBox | Set-OfficePowerPointShapeText -Content { PowerPointText 'Plain' } -PassThru
            $textBox.Text | Should -Be 'Plain'
            $textBox.Paragraphs[0].Runs[0].Color | Should -BeNullOrEmpty
            $textBox.Paragraphs[0].Runs[0].BackgroundColor | Should -BeNullOrEmpty
            $textBox.Paragraphs[0].Runs[0].FontFamily | Should -BeNullOrEmpty
            $textBox.Paragraphs[0].Runs[0].FontSize | Should -BeNullOrEmpty
            $textBox.Paragraphs[0].Runs[0].Hyperlink | Should -BeNullOrEmpty

            $table = Add-OfficePowerPointTable -Slide $slide -InputObject @(
                , @(
                    @{
                        Run = @(
                            @{ Text = 'Build ' }
                            @{ Text = 'Ready'; Color = 'SeaGreen' }
                        )
                        ColumnSpan = 2
                        FillColor = 'AliceBlue'
                        Bold = $true
                        Color = 'Red'
                        FontSize = 18
                    }
                )
                , @('Owner', 'Platform')
                , @(@{ Text = 'Filled'; FillColor = 'Yellow'; Bold = $true }, 'Styled')
                , @(@{ Run = 'Queued' }, 'String run')
            ) -Left 80 -Top 150 -Width 420 -Height 140 -PassThru
            $table.Name = 'RichCellTable'
            $table.GetType().FullName | Should -Be 'OfficeIMO.PowerPoint.PowerPointTable'
            $table.GetCell(0, 0).GetType().FullName | Should -Be 'OfficeIMO.PowerPoint.PowerPointTableCell'
            $table.GetCell(0, 0).Text | Should -Be 'Build Ready'
            $table.GetCell(0, 0).Runs[0].Bold | Should -BeTrue
            $table.GetCell(0, 0).Runs[0].Color | Should -Be ([OfficeIMO.OfficeColor]::FromRgb(255, 0, 0))
            $table.GetCell(0, 0).Runs[0].FontSize.ToPoints() | Should -Be 18
            $table.GetCell(0, 0).Runs[1].Bold | Should -BeTrue
            $table.GetCell(0, 0).Runs[1].Color | Should -Be ([OfficeIMO.OfficeColor]::FromRgb(46, 139, 87))
            $table.GetCell(1, 0).Text | Should -Be 'Owner'
            $table.GetCell(2, 0).Text | Should -Be 'Filled'
            $table.GetCell(2, 0).Runs[0].Bold | Should -BeTrue
            $table.GetCell(2, 0).Runs[0].BackgroundColor | Should -BeNullOrEmpty
            $table.GetCell(2, 0).FillColor | Should -Be ([OfficeIMO.OfficeColor]::Parse('FFFF00'))
            $table.GetCell(3, 0).Text | Should -Be 'Queued'

            $row = $table | Add-OfficePowerPointTableRow -InputObject @(
                @{ Run = @(
                    @{ Text = 'Latency ' }
                    @{ Text = 'Ready'; Color = 'SeaGreen'; Bold = $true }
                ) },
                'SRE'
            ) -PassThru
            $row.GetType().FullName | Should -Be 'OfficeIMO.PowerPoint.PowerPointTableRow'
            $row.GetCell(0).Text | Should -Be 'Latency Ready'

            $spannedRow = $table | Add-OfficePowerPointTableRow -InputObject @(
                @{ Text = 'Total'; ColumnSpan = 2; FillColor = 'AliceBlue' }
            ) -PassThru
            $spannedRow.GetCell(0).Text | Should -Be 'Total'
            $spannedRow.GetCell(0).RowSpan | Should -Be 1
            $spannedRow.GetCell(0).ColumnSpan | Should -Be 2

            $threeColumnTable = Add-OfficePowerPointTable -Slide $slide -InputObject @(
                , @('Metric', 'Scope', 'Value')
            ) -Left 80 -Top 320 -Width 420 -Height 120 -PassThru
            $valueAfterSpan = $threeColumnTable | Add-OfficePowerPointTableRow -InputObject @(
                @{ Text = 'Total'; ColumnSpan = 2; FillColor = 'AliceBlue' },
                '42'
            ) -PassThru
            $valueAfterSpan.GetCell(0).ColumnSpan | Should -Be 2
            $valueAfterSpan.GetCell(2).Text | Should -Be '42'

            {
                $threeColumnTable | Add-OfficePowerPointTableRow -InputObject @(
                    @{ Text = 'Too wide'; ColumnSpan = 4 }
                )
            } | Should -Throw '*ColumnSpan 4*'
            $threeColumnTable.Rows.Count | Should -Be 2

            {
                $threeColumnTable | Add-OfficePowerPointTableRow -InputObject @(
                    @{ Text = 'Too tall'; RowSpan = 2 }
                )
            } | Should -Throw '*RowSpan*'
            $threeColumnTable.Rows.Count | Should -Be 2

            {
                $threeColumnTable | Add-OfficePowerPointTableRow -InputObject @(
                    @{ Run = @(@{ Text = 'site'; LinkUri = 'https://example.org/table-cell' }) }
                )
            } | Should -Throw '*do not support hyperlinks yet*'
            $threeColumnTable.Rows.Count | Should -Be 2

            $cell = $table | Set-OfficePowerPointTableCell -Row 2 -Column 2 -Content {
                PowerPointText 'Owner '
                PowerPointText 'Ready' -Color Navy -Bold
            } -PassThru
            $cell.GetType().FullName | Should -Be 'OfficeIMO.PowerPoint.PowerPointTableCell'
            $cell.Text | Should -Be 'Owner Ready'
            $cell = $table | Set-OfficePowerPointTableCell -Row 2 -Column 2 -Content { PowerPointText 'Plain' } -PassThru
            $cell.Text | Should -Be 'Plain'
            $cell.Runs[0].Color | Should -BeNullOrEmpty

            $table | Set-OfficePowerPointTableCell -Row 2 -Column 2 -Content {
                PowerPointText 'site' -Link 'https://example.org/table-cell'
            }
            $table.GetCell(1, 1).Runs[0].Hyperlink.AbsoluteUri | Should -Be 'https://example.org/table-cell'

            $baselineTextBox = PowerPointTextBox -Slide $slide -Content {
                PowerPointText 'x'
                $exponent = PowerPointText '2' -PassThru
                $null = [OfficeIMO.PowerPoint.PowerPointTextRunFluent]::Superscript($exponent, 30)
            } -Left 360 -Top 80 -Width 120 -Height 50 -PassThru
            $baselineTextBox.Text | Should -Be 'x2'

            $baselineTable = Add-OfficePowerPointTable -Slide $slide -InputObject @(
                , @(
                    @{
                        Run = @(
                            @{ Text = 'H' }
                            @{ Text = '2'; Baseline = 'Subscript' }
                            @{ Text = 'O' }
                        )
                    }
                )
            ) -Left 80 -Top 450 -Width 240 -Height 80 -PassThru
            $baselineTable.GetCell(0, 0).Text | Should -Be 'H2O'

            Save-OfficePowerPoint -Document $presentation
        } finally {
            if ($presentation) {
                Close-OfficePowerPoint -Document $presentation
            }
        }

        $reloaded = Open-OfficePowerPoint -Path $path
        $savedTable = @(Get-OfficePowerPointShape -Document $reloaded -Name 'RichCellTable' -Kind Table)[0].Shape
        $savedTable.GetCell(1, 0).Text | Should -Be 'Owner'
        $savedTable.GetCell(1, 1).Runs[0].Hyperlink.AbsoluteUri | Should -Be 'https://example.org/table-cell'
        @($reloaded.ValidateDocument()).Count | Should -Be 0

        $slideXml = Get-ZipXmlDocumentLocal -Path $path -Entry (Get-TestPowerPointSlideEntry -Path $path -Index 0)
        $namespaceManager = New-Object System.Xml.XmlNamespaceManager($slideXml.NameTable)
        $namespaceManager.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
        $slideXml.SelectSingleNode('//a:r[a:t="2"]/a:rPr[@baseline="30000"]', $namespaceManager) | Should -Not -BeNullOrEmpty
        $slideXml.SelectSingleNode('//a:r[a:t="2"]/a:rPr[@baseline="-25000"]', $namespaceManager) | Should -Not -BeNullOrEmpty
    }

    It 'keeps ordinary style-named columns in PowerPoint object tables' {
        $path = Join-Path $TestDrive 'PowerPointOrdinaryStyleColumns.pptx'
        $presentation = New-OfficePowerPoint -Path $path
        try {
            $slide = $presentation.AddSlide(0, 1)
            $table = Add-OfficePowerPointTable -Slide $slide -InputObject @(
                [pscustomobject]@{
                    Text     = 'Apple'
                    Color    = 'Red'
                    FontSize = 'Large'
                }
            ) -Left 80 -Top 150 -Width 300 -Height 100 -PassThru

            $table.GetCell(0, 0).Text | Should -Be 'Text'
            $table.GetCell(0, 1).Text | Should -Be 'Color'
            $table.GetCell(0, 2).Text | Should -Be 'FontSize'
            $table.GetCell(1, 0).Text | Should -Be 'Apple'
            $table.GetCell(1, 1).Text | Should -Be 'Red'
            $table.GetCell(1, 2).Text | Should -Be 'Large'
        } finally {
            if ($presentation) {
                Close-OfficePowerPoint -Document $presentation
            }
        }
    }

    It 'validates structured PowerPoint table runs before creating the table' {
        $path = Join-Path $TestDrive 'PowerPointStructuredTableRunValidation.pptx'
        $presentation = New-OfficePowerPoint -Path $path
        try {
            $slide = $presentation.AddSlide(0, 1)
            @($slide.Tables).Count | Should -Be 0

            {
                Add-OfficePowerPointTable -Slide $slide -InputObject @(
                    , @(
                        @{ Run = @(@{ Text = 'site'; LinkUri = 'https://example.org/table-cell' }) }
                    )
                ) -Left 80 -Top 150 -Width 300 -Height 100 -ErrorAction Stop
            } | Should -Throw '*do not support hyperlinks yet*'

            @($slide.Tables).Count | Should -Be 0
        } finally {
            if ($presentation) {
                Close-OfficePowerPoint -Document $presentation
            }
        }
    }

    It 'removes a PowerPoint text box when its rich content fails' {
        $path = Join-Path $TestDrive 'PowerPointTextBoxRunValidation.pptx'
        $presentation = New-OfficePowerPoint -Path $path
        try {
            $slide = $presentation.AddSlide(0, 1)
            @($slide.TextBoxes).Count | Should -Be 0

            {
                PowerPointTextBox -Slide $slide -Content {
                    PowerPointText 'Partial text'
                    throw 'manual-box-content-failed'
                } -ErrorAction Stop
            } | Should -Throw '*manual-box-content-failed*'

            @($slide.TextBoxes).Count | Should -Be 0
        } finally {
            if ($presentation) {
                Close-OfficePowerPoint -Document $presentation
            }
        }
    }

    It 'preserves explicit headers on structured PowerPoint tables' {
        $path = Join-Path $TestDrive 'PowerPointStructuredHeaders.pptx'
        $presentation = New-OfficePowerPoint -Path $path
        try {
            $slide = $presentation.AddSlide(0, 1)
            $table = Add-OfficePowerPointTable -Slide $slide -Property Qty, Item -InputObject @(
                [pscustomobject]@{
                    Item = 'Alpha'
                    Qty  = 10
                }
                , @(
                    @{ Run = @(@{ Text = 'Total'; Bold = $true }) },
                    'Two'
                )
            ) -Left 80 -Top 150 -Width 420 -Height 140 -PassThru

            $table.GetCell(0, 0).Text | Should -Be 'Qty'
            $table.GetCell(0, 1).Text | Should -Be 'Item'
            $table.GetCell(1, 0).Text | Should -Be '10'
            $table.GetCell(1, 1).Text | Should -Be 'Alpha'
            $table.GetCell(2, 0).Runs[0].Text | Should -Be 'Total'
            $table.GetCell(2, 1).Text | Should -Be 'Two'
        } finally {
            if ($presentation) {
                Close-OfficePowerPoint -Document $presentation
            }
        }
    }

    It 'keeps ordinary Run columns in PowerPoint object tables' {
        $path = Join-Path $TestDrive 'PowerPointOrdinaryRunColumn.pptx'
        $presentation = New-OfficePowerPoint -Path $path
        try {
            $slide = $presentation.AddSlide(0, 1)
            $table = Add-OfficePowerPointTable -Slide $slide -InputObject @(
                [pscustomobject]@{
                    Run = @('Nightly', 'Daily')
                }
            ) -Left 80 -Top 150 -Width 300 -Height 100 -PassThru

            $table.GetCell(0, 0).Text | Should -Be 'Run'
            $table.GetCell(1, 0).Text | Should -Match 'Nightly'
            $table.GetCell(1, 0).Text | Should -Match 'Daily'
        } finally {
            if ($presentation) {
                Close-OfficePowerPoint -Document $presentation
            }
        }
    }
}
