#requires -Version 5.1
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory,
      [Parameter(Mandatory)][ValidateSet('Word','Excel','PowerPoint')][string] $Product)
$ErrorActionPreference = 'Stop'
$config = switch ($Product) {
    Word { @{ Executable='WINWORD'; Gate='OFFICEIMO_RUN_LEGACY_DOC_COM_VALIDATION'; Extension='doc' } }
    Excel { @{ Executable='EXCEL'; Gate='OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION'; Extension='xls' } }
    PowerPoint { @{ Executable='POWERPNT'; Gate='OFFICEIMO_RUN_LEGACY_PPT_COM_VALIDATION'; Extension='ppt' } }
}
if ([Environment]::GetEnvironmentVariable($config.Gate) -ne '1') { throw "Set $($config.Gate) to 1." }
if (Get-Process $config.Executable -ErrorAction SilentlyContinue) { throw "$Product is already running." }
$root = (New-Item -ItemType Directory -Force -Path $OutputDirectory).FullName
[string]$path = [IO.Path]::Combine($root, ('FieldGuide.' + $config.Extension))
if (Test-Path -LiteralPath $path) { throw "The fixture already exists at $path." }
$app = New-Object -ComObject "$Product.Application"
$noSave = 0
try {
    $app.AutomationSecurity = 3
    $missing = [Type]::Missing
    if ($Product -eq 'Word') {
        $app.DisplayAlerts = 0
        $doc = $app.Documents.Add()
        try {
            $doc.RemovePersonalInformation = $true
            $selection = $app.Selection
            $selection.Style = -2
            $selection.TypeText('Field guide')
            $selection.TypeParagraph()
            $selection.Style = -1
            $selection.TypeText('Workshop stages')
            $selection.TypeParagraph()
            $selection.Range.ListFormat.ApplyBulletDefault()
            $selection.TypeText('Count stock')
            $selection.TypeParagraph()
            $selection.TypeText('Check bins')
            $selection.TypeParagraph()
            $selection.Range.ListFormat.RemoveNumbers()
            $selection.TypeText('Review source material.')
            $selection.TypeParagraph()
            $section = $doc.Sections.Item(1)
            $section.Headers.Item(1).Range.Text = 'Workshop handbook'
            $footer = $section.Footers.Item(1).Range
            [void]$footer.Fields.Add($footer, 33)
            [void]$doc.Footnotes.Add($doc.Range(4, 4), $missing, 'First-hand tally')
            [void]$doc.Endnotes.Add($doc.Range(9, 9), $missing, 'Reviewed at the close')
            [void]$doc.Comments.Add($doc.Paragraphs.Item(2).Range, 'Confirm the workshop sequence.')
            $end = $doc.Content.End - 1
            $doc.Range($end, $end).InsertBreak(2)
            $doc.Sections.Item(2).PageSetup.Orientation = 1
            $end = $doc.Content.End - 1
            $doc.TrackRevisions = $true
            $doc.Range($end, $end).InsertAfter('Added during review.')
            $doc.TrackRevisions = $false
            [void]$doc.TablesOfContents.Add($doc.Range(0, 0), $true, 1, 1)
            $falseValue = $false
            $empty = ''
            $zero = 0
            $format = 0
            $doc.SaveAs2([ref]$path, [ref]$format, [ref]$falseValue, [ref]$empty, [ref]$falseValue, [ref]$empty, [ref]$falseValue, [ref]$falseValue,
                [ref]$falseValue, [ref]$falseValue, [ref]$falseValue, [ref]$zero, [ref]$falseValue, [ref]$falseValue, [ref]$zero, [ref]$falseValue, [ref]$zero)
        } finally {
            $doc.Close([ref]$noSave)
        }
        $yes = $true
        $no = $false
        $doc = $app.Documents.Open([ref]$path, [ref]$no, [ref]$yes, [ref]$no)
        try {
            $section = $doc.Sections.Item(1)
            $value = [ordered]@{
                Header = $section.Headers.Item(1).Range.Text.TrimEnd([char]13)
                FooterField = $section.Footers.Item(1).Range.Fields.Item(1).Code.Text.Trim()
                Footnote = $doc.Footnotes.Item(1).Range.Text.Trim()
                Endnote = $doc.Endnotes.Item(1).Range.Text.Trim()
                Comment = $doc.Comments.Item(1).Range.Text.TrimEnd([char]13)
                Revision = $doc.Revisions.Item(1).Range.Text.Trim()
                ListCount = $doc.Lists.Item(1).ListParagraphs.Count
                Sections = $doc.Sections.Count
                LastOrientation = [int]$doc.Sections.Item(2).PageSetup.Orientation
                TocCount = $doc.TablesOfContents.Count
                TocText = $doc.TablesOfContents.Item(1).Range.Text.Trim()
                TocInstruction = $doc.TablesOfContents.Item(1).Range.Fields.Item(1).Code.Text.Trim()
            }
        } finally {
            $doc.Close([ref]$noSave)
        }
    } elseif ($Product -eq 'Excel') {
        $app.DisplayAlerts = $false
        $book = $app.Workbooks.Add(-4167)
        try {
            $book.RemovePersonalInformation = $true
            $summary = $book.Worksheets.Item(1)
            $summary.Name = 'Summary'
            $data = $book.Worksheets.Add($missing, $summary)
            $data.Name = 'Field Data'
            $summary.Range('A1:C1').Merge()
            $summary.Range('A1').Value2 = 'Workshop inventory'
            $data.Range('B2').Value2 = 4.0
            $data.Range('B3').Value2 = 9.0
            [void]$book.Names.Add('StationCount', '=''Field Data''!$B$2:$B$3')
            $summary.Range('B2').Formula = "=SUM('Field Data'!B2:B3)"
            $summary.Range('C2').Formula = '=MAX(StationCount)'
            $data.Range('B2:B3').Validation.Add(1, 1, 1, '1', '12')
            $rule = $data.Range('B2:B3').FormatConditions.Add(1, 5, '8')
            $rule.Interior.Color = 0xD28635
            $app.CalculateFullRebuild()
            $book.SaveAs($path, 56)
        } finally {
            $book.Close($false)
        }
        $book = $app.Workbooks.Open($path, 0, $true)
        try {
            $summary = $book.Worksheets.Item('Summary')
            $data = $book.Worksheets.Item('Field Data')
            $rule = $data.Range('B2:B3').FormatConditions.Item(1)
            $value = [ordered]@{
                Sheets = @(foreach ($sheet in $book.Worksheets) { $sheet.Name })
                Label = $summary.Range('A1').Value2
                Merge = $summary.Range('A1').MergeArea.Address()
                CrossSheetFormula = $summary.Range('B2').Formula
                CrossSheetResult = $summary.Range('B2').Value2
                NamedFormula = $summary.Range('C2').Formula
                NamedResult = $summary.Range('C2').Value2
                DefinedName = $book.Names.Item('StationCount').RefersTo
                ConditionalFormula = $rule.Formula1
                ConditionalOperator = [int]$rule.Operator
                ValidationMinimum = $data.Range('B2').Validation.Formula1
                ValidationMaximum = $data.Range('B2').Validation.Formula2
            }
        } finally {
            $book.Close($false)
        }
    } else {
        $presentation = $app.Presentations.Add(-1)
        try {
            $presentation.RemovePersonalInformation = 1
            $presentation.SlideMaster.Name = 'Workshop master'
            $masterText = $presentation.SlideMaster.Shapes.AddTextbox(1, 24, 450, 300, 24)
            $masterText.TextFrame.TextRange.Text = 'Workshop series'
            $slide = $presentation.Slides.Add(1, 2)
            $slide.Shapes.Title.TextFrame.TextRange.Text = 'Field guide'
            $first = $slide.Shapes.AddShape(1, 45, 80, 95, 40)
            $first.TextFrame.TextRange.Text = 'Count'
            $second = $slide.Shapes.AddShape(1, 160, 80, 95, 40)
            $second.TextFrame.TextRange.Text = 'Verify'
            [void]$slide.Shapes.Range(@($first.Name, $second.Name)).Group()
            $table = $slide.Shapes.AddTable(1, 2, 45, 150, 240, 40).Table
            $table.Cell(1, 1).Shape.TextFrame.TextRange.Text = 'Birch'
            $table.Cell(1, 2).Shape.TextFrame.TextRange.Text = 'Maple'
            $smart = $slide.Shapes.AddSmartArt($app.GetType().InvokeMember('SmartArtLayouts', [Reflection.BindingFlags]::GetProperty, $null, $app, @()).Item(1), 300, 80, 270, 165)
            $smart.SmartArt.AllNodes.Item(1).TextFrame2.TextRange.Text = 'Review'
            $slide.SlideShowTransition.EntryEffect = 1793
            $slide.SlideShowTransition.AdvanceOnTime = -1
            $slide.SlideShowTransition.AdvanceTime = 6.0
            $presentation.SaveAs($path, 1, 0)
        } finally {
            $presentation.Close()
        }
        $presentation = $app.Presentations.Open($path, -1, 0, 0)
        try {
            $slide = $presentation.Slides.Item(1)
            $group = @($slide.Shapes | Where-Object Type -eq 6)[0]
            $table = @($slide.Shapes | Where-Object HasTable -eq -1)[0].Table
            $value = [ordered]@{
                Title = $slide.Shapes.Title.TextFrame.TextRange.Text
                Master = $slide.Master.Name
                MasterText = @($slide.Master.Shapes | Where-Object HasTextFrame -eq -1 | ForEach-Object { $_.TextFrame.TextRange.Text })
                Layout = [int]$slide.Layout
                Group = @(foreach ($shape in $group.GroupItems) { $shape.TextFrame.TextRange.Text })
                Table = @($table.Cell(1, 1).Shape.TextFrame.TextRange.Text, $table.Cell(1, 2).Shape.TextFrame.TextRange.Text)
                GroupCount = @($slide.Shapes | Where-Object Type -eq 6).Count
                SmartArtNodes = @(foreach ($diagram in $slide.Shapes | Where-Object HasSmartArt -eq -1) {
                    foreach ($node in $diagram.SmartArt.AllNodes) { $node.TextFrame2.TextRange.Text }
                })
                Transition = [int]$slide.SlideShowTransition.EntryEffect
                AdvanceTime = [double]$slide.SlideShowTransition.AdvanceTime
            }
        } finally {
            $presentation.Close()
        }
    }
    [ordered]@{
        Application = $Product
        Version = [string]$app.Version
        Build = (Get-Item (Join-Path $app.Path ($config.Executable + '.EXE'))).VersionInfo.FileVersion
        Sha256 = (Get-FileHash -LiteralPath $path).Hash.ToLowerInvariant()
        Observations = $value
    } | ConvertTo-Json -Depth 5 | Set-Content -Encoding UTF8 (Join-Path $root ($Product + '.json'))
} catch {
    Write-Host $_.ScriptStackTrace
    throw
} finally {
    if ($Product -eq 'Word') { $app.Quit([ref]$noSave) } else { $app.Quit() }
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
