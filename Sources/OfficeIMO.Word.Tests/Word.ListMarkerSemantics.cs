using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordListMarkerSemanticsTests {
    private static string IssueDocumentPath => Path.Combine(AppContext.BaseDirectory, "Documents", "Issue2510-SymbolBullets.docx");

    [Fact]
    public void WordAuthoredSymbolBulletsKeepTheirKindAndPortableMarkers() {
        using WordDocument document = WordDocument.Load(IssueDocumentPath);
        WordParagraph[] items = document.Paragraphs.Where(paragraph => paragraph.IsListItem).ToArray();

        Assert.Equal(2, items.Length);
        Assert.All(items, paragraph => Assert.False(WordDocumentTraversal.GetListInfo(paragraph)!.Value.Ordered));
        Assert.All(WordDocumentTraversal.BuildListMarkers(document).Values, marker => Assert.Equal("•", marker.Marker));
        Assert.Equal("- Test\n- Test", document.ToMarkdown().ToMarkdown().Replace("\r\n", "\n").Trim());

        WordDocumentVisualInfo snapshot = document.CreateVisualSnapshot();
        string text = string.Concat(snapshot.TextSpans.Select(span => span.Text));
        Assert.Equal(2, text.Count(character => character == '•'));
        Assert.Equal(2, text.Split(new[] { "Test" }, StringSplitOptions.None).Length - 1);
        Assert.DoesNotContain("\uf0b7", text, StringComparison.Ordinal);
    }

    [Fact]
    public void WordAuthoredNestedWingdingsMarkerIsProjectedWithoutPrivateUseCodepoint() {
        using WordDocument document = WordDocument.Load(IssueDocumentPath);
        WordParagraph nestedItem = document.Paragraphs.First(paragraph => paragraph.IsListItem);
        nestedItem.Edit(p => p.ParagraphProperties!.NumberingProperties!.NumberingLevelReference!.Val = 2);

        WordDocumentTraversal.ListInfo info = WordDocumentTraversal.GetListInfo(nestedItem)!.Value;
        Assert.False(info.Ordered);
        Assert.Equal("Wingdings", info.MarkerFontFamily);
        Assert.Equal("▪", WordDocumentTraversal.BuildListMarkers(document)[nestedItem].Marker);
        string pdfText = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }))).ExtractText();
        Assert.Contains("▪", pdfText, StringComparison.Ordinal);
        Assert.DoesNotContain("\uf0a7", pdfText, StringComparison.Ordinal);
        string html = document.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true });
        Assert.DoesNotContain("\uf0a7", html, StringComparison.Ordinal);
        Assert.Contains("list-style-type:'▪\\a0\\a0 '", html, StringComparison.Ordinal);
    }

    [Fact]
    public void WordAuthoredBulletsExportAsUnorderedHtmlAndReadablePdf() {
        using WordDocument document = WordDocument.Load(IssueDocumentPath);
        string html = document.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true });
        Assert.Contains("<ul", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<ol", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("\uf0b7", html, StringComparison.Ordinal);
        Assert.Contains("list-style-type:disc", html, StringComparison.OrdinalIgnoreCase);

        using var output = new MemoryStream();
        document.ConvertToPdfWithEvidence().Save(output);
        byte[] pdf = output.ToArray();
        string text = PdfReadDocument.Open(pdf).ExtractText();
        Assert.Equal(2, text.Split(new[] { "Test" }, StringSplitOptions.None).Length - 1);
        Assert.DoesNotContain("\uf0b7", text, StringComparison.Ordinal);
        Assert.Contains("•", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfIncludesMarkersForListParagraphsInTableCellTextBoxAndHeader() {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.BulletSolidRound));
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordParagraph cell = table.Rows[0].Cells[0].Paragraphs[0];
        cell.Text = "Cell marker";
        AttachToList(cell, list.NumberId);
        WordTextBox textBox = document.AddTextBox("Box marker");
        AttachToList(textBox.Paragraphs[0], list.NumberId);
        WordParagraph header = document.PageSetup.Header.AddParagraph("Header marker");
        AttachToList(header, list.NumberId);

        Dictionary<WordParagraph, (int Level, string Marker)> markers = WordDocumentTraversal.BuildListMarkers(document);
        Assert.Equal("•", markers[cell].Marker);
        Assert.Equal("•", markers[textBox.Paragraphs[0]].Marker);
        Assert.Equal("•", markers[header].Marker);
        string pdfText = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report })), new PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
        Assert.Contains("• Cell marker", pdfText, StringComparison.Ordinal);
        Assert.Contains("• Box marker", pdfText, StringComparison.Ordinal);
        Assert.Contains("• Header marker", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfIncludesMarkersInsideHeaderTextBoxes() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomBulletList('◆', "Arial", OfficeColor.Parse("000000"));
        WordParagraph host = document.PageSetup.Header.AddParagraph("Before ");
        WordTextBox box = host.AddTextBox("Header box marker", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        host.AddText(" After");
        AttachToList(box.Paragraphs[0], list.NumberId);
        document.AddParagraph("Body");

        // The header is a pagination artifact and the box paints in its own frame.
        string pdfText = PdfReadDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }),
            new PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
        Assert.Contains("◆ Header box marker", pdfText, StringComparison.Ordinal);
        Assert.Contains("Before", pdfText, StringComparison.Ordinal);
        Assert.Contains("After", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void NumberingVisitsTextBoxesAndTableCellsAtTheirAnchors() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordParagraph before = document.AddParagraph("Before box");
        AttachToList(before, list.NumberId);
        WordTextBox box = document.AddParagraph("Box host").AddTextBox("Inside box", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        WordParagraph inside = box.Paragraphs[0];
        AttachToList(inside, list.NumberId);
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordParagraph inCell = table.Rows[0].Cells[0].Paragraphs[0];
        inCell.Text = "Inside table";
        AttachToList(inCell, list.NumberId);
        WordParagraph after = document.AddParagraph("After table");
        AttachToList(after, list.NumberId);

        var markers = WordDocumentTraversal.BuildListMarkers(document);
        Assert.Equal("1.", markers[before].Marker);
        Assert.Equal("2.", markers[inside].Marker);
        Assert.Equal("3.", markers[inCell].Marker);
        Assert.Equal("4.", markers[after].Marker);
        string pdfText = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }))).ExtractText();
        Assert.Contains("1. Before box", pdfText, StringComparison.Ordinal);
        Assert.Contains("2. Inside box", pdfText, StringComparison.Ordinal);
        Assert.Contains("3. Inside table", pdfText, StringComparison.Ordinal);
        Assert.Contains("4. After table", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void NumberingVisitsTextBoxesAnchoredInsideTableCells() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordTextBox box = table.Rows[0].Cells[0].Paragraphs[0].AddTextBox("Inside cell box", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        WordParagraph inside = box.Paragraphs[0];
        AttachToList(inside, list.NumberId);
        WordParagraph after = document.AddParagraph("After cell box");
        AttachToList(after, list.NumberId);

        var markers = WordDocumentTraversal.BuildListMarkers(document);
        Assert.Equal("1.", markers[inside].Marker);
        Assert.Equal("2.", markers[after].Marker);
    }

    [Fact]
    public void DetachedParagraphHasNoListInfo() {
        Assert.Null(WordDocumentTraversal.GetListInfo(new WordParagraph()));
    }

    [Fact]
    public void HeaderTextBoxNumberingFollowsHeaderAnchorOrder() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordParagraph body = document.AddParagraph("Body list item");
        AttachToList(body, list.NumberId);
        WordParagraph before = document.PageSetup.Header.AddParagraph("Before");
        AttachToList(before, list.NumberId);
        WordTextBox box = document.PageSetup.Header.AddParagraph("Host").AddTextBox("Inside", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        WordParagraph inside = box.Paragraphs[0];
        AttachToList(inside, list.NumberId);
        WordParagraph after = document.PageSetup.Header.AddParagraph("After");
        AttachToList(after, list.NumberId);

        var markers = WordDocumentTraversal.BuildListMarkers(document);
        Assert.Equal("1.", markers[body].Marker);
        Assert.Equal("1.", markers[before].Marker);
        Assert.Equal("2.", markers[inside].Marker);
        Assert.Equal("3.", markers[after].Marker);
    }

    [Fact]
    public void PdfTextBoxMarkersUseLevelFormatting() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomBulletList('*', "Arial", OfficeColor.Parse("FF0000"));
        WordNodeXml.Edit<Level>(document, list.Numbering.Levels[0].Node, level => level.GetFirstChild<NumberingSymbolRunProperties>()!
            .Append(new Bold(), new FontSize { Val = "36" }));
        WordTextBox box = document.AddTextBox("Styled box");
        AttachToList(box.Paragraphs[0], list.NumberId);

        var spans = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }))).Pages[0].GetTextSpans();
        PdfTextSpan marker = Assert.Single(spans, span => span.Text.Contains("*", StringComparison.Ordinal));
        Assert.InRange(marker.FontSize, 17.5D, 18.5D);
        Assert.True(marker.Bold);
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), marker.Color);
    }

    [Fact]
    public void TextBoxListParagraphsKeepTheirOwnNumberingAndRenderOnce() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordTextBox box = document.AddTextBox("First box line ");
        WordNodeXml.Edit<TextBoxContent>(document, box.BoxContentNode, content => {
            content.Elements<Paragraph>().First().Append(new Run(new Text("continued")));
            content.Append(new Paragraph(new Run(new Text("Second box line"))));
        });
        WordParagraph first = box.Paragraphs.First();
        WordParagraph second = box.Paragraphs.Last();
        AttachToList(first, list.NumberId);
        AttachToList(second, list.NumberId);

        Assert.NotEqual(first.ParagraphNode, second.ParagraphNode);
        var markers = WordDocumentTraversal.BuildListMarkers(document);
        Assert.Equal("1.", markers[first].Marker);
        Assert.Equal("2.", markers[second].Marker);
        string pdfText = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }))).ExtractText();
        Assert.Equal(1, pdfText.Split(new[] { "1." }, StringSplitOptions.None).Length - 1);
        Assert.Equal(1, pdfText.Split(new[] { "2." }, StringSplitOptions.None).Length - 1);
        Assert.Equal(1, pdfText.Split(new[] { "continued" }, StringSplitOptions.None).Length - 1);
        Assert.Equal(1, pdfText.Split(new[] { "Second box line" }, StringSplitOptions.None).Length - 1);
    }

    [Fact]
    public void EmptyTextBoxListParagraphsStillAdvanceAndRenderNumbering() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordTextBox box = document.AddTextBox("First line");
        WordParagraph first = box.Paragraphs[0];
        AttachToList(first, list.NumberId);
        WordNodeXml.Edit<TextBoxContent>(document, box.BoxContentNode, content => content.Append(
            new Paragraph(new ParagraphProperties(new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId }))),
            new Paragraph(new Run(new Text("Third line")))));
        WordParagraph empty = WordParagraph.Wrap(document, box.BoxContentNode.Child(WordXml.W, "p").NextSiblingNamed(WordXml.W, "p"));
        WordParagraph third = box.Paragraphs.Last();
        AttachToList(third, list.NumberId);

        var markers = WordDocumentTraversal.BuildListMarkers(document);
        Assert.Equal("1.", markers[first].Marker);
        Assert.Equal("2.", markers[empty].Marker);
        Assert.Equal("3.", markers[third].Marker);
        string pdfText = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }))).ExtractText();
        Assert.Contains("1.", pdfText, StringComparison.Ordinal);
        Assert.Contains("2.", pdfText, StringComparison.Ordinal);
        Assert.Contains("3.", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void ImageExportIncludesFormattedTextBoxListMarkers() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomBulletList('◆', "Arial", OfficeColor.Parse("FF0000"));
        WordTextBox box = document.AddTextBox("Image box item");
        AttachToList(box.Paragraphs[0], list.NumberId);

        var snapshot = document.CreateVisualSnapshot();
        string text = string.Concat(snapshot.TextSpans.Select(span => span.Text));
        Assert.Contains("Image box item", text, StringComparison.Ordinal);
        PdfTextSpan marker = Assert.Single(snapshot.TextSpans,
            span => span.Text.Contains("◆", StringComparison.Ordinal));
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), marker.Color);
    }

    [Fact]
    public void ImageExportIncludesNestedTextBoxListMarkersOnce() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomBulletList('◆', "Arial", OfficeColor.Parse("FF0000"));
        WordTextBox outer = document.AddTextBox("Outer box");
        WordTextBox nested = outer.Paragraphs[0].AddTextBox("Nested item", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        AttachToList(nested.Paragraphs[0], list.NumberId);

        var snapshot = document.CreateVisualSnapshot();
        string text = string.Concat(snapshot.TextSpans.Select(span => span.Text));
        Assert.Equal(1, text.Count(character => character == '◆'));
        Assert.Equal(1, text.Split(new[] { "Nested item" }, StringSplitOptions.None).Length - 1);
        PdfTextSpan marker = Assert.Single(snapshot.TextSpans,
            span => span.Text.Contains("◆", StringComparison.Ordinal));
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), marker.Color);
    }

    [Fact]
    public void PdfTableMarkersUseLevelFormatting() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomBulletList('*', "Arial", OfficeColor.Parse("FF0000"));
        WordListLevel level = list.Numbering.Levels[0];
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.GetFirstChild<NumberingSymbolRunProperties>()!.Append(new Bold(), new FontSize { Val = "36" }));
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(108D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Points(18D);
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        table.Width = WordTableWidth.Length(OfficeLength.Points(350));
        WordTableCell cell = table.Rows[0].Cells[0];
        cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(7000) * 635)));
        cell.Paragraphs[0].Text = "PlainCell";
        AttachToList(cell.AddParagraph("CellStyle"), list.NumberId);

        var spans = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }))).Pages[0].GetTextSpans();
        PdfTextSpan marker = Assert.Single(spans, span => span.Text.Contains("*", StringComparison.Ordinal));
        PdfTextSpan plain = Assert.Single(spans, span => span.Text == "PlainCell");
        Assert.True(marker.X > plain.X + 45D);
        Assert.InRange(marker.FontSize, 17.5D, 18.5D);
        Assert.True(marker.Bold);
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), marker.Color);
    }

    private static void AttachToList(WordParagraph paragraph, int numberId) {
        paragraph.Edit(p => (p.ParagraphProperties ??= new ParagraphProperties()).NumberingProperties = new NumberingProperties(
            new NumberingLevelReference { Val = 0 }, new NumberingId { Val = numberId }));
    }

    private static void RemoveBulletPictures(WordDocument document) {
        foreach (var picture in document.GetNumberingNode(create: true).DescendantElements().Where(node => node.LocalName == "imagedata").ToList()) picture.Remove();
    }

    [Fact]
    public void FullLevelOverrideWinsOverAbstractFormatAndMarkerFormatting() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordParagraph item = list.AddItem("Overridden bullet");
        WordPartXml.EditNumbering(document, numbering => {
            NumberingInstance instance = numbering.Elements<NumberingInstance>()
                .Single(candidate => candidate.NumberID?.Value == list.NumberId);
            instance.Elements<LevelOverride>().FirstOrDefault(level => level.LevelIndex?.Value == 0)?.Remove();
            instance.Append(new LevelOverride(new Level(
                new StartNumberingValue { Val = 7 },
                new NumberingFormat { Val = NumberFormatValues.Bullet },
                new LevelText { Val = "◆" },
                new LevelJustification { Val = LevelJustificationValues.Right },
                new LevelSuffix { Val = LevelSuffixValues.Space },
                new PreviousParagraphProperties(new Indentation { Left = "900", Hanging = "300" }),
                new NumberingSymbolRunProperties(new RunFonts { Ascii = "Arial" }, new Bold(), new Color { Val = "FF0000" })) {
                LevelIndex = 0
            }) { LevelIndex = 0 });
        });

        WordDocumentTraversal.ListInfo info = WordDocumentTraversal.GetListInfo(item)!.Value;
        Assert.False(info.Ordered);
        Assert.Equal(WordNumberFormat.Bullet, info.NumberFormat);
        Assert.Equal(1, info.Start); // A formatting-only override keeps the abstract start.
        Assert.Equal("◆", info.LevelText);
        Assert.Equal("Arial", info.MarkerFontFamily);
        Assert.Equal("FF0000", info.MarkerColorHex);
        Assert.Equal(900, info.LeftIndentTwips);
        Assert.Equal(300, info.HangingIndentTwips);
        Assert.Equal(OfficeHorizontalAlignment.Right, info.Alignment);
        Assert.Equal(WordListLevelSuffix.Space, info.LevelSuffix);
        Assert.Equal("◆", WordDocumentTraversal.BuildListMarkers(document)[item].Marker);
    }

    [Fact]
    public void FullLevelOverrideDoesNotInheritOmittedAbstractProperties() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomBulletList('\uf0b7', "Symbol", OfficeColor.Parse("FF0000"));
        WordParagraph item = list.AddItem("Override replacement");
        WordNodeXml.Edit<Level>(document, list.Numbering.Levels[0].Node, abstractLevel => {
            Indentation indentation = abstractLevel.GetFirstChild<PreviousParagraphProperties>()!.GetFirstChild<Indentation>()!;
            if (indentation.Start != null) indentation.Start = "1800";
            else indentation.Left = "1800";
        });
        WordPartXml.EditNumbering(document, numbering => {
            NumberingInstance instance = numbering.Elements<NumberingInstance>()
                .Single(candidate => candidate.NumberID?.Value == list.NumberId);
            foreach (LevelOverride oldOverride in instance.Elements<LevelOverride>().ToArray()) oldOverride.Remove();
            instance.Append(new LevelOverride(new Level(
                new NumberingFormat { Val = NumberFormatValues.Bullet },
                new LevelText { Val = "◆" }) { LevelIndex = 0 }) { LevelIndex = 0 });
        });

        WordDocumentTraversal.ListInfo info = WordDocumentTraversal.GetListInfo(item)!.Value;
        Assert.Equal("◆", WordDocumentTraversal.BuildListMarkers(document)[item].Marker);
        Assert.Null(info.MarkerFontFamily);
        Assert.Null(info.MarkerColorHex);
        Assert.Null(info.LeftIndentTwips);
    }

    [Fact]
    public void NumberingInheritedThroughStylesCanBeCancelledByDirectZeroId() {
        using WordDocument document = WordDocument.Create();
        WordList bullets = document.AddCustomBulletList('◆', "Arial", OfficeColor.Parse("000000"));
        bullets.AddItem("Seed");
        WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleParagraphProperties(new NumberingProperties(
            new NumberingLevelReference { Val = 0 },
            new NumberingId { Val = bullets.NumberId }))) {
            Type = StyleValues.Paragraph,
            StyleId = "Issue2510BaseList"
        }));
        WordPartXml.EditStyles(document, styles => styles.Append(new Style(new BasedOn { Val = "Issue2510BaseList" }) {
            Type = StyleValues.Paragraph,
            StyleId = "Issue2510InheritedList"
        }));
        WordParagraph inherited = document.AddParagraph("Inherited bullet");
        inherited.Edit(p => p.ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "Issue2510InheritedList" }));
        WordParagraph cancelled = document.AddParagraph("Plain paragraph");
        cancelled.Edit(p => p.ParagraphProperties = new ParagraphProperties(
            new ParagraphStyleId { Val = "Issue2510InheritedList" },
            new NumberingProperties(new NumberingId { Val = 0 })));

        Assert.True(inherited.IsListItem);
        Assert.False(WordDocumentTraversal.GetListInfo(inherited)!.Value.Ordered);
        Assert.Equal("◆", WordDocumentTraversal.BuildListMarkers(document)[inherited].Marker);
        Assert.False(cancelled.IsListItem);
        Assert.Null(WordDocumentTraversal.GetListInfo(cancelled));
        Assert.DoesNotContain(cancelled, WordDocumentTraversal.BuildListMarkers(document).Keys);
    }

    [Fact]
    public void SettingInheritedListLevelCreatesAnEffectiveDirectOverride() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.BulletSolidRound));
        WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleParagraphProperties(new NumberingProperties(
            new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId }))) {
            Type = StyleValues.Paragraph, StyleId = "Issue2510SetterStyle"
        }));
        WordParagraph item = document.AddParagraph("Changed level");
        item.Edit(p => p.ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "Issue2510SetterStyle" }));

        item.ListItemLevel = 1;
        Assert.Equal(1, item.ListItemLevel);
        Assert.Equal(list.NumberId, item.Xml().ParagraphProperties!.NumberingProperties!.NumberingId!.Val!.Value);
        Assert.False(WordDocumentTraversal.GetListInfo(item)!.Value.Ordered);
        item.ListItemLevel = null;
        Assert.Equal(0, item.ListItemLevel);
    }

    [Fact]
    public void HtmlPreservesDefaultStyleNumberingOnPlainParagraphs() {
        using WordDocument document = WordDocument.Create();
        WordList bullets = document.AddCustomBulletList('◆', "Arial", OfficeColor.Parse("000000"));
        WordPartXml.EditStyles(document, styles => {
            Style defaultStyle = styles.Elements<Style>()
                .Single(style => style.Type?.Value == StyleValues.Paragraph && style.Default?.Value == true);
            defaultStyle.StyleParagraphProperties ??= new StyleParagraphProperties();
            defaultStyle.StyleParagraphProperties.NumberingProperties = new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = bullets.NumberId });
        });

        WordParagraph item = document.AddParagraph("Default style bullet");
        item.Edit(p => p.ParagraphProperties?.Remove());

        Assert.True(item.IsListItem);
        Assert.Null(item.Xml().ParagraphProperties);
        string html = document.ToHtml();
        Assert.Contains("<ul", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("<li", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Default style bullet", html, StringComparison.Ordinal);
        Assert.DoesNotContain("<p>Default style bullet</p>", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void NumberingLevelAloneDoesNotNumberItsLinkedStyle() {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => styles.Append(new Style { Type = StyleValues.Paragraph, StyleId = "Issue2510OnlyLevelLinked" }));
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordNodeXml.Edit<Level>(document, list.Numbering.Levels[0].Node, level => level.Append(new ParagraphStyleIdInLevel { Val = "Issue2510OnlyLevelLinked" }));
        WordParagraph linked = document.AddParagraph("Level linked");
        linked.Edit(p => p.ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "Issue2510OnlyLevelLinked" }));

        Assert.False(linked.IsListItem);
        Assert.DoesNotContain(linked, WordDocumentTraversal.BuildListMarkers(document).Keys);
    }

#if NET
    [Fact]
    public void ListStyleCatalogIsReusedUntilDocumentStructureChanges() {
        using WordDocument document = WordDocument.Create();
        WordParagraph plain = document.AddParagraph("Plain");
        WordListNumberingResolver.StyleCatalog first = WordListNumberingResolver.GetCachedStyleCatalog(document);
        Assert.False(plain.IsListItem);
        Assert.Same(first, WordListNumberingResolver.GetCachedStyleCatalog(document));

        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordListNumberingResolver.StyleCatalog afterNumbering = WordListNumberingResolver.GetCachedStyleCatalog(document);
        Assert.NotSame(first, afterNumbering);
        Assert.Same(afterNumbering, WordListNumberingResolver.GetCachedStyleCatalog(document));

        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.BulletSolidRound));
        WordListNumberingResolver.StyleCatalog afterLevel = WordListNumberingResolver.GetCachedStyleCatalog(document);
        Assert.NotSame(afterNumbering, afterLevel);

        WordPartXml.EditStyles(document, styles => styles
            .Append(new Style { Type = StyleValues.Paragraph, StyleId = "Issue2510NewStyle" }));
        Assert.NotSame(afterLevel, WordListNumberingResolver.GetCachedStyleCatalog(document));
    }
#endif

    [Fact]
    public void RawOpenXmlNumberingEditsDoNotUseStaleStyleCatalogs() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.BulletSquareSymbol));
        WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleParagraphProperties(new NumberingProperties(new NumberingId { Val = list.NumberId }))) { Type = StyleValues.Paragraph, StyleId = "Issue2510RawLink" }));
        WordParagraph item = document.AddParagraph("Raw linked item");
        item.Edit(p => p.ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "Issue2510RawLink" }));
        Assert.Equal("1.", WordDocumentTraversal.BuildListMarkers(document)[item].Marker);

        WordPartXml.EditNumbering(document, numbering => {
            Level level = numbering
                .Elements<AbstractNum>().Single(abstractNum => abstractNum.AbstractNumberId?.Value == list.Numbering.AbstractNumberId)
                .Elements<Level>().First();
            level.LevelText!.Val = "%1)";
        });
        Assert.Equal("1)", WordDocumentTraversal.BuildListMarkers(document)[item].Marker);
    }

    // A level numbers one style and those based on it: the one that it names, or else the first that asks for it.
    // Its name does not choose the level of a style, and numbers no style that has no numbering itself.
    [Fact]
    public void ListLevelNumbersTheStyleItNamesOrTheFirstThatAsksForIt() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        for (int level = 0; level < 5; level++) list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordPartXml.EditStyles(document, styles => {
            void Add(string id, string? basedOn, int? level, bool numbered = true) {
                var style = new Style { Type = StyleValues.Paragraph, StyleId = id };
                if (basedOn != null) style.Append(new BasedOn { Val = basedOn });
                if (level is { } own) {
                    var numbering = new NumberingProperties(new NumberingLevelReference { Val = own });
                    if (numbered) numbering.Append(new NumberingId { Val = list.NumberId });
                    style.Append(new StyleParagraphProperties(numbering));
                }
                styles.Append(style);
            }
            Add("LevelFirst", null, 0);
            Add("LevelSecond", null, 0);
            Add("LevelChild", "LevelFirst", null);
            Add("LevelEarly", null, 1);
            Add("LevelNamed", null, 1);
            Add("LevelElsewhere", null, 2);
            // The first is based on a style without a number, so it leaves the level to the second.
            Add("LevelOfSecond", "LevelSecond", 4, numbered: false);
            Add("LevelOfFirst", "LevelFirst", 4, numbered: false);
            // Asking again for the level does not change whether the style is based on the numbered one.
            Add("RepeatsFirst", "LevelFirst", 0);
            Add("RepeatsSecond", "LevelSecond", 0);
            Add("RepeatsBelowOtherLevel", "LevelOfFirst", 0);
            Add("RepeatsNamed", "LevelNamed", 1);
        });
        WordNodeXml.Edit<Level>(document, list.Numbering.Levels[1].Node, level => level.Append(new ParagraphStyleIdInLevel { Val = "LevelNamed" }));
        WordNodeXml.Edit<Level>(document, list.Numbering.Levels[3].Node, level => level.Append(new ParagraphStyleIdInLevel { Val = "LevelElsewhere" }));

        int? LevelOf(string style, int? number = null) {
            WordParagraph item = document.AddParagraph(style);
            item.Edit(p => {
                p.ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = style });
                if (number is { } own) p.ParagraphProperties.Append(new NumberingProperties(new NumberingId { Val = own }));
            });
            return WordDocumentTraversal.GetListInfo(item)?.Level;
        }
        Assert.Equal(new int?[] { 0, null, 0, null, 1, 2, null, 4, 0, null, 0, 1 },
            new[] { "LevelFirst", "LevelSecond", "LevelChild", "LevelEarly", "LevelNamed", "LevelElsewhere", "LevelOfSecond", "LevelOfFirst",
                "RepeatsFirst", "RepeatsSecond", "RepeatsBelowOtherLevel", "RepeatsNamed" }.Select(style => LevelOf(style)));
        // The paragraph's own numbering does not depend on that.
        Assert.Equal(0, LevelOf("LevelEarly", list.NumberId));
    }

    // A level without a number can still have a literal label. Markdown has no such list, so the label is written as text.
    [Fact]
    public void MarkdownWritesALiteralLabelBeforeItsParagraph() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.None));
        list.AddItem("Read this first");
        WordPartXml.EditNumbering(document, numbering => {
            foreach (Level level in numbering.Descendants<Level>().Where(level => level.LevelIndex?.Value == 0))
                level.LevelText = new LevelText { Val = "Note:" };
        });

        Assert.Equal("Note: Read this first", document.ToMarkdown().ToMarkdown().Trim());
    }

    [Fact]
    public void MixedAndUnmarkedLevelsFollowEachEffectiveNumberFormat() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.BulletSquareSymbol));
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.None));
        WordParagraph numbered = list.AddItem("One", 0);
        WordParagraph bullet = list.AddItem("Square", 1);
        WordParagraph unmarked = list.AddItem("No marker", 2);

        Assert.True(WordDocumentTraversal.GetListInfo(numbered)!.Value.Ordered);
        Assert.False(WordDocumentTraversal.GetListInfo(bullet)!.Value.Ordered);
        Assert.False(WordDocumentTraversal.GetListInfo(unmarked)!.Value.MarkerVisible);
        Assert.Equal("1.", WordDocumentTraversal.BuildListMarkers(document)[numbered].Marker);
        Assert.Equal("■", WordDocumentTraversal.BuildListMarkers(document)[bullet].Marker);
        Assert.Equal(string.Empty, WordDocumentTraversal.BuildListMarkers(document)[unmarked].Marker);
        string pdfText = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }))).ExtractText();
        Assert.Contains("No marker", pdfText, StringComparison.Ordinal);
        Assert.DoesNotContain("• No marker", pdfText, StringComparison.Ordinal);
        string markdown = document.ToMarkdown().ToMarkdown();
        Assert.Contains("No marker", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("- No marker", markdown, StringComparison.Ordinal);
        string html = document.ToHtml();
        Assert.Contains("list-style-type:none", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void MarkerlessMarkdownContentStaysWithItsParentListItem() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.BulletSolidRound));
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.None));
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.BulletSolidRound));
        list.AddItem("Parent", 0);
        list.AddItem("Unmarked child", 1);
        list.AddItem("Marked grandchild", 2);

        string markdown = document.ToMarkdown().ToMarkdown();
        Assert.Contains("Parent", markdown, StringComparison.Ordinal);
        Assert.Contains("Unmarked child", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("- Unmarked child", markdown, StringComparison.Ordinal);
        Assert.Contains("  Unmarked child", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain(markdown.Split('\n'), line => line.Trim() == "-");
        Assert.Contains("  - Marked grandchild", markdown, StringComparison.Ordinal);
        Assert.True(markdown.IndexOf("Unmarked child", StringComparison.Ordinal) < markdown.IndexOf("Marked grandchild", StringComparison.Ordinal));
    }

    [Fact]
    public void MarkerlessPdfItemsKeepNumberingLevelIndentation() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.None));
        list.Numbering.Levels[0].IndentStart = global::OfficeIMO.OfficeLength.Points(108D);
        list.Numbering.Levels[0].HangingIndent= global::OfficeIMO.OfficeLength.Points(18D);
        document.AddParagraph("PlainBody");
        list.AddItem("UnmarkedBody");
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        table.Width = WordTableWidth.Length(OfficeLength.Points(350));
        WordTableCell cell = table.Rows[0].Cells[0];
        cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(7000) * 635)));
        cell.Paragraphs[0].Text = "PlainCell";
        WordParagraph unmarkedCell = cell.AddParagraph("UnmarkedCell");
        AttachToList(unmarkedCell, list.NumberId);

        var spans = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }))).Pages[0].GetTextSpans();
        double plainBodyX = Assert.Single(spans, span => span.Text == "PlainBody").X;
        double unmarkedBodyX = Assert.Single(spans, span => span.Text == "UnmarkedBody").X;
        double plainCellX = Assert.Single(spans, span => span.Text == "PlainCell").X;
        double unmarkedCellX = Assert.Single(spans, span => span.Text == "UnmarkedCell").X;
        Assert.True(unmarkedBodyX > plainBodyX + 45D);
        Assert.True(unmarkedCellX > plainCellX + 45D);
    }

    [Fact]
    public void MarkerlessImageItemsKeepNumberingLevelIndentation() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.None));
        list.Numbering.Levels[0].IndentStart = global::OfficeIMO.OfficeLength.Points(108D);
        list.Numbering.Levels[0].HangingIndent= global::OfficeIMO.OfficeLength.Points(18D);
        document.AddParagraph("Plain image line");
        list.AddItem("Unmarked image line");

        IReadOnlyList<PdfTextSpan> texts = document.CreateVisualSnapshot().TextSpans;
        double plainX = Assert.Single(texts, text => text.Text == "Plain image line").X;
        double unmarkedX = Assert.Single(texts, text => text.Text == "Unmarked image line").X;
        Assert.True(unmarkedX > plainX + 45D);
    }

    [Fact]
    public void MarkerlessItemsKeepTheirIndentInSplitTableRows() {
        using WordDocument document = WordDocument.Create();
        WordSection section = document.Sections[0];
        section.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(250D);
        section.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(150D);
        section.PageSetup.Margins.Type = WordMargin.Narrow;
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.None));
        list.Numbering.Levels[0].IndentStart = global::OfficeIMO.OfficeLength.Points(90D);
        list.Numbering.Levels[0].HangingIndent= global::OfficeIMO.OfficeLength.Points(18D);
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
        table.ColumnWidths = new List<int> { 3600 }.Select(value => (WordTableWidth?)WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(value) * 635)))).ToList();
        WordTableCell cell = table.Rows[0].Cells[0];
        cell.Paragraphs[0].Text = "Plain cell line";
        for (int index = 1; index <= 14; index++) {
            WordParagraph item = cell.AddParagraph("UnmarkedCell" + index.ToString("00") + " text in a split row");
            AttachToList(item, list.NumberId);
        }

        IReadOnlyList<WordDocumentVisualInfo> pages = document.CreateVisualSnapshots();
        Assert.True(pages.Count > 1, "Expected the table row to continue on another page.");
        PdfTextSpan plain = Assert.Single(pages[0].TextSpans,
            span => span.Text.Contains("Plain cell line", StringComparison.Ordinal));
        PdfTextSpan[] continuationItems = pages.Skip(1).SelectMany(page => page.TextSpans)
            .Where(span => span.Text.Contains("UnmarkedCell", StringComparison.Ordinal)).ToArray();
        Assert.NotEmpty(continuationItems);
        Assert.All(continuationItems, item => Assert.True(item.X > plain.X + 45D));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MarkerlessSplitTableTextStaysBeforeNonTextContent(bool useImage) {
        using WordDocument document = WordDocument.Create();
        WordSection section = document.Sections[0];
        section.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(250D);
        section.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(150D);
        section.PageSetup.Margins.Type = WordMargin.Narrow;
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.None));
        list.Numbering.Levels[0].IndentStart = global::OfficeIMO.OfficeLength.Points(90D);
        WordTable outer = document.AddTable(1, 1, WordTableStyle.TableGrid);
        outer.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
        outer.ColumnWidths = new List<int> { 3600 }.Select(value => (WordTableWidth?)WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(value) * 635)))).ToList();
        WordTableCell cell = outer.Rows[0].Cells[0];
        WordParagraph before = cell.Paragraphs[0];
        before.Text = "BeforeNested " + string.Join(" ", Enumerable.Repeat("wrapped", 8));
        AttachToList(before, list.NumberId);
        if (useImage) {
            cell.AddParagraph().AddImage(Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20), options: new OfficeIMO.Word.WordImageOptions { AltText = "Ordered image" });
        } else {
            WordTable nested = cell.AddTable(1, 1, WordTableStyle.TableGrid);
            nested.Rows[0].Cells[0].Paragraphs[0].Text = "Nested block";
        }
        for (int index = 0; index < 15; index++) cell.AddParagraph("Following line " + index);

        var layout = new WordPdfExportOptions { IncludePageNumbers = false };
        byte[] bytes = document.ToPdf(layout).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var beforeWords = pdf.GetPages().SelectMany(page => page.GetWords()
            .Where(word => word.Text == "BeforeNested" || word.Text == "wrapped")
            .Select(word => (Page: page.Number, Bottom: word.BoundingBox.Bottom))).ToArray();
        Assert.Equal(9, beforeWords.Length);
        (int Page, double Top) nestedPosition;
        if (useImage) {
            nestedPosition = Assert.Single(pdf.GetPages().SelectMany(page => page.GetImages()
                .Select(image => (Page: page.Number, Top: image.BoundingBox.Top))));
        } else {
            nestedPosition = Assert.Single(pdf.GetPages().SelectMany(page => page.GetWords()
                .Where(word => word.Text == "Nested")
                .Select(word => (Page: page.Number, Top: word.BoundingBox.Top))));
        }
        // PDF user-space Y increases upward: preceding text must be above the following block.
        Assert.All(beforeWords, word => Assert.True(
            word.Page < nestedPosition.Page ||
            word.Page == nestedPosition.Page && word.Bottom >= nestedPosition.Top,
            $"before={word}, nested={nestedPosition}"));

        IReadOnlyList<OfficeImageExportResult> images = document.ToImages(
            new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, LayoutOptions = layout });
        PdfReadDocument sharedPdf = PdfReadDocument.Open(bytes);
        Assert.Equal(sharedPdf.Pages.Count, images.Count);
        for (int page = 0; page < images.Count; page++) {
            Assert.Equal(sharedPdf.Pages[page].ToImage(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes, images[page].Bytes);
        }
    }

    [Fact]
    public void APictureBulletIsDrawnInPdfAndKeepsItsTextForReaders() {
        using WordDocument document = WordDocument.Create();
        using var image = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Images", "Kulek.jpg"));
        WordList list = document.AddPictureBulletList(image);
        WordParagraph item = list.AddItem("Picture bullet");

        WordDocumentTraversal.ListInfo info = WordDocumentTraversal.GetListInfo(item)!.Value;
        Assert.False(info.Ordered);
        Assert.True(info.PictureBulletId > 0);
        Assert.Equal("•", WordDocumentTraversal.BuildListMarkers(document)[item].Marker);
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-picture-bullet-text-fallback");
        Assert.Contains("•", PdfReadDocument.Open(result.ToBytes()).ExtractText(), StringComparison.Ordinal);
    }
}
