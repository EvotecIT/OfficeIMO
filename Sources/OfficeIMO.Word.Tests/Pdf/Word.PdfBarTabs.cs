using DocumentFormat.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

[Collection("WordTests")]
public sealed class WordPdfBarTabTests {
    [Theory]
    [InlineData("body")]
    [InlineData("table")]
    [InlineData("header")]
    [InlineData("footer")]
    [InlineData("footnote")]
    [InlineData("endnote")]
    [InlineData("heading")]
    [InlineData("empty")]
    public void SaveAsPdf_EffectiveBarTabsPaintWithoutAnAuthoredTabAndReportApproximation(string story) {
        using WordDocument document = CreateDocument();
        WordParagraph paragraph = AddTarget(document, story);
        ConfigureParagraph(paragraph, story == "empty" ? string.Empty : "FIRST\nSECOND");
        SetTabs(paragraph, Tab(W.TabStopValues.Bar));
        string paragraphXml = paragraph.Xml().OuterXml;
        string bodyXml = WordPartXml.Body(document).OuterXml;
        string stylesXml = WordPartXml.Styles(document).OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());
        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code == "native-paragraph-bar-tab-approximated");
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Approximation, warning.LossKind);
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-paragraph-bar-tab-omitted");
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var bars = BarBounds(pdf);
        Assert.Equal(story == "empty" ? 1 : 2, bars.Length);
        Assert.All(bars, bar => Assert.True(bar.Height > 1D));
        Assert.All(bars, bar => Assert.Equal(bars[0].Left, bar.Left, 3));
        if (story is "body" or "heading" or "empty")
            Assert.All(bars, bar => Assert.Equal(108D, bar.Left, 2));
        if (story != "empty") {
            Assert.Contains("FIRST", string.Join("", pdf.GetPages().Select(page => page.Text)), StringComparison.Ordinal);
            Assert.Contains("SECOND", string.Join("", pdf.GetPages().Select(page => page.Text)), StringComparison.Ordinal);
        }
        Assert.Equal(paragraphXml, paragraph.Xml().OuterXml);
        Assert.Equal(bodyXml, WordPartXml.Body(document).OuterXml);
        Assert.Equal(stylesXml, WordPartXml.Styles(document).OuterXml);
    }

    [Theory]
    [InlineData("direct", true)]
    [InlineData("style-masked", false)]
    [InlineData("style-inherited", true)]
    [InlineData("cleared", false)]
    public void SaveAsPdf_BarPaintAndLossUseTheSameNumberingOriginWinners(string origin, bool visible) {
        using WordDocument document = CreateDocument();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Points(54D);
        WordNodeXml.Edit<W.Level>(document, level.Node, xml => {
            xml.PreviousParagraphProperties!.InsertAt(new W.Tabs(Tab(W.TabStopValues.Number)), 0);
            xml.NumberingSymbolRunProperties = new W.NumberingSymbolRunProperties(
                new W.RunFonts { Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName },
                new W.FontSize { Val = "24" });
        });
        WordParagraph paragraph = list.AddItem("FIRST\nSECOND");
        ConfigureParagraph(paragraph, "FIRST\nSECOND");
        if (origin is "style-masked" or "style-inherited") {
            var styleProperties = new W.StyleParagraphProperties(new W.Tabs(Tab(W.TabStopValues.Bar)));
            var style = new W.Style(new W.StyleName { Val = "BarTabs" }, styleProperties) {
                Type = W.StyleValues.Paragraph, StyleId = "BarTabs"
            };
            if (origin == "style-inherited") {
                // The style takes the numbering before it is stored, so the paragraph inherits it from the style.
                W.NumberingProperties numbering = (W.NumberingProperties)paragraph.Xml().ParagraphProperties!.NumberingProperties!.CloneNode(true);
                paragraph.Edit(p => p.ParagraphProperties!.NumberingProperties!.Remove());
                styleProperties.AddChild(numbering, true);
            }
            WordPartXml.EditStyles(document, styles => styles.Append(style));
            paragraph.StyleId("BarTabs");
        } else SetTabs(paragraph, Tab(origin == "cleared" ? W.TabStopValues.Clear : W.TabStopValues.Bar));
        string sourceXml = paragraph.Xml().OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var bars = BarBounds(pdf);
        Assert.Equal(visible ? 2 : 0, bars.Length);
        if (visible) {
            // The rule stays at source position36pt even though the numbered
            // continuation text begins72pt from the containing text margin.
            Assert.All(bars, bar => Assert.Equal(108D, bar.Left, 2));
            Assert.Single(result.Warnings, item => item.Code == "native-paragraph-bar-tab-approximated");
        } else Assert.DoesNotContain(result.Warnings, item => item.Code.StartsWith("native-paragraph-bar-tab-", StringComparison.Ordinal));
        Assert.Equal(sourceXml, paragraph.Xml().OuterXml);
    }

    [Fact]
    public void SaveAsPdf_ImplicitParagraphAfterFinalTableRetainsDefaultBarWithoutChangingBody() {
        using WordDocument document = CreateDocument();
        SetDefaultBar(document);
        WordParagraph cell = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
        ConfigureParagraph(cell, "CELL");
        SetTabs(cell, Tab(W.TabStopValues.Clear));
        W.Body body = WordPartXml.Body(document);
        Assert.DoesNotContain(body.ChildElements, element => element is W.Paragraph);
        string bodyXml = body.OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var bar = Assert.Single(BarBounds(pdf));
        var cellLetter = pdf.GetPage(1).Letters.First(letter => letter.Value == "C");
        Assert.True(bar.Top < cellLetter.StartBaseLine.Y,
            "The implicit paragraph's rule belongs below the table, not on its cell text line.");
        Assert.Equal(108D, bar.Left, 2);
        Assert.Single(result.Warnings, item => item.Code == "native-paragraph-bar-tab-approximated");
        Assert.Equal(bodyXml, WordPartXml.Body(document).OuterXml);
    }

    [Fact]
    public void SaveAsPdf_EmptyReferencedFooterRetainsItsImplicitBarParagraph() {
        using WordDocument document = CreateDocument();
        SetDefaultBar(document);
        WordParagraph body = document.AddParagraph("BODY");
        SetTabs(body, Tab(W.TabStopValues.Clear));
        WordFooter footer = document.PageSetup.Footer;
        footer.Edit(document, f => f.RemoveAllChildren());
        // Creating the footer also creates an empty default header. Isolate
        // this footer contract by explicitly clearing its inherited header bar.
        WordHeader header = document.PageSetup.Header;
        header.Edit(document, h => h.RemoveAllChildren());
        SetTabs(header.AddParagraph(), Tab(W.TabStopValues.Clear));
        string sourceXml = footer.Xml().OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var bar = Assert.Single(BarBounds(pdf));
        Assert.Equal(108D, bar.Left, 2);
        Assert.True(bar.Top < 72D, "The implicit footer line remains inside its physical footer region.");
        Assert.Single(result.Warnings, item => item.Code == "native-paragraph-bar-tab-approximated");
        Assert.Equal(sourceXml, footer.Xml().OuterXml);
    }

    [Fact]
    public void SaveAsPdf_FlatRunningProjectionReportsOmittedEffectiveBars() {
        using WordDocument document = CreateDocument();
        document.AddParagraph("BODY");
        WordParagraph paragraph = document.PageSetup.Header.AddParagraph("FIRST");
        ConfigureParagraph(paragraph, "FIRST");
        SetTabs(paragraph, Tab(W.TabStopValues.Bar));
        WordPdfExportOptions options = Options();
        options.PdfOptions!.PageSetup.Header.FontSize = global::OfficeIMO.OfficeLength.Points(10D);

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code == "native-paragraph-bar-tab-omitted");
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Empty(BarBounds(pdf));
        Assert.Contains("FIRST", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ObjectOnlyProjectionReportsOmissionBeforeAnyApproximation(bool header) {
        using WordDocument document = CreateDocument();
        document.AddParagraph("BODY");
        WordParagraph paragraph = header ? document.PageSetup.Header.AddParagraph() : document.AddParagraph();
        ConfigureParagraph(paragraph, string.Empty);
        paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(48D), OfficeIMO.OfficeLength.Points(36D), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#00A060"), Vml = true });
        SetTabs(paragraph, Tab(W.TabStopValues.Bar));
        string sourceXml = paragraph.Xml().OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());

        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code.StartsWith("native-paragraph-bar-tab-", StringComparison.Ordinal));
        Assert.Equal("native-paragraph-bar-tab-omitted", warning.Code);
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Empty(BarBounds(pdf));
        Assert.Contains(pdf.GetPage(1).Paths, path => path.IsFilled);
        Assert.Equal(sourceXml, paragraph.Xml().OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ObjectOnlyCellRetainsItsDecoratedMark(bool header) {
        using WordDocument document = CreateDocument();
        document.AddParagraph("BODY");
        WordTable table = header ? document.PageSetup.Header.AddTable(1, 1) : document.AddTable(1, 1);
        WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        ConfigureParagraph(paragraph, string.Empty);
        paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(48D), OfficeIMO.OfficeLength.Points(36D), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#00A060"), Vml = true });
        SetTabs(paragraph, Tab(W.TabStopValues.Bar));
        string sourceXml = paragraph.Xml().OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());

        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code.StartsWith("native-paragraph-bar-tab-", StringComparison.Ordinal));
        Assert.Equal("native-paragraph-bar-tab-approximated", warning.Code);
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Approximation, warning.LossKind);
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Single(BarBounds(pdf));
        Assert.Equal(sourceXml, paragraph.Xml().OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_MergeContinuationBarsDoNotCreatePaintOrLoss(bool vertical) {
        using WordDocument document = CreateDocument();
        WordTable table = document.AddTable(vertical ? 2 : 1, vertical ? 1 : 2);
        WordTableCell anchor = table.Rows[0].Cells[0];
        WordTableCell continuation = vertical ? table.Rows[1].Cells[0] : table.Rows[0].Cells[1];
        ConfigureParagraph(anchor.Paragraphs[0], "FIRST");
        ConfigureParagraph(continuation.Paragraphs[0], "OMITTED");
        SetTabs(continuation.Paragraphs[0], Tab(W.TabStopValues.Bar));
        if (vertical) {
            anchor.VerticalMerge = WordCellMerge.Restart;
            continuation.VerticalMerge = WordCellMerge.Continue;
        } else {
            anchor.HorizontalMerge = WordCellMerge.Restart;
            continuation.HorizontalMerge = WordCellMerge.Continue;
        }
        string tableXml = table.Xml().OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());

        Assert.DoesNotContain(result.Warnings, item => item.Code.StartsWith("native-paragraph-bar-tab-", StringComparison.Ordinal));
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Empty(BarBounds(pdf));
        Assert.Contains("FIRST", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.DoesNotContain("OMITTED", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.Equal(tableXml, table.Xml().OuterXml);
    }

    [Fact]
    public void SaveAsPdf_TableTextBoxBarReportsOmission() {
        using WordDocument document = CreateDocument();
        WordParagraph paragraph = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
        var inner = new W.Paragraph(new W.ParagraphProperties(new W.Tabs(Tab(W.TabStopValues.Bar))),
            new W.Run(new W.Text("FIRST")));
        var shape = new DocumentFormat.OpenXml.Vml.Shape(new DocumentFormat.OpenXml.Vml.TextBox(new W.TextBoxContent(inner))) {
            Id = "CellBox", Type = "#_x0000_t202", Style = "width:96pt;height:36pt"
        };
        paragraph.Edit(p => p.Append(new W.Run(new W.Picture(shape))));
        string sourceXml = paragraph.Xml().OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());

        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code.StartsWith("native-paragraph-bar-tab-", StringComparison.Ordinal));
        Assert.Equal("native-paragraph-bar-tab-omitted", warning.Code);
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Empty(BarBounds(pdf));
        Assert.Equal(sourceXml, paragraph.Xml().OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_NestedTextBoxOwnersReportPaintedOrOmittedBars(bool surroundingText) {
        using WordDocument document = CreateDocument();
        WordParagraph outer = document.AddParagraph("PREFIX");
        WordParagraph middle = outer.AddTextBox(string.Empty, new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).Paragraphs.Single();
        ConfigureParagraph(middle, surroundingText ? "FIRST" : string.Empty);
        middle.AddTextBox("INNER", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        if (surroundingText) middle.AddText("SECOND");
        SetTabs(middle, Tab(W.TabStopValues.Bar));
        string sourceXml = outer.Xml().OuterXml;
        Assert.Empty(document.ValidateDocument());

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());

        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code.StartsWith("native-paragraph-bar-tab-", StringComparison.Ordinal));
        Assert.Equal(surroundingText ? "native-paragraph-bar-tab-approximated" : "native-paragraph-bar-tab-omitted", warning.Code);
        Assert.Equal(surroundingText ? OfficeIMO.OfficeConversionLossKind.Approximation : OfficeIMO.OfficeConversionLossKind.Omission,
            warning.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Equal(surroundingText ? 2 : 0, BarBounds(pdf).Length);
        string text = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains("PREFIX", text, StringComparison.Ordinal);
        Assert.Contains("INNER", text, StringComparison.Ordinal);
        if (surroundingText) {
            Assert.True(text.IndexOf("FIRST", StringComparison.Ordinal) < text.IndexOf("INNER", StringComparison.Ordinal));
            Assert.True(text.IndexOf("INNER", StringComparison.Ordinal) < text.IndexOf("SECOND", StringComparison.Ordinal));
        }
        Assert.Equal(sourceXml, outer.Xml().OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_NestedRunningBoxOwnerReportsOmissionBeforeDeferredPainting(bool footer) {
        using WordDocument document = CreateDocument();
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordParagraph outer = story.AddParagraph("PREFIX");
        WordParagraph middle = outer.AddTextBox(string.Empty, new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).Paragraphs.Single();
        ConfigureParagraph(middle, string.Empty);
        middle.AddTextBox("INNER", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        SetTabs(middle, Tab(W.TabStopValues.Bar));
        story.AddParagraph().AddField(WordFieldType.SectionPages);
        document.AddParagraph("BODY");
        string sourceXml = outer.Xml().OuterXml;
        Assert.Empty(document.ValidateDocument());

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());

        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code.StartsWith("native-paragraph-bar-tab-", StringComparison.Ordinal));
        Assert.Equal("native-paragraph-bar-tab-omitted", warning.Code);
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Empty(BarBounds(pdf));
        string text = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains("PREFIX", text, StringComparison.Ordinal);
        Assert.Contains("INNER", text, StringComparison.Ordinal);
        Assert.Equal(sourceXml, outer.Xml().OuterXml);
    }

    [Theory]
    [InlineData("marker")]
    [InlineData("reference")]
    [InlineData("equation")]
    public void SaveAsPdf_NestedBoxOwnStructuralContentRetainsItsBar(string kind) {
        using WordDocument document = CreateDocument();
        WordParagraph outer = document.AddParagraph("PREFIX");
        WordParagraph middle = outer.AddTextBox(string.Empty, new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).Paragraphs.Single();
        ConfigureParagraph(middle, string.Empty);
        middle.AddTextBox("INNER", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        if (kind == "marker") {
            WordList list = document.AddCustomList();
            list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
            WordNodeXml.Edit<W.Level>(document, list.Numbering.Levels[0].Node, xml => xml.NumberingSymbolRunProperties = new W.NumberingSymbolRunProperties(
                new W.RunFonts { Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName },
                new W.FontSize { Val = "24" }));
            WordParagraph seed = list.AddItem("SEED");
            W.NumberingProperties numbering = (W.NumberingProperties)seed.Xml().ParagraphProperties!.NumberingProperties!.CloneNode(true);
            middle.Edit(p => p.ParagraphProperties!.AddChild(numbering, true));
            WordPartXml.EditBody(document, body => body.Elements<W.Paragraph>().Single(p => p.InnerText == "SEED").Remove());
        } else if (kind == "reference") middle.AddFootnote("NOTEBODY");
        else middle.AddEquation("<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>MATH</m:t></m:r></m:oMath>");
        SetTabs(middle, Tab(W.TabStopValues.Bar));
        string sourceXml = outer.Xml().OuterXml;
        Assert.Empty(document.ValidateDocument());

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());

        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code.StartsWith("native-paragraph-bar-tab-", StringComparison.Ordinal));
        Assert.Equal("native-paragraph-bar-tab-approximated", warning.Code);
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Approximation, warning.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Single(BarBounds(pdf));
        string text = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains("INNER", text, StringComparison.Ordinal);
        Assert.Contains(kind == "marker" ? "1" : kind == "reference" ? "NOTEBODY" : "MATH", text, StringComparison.Ordinal);
        Assert.Equal(sourceXml, outer.Xml().OuterXml);
    }

    [Theory]
    [InlineData("line")]
    [InlineData("beside")]
    [InlineData("behind")]
    public void SaveAsPdf_RunningMixedGroupBarReportMatchesItsActualOwnerLine(string placement) {
        using WordDocument document = CreateDocument();
        WordHeader story = document.PageSetup.Header;
        WordParagraph outer = story.AddParagraph("PREFIX");
        WordParagraph middle = outer.AddTextBox(string.Empty, new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).Paragraphs.Single();
        ConfigureParagraph(middle, string.Empty);
        middle.AddTextBox("INNER", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        middle.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0D), OfficeLength.Points(0D), OfficeLength.Points(16D), OfficeLength.Points(8D)) { FillColor = OfficeColor.Parse("00FF00") },
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(16D), OfficeLength.Points(0D), OfficeLength.Points(16D), OfficeLength.Points(8D)) { FillColor = OfficeColor.Parse("00FF00") }
        }, OfficeLength.Points(180D), OfficeLength.Points(30D));
        middle.Edit(p => {
            var anchor = p.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>()
                .Single(candidate => candidate.Descendants<DocumentFormat.OpenXml.Drawing.GraphicData>()
                    .Any(data => data.Uri?.Value == "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"));
            if (placement == "line") {
                // A group measured from its line has no fixed place, so it flows.
                anchor.VerticalPosition!.RelativeFrom = DocumentFormat.OpenXml.Drawing.Wordprocessing.VerticalRelativePositionValues.Line;
                return;
            }
            if (placement == "beside") return;
            anchor.BehindDoc = true;
            anchor.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.Wordprocessing.WrapSquare>();
            anchor.AddChild(new DocumentFormat.OpenXml.Drawing.Wordprocessing.WrapNone(), true);
        });
        SetTabs(middle, Tab(W.TabStopValues.Bar));
        // Required field flow admits the group before ordinary running-story
        // drawing exclusions. A group that floats leaves its paragraph a line; one that flows does not.
        story.AddParagraph().AddField(WordFieldType.SectionPages);
        document.AddParagraph("BODY");
        string sourceXml = story.Xml().OuterXml;
        Assert.Empty(document.ValidateDocument());

        bool floats = placement != "line";
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(Options());
        // Capture the report before deferred running content is painted.
        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code.StartsWith("native-paragraph-bar-tab-", StringComparison.Ordinal));
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Equal(floats ? 1 : 0, BarBounds(pdf).Length);
        Assert.Contains(pdf.GetPage(1).Paths,
            path => path.IsFilled && path.FillColor.ToRGBValues() == (0D, 1D, 0D));
        string text = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains("PREFIX", text, StringComparison.Ordinal);
        Assert.Contains("INNER", text, StringComparison.Ordinal);
        Assert.Equal(floats ? "native-paragraph-bar-tab-approximated" : "native-paragraph-bar-tab-omitted", warning.Code);
        Assert.Equal(floats ? OfficeIMO.OfficeConversionLossKind.Approximation : OfficeIMO.OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
        Assert.Equal(sourceXml, story.Xml().OuterXml);
    }

    private static WordDocument CreateDocument() {
        WordDocument document = WordDocument.Create();
        document.Settings.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        return document;
    }

    private static WordPdfExportOptions Options() {
        var pdf = new PdfCreateOptions();
        pdf.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(" ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789.i".Select(character => (int)character).Concat(Enumerable.Range(32, 95)).Distinct().ToArray())));
        return new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (pdf).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        };
    }

    private static WordParagraph AddTarget(WordDocument document, string story) {
        switch (story) {
            case "body":
            case "empty": return document.AddParagraph();
            case "table": return document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
            case "header": document.AddParagraph("BODY"); return document.PageSetup.Header.AddParagraph();
            case "footer": document.AddParagraph("BODY"); return document.PageSetup.Footer.AddParagraph();
            case "heading":
                WordParagraph heading = document.AddParagraph();
                heading.Style = WordParagraphStyle.Heading1;
                return heading;
            default:
                WordParagraph reference = document.AddParagraph("REFERENCE");
                if (story == "endnote") reference.AddEndnote("NOTE");
                else reference.AddFootnote("NOTE");
                long id = story == "endnote"
                    ? Assert.Single(reference.Xml().Descendants<W.EndnoteReference>()).Id!.Value
                    : Assert.Single(reference.Xml().Descendants<W.FootnoteReference>()).Id!.Value;
                OfficeXmlNode note = WordNoteResolver.Find(document, story, id);
                return WordParagraph.Wrap(document, Assert.Single(OfficeIMO.Word.OpenXml.WordXml.WElements(note, "p")));
        }
    }

    private static void ConfigureParagraph(WordParagraph paragraph, string text) {
        paragraph.Text = text;
        paragraph.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        paragraph.Edit(p => (p.ParagraphProperties ??= new W.ParagraphProperties()).SpacingBetweenLines = new W.SpacingBetweenLines {
            Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Auto
        });
    }

    private static W.TabStop Tab(W.TabStopValues alignment) => new() { Position = 720, Val = alignment };

    private static void SetTabs(WordParagraph paragraph, params W.TabStop[] tabs) {
        paragraph.Edit(p => (p.ParagraphProperties ??= new W.ParagraphProperties()).Tabs = new W.Tabs(tabs));
    }

    private static void SetDefaultBar(WordDocument document) {
        WordPartXml.EditStyles(document, styles => {
            W.DocDefaults defaults = styles.DocDefaults ?? styles.PrependChild(new W.DocDefaults());
            W.ParagraphPropertiesDefault paragraph = defaults.ParagraphPropertiesDefault ?? defaults.AppendChild(new W.ParagraphPropertiesDefault());
            W.ParagraphPropertiesBaseStyle properties = paragraph.ParagraphPropertiesBaseStyle ?? paragraph.AppendChild(new W.ParagraphPropertiesBaseStyle());
            properties.AddChild(new W.Tabs(Tab(W.TabStopValues.Bar)), true);
        });
    }

    private static UglyToad.PdfPig.Core.PdfRectangle[] BarBounds(PdfPigDocument pdf) => pdf.GetPages()
        .SelectMany(page => page.Paths).Where(path => path.IsStroked && Math.Abs(path.LineWidth - 0.14D) < .001D)
        .Select(path => path.GetBoundingRectangle()).Where(rectangle => rectangle is { Width: < .02D, Height: > 1D })
        .Select(rectangle => rectangle!.Value).ToArray();
}
