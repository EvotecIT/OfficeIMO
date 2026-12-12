using DocumentFormat.OpenXml;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("body", false, false)]
    [InlineData("body", true, false)]
    [InlineData("table", false, false)]
    [InlineData("footnote", false, false)]
    [InlineData("endnote", false, false)]
    [InlineData("header", false, false)]
    [InlineData("footer", false, false)]
    [InlineData("table", false, true)]
    [InlineData("footnote", false, true)]
    [InlineData("endnote", false, true)]
    [InlineData("header", false, true)]
    [InlineData("footer", false, true)]
    public void SaveAsPdf_ParagraphFramesArePlacedOrReportedAndPreserveSource(string story, bool inherited, bool breakOnly) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("BODY");
        WordParagraph paragraph = AddFrameDiagnosticParagraph(document, story);
        paragraph.Text = breakOnly ? string.Empty : "FRAMEDMARKER";
        if (breakOnly) paragraph.AddBreak(WordBreakType.Page);
        SetFrameDiagnosticProperties(document, paragraph, inherited);
        Assert.Empty(document.ValidateDocument());
        string paragraphXml = paragraph.Xml().OuterXml;
        string stylesXml = WordPartXml.Styles(document).OuterXml;
        var options = new WordPdfExportOptions();

        // Frames directly in the body, a header or a footer are placed; frames elsewhere,
        // and frames holding a page break, keep the reported ordinary-paragraph approximation.
        bool placed = !breakOnly && story is "body" or "header" or "footer";
        for (int index = 0; index < 2; index++) {
            var result = document.ConvertToPdfWithEvidence(options);
            using var output = new MemoryStream();
            if (placed) {
                Assert.DoesNotContain(result.Warnings, item => item.Code == "native-paragraph-frame-flattened");
                // A placed frame reports no loss of its own. The default font (Aptos) is missing on
                // machines without Office, where its substitution is the only expected loss.
                Assert.All(result.Diagnostics.Where(item => item.LossKind != OfficeIMO.OfficeConversionLossKind.None),
                    item => Assert.True(item.Code == "font-family-substitution", item.Code + ": " + item.Message));
                Assert.True(result.Save(output).Succeeded);
            } else {
                PdfConversionWarning warning = Assert.Single(result.Warnings,
                    item => item.Code == "native-paragraph-frame-flattened");
                Assert.Equal(OfficeIMO.OfficeConversionLossKind.Approximation, warning.LossKind);
                Assert.True(result.HasLoss);
                Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
                var saved = result.Save(output);
                Assert.True(saved.Succeeded);
                Assert.True(saved.HasLoss);
                Assert.Single(saved.Warnings, item => item.Code == "native-paragraph-frame-flattened");
            }
            byte[] savedPdf = output.ToArray();
            string allText = PdfReadDocument.Open(savedPdf,
                new PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
            Assert.Contains("BODY", allText, StringComparison.Ordinal);
            if (!breakOnly) Assert.Contains("FRAMEDMARKER", allText, StringComparison.Ordinal);
            if (!breakOnly && (story is "header" or "footer"))
                Assert.DoesNotContain("FRAMEDMARKER", PdfReadDocument.Open(savedPdf).ExtractText(), StringComparison.Ordinal);
            Assert.Equal(paragraphXml, paragraph.Xml().OuterXml);
            Assert.Equal(stylesXml, WordPartXml.Styles(document).OuterXml);
        }
    }

    [Fact]
    public void SaveAsPdf_OrdinaryParagraphsDoNotReportFrameLoss() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("PLAINMARKER");
        var result = document.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-paragraph-frame-flattened");
        Assert.Contains("PLAINMARKER", PdfReadDocument.Open(result.ToBytes()).ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_BreakOnlyParagraphFramesReportApproximation(bool columnBreak, bool inherited) {
        using WordDocument document = CreateFrameFlowBreakDocument(columnBreak, inherited, out WordParagraph paragraph);
        string sourceXml = paragraph.Xml().OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(CreateFrameFlowBreakPdfOptions());

        PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "native-paragraph-frame-flattened");
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Approximation, warning.LossKind);
        Assert.True(result.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
        string text = PdfReadDocument.Open(result.ToBytes()).ExtractText();
        Assert.Contains("BEFORE", text, StringComparison.Ordinal);
        Assert.Contains("AFTER", text, StringComparison.Ordinal);
        Assert.Equal(sourceXml, paragraph.Xml().OuterXml);
    }

    [Fact]
    public void SaveAsPdf_BreakOnlyFrameRequireNoLossRejectsApproximation() {
        using WordDocument document = CreateFrameFlowBreakDocument(false, false, out _);

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(CreateFrameFlowBreakPdfOptions());

        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void SaveAsPdf_SplitParagraphFrameReportsOnceAndPreservesContent(bool columnBreak, bool trailingLegacyMark) {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = trailingLegacyMark
            ? WordCompatibilityMode.Word2003 : WordCompatibilityMode.Word2013;
        document.CompatibilitySettings.SplitPageBreakAndParagraphMark = trailingLegacyMark;
        if (columnBreak) document.Sections[0].ColumnCount = 2;
        WordParagraph paragraph = document.AddParagraph("FRAMEBEFORE");
        paragraph.AddBreak(columnBreak ? WordBreakType.Column : WordBreakType.Page);
        if (!trailingLegacyMark) paragraph.AddText("FRAMEAFTER");
        document.AddParagraph("TAIL");
        SetFrameDiagnosticProperties(document, paragraph, inherited: false);
        string sourceXml = paragraph.Xml().OuterXml;

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });

        Assert.Single(result.Warnings, item => item.Code == "native-paragraph-frame-flattened");
        string text = PdfReadDocument.Open(result.ToBytes()).ExtractText();
        Assert.Equal(1, text.Split(new[] { "FRAMEBEFORE" }, StringSplitOptions.None).Length - 1);
        if (!trailingLegacyMark) Assert.Equal(1, text.Split(new[] { "FRAMEAFTER" }, StringSplitOptions.None).Length - 1);
        Assert.Contains("TAIL", text, StringComparison.Ordinal);
        Assert.Equal(sourceXml, paragraph.Xml().OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_BreakOnlyParagraphWithoutFrameRemainsLossless(bool columnBreak) {
        using WordDocument document = CreateFrameFlowBreakDocument(columnBreak, false, out WordParagraph paragraph);
        paragraph.Edit(p => p.ParagraphProperties!.RemoveAllChildren<W.FrameProperties>());

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(CreateFrameFlowBreakPdfOptions());

        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-paragraph-frame-flattened");
        result.ThrowIfLoss();
        string text = PdfReadDocument.Open(result.ToBytes()).ExtractText();
        Assert.Contains("BEFORE", text, StringComparison.Ordinal);
        Assert.Contains("AFTER", text, StringComparison.Ordinal);
    }

    private static WordDocument CreateFrameFlowBreakDocument(bool columnBreak, bool inherited, out WordParagraph paragraph) {
        WordDocument document = WordDocument.Create();
        document.Settings.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2013;
        if (columnBreak) document.Sections[0].ColumnCount = 2;
        document.AddParagraph("BEFORE");
        paragraph = document.AddParagraph();
        paragraph.AddBreak(columnBreak ? WordBreakType.Column : WordBreakType.Page);
        document.AddParagraph("AFTER");
        SetFrameDiagnosticProperties(document, paragraph, inherited);
        return document;
    }

    private static WordPdfExportOptions CreateFrameFlowBreakPdfOptions() {
        var pdfOptions = new PdfCreateOptions();
        pdfOptions.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 'A', 'B', 'E', 'F', 'O', 'R', 'T')));
        return new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (pdfOptions).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        };
    }

    private static void SetFrameDiagnosticProperties(WordDocument document, WordParagraph paragraph, bool inherited) {
        var frame = new W.FrameProperties();
        frame.SetAttribute(new OpenXmlAttribute("w", "w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "3600"));
        frame.SetAttribute(new OpenXmlAttribute("w", "x", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "1440"));
        frame.SetAttribute(new OpenXmlAttribute("w", "y", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "720"));
        if (inherited) {
            WordPartXml.EditStyles(document, styles => styles.Append(
                new W.Style(new W.StyleParagraphProperties(frame)) {
                    Type = W.StyleValues.Paragraph, StyleId = "PositionedFrame"
                }));
            paragraph.StyleId("PositionedFrame");
        } else {
            paragraph.Edit(p => (p.ParagraphProperties ??= new W.ParagraphProperties()).AddChild(frame, true));
        }
    }

    private static WordParagraph AddFrameDiagnosticParagraph(WordDocument document, string story) {
        switch (story) {
            case "body": return document.AddParagraph();
            case "table": return document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
            case "header": return document.PageSetup.Header.AddParagraph();
            case "footer": return document.PageSetup.Footer.AddParagraph();
            default:
                WordParagraph body = document.AddParagraph("REFERENCE");
                bool endnote = story == "endnote";
                IReadOnlyList<WordParagraph> noteParagraphs = endnote ? body.AddEndNote("NOTE").Paragraphs! : body.AddFootNote("NOTE").Paragraphs!;
                W.FootnoteEndnoteType note = endnote
                    ? Assert.Single(WordPartXml.Endnotes(document)!.Elements<W.Endnote>(), item => item.Id?.Value ==
                        Assert.Single(body.Xml().Descendants<W.EndnoteReference>()).Id!.Value)
                    : Assert.Single(WordPartXml.Footnotes(document)!.Elements<W.Footnote>(), item => item.Id?.Value ==
                        Assert.Single(body.Xml().Descendants<W.FootnoteReference>()).Id!.Value);
                Assert.Single(note.Elements<W.Paragraph>());
                return WordParagraph.Wrap(document, noteParagraphs[0].ParagraphNode);
        }
    }
}
