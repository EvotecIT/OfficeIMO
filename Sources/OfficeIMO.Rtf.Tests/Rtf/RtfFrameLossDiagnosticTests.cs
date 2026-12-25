using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Word.Rtf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfFrameLossDiagnosticTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WordDocumentDefaultParagraphLossIsReportedWithoutChangingSource(bool frame) {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("DEFAULTSMARKER");
        WordPartXml.EditStyles(word, stylesXml => {
            W.Styles styles = stylesXml;
            W.DocDefaults defaults = styles.DocDefaults ??= new W.DocDefaults();
            W.ParagraphPropertiesDefault paragraphDefaults = defaults.ParagraphPropertiesDefault ??=
                new W.ParagraphPropertiesDefault();
            W.ParagraphPropertiesBaseStyle properties = paragraphDefaults.ParagraphPropertiesBaseStyle ??=
                new W.ParagraphPropertiesBaseStyle();
            if (frame) {
                properties.AddChild(new W.FrameProperties { Width = "3600" }, true);
            } else {
                properties.AddChild(new W.Tabs(new W.TabStop { Val = W.TabStopValues.Clear, Position = 4320 }), true);
            }
        });
        string documentXml = WordPartXml.Document(word).OuterXml;
        string stylesXml = WordPartXml.Styles(word).OuterXml;

        RtfConversionResult<RtfDocument> result = word.ConvertToRtfWithEvidence();

        string code = frame ? "WordRtfParagraphFramesFlattened" : "WordRtfTabClearsOmitted";
        RtfConversionDiagnostic warning = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == code);
        Assert.Equal(frame ? RtfConversionAction.Flattened : RtfConversionAction.Omitted, warning.Action);
        Assert.Equal(1, warning.Count);
        Assert.True(result.HasLoss);
        Assert.Throws<RtfConversionLossException>(() => result.ThrowIfLoss());
        RtfParagraph converted = Assert.Single(result.Value.Paragraphs);
        Assert.Equal("DEFAULTSMARKER", converted.ToPlainText());
        Assert.False(converted.Frame.HasAnyValue);
        Assert.Empty(converted.TabStops);
        Assert.Equal(documentXml, WordPartXml.Document(word).OuterXml);
        Assert.Equal(stylesXml, WordPartXml.Styles(word).OuterXml);
    }

    [Theory]
    [InlineData("body")]
    [InlineData("table")]
    [InlineData("footnote")]
    [InlineData("endnote")]
    [InlineData("header")]
    [InlineData("footer")]
    public void EffectiveFrameLossIsReportedByDirectAndBridgeRoutesWithoutChangingSource(string story) {
        RtfDocument source = RtfDocument.Create();
        source.AddStyle(7, "Positioned").Frame.Size(OfficeLength.Points(180)).Position(horizontalOffset: OfficeLength.Points(72), verticalOffset: OfficeLength.Points(36));
        source.AddParagraph("BODY");
        RtfParagraph framed = AddParagraph(source, story);
        framed.Style(7).AddText("FRAMEDMARKER");
        string original = source.ToRtf();

        PdfCore.PdfDocumentConversionResult direct = source.ConvertToPdfWithEvidence();
        PdfCore.PdfConversionWarning directWarning = Assert.Single(direct.Warnings,
            warning => warning.Code == "ParagraphFrameFlattened");
        Assert.Equal(OfficeConversionLossKind.Approximation, directWarning.LossKind);
        Assert.True(direct.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => direct.ThrowIfLoss());
        Assert.Contains("FRAMEDMARKER", PdfCore.PdfReadDocument.Open(direct.ToBytes(),
            new PdfCore.PdfLoadOptions { IncludeArtifactText = true }).ExtractText(), StringComparison.Ordinal);

        RtfConversionResult<WordDocument> bridge = source.ConvertToWordWithEvidence();
        using WordDocument word = bridge.Value;
        if (story is "header" or "footer") {
            WordHeaderFooter runningStory = story == "header"
                ? Assert.IsType<WordHeader>(word.PageSetup.GetHeader(OfficeHeaderFooterKind.Default))
                : Assert.IsType<WordFooter>(word.PageSetup.GetFooter(OfficeHeaderFooterKind.Default));
            Assert.Contains("FRAMEDMARKER", string.Concat(runningStory.Paragraphs.Select(item => item.Text)), StringComparison.Ordinal);
            var section = Assert.Single(word.Sections);
            Assert.False(section.PageSetup.DifferentFirstPage);
            string relationshipId = story == "header"
                ? Assert.Single(WordPartXml.SectionProperties(section).Elements<W.HeaderReference>(),
                    reference => reference.Type?.Value == W.HeaderFooterValues.Default).Id!.Value!
                : Assert.Single(WordPartXml.SectionProperties(section).Elements<W.FooterReference>(),
                    reference => reference.Type?.Value == W.HeaderFooterValues.Default).Id!.Value!;
            var part = WordPackageXml.OpenSaved(word).MainDocumentPart!.GetPartById(relationshipId);
            string nativeText = part switch {
                DocumentFormat.OpenXml.Packaging.HeaderPart header => header.Header!.InnerText,
                DocumentFormat.OpenXml.Packaging.FooterPart footer => footer.Footer!.InnerText,
                _ => throw new InvalidOperationException("The running-story reference must resolve to its native part.")
            };
            Assert.Contains("FRAMEDMARKER", nativeText, StringComparison.Ordinal);
        }
        RtfConversionDiagnostic bridgeWarning = Assert.Single(bridge.Report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "RtfWordParagraphFramesFlattened");
        Assert.Equal(RtfConversionAction.Flattened, bridgeWarning.Action);
        Assert.Equal(1, bridgeWarning.Count);
        Assert.True(bridge.HasLoss);
        Assert.Throws<RtfConversionLossException>(() => bridge.ThrowIfLoss());
        using var output = new MemoryStream();
        PdfCore.PdfSaveResult saved = word.ConvertToPdfWithEvidence().WithSourceConversionReport(bridge.Report).Save(output);
        Assert.True(saved.Succeeded);
        Assert.True(saved.HasLoss);
        Assert.Contains(saved.ConversionDiagnostics, diagnostic => diagnostic.Code == "RtfWordParagraphFramesFlattened" &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Throws<RtfConversionLossException>(() => saved.ThrowIfLoss());
        byte[] savedPdf = output.ToArray();
        Assert.Contains("FRAMEDMARKER", PdfCore.PdfReadDocument.Open(savedPdf,
            new PdfCore.PdfLoadOptions { IncludeArtifactText = true }).ExtractText(), StringComparison.Ordinal);
        if (story is "header" or "footer") {
            // Running stories are tagged pagination artifacts. Ordinary text
            // extraction excludes them; that is not evidence of missing paint.
            Assert.DoesNotContain("FRAMEDMARKER", PdfCore.PdfReadDocument.Open(savedPdf).ExtractText(), StringComparison.Ordinal);
        }
        Assert.Equal(original, source.ToRtf());
        Assert.False(framed.Frame.HasAnyValue);
    }

    [Fact]
    public void FrameWarningsAreScopedToEachConversionAndDirectSaveReport() {
        RtfDocument source = RtfDocument.Create();
        source.AddParagraph("FRAMEDMARKER").Frame.WidthTwips = 3600;
        var options = new RtfPdfExportOptions();
        for (int index = 0; index < 2; index++) {
            using var output = new MemoryStream();
            PdfCore.PdfSaveResult saved = source.ConvertToPdfWithEvidence(options).Save(output);
            Assert.Single(saved.Warnings, warning => warning.Code == "ParagraphFrameFlattened");
            Assert.True(saved.HasLoss);
            Assert.Contains("FRAMEDMARKER", PdfCore.PdfReadDocument.Open(output.ToArray()).ExtractText(), StringComparison.Ordinal);
        }
        RtfDocument plain = RtfDocument.Create();
        plain.AddParagraph("PLAINMARKER");
        Assert.DoesNotContain(plain.ConvertToPdfWithEvidence(options).Warnings, warning => warning.Code == "ParagraphFrameFlattened");
        var wordResult = plain.ConvertToWordWithEvidence();
        wordResult.ThrowIfLoss();
        using WordDocument word = wordResult.Value;
    }

    [Fact]
    public void SkippedAndInactiveRunningStoriesDoNotReportFrameFlattening() {
        RtfDocument source = RtfDocument.Create();
        source.AddParagraph("BODY");
        source.AddHeader(RtfHeaderFooterKind.FirstHeader).AddParagraph("INACTIVE").Frame.WidthTwips = 3600;
        source.AddHeader().AddParagraph("SKIPPED").Frame.WidthTwips = 3600;

        Assert.DoesNotContain(source.ConvertToPdfWithEvidence(new RtfPdfExportOptions { Content = RtfPdfContent.Default & ~RtfPdfContent.HeaderFooters }).Warnings,
            warning => warning.Code == "ParagraphFrameFlattened");
        Assert.Single(source.ConvertToPdfWithEvidence().Warnings, warning => warning.Code == "ParagraphFrameFlattened");
    }

    [Fact]
    public void WordTabStopsLeftOfTheMarginAreReportedAndOmitted() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("TABS");
        paragraph.Edit(xml => (xml.ParagraphProperties ??= new W.ParagraphProperties()).AddChild(new W.Tabs(
            new W.TabStop { Val = W.TabStopValues.Left, Position = -720 }, new W.TabStop { Val = W.TabStopValues.Left, Position = 1440 }), true));

        RtfConversionResult<RtfDocument> result = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic warning = Assert.Single(result.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "WordRtfNegativeTabsOmitted");
        Assert.Equal(RtfConversionAction.Omitted, warning.Action);
        Assert.Equal(1440, Assert.Single(Assert.Single(result.Value.Paragraphs).TabStops).PositionTwips);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WordTabClearMetadataReportsOmissionEvenWithNoActiveTabStops(bool inStyle) {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("CLEARED");
        var tabs = new W.Tabs(new W.TabStop { Val = W.TabStopValues.Clear, Position = 4320 });
        if (inStyle) {
            WordPartXml.EditStyles(word, partXml => partXml.Append(
                new W.Style(new W.StyleParagraphProperties(tabs)) {
                    Type = W.StyleValues.Paragraph, StyleId = "ClearedTabs"
                }));
            paragraph.StyleId("ClearedTabs");
        } else {
            paragraph.Edit(xml => (xml.ParagraphProperties ??= new W.ParagraphProperties()).AddChild(tabs, true));
        }
        string original = paragraph.Xml().OuterXml;
        RtfConversionResult<RtfDocument> result = word.ConvertToRtfWithEvidence();
        RtfConversionDiagnostic warning = Assert.Single(result.Report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "WordRtfTabClearsOmitted");
        Assert.Equal(RtfConversionAction.Omitted, warning.Action);
        Assert.Equal(1, warning.Count);
        Assert.True(result.HasLoss);
        Assert.Throws<RtfConversionLossException>(() => result.ThrowIfLoss());
        Assert.Equal(original, paragraph.Xml().OuterXml);
        Assert.Contains("CLEARED", string.Concat(result.Value.Paragraphs.Select(item => item.ToPlainText())), StringComparison.Ordinal);
        Assert.Empty(Assert.Single(result.Value.Paragraphs).TabStops);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WordFramesReportFlatteningWhenTheirTextIsConvertedToRtf(bool inStyle) {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("FRAMEDMARKER");
        var frame = new W.FrameProperties();
        frame.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("w", "w",
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "3600"));
        if (inStyle) {
            WordPartXml.EditStyles(word, partXml => partXml.Append(
                new W.Style(new W.StyleParagraphProperties(frame)) {
                    Type = W.StyleValues.Paragraph, StyleId = "Positioned"
                }));
            paragraph.StyleId("Positioned");
        } else {
            paragraph.Edit(xml => (xml.ParagraphProperties ??= new W.ParagraphProperties()).AddChild(frame, true));
        }
        string paragraphXml = paragraph.Xml().OuterXml;
        string stylesXml = WordPartXml.Styles(word).OuterXml;

        RtfConversionResult<RtfDocument> result = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics,
            item => item.Code == "WordRtfParagraphFramesFlattened");
        Assert.Equal(RtfConversionAction.Flattened, diagnostic.Action);
        Assert.Equal(1, diagnostic.Count);
        Assert.True(result.HasLoss);
        Assert.Throws<RtfConversionLossException>(() => result.ThrowIfLoss());
        Assert.Contains("FRAMEDMARKER", string.Concat(result.Value.Paragraphs.Select(item => item.ToPlainText())), StringComparison.Ordinal);
        Assert.Equal(paragraphXml, paragraph.Xml().OuterXml);
        Assert.Equal(stylesXml, WordPartXml.Styles(word).OuterXml);
    }

    private static RtfParagraph AddParagraph(RtfDocument document, string story) {
        switch (story) {
            case "body": return document.AddParagraph();
            case "table": return document.AddTable(1, 1).Rows[0].Cells[0].AddParagraph();
            case "header": return document.AddHeader().AddParagraph();
            case "footer": return document.AddFooter().AddParagraph();
            default:
                RtfNote note = document.AddNote(story == "endnote" ? RtfNoteKind.Endnote : RtfNoteKind.Footnote);
                document.AddParagraph().AddNoteReference(note);
                return note.AddParagraph();
        }
    }

    [Theory]
    [InlineData(@"{\rtf1\deftab-7 Text}")]
    [InlineData(@"{\rtf1\paperw-5\margl-100 Text}")]
    public void RtfSettingsWordCannotStoreAreReportedAsOmitted(string source) {
        RtfConversionResult<WordDocument> result = RtfDocument.Parse(source).ConvertToWordWithEvidence();
        using WordDocument word = result.Value;
        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == "RtfWordSettingsOutOfRangeOmitted" && item.Action == RtfConversionAction.Omitted);
    }
}
