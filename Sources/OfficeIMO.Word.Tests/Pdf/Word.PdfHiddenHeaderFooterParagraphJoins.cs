using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, false)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public void SaveAsPdf_HiddenHeaderFooterMarkJoinsTextAndPreservesWhitespace(bool footer, bool nativeDoc, bool whitespace) {
        using WordDocument source = CreateJoinedParagraphDocument();
        source.AddParagraph("BODY"); _ = source.PageSetup.Header;
        WordHeaderFooter story = footer ? source.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) : source.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
        WordParagraph alpha = story.AddParagraph(whitespace ? "ALPHA " : "ALPHA");
        story.AddParagraph("BETA"); HideJoinMark(alpha, true);
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        string before = GetHeaderJoinStoryXml(document, footer);
        using var pdf = OpenJoinedParagraphPdf(document);
        var page = pdf.GetPage(1);
        if (whitespace) {
            var words = page.GetWords().ToArray();
            var first = Assert.Single(words, word => word.Text == "ALPHA");
            var last = Assert.Single(words, word => word.Text == "BETA");
            Assert.Equal(first.BoundingBox.Bottom, last.BoundingBox.Bottom, 3);
            Assert.True(last.BoundingBox.Left > first.BoundingBox.Right);
        } else Assert.Single(page.GetWords(), word => word.Text == "ALPHABETA");
        Assert.Equal(before, GetHeaderJoinStoryXml(document, footer));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_VisibleHeaderFooterMarkRetainsSeparateLines(bool footer, bool nativeDoc) {
        using WordDocument source = CreateJoinedParagraphDocument();
        source.AddParagraph("BODY"); _ = source.PageSetup.Header;
        WordHeaderFooter story = footer ? source.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) : source.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
        WordParagraph alpha = story.AddParagraph("ALPHA"); HideJoinMark(alpha, false);
        story.AddParagraph("BETA");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        using var pdf = OpenJoinedParagraphPdf(document);
        var words = pdf.GetPage(1).GetWords().ToArray();
        var first = Assert.Single(words, word => word.Text == "ALPHA");
        var last = Assert.Single(words, word => word.Text == "BETA");
        Assert.True(first.BoundingBox.Bottom > last.BoundingBox.Bottom);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_HiddenHeaderFooterChainSkipsHiddenTextAndUsesFirstAlignment(bool footer) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.AddParagraph("BODY"); _ = document.PageSetup.Header;
        WordHeaderFooter story = footer ? document.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) : document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
        WordParagraph alpha = story.AddParagraph("ALPHA "); alpha.Alignment = WordParagraphAlignment.Center; HideJoinMark(alpha, true);
        WordParagraph hidden = story.AddParagraph("SECRET"); hidden.Hidden = true; HideJoinMark(hidden, true);
        WordParagraph beta = story.AddParagraph("BETA"); beta.Alignment = WordParagraphAlignment.Right;
        story.AddParagraph("SECOND");
        using var pdf = OpenJoinedParagraphPdf(document);
        var words = pdf.GetPage(1).GetWords().ToArray();
        var first = Assert.Single(words, word => word.Text == "ALPHA");
        var last = Assert.Single(words, word => word.Text == "BETA");
        Assert.Equal(first.BoundingBox.Bottom, last.BoundingBox.Bottom, 3);
        Assert.True(last.BoundingBox.Right < 450);
        Assert.DoesNotContain("SECRET", pdf.GetPage(1).Text);
        Assert.Contains("SECOND", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_MixedHeaderFooterJoinRetainsTypographyOnJoinedBaseline(bool footer) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.AddParagraph("BODY"); _ = document.PageSetup.Header;
        WordHeaderFooter story = footer ? document.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) : document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
        WordParagraph alpha = story.AddParagraph("ALPHA"); HideJoinMark(alpha, true);
        story.AddParagraph("BETA").Bold = true;
        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        });
        using var pdf = PdfPigDocument.Open(result.Value.ToBytes());
        var letters = pdf.GetPage(1).Letters;
        var alphaStart = letters.First(letter => letter.Value == "A");
        var betaStart = letters.First(letter => letter.Value == "B");
        Assert.Contains("ALPHABETA", pdf.GetPage(1).Text);
        Assert.Equal(alphaStart.StartBaseLine.Y, betaStart.StartBaseLine.Y, 3);
        Assert.DoesNotContain("Bold", alphaStart.FontName, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Bold", betaStart.FontName, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(result.Report.Warnings, warning => warning.Code == "native-hidden-paragraph-join-unsupported");
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 0)]
    [InlineData(false, 1)]
    [InlineData(true, 1)]
    [InlineData(false, 2)]
    [InlineData(true, 2)]
    public void SaveAsPdf_UnsupportedRunningStoryJoinReportsLossBeforeSerialization(bool footer, int tableDepth) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.AddParagraph("BODY"); _ = document.PageSetup.Header;
        WordHeaderFooter story = footer ? document.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) : document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
        WordTableCell? cell = tableDepth > 0 ? story.AddTable(1, 1).Rows[0].Cells[0] : null;
        for (int depth = 1; depth < tableDepth; depth++) cell = cell!.AddTable(1, 1).Rows[0].Cells[0];
        WordParagraph alpha = cell == null ? story.AddParagraph("ALPHA") : cell.AddParagraph("ALPHA", removeExistingParagraphs: true);
        HideJoinMark(alpha, true);
        alpha.Edit(p => p.ParagraphProperties!.Append(new W.Shading { Fill = "eeeeee", Val = W.ShadingPatternValues.Clear }));
        if (cell == null) story.AddParagraph("BETA");
        else cell.AddParagraph("BETA");
        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        });
        Assert.Contains(result.Report.Warnings, warning => warning.Code == "native-hidden-paragraph-join-unsupported" &&
            warning.Source == (tableDepth > 0 ? "table cell" : "header/footer"));
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.Value.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.NotEqual(letters.First(letter => letter.Value == "A").StartBaseLine.Y,
            letters.First(letter => letter.Value == "B").StartBaseLine.Y);
        Assert.Contains(result.Report.Warnings, warning => warning.Code == "native-hidden-paragraph-join-unsupported");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_HiddenHeaderFooterTableCellMarkJoinsWithinCell(bool footer) {
        using WordDocument source = CreateJoinedParagraphDocument();
        source.AddParagraph("BODY"); _ = source.PageSetup.Header;
        WordHeaderFooter story = footer ? source.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) : source.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
        WordTable table = story.AddTable(1, 1);
        WordParagraph alpha = table.Rows[0].Cells[0].AddParagraph("ALPHA ", removeExistingParagraphs: true); HideJoinMark(alpha, true);
        table.Rows[0].Cells[0].AddParagraph("BETA");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        using var pdf = OpenJoinedParagraphPdf(document);
        var words = pdf.GetPage(1).GetWords().ToArray();
        Assert.Equal(Assert.Single(words, word => word.Text == "ALPHA").BoundingBox.Bottom,
            Assert.Single(words, word => word.Text == "BETA").BoundingBox.Bottom, 3);
    }

    private static string GetHeaderJoinStoryXml(WordDocument document, bool footer) => footer
        ? WordPartXml.Footers(document).First().OuterXml
        : WordPartXml.Headers(document).First().OuterXml;

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(true, false)]
    public void SaveAsPdf_HeaderFooterJoinComparesEffectiveDocumentDefaultSize(bool footer, bool sameSize) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordPartXml.EditStyles(document, styles => {
            styles.DocDefaults = new W.DocDefaults(new W.RunPropertiesDefault(new W.RunPropertiesBaseStyle(
                new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial", EastAsia = "Arial", ComplexScript = "Arial" },
                new W.FontSize { Val = "24" }, new W.FontSizeComplexScript { Val = "24" })));
            W.Style normal = styles.Elements<W.Style>().Single(style => style.StyleId?.Value == "Normal");
            normal.StyleRunProperties!.RemoveAllChildren<W.FontSize>();
            normal.StyleRunProperties.RemoveAllChildren<W.FontSizeComplexScript>();
        });
        document.AddParagraph("BODY"); _ = document.PageSetup.Header;
        WordHeaderFooter story = footer ? document.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) : document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
        WordParagraph alpha = story.AddParagraph("ALPHA"); HideJoinMark(alpha, true);
        story.AddParagraph("BETA").FontSize = global::OfficeIMO.OfficeLength.Points(sameSize ? 12 : 14);
        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        });
        using var pdf = PdfPigDocument.Open(result.Value.ToBytes());
        var letters = pdf.GetPage(1).Letters;
        var alphaStart = letters.First(letter => letter.Value == "A");
        var betaStart = letters.First(letter => letter.Value == "B");
        Assert.Equal(alphaStart.StartBaseLine.Y, betaStart.StartBaseLine.Y, 3);
        Assert.Equal(12D, alphaStart.FontSize, 3);
        Assert.Equal(sameSize ? 12D : 14D, betaStart.FontSize, 3);
        Assert.Contains("ALPHABETA", pdf.GetPage(1).Text);
        Assert.DoesNotContain(result.Report.Warnings, warning => warning.Code == "native-hidden-paragraph-join-unsupported");
    }
}
