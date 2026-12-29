using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

// Heights and places of lines and paragraphs.
public sealed partial class WordPdfWordLayoutTests {
    private const double PageHeight = 841.9D;
    private const double Margin = 36D;
    private const string Exact20 = "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/>";

    private static string Line(string properties, string? text, string? content = null) =>
        $"<w:p><w:pPr>{properties}</w:pPr>" + (content == null ? null : $"<w:r>{content}</w:r>") + (text == null ? null : $"<w:r><w:t>{text}</w:t></w:r>") + "</w:p>";

    private static PdfPigDocument Export(WordDocument document, PdfCreateOptions? pdf = null, WordPdfMarkupView markup = WordPdfMarkupView.AllMarkup) => PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
        IncludePageNumbers = false, PdfOptions = pdf ?? new PdfCreateOptions(), Markup = markup
    }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

    // Word takes the default paragraph style when the named one is missing or styles characters.
    [Theory]
    [InlineData("Missing")]
    [InlineData("HiddenText")]
    public void SaveAsPdf_ParagraphNamingNoParagraphStyleTakesTheDefaultStyle(string style) {
        using WordDocument document = Load(Line($"<w:pStyle w:val=\"{style}\"/>", "FIRST") + Line(string.Empty, "SECOND") + Line(string.Empty, "THIRD"), styles: HiddenStyles);
        WordPartXml.EditStyles(document, styles => {
            W.Style normal = styles.Elements<W.Style>().Single(candidate => candidate.StyleId?.Value == "Normal");
            normal.StyleParagraphProperties = new W.StyleParagraphProperties(new W.SpacingBetweenLines { After = "800", Line = "400", LineRule = W.LineSpacingRuleValues.Exact });
        });
        using PdfPigDocument pdf = Export(document);
        Assert.Equal(60D, Baseline(pdf, "FIRST") - Baseline(pdf, "SECOND"), 2);
        Assert.Equal(60D, Baseline(pdf, "SECOND") - Baseline(pdf, "THIRD"), 2);
    }

    [Fact]
    public void SaveAsPdf_ZeroLineUnitsLeaveTheSpacingInPoints() {
        const string spaced = "<w:spacing w:before=\"600\" w:beforeLines=\"0\" w:after=\"200\" w:afterLines=\"0\" w:line=\"400\" w:lineRule=\"exact\"/>";
        using PdfPigDocument pdf = Render(Line(Exact20, "FIRST") + Line(spaced, "SECOND") + Line(Exact20, "THIRD"));
        Assert.Equal(50D, Baseline(pdf, "FIRST") - Baseline(pdf, "SECOND"), 2);
        Assert.Equal(30D, Baseline(pdf, "SECOND") - Baseline(pdf, "THIRD"), 2);
    }

    [Fact]
    public void SaveAsPdf_ZeroMinimumLineHeightLeavesTheLineGridOut() {
        const string rest = "<w:spacing w:before=\"0\" w:after=\"0\" ";
        using WordDocument document = Load(Line(rest + "w:line=\"0\" w:lineRule=\"atLeast\"/>", "FIRST") + Line(rest + "w:line=\"0\" w:lineRule=\"atLeast\"/>", "SECOND") +
            Line("<w:snapToGrid w:val=\"0\"/>" + rest + "w:line=\"240\" w:lineRule=\"auto\"/>", "THIRD") + Line(Exact20, "FOURTH"));
        WordPartXml.EditSectionProperties(document.Sections[0], properties => properties.Append(new W.DocGrid { Type = W.DocGridValues.Lines, LinePitch = 720 }));
        using PdfPigDocument pdf = Export(document);
        double step = Baseline(pdf, "FIRST") - Baseline(pdf, "SECOND");
        Assert.InRange(step, 10D, 20D);
        Assert.Equal(step, Baseline(pdf, "SECOND") - Baseline(pdf, "THIRD"), 2);
    }

    // The picture is 100 by 60 points at the paragraph's top left corner; the lines are 20 points high.
    [Theory]
    [InlineData("all", 60D)]
    [InlineData("left", 60D)]
    [InlineData("right", 20D)]
    [InlineData("none", 20D)]
    public void SaveAsPdf_ClearingLineBreakGoesBelowThePicture(string clear, double expected) {
        string picture = AnchoredPicture(100D, 60D, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0);
        string lineBreak = $"<w:br w:type=\"textWrapping\" w:clear=\"{clear}\"/>";
        using PdfPigDocument pdf = Render(Line(Exact20, "AFTER", picture + "<w:t>BESIDE</w:t>" + lineBreak));
        Assert.Equal(PageHeight - Margin - 16D, Baseline(pdf, "BESIDE"), 2);
        Assert.Equal(expected, Baseline(pdf, "BESIDE") - Baseline(pdf, "AFTER"), 2);

        // Without text the break's line stands beside the picture and the paragraph mark's line below it.
        using PdfPigDocument alone = Render(Line(Exact20, null, picture + lineBreak) + Line(Exact20, "NEXT"));
        Assert.Equal(PageHeight - Margin - expected - 20D - 16D, Baseline(alone, "NEXT"), 2);
    }

    // An empty paragraph's line moves to the next page whole, but extra line spacing below it can run past the page's end.
    [Theory]
    [InlineData("w:line=\"400\" w:lineRule=\"exact\"", 20D)]
    [InlineData("w:line=\"480\" w:lineRule=\"auto\"", 0D)]
    public void SaveAsPdf_EmptyLineIsNotSplitBetweenPages(string spacing, double expected) {
        // The first paragraph leaves 18 points of the 769.9 points between the margins.
        string body = Line("<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"15038\" w:lineRule=\"exact\"/>", "FIRST") +
            Line($"<w:spacing w:before=\"0\" w:after=\"0\" {spacing}/>", null) + Line(Exact20, "NEXT");
        using PdfPigDocument pdf = Render(body);
        Assert.Equal(2, pdf.NumberOfPages);
        double baseline = Assert.Single(pdf.GetPage(2).GetWords()).Letters[0].StartBaseLine.Y;
        Assert.Equal(PageHeight - Margin - expected - 16D, baseline, 2);
    }

    // Word's single line of an East Asian font is 1.3 times its ascent and descent, with the extra split above and
    // below. That replaces the external leading the font asks for. Each half is a whole number of the font's thousandths:
    // 150 for an ascent and descent of 1003, not 150.45.
    [Theory]
    [InlineData(800, 20D, 26D)]
    [InlineData(803, 20.06D, 26.06D)]
    public void SaveAsPdf_EastAsianFontHasATallerSingleLine(short ascender, double latinStep, double eastAsianStep) {
        (double First, double Step) Measure(bool eastAsian) {
            int[] letters = Enumerable.Range(32, 95).ToArray();
            var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arial", eastAsian
                ? ManagedTextShapingTestAssets.CreateEastAsianFontWithLineBoxMetrics(ascender, -200, 150, 200, letters)
                : ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(ascender, -200, 0, 200, letters)));
            string body = string.Concat(new[] { "FIRST", "SECOND" }.Select(text =>
                "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>" +
                $"<w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"40\"/></w:rPr><w:t>{text}</w:t></w:r></w:p>"));
            using WordDocument document = Load(body);
            using PdfPigDocument pdf = Export(document, options);
            return (Baseline(pdf, "FIRST"), Baseline(pdf, "FIRST") - Baseline(pdf, "SECOND"));
        }
        var latin = Measure(false);
        var eastAsian = Measure(true);
        Assert.Equal(latinStep, latin.Step, 2);
        Assert.Equal(eastAsianStep, eastAsian.Step, 2);
        Assert.Equal(3D, latin.First - eastAsian.First, 2);
    }

    // Of the code pages for Korean, Word gives only the common one the taller line, not the Johab set of bit 21.
    [Theory]
    [InlineData(0x00080000, 26D)]
    [InlineData(0x00200000, 20D)]
    public void SaveAsPdf_OnlyAFontWithACommonEastAsianCodePageHasATallerSingleLine(int codePages, double expected) {
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arial",
            ManagedTextShapingTestAssets.CreateFontWithCodePages(codePages, 800, -200, 0, 200, Enumerable.Range(32, 95).ToArray())));
        using WordDocument document = Load(string.Concat(new[] { "FIRST", "SECOND" }.Select(text =>
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>" +
            $"<w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"40\"/></w:rPr><w:t>{text}</w:t></w:r></w:p>")));
        using PdfPigDocument pdf = Export(document, options);
        Assert.Equal(expected, Baseline(pdf, "FIRST") - Baseline(pdf, "SECOND"), 2);
    }
}
