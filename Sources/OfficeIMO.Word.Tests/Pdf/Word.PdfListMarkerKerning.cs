using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfListMarkerKerningTests {
    [Theory]
    [InlineData("body", 0U, 10D)]
    [InlineData("cell", 0U, 10D)]
    [InlineData("header", 0U, 10D)]
    [InlineData("footer", 0U, 10D)]
    [InlineData("body", 24U, 10D)]
    [InlineData("cell", 24U, 10D)]
    [InlineData("header", 24U, 10D)]
    [InlineData("footer", 24U, 10D)]
    public void NumberingLabelsRemainUnkernedDespiteLevelFormatting(string route, uint threshold, double advance) =>
        AssertMarkerAdvance(route, defaultThreshold: threshold == 0 ? 2U : 0U,
            markerThreshold: threshold, paragraphMarkThreshold: null, fullOverride: false, advance);

    [Fact]
    public void LargerInlineMarkerRemainsUnkernedDespiteInheritedThreshold() =>
        AssertMarkerAdvance("body", 24U, null, null, false, 10D);

    [Theory]
    [InlineData(0U, 10D)]
    [InlineData(2U, 10D)]
    public void ParagraphMarkKerningDoesNotKernTheNumberingLabel(uint threshold, double advance) =>
        AssertMarkerAdvance("body", threshold == 0 ? 2U : 0U, null, threshold, false, advance);

    [Theory]
    [InlineData(0U, 10D)]
    [InlineData(24U, 10D)]
    public void FullNumberingOverrideDoesNotKernTheNumberingLabel(uint threshold, double advance) =>
        AssertMarkerAdvance("body", threshold == 0 ? 2U : 0U, threshold, null, true, advance);

    [Fact]
    public void NativeListBlockKeepsItsNumberingLabelUnkernedWithoutAuthoredKerning() =>
        AssertMarkerAdvance("body", null, null, null, false, 10D, tabSuffix: true);

    private static void AssertMarkerAdvance(string route, uint? defaultThreshold, uint? markerThreshold,
        uint? paragraphMarkThreshold, bool fullOverride, double advance, bool tabSuffix = false) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => {
            styles.DocDefaults = new DocDefaults(new RunPropertiesDefault(new RunPropertiesBaseStyle(
                new RunFonts { Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName },
                new FontSize { Val = "20" })));
            if (defaultThreshold.HasValue)
                styles.DocDefaults.RunPropertiesDefault!.RunPropertiesBaseStyle!.Kern = new Kern { Val = defaultThreshold.Value };
        });
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentationLeft= global::OfficeIMO.OfficeLength.Points(72D);
        level.IndentationHanging= global::OfficeIMO.OfficeLength.Points(36D);
        level.LevelText = "AV";
        level.LevelJustification = WordListLevelAlignment.Right;
        level.LevelSuffix = tabSuffix ? WordListLevelSuffix.Tab : WordListLevelSuffix.Nothing;
        var markerProperties = new NumberingSymbolRunProperties(
            new RunFonts { Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName },
            new FontSize { Val = "40" });
        if (markerThreshold.HasValue) markerProperties.Kern = new Kern { Val = markerThreshold.Value };
        WordPartXml.EditNumbering(document, numbering => {
            NumberingInstance instance = numbering.Elements<NumberingInstance>().Single();
            Level openXmlLevel = numbering.Elements<AbstractNum>()
                .Single(item => item.AbstractNumberId?.Value == instance.AbstractNumId!.Val!.Value)
                .Elements<Level>().Single(item => item.LevelIndex?.Value == 0);
            openXmlLevel.NumberingSymbolRunProperties = markerProperties;
            if (fullOverride) {
                var replacement = (Level)openXmlLevel.CloneNode(true);
                openXmlLevel.NumberingSymbolRunProperties.Kern = new Kern { Val = markerThreshold == 0 ? 2U : 0U };
                instance.Append(new LevelOverride(replacement) { LevelIndex = 0 });
            }
        });
        WordParagraph paragraph = route switch {
            "cell" => document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0],
            "header" => document.PageSetup.Header.AddParagraph("B"),
            "footer" => document.PageSetup.Footer.AddParagraph("B"),
            _ => list.AddItem("B")
        };
        paragraph.Text = "B";
        paragraph.FontFamily = "Courier";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        paragraph.Edit(p => {
            p.ParagraphProperties ??= new ParagraphProperties();
            p.ParagraphProperties.NumberingProperties = new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId });
        });
        if (paragraphMarkThreshold.HasValue)
            paragraph.Edit(p => p.ParagraphProperties.ParagraphMarkRunProperties =
                new ParagraphMarkRunProperties(new Kern { Val = paragraphMarkThreshold.Value }));
        if (route is "header" or "footer") document.AddParagraph("B").FontFamily = "Courier";
        var options = new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10D) };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', 'V')));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var allLetters = pdf.GetPage(1).Letters;
        var letters = allLetters.Where(letter => letter.Value is "A" or "V").ToArray();
        Assert.Equal("AV", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Equal(advance, letters[1].StartBaseLine.X - letters[0].StartBaseLine.X, 3);
        var body = Assert.Single(allLetters, letter => letter.Value == "B" &&
            Math.Abs(letter.StartBaseLine.Y - letters[0].StartBaseLine.Y) < 0.01D);
        Assert.Equal(tabSuffix ? 36D : 0D, body.StartBaseLine.X - letters[1].EndBaseLine.X, 3);
    }
}
