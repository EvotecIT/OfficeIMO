using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_MissingParagraphDefaultsUseWord2007LineAndAfterSpacing() {
        double missing = MeasureParagraphDefaultsAdvance(null, "12");
        double declared = MeasureParagraphDefaultsAdvance(new W.ParagraphPropertiesDefault(new W.ParagraphPropertiesBaseStyle(
            new W.SpacingBetweenLines { After = "160", Line = "276", LineRule = W.LineSpacingRuleValues.Auto })), "12");
        double empty = MeasureParagraphDefaultsAdvance(new W.ParagraphPropertiesDefault(), "12");

        Assert.Equal(declared, missing, 2);
        Assert.True(missing - empty > 8D, $"Missing defaults advanced {missing}, empty defaults {empty}.");
        // A later layout mode keeps single spacing with no gap.
        Assert.Equal(empty, MeasureParagraphDefaultsAdvance(null, "14"), 2);
    }

    [Fact]
    public void SaveAsPdf_AutomaticSpacingSeparatesListFromSurroundingsOnly() {
        using var document = WordDocument.Create();
        WordList list = document.AddList(WordListStyle.Bulleted);
        WordParagraph first = list.AddItem("First");
        WordParagraph second = list.AddItem("Second");
        WordParagraph after = document.AddParagraph("After");
        foreach (WordParagraph paragraph in new[] { first, second, after }) SetAutomaticSpacingLine(paragraph);

        using var pdf = OpenParagraphDefaultsPdf(document);
        double itemAdvance = ParagraphDefaultsBaseline(pdf, "First") - ParagraphDefaultsBaseline(pdf, "Second");
        double exitAdvance = ParagraphDefaultsBaseline(pdf, "Second") - ParagraphDefaultsBaseline(pdf, "After");
        Assert.Equal(18D, itemAdvance, 2);
        Assert.True(exitAdvance > 18D + 10D, $"The paragraph after the list advanced {exitAdvance}.");
    }

    [Theory]
    [InlineData("eastAsia", false)]
    [InlineData("cs", false)]
    [InlineData("ascii", true)]
    public void SaveAsPdf_LatinTextUsesOnlyLatinFontSlots(string slot, bool courier) {
        using var document = WordDocument.Create();
        WordParagraph run = document.AddParagraph("Latin");
        run.Edit(p => {
            W.Run xml = p.GetFirstChild<W.Run>()!;
            (xml.RunProperties ??= new W.RunProperties()).RunFonts = slot switch {
                "eastAsia" => new W.RunFonts { EastAsia = "Courier New" },
                "cs" => new W.RunFonts { ComplexScript = "Courier New" },
                _ => new W.RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }
            };
        });

        using var pdf = OpenParagraphDefaultsPdf(document);
        string font = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "Latin").Letters[0].FontName;
        Assert.Equal(courier, font.Contains("Courier", StringComparison.OrdinalIgnoreCase));
    }

    [Theory]
    [InlineData("Courier New, monospace", true)]
    [InlineData("\"Courier New\", monospace", false)]
    public void SaveAsPdf_QuotedFontListIsAnUnmatchedFontName(string name, bool courier) {
        using var document = WordDocument.Create();
        WordParagraph run = document.AddParagraph("Listed");
        run.Edit(p => (p.GetFirstChild<W.Run>()!.RunProperties ??= new W.RunProperties()).RunFonts =
            new W.RunFonts { Ascii = name, HighAnsi = name });

        using var pdf = OpenParagraphDefaultsPdf(document);
        string font = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "Listed").Letters[0].FontName;
        Assert.Equal(courier, font.Contains("Courier", StringComparison.OrdinalIgnoreCase));
    }

    private static double MeasureParagraphDefaultsAdvance(W.ParagraphPropertiesDefault? paragraphDefaults, string compatibilityMode) {
        using var document = WordDocument.Create();
        WordPartXml.EditSettings(document, settings => {
            W.Compatibility compatibility = settings.GetFirstChild<W.Compatibility>() ?? settings.AppendChild(new W.Compatibility());
            foreach (W.CompatibilitySetting setting in compatibility.Elements<W.CompatibilitySetting>()
                .Where(setting => setting.Name?.Value == W.CompatSettingNameValues.CompatibilityMode).ToList()) setting.Remove();
            compatibility.AppendChild(new W.CompatibilitySetting {
                Name = W.CompatSettingNameValues.CompatibilityMode,
                Uri = "http://schemas.microsoft.com/office/word", Val = compatibilityMode
            });
        });
        document.AddParagraph("Upper");
        document.AddParagraph("Lower");
        WordPartXml.EditStyles(document, styles => {
            W.DocDefaults defaults = styles.DocDefaults ??= new W.DocDefaults();
            defaults.ParagraphPropertiesDefault = paragraphDefaults;
            // Keep the default paragraph style from supplying its own spacing.
            foreach (W.Style style in styles.Elements<W.Style>()) style.StyleParagraphProperties?.SpacingBetweenLines?.Remove();
        });
        using var pdf = OpenParagraphDefaultsPdf(document);
        return ParagraphDefaultsBaseline(pdf, "Upper") - ParagraphDefaultsBaseline(pdf, "Lower");
    }

    private static void SetAutomaticSpacingLine(WordParagraph paragraph) => paragraph.Edit(p =>
        (p.ParagraphProperties ??= new W.ParagraphProperties()).SpacingBetweenLines = new W.SpacingBetweenLines {
            Before = "100", BeforeAutoSpacing = true, After = "100", AfterAutoSpacing = true,
            Line = "360", LineRule = W.LineSpacingRuleValues.Exact
        });

    private static PdfPigDocument OpenParagraphDefaultsPdf(WordDocument document) =>
        PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new PdfCore.PdfPageSize(OfficeLength.Points(400), OfficeLength.Points(500)),
            Margins = PdfCore.PdfPageMargins.Uniform(OfficeLength.Points(40))
        }).ToBytes());

    private static double ParagraphDefaultsBaseline(PdfPigDocument pdf, string text) {
        Assert.Single(pdf.GetPages());
        return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;
    }
}
