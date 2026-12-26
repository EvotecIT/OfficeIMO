using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.TestAssets;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("12")]
    [InlineData("14")]
    [InlineData("15")]
    public void SaveAsPdf_MissingParagraphDefaultsUseWordsOwnLineAndAfterSpacing(string mode) {
        double missing = MeasureParagraphDefaultsAdvance(null, mode);
        double declared = MeasureParagraphDefaultsAdvance(new W.ParagraphPropertiesDefault(new W.ParagraphPropertiesBaseStyle(
            new W.SpacingBetweenLines { After = "160", Line = "278", LineRule = W.LineSpacingRuleValues.Auto })), mode);
        double empty = MeasureParagraphDefaultsAdvance(new W.ParagraphPropertiesDefault(), mode);

        Assert.Equal(declared, missing, 2);
        Assert.True(missing - empty > 8D, $"Missing defaults advanced {missing}, empty defaults {empty}.");
    }

    // The lines are 18 points high, with 8 points after the first and 5 points or automatic spacing before the second.
    // Without HTML paragraph spacing Word adds the two and takes the stated 5 points for the automatic ones.
    [Theory]
    [InlineData(false, false, 26D)]
    [InlineData(false, true, 32D)]
    [InlineData(true, false, 31D)]
    [InlineData(true, true, 31D)]
    public void SaveAsPdf_ParagraphSpacingAddsUpWithoutHtmlSpacing(bool withoutHtml, bool automatic, double advance) {
        using var document = WordDocument.Create();
        if (withoutHtml) WordPartXml.EditSettings(document, settings =>
            (settings.GetFirstChild<W.Compatibility>() ?? settings.AppendChild(new W.Compatibility())).PrependChild(new W.DoNotUseHTMLParagraphAutoSpacing()));
        void Add(string text, W.SpacingBetweenLines spacing) => document.AddParagraph(text).Edit(p => {
            spacing.Line = "360";
            spacing.LineRule = W.LineSpacingRuleValues.Exact;
            (p.ParagraphProperties ??= new W.ParagraphProperties()).SpacingBetweenLines = spacing;
        });
        Add("First", new W.SpacingBetweenLines { Before = "0", After = "160" });
        Add("Second", new W.SpacingBetweenLines { Before = "100", BeforeAutoSpacing = automatic, After = "0" });

        using var pdf = OpenParagraphDefaultsPdf(document);
        Assert.Equal(advance, ParagraphDefaultsBaseline(pdf, "First") - ParagraphDefaultsBaseline(pdf, "Second"), 2);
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
    public void SaveAsPdf_LatinTextUsesOnlyLatinFontSlots(string slot, bool marker) {
        using var document = WordDocument.Create();
        WordParagraph run = document.AddParagraph("Latin");
        run.Edit(p => {
            W.Run xml = p.GetFirstChild<W.Run>()!;
            (xml.RunProperties ??= new W.RunProperties()).RunFonts = slot switch {
                "eastAsia" => new W.RunFonts { EastAsia = MarkerFontFamily },
                "cs" => new W.RunFonts { ComplexScript = MarkerFontFamily },
                _ => new W.RunFonts { Ascii = MarkerFontFamily, HighAnsi = MarkerFontFamily }
            };
        });

        Assert.Equal(marker, UsesMarkerFont(document, "Latin"));
    }

    [Fact]
    public void SaveAsPdf_InheritedComplexScriptRunUsesItsComplexScriptFont() {
        using var document = WordDocument.Create();
        WordParagraph run = document.AddParagraph("Inherited");
        run.Edit(p => (p.GetFirstChild<W.Run>()!.RunProperties ??= new W.RunProperties()).RunFonts =
            new W.RunFonts { ComplexScript = MarkerFontFamily });
        WordPartXml.EditStyles(document, styles => {
            W.RunPropertiesBaseStyle defaults = (styles.DocDefaults ??= new W.DocDefaults())
                .RunPropertiesDefault?.RunPropertiesBaseStyle ?? throw new InvalidOperationException("No run defaults.");
            defaults.AppendChild(new W.ComplexScript());
        });

        Assert.True(UsesMarkerFont(document, "Inherited"));
    }

    [Theory]
    [InlineData(MarkerFontFamily + ", monospace", true)]
    [InlineData("\"" + MarkerFontFamily + "\", monospace", false)]
    public void SaveAsPdf_QuotedFontListIsAnUnmatchedFontName(string name, bool marker) {
        using var document = WordDocument.Create();
        WordParagraph run = document.AddParagraph("Listed");
        run.Edit(p => (p.GetFirstChild<W.Run>()!.RunProperties ??= new W.RunProperties()).RunFonts =
            new W.RunFonts { Ascii = name, HighAnsi = name });

        Assert.Equal(marker, UsesMarkerFont(document, "Listed"));
    }

    private const string MarkerFontFamily = ManagedTextShapingTestAssets.FamilyName;

    private static bool UsesMarkerFont(WordDocument document, string text) {
        var options = new PdfCore.PdfCreateOptions();
        options.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily(MarkerFontFamily,
            ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, Enumerable.Range(32, 95).ToArray())));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PdfOptions = options
        }).ToBytes());
        string font = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].FontName;
        return font.Replace(" ", string.Empty).Contains("Shaping", StringComparison.OrdinalIgnoreCase);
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
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeLength.Points(400), OfficeLength.Points(500)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeLength.Points(40))
        }).ToBytes());

    private static double ParagraphDefaultsBaseline(PdfPigDocument pdf, string text) {
        Assert.Single(pdf.GetPages());
        return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;
    }
}
