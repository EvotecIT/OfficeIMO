using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfScriptFontSelectionTests {
    private const string Latin = "OfficeIMO Latin";
    private const string HighAnsi = "OfficeIMO High";
    private const string EastAsian = "OfficeIMO Asian";

    // Every test font draws every character, so only the slot decides which one is used.
    [Theory]
    [InlineData("a\u2019\u6F22b", null, "LHEL")]
    [InlineData("a\u2019\u6F22b", "eastAsia", "LEEL")]
    [InlineData("\u00A9\u304B\uFF0C", null, "HEE")]
    public void EachCharacterTakesTheFontOfItsScript(string text, string? hint, string expected) {
        using WordDocument document = WordDocument.Create();
        AddRun(document, text, new W.RunFonts {
            Ascii = Latin, HighAnsi = HighAnsi, EastAsia = EastAsian,
            Hint = hint == null ? null : W.FontTypeHintValues.EastAsia
        });
        Assert.Equal(expected, DrawnFonts(document));
    }

    [Theory]
    [InlineData("ja-JP", "LE")]
    [InlineData("zh-TW", "LL")]
    public void EmptyThemeEastAsianFontTakesTheFaceOfTheThemeLanguage(string language, string expected) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditTheme(document, theme => {
            var fonts = theme.ThemeElements!.FontScheme!.MinorFont!;
            fonts.EastAsianFont!.Typeface = string.Empty;
            fonts.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.SupplementalFont>();
            fonts.Append(new DocumentFormat.OpenXml.Drawing.SupplementalFont { Script = "Jpan", Typeface = EastAsian });
        });
        WordPartXml.EditSettings(document, settings => {
            settings.RemoveAllChildren<W.ThemeFontLanguages>();
            settings.AddChild(new W.ThemeFontLanguages { EastAsia = language });
        });
        AddRun(document, "a\u6F22", new W.RunFonts {
            Ascii = Latin, HighAnsi = Latin, EastAsiaTheme = W.ThemeFontValues.MinorEastAsia
        });
        Assert.Equal(expected, DrawnFonts(document));
    }

    [Theory]
    [InlineData("he-IL", "E")]
    [InlineData(null, "H")]
    public void LatinTextOnTheThemeComplexScriptFontTakesTheFaceOfTheThemeLanguage(string? language, string expected) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditTheme(document, theme => {
            var fonts = theme.ThemeElements!.FontScheme!.MajorFont!;
            fonts.ComplexScriptFont!.Typeface = string.Empty;
            fonts.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.SupplementalFont>();
            fonts.Append(new DocumentFormat.OpenXml.Drawing.SupplementalFont { Script = "Hebr", Typeface = EastAsian },
                new DocumentFormat.OpenXml.Drawing.SupplementalFont { Script = "Arab", Typeface = HighAnsi });
        });
        WordPartXml.EditSettings(document, settings => {
            settings.RemoveAllChildren<W.ThemeFontLanguages>();
            if (language != null) settings.AddChild(new W.ThemeFontLanguages { Bidi = language });
        });
        AddRun(document, "a", new W.RunFonts { AsciiTheme = W.ThemeFontValues.MajorBidi, HighAnsiTheme = W.ThemeFontValues.MajorBidi });
        Assert.Equal(expected, DrawnFonts(document));
    }

    private static void AddRun(WordDocument document, string text, W.RunFonts fonts) =>
        document.AddParagraph(text).EditRun(run => run.RunProperties = new W.RunProperties(fonts));

    private static string DrawnFonts(WordDocument document) {
        int[] scalars = { 'a', 'b', 0xA9, 0x2019, 0x304B, 0x6F22, 0xFF0C };
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        foreach (string family in new[] { Latin, HighAnsi, EastAsian })
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(scalars)));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return string.Concat(pdf.GetPage(1).Letters.Select(letter =>
            letter.FontName!.Contains("Latin", StringComparison.Ordinal) ? 'L' :
            letter.FontName.Contains("High", StringComparison.Ordinal) ? 'H' :
            letter.FontName.Contains("Asian", StringComparison.Ordinal) ? 'E' : '?'));
    }
}
