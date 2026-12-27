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
    private const string Western = "OfficeIMO Western";

    // Every test font but the western one draws every character, so only the slot decides which one is used.
    [Theory]
    [InlineData("a\u2019\u6F22b", null, "LHEL")]
    [InlineData("a\u2019\u6F22b", "eastAsia", "LEEL")]
    [InlineData("\u00A9\u304B\uFF0C", null, "HEE")]
    // Word follows the hint for Cyrillic whatever the language is, and for nothing when the East Asian font is Times New Roman.
    [InlineData("a\u0414\u6F22", "eastAsia", "LEE")]
    [InlineData("a\u0414\u2019b", "eastAsia", "LHHL", "Times New Roman")]
    // A font without East Asian letters gives way to Word's substitute, which is not available here.
    [InlineData("a\u2019b", "eastAsia", "LLL", Western)]
    // Word goes by the code pages the font declares: a subset without any East Asian letter keeps the hint, and a font that
    // has such letters but declares only a Western code page does not.
    [InlineData("a\u2019b", "eastAsia", "LEL", "OfficeIMO Asian Subset")]
    [InlineData("a\u2019b", "eastAsia", "LLL", "OfficeIMO Asian Undeclared")]
    public void EachCharacterTakesTheFontOfItsScript(string text, string? hint, string expected, string eastAsianFont = EastAsian) {
        using WordDocument document = WordDocument.Create();
        AddRun(document, text, new W.RunFonts {
            Ascii = Latin, HighAnsi = HighAnsi, EastAsia = eastAsianFont,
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

    // Word reads neither the font name beside a theme font nor an inherited one, and draws with its substitute.
    [Fact]
    public void HintedCharacterOfAnEmptyThemeFontTakesNoOtherEastAsianFont() {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditTheme(document, theme => {
            var fonts = theme.ThemeElements!.FontScheme!.MinorFont!;
            fonts.EastAsianFont!.Typeface = string.Empty;
            fonts.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.SupplementalFont>();
        });
        AddRun(document, "a\u2019b", new W.RunFonts {
            Ascii = Latin, HighAnsi = HighAnsi, EastAsia = EastAsian, EastAsiaTheme = W.ThemeFontValues.MinorHighAnsi, Hint = W.FontTypeHintValues.EastAsia
        });
        Assert.Equal("LLL", DrawnFonts(document));
    }

    [Fact]
    public void RunOfOneHintedCharacterKeepsItsFontBesideTimesNewRoman() {
        using WordDocument document = WordDocument.Create();
        AddRun(document, "\u2019", new W.RunFonts {
            Ascii = Latin, HighAnsi = Latin, EastAsia = "Times New Roman", Hint = W.FontTypeHintValues.EastAsia
        });
        Assert.Equal("L", DrawnFonts(document));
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

    // The run's complex-script font has the letters, but only a run marked right-to-left or complex script uses it.
    [Theory]
    [InlineData(11, 5, "Arial")]
    [InlineData(11, 9, "Courier New")]
    [InlineData(4, 5, "Times New Roman")]
    [InlineData(11, 5, "Arial", true)]
    public void ArabicLettersTheRunFontLacksTakeTheFontOfItsClass(byte serifStyle, byte proportion, string expected, bool standardSlot = false) {
        const string text = "\u0627\u0644 \u0627\u0644";
        using WordDocument document = WordDocument.Create();
        AddRun(document, text, new W.RunFonts { Ascii = Latin, HighAnsi = Latin, ComplexScript = HighAnsi });
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Latin, ManagedTextShapingTestAssets.WithPanose(
            ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -200, 0, 200, ' ', 'a'), 2, serifStyle, 5, proportion)));
        byte[] letters = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', '\u0627', '\u0644');
        // A caller can also embed the font as one of the standard fonts instead of as a family.
        if (standardSlot) options.EmbedStandardFont(PdfStandardFont.Helvetica, letters, expected);
        foreach (string family in new[] { HighAnsi, "Arial", "Courier New", "Times New Roman" })
            if (!standardSlot || family != expected) options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, letters));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.All("\u0627\u0644", character => Assert.Equal(2, pdf.GetPage(1).Letters.Count(letter => letter.Value == character.ToString())));
        Assert.All(pdf.GetPage(1).Letters, letter =>
            Assert.Contains((letter.Value == " " ? Latin : expected).Replace(" ", string.Empty), letter.FontName!.Replace(" ", string.Empty), StringComparison.Ordinal));
    }

    // The faces of a family can cover different characters.
    [Theory]
    [InlineData(true, Latin)]
    [InlineData(false, "Arial")]
    public void ArabicLettersStayInTheFaceOfTheRunThatHasThem(bool bold, string expected) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("\u0627\u0644").EditRun(run => run.RunProperties = new W.RunProperties(
            new W.RunFonts { Ascii = Latin, HighAnsi = Latin }, new W.Bold { Val = bold }));
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        byte[] letters = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', '\u0627', '\u0644');
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Latin, ManagedTextShapingTestAssets.WithPanose(
            ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -200, 0, 200, ' ', 'a'), 2, 11, 5, 5), letters));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arial", letters));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var drawn = pdf.GetPage(1).Letters.Where(letter => letter.Value.Trim().Length > 0).ToArray();
        Assert.Equal(2, drawn.Length);
        Assert.All(drawn, letter => Assert.Contains(expected.Replace(" ", string.Empty), letter.FontName!.Replace(" ", string.Empty), StringComparison.Ordinal));
    }

    // An embedded subset can hold some Arabic and Hebrew letters and lack others.
    [Fact]
    public void ArabicLetterASubsetFontLacksTakesTheSubstitute() {
        using WordDocument document = WordDocument.Create();
        AddRun(document, "\u0628 \u0627", new W.RunFonts { Ascii = Latin, HighAnsi = Latin });
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Latin, ManagedTextShapingTestAssets.WithPanose(
            ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -200, 0, 200, ' ', '\u0628', '\u05D0'), 2, 11, 5, 5)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arial", ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', '\u0627', '\u0628')));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string FontOf(string letter) => Assert.Single(pdf.GetPage(1).Letters, item => item.Value == letter).FontName!;
        Assert.Contains(Latin.Replace(" ", string.Empty), FontOf("\u0628").Replace(" ", string.Empty), StringComparison.Ordinal);
        Assert.Contains("Arial", FontOf("\u0627"), StringComparison.Ordinal);
    }

    private static void AddRun(WordDocument document, string text, W.RunFonts fonts) =>
        document.AddParagraph(text).EditRun(run => run.RunProperties = new W.RunProperties(fonts));

    private static string DrawnFonts(WordDocument document) {
        int[] scalars = { 'a', 'b', 0xA9, 0x0414, 0x2019, 0x304B, 0x6F22, 0xFF0C };
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        foreach (string family in new[] { Latin, HighAnsi, EastAsian, "Times New Roman" })
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(scalars)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Western, ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('a', 'b', 0x2019)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("OfficeIMO Asian Subset",
            ManagedTextShapingTestAssets.CreateFontWithCodePages(0x00020000, 800, -200, 0, 200, 'a', 'b', 0x2019)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("OfficeIMO Asian Undeclared",
            ManagedTextShapingTestAssets.CreateFontWithCodePages(0x00000001, 800, -200, 0, 200, 'a', 'b', 0x2019, 0x304B, 0x4E00)));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return string.Concat(pdf.GetPage(1).Letters.Select(letter =>
            letter.FontName!.Contains("Latin", StringComparison.Ordinal) ? 'L' :
            letter.FontName.Contains("High", StringComparison.Ordinal) ? 'H' :
            letter.FontName.Contains("Asian", StringComparison.Ordinal) ? 'E' : '?'));
    }
}
