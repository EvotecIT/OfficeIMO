using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfMissingFontSelectionTests {
    private const string Missing = "OfficeIMO Not Installed";

    // Word draws a missing font by the family its font table keeps, one of a single alphabet by its classification, and an undescribed one with Cambria.
    [Theory]
    [InlineData("020B0503030403020204", "swiss", "Calibri")]
    [InlineData("020F0502020204030203", "swiss", "Calibri")]
    [InlineData("02020505000000020003", "roman", "Cambria")]
    [InlineData("02020603050405020304", "roman", "Times New Roman", "CC")]
    [InlineData("020B0504020202020204", "swiss", "Calibri", "4D")]
    [InlineData("00000000000000000000", "auto", "Calibri")]
    [InlineData("00000700000000000000", "auto", "Arial", "B2")]
    [InlineData(null, null, "Cambria")]
    // Some programs repeat the name as its own alternate, which names no other font.
    [InlineData("020B0503030403020204", "swiss", "Calibri", "00", Missing)]
    [InlineData("00000000000000000000", "swiss", "Calibri", "00", Missing)]
    // Word knows some fonts by their names, whatever the font table says.
    [InlineData("020B0503030403020204", "swiss", "Segoe UI", "00", null, "Myriad Pro")]
    [InlineData(null, null, "Arial", "00", null, "Helvetica Neue")]
    [InlineData("00000000000000000000", "auto", "Book Antiqua", "4D", null, "Palatino")]
    // Others it knows by the beginning of the name, and the PostScript name of a face stands for its family.
    [InlineData("020B0503030403020204", "swiss", "Arial", "00", null, "Helvetica Neue Medium")]
    [InlineData(null, null, "Times New Roman", "00", null, "Times Ten")]
    [InlineData(null, null, "Arial", "00", null, "Arial-BoldMT")]
    [InlineData(null, null, "Times New Roman", "00", null, "TimesNewRomanPS-BoldMT")]
    [InlineData(null, null, "Cambria", "00", null, "Times New Roman Negreta")]
    // Each name of a list can be such a name, and is also a name as it stands.
    [InlineData(null, null, "Arial", "00", null, "Missing,Arial-BoldMT")]
    [InlineData(null, null, "Marker-Bold", "00", null, "Missing,Marker-Bold")]
    public void MissingFontTakesTheAvailableFaceItsDescriptionMatches(string? panose, string? family, string expected, string charset = "00", string? alternate = null, string name = Missing) {
        using WordDocument document = WordDocument.Create();
        if (panose != null) WordPartXml.EditFonts(document, fonts => fonts.Append(new W.Font(
            new W.Panose1Number { Val = panose }, new W.FontCharSet { Val = charset },
            new W.FontFamily { Val = family switch { "swiss" => W.FontFamilyValues.Swiss, "roman" => W.FontFamilyValues.Roman, _ => W.FontFamilyValues.Auto } }) {
            Name = name, AltName = alternate == null ? null : new W.AltName { Val = alternate }
        }));
        document.AddParagraph("Sample").EditRun(run => run.RunProperties =
            new W.RunProperties(new W.RunFonts { Ascii = name, HighAnsi = name }));
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        foreach (string available in new[] { "Arial", "Book Antiqua", "Calibri", "Cambria", "Marker-Bold", "Segoe UI", "Times New Roman" })
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(available, ManagedTextShapingTestAssets.CreateFont('S', 'a', 'm', 'p', 'l', 'e')));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(6, letters.Count);
        Assert.All(letters, letter =>
            Assert.Contains(expected.Replace(" ", ""), letter.FontName!.Replace(" ", ""), StringComparison.Ordinal));
    }

    // The signature of a font for some scripts tells Word what draws its text, Latin letters included. One of several scripts is drawn like any other.
    // Hebrew and Arabic count by their code pages, which come before every other script, and not in a font of all the alphabets.
    [Theory]
    [InlineData("00000003", "00000100", "MV Boli")]
    [InlineData("00008007", "00000000", "Mangal")]
    [InlineData("00100003", "00000000", "Nirmala UI")]
    [InlineData("00008003", "00000100", "Calibri")]
    [InlineData("00000003", "00000000", "Calibri")]
    [InlineData("00002003", "00000008", "Arial", "auto", "00000041")]
    [InlineData("00002003", "00000008", "Sakkal Majalla", "roman", "00000041")]
    [InlineData("00000803", "00000000", "Times New Roman", "roman", "00000021")]
    [InlineData("00000803", "00000000", "Tahoma", "modern", "00000021")]
    [InlineData("00002003", "00000100", "Arial", "auto", "00000041")]
    [InlineData("00002003", "00000100", "MV Boli")]
    [InlineData("00002003", "00000000", "Calibri")]
    [InlineData("00002003", "00000000", "Calibri", "auto", "000001FF")]
    // So does the Arabic character set, without such a code page.
    [InlineData("00000003", "00000000", "Arial", "auto", "00000001", "B2")]
    [InlineData("00000003", "00000000", "Sakkal Majalla", "roman", "00000001", "B2")]
    [InlineData("00000003", "00000000", "Tahoma", "modern", "00000001", "B2")]
    public void MissingFontOfAScriptTakesTheFaceOfThatScript(string latin, string other, string expected, string family = "auto", string codePages = "00000001", string charset = "00") {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditFonts(document, fonts => fonts.Append(new W.Font(new W.Panose1Number { Val = "00000000000000000000" },
            new W.FontCharSet { Val = charset }, new W.FontFamily { Val = new W.FontFamilyValues(family) }, new W.Pitch { Val = W.FontPitchValues.Variable },
            new W.FontSignature { UnicodeSignature0 = latin, UnicodeSignature1 = "00000000", UnicodeSignature2 = other, UnicodeSignature3 = "00000000",
                CodePageSignature0 = codePages, CodePageSignature1 = "00000000" }) { Name = Missing }));
        document.AddParagraph("Sample").EditRun(run => run.RunProperties = new W.RunProperties(new W.RunFonts { Ascii = Missing, HighAnsi = Missing }));
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        foreach (string available in new[] { "Arial", "Calibri", "Mangal", "MV Boli", "Nirmala UI", "Sakkal Majalla", "Tahoma", "Times New Roman" })
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(available, ManagedTextShapingTestAssets.CreateFont('S', 'a', 'm', 'p', 'l', 'e')));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal("Sample", string.Concat(letters.Select(letter => letter.Value)));
        Assert.All(letters, letter => Assert.Contains(expected.Replace(" ", ""), letter.FontName!.Replace(" ", ""), StringComparison.Ordinal));
    }

    // Word for Mac draws emoji that the text font lacks with Apple Color Emoji. They are an em wide and their line is 1.3125 em high,
    // whatever font stands in for it. Other symbols and other editions have the measures of the font that draws them.
    [Theory]
    [InlineData("\u25FB", WordPdfWordEdition.WordForMac, true)]
    [InlineData("\U0001F517", WordPdfWordEdition.WordForMac, true)]
    [InlineData("\u2610", WordPdfWordEdition.WordForMac, false)]
    [InlineData("\u25FB", WordPdfWordEdition.WordForWindows, false)]
    public void EmojiThatTheTextFontLacksKeepTheirSquareOnAMac(string symbol, WordPdfWordEdition edition, bool square) {
        int code = char.ConvertToUtf32(symbol, 0);
        using WordDocument document = WordDocument.Create();
        foreach (string text in new[] { "A", symbol + symbol + "B", "C" }) {
            WordParagraph run = document.AddParagraph().AddText(text);
            run.FontFamily = "Contoso Text";
            run.FontSize = OfficeLength.Points(20);
            run.SpacingBefore = run.SpacingAfter = OfficeLength.Points(0);
            run.LineSpacing = OfficeLineSpacing.Multiple(1);
        }
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Contoso Text",
            ManagedTextShapingTestAssets.CreateFontWithLayoutMetrics(1000, 800, -200, 800, 200, "ABC".ToDictionary(letter => (int)letter, _ => (ushort)500))));
        options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Contoso Symbols", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 700, code)) }));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options, WordEdition = edition })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        double Y(string value) => letters.Single(letter => letter.Value == value).StartBaseLine.Y;
        double[] symbols = letters.Where(letter => letter.Value == symbol).Select(letter => letter.StartBaseLine.X).ToArray();
        double width = square ? 20D : 14D;
        Assert.Equal(width, symbols[1] - symbols[0], 1);
        Assert.Equal(width, letters.Single(letter => letter.Value == "B").StartBaseLine.X - symbols[1], 1);
        Assert.Equal(symbols[0], letters.Single(letter => letter.Value == "A").StartBaseLine.X, 1);
        if (square) Assert.Equal(20D * (1D + 1.3125D), Y("A") - Y("C"), 1);
    }

    // The same holds for the font of the document defaults, which text without a font of its own and empty lines have.
    [Fact]
    public void MissingDefaultFontIsDrawnLikeAnyMissingFont() {
        if (!PdfEmbeddedFontFamily.TryFromSystem("Cambria", out _)) return;
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts = new W.RunFonts { Ascii = Missing, HighAnsi = Missing });
        document.AddParagraph("Sample");
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal("Sample", string.Concat(letters.Select(letter => letter.Value)));
        Assert.All(letters, letter => Assert.Contains("Cambria", letter.FontName!, StringComparison.Ordinal));
    }

    // Word leaves the Courier and Times that macOS installs aside.
    [Theory]
    [InlineData("Courier", "Courier New", false)]
    [InlineData("Courier", "Courier New", true)]
    [InlineData("Times", "Times New Roman", false)]
    [InlineData("Times", "Times New Roman", true)]
    public void CourierAndTimesAreDrawnWithTheFontsWordUses(string name, string expected, bool documentDefault) {
        if (!PdfEmbeddedFontFamily.TryFromSystem(expected, out _)) return;
        using WordDocument document = WordDocument.Create();
        var fonts = new W.RunFonts { Ascii = name, HighAnsi = name };
        WordParagraph paragraph = document.AddParagraph("Sample");
        if (documentDefault) WordPartXml.EditStyles(document, styles => styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts = fonts);
        else paragraph.EditRun(run => run.RunProperties = new W.RunProperties(fonts));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.All(pdf.GetPage(1).Letters, letter =>
            Assert.Contains(expected.Replace(" ", ""), letter.FontName!.Replace(" ", ""), StringComparison.Ordinal));
    }

    // Word draws only the ANSI characters of Times New Roman CYR with Times New Roman, once the font table lists the font.
    [Theory]
    [InlineData("Times New Roman CYR", "Times Times Calib")]
    [InlineData("Arial", "Arial Times Calib")]
    public void CyrillicTextInTimesNewRomanCyrIsDrawnWithCalibri(string ascii, string expected) {
        if (!PdfEmbeddedFontFamily.TryFromSystem("Calibri", out _) || !PdfEmbeddedFontFamily.TryFromSystem("Times New Roman", out _)) return;
        const string name = "Times New Roman CYR";
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditFonts(document, fonts => fonts.Append(new W.Font(new W.Panose1Number { Val = "02020603050405020304" },
            new W.FontCharSet { Val = "CC" }, new W.FontFamily { Val = W.FontFamilyValues.Roman }) { Name = name }));
        document.AddParagraph("A\u00E9\u0416").EditRun(run => run.RunProperties = new W.RunProperties(new W.RunFonts { Ascii = ascii, HighAnsi = name }));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(expected, string.Join(" ", pdf.GetPage(1).Letters.Select(letter =>
            letter.FontName!.Substring(letter.FontName.IndexOf('+') + 1).Substring(0, 5))));
    }
}
