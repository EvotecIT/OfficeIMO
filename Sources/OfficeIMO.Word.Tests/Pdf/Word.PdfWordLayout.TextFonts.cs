using OfficeIMO.Pdf;
using OfficeIMO.Word;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// The fonts that bullets, symbols and characters missing from the text font are drawn with, and the text around them.
public sealed partial class WordPdfWordLayoutTests {
    private static string FontOf(PdfPigDocument pdf, string character) =>
        pdf.GetPage(1).Letters.First(letter => letter.Value == character).FontName!.Split('+').Last().Replace(" ", "");

    // The bullet keeps its own font, whose glyph is larger and stands lower than that of the text font.
    [Theory]
    [InlineData("Symbol", '\uF0B7', "\u2022")]
    [InlineData("Wingdings", '\uF0A7', "\u25AA")]
    public void SaveAsPdf_BulletIsDrawnWithItsSymbolFont(string font, char code, string shown) {
        if (!PdfEmbeddedFontFamily.TryFromSystem(font, out _)) return;
        using WordDocument document = WordDocument.Create();
        document.AddCustomBulletList(code, font, OfficeColor.Black).AddItem("ITEM");
        using PdfPigDocument pdf = Export(document);
        Assert.StartsWith(font, FontOf(pdf, shown), StringComparison.Ordinal);
    }

    // A header whose indent leaves its text no width is drawn as plain lines, whose first run holds the bullet and the gap after it.
    // Its character and its font still belong together.
    [Theory]
    [InlineData(WordListLevelSuffix.Tab)]
    [InlineData(WordListLevelSuffix.Space)]
    [InlineData(WordListLevelSuffix.Nothing)]
    public void SaveAsPdf_BulletOfAHeaderIsDrawnWithAFontThatHasIt(WordListLevelSuffix suffix) {
        if (!PdfEmbeddedFontFamily.TryFromSystem("Symbol", out _)) return;
        using WordDocument document = WordDocument.Create();
        WordList list = document.PageSetup.Header.AddList(WordListStyle.Bulleted);
        list.Numbering.Levels[0].LevelSuffix = suffix;
        list.Numbering.Levels[0].IndentStart = OfficeLength.Points(500D);
        list.AddItem("ITEM");
        document.AddParagraph("BODY");
        using PdfPigDocument pdf = Export(document);
        Assert.Equal("\u2022", pdf.GetPage(1).Letters[0].Value);
        Assert.DoesNotContain("Symbol", FontOf(pdf, "\u2022"), StringComparison.Ordinal);
    }

    // Arial has some of the shapes Calibri lacks, and Cambria others. Check marks come from the symbol font.
    [Theory]
    [InlineData("\u25A0", "Arial")]
    [InlineData("\u25FB", "Cambria")]
    [InlineData("\u25C6", "Cambria")]
    [InlineData("\u2713", "SegoeUISymbol")]
    public void SaveAsPdf_CharacterMissingFromTheTextFontComesFromTheFontWordUses(string character, string expected) {
        if (!new[] { "Arial", "Calibri", "Cambria", "Segoe UI Symbol" }.All(name => PdfEmbeddedFontFamily.TryFromSystem(name, out _))) return;
        using PdfPigDocument pdf = Render("<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\"/></w:rPr><w:t>" + character + "</w:t></w:r></w:p>");
        Assert.StartsWith(expected, FontOf(pdf, character), StringComparison.Ordinal);
    }

    // A space with a character style is a text of that style, which the field shows as nothing.
    [Fact]
    public void SaveAsPdf_HeaderFieldShowsNothingForMarkedSpaces() {
        const string style = "<w:style w:type=\"character\" w:customStyle=\"1\" w:styleId=\"Mark\"><w:name w:val=\"Mark\"/></w:style>";
        static string Marked(string text) => "<w:p><w:r><w:rPr><w:rStyle w:val=\"Mark\"/></w:rPr><w:t xml:space=\"preserve\">" + text + "</w:t></w:r></w:p>";
        using WordDocument document = Load(Marked(" ") + Line("<w:pageBreakBefore/>", "TEXT") + Line("<w:pageBreakBefore/>", "TEXT") + Marked("SHOWN"),
            "<w:p>" + FieldRuns("STYLEREF Mark", "STORED") + "<w:r><w:t>/</w:t></w:r></w:p>", styles: style);
        using PdfPigDocument pdf = Export(document);
        Assert.Equal(new[] { "/", "/", "SHOWN/" }, ReadHeaders(pdf));
    }

    // The spaces a line can end with size their line no more than an ordinary space. Other spaces do.
    [Theory]
    [InlineData("x{0}", "\u3000", false)]
    [InlineData("{0}", "\u3000", false)]
    [InlineData("x{0}x", "\u2003", false)]
    [InlineData("x{0}x", "\u2004", true)]
    public void SaveAsPdf_LargeSpaceThatCanEndALineDoesNotRaiseIt(string line, string space, bool raises) {
        static string Sized(string text, int size) => text.Length == 0 ? "" :
            "<w:r><w:rPr><w:sz w:val=\"" + size + "\"/></w:rPr><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";
        string Body(string inner) => "<w:p><w:r><w:t>ABOVE</w:t></w:r></w:p><w:p>" + inner + "</w:p><w:p><w:r><w:t>BELOW</w:t></w:r></w:p>";
        static double Distance(PdfPigDocument pdf) => Baseline(pdf, "ABOVE") - Baseline(pdf, "BELOW");
        string[] parts = line.Split(new[] { "{0}" }, StringSplitOptions.None);
        using PdfPigDocument plain = Render(Body(Sized(line.Replace("{0}", ""), 20)));
        using PdfPigDocument spaced = Render(Body(Sized(parts[0], 20) + Sized(space, 96) + Sized(parts[1], 20)));
        if (raises) Assert.True(Distance(spaced) > Distance(plain) + 20D);
        else Assert.Equal(Distance(plain), Distance(spaced), 0.3D);
    }

    // Small capitals stand where the letters they are made from stand, also on a line without a full capital.
    [Fact]
    public void SaveAsPdf_SmallCapitalsKeepTheBaselineOfTheirFullSize() {
        static string Body(string caps) => "<w:p><w:r><w:t>ABOVE</w:t></w:r></w:p><w:p><w:r><w:rPr>" + caps + "<w:sz w:val=\"40\"/></w:rPr><w:t>small</w:t></w:r></w:p>";
        using PdfPigDocument full = Render(Body("<w:caps/>"));
        using PdfPigDocument small = Render(Body("<w:smallCaps/>"));
        Assert.Equal(Baseline(full, "ABOVE") - Baseline(full, "SMALL"), Baseline(small, "ABOVE") - Baseline(small, "SMALL"), 0.1D);
    }

    // Arabic letters that the text font lacks come from Arial, and a line of them is as tall as a line of Arial. Spaces do not count.
    [Fact]
    public void SaveAsPdf_LineOfSubstitutedArabicHasTheHeightOfItsFont() {
        if (!new[] { "Aptos", "Arial" }.All(name => PdfEmbeddedFontFamily.TryFromSystem(name, out _))) return;
        static string Body(string font) => "<w:p><w:r><w:t>ABOVE</w:t></w:r></w:p><w:p><w:r><w:rPr><w:rFonts w:ascii=\"" + font + "\" w:hAnsi=\"" + font +
            "\"/><w:sz w:val=\"60\"/></w:rPr><w:t>\u0641\u0648\u0627 \u0627\u0644\u0623</w:t></w:r></w:p><w:p><w:r><w:t>BELOW</w:t></w:r></w:p>";
        static double Distance(PdfPigDocument pdf) => Baseline(pdf, "ABOVE") - Baseline(pdf, "BELOW");
        using PdfPigDocument arial = Render(Body("Arial"));
        using PdfPigDocument aptos = Render(Body("Aptos"));
        Assert.Equal(Distance(arial), Distance(aptos), 0.3D);
    }

    // Word draws the numbers of a right-to-left run with the ascii font, but not in Hebrew and not after Latin letters.
    [Theory]
    [InlineData("ar-SA", "1,234.5", "1,234.5")]
    [InlineData("fa-IR", "12/05", "1205")]
    [InlineData("ar-SA", "12. 3", "123")]
    [InlineData("ar-SA", "xy 12", "")]
    [InlineData("he-IL", "12", "")]
    // The language can come from a paragraph or character style.
    [InlineData(null, "12", "12")]
    [InlineData(null, "12", "", "<w:pStyle w:val=\"HebrewText\"/>")]
    [InlineData(null, "12", "", "", "<w:rStyle w:val=\"HebrewMark\"/>")]
    [InlineData("ar-SA", "12", "12", "<w:pStyle w:val=\"HebrewText\"/>")]
    // Small capitals change the size inside the run, not what a number follows.
    [InlineData("ar-SA", "xy 12", "", "", "<w:smallCaps/>")]
    [InlineData("ar-SA", "12 xy", "12", "", "<w:smallCaps/>")]
    public void SaveAsPdf_NumbersOfARightToLeftRunHaveTheAsciiFont(string? language, string text, string inAsciiFont, string paragraph = "", string run = "") {
        if (!new[] { "Cambria", "Georgia" }.All(name => PdfEmbeddedFontFamily.TryFromSystem(name, out _))) return;
        const string hebrew = "<w:rPr><w:lang w:bidi=\"he-IL\"/></w:rPr></w:style>";
        bool style = run.StartsWith("<w:rStyle", StringComparison.Ordinal);
        using PdfPigDocument pdf = Render("<w:p><w:pPr>" + paragraph + "</w:pPr><w:r><w:rPr>" + (style ? run : "") +
            "<w:rFonts w:ascii=\"Georgia\" w:hAnsi=\"Georgia\" w:cs=\"Cambria\"/>" + (style ? "" : run) + "<w:rtl/>" +
            (language == null ? "" : "<w:lang w:bidi=\"" + language + "\"/>") + "</w:rPr><w:t>" + text + "</w:t></w:r></w:p>",
            styles: "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"HebrewText\"><w:name w:val=\"HebrewText\"/>" + hebrew +
                "<w:style w:type=\"character\" w:customStyle=\"1\" w:styleId=\"HebrewMark\"><w:name w:val=\"HebrewMark\"/>" + hebrew);
        static string Sorted(IEnumerable<char> characters) => new(characters.Where(character => character != ' ').OrderBy(character => character).ToArray());
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(Sorted(text), Sorted(letters.SelectMany(letter => letter.Value)), ignoreCase: true);
        Assert.Equal(Sorted(inAsciiFont), Sorted(letters.Where(letter => letter.FontName!.Contains("Georgia", StringComparison.Ordinal)).SelectMany(letter => letter.Value)));
        Assert.All(letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)), letter => Assert.Matches("Georgia|Cambria", letter.FontName));
    }

    // An empty line is as tall as the font of its paragraph mark, which for a right-to-left mark is the complex-script font.
    [Theory]
    [InlineData("<w:rtl/>", "", true)]
    [InlineData("", "", false)]
    [InlineData("", "<w:bidi/>", false)]
    [InlineData("<w:rtl/>", "<w:keepNext/>", true)]
    [InlineData("", "<w:keepNext/><w:bidi/>", false)]
    public void SaveAsPdf_EmptyLineOfARightToLeftMarkHasTheComplexScriptFont(string mark, string paragraph, bool complexScript) {
        if (!new[] { "Calibri", "Sakkal Majalla" }.All(name => PdfEmbeddedFontFamily.TryFromSystem(name, out _))) return;
        static string Body(string font, string complex, string mark, string paragraph) => "<w:p><w:r><w:t>ABOVE</w:t></w:r></w:p><w:p><w:pPr>" + paragraph +
            "<w:rPr><w:rFonts w:ascii=\"" + font + "\" w:hAnsi=\"" + font + "\" w:cs=\"" + complex + "\"/><w:sz w:val=\"60\"/><w:szCs w:val=\"60\"/>" + mark +
            "</w:rPr></w:pPr></w:p><w:p><w:r><w:t>BELOW</w:t></w:r></w:p>";
        static double Distance(PdfPigDocument pdf) => Baseline(pdf, "ABOVE") - Baseline(pdf, "BELOW");
        string expected = complexScript ? "Sakkal Majalla" : "Calibri";
        using PdfPigDocument plain = Render(Body(expected, expected, "", ""));
        using PdfPigDocument marked = Render(Body("Calibri", "Sakkal Majalla", mark, paragraph));
        Assert.Equal(Distance(plain), Distance(marked), 0.3D);
    }

    // Columns end level before a section that goes on along the page, whatever margins it has.
    [Theory]
    [InlineData(720)]
    [InlineData(1440)]
    public void SaveAsPdf_ColumnsEndLevelBeforeASectionWithOtherMargins(int margin) {
        string body = ColumnSection(string.Concat(new[] { "ONE", "TWO", "THREE" }.Select(text => Exact(text, 20D))), "<w:cols w:num=\"2\" w:space=\"400\"/>");
        int last = body.LastIndexOf("w:left=\"720\"", StringComparison.Ordinal);
        using PdfPigDocument pdf = Render(body.Substring(0, last) + "w:left=\"" + margin + "\"" + body.Substring(last + 12));
        Assert.Equal(Baseline(pdf, "ONE"), Baseline(pdf, "THREE"), 0.1D);
        Assert.Equal(Baseline(pdf, "TWO"), Baseline(pdf, "LAST"), 0.1D);
        Assert.Equal(20D, Baseline(pdf, "LAST") - Baseline(pdf, "AFTER"), 0.1D);
    }
}
