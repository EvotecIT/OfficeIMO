using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Reads text that runs from right to left, down the page or at an angle, in the structured and in the plain text.</summary>
public sealed class PdfReadingDirectionTests {
    [Theory]
    [InlineData(12)]
    // Many programs select the font at size 1 and scale the text instead.
    [InlineData(1)]
    public void ColumnsOfVerticalWritingReadFromRightToLeft(int fontSize) {
        byte[] pdf = Page("Identity-V", At(300, 700, "すべての人間は、", fontSize: fontSize) + At(270, 700, "自由である。", fontSize: fontSize));

        AssertReads("すべての人間は、自由である。", pdf, static text => text.Replace(" ", string.Empty));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MarksPaintedApartFromTheirLetterStayWithIt(bool before) {
        // "שָלוֹם עֵץ" from the left: each mark has its own place, before or after the letter it belongs to.
        string Letter(int x, string letter, string mark) => before ? At(x + 2, 700, mark) + At(x, 700, letter) : At(x, 700, letter) + At(x + 2, 700, mark);
        byte[] pdf = Page("Identity-H", At(100, 700, "ץ") + Letter(106, "ע", "\u05B5") +
            At(115, 700, "ם") + Letter(121, "ו", "\u05B9") + At(127, 700, "ל") + Letter(133, "ש", "\u05B8"));

        AssertReads("ש\u05B8לו\u05B9ם ע\u05B5ץ", pdf);
    }

    [Fact]
    public void HeadingAboveVerticalWritingReadsFirst() =>
        AssertReads("人間の自由すべての人間は、生まれながら自由である。", Page("Identity-V", At(60, 740, "人間の自由", font: "F3") +
            At(300, 700, "すべての人間は、生まれながら") + At(270, 700, "自由である。")), static text => text.Replace(" ", string.Empty));

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void VerticalWritingInTwoRowsKeepsTheLinesBeyondTheUsualMargins(bool heading) {
        // Each column starts 20 pt from the upper edge, and a wide gap parts the two rows.
        string[] columns = { new('一', 25), new('二', 25), new('三', 25), new('四', 25) };
        string title = new('題', 41);
        string content = (heading ? At(60, 782, title, font: "F3") : string.Empty) +
            At(500, 772, columns[0]) + At(480, 772, columns[1]) + At(490, 392, columns[2]) + At(470, 392, columns[3]);

        string text = PdfReadDocument.Open(Page("Identity-V", content)).Pages[0].ExtractTextWithColumns();

        Assert.Equal(string.Concat(columns.Prepend(heading ? title : string.Empty)), System.Text.RegularExpressions.Regex.Replace(text, @"\s", string.Empty));
    }

    [Fact]
    public void TwoColumnsKeepTheLinesBeyondTheUsualMarginsAndInTheGap() {
        string content = string.Concat(Enumerable.Range(0, 20).Select(index => At(20, 700 - index * 14, "left" + (char)('a' + index)) + At(400, 693 - index * 14, "right" + (char)('a' + index)))) +
            At(300, 300, "between");

        string text = PdfReadDocument.Open(Page("Identity-H", content)).Pages[0].ExtractTextWithColumns();

        foreach (string expected in new[] { "lefta", "leftt", "righta", "rightt", "between" }) Assert.Contains(expected, text, StringComparison.Ordinal);
    }

    [Fact]
    public void VerticalLabelOnAPageTurnedTheOtherWayMakesNoHeading() {
        byte[] pdf = Page("Identity-V", At(100, 100, "This page is turned to the left and has enough text to be read that way", 0D, 1D, font: "F3") +
            At(500, 300, "日本語") + At(510, 30, "Footer", font: "F3"));

        string text = PdfDocument.Load(pdf).Pages[0].ExtractText();
        int body = text.IndexOf("This page", StringComparison.Ordinal), footer = text.IndexOf("Footer", StringComparison.Ordinal);
        Assert.True(body >= 0 && body < footer, text);
    }

    [Fact]
    public void ReplacementTextCoversAllPartsOfItsColumn() {
        PdfTextSpan Read(string content) => Assert.Single(PdfVerticalText.Turn(PdfReadDocument.Open(Page("Identity-V",
            "/Span << /ActualText <FEFF4EBA9593> >> BDC " + content + " EMC")).Pages[0].GetTextSpans()));
        PdfTextSpan whole = Read("BT /F1 12 Tf 300 700 Td <4EBA9593> Tj ET"), parts = Read("BT /F1 12 Tf 300 700 Td <4EBA> Tj <9593> Tj ET");

        Assert.Equal(whole.Advance, parts.Advance, 6);
        Assert.Equal(whole.Y, parts.Y, 6);
    }

    [Fact]
    public void StraightLineBetweenLeaningOnesKeepsItsPlace() {
        string Leaning(double y, double degrees, string text) => At(100, y, text, Math.Cos(degrees * Math.PI / 180D), Math.Sin(degrees * Math.PI / 180D));

        AssertReads("First line Second line Third line", Page("Identity-H", Leaning(700, 3, "First line") + Leaning(685, 1, "Second line") + Leaning(670, 3, "Third line")));
    }

    [Fact]
    public void RowsOfSingleCharactersAreNoColumns() =>
        AssertReads("甲乙丙A", Page("Identity-H", At(100, 700, "甲") + At(100, 688, "丙") + At(106, 700, "乙") + At(106, 688, "A")), static text => text.Replace(" ", string.Empty));

    [Fact]
    public void TitleOfAHorizontalPageReadsBeforeATurnedLabel() =>
        AssertReads("人間は自由である すべての人間は生まれながらに自由である 側面の見出し", Page("Identity-H", At(200, 740, "人間は自由である") +
            At(200, 600, "すべての人間は生まれながらに自由である") + At(60, 100, "側面の見出し", 0D, 1D)));

    [Theory]
    // Two points of one letter in different fonts, and one point for each of two letters.
    [InlineData("ב\u05B1\u05B0", "\u05B0", 108, "\u05B1", 108, "ב", 106)]
    [InlineData("א\u05B8ב\u05B4", "א", 140, "\u05B8", 139, "\u05B4", 133, "ב", 134)]
    public void EachMarkJoinsTheLetterAtItsPlace(string logical, params object[] painted) {
        string content = string.Concat(Enumerable.Range(0, painted.Length / 2).Select(index =>
            At((int)painted[index * 2 + 1], 700, (string)painted[index * 2], font: (string)painted[index * 2] == "\u05B1" ? "F2" : "F1")));

        AssertReads(logical, Page("Identity-H", content));
    }

    [Theory]
    // The fragments of each line from left to right as the page shows them, right-to-left words with their last letter first.
    [InlineData("יום 15, 2026 בבוקר", "רקובב", " ", "2026", " ", ",", "15", " ", "םוי")]
    [InlineData("نمو 12.5% هنا", "انه", " ", "%", "12.5", " ", "ومن")]
    [InlineData("نمو CPU 12% هنا", "انه", " ", "CPU", " ", "12%", " ", "ومن")]
    // Arabic separators are written with Arabic digits, and the whole number reads from the left.
    [InlineData("في عام ٢٠٢٦ دفعوا ١٬٢٠٠٫٥", "١٬٢٠٠٫٥", " ", "اوعفد", " ", "٢٠٢٦", " ", "ماع", " ", "يف")]
    public void NumbersOfARightToLeftLineReadInOrder(string logical, params string[] painted) {
        var content = new StringBuilder();
        int x = 100;
        foreach (string fragment in painted) {
            if (fragment != " ") content.Append(At(x, 700, fragment));
            x += fragment.Length * 6;
        }

        AssertReads(logical, Page("Identity-H", content.ToString()));
    }

    [Theory]
    [InlineData("في عام ٢٠٢٦ دفعوا ١٢٫٥")]
    [InlineData("النسبة ١٢٫٥٪ هذا العام")]
    public void ArabicNumbersInAWrittenDocumentReadInOrder(string text) {
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "NotoSansArabic-Regular.ttf"));
        var options = new PdfCreateOptions().RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arabic", font));

        AssertReads(text, PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText(text).FontFamily("Arabic")).ToBytes());
    }

    [Fact]
    public void ReplacedBracketsOnALineOfNumbersEncloseThem() =>
        // A browser names the brackets it mirrored. A table cell of a right-to-left page can hold nothing but a number in them.
        Assert.Equal("(37)", PdfTextDirectionAnalysis.RestoreBrackets(")37(", new List<(int, int)> { (0, 1), (3, 4) }));

    [Fact]
    public void ReplacedBracketsInOrderStayAsWritten() =>
        Assert.Equal("f(x) + g(y)", PdfTextDirectionAnalysis.RestoreBrackets("f(x) + g(y)", new List<(int, int)> { (1, 2), (3, 4), (8, 9), (10, 11) }));

    [Theory]
    [InlineData(90)]
    [InlineData(-90)]
    [InlineData(180)]
    [InlineData(135)]
    // The lines of a scan lean a little differently.
    [InlineData(3, 0.2)]
    [InlineData(180, 0.2)]
    public void TurnedTextBesideUprightTextReadsLineByLine(double degrees, double uneven = 0D) {
        double radians = degrees * Math.PI / 180D, cosine = Math.Cos(radians), sine = Math.Sin(radians);
        string Turned(int line, string text) {
            double own = (degrees + (line % 2 == 0 ? -uneven : uneven)) * Math.PI / 180D;
            return At(300 + sine * 15 * line, 450 - cosine * 15 * line, text, Math.Cos(own), Math.Sin(own));
        }
        byte[] pdf = Page("Identity-H", At(60, 740, "The upright text above the note is much longer than the note itself.") +
            At(60, 725, "It has several lines, so that the page keeps its own direction here.") +
            At(60, 710, "All of them are read before the note, which stands further down.") +
            Turned(0, "First line of") + Turned(1, "the note and") + Turned(2, "its last one."));

        AssertReads("The upright text above the note is much longer than the note itself. It has several lines, so that the page keeps its own direction here. " +
            "All of them are read before the note, which stands further down. First line of the note and its last one.", pdf);
    }

    private static void AssertReads(string expected, byte[] pdf, Func<string, string>? simplify = null) {
        string Simplify(string text) {
            string line = System.Text.RegularExpressions.Regex.Replace(text, @"\s+", " ").Trim();
            return simplify is null ? line : simplify(line);
        }
        PdfDocument document = PdfDocument.Load(pdf);
        Assert.Equal(expected, Simplify(document.Read(new PdfLoadOptions { Profile = PdfReadProfile.Structured }).Text));
        Assert.Equal(expected, Simplify(document.Pages[0].ExtractText()));
    }

    private static string At(double x, double y, string text, double cosine = 1D, double sine = 0D, int fontSize = 12, string font = "F1") =>
        string.Format(CultureInfo.InvariantCulture, "BT /{6} {7} Tf {0:0.#####} {1:0.#####} {2:0.#####} {0:0.#####} {3:0.###} {4:0.###} Tm <{5}> Tj ET\n",
            cosine * 12 / fontSize, sine * 12 / fontSize, -sine * 12 / fontSize, x, y, string.Concat(text.Select(static character => ((int)character).ToString("X4", CultureInfo.InvariantCulture))), font, fontSize);

    // Codes are UTF-16 values. All characters are half an em wide, apart from Hebrew points, which have no width.
    private static byte[] Page(string encoding, string content) {
        const string map = "1 begincodespacerange <0000> <FFFF> endcodespacerange 1 beginbfrange <0000> <FFFF> <0000> endbfrange";
        return Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R /F2 5 0 R /F3 8 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type0 /BaseFont /Test /Encoding /" + encoding + " /DescendantFonts [6 0 R] /ToUnicode 7 0 R >>", "endobj",
            "6 0 obj", "<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Test /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 500 /W [1456 1479 0] >>", "endobj",
            "7 0 obj", "<< /Length " + map.Length + " >>", "stream", map, "endstream", "endobj",
            "8 0 obj", "<< /Type /Font /Subtype /Type0 /BaseFont /Test /Encoding /Identity-H /DescendantFonts [6 0 R] /ToUnicode 7 0 R >>", "endobj",
            "trailer", "<< /Root 1 0 R /Size 9 >>", "%%EOF"
        }));
    }
}
