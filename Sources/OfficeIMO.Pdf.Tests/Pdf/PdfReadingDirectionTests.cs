using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Reads text that runs from right to left, down the page or at an angle, in the structured and in the plain text.</summary>
public sealed class PdfReadingDirectionTests {
    [Fact]
    public void ColumnsOfVerticalWritingReadFromRightToLeft() {
        byte[] pdf = Page("Identity-V", At(300, 700, "すべての人間は、") + At(270, 700, "自由である。"));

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

    [Theory]
    // The fragments of each line from left to right as the page shows them, right-to-left words with their last letter first.
    [InlineData("יום 15, 2026 בבוקר", "רקובב", " ", "2026", " ", ",", "15", " ", "םוי")]
    [InlineData("نمو 12.5% هنا", "انه", " ", "%", "12.5", " ", "ومن")]
    public void NumbersOfARightToLeftLineReadInOrder(string logical, params string[] painted) {
        var content = new StringBuilder();
        int x = 100;
        foreach (string fragment in painted) {
            if (fragment != " ") content.Append(At(x, 700, fragment));
            x += fragment.Length * 6;
        }

        AssertReads(logical, Page("Identity-H", content.ToString()));
    }

    [Fact]
    public void ReplacedBracketsOnALineOfNumbersEncloseThem() =>
        // A browser names the brackets it mirrored. A table cell of a right-to-left page can hold nothing but a number in them.
        Assert.Equal("(37)", PdfTextDirectionAnalysis.RestoreBrackets(")37(", new List<(int, int)> { (0, 1), (3, 4) }));

    [Theory]
    [InlineData(90)]
    [InlineData(-90)]
    [InlineData(180)]
    public void TurnedTextBesideUprightTextReadsLineByLine(int degrees) {
        double radians = degrees * Math.PI / 180D, cosine = Math.Cos(radians), sine = Math.Sin(radians);
        string Turned(int line, string text) => At(300 + sine * 15 * line, 450 - cosine * 15 * line, text, cosine, sine);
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

    private static string At(double x, double y, string text, double cosine = 1D, double sine = 0D) =>
        string.Format(CultureInfo.InvariantCulture, "BT /F1 12 Tf {0:0.####} {1:0.####} {2:0.####} {0:0.####} {3:0.###} {4:0.###} Tm <{5}> Tj ET\n",
            cosine, sine, -sine, x, y, string.Concat(text.Select(static character => ((int)character).ToString("X4", CultureInfo.InvariantCulture))));

    // Codes are UTF-16 values. All characters are half an em wide, apart from Hebrew points, which have no width.
    private static byte[] Page(string encoding, string content) {
        const string map = "1 begincodespacerange <0000> <FFFF> endcodespacerange 1 beginbfrange <0000> <FFFF> <0000> endbfrange";
        return Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type0 /BaseFont /Test /Encoding /" + encoding + " /DescendantFonts [6 0 R] /ToUnicode 7 0 R >>", "endobj",
            "6 0 obj", "<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Test /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 500 /W [1456 1479 0] >>", "endobj",
            "7 0 obj", "<< /Length " + map.Length + " >>", "stream", map, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 8 >>", "%%EOF"
        }));
    }
}
