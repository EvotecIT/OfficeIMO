using System.Globalization;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfExternalDocumentCompatibilityTests {
    private static readonly string[] StatisticsGlyphs = "a|b|c|d|e|f|h|i|k|l|m|n|o|p|r|s|t|w|x|g|N|S|E|W|0|1|2|3|4|5|6|7|8|9|,|.| ".Split('|');

    [Theory]
    // Letter spacing is taken back inside each word, so the places where it stays are the spaces.
    [InlineData("to|be|like|this", true, "to be like this")]
    [InlineData("letters|and|lines", true, "letters and lines")]
    // Letter-spaced text takes nothing back, and figures are never cut.
    [InlineData("contents", false, "contents")]
    [InlineData("1234|5678", true, "12345678")]
    public void SpacingLeftBetweenWordsReadsAsSpaces(string words, bool takenBack, string expected) {
        using var loaded = PdfDocument.Load(BuildMappedPdf(StatisticsGlyphs, ShowSpaced(72, 720, words.Split('|'), takenBack)));
        Assert.Equal(expected, loaded.Read().Text.Trim());
        Assert.Equal(expected, PdfReadDocument.Open(BuildMappedPdf(StatisticsGlyphs, ShowSpaced(72, 720, words.Split('|'), takenBack))).ExtractText().Trim());
    }

    [Theory]
    [InlineData("")]
    [InlineData("\0")]
    public void AGlyphMappedToNothingKeepsItsWidthInASpacedLine(string text) {
        // Glyph 1 has no text and stands between the words.
        string?[] glyphs = { text, "a", "b", "c", "d" };
        const string array = "[<0002>300<0003>300<0004><0001><0003>300<0004>300<0005>]";
        const string line = "BT /F13 10 Tf 3 Tc 1 0 0 1 72 720 Tm " + array + " TJ 0 Tc <0005> Tj ET\n";
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, line));

        // Seven glyphs of 6 points, and 3 points in each of the three places where the spacing stays.
        Assert.Equal(72D + 7 * 6D + 3 * 3D, loaded.Read().Pages[0].TextBlocks.SelectMany(static block => block.Spans).Max(static span => span.X), 3);
    }

    [Fact]
    public void AClippedYearDoesNotReachTheTableHeader() {
        // The clip ends inside the second year.
        string years = "q 190 700 85 60 re W n " + ShowText(StatisticsGlyphs, 200, 724, "2022") + ShowText(StatisticsGlyphs, 260, 724, "2023") + "Q\n";
        using var loaded = PdfDocument.Load(BuildMappedPdf(StatisticsGlyphs, years + StatisticsRows()));
        Assert.DoesNotContain(loaded.Read().Pages[0].Tables.SelectMany(static table => table.Rows), static row => row.Contains("2023"));
    }

    [Theory]
    [InlineData(null, false, "|2022|2023")]
    [InlineData("e", false, "|2022|2023e")]       // the mark of an estimate is small, raised and drawn on its own
    [InlineData("e", true, "|2022|2023e")]        // one operator draws both years
    [InlineData(" e", true, "|2022|2023e")]       // and ends with a space before the mark
    public void YearsSetApartFromTheRowsAreTheTableHeader(string? mark, bool oneRun, string expected) {
        string years = (oneRun ? ShowText(StatisticsGlyphs, 200, 724, mark == " e" ? "2022      2023 " : "2022      2023") :
            ShowText(StatisticsGlyphs, 200, 724, "2022") + ShowText(StatisticsGlyphs, 260, 724, "2023")) +
            (mark is null ? string.Empty : ShowText(StatisticsGlyphs, mark == " e" ? 290 : 284, 728, mark.Trim()).Replace("10 0 0 10", "6 0 0 6"));
        using var loaded = PdfDocument.Load(BuildMappedPdf(StatisticsGlyphs, years + StatisticsRows()));

        PdfLogicalTable table = Assert.Single(loaded.Read().Pages[0].Tables);

        Assert.Equal(new[] { expected, "North|1,234|2,345" }, table.Rows.Take(2).Select(static row => string.Join("|", row)));
    }

    [Fact]
    public void TextBesideTheLastColumnDoesNotKeepTheYearsOut() {
        string content = ShowText(StatisticsGlyphs, 184, 723, "2022") + ShowText(StatisticsGlyphs, 216, 723, "2023") +
            ShowText(StatisticsGlyphs, 420, 686, "see also the notes on the next pages") +
            string.Concat(new[] { "123 224 315", "143 254 325", "133 234 335", "153 214 345" }.Select((values, row) =>
                ShowText(StatisticsGlyphs, 72, 700 - row * 14, "East") + ShowText(StatisticsGlyphs, 160, 700 - row * 14, values)));
        using var loaded = PdfDocument.Load(BuildMappedPdf(StatisticsGlyphs, content));

        PdfLogicalTable table = Assert.Single(loaded.Read().Pages[0].Tables);

        Assert.Equal(new[] { "||2022|2023", "East|123|224|315" }, table.Rows.Take(2).Select(static row => string.Join("|", row)));
    }

    [Fact]
    public void OneYearOverSeveralColumnsStaysOutsideTheTable() {
        using var loaded = PdfDocument.Load(BuildMappedPdf(StatisticsGlyphs, ShowText(StatisticsGlyphs, 230, 724, "2023") + StatisticsRows()));
        PdfLogicalPage page = loaded.Read().Pages[0];

        Assert.Equal("North|1,234|2,345", string.Join("|", Assert.Single(page.Tables).Rows[0]));
        Assert.Contains("2023", page.ExtractMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void ALineOfTheTextBesideANumberTableMayStandBetweenItsRows() {
        // The text column on the left shares the baselines of the rows except for one line.
        string[] prose = { "the ports and the lakes", "are part of a list also", "sold in all shops as is", "to them who need it most" };
        string content = ShowText(StatisticsGlyphs, 60, 679, "and in the other places") +
            string.Concat(new[] { "123 224 315", "143 254 325", "133 234 335", "153 214 345" }.Select((values, row) =>
                ShowText(StatisticsGlyphs, 60, 700 - row * 14, prose[row]) +
                ShowText(StatisticsGlyphs, 260, 700 - row * 14, "East") + ShowText(StatisticsGlyphs, 350, 700 - row * 14, values)));
        using var loaded = PdfDocument.Load(BuildMappedPdf(StatisticsGlyphs, content));

        Assert.Contains("and in the other places", loaded.Read().Pages[0].ExtractMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void SpacingAsWideAsAColumnPartsTheCellsOfARowWithSpaces() {
        // One operator draws the row with 70 points of spacing, which the letters of the name take back.
        const string row = "BT /F13 1 Tf 10 0 0 10 72 700 Tm 7 Tc -6.95 Tw [(E)7000(a)7000(s)7000(t)7000( B)7000(a)7000(y)1000(1)7000(06)] TJ ET\n";
        PdfReadPage page = PdfReadDocument.Open(BuildExternalSinglePagePdf(row)).Pages[0];

        Assert.Equal(new[] { "East Bay", "10", "6" }, page.GetTextSpans().Select(static span => span.Text));
        Assert.All(page.GetTextSpans(), static span => Assert.InRange(span.Advance, 1D, 50D));
    }

    [Fact]
    public void NamesBeforeDotLeadersKeepWordsThatAreDrawnInPieces() {
        static string Line(int y, string page) => "BT /F13 10 Tf 72 " + y + " Td (F) Tj (ees of the Cour) Tj (t) Tj (..............................) Tj ( " + page + ") Tj ET\n";
        using var loaded = PdfDocument.Load(BuildExternalSinglePagePdf(Line(700, "12") + Line(686, "34") + Line(672, "56")));

        PdfLogicalTable table = Assert.Single(loaded.Read().Pages[0].Tables);

        Assert.Equal(new[] { "Fees of the Court|12", "Fees of the Court|34", "Fees of the Court|56" }, table.Rows.Select(static row => string.Join("|", row)));
    }

    private static string StatisticsRows() => string.Concat(new[] {
        ("North", "1,234", "2,345"), ("South", "4,321", "5,432"), ("East", "7,654", "8,765"), ("West", "1,357", "2,468")
    }.Select((row, index) => ShowText(StatisticsGlyphs, 72, 700 - index * 14, row.Item1) + ShowText(StatisticsGlyphs, 197, 700 - index * 14, row.Item2) +
        ShowText(StatisticsGlyphs, 257, 700 - index * 14, row.Item3)));

    private static string ShowSpaced(double x, double y, string[] words, bool takenBack) {
        IEnumerable<string> parts = words.Select(word => string.Join(takenBack ? "300" : string.Empty,
            word.Select(character => "<" + (Array.IndexOf(StatisticsGlyphs, character.ToString()) + 1).ToString("X4", CultureInfo.InvariantCulture) + ">")));
        return string.Format(CultureInfo.InvariantCulture, "BT /F13 10 Tf 3 Tc 1 0 0 1 {0} {1} Tm [{2}] TJ ET\n", x, y, string.Concat(parts));
    }
}
