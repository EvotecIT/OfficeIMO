using System.Globalization;
using OfficeIMO.Pdf;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfExternalDocumentCompatibilityTests {
    [Theory]
    // Each part is one glyph, listed as painted from left to right.
    [InlineData("ם|ל|ו|ע| |,|ם|ו|ל|ש", "שלום, עולם")]
    [InlineData("2|0|0|4| |ת|נ|ש|ב", "בשנת 2004")]
    [InlineData("م|لا|س", "سلام")]
    [InlineData(" |ם|ו|ל|ש", "שלום")]
    [InlineData("\u05B8|ה|ב", "בה\u05B8")]            // shaping engines paint a mark before its letter
    [InlineData("ם|ו|ל|ש|\t|ם|ל|ו|ע", "עולם שלום")]  // a tab is read as a space
    [InlineData("ם|ו|ל|ש|\u05C1", "ש\u05C1לום")]      // others paint it after
    public void RightToLeftRunsPaintedFromTheLeftReadInLogicalOrder(string painted, string expected) {
        string[] glyphs = painted.Split('|');
        byte[] bytes = BuildMappedPdf(glyphs, Show(72, 720, 1, glyphs.Length));

        Assert.Equal(expected, PdfReadDocument.Open(bytes).ExtractText().Trim());
        using var loaded = PdfDocument.Load(bytes);
        Assert.Equal(expected, loaded.Read().Text.Trim());
    }

    [Theory]
    [InlineData("ab cd|א|ב", "ab cdבא")]               // one glyph stands for two words
    [InlineData("ם|ו||ל|ש", "של\uFFFDום")]            // the third glyph has no mapping
    public void ReadKeepsAllTextOfRightToLeftRunsPaintedFromTheLeft(string painted, string expected) {
        string?[] glyphs = painted.Split('|').Select(static glyph => glyph.Length == 0 ? null : glyph).ToArray();
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, Show(72, 720, 1, glyphs.Length)));
        Assert.Equal(expected, loaded.Read().Text.Trim());
    }

    [Fact]
    public void LettersPlacedOneByOneCountAsOneWord() {
        string[] glyphs = "L|a|b|e|l|ם|ו|ל|ש".Split('|');
        string content = Show(72, 720, 1, 5) + string.Concat(Enumerable.Range(0, 4).Select(index => Show(120 + index * 6, 720, 6 + index, 1)));
        Assert.Equal("Label שלום", PdfReadDocument.Open(BuildMappedPdf(glyphs, content)).ExtractText().Trim());
    }

    [Fact]
    public void LongNumbersBetweenRightToLeftWordsAreReadInTimeThatMatchesTheirLength() {
        var kinds = Enumerable.Repeat("1", 400_000).Prepend("א").Append("ב").ToArray();
        using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(20));
        string[] restored = OfficeIMO.Drawing.OfficeBidiTextResolver.RestoreLogicalFragmentOrder(kinds, text => text,
            OfficeIMO.Drawing.OfficeTextDirection.LeftToRight, limit.Token);
        Assert.Equal("ב", restored[0]);
    }

    [Fact]
    public void JoinedFragmentsAfterARightToLeftWordKeepTheirOrder() {
        string[] glyphs = "ם|ו|ל|ש| |a|b|c|d|e|f".Split('|');
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, Show(72, 720, 1, 8) + Show(120, 720, 9, 3)));
        Assert.Contains("abcdef", loaded.Read().Text, StringComparison.Ordinal);
        // The comma painted first ends the word whose parts follow it.
        glyphs = "ם|ו|ל|ש| |,|a|b|c|d".Split('|');
        using var punctuated = PdfDocument.Load(BuildMappedPdf(glyphs, Show(72, 720, 1, 6) + Show(108, 720, 7, 2) + Show(120, 720, 9, 2)));
        Assert.Contains("abcd,", punctuated.Read().Text, StringComparison.Ordinal);
    }

    [Fact]
    public void SpacesBetweenRightToLeftRunsStayWhereTheyArePainted() {
        // More English than Hebrew on the line; the second run ends with the space in front of the first word.
        string[] glyphs = "e|n|g|l|i|s|h| |ם|ל|ו|ע|ש".Split('|');
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, ShowText(glyphs, 72, 720, "english english english ") +
            ShowText(glyphs, 216, 720, "םל") + ShowText(glyphs, 228, 720, "וע ") + ShowText(glyphs, 246, 720, "םולש")));
        Assert.Contains("שלום עולם", loaded.Read().Text, StringComparison.Ordinal);
        Assert.Contains("שלום עולם", Assert.Single(loaded.Read().Pages).ExtractMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void RuledCellsOfOneRunReadInLogicalOrder() {
        string[] glyphs = "ם|ו|ל|ש| |ע".Split('|');
        // Each row is one run that crosses the divider between its two words.
        int[] row = { 1, 2, 3, 4, 5, 1, 3, 2, 6 };
        var content = new StringBuilder("0.5 w\n");
        foreach (int x in new[] { 70, 99, 140 }) content.Append(x).Append(" 660 m ").Append(x).Append(" 720 l S\n");
        foreach (int y in new[] { 660, 680, 700, 720 }) content.Append("70 ").Append(y).Append(" m 140 ").Append(y).Append(" l S\n");
        foreach (int y in new[] { 666, 686, 706 }) content.Append(ShowGlyphs(72, y, row));
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, content.ToString()));
        PdfLogicalTable table = Assert.Single(loaded.Read().Pages[0].Tables);
        Assert.All(table.Rows, static cells => Assert.Equal(new[] { "עולם", "שלום" }, cells));
    }

    [Fact]
    public void TaggedRightToLeftListItemsKeepAllTheirWords() {
        string[] glyphs = "2|0|0|4|ם|ו|ל|ש".Split('|');
        // The number after the word is painted first, and to the left of it.
        string content = "/LBody << /MCID 0 >> BDC\n" + Show(300, 720, 1, 4) + Show(360, 720, 5, 4) + "EMC\n";
        byte[] bytes = BuildMappedPdf(glyphs, content,
            "/MarkInfo << /Marked true >> /StructTreeRoot 8 0 R", "/StructParents 0", ListTags);

        using var loaded = PdfDocument.Load(bytes);
        PdfLogicalListItem item = Assert.Single(loaded.Read().Pages[0].ListItems);

        Assert.Equal("שלום 2004", item.Text);
    }

    [Fact]
    public void TaggedRightToLeftListItemsKeepTheStyleOfEachRun() {
        string[] glyphs = "ם|ו|ל|ש|a|b".Split('|');
        // The word is large and the letters before it, painted to its right, are small.
        string content = "/LBody << /MCID 0 >> BDC\n" + Show(300, 720, 1, 4) +
            "BT /F13 1 Tf 8 0 0 8 330 720 Tm <00050006> Tj ET\nEMC\n";
        byte[] bytes = BuildMappedPdf(glyphs, content,
            "/MarkInfo << /Marked true >> /StructTreeRoot 8 0 R", "/StructParents 0", ListTags);
        using var loaded = PdfDocument.Load(bytes);
        PdfLogicalListItem item = Assert.Single(loaded.Read().Pages[0].ListItems);
        Assert.Equal(new[] { ("ab", 8D), ("שלום", 10D) }, item.Runs.Where(static run => run.Text.Trim().Length > 0)
            .Select(static run => (run.Text.Trim(), run.FontSize)).OrderBy(static run => run.Item2));
    }

    [Theory]
    [InlineData("p|r|i||e", "1,2,3,4,5", "pri\uFFFDe")]
    [InlineData("A", "1,64257", "A\uFFFD")]              // the raw code would read as the two letters "fi"
    [InlineData("A||B| ", "1,4,4,3,2", "A B\uFFFD")]     // repeated spaces are joined in the text
    public void RunsWithOneUnmappedCharacterKeepTheRest(string mapped, string painted, string expected) {
        string?[] glyphs = mapped.Split('|').Select(static glyph => glyph.Length == 0 ? null : glyph).ToArray();
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, ShowGlyphs(72, 720, painted.Split(',').Select(int.Parse))));
        Assert.Equal(expected, loaded.Read().Text.Trim());
    }

    [Fact]
    public void NumberColumnsSetCloserThanCellGapsFormOneTable() {
        // Every row draws its values with one operator, separated by spaces no wider than those between words.
        string[] glyphs = "N|o|r|t|h|S|u|E|a|s|W|e| |1|2|3|4|5".Split('|');
        string Row(double y, string label, string values) => ShowText(glyphs, 72, y, label) + ShowText(glyphs, 160, y, values);
        byte[] bytes = BuildMappedPdf(glyphs,
            Row(700, "North", "123 224 315 412") + Row(686, "South", "143 254 325 442") +
            Row(672, "East", "133 234 335 422") + Row(658, "West", "153 214 345 452"));

        using var loaded = PdfDocument.Load(bytes);
        PdfLogicalTable table = Assert.Single(loaded.Read().Pages[0].Tables);

        Assert.Equal(new[] {
            "North|123|224|315|412", "South|143|254|325|442", "East|133|234|335|422", "West|153|214|345|452"
        }, table.Rows.Select(static row => string.Join("|", row)));
    }

    [Theory]
    // Text painted with the values stays with them, and a single ellipsis is an empty value.
    [InlineData("North 123 224 315 note", "South 143 254 325", "East 133 234 335", "North|123|224|315|note", "South|143|254|325|")]
    [InlineData("123 \u2026 315 412", "143 \u2026 325 442", "133 \u2026 335 422", "123|\u2026|315|412", "143|\u2026|325|442")]
    public void NumberRowsKeepEverythingPaintedWithTheirValues(string first, string second, string third, string firstRow, string secondRow) {
        string[] glyphs = "N|o|r|t|h|S|u|E|a|s|e|n| |1|2|3|4|5|\u2026".Split('|');
        string content = string.Concat(new[] { first, second, third }.Select((text, row) =>
            ShowText(glyphs, 100 - (text.Contains(' ') && char.IsLetter(text[0]) ? text.IndexOf(' ') * 6 : 0), 700 - row * 14, text)));
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, content));
        PdfLogicalTable table = Assert.Single(loaded.Read().Pages[0].Tables);
        Assert.Equal(new[] { firstRow, secondRow }, table.Rows.Take(2).Select(static row => string.Join("|", row)));
    }

    [Fact]
    public void AHeaderThatStartsLeftOfTheLabelsKeepsItsWordOrder() {
        string[] glyphs = "N|o|r|t|h|S|u|E|a|s|e|n|f|m| |1|2|3|4|5".Split('|');
        string Row(double y, string label, string values) => ShowText(glyphs, 106, y, label) + ShowText(glyphs, 160, y, values);
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs,
            ShowText(glyphs, 82, 714, "foo Name") + ShowText(glyphs, 160, 714, "one") + ShowText(glyphs, 184, 714, "ten") + ShowText(glyphs, 208, 714, "sum") +
            Row(700, "North", "123 224 315") + Row(686, "South", "143 254 325") + Row(672, "East", "133 234 335")));
        Assert.Equal("foo Name|one|ten|sum", string.Join("|", Assert.Single(loaded.Read().Pages[0].Tables).Rows[0]));
    }

    [Fact]
    public void RowsOfOnlyEmptyMarksJoinATableButDoNotMakeOne() {
        string[] glyphs = "N|o|r|t|h|S|u|/|A|-|n|e| |1|2|3|4|5".Split('|');
        // Each row draws its values with one operator.
        string Row(int row, string label, string values) => ShowText(glyphs, 72, 700 - row * 14, label) + ShowText(glyphs, 160, 700 - row * 14, values);
        string first = Row(1, "North", "123 224 315"), marks = Row(2, "South", "N/A  -  N/A note"), third = Row(3, "North", "143 254 325");
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs,
            Row(0, "South", " -  N/A  - ") + first + marks + third + Row(4, "North", "133 234 335") + Row(5, "South", "N/A N/A N/A")));
        Assert.Equal(new[] {
            "South|-|N/A|-|", "North|123|224|315|", "South|N/A|-|N/A|note", "North|143|254|325|", "North|133|234|335|", "South|N/A|N/A|N/A|"
        }, Assert.Single(loaded.Read().Pages[0].Tables).Rows.Select(static row => string.Join("|", row)));

        // Two rows of numbers are too few for a table, and marks do not make up for the third.
        using var few = PdfDocument.Load(BuildMappedPdf(glyphs, first + marks + third));
        Assert.DoesNotContain(few.Read().Pages[0].Tables, static table => table.DetectionKind == "number-columns");
    }

    [Fact]
    public void MarksWiderThanTheirNumbersAreNotRowLabels() {
        string[] glyphs = "N|/|A|1|2|3|4|5".Split('|');
        string Row(int row, double x, params string[] values) => string.Concat(values.Select((value, column) => ShowText(glyphs, x + column * 40, 700 - row * 14, value)));
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, Row(0, 154, "N/A", "N/A", "N/A") +
            Row(1, 160, "1", "2", "3") + Row(2, 160, "4", "5", "1") + Row(3, 160, "2", "3", "4") + Row(4, 160, "5", "1", "2")));
        Assert.Equal(new[] { "N/A|N/A|N/A", "1|2|3", "4|5|1", "2|3|4", "5|1|2" },
            Assert.Single(loaded.Read().Pages[0].Tables).Rows.Select(static row => string.Join("|", row)));
    }

    [Fact]
    public void AWideNumberDoesNotJoinTwoNumbersOfAnotherRow() {
        string[] glyphs = "1|2|3|4|5".Split('|');
        string Row(double y, params (double X, string Text)[] values) =>
            string.Concat(values.Concat(new[] { (200D, "111"), (240D, "222"), (280D, "333") }).Select(value => ShowText(glyphs, value.Item1, y, value.Item2)));
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs,
            Row(700, (100, "12")) + Row(686, (120, "12"), (160, "34")) + Row(672, (106, "1234512345")) + Row(658, (100, "12")) + Row(644, (100, "12"))));
        Assert.DoesNotContain(loaded.Read().Pages[0].Tables.SelectMany(static table => table.Rows).SelectMany(static row => row),
            static cell => cell.Contains("12 34", StringComparison.Ordinal));
    }

    private static readonly string[] ListTags = {
        "8 0 obj\n<< /Type /StructTreeRoot /K 9 0 R /ParentTree << /Nums [0 [11 0 R]] >> >>\nendobj",
        "9 0 obj\n<< /Type /StructElem /S /L /P 8 0 R /K [10 0 R] >>\nendobj",
        "10 0 obj\n<< /Type /StructElem /S /LI /P 9 0 R /K [11 0 R] >>\nendobj",
        "11 0 obj\n<< /Type /StructElem /S /LBody /P 10 0 R /Pg 3 0 R /K 0 >>\nendobj"
    };

    private static string Show(double x, double y, int firstGlyph, int count) =>
        ShowGlyphs(x, y, Enumerable.Range(firstGlyph, count));

    private static string ShowText(string[] glyphs, double x, double y, string text) =>
        ShowGlyphs(x, y, text.Select(character => Array.IndexOf(glyphs, character.ToString()) + 1));

    private static string ShowGlyphs(double x, double y, IEnumerable<int> glyphs) =>
        string.Format(CultureInfo.InvariantCulture, "BT /F13 1 Tf 10 0 0 10 {0} {1} Tm <{2}> Tj ET\n", x, y,
            string.Concat(glyphs.Select(static glyph => glyph.ToString("X4", CultureInfo.InvariantCulture))));

    [Fact]
    public void LettersDrawnByType3FontsAreTextRatherThanAChart() {
        // Each letter is a filled box, so a paragraph looks like the marks of a chart.
        string text = string.Concat(Enumerable.Range(0, 5).Select(static line => $"BT /T3 12 Tf 72 {700 - line * 12} Td (aba bab aab bba) Tj ET\n"));
        using var loaded = PdfDocument.Load(BuildMappedPdf(Array.Empty<string?>(), text, page: "/Resources << /Font << /T3 8 0 R >> >>", extraObjects: new[] {
            "8 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 600 700] /FontMatrix [0.001 0 0 0.001 0 0] /FirstChar 97 /LastChar 98 /Widths [600 600] " +
                "/Encoding << /Differences [97 /a /b] >> /CharProcs << /a 9 0 R /b 9 0 R >> /Resources << >> >>\nendobj",
            BuildStreamObject(9, Encoding.ASCII.GetBytes("600 0 0 0 550 700 d1 0 0 550 700 re f"))
        }));

        PdfLogicalPage page = loaded.Read().Pages[0];
        Assert.Contains("aba bab", string.Join(" ", page.TextBlocks.Select(static block => block.Text)));
        Assert.Empty(page.VectorFigures);
    }

    [Theory]
    [InlineData("\u5317\u4eac", true)]
    [InlineData("\u5317\u4eac \u4e0a\u6d77 \u5e7f\u5dde \u6df1\u5733", true)]
    [InlineData("\u5317\u4eac\u662f\u4e2d\u534e\u4eba\u6c11\u5171\u548c\u56fd\u7684\u9996\u90fd\u548c\u76f4\u8f96\u5e02", false)]
    public void ADrawingWithChineseProseIsNotAChart(string label, bool figure) {
        string[] glyphs = label.Select(static character => character.ToString()).ToArray();
        string bars = string.Concat(Enumerable.Range(0, 8).Select(static bar => $"0.2 0.4 0.8 rg {100 + bar * 24} 600 20 {20 + bar * 8} re f\n"));
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, bars + ShowText(glyphs, 100, 660, label)));
        Assert.Equal(figure, loaded.Read().Pages[0].VectorFigures.Count > 0);
    }

    [Fact]
    public void ColumnsAWordSpaceApartAreReadOneAfterTheOther() {
        // Every line fills its column of 28 characters, and the gap between columns is one character wide.
        string[] endings = { "the house met at ten today", "and members of both sides", "spoke about farms, roads", "a bill to fund the schools", "was sent back to committee" };
        string Line(int column, int line) => ("abc"[column] + line.ToString("00", CultureInfo.InvariantCulture) + endings[(line + column) % 5]).PadRight(28, 's').Substring(0, 28);
        AssertReadByColumn(columns: 3, lines: 14, columnWidth: 174, Line,
            // Some lines share a baseline with a neighbor, so the middle column seems as wide as two until those are apart.
            static (column, line) => (line % 3) switch { 0 => column == 0 ? 4 : 0, 1 => column == 2 ? 4 : 0, _ => column * 3 });
    }

    [Fact]
    public void IndexColumnsAreNotATable() {
        string[] entries = { "Tips, reporting of 5", "Relative 18, 19", "Tax treaty benefits 6", "Wages 55", "Students, foreign 24" };
        string Line(int column, int line) => "abc"[column] + line.ToString("00", CultureInfo.InvariantCulture) + entries[(line + column) % 5];
        AssertReadByColumn(columns: 3, lines: 14, columnWidth: 180, Line);
    }

    [Theory]
    [InlineData("Building 1|Station 4", "Building 2|Station 5", "Building 3|Station 6", "Building 4|Station 7", "Building 5|Station 8")]
    [InlineData("Model|Serial", "Printer 123|Device 456", "Printer 124|Device 457", "Printer 125|Device 458", "Printer 126|Device 459", "Printer 127|Device 460")]
    public void ATableOfNumberedLabelsIsNotAnIndexPage(params string[] rows) {
        string[] glyphs = string.Concat(rows).Where(static character => character != '|').Distinct().Select(static character => character.ToString()).ToArray();
        // The same labels below, on both sides of the table, belong to something else.
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, string.Concat(rows.SelectMany((row, index) =>
            row.Split('|').SelectMany((cell, column) => new[] {
                ShowText(glyphs, 200 + column * 130, 700 - index * 14, cell), ShowText(glyphs, 20 + column * 460, 400 - index * 40, cell)
            })))));
        Assert.Equal(rows, Assert.Single(loaded.Read().Pages[0].Tables).Rows.Take(rows.Length).Select(static row => string.Join("|", row)));
    }

    private static void AssertReadByColumn(int columns, int lines, double columnWidth, Func<int, int, string> line, Func<int, int, double>? lowered = null) {
        var cells = Enumerable.Range(0, lines).SelectMany(row => Enumerable.Range(0, columns).Select(column => (row, column, Text: line(column, row)))).ToArray();
        string[] glyphs = cells.SelectMany(static cell => cell.Text).Distinct().Select(static character => character.ToString()).ToArray();
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs,
            string.Concat(cells.Select(cell => ShowText(glyphs, 45 + cell.column * columnWidth, 700 - cell.row * 11 - (lowered?.Invoke(cell.column, cell.row) ?? 0D), cell.Text)))));

        PdfLogicalPage page = loaded.Read().Pages[0];
        Assert.Empty(page.Tables);
        string text = string.Join(" ", page.TextBlocks.Select(static block => block.Text));
        int[] positions = Enumerable.Range(0, columns).SelectMany(column => Enumerable.Range(0, lines).Select(row => text.IndexOf(line(column, row).Substring(0, 3), StringComparison.Ordinal))).ToArray();
        Assert.DoesNotContain(-1, positions);
        Assert.Equal(positions.OrderBy(static position => position), positions);
    }

    [Fact]
    public void ANarrowDigitBeforeTheSameDigitIsNotACopy() {
        // The first digit is squeezed to a fifth of its width, so the second one starts close behind it.
        using var loaded = PdfDocument.Load(BuildMappedPdf(new[] { "1" },
            "BT 20 Tz /F13 1 Tf 10 0 0 10 72 700 Tm <0001> Tj ET\nBT 100 Tz /F13 1 Tf 10 0 0 10 73.2 700 Tm <0001> Tj ET\n"));
        Assert.Equal("11", loaded.Read().Text.Trim());
    }

    [Fact]
    public void ATaggedCopyOfRepeatedTextKeepsItsListItem() {
        string[] glyphs = "a|b".Split('|');
        // The shadow comes first and has no tag.
        string content = ShowText(glyphs, 72.5, 699.5, "abba") + "/LBody << /MCID 0 >> BDC\n" + ShowText(glyphs, 72, 700, "abba") + "EMC\n";
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs, content,
            "/MarkInfo << /Marked true >> /StructTreeRoot 8 0 R", "/StructParents 0", ListTags));
        Assert.Equal("abba", Assert.Single(loaded.Read().Pages[0].ListItems).Text);
    }

    [Fact]
    public void TextPaintedAgainOverItselfIsReadOnce() {
        string[] glyphs = "b|o|k| |e|d".Split('|');
        using var loaded = PdfDocument.Load(BuildMappedPdf(glyphs,
            ShowText(glyphs, 72, 700, "booked book") + ShowText(glyphs, 72.6, 699.4, "booked book") +
            // One operator per letter, each painted twice, with a repeated letter that belongs to the word.
            string.Concat("book".Select((letter, index) => ShowText(glyphs, 72 + index * 6, 600, letter.ToString()) + ShowText(glyphs, 72.3 + index * 6, 600, letter.ToString()))) +
            // The same words again on the next line are not a copy.
            ShowText(glyphs, 72, 500, "booked") + ShowText(glyphs, 72, 490, "booked")));
        Assert.Equal("booked book book booked booked", string.Join(" ", string.Join(" ", loaded.Read().Pages[0].TextBlocks.Select(static block => block.Text)).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)));
    }

    /// <summary>A page with one font whose glyphs 1, 2, … carry the given text; a null entry has no mapping.</summary>
    private static byte[] BuildMappedPdf(IReadOnlyList<string?> glyphs, string content, string catalog = "", string page = "",
        params string[] extraObjects) {
        var cmap = new StringBuilder("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n");
        cmap.Append(glyphs.Count(static glyph => glyph is not null)).Append(" beginbfchar\n");
        for (int index = 0; index < glyphs.Count; index++) {
            if (glyphs[index] is not string text) continue;
            cmap.Append('<').Append((index + 1).ToString("X4", CultureInfo.InvariantCulture)).Append("> <")
                .Append(string.Concat(text.Select(static unit => ((int)unit).ToString("X4", CultureInfo.InvariantCulture)))).Append(">\n");
        }
        cmap.Append("endbfchar\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
        var objects = new List<string> {
            $"1 0 obj\n<< /Type /Catalog /Pages 2 0 R {catalog} >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 612 792] /Resources << /Font << /F13 4 0 R >> >> >>\nendobj",
            $"3 0 obj\n<< /Type /Page /Parent 2 0 R /Contents 5 0 R {page} >>\nendobj",
            "4 0 obj\n<< /Type /Font /Subtype /Type0 /BaseFont /External /Encoding /Identity-H /DescendantFonts [7 0 R] /ToUnicode 6 0 R >>\nendobj",
            BuildStreamObject(5, Encoding.ASCII.GetBytes(content)),
            BuildStreamObject(6, Encoding.ASCII.GetBytes(cmap.ToString())),
            "7 0 obj\n<< /Type /Font /Subtype /CIDFontType2 /BaseFont /External /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 600 >>\nendobj"
        };
        objects.AddRange(extraObjects);
        return BuildPdf(objects.ToArray(), rootObjectNumber: 1);
    }
}
