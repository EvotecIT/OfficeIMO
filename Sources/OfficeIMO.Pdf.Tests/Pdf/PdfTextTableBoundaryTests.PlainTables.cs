using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

// Tables that only white space or a few horizontal rules lay out.
public sealed partial class PdfTextTableBoundaryTests {
    [Fact]
    public void DecimalPointsDrawnOnTheirOwnStayInTheirNumbers() {
        var content = new StringBuilder();
        for (int row = 0; row < Shares.Length; row++) {
            Text(content, 76, 700 - row * 12, Shares[row][0]);
            for (int cell = 1; cell < Shares[row].Length; cell++) {
                string[] parts = Shares[row][cell].Split('.');
                Text(content, 120 + cell * 40, 700 - row * 12, parts[0]);
                Text(content, 125.9 + cell * 40, 700 - row * 12, ".");
                Text(content, 131.8 + cell * 40, 700 - row * 12, parts[1]);
            }
        }

        Assert.Equal(Shares, Rows(content));
    }

    [Fact]
    public void SecondAmountInParenthesesStaysWithTheFirst() {
        var content = new StringBuilder();
        for (int row = 0; row < Shares.Length; row++) {
            Text(content, 76, 700 - row * 12, Shares[row][0]);
            for (int cell = 1; cell < Shares[row].Length; cell++) {
                Text(content, 170 + cell * 80, 700 - row * 12, Shares[row][cell]);
                Text(content, 170 + cell * 80 + 4 * 5.4 + 3, 700 - row * 12, "(" + Shares[row][cell] + ")");
            }
        }

        Assert.Equal(Shares.Select(static row => row.Select(static (cell, index) => index == 0 ? cell : cell + " (" + cell + ")").ToArray()), Rows(content));
    }

    [Fact]
    public void TextAndRaisedMarksBesideTheRowsOfNumbersAddNoRows() {
        var content = new StringBuilder();
        for (int row = 0; row < Shares.Length; row++) {
            double y = 700 - row * 14;
            Text(content, 76, y, Shares[row][0]);
            Sized(content, 76 + Shares[row][0].Length * 5.4, y + 3, 5, "a");
            for (int cell = 1; cell < Shares[row].Length; cell++) Text(content, 120 + cell * 45, y, Shares[row][cell]);
            Text(content, 330, y - 6, Body[row].Substring(0, 36));
        }

        IReadOnlyList<string>[] rows = Rows(content);

        Assert.Equal(Shares.Length, rows.Length);
        Assert.Equal(Shares.Select(static row => row.Skip(1).ToArray()), rows.Select(static row => row.Skip(1).ToArray()));
    }

    [Fact]
    public void CaptionAndSourceBetweenTheOuterRulesAreNoRows() {
        string[][] rows = {
            new[] { "Garden", "Keeper", "Opened by" }, new[] { "Roses", "Anna Brook", "the town" }, new[] { "Herbs", "Paul Field", "a school" }, new[] { "Ferns", "Mary Stone", "the county" }, new[] { "Maples", "John Rivers", "a family" }
        };
        var content = new StringBuilder(NarrowSpaces);
        foreach (double y in new[] { 740D, 694D, 600D }) Fill(content, 72, y, 468, 0.5);
        Text(content, 72, 725, "Table 4 Keepers of the four gardens and who opened them for the first time");
        for (int row = 0; row < rows.Length; row++) Row(content, 700 - row * 15, rows[row]);
        Text(content, 72, 607, "Source: books of the town, without the guests of the yearly fair");

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void WrappedEntriesWithAnAmountAreAList() {
        var content = new StringBuilder(NarrowSpaces);
        Text(content, 72, 700, "The fees for the use of the hall are");
        Text(content, 76, 670, "a\\) for a whole day, with the kitchen and"); Text(content, 88, 659, "the cellar"); Text(content, 480, 659, "$306.00");
        Text(content, 76, 645, "b\\) for half a day"); Text(content, 480, 645, "$153.00");

        Assert.Equal(new[] {
            new[] { "a) for a whole day, with the kitchen and the cellar", "$306.00" }, new[] { "b) for half a day", "$153.00" }
        }, Rows(content));
    }

    [Fact]
    public void ThousandsPartedBySpacesAndMissingValuesAreCells() {
        string[][] rows = {
            new[] { "Roses", "12 500", "n/a", "31 417" }, new[] { "Herbs", "740", "2 698", "n/a" }, new[] { "Ferns", "1 510", "4 427", "5 937" }, new[] { "Maples", "20 215", "3 302", "23 517" }
        };
        var content = new StringBuilder();
        for (int row = 0; row < rows.Length; row++) {
            Text(content, 76, 700 - row * 12, rows[row][0]);
            for (int cell = 1; cell < 4; cell++) {
                // A narrow space parts the thousands.
                double x = 200 + cell * 80;
                foreach (string part in Enumerable.Reverse(rows[row][cell].Split(' '))) {
                    x -= part.Length * 5.4;
                    Text(content, x, 700 - row * 12, part);
                    x -= 2;
                }
            }
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void NumberedNoteBelowTheRowsOfNumbersIsNoRow() {
        var content = new StringBuilder();
        for (int row = 0; row < Shares.Length; row++) {
            Text(content, 76, 700 - row * 12, Shares[row][0]);
            for (int cell = 1; cell < 4; cell++) Text(content, 90 + cell * 60, 700 - row * 12, Shares[row][cell]);
        }
        Text(content, 150, 652, "1 Counted at the gates, with 120 guests of the fair");

        Assert.Equal(Shares, Rows(content));
    }

    [Fact]
    public void AmountsOfTheNextGroupAreRowsOfTheirOwn() {
        string[][] rows = { new[] { "Barn", "$210.00" }, new[] { "Hall", "$90.00" }, new[] { "Carts", "$35.00" }, new[] { "Everything", "$335.00" } };
        var content = new StringBuilder();
        for (int row = 0; row < rows.Length; row++) {
            // An empty line parts the groups.
            double y = 700 - row * 12 - (row > 1 ? 12 : 0);
            Text(content, 76, y, rows[row][0]);
            Text(content, 480 - rows[row][1].Length * 5.4, y, rows[row][1]);
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void DividersThatEndBeforeTheRulesPartTheColumns() {
        string[][] lines = {
            new[] { "Garden", "Keeper", "Opened", "Visitors" }, new[] { "Roses", "Anna Brook", "the town", "1,250" }, new[] { "", "", "in May", "" }, new[] { "Herbs", "Paul Field", "a school", "740" },
            new[] { "Ferns", "", "the county", "" }, new[] { "", "", "in June", "" }, new[] { "Maples", "John Rivers", "", "215" }
        };
        double[] left = { 76, 140, 210, 280 }, rules = { 712, 696, 668, 654, 626, 611 };
        var content = new StringBuilder(NarrowSpaces);
        foreach (double y in rules) Fill(content, 72, y, 278, 0.5);
        for (int row = 1; row < rules.Length; row++) for (int cell = 1; cell < 4; cell++) Fill(content, left[cell] - 4, rules[row] + 4, 0.5, rules[row - 1] - rules[row] - 8);
        for (int line = 0; line < lines.Length; line++) for (int cell = 0; cell < 4; cell++) if (lines[line][cell].Length > 0) Text(content, left[cell], 700 - line * 14, lines[line][cell]);

        Assert.Equal(new[] { lines[0], new[] { "Roses", "Anna Brook", "the town in May", "1,250" }, lines[3], new[] { "Ferns", "", "the county in June", "" }, lines[6] }, Rows(content));
    }

    [Fact]
    public void WrappedTextBehindTheNumbersStaysInItsRow() {
        (string Numbers, string[] Text)[] rows = {
            ("0 3 12", new[] { "Roses planted in the first year" }), ("0 5 40", new[] { "Herbs for the kitchen of the school" }),
            ("1 2 11", new[] { "Ferns moved from the old garden and", "planted again beside the wall, where", "the ground stays wet in the summer and", "the sun comes late in the evening,", "also in the winter" }),
            ("1 4 15", new[] { "Maples in the shade of the", "wall" }), ("2 7 96", new[] { "Lilies near the pond" }), ("2 8 18", new[] { "Beeches along the road to the", "gate" })
        };
        var content = new StringBuilder();
        double y = 700;
        foreach ((string numbers, string[] text) in rows) {
            for (int line = 0; line < text.Length; line++, y -= 11) Text(content, 76, y, (line == 0 ? "  " + numbers.Replace(" ", "     ") : string.Empty).PadRight(20) + text[line]);
        }

        Assert.Equal(rows.Select(static row => row.Numbers.Split(' ').Append(string.Join(" ", row.Text)).ToArray()), Rows(content));
    }

    [Fact]
    public void YearsThatGoOnInTheTextBehindTheNumbersStayInTheirCell() {
        string[] lines = { "Roses     12     43     74     Planted beside the wall", "Herbs     19     50     81     Counted by the school in", "", "Ferns     26     57     88     Moved to the old garden", "Maples    33     64     95     Cut in the spring" };
        var content = new StringBuilder();
        for (int line = 0; line < lines.Length; line++) Text(content, 76, 700 - line * 11, lines[line]);
        content.Append(NarrowSpaces);
        Text(content, 76 + 31 * 5.4, 678, "2021 2022 2023");

        Assert.Contains(Rows(content), static row => row[0] == "Herbs" && row[row.Count - 1].EndsWith("Counted by the school in 2021 2022 2023", StringComparison.Ordinal));
    }

    [Fact]
    public void ColumnsWithFewValuesFarBesideTheOthersStayColumns() {
        string[] lines = { "Roses     12     43     74", "Herbs     19     50     81                 105     238", "Ferns     26     57     88", "Maples    33     64     95                 117     246", "Lilies    40     71     99" };
        var content = new StringBuilder();
        for (int line = 0; line < lines.Length; line++) Text(content, 76, 700 - line * 14, lines[line]);

        IReadOnlyList<string>[] rows = Rows(content);

        Assert.Equal(new[] { "Herbs", "19", "50", "81", "105", "238" }, rows[1]);
        Assert.All(rows, static row => Assert.Equal(6, row.Count));
    }

    [Theory]
    [InlineData("Roses     12     43     74", "Herbs     19     50     81        Barn     105     238", "Ferns     26     57     88", "Maples    33     64     95        Hall     117     246", "Lilies    40     71     99")]
    [InlineData("Roses     12     43     74", "Herbs     19     50     81                 105     238", "Ferns     26     57     88        Barn", "Maples    33     64     95                 117     246", "Lilies    40     71     99")]
    public void ValuesWithLabelsOfTheirOwnBesideATableAreNoColumnsOfIt(params string[] lines) {
        var content = new StringBuilder();
        for (int line = 0; line < lines.Length; line++) Text(content, 76, 700 - line * 14, lines[line]);

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        string[][] expected = lines.Select(static line => line.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Take(4).ToArray()).ToArray();
        PdfLogicalTable main = Assert.Single(tables, static table => table.Rows.Any(static row => row[0] == "Herbs"));
        Assert.Equal(expected, main.Rows.Select(static row => row.Take(4).ToArray()));
        Assert.DoesNotContain(main.Rows, static row => row.Contains("105"));
    }

    [Theory]
    [InlineData("Signal|State|Notes", "Gate|Open|after the bell", "Lamp|Dark|until the evening", "Bell|Loud|at noon")]
    [InlineData("Name|Qty", "Roses|12", "Herbs|7", "Ferns|31")]
    public void TablesWithTheSameNamesStayApart(params string[] texts) {
        string[][] rows = texts.Select(static text => text.Split('|')).ToArray();
        var content = new StringBuilder(NarrowSpaces);
        for (int table = 0; table < 3; table++) {
            double top = 700 - table * 78;
            Text(content, 76, top, "Table " + (table + 1) + " Lamps of the gate");
            for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < rows[row].Length; cell++) Text(content, rows[row].Length == 2 ? 76 + cell * 224 : new[] { 76D, 180D, 280D }[cell], top - 16 - row * 14, rows[row][cell]);
        }

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        Assert.Equal(3, tables.Count);
        Assert.All(tables, table => Assert.Equal(rows, table.Rows));
    }

    [Fact]
    public void TextThatEndsJustBeforeAListOfAmountsIsNoLineOfIt() {
        string[][] rows = { new[] { "Barn", "$210.00" }, new[] { "Hall", "$90.00" }, new[] { "Carts", "$35.00" }, new[] { "Everything", "$335.00" } };
        var content = new StringBuilder(NarrowSpaces);
        for (int row = 0; row < rows.Length; row++) {
            Text(content, 250, 700 - row * 20, rows[row][0]);
            Text(content, 480 - rows[row][1].Length * 5.4, 700 - row * 20, rows[row][1]);
            if (row < 3) Text(content, 100, 690 - row * 20, "pricesholdfor awholeday yes");
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void ARowWithoutItsNameKeepsTheNamesOfTheOthers() {
        string[][] rows = { new[] { "Roses in the old garden", "12", "340", "9" }, new[] { "", "7", "215", "4" }, new[] { "Herbs for the school kitchen", "31", "128", "6" } };
        var content = new StringBuilder(NarrowSpaces);
        for (int row = 0; row < rows.Length; row++) {
            if (rows[row][0].Length > 0) Text(content, 76, 700 - row * 12, rows[row][0]);
            Text(content, 300 - rows[row][1].Length * 5.4, 700 - row * 12, rows[row][1]);
            Text(content, 380 - rows[row][2].Length * 5.4, 700 - row * 12, rows[row][2]);
            Text(content, 440, 700 - row * 12, rows[row][3]);
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void TaggedTablesBesideEachOtherStayApart() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Publisher.Tests", "Fixtures", "NativeComparison", "TableLabelShortParagraphs", "native-tablelabelshortparagraphs.pdf");

        Assert.Equal(6, ReadTables(File.ReadAllBytes(path)).Count);
    }

    [Fact]
    public void TwoRuledTablesWithProseBetweenThemStayApart() {
        string[][] left = { new[] { "Costs", "2022", "2021" }, new[] { "Seeds", "952", "328" }, new[] { "Tools", "364", "744" }, new[] { "Water", "922", "736" }, new[] { "Total", "2,238", "1,808" } };
        string[][] right = { new[] { "People", "2022", "2021" }, new[] { "Helpers", "34", "28" }, new[] { "Guests", "539", "440" }, new[] { "Staff", "72", "61" }, new[] { "All", "645", "529" } };
        var content = new StringBuilder();
        foreach (double x in new[] { 40D, 400D }) foreach (double y in new[] { 694D, 634D }) Fill(content, x, y, 160, 0.5);
        for (int row = 0; row < left.Length; row++) {
            double y = 700 - row * 15;
            Table(40, left[row], y);
            Table(400, right[row], y);
            Text(content, 216, y, "The gardens were open all year.");
        }

        PdfLogicalPage page = Assert.Single(Read(content.ToString()));

        Assert.Equal(new[] { 3, 3 }, page.Tables.Select(static table => table.Columns.Count));
        Assert.Equal(new[] { "Costs", "People" }, page.Tables.Select(static table => table.Rows[0][0]).OrderBy(static name => name, StringComparer.Ordinal));

        void Table(double x, string[] cells, double y) {
            Text(content, x, y, cells[0]);
            for (int cell = 1; cell < 3; cell++) Text(content, x + 40 + cell * 60 - cells[cell].Length * 5.4, y, cells[cell]);
        }
    }

    [Fact]
    public void BarChartsBesideEachOtherAreNoTable() {
        string[] names = { "Roses", "Herbs", "Ferns", "Maples", "Birches" };
        var content = new StringBuilder();
        for (int row = 0; row < names.Length; row++) {
            double y = 700 - row * 14;
            foreach ((double x, int value) in new[] { (76D, 12 + row * 9), (330D, 20 + row * 17) }) {
                Text(content, x, y, names[row]);
                content.Append("0.2 0.6 0.3 rg ");
                Fill(content, x + 60, y - 1, value * 1.6, 8);
                content.Append("0 g ");
                Text(content, x + 60 + value * 1.6 - 12, y, value.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
        }

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Theory]
    [InlineData("0 10 20 30 40 50", "5 10 15 20 25 30", 0)]
    [InlineData("0 10 20 30 40 I.19 III.19 Wages", "5 10 15 20 25 05.22 07.22 Guests", 0)]
    [InlineData("12 July, two days", "31 May, one day", 1)]
    [InlineData("A: 10 20 30 40 50 mg", "B: 5 10 15 20 25 mg", 1)]
    public void TaggedTableOfChartsBesideEachOtherIsLayout(string first, string second, int tables) {
        using var created = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }.EnableTaggedPdfCatalogMarkers());
        string[][] rows = { new[] { "Harvest of roses", "Harvest of herbs" }, new[] { first, second } };
        created.Canvas(canvas => AddTaggedTable(canvas, rows));

        Assert.Equal(tables, ReadTables(created.ToBytes()).Count);
    }

    [Fact]
    public void HeadingsOfGroupsOfColumnsAreRowsAboveTheNames() {
        string[][] rows = {
            new[] { "", "North", "", "", "", "South", "", "", "" }, new[] { "", "2024", "", "2025", "", "2024", "", "2025", "" },
            new[] { "Age group", "Guests", "Share", "Guests", "Share", "Guests", "Share", "Guests", "Share" },
            new[] { "Under 10", "120", "1.25", "134", "1.31", "98", "0.84", "101", "0.92" }, new[] { "10 to 19", "215", "2.40", "220", "2.52", "187", "1.66", "190", "1.71" },
            new[] { "20 to 39", "342", "3.15", "351", "3.28", "276", "2.43", "281", "2.50" }, new[] { "40 and over", "405", "4.02", "412", "4.11", "333", "3.05", "340", "3.12" }
        };
        var content = new StringBuilder(NarrowSpaces);
        for (int row = 0; row < rows.Length; row++) {
            double y = 700 - row * 13;
            if (row == 2) { Text(content, 72, y + 13, "Age"); Text(content, 72, y, "group"); } else if (row > 2) Text(content, 72, y, rows[row][0]);
            for (int cell = 1; cell < 9; cell++) {
                string text = rows[row][cell];
                double right = 130 + cell * 52, middle = right - 16 + (row == 0 ? 78 : row == 1 ? 26 : 0);
                if (text.Length > 0) Text(content, row < 2 ? middle - text.Length * 2.7 : right - text.Length * 5.4, y, text);
            }
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void CaptionOverTwoGroupHeadingsIsNoPartOfThem() {
        string[][] rows = {
            new[] { "", "North", "", "South", "" }, new[] { "Age group", "Guests", "Share", "Guests", "Share" },
            new[] { "Under 10", "120", "1.25", "134", "1.31" }, new[] { "10 to 19", "215", "2.40", "220", "2.52" }, new[] { "20 to 39", "342", "3.15", "351", "3.28" }, new[] { "40 and over", "405", "4.02", "412", "4.11" }
        };
        var content = new StringBuilder(NarrowSpaces);
        Text(content, 170, 711, "Guests of both gardens");
        for (int row = 0; row < rows.Length; row++) {
            if (rows[row][0].Length > 0) Text(content, 72, 700 - row * 13, rows[row][0]);
            for (int cell = 1; cell < 5; cell++) {
                string text = rows[row][cell];
                double right = 130 + cell * 52;
                if (text.Length > 0) Text(content, row == 0 ? right + 10 - text.Length * 2.7 : right - text.Length * 5.4, 700 - row * 13, text);
            }
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void RowOfMissingValuesThatComesAgainStartsNoTable() {
        string[][] rows = {
            new[] { "Pending", "N/A", "N/A", "N/A" }, new[] { "Roses", "12", "14", "19" }, new[] { "Herbs", "31", "25", "27" }, new[] { "Ferns", "42", "45", "48" },
            new[] { "Pending", "N/A", "N/A", "N/A" }, new[] { "Maples", "17", "18", "11" }, new[] { "Lilies", "23", "29", "22" }, new[] { "Tulips", "35", "33", "38" }
        };
        var content = new StringBuilder(NarrowSpaces);
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 4; cell++) Text(content, cell == 0 ? 72 : 180 + cell * 70, 700 - row * 14 - (row > 3 ? 12 : 0), rows[row][cell]);

        Assert.Single(Assert.Single(Read(content.ToString())).Tables);
    }

    [Fact]
    public void HighestOfThreeHeadingLevelsCanHaveTwoLines() {
        var content = new StringBuilder(NarrowSpaces);
        string[] places = { "Gardens of", "Meadows of" };
        for (int place = 0; place < 2; place++) { Middle(1 + place * 8, 8, 736, places[place]); Middle(1 + place * 8, 8, 726, "the town"); }
        for (int half = 0; half < 4; half++) Middle(1 + half * 4, 4, 713, half % 2 == 0 ? "Spring" : "Autumn");
        for (int year = 0; year < 8; year++) Middle(1 + year * 2, 2, 700, year % 2 == 0 ? "2024" : "2025");
        Text(content, 30, 687, "Age");
        for (int cell = 1; cell < 17; cell++) Text(content, Right(cell) - 16.2, 687, cell % 2 == 1 ? "Men" : "Boy");
        for (int row = 0; row < 5; row++) {
            Text(content, 30, 674 - row * 13, "Age " + (char)('A' + row));
            for (int cell = 1; cell < 17; cell++) Text(content, Right(cell) - 16.2, 674 - row * 13, (100 + row * 37 + cell * 11).ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        IReadOnlyList<string>[] table = Rows(content);

        Assert.Equal(new[] { "Gardens of the town", "Meadows of the town" }, table[0].Where(static cell => cell.Length > 0));
        Assert.Equal(new[] { "Spring", "Autumn", "Spring", "Autumn" }, table[1].Where(static cell => cell.Length > 0));

        static double Right(int cell) => 70 + cell * 30;
        void Middle(int first, int count, double y, string text) => Text(content, (Right(first) - 16.2 + Right(first + count - 1)) / 2 - text.Length * 2.7, y, text);
    }

    [Fact]
    public void RuleAboveAHeadingTellsItsColumns() {
        string[][] rows = {
            new[] { "", "", "", "2025/24", "" }, new[] { "", "2025", "2024", "Amount", "Percent" },
            new[] { "Seeds", "2,980", "2,697", "283", "10.5" }, new[] { "Tools", "1,420", "1,301", "119", "9.1" }, new[] { "Water", "3,115", "2,988", "127", "4.3" }, new[] { "Paper", "845", "790", "55", "7.0" }
        };
        var content = new StringBuilder(NarrowSpaces);
        Fill(content, 330, 710, 134, 0.5);
        for (int row = 0; row < rows.Length; row++) {
            double y = 700 - row * 14, left = row == 0 ? 180 : 72;
            Fill(content, left, y - 4, 464 - left, 0.5);
            if (rows[row][0].Length > 0) Text(content, 72, y, rows[row][0]);
            for (int cell = 1; cell < 5; cell++) if (rows[row][cell].Length > 0) Text(content, (row == 0 ? 460 : 160 + cell * 75) - rows[row][cell].Length * 5.4, y, rows[row][cell]);
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void HeadingWithANameOfTwoLinesComesAgainForTheNextTable() {
        string[][] first = { new[] { "12", "Roses and herbs", "10.7" }, new[] { "21", "Tools for the garden", "8.7" }, new[] { "17", "Paper and ink", "5.9" }, new[] { "25", "Lamps of the gate", "5.6" } };
        string[][] second = { new[] { "14", "Coats for the winter", "-7.9" }, new[] { "19", "Oil for the lamps", "-3.8" }, new[] { "20", "Carts and wheels", "-0.3" }, new[] { "22", "Ropes and nets", "-0.2" } };
        var content = new StringBuilder(NarrowSpaces);
        double y = 700;
        foreach (string[][] rows in new[] { first, second }) {
            foreach (double rule in new[] { y + 14, y - 12, y - 92 }) Fill(content, 72, rule, 458, 0.5);
            Text(content, 470, y + 4, "Change"); Text(content, 80, y - 2, "Code"); Text(content, 290, y - 2, "Trade"); Text(content, 478, y - 8, "\\(%\\)");
            for (int row = 0; row < rows.Length; row++) {
                double line = y - 25 - row * 20;
                Text(content, 92, line, rows[row][0]); Text(content, 124, line, rows[row][1]); Text(content, 483, line, rows[row][2]);
            }
            if (y == 700) {
                Text(content, 72, 585, "The prices of the second year fell in most of the trades of the town, as the next");
                Text(content, 72, 571, "table shows:");
            }
            y -= 167;
        }

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        string[] names = { "Code", "Trade", "Change (%)" };
        Assert.Equal(2, tables.Count);
        Assert.Equal(new[] { names }.Concat(first), tables[0].Rows);
        Assert.Equal(new[] { names }.Concat(second), tables[1].Rows);
    }

    [Theory]
    [InlineData(13, 2)]
    [InlineData(30, 2)]
    [InlineData(30, 3)]
    [InlineData(30, 4)]
    public void NamesThatComeAgainBelowALargerGapStartATable(int gap, int columns) {
        string[][] first = { new[] { "Name", "Qty", "Opened", "Price" }, new[] { "Roses", "12", "1998", "3.50" }, new[] { "Herbs", "7", "2003", "1.20" }, new[] { "Ferns", "31", "2011", "7.75" } };
        string[][] second = { first[0], new[] { "Maples", "4", "2015", "2.50" }, new[] { "Lilies", "18", "1987", "9.20" }, new[] { "Tulips", "9", "1990", "4.75" } };
        string[][][] expected = new[] { first, second }.Select(table => table.Select(row => row.Take(columns).ToArray()).ToArray()).ToArray();
        var content = new StringBuilder(NarrowSpaces);
        for (int table = 0; table < 2; table++) for (int row = 0; row < 4; row++) for (int cell = 0; cell < columns; cell++)
            Text(content, 76 + cell * 110, 700 - row * 13 - table * (39 + gap), expected[table][row][cell]);

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        // At the distance of the rows the names only come again inside one table.
        Assert.Equal(gap == 13 ? 1 : 2, tables.Count);
        Assert.Equal(expected.SelectMany(static table => table), tables.SelectMany(static table => table.Rows));
    }

    [Theory]
    [InlineData(30)]
    [InlineData(38)]
    public void NamesAndUnitsFarAboveTheRowsAreTheHeader(int gap) {
        string[][] amounts = { new[] { "Roses", "1998", "12,500", "31.4" }, new[] { "Herbs", "2003", "740", "2.6" }, new[] { "Ferns", "2011", "1,510", "5.9" }, new[] { "Maples", "2015", "20,215", "23.5" } };
        string[][] keepers = { new[] { "Roses", "Anna Brook", "125" }, new[] { "Herbs", "Paul Field", "740" }, new[] { "Ferns", "Mary Stone", "151" }, new[] { "Maples", "John Rivers", "215" } };

        Check(amounts, new[] { "Garden", "Opened", "Visitors", "Income" }, new[] { "", "(year)", "(people)", "(crowns)" });
        Check(keepers, new[] { "Garden", "Keeper", "Visitors" }, new[] { "", "(name)", "(people)" });

        void Check(string[][] rows, string[] names, string[] units) {
            var content = new StringBuilder(NarrowSpaces);
            for (int cell = 0; cell < names.Length; cell++) {
                Text(content, 76 + cell * 110, 700, names[cell]);
                if (units[cell].Length > 0) Text(content, 76 + cell * 110, 689, units[cell].Replace("(", "\\(").Replace(")", "\\)"));
                for (int row = 0; row < rows.Length; row++) Text(content, 76 + cell * 110, 689 - gap - row * 14, rows[row][cell]);
            }

            string[] header = names.Zip(units, static (name, unit) => unit.Length == 0 ? name : name + " " + unit).ToArray();
            Assert.Equal(new[] { header }.Concat(rows), Rows(content));
        }
    }

    private static void AddTaggedTable(PdfPageCanvas canvas, string[][] rows) => canvas.Structure(PdfCanvasStructureRole.Table, table => {
        for (int row = 0; row < rows.Length; row++) {
            string[] cells = rows[row];
            double y = 80 + row * 20;
            table.Structure(PdfCanvasStructureRole.TableRow, line => {
                for (int cell = 0; cell < cells.Length; cell++) {
                    string text = cells[cell];
                    double x = 40 + cell * 200;
                    line.Structure(PdfCanvasStructureRole.TableCell, place => place.Text(text, OfficeLength.Points(x), OfficeLength.Points(y), OfficeLength.Points(180), OfficeLength.Points(16)));
                }
            });
        }
    });

    private static List<PdfLogicalTable> ReadTables(byte[] bytes) {
        using var document = PdfDocument.Load(bytes);
        return document.Read(new PdfLoadOptions { Profile = PdfReadProfile.Structured }).Pages.SelectMany(static page => page.Tables).ToList();
    }

    // Ordinary spaces are narrower than those of a typewriter.
    private const string NarrowSpaces = "-2 Tw ";

    private static readonly string[][] Shares = {
        new[] { "Fields", "0.85", "1.20", "3.47" }, new[] { "Woods", "2.31", "4.08", "5.16" }, new[] { "Lakes", "1.74", "6.92", "7.05" }, new[] { "Towns", "3.66", "2.15", "4.83" }
    };

    private static IReadOnlyList<string>[] Rows(StringBuilder content) =>
        Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.ToArray();
}
