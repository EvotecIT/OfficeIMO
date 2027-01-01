using System.Text;
using OfficeIMO.Pdf;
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
                Text(content, 200 + cell * 60, 700 - row * 12, parts[0]);
                Text(content, 206.5 + cell * 60, 700 - row * 12, ".");
                Text(content, 213 + cell * 60, 700 - row * 12, parts[1]);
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
        var content = new StringBuilder();
        foreach (double y in new[] { 740D, 694D, 600D }) Fill(content, 72, y, 468, 0.5);
        Text(content, 72, 725, "Table 4 Visitors of the four gardens in the last two years");
        for (int row = 0; row < Gardens.Length; row++) Row(content, 700 - row * 15, Gardens[row]);
        Text(content, 72, 607, "Source: counts at the gates, without guests of the yearly fair");

        Assert.Equal(Gardens, Rows(content));
    }

    [Fact]
    public void DividersThatLeaveCellsOpenShowTheColumnsOfARuledTable() {
        var content = new StringBuilder();
        foreach (double y in new[] { 712D, 694D, 630D }) Fill(content, 72, y, 468, 0.5);
        for (int row = 0; row < Gardens.Length; row++) {
            Row(content, 700 - row * 15, Gardens[row]);
            // Short strokes beside the text of each row, which meet no rule.
            foreach (double x in new[] { 220D, 385D }) Fill(content, x, 697 - row * 15, 0.5, 9);
        }

        Assert.Equal(Gardens, Rows(content));
    }

    [Fact]
    public void GroupHeadingsAndTotalsStayInATableWithoutRules() {
        string[][] rows = {
            new[] { "Fields", "1,250", "1,125" }, new[] { "Woods", "740", "698" }, new[] { "Lakes", "510", "427" }, new[] { "All land", "2,500", "2,250" },
            new[] { "Buildings:", "", "" }, new[] { "Barns", "210", "202" }, new[] { "Halls", "90", "85" }, new[] { "All buildings", "300", "287" },
            new[] { "Vehicles:", "", "" }, new[] { "Carts", "35", "31" }, new[] { "Everything", "2,835", "2,568" }
        };
        var content = new StringBuilder();
        double y = 700;
        foreach (string[] row in rows) {
            // The groups stand further apart than the rows.
            y -= row[1].Length == 0 ? 22 : 12;
            Text(content, 76, y, row[0]);
            for (int cell = 1; cell < 3; cell++) Text(content, 300 + cell * 90 - row[cell].Length * 5.4, y, row[cell]);
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void WrappedEntriesWithAnAmountAreAList() {
        var content = new StringBuilder();
        // Ordinary spaces are narrower than those of a typewriter.
        content.Append("-2 Tw ");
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
                foreach (string part in rows[row][cell].Split(' ').Reverse()) {
                    x -= part.Length * 5.4;
                    Text(content, x, 700 - row * 12, part);
                    x -= 2;
                }
            }
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void NoteBelowTheRowsOfNumbersIsNoRow() {
        var content = new StringBuilder();
        for (int row = 0; row < Shares.Length; row++) {
            Text(content, 76, 700 - row * 12, Shares[row][0]);
            for (int cell = 1; cell < 4; cell++) Text(content, 120 + cell * 60, 700 - row * 12, Shares[row][cell]);
        }
        Text(content, 76, 652, "1 Counted at the gates, with guests of the yearly fair");

        Assert.Equal(Shares, Rows(content));
    }

    [Fact]
    public void StackedPartsOfAFormulaAreNoTable() {
        var content = new StringBuilder();
        for (int line = 0; line < 4; line++) {
            Text(content, 200, 700 - line * 3, line % 2 == 0 ? "x" : "y");
            Text(content, 240 + line * 2, 700 - line * 3, line % 2 == 0 ? "a" : "b");
        }

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Fact]
    public void ParagraphsInClosedCellsBetweenRulesAreOneRow() {
        string[][] rows = {
            new[] { "Task", "What to do", "Reference" },
            new[] { "Water the", "Use the rain of the tank first and", "Guide 4-12" }, new[] { "gardens", "keep a tenth of it for the ferns,", "Guide 5-07" }, new[] { "", "which need it in the evening too.", "Guide 6-31" },
            new[] { "Sweep the", "Start at the gate, then follow the", "Guide 4-15" }, new[] { "paths", "wall around the roses to the barn", "Guide 7-02" }, new[] { "", "and put the leaves on the heap.", "Guide 7-09" }
        };
        var content = new StringBuilder();
        foreach (double y in new[] { 712D, 694D, 656D, 618D }) Fill(content, 72, y, 375, 0.5);
        foreach (double x in new[] { 165D, 355D }) Fill(content, x, 618, 0.5, 94);
        for (int row = 0; row < rows.Length; row++) {
            double y = row == 0 ? 700 : 684 - (row - 1) * 11 - (row > 3 ? 5 : 0);
            double[] x = { 76, 170, 360 };
            for (int cell = 0; cell < 3; cell++) if (rows[row][cell].Length > 0) Text(content, x[cell], y, rows[row][cell]);
        }

        IReadOnlyList<string>[] read = Rows(content);

        Assert.Equal(new[] { "Task", "Water the gardens", "Sweep the paths" }, read.Select(static row => row[0]));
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
    public void ShortEntriesInClosedCellsBetweenRulesAreRows() {
        string[][] rows = {
            new[] { "Hall", "Opened", "Reference" },
            new[] { "Oak", "July 2009", "A/2009/16" }, new[] { "Elm", "May 2011", "A/2011/17" }, new[] { "Ash", "June 2010", "A/2010/05" },
            new[] { "Fir", "May 2014", "A/2014/45" }, new[] { "Yew", "July 2015", "A/2020/09" }, new[] { "Box", "June 2016", "A/2016/16" }
        };
        var content = new StringBuilder();
        foreach (double y in new[] { 712D, 694D, 656D, 618D }) Fill(content, 72, y, 168, 0.5);
        foreach (double x in new[] { 120D, 180D }) Fill(content, x, 618, 0.5, 94);
        for (int row = 0; row < rows.Length; row++) {
            double y = row == 0 ? 700 : 684 - (row - 1) * 11 - (row > 3 ? 5 : 0);
            for (int cell = 0; cell < 3; cell++) Text(content, new[] { 76D, 124D, 184D }[cell], y, rows[row][cell]);
        }

        Assert.Equal(rows, Rows(content));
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
    [InlineData("12 July, two days", "31 May, one day", 1)]
    public void TaggedTableOfChartsBesideEachOtherIsLayout(string first, string second, int tables) {
        using var created = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }.EnableTaggedPdfCatalogMarkers());
        string[][] rows = { new[] { "Harvest of roses", "Harvest of herbs" }, new[] { first, second } };
        created.Canvas(canvas => canvas.Structure(PdfCanvasStructureRole.Table, table => {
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
        }));
        using var document = PdfDocument.Load(created.ToBytes());

        PdfDocumentReadResult read = document.Read(new PdfLoadOptions { Profile = PdfReadProfile.Structured });

        Assert.Equal(tables, read.Pages.Sum(static page => page.Tables.Count));
    }

    private static readonly string[][] Shares = {
        new[] { "Fields", "0.85", "1.20", "3.47" }, new[] { "Woods", "2.31", "4.08", "5.16" }, new[] { "Lakes", "1.74", "6.92", "7.05" }, new[] { "Towns", "3.66", "2.15", "4.83" }
    };

    private static readonly string[][] Gardens = {
        new[] { "Garden", "Last year", "This year" }, new[] { "Roses", "1,250", "1,125" }, new[] { "Herbs", "740", "698" }, new[] { "Ferns", "510", "427" }, new[] { "Maples", "215", "302" }
    };

    private static IReadOnlyList<string>[] Rows(StringBuilder content) =>
        Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.ToArray();
}
