using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

/// <summary>Aligned text that is a table, and aligned text around it that is not.</summary>
public sealed partial class PdfTextTableBoundaryTests {
    private static readonly string[] Body = {
        "The office received the request and checked it against the terms that both", "sides agreed on before the work began. It then passed the figures on to the",
        "people who had asked for them, and kept a copy of every page for its records.", "Nothing else was changed during this time, and no further questions were left."
    };

    [Fact]
    public void HeaderRepeatedOnEveryPageIsNoTable() {
        string[] pages = Enumerable.Range(1, 4).Select(page => {
            var content = new StringBuilder();
            foreach ((double y, string[] cells) in new[] { (750D, new[] { "Study 17", "Working plan", "Version 2" }), (739D, new[] { "Office", "Second part", "Final text" }) })
                for (int cell = 0; cell < 3; cell++) Text(content, 72 + cell * 180, y, cells[cell]);
            for (int line = 0; line < Body.Length; line++) Text(content, 72, 650 - line * 12 - page, Body[line]);
            return content.ToString();
        }).ToArray();

        Assert.All(Read(pages), page => {
            Assert.Empty(page.Tables);
            Assert.Contains(page.Headers, block => block.Text.Contains("Working plan"));
        });
    }

    [Fact]
    public void SmallTableOnBothCopiesOfAPageStaysATable() {
        string content = Contacts("12", "555", "14", "556");

        Assert.All(Read(content, content), page => Assert.Single(page.Tables));
        // A page without the table does not make it a header either.
        Assert.Equal(new[] { 1, 1, 0 }, Read(content, content, Paragraph()).Select(page => page.Tables.Count));
        // Values that change between pages are the table's own.
        Assert.All(Read(content, content, Contacts("18", "700", "20", "800")), page => Assert.Single(page.Tables));

        static string Contacts(params string[] values) {
            var content = new StringBuilder();
            string[][] rows = { new[] { "Name", "Room", "Phone" }, new[] { "Ann", values[0], values[1] }, new[] { "Bob", values[2], values[3] } };
            for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++) Text(content, 72 + cell * 180, 750 - row * 14, rows[row][cell]);
            for (int line = 0; line < Body.Length; line++) Text(content, 72, 650 - line * 12, Body[line]);
            return content.ToString();
        }
    }

    [Fact]
    public void LongRepeatedTableWithAnotherLastValueStaysATable() {
        string content = Page("555"), changed = Page("700");

        Assert.All(Read(content, content, changed), page => Assert.Single(page.Tables));

        static string Page(string last) {
            var content = new StringBuilder();
            const int rows = 9;
            for (int row = 0; row < rows; row++) {
                Text(content, 72, 780 - row * 11, row == 0 ? "Name of the member" : "Member of the group " + (char)('A' + row));
                Text(content, 252, 780 - row * 11, row == 0 ? "Room" : "Building " + (char)('K' + row));
                Text(content, 432, 780 - row * 11, row == 0 ? "Phone" : row == rows - 1 ? last : "55" + row);
            }
            for (int line = 0; line < Body.Length; line++) Text(content, 72, 620 - line * 12, Body[line]);
            return content.ToString();
        }
    }

    [Fact]
    public void RepeatedTableInADrawnGridStaysATable() {
        var content = new StringBuilder();
        string[][] rows = { new[] { "Name", "Room", "Phone" }, new[] { "Ann", "12", "555" }, new[] { "Bob", "14", "556" } };
        for (int line = 0; line <= 3; line++) {
            content.Append(FormattableString.Invariant($"68 {764 - line * 14} m 548 {764 - line * 14} l S\n"));
            content.Append(FormattableString.Invariant($"{68 + line * 160} 764 m {68 + line * 160} 722 l S\n"));
        }
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++) Text(content, 72 + cell * 160, 754 - row * 14, rows[row][cell]);
        for (int line = 0; line < Body.Length; line++) Text(content, 72, 650 - line * 12, Body[line]);

        Assert.All(Read(content.ToString(), content.ToString(), content.ToString()), page => Assert.Single(page.Tables));
    }

    [Fact]
    public void FigureAloneInItsRowStaysARow() {
        string[][] rows = { new[] { "Item", "First", "Second" }, new[] { "Paper", "120", "200" }, new[] { "Ink", "130", "210" }, new[] { "Tape", "140", "220" }, new[] { "", "", "630" } };
        double[] y = { 700, 684, 668, 652, 639 };
        var content = new StringBuilder();
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++)
            if (rows[row][cell].Length > 0) Text(content, 72 + cell * 120, y[row], rows[row][cell]);

        Assert.Equal(rows, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(row => row.ToArray()));
    }

    [Fact]
    public void FiguresBelowADrawnGridStayInItsTable() {
        string[][] rows = { new[] { "Item", "First", "Second" }, new[] { "Paper", "120", "200" }, new[] { "Ink", "130", "210" }, new[] { "Tape", "140", "220" }, new[] { "", "", "630" }, new[] { "", "", "126" } };
        var content = new StringBuilder();
        for (int line = 0; line <= 4; line++) content.Append(FormattableString.Invariant($"68 {711 - line * 16} m 428 {711 - line * 16} l S\n"));
        for (int line = 0; line <= 3; line++) content.Append(FormattableString.Invariant($"{68 + line * 120} 711 m {68 + line * 120} 647 l S\n"));
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++)
            if (rows[row][cell].Length > 0) Text(content, 72 + cell * 120, 700 - row * 16, rows[row][cell]);

        Assert.Equal(rows, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(row => row.ToArray()));
    }

    [Theory]
    [InlineData("/F1 9 Tf 1 0 0 1")]
    [InlineData("/F1 1 Tf 9 0 0 9")]
    public void ShadowOfATextIsReadOnce(string font) {
        string content = string.Concat(new[] { 72D, 72.5D }.Select(x => FormattableString.Invariant($"BT {font} {x} 700 Tm (foo) Tj ET\n")));

        Assert.Equal("foo", PdfReadDocument.Open(Build(content)).ExtractText().Trim());
    }

    [Theory]
    [InlineData("Version 2 of the plan", "Page 4", "Final text", false)]
    // The last rows of a table that began on the page before.
    [InlineData("12,450", "980", "7", true)]
    // A short table with a title above its figures.
    [InlineData("Amount", "12,450", "980", true)]
    public void TitleBesideRightAlignedTextAtTheTopOfThePageIsNoTable(string first, string second, string third, bool isTable) {
        var content = new StringBuilder();
        double right = 72 + Body.Max(line => line.Length) * 5.4;
        Text(content, 72, 750, "Plan of the work"); Text(content, right - first.Length * 5.4, 750, first);
        Text(content, 72, 739, "Office copy"); Text(content, right - second.Length * 5.4, 739, second);
        Text(content, 72, 728, "Third part"); Text(content, right - third.Length * 5.4, 728, third);
        for (int line = 0; line < Body.Length; line++) Text(content, 72, 650 - line * 12, Body[line]);

        Assert.Equal(isTable ? 1 : 0, Assert.Single(Read(content.ToString())).Tables.Count);
    }

    [Theory]
    [InlineData("/F2", "/F2", 122, 0)]
    // Numbers with values in the font of the text.
    [InlineData("/F1", "/F1", 122, 1)]
    // Bold numbers whose values are not.
    [InlineData("/F2", "/F1", 122, 1)]
    [InlineData("/F2", "/F1", 222, 1)]
    public void BoldHeadingsAfterTheirSectionNumbersAreNoTable(string font, string titleFont, double titleX, int tables) {
        var content = new StringBuilder();
        string[][] rows = { new[] { "5.1", "Purpose" }, new[] { "5.2", "Scope of the work" }, new[] { "5.3", "Terms" } };
        for (int row = 0; row < rows.Length; row++) { Text(content, 72, 700 - row * 16, rows[row][0], font); Text(content, titleX, 700 - row * 16, rows[row][1], titleFont); }

        Assert.Equal(tables, Assert.Single(Read(content.ToString())).Tables.Count);
    }

    [Fact]
    public void ContentsInADrawnGridStayATable() {
        var content = new StringBuilder();
        double[] y = { 700, 680, 660, 640, 620 };
        string[][] rows = { new[] { "Contents", "Page" }, new[] { "1 Purpose", "3" }, new[] { "2 Scope", "5" }, new[] { "3 Terms", "8" } };
        foreach (double boundary in y) content.Append(FormattableString.Invariant($"72 {boundary} m 372 {boundary} l S\n"));
        foreach (double boundary in new[] { 72, 312, 372 }) content.Append(FormattableString.Invariant($"{boundary} 700 m {boundary} 620 l S\n"));
        for (int row = 0; row < rows.Length; row++) { Text(content, 76, y[row] - 14, rows[row][0]); Text(content, 316, y[row] - 14, rows[row][1]); }

        Assert.Equal(rows, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(row => row.ToArray()));
    }

    [Fact]
    public void ContentsBesideADrawnGridAreStillContents() {
        string[] titles = { "Purpose", "Scope", "Terms" };
        string[][] rows = { new[] { "Name", "Room" }, new[] { "Ann", "12" }, new[] { "Bob", "14" } };
        var content = new StringBuilder();
        for (int line = 0; line <= 3; line++) content.Append(FormattableString.Invariant($"340 {711 - line * 16} m 500 {711 - line * 16} l S\n"));
        foreach (double boundary in new[] { 340, 420, 500 }) content.Append(FormattableString.Invariant($"{boundary} 711 m {boundary} 663 l S\n"));
        for (int row = 0; row < 3; row++) {
            Text(content, 72, 700 - row * 16, titles[row] + " ........ " + (row + 2));
            Text(content, 344, 700 - row * 16, rows[row][0]); Text(content, 424, 700 - row * 16, rows[row][1]);
        }
        string[] pages = new[] { content.ToString() }.Concat(titles.Select(title => "BT /F2 18 Tf 1 0 0 1 72 720 Tm (" + title + ") Tj ET\n" + Paragraph())).ToArray();

        PdfLogicalPage page = Read(pages)[0];

        Assert.Equal(rows, Assert.Single(page.Tables).Rows.Select(row => row.ToArray()));
        Assert.Equal(3, page.ListItems.Count);
    }

    [Theory]
    [InlineData(true)]
    // Hidden text without a picture of the page shows a reader nothing.
    [InlineData(false)]
    public void HiddenTextOfAScannedPageGivesItsTable(bool scanned) {
        var content = new StringBuilder();
        if (scanned) content.Append("q 612 0 0 792 0 0 cm BI /W 1 /H 1 /CS /G /BPC 8 /F /AHx ID F0> EI Q\n");
        string[][] rows = { new[] { "Name", "Room", "Phone" }, new[] { "Ann", "12", "555" }, new[] { "Bob", "14", "556" }, new[] { "Cid", "16", "557" } };
        content.Append("3 Tr\n");
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++) Text(content, 72 + cell * 120, 700 - row * 16, rows[row][cell]);

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        Assert.Equal(scanned ? rows : Array.Empty<string[]>(), tables.SelectMany(table => table.Rows).Select(row => row.ToArray()));
    }

    [Fact]
    public void FontSizeSetByTheTextMatrixReadsLikeTheSizeOfTheFont() {
        string[][] rows = { new[] { "Name", "Room", "Phone" }, new[] { "Ann", "12", "555" }, new[] { "Bob", "14", "556" }, new[] { "Cid", "16", "557" } };
        var content = new StringBuilder();
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++)
            content.Append(FormattableString.Invariant($"BT /F1 1 Tf 9 0 0 9 {72 + cell * 120} {700 - row * 11} Tm ({rows[row][cell]}) Tj ET\n"));

        Assert.Equal(rows, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(row => row.ToArray()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LabelsWithSubscriptsStayTheHeaderOfTheirTable(bool turned) {
        string[][] rows = { new[] { "Age", "q", "l" }, new[] { "0-1", "0.0048", "100,000" }, new[] { "1-2", "0.0003", "99,520" }, new[] { "2-3", "0.0002", "99,490" }, new[] { "3-4", "0.0002", "99,468" } };
        var content = new StringBuilder();
        if (turned) content.Append("0 1 -1 0 792 0 cm\n");
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++)
            content.Append(FormattableString.Invariant($"BT /F1 1 Tf 9 0 0 9 {72 + cell * 120} {(row == 0 ? 700.3 : 690 - row * 10)} Tm ({rows[row][cell]}) Tj ET\n"));
        // Set at one point under a matrix that enlarges it, as many typesetters do.
        foreach (double x in new[] { 197.4, 317.4 }) content.Append(FormattableString.Invariant($"BT /F1 1 Tf 5.5 0 0 5.5 {x} 697.3 Tm (x) Tj ET\n"));

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(new[] { "Age", "qx", "lx" }, table.Rows[0].Select(cell => cell.Replace(" ", string.Empty)));
        Assert.Equal(rows.Length, table.Rows.Count);
    }

    [Fact]
    public void SectionHeadingsBetweenRowsStayInTheirTable() {
        string[][] rows = {
            new[] { "Group", "Count", "Share", "Range", "Rate" },
            new[] { "Sex", "", "", "", "" }, new[] { "Men", "120", "3.1", "1.2", "7.5" }, new[] { "Women", "134", "3.4", "1.3", "7.7" },
            new[] { "Level of education", "", "", "", "" }, new[] { "Less than high school", "152", "4.1", "1.5", "8.1" }, new[] { "High school", "161", "4.3", "1.6", "8.4" },
            new[] { "Region", "", "", "", "" }, new[] { "North", "172", "4.6", "1.8", "8.8" }, new[] { "South", "188", "4.9", "1.9", "9.2" }
        };
        var content = new StringBuilder();
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 5; cell++)
            if (rows[row][cell].Length > 0) Text(content, cell == 0 ? 72 : 180 + cell * 70, 700 - row * 13, rows[row][cell]);

        Assert.Equal(rows, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(row => row.ToArray()));
    }

    [Theory]
    // A rule under the header, one above the total and none between the rows of data, whose figures fill their cells.
    [InlineData(3, 1)]
    // No rule between the two columns of figures in each drawn one either.
    [InlineData(1, 2)]
    [InlineData(2, 2)]
    public void RowsWithoutRulesInADrawnBlockAreRows(int drawnColumns, int figuresInEach) {
        string[] names = { "Austria", "Belgium", "Cyprus", "Denmark", "Estonia", "Finland" };
        string Figure(int row, int column) => (108724 + row * 11371 + column * 2917).ToString("N0", CultureInfo.InvariantCulture);
        string[] Row(string label, int row) => new[] { label }.Concat(Enumerable.Range(0, drawnColumns * figuresInEach).Select(column => Figure(row, column))).ToArray();
        var rows = new List<string[]> { new[] { "Country" }.Concat(Enumerable.Range(0, drawnColumns * figuresInEach).Select(column => column % 2 == 0 ? "Male" : "Female")).ToArray() };
        for (int index = 0; index < names.Length; index++) rows.Add(Row(names[index], index));
        rows.Add(Row("Total", 8));

        double width = figuresInEach * 48;
        double[] rules = new[] { 68D }.Concat(Enumerable.Range(0, drawnColumns + 1).Select(column => 130 + column * width)).ToArray();
        var content = new StringBuilder();
        foreach (double y in new[] { 712D, 696, 618, 604 }) content.Append(FormattableString.Invariant($"{rules[0]} {y} m {rules[rules.Length - 1]} {y} l S\n"));
        foreach (double x in rules) content.Append(FormattableString.Invariant($"{x} 712 m {x} 604 l S\n"));
        for (int row = 0; row < rows.Count; row++) {
            double y = row == 0 ? 700 : row == rows.Count - 1 ? 607 : 698 - row * 12;
            for (int cell = 0; cell < rows[row].Length; cell++) Text(content, cell == 0 ? 70 : 84 + cell * 48, y, rows[row][cell]);
        }

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(rows, table.Rows.Select(row => row.ToArray()));
    }

    [Fact]
    public void DrawnGridsSideBySideAreAllTables() {
        string[] names = { "Spain", "Germany", "France", "Italy", "Greece" };
        var content = new StringBuilder();
        for (int grid = 0; grid < 3; grid++) {
            double left = 60 + grid * 170;
            // The captions and the notes of the grids share their lines.
            Text(content, left + 3, 716, "In " + (1990 + grid * 10).ToString(CultureInfo.InvariantCulture));
            Text(content, left + 3, 636, "Source " + (grid + 1).ToString(CultureInfo.InvariantCulture));
            for (int line = 0; line <= names.Length; line++) content.Append(FormattableString.Invariant($"{left} {711 - line * 12} m {left + 140} {711 - line * 12} l S\n"));
            foreach (double x in new[] { left, left + 90, left + 140 }) content.Append(FormattableString.Invariant($"{x} 711 m {x} {711 - names.Length * 12} l S\n"));
            for (int row = 0; row < names.Length; row++) {
                Text(content, left + 3, 702 - row * 12, names[(row + grid) % names.Length]);
                Text(content, left + 95, 702 - row * 12, (268 - row * 31 - grid * 7).ToString(CultureInfo.InvariantCulture));
            }
        }

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        Assert.Equal(3, tables.Count);
        Assert.All(tables, table => Assert.Equal((5, 2), (table.Rows.Count, table.Rows[0].Count)));
    }

    [Fact]
    public void RowsBelowOneOfTwoDrawnGridsStayInATable() {
        string[] names = { "Spain", "Germany", "France", "Italy", "Greece", "Poland", "Latvia" };
        string[] levels = { "high", "low", "medium", "high", "low", "medium", "high" };
        var content = new StringBuilder();
        for (int grid = 0; grid < 2; grid++) {
            double left = 60 + grid * 170;
            for (int line = 0; line <= 5; line++) content.Append(FormattableString.Invariant($"{left} {711 - line * 12} m {left + 140} {711 - line * 12} l S\n"));
            foreach (double x in new[] { left, left + 90, left + 140 }) content.Append(FormattableString.Invariant($"{x} 711 m {x} 651 l S\n"));
            for (int row = 0; row < (grid == 0 ? 5 : 7); row++) {
                Text(content, left + 3, 702 - row * 12, names[row]);
                Text(content, left + 95, 702 - row * 12, levels[row]);
            }
        }

        string[] cells = Assert.Single(Read(content.ToString())).Tables.SelectMany(table => table.Rows).SelectMany(row => row).ToArray();

        Assert.Contains("Poland", cells);
        Assert.Contains("Latvia", cells);
    }

    [Fact]
    public void RangeAmongNumberedLabelsWithLeadersStaysInItsTable() {
        string[] labels = { "0.85", "0.80", "0.75", "0.56-0.74", "0.55", "0.50", "0.45" };
        var content = new StringBuilder();
        for (int row = 0; row < labels.Length; row++) {
            Text(content, 72, 700 - row * 11, labels[row] + " " + new string('.', 24 - labels[row].Length));
            for (int cell = 0; cell < 4; cell++) Text(content, 220 + cell * 40, 700 - row * 11, (53 - row * 3 + cell * 6).ToString(CultureInfo.InvariantCulture));
        }

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(labels, table.Rows.Select(row => row[0]));
        Assert.All(table.Rows, row => Assert.Equal(5, row.Count));
    }

    [Theory]
    // The scales on both sides of a chart.
    [InlineData("20|20;15|15;10|10;5|5;0|0", 0)]
    // Evenly falling figures with a name over each column.
    [InlineData("Input|Output;100|200;90|180;80|160", 1)]
    // Grades with what they mean.
    [InlineData("100|Normal;90|Able to work;80|Some effort;70|Cares for self", 1)]
    // Figures that do not go down evenly.
    [InlineData("20|18;17|15;11|14;9|3;2|1", 1)]
    // Headings beside their numbers, and one whose first letter was drawn with it.
    [InlineData("9.|Study papers;9.1|Records;9.2|Reports", 0)]
    [InlineData("4 R|eferences;1.|First paper;2.|Second paper", 1)]
    [InlineData("4. R|eferences;1.|First paper;2.|Second paper", 0)]
    // Contact details of two offices.
    [InlineData("First office|Second office;Phone 100|Phone 200;a@example.org|b@example.org", 0)]
    [InlineData("Name|Mail;Ann|a@example.org;Bob|b@example.org", 1)]
    public void TextInTwoColumnsIsATableOnlyWhenItsRowsBelongTogether(string text, int tables) {
        var content = new StringBuilder();
        string[] rows = text.Split(';');
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 2; cell++) Text(content, 72 + cell * 150, 700 - row * 13, rows[row].Split('|')[cell]);

        Assert.Equal(tables, Assert.Single(Read(content.ToString())).Tables.Count);
    }

    private static void Text(StringBuilder content, double x, double y, string text, string font = "/F1") =>
        content.Append("BT ").Append(font).Append(FormattableString.Invariant($" 9 Tf 1 0 0 1 {x} {y} Tm (")).Append(text).Append(") Tj ET\n");

    private static string Paragraph() {
        var content = new StringBuilder();
        for (int line = 0; line < Body.Length; line++) Text(content, 72, 650 - line * 12, Body[line]);
        return content.ToString();
    }

    private static IReadOnlyList<PdfLogicalPage> Read(params string[] pages) {
        using PdfDocument document = PdfDocument.Load(Build(pages));
        return document.Read().Pages;
    }

    // Each page has the regular and the bold Courier, whose glyphs are all 5.4 points wide at 9 points.
    private static byte[] Build(params string[] pages) {
        string widths = " /FirstChar 32 /LastChar 126 /Widths [" + string.Join(" ", Enumerable.Repeat("600", 95)) + "] >>";
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Count " + pages.Length + " /Kids [" + string.Join(" ", pages.Select((_, index) => 5 + index * 2 + " 0 R")) + "] >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Courier" + widths,
            "<< /Type /Font /Subtype /Type1 /BaseFont /Courier-Bold" + widths
        };
        foreach (string page in pages) {
            objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 << /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding << /Type /Encoding /Differences [45 /minus] >>" + widths + " >> >> /Contents " + (objects.Count + 2) + " 0 R >>");
            objects.Add("<< /Length " + page.Length + " >>\nstream\n" + page + "endstream");
        }
        var pdf = new StringBuilder("%PDF-1.7\n");
        var offsets = new List<int>();
        for (int index = 0; index < objects.Count; index++) {
            offsets.Add(pdf.Length);
            pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int xref = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Count + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) pdf.Append(offset.ToString("D10", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Root 1 0 R /Size ").Append(objects.Count + 1).Append(" >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
}
