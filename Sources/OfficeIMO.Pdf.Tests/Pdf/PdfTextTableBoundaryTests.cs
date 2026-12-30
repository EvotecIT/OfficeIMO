using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

/// <summary>Aligned text that is a table, and aligned text around it that is not.</summary>
public sealed class PdfTextTableBoundaryTests {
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
            objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents " + (objects.Count + 2) + " 0 R >>");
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
