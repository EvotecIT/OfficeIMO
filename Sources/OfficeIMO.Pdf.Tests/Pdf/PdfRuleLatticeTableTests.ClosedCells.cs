using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

public sealed partial class PdfRuleLatticeTableTests {
    private const string LongText = "The request was received and checked against the agreed terms before it was passed on to the office that supplied the figures";

    [Fact]
    public void ClosedCellsWithParagraphsAndFullWidthRowsReadAsOneTable() {
        double[] y = { 720, 700, 640, 620, 560, 520 };
        var content = new StringBuilder();
        foreach (double boundary in y) Line(content, 72, boundary, 540, boundary);
        foreach (double border in new[] { 72D, 540D }) Line(content, border, y[0], border, y[5]);
        // The second heading and the closing note run over the whole width.
        Line(content, 200, y[0], 200, y[2]);
        Line(content, 200, y[3], 200, y[4]);
        Write(content, 75, 707, "Subject");
        Write(content, 203, 707, "Text");
        string firstText = Paragraph(content, 203, 690, 62), secondText = Paragraph(content, 203, 610, 62), note = Paragraph(content, 75, 550, 84);
        Write(content, 75, 690, "First request");
        Write(content, 75, 627, "Later requests");
        Write(content, 75, 610, "Second request");

        Assert.Equal(new[] {
            new[] { "Subject", "Text" }, new[] { "First request", firstText }, new[] { "Later requests", "" },
            new[] { "Second request", secondText }, new[] { note, "" }
        }, GridRows(content));
    }

    [Theory]
    [InlineData("10,20;;30,40;;50,60", 1)]
    // The values of a chart stand beside its lines here and there.
    [InlineData("30.5,,,,;;,28.7,,,;;,,,27.2,", 0)]
    [InlineData(";;4.9,6.4,3.1;;", 0)]
    public void ClosedCellsOfFiguresWithBlankRowsAreATableWhenTheOthersAreFilled(string text, int tables) {
        string[] rows = text.Split(';');
        int columns = rows.Max(static row => row.Split(',').Length);
        // A small picture beside the cells, and borders drawn as thin boxes.
        var content = new StringBuilder("q 20 0 0 20 500 740 cm BI /W 1 /H 1 /CS /G /BPC 8 /F /AHx ID 80> EI Q\n");
        for (int line = 0; line <= rows.Length; line++) content.Append(FormattableString.Invariant($"72 {700 - line * 20} {columns * 60}.5 0.5 re f\n"));
        for (int line = 0; line <= columns; line++) content.Append(FormattableString.Invariant($"{72 + line * 60} 600 0.5 100.5 re f\n"));
        for (int row = 0; row < rows.Length; row++) {
            string[] cells = rows[row].Split(',');
            for (int cell = 0; cell < cells.Length; cell++) if (cells[cell].Length > 0) Write(content, 76 + cell * 60, 686 - row * 20, cells[cell]);
        }

        Assert.Equal(tables, Read(content, "Courier").Tables.Count);
    }

    [Fact]
    public void ClosedCellsLeftToFillInReadAsATable() {
        double[] x = { 72, 172, 272, 372, 472 }, y = { 700, 680, 660, 640, 620 };
        StringBuilder content = Ruled(x, y);
        string[] headings = { "Visit", "Morning", "Noon", "Evening" };
        for (int column = 0; column < headings.Length; column++) Write(content, x[column] + 3, 686, headings[column]);
        for (int row = 1; row < 4; row++) Write(content, 75, y[row] - 14, "Day " + row);

        Assert.Equal(new[] { headings, new[] { "Day 1", "", "", "" }, new[] { "Day 2", "", "", "" }, new[] { "Day 3", "", "", "" } }, GridRows(content));
    }

    [Fact]
    public void ColumnWithoutAnyValueStaysInTheTableWhenItIsAsWideAsTheOthers() {
        double[] x = { 72, 172, 272, 372 }, y = { 700, 680, 660, 640 };
        StringBuilder content = Ruled(x, y);
        for (int row = 0; row < 3; row++) {
            Write(content, 75, y[row] - 14, "File " + row);
            Write(content, 275, y[row] - 14, "Date " + row);
        }

        Assert.Equal(new[] { new[] { "File 0", "", "Date 0" }, new[] { "File 1", "", "Date 1" }, new[] { "File 2", "", "Date 2" } }, GridRows(content));
    }

    [Fact]
    public void StackedRowsOfASynopsisReadAsATableWithOneDividedRow() {
        double[] x = { 72, 540 }, y = { 720, 700, 680, 660, 640, 600 };
        StringBuilder content = Ruled(x, y);
        Line(content, 300, y[2], 300, y[3]);
        string[] left = { "Name: Product", "Title: Study of the product", "Planned number: 110", "Length: two years", "Design: three parts" };
        for (int row = 0; row < left.Length; row++) Write(content, 75, y[row] - 14, left[row]);
        Write(content, 303, y[2] - 14, "Phase: 1");

        Assert.Equal(left.Select((text, row) => new[] { text, row == 2 ? "Phase: 1" : "" }), GridRows(content));
    }

    [Theory]
    // One paragraph in a box.
    [InlineData("72,540 700,600", "", 1)]
    // Boxes stacked to one column.
    [InlineData("72,540 700,650,600,550,500", "", 4)]
    // A page frame with one and with two dividing lines.
    [InlineData("40,570 760,120,40", "306:120,40", 3)]
    [InlineData("40,570 760,120,80,40", "306:80,40", 4)]
    // Labelled boxes of a form, each row with widths of its own.
    [InlineData("72,540 700,660,620", "250:700,660 400:660,620", 4)]
    public void BoxesAroundTextWithoutAGridAreNotATable(string frame, string dividers, int boxes) {
        double[][] axes = frame.Split(' ').Select(axis => axis.Split(',').Select(double.Parse).ToArray()).ToArray();
        StringBuilder content = Ruled(axes[0], axes[1]);
        var corners = axes[1].Take(axes[1].Length - 1).Select(top => (X: axes[0][0], Y: top)).ToList();
        foreach (string divider in dividers.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
            double[] ends = divider.Split(':', ',').Select(double.Parse).ToArray();
            Line(content, ends[0], ends[1], ends[0], ends[2]);
            corners.Add((ends[0], ends[1]));
        }
        Assert.Equal(boxes, corners.Count);
        foreach ((double left, double top) in corners) Write(content, left + 3, top - 14, "A label of the box", "and its next line");

        Assert.Empty(Read(content, "Courier").Tables);
    }

    [Fact]
    public void ChartBoxesJoinedByLinesAreNotATable() {
        // Lines from box to box also run through the empty space between them.
        string[][] steps = { new[] { "Ask for the", "form" }, new[] { "Wait" }, new[] { "Read the answer", "and file it", "with the rest" } };
        var content = new StringBuilder();
        for (int step = 0; step < steps.Length; step++) {
            double left = 72 + step * 168;
            Append(content, Ruled(new[] { left, left + 120 }, new[] { 700D, 640 }));
            Write(content, left + 5, 676 + steps[step].Length * 4, steps[step]);
            if (step > 0) Line(content, left - 48, 670, left, 670);
        }

        Assert.Empty(Read(content, "Courier").Tables);
    }

    [Fact]
    public void MergedCellKeepsItsTextInItsFirstCellAndValuesInTheirColumns() {
        double[] x = { 72, 172, 272, 372 }, y = { 700, 660, 640, 620 };
        var content = new StringBuilder();
        foreach (double boundary in y) Line(content, x[0], boundary, x[3], boundary);
        Line(content, x[0], y[0], x[0], y[3]);
        Line(content, x[3], y[0], x[3], y[3]);
        Line(content, x[1], y[0], x[1], y[3]);
        // The heading is centred over two columns; the last row's two values stand in columns no rule parts.
        Line(content, x[2], y[1], x[2], y[2]);
        Write(content, 75, 686, "Item");
        Write(content, 215, 690, "Amounts of the", "last two years");
        Write(content, 75, 646, "Paper"); Write(content, 175, 646, "10"); Write(content, 275, 646, "12");
        Write(content, 75, 626, "Ink"); Write(content, 175, 626, "20"); Write(content, 275, 626, "24");

        Assert.Equal(new[] { new[] { "Item", "Amounts of the last two years", "" }, new[] { "Paper", "10", "12" }, new[] { "Ink", "20", "24" } }, GridRows(content));
    }

    /// <summary>The first column holds a paragraph, the second two values on its lines, without a rule between the rows.</summary>
    [Fact]
    public void ValuesBesideAMergedParagraphKeepTheirRows() {
        double[] x = { 72, 172, 272, 372 }, y = { 720, 700, 680, 660 };
        var content = new StringBuilder();
        foreach (double boundary in new[] { y[0], y[1], y[3] }) Line(content, x[0], boundary, x[3], boundary);
        Line(content, x[2], y[2], x[3], y[2]);
        foreach (double boundary in x) Line(content, boundary, y[0], boundary, y[3]);
        Write(content, 75, 706, "Item"); Write(content, 175, 706, "Amount"); Write(content, 275, 706, "Note");
        content.Append("BT /F1 12 Tf 1 0 0 1 75 687 Tm (Paper for) Tj ET\nBT /F1 12 Tf 1 0 0 1 75 669 Tm (printers) Tj ET\n");
        Write(content, 175, 687, "10"); Write(content, 175, 669, "20");

        Assert.Equal(new[] { "Amount", "10", "20" }, GridRows(content).Select(row => row[1]));
    }

    [Fact]
    public void BoxDrawnInsideACellIsTextOfThatCell() {
        double[] x = { 72, 172, 372 }, y = { 700, 640, 580 };
        StringBuilder content = Ruled(x, y);
        // The box starts at the bottom border of its cell and ends inside it.
        Append(content, Ruled(new[] { 180D, 220, 260 }, new[] { 660D, 640 }));
        Write(content, 75, 686, "Bolus given"); Write(content, 175, 686, "Residue"); Write(content, 183, 646, "Yes"); Write(content, 223, 646, "No");
        Write(content, 75, 626, "Second bolus"); Write(content, 175, 626, "Not done");

        Assert.Equal(new[] { new[] { "Bolus given", "Residue Yes No" }, new[] { "Second bolus", "Not done" } }, GridRows(content));
    }

    [Fact]
    public void CellsWithBordersOfTheirOwnReadAsOneTable() {
        double[] x = { 72, 172, 272 }, y = { 700, 680, 660 };
        var content = new StringBuilder();
        for (int row = 0; row < 3; row++) {
            for (int column = 0; column < 3; column++) {
                Append(content, Ruled(new[] { x[column], x[column] + 98 }, new[] { y[row], y[row] - 18 }));
                Write(content, x[column] + 3, y[row] - 13, "R" + row + "C" + column);
            }
        }

        Assert.Equal(Enumerable.Range(0, 3).Select(row => Enumerable.Range(0, 3).Select(column => "R" + row + "C" + column).ToArray()), GridRows(content));
    }

    [Fact]
    public void LabelsOverTheirValuesStayOneRow() {
        double[] x = { 72, 192, 312, 432 }, y = { 700, 660, 620, 580 };
        StringBuilder content = Ruled(x, y);
        for (int row = 0; row < 3; row++) {
            for (int column = 0; column < 3; column++) {
                content.Append("BT /F2 9 Tf 1 0 0 1 ").Append(Number(x[column] + 3)).Append(' ').Append(Number(y[row] - 14)).Append(" Tm (Label) Tj ET\n");
                Write(content, x[column] + 3, y[row] - 28, "value " + row + column);
            }
        }
        string fonts = "/Font << /F1 5 0 R /F2 6 0 R >>";
        string bold = "<< /Type /Font /Subtype /Type1 /BaseFont /Courier-Bold /FirstChar 32 /LastChar 126 /Widths [" + string.Join(" ", Enumerable.Repeat("600", 95)) + "] >>";

        PdfLogicalTable table = Assert.Single(Read(content, "Courier", tagged: false, out _, fonts, new[] { bold }).Tables);

        Assert.Equal(Enumerable.Range(0, 3).Select(row => Enumerable.Range(0, 3).Select(column => "Label value " + row + column).ToArray()),
            table.Rows.Select(row => row.ToArray()));
    }

    [Fact]
    public void CaptionAndNotesAroundAClosedGridStayOutsideIt() {
        double[] x = { 72, 172, 272, 372 }, y = { 700, 680, 660, 640 };
        StringBuilder content = Ruled(x, y);
        for (int row = 0; row < 3; row++) for (int column = 0; column < 3; column++) Write(content, x[column] + 3, y[row] - 14, "R" + row + "C" + column);
        Write(content, 75, 706, "Table 1");
        for (int note = 0; note < 3; note++) Write(content, 75, 627 - note * 11, "a note about value " + note);

        Assert.Equal(Enumerable.Range(0, 3).Select(row => Enumerable.Range(0, 3).Select(column => "R" + row + "C" + column).ToArray()), GridRows(content));
    }

    [Fact]
    public void LastRowsOfATableSeriesReadLikeTheTablesBesideThem() {
        double[] x = { 72, 172, 540 }, y = { 700, 680, 660 };
        var content = new StringBuilder();
        foreach (double boundary in y) Line(content, x[0], boundary, x[2], boundary);
        foreach (double border in new[] { x[0], x[2] }) Line(content, border, y[0], border, y[2]);
        Line(content, x[1], y[0], x[1], y[1]);
        Write(content, 75, 686, "Fever"); Write(content, 175, 686, "Next dose"); Write(content, 75, 666, "See the section on reactions");
        double[] lower = { 620, 600, 580, 560 };
        Append(content, Ruled(x, lower));
        for (int row = 0; row < 3; row++) { Write(content, 75, lower[row] - 14, "Grade " + row); Write(content, 175, lower[row] - 14, "Dose " + row); }

        PdfLogicalTable[] tables = Read(content, "Courier").Tables.OrderByDescending(table => table.Rows.Count).ToArray();

        Assert.Equal(2, tables.Length);
        Assert.Equal(new[] { new[] { "Fever", "Next dose" }, new[] { "See the section on reactions", "" } }, tables[1].Rows.Select(row => row.ToArray()));
    }

    [Theory]
    // A black bar that hides part of a border, and borders close to white.
    [InlineData("0 g 150 652 60 12 re f\n", "0 G")]
    [InlineData("", "0.85 G")]
    public void BordersPartlyHiddenOrPaleStillCloseTheirCells(string cover, string color) {
        double[] x = { 72, 172, 272 }, y = { 700, 680, 640, 620 };
        StringBuilder content = Ruled(x, y).Insert(0, color + " ");
        for (int row = 0; row < 3; row++) { Write(content, 75, y[row] - 12, "Name " + row); Write(content, 175, y[row] - 12, "Value " + row); }
        content.Append(cover);

        Assert.Equal(new[] { new[] { "Name 0", "Value 0" }, new[] { "Name 1", "Value 1" }, new[] { "Name 2", "Value 2" } }, GridRows(content));
    }

    private static IEnumerable<string[]> GridRows(StringBuilder content) =>
        Assert.Single(Read(content, "Courier").Tables).Rows.Select(row => row.ToArray());

    private static StringBuilder Ruled(double[] x, double[] y) {
        var content = new StringBuilder();
        foreach (double boundary in y) Line(content, x[0], boundary, x[x.Length - 1], boundary);
        foreach (double boundary in x) Line(content, boundary, y[0], boundary, y[y.Length - 1]);
        return content;
    }

    private static void Append(StringBuilder content, StringBuilder other) => content.Append(other.ToString());

    private static void Write(StringBuilder content, double x, double y, params string[] lines) {
        for (int line = 0; line < lines.Length; line++) {
            content.Append("BT /F1 9 Tf 0 g 1 0 0 1 ").Append(Number(x)).Append(' ').Append(Number(y - line * 11)).Append(" Tm (").Append(lines[line]).Append(") Tj ET\n");
        }
    }

    // Wraps the long text to the given number of characters and returns it as one string.
    private static string Paragraph(StringBuilder content, double x, double y, int width) {
        var lines = new List<string> { string.Empty };
        foreach (string word in LongText.Split(' ')) {
            string line = lines[lines.Count - 1];
            if (line.Length + word.Length + 1 > width) lines.Add(word);
            else lines[lines.Count - 1] = line.Length == 0 ? word : line + " " + word;
        }
        Write(content, x, y, lines.ToArray());
        return LongText;
    }
}
