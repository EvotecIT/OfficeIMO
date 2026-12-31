using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument.Ods.Pdf;
using OfficeIMO.Pdf.Excel;
using Xunit;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Pdf.Tests;

/// <summary>What reaches a workbook from the cells, rules and fills a page paints.</summary>
public sealed partial class PdfRuleLatticeTableTests {
    [Fact]
    public void HeaderRowsMergedCellsBordersAndFillsReachWorkbooks() {
        using var stream = new MemoryStream();
        using (PdfDocument source = PdfDocument.Load(Document(Report(), "Courier")))
        using (ExcelDocument workbook = source.ToExcel()) workbook.Save(stream);
        using SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false);
        WorksheetPart sheet = Assert.Single(package.WorkbookPart!.WorksheetParts);

        Assert.Equal(new[] { "A1:A2", "B1:C1", "D1:E1" },
            sheet.Worksheet!.Descendants<S.MergeCell>().Select(static cell => cell.Reference!.Value!).OrderBy(static range => range, StringComparer.Ordinal));
        // A filter needs the row right above the values.
        Assert.Equal("A2:E5", sheet.Worksheet.Descendants<S.AutoFilter>().Single().Reference!.Value);
        Assert.Empty(sheet.TableDefinitionParts);
        Assert.Empty(sheet.Worksheet.Descendants<S.CellFormula>());
        Assert.Equal(new[] { 1200D, 1185.5D, 1300D, 1342.25D }, new[] { "B3", "C3", "D3", "E3" }.Select(address => double.Parse(Cell(address).CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture)));
        S.Stylesheet styles = package.WorkbookPart.WorkbookStylesPart!.Stylesheet!;
        Assert.Equal("#,##0.00", styles.NumberingFormats?.Elements<S.NumberingFormat>().FirstOrDefault(format => format.NumberFormatId!.Value == Format("B3").NumberFormatId!.Value)?.FormatCode?.Value ??
            (Format("B3").NumberFormatId!.Value == 4U ? "#,##0.00" : null));
        Assert.EndsWith("336699", styles.Fills!.Elements<S.Fill>().ElementAt((int)Format("D1").FillId!.Value).PatternFill!.ForegroundColor!.Rgb!.Value, StringComparison.OrdinalIgnoreCase);
        foreach (string address in new[] { "A3", "E5" }) {
            S.Border border = styles.Borders!.Elements<S.Border>().ElementAt((int)Format(address).BorderId!.Value);
            Assert.All(new S.BorderPropertiesType?[] { border.LeftBorder, border.RightBorder, border.TopBorder, border.BottomBorder },
                static side => Assert.Equal(S.BorderStyleValues.Thin, side!.Style!.Value));
        }

        S.Cell Cell(string address) => sheet.Worksheet!.Descendants<S.Cell>().Single(cell => cell.CellReference == address);
        S.CellFormat Format(string address) => styles.CellFormats!.Elements<S.CellFormat>().ElementAt((int)Cell(address).StyleIndex!.Value);
    }

    [Fact]
    public void HeaderSpansBordersAndFillsReachOds() {
        using PdfDocument source = PdfDocument.Load(Document(Report(), "Courier"));
        using var archive = new ZipArchive(new MemoryStream(source.ToOds().ToBytes()));
        using Stream part = archive.GetEntry("content.xml")!.Open();
        XElement content = XElement.Load(part);
        XElement year = Heading("2025");

        Assert.Equal("2", Value(Heading("Region"), "number-rows-spanned"));
        Assert.Equal("2", Value(year, "number-columns-spanned"));
        XElement look = content.Descendants().Single(item => item.Name.LocalName == "style" && Value(item, "name") == Value(year, "style-name"))
            .Elements().Single(static item => item.Name.LocalName == "table-cell-properties");
        Assert.Equal("#336699", Value(look, "background-color"), ignoreCase: true);
        // Excel keeps the right side of a merged cell on its last column, ODS on the cell itself.
        Assert.All(new[] { "border-left", "border-right", "border-top", "border-bottom" }, side => Assert.Contains("solid", Value(look, side)));

        XElement Heading(string text) => content.Descendants().Single(item => item.Name.LocalName == "table-cell" && item.Value == text);
        static string Value(XElement element, string name) => element.Attributes().Single(item => item.Name.LocalName == name).Value;
    }

    [Fact]
    public void ATableStyleAsksForAnExcelTableWithOneHeaderRow() {
        using var stream = new MemoryStream();
        using (PdfDocument source = PdfDocument.Load(Document(Report(), "Courier")))
        using (ExcelDocument workbook = source.ToExcel(new PdfExcelExportOptions { TableStyle = ExcelTableStyle.TableStyleMedium2 })) workbook.Save(stream);
        using SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false);
        WorksheetPart sheet = Assert.Single(package.WorkbookPart!.WorksheetParts);

        Assert.Empty(sheet.Worksheet!.Descendants<S.MergeCell>());
        S.Table table = Assert.Single(sheet.TableDefinitionParts).Table!;
        Assert.Equal("A1:E4", table.Reference!.Value);
        Assert.Equal(new[] { "Region", "2025 Plan", "2025 Actual", "2026 Plan", "2026 Actual" }, table.TableColumns!.Elements<S.TableColumn>().Select(static column => column.Name!.Value));
    }

    [Fact]
    public void RowsPartedByRulesAloneKeepTheirWrappedLinesAndEmptyCells() {
        double[] y = { 700, 684, 656, 640, 624, 608 };
        var content = new StringBuilder();
        foreach (double rule in y) Line(content, 72, rule, 520, rule);
        double[] x = { 75, 145, 330, 400, 465 };
        string[][] rows = {
            new[] { "Date", "Details", "Paid out", "Paid in", "Balance" },
            new[] { "01 Mar", "Card payment", "34.20", "", "2415.90" },
            new[] { "04 Mar", "Salary", "", "3120.00", "5535.90" },
            new[] { "05 Mar", "Rent", "1150.00", "", "4385.90" },
            new[] { "09 Mar", "Transfer", "", "100.00", "4485.90" }
        };
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 0; column < x.Length; column++) if (rows[row][column].Length > 0) Write(content, x[column], y[row] - 11, rows[row][column]);
        }
        Write(content, x[1], y[1] - 22, "Green Grocer");
        rows[1][1] += " Green Grocer";

        PdfLogicalTable table = Assert.Single(Read(content, "Courier").Tables);

        Assert.Equal(rows, table.Rows.Select(static row => row.ToArray()));
    }

    [Fact]
    public void TextBetweenSeparatorRulesStaysText() {
        var content = new StringBuilder();
        for (int section = 0; section < 5; section++) {
            Line(content, 72, 700 - section * 40, 520, 700 - section * 40);
            Write(content, 72, 684 - section * 40, "This notice explains how the service works and what", "it costs when the agreement ends before its term.");
        }

        Assert.Empty(Read(content, "Courier").Tables);
    }

    [Fact]
    public void WordsBrokenInNarrowCellsAreWholeAgain() {
        // Courier at 9 points is 5.4 points a letter, so eight letters fill a cell of 49.2 points.
        double[] x = { 72, 121.2, 170.4, 260 };
        double[] y = { 700, 672, 644, 616 };
        string[][] lines = { new[] { "Departme|nt", "Responsi|ble", "Comment" }, new[] { "Administ|ration", "Superint|endent", "Draft sent" }, new[] { "Maintena|nce", "Coordina|tor", "Ready" } };
        StringBuilder content = Ruled(x, y);
        for (int row = 0; row < lines.Length; row++) {
            for (int column = 0; column < 3; column++) Write(content, x[column] + 3, y[row] - 11, lines[row][column].Split('|'));
        }

        Assert.Equal(new[] {
            new[] { "Department", "Responsible", "Comment" }, new[] { "Administration", "Superintendent", "Draft sent" }, new[] { "Maintenance", "Coordinator", "Ready" }
        }, GridRows(content));
    }

    [Theory]
    [InlineData(false, "A1:D3")]
    [InlineData(true, null)]
    public void FiltersLeaveOutClosingTotalsAndTablesWithMergedData(bool groupHeading, string? expected) {
        double[] x = { 72, 122, 252, 322, 392 };
        double[] y = { 700, 684, 668, 652, 636 };
        string[][] rows = {
            new[] { "No.", "Description", "Qty", "Amount" }, groupHeading ? new[] { "Network equipment" } : new[] { "1", "Managed switch", "4", "5,002.00" },
            new[] { "2", "Configuration", "16", "1,520.00" }, new[] { "Net total", "", "", "6,522.00" }
        };
        var content = new StringBuilder();
        foreach (double rule in y) Line(content, x[0], rule, x[4], rule);
        for (int row = 0; row < rows.Length; row++) {
            bool heading = rows[row].Length == 1, total = row == 3;
            for (int side = 0; side < x.Length; side++) {
                if (side is 0 or 4 || !heading && (!total || side == 3)) Line(content, x[side], y[row], x[side], y[row + 1]);
            }
            for (int column = 0; column < rows[row].Length; column++) if (rows[row][column].Length > 0) Write(content, x[column] + 3, y[row] - 11, rows[row][column]);
        }

        using var stream = new MemoryStream();
        using (PdfDocument source = PdfDocument.Load(Document(content, "Courier")))
        using (ExcelDocument workbook = source.ToExcel()) workbook.Save(stream);
        using SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false);
        S.Worksheet sheet = Assert.Single(package.WorkbookPart!.WorksheetParts).Worksheet!;

        Assert.Contains("A4:C4", sheet.Descendants<S.MergeCell>().Select(static cell => cell.Reference!.Value));
        Assert.Equal(expected, sheet.Descendants<S.AutoFilter>().SingleOrDefault()?.Reference?.Value);
    }

    [Fact]
    public void OnlyLongTextsWrapAndMakeTheirRowsHigher() {
        double[] x = { 72, 121.2, 330 };
        double[] y = { 700, 672, 644, 616 };
        string[][] lines = {
            new[] { "Date", "Details" }, new[] { "01 Mar|2026", "Rent" },
            new[] { "04 Mar|2026", "Installation of the cabinet with|cable management and labels" }
        };
        StringBuilder content = Ruled(x, y);
        for (int row = 0; row < lines.Length; row++) {
            for (int column = 0; column < 2; column++) Write(content, x[column] + 3, y[row] - 11, lines[row][column].Split('|'));
        }

        using var stream = new MemoryStream();
        using (PdfDocument source = PdfDocument.Load(Document(content, "Courier")))
        using (ExcelDocument workbook = source.ToExcel()) workbook.Save(stream);
        using SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false);
        S.Worksheet sheet = Assert.Single(package.WorkbookPart!.WorksheetParts).Worksheet!;
        S.CellFormat[] formats = package.WorkbookPart.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<S.CellFormat>().ToArray();

        Assert.Equal(new[] { "B3" }, sheet.Descendants<S.Cell>().Where(cell => formats[(int)(cell.StyleIndex?.Value ?? 0U)].Alignment?.WrapText?.Value == true)
            .Select(static cell => cell.CellReference!.Value!));
        double[] heights = sheet.Descendants<S.Row>().Select(static row => row.Height!.Value).ToArray();
        Assert.Equal(heights[0], heights[1]);
        Assert.InRange(heights[2], heights[0] * 2, heights[0] * 2.3);
    }

    [Fact]
    public void TaggedRowsWithoutTheirEmptyCellsKeepEveryValueInItsColumn() {
        // Browsers tag no cell where a table holds nothing.
        string?[][] rows = {
            new[] { "Date", "Paid out", "Paid in", "Balance" }, new[] { "01 Mar", "34.20", "0.00", "2415.90" },
            new[] { "04 Mar", null, "3120.00", "5535.90" }, new[] { "05 Mar", "1150.00", null, "4385.90" }
        };
        double[] x = { 72, 160, 250, 340 };
        var content = new StringBuilder();
        var cells = new List<string>();
        var rowElements = new List<string>();
        int firstCell = 8 + rows.Length;
        for (int row = 0; row < rows.Length; row++) {
            var kids = new List<string>();
            for (int column = 0; column < x.Length; column++) {
                if (rows[row][column] is not { } text) continue;
                content.Append("/TD << /MCID ").Append(cells.Count).Append(" >> BDC\n");
                Write(content, x[column], 700 - row * 16, text);
                content.Append("EMC\n");
                kids.Add((firstCell + cells.Count) + " 0 R");
                cells.Add("<< /Type /StructElem /S /TD /P " + (8 + row) + " 0 R /K " + cells.Count + " /Pg 3 0 R >>");
            }
            rowElements.Add("<< /Type /StructElem /S /TR /P 7 0 R /K [" + string.Join(" ", kids) + "] /Pg 3 0 R >>");
        }
        var structure = new List<string> {
            "<< /Type /StructTreeRoot /K [7 0 R] /ParentTree << /Nums [0 [" + string.Join(" ", cells.Select((_, index) => (firstCell + index) + " 0 R")) + "]] >> >>",
            "<< /Type /StructElem /S /Table /P 6 0 R /K [" + string.Join(" ", rows.Select(static (_, index) => (8 + index) + " 0 R")) + "] /Pg 3 0 R >>"
        };
        structure.AddRange(rowElements);
        structure.AddRange(cells);

        PdfLogicalTable table = Assert.Single(Read(content, "Courier", tagged: true, out _, structure: structure).Tables);

        Assert.Equal(rows.Select(static row => row.Select(static text => text ?? string.Empty).ToArray()), table.Rows.Select(static row => row.ToArray()));
    }

    // Region over two header rows, and two years over a plan and an actual column each.
    private static StringBuilder Report() {
        double[] x = { 72, 152, 222, 292, 362, 432 };
        double[] y = { 700, 684, 668, 652, 636, 620 };
        var content = new StringBuilder();
        Fill(content, "0.2 0.4 0.6 rg", x[0], y[2], x[5] - x[0], y[0] - y[2]);
        content.Append("0 G 0.5 w\n");
        foreach (int row in new[] { 0, 2, 3, 4, 5 }) Line(content, x[0], y[row], x[5], y[row]);
        Line(content, x[1], y[1], x[5], y[1]);
        foreach (int column in new[] { 0, 1, 3, 5 }) Line(content, x[column], y[0], x[column], y[5]);
        foreach (int column in new[] { 2, 4 }) Line(content, x[column], y[1], x[column], y[5]);
        Write(content, x[0] + 3, y[0] - 19, "Region");
        Write(content, x[2] - 11, y[0] - 11, "2025");
        Write(content, x[4] - 11, y[0] - 11, "2026");
        string[][] rows = {
            new[] { "", "Plan", "Actual", "Plan", "Actual" },
            new[] { "North", "1,200.00", "1,185.50", "1,300.00", "1,342.25" },
            new[] { "South", "900.00", "912.00", "950.00", "948.75" },
            new[] { "West", "1,500.00", "1,498.00", "1,525.00", "1,610.00" }
        };
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 0; column < 5; column++) if (rows[row][column].Length > 0) Write(content, x[column] + 3, y[row + 1] - 11, rows[row][column]);
        }
        return content;
    }
}
