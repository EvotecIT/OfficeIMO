using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Excel;
using OfficeIMO.Reader.Tests;
using OfficeIMO.Word;
using Xunit;
using XDocument = System.Xml.Linq.XDocument;

namespace OfficeIMO.Tests;

public sealed class ReaderMergedCellsTests {
    private static readonly string[][] Grid = {
        new[] { "Branch", "", "Total" },
        new[] { "North", "Shop", "12" },
        new[] { "", "Store", "7" }
    };

    // Row, column, rows and columns of each merged cell, with the first row as data and as the header.
    private const string AsData = "0,0,1,2 1,0,2,1";
    private const string AsHeader = "-1,0,1,2 0,0,2,1";

    [Fact]
    public void HtmlSpansAreMergedCells() => AssertMergedCells(AsHeader, Read(Encoding.UTF8.GetBytes(
        "<table><tr><th colspan=2>Branch</th><th>Total</th></tr><tr><td rowspan=2>North</td><td>Shop</td><td>12</td></tr><tr><td>Store</td><td>7</td></tr></table>"),
        "branches.html"));

    [Fact]
    public void WordMergesAreMergedCells() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            WordTable table = document.AddTable(3, 3);
            Fill((row, column, text) => table.Rows[row].Cells[column].Paragraphs[0].Text = text);
            table.MergeCells(1, 0, 2, 1);
            table.MergeCells(0, 0, 1, 2);
            document.Save();
        }

        AssertMergedCells(AsData, Read(stream.ToArray(), "branches.docx"));
    }

    [Fact]
    public void PowerPointMergesAreMergedCells() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointTable table = presentation.AddSlide().AddTable(3, 3);
        Fill((row, column, text) => table.GetCell(row, column).Text = text);
        table.MergeCells(0, 0, 0, 1);
        table.MergeCells(1, 0, 2, 0);

        AssertMergedCells(AsHeader, Read(presentation.ToBytes(), "branches.pptx"));
    }

    [Fact]
    public void ExcelMergesStayWithTheirRowsWhenASheetIsReadInParts() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Branches");
        Fill((row, column, text) => sheet.Cell(row + 3, column + 2).Value(text));
        sheet.Cell(6, 2).Value("South");
        sheet.Cell(7, 3).Value("Depot");
        sheet.Cell(8, 3).Value("Office");
        sheet.Cell(9, 3).Value("Garage");
        sheet.Range("B3:C3").Merge();
        sheet.Range("B4:B5").Merge();
        sheet.Range("B6:B9").Merge();

        Assert.Equal(AsHeader + " 2,0,4,1", Describe(Assert.Single(Read(document.ToBytes(), "branches.xlsx").Tables)));
        ReaderTable[] parts = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { ChunkRows = 3 }).Build()
            .ReadDocument(document.ToBytes(), "branches.xlsx").Tables.ToArray();
        // The part with the last row has no first position of the cell that begins above it.
        Assert.Equal(new[] { AsHeader, "-1,0,1,2 0,0,3,1", "-1,0,1,2" }, parts.Select(Describe));
    }

    [Fact]
    public void OpenDocumentMergesAreMergedCells() {
        OdtDocument text = OdtDocument.Create();
        OdtTable textTable = text.AddTable(3, 3);
        Fill((row, column, value) => textTable.Cell(row, column).Text = value);
        textTable.MergeCells(0, 0, 1, 2);
        textTable.MergeCells(1, 0, 2, 1);
        AssertMergedCells(AsData, Read(text.ToBytes(), "branches.odt"));

        OdpDocument slides = OdpDocument.Create();
        OdpTable slideTable = slides.AddSlide("Data").AddTable(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1),
            OfficeLength.Centimeters(10), OfficeLength.Centimeters(5)), 3, 3);
        Fill((row, column, value) => slideTable.Cell(row, column).Text = value);
        slideTable.MergeCells(0, 0, 1, 2);
        slideTable.MergeCells(1, 0, 2, 1);
        AssertMergedCells(AsData, Read(slides.ToBytes(), "branches.odp"));

        OdsDocument workbook = OdsDocument.Create();
        OdsSheet sheet = workbook.AddSheet("Branches");
        Fill((row, column, value) => sheet.Cell(row + 1, column + 1).Text(value));
        sheet.MergeCells(1, 1, 1, 2);
        sheet.MergeCells(2, 1, 2, 1);
        AssertMergedCells(AsHeader, Read(workbook.ToBytes(), "branches.ods"));
    }

    [Fact]
    public void RtfMergeFlagsAreMergedCells() {
        const string rtf = @"{\rtf1\ansi "
            + @"\trowd\clmgf\cellx2000\clmrg\cellx4000\cellx6000\intbl Branch\cell\cell Total\cell\row "
            + @"\trowd\clvmgf\cellx2000\cellx4000\cellx6000\intbl North\cell Shop\cell 12\cell\row "
            + @"\trowd\clvmrg\cellx2000\cellx4000\cellx6000\intbl\cell Store\cell 7\cell\row\pard After\par}";

        AssertMergedCells(AsData, Read(Encoding.ASCII.GetBytes(rtf), "branches.rtf"));
        Assert.Equal("0,0,1,2", Describe(Assert.Single(Read(Encoding.ASCII.GetBytes(rtf), "branches.rtf", new ReaderOptions { MaxTableRows = 2 }).Tables)));
    }

    [Fact]
    public void RtfCellOverSeveralColumnsOfTheOtherRowsIsMergedWithoutFlags() {
        const string rtf = @"{\rtf1\ansi "
            + @"\trowd\cellx4000\cellx6000\intbl Branch\cell Total\cell\row "
            + @"\trowd\clvmgf\cellx2000\cellx4000\cellx6000\intbl North\cell Shop\cell 12\cell\row "
            + @"\trowd\clvmrg\cellx2000\cellx4000\cellx6000\intbl\cell Store\cell 7\cell\row\pard After\par}";

        OfficeDocumentReadResult result = Read(Encoding.ASCII.GetBytes(rtf), "branches.rtf");

        AssertMergedCells(AsData, result);
        Assert.Equal(Grid[0], Assert.Single(result.EnumerateTables()).Rows[0]);
    }

    [Fact]
    public void RepeatedOdsRowsEachHaveTheirMergedCells() {
        OdsDocument workbook = OdsDocument.Create();
        OdsSheet sheet = workbook.AddSheet("Branches");
        Fill((row, column, value) => sheet.Cell(row, column).Text(value));
        sheet.MergeCells(0, 0, 1, 2);
        XDocument flat = workbook.ToFlatXml();
        flat.Descendants(OdfNamespaces.Table + "table-row").First().SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 3);
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        ReaderTable table = Assert.Single(Read(OdfDocument.Load(stream).ToBytes(), "branches.ods").EnumerateTables());

        Assert.Equal("-1,0,1,2 0,0,1,2 1,0,1,2", Describe(table));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PdfMergesAreMergedCellsFromTagsOrDrawnBorders(bool tagged) {
        PdfTableStyle style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 1;
        style.BorderColor = OfficeColor.Black;
        style.BorderWidth = OfficeLength.Points(1);
        PdfDocument document = PdfDocument.Create();
        if (tagged) document = document.TaggedPdfCatalogMarkers();
        byte[] pdf = document.Table(new[] {
            new[] { PdfTableCell.Span("Branch", 2), new PdfTableCell("Total") },
            new[] { PdfTableCell.Merge("North", rowSpan: 2), new PdfTableCell("Shop"), new PdfTableCell("12") },
            new[] { new PdfTableCell("Store"), new PdfTableCell("7") }
        }, style: style).ToBytes();

        AssertMergedCells(AsHeader, Read(pdf, "branches.pdf"));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PdfTableOnSeveralPagesHasItsMergedCellsOnEach(bool tagged) {
        PdfTableStyle style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 1;
        style.BorderColor = OfficeColor.Black;
        style.BorderWidth = OfficeLength.Points(1);
        var rows = new List<PdfTableCell[]> { new[] { new PdfTableCell("Branch"), new PdfTableCell("Shop"), new PdfTableCell("Total") } };
        for (int branch = 0; branch < 40; branch++) {
            rows.Add(new[] { PdfTableCell.Merge("Branch " + branch, rowSpan: 2), new PdfTableCell("Shop " + branch), new PdfTableCell("12") });
            rows.Add(new[] { new PdfTableCell("Store " + branch), new PdfTableCell("7") });
        }
        PdfDocument document = PdfDocument.Create();
        if (tagged) document = document.TaggedPdfCatalogMarkers();

        IReadOnlyList<ReaderTable> tables = Read(document.Table(rows, style: style).ToBytes(), "branches.pdf").Tables;

        Assert.True(tables.Count > 1);
        Assert.Equal(80, tables.Sum(table => table.Rows.Count));
        foreach (ReaderTable table in tables) {
            // A branch divided by the page break has a single row on each side.
            int[] branches = Enumerable.Range(0, table.Rows.Count - 1)
                .Where(row => table.Rows[row][0].Length > 0 && table.Rows[row + 1][0].Length == 0).ToArray();
            Assert.Equal(branches.Select(row => $"{row},0,2,1"), table.MergedCells.Select(cell => Describe(new[] { cell })));
        }
    }

    [Fact]
    public void HtmlSpanEndsWithTheRowsATableKeeps() {
        const string html = "<table><tr><th>Branch</th><th>Total</th></tr><tr><td rowspan=3>North</td><td>1</td></tr><tr><td>2</td></tr><tr><td>3</td></tr></table>";

        ReaderTable table = Assert.Single(Read(Encoding.UTF8.GetBytes(html), "branches.html", new ReaderOptions { MaxTableRows = 2 }).Tables);

        Assert.True(table.Truncated);
        Assert.Equal("0,0,2,1", Describe(table));
    }

    [Fact]
    public void MergedCellsAreOnlyWrittenWhereATableHasThem() {
        const string tail = "<tr><td>North</td><td>Shop</td></tr></table>";
        OfficeDocumentReadResult plain = Read(Encoding.UTF8.GetBytes("<table><tr><th>Branch</th><th>Kind</th></tr>" + tail), "plain.html");
        OfficeDocumentReadResult merged = Read(Encoding.UTF8.GetBytes("<table><tr><th colspan=2>Branch</th></tr>" + tail), "merged.html");

        Assert.DoesNotContain("mergedCells", plain.ToJson(), StringComparison.Ordinal);
        Assert.Contains("mergedCells", merged.ToJson(), StringComparison.Ordinal);
        Assert.Equal("-1,0,1,2", Describe(OfficeDocumentReadResult.Parse(merged.ToJson()).EnumerateTables().Single()));
    }

    [Fact]
    public void ChunksOfATableKeepTheMergedCellsThatBeginInThem() {
        var table = new ReaderTable {
            Columns = new[] { "Region", "Revenue" },
            Rows = new[] { new[] { "North", "900" }, new[] { "", "750" }, new[] { "", "620" }, new[] { "Total", "" } },
            TotalRowCount = 4,
            Location = new ReaderLocation { TableIndex = 0 },
            MergedCells = new[] { new ReaderTableMergedCell { RowIndex = 0, RowSpan = 3 }, new ReaderTableMergedCell { RowIndex = 3, ColumnSpan = 2 } }
        };
        var source = new ReaderChunk { Id = "revenue", Kind = ReaderInputKind.Excel, Location = table.Location, Markdown = table.ToMarkdownTable(), Tables = new[] { table } };

        ReaderChunkHierarchyResult hierarchy = ReaderHierarchicalChunker.Chunk(new[] { source }, new ReaderHierarchicalChunkingOptions {
            TokenCounter = new ReaderDelegateTokenCounter("cell borders", static value => value.Count(static character => character == '|')),
            MaxTokens = 12, // The header, its divider and two rows, whatever the line endings.
            OverlapTokens = 0
        });

        Assert.Equal(new[] { 0, 2 }, hierarchy.Segments.Select(segment => segment.TableRowOffset!.Value));
        Assert.Equal(new[] { "0,0,2,1", "1,0,1,2" }, hierarchy.Chunks.Select(chunk => Describe(Assert.Single(chunk.Tables!))));
    }

    private static OfficeDocumentReadResult Read(byte[] content, string name, ReaderOptions? options = null) =>
        ReaderTestReaders.All.ReadDocument(content, name, options);

    private static void Fill(Action<int, int, string> write) {
        for (int row = 0; row < 3; row++) {
            for (int column = 0; column < 3; column++) if (Grid[row][column].Length > 0) write(row, column, Grid[row][column]);
        }
    }

    private static void AssertMergedCells(string expected, OfficeDocumentReadResult result) {
        ReaderTable table = Assert.Single(result.EnumerateTables());
        Assert.Equal(expected, Describe(table));
        Assert.Equal(new[] { "", "Store", "7" }, table.Rows[table.Rows.Count - 1]);
    }

    private static string Describe(ReaderTable table) => Describe(table.MergedCells);

    private static string Describe(IReadOnlyList<ReaderTableMergedCell> cells) =>
        string.Join(" ", cells.Select(static cell => $"{cell.RowIndex},{cell.ColumnIndex},{cell.RowSpan},{cell.ColumnSpan}"));
}
