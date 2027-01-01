using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader.Excel;
using OfficeIMO.Reader.OpenDocument;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Worksheet content that has to survive distant cells, limits, missing results and links outside the cell values.</summary>
public sealed class ReaderSheetContentLossTests {
    private const string Data = "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>Name</v></c></row><row r=\"2\"><c r=\"A2\" t=\"str\"><v>First</v></c></row>";

    [Theory]
    [InlineData("<row r=\"1048576\"><c r=\"Z1048576\" s=\"0\"/></row>")]
    [InlineData("<row r=\"1048576\"><c r=\"Z1048576\" s=\"0\"><v></v></c></row>")]
    [InlineData("<row><c r=\"XFD900\" s=\"0\"/></row>")]
    public void StyledCellWithoutAValueDoesNotExtendTheSheet(string styled) {
        OfficeDocumentReadResult result = ReaderTestReaders.Excel()
            .ReadDocument(Workbook(Data + styled, styled.Replace("<row>", "<row r=\"900\">") + Data), "styled.xlsx");

        Assert.Equal(2, result.Tables.Count);
        Assert.All(result.Tables, table => {
            Assert.Equal(new[] { "Name" }, table.Columns);
            Assert.Equal(new[] { "First" }, table.Rows.Select(row => Assert.Single(row)));
        });
        Assert.DoesNotContain(result.Chunks, chunk => chunk.Warnings is { Count: > 0 });
    }

    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 2)]
    [InlineData(false, 90)]
    public void DistantValuesAreReadWithoutTheBlankRowsBetweenThem(bool outOfOrder, int stretches) {
        int[] rows = Enumerable.Range(1, stretches).Select(index => index * 10_000).ToArray();
        string distant = string.Concat((outOfOrder ? Enumerable.Reverse(rows) : rows)
            .Select(row => $"<row r=\"{row}\"><c r=\"Z{row}\"><v>{row}</v></c></row>"));

        OfficeDocumentReadResult result = ReaderTestReaders.Excel()
            .ReadDocument(Workbook(outOfOrder ? distant + Data : Data + distant), "sparse.xlsx");

        Assert.Equal(new[] { "First" }.Concat(rows.Select(row => row.ToString())),
            result.Tables.SelectMany(table => table.Rows).Select(row => string.Concat(row)).Where(text => text.Length > 0));
        Assert.True(result.Tables.Sum(table => table.Rows.Count) <= rows.Length + 1);
        Assert.Contains(rows[0].ToString(), result.Tables.Single(table => table.Rows.Any(row => row.Contains(rows[0].ToString()))).Location!.A1Range!);
        Assert.Contains(result.Chunks[0].Warnings!, warning => warning.EndsWith("rows in long blank stretches of the sheet were left out.", StringComparison.Ordinal));
    }

    [Fact]
    public void OpenWorkbookWithDistantValuesIsReadWithoutTheBlankRows() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(2, 1).Value("First");
        sheet.Cell(900_000, 26).Value("Last");

        OfficeDocumentReadResult result = document.ReadDocument("open.xlsx");

        Assert.Equal(new[] { "First", "Last" }, result.Tables.SelectMany(table => table.Rows).Select(row => string.Concat(row)));
    }

    [Fact]
    public void RangeOverWholeColumnsReadsItsValues() {
        OfficeDocumentReadResult result = ReaderTestReaders.Excel(a1Range: "A1:Z1048576").ReadDocument(Workbook(Data), "range.xlsx");

        ReaderTable table = Assert.Single(result.Tables);
        Assert.Equal(new[] { "Name" }, table.Columns);
        Assert.Equal("First", Assert.Single(Assert.Single(table.Rows)));
    }

    [Fact]
    public void SheetOverTheCellLimitDoesNotCostTheOtherSheets() {
        string big = string.Concat(Enumerable.Range(1, 6).Select(row => $"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c></row>"));
        byte[] workbook = Workbook(big, Data);
        OfficeDocumentReader Reader(long limit, string? sheet = null) => new OfficeDocumentReaderBuilder()
            .AddExcelHandler(new ReaderExcelOptions { MaxProjectedCells = limit, SheetName = sheet }).Build();

        // The small sheet keeps the cells it needs, and the big one gets the rest.
        OfficeDocumentReadResult limited = Reader(5).ReadDocument(workbook, "limited.xlsx");
        Assert.Equal(new[] { "Sheet1: 2 3", "Sheet2: First" }, limited.Tables.Select(table => table.Location!.Sheet + ": " + string.Join(" ", table.Rows.Select(row => row[0]))));
        Assert.Contains(limited.Diagnostics, item => item.Message.Contains("first 3 of 6 rows of worksheet 'Sheet1'") && item.Message.Contains("excel.MaxProjectedCells"));

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => Reader(1, "Sheet1").ReadDocument(workbook, "limited.xlsx"));
        Assert.Equal("excel.MaxProjectedCells", error.LimitName);
        Assert.Equal(new[] { "Sheet1", "Sheet2" }, Reader(8).ReadDocument(workbook, "limited.xlsx").Tables.Select(table => table.Location!.Sheet));
    }

    [Fact]
    public void BlankColumnsDoNotCountAndKeepTheNamesOfTheOthers() {
        string rows = string.Concat(Enumerable.Range(1, 200).Select(row => $"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c><c r=\"XFD{row}\"><v>{row * 1000}</v></c></row>"));
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { HasHeaderRow = false, MaxProjectedCells = 400 }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(Workbook(rows), "wide.xlsx");

        Assert.All(result.Tables, table => Assert.Equal(new[] { "Column1", "Column16384" }, table.Columns));
        Assert.Equal(new[] { "200", "200000" }, result.Tables.SelectMany(table => table.Rows).Last());
        Assert.Contains(result.Chunks[0].Warnings!, warning => warning.StartsWith("16", StringComparison.Ordinal) && warning.EndsWith("columns in long blank stretches of the sheet were left out.", StringComparison.Ordinal));
    }

    [Fact]
    public void RowsOutOfOrderAreReadBelowTheLimitForOneDenseRange() {
        string rows = string.Concat(new[] { 3, 1, 2, 900 }.Select(row => $"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c></row>"));
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions {
            HasHeaderRow = false, ReadOptions = new ExcelReaderOptions { MaxRangeCells = 2 }
        }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(Workbook(rows), "order.xlsx");

        Assert.Equal(new[] { "1", "2", "3", "900" }, result.Tables.SelectMany(table => table.Rows).Select(row => Assert.Single(row)));
    }

    [Fact]
    public void RowsOutOfOrderKeepTheirValuesInEveryChunk() {
        string rows = string.Concat(Enumerable.Range(1, 500).Reverse().Select(row => $"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c><c r=\"XFD{row}\"><v>{row * 1000}</v></c></row>"));
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { HasHeaderRow = false }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(Workbook(rows), "order.xlsx");

        Assert.Equal(Enumerable.Range(1, 500).Select(row => $"{row}|{row * 1000}"), result.Tables.SelectMany(table => table.Rows).Select(row => string.Join("|", row)));
    }

    [Fact]
    public void AMergedHeaderBesideLeftOutColumnsKeepsItsSpan() {
        const string rows = "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>Anchor</v></c><c r=\"XFC1\" t=\"str\"><v>Group</v></c></row><row r=\"2\"><c r=\"XFD2\" t=\"str\"><v>Value</v></c></row>";

        OfficeDocumentReadResult result = ReaderTestReaders.Excel().ReadDocument(Workbook(new[] { rows }, "<mergeCells count=\"1\"><mergeCell ref=\"XFC1:XFD1\"/></mergeCells>"), "merged.xlsx");

        ReaderTable table = Assert.Single(result.Tables);
        Assert.Equal(new[] { "Anchor", "Group", "Column16384" }, table.Columns);
        ReaderTableMergedCell merged = Assert.Single(table.MergedCells);
        Assert.Equal((-1, 1, 2), (merged.RowIndex, merged.ColumnIndex, merged.ColumnSpan));
    }

    [Theory]
    [InlineData("A1:A1048576", 1000, 500)]
    [InlineData("A1:A400000", 201, 1_000_000)]
    public void BlankHeaderRowDoesNotTakeTheFirstValueAsColumnName(string range, int row, long limit) {
        var options = new ReaderExcelOptions { A1Range = range, MaxProjectedCells = limit };
        OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder().AddExcelHandler(options).Build()
            .ReadDocument(Workbook($"<row r=\"{row}\"><c r=\"A{row}\"><v>7</v></c></row>"), "header.xlsx");

        ReaderTable table = Assert.Single(result.Tables, item => item.Rows.Any(cells => cells[0] == "7"));
        Assert.Equal("Column1", Assert.Single(table.Columns));
    }

    [Fact]
    public void WorkbookTableDoesNotBringBackTheRowsOverTheCellLimit() {
        using var document = ExcelDocument.Create();
        ExcelSheet big = document.AddSheet("Big");
        for (int row = 1; row <= 6; row++) big.Cell(row, 1).Value("Big " + row);
        big.AddTable("A1:A6", name: "Large");
        ExcelSheet small = document.AddSheet("Small");
        small.Cell(1, 1).Value("Name");
        small.Cell(2, 1).Value("First");
        small.AddTable("A1:A2", name: "Little");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { MaxProjectedCells = 5 }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(document.ToBytes(), "tables.xlsx");

        Assert.Contains(result.Diagnostics, item => item.Message.Contains("first 3 of 6 rows of worksheet 'Big'"));
        Assert.Contains(result.Tables, table => table.Title == "Little");
        Assert.DoesNotContain(result.Tables, table => table.Title == "Large");
        Assert.Contains("Big 3", result.GetText());
        Assert.DoesNotContain("Big 4", result.GetText());
    }

    [Fact]
    public void WorkbookTableWithBlankRowsAtItsEndAppearsOnceInTheText() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Amount");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(5);
        sheet.AddTable("A1:B40", name: "Sales");

        string text = ReaderTestReaders.Excel().ReadDocument(document.ToBytes(), "table.xlsx").GetText();

        Assert.Equal(text.IndexOf("North", StringComparison.Ordinal), text.LastIndexOf("North", StringComparison.Ordinal));
        Assert.Contains("North", text);
    }

    [Fact]
    public void FormulaLinksAndLinksOnCellsWithoutARecordAreListed() {
        const string cells = "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>item-7</v></c>" +
            "<c r=\"B1\" t=\"str\"><f>HYPERLINK(\"https://example.test/a\",\"Literal\")</f><v>Literal</v></c>" +
            "<c r=\"C1\" t=\"str\"><f>HYPERLINK(\"https://example.test/\"&amp;A1,\"Built\")</f><v>Built</v></c>" +
            "<c r=\"D1\" t=\"str\"><f>HYPERLINK(\"#Sheet2!A1\",\"Jump\")</f><v>Jump</v></c>" +
            "<c r=\"E1\" t=\"str\"><f>IF(A1=\"\",\"\",HYPERLINK(\"https://example.test/hidden\"))</f><v>x</v></c></row>";
        const string links = "<hyperlinks><hyperlink ref=\"G9\" location=\"Sheet2!A2\" tooltip=\"Blank cell\"/>" +
            "<hyperlink ref=\"H9:J20\" location=\"Sheet2!A1\"/></hyperlinks>";

        OfficeDocumentReadResult result = ReaderTestReaders.Excel().ReadDocument(Workbook(new[] { cells, Data }, links), "links.xlsx");

        Assert.Equal(new[] {
            "uri|https://example.test/a|Literal|B1", "uri|https://example.test/item-7|Built|C1", "internal|Sheet2!A1|Jump|D1",
            "internal|Sheet2!A2|Blank cell|G9", "internal|Sheet2!A1||H9"
        }, result.Links.Select(link => $"{link.Kind}|{link.Uri ?? link.DestinationName}|{link.Text}|{link.Location!.A1Range}"));
        Assert.Contains(result.Diagnostics, item => item.Message.StartsWith("1 HYPERLINK formula(s)", StringComparison.Ordinal));
    }

    [Fact]
    public void FormulaLinkThatChangesWithEachCalculationIsReportedInsteadOfGuessed() {
        const string cells = "<row r=\"1\"><c r=\"A1\"><f>RAND()</f><v>0.5</v></c>" +
            "<c r=\"B1\" t=\"str\"><f>HYPERLINK(\"https://example.test/\"&amp;RAND(),\"Random\")</f><v>Random</v></c>" +
            "<c r=\"C1\" t=\"str\"><f>HYPERLINK(\"https://example.test/\"&amp;TEXT(NOW(),\"yyyy\"),\"Dated\")</f><v>Dated</v></c>" +
            "<c r=\"D1\" t=\"str\"><f>HYPERLINK(\"https://example.test/\"&amp;A1,\"Saved\")</f><v>Saved</v></c></row>";

        OfficeDocumentReadResult result = ReaderTestReaders.Excel().ReadDocument(Workbook(cells), "volatile.xlsx");

        Assert.Equal("https://example.test/0.5", Assert.Single(result.Links).Uri);
        Assert.Contains(result.Diagnostics, item => item.Message.StartsWith("2 HYPERLINK formula(s)", StringComparison.Ordinal));
    }

    [Fact]
    public void FormulaLinkThatNeedsAFormulaSavedWithoutAResultIsReportedInsteadOfCutShort() {
        const string cells = "<row r=\"1\"><c r=\"A1\"><f>\"item-\"&amp;7</f></c>" +
            "<c r=\"B1\" t=\"str\"><f>HYPERLINK(\"https://example.test/\"&amp;A1,\"Joined\")</f><v>Joined</v></c>" +
            "<c r=\"C1\" t=\"str\"><f>HYPERLINK(\"https://example.test/\"&amp;SUM(A1:A1),\"Range\")</f><v>Range</v></c>" +
            "<c r=\"D1\" t=\"str\"><f>HYPERLINK(IF(A1=\"\",\"https://example.test/none\",\"https://example.test/some\"),\"Choice\")</f><v>Choice</v></c>" +
            "<c r=\"E1\" t=\"str\"><f>HYPERLINK(\"https://example.test/\"&amp;Sheet2!A1,\"Other sheet\")</f><v>Other sheet</v></c>" +
            "<c r=\"F1\" t=\"str\"><f>HYPERLINK(\"https://example.test/saved\"&amp;Z1,\"Blank text\")</f><v>Blank text</v></c><c r=\"Z1\" t=\"str\"><f>\"\"&amp;\"\"</f><v></v></c></row>";
        const string other = "<row r=\"1\"><c r=\"A1\"><f>1+1</f></c></row>";

        OfficeDocumentReadResult result = ReaderTestReaders.Excel().ReadDocument(Workbook(cells, other), "unsaved.xlsx");

        Assert.Equal("https://example.test/saved", Assert.Single(result.Links).Uri);
        Assert.Contains(result.Diagnostics, item => item.Message.StartsWith("4 HYPERLINK formula(s)", StringComparison.Ordinal));
    }

    [Fact]
    public void FormulaThatOnlyMentionsHyperlinkInATextIsNotReportedAsALink() {
        const string cells = "<row r=\"1\"><c r=\"A1\" t=\"str\"><f>\"Use HYPERLINK(\"\"address\"\")\"</f><v>Use it</v></c>" +
            "<c r=\"B1\"><f>MYHYPERLINK(1)</f><v>1</v></c></row>";

        OfficeDocumentReadResult result = ReaderTestReaders.Excel().ReadDocument(Workbook(cells), "mention.xlsx");

        Assert.Empty(result.Links);
        Assert.DoesNotContain(result.Diagnostics, item => item.Message.Contains("HYPERLINK"));
    }

    [Fact]
    public void WorkbookTableLeavesOutLongBlankStretchesLikeItsSheet() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(2, 1).Value("First");
        sheet.Cell(60, 1).Value("Near");
        sheet.Cell(1000, 1).Value("Last");
        sheet.AddTable("A1:A1000", name: "Names");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { MaxProjectedCells = 61 }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(document.ToBytes(), "sparse.xlsx");

        ReaderTable table = Assert.Single(result.Tables);
        Assert.Equal("Names", table.Title);
        Assert.Equal(60, table.Rows.Count);
        Assert.Equal(new[] { "First", "Near", "Last" }, table.Rows.Select(row => row[0]).Where(text => text.Length > 0));
        Assert.Equal(999, table.TotalRowCount);
        Assert.False(table.Truncated);
        Assert.Contains(result.Diagnostics, item => item.Message.Contains("939 blank row(s)") && item.Message.Contains("'Names'"));
    }

    [Fact]
    public void WorkbookTableWiderThanTheCellLimitLeavesItsRowsInTheSheetTable() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value("Row " + row);
        sheet.AddTable("A1:C3", false, "Wide");
        byte[] content = document.ToBytes();
        int width = ReaderTestReaders.Excel().ReadDocument(content, "wide.xlsx").Tables.Single().Columns.Count;
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { MaxProjectedCells = 8 }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(content, "wide.xlsx");

        Assert.Equal(3, width);
        Assert.Contains("Row 3", result.Tables.SelectMany(table => table.Rows).SelectMany(row => row));
        Assert.DoesNotContain(result.Tables, table => table.Title == "Wide");
        Assert.Contains(result.Diagnostics, item => item.Message.Contains("'Wide'") && item.Message.Contains("excel.MaxProjectedCells"));
    }

    [Fact]
    public void SheetTableStaysWhenOnlySomeOfItsWorkbookTablesFit() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 3; row++) {
            sheet.Cell(row, 1).Value("Left " + row);
            sheet.Cell(row, 3).Value("Right " + row);
        }
        sheet.AddTable("A1:A3", false, "Fits");
        sheet.AddTable("C1:Z3", false, "Wide");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { MaxProjectedCells = 9 }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(document.ToBytes(), "tables.xlsx");

        Assert.Contains(result.Tables, table => table.Title == "Fits");
        Assert.Contains("Right 3", result.Tables.SelectMany(table => table.Rows).SelectMany(row => row));
        Assert.Contains(result.Diagnostics, item => item.Message.Contains("'Wide'"));
    }

    [Fact]
    public void RowsCutAboveAWorkbookTableDoNotRepeatItInTheText() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 6; row++) sheet.Cell(row, 1).Value("Row " + row);
        sheet.Cell(1100, 1).Value("Last value");
        sheet.AddTable("A900:A1100", false, "Late");

        OfficeDocumentReadResult result = ReaderTestReaders.Excel().ReadDocument(document.ToBytes(), "late.xlsx", new ReaderOptions { MaxTableRows = 3 });

        string text = result.GetText();
        Assert.Contains("Last value", text);
        Assert.Equal(text.IndexOf("Last value", StringComparison.Ordinal), text.LastIndexOf("Last value", StringComparison.Ordinal));
    }

    [Fact]
    public void WorkbookTableWithoutRoomForItsBlankRowsIsTruncated() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(2, 1).Value("First");
        sheet.AddTable("A1:A40", name: "Names");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { MaxProjectedCells = 2 }).Build();

        ReaderTable table = Assert.Single(reader.ReadDocument(document.ToBytes(), "blank.xlsx").Tables);

        Assert.Equal(2, table.Rows.Count);
        Assert.Equal(39, table.TotalRowCount);
        Assert.True(table.Truncated);
    }

    [Fact]
    public void WorkbookTableCutByTheRowLimitIsReported() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 6; row++) sheet.Cell(row, 1).Value("Row " + row);
        sheet.AddTable("A1:A6", name: "Rows");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { ChunkRows = 2 }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(document.ToBytes(), "cut.xlsx", new ReaderOptions { MaxTableRows = 3 });

        Assert.True(Assert.Single(result.Tables).Truncated);
        Assert.Contains(result.Diagnostics, item => item.Message.Contains("'Rows'") && item.Message.Contains("MaxTableRows"));
    }

    [Fact]
    public void OpenDocumentFormulaWithoutAnA1FormIsShownAsWritten() {
        using var spreadsheet = OdsDocument.Create();
        spreadsheet.AddSheet("Data").Cell(0, 0).Formula = "of:=[.A1048577]";

        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(spreadsheet.ToBytes(), "large.ods");

        Assert.Equal("of:=[.A1048577]", Assert.Single(result.Chunks).Text);
    }

    [Fact]
    public void OpenDocumentRangeListsTheLinksOfItsOwnCells() {
        using var spreadsheet = OdsDocument.Create();
        OdsSheet sheet = spreadsheet.AddSheet("Data");
        sheet.Cell(0, 0).SetHyperlink("Repeated", "https://example.test/repeated");
        sheet.Cell(0, 3).SetHyperlink("Outside", "https://example.test/outside");
        XElement content = spreadsheet.Package.GetXml("content.xml").Root!;
        XElement row = content.Descendants(OdfNamespaces.Table + "table-row").First();
        row.SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 3);
        row.Elements(OdfNamespaces.Table + "table-cell").First().SetAttributeValue(OdfNamespaces.Table + "number-columns-repeated", 2);
        // More spaces than one text may hold; reading a range without this cell must not depend on it.
        row.Descendants(OdfNamespaces.Text + "a").Last().Add(new XElement(OdfNamespaces.Text + "s", new XAttribute(OdfNamespaces.Text + "c", 100_000_000)));
        spreadsheet.Package.MarkXmlDirty("content.xml");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddOpenDocumentHandler(new ReaderOpenDocumentOptions { A1Range = "B2:B3" }).Build();

        OfficeDocumentLink link = Assert.Single(reader.ReadDocument(spreadsheet.ToBytes(), "range.ods").Links);

        Assert.Equal("https://example.test/repeated", link.Uri);
        Assert.Equal("B2", link.Location!.A1Range);
    }

    [Fact]
    public void OpenDocumentSheetKeepsHeaderFormulaAndLinks() {
        using var spreadsheet = OdsDocument.Create();
        OdsSheet sheet = spreadsheet.AddSheet("Data");
        sheet.Cell(0, 0).SetString("Region");
        sheet.Cell(0, 1).SetString("Total");
        sheet.Cell(1, 0).SetHyperlink("North", "https://example.test/north");
        sheet.Cell(1, 1).Formula = "of:=SUM([.C1:.C2])";
        sheet.Cell(2, 0).SetHyperlink("South", "#Data.A1");
        sheet.Cell(2, 1).Formula = "of:=\"\"";
        sheet.Cell(2, 1).SetString(string.Empty);

        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(spreadsheet.ToBytes(), "report.ods");

        ReaderChunk chunk = Assert.Single(result.Chunks);
        Assert.Equal(new[] { "Region\tTotal", "North\t=SUM(C1:C2)", "South\t" }, chunk.Text.Split(new[] { Environment.NewLine }, StringSplitOptions.None));
        Assert.Contains("Region", result.GetText());
        Assert.StartsWith("1 formula(s)", Assert.Single(chunk.Warnings!), StringComparison.Ordinal);
        Assert.Equal(new[] { "https://example.test/north|North|A2", "Data.A1|South|A3" },
            result.Links.Select(link => $"{link.Uri ?? link.DestinationName}|{link.Text}|{link.Location!.A1Range}"));
    }

    [Fact]
    public void OpenDocumentSheetWithMoreLinksThanTheLimitIsStillRead() {
        using var spreadsheet = OdsDocument.Create();
        OdsSheet sheet = spreadsheet.AddSheet("Data");
        for (int row = 0; row < 3; row++) sheet.Cell(row, 0).SetHyperlink("Link " + row, "https://example.test/" + row);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler(new ReaderOpenDocumentOptions { MaxLinks = 2 }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(spreadsheet.ToBytes(), "links.ods");

        Assert.Equal(2, result.Links.Count);
        Assert.Contains("Link 2", result.GetText());
        Assert.Contains(result.Diagnostics, item => item.Code == "ODF_LINKS_TRUNCATED");
    }

    private static byte[] Workbook(params string[] sheetRows) => Workbook(sheetRows, string.Empty);

    /// <summary>Writes the sheets as given; the library itself would tidy up what these tests are about.</summary>
    private static byte[] Workbook(string[] sheetRows, string afterFirstSheetData) {
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var output = new MemoryStream();
        using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            void Add(string name, string xml) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(xml);
            }
            string Each(Func<int, string> text) => string.Concat(Enumerable.Range(1, sheetRows.Length).Select(text));
            Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                Each(n => $"<Override PartName=\"/xl/worksheets/sheet{n}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>") + "</Types>");
            Add("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                $"<Relationship Id=\"rId1\" Type=\"{relationships}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Add("xl/workbook.xml", $"<workbook xmlns=\"{main}\" xmlns:r=\"{relationships}\"><sheets>" +
                Each(n => $"<sheet name=\"Sheet{n}\" sheetId=\"{n}\" r:id=\"rId{n}\"/>") + "</sheets></workbook>");
            Add("xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                Each(n => $"<Relationship Id=\"rId{n}\" Type=\"{relationships}/worksheet\" Target=\"worksheets/sheet{n}.xml\"/>") + "</Relationships>");
            for (int index = 0; index < sheetRows.Length; index++) {
                Add($"xl/worksheets/sheet{index + 1}.xml", $"<worksheet xmlns=\"{main}\"><sheetData>{sheetRows[index]}</sheetData>" +
                    (index == 0 ? afterFirstSheetData : string.Empty) + "</worksheet>");
            }
        }
        return output.ToArray();
    }
}
