using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelWorksheetGridLoaderTests {
    private const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string CompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string RowDescentNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";

    [Theory]
    [InlineData("", "xmlns=\"" + MainNamespace + "\"")]
    [InlineData("x:", "xmlns:x=\"" + MainNamespace + "\"")]
    public void First_edit_keeps_grid_markup_through_save(string prefix, string declaration) {
        string grid = "<sheetData><row r=\"1\" spans=\"1:3\" ht=\"24\" customHeight=\"1\" x14ac:dyDescent=\"0.25\">"
            + "<c r=\"A1\"><v>1.50</v></c>"
            + "<c r=\"B1\" t=\"str\"><f>IF(A1&gt;1,&quot;a&amp;b&quot;,&quot;c&quot;)</f><v>a&amp;b</v></c>"
            + "<c r=\"C1\"><f t=\"shared\" ref=\"C1:C2\" si=\"0\">A1*2</f><v>3</v></c></row>"
            + "<row r=\"2\" spans=\"1:3\"><c r=\"C2\"><f t=\"shared\" si=\"0\"/><v>0</v></c></row></sheetData>";
        byte[] package = CreatePackage(Worksheet(prefix, declaration, prefix.Length == 0 ? grid : Prefixed(grid)));

        Worksheet saved = EditAndSave(package);

        Row row = saved.Descendants<Row>().First();
        Assert.Equal("1:3", row.Spans!.InnerText);
        Assert.Equal(24d, row.Height!.Value);
        Assert.True(row.CustomHeight!.Value);
        Assert.Equal(0.25d, row.DyDescent!.Value);
        Cell[] cells = row.Elements<Cell>().ToArray();
        Assert.Equal("1.50", cells[0].CellValue!.Text);
        Assert.Equal(CellValues.String, cells[1].DataType!.Value);
        Assert.Equal("IF(A1>1,\"a&b\",\"c\")", cells[1].CellFormula!.Text);
        Assert.Equal("a&b", cells[1].CellValue!.Text);
        Assert.Equal(CellFormulaValues.Shared, cells[2].CellFormula!.FormulaType!.Value);
        Assert.Equal("C1:C2", cells[2].CellFormula!.Reference!.Value);
        Assert.Equal(0U, cells[2].CellFormula!.SharedIndex!.Value);
        Assert.Empty(saved.Descendants<Row>().ElementAt(1).Elements<Cell>().First().CellFormula!.Text);
    }

    [Theory]
    [InlineData("<sheetData><row r=\"1\"><!-- note --><c r=\"A1\"><v>1</v></c></row></sheetData>")]
    [InlineData("<sheetData><row r=\"1\"><c r=\"A1\" cm=\"1\"><v>1</v></c></row></sheetData>")]
    [InlineData("<sheetData>\n<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>\n</sheetData>")]
    [InlineData("<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>1</t></is></c></row></sheetData>")]
    public void Grid_markup_outside_the_plain_shapes_remains_editable(string grid) {
        Worksheet saved = EditAndSave(CreatePackage(Worksheet(string.Empty, "xmlns=\"" + MainNamespace + "\"", grid)));

        Assert.Equal("A1", saved.Descendants<Cell>().First().CellReference!.Value);
    }

    [Theory]
    [InlineData("<sheetData><row r=\"1\"><c r=\"A1\"><v>1</c></row></sheetData>")]
    [InlineData("<sheetData><row r=\"1\" r=\"2\"/></sheetData>")]
    [InlineData("<sheetData><row r=\"1\" x14ac:dyDescent=\"1\"/></sheetData>")]
    public void Malformed_grid_still_fails_as_xml(string grid) {
        string worksheet = "<worksheet xmlns=\"" + MainNamespace + "\">" + grid + "</worksheet>";
        using var document = ExcelDocument.Load(new MemoryStream(CreatePackage(worksheet)));

        // A plain value does not parse the worksheet; the save that has to write it does.
        Assert.Throws<XmlException>(() => {
            document.Sheets[0].Cell(9, 9).Value(1d);
            document.Save(new MemoryStream());
        });
    }

    [Fact]
    public void Number_text_keeps_its_spelling_when_the_grid_is_rewritten_and_calculated() {
        string[] spellings = {
            "12.5", "-0.25", "1.50", "007", "1E3", "-0", "0.00001", "0.0001", "123456789012345", "1234567890123456",
            "0.30000000000000004", "100000000000000000000", "+4", "5.", ".5"
        };
        string row = string.Concat(spellings.Select((text, index) =>
            "<row r=\"" + (index + 1) + "\"><c r=\"A" + (index + 1) + "\"><v>" + text + "</v></c><c r=\"B" + (index + 1) + "\"><f>A" + (index + 1) + "*2</f></c></row>"));
        byte[] package = CreatePackage(Worksheet(string.Empty, "xmlns=\"" + MainNamespace + "\"", "<sheetData>" + row + "</sheetData>"));

        using var output = new MemoryStream();
        using (var document = ExcelDocument.Load(new MemoryStream(package))) {
            document.Sheets[0].InsertColumns(1, 1);
            document.Calculate();
            document.Save(output);
        }

        output.Position = 0;
        using var saved = SpreadsheetDocument.Open(output, false);
        Row[] rows = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Row>().ToArray();
        Assert.Equal(spellings, rows.Select(item => item.Elements<Cell>().First().CellValue!.Text));
        Assert.Equal(spellings.Select(text => double.Parse(text, System.Globalization.CultureInfo.InvariantCulture) * 2D),
            rows.Select(item => double.Parse(item.Elements<Cell>().Last().CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture)));
    }

    [Fact]
    public void Loaded_value_and_formula_cells_keep_column_order_through_edits_and_column_insert() {
        string grid = "<sheetData><row r=\"1\" spans=\"1:4\">"
            + "<c r=\"A1\" s=\"0\"><v>2</v></c>"
            + "<c r=\"B1\"><f>A1*2</f><v>4</v></c>"
            + "<c r=\"C1\"><v>7</v></c>"
            + "<c r=\"D1\" t=\"str\"><v>tail</v></c></row></sheetData>";
        byte[] package = CreatePackage(Worksheet(string.Empty, "xmlns=\"" + MainNamespace + "\"", grid));

        using var output = new MemoryStream();
        using (var document = ExcelDocument.Load(new MemoryStream(package))) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value(5d);
            sheet.InsertColumns(2);
            sheet.Cell(1, 2).Value("inserted");
            document.Calculate();
            document.Save(output);
        }

        output.Position = 0;
        using var saved = SpreadsheetDocument.Open(output, false);
        Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(saved));
        Cell[] cells = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>().ToArray();
        Assert.Equal(new[] { "A1", "B1", "C1", "D1", "E1" }, cells.Select(cell => cell.CellReference!.Value));
        Assert.Equal("0", cells[0].StyleIndex!.InnerText);
        Assert.Equal("5", cells[0].CellValue!.Text);
        string[] sharedStrings = saved.WorkbookPart.SharedStringTablePart!.SharedStringTable!.Elements<SharedStringItem>().Select(item => item.InnerText).ToArray();
        Assert.Equal(CellValues.SharedString, cells[1].DataType!.Value);
        Assert.Equal("inserted", sharedStrings[int.Parse(cells[1].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture)]);
        Assert.Equal("A1*2", cells[2].CellFormula!.Text);
        Assert.Equal("10", cells[2].CellValue!.Text);
        Assert.Equal("7", cells[3].CellValue!.Text);
        Assert.Equal(CellValues.String, cells[4].DataType!.Value);
        Assert.Equal("tail", cells[4].CellValue!.Text);
    }

    [Fact]
    public void Column_insert_as_first_edit_shifts_cells_and_takes_values_written_into_the_new_columns() {
        string grid = "<sheetData>"
            + "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>2</v></c><c r=\"C1\"><f>SUM(A1:B1)</f></c></row>"
            + "<row r=\"2\"><c r=\"A2\"><v>5</v></c></row>"
            + "<row r=\"3\"><c r=\"A3\"><v>1</v></c><c r=\"B3\"><v>2</v></c><c r=\"C3\"><f>SUM(A3:B3)</f></c></row>"
            + "</sheetData>";
        byte[] package = CreatePackage(Worksheet(string.Empty, "xmlns=\"" + MainNamespace + "\"", grid));

        using var output = new MemoryStream();
        using (var document = ExcelDocument.Load(new MemoryStream(package))) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.InsertColumns(2, 2);
            Assert.Equal(2d, sheet.Cell(1, 4).GetValue<double>());
            sheet.Cell(1, 3).Value(30d);
            sheet.Cell(1, 2).Value(20d);
            sheet.Cell(2, 2).Value(6d);
            sheet.Cell(2, 3).Value(7d);
            sheet.Cell(2, 4).Value(8d);
            sheet.Cell(3, 2).Value(10d);
            document.Calculate();
            document.Save(output);
        }

        output.Position = 0;
        using var saved = SpreadsheetDocument.Open(output, false);
        Row[] rows = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Row>().ToArray();
        string Cells(Row row) => string.Join(" ", row.Elements<Cell>().Select(cell =>
            cell.CellReference!.Value + "=" + (cell.CellFormula is { } formula ? formula.Text + "->" : string.Empty) + cell.CellValue?.Text));
        Assert.Equal("A1=1 B1=20 C1=30 D1=2 E1=SUM(A1:D1)->53", Cells(rows[0]));
        Assert.Equal("A2=5 B2=6 C2=7 D2=8", Cells(rows[1]));
        Assert.Equal("A3=1 B3=10 D3=2 E3=SUM(A3:D3)->13", Cells(rows[2]));
    }

    [Fact]
    public void Worksheet_extensions_do_not_supply_cells_to_the_live_grid() {
        const string extension = "<extLst><ext uri=\"urn:officeimo:worksheet-marker\"><marker xmlns=\"urn:officeimo:worksheet-marker\">"
            + "<row xmlns=\"" + MainNamespace + "\" r=\"1\"><c r=\"A1\"><v>999</v></c></row></marker></ext></extLst>";
        string worksheet = "<worksheet xmlns=\"" + MainNamespace + "\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>" + extension + "</worksheet>";
        using var document = ExcelDocument.Load(new MemoryStream(CreatePackage(worksheet)));
        ExcelSheet sheet = document.Sheets.Single();
        Assert.True(sheet.TryGetCellText(1, 1, out string? before));
        Assert.Equal("1", before);
        sheet.InsertRows(1);

        using var output = new MemoryStream(document.ToBytes());
        using var saved = SpreadsheetDocument.Open(output, false);
        Worksheet current = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        Assert.Equal("A2", current.GetFirstChild<SheetData>()!.Descendants<Cell>().Single().CellReference!.Value);
        System.Xml.Linq.XElement metadata = System.Xml.Linq.XElement.Parse(current.LastChild!.OuterXml);
        Assert.Equal(System.Xml.Linq.XName.Get("extLst", MainNamespace), metadata.Name);
        Assert.Equal("999", metadata.Descendants(System.Xml.Linq.XName.Get("v", MainNamespace)).Single().Value);
    }

    [Fact]
    public void Setting_a_cell_in_an_implicit_row_saves_its_complete_reference() {
        string markup = Worksheet("", $"xmlns=\"{MainNamespace}\"",
            "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row><row/></sheetData>");
        using var document = ExcelDocument.Load(new MemoryStream(CreatePackage(markup)));
        ExcelSheet sheet = document.Sheets.Single();
        Assert.False(sheet.TryGetCellText(2, 1, out _));
        sheet.Cell(2, 1).Value(42);

        using var bytes = new MemoryStream(document.ToBytes(new ExcelSaveOptions { FastPackageWriter = false }));
        using var saved = SpreadsheetDocument.Open(bytes, false);
        Worksheet worksheet = saved.WorkbookPart!.WorksheetParts.Single().Worksheet;
        Assert.Equal(new[] { "A1", "A2" }, worksheet.Descendants<Cell>().Select(cell => cell.CellReference!.Value));
        Assert.Equal("42", worksheet.Descendants<Cell>().Last().CellValue!.Text);
    }

    [Fact]
    public void Worksheet_dimension_counts_an_implicit_cell_after_mixed_compact_and_formula_cells() {
        string markup = Worksheet("", $"xmlns=\"{MainNamespace}\"",
            "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>2</v></c>"
            + "<c r=\"C1\"><v>3</v></c><c><v>4</v></c></row></sheetData>");
        using var document = ExcelDocument.Load(new MemoryStream(CreatePackage(markup)));
        ExcelSheet sheet = document.Sheets.Single();
        ExcelGridRow row = Assert.Single(sheet.GetOrCreateSheetData().Rows);
        Assert.Equal(2, row.CompactCount);
        Assert.Null(row.MarkupCells.Last().Reference);
        sheet.RowHidden(1, true);

        using var bytes = new MemoryStream(document.ToBytes(new ExcelSaveOptions { FastPackageWriter = false }));
        using var saved = SpreadsheetDocument.Open(bytes, false);
        Worksheet worksheet = saved.WorkbookPart!.WorksheetParts.Single().Worksheet;
        Assert.Equal("A1:D1", worksheet.GetFirstChild<SheetDimension>()!.Reference!.Value);
        Assert.Equal("4", worksheet.Descendants<Cell>().Last().CellValue!.Text);
    }

    [Fact]
    public void Saving_preserves_the_declared_prefix_of_row_descent() {
        string markup = $"<worksheet xmlns=\"{MainNamespace}\" xmlns:mc=\"{CompatibilityNamespace}\" "
            + $"xmlns:ac=\"{RowDescentNamespace}\" mc:Ignorable=\"ac\">"
            + "<sheetData><row r=\"1\" ac:dyDescent=\"0.25\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>";
        using var document = ExcelDocument.Load(new MemoryStream(CreatePackage(markup)));
        document.Sheets.Single().RowHidden(1, true);

        using var bytes = new MemoryStream(document.ToBytes(new ExcelSaveOptions { FastPackageWriter = false }));
        using var saved = SpreadsheetDocument.Open(bytes, false);
        using Stream part = saved.WorkbookPart!.WorksheetParts.Single().GetStream(FileMode.Open, FileAccess.Read);
        XElement root = XDocument.Load(part).Root!;
        XElement row = root.Descendants(XName.Get("row", MainNamespace)).Single();
        Assert.Equal(RowDescentNamespace, root.GetNamespaceOfPrefix("ac")!.NamespaceName);
        Assert.Equal("0.25", (string?)row.Attribute(XName.Get("dyDescent", RowDescentNamespace)));
        Assert.Equal("1", (string?)row.Attribute("hidden"));
    }

    [Theory]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2007, "1")]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2010, "2")]
    public void Compatibility_processing_edits_the_cell_from_the_selected_branch(OfficeOpenXmlFileFormatVersion version, string selectedValue) {
        string markup = $"<worksheet xmlns=\"{MainNamespace}\" xmlns:mc=\"{CompatibilityNamespace}\" "
            + "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
            + "<sheetData><row r=\"1\"><mc:AlternateContent>"
            + "<mc:Choice Requires=\"x14\"><c r=\"A1\"><v>2</v></c></mc:Choice>"
            + "<mc:Fallback><c r=\"A1\"><v>1</v></c></mc:Fallback></mc:AlternateContent>"
            + "<c r=\"B1\"><v>3</v></c></row></sheetData></worksheet>";
        using var document = ExcelDocument.Load(new MemoryStream(CreatePackage(markup)), new ExcelLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
                MarkupCompatibilityTargetVersion = version
            }
        });
        ExcelSheet sheet = document.Sheets.Single();
        Assert.True(sheet.TryGetCellText(1, 1, out string? cell));
        Assert.Equal(selectedValue, cell);
        sheet.Cell(1, 1).Value(42);

        using var bytes = new MemoryStream(document.ToBytes(new ExcelSaveOptions { FastPackageWriter = false }));
        using var saved = SpreadsheetDocument.Open(bytes, false);
        Worksheet worksheet = saved.WorkbookPart!.WorksheetParts.Single().Worksheet;
        Assert.Equal(new[] { "A1", "B1" }, worksheet.Descendants<Cell>().Select(c => c.CellReference!.Value));
        Assert.Equal("42", worksheet.Descendants<Cell>().First().CellValue!.Text);
    }

    [Theory]
    [InlineData("", "xmlns=\"" + MainNamespace + "\"")]
    [InlineData("x:", "xmlns:x=\"" + MainNamespace + "\"")]
    public void Page_and_header_settings_of_a_stored_worksheet_read_as_written(string prefix, string declaration) {
        // A cell holds text that looks like a header element, so settings taken from the rows would show it.
        string worksheet = $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<{prefix}worksheet {declaration}>"
            + $"<{prefix}sheetData><{prefix}row r=\"1\"><{prefix}c r=\"A1\" t=\"inlineStr\"><{prefix}is><{prefix}t>&lt;headerFooter&gt;</{prefix}t></{prefix}is></{prefix}c></{prefix}row></{prefix}sheetData>"
            + $"<{prefix}pageMargins left=\"0.5\" right=\"0.6\" top=\"0.7\" bottom=\"0.8\" header=\"0.2\" footer=\"0.3\"/>"
            + $"<{prefix}pageSetup orientation=\"landscape\"/>"
            + $"<{prefix}headerFooter differentFirst=\"1\"><{prefix}oddHeader>&amp;CQuarterly</{prefix}oddHeader></{prefix}headerFooter></{prefix}worksheet>";

        using var document = ExcelDocument.Load(new MemoryStream(CreatePackage(worksheet)));
        ExcelSheet sheet = document.Sheets.Single();

        Assert.Equal(OfficeIMO.OfficePageOrientation.Landscape, sheet.PageSetup.Orientation);
        Assert.Equal(0.6, sheet.PageSetup.Margins!.Right.ToInches(), 6);
        Assert.Equal("Quarterly", sheet.PageSetup.Header.Center.Text);
        Assert.True(sheet.PageSetup.DifferentFirstPage);
        Assert.True(sheet.TryGetCellText(1, 1, out string? cell));
        Assert.Equal("<headerFooter>", cell);
    }

    private static string Worksheet(string prefix, string declaration, string grid) =>
        $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<{prefix}worksheet {declaration} "
        + "xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\">"
        + $"{grid}<{prefix}pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></{prefix}worksheet>";

    private static string Prefixed(string grid) => grid.Replace("</", "\u0001").Replace("<", "<x:").Replace("\u0001", "</x:");

    private static Worksheet EditAndSave(byte[] package) {
        using var output = new MemoryStream();
        using (var document = ExcelDocument.Load(new MemoryStream(package))) {
            document.Sheets[0].Cell(9, 9).Value(1d);
            document.Save(output);
        }
        output.Position = 0;
        using var saved = SpreadsheetDocument.Open(output, false);
        return (Worksheet)saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.CloneNode(true);
    }

    private static byte[] CreatePackage(string worksheetXml) {
        using var package = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            document.AddSheet("Data").Cell(1, 1).Value(1d);
            document.Save(package);
        }
        using (var sdk = SpreadsheetDocument.Open(package, true)) {
            using Stream part = sdk.WorkbookPart!.WorksheetParts.Single().GetStream(FileMode.Create, FileAccess.Write);
            byte[] xml = new UTF8Encoding(false).GetBytes(worksheetXml);
            part.Write(xml, 0, xml.Length);
        }
        return package.ToArray();
    }
}
