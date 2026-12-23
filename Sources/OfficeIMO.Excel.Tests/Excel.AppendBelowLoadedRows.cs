using System.Data;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Tables appended below rows that were read from a file, whose own markup has to survive.</summary>
public sealed class ExcelAppendBelowLoadedRowsTests {
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private const string ExtendedRow =
        "<row r=\"1\" spans=\"1:2\" x14ac:dyDescent=\"0.25\"><c r=\"A1\" t=\"inlineStr\"><is><t>Title</t></is></c>"
        + "<c r=\"B1\"><v>7</v><extLst><ext uri=\"{11111111-2222-3333-4444-555555555555}\"><v:note xmlns:v=\"urn:example:vendor\" v:level=\"2\">kept</v:note></ext></extLst></c></row>";

    [Theory]
    [InlineData("table")]
    [InlineData("cancelable table")]
    [InlineData("reader")]
    [InlineData("objects")]
    public void Appended_rows_leave_extended_markup_of_loaded_rows_unchanged(string source) {
        using var cancellation = new CancellationTokenSource();
        using var input = CreateWorkbookWithExtendedRow();
        using var output = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Load(input)) {
            ExcelSheet sheet = document["Data"];
            switch (source) {
                case "table": sheet.WriteData(CreateRows(), row: 3, column: 2); break;
                case "cancelable table": sheet.WriteData(CreateRows(), row: 3, column: 2, cancellationToken: cancellation.Token); break;
                case "reader":
                    using (IDataReader reader = CreateRows().CreateDataReader()) sheet.InsertDataReader(reader, startRow: 3, startColumn: 2);
                    break;
                default:
                    sheet.AddTable(CreateRows().Rows.Cast<DataRow>().Select(static row => new Dictionary<string, object?> {
                        ["Name"] = row[0], ["Count"] = row[1] == DBNull.Value ? null : row[1], ["When"] = row[2]
                    }), row: 3, column: 2);
                    break;
            }
            document.Save(output);
        }

        XElement loadedRow = ReadRows(output).Single(static row => (string?)row.Attribute("r") == "1");
        Assert.True(XNode.DeepEquals(Normalize(ParseExtendedRow()), Normalize(loadedRow)), loadedRow.ToString());

        output.Position = 0;
        using ExcelDocument saved = ExcelDocument.Load(output);
        Assert.Empty(saved.ValidateDocument());
        ExcelSheet savedSheet = saved["Data"];
        Assert.Equal(new[] { "Name", "Count", "When" }, new[] { Text(savedSheet, 3, 2), Text(savedSheet, 3, 3), Text(savedSheet, 3, 4) });
        Assert.Equal("a & <b>", Text(savedSheet, 4, 2));
        Assert.Equal("5", Text(savedSheet, 4, 3));
        Assert.Equal(" two\nlines ", Text(savedSheet, 5, 2));
        Assert.Equal(string.Empty, Text(savedSheet, 5, 3));
        Assert.Equal(new DateTime(2026, 1, 2), savedSheet.Cell(4, 4).GetValue<DateTime>());
        Assert.Equal(new DateTime(2026, 1, 3), savedSheet.Cell(5, 4).GetValue<DateTime>());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Values_appended_to_a_sheet_with_a_comment_in_its_markup_are_saved(bool addTable) {
        using var input = CreateWorkbookWithExtendedRow("<!-- kept -->");
        using var output = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Load(input)) {
            ExcelSheet sheet = document["Data"];
            var cells = new List<(int Row, int Column, object Value)>();
            for (int row = 3; row < 13; row++) {
                cells.Add((row, 1, "line " + row + "\nnext"));
                cells.Add((row, 2, new DateTime(2026, 1, row)));
                if (row == 12) cells.Add((row, 3, 42));
            }
            sheet.SetValues(cells);
            if (addTable) sheet.AddTable("A3:B11", hasHeaderRow: false, name: "Values");
            document.Save(output);
        }

        output.Position = 0;
        using ExcelDocument saved = ExcelDocument.Load(output);
        ExcelSheet savedSheet = saved["Data"];
        for (int row = 3; row < 13; row++) {
            Assert.Equal("line " + row + "\nnext", Text(savedSheet, row, 1));
            Assert.Equal(new DateTime(2026, 1, row), savedSheet.Cell(row, 2).GetValue<DateTime>());
        }
        Assert.Equal("42", Text(savedSheet, 12, 3));
    }

    private static DataTable CreateRows() {
        var table = new DataTable("Rows");
        table.Columns.Add("Name", typeof(string));
        table.Columns.Add("Count", typeof(int));
        table.Columns.Add("When", typeof(DateTime));
        table.Rows.Add("a & <b>", 5, new DateTime(2026, 1, 2));
        table.Rows.Add(" two\nlines ", DBNull.Value, new DateTime(2026, 1, 3));
        return table;
    }

    private static string Text(ExcelSheet sheet, int row, int column) =>
        sheet.TryGetCellText(row, column, out string? text) ? text ?? string.Empty : string.Empty;

    private static MemoryStream CreateWorkbookWithExtendedRow(string beforeRows = "") {
        var package = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create(package)) {
            document.AddSheet("Data");
            document.Save();
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.Entries.Single(static entry => entry.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal)
                && entry.FullName.EndsWith(".xml", StringComparison.Ordinal));
            string name = entry.FullName;
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(Worksheet(beforeRows));
        }
        package.Position = 0;
        return package;
    }

    private static string Worksheet(string beforeRows = "") =>
        $"<worksheet xmlns=\"{Main}\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
        + "xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\" mc:Ignorable=\"x14ac\">"
        + $"<sheetData>{beforeRows}{ExtendedRow}</sheetData></worksheet>";

    private static XElement ParseExtendedRow() => XElement.Parse(Worksheet()).Descendants(Main + "row").Single();

    // Namespace declarations and prefixes may move; names, attributes and text may not.
    private static XElement Normalize(XElement element) => new(element.Name,
        element.Attributes().Where(static attribute => !attribute.IsNamespaceDeclaration),
        element.HasElements ? element.Elements().Select(Normalize) : element.Value);

    private static List<XElement> ReadRows(MemoryStream package) {
        package.Position = 0;
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        using Stream worksheet = archive.Entries.Single(static entry => entry.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal)
            && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).Open();
        return XElement.Load(worksheet).Descendants(Main + "row").ToList();
    }
}
