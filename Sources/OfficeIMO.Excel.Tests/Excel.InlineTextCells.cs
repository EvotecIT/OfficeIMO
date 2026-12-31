using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Sheets whose cells hold their text inline, as streaming exporters write them.</summary>
public sealed partial class ExcelInlineTextCellTests {
    private const string Namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    // The reader keeps rows compactly unless a row has an attribute it leaves to the XML tree, as this one does.
    private const string TreeOnlyRow = " outlineLevel=\"0\"";

    [Theory]
    [InlineData("", "plain", "<t>plain</t>")]
    [InlineData("x:", "Zażółć 漢字 😀", "<t>Zażółć 漢字 😀</t>")]
    [InlineData("", "  kept  ", "<t xml:space=\"preserve\">  kept  </t>")]
    [InlineData("", "   ", "<t xml:space=\"preserve\">   </t>")]
    [InlineData("x:", "a<b> & \"c\" 'd'", "<t>a&lt;b&gt; &amp; &quot;c&quot; &apos;d&apos;</t>")]
    [InlineData("", "one\ntwo\tthree", "<t>one&#10;two&#x9;three</t>")]
    [InlineData("", "", "<t/>")]
    public void Inline_text_is_read_without_an_xml_tree_of_the_sheet_and_saved_unchanged(string prefix, string expected, string markup) {
        using var document = ExcelDocument.Load(new MemoryStream(Package(Row(1, markup, string.Empty), prefix)));
        ExcelSheet sheet = document.Sheets[0];

        Assert.True(sheet.GetOrCreateSheetData().UsesCompactRows);
        Assert.True(sheet.TryGetCellText(1, 1, out string? text));
        Assert.Equal(expected, text);

        sheet.Cell(9, 9).Value(1d);
        Cell saved = Save(document).First();
        Assert.Equal(CellValues.InlineString, saved.DataType!.Value);
        Assert.Equal(expected, saved.InlineString!.Text!.Text);
        Assert.Equal(markup.Contains("preserve") ? "preserve" : null, saved.InlineString.Text.Space?.InnerText);
    }

    [Fact]
    public void Formula_results_outside_ascii_are_read_without_an_xml_tree_of_the_sheet() {
        const string row = "<row r=\"1\"><c r=\"A1\" t=\"str\"><f>\"żół\"&amp;\"ty\"</f><v>żółty</v></c></row>";
        using var document = ExcelDocument.Load(new MemoryStream(Package(row, string.Empty)));
        ExcelSheet sheet = document.Sheets[0];

        Assert.True(sheet.GetOrCreateSheetData().UsesCompactRows);
        Assert.True(sheet.TryGetCellText(1, 1, out string? text));
        Assert.Equal("żółty", text);

        sheet.Cell(9, 9).Value(1d);
        Cell saved = Save(document).First();
        Assert.Equal("\"żół\"&\"ty\"", saved.CellFormula!.Text);
        Assert.Equal("żółty", saved.CellValue!.Text);
    }

    public static TheoryData<string> Edits => new() {
        "number", "decimal", "boolean", "date", "text", "blank", "formula", "array", "rows", "columns", "delete", "sort", "replace", "style"
    };

    [Theory]
    [MemberData(nameof(Edits))]
    public void Editing_inline_text_saves_the_cells_an_xml_tree_saves(string edit) {
        string[] compact = EditedCells(edit, string.Empty, compactRows: true);
        string[] tree = EditedCells(edit, TreeOnlyRow, compactRows: false);

        Assert.Equal(tree, compact);
        // A cell shows its value or its inline text; one that holds both keeps the text it no longer has.
        Assert.DoesNotContain(compact, cell => cell.Contains("<is>") && (cell.Contains("<v>") || cell.Contains("<f")));
    }

    private static string[] EditedCells(string edit, string rowAttribute, bool compactRows) {
        string rows = Row(1, "<t>Żółw</t>", rowAttribute) + Row(2, "<t xml:space=\"preserve\"> b </t>", rowAttribute)
            + Row(3, "<t>a</t>", rowAttribute) + Row(4, "<t>c</t>", rowAttribute);
        using var document = ExcelDocument.Load(new MemoryStream(Package(rows, string.Empty)));
        ExcelSheet sheet = document.Sheets[0];
        Assert.Equal(compactRows, sheet.GetOrCreateSheetData().UsesCompactRows);
        switch (edit) {
            case "number": sheet.Cell(2, 1).Value(5d); break;
            case "decimal": sheet.Cell(2, 1).Value(5.25m); break;
            case "boolean": sheet.Cell(2, 1).Value(true); break;
            case "date": sheet.Cell(2, 1).Value(new DateTime(2026, 1, 2)); break;
            case "text": sheet.Cell(2, 1).Value("nowy"); break;
            case "blank": sheet.Cell(2, 1).Value((object?)null); break;
            case "formula": sheet.Cell(2, 1).Formula("B2*2"); break;
            case "array": sheet.SetArrayFormula("A2:A3", "B2:B3*2"); break;
            case "rows": sheet.InsertRows(2, 2); break;
            case "columns": sheet.InsertColumns(1); break;
            case "delete": sheet.DeleteRows(2); break;
            case "sort": sheet.SortUsedRangeByHeader("Żółw"); break;
            case "replace": sheet.ReplaceAll("b", "ß"); break;
            case "style": sheet.Cell(2, 1).Bold(); break;
        }
        return Save(document).Select(cell => cell.OuterXml).ToArray();
    }

    private static string Row(int row, string markup, string attribute) =>
        $"<row r=\"{row}\"{attribute}><c r=\"A{row}\" t=\"inlineStr\"><is>{markup}</is></c><c r=\"B{row}\"><v>{row}</v></c></row>";

    private static List<Cell> Save(ExcelDocument document) {
        using var output = new MemoryStream();
        document.Save(output);
        output.Position = 0;
        using var saved = SpreadsheetDocument.Open(output, false);
        return saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>().Select(cell => (Cell)cell.CloneNode(true)).ToList();
    }

    private static byte[] Package(string rows, string prefix) {
        string declaration = prefix.Length == 0 ? "xmlns" : "xmlns:" + prefix.TrimEnd(':');
        string xml = "<sheetData>" + rows + "</sheetData>";
        if (prefix.Length != 0) xml = xml.Replace("</", "\u0001").Replace("<", "<" + prefix).Replace("\u0001", "</" + prefix);
        using var package = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            document.AddSheet("Data").Cell(1, 1).Value(1d);
            document.Save(package);
        }
        using (var sdk = SpreadsheetDocument.Open(package, true)) {
            using Stream part = sdk.WorkbookPart!.WorksheetParts.Single().GetStream(FileMode.Create, FileAccess.Write);
            byte[] bytes = new UTF8Encoding(false).GetBytes($"<{prefix}worksheet {declaration}=\"{Namespace}\">{xml}</{prefix}worksheet>");
            part.Write(bytes, 0, bytes.Length);
        }
        return package.ToArray();
    }
}
