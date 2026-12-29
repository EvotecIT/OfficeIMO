using System.Globalization;
using System.IO.Compression;
using System.Text;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    // The changed worksheet is compressed while it is written, and its dimension is known only at the end. Later reads,
    // edits and saves of the same document start from it.
    [Theory]
    [InlineData("")]
    [InlineData("<sheetPr><tabColor rgb=\"FF00FF00\"/></sheetPr>")]
    [InlineData("<dimension ref=\"A1\"/>")]
    [InlineData("<sheetPr/><dimension ref=\"A1:C9000\"/>")]
    [InlineData("long comment")]
    public void DeferredSave_KeepsLargeWorksheetsAcrossEditsAndSaves(string beforeCells) {
        if (beforeCells == "long comment") beforeCells = "<!--" + new string('x', 2_000_000) + "--><dimension ref=\"A1\"/>";
        const int rows = 9000;
        string path = Path.Combine(_directoryWithFiles, "DeferredRepeatedSaves.xlsx");
        var cells = new StringBuilder();
        for (int row = 1; row <= rows; row++) {
            cells.Append("<row r=\"").Append(row).Append("\"><c r=\"A").Append(row).Append("\"><v>").Append(row).Append("</v></c><c r=\"B").Append(row)
                .Append("\"><v>2</v></c><c r=\"C").Append(row).Append("\"><f>IF(A").Append(row).Append("&gt;=1,A").Append(row).Append("*B").Append(row).Append(",0)</f><v>0</v></c></row>");
        }
        WriteWorksheetWorkbook(path, beforeCells + "<sheetData>" + cells + "</sheetData>");

        using var document = ExcelDocument.Load(path);
        ExcelSheet sheet = document["Data"];
        for (int row = 1; row <= rows; row += 2) sheet.Cell(row, 2).Value(0.5);
        Assert.Equal(rows, document.Calculate());
        Check(row => row % 2 == 1 ? row * 0.5 : row * 2D, "A1:C9000");

        sheet.Cell(rows + 5, 5).Value("late");
        sheet.Cell(2, 2).Value(10);
        document.Calculate();
        Check(row => row == 2 ? 20 : row % 2 == 1 ? row * 0.5 : row * 2D, "A1:E9005");

        void Check(Func<int, double> expected, string dimension) {
            using var saved = new MemoryStream();
            document.Save(saved);
            Assert.Equal(ExcelSavePackageWriter.OwnedPackage, document.LastSaveDiagnostics!.Writer);
            saved.Position = 0;
            using (var package = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true))
            using (var reader = new StreamReader(package.Entries.Single(entry => entry.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal)
                && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).Open())) {
                Assert.True(saved.Length < 1_000_000);
                string xml = reader.ReadToEnd();
                Assert.Contains(beforeCells.Substring(0, Math.Max(0, beforeCells.IndexOf("<dimension", StringComparison.Ordinal))), xml);
                Assert.Contains("ref=\"" + dimension + "\"", xml);
                System.Xml.Linq.XDocument.Parse(xml);
            }
            saved.Position = 0;
            using var reopened = ExcelDocument.Load(saved);
            for (int row = 1; row <= rows; row++) {
                Assert.True(reopened["Data"].TryGetCachedFormulaValue(row, 3, out string? value));
                Assert.Equal(expected(row), double.Parse(value!, CultureInfo.InvariantCulture));
            }
        }
    }

    // ClosedXML and the Open XML SDK prefix the spreadsheet namespace. The sheet is calculated and written like one without.
    [Theory]
    [InlineData("x")]
    [InlineData("ż")]
    public void DeferredSave_WritesPrefixedWorksheetsLikeUnprefixedOnes(string prefix) {
        const string cells = "<sheetData>"
            + "<row r=\"1\"><c r=\"A1\" s=\"0\"><v>1.5</v></c><c r=\"B1\" t=\"str\"><v>a&amp;b</v></c><c r=\"D1\"><f>A1*2</f><v>0</v></c><c r=\"E1\"/></row>"
            + "<row r=\"2\"><c r=\"A2\" t=\"n\"><v>7</v></c><c r=\"B2\" t=\"inlineStr\"><is><t>in line</t></is></c><c r=\"C2\" t=\"b\"><v>1</v></c><c r=\"D2\"><f ca=\"1\">IF(A2&gt;5,A2,0)</f></c></row>"
            + "<row r=\"3\"/><row r=\"5\"><c r=\"A5\"><v>4</v></c><c r=\"D5\"><f>SUM(A1:A5)</f><v>0</v></c></row></sheetData>";
        string unprefixed = Save(string.Empty), prefixed = Save(prefix + ":");
        Assert.Contains("<v>3</v>", unprefixed);
        Assert.Contains("<v>112.5</v>", unprefixed);
        Assert.Equal(unprefixed, prefixed.Replace("<" + prefix + ":", "<").Replace("</" + prefix + ":", "</").Replace("xmlns:" + prefix + "=", "xmlns="));

        string Save(string p) {
            string path = Path.Combine(_directoryWithFiles, "DeferredPrefixed.xlsx");
            WriteWorksheetWorkbook(path, System.Text.RegularExpressions.Regex.Replace(cells, "<(/?)(?=[a-z])", "<$1" + p), p);
            using var document = ExcelDocument.Load(path);
            ExcelSheet sheet = document["Data"];
            sheet.Cell(2, 1).Value(100);
            sheet.Cell(1, 3).Value("between");
            sheet.Cell(3, 2).Value(true);
            sheet.Cell(4, 1).Value(7);
            sheet.Cell(5, 1).Bold();
            Assert.Equal(3, document.Calculate());
            using var saved = new MemoryStream();
            document.Save(saved);
            Assert.Equal(ExcelSavePackageWriter.OwnedPackage, document.LastSaveDiagnostics!.Writer);
            saved.Position = 0;
            using var package = new ZipArchive(saved, ZipArchiveMode.Read);
            using var reader = new StreamReader(package.Entries.Single(entry => entry.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal)
                && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).Open());
            return reader.ReadToEnd();
        }
    }

    // A list searched again and again is indexed; every search has to find what reading the list from the top finds.
    [Fact]
    public void FormulaEvaluator_RepeatedExactLookupsFindTheFirstMatch() {
        using var document = ExcelDocument.Create();
        ExcelSheet list = document.AddSheet("List");
        for (int row = 1; row <= 50; row++) {
            list.Cell(row, 1).Value("Item " + row.ToString(CultureInfo.InvariantCulture));
            list.Cell(row, 2).Value(row);
        }
        list.Cell(7, 1).Value("5");
        list.Cell(8, 1).Value(5);
        list.Cell(9, 1).Value(true);
        list.Cell(10, 1).Value(1);
        list.Cell(40, 1).Value("ITEM 12");
        list.Cell(41, 1).Value(5);

        ExcelSheet sheet = document.AddSheet("Search");
        string[] searches = { "\"item 12\"", "5", "\"5\"", "TRUE", "1", "\"Item 40\"", "\"Item 5?\"", "\"Item 1*\"" };
        string[] expected = { "12", "8", "7", "9", "10", "#N/A", "50", "1" };
        list.Cell(1, 1).Value("Item 1x");
        for (int round = 0; round < 3; round++) {
            for (int index = 0; index < searches.Length; index++) {
                int row = round * searches.Length + index + 1;
                sheet.Cell(row, 1).Formula("MATCH(" + searches[index] + ",List!$A$1:$A$50,0)");
                sheet.Cell(row, 2).Formula("VLOOKUP(" + searches[index] + ",List!$A$1:$B$50,2,FALSE)");
            }
        }
        document.Calculate();
        for (int row = 1; row <= 3 * searches.Length; row++) {
            for (int column = 1; column <= 2; column++) {
                Assert.True(sheet.TryGetCachedFormulaValue(row, column, out string? value));
                Assert.Equal(expected[(row - 1) % searches.Length], value);
            }
        }
    }

    private static void WriteWorksheetWorkbook(string path, string worksheetContent, string prefix = "") {
        using (var document = ExcelDocument.Create()) {
            document.AddSheet("Data").Cell(1, 1).Value(1);
            document.Save(path);
        }
        using ZipArchive package = ZipFile.Open(path, ZipArchiveMode.Update);
        string name = package.Entries.Single(entry => entry.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal)
            && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).FullName;
        package.GetEntry(name)!.Delete();
        using var writer = new StreamWriter(package.CreateEntry(name).Open(), new UTF8Encoding(false));
        string declaration = prefix.Length == 0 ? "xmlns" : "xmlns:" + prefix.TrimEnd(':');
        writer.Write("<" + prefix + "worksheet " + declaration + "=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" + worksheetContent + "</" + prefix + "worksheet>");
    }
}
