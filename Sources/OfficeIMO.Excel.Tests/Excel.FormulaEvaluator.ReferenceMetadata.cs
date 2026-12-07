using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("reference-metadata-native.xlsx", "HYPERLINK", 'B', 53)]
    [InlineData("reference-metadata-native.xlsx", "AreasCases", 'B', 40)]
    [InlineData("areas-compound-references-native.xlsx", "Areas", 'F', 48)]
    public void FormulaEvaluator_ReferenceMetadataMatchesDesktopExcelCaches(string fixture, string sheetName, char column, int expectedCount) {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, $"reference-metadata-{sheetName}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var actual = ReadReferenceMetadataCells(recalculated, sheetName).ToDictionary(cell => cell.CellReference!.Value!);
        int compared = 0;
        foreach (Cell oracle in ReadReferenceMetadataCells(native, sheetName)) {
            string address = oracle.CellReference!.Value!;
            if (oracle.CellFormula is null || address.Length < 2 || address[0] != column || !char.IsDigit(address[1])) continue;
            int row = int.Parse(address.Substring(1), System.Globalization.CultureInfo.InvariantCulture);
            // These controls depend on regional number text, the REPT limit or table totals selection.
            if (sheetName == "HYPERLINK" && (row == 24 || row is >= 56 and <= 64) || sheetName == "AreasCases" && row == 25) continue;
            string location = $"{sheetName}!{address} ({oracle.CellFormula.Text})";
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
            Assert.Equal(oracle.CellFormula.Text, result!.CellFormula!.Text);
            Assert.True((oracle.DataType?.Value ?? CellValues.Number) == (result.DataType?.Value ?? CellValues.Number),
                $"Wrong cache type for {location}.");
            Assert.True(result.CellValue != null, $"Missing cache value for {location}.");
            Assert.Equal(oracle.CellValue!.Text, result.CellValue!.Text);
            compared++;
        }
        Assert.Equal(expectedCount, compared);
    }

    [Theory]
    [InlineData("HYPERLINK(B1&\"\")", "example.invalid", true)]
    [InlineData("HYPERLINK(\"#A1\",B1&\"\")", "Old label", true)]
    [InlineData("AREAS(OFFSET(A1,B1,0) A1)", "0", false)]
    [InlineData("IFERROR(AREAS(OFFSET(A1,B1,0)),42)", null, false)]
    public void FormulaEvaluator_ReferenceMetadataLeavesUnevaluatedOperandsUncached(string formula, string? cached, bool text) {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("References");
        sheet.Cell(1, 1).Value(1d);
        sheet.Cell(1, 2).Formula("UNSUPPORTED()");
        if (cached != null) {
            var source = sheet.TryGetExistingCell(1, 2)!;
            source.ValueText = cached;
            source.ValueType = text ? ExcelCellValueType.String : ExcelCellValueType.Number;
        }
        sheet.Cell(1, 3).Formula(formula);
        Assert.Equal(0, workbook.Calculate());
        Assert.Null(sheet.InspectFormulas().Formulas.Single(result => result.CellReference == "C1").CachedValue);
    }

    private static IEnumerable<Cell> ReadReferenceMetadataCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
