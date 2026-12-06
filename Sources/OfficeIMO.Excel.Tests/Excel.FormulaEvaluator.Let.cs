using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void FormulaEvaluator_LetAggregateAndShapeResultsMatchExcel() {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "let-aggregate-and-shape.xlsx");
        string output = Path.Combine(_directoryWithFiles, "LetAggregateAndShape.xlsx");
        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        int compared = 0;
        foreach (string sheet in new[] { "LET Aggregates", "LET Shape", "LET Comparisons" }) {
            var actualCells = ReadLetBoundaryCells(recalculated.WorkbookPart!, sheet).ToDictionary(cell => cell.CellReference!.Value!);
            foreach (Cell expected in ReadLetBoundaryCells(native.WorkbookPart!, sheet)) {
                string address = expected.CellReference!.Value!;
                bool selected = expected.CellFormula?.Text.IndexOf("_xlfn.LET", StringComparison.Ordinal) >= 0;
                if (sheet == "LET Aggregates") selected &= address[0] is 'E' or 'F' or 'G';
                // The IF condition on row 7 is an array expression with array branches.
                if (sheet == "LET Shape" && ExcelA1.ParseCellRef(address).Row == 7) continue;
                if (!selected && (sheet != "LET Comparisons" || address != "C3")) continue;
                Assert.True(actualCells.TryGetValue(address, out Cell? actual) && actual.CellValue != null,
                    $"Missing recalculated cache for {sheet}!{address}.");
                Assert.Equal(expected.DataType?.Value ?? CellValues.Number, actual!.DataType?.Value ?? CellValues.Number);
                Assert.True(expected.CellValue!.Text == actual.CellValue!.Text,
                    $"{sheet}!{address} yielded {actual.CellValue.Text}, expected {expected.CellValue.Text}.");
                Assert.Equal(NormalizeLetSpillRange(expected.CellFormula?.Reference?.Value),
                    NormalizeLetSpillRange(actual.CellFormula?.Reference?.Value));
                compared++;
            }
        }
        Assert.Equal(122, compared);
    }

    private static IEnumerable<Cell> ReadLetBoundaryCells(WorkbookPart part, string sheet) {
        var metadata = part.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name == sheet);
        return ((WorksheetPart)part.GetPartById(metadata.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }

    [Fact]
    public void FormulaEvaluator_LetMatchesExcelScalarAndSpillCaches() {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "lexical-values.xlsx");
        string output = Path.Combine(_directoryWithFiles, "LetValues.xlsx");
        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expectedCells = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        var actualCells = recalculated.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        foreach (string address in Enumerable.Range(1, 18).Where(row => row != 5).Select(row => $"E{row}").Append("F18")) {
            Cell expected = expectedCells[address];
            Cell actual = actualCells[address];
            Assert.NotNull(expected.CellValue);
            Assert.Equal(expected.CellValue!.Text, actual.CellValue?.Text);
            Assert.Equal(expected.DataType?.Value ?? CellValues.Number, actual.DataType?.Value ?? CellValues.Number);
            Assert.Equal(NormalizeLetSpillRange(expected.CellFormula?.Reference?.Value),
                NormalizeLetSpillRange(actual.CellFormula?.Reference?.Value));
        }
    }

    [Fact]
    public void FormulaEvaluator_LetKeepsDependencyCellsOutsideItsScope() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Sheet");
        document.SetNamedFormula("price", "7", save: false);
        sheet.Cell(1, 1).Formula("LET(price,2,B1+price)");
        sheet.Cell(1, 2).Formula("price");

        Assert.Equal(2, document.Calculate());
        Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? result));
        Assert.Equal("9", result);
        Assert.Contains("_xlfn.LET(_xlpm.price,2,B1+_xlpm.price)",
            sheet.GetFormulaCells().Select(cell => cell.Formula));
    }

    [Fact]
    public void FormulaEvaluator_LetKeepsNamedIndirectAndBoundReferenceSemantics() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Sheet");
        sheet.Cell(1, 1).Value(7);
        sheet.Cell(1, 2).Value(99);
        sheet.Cell(2, 1).Formula("UNKNOWN()");
        document.SetNamedFormula("Target", "Sheet!$A$1", save: false);
        document.SetNamedFormula("LocalTarget", "Sheet!$A$1", scope: sheet, save: false);
        sheet.Cell(1, 5).Formula("LET(Target,B1,INDIRECT(\"Target\"))");
        sheet.Cell(2, 5).Formula("LET(LocalTarget,B1,INDIRECT(\"LocalTarget\"))");
        sheet.Cell(3, 5).Formula("LET(data,A1:A100001,ROWS(data))");
        sheet.Cell(4, 5).Formula("LET(data,A1:A2,INDEX(data,1))");
        sheet.Cell(5, 5).Formula("LET(label,\"red,blue\",label)");

        Assert.Equal(5, document.Calculate());
        var actual = sheet.GetFormulaCells().Where(cell => cell.CellReference!.StartsWith("E", StringComparison.Ordinal))
            .OrderBy(cell => cell.CellReference).ToArray();
        Assert.Equal(new[] { "7", "7", "100001", "7", "red,blue" }, actual.Select(cell => cell.CachedValue));
        Assert.Equal("_xlfn.LET(_xlpm.label,\"red,blue\",_xlpm.label)", actual[4].Formula);
    }

    [Fact]
    public void FormulaEvaluator_LetBindsArrayComparisonForFilter() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Sheet");
        sheet.Cell(1, 1).Value(-1);
        sheet.Cell(2, 1).Value(2);
        sheet.Cell(3, 1).Value(3);
        sheet.SetDynamicArrayFormula("E1", "LET(mask,A1:A3>0,FILTER(A1:A3,mask))");

        Assert.Equal(1, document.Calculate());
        string output = Path.Combine(_directoryWithFiles, "LetFilter.xlsx");
        document.Save(output);
        using var saved = ExcelDocumentReader.Open(output);
        Assert.Equal(new object[] { 2d, 3d }, saved.GetSheet("Sheet").ReadRange("E1:E2").Cast<object?>().ToArray());
    }

    private static string? NormalizeLetSpillRange(string? range) =>
        range != null && range.IndexOf(':') < 0 ? range + ":" + range : range;
}
