using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("three-d-references", "March", "April's Close")]
    [InlineData("three-d-after-interior-insert", "March", "Added Month", "April's Close")]
    [InlineData("three-d-after-endpoint-delete", "March", "Added Month")]
    public void FormulaEvaluator_ThreeDimensionalReferencesMatchExcelCaches(string fixture, params string[] otherSheets) {
        const string resultSheet = "3D Results";
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture + ".xlsx");
        string output = Path.Combine(_directoryWithFiles, fixture + ".xlsx");

        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);

            var sheet = document[resultSheet];
            var expectedDependencies = otherSheets.Prepend("Feb").Select(name => name + "!A1")
                .OrderBy(address => address, StringComparer.OrdinalIgnoreCase);
            foreach (string address in new[] { "B1", "B2", "B3" }) {
                var formula = sheet.GetFormulaCells().Single(cell => cell.CellReference == address);
                Assert.Equal(expectedDependencies, formula.Dependencies);
            }
        }

        AssertThreeDimensionalCaches(fixture, source, output);
    }

    [Fact]
    public void FormulaEvaluator_DeletingAnEndpointMatchesExcelSheetSpans() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "three-d-after-interior-insert.xlsx");
        string expected = Path.Combine(fixtures, "three-d-after-endpoint-delete.xlsx");
        string output = Path.Combine(_directoryWithFiles, "three-d-officeimo-endpoint-delete.xlsx");

        using (var document = ExcelDocument.Load(source)) {
            document.RemoveWorksheet("April's Close");
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
            var expectedDependencies = new[] { "Added Month!A1", "Feb!A1", "March!A1" };
            var formulas = document["3D Results"].GetFormulaCells();
            foreach (string address in new[] { "B1", "B2", "B3" })
                Assert.Equal(expectedDependencies, formulas.Single(cell => cell.CellReference == address).Dependencies);
        }

        AssertThreeDimensionalCaches("3D after workbook endpoint removal", expected, output);
    }

    [Fact]
    public void FormulaEvaluator_ThreeDimensionalStatisticalBoundariesMatchExcelCaches() {
        const string fixture = "three-d-statistical-boundaries.xlsx";
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, fixture);
        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
        }

        AssertThreeDimensionalCaches(fixture, source, output, "Results", 14);
    }

    [Fact]
    public void FormulaEvaluator_ThreeDimensionalSpansSkipInteriorChartSheets() {
        const string fixture = "three-d-chart-endpoints.xlsx";
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, fixture);
        string uncached = Path.Combine(_directoryWithFiles, "Uncached-" + fixture);
        File.Copy(source, uncached);
        using (var workbook = SpreadsheetDocument.Open(uncached, true)) {
            ReadThreeDimensionalFormulaCells(workbook, "Results").Single(cell => cell.CellReference == "B1").CellValue = null;
        }
        using (var document = ExcelDocument.Load(uncached)) {
            document.Calculate();
            document.Save(output);
        }

        AssertThreeDimensionalCaches(fixture, source, output, "Results", 4);
    }

    [Fact]
    public void FormulaEvaluator_ExternalPathIsNotATwoSheetSpan() {
        const string fixture = "three-d-chart-endpoints.xlsx";
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string edited = Path.Combine(_directoryWithFiles, "ExternalPath-" + fixture);
        File.Copy(source, edited);
        using (var workbook = SpreadsheetDocument.Open(edited, true)) {
            Cell external = ReadThreeDimensionalFormulaCells(workbook, "Results").Single(cell => cell.CellReference == "B1");
            external.CellFormula = new CellFormula(@"SUM('C:\Reports\[Budget.xlsx]Jan'!A1)");
            Assert.Equal("7", external.CellValue?.Text);
        }

        using var document = ExcelDocument.Load(edited);
        document.Calculate();
        Assert.True(document["Results"].TryGetCachedFormulaValue(1, 2, out string? cache));
        Assert.Equal("7", cache);
    }

    [Theory]
    [InlineData(null, "3d-original.xlsx")]
    [InlineData("Sheet1", "3d-delete-first.xlsx")]
    [InlineData("Sheet3", "3d-delete-last.xlsx")]
    public void FormulaEvaluator_RepeatedThreeDimensionalQualifierMatchesExcel(string? removedSheet, string expectedFixture) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "3d-original.xlsx");
        string expected = Path.Combine(fixtures, expectedFixture);
        string output = Path.Combine(_directoryWithFiles, "Recalculated-" + expectedFixture);
        using (var document = ExcelDocument.Load(source)) {
            if (removedSheet != null) document.RemoveWorksheet(removedSheet);
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
        }

        using var native = SpreadsheetDocument.Open(expected, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        Cell[] expectedSummary = ReadThreeDimensionalFormulaCells(native, "Summary", "A");
        var actualSummary = ReadThreeDimensionalFormulaCells(recalculated, "Summary", "A")
            .ToDictionary(cell => cell.CellReference!.Value!);
        Assert.Equal(4, expectedSummary.Length);
        foreach (Cell expectedCell in expectedSummary) {
            Cell actualCell = actualSummary[expectedCell.CellReference!.Value!];
            Assert.Equal(expectedCell.DataType?.Value ?? CellValues.Number, actualCell.DataType?.Value ?? CellValues.Number);
            Assert.Equal(expectedCell.CellValue!.Text, actualCell.CellValue!.Text);
            if (expectedCell.CellReference is { Value: "A1" or "A4" }) {
                Assert.Equal(expectedCell.CellFormula!.Text, actualCell.CellFormula!.Text);
            }
        }
    }

    private static void AssertThreeDimensionalCaches(string fixture, string source, string output,
        string resultSheet = "3D Results", int cacheCount = 106) {
        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expectedCells = ReadThreeDimensionalFormulaCells(native, resultSheet);
        var actualCells = ReadThreeDimensionalFormulaCells(recalculated, resultSheet).ToDictionary(cell => cell.CellReference!.Value!);
        Assert.Equal(cacheCount, expectedCells.Length);
        foreach (Cell expected in expectedCells) {
            string address = expected.CellReference!.Value!;
            Cell actual = actualCells[address];
            CellValues type = expected.DataType?.Value ?? CellValues.Number;
            Assert.Equal(type, actual.DataType?.Value ?? CellValues.Number);
            Assert.Equal(expected.CellFormula!.Text, actual.CellFormula!.Text);
            string? nativeCache = expected.CellValue?.Text;
            string? actualCache = actual.CellValue?.Text;
            if (type == CellValues.Number) {
                double nativeNumber = double.Parse(nativeCache!, CultureInfo.InvariantCulture);
                Assert.True(double.TryParse(actualCache, NumberStyles.Float, CultureInfo.InvariantCulture, out double actualNumber)
                    && Math.Abs(nativeNumber - actualNumber) <= 1e-12 * Math.Max(1, Math.Abs(nativeNumber)),
                    $"{fixture}!{address}: Excel={nativeCache}, OfficeIMO={actualCache}.");
            } else {
                Assert.Equal(nativeCache, actualCache);
            }
        }
    }

    [Theory]
    [InlineData(false, "9000")]
    [InlineData(true, "#DIV/0!")]
    public void FormulaEvaluator_ThreeDimensionalRangesDoNotConsumeUnevaluatedCaches(bool error, string staleCache) {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "three-d-references.xlsx");
        string edited = Path.Combine(_directoryWithFiles, "StaleSpan-" + error + ".xlsx");
        File.Copy(source, edited);
        using (var workbook = SpreadsheetDocument.Open(edited, true)) {
            var part = workbook.WorkbookPart!;
            var sheet = part.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name == "March");
            var worksheet = ((WorksheetPart)part.GetPartById(sheet.Id!)).Worksheet!;
            Cell precedent = worksheet.Descendants<Cell>().Single(cell => cell.CellReference == "A1");
            precedent.CellFormula = new CellFormula("UNSUPPORTED3DORACLE()");
            precedent.DataType = error ? CellValues.Error : CellValues.Number;
            precedent.CellValue = new CellValue(staleCache);
        }

        using var document = ExcelDocument.Load(edited);
        document.Calculate();
        var results = document["3D Results"];
        foreach (string address in new[] { "B1", "B2", "B3" }) {
            var formula = results.GetFormulaCells().Single(cell => cell.CellReference == address);
            Assert.Equal("10", formula.CachedValue);
        }
    }

    private static Cell[] ReadThreeDimensionalFormulaCells(SpreadsheetDocument workbook, string resultSheet, string addressPrefix = "B") {
        var part = workbook.WorkbookPart!;
        var sheet = part.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name == resultSheet);
        return ((WorksheetPart)part.GetPartById(sheet.Id!)).Worksheet!.Descendants<Cell>()
            .Where(cell => cell.CellFormula != null && cell.CellReference!.Value!.StartsWith(addressPrefix, StringComparison.Ordinal))
            .ToArray();
    }
}
