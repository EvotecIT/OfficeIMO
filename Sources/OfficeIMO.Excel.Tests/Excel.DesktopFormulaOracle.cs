using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Xunit.Abstractions;

namespace OfficeIMO.Tests;

public sealed class ExcelDesktopFormulaOracleTests {
    private readonly ITestOutputHelper _output;

    public ExcelDesktopFormulaOracleTests(ITestOutputHelper output) {
        _output = output;
    }

    [Theory]
    [InlineData("FormulaOracle1900", false)]
    [InlineData("FormulaOracle1904", true)]
    public void RecalculatedResultsMatchDesktopExcelCaches(string workbookName, bool date1904) {
        string directory = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Excel.Tests", "Fixtures", "DesktopFormulaOracle");
        string path = Path.Combine(directory, workbookName + ".xlsx");
        using var oracle = SpreadsheetDocument.Open(path, false);
        Assert.Equal(date1904, oracle.WorkbookPart!.Workbook.WorkbookProperties?.Date1904?.Value ?? false);

        using var workbook = ExcelDocument.Load(path);
        workbook.ClearCachedFormulaResults();
        Assert.All(workbook.InspectFormulas().Formulas, formula => Assert.False(formula.HasCachedValue));
        workbook.Calculate();

        using var output = new MemoryStream();
        workbook.Save(output);
        output.Position = 0;
        using var recalculated = SpreadsheetDocument.Open(output, false);
        Assert.Equal(date1904, recalculated.WorkbookPart!.Workbook.WorkbookProperties?.Date1904?.Value ?? false);
        var expectedGaps = File.ReadLines(Path.Combine(directory, "expected-gaps.tsv"))
            .Where(line => line.StartsWith(workbookName + "\t", StringComparison.Ordinal))
            .Select(line => line.Split('\t'))
            .ToDictionary(fields => fields[1], fields => fields[2] + "\t" + fields[3]);
        var inspection = workbook.InspectFormulas().Formulas.ToDictionary(formula => formula.SheetName + "!" + formula.CellReference);
        var failures = new List<string>();
        int matching = 0;
        int mismatching = 0;
        int unsupported = 0;

        foreach ((string sheetName, WorksheetPart nativePart) in Worksheets(oracle.WorkbookPart)) {
            WorksheetPart actualPart = Worksheets(recalculated.WorkbookPart).Single(sheet => sheet.Name == sheetName).Part;
            var expectedCells = nativePart.Worksheet.GetFirstChild<SheetData>()!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            var actualCells = actualPart.Worksheet.GetFirstChild<SheetData>()!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);

            foreach (Cell anchor in expectedCells.Values.Where(cell => cell.CellFormula != null && cell.CellReference!.Value!.StartsWith("D", StringComparison.Ordinal))) {
                string address = anchor.CellReference!.Value!;
                string key = sheetName + "!" + address;
                string[] cells = FormulaResultCells(anchor).ToArray();
                var differences = new List<string>();
                foreach (string reference in cells) {
                    var expected = ReadCache(oracle.WorkbookPart, expectedCells[reference]);
                    Assert.NotEqual("missing", expected.Kind);
                    actualCells.TryGetValue(reference, out Cell? actualCell);
                    var actual = ReadCache(recalculated.WorkbookPart, actualCell);
                    if (!CacheMatches(expected, actual)) {
                        differences.Add($"{reference}={actual.Kind}:{actual.Value}");
                    }
                }

                bool hasExpectedGap = expectedGaps.TryGetValue(key, out string? expectedGap);
                expectedGaps.Remove(key);
                if (differences.Count == 0) {
                    matching++;
                    if (hasExpectedGap) failures.Add($"{key} now matches Excel; remove its expected gap.");
                    continue;
                }

                string outcome = inspection[key].IsSupportedByOfficeIMO ? "mismatch" : "unsupported";
                if (outcome == "unsupported") unsupported++;
                else mismatching++;
                string observed = outcome + "\t" + string.Join(", ", differences);
                if (!hasExpectedGap || !StringComparer.Ordinal.Equals(expectedGap, observed)) {
                    failures.Add($"{workbookName}\t{key}\t{observed}\t{anchor.CellFormula!.Text}");
                }
            }
        }

        Assert.True(matching > 0, "No fixture formulas matched Excel.");
        _output.WriteLine($"{workbookName}: {matching} matching, {mismatching} mismatching, {unsupported} unsupported formula anchors.");
        Assert.Empty(expectedGaps);
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
    }

    private static IEnumerable<(string Name, WorksheetPart Part)> Worksheets(WorkbookPart workbook) {
        foreach (Sheet sheet in workbook.Workbook.Sheets!.Elements<Sheet>()) {
            yield return (sheet.Name!.Value!, (WorksheetPart)workbook.GetPartById(sheet.Id!.Value!));
        }
    }

    private static IEnumerable<string> FormulaResultCells(Cell anchor) {
        string? range = anchor.CellFormula!.Reference?.Value;
        if (range == null || range == anchor.CellReference!.Value) {
            yield return anchor.CellReference!.Value!;
            yield break;
        }

        Assert.True(ExcelA1.TryParseRange(range, out int top, out int left, out int bottom, out int right), range);
        for (int row = top; row <= bottom; row++) {
            for (int column = left; column <= right; column++) {
                yield return ExcelA1.ColumnIndexToLetters(column) + row.ToString(CultureInfo.InvariantCulture);
            }
        }
    }

    private static (string Kind, string Value) ReadCache(WorkbookPart workbook, Cell? cell) {
        if (cell?.InlineString is InlineString inline) return ("text", inline.InnerText);
        if (cell?.CellValue is not CellValue value) return ("missing", "");
        CellValues? type = cell.DataType?.Value;
        if (type == CellValues.SharedString) {
            int index = int.Parse(value.Text, CultureInfo.InvariantCulture);
            return ("text", workbook.SharedStringTablePart!.SharedStringTable.Elements<SharedStringItem>().ElementAt(index).InnerText);
        }
        if (type == CellValues.String) return ("text", value.Text);
        if (type == CellValues.Boolean) return ("boolean", value.Text);
        if (type == CellValues.Error) return (cell.ValueMetaIndex == null ? "error" : "rich-error", value.Text);
        return ("number", value.Text);
    }

    private static bool CacheMatches((string Kind, string Value) expected, (string Kind, string Value) actual) {
        if (expected.Kind != actual.Kind) return false;
        if (expected.Kind != "number") return StringComparer.Ordinal.Equals(expected.Value, actual.Value);
        double expectedNumber = double.Parse(expected.Value, CultureInfo.InvariantCulture);
        double actualNumber = double.Parse(actual.Value, CultureInfo.InvariantCulture);
        return Math.Abs(expectedNumber - actualNumber) <= 1e-10 * Math.Max(1, Math.Abs(expectedNumber));
    }
}
