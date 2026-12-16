using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Fact]
    public void FormulaEvaluator_RandomArraysMatchDesktopExcelCacheInvariants() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string[] cases = File.ReadAllLines(Path.Combine(fixtures, "random-functions-cases.tsv"));
        double? priorDraw = null;
        for (int pass = 1; pass <= 2; pass++) {
            string file = $"random-functions-pass-{pass}.xlsx";
            string source = Path.Combine(fixtures, file);
            string output = Path.Combine(_directoryWithFiles, file);
            using (var document = ExcelDocument.Load(source)) {
                if (pass == 1) document.ClearCachedFormulaResults();
                document.Calculate();
                document.Save(output);
            }

            using var native = SpreadsheetDocument.Open(source, false);
            using var recalculated = SpreadsheetDocument.Open(output, false);
            using var originalValues = ExcelDocumentReader.Open(source);
            using var recalculatedValues = ExcelDocumentReader.Open(output);
            var expected = ReadRandomFormulaCells(native);
            var actual = ReadRandomFormulaCells(recalculated);
            foreach (string entry in cases) {
                string[] fields = entry.Split('\t');
                string address = fields[0];
                Cell oracle = expected[address], calculated = actual[address];
                Assert.Equal(oracle.CellFormula!.Text, calculated.CellFormula!.Text);
                Assert.Equal(oracle.CellFormula.FormulaType?.Value, calculated.CellFormula.FormulaType?.Value);
                Assert.Equal(oracle.CellMetaIndex != null, calculated.CellMetaIndex != null);
                Assert.Equal(RandomSpillReference(oracle), RandomSpillReference(calculated));
                if (fields[1].Length > 0) {
                    var nativeError = originalValues.GetSheet("Native").ReadRange(address + ":" + address)[0, 0];
                    var actualError = recalculatedValues.GetSheet("Native").ReadRange(address + ":" + address)[0, 0];
                    Assert.Equal(fields[1], nativeError);
                    Assert.Equal(nativeError, actualError);
                    continue;
                }

                int rows = int.Parse(fields[2], CultureInfo.InvariantCulture), columns = int.Parse(fields[3], CultureInfo.InvariantCulture);
                double first = double.Parse(fields[4], CultureInfo.InvariantCulture), last = double.Parse(fields[5], CultureInfo.InvariantCulture);
                (int top, int left) = ExcelA1.ParseCellRef(address);
                for (int row = top; row < top + rows; row++) {
                    for (int column = left; column < left + columns; column++) {
                        string reference = ExcelA1.CellReference(row, column);
                        double original = ReadRandomCache(expected[reference], reference);
                        double fresh = ReadRandomCache(actual[reference], reference);
                        AssertRandomCacheBounds(original, first, last, fields[6], reference);
                        AssertRandomCacheBounds(fresh, first, last, fields[6], reference);
                        if (first == last) Assert.Equal(original, fresh);
                    }
                }
            }

            double draw = AssertRandomDependents(actual);
            AssertRandomDependents(expected);
            if (priorDraw.HasValue) Assert.NotEqual(priorDraw.Value, draw);
            priorDraw = draw;
        }
    }

    private static double AssertRandomDependents(Dictionary<string, Cell> cells) {
        double draw = ReadRandomCache(cells["D2"], "D2");
        foreach (string address in new[] { "E2", "F2", "G2" }) Assert.Equal(draw, ReadRandomCache(cells[address], address));
        double doubled = ReadRandomCache(cells["H2"], "H2");
#if NETFRAMEWORK
        // Framework parses the two decimal caches independently and can round one to the adjacent double.
        Assert.InRange(Math.Abs(BitConverter.DoubleToInt64Bits(draw * 2) - BitConverter.DoubleToInt64Bits(doubled)), 0L, 1L);
#else
        Assert.Equal(draw * 2, doubled);
#endif
        return draw;
    }

    private static double ReadRandomCache(Cell cell, string address) {
        Assert.Equal(CellValues.Number, cell.DataType?.Value ?? CellValues.Number);
        Assert.True(cell.CellValue != null, $"Missing numeric cache at {address}.");
        return double.Parse(cell.CellValue!.Text, CultureInfo.InvariantCulture);
    }

    private static void AssertRandomCacheBounds(double number, double lower, double upper, string kind, string address) {
        Assert.InRange(number, lower, upper);
        if (kind == "Exclusive") Assert.True(number < upper, $"{address} must be below its upper bound.");
        if (kind == "Whole") Assert.Equal(Math.Truncate(number), number);
    }

    private static string? RandomSpillReference(Cell cell) {
        string? reference = cell.CellFormula?.Reference?.Value;
        string address = cell.CellReference!.Value!;
        return reference == address + ":" + address ? address : reference;
    }

    private static Dictionary<string, Cell> ReadRandomFormulaCells(SpreadsheetDocument workbook) {
        var part = workbook.WorkbookPart!;
        var sheet = part.Workbook!.Sheets!.Elements<Sheet>().Single();
        return ((WorksheetPart)part.GetPartById(sheet.Id!.Value!)).Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
    }
}
