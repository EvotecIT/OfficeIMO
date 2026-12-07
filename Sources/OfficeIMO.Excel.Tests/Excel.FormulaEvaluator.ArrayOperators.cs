using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(3, 3, 73)]
    [InlineData(5, 5, 77)]
    [InlineData(3, 5, 77)]
    public void FormulaEvaluator_DynamicArrayOperatorsMatchExcelSpills(int sourceSize, int resultSize, int cacheCount) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, $"array-operators-size{sourceSize}.xlsx");
        string expected = Path.Combine(fixtures, $"array-operators-size{resultSize}.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"ArrayOperators-{sourceSize}-{resultSize}.xlsx");
        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            if (sourceSize != resultSize) document["Source"].Cell(1, 10).Value(resultSize);
            document.Calculate();
            document.Save(output);
            Assert.True(document["Results"].TryGetCachedFormulaValue(70, 2, out string? blocked));
            Assert.Equal("#SPILL!", blocked);
        }

        using var native = SpreadsheetDocument.Open(expected, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expectedCells = ReadArrayOperatorCells(native);
        var actualCells = ReadArrayOperatorCells(recalculated);
        var addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var anchor in expectedCells.Values.Where(cell => cell.CellFormula != null)) {
            string address = anchor.CellReference!.Value!;
            string nativeReference = anchor.CellFormula!.Reference?.Value ?? address;
            string actualReference = actualCells[address].CellFormula?.Reference?.Value ?? address;
            Assert.Equal(NormalizeArrayOperatorReference(nativeReference), NormalizeArrayOperatorReference(actualReference));

            if (!ExcelA1.TryParseRange(nativeReference, out int top, out int left, out int bottom, out int right)) {
                addresses.Add(address);
                continue;
            }

            for (int row = top; row <= bottom; row++)
                for (int column = left; column <= right; column++)
                    addresses.Add(ExcelA1.CellReference(row, column));
        }

        Assert.Equal(cacheCount, addresses.Count);
        foreach (string address in addresses) {
            var nativeCell = expectedCells[address];
            Assert.True(actualCells.TryGetValue(address, out Cell? actualCell), $"Missing calculated cell {address}.");
            Assert.Equal(nativeCell.DataType?.Value ?? CellValues.Number, actualCell!.DataType?.Value ?? CellValues.Number);
            Assert.True(nativeCell.CellValue?.Text == actualCell.CellValue?.Text && actualCell.CellValue != null,
                $"{address} yielded {actualCell.CellValue?.Text}, expected {nativeCell.CellValue?.Text}.");
        }
    }

    [Fact]
    public void FormulaEvaluator_DynamicConcatenationReportsTextOverflowPerElement() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Results");
        string text = new string('x', 32_766);
        sheet.Cell(1, 1).Value(text);
        sheet.SetDynamicArrayFormula("B1", "SEQUENCE(2,1,9)&A1");
        sheet.Cell(1, 3).Formula("10&A1");

        document.Calculate();

        Assert.Equal("9" + text, sheet.Cell(1, 2).GetValue().Value);
        var overflow = sheet.Cell(2, 2).GetValue();
        Assert.Equal(ExcelCellDataKind.Error, overflow.Kind);
        Assert.Equal("#VALUE!", overflow.Value);
        Assert.Equal("10" + text.Substring(1), sheet.Cell(1, 3).GetValue().Value);
    }

    [Fact]
    public void FormulaEvaluator_DynamicArrayOperatorsBoundExpandedTextAndKeepScalarFallback() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Results");
        sheet.Cell(1, 1).Value(new string('x', 32_000));
        sheet.SetDynamicArrayFormula("B1", "SEQUENCE(100000)&A1");
        sheet.SetDynamicArrayFormula("D1", "1+(2>1)");
        sheet.SetDynamicArrayFormula("E1", "(0.1+0.2-0.3)");
        sheet.Cell(1, 6).Formula("(0.1+0.2-0.3)");

        document.Calculate();
        Assert.False(sheet.TryGetCachedFormulaValue(1, 2, out _));
        Assert.Null(sheet.Cell(2, 2).GetValue().Value);
        Assert.True(sheet.TryGetCachedFormulaValue(1, 4, out string? comparison));
        Assert.Equal("2", comparison);
        Assert.True(sheet.TryGetCachedFormulaValue(1, 5, out string? arrayResult));
        Assert.True(sheet.TryGetCachedFormulaValue(1, 6, out string? scalarResult));
        Assert.Equal(scalarResult, arrayResult);
    }

    private static Dictionary<string, Cell> ReadArrayOperatorCells(SpreadsheetDocument workbook) {
        var part = workbook.WorkbookPart!;
        var sheet = part.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name == "Results");
        return ((WorksheetPart)part.GetPartById(sheet.Id!)).Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
    }

    private static string NormalizeArrayOperatorReference(string reference) {
        int separator = reference.IndexOf(':');
        return separator >= 0 && reference.Substring(0, separator) == reference.Substring(separator + 1)
            ? reference.Substring(0, separator) : reference;
    }
}
