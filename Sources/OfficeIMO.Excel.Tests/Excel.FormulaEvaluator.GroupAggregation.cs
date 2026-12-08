using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void FormulaEvaluator_GroupAggregationsMatchDesktopExcelSpills() {
        const string fixture = "group-aggregation-native.xlsx";
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, "group-" + fixture);
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        SharedStringTablePart? nativeStrings = native.WorkbookPart!.SharedStringTablePart;
        SharedStringTablePart? actualStrings = recalculated.WorkbookPart!.SharedStringTablePart;
        Dictionary<string, Cell> expected = ReadDatabaseOracleCells(native, "Cases").Where(cell => cell.CellValue != null)
            .ToDictionary(cell => cell.CellReference!.Value!);
        Dictionary<string, Cell> actual = ReadDatabaseOracleCells(recalculated, "Cases").Where(cell => cell.CellValue != null)
            .ToDictionary(cell => cell.CellReference!.Value!);
        var failures = new List<string>();
        foreach (KeyValuePair<string, Cell> pair in expected) {
            string location = pair.Key + (pair.Value.CellFormula?.Text is string formula ? " (" + formula + ")" : string.Empty);
            if (!actual.TryGetValue(pair.Key, out Cell? result)) {
                failures.Add($"{location} has no recalculated value.");
                continue;
            }
            CellValues kind = pair.Value.DataType?.Value ?? CellValues.Number;
            CellValues actualKind = result.DataType?.Value ?? CellValues.Number;
            string before = ReadGroupCellText(pair.Value, nativeStrings);
            string after = ReadGroupCellText(result, actualStrings);
            if (kind == CellValues.Number && actualKind == CellValues.Number) {
                double expectedNumber = double.Parse(before, CultureInfo.InvariantCulture);
                double actualNumber = double.Parse(after, CultureInfo.InvariantCulture);
                if (Math.Abs(expectedNumber - actualNumber) > Math.Max(Math.Abs(expectedNumber) * 1e-12, 1e-14))
                    failures.Add($"{location} yielded {after}, expected {before}.");
            } else if (IsTextKind(kind) && IsTextKind(actualKind)) {
                if (before != after) failures.Add($"{location} yielded '{after}', expected '{before}'.");
            } else if (kind != actualKind || before != after) {
                failures.Add($"{location} yielded {actualKind} {after}, expected {kind} {before}.");
            }
        }
        foreach (string address in actual.Keys.Where(address => !expected.ContainsKey(address)))
            failures.Add($"{address} has a value Excel left empty.");
        Assert.True(failures.Count == 0, SummarizeGroupFailures(expected.Values, failures));
        Assert.Equal(126, expected.Values.Count(cell => cell.CellFormula != null));
    }

    // Reports the first mismatch of each spilled formula so one layout difference stays readable.
    private static string SummarizeGroupFailures(IEnumerable<Cell> native, List<string> failures) {
        var anchors = native.Where(cell => cell.CellFormula?.Reference?.Value != null)
            .Select(cell => (Formula: cell.CellFormula!.Text, Range: cell.CellFormula!.Reference!.Value!)).ToList();
        var reported = new HashSet<string>();
        var lines = new List<string>();
        foreach (string failure in failures) {
            string address = failure.Substring(0, failure.IndexOfAny(new[] { ' ', '(' }));
            string anchor = anchors.FirstOrDefault(candidate => GroupRangeContains(candidate.Range, address)).Formula ?? address;
            if (reported.Add(anchor)) lines.Add(anchor + ": " + failure);
        }
        return string.Join(Environment.NewLine, lines);
    }

    private static bool GroupRangeContains(string range, string address) {
        string[] parts = range.Split(':');
        (int row, int column) Parse(string reference) {
            int index = 0, column = 0;
            while (index < reference.Length && char.IsLetter(reference[index])) column = column * 26 + reference[index++] - 'A' + 1;
            return (int.Parse(reference.Substring(index), CultureInfo.InvariantCulture), column);
        }
        var (top, left) = Parse(parts[0]);
        var (bottom, right) = Parse(parts[parts.Length - 1]);
        var (row, columnIndex) = Parse(address);
        return row >= top && row <= bottom && columnIndex >= left && columnIndex <= right;
    }

    [Fact]
    public void FormulaEvaluator_GroupByAuthoredWithBareFunctionNamesSavesEtaLambdasAndSpills() {
        string path = Path.Combine(_directoryWithFiles, "groupby-authored.xlsx");
        using (var workbook = ExcelDocument.Create(path)) {
            var sheet = workbook.AddSheet("Data");
            object[,] data = { { "Region", "Qty" }, { "East", 6 }, { "West", 3 }, { "east", 1 } };
            for (int row = 0; row < 4; row++)
                for (int column = 0; column < 2; column++) sheet.Cell(row + 1, column + 1).Value(data[row, column]);
            sheet.SetDynamicArrayFormula("D1", "GROUPBY(A1:A4,B1:B4,HSTACK(SUM,PERCENTOF),3,,-2)");
            workbook.Calculate();
            workbook.Save();
        }

        using var document = SpreadsheetDocument.Open(path, false);
        Cell[] cells = ReadDatabaseOracleCells(document, "Data").ToArray();
        Assert.Equal("_xlfn.GROUPBY(A1:A4,B1:B4,_xlfn.HSTACK(_xleta.SUM,_xleta.PERCENTOF),3,,-2)",
            cells.Single(cell => cell.CellReference!.Value == "D1").CellFormula!.Text);
        SharedStringTablePart? strings = document.WorkbookPart!.SharedStringTablePart;
        string[] spill = cells.Where(cell => cell.CellReference!.Value![0] is >= 'D' and <= 'F')
            .Select(cell => ReadGroupCellText(cell, strings)).ToArray();
        Assert.Equal(new[] { "", "SUM", "PERCENTOF", "Region", "Qty", "Qty", "East", "7", "0.7", "West", "3", "0.3", "Total", "10", "1" }, spill);
    }

    [Fact]
    public void FormulaEvaluator_GroupByKeepsDefinedNamesThatShareAnAggregationName() {
        string path = Path.Combine(_directoryWithFiles, "groupby-defined-name.xlsx");
        using (var workbook = ExcelDocument.Create(path)) {
            var sheet = workbook.AddSheet("Data");
            object[,] data = { { "Product", "Qty" }, { "Pen", 6 }, { "Ink", 3 }, { "Pen", 1 } };
            for (int row = 0; row < 4; row++)
                for (int column = 0; column < 2; column++) sheet.Cell(row + 1, column + 1).Value(data[row, column]);
            workbook.SetNamedRange("Product", "'Data'!A2:A4", save: false);
            sheet.SetDynamicArrayFormula("D1", "GROUPBY(Product,B2:B4,VSTACK(SUM,PRODUCT),0)+0*COUNT(Product)");
            workbook.Save();
        }

        using var document = SpreadsheetDocument.Open(path, false);
        Assert.Equal("_xlfn.GROUPBY(Product,B2:B4,_xlfn.VSTACK(_xleta.SUM,_xleta.PRODUCT),0)+0*COUNT(Product)",
            ReadDatabaseOracleCells(document, "Data").Single(cell => cell.CellReference!.Value == "D1").CellFormula!.Text);
    }

    private static string ReadGroupCellText(Cell cell, SharedStringTablePart? strings) {
        string text = cell.CellValue!.Text;
        if (cell.DataType?.Value == CellValues.SharedString)
            return strings!.SharedStringTable!.Elements<SharedStringItem>().ElementAt(int.Parse(text, CultureInfo.InvariantCulture)).InnerText;
        return text;
    }
}
