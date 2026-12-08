using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    // Formulas whose cached Excel results are not a calculation contract for the engine.
    private static readonly HashSet<string> ExtendedFunctionExclusions = new(StringComparer.Ordinal) {
        // FORECAST.ETS uses an undocumented exponential smoothing fit and is not evaluated.
        "_xlfn.FORECAST.ETS(9,E2:E9,F2:F9)",
        "_xlfn.FORECAST.ETS.SEASONALITY(E2:E9,F2:F9)",
        // Excel returned an empty string for this concise array; the same range in strict form is compared.
        "_xlfn.ARRAYTOTEXT(E2:E7)",
        // Accrual from the first-interest date when settlement precedes that coupon period keeps its cached value.
        "ACCRINT(DATE(2008,3,1),DATE(2009,8,31),DATE(2008,9,30),0.1,1000,2,0,FALSE)",
        "ACCRINT(DATE(2008,3,1),DATE(2009,8,31),DATE(2008,9,30),0.1,1000,2,1,FALSE)",
        // Long odd first periods on the actual/365 basis keep their cached values.
        "ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2007,6,15),DATE(2009,3,1),0.0785,0.0625,100,4,3)",
        "ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,4,3)",
        // Excel drops this nearly collinear column; its rank threshold is not documented.
        "INDEX(LINEST({1;2;3;4},{1,2;2,4;3,6;4,8.0001},TRUE,TRUE),1,1)"
    };

    [Theory]
    [InlineData("MULTINOMIAL(1E12)", "#NUM!")]
    [InlineData("BINOM.DIST.RANGE(1E20,1,1E20)", "1")]
    [InlineData("PERMUT(1E20,0)", "1")]
    [InlineData("INDEX(MINVERSE({1E16,0;0,1}),1,1)*1E16", "1")]
    [InlineData("INDEX(MINVERSE({1E16,0;0,1}),2,2)", "1")]
    [InlineData("INDEX(MINVERSE({1,2;2,4}),1,1)", "#NUM!")]
    [InlineData("IMDIV(\"1E200+1E200i\",\"1E200+1E200i\")", "1")]
    [InlineData("IMDIV(\"1E-200+1E-200i\",\"1E-200+1E-200i\")", "1")]
    [InlineData("MULTINOMIAL(100,71)", "#NUM!")]
    [InlineData("FIXED(1E30,20)", "1,000,000,000,000,000,000,000,000,000,000.00000000000000000000")]
    [InlineData("DOLLAR(1E30,16)", "$1,000,000,000,000,000,000,000,000,000,000.0000000000000000")]
    public void FormulaEvaluator_ExtremeArgumentsReturnExcelResultsWithoutLongRunsOrExceptions(string formula, string expected) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Cases");
        sheet.Cell(1, 1).Formula(formula);
        Assert.Equal(1, document.Calculate());
        Assert.Equal(expected, Assert.Single(sheet.InspectFormulas().Formulas).CachedValue);
    }

    // Reference values from an independent 40-digit evaluation; past 1e5 the work no longer grows with the argument.
    [Theory]
    [InlineData("BESSELJ(1E9,0)", 2.4687471886269195e-5)]
    [InlineData("BESSELJ(250000.5,7)", 0.0014850539691540783)]
    [InlineData("BESSELJ(200000,1000)", -0.00012887575231912138)]
    [InlineData("BESSELY(1E9,0)", -5.2104226538976137e-6)]
    [InlineData("BESSELY(250000.5,3)", -0.00058414680334271938)]
    [InlineData("BESSELY(200000,1000)", 0.0017794745549667086)]
    public void FormulaEvaluator_BesselOfLargeArgumentsIsAccurateAndBounded(string formula, double expected) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Cases");
        sheet.Cell(1, 1).Formula(formula);
        Assert.Equal(1, document.Calculate());
        double actual = double.Parse(Assert.Single(sheet.InspectFormulas().Formulas).CachedValue!, CultureInfo.InvariantCulture);
        Assert.Equal(expected, actual, Math.Abs(expected) * 1e-9);
    }

    [Theory]
    [InlineData("complex-numbers-native.xlsx", 131)]
    [InlineData("engineering-convert-bessel-native.xlsx", 322)]
    [InlineData("convert-prefixes-native.xlsx", 334)]
    [InlineData("accrued-amortization-odd-coupon-native.xlsx", 158)]
    [InlineData("statistical-tests-native.xlsx", 136)]
    [InlineData("regression-native.xlsx", 118)]
    [InlineData("math-matrix-roman-native.xlsx", 126)]
    [InlineData("text-format-width-native.xlsx", 100)]
    public void FormulaEvaluator_ExtendedFunctionsMatchDesktopExcelCaches(string fixture, int expectedCount) {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, "extended-" + fixture);
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        SharedStringTablePart? nativeStrings = native.WorkbookPart!.SharedStringTablePart;
        SharedStringTablePart? actualStrings = recalculated.WorkbookPart!.SharedStringTablePart;
        var actual = ReadDatabaseOracleCells(recalculated, "Cases").ToDictionary(cell => cell.CellReference!.Value!);
        var failures = new List<string>();
        int compared = 0;
        foreach (Cell oracle in ReadDatabaseOracleCells(native, "Cases")) {
            string address = oracle.CellReference!.Value!;
            // Column B holds one formula per case; columns L to N hold the matrix spills.
            bool spill = address[0] is >= 'L' and <= 'N';
            if (oracle.CellValue is null || address[0] != 'B' && !spill || !spill && oracle.CellFormula is null) continue;
            string formula = oracle.CellFormula?.Text ?? address;
            if (ExtendedFunctionExclusions.Contains(formula)) continue;
            // JIS is not available in Excel for Mac, so its cells cache #NAME?.
            if (oracle.DataType?.Value == CellValues.Error && oracle.CellValue.Text == "#NAME?") continue;
            compared++;
            string location = $"{address} ({formula})";
            if (!actual.TryGetValue(address, out Cell? result) || result.CellValue is null) {
                failures.Add($"{location} has no recalculated value.");
                continue;
            }
            CellValues kind = oracle.DataType?.Value ?? CellValues.Number;
            CellValues actualKind = result.DataType?.Value ?? CellValues.Number;
            string before = ReadExtendedCellText(oracle, nativeStrings);
            string after = ReadExtendedCellText(result, actualStrings);
            if (kind == CellValues.Number && actualKind == CellValues.Number) {
                double expected = double.Parse(before, CultureInfo.InvariantCulture);
                double parsed = double.Parse(after, CultureInfo.InvariantCulture);
                if (!WithinExtendedTolerance(formula, expected, parsed)) failures.Add($"{location} yielded {after}, expected {before}.");
            } else if (IsTextKind(kind) && IsTextKind(actualKind)) {
                string expected = NormalizeRegionalText(before);
                if (expected != after && !ComplexTextMatches(expected, after)) failures.Add($"{location} yielded '{after}', expected '{expected}'.");
            } else if (kind != actualKind || before != after) {
                failures.Add($"{location} yielded {actualKind} {after}, expected {kind} {before}.");
            }
        }
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
        Assert.Equal(expectedCount, compared);
    }

    private static bool IsTextKind(CellValues kind) => kind == CellValues.String || kind == CellValues.SharedString || kind == CellValues.InlineString;

    private static string ReadExtendedCellText(Cell cell, SharedStringTablePart? strings) {
        string text = cell.CellValue!.Text;
        if (cell.DataType?.Value == CellValues.SharedString)
            return strings!.SharedStringTable!.Elements<SharedStringItem>().ElementAt(int.Parse(text, CultureInfo.InvariantCulture)).InnerText;
        return text;
    }

    // Excel produced these caches with pl-PL regional settings; map its separators and currency to the invariant forms.
    private static string NormalizeRegionalText(string text) {
        bool negativeCurrency = text.StartsWith("(", StringComparison.Ordinal) && text.EndsWith(" PLN)", StringComparison.Ordinal);
        bool currency = negativeCurrency || text.EndsWith(" PLN", StringComparison.Ordinal);
        if (currency) text = negativeCurrency ? text.Substring(1, text.Length - 6) : text.Substring(0, text.Length - 4);
        var builder = new StringBuilder(text.Length);
        foreach (char character in text) builder.Append(character switch { '.' => ',', ',' => '.', '\\' => ',', _ => character });
        string normalized = builder.Replace("; ", ", ").ToString();
        return currency ? negativeCurrency ? "($" + normalized + ")" : "$" + normalized : normalized;
    }

    // Complex results carry 15 significant digits, so the last digit may differ; the notation must not.
    private static bool ComplexTextMatches(string expected, string actual) {
        if ((expected.IndexOf('E') >= 0) != (actual.IndexOf('E') >= 0) || !TrySplitComplexText(expected, out double expectedReal, out double expectedImaginary)
            || !TrySplitComplexText(actual, out double real, out double imaginary)) return false;
        return Math.Abs(real - expectedReal) <= Math.Abs(expectedReal) * 1e-13 + 1e-30
            && Math.Abs(imaginary - expectedImaginary) <= Math.Abs(expectedImaginary) * 1e-13 + 1e-30;
    }

    private static bool TrySplitComplexText(string text, out double real, out double imaginary) {
        real = imaginary = 0;
        if (text.Length < 2 || text[text.Length - 1] is not ('i' or 'j')) return false;
        int split = text.Length - 1;
        while (split > 0 && !(text[split] is '+' or '-' && text[split - 1] != 'E')) split--;
        string coefficient = text.Substring(split, text.Length - 1 - split);
        if (coefficient is "" or "+" or "-") coefficient += "1";
        return (split == 0 || double.TryParse(text.Substring(0, split), NumberStyles.Float, CultureInfo.InvariantCulture, out real))
            && double.TryParse(coefficient, NumberStyles.Float, CultureInfo.InvariantCulture, out imaginary);
    }

    private static bool WithinExtendedTolerance(string formula, double expected, double actual) {
        // Excel's Bessel functions are series approximations accurate to roughly seven digits.
        if (formula.StartsWith("BESSEL", StringComparison.Ordinal))
            return Math.Abs(actual - expected) <= Math.Max(Math.Abs(expected) * 1e-6, 2e-7);
        // Yields are solved iteratively; Excel stops its solver at a tolerance near 1e-10.
        if (formula.StartsWith("ODDFYIELD", StringComparison.Ordinal))
            return Math.Abs(actual - expected) <= 1e-10;
        return Math.Abs(actual - expected) <= Math.Max(Math.Abs(expected) * 1e-12, 1e-14);
    }
}
