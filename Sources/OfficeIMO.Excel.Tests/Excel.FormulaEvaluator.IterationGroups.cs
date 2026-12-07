using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Theory]
    [InlineData("cycle2-cold-forward-edit-forward-i1")]
    [InlineData("cycle2-warm-forward-edit-forward-i1")]
    [InlineData("cycle2-warm-forward-edit-forward-i2")]
    [InlineData("cycle2-warm-forward-edit-forward-i100")]
    [InlineData("cycle2-warm-reverse-edit-reverse-i1")]
    [InlineData("cycle3-warm-forward-edit-forward-i1")]
    [InlineData("cycle3-warm-reverse-edit-forward-i2")]
    [InlineData("cycle3-warm-reverse-edit-reverse-i100")]
    [InlineData("groups-one-way-i1")]
    [InlineData("groups-one-way-downstream-edited-first-i2")]
    [InlineData("cross-left-right-i1")]
    [InlineData("cross-right-left-i2")]
    [InlineData("cross-right-left-i100")]
    [InlineData("cross-left-right-1904-i1")]
    [InlineData("boundary-delta-equal-i2")]
    [InlineData("boundary-delta-just-above-i2")]
    [InlineData("oscillator-i1")]
    [InlineData("oscillator-i2")]
    [InlineData("direct-formula-edits-forward-i1")]
    [InlineData("cross-left-name-sorts-last-i1")]
    [InlineData("cross-renamed-after-entry-i2")]
    [InlineData("cross-right-created-first-i1")]
    [InlineData("grid-two-by-two-i1")]
    [InlineData("grid-two-by-two-i2")]
    public void FormulaEvaluator_IterationGroupsMatchDesktopExcelCaches(string scenario) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, $"iteration-group-{scenario}-input.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"iteration-group-{scenario}-actual.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(Path.Combine(fixtures, $"iteration-group-{scenario}-expected.xlsx"), false);
        using var actual = SpreadsheetDocument.Open(output, false);
        var expected = ReadCircularGroupFormulaCells(native);
        var recalculated = ReadCircularGroupFormulaCells(actual);
        Assert.NotEmpty(expected);
        Assert.Equal(expected.Count, recalculated.Count);
        foreach (var item in expected) {
            Cell oracle = item.Value, calculated = recalculated[item.Key];
            Assert.True(calculated.CellValue != null, $"Missing {scenario} cache for {item.Key}.");
            Assert.Equal(oracle.DataType?.Value ?? CellValues.Number, calculated.DataType?.Value ?? CellValues.Number);
            double before = double.Parse(oracle.CellValue!.Text, CultureInfo.InvariantCulture);
            double after = double.Parse(calculated.CellValue!.Text, CultureInfo.InvariantCulture);
            Assert.True(Math.Abs(after - before) <= Math.Abs(before) * 4e-15,
                FormattableString.Invariant($"{scenario} {item.Key} yielded {after:R}, expected {before:R}."));
        }
    }

    [Fact]
    public void FormulaEvaluator_SheetOnlyCalculationPreservesCrossSheetIterationSeeds() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "iteration-group-cross-left-right-i1-input.xlsx");
        using var workbook = ExcelDocument.Load(source);
        ExcelSheet left = workbook.Sheets.Single(sheet => sheet.Name == "Left");
        ExcelSheet right = workbook.Sheets.Single(sheet => sheet.Name == "Right");

        Assert.Equal(0, right.RecalculateSupportedFormulas());
        Assert.Equal(0, left.RecalculateSupportedFormulas());

        Assert.True(left.TryGetCachedFormulaValue(1, 1, out string? leftSeed));
        Assert.True(right.TryGetCachedFormulaValue(1, 1, out string? rightSeed));
        Assert.Equal("13", leftSeed);
        Assert.Equal("-7", rightSeed);
    }

    [Fact]
    public void FormulaEvaluator_FailedCircularGroupPreservesSeedsAndLetsIndependentGroupFinish() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "iteration-group-cycle2-warm-forward-edit-forward-i1-input.xlsx");
        string expected = Path.Combine(fixtures, "iteration-group-cycle2-warm-forward-edit-forward-i1-expected.xlsx");
        using var workbook = ExcelDocument.Load(source);
        ExcelSheet cycle = workbook.Sheets.Single();
        ExcelSheet failed = workbook.AddSheet("Failed");
        failed.Cell(1, 1).Value(5).Formula("(B1+C1)/4+1");
        failed.Cell(1, 2).Value(4).Formula("1/(A1-A1)");
        failed.Cell(1, 3).Value(27).Formula("INDIRECT(D1)");
        failed.Cell(1, 4).Value("A1");

        workbook.Calculate();

        using var native = SpreadsheetDocument.Open(expected, false);
        foreach (var item in ReadCircularGroupFormulaCells(native)) {
            var (row, column) = ExcelA1.ParseCellRef(item.Value.CellReference!.Value!);
            Assert.True(cycle.TryGetCachedFormulaValue(row, column, out string? cached));
            Assert.Equal(item.Value.CellValue!.Text, cached);
        }
        Assert.True(failed.TryGetCachedFormulaValue(1, 1, out string? firstSeed));
        Assert.True(failed.TryGetCachedFormulaValue(1, 2, out string? secondSeed));
        Assert.Equal("5", firstSeed);
        Assert.Equal("4", secondSeed);
        if (failed.TryGetCachedFormulaValue(1, 3, out string? outsideCache)) Assert.Equal("27", outsideCache);
    }

    [Fact]
    public void FormulaEvaluator_IterationRecoversGroupAfterDirectSelfReferenceDeclines() {
        using var workbook = LoadSingleSweepCircularWorkbook();
        var sheet = workbook.Sheets.Single();
        sheet.Cell("A1").Value(0).Formula("IF(A1>=0,(A1+B1)/4+1,0)");
        sheet.Cell("B1").Value(0).Formula("(A1+1)/2");

        workbook.Calculate();

        Assert.Equal(1d, sheet.Cell("A1").GetValue<double>());
        Assert.Equal(1d, sheet.Cell("B1").GetValue<double>());
    }

    [Fact]
    public void FormulaEvaluator_IterationTreatsCellsBeyondAPlannedSpillAsBlank() {
        using var workbook = LoadSingleSweepCircularWorkbook();
        var sheet = workbook.Sheets.Single();
        sheet.Cell("A1").Value(0).Formula("B1+D4+1");
        sheet.Cell("B1").Value(0).Formula("A1");
        sheet.SetDynamicArrayFormula("C1", "SEQUENCE(1)");

        workbook.Calculate();

        Assert.Equal(1d, sheet.Cell("A1").GetValue<double>());
        Assert.Equal(1d, sheet.Cell("B1").GetValue<double>());
        Assert.Null(sheet.Cell("D4").GetValue().Value);
    }

    [Fact]
    public void FormulaEvaluator_UnqualifiedCircularSpillReadDoesNotInterfereWithOrdinarySpill() {
        using var workbook = LoadSingleSweepCircularWorkbook();
        ExcelSheet first = workbook.Sheets.Single();
        ExcelSheet later = workbook.AddSheet("Later");
        first.Cell(1, 1).Value(0).Formula("IF(B1>=0,Later!D2,0)+1");
        first.Cell(1, 2).Value(0).Formula("A1");
        later.Cell(1, 3).Formula("D2+0");
        later.SetDynamicArrayFormula("D1", "SEQUENCE(2)");

        workbook.Calculate();

        Assert.Equal(2d, later.Cell(2, 4).GetValue<double>());
        Assert.True(later.TryGetCachedFormulaValue(1, 3, out string? dependent));
        Assert.Equal("2", dependent);
    }

    [Fact]
    public void FormulaEvaluator_RefusedCircularSpillLeavesUnrelatedUnsupportedCacheIntact() {
        using var workbook = LoadSingleSweepCircularWorkbook();
        ExcelSheet sheet = workbook.Sheets.Single();
        sheet.Cell(1, 1).Value(42).Formula("UNKNOWN()");
        sheet.Cell(1, 2).Value(1).Formula("C1");
        sheet.Cell(1, 3).Value(1).Formula("B1");
        sheet.SetDynamicArrayFormula("E1", "SEQUENCE(B1)");

        workbook.Calculate();

        Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? unrelated));
        Assert.Equal("42", unrelated);
    }

    [Fact]
    public void FormulaEvaluator_IterationQualifiesCachedInputsAndKeepsInactiveBranchesLazy() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "iteration-group-cycle2-warm-forward-edit-forward-i2-input.xlsx");
        using var workbook = ExcelDocument.Load(source);
        ExcelSheet sheet = workbook.AddSheet("Runtime");
        sheet.Cell(1, 1).Value(0).Formula("IF(TRUE,B1+1,E1)");
        sheet.Cell(1, 2).Value(0).Formula("A1");
        sheet.Cell(1, 3).Value(0).Formula("D1+INDIRECT(F1)");
        sheet.Cell(1, 4).Value(0).Formula("C1");
        sheet.Cell(1, 5).Value(42).Formula("UNKNOWN()");
        sheet.Cell(1, 6).Value("A1");

        workbook.Calculate();

        Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? firstGroup));
        Assert.True(sheet.TryGetCachedFormulaValue(1, 3, out string? runtimeGroup));
        Assert.Equal("2", firstGroup);
        Assert.Equal("0", runtimeGroup);
    }

    private static ExcelDocument LoadSingleSweepCircularWorkbook() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        return ExcelDocument.Load(Path.Combine(fixtures, "iteration-group-cycle2-warm-forward-edit-forward-i1-input.xlsx"));
    }

    private static Dictionary<string, Cell> ReadCircularGroupFormulaCells(SpreadsheetDocument workbook) {
        var part = workbook.WorkbookPart!;
        var cells = new Dictionary<string, Cell>(StringComparer.Ordinal);
        foreach (Sheet sheet in part.Workbook!.Sheets!.Elements<Sheet>()) {
            var grid = ((WorksheetPart)part.GetPartById(sheet.Id!.Value!)).Worksheet!.Descendants<Cell>();
            foreach (Cell cell in grid.Where(cell => cell.CellFormula != null))
                cells.Add($"{sheet.Name}!{cell.CellReference}", cell);
        }
        return cells;
    }
}
