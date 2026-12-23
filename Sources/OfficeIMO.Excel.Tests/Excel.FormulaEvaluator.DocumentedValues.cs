using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Values taken from Microsoft's function reference, or from what Excel stores for the same formula.</summary>
public sealed class ExcelDocumentedFormulaValueTests {
    private static string? Evaluate(ExcelDocument document, string formula, int row = 1, int column = 1) {
        ExcelSheet sheet = document["Calc"];
        sheet.Cell(row, column).Formula(formula);
        document.Calculate();
        return sheet.TryGetCachedFormulaValue(row, column, out string? value) ? value : null;
    }

    private static ExcelDocument CreateColumns(params object?[][] columns) {
        var document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        for (int column = 0; column < columns.Length; column++)
            for (int row = 0; row < columns[column].Length; row++)
                if (columns[column][row] is object value) data.CellValue(row + 1, column + 1, value);
        document.AddSheet("Calc");
        return document;
    }

    // The three-argument rows are the examples of the YEARFRAC page; the others are 30/360 and leap-year boundaries Excel stores.
    [Theory]
    [InlineData("YEARFRAC(DATE(2012,1,1),DATE(2012,7,30))", 0.58055556)]
    [InlineData("YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)", 0.57650273)]
    [InlineData("YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),3)", 0.57808219)]
    [InlineData("YEARFRAC(DATE(2012,7,30),DATE(2012,1,1),2)", 0.58611111)]
    [InlineData("YEARFRAC(DATE(2011,2,28),DATE(2012,2,29),0)", 1)]
    [InlineData("YEARFRAC(DATE(2011,1,31),DATE(2011,3,31),4)", 0.16666667)]
    public void YearFrac_follows_each_day_count(string formula, double expected) {
        using ExcelDocument document = CreateColumns();
        Assert.Equal(expected, double.Parse(Evaluate(document, formula)!, System.Globalization.CultureInfo.InvariantCulture), 8);
    }

    [Theory]
    [InlineData("SUBTOTAL(9,Data!B2:B5)", "110")]
    [InlineData("SUBTOTAL(109,Data!B2:B5)", "100")]
    [InlineData("SUBTOTAL(2,Data!B2:B5)", "3")]
    [InlineData("SUBTOTAL(102,Data!B2:B5)", "2")]
    [InlineData("AGGREGATE(9,4,Data!B2:B5)", "150")]
    [InlineData("AGGREGATE(9,5,Data!B2:B5)", "100")]
    [InlineData("SUBTOTAL(12,Data!B2:B5)", "#VALUE!")]
    public void Subtotals_leave_out_filtered_rows_and_optionally_rows_hidden_by_hand(string formula, string expected) {
        using ExcelDocument document = CreateColumns(
            new object?[] { "Kind", "keep", "drop", "keep" }, new object?[] { "Amount", 30d, 40d, 70d, 10d });
        ExcelSheet data = document["Data"];
        data.Range("A1:B4").AutoFilter().Column("Kind").Equals("keep");
        data.RowHidden(3, true);
        data.RowHidden(5, true);
        Assert.Equal(expected, Evaluate(document, formula));
    }

    [Fact]
    public void A_hidden_row_that_reads_the_aggregate_does_not_stop_it() {
        using ExcelDocument document = CreateColumns(new object?[] { 10d });
        ExcelSheet data = document["Data"];
        data.Cell(2, 1).Formula("Calc!A1");
        data.RowHidden(2, true);
        Assert.Equal("10", Evaluate(document, "AGGREGATE(9,5,Data!A1:A2)"));
    }

    [Fact]
    public void Forecast_reads_series_longer_than_a_calculated_array() {
        const int rows = 100_001;
        using ExcelDocument document = CreateColumns();
        document["Data"].InsertDataTable(Series(rows));
        Assert.Equal("7", Evaluate(document, $"FORECAST.LINEAR(3,Data!B2:B{rows + 1},Data!A2:A{rows + 1})"));

        static System.Data.DataTable Series(int count) {
            var table = new System.Data.DataTable();
            table.Columns.Add("X", typeof(double));
            table.Columns.Add("Y", typeof(double));
            for (int row = 0; row < count; row++) table.Rows.Add(row % 10, row % 10 * 2 + 1);
            return table;
        }
    }

    [Theory]
    [InlineData("COUNTIF(Data!A1:A6,\"*\")", "2")]
    [InlineData("COUNTIF(Data!A1:A6,\"<>\")", "5")]
    [InlineData("COUNTIF(Data!A1:A6,\"=\")", "1")]
    [InlineData("COUNTIF(Data!A1:A6,\"5\")", "2")]
    [InlineData("COUNTIF(Data!A1:A6,\">4\")", "1")]
    [InlineData("COUNTIF(#REF!,1)", "#REF!")]
    [InlineData("SUMIF(#REF!,1,Data!A1:A6)", "#REF!")]
    [InlineData("COUNTIFS(Data!A1:A6,\"*\",Data!A1:A5,\"*\")", "#VALUE!")]
    public void Criteria_tell_text_numbers_blanks_and_errors_apart(string formula, string expected) {
        using ExcelDocument document = CreateColumns(new object?[] { "apple", 5d, null, "5", 3d, true });
        Assert.Equal(expected, Evaluate(document, formula));
    }

    // An error or text where a number belongs is the result, taken in argument order.
    [Theory]
    [InlineData("YEAR(#REF!)", "#REF!")]
    [InlineData("TRUNC(#REF!,16)", "#REF!")]
    [InlineData("LOG(#REF!,\"text\")", "#REF!")]
    [InlineData("COMBIN(8,\"text\")", "#VALUE!")]
    [InlineData("EVEN(\"text\")", "#VALUE!")]
    [InlineData("LEFT(\"text\",\"2\")", "te")]
    public void Scalar_functions_convert_their_arguments_like_a_cell_entry(string formula, string expected) {
        using ExcelDocument document = CreateColumns();
        Assert.Equal(expected, Evaluate(document, formula));
    }

    // PERCENTRANK.INC and PERCENTRANK.EXC: the examples of their pages, which keep three digits without rounding.
    [Theory]
    [InlineData("PERCENTRANK.INC(Data!A1:A10,2)", "0.333")]
    [InlineData("PERCENTRANK.INC(Data!A1:A10,4)", "0.555")]
    [InlineData("PERCENTRANK.INC(Data!A1:A10,5)", "0.583")]
    [InlineData("PERCENTRANK.EXC(Data!B1:B9,5.43)", "0.381")]
    [InlineData("PERCENTRANK.EXC(Data!B1:B9,5.43,1)", "0.3")]
    [InlineData("LARGE(Data!A1:A12,11)", "#NUM!")]
    [InlineData("SMALL(Data!A1:A12,1)", "1")]
    [InlineData("CORREL(Data!A1:A10,Data!B1:B9)", "#N/A")]
    [InlineData("COUNT(Data!A1:A12,Data!B1)", "11")]
    [InlineData("SLOPE(Data!C1:C5,Data!D1:D5)", "2")]
    [InlineData("VAR.S({1,2,\"x\"})", "0.5")]
    [InlineData("VAR.S(1,2,\"x\")", "#VALUE!")]
    [InlineData("SUMX2MY2({100000000,1},{100000000,0})", "1")]
    public void Statistics_skip_blanks_and_report_their_documented_errors(string formula, string expected) {
        using ExcelDocument document = CreateColumns(
            new object?[] { 13d, 12d, 11d, 8d, 4d, 3d, 2d, 1d, 1d, 1d, null, "text" },
            new object?[] { 1d, 2d, 3d, 6d, 6d, 6d, 7d, 8d, 9d },
            new object?[] { 2d, 4d, null, 8d, 99d }, new object?[] { 1d, 2d, 50d, 4d, "x" });
        Assert.Equal(expected, Evaluate(document, formula));
    }

    // Excel halves the range, so unsorted data gives the row its search lands on.
    [Theory]
    [InlineData("MATCH(5,Data!A1:A5)", "3")]
    [InlineData("VLOOKUP(3,Data!A1:B5,2)", "2")]
    [InlineData("VLOOKUP(3,Data!A1:B5,3)", "#REF!")]
    [InlineData("VLOOKUP(3,Data!A1:B5,NA())", "#REF!")]
    [InlineData("VLOOKUP(3,Data!A1:B5,\"bad\")", "#VALUE!")]
    public void Approximate_lookups_halve_the_range(string formula, string expected) {
        using ExcelDocument document = CreateColumns(new object?[] { 1d, 2d, 4d, 9d, 5d }, new object?[] { 1d, 2d, 3d, 4d, 5d });
        Assert.Equal(expected, Evaluate(document, formula));
    }

    [Theory]
    [InlineData("SUM(INDEX(Data!A1:A5,2):INDEX(Data!A1:A5,4))", "9")]
    [InlineData("SUM((Data!A1:A2,Data!A5))", "8")]
    [InlineData("SUM(Data!A1:B3 Data!A2:C2)", "4")]
    [InlineData("LARGE((Data!A1:A2,Data!A5),1)", "5")]
    [InlineData("SUM(Data!A1:A2 Data!B1:B2)", "#NULL!")]
    public void Reference_operators_combine_areas(string formula, string expected) {
        using ExcelDocument document = CreateColumns(new object?[] { 1d, 2d, 3d, 4d, 5d }, new object?[] { 1d, 2d, 3d, 4d, 5d });
        Assert.Equal(expected, Evaluate(document, formula));
    }

    // "@", and arithmetic in an ordinary formula, take the cell in the formula's own row. The formulas sit in row 2.
    [Theory]
    [InlineData("_xlfn.SINGLE(Data!A1:A3)*10", "20")]
    [InlineData("SUM(_xlfn.SINGLE(Data!A1:A3),1)", "3")]
    [InlineData("(INDEX(Data!A1:A3,0))+1", "3")]
    [InlineData("_xlfn.SINGLE(Data!A4:A5)", "#VALUE!")]
    [InlineData("SUM(_xlfn.ANCHORARRAY(Data!D1)*2)", "40")]
    [InlineData("SUM(_xlfn.ANCHORARRAY((Data!D1)))", "60")]
    [InlineData("SUM(_xlfn.ANCHORARRAY(Data!A1))", "#REF!")]
    public void Single_and_spill_operators_choose_their_cells(string formula, string expected) {
        using ExcelDocument document = CreateColumns(new object?[] { 1d, 2d, 3d, 4d, 5d });
        document["Data"].SetDynamicArrayFormula("D1", "SEQUENCE(3,1,10,10)");
        Assert.Equal(expected, Evaluate(document, formula, row: 2, column: 6));
    }

    // CHOOSE with an array of numbers puts columns side by side, the documented way to look up to the left.
    [Theory]
    [InlineData("VLOOKUP(\"b\",CHOOSE({1,2},Data!B1:B3,Data!A1:A3),2,FALSE)", "2")]
    [InlineData("SUM(CHOOSE(2,Data!A1:A3,Data!C1:C3))", "60")]
    [InlineData("SUM(Data!A1:CHOOSE(2,Data!A1,Data!A3))", "6")]
    [InlineData("SUM(IF(TRUE,Data!A1):Data!A2)", "3")]
    [InlineData("SUM((IF(TRUE,Data!A1:A2),CHOOSE(1,Data!C3)))", "33")]
    public void Choose_and_if_hand_on_arrays_and_references(string formula, string expected) {
        using ExcelDocument document = CreateColumns(new object?[] { 1d, 2d, 3d }, new object?[] { "a", "b", "c" }, new object?[] { 10d, 20d, 30d });
        Assert.Equal(expected, Evaluate(document, formula));
    }

    // Excel sorts a space first, then other punctuation, then letters.
    [Theory]
    [InlineData("MATCH(\"a b\",Data!A1:A4)", "2")]
    [InlineData("LOOKUP(\"a_z\",Data!A1:A4,Data!B1:B4)", "30")]
    [InlineData("MATCH(\"a!\",Data!A1:A4,1)", "2")]
    public void Approximate_text_lookups_follow_the_sort_order(string formula, string expected) {
        using ExcelDocument document = CreateColumns(new object?[] { "a", "a b", "a_b", "ab" }, new object?[] { 10d, 20d, 30d, 40d });
        Assert.Equal(expected, Evaluate(document, formula));
    }

    [Fact]
    public void A_name_that_chooses_a_reference_reads_its_condition_on_its_own_sheet() {
        using ExcelDocument document = CreateColumns(new object?[] { 1d }, new object?[] { 10d, 20d }, new object?[] { 100d });
        document["Data"].SetNamedFormula("Pick", "IF($A$1,$B$2,($B$1,$C$1))", save: false);

        Assert.Equal("1", Evaluate(document, "AREAS(Data!Pick)"));
    }

    [Theory]
    [InlineData("MATCH(\"B\",A1:A1,1)")]
    [InlineData("MATCH(\"A\",A1:A1,1)")]
    [InlineData("XMATCH(\"A\",A1:A1,-1)")]
    public void Approximate_lookups_do_not_trust_stored_text_of_formulas_they_cannot_calculate(string formula) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Formula("UNSUPPORTED()");
        ExcelGridCell stored = sheet.TryGetExistingCell(1, 1)!;
        stored.ValueText = "A";
        stored.ValueType = ExcelCellValueType.String;
        sheet.Cell(1, 2).Formula(formula);

        document.Calculate();

        Assert.False(sheet.TryGetCachedFormulaValue(1, 2, out _));
    }

    [Fact]
    public void SumIf_depends_only_on_the_cells_it_selects() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Ledger");
        for (int row = 1; row <= 4; row++) {
            sheet.Cell(row, 1).Value(row % 2 == 0 ? "in" : "out");
            sheet.Cell(row, 2).Value((double)row);
        }
        sheet.Cell(6, 2).Formula("SUMIF(A:A,\"in\",B:B)");
        sheet.Cell(7, 2).Formula("SUMIF(A:A,\"out\",B:B)");
        sheet.Cell(8, 1).Value("own");
        sheet.Cell(8, 2).Formula("SUMIF(A:A,\"own\",B:B)");

        Assert.Equal(2, document.Calculate());
        Assert.True(sheet.TryGetCachedFormulaValue(6, 2, out string? received));
        Assert.True(sheet.TryGetCachedFormulaValue(7, 2, out string? sent));
        Assert.Equal(("6", "4"), (received, sent));
        // A total that selects its own cell is a circular reference.
        Assert.False(sheet.TryGetCachedFormulaValue(8, 2, out _));
    }

    [Theory]
    [InlineData("NPV(0.1,-100,Data!A1:A4)", "18.78")]
    [InlineData("SUBSTITUTE(\"aaa\",\"a\",\"b\",0)", "#VALUE!")]
    [InlineData("NETWORKDAYS(\"n/a\",45000)", "#VALUE!")]
    [InlineData("SUM(FREQUENCY(FALSE,Data!A1:A4))", "#VALUE!")]
    [InlineData("ROUND(TREND(Data!B1:B3,Data!C1:C3,Data!C1:C3),2)", "2")]
    public void Functions_read_ranges_and_reject_arguments_as_documented(string formula, string expected) {
        using ExcelDocument document = CreateColumns(
            new object?[] { 60d, null, "text", 80d }, new object?[] { 2d, 4d, 6d }, new object?[] { 1d, 2d, 3d });
        string? value = Evaluate(document, formula);
        if (formula.StartsWith("NPV", StringComparison.Ordinal))
            value = Math.Round(double.Parse(value!, System.Globalization.CultureInfo.InvariantCulture), 2).ToString(System.Globalization.CultureInfo.InvariantCulture);
        Assert.Equal(expected, value);
    }

    [Fact]
    public void Npv_discounts_every_number_an_array_repeats() {
        using ExcelDocument document = CreateColumns(new object?[] { 1d });
        ExcelSheet sheet = document["Calc"];
        sheet.SetArrayFormula("B1:B1", "NPV(0,Data!A1:A5000+1)");

        document.Calculate();

        Assert.True(sheet.TryGetCachedFormulaValue(1, 2, out string? value));
        Assert.Equal("5001", value);
    }

    [Theory]
    [InlineData("_xlfn.CONCAT(\"_xlfn.\",\"a\")", "=CONCAT(\"_xlfn.\",\"a\")")]
    [InlineData("SUM(_xlfn._xlws.SORT(Data!A1:A3))", "=SUM(SORT(Data!A1:A3))")]
    [InlineData("_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", "=LET(x,1,x+1)")]
    [InlineData("SUM(_xlfn.ANCHORARRAY(Data!A1))", "=SUM(Data!A1#)")]
    [InlineData("_xlfn.SINGLE(Data!A1:A3)+1", "=@Data!A1:A3+1")]
    [InlineData("_xlfn.LET(_xlpm.single,1,_xlpm.single+SUM(Data!A1:A2))", "=LET(single,1,single+SUM(Data!A1:A2))")]
    public void FormulaText_shows_the_formula_as_typed(string stored, string expected) {
        using ExcelDocument document = CreateColumns(new object?[] { 1d, 2d, 3d });
        document["Calc"].Cell(1, 2).Formula(stored);
        Assert.Equal(expected, Evaluate(document, "FORMULATEXT(B1)"));
        Assert.Equal("#N/A", Evaluate(document, "FORMULATEXT(Data!A1)", row: 2));
    }
}
