using System.Globalization;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Formulas people write every day, with the values Excel gives for them.</summary>
public sealed class ExcelOrdinaryFormulaTests {
    private static ExcelDocument CreateOrders() {
        var document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        // Row 3 leaves A and C empty; nothing is stored past row 4.
        (double? Number, double Amount, string? Fruit)[] rows = {
            (5, 10, "apple"), (7, 20, "pear"), (null, 30, null), (9, 40, "apple")
        };
        for (int row = 0; row < rows.Length; row++) {
            if (rows[row].Number is double number) data.Cell(row + 1, 1).Value(number);
            data.Cell(row + 1, 2).Value(rows[row].Amount);
            if (rows[row].Fruit is string fruit) data.Cell(row + 1, 3).Value(fruit);
        }
        return document;
    }

    private static string? Evaluate(ExcelDocument document, string formula) {
        ExcelSheet sheet = document.AddSheet("Calc");
        sheet.Cell(1, 1).Formula(formula);
        document.Calculate();
        sheet.TryGetCachedFormulaValue(1, 1, out string? value);
        return value;
    }

    [Theory]
    [InlineData("SUM(Data!A:A)", "21")]
    [InlineData("SUM(Data!$A:$B)", "121")]
    [InlineData("SUM(Data!1:2)", "42")]
    [InlineData("AVERAGE(Data!A:A)", "7")]
    [InlineData("COUNTA(Data!C:C)", "3")]
    [InlineData("SUBTOTAL(9,Data!A:A)", "21")]
    [InlineData("LARGE(Data!A:A,2)", "7")]
    [InlineData("SUM(INDEX(Data!A:C,0,2))", "100")]
    [InlineData("ROWS(Data!A:A)", "1048576")]
    [InlineData("COLUMNS(Data!A:C)", "3")]
    [InlineData("COUNTIF(Data!C:C,\"apple\")", "2")]
    [InlineData("COUNTIF(Data!C:C,\"\")", "1048573")]
    [InlineData("COUNTIF(Data!C:C,\"<>apple\")", "1048574")]
    [InlineData("COUNTIF(Data!A:C,\"\")", "3145718")]
    [InlineData("COUNTBLANK(Data!A:A)", "1048573")]
    [InlineData("COUNTIFS(Data!C:C,\"apple\",Data!A:A,\">5\")", "1")]
    [InlineData("COUNTIFS(Data!C:C,\"\",Data!A:A,\"\")", "1048573")]
    [InlineData("SUMIF(Data!C:C,\"apple\",Data!B:B)", "50")]
    [InlineData("SUMIFS(Data!B:B,Data!C:C,\"apple\",Data!A:A,\"<9\")", "10")]
    [InlineData("AVERAGEIF(Data!C:C,\"apple\",Data!B:B)", "25")]
    [InlineData("MAXIFS(Data!B:B,Data!C:C,\"apple\")", "40")]
    [InlineData("VLOOKUP(7,Data!A:C,3,FALSE)", "pear")]
    [InlineData("VLOOKUP(8,Data!A:B,2,TRUE)", "20")]
    [InlineData("VLOOKUP(6,Data!A:C,3,FALSE)", "#N/A")]
    [InlineData("MATCH(\"pear\",Data!C:C,0)", "2")]
    [InlineData("MATCH(100,Data!A:A)", "4")]
    [InlineData("INDEX(Data!B:B,MATCH(9,Data!A:A,0))", "40")]
    [InlineData("XLOOKUP(\"apple\",Data!C:C,Data!A:A,\"none\",0,-1)", "9")]
    [InlineData("LOOKUP(2,1/(Data!C:C=\"apple\"),Data!B:B)", "40")]
    [InlineData("SUMPRODUCT((Data!C:C=\"apple\")*Data!A:A)", "14")]
    [InlineData("SUMPRODUCT(--(Data!C:C=\"\"))", "1048573")]
    [InlineData("SUMPRODUCT(Data!A:A,Data!B:B)", "550")]
    [InlineData("ROWS(FILTER(Data!A:A,Data!C:C=\"apple\"))", "2")]
    [InlineData("SUM(Data!A1:A200000)", "21")]
    [InlineData("COUNTBLANK(Data!A1:A200000)", "199997")]
    [InlineData("VLOOKUP(9,Data!A1:C200000,3,FALSE)", "apple")]
    public void Whole_columns_rows_and_long_ranges_follow_their_full_size(string formula, string expected) {
        using ExcelDocument document = CreateOrders();
        Assert.Equal(expected, Evaluate(document, formula));
    }

    [Theory]
    [InlineData("MATCH(1E9,A:A)", "4")]
    [InlineData("LOOKUP(1E9,A:A)", "3")]
    [InlineData("LOOKUP(\"zzz\",A:A)", "last")]
    public void A_value_past_every_other_finds_the_last_entry_of_an_unsorted_column(string formula, string expected) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(9d);
        sheet.Cell(2, 1).Value("north");
        sheet.Cell(4, 1).Value(3d);
        sheet.Cell(5, 1).Value("last");
        sheet.Cell(1, 3).Formula(formula);
        document.Calculate();
        Assert.True(sheet.TryGetCachedFormulaValue(1, 3, out string? value));
        Assert.Equal(expected, value);
    }

    [Fact]
    public void A_range_with_more_than_a_hundred_thousand_values_is_read_to_its_end() {
        using var document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        const int count = 150_000;
        for (int row = 1; row <= count; row++) data.Cell(row, 1).Value((double)row);
        ExcelSheet sheet = document.AddSheet("Calc");
        string[] formulas = { "SUM(Data!A:A)", "COUNTIF(Data!A1:A150000,\">149990\")", "MATCH(149999,Data!A:A,0)",
            "SUMPRODUCT((Data!A1:A150000>149998)*Data!A1:A150000)" };
        for (int row = 0; row < formulas.Length; row++) sheet.Cell(row + 1, 1).Formula(formulas[row]);
        document.Calculate();
        Assert.Equal(new[] { "11250075000", "10", "149999", "299999" }, Enumerable.Range(1, formulas.Length).Select(row => {
            sheet.TryGetCachedFormulaValue(row, 1, out string? value);
            return value;
        }));
    }

    [Theory]
    [InlineData("SUMPRODUCT((C1:C5=\"apple\")*A1:A5)", "9")]
    [InlineData("SUMPRODUCT(--(C1:C5=\"apple\"),A1:A5)", "9")]
    [InlineData("SUMPRODUCT((A1:A5>1)*(A1:A5<5)*A1:A5)", "9")]
    [InlineData("SUMPRODUCT(MAX((C1:C5=\"pear\")*A1:A5))", "2")]
    [InlineData("SUMPRODUCT(1/COUNTIF(C1:C5,C1:C5))", "3")]
    [InlineData("SUMPRODUCT(ROUND(A1:A5/2,0))", "9")]
    [InlineData("SUMPRODUCT(--ISNUMBER(SEARCH(\"p\",C1:C5)))", "4")]
    [InlineData("SUMPRODUCT((MONTH(E1:E5)=2)*A1:A5)", "9")]
    [InlineData("SUM(IF(A1:A5>2,A1:A5))", "12")]
    [InlineData("SUM(IF((A1:A5>1)*(C1:C5=\"apple\"),A1:A5,0))", "8")]
    [InlineData("MAX(IF(C1:C5<>\"apple\",A1:A5))", "4")]
    [InlineData("AVERAGE(IF(C1:C5=\"apple\",A1:A5))", "3")]
    [InlineData("COUNT(IF(A1:A5>2,1))", "3")]
    [InlineData("SUM(LEN(C1:C5))", "22")]
    [InlineData("SUM(LEN(C1:C5)-LEN(SUBSTITUTE(C1:C5,\"p\",\"\")))", "7")]
    [InlineData("SUM(ABS(A1:A5-3))", "6")]
    [InlineData("SUM(IFERROR(1/D1:D5,0))", "1.5")]
    [InlineData("SUM(ROW(A1:A5))", "15")]
    [InlineData("SUM(SUMIF(C1:C5,{\"apple\",\"fig\"},A1:A5))", "13")]
    [InlineData("SUM(LARGE(A1:A5,{1,2,3}))", "12")]
    [InlineData("MATCH(1,(C1:C5=\"apple\")*(A1:A5>1),0)", "3")]
    [InlineData("INDEX(A1:A5,MATCH(1,(C1:C5=\"fig\")*(A1:A5>1),0))", "4")]
    [InlineData("TEXTJOIN(\",\",TRUE,IF(A1:A5>3,C1:C5,\"\"))", "fig,apple")]
    [InlineData("AND(A1:A5>0)", "1")]
    [InlineData("OR(A1:A5>5)", "0")]
    [InlineData("AND(TRUE,F1:F5)", "1")]
    [InlineData("OR(C1:C5,FALSE)", "0")]
    [InlineData("AND(C1:C5,F1:F5)", "#VALUE!")]
    [InlineData("LET(_element_0,3,SUM(ROUND(A1:A5/2,_element_0-3)))", "9")]
    [InlineData("LET(_element_0,A1:A5,SUM(MATCH({1,2},_element_0,0)))", "3")]
    [InlineData("SUM(IFERROR(INDEX(E7,1),TRUE))", "1")]
    [InlineData("SUM(IFERROR(INDEX(E7,1),\"5\"))", "5")]
    [InlineData("SUM(IFERROR(E7:E8,TRUE))", "0")]
    [InlineData("ROWS(UNIQUE(C1:C5))", "3")]
    [InlineData("COUNTA(UNIQUE(C1:C5))", "3")]
    [InlineData("COLUMNS(TRANSPOSE(A1:A5))", "5")]
    [InlineData("SUM(BYROW(A1:A5,LAMBDA(r,SUM(r)*2)))", "30")]
    [InlineData("SUM(FILTER(A1:A5,C1:C5=\"apple\"))", "9")]
    [InlineData("SUM(LEN(D1:D5))", "2")]
    public void Array_expressions_feed_scalar_functions(string formula, string expected) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        string[] fruits = { "apple", "pear", "apple", "fig", "apple" };
        for (int row = 1; row <= 5; row++) {
            sheet.Cell(row, 1).Value((double)row);
            sheet.Cell(row, 3).Value(fruits[row - 1]);
            sheet.Cell(row, 5).Value(new DateTime(2026, row % 2 == 1 ? 2 : 3, 1));
        }
        sheet.Cell(1, 4).Value(1d);
        sheet.Cell(2, 4).Value(2d);
        sheet.Cell(7, 5).Formula("NA()");
        sheet.Cell(1, 7).Formula(formula);
        document.Calculate();
        sheet.TryGetCachedFormulaValue(1, 7, out string? value);
        Assert.Equal(expected, value);
    }

    [Fact]
    public void Byrow_spills_one_aggregate_per_row() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 3; row++) {
            sheet.Cell(row, 1).Value((double)row);
            sheet.Cell(row, 2).Value(row * 10d);
        }
        sheet.SetDynamicArrayFormula("D1", "BYROW(A1:B3,LAMBDA(r,SUM(r)))");
        sheet.Cell(1, 6).Formula("BYROW(A1:B3,LAMBDA(r,SUM(r)))");
        document.Calculate();
        Assert.Equal(new object?[] { 11d, 22d, 33d }, Enumerable.Range(1, 3).Select(row => sheet.Cell(row, 4).GetValue().Value));
        Assert.Equal(11d, sheet.Cell(1, 6).GetValue().Value);
    }

    [Theory]
    [InlineData("SUM(Jan:Mar!A1)", "6")]
    [InlineData("SUM('Jan:Mar'!A1:B1)", "66")]
    [InlineData("SUM(Jan:Mar!B:B)", "60")]
    [InlineData("AVERAGE(Jan:Mar!A1)", "2")]
    public void Sheet_spans_add_the_same_cells_of_every_sheet(string formula, string expected) {
        using var document = ExcelDocument.Create();
        string[] names = { "Jan", "Feb", "Mar" };
        for (int index = 0; index < names.Length; index++) {
            ExcelSheet month = document.AddSheet(names[index]);
            month.Cell(1, 1).Value(index + 1d);
            month.Cell(1, 2).Value((index + 1) * 10d);
        }
        Assert.Equal(expected, Evaluate(document, formula));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Long_dependency_chains_calculate_in_either_direction_on_a_small_stack(bool reversed) {
        Exception? failure = null;
        var worker = new System.Threading.Thread(() => {
            try {
                using var document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Chain");
                const int cells = 5000;
                for (int step = 1; step <= cells; step++) {
                    int row = reversed ? cells + 1 - step : step;
                    int previous = reversed ? row + 1 : row - 1;
                    if (step == 1) sheet.Cell(row, 1).Value(1d);
                    // Two paths to the previous cell must not double the work at every step.
                    else sheet.Cell(row, 1).Formula($"SUM(A{previous},A{previous})/2+1");
                }
                Assert.Equal(cells - 1, document.Calculate());
                Assert.True(sheet.TryGetCachedFormulaValue(reversed ? 1 : cells, 1, out string? last));
                Assert.Equal("5000", last);
            } catch (Exception exception) { failure = exception; }
        }, 512 * 1024);
        worker.Start();
        worker.Join();
        Assert.Null(failure);
    }

    [Fact]
    public void A_long_cycle_keeps_the_values_it_cannot_recalculate() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Cycle");
        const int cells = 1000;
        for (int row = 2; row <= cells; row++) sheet.Cell(row, 1).Formula($"A{row - 1}+1");
        sheet.Cell(1, 1).Value(1d);
        sheet.Cell(1, 2).Formula($"A{cells}*2");
        sheet.Cell(1, 3).Formula("40+2");
        document.Calculate();
        sheet.Cell(1, 1).Formula($"A{cells}+1");

        Assert.Equal(1, document.Calculate());
        Assert.True(sheet.TryGetCachedFormulaValue(1, 2, out string? dependent));
        Assert.Equal("2000", dependent);
        Assert.True(sheet.TryGetCachedFormulaValue(1, 3, out string? unrelated));
        Assert.Equal("42", unrelated);
        Assert.Equal(cells + 1, document.InspectFormulas().Formulas.Count(cell => cell.IsDirty));
    }

    [Theory]
    [InlineData("1.5", "[h]:mm", "36:00")]
    [InlineData("1.5", "[mm]:ss", "2160:00")]
    [InlineData("45000.75", "h:mm AM/PM", "6:00 PM")]
    [InlineData("45000.75", "[$-en-US]mmmm d, yyyy", "March 15, 2023")]
    [InlineData("45000.75", "[$-409]d-mmm-yy;@", "15-Mar-23")]
    [InlineData("45000.75", "mmmmm", "M")]
    [InlineData("45000", "m/d/yy", "3/15/23")]
    [InlineData("1234.5", "$#,##0.00", "$1,234.50")]
    [InlineData("-1234.5", "#,##0.0;(#,##0.0)", "(1,234.5)")]
    [InlineData("0", "0.0;-0.0;\"none\"", "none")]
    [InlineData("1.5", "# ?/?", "1 1/2")]
    [InlineData("12345", "0.00E+00", "1.23E+04")]
    [InlineData("1234567", "0.0,,\"M\"", "1.2M")]
    [InlineData("0.125", "0.0%", "12.5%")]
    [InlineData("7", "000", "007")]
    [InlineData("1234.5", "General", "1234.5")]
    [InlineData("\"abc\"", "0.00", "abc")]
    [InlineData("\"12\"", "0.00", "12.00")]
    [InlineData("-1", "yyyy-mm-dd", "#VALUE!")]
    [InlineData("60", "yyyy-mm-dd", "1900-02-29")]
    [InlineData("0", "ddd d mmm yyyy h:mm", "Sat 0 Jan 1900 0:00")]
    [InlineData("TRUE", "0", "TRUE")]
    [InlineData("5", "", "")]
    public void Text_uses_the_number_format_of_a_displayed_cell(string value, string format, string expected) {
        using var document = ExcelDocument.Create();
        Assert.Equal(expected, Evaluate(document, $"TEXT({value},\"{format.Replace("\"", "\"\"")}\")"));
    }
}
