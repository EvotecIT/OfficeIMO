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

    private static string? Evaluate(ExcelDocument document, string formula, bool arrayFormula = false) {
        ExcelSheet sheet = document.AddSheet("Calc");
        if (arrayFormula) sheet.SetArrayFormula("A1:A1", formula);
        else sheet.Cell(1, 1).Formula(formula);
        document.Calculate();
        sheet.TryGetCachedFormulaValue(1, 1, out string? value);
        return value;
    }

    [Theory]
    [InlineData("SUM(Data!A:A)", "21")]
    [InlineData("SUM(Data!$A:$B)", "121")]
    [InlineData("SUM(Data!1:2)", "42")]
    [InlineData("AVERAGE(Data!A:A)", "7")]
    [InlineData("ABS(Data!A6:A5000)", "#VALUE!")]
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
    [InlineData("ROWS(XMATCH(Data!B1:B100000,Data!G:G,3))", "100000")]
    [InlineData("COUNTBLANK(Data!A1:A200000)", "199997")]
    [InlineData("VLOOKUP(9,Data!A1:C200000,3,FALSE)", "apple")]
    public void Whole_columns_rows_and_long_ranges_follow_their_full_size(string formula, string expected) {
        using ExcelDocument document = CreateOrders();
        Assert.Equal(expected, Evaluate(document, formula));
    }

    [Theory]
    [InlineData("SUMPRODUCT(IF(Data!E1:E5000=\"\",1E308,0),Data!F1:F5000)", "0")]
    [InlineData("SUM(XMATCH(Data!C1:C2,Data!C:C,3,-1))", "6")]
    [InlineData("XMATCH(\"x\",IF(Data!E1:E5000=\"\",\"x\"),3,-1)", "5000")]
    public void Array_formulas_follow_the_full_size_of_long_ranges(string formula, string expected) {
        using ExcelDocument document = CreateOrders();
        Assert.Equal(expected, Evaluate(document, formula, arrayFormula: true));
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
            "SUMPRODUCT((Data!A1:A150000>149998)*Data!A1:A150000)",
            // The second argument is the same for every element and must not be added up again each time.
            "SUMPRODUCT(ROUND(Data!A1:A100000,MIN(Data!A1:A100000)))" };
        for (int row = 0; row < formulas.Length; row++) sheet.Cell(row + 1, 1).Formula(formulas[row]);
        document.Calculate();
        Assert.Equal(new[] { "11250075000", "10", "149999", "299999", "5000050000" }, Enumerable.Range(1, formulas.Length).Select(row => {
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
    [InlineData("SUM(SUMIF(C1:C5,{\"apple\",\"fig\"},A1:A5))", "13")]
    [InlineData("SUM(LARGE(A1:A5,{1,2,3}))", "12")]
    [InlineData("AND(TRUE,F1:F5)", "1")]
    [InlineData("OR(C1:C5,FALSE)", "0")]
    [InlineData("AND(C1:C5,F1:F5)", "#VALUE!")]
    [InlineData("LET(_element_0,3,SUM(ROUND(A1:A5/2,_element_0-3)))", "1")]
    [InlineData("LET(_element_0,A1:A5,SUM(MATCH({1,2},_element_0,0)))", "3")]
    [InlineData("SUM(IFERROR(INDEX(E7,1),TRUE))", "1")]
    [InlineData("SUM(IFERROR(INDEX(E7,1),\"5\"))", "5")]
    [InlineData("ROWS(UNIQUE(C1:C5))", "3")]
    [InlineData("COUNTA(UNIQUE(C1:C5))", "3")]
    [InlineData("COLUMNS(TRANSPOSE(A1:A5))", "5")]
    [InlineData("LET(_element_0,2,SUM(POWER({2;3},_element_0)))", "13")]
    [InlineData("AND({\"text\"},TRUE)", "1")]
    [InlineData("OR({\"text\"},FALSE)", "0")]
    [InlineData("AND(TRUE,F1)", "1")]
    [InlineData("AND(F1)", "#VALUE!")]
    [InlineData("AND(TRUE,C1)", "1")]
    [InlineData("AND(FALSE,NA())", "#N/A")]
    [InlineData("AND(TRUE,\"abc\")", "#VALUE!")]
    [InlineData("OR(TRUE,F1&\"x\")", "#VALUE!")]
    [InlineData("AND(\"true\",TRUE)", "1")]
    [InlineData("AND(TRUE,IFERROR(NA(),))", "0")]
    [InlineData("SUMPRODUCT(ROUND(A1:A3/COUNT(A1:A2),COUNT(E7)))", "4")]
    [InlineData("ROWS(A1#)", "#REF!")]
    [InlineData("LET(x,A1#,COLUMNS(x))", "#REF!")]
    [InlineData("LET(x,{#N/A},ROWS(x))", "1")]
    [InlineData("IF(FALSE,NA(),3)", "3")]
    [InlineData("IFS(TRUE,4,NA(),5)", "4")]
    [InlineData("SUM(IFERROR(\"5\",INDEX(A1,1)))", "5")]
    [InlineData("SUM(XLOOKUP(INDEX(A1:A2,1),A1:A2,D1:E2))", "46055")]
    [InlineData("ROWS(FILTER({1},{FALSE}))", "#CALC!")]
    [InlineData("ROWS({#N/A})", "1")]
    [InlineData("DAYS(1,-1)", "#NUM!")]
    [InlineData("SUM(BYROW(A1:A5,LAMBDA(r,SUM(r)*2)))", "30")]
    [InlineData("SUM(BYROW({1,10;2,20},LAMBDA(item,SUM(item*2))))", "66")]
    [InlineData("LET(f,LAMBDA(item,SUM(item*2)),SUM(BYROW({1,10;2,20},f)))", "66")]
    [InlineData("SUM(LET(f,LAMBDA(item,item*2),f(A1:A5)))", "2")]
    [InlineData("SUM(FILTER(A1:A5,C1:C5=\"apple\"))", "9")]
    public void Array_expressions_feed_scalar_functions(string formula, string expected) {
        using ExcelDocument document = CreateElements(out ExcelSheet sheet);
        sheet.Cell(1, 7).Formula(formula);
        Assert.Equal(expected, Calculate(document, sheet, 1));
    }

    [Theory]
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
    [InlineData("MATCH(1,(C1:C5=\"apple\")*(A1:A5>1),0)", "3")]
    [InlineData("INDEX(A1:A5,MATCH(1,(C1:C5=\"fig\")*(A1:A5>1),0))", "4")]
    [InlineData("TEXTJOIN(\",\",TRUE,IF(A1:A5>3,C1:C5,\"\"))", "fig,apple")]
    [InlineData("AND(A1:A5>0)", "1")]
    [InlineData("OR(A1:A5>5)", "0")]
    [InlineData("SUM(IFERROR(E7:E8,TRUE))", "0")]
    [InlineData("OR(A1:A5>0,E7)", "#N/A")]
    [InlineData("SUM(LEN(D1:D5))", "2")]
    public void Array_formulas_calculate_every_element(string formula, string expected) {
        using ExcelDocument document = CreateElements(out ExcelSheet sheet);
        sheet.SetArrayFormula("G1:G1", formula);
        Assert.Equal(expected, Calculate(document, sheet, 1));
    }

    // Where one value belongs, a range in an ordinary formula stands for its cell in the formula's row or column.
    [Theory]
    [InlineData("A1:A5", "2")]
    [InlineData("A3:A5", "#VALUE!")]
    [InlineData("A1:B5", "#VALUE!")]
    [InlineData("SUM(IF(C1:C5=\"apple\",A1:A5,0))", "0")]
    [InlineData("SUM(IF(C1:C5=\"pear\",A1:A5,0))", "15")]
    [InlineData("SUM(LEN(C1:C5))", "4")]
    [InlineData("SUM(A1:A5*{1,10})", "22")]
    [InlineData("INT(E1:E7)", "46082")]
    [InlineData("CONCATENATE(C1:C5,\"!\")", "pear!")]
    // IF tests one cell here even inside a function that takes arrays.
    [InlineData("SUMPRODUCT(IF(A1:A5>2,A1:A5))", "0")]
    [InlineData("SUMPRODUCT(IF(A1:A5>1,A1:A5))", "15")]
    // What Excel gives for these depends on the functions, so they are not calculated.
    [InlineData("MATCH(1,(C1:C5=\"apple\")*(A1:A5>1),0)", null)]
    [InlineData("SUM(ABS(IF({1,0},A1)))", null)]
    public void Ordinary_formulas_read_the_cell_beside_them(string formula, string? expected) {
        using ExcelDocument document = CreateElements(out ExcelSheet sheet);
        sheet.Cell(2, 7).Formula(formula);
        Assert.Equal(expected, Calculate(document, sheet, 2));
    }

    private static ExcelDocument CreateElements(out ExcelSheet sheet) {
        var document = ExcelDocument.Create();
        sheet = document.AddSheet("Data");
        string[] fruits = { "apple", "pear", "apple", "fig", "apple" };
        for (int row = 1; row <= 5; row++) {
            sheet.Cell(row, 1).Value((double)row);
            sheet.Cell(row, 3).Value(fruits[row - 1]);
            sheet.Cell(row, 5).Value(new DateTime(2026, row % 2 == 1 ? 2 : 3, 1));
        }
        sheet.Cell(1, 4).Value(1d);
        sheet.Cell(2, 4).Value(2d);
        sheet.Cell(7, 5).Formula("NA()");
        return document;
    }

    private static string? Calculate(ExcelDocument document, ExcelSheet sheet, int row) {
        document.Calculate();
        sheet.TryGetCachedFormulaValue(row, 7, out string? value);
        return value;
    }

    [Theory]
    [InlineData("COUNTIF(A1:A5,TRUE)", "1")]
    [InlineData("COUNTIF(A1:A5,\"<>TRUE\")", "4")]
    [InlineData("COUNTIF(A1:A5,1)", "1")]
    [InlineData("SUBTOTAL(9,B1:B5)", "15")]
    [InlineData("SUBTOTAL(109,B1:B5)", "7")]
    [InlineData("SUMIF(B1:B2,\">3\",C1)", "20")]
    [InlineData("SUMIF(B1:B2,\">0\",C1:E1)", "30")]
    [InlineData("FALSE=0", "0")]
    [InlineData("+A4", "TRUE")]
    [InlineData("IF(FALSE,1,)&\"x\"", "x")]
    [InlineData("IF(FALSE,1,)", "0")]
    [InlineData("AND(A1,)", "0")]
    [InlineData("OR(A1,)", "1")]
    [InlineData("REPT(\"*\",2.6)", "**")]
    [InlineData("DOLLAR(\"$1.00\")", null)]
    [InlineData("DOLLAR(\"!!!1!!!\")", "#VALUE!")]
    [InlineData("SUBTOTAL(109,B4)", "0")]
    [InlineData("SUBTOTAL(9,B3)", "0")]
    [InlineData("SUM(MOD(IF(,1,0),2))", null)]
    [InlineData("CONCAT(A4:XFD100000)", "TRUE8")]
    [InlineData("TEXTJOIN(\",\",FALSE,A4:XFD100000)", "#VALUE!")]
    [InlineData("TEXT(0.125,\"0.00E+00%\")", "1.25E-01%")]
    [InlineData("TEXT(123456789012,\"[Red]General\")", "1.23457E+11")]
    public void Values_keep_their_type_in_criteria_and_totals(string formula, string? expected) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(true);
        sheet.Cell(2, 1).Value(false);
        sheet.Cell(3, 1).Value(1d);
        sheet.Cell(4, 1).Value("TRUE");
        sheet.Cell(1, 2).Value(3d);
        sheet.Cell(2, 2).Value(4d);
        sheet.Cell(3, 2).Formula("SUBTOTAL(9,B1:B2)");
        sheet.Cell(4, 2).Value(8d);
        sheet.Cell(1, 3).Value(10d);
        sheet.Cell(2, 3).Value(20d);
        sheet.GroupRows(4, 4, hidden: true);
        sheet.Cell(1, 7).Formula(formula);
        Assert.Equal(expected, Calculate(document, sheet, 1));
    }

    [Theory]
    [InlineData("AVERAGEIFS(IF(A1:A5000=\"\",2,10),A1:A5000,\"<>never\")", "2.0016")]
    [InlineData("AVERAGEIF(IF(A1:A5000=\"\",2,10),\"<>never\")", "2.0016")]
    [InlineData("SUMIF(IF(A1:A5000=\"\",2,10),\"<>never\")", "10008")]
    public void An_array_formula_uses_every_row_below_the_last_stored_one(string formula, string expected) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(1d);
        sheet.SetArrayFormula("G1:G1", formula);
        Assert.Equal(expected, Calculate(document, sheet, 1));
    }

    [Fact]
    public void Text_has_no_date_after_the_last_day_of_a_1904_workbook() {
        using var document = ExcelDocument.Create();
        document.DateSystem = ExcelDateSystem.NineteenFour;
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 7).Formula("TEXT(2957003,\"yyyy-mm-dd\")");
        sheet.Cell(2, 7).Formula("TEXT(2957004,\"yyyy-mm-dd\")");
        Assert.Equal("9999-12-31", Calculate(document, sheet, 1));
        Assert.Equal("#VALUE!", Calculate(document, sheet, 2));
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
    [InlineData("1", "yyyymmdd", "19000101")]
    [InlineData("1", "yyyy\"-\"mm", "1900-01")]
    [InlineData("1", "[$-fr-FR]mmmm", "janvier")]
    [InlineData("1+86399.9996/86400", "yyyy-mm-dd hh:mm:ss.000", "1900-01-02 00:00:00.000")]
    [InlineData("60+86399.9996/86400", "yyyy-mm-dd hh:mm:ss.000", "1900-03-01 00:00:00.000")]
    [InlineData("123456789", "000-00-0000", "123-45-6789")]
    [InlineData("0", "ddd d mmm yyyy h:mm", "Sat 0 Jan 1900 0:00")]
    [InlineData("TRUE", "0", "TRUE")]
    [InlineData("5", "", "")]
    [InlineData("10", "[<10]#\" Wow\"", "10")]
    [InlineData("123456.789", "#,e-#", "1e5")]
    [InlineData("0.000123", "##0.0E+0", "123.0E-6")]
    [InlineData("123456789012", "General", "1.23457E+11")]
    [InlineData("1234.56789012345", "General", "1234.56789")]
    [InlineData("1234567", "?,???", "1,234,567")]
    [InlineData("12", "?,???", "   12")]
    [InlineData("-12.3", "\"a \"$0.00\" profit\"", "-a $12.30 profit")]
    [InlineData("1", "###.##%", "100.%")]
    [InlineData("-12.34", ".00", "-12.34")]
    [InlineData("0.5", "$.00", "$.50")]
    [InlineData("1.5", "0.0??|", "1.5  |")]
    [InlineData("0.75", "0 ?/?", "0 3/4")]
    [InlineData("0.75", "#-?/#", " 3/4")]
    [InlineData("1.5", "#/#", "3/2")]
    [InlineData("1.25", "# ?/8", "1 2/8")]
    [InlineData("1.15", "# ?/10", "1 2/10")]
    [InlineData("10000.15", "# ?/10", "10000 2/10")]
    [InlineData("0.5", "0/000", "1/002")]
    [InlineData("90062/86400", "s:m [hh]", "2:1 25")]
    [InlineData("0.25", "h:mm am/pm", "6:00 AM")]
    [InlineData("1.5", "[h]:mm \"or\" h", "36:00 or 36")]
    [InlineData("TRUE", "0;;;\"text: \"@", "text: TRUE")]
    public void Text_follows_every_part_of_its_number_format(string value, string format, string? expected) {
        using var document = ExcelDocument.Create();
        Assert.Equal(expected, Evaluate(document, $"TEXT({value},\"{format.Replace("\"", "\"\"")}\")"));
    }

    [Fact]
    public void Custom_functions_receive_every_position_of_a_range() {
        using ExcelDocument document = CreateOrders();
        document.Calculation.RegisterCustomFunction("COUNTARGS", (_, arguments) => ExcelFormulaValue.FromNumber(
            arguments[5000].Number == 10 ? arguments.Count : -1));
        Assert.Equal("5001", Evaluate(document, "COUNTARGS(Data!A1:A5000,Data!B1)"));
    }

    [Theory]
    [InlineData("DCOUNT(A1:A5000,,C1:C2)", "4999")]
    [InlineData("DCOUNTA(A1:A5000,,C1:C2)", "4999")]
    [InlineData("DGET(A1:A5000,1,C1:C2)", "1")]
    [InlineData("DCOUNT(A1:A5000,,D1:D2)", "4990")]
    [InlineData("DSUM(A:A,1,C1:C2)", "1")]
    public void Database_functions_count_the_blank_records_of_their_range(string formula, string expected) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("X");
        sheet.Cell(2, 1).Value(1d);
        sheet.Cell(1, 3).Value("X");
        sheet.Cell(2, 4).Formula("ROW(A2)>10");
        sheet.Cell(1, 7).Formula(formula);
        document.Calculate();
        sheet.TryGetCachedFormulaValue(1, 7, out string? value);
        Assert.Equal(expected, value);
    }

    [Fact]
    public void A_whole_column_ends_with_the_spill_it_calculates() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 2).Formula("SUMPRODUCT(C:C*1)");
        sheet.SetDynamicArrayFormula("C1", "SEQUENCE(20)");
        document.Calculate();
        sheet.TryGetCachedFormulaValue(1, 2, out string? value);
        Assert.Equal("210", value);
    }

    [Fact]
    public void A_long_range_includes_a_spill_below_any_of_its_columns() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.SetDynamicArrayFormula("E1", "SEQUENCE(SUM(A1:C6000))");
        sheet.SetDynamicArrayFormula("B2", "SEQUENCE(5000,1,1,0)");
        document.Calculate();
        Assert.Equal(5000d, sheet.Cell(5000, 5).GetValue().Value);
    }

    [Fact]
    public void A_reader_of_a_spill_behind_a_long_chain_on_another_sheet_is_recalculated() {
        using var document = ExcelDocument.Create();
        ExcelSheet reader = document.AddSheet("Reader");
        ExcelSheet data = document.AddSheet("Data");
        reader.Cell(1, 1).Formula("Data!D2");
        for (int row = 1; row < 100; row++) data.Cell(row, 1).Formula($"A{row + 1}+1");
        data.Cell(100, 1).Value(1d);
        data.SetDynamicArrayFormula("D1", "SEQUENCE(2,1,A1)");
        document.Calculate();
        Assert.True(reader.TryGetCachedFormulaValue(1, 1, out string? value));
        Assert.Equal("101", value);
    }

    [Theory]
    [InlineData("SUM(TREND(A1:A3+B1:B3,C1:C3))")]
    [InlineData("SUM(TREND(Data!A1:A3+Data!B1:B3,Data!C1:C3))")]
    public void ArrayRegression_LeavesAComputedInputOfAnOrdinaryFormulaToExcel(string formula) {
        // Excel reads one cell of each range here unless the formula is entered as an array formula.
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 3; row++) {
            sheet.CellValue(row, 1, row);
            sheet.CellValue(row, 2, row * row);
            sheet.CellValue(row, 3, row + 2);
        }
        sheet.Cell(1, 5).Formula(formula);

        Assert.Equal(0, document.Calculate());
    }

    // An array constant beside a range makes Excel calculate every element, the documented way to fit a polynomial.
    [Theory]
    [InlineData("SUM(TREND(A1:A4,B1:B4^{1,2},C1:C2^{1,2}))", 74)]
    [InlineData("SUM(TREND(A1:A4,B1:B4^{1,2}))", 44)]
    [InlineData("TREND(A1:A4,B1:B4^{1,2},7^{1,2})", 57)]
    [InlineData("SUM(LINEST(A1:A4,B1:B4^{1,2}))", 3)]
    [InlineData("LN(PRODUCT(LOGEST(D1:D4,B1:B4^{1,2})))", 3)]
    [InlineData("LN(GROWTH(D1:D4,B1:B4^{1,2},5^{1,2}))", 31)]
    public void Regression_fits_the_powers_an_array_constant_gives(string formula, double expected) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 4; row++) {
            // x squared plus x plus one.
            sheet.CellValue(row, 1, row * row + row + 1);
            sheet.CellValue(row, 2, row);
            sheet.CellValue(row, 4, Math.Exp(row * row + row + 1));
        }
        sheet.CellValue(1, 3, 5);
        sheet.CellValue(2, 3, 6);
        sheet.Cell(6, 6).Formula(formula);

        document.Calculate();

        Assert.True(sheet.TryGetCachedFormulaValue(6, 6, out string? value));
        Assert.Equal(expected, double.Parse(value!, CultureInfo.InvariantCulture), 6);
    }

    [Theory]
    [InlineData("LARGE(A1:A3*{1,2},1)")]
    [InlineData("PERCENTILE(ABS(A1:A3)*{1,2},1)")]
    public void Order_statistics_of_a_range_beside_an_array_constant_are_left_to_Excel(string formula) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 3; row++) sheet.CellValue(row, 1, row);
        sheet.Cell(1, 5).Formula(formula);

        Assert.Equal(0, document.Calculate());
    }
}
