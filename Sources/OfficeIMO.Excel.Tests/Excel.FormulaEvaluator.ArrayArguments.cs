using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Functions of single values that are given arrays, and what files keep of such formulas.</summary>
public sealed class ExcelArrayArgumentTests {
    // Name, region and quantity in A2:C6.
    private static ExcelDocument CreateOrders(out ExcelSheet sheet) {
        var document = ExcelDocument.Create();
        sheet = document.AddSheet("Orders");
        (string Name, string Region, double Quantity)[] rows = { ("Ann", "East", 5), ("Bob", "West", 3), ("Cid", "East", 9), ("Dee", "West", 3), ("Ann", "East", 2) };
        for (int row = 0; row < rows.Length; row++) {
            sheet.Cell(row + 2, 1).Value(rows[row].Name);
            sheet.Cell(row + 2, 2).Value(rows[row].Region);
            sheet.Cell(row + 2, 3).Value(rows[row].Quantity);
        }
        return document;
    }

    // Rows are divided by ";" and columns by ",".
    private static string Read(ExcelSheet sheet, int row, int column, int rows = 6, int columns = 3) =>
        string.Join(";", Enumerable.Range(row, rows).Select(r => string.Join(",", Enumerable.Range(column, columns)
            .Select(c => sheet.TryGetCellText(r, c, out string? text) ? text : string.Empty)).TrimEnd(','))).TrimEnd(';');

    [Theory]
    [InlineData("INDEX(SORT(C2:C6),SEQUENCE(2))", "2;3")]
    [InlineData("INDEX(A2:C6,{1;9},{1,3})", "Ann,5;#REF!,#REF!")]
    [InlineData("SUBTOTAL(9,OFFSET(C2,0,0,SEQUENCE(3)))", "5;8;17")]
    [InlineData("SUM(N(INDIRECT(\"C\"&{2;4})))", "14")]
    [InlineData("VSTACK(1,TRUE,1/0)", "#DIV/0!")]
    [InlineData("IFS(C2:C6>4,\"big\",C2:C6>2,\"mid\",TRUE,\"low\")", "big;mid;big;mid;low")]
    [InlineData("SWITCH(C2:C6,5,A2:A6,\"-\")", "Ann;-;-;-;-")]
    [InlineData("IFS({1;0},Z1:Z2,TRUE,Z1)&\"x\"", "x;x")]
    [InlineData("SWITCH({1;2},1,Z1,3)", "0;3")]
    [InlineData("REPLACE(\"abcdef\",{1;2;3},1,\"X\")", "Xbcdef;aXcdef;abXdef")]
    [InlineData("EOMONTH(DATE(2024,1,31),{0;1;2})", "45322;45351;45382")]
    [InlineData("EDATE(C2:C6+0,1)", "36;34;40;34;33")]
    [InlineData("EDATE(C2:C6,1)", "#VALUE!")]
    [InlineData("EDATE((C2:C6),1)", "#VALUE!")]
    [InlineData("EDATE(( ( (C2:C6) ) ),1)", "#VALUE!")]
    [InlineData("ROWS(((C2:C3) ))+ROWS((C2):(C6))", "7")]
    [InlineData("WORKDAY(DATE(2024,1,1),{1;5;10},{45293;45294})", "45295;45301;45308")]
    [InlineData("NETWORKDAYS.INTL(DATE(2024,1,{1;2}),DATE(2024,1,31),1)", "23;22")]
    [InlineData("WEEKNUM(DATE(2024,{1;6},1))", "1;22")]
    [InlineData("YEARFRAC(DATE(2024,1,1),DATE(2024,{4;7},1))", "0.25;0.5")]
    [InlineData("IFERROR(SORT(FILTER(A2:C6,C2:C6>99)),\"none\")", "none")]
    [InlineData("@C2:C6*{1;2}", "3;6")]
    [InlineData("LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))(2)", "2")]
    [InlineData("LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))(2,3)", "5")]
    [InlineData("LAMBDA(a,[b],a)()", "#VALUE!")]
    [InlineData("BYROW({1,2;3,4},SUM)", "3;7")]
    [InlineData("MAP({1,4,9},SQRT)", "1,2,3")]
    [InlineData("REDUCE(0,{1,2,3},SUM)", "6")]
    public void Dynamic_formula_calculates_every_element(string formula, string expected) {
        using ExcelDocument document = CreateOrders(out ExcelSheet sheet);
        sheet.SetDynamicArrayFormula("M3", formula);
        document.Calculate();
        Assert.Equal(expected, Read(sheet, 3, 13));
    }

    // The expected values are the results Excel stored for these arguments. A1:B1 holds 1 and 11.
    [Theory]
    [InlineData("NETWORKDAYS.INTL(43831,45292,A1:B1)", "1044,1253")]
    [InlineData("WORKDAY.INTL(43831,45292,A1:B1)", "107239,96672")]
    [InlineData("ROUND(NORMSDIST({0;-0.1;0.7}),12)", "0.5;0.460172162723;0.758036347777")]
    [InlineData("ROUND(CHIDIST({5,3,4},3),12)", "0.171797144297,0.391625176271,0.261464129949")]
    [InlineData("ROUND(DISC(32000,43232,13567,0.01,{0;1;2}),6)", "-44116.30747;-44118.083133;-43483.942308")]
    [InlineData("ROUND(DOLLARDE(1.2345,{1,2,3}),10)", "1.2345,2.1725,1.7816666667")]
    [InlineData("FVSCHEDULE({7.8,9},{1,2})", "46.8,54")]
    // Functions that came from an add-in take calculated arrays, but not a range of several cells.
    [InlineData("DELTA(A1:B1,1)", "#VALUE!")]
    [InlineData("DELTA(A1:B1+0,1)", "1,0")]
    [InlineData("IMSEC(A1:B1)", "#VALUE!")]
    [InlineData("INDEX({2,3;4,5},{3;2;1})", "#REF!;4;2")]
    [InlineData("INDEX({1,2,3},1,0,1)", "1,2,3")]
    [InlineData("INDEX({1,2,3},1,0,2)", "#REF!")]
    [InlineData("SORT({#VALUE!;1;\"b\";#DIV/0!;#N/A;#NAME?;#REF!;#NULL!;TRUE;FALSE;#NUM!})",
        "1;b;FALSE;TRUE;#NULL!;#DIV/0!;#VALUE!;#REF!;#NAME?;#NUM!;#N/A")]
    [InlineData("SORT({1;#N/A;2;#NUM!},1,-1)", "#N/A;#NUM!;2;1")]
    [InlineData("FILTER({1;2},{\"a\";\"b\"})", "#VALUE!")]
    [InlineData("NPV(-1,1,2)", "#DIV/0!")]
    [InlineData("NPV(NA(),1)", "#N/A")]
    public void Array_argument_gives_the_values_Excel_stores(string formula, string expected) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Arrays");
        sheet.Cell(1, 1).Value(1);
        sheet.Cell(1, 2).Value(11);
        sheet.SetDynamicArrayFormula("D3", formula);
        document.Calculate();
        Assert.Equal(expected.Replace("FALSE", "0").Replace("TRUE", "1"), Read(sheet, 3, 4, rows: 12));
    }

    // The results Excel stored for these forms, over A1:C4 with 11, 12, 13 to 41, 42, 43 and D1:D3 with 17, TRUE and 8.
    [Theory]
    [InlineData("INDEX(A1:C4,{1;3},0)", "11;31")]
    [InlineData("INDEX(A1:C4,0,{1,3})", "11,13")]
    [InlineData("INDEX(A1:C4,{2},0)", "21")]
    [InlineData("SUM(INDEX(A1:C4,{1;3},0))", "36;96")]
    [InlineData("SUM(INDEX(A1:C4*1,{0;2},0))", "324;66")]
    [InlineData("ROWS(INDEX(A1:C4*1,0,{1,3}))", "4,4")]
    [InlineData("SUMPRODUCT(INDEX(A1:C4,{1;3},0))", "42")]
    [InlineData("N(INDEX(A1:C4,2,0))", "21")]
    [InlineData("N(INDEX(A1:C4*1,{1;3},0))", "#VALUE!;#VALUE!")]
    [InlineData("QUOTIENT(D1:D3,3)", "#VALUE!")]
    [InlineData("QUOTIENT(CHOOSE(1,D1:D3),3)", "#VALUE!")]
    [InlineData("QUOTIENT({17;\"x\";TRUE;#DIV/0!},3)", "5;#VALUE!;#VALUE!;#DIV/0!")]
    [InlineData("BASE(D1:D3,16,4)", "0011;0001;0008")]
    public void Array_formula_gives_the_values_Excel_stores_for_ranges(string formula, string expected) {
        using ExcelDocument document = CreateGrid(out ExcelSheet sheet);
        sheet.SetDynamicArrayFormula("M1", formula);
        document.Calculate();
        Assert.Equal(expected, Read(sheet, 1, 13));
    }

    // An ordinary formula takes one position of a list and one element of the result.
    [Theory]
    [InlineData("SUM(INDEX(A1:C4,{1;3},0))", "36")]
    [InlineData("SUMPRODUCT(INDEX(A1:C4,{1;3},{1,2}))", "11")]
    [InlineData("INDEX(A1:C4,{1;3},0)", "#VALUE!")]
    [InlineData("INDEX(A1:C4*1,{1;3},0)", "11")]
    [InlineData("QUOTIENT(D1:D3,{2;3;4})", "#VALUE!")]
    public void Ordinary_formula_gives_the_values_Excel_stores_for_ranges(string formula, string expected) {
        using ExcelDocument document = CreateGrid(out ExcelSheet sheet);
        sheet.Cell(1, 13).Formula(formula);
        document.Calculate();
        Assert.Equal(expected, Read(sheet, 1, 13));
    }

    private static ExcelDocument CreateGrid(out ExcelSheet sheet) {
        ExcelDocument document = ExcelDocument.Create();
        sheet = document.AddSheet("Grid");
        for (int row = 1; row <= 4; row++)
            for (int column = 1; column <= 3; column++) sheet.Cell(row, column).Value(row * 10 + column);
        sheet.Cell(1, 4).Value(17);
        sheet.Cell(2, 4).Value(true);
        sheet.Cell(3, 4).Value(8);
        return document;
    }

    // Workbooks calculated by Excel don't settle these, so the stored value stays.
    [Theory]
    [InlineData("QUOTIENT(C2:C6,{1;2;3;4;5})")]
    [InlineData("SUM(INDEX(SORT(C2:C6),SEQUENCE(2)))")]
    [InlineData("AVERAGE(INDEX(A2:C6,{1;2},0))")]
    public void Array_argument_with_an_unknown_result_stays_uncalculated(string formula) {
        using ExcelDocument document = CreateOrders(out ExcelSheet sheet);
        sheet.SetDynamicArrayFormula("M1", formula);
        Assert.Equal(0, document.Calculate());
    }

    [Fact]
    public void Index_over_cells_of_another_sheet_fills_a_fixed_array() {
        using ExcelDocument document = CreateOrders(out _);
        ExcelSheet sheet = document.AddSheet("Other");
        sheet.SetArrayFormula("D1:D2", "INDEX(Orders!A2:C6,{1;2},3)");
        document.Calculate();
        Assert.Equal(Read(document["Orders"], 2, 3, rows: 2, columns: 1), Read(sheet, 1, 4));
    }

    [Theory]
    [InlineData("IFERROR(VSTACK(1/0,CELL(\"contents\",A1)),0)")]
    [InlineData("IFERROR(EDATE(C2:C6,CELL(\"contents\",A1)),0)")]
    [InlineData("IFERROR(SORT(1/0,CELL(\"contents\",A1)),0)")]
    public void Error_does_not_hide_an_argument_that_stays_uncalculated(string formula) {
        using ExcelDocument document = CreateOrders(out ExcelSheet sheet);
        sheet.SetDynamicArrayFormula("M1", formula);
        document.Calculate();
        Assert.False(sheet.TryGetCachedFormulaValue(1, 13, out _));
        Assert.False(Assert.Single(document.InspectFormulas().Formulas).IsSupportedByOfficeIMO);
    }

    [Fact]
    public void Bracketed_name_in_a_lambda_body_is_a_table_column() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Table");
        sheet.Cell(1, 1).Value("Amount");
        sheet.Cell(1, 2).Value("Result");
        sheet.Cell(2, 1).Value(20);
        sheet.AddTable("A1:B2", name: "Amounts");
        sheet.Cell(2, 2).Formula("SUM(BYROW({1},LAMBDA(Amount,SUM([Amount]))))");
        document.Calculate();
        Assert.Equal("20", Read(sheet, 2, 2, rows: 1, columns: 1));
    }

    [Fact]
    public void Single_result_fills_a_fixed_array_range() {
        using ExcelDocument document = CreateOrders(out ExcelSheet sheet);
        sheet.SetArrayFormula("M1:N2", "SUM(C2:C6)");
        sheet.SetArrayFormula("P1:Q2", "IFS(TRUE,Z1)");
        document.Calculate();
        Assert.Equal("22,22;22,22", Read(sheet, 1, 13));
        Assert.Equal("0,0;0,0", Read(sheet, 1, 16));
    }

    [Theory]
    [InlineData("SUM(@C2:C6)", "SUM(_xlfn.SINGLE(C2:C6))", "3")]
    [InlineData("\"a@b\"&@SORT(C2:C6)", "\"a@b\"&_xlfn.SINGLE(_xlfn._xlws.SORT(C2:C6))", "a@b2")]
    [InlineData("SUM(@(C2:C6),@INDEX(C2:C6,@C2:C6))", "SUM(_xlfn.SINGLE((C2:C6)),_xlfn.SINGLE(INDEX(C2:C6,_xlfn.SINGLE(C2:C6))))", "12")]
    [InlineData("SUM(@C2 :C6)", "SUM(_xlfn.SINGLE(C2 :C6))", "3")]
    [InlineData("SUM(@1E3,@2.5e-1*4)", "SUM(_xlfn.SINGLE(1E3),_xlfn.SINGLE(2.5e-1)*4)", "1001")]
    [InlineData("@{\"a}b\";\"c\"}", "_xlfn.SINGLE({\"a}b\";\"c\"})", "a}b")]
    [InlineData("@LAMBDA(x,x)({1;2})", "_xlfn.SINGLE(_xlfn.LAMBDA(_xlpm.x,_xlpm.x)({1;2}))", "1")]
    [InlineData("BYROW(C2:C3,SUM)", "_xlfn.BYROW(C2:C3,_xleta.SUM)", "5")]
    [InlineData("LAMBDA(a,[b],a+b)(2)", "_xlfn.LAMBDA(_xlpm.a,_xlop.b,_xlpm.a+_xlpm.b)(2)", "2")]
    public void Formula_is_stored_as_Excel_writes_it(string formula, string stored, string expected) {
        using ExcelDocument document = CreateOrders(out ExcelSheet sheet);
        sheet.Cell(3, 13).Formula(formula);
        using var stream = new MemoryStream(document.ToBytes());
        using ExcelDocument loaded = ExcelDocument.Load(stream);
        loaded.Calculate();

        Assert.Equal(stored, loaded["Orders"].GetFormulaText(3, 13));
        Assert.Equal(expected, Read(loaded["Orders"], 3, 13, rows: 1, columns: 1));
    }

    [Theory]
    [InlineData("SUM(MAP({1,4},SQRT))", "50")]
    [InlineData("SUM(BYROW({1;4},ABS))", "5")]
    [InlineData("INDEX(GROUPBY(B2:B6,C2:C6,SUM,0,0),1,2)", "3")]
    public void Defined_name_wins_over_a_function_spelled_like_it(string formula, string expected) {
        using ExcelDocument document = CreateOrders(out ExcelSheet sheet);
        ExcelSheet other = document.AddSheet("Other");
        document.SetNamedFormula("SQRT", "LAMBDA(x,x*10)");
        document.SetNamedFormula("SUM", "LAMBDA(x,ROWS(x))", sheet);
        document.SetNamedFormula("ABS", "LAMBDA(x,x*100)", other);
        sheet.Cell(3, 13).Formula(formula);
        using var stream = new MemoryStream(document.ToBytes());
        using ExcelDocument loaded = ExcelDocument.Load(stream);
        loaded.Calculate();
        Assert.Equal(expected, Read(loaded["Orders"], 3, 13, rows: 1, columns: 1));
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xlsb)]
    public void Loaded_spill_follows_its_input(ExcelFileFormat format) {
        using ExcelDocument document = CreateOrders(out ExcelSheet sheet);
        sheet.SetDynamicArrayFormula("M1", "FILTER(A2:C6,C2:C6>4)");
        sheet.Cell(8, 1).Formula("\"n\"&M1");
        document.Calculate();
        using var stream = new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = format }));
        using ExcelDocument loaded = ExcelDocument.Load(stream);
        sheet = loaded["Orders"];
        Assert.True(sheet.TryGetCachedFormulaValue(8, 1, out string? text));
        Assert.Equal("nAnn", text);

        sheet.Cell(3, 3).Value(7);
        loaded.Calculate();
        Assert.Equal("Ann,East,5;Bob,West,7;Cid,East,9", Read(sheet, 1, 13));

        using var again = new MemoryStream(loaded.ToBytes(new ExcelSaveOptions { Format = format }));
        using ExcelDocument reloaded = ExcelDocument.Load(again);
        Assert.Equal("Ann,East,5;Bob,West,7;Cid,East,9", Read(reloaded["Orders"], 1, 13));
    }

    [Fact]
    public void Results_that_rest_on_an_uncalculated_formula_ask_Excel_to_recalculate_after_a_change() {
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Stale");
            sheet.Cell(1, 1).Value(5);
            sheet.Cell(1, 2).Formula("CELL(\"contents\",A1)");
            sheet.Cell(2, 2).Formula("B1*10");
            byte[] bytes = document.ToBytes();
            stream.Write(bytes, 0, bytes.Length);
        }
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
            WorksheetPart part = package.WorkbookPart!.WorksheetParts.Single();
            part.Worksheet!.Descendants<Cell>().Single(cell => cell.CellReference == "B1").CellValue = new CellValue("5");
            part.Worksheet.Descendants<Cell>().Single(cell => cell.CellReference == "B2").CellValue = new CellValue("50");
            package.WorkbookPart.Workbook!.CalculationProperties = null;
        }

        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(stream.ToArray()));
        loaded.Calculate();
        Assert.False(AsksForCalculation(loaded));

        loaded["Stale"].Cell(1, 1).Value(7);
        loaded.Calculate();
        Assert.True(AsksForCalculation(loaded));

        // With everything calculated again there is nothing left to ask for.
        loaded["Stale"].Cell(1, 2).Formula("A1");
        loaded.Calculate();
        Assert.False(AsksForCalculation(loaded));
        Assert.Equal("70", Read(loaded["Stale"], 2, 2, rows: 1, columns: 1));

        static bool AsksForCalculation(ExcelDocument document) {
            using SpreadsheetDocument saved = SpreadsheetDocument.Open(new MemoryStream(document.ToBytes()), false);
            return saved.WorkbookPart!.Workbook!.CalculationProperties?.FullCalculationOnLoad?.Value == true;
        }
    }

    // Every reading of this reference used to read it again twice.
    [Fact(Timeout = 60000)]
    public async Task Repeated_sheet_ranges_can_be_inspected() {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "3d-original.xlsx");
        using ExcelDocument document = ExcelDocument.Load(source);
        ExcelFormulaInspection report = await Task.Run(() => document.InspectFormulas());
        Assert.Contains(report.Formulas, formula => formula.Formula.Contains("A1:'Sheet1:Sheet3'!C3"));
    }
}
