using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using System.Text;
using System.Text.RegularExpressions;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Kinds of references and values in .xlsb formulas that used to be lost or changed.</summary>
public sealed class ExcelXlsbFormulaReferenceTests {
    // Excel saved one workbook in both formats: lambdas called in place, trimmed ranges, names without a definition, a range from
    // a chart sheet, functions that get data from the web, #REF! areas and joined areas.
    [Fact]
    public void Formulas_are_read_and_stored_as_Excel_does() {
        byte[] excel = Fixture("formula-references.xlsb");
        using ExcelDocument xlsx = Load(Fixture("formula-references.xlsx"));
        using ExcelDocument xlsb = Load(excel);
        byte[] written = Save(xlsx);
        using ExcelDocument back = Load(written);

        string[] expected = Formulas(xlsx);
        Assert.Equal(25, expected.Length);
        Assert.Empty(expected.Except(Formulas(xlsb)));
        Assert.Equal(expected, Formulas(xlsb));
        Assert.Equal(expected, Formulas(back));
        Assert.Equal(Tokens(excel, "sheet2"), Tokens(written, "sheet2"));
        foreach (string name in new[] { "Nope", "Chart1", "_xlpm.x", "_xlfn.IMAGE", "_xlfn._TRO_ALL" }) Assert.Equal(NameRecord(excel, name), NameRecord(written, name));
        // An undefined name is no name of the workbook, and can become one.
        Assert.Null(xlsb.GetNamedRange("Nope"));
        xlsb.SetNamedRange("Nope", "'Data'!$A$4", save: false);
        using ExcelDocument defined = Load(Save(xlsb));
        Assert.Equal("Nope+1", defined["Formulas"].GetFormulaText(10, 1));
        defined.Calculate();
        Assert.Equal(5D, defined["Formulas"].Cell(11, 1).GetValue<double>());
    }

    // Excel saved these workbooks in both formats too: arrays given to SUM and MAX, and lambdas that return a lambda.
    [Theory]
    [InlineData("formula-array-arguments", "Nested", "sheet3", new[] { 39, 45, 45, 6, 4, 3 })]
    [InlineData("returned-lambdas", "Calls", "sheet1", new[] { 3, 3, 7, 6 })]
    [InlineData("let-call", "Calls", "sheet1", new[] { 5 })]
    public void Arrays_and_returned_lambdas_are_stored_as_Excel_does(string file, string sheet, string part, int[] values) {
        byte[] excel = Fixture(file + ".xlsb");
        using ExcelDocument xlsx = Load(Fixture(file + ".xlsx"));
        using ExcelDocument xlsb = Load(excel);
        byte[] written = Save(xlsx);
        using ExcelDocument back = Load(written);

        string[] expected = Formulas(xlsx, sheet);
        Assert.Equal(values.Length, expected.Length);
        Assert.Equal(expected, Formulas(xlsb, sheet));
        Assert.Equal(expected, Formulas(back, sheet));
        Assert.Equal(Calls(excel), Calls(written));
        back.ClearCachedFormulaResults();
        back.Calculate();
        Assert.Equal(values, Enumerable.Range(1, values.Length).Select(row => (int)back[sheet].Cell(row, 1).GetValue<double>()));

        // Excel gives the range of UNIQUE and SORT the array class, where the writer keeps a reference. Both stand for the range.
        string[] Calls(byte[] workbook) => Tokens(workbook, part).Select(static formula => formula.Replace(" 7B", " 3B")).ToArray();
    }

    // Excel saved the same formulas in ordinary cells, where x is one value (@x), and as array formulas, where it is the whole range.
    [Fact]
    public void A_parameter_holds_an_array_only_in_an_array_formula() {
        byte[] excel = Fixture("single-parameter.xlsb");
        using ExcelDocument xlsx = Load(Fixture("single-parameter.xlsx"));
        byte[] written = Save(xlsx);

        Assert.Equal(8, Tokens(excel, "sheet1").Length);
        Assert.Equal(Tokens(excel, "sheet1"), Tokens(written, "sheet1"));
        Assert.Equal(new[] { "63", "43", "43", "63", "43", "43", "", "" }, Parameters(excel));
        Assert.Equal(Parameters(excel), Parameters(written));

        static string[] Parameters(byte[] workbook) => Tokens(workbook, "sheet1", exact: true)
            .Select(static formula => string.Concat(Regex.Matches(formula, "([46]3)_xlpm.x").Cast<Match>().Select(static match => match.Groups[1].Value))).ToArray();
    }

    // Excel stores a call of what LET returns as an array formula, like a call of a LAMBDA.
    [Fact]
    public void A_typed_call_of_what_LET_returns_is_an_array_formula() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        data.Cell(1, 1).Value(5D);
        data.Cell(1, 1).Formula("LET(a,1,LAMBDA(y,a+y))(4)");

        Assert.Contains(" 63_xlpm.a", Assert.Single(Tokens(Fixture("let-call.xlsb"), "sheet1", exact: true)));
        Assert.Contains(" 63_xlpm.a", Assert.Single(Tokens(Save(document), "sheet1", exact: true)));
    }

    // In the name Adder, x and y have the array class. The class of one value would make them @x and @y.
    [Fact]
    public void Parameters_of_a_named_lambda_can_hold_arrays() {
        using ExcelDocument xlsx = Load(Fixture("returned-lambdas.xlsx"));

        Assert.Equal(Classes(Fixture("returned-lambdas.xlsb")), Classes(Save(xlsx)));

        static string Classes(byte[] workbook) {
            byte[] record = NameRecord(workbook, "Adder");
            int start = 13 + 2 * "Adder".Length;
            var classes = new StringBuilder();
            XlsbFormulaTokenScanner.Visit(record, start + 4, BitConverter.ToInt32(record, start), (_, token, _) => classes.Append(token.ToString("X2")).Append(' '));
            return classes.ToString();
        }
    }

    // The classes are those of a workbook saved by Excel. With the class of one value, the sum would only have the first item.
    [Theory]
    [InlineData("SUM(_xlfn.UNIQUE(A1:A9))", " 25 62 SUM", 45)]
    [InlineData("SUM(_xlfn._xlws.SORT(A1:A9))", " 25 62 SUM", 45)]
    [InlineData("SUM(_xlfn.SEQUENCE(3))", " 1E 62 SUM", 6)]
    [InlineData("SUM(_xlfn.XLOOKUP(1,A1:A9,A1:B9))", " 25 22 SUM", 1)]
    [InlineData("SUM(_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(A1:A9))", " 25 22 SUM", 45)]
    [InlineData("SUM(_xlfn.IFS(TRUE,A1:A9))", " 25 22 SUM", 45)]
    [InlineData("SUM(_xlfn.SWITCH(1,1,A1:A9))", " 25 22 SUM", 45)]
    [InlineData("SUM(_xlfn.STOCKHISTORY(\"MSFT\",45000))", " 17 1E 62 SUM", null)]
    [InlineData("SUM(_xlfn.IFNA(A1:A9,0))", " 65 1E 62 SUM", 45)]
    public void Arrays_given_to_a_function_stay_whole(string formula, string tokens, int? value) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        for (int row = 1; row <= 9; row++) data.Cell(row, 1).Value((double)row);
        data.Cell(1, 5).Value(0D);
        // Excel stores IFNA of a range as an array formula, and the others as ordinary ones.
        if (formula.Contains("IFNA")) data.SetDynamicArrayFormula("E1", formula);
        else data.Cell(1, 5).Formula(formula);
        document.Calculate();
        if (value != null) Assert.Equal(value.Value, data.Cell(1, 5).GetValue<double>());

        Assert.EndsWith(tokens, Assert.Single(Tokens(Save(document), "sheet1", exact: true)));
    }

    [Theory]
    [InlineData("1F FFFFFFFFFFFF3F43", "", "9007199254740991")]
    [InlineData("20 0000000000000000000000000000", "01000000 01000000 00 FFFFFFFFFFFF3F43", "{9007199254740991}")]
    [InlineData("4A 000000000000 1E 0100 03", "", "#REF!+1")]
    [InlineData("2B 000000000000000000000000 19 100000", "", "SUM(#REF!)")]
    // PtgMemArea with the cells of the joined areas as a PtgExtraMem, in front of the data of an array.
    [InlineData("26 00000000 1B00" + Areas + "15 60 0000000000000000000000000000 42 02 0400",
        "02000000 00000000020000000000000000000000 00000000020000000200000002000000 01000000 01000000 00 000000000000F03F", "SUM((A1:A3,C1:C3),{1})")]
    [InlineData("27 07 000000 1B00" + Areas + "15 19 100000", "", "SUM((A1:A3,C1:C3))")]
    [InlineData("28 00000000 1B00" + Areas + "15 19 100000", "", "SUM((A1:A3,C1:C3))")]
    public void Tokens_that_Excel_can_write_are_read(string tokens, string extra, string formula) {
        Assert.True(XlsbFormulaTextReader.TryRead(Bytes(tokens), out string? text, extra: Bytes(extra)));
        Assert.Equal(formula, text);
        // Data that ends early belongs to a damaged file.
        if (extra.Length != 0) Assert.False(XlsbFormulaTextReader.TryRead(Bytes(tokens), out _, extra: Bytes(extra).Take(Bytes(extra).Length / 2).ToArray()));
    }

    private const string Areas = " 25 00000000 02000000 00C0 00C0 25 00000000 02000000 02C0 02C0 10 ";

    [Theory]
    [InlineData("[0]!Rate*2+Rate")]
    [InlineData("SUM('Report'!Print_Area)")]
    [InlineData("SUM('Report'!#REF!)")]
    [InlineData("SUM([1]!Sales[Amount])")]
    [InlineData("SUM([1]!Sales[[#Headers],[Net price]:[Tax '#]])")]
    [InlineData("ROWS([1]!Sales[#All])")]
    [InlineData("SUM([1]!Sales[@Amount])", "SUM([1]!Sales[['@Amount]])")] // a column named @Amount
    [InlineData("SUM(_xlfn.XLOOKUP(1,C1:C9,D1:D9) (D1:D9))")] // an intersection
    [InlineData("SUM(_xlfn.LET(_xlpm.r,C1:C9,_xlpm.r) (C2:C3))")]
    public void Names_and_tables_elsewhere_survive_both_formats(string formula, string? stored = null) {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet data = created.AddSheet("Data"), report = created.AddSheet("Report");
        report.Cell(1, 1).Value(3D);
        created.SetNamedRange("Rate", "'Report'!$A$1", save: false);
        created.SetNamedRange("Rate", "'Report'!$A$2", data, save: false);
        report.PageSetup.PrintArea = "A1:B2";
        data.Cell(2, 1).Formula("[Prices.xlsx]List!A1");
        data.Cell(1, 1).Formula(formula);

        using ExcelDocument binary = Load(Save(created));
        // Editing the workbook writes the formula again.
        binary["Data"].Cell(3, 1).Formula(formula + "+1");
        using ExcelDocument edited = Load(Save(binary));
        string sheet = PackageEntries.ReadText(edited.ToBytes(ExcelFileFormat.Xlsx), "xl/worksheets/sheet1.xml");
        string[] formulas = Regex.Matches(sheet, "<(?:x:)?f[^>]*>(.*?)</(?:x:)?f>").Cast<Match>().Select(static match => match.Groups[1].Value).ToArray();
        stored ??= formula;
        Assert.Equal(new[] { stored, "[1]List!A1", stored + "+1" }, formulas);
    }

    private static string[] Formulas(ExcelDocument document, string sheet = "Formulas") =>
        document[sheet].InspectFormulas().Formulas.OrderBy(static item => item.CellReference, StringComparer.Ordinal).Select(static item => item.CellReference + " " + item.Formula.Replace("'", "")).ToArray();

    /// <summary>The operand and operator tokens of each formula, with names and without the optional jumps of IF.</summary>
    private static string[] Tokens(byte[] workbook, string sheet, bool exact = false) {
        string[] names = Records(workbook, "xl/workbook.bin").Where(static record => record.Type == BrtName).Select(static record => NameOf(record.Data)).ToArray();
        var formulas = new List<string>();
        foreach (XlsbRecord record in Records(workbook, "xl/worksheets/" + sheet + ".bin")) {
            // BrtFmlaNum and BrtFmlaError have a result in front of the flags, and BrtArrFmla a range.
            int start = record.Type switch { BrtFmlaNum => 18, BrtFmlaError => 11, BrtArrFmla => 17, _ => -1 };
            if (start < 0 || record.Data[start + 4] == 0x01) continue; // PtgExp stands for the array formula that follows
            var text = new StringBuilder();
            bool array = record.Type == BrtArrFmla && !exact;
            XlsbFormulaTokenScanner.Visit(record.Data, start + 4, BitConverter.ToInt32(record.Data, start), (offset, token, operand) => {
                byte[] bytes = record.Data;
                if (token == 0x19) text.Append((bytes[operand] & 0x10) != 0 ? " SUM" : string.Empty);
                else if ((token & 0x1F) == 0x02 && token >= 0x20 && BitConverter.ToUInt16(bytes, operand + 1) == 4 && bytes[operand] == 1) text.Append(" SUM");
                else if ((token & 0x1F) == 0x03 && token >= 0x20) text.Append(' ').Append(Class(token, array)).Append(names[BitConverter.ToInt32(bytes, operand) - 1]);
                else text.Append(' ').Append(Class(token, array));
            });
            formulas.Add(text.ToString());
        }
        return formulas.ToArray();

        // In an array formula, Excel gives some operands the value class where the writer uses the array class. In others, the value
        // class takes one item of an array.
        static string Class(byte token, bool array) => (array && token >= 0x60 ? token - 0x20 : token).ToString("X2");
    }

    private const int BrtFmlaNum = 9, BrtFmlaError = 11, BrtName = 39, BrtArrFmla = 426;

    private static byte[] NameRecord(byte[] workbook, string name) =>
        Records(workbook, "xl/workbook.bin").Single(record => record.Type == BrtName && NameOf(record.Data) == name).Data;

    private static string NameOf(byte[] record) => Encoding.Unicode.GetString(record, 13, BitConverter.ToInt32(record, 9) * 2);

    private static IReadOnlyList<XlsbRecord> Records(byte[] workbook, string part) => XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(workbook, part)));

    private static byte[] Bytes(string hex) {
        hex = hex.Replace(" ", "");
        return Enumerable.Range(0, hex.Length / 2).Select(index => Convert.ToByte(hex.Substring(index * 2, 2), 16)).ToArray();
    }

    private static byte[] Fixture(string name) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Documents", "XlsbCorpus", "excel-generated", name));

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook));

    // The default policy refuses a file that would lose anything.
    private static byte[] Save(ExcelDocument document) => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
}
