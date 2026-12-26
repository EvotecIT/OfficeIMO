using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>LET and LAMBDA formulas, and defined names that hold a lambda, in .xlsb workbooks.</summary>
public sealed class ExcelXlsbLambdaFormulaTests {
    private const int BrtFmlaNum = 9, BrtName = 39;

    // The losses are lambdas that are called where they are written, names of another worksheet and an undefined name.
    [Theory]
    [InlineData("named-lambdas.xlsx", 3)]
    [InlineData("lambda-review.xlsx", 3)]
    [InlineData("lambda-aggregate-and-closure.xlsx", 20)]
    [InlineData("isomitted-lambda-native.xlsx", 71)]
    [InlineData("group-aggregation-native.xlsx", 0)]
    [InlineData("let-aggregate-and-shape.xlsx", 0)]
    public void Formulas_and_results_that_Excel_saved_survive_xlsb_unless_they_are_reported(string fixture, int expectedLoss) {
        using ExcelDocument source = ExcelDocument.Load(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture));
        OfficeConversionReport? report = null;
        using ExcelDocument reloaded = Load(source.ToBytes(new ExcelSaveOptions {
            Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report, OnReport = result => report = result
        }));

        var lost = new List<string>();
        foreach (ExcelSheet sheet in source.Sheets) {
            Dictionary<string, ExcelFormulaCellInfo> saved = reloaded[sheet.Name].InspectFormulas().Formulas.ToDictionary(item => item.CellReference);
            foreach (ExcelFormulaCellInfo expected in sheet.InspectFormulas().Formulas) {
                if (!saved.TryGetValue(expected.CellReference, out ExcelFormulaCellInfo? actual)) {
                    lost.Add(expected.CellReference + " " + expected.Formula);
                    Assert.Contains(report!.Diagnostics, finding => finding.Code == "xlsb-write-formula" && finding.Location == "sheet:" + sheet.Name
                        && finding.Details!["cells"].Split(new[] { ", " }, StringSplitOptions.None).Contains(expected.CellReference));
                    continue;
                }
                Assert.Equal(Normalize(expected.Formula), Normalize(actual.Formula));
                Assert.Equal(expected.CachedValue, actual.CachedValue);
            }
        }
        Assert.True(lost.Count == expectedLoss, lost.Count + ": " + string.Join(" | ", lost));

        // Spaces and the quotes around sheet names may differ, but not inside text.
        static string Normalize(string formula) => string.Join("\"", formula.Split('"')
            .Select((part, index) => index % 2 == 0 ? part.Replace(" ", "").Replace("'", "").ToUpperInvariant() : part));
    }

    [Theory]
    [InlineData("_xlfn.LET(_xlpm.x,A1,_xlpm.y,_xlpm.x*2,_xlpm.x+_xlpm.y)", "6")]
    [InlineData("_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.n,_xlpm.n^2),_xlpm.f(A1)+_xlpm.f(3))", "13")]
    [InlineData("SUM(_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v+1)))", "12")]
    [InlineData("_xlfn.REDUCE(0,A1:A3,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))", "9")]
    [InlineData("SUM(_xlfn.BYROW(A1:A3,_xleta.SUM))", "9")]
    [InlineData("Scale(A1)+Scale(A1,10)", "27")]
    [InlineData("Factorial(4)", "24")]
    public void Formulas_and_lambda_names_keep_their_text_and_result(string formula, string result) {
        using ExcelDocument document = Load(CreateSource(formula));

        // The default policy refuses a file that would lose anything.
        using ExcelDocument binary = Load(ToXlsb(document));
        using ExcelDocument back = Load(binary.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }));

        ExcelSheet sheet = back["Data"];
        Assert.Equal(formula, sheet.GetFormulaText(1, 2));
        sheet.Calculate();
        Assert.True(sheet.TryGetCellText(1, 2, out string actual));
        Assert.Equal(result, actual);
        string[] names = back.SdkSnapshot().WorkbookPart!.Workbook!.DefinedNames!.Elements<DefinedName>().Select(name => name.Name!.Value!).ToArray();
        Assert.Contains("Scale", names);
        Assert.DoesNotContain(names, name => name.StartsWith("_xlp", StringComparison.Ordinal) || name.StartsWith("_xlo", StringComparison.Ordinal));
    }

    [Fact]
    public void Parameters_are_hidden_macro_names_that_the_formula_refers_to() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(2);
        sheet.Cell(1, 2).Formula("_xlfn.LET(_xlpm.x,A1,_xlpm.x)");
        document.Calculate();
        byte[] xlsb = ToXlsb(document);

        XlsbRecord parameter = Assert.Single(Records(xlsb, "xl/workbook.bin"), record => record.Type == BrtName && NameOf(record) == "_xlpm.x");
        // fHidden, fFunc and fProc, workbook scope, and the formula #NAME?.
        Assert.Equal(new byte[] { 0x0B, 0, 0, 0, 0, 0xFF, 0xFF, 0xFF, 0xFF }, parameter.Data.Take(9));
        Assert.Equal(new byte[] { 2, 0, 0, 0, 0x1C, 0x1D }, parameter.Data.Skip(13 + 2 * "_xlpm.x".Length).Take(6));

        byte[] cell = Records(xlsb, "xl/worksheets/sheet1.bin").Single(record => record.Type == BrtFmlaNum).Data;
        // PtgName LET, PtgName x, PtgRef A1, PtgName x, PtgFuncVar with four parameters and function 0x00FF.
        byte[] tokens = { 0x23, 1, 0, 0, 0, 0x23, 2, 0, 0, 0, 0x24, 0, 0, 0, 0, 0, 0xC0, 0x23, 2, 0, 0, 0, 0x42, 4, 0xFF, 0 };
        Assert.Equal(tokens, cell.Skip(22).Take(tokens.Length));
    }

    [Fact]
    public void Formulas_added_to_a_loaded_xlsb_share_its_parameters_and_declare_new_ones() {
        const string first = "_xlfn.LET(_xlpm.x,A1,_xlpm.x+1)", second = "_xlfn.LET(_xlpm.x,A2,_xlpm.z,2,_xlpm.x*_xlpm.z)";
        using ExcelDocument loaded = Load(ToXlsb(Load(CreateSource(first))));
        loaded.SetNamedRange("Added", "'Data'!$A$1", save: false);
        loaded["Data"].Cell(2, 2).Formula(second);
        byte[] edited = ToXlsb(loaded);

        string[] names = Records(edited, "xl/workbook.bin").Where(record => record.Type == BrtName).Select(NameOf).ToArray();
        Assert.Single(names, "_xlpm.x");
        Assert.Single(names, "_xlpm.z");
        using ExcelDocument reloaded = Load(edited);
        Assert.Equal(first, reloaded["Data"].GetFormulaText(1, 2));
        Assert.Equal(second, reloaded["Data"].GetFormulaText(2, 2));
    }

    [Theory]
    [InlineData("_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(5)")]
    [InlineData("_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1) (5)")]
    [InlineData("_xlfn.LET(A1,2,A1)")]
    [InlineData("_xlfn.LET(_xlpm.x,2)")]
    [InlineData("_xlfn.LET(_xlpm.x1,2,_xlpm.x1)")]
    public void A_formula_without_a_known_form_is_refused_or_reported(string formula) {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Data").Cell(1, 2).Formula(formula);

        var refusal = Assert.Throws<OfficeConversionException>(() => ToXlsb(document));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-formula");
        using ExcelDocument reported = Load(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report }));
        Assert.Empty(reported["Data"].InspectFormulas().Formulas);
    }

    [Fact]
    public void Ordinary_names_spelled_like_a_parameter_are_kept_and_never_stand_in_for_one() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        sheet.Cell(1, 1).Formula("_xlfn.LET(_xlpm.x,2,_xlpm.x)");
        byte[] xlsx = SdkPackageSnapshot.Edit(created, static package => {
            Workbook workbook = package.WorkbookPart!.Workbook!;
            workbook.InsertAfter(new DefinedNames(
                new DefinedName("#NAME?") { Name = "_xlpm.custom", Comment = "Kept" },
                new DefinedName("1") { Name = "_xlpm.x", LocalSheetId = 0U }), workbook.Sheets);
        });

        using ExcelDocument document = Load(xlsx);
        // The name of the worksheet would hide the parameter.
        var refusal = Assert.Throws<OfficeConversionException>(() => ToXlsb(document));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-formula" && finding.Message.Contains("_xlpm.x"));
        using ExcelDocument reloaded = Load(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report }));

        DefinedName name = Assert.Single(reloaded.SdkSnapshot().WorkbookPart!.Workbook!.DefinedNames!.Elements<DefinedName>(), item => item.Name == "_xlpm.custom");
        Assert.Equal(("#NAME?", "Kept", false), (name.Text, name.Comment?.Value, name.Hidden?.Value ?? false));
    }

    private static byte[] CreateSource(string formula) {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value(row + 1);
        sheet.Cell(1, 2).Formula(formula);
        return SdkPackageSnapshot.Edit(created, static package => {
            Workbook workbook = package.WorkbookPart!.Workbook!;
            workbook.InsertAfter(new DefinedNames(
                // Some workbooks saved by Excel declare a parameter like this.
                new DefinedName("#NAME?") { Name = "_xlpm.v", Hidden = true, Xlm = true },
                new DefinedName("_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<2,1,_xlpm.n*Factorial(_xlpm.n-1)))") { Name = "Factorial" },
                new DefinedName("_xlfn.LAMBDA(_xlpm.v,_xlop.by,_xlpm.v*IF(_xlfn.ISOMITTED(_xlpm.by),3.5,_xlpm.by))") { Name = "Scale" }), workbook.Sheets);
        });
    }

    private static string NameOf(XlsbRecord record) =>
        Encoding.Unicode.GetString(record.Data, 13, 2 * BitConverter.ToInt32(record.Data, 9));

    private static IReadOnlyList<XlsbRecord> Records(byte[] workbook, string part) {
        using var input = new MemoryStream(PackageEntries.ReadBytes(workbook, part), writable: false);
        return XlsbRecordReader.ReadAll(input);
    }

    private static ExcelDocument Load(byte[] bytes) => ExcelDocument.Load(new MemoryStream(bytes));

    private static byte[] ToXlsb(ExcelDocument document) => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
}
