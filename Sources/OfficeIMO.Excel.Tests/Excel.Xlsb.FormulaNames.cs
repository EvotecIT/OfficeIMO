using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>What .xlsb formulas refer to by name: names of other worksheets, functions the workbook doesn't define and spilled results.</summary>
public sealed class ExcelXlsbFormulaNameTests {
    private const int BrtFmlaNum = 9, BrtName = 39;

    [Theory]
    [InlineData("'Rates'!Rate*2", "14")]
    [InlineData("SUM('Rates'!Block)+Rate", "103")]
    [InlineData("'Rates'!AddTen(5)", "15")]
    // Nothing here calculates these, so the saved result stays.
    [InlineData("IFERROR(NoSuchFunction(A1,\"x\"),4)", "0")]
    [InlineData("_xludf.IFNA(A1,1)", "0")]
    public void Names_of_other_worksheets_and_undefined_functions_keep_their_text(string formula, string result) {
        using ExcelDocument document = Load(CreateSource(formula));

        // The default policy refuses a file that would lose anything.
        using ExcelDocument binary = Load(ToXlsb(document));
        using ExcelDocument back = Load(binary.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }));

        ExcelSheet sheet = back["Data"];
        Assert.Equal(formula, sheet.GetFormulaText(1, 2));
        sheet.Calculate();
        Assert.True(sheet.TryGetCellText(1, 2, out string actual));
        Assert.Equal(result, actual);
        // An undefined function is a name in the formula only.
        Assert.DoesNotContain(back.SdkSnapshot().WorkbookPart!.Workbook!.DefinedNames!.Elements<DefinedName>(),
            static name => name.Name!.Value is "NoSuchFunction" or "_xludf.IFNA");
    }

    [Fact]
    public void A_name_of_another_worksheet_is_found_by_its_position_among_all_names() {
        byte[] xlsb = ToXlsb(Load(CreateSource("'Rates'!Rate*2")));

        XlsbRecord[] names = Records(xlsb, "xl/workbook.bin").Where(record => record.Type == BrtName).ToArray();
        int position = Array.FindIndex(names, record => NameOf(record) == "Rate" && BitConverter.ToUInt32(record.Data, 5) == 1U) + 1;
        byte[] cell = Records(xlsb, "xl/worksheets/sheet1.bin").Single(record => record.Type == BrtFmlaNum).Data;
        Assert.Equal(0x03, cell[22] & 0x1F); // PtgName
        Assert.Equal(position, BitConverter.ToInt32(cell, 23));
    }

    [Fact]
    public void An_undefined_function_is_a_hidden_macro_name_that_every_call_shares() {
        using ExcelDocument loaded = Load(ToXlsb(Load(CreateSource("NoSuchFunction(1)"))));
        loaded["Data"].Cell(2, 2).Formula("NoSuchFunction(2)+OtherFunction()");
        loaded["Rates"].Name = "New Rates";
        loaded["Data"].Cell(3, 2).Formula("'New Rates'!Rate");
        byte[] edited = ToXlsb(loaded);

        XlsbRecord[] names = Records(edited, "xl/workbook.bin").Where(record => record.Type == BrtName).ToArray();
        XlsbRecord function = Assert.Single(names, record => NameOf(record) == "NoSuchFunction");
        Assert.Single(names, record => NameOf(record) == "OtherFunction");
        // fHidden, fFunc and fProc without fFutureFunction, workbook scope, and the formula #NAME?.
        Assert.Equal(new byte[] { 0x0B, 0, 0, 0, 0, 0xFF, 0xFF, 0xFF, 0xFF }, function.Data.Take(9));
        Assert.Equal(new byte[] { 2, 0, 0, 0, 0x1C, 0x1D }, function.Data.Skip(13 + 2 * "NoSuchFunction".Length).Take(6));
        using ExcelDocument reloaded = Load(edited);
        Assert.Equal("NoSuchFunction(1)", reloaded["Data"].GetFormulaText(1, 2));
        Assert.Equal("NoSuchFunction(2)+OtherFunction()", reloaded["Data"].GetFormulaText(2, 2));
        Assert.Equal("'New Rates'!Rate", reloaded["Data"].GetFormulaText(3, 2));
    }

    // The published description has no form for these: a newer function it doesn't list, and a name that isn't defined.
    [Theory]
    [InlineData("_xlfn.NOSUCHFUNCTION(1)")]
    [InlineData("NoSuchName+1")]
    public void An_unknown_newer_function_or_name_is_still_reported(string formula) {
        using ExcelDocument document = Load(CreateSource(formula));

        var refusal = Assert.Throws<OfficeConversionException>(() => ToXlsb(document));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-formula");
    }

    [Fact]
    public void A_function_that_may_belong_to_the_VBA_project_is_still_reported() {
        using ExcelDocument document = ExcelDocument.Load(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "excel-populated-macro.xlsb"));
        document.AddSheet("Calls").Cell(1, 1).Formula("NoSuchFunction(1)");

        var refusal = Assert.Throws<OfficeConversionException>(() => ToXlsb(document));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-formula");
    }

    [Fact]
    public void A_spilled_result_with_empty_formula_elements_keeps_its_formula_and_values() {
        using ExcelDocument source = ExcelDocument.Load(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "array-if-native.xlsx"));
        // Excel wrote <f ca="1"/> into E83, D84 and E84 below and beside the formula in D83.
        // The workbook also holds rich value parts, which the save reports.
        OfficeConversionReport? report = null;
        using ExcelDocument reloaded = Load(source.ToBytes(new ExcelSaveOptions {
            Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report, OnReport = result => report = result
        }));

        Assert.DoesNotContain(report!.Diagnostics, static finding => finding.Code is "xlsb-write-formula" or "xlsb-write-array-formula");
        foreach (ExcelSheet sheet in source.Sheets) {
            Assert.Equal(sheet.GetFormulaText(83, 4), reloaded[sheet.Name].GetFormulaText(83, 4));
            foreach ((int row, int column) in new[] { (83, 4), (83, 5), (84, 4), (84, 5) }) {
                sheet.TryGetCellText(row, column, out string expected);
                reloaded[sheet.Name].TryGetCellText(row, column, out string actual);
                Assert.Equal(expected, actual);
            }
        }
    }

    [Fact]
    public void A_table_column_that_starts_with_an_at_sign_is_not_the_row_of_the_formula() {
        using ExcelDocument source = ExcelDocument.Load(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "structured-01-original.xlsx"));
        using ExcelDocument reloaded = Load(ToXlsb(source));

        ExcelSheet sheet = reloaded["Probes"];
        sheet.Calculate();
        Assert.True(sheet.TryGetCellText(12, 2, out string actual));
        Assert.Equal("75", actual);
    }

    private static byte[] CreateSource(string formula) {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        sheet.Cell(1, 1).Value(1);
        ExcelSheet rates = created.AddSheet("Rates");
        rates.Cell(1, 1).Value(1);
        rates.Cell(2, 1).Value(2);
        return SdkPackageSnapshot.Edit(created, package => {
            WorkbookPart part = package.WorkbookPart!;
            part.Workbook!.InsertAfter(new DefinedNames(
                new DefinedName("_xlfn.LAMBDA(_xlpm.n,_xlpm.n+10)") { Name = "AddTen", LocalSheetId = 1U },
                new DefinedName("Rates!$A$1:$A$2") { Name = "Block", LocalSheetId = 1U },
                new DefinedName("7") { Name = "Rate", LocalSheetId = 1U },
                new DefinedName("100") { Name = "Rate" }), part.Workbook.Sheets);
            Worksheet data = part.WorksheetParts.Single(item => part.GetIdOfPart(item) == part.Workbook.Descendants<Sheet>().First().Id).Worksheet!;
            data.Descendants<Row>().First().Append(new Cell { CellReference = "B1", CellFormula = new CellFormula(formula), CellValue = new CellValue("0") });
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
