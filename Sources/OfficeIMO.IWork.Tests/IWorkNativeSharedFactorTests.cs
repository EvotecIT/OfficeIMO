using System.Security.Cryptography;
using OfficeIMO.Excel;
using OfficeIMO.IWork;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    [Fact]
    public void Numbers_16_shared_factor_LCM_keeps_editable_formulas_and_recalculates_saved_values() {
        // A controlled Blank document authored in Numbers Creator Studio 16.0
        // (M16.0-7052.0.68-2), with a direct Numbers XLSX export.
        string sourcePath = VerifyNativeLcmFixture(".numbers", "a5c781b1795f9a7386c929fb5dd532db84d0bafcd3ca281eef1b441aa02541a5");
        string nativePath = VerifyNativeLcmFixture(".xlsx", "098676da5f0c297b0db3180ae97f9e4854dbe1fb76a1976320c1a4e11ab08322");

        using var source = IWorkSourceDocument.Load(sourcePath);
        Assert.Throws<InvalidDataException>(() => source.ToExcelResult(new() { Mode = IWorkConversionMode.EditableOnly }));
        using var result = source.ToExcelResult(new() {
            Mode = IWorkConversionMode.EditableOnly, AllowPartialEditableReconstruction = true
        });
        Assert.True(result.Report.IsPartialEditableReconstruction);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "IWORK_TABLE_FORMULA_PARTIAL"
            && diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.Omission);
        Assert.Equal(new[] { (5, 4), (5, 5) }, result.Report.FormulaCells
            .Where(cell => !cell.ExpressionIsComplete)
            .Select(cell => (cell.Row, cell.Column)));

        using var saved = new MemoryStream();
        result.Value.Save(saved);
        saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        using var native = ExcelDocument.Load(nativePath);
        var target = Assert.Single(reopened.Sheets);
        var apple = Assert.Single(native.Sheets);
        var table = Assert.Single(Assert.Single(result.Projection.Sheets).Tables);

        (int Row, int Column, string Expression, double Value)[] cases = [
            (2, 4, "LCM(B2,C2)", 100000000d),
            (2, 5, "LCM(100000000,10000000)", 100000000d),
            (3, 4, "LCM(B3:C3)", 180000000d),
            (3, 5, "LCM(60000000,90000000,30000000)", 180000000d),
            (4, 4, "LCM(B4:C4)", 999999999999999d),
            (4, 5, "LCM(999999999999999,333333333333333)", 999999999999999d),
            (5, 4, "LCM(B5:C5)", 9999999900000000d),
            (5, 5, "LCM(100000000,99999999)", 9999999900000000d),
            (6, 4, "LCM(B6:C6,0)", 0d),
            (6, 5, "LCM(100000000,99999999,0)", 0d),
            (7, 4, "GCD(B7:C7)", 10000000d),
            (7, 5, "2+2", 4d)
        ];
        foreach (var (row, column, expression, expected) in cases) {
            IWorkTableCell cell = table.GetCell(row, column)!;
            Assert.Equal("=" + expression, cell.Formula);
            Assert.True(cell.CachedValueIsComplete);
            Assert.Equal(expected, Assert.IsType<double>(cell.Value));
            Assert.Equal(row == 5 ? null : expression, target.GetFormulaText(row, column));
            Assert.Equal(expected, target.Cell(row, column).GetValue<double>());
            // Apple adds a title row above this table on export.
            Assert.NotNull(apple.GetFormulaText(row + 1, column));
            Assert.Equal(expected, apple.Cell(row + 1, column).GetValue<double>());
        }

        Assert.Equal(10, reopened.Calculate());
        foreach (var (row, column, _, expected) in cases)
            Assert.Equal(expected, target.Cell(row, column).GetValue<double>());
        target.Cell(2, 3).SetValue(30000000d);
        Assert.Equal(10, reopened.Calculate());
        using var edited = new MemoryStream();
        reopened.Save(edited);
        edited.Position = 0;
        using var final = ExcelDocument.Load(edited);
        Assert.Equal("LCM(B2,C2)", final.Sheets[0].GetFormulaText(2, 4));
        Assert.Equal(300000000d, final.Sheets[0].Cell(2, 4).GetValue<double>());
        Assert.Equal(100000000d, final.Sheets[0].Cell(2, 5).GetValue<double>());
        Assert.Equal(9999999900000000d, final.Sheets[0].Cell(5, 4).GetValue<double>());
        Assert.Empty(final.ValidateOpenXml());
    }

    private static string VerifyNativeLcmFixture(string extension, string sha256) {
        string path = CorpusFixture("native-exports/numbers-lcm-shared-factors-v16" + extension);
        Assert.Equal(sha256, Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant());
        return path;
    }
}
