using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelLegacyFeatureOracleTests {
    [Fact]
    public void CrossSheetFormulasAndWorksheetRulesAgreeWithExcel() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "ExtendedDesktopLegacy", "FieldGuide.xls");
        using (var imported = ExcelDocument.Load(source)) AssertWorkshop(imported);
        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            ExcelDocument.Convert(source, destination, new ExcelDocumentConversionOptions { LossPolicy = OfficeConversionLossPolicy.Allow });
            using (var converted = ExcelDocument.Load(destination)) AssertWorkshop(converted);

            using var package = SpreadsheetDocument.Open(destination, false);
            var workbook = package.WorkbookPart!;
            var sheets = workbook.Workbook.Sheets!.Elements<Sheet>().ToDictionary(sheet => sheet.Name!.Value!, sheet =>
                ((WorksheetPart)workbook.GetPartById(sheet.Id!.Value!)).Worksheet);
            Assert.Equal("A1:C1", Assert.Single(sheets["Summary"].Descendants<MergeCell>()).Reference!.Value);
            Assert.Equal("'Field Data'!$B$2:$B$3",
                Assert.Single(workbook.Workbook.DefinedNames!.Elements<DefinedName>(), name => name.Name?.Value == "StationCount").Text);
            var data = sheets["Field Data"];
            var condition = Assert.Single(data.Descendants<ConditionalFormattingRule>());
            Assert.Equal(ConditionalFormattingOperatorValues.GreaterThan, condition.Operator?.Value);
            Assert.Equal("8", Assert.Single(condition.Elements<Formula>()).Text.TrimStart('='));
            var validation = Assert.Single(data.Descendants<DataValidation>());
            Assert.Equal(DataValidationValues.Whole, validation.Type?.Value);
            Assert.Equal("1", validation.Formula1!.Text);
            Assert.Equal("12", validation.Formula2!.Text);
        } finally {
            File.Delete(destination);
        }
    }

    private static void AssertWorkshop(ExcelDocument workbook) {
        Assert.Equal(new[] { "Summary", "Field Data" }, workbook.Sheets.Select(sheet => sheet.Name));
        var sheet = workbook.Sheets[0];
        Assert.Equal("Workshop inventory", sheet.Cell("A1").GetValue<string>());
        var crossSheet = sheet.Cell("B2").GetValue();
        Assert.Equal("SUM('Field Data'!B2:B3)", crossSheet.Formula?.Replace("$", ""));
        Assert.Equal("13", crossSheet.CachedText);
        var named = sheet.Cell("C2").GetValue();
        Assert.Equal("MAX(StationCount)", named.Formula);
        Assert.Equal("9", named.CachedText);
    }
}
