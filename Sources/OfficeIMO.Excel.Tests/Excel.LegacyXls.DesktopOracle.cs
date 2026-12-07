using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelLegacyDesktopOracleTests {
    [Fact]
    public void ConvertsPictureFormulaAndEmbeddedChartWithoutLoss() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "DesktopLegacyOracle", "Workshop.xls");
        using (var imported = ExcelDocument.Load(source)) {
            AssertWorkshop(imported);
        }

        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            var conversion = ExcelDocument.Convert(source, destination);
            Assert.False(conversion.HasLoss);
            using (var workbook = ExcelDocument.Load(destination)) {
                AssertWorkshop(workbook);
            }
            using var package = SpreadsheetDocument.Open(destination, false);
            var drawings = Assert.Single(package.WorkbookPart!.WorksheetParts).DrawingsPart;
            Assert.NotNull(drawings);
            Assert.Single(drawings.ImageParts);
            Assert.Single(drawings.ChartParts);
        } finally {
            File.Delete(destination);
        }
    }

    private static void AssertWorkshop(ExcelDocument workbook) {
        // Observations from a read-only reopen in desktop Excel.
        ExcelSheet sheet = Assert.Single(workbook.Sheets);
        Assert.Equal("Inventory", sheet.Name);
        Assert.Equal("Birch", sheet.Cell("A2").GetValue<string>());
        Assert.Equal(17, sheet.Cell("B2").GetValue<int>());
        var formula = Assert.Single(sheet.InspectFormulas().Formulas);
        Assert.Equal("B4", formula.CellReference);
        Assert.Equal("SUM(B2:B3)", formula.Formula);
        Assert.Equal("22", formula.CachedValue);

    }
}
