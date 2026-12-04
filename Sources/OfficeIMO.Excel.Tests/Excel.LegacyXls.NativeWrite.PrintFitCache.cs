using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(false)]
    [InlineData(null)]
    [InlineData(true)]
    public void LegacyXls_NativeSave_PreservesStoredFitDimensionsAndScalingMode(bool? fitEnabled) {
        string xlsx = Path.Combine(_directoryWithFiles, "StoredPrintFit" + fitEnabled + ".xlsx");
        string xls = Path.ChangeExtension(xlsx, ".xls");
        using (var created = ExcelDocument.Create(xlsx, new ExcelCreateOptions { FirstSheetName = "Print" })) {
            ExcelSheet sheet = created.Sheets[0];
            sheet.Cell(1, 1).SetValue("Cached fit dimensions");
            sheet.PageSetup.FitToWidth = 2; sheet.PageSetup.FitToHeight = 0; sheet.PageSetup.Scale = 85;
            using ExcelDocument workbook = SdkMarkupEdits.EditWorksheetAndLoad(created, sheet.Name, worksheet =>
                worksheet.GetFirstChild<SheetProperties>()!.GetFirstChild<PageSetupProperties>()!.FitToPage = fitEnabled);
            workbook.Save(xls);
        }
        using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xls);
        result.EnsureNoImportErrors();
        var stored = Assert.Single(result.Workbook.Worksheets).PageSetup!;
        Assert.Equal(fitEnabled == true, stored.FitToPage);
        Assert.Equal((ushort)85, stored.Scale);
        Assert.Equal((ushort)2, stored.FitToWidth);
        Assert.Equal((ushort)0, stored.FitToHeight);
        ExcelSheetPageSetup effective = result.Document.Sheets[0].PageSetup;
        Assert.Equal(fitEnabled == true ? 2U : (uint?)null, effective.FitToWidth);
        Assert.Equal(fitEnabled == true ? 0U : (uint?)null, effective.FitToHeight);
    }
}
