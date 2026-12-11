using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(0, 1U, 0U, 1)]
    [InlineData(1, 1U, 1U, 1)]
    [InlineData(2, null, null, 3)]
    [InlineData(3, null, null, 3)]
    [InlineData(4, 0U, 1U, 3)]
    public void SaveAsPdf_ResolvesNativePrintFitDefaultsAndEnabledState(int settingsCase, uint? fitWidth, uint? fitHeight, int expectedPages) {
        string path = Path.Combine(_directoryWithFiles, "NativePrintDefaults" + settingsCase + ".xlsx");
        using (var source = ExcelDocument.Create(path, new ExcelCreateOptions { FirstSheetName = "Layout" })) {
            // Keep this print-setting matrix on its original physical column grid.
            using var workbook = SdkPackageSnapshot.EditAndLoad(source, package => {
                Font nativeFont = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet.Fonts!.Elements<Font>().First();
                nativeFont.FontName!.Val = "Calibri";
                nativeFont.FontSize!.Val = 11D;
            });
            ExcelSheet sheet = workbook.Sheets[0];
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(50));
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(80));
            sheet.ColumnWidth(3, ExcelColumnWidth.Characters(40));
            for (int row = 1; row <= 24; row++) {
                for (int column = 1; column <= 3; column++) sheet.Cell(row, column).Value("Cell");
                sheet.RowHeight(row, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(24)));
            }
            sheet.PageSetup.FitToWidth = 1; sheet.PageSetup.FitToHeight = 0; sheet.PageSetup.PaperSize = ExcelPaperSize.A4;
            workbook.Save(path);
        }
        // Native Excel omits dimensions that equal the format defaults and
        // retains cached dimensions when manual print scaling is enabled.
        using (var package = SpreadsheetDocument.Open(path, true)) {
            Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
            PageSetup setup = worksheet.GetFirstChild<PageSetup>()!;
            PageSetupProperties properties = worksheet.GetFirstChild<SheetProperties>()!.GetFirstChild<PageSetupProperties>()!;
            if (settingsCase == 2) properties.FitToPage = false;
            if (settingsCase == 3) properties.FitToPage = null;
            setup.Scale = 100;
            if (settingsCase <= 1) setup.FitToWidth = null;
            if (settingsCase == 1 || settingsCase == 4) setup.FitToHeight = null;
            if (settingsCase == 4) setup.FitToWidth = 0;
            worksheet.Save();
        }
        using var loaded = ExcelDocument.Load(path);
        ExcelSheetPageSetup pageSetup = loaded.Sheets[0].PageSetup;
        Assert.Equal(fitWidth, pageSetup.FitToWidth);
        Assert.Equal(fitHeight, pageSetup.FitToHeight);
        PdfCore.PdfDocumentInfo pdf = PdfCore.PdfInspector.Inspect(loaded.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(expectedPages, pdf.Pages.Count);
    }
}
