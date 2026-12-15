using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Drawing;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Excel {

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Rejects_Invalid_Options() {
        Assert.Throws<ArgumentOutOfRangeException>(() => new ExcelPdfExportOptions { HeaderRowCount = -1 }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() => new ExcelPdfExportOptions { MaxRowsPerSheet = 0 }.Validate());
        Assert.Throws<ArgumentException>(() => new ExcelPdfExportOptions { WorksheetRead = ExcelPdfWorksheetRead.Bounded }.Validate());
    }

    [Fact]
    public void SaveAsPdf_ExcelShapingOnlyProfileAllowsWorkbookFontDiscoveryUntilCallerConfiguresFonts() {
        var options = new ExcelPdfExportOptions()
            .RenderingProfile(new OfficeRenderingProfile("shaping-only"));

        Assert.False(options.HasExplicitPdfFontConfiguration);

        options.PdfOptions!.DefaultFontSize = global::OfficeIMO.OfficeLength.Points(13);

        Assert.True(options.HasExplicitPdfFontConfiguration);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Reports_Unsupported_Export_Features() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfUnsupportedFeatureWarnings.xlsx");

        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 1,
            MaxRowsPerSheet = 2,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(460),OfficeIMO.OfficeLength.Points(320)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
        };

        byte[] bytes;
        PdfCore.PdfDocumentConversionResult result;
        PdfCore.PdfSaveResult saveResult;
        using (ExcelDocument source = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Warnings" })) {
            ExcelSheet sheet = source.Sheets[0];
            sheet.Cell(1, 1).Value("Name");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Alpha");
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 1).Value("Beta");
            sheet.Cell(3, 2).Value(20);
            sheet.PageSetup.Header.Center.Text = "&U&\"Arial,Bold\"&14&KFF0000Styled &D &T &A";
            sheet.PageSetup.Footer.Right.Text = "Page &P of &N";
            sheet.AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Values", "B2:B3", "B2:B3", "B2:B3") }),
                new ExcelChartOptions { Column = 4, Title = "Unsupported Bubble Chart", Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180) });

            // Truncated producer data must remain an unreadable-chart diagnostic.
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single()
                    .ChartSpace.Descendants<DocumentFormat.OpenXml.Drawing.Charts.BubbleSize>().Single().Remove());
            ExcelChart chart = Assert.Single(document.Sheets[0].Charts);
            Assert.False(chart.TryGetSnapshot(out _));

            document.Save(workbookPath);

            result = document.ConvertToPdfWithEvidence(options);
            bytes = result.ToBytes();
            using var output = new MemoryStream();
            saveResult = document.ConvertToPdfWithEvidence(options).Save(output);
        }

        using (PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes))) {
            string text = pdf.GetPage(1).Text;
            Assert.Contains("Styled", text);
            Assert.Contains(DateTime.Now.ToString("d", CultureInfo.CurrentCulture), text);
            Assert.Contains("Warnings", text);
            Assert.Contains("Page 1 of", text);
            Assert.Contains("Alpha", text);
            Assert.DoesNotContain("Beta", text);
            Assert.DoesNotContain("Unsupported Bubble Chart", text);
        }

        Assert.Contains(result.Warnings, warning => warning.Source == "Warnings" && warning.Code == "worksheet-header-footer-formatting");
        Assert.Contains(result.Warnings, warning => warning.Source == "Warnings" && warning.Code == "worksheet-rows");
        Assert.Contains(result.Warnings, warning => warning.Source == "Warnings" && warning.Code == "worksheet-chart" && warning.Message.Contains("could not be read", StringComparison.Ordinal));
        Assert.True(saveResult.Succeeded);
        Assert.Contains(saveResult.Warnings, warning => warning.Source == "Warnings" && warning.Code == "worksheet-header-footer-formatting");
        Assert.Contains(saveResult.Warnings, warning => warning.Source == "Warnings" && warning.Code == "worksheet-rows");
        Assert.Contains(saveResult.Warnings, warning => warning.Source == "Warnings" && warning.Code == "worksheet-chart");
    }
}
