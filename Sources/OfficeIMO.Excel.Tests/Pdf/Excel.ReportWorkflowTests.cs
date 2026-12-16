using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel
{
    [Fact]
    public void ReportWorkflow_TemplateFormulaChartPivot_PreflightsAndExportsPdf()
    {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelReportWorkflow.xlsx");
        try
        {
            byte[] pdfBytes;
            using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Report" }))
            {
                ExcelSheet sheet = document.Sheets[0];
                sheet.Cell(1, 1).Value("{{ReportTitle}}");
                sheet.Cell(2, 1).Value("Region");
                sheet.Cell(2, 2).Value("Revenue");
                sheet.Cell(2, 3).Value("Cost");
                sheet.Cell(2, 4).Value("Margin");
                sheet.Cell(3, 1).Value("East");
                sheet.Cell(3, 2).Value(120);
                sheet.Cell(3, 3).Value(50);
                sheet.Cell(3, 4).Formula("B3-C3");
                sheet.Cell(4, 1).Value("West");
                sheet.Cell(4, 2).Value(90);
                sheet.Cell(4, 3).Value(40);
                sheet.Cell(4, 4).Formula("B4-C4");
                int replacements = document.ApplyTemplate(new Dictionary<string, object?> { ["ReportTitle"] = "Executive revenue report" });
                Assert.Equal(1, replacements);
                Assert.Equal(2, document.RecalculateSupportedFormulas());
                Assert.True(sheet.TryGetCachedFormulaValue(3, 4, out string? eastMargin));
                Assert.Equal("70", eastMargin);
                sheet.AddTable("A2:D4", hasHeader: true, name: "RevenueData", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium4);
                sheet.AddChart(OfficeChartType.ColumnClustered, "A2:D4", new OfficeIMO.Excel.ExcelChartOptions { Row = 6, Column = 1, Width = OfficeLength.Pixels(420), Height = OfficeLength.Pixels(240), Title = "Revenue and Margin" });
                sheet.AddPivotTable("A2:D4", "F2", options: new ExcelPivotTableOptions { Name = "RevenuePivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Revenue", ExcelPivotDataFunction.Sum, "Total Revenue") }, PivotStyleName = "PivotStyleMedium9" });
                ExcelFeatureReport report = document.InspectFeatures();
                Assert.True(report.Can(ExcelPreflightCapability.BindTemplate));
                Assert.True(report.Can(ExcelPreflightCapability.CalculateFormulas));
                Assert.True(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                // SaveAsPdf calculates the pivot from its cache, so the preflight lets the export through.
                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.DoesNotContain("PDF-unrendered pivot tables", string.Join(Environment.NewLine, report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport)));
                document.Save();
                pdfBytes = document.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 1, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(560),OfficeIMO.OfficeLength.Points(520)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24)) }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(workbookPath, false))
            {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.Single(part => part.PivotTableParts.Any());
                Assert.Single(worksheetPart.TableDefinitionParts);
                Assert.Single(worksheetPart.PivotTableParts);
                Assert.Single(worksheetPart.DrawingsPart!.ChartParts);
            }

            using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(pdfBytes));
            string text = string.Concat(pdf.GetPages().Select(page => page.Text));
            Assert.Contains("Executive revenue report", text);
            Assert.Contains("Revenue and Margin", text);
            Assert.Contains("East", text);
            Assert.Contains("70", text);
        }
        finally
        {
            if (File.Exists(workbookPath))
            {
                File.Delete(workbookPath);
            }
        }
    }
}