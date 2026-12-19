using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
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
    public void SaveAsPdf_BoundsAggregateDenseWorksheetPositionsBeforePlanningTheNextSheet() {
        using var document = ExcelDocument.Create();
        ExcelSheet first = document.AddSheet("First");
        first.Cell(1, 1).Value("A");
        first.Cell(2, 2).Value("B");
        ExcelSheet second = document.AddSheet("Second");
        second.Cell(1, 1).Value("C");
        second.Cell(2, 2).Value("D");

        var options = new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 7 };
        OfficeIMO.OfficeLimitExceededException error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ConvertToPdfWithEvidence(options));
        Assert.Contains("MaxMaterializedWorksheetCells", error.Message, StringComparison.Ordinal);
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 0 }));

        options.MaxMaterializedWorksheetCells = 8;
        Assert.Equal(2, PdfCore.PdfInspector.Inspect(document.ToPdf(options).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report })).Pages.Count);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_ExportsUsedRangeWithoutInjectingSheetHeading() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfWorkbook.xlsx");
        string pdfPath = Path.Combine(_directoryWithFiles, "ExcelPdfWorkbook.pdf");

        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Sales" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Product");
            sheet.Cell(1, 2).Value("Amount");
            sheet.Cell(2, 1).Value("Licenses");
            sheet.Cell(2, 2).Value(1250.5);
            sheet.Cell(3, 1).Value("Support");
            sheet.Cell(3, 2).Value(250);
            document.Save();

            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));
        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.DoesNotContain("Sales", text);
        Assert.Contains("Product", text);
        Assert.Contains("Licenses", text);
        Assert.Contains("1250.5", text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_SkipsTrulyEmptyWorksheets() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfSkipEmptyWorksheets.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Delivery" })) {
            ExcelSheet delivery = document.Sheets[0];
            delivery.Cell(1, 1).Value("Workstream");
            delivery.Cell(1, 2).Value("Status");
            delivery.Cell(2, 1).Value("PDF workbench");
            delivery.Cell(2, 2).Value("Ready");
            delivery.AddTable("A1:B2", hasHeaderRow: true, name: "DeliveryTable", style: ExcelTableStyle.TableStyleMedium2);
            document.AddSheet("Empty one");
            document.AddSheet("Empty two");
            document.Save();

            bytes = document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        Assert.Single(info.Pages);
        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("PDF workbench", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_SkipsTableOutsideAnEmptyPrintArea() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfSkipTableOutsidePrintArea.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Delivery" })) {
            ExcelSheet delivery = document.Sheets[0];
            delivery.Cell(1, 1).Value("Workstream");
            delivery.Cell(2, 1).Value("PDF workbench");

            ExcelSheet excluded = document.AddSheet("Excluded");
            excluded.Cell(10, 1).Value("Owner");
            excluded.Cell(10, 2).Value("Status");
            excluded.Cell(11, 1).Value("OfficeIMO");
            excluded.Cell(11, 2).Value("Ready");
            excluded.AddTable("A10:B11", hasHeaderRow: true, name: "ExcludedTable", style: ExcelTableStyle.TableStyleMedium2);
            excluded.PageSetup.PrintArea = "A1:B2";
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {  }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        Assert.Single(info.Pages);
        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("PDF workbench", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.DoesNotContain("OfficeIMO", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_SkipsExplicitEmptyDefaultStyleCell() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfSkipExplicitEmptyCell.xlsx");

        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Delivery" })) {
            ExcelSheet delivery = document.Sheets[0];
            delivery.Cell(1, 1).Value("PDF workbench");
            document.AddSheet("Empty cell");
            document.Save();
        }

        using (SpreadsheetDocument package = SpreadsheetDocument.Open(workbookPath, true)) {
            WorkbookPart workbookPart = package.WorkbookPart!;
            Sheet emptySheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == "Empty cell");
            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(emptySheet.Id!);
            SheetData sheetData = worksheetPart.Worksheet.GetFirstChild<SheetData>()!;
            sheetData.Append(new Row(new Cell { CellReference = "A1" }) { RowIndex = 1U });
            worksheetPart.Worksheet.Save();
        }

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Load(workbookPath)) {
            bytes = document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        Assert.Single(info.Pages);
        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("PDF workbench", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_RendersWithExplicitMappedDefaultFontFamily() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfExplicitSerif.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Serif" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Title");
            sheet.Cell(2, 1).Value("Explicit serif default");
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                PdfOptions = { FontFamily = "serif" }
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("Explicit serif default", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void ToPdfDocument_ExcelWorkbook_Uses_Configured_Default_Table_Style() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfConfiguredDefaultTableStyle.xlsx");
        var configuredStyle = new PdfCore.PdfTableStyle {
            HeaderRowCount = 0,
            RepeatHeaderRowCount = 0,
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(9), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(9),
            CellPaddingTop = global::OfficeIMO.OfficeLength.Points(7), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(7),
            BorderColor = null,
            HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30),
            HeaderTextColor = global::OfficeIMO.OfficeColor.FromRgb(240, 245, 250),
            BandedRowFill = null,
            FontSize = global::OfficeIMO.OfficeLength.Points(10.5D),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(12D)
        };

        PdfCore.PdfDocument pdfDocument;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Styled" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Product");
            sheet.Cell(1, 2).Value("Amount");
            sheet.Cell(2, 1).Value("Licenses");
            sheet.Cell(2, 2).Value(1250.5);
            document.Save();

            pdfDocument = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable,
                PdfOptions = new PdfCore.PdfCreateOptions {
                    DefaultTableStyle = configuredStyle
                }
            });
        }

        PdfCore.PageBlock page = Assert.IsType<PdfCore.PageBlock>(Assert.Single(pdfDocument.Blocks));
        PdfCore.TableBlock table = Assert.Single(page.Blocks.OfType<PdfCore.TableBlock>());
        Assert.NotNull(table.Style);
        PdfCore.PdfTableStyle style = table.Style!;

        Assert.Equal(1, style.HeaderRowCount);
        Assert.Equal(1, style.RepeatHeaderRowCount);
        Assert.Equal(9, style.EffectiveCellPaddingLeft);
        Assert.Equal(7, style.EffectiveCellPaddingTop);
        Assert.Null(style.BorderColor);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30), style.HeaderFill);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(240, 245, 250), style.HeaderTextColor);
        Assert.Null(style.BandedRowFill);
        Assert.Equal(10.5D, style.FontSize?.ToPoints());
        Assert.Equal(12D, style.SpacingAfter.ToPoints());

        Assert.Equal(0, configuredStyle.HeaderRowCount);
        Assert.Equal(0, configuredStyle.RepeatHeaderRowCount);
        Assert.Null(configuredStyle.CellFills);
        Assert.Null(configuredStyle.ColumnWidthWeights);
    }

    [Fact]
    public void ToPdfDocument_ExcelWorkbook_Keeps_Excel_Default_Table_Style_For_Unrelated_PdfOptions() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfUnrelatedPdfOptions.xlsx");

        PdfCore.PdfDocument pdfDocument;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Styled" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Product");
            sheet.Cell(2, 1).Value("Licenses");
            document.Save();

            pdfDocument = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable,
                PdfOptions = new PdfCore.PdfCreateOptions {
                    DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9D)
                }
            });
        }

        PdfCore.PageBlock page = Assert.IsType<PdfCore.PageBlock>(Assert.Single(pdfDocument.Blocks));
        PdfCore.TableBlock table = Assert.Single(page.Blocks.OfType<PdfCore.TableBlock>());
        PdfCore.PdfTableStyle style = table.Style!;

        Assert.Equal(4D, style.EffectiveCellPaddingLeft);
        Assert.Equal(3D, style.EffectiveCellPaddingTop);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(230, 238, 247), style.HeaderFill);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(31, 78, 121), style.HeaderTextColor);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252), style.BandedRowFill);
    }

    [Theory]
    [InlineData("name")]
    [InlineData("position")]
    [InlineData("pattern")]
    public void SaveAsPdf_ExcelWorkbook_Respects_Selected_Sheets(string selection) {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfSelectedSheets-" + selection + ".xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath)) {
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).Value("Metric");
            summary.Cell(2, 1).Value("SelectedValue");
            summary.PageSetup.Header.Center.Text = "Selected Header &A";
            ExcelSheet internalSheet = document.AddSheet("Internal");
            internalSheet.Cell(1, 1).Value("HiddenValue");
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                Sheets = new[] { selection switch {
                    "position" => OfficeSheetSelector.From(1),
                    "pattern" => OfficeSheetSelector.From("Summ*"),
                    _ => OfficeSheetSelector.From("summary")
                } }
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Summary", text);
        Assert.Contains("Selected Header Summary", text);
        Assert.Contains("SelectedValue", text);
        Assert.DoesNotContain("HiddenValue", text);
    }


    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Omits_Hidden_Sheets_By_Default() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHiddenSheets.xlsx");

        byte[] visibleBytes;
        byte[] explicitHiddenBytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath)) {
            ExcelSheet visible = document.AddSheet("Visible");
            visible.Cell(1, 1).Value("VisibleSheetValue");
            ExcelSheet hidden = document.AddSheet("Hidden");
            hidden.Cell(1, 1).Value("HiddenSheetValue");
            hidden.Hidden(true);
            Assert.True(hidden.Hidden);
            document.Save();

            visibleBytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

            explicitHiddenBytes = document.ToPdf(new ExcelPdfExportOptions {
                Sheets = new[] { new OfficeSheetSelector("Hidden") },
                IncludeSheetHeadings = false,
                HeaderRowCount = 0
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument visiblePdf = PdfPigDocument.Open(new MemoryStream(visibleBytes));
        string visibleText = visiblePdf.GetPage(1).Text;
        Assert.Contains("VisibleSheetValue", visibleText);
        Assert.DoesNotContain("HiddenSheetValue", visibleText);

        using PdfPigDocument explicitHiddenPdf = PdfPigDocument.Open(new MemoryStream(explicitHiddenBytes));
        string hiddenText = explicitHiddenPdf.GetPage(1).Text;
        Assert.Contains("HiddenSheetValue", hiddenText);
    }

}
