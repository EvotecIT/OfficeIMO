using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, true, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, false, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, true, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, false, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, true, false)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, false, false)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, true, false)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, false, false)]
    public void ToPdf_StructuredHeadersKeepTheirRoleBelowTitleRows(
        ExcelPdfWorksheetLayoutMode layout, bool cellStyles, bool hasHeader) {
        using ExcelDocument workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Report");
        sheet.Cell(1, 1).Value("Delivery overview");
        sheet.Cell(4, 2).Value("Name");
        sheet.Cell(4, 3).Value("Status");
        sheet.Cell(4, 4).Value("Outside table");
        sheet.Cell(5, 2).Value("Platform");
        sheet.Cell(5, 3).Value("Ready");
        sheet.AddTable("B4:C5", hasHeader: hasHeader, name: "Delivery", style: ExcelTableStyle.TableStyleLight9);
        sheet.Range("A1:D5").FontFamily("Helvetica").FontSize(global::OfficeIMO.OfficeLength.Points(9));
        for (int column = 1; column <= 4; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(22));

        byte[] bytes = workbook.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 0,
            WorksheetLayout = layout,
            PdfOptions = new PdfCore.PdfCreateOptions {
                TaggedStructureMode = PdfCore.PdfTaggedStructureMode.CatalogMarkers
            },
            WorksheetFeatures = (cellStyles ? ExcelPdfWorksheetFeatures.All | ExcelPdfWorksheetFeatures.CellStyles : ExcelPdfWorksheetFeatures.All & ~ExcelPdfWorksheetFeatures.CellStyles)
        }).ToBytes();
        PdfCore.PdfReadDocument pdf = PdfCore.PdfReadDocument.Open(bytes);
        PdfCore.PdfTaggedContentInfo tags = Assert.IsType<PdfCore.PdfTaggedContentInfo>(pdf.TaggedContent);
        var headerIds = new HashSet<(int? Page, int Id)>(tags.StructureElements.Where(element => element.StructureType == "TH")
            .SelectMany(element => element.MarkedContentReferences)
            .Select(reference => (reference.PageObjectNumber, reference.MarkedContentId)));
        string[] headers = pdf.Pages.SelectMany(page => page.GetTextSpans()
            .Where(span => span.MarkedContentId.HasValue && headerIds.Contains((page.ObjectNumber, span.MarkedContentId.Value)))
            .GroupBy(span => span.MarkedContentId)
            .Select(group => string.Concat(group.Select(span => span.Text))))
            .OrderBy(text => text, StringComparer.Ordinal).ToArray();
        Assert.Equal(hasHeader ? new[] { "Name", "Status" } : Array.Empty<string>(), headers);
        Assert.Contains("Delivery overview", pdf.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Outside table", pdf.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Platform", pdf.ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void ToPdfDocument_ProjectsBuiltInExcelTableStyleIntoPdfCells() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfStructuredTableStyle.xlsx");

        PdfCore.PdfDocument pdfDocument;
        global::OfficeIMO.OfficeColor expectedAccent;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Report" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(10, 8).Value("Column1");
            sheet.Cell(10, 9).Value("SamAccountName");
            sheet.Cell(10, 10).Value("Group Name");
            sheet.Cell(11, 8).Value("DE-IPH-SQLDIST1");
            sheet.Cell(11, 9).Value("gMSADE189Acz5SS$");
            sheet.Cell(11, 10).Value("gMSA-de-DE-IPH-SQLDIST1_TR_Distribution");
            sheet.AddTable(
                "H10:J11",
                hasHeader: true,
                name: "IdentityData",
                style: ExcelTableStyle.TableStyleLight9,
                includeAutoFilter: true);
            document.Save();
            string accentArgb = Assert.IsType<string>(document.ResolveThemeColorArgb(4U));
            expectedAccent = global::OfficeIMO.OfficeColor.FromRgb(
                Convert.ToByte(accentArgb.Substring(accentArgb.Length - 6, 2), 16),
                Convert.ToByte(accentArgb.Substring(accentArgb.Length - 4, 2), 16),
                Convert.ToByte(accentArgb.Substring(accentArgb.Length - 2, 2), 16));

            pdfDocument = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable
            });
        }

        PdfCore.PageBlock page = Assert.IsType<PdfCore.PageBlock>(Assert.Single(pdfDocument.Blocks));
        PdfCore.TableBlock table = Assert.Single(page.Blocks.OfType<PdfCore.TableBlock>());
        PdfCore.PdfTableStyle style = Assert.IsType<PdfCore.PdfTableStyle>(table.Style);

        Assert.NotNull(style.CellFills);
        Assert.Equal(expectedAccent, style.CellFills![(0, 0)]);
        Assert.Equal(expectedAccent, style.CellFills[(0, 2)]);
        Assert.False(style.CellFills.ContainsKey((1, 0)));
        Assert.NotNull(style.CellBorders);
        Assert.Equal(6, style.CellBorders!.Count);

        PdfCore.PdfTextRun headerRun = Assert.Single(table.Cells[0][0].Runs);
        Assert.True(headerRun.Bold);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(255, 255, 255), headerRun.Color);
        Assert.False(Assert.Single(table.Cells[1][0].Runs).Bold);
    }

    [Fact]
    public void ToPdfDocument_BoundedReadPreservesDirectStylesWithoutLoadingWorksheetDom() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfBoundedStreaming.xlsx");
        using (ExcelDocument source = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Report" })) {
            ExcelSheet sheet = source.Sheets[0];
            sheet.Cell(1, 1).Value("Name");
            sheet.Cell(1, 2).Value("Status");
            sheet.Cell(2, 1).Value("Platform");
            sheet.Cell(2, 2).Value("Ready");
            sheet.Cell(3, 1).Value("Ignored");
            sheet.Cell(3, 2).Value("Outside limit");
            sheet.Range("A1").FillColor(global::OfficeIMO.OfficeColor.Parse("C00000")).Color(global::OfficeIMO.OfficeColor.Parse("FFFFFF")).Bold();
            source.Save();
        }

        using ExcelDocument document = ExcelDocument.Load(
            workbookPath,
            new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        var worksheetPart = Assert.Single(OfficeIMO.Excel.OpenXml.ExcelPartRef.WorksheetParts(document));
        Assert.False(worksheetPart.IsRootLoaded);

        PdfCore.PdfDocumentConversionResult conversion = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            MaxRowsPerSheet = 2,
            WorksheetRead = ExcelPdfWorksheetRead.Bounded,
            WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable
        });

        Assert.False(worksheetPart.IsRootLoaded);
        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "worksheet-bounded-read");
        PdfCore.PageBlock page = Assert.IsType<PdfCore.PageBlock>(Assert.Single(conversion.Value.Blocks));
        PdfCore.TableBlock table = Assert.Single(page.Blocks.OfType<PdfCore.TableBlock>());
        PdfCore.PdfTableStyle style = Assert.IsType<PdfCore.PdfTableStyle>(table.Style);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(192, 0, 0), style.CellFills![(0, 0)]);
        PdfCore.PdfTextRun headerRun = Assert.Single(table.Cells[0][0].Runs);
        Assert.True(headerRun.Bold);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(255, 255, 255), headerRun.Color);
        Assert.Equal(2, table.Rows.Count);
    }

    [Fact]
    public void ToPdfDocument_BoundedReadFallsBackToCreatedWorksheetStyles() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(2, 1).Value("Platform");
        sheet.Range("A1").FillColor(global::OfficeIMO.OfficeColor.Parse("C00000")).Color(global::OfficeIMO.OfficeColor.Parse("FFFFFF")).Bold();

        PdfCore.PdfDocumentConversionResult conversion = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            MaxRowsPerSheet = 2,
            WorksheetRead = ExcelPdfWorksheetRead.Bounded,
            WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable
        });

        PdfCore.PageBlock page = Assert.IsType<PdfCore.PageBlock>(Assert.Single(conversion.Value.Blocks));
        PdfCore.TableBlock table = Assert.Single(page.Blocks.OfType<PdfCore.TableBlock>());
        PdfCore.PdfTableStyle style = Assert.IsType<PdfCore.PdfTableStyle>(table.Style);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(192, 0, 0), style.CellFills![(0, 0)]);
        PdfCore.PdfTextRun headerRun = Assert.Single(table.Cells[0][0].Runs);
        Assert.True(headerRun.Bold);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(255, 255, 255), headerRun.Color);
    }

    [Fact]
    public void ToPdfDocument_BoundedReadIgnoresStaleDefaultWorksheetDimension() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfBoundedStaleDimension.xlsx");
        using (ExcelDocument source = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Report" })) {
            source.Sheets[0].Cell(3, 2).Value("Preserved");
            source.Save();
        }

        using (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument spreadsheet =
               DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(workbookPath, true)) {
            DocumentFormat.OpenXml.Spreadsheet.Worksheet worksheet =
                spreadsheet.WorkbookPart!.WorksheetParts.Single().Worksheet;
            worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetDimension>()!.Reference = "A1";
            worksheet.Save();
        }

        using ExcelDocument document = ExcelDocument.Load(
            workbookPath,
            new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        PdfCore.PdfDocumentConversionResult conversion = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            MaxRowsPerSheet = 2,
            WorksheetRead = ExcelPdfWorksheetRead.Bounded,
            WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable
        });

        PdfCore.PageBlock page = Assert.IsType<PdfCore.PageBlock>(Assert.Single(conversion.Value.Blocks));
        PdfCore.TableBlock table = Assert.Single(page.Blocks.OfType<PdfCore.TableBlock>());
        Assert.Equal("Preserved", Assert.Single(table.Cells[0][0].Runs).Text);
    }
}
