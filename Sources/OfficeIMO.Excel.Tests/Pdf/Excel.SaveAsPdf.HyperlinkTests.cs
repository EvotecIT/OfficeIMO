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
    public void SaveAsPdf_ExcelWorkbook_Maps_External_Cell_Hyperlinks() {
        const string linkUri = "https://github.com/EvotecIT/OfficeIMO";
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHyperlinks.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Links" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Name");
            sheet.SetHyperlink(2, 1, linkUri, display: "OfficeIMO");

            ExcelHyperlinkInfo hyperlink = Assert.Single(sheet.GetHyperlinks()).Value;
            Assert.True(hyperlink.IsExternal);
            Assert.Equal(linkUri, hyperlink.Target);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("OfficeIMO", text);

        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(bytes);
        PdfCore.PdfLogicalLinkAnnotation link = Assert.Single(logical.GetLinksByUri(linkUri));
        Assert.Equal("OfficeIMO", link.Contents);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains("/Subtype /Link", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/URI (https://github.com/EvotecIT/OfficeIMO)", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Internal_Cell_Hyperlinks_To_Cell_Destinations() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfInternalHyperlinks.xlsx");

        byte[] bytes;
        byte[] summaryOnlyBytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath)) {
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).Value("Name");
            summary.SetInternalLink(2, 1, "Details!B3", display: "Open Details B3");
            ExcelSheet details = document.AddSheet("Details");
            details.Cell(1, 1).Value("Details Target");
            details.Cell(2, 1).Value("DestinationValue");
            details.Cell(3, 2).Value("CellSpecificTarget");

            ExcelHyperlinkInfo hyperlink = Assert.Single(summary.GetHyperlinks()).Value;
            Assert.False(hyperlink.IsExternal);
            Assert.Equal("'Details'!B3", hyperlink.Target);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = true,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

            summaryOnlyBytes = document.ToPdf(new ExcelPdfExportOptions {
                Sheets = new[] { new OfficeSheetSelector("Summary") },
                IncludeSheetHeadings = true,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(bytes);
        PdfCore.PdfDocumentInfo logicalInfo = PdfCore.PdfDocument.Load(bytes).Inspect();
        PdfCore.PdfNamedDestination destination = Assert.Single(logicalInfo.NamedDestinations, item => item.Name.EndsWith("-b3", StringComparison.Ordinal));
        PdfCore.PdfLogicalLinkAnnotation link = Assert.Single(logical.GetLinksByDestinationName(destination.Name));
        Assert.True(link.IsNamedDestinationLink);
        Assert.Equal("Open Details B3", link.Contents);
        Assert.Equal(destination.Name, link.DestinationName);
        Assert.Contains("details", destination.Name, StringComparison.Ordinal);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains("/Subtype /Link", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/S /GoTo", rawPdf, StringComparison.Ordinal);

        PdfCore.PdfDocumentReadResult summaryOnly = PdfCore.PdfDocumentReadResult.Load(summaryOnlyBytes);
        PdfCore.PdfDocumentInfo summaryOnlyInfo = PdfCore.PdfDocument.Load(summaryOnlyBytes).Inspect();
        Assert.DoesNotContain(summaryOnlyInfo.NamedDestinations, item => item.Name.IndexOf("details", StringComparison.Ordinal) >= 0);
        Assert.DoesNotContain(summaryOnly.Links, link => link.IsNamedDestinationLink);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_SameSheet_Internal_Cell_Hyperlinks_To_Cell_Destinations() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfSameSheetInternalHyperlinks.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Links" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Top Target");
            sheet.SetInternalLink(2, 1, "A1", display: "Back to Top");
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = true,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(bytes);
        PdfCore.PdfDocumentInfo logicalInfo = PdfCore.PdfDocument.Load(bytes).Inspect();
        PdfCore.PdfNamedDestination destination = Assert.Single(logicalInfo.NamedDestinations, item => item.Name.EndsWith("-a1", StringComparison.Ordinal));
        PdfCore.PdfLogicalLinkAnnotation link = Assert.Single(logical.GetLinksByDestinationName(destination.Name));
        Assert.Equal("Back to Top", link.Contents);
        Assert.Equal(destination.Name, link.DestinationName);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Drops_Internal_Cell_Hyperlinks_To_Unexported_Target_Cells() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfInternalHyperlinkHiddenTarget.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath)) {
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).Value("Name");
            summary.SetInternalLink(2, 1, "Details!B200", display: "Open Details B200");
            ExcelSheet details = document.AddSheet("Details");
            details.Cell(1, 1).Value("Details Header");
            details.Cell(2, 1).Value("Visible Detail");
            details.Cell(200, 2).Value("Hidden Target");
            details.PageSetup.PrintArea = "A1:B2";
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = true,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(bytes);
        PdfCore.PdfDocumentInfo logicalInfo = PdfCore.PdfDocument.Load(bytes).Inspect();
        Assert.Contains(logicalInfo.NamedDestinations, item => item.Name.IndexOf("details", StringComparison.Ordinal) >= 0);
        Assert.DoesNotContain(logicalInfo.NamedDestinations, item => item.Name.EndsWith("-b200", StringComparison.Ordinal));
        Assert.DoesNotContain(logical.Links, link => link.IsNamedDestinationLink && link.Contents == "Open Details B200");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Range_Hyperlinks_To_Cells_Without_A_Link_Of_Their_Own() {
        byte[] package;
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Links");
            for (int row = 1; row <= 4; row++) {
                for (int column = 1; column <= 4; column++) {
                    sheet.Cell(row, column).Value(ExcelA1.CellReference(row, column));
                }
            }
            var keepText = new ExcelHyperlinkOptions { KeepCellValue = true };
            sheet.AddHyperlink(2, 2, new Uri("https://example.org/first-area"), keepText);
            sheet.AddHyperlink(4, 4, new Uri("https://example.org/cell"), keepText);
            sheet.AddHyperlink(4, 1, new Uri("https://example.org/second-area"), keepText);
            package = document.ToBytes();
        }
        // The links of B2 and A4 become links of the ranges B2:C3 and C3:D4, listed in that order around the link of D4.
        string worksheet = PackageEntries.ReadText(package, "xl/worksheets/sheet1.xml");
        Assert.Contains("ref=\"B2\"", worksheet, StringComparison.Ordinal);
        Assert.Contains("ref=\"A4\"", worksheet, StringComparison.Ordinal);
        package = PackageEntries.Replace(package, "xl/worksheets/sheet1.xml",
            worksheet.Replace("ref=\"B2\"", "ref=\"B2:C3\"").Replace("ref=\"A4\"", "ref=\"c3:d4\""));

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Load(new MemoryStream(package))) {
            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(bytes);
        Assert.Equal(new[] { "B2", "B3", "C2", "C3" }, LinkedCells("https://example.org/first-area"));
        Assert.Equal(new[] { "D4" }, LinkedCells("https://example.org/cell"));
        Assert.Equal(new[] { "C4", "D3" }, LinkedCells("https://example.org/second-area"));
        Assert.Equal(7, logical.Links.Count);

        string[] LinkedCells(string uri) => logical.GetLinksByUri(uri).Select(_ => _.Contents ?? string.Empty).OrderBy(_ => _, StringComparer.Ordinal).ToArray();
    }

#if EXCEL_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
    [Trait("Category", "ExcelPerformanceEvidence")]
#endif
    [Fact]
    public void SaveAsPdf_ExcelWorkbook_With_A_Link_On_Every_Row_Does_Not_Read_Every_Link_For_Each_Cell() {
#if EXCEL_PERFORMANCE_EVIDENCE
        const int rows = 20_000;
#else
        const int rows = 200;
#endif
        byte[] package;
        using (ExcelDocument created = ExcelDocument.Create()) {
            created.AddSheet("Data");
            package = created.ToBytes();
        }
        var sheetData = new StringBuilder();
        var hyperlinks = new StringBuilder();
        for (int row = 1; row <= rows; row++) {
            sheetData.Append($"<row r=\"{row}\"><c r=\"A{row}\" t=\"inlineStr\"><is><t>Row {row}</t></is></c>" +
                $"<c r=\"B{row}\" t=\"inlineStr\"><is><t>Top</t></is></c></row>");
            hyperlinks.Append($"<hyperlink ref=\"B{row}\" location=\"Data!A1\"/>");
        }
        package = PackageEntries.Replace(package, "xl/worksheets/sheet1.xml",
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
            $"<sheetData>{sheetData}</sheetData><hyperlinks>{hyperlinks}</hyperlinks></worksheet>");

        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(package));
        Assert.Equal(rows, document.Sheets[0].GetHyperlinks().Count);
#if EXCEL_PERFORMANCE_EVIDENCE
        var stopwatch = System.Diagnostics.Stopwatch.StartNew();
#endif
        PdfCore.PdfDocument pdf = document.ToPdf(new ExcelPdfExportOptions { MaxRowsPerSheet = rows });
#if EXCEL_PERFORMANCE_EVIDENCE
        stopwatch.Stop();
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(15), $"Exporting {rows} linked rows took {stopwatch.Elapsed}.");
#else
        byte[] bytes = pdf.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(bytes);
        Assert.Equal(rows, logical.Links.Count(_ => _.IsNamedDestinationLink));
#endif
    }

}
