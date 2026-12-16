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

}
