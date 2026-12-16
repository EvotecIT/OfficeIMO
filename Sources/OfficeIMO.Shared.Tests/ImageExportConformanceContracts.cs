using OfficeIMO.Html.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Html;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Visio;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class ImageExportConformanceContracts {
    [Fact]
    public void DocumentFamiliesShareFormatIdentityAndPreallocationSafety() {
        const long maximumPixels = 20_000L;
        var results = new List<OfficeImageExportResult>();

        using (var excelStream = new MemoryStream())
        using (ExcelDocument workbook = ExcelDocument.Create(excelStream)) {
            ExcelSheet sheet = workbook.AddSheet("Budget");
            sheet.Cell(1, 1).Value("Excel");
            results.Add(sheet.Range("A1:D8").ToImage(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Webp,
                    Scale = 50D,
                    MaxRasterPixels = maximumPixels
                }));
        }

        HtmlConversionDocument html = HtmlConversionDocument.Parse(
            "<div style='width:200px;height:100px;background:#369;color:white'>HTML</div>");
        results.Add(html.ToImage(
            new HtmlRenderOptions {
                Format = OfficeImageExportFormat.Webp,
                Scale = 20D,
                ViewportWidth = 240D,
                MaxRasterPixels = maximumPixels
            }));

        PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(PdfDocument.Create(document => document
            .Content(content => content.Paragraph(paragraph => paragraph.AddText("PDF"))))
            .ToBytes()));
        results.Add(pdf.Pages[0].ToImage(
            new PdfImageExportOptions {
                Format = OfficeImageExportFormat.Webp,
                Scale = 50D,
                MaxRasterPixels = maximumPixels
            }));

        using (var presentationStream = new MemoryStream())
        using (PowerPointDocument presentation = PowerPointDocument.Create(presentationStream)) {
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240D),OfficeIMO.OfficeLength.Points(160D));
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundColor = OfficeColor.Parse("336699");
            results.Add(slide.ToImage(
                new PowerPointImageExportOptions {
                    Format = OfficeImageExportFormat.Webp,
                    Scale = 50D,
                    MaxRasterPixels = maximumPixels
                }));
        }

        using (var visioStream = new MemoryStream()) {
            VisioDocument document = VisioDocument.Create(visioStream);
            VisioPage page = document.AddPage("Budget").Size(OfficeLength.Inches(2D), OfficeLength.Inches(1D));
            page.AddRectangle(OfficeLength.Inches(1D), OfficeLength.Inches(0.5D), OfficeLength.Inches(1D), OfficeLength.Inches(0.5D), "Visio");
            results.Add(page.ToImage(
                new VisioImageExportOptions {
                    Format = OfficeImageExportFormat.Webp,
                    Scale = 50D,
                    Supersampling = 1,
                    MaxRasterPixels = maximumPixels
                }));
        }

        using (var wordStream = new MemoryStream())
        using (WordDocument document = WordDocument.Create(wordStream)) {
            document.AddParagraph("Word");
            results.Add(document.ToImage(
                new WordImageExportOptions {
                    Format = OfficeImageExportFormat.Webp,
                    Scale = 50D,
                    MaxRasterPixels = maximumPixels
                }));
        }

        Assert.Equal(6, results.Count);
        Assert.All(results, result => {
            Assert.Equal(OfficeImageExportFormat.Webp, result.Format);
            Assert.Equal("image/webp", result.ContentType);
            Assert.Equal(".webp", result.FileExtension);
            Assert.True((long)result.Width * result.Height <= maximumPixels);
            Assert.Contains(result.Diagnostics, diagnostic =>
                diagnostic.Code == OfficeImageExportDiagnosticCodes.RasterScaleReduced);
        });
    }

    [Fact]
    public void ResultRejectsMismatchedFormatBytesAtTheSharedBoundary() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));

        Assert.Throws<ArgumentException>(() =>
            new OfficeImageExportResult(
                OfficeImageExportFormat.Jpeg,
                1,
                1,
                png));
    }

    [Fact]
    public void ResultRejectsMismatchedDimensionsAtTheSharedBoundary() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 1, OfficeColor.White));

        Assert.Throws<ArgumentException>(() =>
            new OfficeImageExportResult(
                OfficeImageExportFormat.Png,
                1,
                1,
                png));
    }
}
