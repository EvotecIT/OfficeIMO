using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument.Odp.Pdf;
using OfficeIMO.OpenDocument.Ods.Pdf;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class OpenDocumentPdfConversionContracts {
    [Fact]
    public void OdtFacadePreservesProjectionLossAndProducesReadablePdf() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Direct ODT PDF");
        source.AddTrackedParagraphInsertion("Tracked source", "Reviewer");

        using PdfDocument pdf = source.ToPdf(null, out OfficeConversionReport report);
        byte[] bytes = pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Equal("%PDF", Encoding.ASCII.GetString(bytes, 0, 4));
        Assert.Contains("Direct ODT PDF", PdfDocument.Load(new System.IO.MemoryStream(bytes)).ExtractText(), StringComparison.Ordinal);
        Assert.Contains(report.Diagnostics, diagnostic =>
            diagnostic.Location == "source-tracked-changes" && diagnostic.LossKind != OfficeConversionLossKind.None);
        Assert.True(report.HasLoss);
        OdfConversionLossException loss = Assert.Throws<OdfConversionLossException>(() => source.ToPdf(new OdtPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail }, out _));
        Assert.Contains(loss.Report.Mappings, mapping =>
            mapping.Feature == "source-tracked-changes" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.ThrowsAny<OfficeConversionException>(() => source.ToPdf(new OdtPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail }, out _));
    }

    [Fact]
    public void RecoveredPdfContentSavesToOpenDocumentPaths() {
        using PdfDocument pdf = PdfDocument.Load(PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Stock list"))
            .Table(new[] { new[] { "Item", "Count" }, new[] { "Pears", "12" }, new[] { "Plums", "7" } })
            .ToBytes());
        string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            string text = Path.Combine(folder, "stock.odt"), sheet = Path.Combine(folder, "stock.ods"), slides = Path.Combine(folder, "stock.odp");
            pdf.SaveAsOdt(text);
            pdf.SaveAsOds(sheet);
            pdf.SaveAsOdp(slides);

            Assert.Contains(OdtDocument.Load(text).Paragraphs, static paragraph => paragraph.Text == "Stock list");
            Assert.Equal("Pears", Assert.Single(OdsDocument.Load(sheet).Sheets).Cell(1, 0).Value.DisplayText);
            Assert.Single(OdpDocument.Load(slides).Slides);

            // A flat extension writes a flat XML document.
            text = Path.ChangeExtension(text, ".fodt"); sheet = Path.ChangeExtension(sheet, ".fods"); slides = Path.ChangeExtension(slides, ".fodp");
            pdf.SaveAsOdt(text);
            pdf.SaveAsOds(sheet);
            pdf.SaveAsOdp(slides);
            Assert.All(new[] { text, sheet, slides }, static path => Assert.StartsWith("<?xml", File.ReadAllText(path), StringComparison.Ordinal));
            Assert.Contains(OdtDocument.Load(text).Paragraphs, static paragraph => paragraph.Text == "Stock list");
            Assert.Equal("Pears", Assert.Single(OdsDocument.Load(sheet).Sheets).Cell(1, 0).Value.DisplayText);
            Assert.Single(OdpDocument.Load(slides).Slides);
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void OdsFacadeUsesExcelPdfEngineAndExposesInformationEvidence() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Revenue").Cell(0, 0).Text("Quarter total");

        using PdfDocument pdf = source.ToPdf(null, out OfficeConversionReport report);
        byte[] bytes = pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        string text = PdfDocument.Load(new System.IO.MemoryStream(bytes)).ExtractText();

        Assert.Equal("%PDF", Encoding.ASCII.GetString(bytes, 0, 4));
        Assert.Contains("Quarter total", text, StringComparison.Ordinal);
        Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(bytes)).Pages);
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
    }

    [Fact]
    public void OdsValuesFollowTheCultureInPdfAndImages() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Values").Cell(0, 0).Number(1.5);
        var german = System.Globalization.CultureInfo.GetCultureInfo("de-DE");

        Assert.Contains("1.5", Text(null));
        Assert.Contains("1,5", Text(german));
        Assert.Contains("1,5", Encoding.UTF8.GetString(source.ToImages(new OdsImageExportOptions {
            Format = OfficeImageExportFormat.Svg, Culture = german })[0].Bytes));

        string Text(System.Globalization.CultureInfo? culture) {
            using PdfDocument pdf = source.ToPdf(new OdsPdfExportOptions { Culture = culture });
            return PdfDocument.Load(new System.IO.MemoryStream(pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText();
        }
    }

    [Fact]
    public void OdpFacadeUsesPowerPointPdfEngineAndKeepsAnimationLoss() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide("Overview");
        slide.AddTextBox(OdfTestGeometry.Cm(1, 1, 8, 2), "Direct ODP PDF");
        OdpRectangle animated = slide.AddRectangle(OdfTestGeometry.Cm(1, 4, 2, 2));
        slide.AddFadeInAnimation(animated, TimeSpan.FromSeconds(1));

        using PdfDocument pdf = source.ToPdf(null, out OfficeConversionReport report);
        byte[] bytes = pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        string text = PdfDocument.Load(new System.IO.MemoryStream(bytes)).ExtractText();

        Assert.Equal("%PDF", Encoding.ASCII.GetString(bytes, 0, 4));
        Assert.Contains("Direct ODP PDF", text, StringComparison.Ordinal);
        Assert.Contains(report.Diagnostics, diagnostic =>
            diagnostic.Location == "source-presentation-animations" && diagnostic.LossKind != OfficeConversionLossKind.None);
        Assert.True(report.HasLoss);
    }

    [Fact]
    public void OdtPdfRepeatsRunningHeadersAndKeepsTablesImagesAndPageBreaks() {
        OdtDocument source = OdtDocument.Create();
        source.PageLayout.Header.AddParagraph("Quarterly header");
        source.PageLayout.Footer.AddParagraph("Confidential footer");
        source.AddHeading("Quarterly review", 1);
        OdtTable table = source.AddTable(2, 2, "Totals");
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Region";
        table.Rows[0].Cells[1].Paragraphs[0].Text = "Revenue";
        table.Rows[1].Cells[0].Paragraphs[0].Text = "North";
        table.Rows[1].Cells[1].Paragraphs[0].Text = "1200";
        source.AddParagraph().AddImage(OnePixelPng, OfficeLength.Centimeters(2), OfficeLength.Centimeters(2), new OdtImageOptions { FileName = "logo.png" });
        source.AddPageBreak();
        source.AddParagraph("Closing page");

        using PdfDocument pdf = source.ToPdf(null, out OfficeConversionReport report);
        // Running headers and footers are tagged as pagination artifacts.
        PdfDocument reopened = PdfDocument.Load(new System.IO.MemoryStream(pdf.ToBytes()),
            new PdfLoadOptions { IncludeArtifactText = true });

        Assert.Equal(2, reopened.Pages.Count);
        Assert.Equal("Quarterly header Quarterly review Region Revenue North 1200 Confidential footer",
            NormalizedText(reopened.Pages[0].ExtractText()));
        Assert.Equal("Quarterly header Closing page Confidential footer", NormalizedText(reopened.Pages[1].ExtractText()));
        Assert.Single(reopened.Images.Extract());
        AssertNoLossBeyondHostFontSubstitution(report);
    }

    [Fact]
    public void OdsPdfPrintsOnlyTheSheetPrintRange() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Revenue");
        for (int row = 0; row < 60; row++) {
            sheet.Cell(row, 0).Text("Row " + (row + 1));
            sheet.Cell(row, 1).Number(row * 10);
            sheet.Cell(row, 5).Text("Outside " + (row + 1));
        }
        sheet.PrintRanges = "Revenue.A1:Revenue.B3";

        using PdfDocument pdf = source.ToPdf(null, out OfficeConversionReport report);
        PdfDocument reopened = PdfDocument.Load(new System.IO.MemoryStream(pdf.ToBytes()));

        Assert.Equal("Row 1 0 Row 2 10 Row 3 20", NormalizedText(Assert.Single(reopened.Pages).ExtractText()));
        AssertNoLossBeyondHostFontSubstitution(report);
    }

    [Fact]
    public void OdpPdfRendersOneSlideSizedPagePerSlideWithTablesAndImages() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide first = source.AddSlide("Overview");
        first.AddTextBox(OdfTestGeometry.Cm(1, 1, 12, 2), "Quarterly overview");
        OdpTable table = first.AddTable(OdfTestGeometry.Cm(1, 4, 10, 3), 2, 2);
        table.Cell(0, 0).Text = "Region";
        table.Cell(0, 1).Text = "Revenue";
        table.Cell(1, 0).Text = "North";
        table.Cell(1, 1).Text = "1200";
        first.AddImage(OnePixelPng, OdfTestGeometry.Cm(14, 1, 3, 3), new OdfImageOptions { FileName = "logo.png" });
        source.AddSlide("Details").AddTextBox(OdfTestGeometry.Cm(1, 1, 12, 2), "Second slide details");

        using PdfDocument pdf = source.ToPdf(null, out OfficeConversionReport report);
        PdfDocument reopened = PdfDocument.Load(new System.IO.MemoryStream(pdf.ToBytes()));

        Assert.Equal(2, reopened.Pages.Count);
        Assert.Equal(source.PageWidth.ToPoints(), reopened.Pages[1].GetPageSize().Width.ToPoints(), 0);
        Assert.Equal(source.PageHeight.ToPoints(), reopened.Pages[1].GetPageSize().Height.ToPoints(), 0);
        Assert.Equal("Quarterly overview Region Revenue North 1200", NormalizedText(reopened.Pages[0].ExtractText()));
        Assert.Equal("Second slide details", NormalizedText(reopened.Pages[1].ExtractText()));
        Assert.Single(reopened.Images.Extract());
        AssertNoLossBeyondHostFontSubstitution(report);
    }

    private static readonly byte[] OnePixelPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC");

    // Hosts without the Office default fonts (Linux CI) substitute them and report it; any other loss fails.
    private static void AssertNoLossBeyondHostFontSubstitution(OfficeConversionReport report) =>
        Assert.Empty(report.Diagnostics
            .Where(diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None &&
                diagnostic.Code != "font-family-substitution")
            .Select(diagnostic => diagnostic.Code + " at " + diagnostic.Location + ": " + diagnostic.Message));

    private static string NormalizedText(string text) =>
        System.Text.RegularExpressions.Regex.Replace(text, @"\s+", " ").Trim();

    [Fact]
    public async Task DirectFacadeSupportsStreamAndAsyncSaveContracts() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Stream contract");
        source.AddTrackedParagraphInsertion("Tracked source", "Reviewer");
        using var stream = new MemoryStream();

        OfficeConversionReport save = await source.SaveAsPdfAsync(stream);

        Assert.True(stream.Length > 0);
        Assert.True(stream.CanWrite);
        Assert.True(save.HasLoss);
        Assert.Contains(save.Diagnostics, diagnostic => diagnostic.Location == "source-tracked-changes");
    }
}
