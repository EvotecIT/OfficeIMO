using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odg.Pdf;
using OfficeIMO.OpenDocument.Testing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class DrawPdfConversionTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PackageAndFlatRoutesPreserveMixedPageSizesOrderAndBlankPages(bool flat) {
        OdgDocument source = CreateDrawing();
        using var input = new MemoryStream();
        if (flat) source.Save(input, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report }); else source.Save(input);
        input.Position = 0;
        OdgDocument loaded = flat ? OdgDocument.Load(input) : OdgDocument.Load(input);
        var conversion = loaded.ConvertToPdfWithEvidence(null, default);
        byte[] bytes = conversion.ToBytes();
        PdfDocument read = PdfDocument.Load(new System.IO.MemoryStream(bytes));
        Assert.Equal(3, read.Pages.Count);
        Assert.Equal(new OfficePageSize(OfficeLength.Points(360D), OfficeLength.Points(220D)), read.Pages[0].GetPageSize());
        Assert.Equal(new OfficePageSize(OfficeLength.Points(220D), OfficeLength.Points(360D)), read.Pages[1].GetPageSize());
        Assert.Equal(new OfficePageSize(OfficeLength.Points(180D), OfficeLength.Points(120D)), read.Pages[2].GetPageSize());
        Assert.Contains("FirstCaption", read.Pages[0].ExtractText());
        Assert.Contains("SecondCaption", read.Pages[1].ExtractText());
        Assert.Equal(string.Empty, read.Pages[2].ExtractText());
        OdfConversionReport report = Assert.IsType<OdfConversionReport>(Assert.Single(conversion.SourceConversionReports));
        Assert.Contains(report.Mappings, m => m.Feature == "page:3:Blank" && m.Status == OdfConversionMappingStatus.Converted);
        Assert.True(input.CanRead);
    }

    [Fact]
    public void LayerIntentUsesPrintByDefaultAndScreenWhenRequested() {
        OdgDocument source = OdgDocument.Create();
        source.Layers.Add("screen", OdgLayerDisplay.Screen);
        source.Layers.Add("print", OdgLayerDisplay.Printer);
        OdgPage page = source.AddPage();
        page.Shapes.AddTextBox(new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(150), OfficeLength.Points(50)), "ScreenOnly").Layer = "screen";
        page.Shapes.AddTextBox(new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(80), OfficeLength.Points(150), OfficeLength.Points(50)), "PrintOnly").Layer = "print";
        string printed = PdfDocument.Load(new System.IO.MemoryStream(source.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText();
        string screened = PdfDocument.Load(new System.IO.MemoryStream(source.ToPdf(new() { ForPrint = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText();
        Assert.Contains("PrintOnly", printed); Assert.DoesNotContain("ScreenOnly", printed);
        Assert.Contains("ScreenOnly", screened); Assert.DoesNotContain("PrintOnly", screened);
    }

    [Fact]
    public void UnsupportedContentHasPageLocationsAndStrictPolicyLeavesOutputUntouched() {
        OdgDocument source = CreateDrawing();
        source.Pages[1].Shapes.AddRectangle(OdfTestGeometry.Cm(1, 4, 2, 2), "UnsupportedGeometry").Element.Name = OdfNamespaces.Draw + "custom-shape";
        var conversion = source.ToPdf(null, out OfficeConversionReport conversionReport);
        Assert.Contains(conversionReport.Diagnostics, d => d.Location!.StartsWith("page:2:Second/") && d.LossKind == OfficeConversionLossKind.Omission);
        Assert.ThrowsAny<OfficeConversionException>(() => conversionReport.ThrowIfLoss());
        using var output = new MemoryStream(new byte[] { 1, 2, 3 }, writable: true);
        Assert.ThrowsAny<OfficeConversionException>(() => source.SaveAsPdf(output, new() { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Equal(new byte[] { 1, 2, 3 }, output.ToArray());
    }

    [Fact]
    public void EmptyPageLimitInvalidSettingsAndCancellationFailBeforeSaving() {
        Assert.Throws<InvalidOperationException>(() => OdgDocument.Create().ToPdf(null, out _));
        OdgDocument source = CreateDrawing();
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => source.ToPdf(new() { PdfOptions = new PdfCreateOptions { MaxGeneratedPages = 2 } }, out _));
        Assert.Throws<ArgumentOutOfRangeException>(() => source.ToPdf(new() { LossPolicy = (OfficeLossPolicy)42 }, out _));
        using var canceled = new CancellationTokenSource(); canceled.Cancel();
        Assert.Throws<OperationCanceledException>(() => source.ToPdf(null, out _, canceled.Token));
        Assert.Throws<OperationCanceledException>(() => source.Pages[0].ProjectDrawing(OfficeLossPolicy.Report, true, cancellationToken: canceled.Token));
    }

    [Fact]
    public async Task SaveLifecyclePreservesSourceAndRefreshesPdfStageWarnings() {
        OdgDocument source = CreateDrawing();
        string xml = source.GetXml("content.xml").ToString(SaveOptions.DisableFormatting);
        var settings = new OdgPdfExportOptions { PdfOptions = new PdfCreateOptions { PageSetup = { Size = OfficePageSizes.Letter } } };
        var conversion = source.ConvertToPdfWithEvidence(settings, default);
        // A caller may add PDF-native content before saving; its save-time diagnostics must stay linked.
        var vertical = new OfficeDrawing(100, 100).AddVerticalText("Vertical", 0, 0, 100, 100);
        conversion.Value.Compose(builder => builder.Page(page => page.Canvas(canvas => canvas.Drawing(vertical, global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100)))));
        using var output = new MemoryStream();
        var saved = await conversion.SaveAsync(output);
        saved.RequireSuccess();
        Assert.Equal(2, saved.ConversionReports.Count);
        Assert.True(saved.HasLoss);
        Assert.Contains(conversion.Diagnostics, d => d.Format?.StartsWith("OfficeIMO.OpenDocument:") == true);
        Assert.Contains(conversion.Warnings, w => w.Code == "vertical-text-stacked-fallback");
        Assert.Equal(xml, source.GetXml("content.xml").ToString(SaveOptions.DisableFormatting));
        Assert.Equal(OfficePageSizes.Letter, settings.PdfOptions.PageSetup.Size);
        Assert.True(output.CanWrite);
    }

    [Fact]
    public void ImageCaptionsProjectWhileDocumentMetadataRemainsAnExplicitOmission() {
        OdgDocument source = CreateDrawing();
        source.Properties.Title = "Drawing title";
        byte[] png = OfficeDrawingRasterRenderer.ToPng(new OfficeDrawing(2, 2).AddShape(OfficeShape.Rectangle(2, 2), 0, 0));
        var image = source.Pages[0].Shapes.AddImage(png, OdfTestGeometry.Cm(2, 3, 6, 2), new OdfImageOptions { FileName = "caption.png", Name = "ImageCaption" });
        var paragraph = image.AddParagraph("ImageCaptionMarker");
        paragraph.FontFamily = "Arial"; paragraph.FontSize = OfficeLength.Points(10);
        var projected = source.ProjectDrawings(forPrint: true);
        Assert.Contains(projected.Report.Mappings, m => m.Feature == "document-metadata" && m.Status == OdfConversionMappingStatus.Skipped);
        Assert.Contains(projected.Report.Mappings, m => m.Feature == "page:1:First/shape:ImageCaption:text" && m.Status == OdfConversionMappingStatus.Approximated);
        var conversion = source.ToPdf(null, out OfficeConversionReport conversionReport);
        Assert.Contains("ImageCaptionMarker", PdfDocument.Load(new System.IO.MemoryStream(conversion.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText());
        Assert.DoesNotContain(conversionReport.Diagnostics, d => d.Location == "page:1:First/shape:ImageCaption:image-text");
        Assert.Contains(conversionReport.Diagnostics, d => d.Location == "document-metadata" && d.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void PackageWithoutOptionalMetadataConvertsWithoutFalseLosses() {
        OdgDocument source = CreateDrawing();
        using var input = new MemoryStream();
        source.Save(input);
        byte[] package = OdfTestPackageRewriter.Remove(input.ToArray(), "meta.xml");
        package = OdfTestPackageRewriter.Rewrite(package, (name, bytes) => {
            if (name != "META-INF/manifest.xml") return bytes;
            using var manifestInput = new MemoryStream(bytes);
            var manifest = XDocument.Load(manifestInput);
            manifest.Root!.Elements().Where(e => (string?)e.Attribute(OdfNamespaces.Manifest + "full-path") == "meta.xml").Remove();
            using var manifestOutput = new MemoryStream();
            manifest.Save(manifestOutput);
            return manifestOutput.ToArray();
        });
        using var withoutMetadata = new MemoryStream(package);
        OdgDocument loaded = OdgDocument.Load(withoutMetadata);
        Assert.True(loaded.Validate().IsValid);
        string before = loaded.GetXml("content.xml").ToString(SaveOptions.DisableFormatting);
        var conversion = loaded.ToPdf(null, out OfficeConversionReport conversionReport);
        Assert.Equal(3, PdfDocument.Load(new System.IO.MemoryStream(conversion.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).Pages.Count);
        Assert.Equal(before, loaded.GetXml("content.xml").ToString(SaveOptions.DisableFormatting));
        Assert.DoesNotContain(conversionReport.Diagnostics, d => d.Location == "document-metadata");
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task StrictSaveFailuresRetainPageQualifiedLosses(bool useAsync, bool path) {
        OdgDocument source = CreateDrawing();
        source.Pages[1].Shapes.AddRectangle(OdfTestGeometry.Cm(1, 4, 2, 2), "Rejected")
            .Element.Name = OdfNamespaces.Draw + "custom-shape";
        var options = new OdgPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail };
        byte[] original = { 1, 2, 3 };
        string outputPath = Path.Combine(Path.GetTempPath(), "officeimo-draw-strict-" + Guid.NewGuid().ToString("N") + ".pdf");
        using var output = new MemoryStream(original.ToArray(), writable: true);
        try {
            if (path) File.WriteAllBytes(outputPath, original);
            OfficeConversionException failure = path
                ? useAsync ? await Assert.ThrowsAnyAsync<OfficeConversionException>(() => source.SaveAsPdfAsync(outputPath, options)) : Assert.ThrowsAny<OfficeConversionException>(() => source.SaveAsPdf(outputPath, options))
                : useAsync ? await Assert.ThrowsAnyAsync<OfficeConversionException>(() => source.SaveAsPdfAsync(output, options)) : Assert.ThrowsAny<OfficeConversionException>(() => source.SaveAsPdf(output, options));
            Assert.True(failure.Report.HasLoss);
            Assert.Contains(failure.Report.Diagnostics, d => d.Location!.StartsWith("page:2:Second/") && d.LossKind == OfficeConversionLossKind.Omission);
            Assert.Equal(original, path ? File.ReadAllBytes(outputPath) : output.ToArray());
            Assert.True(output.CanWrite);
        } finally { if (File.Exists(outputPath)) File.Delete(outputPath); }
    }

    private static OdgDocument CreateDrawing() {
        var source = OdgDocument.Create();
        source.AddPage("First", OfficeLength.Points(360), OfficeLength.Points(220))
            .Shapes.AddTextBox(new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(200), OfficeLength.Points(60)), "FirstCaption");
        source.AddPage("Second", OfficeLength.Points(220), OfficeLength.Points(360))
            .Shapes.AddTextBox(new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(180), OfficeLength.Points(60)), "SecondCaption");
        source.AddPage("Blank", OfficeLength.Points(180), OfficeLength.Points(120));
        return source;
    }
}
