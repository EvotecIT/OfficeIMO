using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class VisioImageExportTextShapingTests {
    [Fact]
    public void VisioRasterExport_ReachesTheSharedTextShapingProvider() {
        using var package = new MemoryStream();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Shaping").Size(OfficeLength.Inches(2D), OfficeLength.Inches(1D));
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1D, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5D, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2D, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5D, page.DefaultUnit)), "A");
        shape.TextStyle = new VisioTextStyle {
            FontFamily = ManagedTextShapingTestAssets.FamilyName
        };
        var provider = new ManagedTextShapingTestAssets.RecordingProvider();
        var options = new VisioImageExportOptions {
            Scale = 0.5D,
            Supersampling = 1,
            TextShapingProvider = provider,
            TextShapingLanguage = "ar-SA"
        };
        options.Fonts.Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont('A'));

        OfficeImageExportResult result = page.ToImage(options.WithFormat(OfficeImageExportFormat.Png));

        Assert.Equal(OfficeImageExportFormat.Png, result.Format);
        Assert.Contains(provider.Requests, request =>
            request.Text == "A" &&
            request.Language == "ar-SA");
    }

    [Fact]
    public void RetainedVisioPngExport_ReachesTheSharedTextShapingProvider() {
        using var package = new MemoryStream();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Retained shaping").Size(OfficeLength.Inches(2D), OfficeLength.Inches(1D));
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1D, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5D, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2D, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5D, page.DefaultUnit)), "A");
        shape.TextStyle = new VisioTextStyle {
            FontFamily = ManagedTextShapingTestAssets.FamilyName
        };
        var provider = new ManagedTextShapingTestAssets.RecordingProvider();
        var options = new VisioImageExportOptions {
            Scale = 0.5D,
            Supersampling = 1,
            TextShapingProvider = provider,
            TextShapingLanguage = "ar-SA"
        };
        options.Fonts.Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont('A'));

        byte[] png = page.ToImage(options).Bytes;

        Assert.NotEmpty(png);
        Assert.Contains(provider.Requests, request =>
            request.Text == "A" &&
            request.Language == "ar-SA");
    }
}
