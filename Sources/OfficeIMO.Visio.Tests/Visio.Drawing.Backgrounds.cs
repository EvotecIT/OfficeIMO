using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class VisioBackgroundCompositionTests {
    [Fact]
    public void ChainedBackgroundsPaintBehindForegroundWithoutResizingOrChangingSource() {
        VisioDocument source = CreateChain();
        foreach (VisioDocument document in Reopened(source)) {
            byte[] before = document.ToVdx().Value;
            VisioPage foreground = document.Pages[2];
            OfficeRasterImage native = Decode(foreground.ToImage(new VisioImageExportOptions {
                Scale = 0.75D, Supersampling = 1,
                Content = VisioImageContent.All & ~(VisioImageContent.ShapeText | VisioImageContent.StencilArtwork)
            }).Bytes);
            OfficeDrawing scene = foreground.ToDrawingResult().Value;
            OfficeRasterImage drawing = Decode(OfficeDrawingRasterRenderer.ToPng(scene, background: OfficeColor.White));
            Assert.Equal((288, 216), (native.Width, native.Height));
            foreach (OfficeRasterImage image in new[] { native, drawing }) {
                Assert.Equal(OfficeColor.Red, image.GetPixel(7, 209));
                Assert.Equal(OfficeColor.Blue, image.GetPixel(72, 144));
                Assert.Equal(OfficeColor.Green, image.GetPixel(108, 108));
                // A background's off-page artwork can still fall inside the foreground surface.
                Assert.Equal(OfficeColor.Red, image.GetPixel(252, 180));
            }
            string svg = foreground.ToSvgText(new VisioImageExportOptions { Content = VisioImageContent.All & ~VisioImageContent.ShapeText });
            Assert.Contains("data-officeimo-visio-background=\"Base\"", svg);
            Assert.Contains("data-officeimo-visio-background=\"Overlay\"", svg);
            Assert.True(svg.IndexOf("Base", StringComparison.Ordinal) < svg.IndexOf("Overlay", StringComparison.Ordinal));
            Assert.Equal(3, document.ToDrawingsResult().Value.Count);
            var pdf = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf(new VisioPdfExportOptions { Mode = VisioPdfProjectionMode.DiagramPages }).ToBytes()));
            Assert.Equal(3, pdf.Pages.Count);
            Assert.Equal(new OfficePageSize(OfficeLength.Points(288D), OfficeLength.Points(216D)), pdf.Pages[2].GetPageSize());
            Assert.Contains("Base label", pdf.Pages[2].ExtractText());
            Assert.Contains("Overlay label", pdf.Pages[2].ExtractText());
            Assert.Equal(before, document.ToVdx().Value);
        }
    }

    [Theory]
    [InlineData(VisioLayerRenderMode.Visible, "Screen background", "Print background")]
    [InlineData(VisioLayerRenderMode.Printable, "Print background", "Screen background")]
    public void BackgroundLayersAreResolvedOnTheirOwnPage(VisioLayerRenderMode mode, string included, string excluded) {
        VisioDocument document = VisioDocument.Create(); document.UseMastersByDefault = false;
        VisioPage background = document.AddBackgroundPage("Background", OfficeLength.Inches(4), OfficeLength.Inches(3));
        background.AddLayer("Screen").Print = false;
        background.AddLayer("Print").Visible = false;
        background.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, background.DefaultUnit)), "Screen background").LayerNames.Add("Screen");
        background.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, background.DefaultUnit)), "Print background").LayerNames.Add("Print");
        VisioPage foreground = document.AddPage("Foreground", OfficeLength.Inches(4), OfficeLength.Inches(3)).BackgroundPage(background);
        foreground.AddLayer("Screen").Visible = false;
        foreground.AddLayer("Print").Print = false;
        string svg = foreground.ToSvgText(new VisioImageExportOptions { LayerMode = mode });
        Assert.Contains(included, svg); Assert.DoesNotContain(excluded, svg);
        OfficeConversionReport resultReport = null!;
        var result = document.ToPdf(new VisioPdfExportOptions {
            Mode = VisioPdfProjectionMode.DiagramPages, DrawingOptions = new VisioDrawingOptions { LayerMode = mode },
            OnReport = r => resultReport = r
        });
        string text = PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).Pages[1].ExtractText();
        Assert.Contains(included, text); Assert.DoesNotContain(excluded, text);
    }

    [Fact]
    public void RepeatedBackgroundInstancesConsumeOperationBudgetsAndSinglePageChainLimit() {
        VisioDocument document = CreateChain();
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.Pages[2].ToDrawing(new VisioDrawingOptions { MaxPages = 2 }));
        // Base: 3 shapes; Overlay: Base + 2; Foreground: Base + Overlay + 1 = 14 instances.
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToDrawingsResult(new VisioDrawingOptions { MaxShapes = 13 }));
        Assert.Equal(3, document.ToDrawingsResult(new VisioDrawingOptions { MaxShapes = 14 }).Value.Count);
        Assert.Throws<OperationCanceledException>(() => document.Pages[2].ToDrawing(cancellationToken: new CancellationToken(true)));
    }

    [Fact]
    public void SetterRejectsIndirectCyclesBeforeMutatingEitherPage() {
        VisioDocument document = CreateChain();
        VisioPage first = document.Pages[0], last = document.Pages[2];
        Assert.Throws<InvalidOperationException>(() => first.BackgroundPage(last));
        Assert.Null(first.BackgroundPage); Assert.False(last.IsBackground);
    }

    [Fact]
    public void ExistingVisioProducedBackgroundsReachForegroundSvgAndSearchablePdf() {
        string fixture = Path.Combine(RepositoryTestPaths.Find(), "Assets", "VisioTemplates", "DrawingWithLotsOfShapresAndArrows.vsdx");
        VisioDocument document = VisioDocument.Load(fixture);
        byte[] before = document.ToVdx().Value;
        var pdf = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf(new VisioPdfExportOptions { Mode = VisioPdfProjectionMode.DiagramPages }).ToBytes()));
        for (int index = 0; index < document.Pages.Count; index++) {
            VisioPage page = document.Pages[index];
            if (page.BackgroundPage == null) continue;
            VisioPage background = page.BackgroundPage!;
            XDocument svg = XDocument.Parse(page.ToSvgText(new VisioImageExportOptions { Content = VisioImageContent.All & ~VisioImageContent.ShapeText }));
            XElement group = Assert.Single(svg.Descendants(), element => (string?)element.Attribute("data-officeimo-visio-background") == background.Name);
            Assert.Contains(group.Descendants(), element => element.Attribute("data-visio-shape-id") != null);
            foreach (VisioShape shape in background.Shapes.Where(shape => !string.IsNullOrWhiteSpace(shape.Text))) {
                string firstWord = shape.Text!.Split(new[] { ' ', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)[0];
                Assert.Contains(firstWord, pdf.Pages[index].ExtractText());
            }
        }
        Assert.Equal(before, document.ToVdx().Value);
    }

    [Theory]
    [InlineData("2", "VISIO_BACKGROUND_CYCLE")]
    [InlineData("0", "VISIO_BACKGROUND_CYCLE")]
    [InlineData("99999", "VISIO_BACKGROUND_MISSING")]
    public void MalformedLoadedReferencesStayPreservedAndExposeLossAcrossProjectionOwners(string reference, string code) {
        XDocument xml = XDocument.Load(new MemoryStream(CreateChain().ToVdx().Value));
        XElement first = xml.Descendants().First(element => element.Name.LocalName == "Page");
        first.SetAttributeValue("BackPage", reference);
        VisioDocument document = VisioLegacyRoutes.LoadXml(new MemoryStream(Encoding.UTF8.GetBytes(xml.ToString()))).Value;
        byte[] before = document.ToVdx().Value;
        var result = document.Pages[2].ToDrawingResult();
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == code && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Throws<OfficeConversionException>(() => document.Pages[2].ToDrawing(new VisioDrawingOptions { LossPolicy = OfficeLossPolicy.Fail }));
        foreach (OfficeImageExportFormat format in new[] { OfficeImageExportFormat.Svg, OfficeImageExportFormat.Png }) {
            var exported = document.Pages[2].ToImage(new VisioImageExportOptions { Format = format, Scale = 0.25D, Supersampling = 1, Content = VisioImageContent.All & ~VisioImageContent.ShapeText });
            Assert.Contains(exported.Diagnostics, diagnostic => diagnostic.Code == code && diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Throws<OfficeConversionException>(() => document.Pages[2].ToImage(new VisioImageExportOptions { Format = format, Scale = 0.25D, Supersampling = 1, LossPolicy = OfficeLossPolicy.Fail,
                Content = VisioImageContent.All & ~VisioImageContent.ShapeText
            }));
        }
        Assert.Equal(before, document.ToVdx().Value);
    }

    private static VisioDocument CreateChain() {
        VisioDocument document = VisioDocument.Create(); document.UseMastersByDefault = false;
        VisioPage background = document.AddBackgroundPage("Base", OfficeLength.Inches(4), OfficeLength.Inches(4));
        background.PageScale = new VisioScaleSetting(.5, VisioMeasurementUnit.Inches);
        background.DrawingScale = new VisioScaleSetting(1, VisioMeasurementUnit.Inches);
        AddColor(background, 2, 2, 4, 4, OfficeColor.Red);
        AddColor(background, 7, 1, .5, .5, OfficeColor.Red);
        background.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.5, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(.8, background.DefaultUnit)), "Base label");
        VisioPage overlay = document.AddBackgroundPage("Overlay", OfficeLength.Inches(3), OfficeLength.Inches(2)).BackgroundPage(background);
        AddColor(overlay, 1, 1, 1.5, 1.5, OfficeColor.Blue);
        overlay.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, overlay.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.75, overlay.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.7, overlay.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(.4, overlay.DefaultUnit)), "Overlay label");
        VisioPage foreground = document.AddPage("Foreground", OfficeLength.Inches(4), OfficeLength.Inches(3)).BackgroundPage(overlay);
        AddColor(foreground, 1.5, 1.5, .5, .5, OfficeColor.Green);
        return document;
    }

    private static void AddColor(VisioPage page, double x, double y, double width, double height, OfficeColor color) {
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(x, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(y, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(width, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(height, page.DefaultUnit)), string.Empty);
        shape.FillColor = color; shape.LinePattern = 0;
    }

    private static IEnumerable<VisioDocument> Reopened(VisioDocument document) {
        yield return document;
        yield return VisioLegacyRoutes.LoadXml(new MemoryStream(document.ToVdx().Value)).Value;
        yield return VisioDocument.Load(new MemoryStream(document.ToBytes()));
    }

    private static OfficeRasterImage Decode(byte[] bytes) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(bytes, out OfficeRasterImage? image)); return image!;
    }
}
