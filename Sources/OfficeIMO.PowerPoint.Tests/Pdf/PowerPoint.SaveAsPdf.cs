using System.Linq;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using OfficeIMO.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PowerPointSaveAsPdfTests {
    [Fact]
    public void SaveAsPdf_RendersSmartArtThroughSharedDiagramPrimitives() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(640),OfficeIMO.OfficeLength.Points(360));
        presentation.AddSlide().AddSmartArt(OfficeDiagramKind.Process, new[] { "Discover", "Design", "Build", "Validate" }, new OfficeRect(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(560), OfficeIMO.OfficeLength.Points(280)));
        var options = new PowerPointPdfExportOptions();

        byte[] pdf = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        string text = PdfCore.PdfReadDocument.Open(pdf).Pages[0].ExtractText();

        Assert.Contains("Discover", text, StringComparison.Ordinal);
        Assert.Contains("Design", text, StringComparison.Ordinal);
        Assert.Contains("Build", text, StringComparison.Ordinal);
        Assert.Contains("Validate", text, StringComparison.Ordinal);
        Assert.DoesNotContain(options.Warnings,
            warning => warning.Code == "unsupported-smartart");
    }

    [Fact]
    public void SaveAsPdf_PreservesHorizontalAndVerticalSmartArtFlips() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(640),OfficeIMO.OfficeLength.Points(360));
        string[] nodes = { "MMMMMMMMMMMM", "I", "Validate" };
        PowerPointSmartArt normalSmartArt = presentation.AddSlide().AddSmartArt(OfficeDiagramKind.Process, nodes, new OfficeRect(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(560), OfficeIMO.OfficeLength.Points(280)));
        PowerPointSmartArt flipped = presentation.AddSlide().AddSmartArt(OfficeDiagramKind.Process, nodes, new OfficeRect(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(560), OfficeIMO.OfficeLength.Points(280)));
        normalSmartArt.Rotation = 23D;
        flipped.Rotation = 23D;
        flipped.HorizontalFlip = true;
        flipped.VerticalFlip = true;
        var options = new PowerPointPdfExportOptions();

        byte[] pdf = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        IReadOnlyList<PdfCore.PdfPageRenderResult> rendered =
            PdfCore.PdfDocument.Load(pdf).Render.Pages(options:
                new PdfCore.PdfImageExportOptions { Scale = 72D / 96D, Format = global::OfficeIMO.OfficeImageExportFormat.Png, MaxOutputs = 2 });

        Assert.Equal(2, rendered.Count);
        Assert.True(OfficePngReader.TryDecode(rendered[0].Bytes!,
            out OfficeRasterImage? normal));
        Assert.True(OfficePngReader.TryDecode(rendered[1].Bytes!,
            out OfficeRasterImage? transformed));
        Assert.NotNull(normal);
        Assert.NotNull(transformed);
        int considered = 0;
        int matched = 0;
        for (int y = 40; y < 320; y++) {
            for (int x = 40; x < 600; x++) {
                OfficeColor expected = normal!.GetPixel(639 - x, 359 - y);
                OfficeColor actual = transformed!.GetPixel(x, y);
                if (expected.R > 248 && expected.G > 248 && expected.B > 248
                    && actual.R > 248 && actual.G > 248 && actual.B > 248) {
                    continue;
                }
                considered++;
                if (Math.Abs(expected.R - actual.R) <= 32
                    && Math.Abs(expected.G - actual.G) <= 32
                    && Math.Abs(expected.B - actual.B) <= 32) {
                    matched++;
                }
            }
        }
        Assert.True(considered > 1000, $"Compared pixels: {considered}");
        Assert.True(matched >= considered * 0.9,
            $"Matched {matched} of {considered} transformed pixels.");
        Assert.DoesNotContain(options.Warnings,
            warning => warning.Code == "unsupported-smartart");
    }

    [Theory]
    [InlineData(PowerPointPdfPageLayout.NotesPages)]
    [InlineData(PowerPointPdfPageLayout.Handouts)]
    public void SaveAsPdf_ThumbnailLayoutsHonorSmartArtIndependently(
        PowerPointPdfPageLayout layout) {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(640),OfficeIMO.OfficeLength.Points(360));
        presentation.AddSlide().AddSmartArt(OfficeDiagramKind.Process, new[] { "SMARTART-FILTER", "Deliver" }, new OfficeRect(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(560), OfficeIMO.OfficeLength.Points(280)));

        byte[] included = presentation.ToPdf(new PowerPointPdfExportOptions {
            PageLayout = layout,
            Content = PowerPointPdfContent.Default & ~(PowerPointPdfContent.AutoShapes | PowerPointPdfContent.SpeakerNotes)
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        byte[] excluded = presentation.ToPdf(new PowerPointPdfExportOptions {
            PageLayout = layout,
            Content = PowerPointPdfContent.Default & ~(PowerPointPdfContent.SmartArt | PowerPointPdfContent.SpeakerNotes)
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Contains("SMARTART-FILTER",
            PdfCore.PdfReadDocument.Open(included).Pages[0].ExtractText(),
            StringComparison.Ordinal);
        Assert.DoesNotContain("SMARTART-FILTER",
            PdfCore.PdfReadDocument.Open(excluded).Pages[0].ExtractText(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_RendersCustomGeometryThroughSharedDrawingProjection() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(180));
        OfficeShape geometry = OfficeShape.Polygon(
            new OfficePoint(50, 0), new OfficePoint(100, 38),
            new OfficePoint(82, 100), new OfficePoint(18, 100),
            new OfficePoint(0, 38));
        geometry.FillColor = OfficeColor.FromRgb(168, 85, 247);
        geometry.StrokeColor = OfficeColor.FromRgb(88, 28, 135);
        presentation.AddSlide().AddCustomGeometry(geometry,
            OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(200), OfficeIMO.OfficeLength.Points(120), "PDF polygon");
        var options = new PowerPointPdfExportOptions();

        byte[] pdf = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        IReadOnlyList<PdfCore.PdfPageRenderResult> rendered =
            PdfCore.PdfDocument.Load(pdf).Render.Pages(options:
                new PdfCore.PdfImageExportOptions { Scale = 72D / 96D, Format = global::OfficeIMO.OfficeImageExportFormat.Png, MaxOutputs = 1 });

        PdfCore.PdfPageRenderResult page = Assert.Single(rendered);
        Assert.True(page.Succeeded);
        Assert.True(OfficePngReader.TryDecode(page.Bytes!,
            out OfficeRasterImage? raster));
        Assert.NotNull(raster);
        int painted = 0;
        for (int y = 30; y < 150; y++) {
            for (int x = 60; x < 260; x++) {
                OfficeColor pixel = raster!.GetPixel(x, y);
                if (pixel.A > 0 && pixel.R < 245) painted++;
            }
        }
        Assert.True(painted > 200, $"Painted pixels: {painted}");
        Assert.DoesNotContain(options.Warnings,
            warning => warning.Code == "unsupported-custom-geometry");
    }

    [Fact]
    public void SaveAsPdf_PowerPointShapingOnlyProfileAllowsPresentationFontDiscoveryUntilCallerConfiguresFonts() {
        var options = new PowerPointPdfExportOptions()
            .RenderingProfile(new OfficeRenderingProfile("shaping-only"));

        Assert.False(options.HasExplicitPdfFontConfiguration);

        options.PdfOptions!.RegisterFontFamilySubstitution(
            "Aptos",
            "Portable Aptos");

        Assert.True(options.HasExplicitPdfFontConfiguration);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_MapsSlideSizeTextShapeAndPictureToCanvasPdf() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(180));
        PowerPointSlide slide = presentation.AddSlide();

        PowerPointAutoShape panel = slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(48));
        panel.FillColor = OfficeColor.Parse("EAF4FF");
        panel.StrokeColor = OfficeColor.Parse("1E5A96");
        panel.StrokeWidth = global::OfficeIMO.OfficeLength.Points(1.5D);

        PowerPointTextBox textBox = slide.AddTextBox("Premium Slide",global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(36),global::OfficeIMO.OfficeLength.Points(150),global::OfficeIMO.OfficeLength.Points(36));
        textBox.FillColor = OfficeColor.Parse("FFFFFF");
        textBox.StrokeColor = OfficeColor.Parse("94A3B8");
        textBox.FontFamily = "Georgia";
        textBox.FontSize = global::OfficeIMO.OfficeLength.Points(14);
        textBox.Color = OfficeColor.Parse("123456");
        textBox.Rotation = 0D;

        slide.AddImage(new MemoryStream(CreateMinimalRgbPng()), global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(210)), global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(42)), global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(50)), global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(30)));

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);

        Assert.Equal(1, info.PageCount);
        PdfCore.PdfPageInfo page = Assert.Single(info.Pages);
        Assert.Equal(320D, page.Width);
        Assert.Equal(180D, page.Height);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Premium Slide", text, StringComparison.Ordinal);

        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("20 108 120 48 re", raw, StringComparison.Ordinal);
        AssertRawPdfContainsAnyBaseFont(raw, "Times-Roman", "Georgia", "LiberationSerif");
        Assert.Contains("/Im1 Do", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_Reports_Unavailable_Font_Substitution() {
        const string unavailableFamily = "OfficeIMO Missing Font 7F0C9D";
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("Unavailable font marker",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(180),global::OfficeIMO.OfficeLength.Points(40));
        textBox.FontFamily = unavailableFamily;

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
        });

        Assert.Contains(
            result.Warnings,
            warning => warning.Code == "font-family-substitution" &&
                       warning.Message.Contains(unavailableFamily, StringComparison.Ordinal) &&
                       warning.Details["substitutionReason"] == "FontUnavailable");
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_Reports_Explicit_Font_Substitution_When_Host_Fonts_Are_Disabled() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("Portable font marker",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(180),global::OfficeIMO.OfficeLength.Points(40));
        textBox.FontFamily = "Arial";

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        });

        PdfCore.PdfConversionWarning warning = Assert.Single(
            result.Warnings,
            item => item.Code == "font-family-substitution");
        Assert.Equal("Arial", warning.Details["fontFamily"]);
        Assert.Equal("Helvetica", warning.Details["fallbackSlot"]);
        Assert.Equal("ResourcePolicy", warning.Details["substitutionReason"]);
        Assert.DoesNotContain("unavailable", warning.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_Does_Not_Report_Unused_Theme_Font() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox first = slide.AddTextBox("First explicit family",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(180),global::OfficeIMO.OfficeLength.Points(40));
        first.FontFamily = "Helvetica";
        PowerPointTextBox second = slide.AddTextBox("Second explicit family",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(74),global::OfficeIMO.OfficeLength.Points(180),global::OfficeIMO.OfficeLength.Points(40));
        second.FontFamily = "Helvetica";

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        });
        _ = result.ToBytes();

        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "font-family-substitution");
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_Reports_Configured_Substitution_For_Used_Theme_Font() {
        const string sourceFamily = "OfficeIMO Theme Body Source";
        const string targetFamily = "OfficeIMO Portable Theme";
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        presentation.ThemeLatinFonts("OfficeIMO Theme Heading Source", sourceFamily);
        presentation.AddSlide().AddTextBox("Theme font marker",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(180),global::OfficeIMO.OfficeLength.Points(40));

        var configured = new PdfCore.PdfCreateOptions();
        configured
            .RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily(
                targetFamily,
                OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont()))
            .RegisterFontFamilySubstitution(
                sourceFamily,
                targetFamily,
                PdfCore.PdfFontFamilySubstitutionImpact.Compatible);

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
            PdfOptions = (configured).With(configured => { configured.ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic(); })
        });
        byte[] bytes = result.ToBytes();

        PdfCore.PdfConversionWarning diagnostic = Assert.Single(result.Warnings, item =>
            item.Code == "font-family-substitution" &&
            item.Details.TryGetValue("fontFamily", out string? family) &&
            family == sourceFamily);
        Assert.Equal(OfficeDiagnosticSeverity.Information, diagnostic.Severity);
        Assert.Equal(targetFamily, diagnostic.Details["resolvedFontFamily"]);
        Assert.Equal(bool.TrueString, diagnostic.Details["plannedSubstitution"]);
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains(
            pdf.GetPage(1).Letters,
            letter => letter.FontName?.Contains(targetFamily.Replace(" ", string.Empty), StringComparison.OrdinalIgnoreCase) == true ||
                      letter.FontName?.Contains("OfficeIMO", StringComparison.OrdinalIgnoreCase) == true);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesTextRunHyperlinks() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(150),global::OfficeIMO.OfficeLength.Points(38));
        textBox.SetParagraphs(new[] { string.Empty });
        PowerPointTextRun run = textBox.Paragraphs[0].AddText("OfficeIMO");
        run.Hyperlink("https://officeimo.net/");

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence();
        byte[] bytes = result.ToBytes();
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);

        Assert.Equal(new[] { "https://officeimo.net/" }, info.LinkUris);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "snapshot-selective-fallback");
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_MapsTextBoxVerticalAlignmentToSharedCanvasTextBox() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(200));
        PowerPointSlide slide = presentation.AddSlide();

        PowerPointTextBox top = slide.AddTextBox("TopPpt",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(90),global::OfficeIMO.OfficeLength.Points(90));
        top.TextVerticalAlignment = OfficeTextVerticalAlignment.Top;
        top.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        top.FillColor = OfficeColor.Parse("FFFFFF");
        top.FillOpacity = 0D;

        PowerPointTextBox middle = slide.AddTextBox("MiddlePpt",global::OfficeIMO.OfficeLength.Points(130),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(90),global::OfficeIMO.OfficeLength.Points(90));
        middle.TextVerticalAlignment = OfficeTextVerticalAlignment.Center;
        middle.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        middle.FillColor = OfficeColor.Parse("FFFFFF");
        middle.FillOpacity = 0D;

        PowerPointTextBox bottom = slide.AddTextBox("BottomPpt",global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(90),global::OfficeIMO.OfficeLength.Points(90));
        bottom.TextVerticalAlignment = OfficeTextVerticalAlignment.Bottom;
        bottom.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        bottom.FillColor = OfficeColor.Parse("FFFFFF");
        bottom.FillOpacity = 0D;

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double topY = FindWordStartY(page, "TopPpt");
        double middleY = FindWordStartY(page, "MiddlePpt");
        double bottomY = FindWordStartY(page, "BottomPpt");

        Assert.True(topY > middleY + 30D, $"Expected PowerPoint center-anchored text to render lower than top-anchored text. Top: {topY:0.##}, middle: {middleY:0.##}.");
        Assert.True(middleY > bottomY + 30D, $"Expected PowerPoint bottom-anchored text to render lower than center-anchored text. Middle: {middleY:0.##}, bottom: {bottomY:0.##}.");
    }

    [Fact]
    public void ToPdfDocument_PowerPointDocument_WarnsWhenParagraphTextBoxOverflows() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(140));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(28),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(24));
        textBox.FontSize = global::OfficeIMO.OfficeLength.Points(14);
        textBox.FillOpacity = 0D;
        var paragraphs = textBox.SetParagraphs(new[] {
            "First paragraph needs room",
            "Second paragraph should trigger overflow"
        });
        paragraphs[0].Alignment(OfficeAlignment.Left);
        paragraphs[1].Alignment(OfficeAlignment.Right);
        var options = new PowerPointPdfExportOptions();

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);
        result.ToBytes();

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "text-box-overflow");
        Assert.Equal(OfficeConversionLossKind.None, warning.LossKind);
        Assert.Equal("Slide 1", warning.Source);
        Assert.NotNull(warning.LayoutDiagnostic);
        Assert.Equal(PdfCore.PdfLayoutDiagnosticKind.Overflow, warning.LayoutDiagnostic!.Kind);
        Assert.Equal("PowerPointTextBox", warning.LayoutDiagnostic.Source);
        Assert.True(warning.LayoutDiagnostic.HasBounds);
        Assert.Equal("OfficeIMO.PowerPoint.Pdf", warning.Converter);
    }

    [Fact]
    public void ToPdfDocument_PowerPointDocument_PreservesListHangingIndent() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(150));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(28),global::OfficeIMO.OfficeLength.Points(26),global::OfficeIMO.OfficeLength.Points(170),global::OfficeIMO.OfficeLength.Points(76));
        textBox.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        textBox.FillOpacity = 0D;
        textBox.SetBullets(
            new[] { "Indented bullet with explicit margin" },
            configure: paragraph => {
                paragraph.HangingIndent(global::OfficeIMO.OfficeLength.Points(18));
                paragraph.IndentStart(global::OfficeIMO.OfficeLength.Points(48));
            });
        var options = new PowerPointPdfExportOptions();

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);
        result.ToBytes();

        using var parsed = PdfPigDocument.Open(new MemoryStream(result.ToBytes()));
        var lines = parsed.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1)).OrderByDescending(line => line.Key).ToArray();
        Assert.True(lines.Length >= 2);
        double firstX = lines[0].Min(letter => letter.StartBaseLine.X);
        double continuationX = lines[1].Min(letter => letter.StartBaseLine.X);
        Assert.InRange(firstX, 28D + 7.2D + 30D - 0.2D, 28D + 7.2D + 30D + 0.2D);
        Assert.InRange(continuationX - firstX, 17.8D, 18.2D);
    }

    [Fact]
    public void ToPdfDocument_PowerPointDocument_UsesSchemaNamesForAdditionalDrawingMlPresets() {
        using var presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddShape(OfficePresetShapeType.Cloud, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(60)).Fill(OfficeColor.Parse("265891"));
        var result = presentation.ConvertToPdfWithEvidence();
        byte[] bytes = result.ToBytes();
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-auto-shape");
        var drawing = PdfCore.PdfReadDocument.Open(bytes).Pages[0].ToDrawing();
        Assert.Contains(drawing.Shapes, shape => shape.Shape.FillColor == OfficeColor.FromRgb(38, 88, 145));
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersCommonPresetAutoShapes() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddShape(OfficePresetShapeType.Triangle, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(58), OfficeIMO.OfficeLength.Points(44)).Fill(OfficeColor.Parse("1F4E79")).Stroke(OfficeColor.Parse("1F4E79"), global::OfficeIMO.OfficeLength.Points(1D));
        slide.AddShape(OfficePresetShapeType.Parallelogram, OfficeIMO.OfficeLength.Points(96), OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(74), OfficeIMO.OfficeLength.Points(44)).Fill(OfficeColor.Parse("1976D2")).Stroke(OfficeColor.Parse("1976D2"), global::OfficeIMO.OfficeLength.Points(1D));
        slide.AddShape(OfficePresetShapeType.RightArrow, OfficeIMO.OfficeLength.Points(36), OfficeIMO.OfficeLength.Points(94), OfficeIMO.OfficeLength.Points(112), OfficeIMO.OfficeLength.Points(34)).Fill(OfficeColor.Parse("16A34A")).Stroke(OfficeColor.Parse("16A34A"), global::OfficeIMO.OfficeLength.Points(1D));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.122 0.306 0.475 rg", raw, StringComparison.Ordinal);
        Assert.Contains("0.098 0.463 0.824 rg", raw, StringComparison.Ordinal);
        Assert.Contains("0.086 0.639 0.29 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_ClipsPartiallyOffSlideShapes() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointAutoShape shape = presentation.AddSlide().AddRectangle(OfficeIMO.OfficeLength.Points(-12), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(48), OfficeIMO.OfficeLength.Points(30));
        shape.FillColor = OfficeColor.Parse("1E5A96");
        shape.StrokeColor = OfficeColor.Parse("1E5A96");
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0 0 240 160 re W", raw, StringComparison.Ordinal);
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(PdfCore.PdfReadDocument.Open(bytes).Pages[0].ToDrawing(), 1D, OfficeColor.White);
        Assert.Equal(OfficeColor.FromRgb(30, 90, 150), image.GetPixel(2, 25));
        Assert.Equal(OfficeColor.FromRgb(30, 90, 150), image.GetPixel(34, 25));
        Assert.Equal(OfficeColor.White, image.GetPixel(38, 25));
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_DegradesTinyTextBoxMarginsInsteadOfThrowing() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(100));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("Tiny",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(6),global::OfficeIMO.OfficeLength.Points(6));
        textBox.FillOpacity = 0D;
        var options = new PowerPointPdfExportOptions();

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);
        byte[] bytes = result.ToBytes();

        Assert.Contains(result.Warnings, warning => warning.Code == "text-box-padding");
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Equal(1, pdf.NumberOfPages);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersSolidSlideBackground() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        presentation.AddSlide().BackgroundColor = OfficeColor.Parse("112233");
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.067 0.133 0.2 rg", raw, StringComparison.Ordinal);
        Assert.Contains("0 0 240 160 re", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersGradientSlideBackground() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        presentation.AddSlide().BackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566"), 45D);
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("/SH1 sh", raw, StringComparison.Ordinal);
        Assert.Contains("/Shading", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_ResolvesThemeGradientBackgroundStops() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        presentation.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("123456"));
        presentation.ThemeColor(OfficeColorRole.Accent2, OfficeColor.Parse("654321"));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPackageFixture.SetBackground(slide.PartRef, new Background(
            new BackgroundProperties(
                new GradientFill(
                    new GradientStopList(
                        new GradientStop(new SchemeColor { Val = SchemeColorValues.Accent1 }) { Position = 0 },
                        new GradientStop(
                            new SchemeColor(
                                new LuminanceModulation { Val = 50000 }) { Val = SchemeColorValues.Accent2 }) { Position = 100000 }),
                    new LinearGradientFill { Angle = 5400000 }))));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("/SH1 sh", raw, StringComparison.Ordinal);
        Assert.Contains("/Shading", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersImageSlideBackground() {
        string imagePath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".png");
        try {
            File.WriteAllBytes(imagePath, PdfPngTestImages.CreateRgbPng(2, 1));
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
            presentation.AddSlide().BackgroundImage(imagePath);
            var options = new PowerPointPdfExportOptions();

            byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

            Assert.Empty(options.Warnings);
            string raw = PdfOperatorSearchText.From(bytes);
            Assert.Contains("/Im1 Do", raw, StringComparison.Ordinal);
            Assert.Contains("240 0 0 160 0 0 cm", raw, StringComparison.Ordinal);
        } finally {
            if (File.Exists(imagePath)) {
                File.Delete(imagePath);
            }
        }
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_StretchesCroppedImageSlideBackground() {
        string imagePath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".png");
        try {
            File.WriteAllBytes(imagePath, PdfPngTestImages.CreateRgbPng(2, 1));
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundImage(imagePath);
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode fill = slide.PartRef.Root.Child(p, "cSld").Child(p, "bg").Child(p, "bgPr").Child(a, "blipFill");
            fill.Child(a, "srcRect").Remove();
            fill.Child(a, "blip").InsertAfterSelf(PowerPointPackageFixture.ReadNode(new A.SourceRectangle { Left = 50000 }));
            slide.PartRef.MarkEdited();

            byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

            string raw = PdfOperatorSearchText.From(bytes);
            Assert.Contains("480 0 0 160 -240 0 cm", raw, StringComparison.Ordinal);
            Assert.Contains("0.5 0 0.5 1 re", raw, StringComparison.Ordinal);
        } finally {
            if (File.Exists(imagePath)) {
                File.Delete(imagePath);
            }
        }
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_ResolvesInheritedLayoutBackground() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
        PowerPointPackageFixture.SetBackground(layoutPart, new Background(
            new BackgroundProperties(new SolidFill(new RgbColorModelHex { Val = "112233" }))));

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.067 0.133 0.2 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_ResolvesThemeBackgroundStyleReference() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        presentation.ThemeColor(OfficeColorRole.Background, OfficeColor.Parse("123456"));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPackageFixture.SetBackground(slide.PartRef, new Background(
            new BackgroundStyleReference(
                new SchemeColor { Val = SchemeColorValues.Background1 }) { Index = 1001U }));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.071 0.204 0.337 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_ResolvesDirectSchemeColorBackground() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        presentation.ThemeColor(OfficeColorRole.Background2, OfficeColor.Parse("654321"));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPackageFixture.SetBackground(slide.PartRef, new Background(
            new BackgroundProperties(
                new SolidFill(new SchemeColor { Val = SchemeColorValues.Background2 }))));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.396 0.263 0.129 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_AppliesDirectSchemeColorBackgroundTransforms() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        presentation.ThemeColor(OfficeColorRole.Background2, OfficeColor.Parse("654321"));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPackageFixture.SetBackground(slide.PartRef, new Background(
            new BackgroundProperties(
                new SolidFill(
                    new SchemeColor(
                        new LuminanceModulation { Val = 50000 }) { Val = SchemeColorValues.Background2 }))));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.196 0.133 0.067 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_AppliesDirectRgbBackgroundTransforms() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPackageFixture.SetBackground(slide.PartRef, new Background(
            new BackgroundProperties(
                new SolidFill(
                    new RgbColorModelHex(
                        new LuminanceModulation { Val = 50000 }) { Val = "654321" }))));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.196 0.133 0.067 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_SkipsHiddenSlidesByDefault() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide visibleSlide = presentation.AddSlide();
        PowerPointAutoShape visible = visibleSlide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(20));
        visible.FillColor = OfficeColor.Parse("00AA00");
        PowerPointSlide hidden = presentation.AddSlide();
        hidden.Hidden = true;
        PowerPointAutoShape hiddenShape = hidden.AddRectangle(OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(20));
        hiddenShape.FillColor = OfficeColor.Parse("FF0000");

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Equal(1, pdf.NumberOfPages);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("20 116 50 20 re", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("120 116 50 20 re", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersInheritedLayoutShapes() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
        PowerPointPackageFixture.AppendShape(layoutPart, new DocumentFormat.OpenXml.Presentation.Shape(
            new DocumentFormat.OpenXml.Presentation.NonVisualShapeProperties(
                new DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties { Id = 700U, Name = "Layout Rule" },
                new DocumentFormat.OpenXml.Presentation.NonVisualShapeDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new DocumentFormat.OpenXml.Presentation.ShapeProperties(
                new Transform2D(
                    new Offset { X = PowerPointUnits.FromPoints(16), Y = PowerPointUnits.FromPoints(20) },
                    new Extents { Cx = PowerPointUnits.FromPoints(50), Cy = PowerPointUnits.FromPoints(10) }),
                new PresetGeometry(new AdjustValueList()) { Preset = ShapeTypeValues.Rectangle },
                new SolidFill(new RgbColorModelHex { Val = "00AA00" }))));

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("16 130 50 10 re", raw, StringComparison.Ordinal);
        Assert.Contains("0 0.667 0 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_SkipsOverriddenInheritedPlaceholders() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
        PowerPointPackageFixture.AppendShape(layoutPart, new DocumentFormat.OpenXml.Presentation.Shape(
            new DocumentFormat.OpenXml.Presentation.NonVisualShapeProperties(
                new DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties { Id = 701U, Name = "Layout Title" },
                new DocumentFormat.OpenXml.Presentation.NonVisualShapeDrawingProperties(),
                new ApplicationNonVisualDrawingProperties(
                    new PlaceholderShape { Type = PlaceholderValues.Title, Index = 0U })),
            new DocumentFormat.OpenXml.Presentation.ShapeProperties(
                new Transform2D(
                    new Offset { X = PowerPointUnits.FromPoints(20), Y = PowerPointUnits.FromPoints(20) },
                    new Extents { Cx = PowerPointUnits.FromPoints(160), Cy = PowerPointUnits.FromPoints(34) })),
            new DocumentFormat.OpenXml.Presentation.TextBody(
                new BodyProperties(),
                new ListStyle(),
                new Paragraph(new Run(new DocumentFormat.OpenXml.Drawing.Text("Layout Prompt"))))));
        PowerPointTextBox title = slide.AddTextBox("Actual Title",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(160),global::OfficeIMO.OfficeLength.Points(34));
        title.PlaceholderType = PowerPointPlaceholderType.Title;
        title.PlaceholderIndex = 0U;

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Actual Title", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Layout Prompt", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersGroupedSlideShapes() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointAutoShape first = slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(20));
        first.FillColor = OfficeColor.Parse("FF0000");
        PowerPointAutoShape second = slide.AddRectangle(OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(20));
        second.FillColor = OfficeColor.Parse("00AA00");
        slide.GroupShapes(new PowerPointShape[] { first, second });
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("20 120 30 20 re", raw, StringComparison.Ordinal);
        Assert.Contains("60 120 30 20 re", raw, StringComparison.Ordinal);
        Assert.Contains("1 0 0 rg", raw, StringComparison.Ordinal);
        Assert.Contains("0 0.667 0 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesGroupedChartUnicodeText() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        PowerPointSlide slide = presentation.AddSlide();
        var data = new PowerPointChartData(
            new[] { "Północ", "Południe" },
            new[] { new PowerPointChartSeries("Sprzedaż", new[] { 12D, 18D }) });
        PowerPointChart chart = slide.AddChartPoints(data, 40, 32, 240, 172);
        chart.Title("Zażółć wykres");
        PowerPointAutoShape frame = slide.AddRectangle(OfficeIMO.OfficeLength.Points(36), OfficeIMO.OfficeLength.Points(28), OfficeIMO.OfficeLength.Points(248), OfficeIMO.OfficeLength.Points(180));
        frame.FillOpacity = 0D;
        slide.GroupShapes(new PowerPointShape[] { chart, frame });

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Zażółć wykres", text, StringComparison.Ordinal);
        Assert.Contains("Sprzedaż", text, StringComparison.Ordinal);
        Assert.Contains("Północ", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesGroupedSmartArtUnicodeText() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(640),OfficeIMO.OfficeLength.Points(360));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointSmartArt smartArt = slide.AddSmartArt(OfficeDiagramKind.Process, new[] { "Zażółć", "Źródło", "Weryfikacja" }, new OfficeRect(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(560), OfficeIMO.OfficeLength.Points(280)));
        PowerPointAutoShape frame = slide.AddRectangle(OfficeIMO.OfficeLength.Points(36), OfficeIMO.OfficeLength.Points(36), OfficeIMO.OfficeLength.Points(568), OfficeIMO.OfficeLength.Points(288));
        frame.FillOpacity = 0D;
        slide.GroupShapes(new PowerPointShape[] { smartArt, frame });

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Zażółć", text, StringComparison.Ordinal);
        Assert.Contains("Źródło", text, StringComparison.Ordinal);
        Assert.Contains("Weryfikacja", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_AppliesGroupTransformToChildShapes() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointAutoShape first = slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(20));
        first.FillColor = OfficeColor.Parse("FF0000");
        PowerPointAutoShape second = slide.AddRectangle(OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(20));
        second.FillColor = OfficeColor.Parse("00AA00");
        PowerPointGroupShape group = slide.GroupShapes(new PowerPointShape[] { first, second });
        const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
        OfficeXmlNode transform = group.XmlElement.Child(p, "grpSpPr").Child(a, "xfrm");
        OfficeXmlNode extents = transform.Child(a, "ext");
        extents.SetAttribute("cx", PowerPointUnits.FromPoints(140).ToString(System.Globalization.CultureInfo.InvariantCulture));
        extents.SetAttribute("cy", PowerPointUnits.FromPoints(40).ToString(System.Globalization.CultureInfo.InvariantCulture));
        OfficeXmlNode childExtents = transform.Child(a, "chExt");
        childExtents.SetAttribute("cx", PowerPointUnits.FromPoints(70).ToString(System.Globalization.CultureInfo.InvariantCulture));
        childExtents.SetAttribute("cy", PowerPointUnits.FromPoints(20).ToString(System.Globalization.CultureInfo.InvariantCulture));
        slide.PartRef.MarkEdited();

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("20 100 60 40 re", raw, StringComparison.Ordinal);
        Assert.Contains("100 100 60 40 re", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesInheritedLayoutTextBoxHyperlinks() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
        string rel = layoutPart.AddExternalHyperlink(new Uri("https://officeimo.net/layout"));
        PowerPointPackageFixture.AppendShape(layoutPart, new DocumentFormat.OpenXml.Presentation.Shape(
            new DocumentFormat.OpenXml.Presentation.NonVisualShapeProperties(
                new DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties { Id = 701U, Name = "Layout Link" },
                new DocumentFormat.OpenXml.Presentation.NonVisualShapeDrawingProperties(new ShapeLocks { NoGrouping = true }),
                new ApplicationNonVisualDrawingProperties()),
            new DocumentFormat.OpenXml.Presentation.ShapeProperties(
                new Transform2D(
                    new Offset { X = PowerPointUnits.FromPoints(24), Y = PowerPointUnits.FromPoints(32) },
                    new Extents { Cx = PowerPointUnits.FromPoints(150), Cy = PowerPointUnits.FromPoints(36) }),
                new PresetGeometry(new AdjustValueList()) { Preset = ShapeTypeValues.Rectangle }),
            new DocumentFormat.OpenXml.Presentation.TextBody(
                new BodyProperties(),
                new ListStyle(),
                new Paragraph(
                    new Run(
                        new RunProperties(new HyperlinkOnClick { Id = rel }),
                        new DocumentFormat.OpenXml.Drawing.Text("Layout Link"))))));

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);

        Assert.Equal(new[] { "https://officeimo.net/layout" }, info.LinkUris);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersInheritedLayoutPresetAutoShapes() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
        PowerPointPackageFixture.AppendShape(layoutPart, new DocumentFormat.OpenXml.Presentation.Shape(
            new DocumentFormat.OpenXml.Presentation.NonVisualShapeProperties(
                new DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties { Id = 702U, Name = "Layout Triangle" },
                new DocumentFormat.OpenXml.Presentation.NonVisualShapeDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new DocumentFormat.OpenXml.Presentation.ShapeProperties(
                new Transform2D(
                    new Offset { X = PowerPointUnits.FromPoints(30), Y = PowerPointUnits.FromPoints(44) },
                    new Extents { Cx = PowerPointUnits.FromPoints(72), Cy = PowerPointUnits.FromPoints(48) }),
                new PresetGeometry(new AdjustValueList()) { Preset = ShapeTypeValues.Triangle },
                new SolidFill(new RgbColorModelHex { Val = "1F4E79" }))));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.122 0.306 0.475 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersTextBearingAutoShapeGeometry() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox textBox = slide.AddTextBox("Rounded Label",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(36));
        textBox.FillColor = OfficeColor.Parse("FDE68A");
        textBox.StrokeColor = OfficeColor.Parse("92400E");
        textBox.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        textBox.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr")
            .Child(OfficeXmlNamespaces.DrawingML, "prstGeom").SetAttribute("prst", "roundRect");
        slide.PartRef.MarkEdited();
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("Rounded Label", pdf.GetPage(1).Text, StringComparison.Ordinal);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains(" c", raw, StringComparison.Ordinal);
        Assert.Contains("0.992 0.902 0.541 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_HonorsDisabledInheritedLayoutShapes() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        slide.PartRef.Root.SetAttribute("showMasterSp", "0");
        slide.PartRef.MarkEdited();
        PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
        PowerPointPackageFixture.AppendShape(layoutPart, new DocumentFormat.OpenXml.Presentation.Shape(
            new DocumentFormat.OpenXml.Presentation.NonVisualShapeProperties(
                new DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties { Id = 701U, Name = "Hidden Layout Rule" },
                new DocumentFormat.OpenXml.Presentation.NonVisualShapeDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new DocumentFormat.OpenXml.Presentation.ShapeProperties(
                new Transform2D(
                    new Offset { X = PowerPointUnits.FromPoints(16), Y = PowerPointUnits.FromPoints(20) },
                    new Extents { Cx = PowerPointUnits.FromPoints(50), Cy = PowerPointUnits.FromPoints(10) }),
                new PresetGeometry(new AdjustValueList()) { Preset = ShapeTypeValues.Rectangle },
                new SolidFill(new RgbColorModelHex { Val = "00AA00" }))));

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        Assert.DoesNotContain("16 130 50 10 re", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("0 0.667 0 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_ResolvesSlidePlaceholderBoundsFromLayout() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointSlide slide = presentation.AddSlide();
        slide.Layout(PowerPointSlideLayoutType.Text);
        PowerPointTextBox title = slide.AddTextBox("Layout Bound Title",global::OfficeIMO.OfficeLength.Points(12),global::OfficeIMO.OfficeLength.Points(12),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(30));
        title.PlaceholderType = PowerPointPlaceholderType.Title;
        title.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr")
            .Child(OfficeXmlNamespaces.DrawingML, "xfrm").Remove();
        slide.PartRef.MarkEdited();

        var options = new PowerPointPdfExportOptions();
        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("Layout Bound Title", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesFlippedPictures() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointImage picture = presentation.AddSlide().AddImage(
            new MemoryStream(CreateMinimalRgbPng()),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(50)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(60)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(30))).WithFrame(PowerPointUnits.FromPoints(40), PowerPointUnits.FromPoints(50), PowerPointUnits.FromPoints(60), PowerPointUnits.FromPoints(30));
        picture.HorizontalFlip = true;
        var options = new PowerPointPdfExportOptions {
            PictureFit = OfficeImageFit.Stretch,
            WarnOnPictureAspectRatioDistortion = false
        };

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("-60 0 0 30 100 80 cm", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_ExplicitContainPictureFitPreservesAspectRatio() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(200),OfficeIMO.OfficeLength.Points(160));
        presentation.AddSlide().AddImage(
            new MemoryStream(PdfPngTestImages.CreateRgbPng(2, 1)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(80)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(80)));
        var options = new PowerPointPdfExportOptions {
            PictureFit = OfficeImageFit.Contain
        };

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("80 0 0 40 40 60 cm", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_DefaultPictureFitMatchesAuthoredFrame() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(200),OfficeIMO.OfficeLength.Points(160));
        presentation.AddSlide().AddImage(
            new MemoryStream(PdfPngTestImages.CreateRgbPng(2, 1)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(80)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(80))).WithFrame(PowerPointUnits.FromPoints(40), PowerPointUnits.FromPoints(40), PowerPointUnits.FromPoints(80), PowerPointUnits.FromPoints(80));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("80 0 0 80 40 40 cm", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_WarnsWhenExplicitStretchDistortsPictureAspectRatio() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(200),OfficeIMO.OfficeLength.Points(160));
        presentation.AddSlide().AddImage(
            new MemoryStream(PdfPngTestImages.CreateRgbPng(2, 1)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(80)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(80))).WithFrame(PowerPointUnits.FromPoints(40), PowerPointUnits.FromPoints(40), PowerPointUnits.FromPoints(80), PowerPointUnits.FromPoints(80));
        var options = new PowerPointPdfExportOptions {
            PictureFit = OfficeImageFit.Stretch,
            WarnOnPictureAspectRatioDistortion = true
        };

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);
        byte[] bytes = result.ToBytes();

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "picture-aspect-distortion");
        Assert.Equal("Slide 1", warning.Source);
        Assert.NotNull(warning.LayoutDiagnostic);
        Assert.Equal(PdfCore.PdfLayoutDiagnosticKind.SimplifiedContent, warning.LayoutDiagnostic!.Kind);
        Assert.Equal("PowerPointImage", warning.LayoutDiagnostic.Source);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("80 0 0 80 40 40 cm", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesPictureHyperlinks() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointImage picture = slide.AddImage(
            new MemoryStream(CreateMinimalRgbPng()),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(30)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(50)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(30))).WithFrame(PowerPointUnits.FromPoints(30), PowerPointUnits.FromPoints(40), PowerPointUnits.FromPoints(50), PowerPointUnits.FromPoints(30));
        picture.Hyperlink(new Uri("https://officeimo.net/picture"));

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);

        PdfCore.PdfLinkAnnotation link = Assert.Single(info.LinkAnnotations);
        Assert.Equal("https://officeimo.net/picture", link.Uri);
        Assert.Equal(30D, link.X1, 1);
        Assert.Equal(90D, link.Y1, 1);
        Assert.Equal(80D, link.X2, 1);
        Assert.Equal(120D, link.Y2, 1);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersPictureWithAltTextWithoutHyperlink() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointImage picture = presentation.AddSlide().AddImage(
            new MemoryStream(CreateMinimalRgbPng()),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(30)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(50)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(30)));
        picture.AltText = "Logo alt";
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("/Im1 Do", raw, StringComparison.Ordinal);
        Assert.Contains("/Figure << /Alt <4C6F676F20616C74> >> BDC", raw, StringComparison.Ordinal);
        Assert.Empty(PdfCore.PdfInspector.Inspect(bytes).LinkAnnotations);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_AppliesPictureCrop() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointImage picture = presentation.AddSlide().AddImage(
            new MemoryStream(CreateMinimalRgbPng()),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(40)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(50)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(60)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(30))).WithFrame(PowerPointUnits.FromPoints(40), PowerPointUnits.FromPoints(50), PowerPointUnits.FromPoints(60), PowerPointUnits.FromPoints(30));
        picture.CropPercent(leftPercent: 50D, topPercent: 0D, rightPercent: 0D, bottomPercent: 0D);

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("120 0 0 30 -20 80 cm", raw, StringComparison.Ordinal);
        Assert.Contains("0.5 0 0.5 1 re", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesParagraphAlignmentAndListMarkers() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(36),global::OfficeIMO.OfficeLength.Points(170),global::OfficeIMO.OfficeLength.Points(70));
        textBox.FillOpacity = 0D;
        textBox.StrokeColor = null;
        textBox.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        textBox.SetParagraphs(new[] { "Heading", "Item" });
        textBox.Paragraphs[0].Alignment = OfficeAlignment.Center;
        textBox.Paragraphs[1].Alignment = OfficeAlignment.Left;
        textBox.Paragraphs[1].Bullet('*');

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        string text = string.Join("", page.Letters.Select(letter => letter.Value));
        Assert.Contains("* Item", text, StringComparison.Ordinal);
        Assert.True(FindWordStartX(page, "Heading") > FindWordStartX(page, "Item") + 20D, "Expected centered heading text to start to the right of the left-aligned bullet item.");
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesTextBoxLineBreaks() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(160),global::OfficeIMO.OfficeLength.Points(96));
        textBox.FillOpacity = 0D;
        textBox.StrokeColor = null;
        textBox.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        textBox.SetParagraphs(new[] { string.Empty });
        textBox.Paragraphs[0].EditFixtureParagraph(paragraph => {
            paragraph.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.Run>();
            paragraph.Append(
                new DocumentFormat.OpenXml.Drawing.Run(new DocumentFormat.OpenXml.Drawing.Text("First")),
                new DocumentFormat.OpenXml.Drawing.Break(),
                new DocumentFormat.OpenXml.Drawing.Run(new DocumentFormat.OpenXml.Drawing.Text("Second")));
        });

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double firstY = FindWordStartY(page, "First");
        double secondY = FindWordStartY(page, "Second");

        Assert.True(firstY > secondY, "Expected an explicit PowerPoint text box line break to render the following run on a lower line.");
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesTextBoxFillTransparency() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("Transparent",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(40));
        textBox.FillColor = OfficeColor.Parse("112233");
        textBox.FillOpacity = 0.5D;
        textBox.StrokeColor = null;

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("/ca 0.5", raw, StringComparison.Ordinal);
        Assert.Contains("0.067 0.133 0.2 rg", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesAsymmetricTextBoxMargins() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("Asymmetric",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(140),global::OfficeIMO.OfficeLength.Points(50));
        textBox.FillOpacity = 0D;
        textBox.StrokeColor = null;
        textBox.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        textBox.TextMargins(left: global::OfficeIMO.OfficeLength.Points(20D), top: global::OfficeIMO.OfficeLength.Points(6D), right: global::OfficeIMO.OfficeLength.Points(4D), bottom: global::OfficeIMO.OfficeLength.Points(2D));

        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var actual = PdfPigDocument.Open(bytes);
        textBox.TextMargins(left: global::OfficeIMO.OfficeLength.Points(0D), top: global::OfficeIMO.OfficeLength.Points(0D), right: global::OfficeIMO.OfficeLength.Points(0D), bottom: global::OfficeIMO.OfficeLength.Points(0D));
        using var control = PdfPigDocument.Open(presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(20D, actual.GetPage(1).Letters[0].StartBaseLine.X - control.GetPage(1).Letters[0].StartBaseLine.X, 3);
        Assert.Equal(6D, control.GetPage(1).Letters[0].StartBaseLine.Y - actual.GetPage(1).Letters[0].StartBaseLine.Y, 3);
    }

    [Fact]
    public void ToPdfDocument_PowerPointDocument_Uses_Theme_Default_Text_Typography() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("Theme default",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(34),global::OfficeIMO.OfficeLength.Points(180),global::OfficeIMO.OfficeLength.Points(46));
        textBox.FillOpacity = 0D;
        textBox.StrokeColor = null;

        PdfCore.PdfDocument pdfDocument = presentation.ToPdf();

        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(pdfDocument.Blocks));
        OfficeRichTextRun textRun = Assert.Single(PowerPointPdfTextFormattingTests.GetDrawingTextRuns(canvas));
        Assert.Equal(18D, textRun.FontSize.ToPoints());

        string expectedThemeFont = presentation.GetThemeLatinFonts().MinorLatin!;
        Assert.False(string.IsNullOrWhiteSpace(expectedThemeFont));
        Assert.Equal(expectedThemeFont, textRun.FontFamily);

        byte[] bytes = pdfDocument.ToBytes(new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.InRange(AverageLetterFontSize(pdf.GetPage(1), "Theme"), 17.5D, 18.5D);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersTablesThroughSharedPdfCanvasTable() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTable table = presentation.AddSlide().AddTable(2, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(34), Width = global::OfficeIMO.OfficeLength.Points(150), Height = global::OfficeIMO.OfficeLength.Points(70) });
        table.FirstRow = true;
        table.BandedRows = false;
        table.ColumnWidths(global::OfficeIMO.OfficeLength.Points(90),global::OfficeIMO.OfficeLength.Points(60));
        table.RowHeights(global::OfficeIMO.OfficeLength.Points(28),global::OfficeIMO.OfficeLength.Points(42));

        PowerPointTableCell header = table.GetCell(0, 0);
        header.Text = "Metric";
        header.FillColor = OfficeColor.Parse("D9EAF7");
        header.Bold = true;

        PowerPointTableCell headerScore = table.GetCell(0, 1);
        headerScore.Text = "Score";
        headerScore.FillColor = OfficeColor.Parse("D9EAF7");
        headerScore.HorizontalAlignment = OfficeAlignment.Center;

        PowerPointTableCell body = table.GetCell(1, 0);
        body.Text = "Quality";
        body.PaddingLeft = global::OfficeIMO.OfficeLength.Points(8D);
        body.BorderColor = OfficeColor.Parse("1E5A96");

        PowerPointTableCell score = table.GetCell(1, 1);
        score.Text = "99";
        score.FillColor = OfficeColor.Parse("EAF4FF");
        score.HorizontalAlignment = OfficeAlignment.Center;
        score.VerticalAlignment = OfficeTextVerticalAlignment.Center;

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence();
        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(result.Value.Blocks));
        PdfCore.PdfCanvasTableItem item = Assert.Single(canvas.Items.OfType<PdfCore.PdfCanvasTableItem>());
        Assert.Equal(30D, item.X);
        Assert.Equal(34D, item.Y);
        Assert.Equal(150D, item.Width);
        // Authored row heights are minimums. Default table margins may require
        // growing the header, while the taller body row retains its height.
        Assert.True((item.Block.Style!.RowMinHeights == null ? null : System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(item.Block.Style!.RowMinHeights, static length => length?.ToPoints())))![0] >= 28D);
        Assert.Equal(42D, item.Block.Style.RowMinHeights[1]?.ToPoints());
        Assert.True(item.Height >= 70D);
        byte[] bytes = result.ToBytes();
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "table-cell-overflow");
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("30 146 m", raw, StringComparison.Ordinal);
        Assert.Contains("120 146 m", raw, StringComparison.Ordinal);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Metric", text, StringComparison.Ordinal);
        Assert.Contains("Quality", text, StringComparison.Ordinal);
        Assert.Contains("99", text, StringComparison.Ordinal);
        Assert.InRange(FindWordStartX(pdf.GetPage(1), "Metric"), 37.1D, 37.3D);
        Assert.InRange(FindWordStartX(pdf.GetPage(1), "Quality"), 37.9D, 38.1D);
        Assert.True(FindWordStartY(pdf.GetPage(1), "Metric") > FindWordStartY(pdf.GetPage(1), "Quality"));
    }

    [Fact]
    public void ToPdfDocument_PowerPointDocument_Uses_Theme_Table_Style_And_Default_Typography() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTable table = presentation.AddSlide().AddTable(2, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(34), Width = global::OfficeIMO.OfficeLength.Points(150), Height = global::OfficeIMO.OfficeLength.Points(70) });
        table.FirstRow = true;
        table.BandedRows = true;
        table.GetCell(0, 0).Text = "Header";
        table.GetCell(0, 1).Text = "State";
        table.GetCell(1, 0).Text = "Body";
        table.GetCell(1, 1).Text = "Ready";

        PdfCore.PdfDocument pdfDocument = presentation.ToPdf();

        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(pdfDocument.Blocks));
        PdfCore.PdfCanvasTableItem tableItem = Assert.Single(canvas.Items.OfType<PdfCore.PdfCanvasTableItem>());
        PdfCore.PdfTableStyle style = Assert.IsType<PdfCore.PdfTableStyle>(tableItem.Block.Style);
        Assert.Equal(18D, style.FontSize?.ToPoints());
        Assert.Equal(18D, style.HeaderFontSize?.ToPoints());

        Assert.NotNull(style.CellFills);
        global::OfficeIMO.OfficeColor headerFill = style.CellFills![(0, 0)];
        global::OfficeIMO.OfficeColor bodyFill = style.CellFills[(1, 0)];
        Assert.NotEqual(headerFill, bodyFill);
        Assert.NotEqual(global::OfficeIMO.OfficeColor.White, headerFill);

        Assert.NotNull(style.CellBorders);
        PdfCore.PdfCellBorder headerBorder = style.CellBorders![(0, 0)];
        Assert.NotNull(headerBorder.BottomBorder);
        Assert.True(headerBorder.BottomBorder!.Width.ToPoints() >= 1D);

        string expectedThemeFont = presentation.GetThemeLatinFonts().MinorLatin!;
        Assert.False(string.IsNullOrWhiteSpace(expectedThemeFont));
        foreach (PdfCore.PdfTableCell cell in tableItem.Block.Cells.SelectMany(row => row)) {
            Assert.All(cell.Runs, run => Assert.Equal(expectedThemeFont, run.FontFamily));
        }

        byte[] bytes = pdfDocument.ToBytes(new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        double headerSize = AverageLetterFontSize(pdf.GetPage(1), "Header");
        double bodySize = AverageLetterFontSize(pdf.GetPage(1), "Body");
        Assert.InRange(headerSize, 17.5D, 18.5D);
        Assert.InRange(bodySize, 17.5D, 18.5D);
    }

    [Fact]
    public void ToPdfDocument_PowerPointDocument_Uses_Configured_Default_Table_Style() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.ClearThemeTextDefaults();
        presentation.SlideSize.Size(OfficeLength.Points(260), OfficeLength.Points(180));
        PowerPointTable table = presentation.AddSlide().AddTable(2, 2, new PowerPointTableOptions { Left = OfficeLength.Points(30), Top = OfficeLength.Points(34), Width = OfficeLength.Points(150), Height = OfficeLength.Points(70) });
        table.FirstRow = true;
        table.BandedRows = false;
        table.ColumnWidths(global::OfficeIMO.OfficeLength.Points(90),global::OfficeIMO.OfficeLength.Points(60));
        table.RowHeights(global::OfficeIMO.OfficeLength.Points(28),global::OfficeIMO.OfficeLength.Points(42));
        table.GetCell(0, 0).Text = "Metric";
        table.GetCell(0, 1).Text = "Score";
        table.GetCell(1, 0).Text = "Quality";
        table.GetCell(1, 1).Text = "99";

        var configuredStyle = new PdfCore.PdfTableStyle {
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(8D),
            CellPaddingRight = global::OfficeIMO.OfficeLength.Points(8D),
            CellPaddingTop = global::OfficeIMO.OfficeLength.Points(6D),
            CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(6D),
            BorderColor = null,
            HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30),
            HeaderTextColor = global::OfficeIMO.OfficeColor.FromRgb(240, 245, 250),
            BandedRowFill = global::OfficeIMO.OfficeColor.FromRgb(220, 235, 250),
            CellFills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor> {
                [(1, 1)] = global::OfficeIMO.OfficeColor.FromRgb(200, 210, 220)
            },
            FontSize = global::OfficeIMO.OfficeLength.Points(12.5D),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(11D)
        };

        PdfCore.PdfDocument pdfDocument = presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions {
                DefaultTableStyle = configuredStyle
            }
        });

        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(pdfDocument.Blocks));
        PdfCore.PdfCanvasTableItem tableItem = Assert.Single(canvas.Items.OfType<PdfCore.PdfCanvasTableItem>());
        Assert.NotNull(tableItem.Block.Style);
        PdfCore.PdfTableStyle style = tableItem.Block.Style!;

        Assert.Equal(1, style.HeaderRowCount);
        Assert.Equal(8D, style.EffectiveCellPaddingLeft);
        Assert.Equal(6D, style.EffectiveCellPaddingTop);
        Assert.Null(style.BorderColor);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30), style.HeaderFill);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(240, 245, 250), style.HeaderTextColor);
        Assert.Null(style.BandedRowFill);
        Assert.Equal(12.5D, style.FontSize?.ToPoints());
        Assert.Equal(11D, style.SpacingAfter.ToPoints());
        Assert.Equal(new double?[] { 90D, 60D }, style.ColumnWidths?.Select(static length => length?.ToPoints()).ToList());
        Assert.NotNull(style.RowMinHeights);
        Assert.Equal(2, style.RowMinHeights?.Select(static length => length?.ToPoints()).ToList()!.Count);
        Assert.Equal(28D, style.RowMinHeights[0]?.ToPoints());
        Assert.True(style.RowMinHeights[0]?.ToPoints() >= 12.5D * 1.2D + 12D);
        Assert.Equal(42D, style.RowMinHeights[1]?.ToPoints());
        Assert.Equal(70D, tableItem.Height);

        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(220, 235, 250), configuredStyle.BandedRowFill);
        Assert.Null(configuredStyle.ColumnWidths);
        Assert.Null(configuredStyle.RowMinHeights);
        Assert.NotNull(style.CellFills);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(200, 210, 220), style.CellFills![(1, 1)]);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(200, 210, 220), configuredStyle.CellFills![(1, 1)]);
    }

    [Fact]
    public void ToPdfDocument_PowerPointDocument_Resets_Repeating_Header_Count_From_Slide_Table() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTable table = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(34), Width = global::OfficeIMO.OfficeLength.Points(150), Height = global::OfficeIMO.OfficeLength.Points(40) });
        table.FirstRow = false;
        table.GetCell(0, 0).Text = "Value";

        PdfCore.PdfDocument pdfDocument = presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions {
                DefaultTableStyle = new PdfCore.PdfTableStyle {
                    HeaderRowCount = 2,
                    RepeatHeaderRowCount = 2
                }
            }
        });

        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(pdfDocument.Blocks));
        PdfCore.PdfTableStyle style = Assert.Single(canvas.Items.OfType<PdfCore.PdfCanvasTableItem>()).Block.Style!;

        Assert.Equal(0, style.HeaderRowCount);
        Assert.Equal(0, style.RepeatHeaderRowCount);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_SkipsExcludedShapeFontsBeforeRendering() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointSlide slide = presentation.AddSlide();

        PowerPointTextBox excluded = slide.AddTextBox("Excluded",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(26),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(28));
        excluded.FontFamily = "Georgia";

        PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(74), Width = global::OfficeIMO.OfficeLength.Points(150), Height = global::OfficeIMO.OfficeLength.Points(42) });
        PowerPointTableCell cell = table.GetCell(0, 0);
        cell.Text = "Visible";
        cell.FontFamily = "Times New Roman";

        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {
            Content = PowerPointPdfContent.Default & ~PowerPointPdfContent.TextBoxes
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        AssertRawPdfContainsAnyBaseFont(raw, "Times", "LiberationSerif");
        Assert.DoesNotContain("Georgia", raw, StringComparison.OrdinalIgnoreCase);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Visible", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Excluded", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_SkipsUnrenderableShapeFontsBeforeRendering() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointSlide slide = presentation.AddSlide();

        PowerPointTextBox offSlide = slide.AddTextBox("OffSlide",global::OfficeIMO.OfficeLength.Points(-180),global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(80),global::OfficeIMO.OfficeLength.Points(28));
        offSlide.FontFamily = "Georgia";

        PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(74), Width = global::OfficeIMO.OfficeLength.Points(150), Height = global::OfficeIMO.OfficeLength.Points(42) });
        PowerPointTableCell cell = table.GetCell(0, 0);
        cell.Text = "Visible";
        cell.FontFamily = "Times New Roman";

        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {

        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        AssertRawPdfContainsAnyBaseFont(raw, "Times", "LiberationSerif");
        Assert.DoesNotContain("Georgia", raw, StringComparison.OrdinalIgnoreCase);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Visible", text, StringComparison.Ordinal);
        Assert.DoesNotContain("OffSlide", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesConfiguredDefaultFontSlot() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.ClearThemeTextDefaults();
        presentation.SlideSize.Size(OfficeLength.Points(260), OfficeLength.Points(180));
        PowerPointSlide slide = presentation.AddSlide();

        PowerPointTextBox styled = slide.AddTextBox("StyledSerif",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(34),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(28));
        styled.FontFamily = "Georgia";
        PowerPointTextBox plain = slide.AddTextBox("DefaultSerif",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(84),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(28));

        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions {
                DefaultFont = PdfCore.PdfStandardFont.TimesRoman
            }
                .RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily(
                    "Georgia",
                    OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont()))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        AssertRawPdfContainsAnyBaseFont(raw, "Times", "LiberationSerif");
        AssertRawPdfContainsAnyBaseFont(raw, "Georgia");

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("StyledSerif", text, StringComparison.Ordinal);
        Assert.Contains("DefaultSerif", text, StringComparison.Ordinal);
        var defaultWord = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "DefaultSerif");
        Assert.All(defaultWord.Letters, letter => Assert.True(
            letter.FontName.Contains("Times", StringComparison.Ordinal) ||
            letter.FontName.Contains("LiberationSerif", StringComparison.Ordinal),
            "Expected the configured serif font slot, received " + letter.FontName));
        var styledWord = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "StyledSerif");
        Assert.All(styledWord.Letters, letter => Assert.Contains("Georgia", letter.FontName, StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesExplicitMappedDefaultFontFamily() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.ClearThemeTextDefaults();
        presentation.SlideSize.Size(OfficeLength.Points(260), OfficeLength.Points(180));
        presentation.AddSlide().AddTextBox("ExplicitSerif", OfficeLength.Points(30), OfficeLength.Points(40), OfficeLength.Points(150), OfficeLength.Points(36));

        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = { FontFamily = "serif" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        AssertRawPdfContainsAnyBaseFont(raw, "Times", "LiberationSerif");
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_UsesSansFallbackForPortableDocumentFonts() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("VisibleSans",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(150),global::OfficeIMO.OfficeLength.Points(36));
        textBox.FontFamily = "Aptos Display";

        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions {
                DefaultFont = PdfCore.PdfStandardFont.TimesRoman, ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        AssertRawPdfContainsAnyBaseFont(raw, "Helvetica");

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("VisibleSans", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesTableCellLineBreaks() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTable table = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(28), Width = global::OfficeIMO.OfficeLength.Points(150), Height = global::OfficeIMO.OfficeLength.Points(96) });
        table.RowHeights(global::OfficeIMO.OfficeLength.Points(96));

        PowerPointTableCell cell = table.GetCell(0, 0);
        cell.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        cell.Text = "First";
        cell.SetFixtureCellParagraphs(
            new A.Paragraph(new A.Run(new A.Text("First")), new A.Break(), new A.Run(new A.Text("Second"))),
            new A.Paragraph(new A.Run(new A.Text("Third"))));

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double firstY = FindWordStartY(page, "First");
        double secondY = FindWordStartY(page, "Second");
        double thirdY = FindWordStartY(page, "Third");

        Assert.True(firstY > secondY, "Expected an explicit PowerPoint table cell line break to render the following run on a lower line.");
        Assert.True(secondY > thirdY, "Expected a second PowerPoint table cell paragraph to render on a lower line.");
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesPowerPointTableCellRunFormatting() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTable table = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(34), Width = global::OfficeIMO.OfficeLength.Points(180), Height = global::OfficeIMO.OfficeLength.Points(70) });
        PowerPointTableCell cell = table.GetCell(0, 0);
        cell.Text = "SmallLarge";
        cell.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        cell.SetFixtureCellParagraphs(new A.Paragraph(
            new A.Run(
                new A.RunProperties { FontSize = 1000 },
                new A.Text("Small")),
            new A.Run(
                new A.RunProperties { FontSize = 1800, Bold = true },
                new A.Text("Large"))));

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        string raw = PdfOperatorSearchText.From(bytes);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double smallSize = AverageLetterFontSize(page, "Small");
        double largeSize = AverageLetterFontSize(page, "Large");
        Assert.True(largeSize > smallSize + 4D, $"Expected table rich run font size to flow into PDF output. Small: {smallSize:0.##}, large: {largeSize:0.##}.");
    }

    [Fact]
    public void ToPdfDocument_PowerPointDocument_WarnsWhenTableCellTextMayOverflow() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(150));
        PowerPointTable table = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(34), Width = global::OfficeIMO.OfficeLength.Points(86), Height = global::OfficeIMO.OfficeLength.Points(22) });
        PowerPointTableCell cell = table.GetCell(0, 0);
        cell.Text = "A very dense PowerPoint table cell that cannot fit inside this tiny fixed PDF frame";
        cell.FontSize = global::OfficeIMO.OfficeLength.Points(14);
        var options = new PowerPointPdfExportOptions();

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);
        result.ToBytes();

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "table-cell-overflow");
        Assert.Equal("Slide 1", warning.Source);
        Assert.NotNull(warning.LayoutDiagnostic);
        Assert.Equal(PdfCore.PdfLayoutDiagnosticKind.ClippedContent, warning.LayoutDiagnostic!.Kind);
        Assert.Equal("PowerPointTableCell", warning.LayoutDiagnostic.Source);
        Assert.True(warning.LayoutDiagnostic.HasBounds);
        Assert.Equal("OfficeIMO.PowerPoint.Pdf", warning.Converter);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesTableRotation() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
        PowerPointTable table = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(34), Width = global::OfficeIMO.OfficeLength.Points(150), Height = global::OfficeIMO.OfficeLength.Points(70) });
        table.Rotation = 90D;
        table.GetCell(0, 0).Text = "Rotated";

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        string raw = PdfOperatorSearchText.From(bytes);
        int transform = raw.IndexOf("0 1 -1 0 216 6 cm", StringComparison.Ordinal);
        int tableRect = raw.IndexOf("30 76 150 70 re", StringComparison.Ordinal);

        Assert.True(transform >= 0, "Expected PowerPoint table rotation to flow into the shared PDF canvas table.");
        Assert.True(tableRect > transform, "Expected rotated table geometry to render after the rotation matrix.");
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersChartsThroughSharedVectorRenderer() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointChartData(
            new[] { "Q1", "Q2", "Q3", "Q4" },
            new[] {
                new PowerPointChartSeries("Sales", new[] { 12D, 18D, 24D, 30D }),
                new PowerPointChartSeries("Target", new[] { 15D, 20D, 22D, 28D })
            });
        PowerPointChart chart = presentation.AddSlide().AddChartPoints(data, 40, 32, 240, 172);
        chart.Title("Revenue Mix");
        var options = new PowerPointPdfExportOptions {
            ChartRendering = { Layout = new OfficeChartLayout() { PreventLabelOverlap = false } }
        };

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("40 36 240 172 re", raw, StringComparison.Ordinal);
        Assert.Contains("0.247 0.392 0.843 rg", raw, StringComparison.Ordinal);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Revenue Mix", text, StringComparison.Ordinal);
        Assert.Contains("Sales", text, StringComparison.Ordinal);
        Assert.Contains("Target", text, StringComparison.Ordinal);
        Assert.Contains("Q1", text, StringComparison.Ordinal);
        Assert.Contains("Q4", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersInheritedLayoutChartsFromLayoutPart() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        PowerPointSlide slide = presentation.AddSlide();
        var data = new PowerPointChartData(
            new[] { "Q1", "Q2", "Q3" },
            new[] {
                new PowerPointChartSeries("Sales", new[] { 12D, 18D, 24D })
            });
        PowerPointChart chart = slide.AddChartPoints(data, 40, 32, 240, 172);
        chart.Title("Layout Revenue");
        PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
        presentation.EditablePackage!.AddRelationship(layoutPart.Name,
            OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "chart", chart.ChartPartRef.Name,
            id: "rIdLayoutChart");
        OfficeXmlNode layoutFrame = chart.XmlElement.Clone();
        layoutFrame.Child(OfficeXmlNamespaces.DrawingML, "graphic").Child(OfficeXmlNamespaces.DrawingML, "graphicData")
            .Child(OfficeXmlNamespaces.Chart, "chart").SetAttribute(OfficeXmlNamespaces.Relationships, "id", "rIdLayoutChart");
        OfficeXmlNode layoutTree = PowerPointPackageFixture.ShapeTree(layoutPart);
        layoutTree.InsertBefore(layoutFrame, layoutTree.Child(OfficeXmlNamespaces.PresentationML, "extLst"));
        layoutPart.MarkEdited();
        chart.Remove();

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Layout Revenue", text, StringComparison.Ordinal);
        Assert.Contains("Sales", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesHorizontalStackedBarChartKind() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointChartData(
            new[] { "North", "South" },
            new[] {
                new PowerPointChartSeries("Won", new[] { 10D, 12D }),
                new PowerPointChartSeries("Open", new[] { 4D, 6D })
            });
        PowerPointChart chart = presentation.AddSlide().AddChartPoints(data, 40, 32, 240, 172);
        SetBarChartShape(chart, C.BarDirectionValues.Bar, C.BarGroupingValues.Stacked);

        Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot snapshot));
        Assert.Equal(PowerPointChartSnapshotKind.StackedBar, snapshot.ChartKind);

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Won", text, StringComparison.Ordinal);
        Assert.Contains("Open", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesStackedLineChartKind() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointChartData(
            new[] { "Q1", "Q2", "Q3" },
            new[] {
                new PowerPointChartSeries("Actual", new[] { 10D, 12D, 16D }),
                new PowerPointChartSeries("Target", new[] { 3D, 4D, 5D })
            });
        PowerPointChart chart = presentation.AddSlide().AddLineChartPoints(data, 40, 32, 240, 172);
        SetLineChartGrouping(chart, C.GroupingValues.PercentStacked);

        Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot snapshot));
        Assert.Equal(PowerPointChartSnapshotKind.StackedLine100, snapshot.ChartKind);

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Actual", text, StringComparison.Ordinal);
        Assert.Contains("Target", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersAreaChartSnapshots() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointChartData(
            new[] { "Q1", "Q2", "Q3" },
            new[] {
                new PowerPointChartSeries("Actual", new[] { 10D, 12D, 16D }),
                new PowerPointChartSeries("Target", new[] { 3D, 4D, 5D })
            });
        PowerPointChart chart = presentation.AddSlide().AddLineChartPoints(data, 40, 32, 240, 172);
        ConvertLineChartToAreaChart(chart, C.GroupingValues.Stacked);

        Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot snapshot));
        Assert.Equal(PowerPointChartSnapshotKind.StackedArea, snapshot.ChartKind);

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Actual", text, StringComparison.Ordinal);
        Assert.Contains("Target", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersRadarChartSnapshots() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointChartData(
            new[] { "Speed", "Quality", "Reach" },
            new[] {
                new PowerPointChartSeries("Actual", new[] { 10D, 12D, 16D }),
                new PowerPointChartSeries("Target", new[] { 8D, 11D, 14D })
            });
        PowerPointChart chart = presentation.AddSlide().AddLineChartPoints(data, 40, 32, 240, 172);
        ConvertLineChartToRadarChart(chart);

        Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot snapshot));
        Assert.Equal(PowerPointChartSnapshotKind.Radar, snapshot.ChartKind);

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Actual", text, StringComparison.Ordinal);
        Assert.Contains("Target", text, StringComparison.Ordinal);
        Assert.Contains("Speed", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ToPdfDocument_PowerPointDocument_RendersComboChartsInsteadOfWarning() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointChartData(
            new[] { "Q1", "Q2" },
            new[] {
                new PowerPointChartSeries("Bars", new[] { 10D, 12D }),
                new PowerPointChartSeries("Trend", new[] { 11D, 13D })
            });
        PowerPointChart chart = presentation.AddSlide().AddChartPoints(data, 40, 32, 240, 172);
        ConvertSecondBarSeriesToLineChart(chart);
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes();

        Assert.Empty(options.Warnings);
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Bars", text, StringComparison.Ordinal);
        Assert.Contains("Trend", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersZeroThicknessLineAutoShapes() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddShape(OfficePresetShapeType.Line, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(0)).Stroke(OfficeColor.Parse("1E5A96"), global::OfficeIMO.OfficeLength.Points(1.5D));
        slide.AddShape(OfficePresetShapeType.Line, OfficeIMO.OfficeLength.Points(140), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(0), OfficeIMO.OfficeLength.Points(80)).Stroke(OfficeColor.Parse("C00000"), global::OfficeIMO.OfficeLength.Points(1.5D));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("20 120 m", raw, StringComparison.Ordinal);
        Assert.Contains("120 120 l", raw, StringComparison.Ordinal);
        Assert.Contains("140 130 m", raw, StringComparison.Ordinal);
        Assert.Contains("140 50 l", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_RendersZeroThicknessStraightConnectors() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddShape(OfficePresetShapeType.StraightConnector1, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(0)).Stroke(OfficeColor.Parse("1E5A96"), global::OfficeIMO.OfficeLength.Points(1.5D));
        slide.AddShape(OfficePresetShapeType.StraightConnector1, OfficeIMO.OfficeLength.Points(140), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(0), OfficeIMO.OfficeLength.Points(80)).Stroke(OfficeColor.Parse("C00000"), global::OfficeIMO.OfficeLength.Points(1.5D));
        var options = new PowerPointPdfExportOptions();

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("20 120 m", raw, StringComparison.Ordinal);
        Assert.Contains("120 120 l", raw, StringComparison.Ordinal);
        Assert.Contains("140 130 m", raw, StringComparison.Ordinal);
        Assert.Contains("140 50 l", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesFlippedLineAutoShapes() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
        PowerPointAutoShape line = presentation.AddSlide().AddShape(OfficePresetShapeType.Line, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40));
        line.HorizontalFlip = true;
        line.Stroke(OfficeColor.Parse("1E5A96"), global::OfficeIMO.OfficeLength.Points(1.5D));

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var segment = Assert.Single(pdf.GetPage(1).Paths.Where(path => path.IsStroked)
            .SelectMany(path => path).SelectMany(subpath => subpath.Commands)
            .OfType<UglyToad.PdfPig.Core.PdfSubpath.Line>());
        Assert.Equal(100D, segment.From.X, 6);
        Assert.Equal(120D, segment.From.Y, 6);
        Assert.Equal(20D, segment.To.X, 6);
        Assert.Equal(80D, segment.To.Y, 6);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesScatterSeriesXValues() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointScatterChartData(new[] {
            new PowerPointScatterChartSeries("Actual", new[] { 1D, 2D, 3D }, new[] { 10D, 12D, 14D }),
            new PowerPointScatterChartSeries("Forecast", new[] { 1.5D, 2.5D }, new[] { 11D, 13D })
        });
        PowerPointChart chart = presentation.AddSlide().AddScatterChartPoints(data, 40, 32, 240, 172);

        Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot snapshot));
        PowerPointChartSeries forecast = Assert.Single(snapshot.Data.Series, series => series.Name == "Forecast");
        Assert.Equal(new[] { 1.5D, 2.5D }, forecast.XValues);

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Actual", text, StringComparison.Ordinal);
        Assert.Contains("Forecast", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_UsesFirstRenderableScatterSeriesForCategories() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointScatterChartData(new[] {
            new PowerPointScatterChartSeries("EmptyX", new[] { 1D, 2D, 3D }, new[] { 10D, 12D, 14D }),
            new PowerPointScatterChartSeries("Forecast", new[] { 1.5D, 2.5D }, new[] { 11D, 13D })
        });
        PowerPointChart chart = presentation.AddSlide().AddScatterChartPoints(data, 40, 32, 240, 172);
        RemoveFirstScatterSeriesXValues(chart);

        Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot snapshot));

        Assert.Equal(new[] { "1.5", "2.5" }, snapshot.Data.Categories);
        PowerPointChartSeries forecast = Assert.Single(snapshot.Data.Series, series => series.Name == "Forecast");
        Assert.Equal(new[] { 1.5D, 2.5D }, forecast.XValues);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_PreservesSparseCachedChartPointIndices() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointChartData(
            new[] { "Jan", "Feb", "Mar" },
            new[] {
                new PowerPointChartSeries("Actual", new[] { 10D, 20D, 30D })
            });
        PowerPointChart chart = presentation.AddSlide().AddChartPoints(data, 40, 32, 240, 172);
        MakeFirstBarSeriesCacheSparse(chart);

        Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot snapshot));

        Assert.Equal(new[] { "Jan", string.Empty, "Mar" }, snapshot.Data.Categories);
        PowerPointChartSeries actual = Assert.Single(snapshot.Data.Series);
        Assert.Equal(new[] { 10D, double.NaN, 30D }, actual.Values);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_ReadsCategoriesFromFirstRenderableCategorySeries() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointChartData(
            new[] { "Jan", "Feb", "Mar" },
            new[] {
                new PowerPointChartSeries("Empty", new[] { 0D, 0D, 0D }),
                new PowerPointChartSeries("Actual", new[] { 10D, 20D, 30D })
            });
        PowerPointChart chart = presentation.AddSlide().AddChartPoints(data, 40, 32, 240, 172);
        MakeFirstBarSeriesCacheEmpty(chart);

        Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot snapshot));

        Assert.Equal(new[] { "Jan", "Feb", "Mar" }, snapshot.Data.Categories);
        PowerPointChartSeries actual = Assert.Single(snapshot.Data.Series, series => series.Name == "Actual");
        Assert.Equal(new[] { 10D, 20D, 30D }, actual.Values);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_AppliesSharedChartStyleAndLayoutOptions() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(240));
        var data = new PowerPointChartData(
            new[] { "M01", "M02", "M03", "M04", "M05", "M06", "M07", "M08" },
            new[] {
                new PowerPointChartSeries("Actual", new[] { 12D, 18D, 24D, 30D, 34D, 38D, 41D, 43D }),
                new PowerPointChartSeries("Target", new[] { 15D, 20D, 22D, 28D, 31D, 36D, 39D, 44D })
            });
        PowerPointChart chart = presentation.AddSlide().AddChartPoints(data, 38, 30, 270, 176);
        chart.Title("Styled Slide Chart");
        var options = new PowerPointPdfExportOptions {
            ChartRendering = {
                Style = new OfficeChartStyle() {
                    SeriesPalette = new[] {
                        OfficeColor.FromRgb(18, 52, 86),
                        OfficeColor.FromRgb(120, 40, 160)
                    },
                    BackgroundColor = OfficeColor.FromRgb(242, 248, 255),
                    TitleColor = OfficeColor.FromRgb(200, 10, 10)
                },
                Layout = new OfficeChartLayout() { MaxCategoryAxisLabels = 2 }
            }
        };

        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Empty(options.Warnings);
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.071 0.204 0.337 rg", raw, StringComparison.Ordinal);
        Assert.Contains("0.471 0.157 0.627 rg", raw, StringComparison.Ordinal);
        Assert.Contains("0.949 0.973 1 rg", raw, StringComparison.Ordinal);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Styled Slide Chart", text, StringComparison.Ordinal);
        Assert.Contains("Actual", text, StringComparison.Ordinal);
        Assert.Contains("Target", text, StringComparison.Ordinal);
        Assert.Contains("M01", text, StringComparison.Ordinal);
        Assert.Contains("M05", text, StringComparison.Ordinal);
        Assert.DoesNotContain("M02", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PowerPointDocument_WarnsWhenSharedChartQualityPreflightFindsIssues() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(220));
        var data = new PowerPointChartData(
            new[] { "M01", "M02", "M03", "M04", "M05", "M06", "M07", "M08", "M09", "M10", "M11", "M12" },
            new[] {
                new PowerPointChartSeries("Actual", new[] { 12D, 18D, 24D, 30D, 34D, 38D, 41D, 43D, 44D, 45D, 46D, 47D })
            });
        PowerPointChart chart = presentation.AddSlide().AddChartPoints(data, 32, 28, 240, 150);
        chart.Title("Dense Slide Chart");
        var options = new PowerPointPdfExportOptions {
            ChartRendering = { Layout = new OfficeChartLayout() { MaxCategoryAxisLabels = 12, PreventLabelOverlap = false } }
        };

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);
        byte[] bytes = result.ToBytes();

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "chart-quality");
        Assert.Equal("Slide 1", warning.Source);
        Assert.Contains("Dense Slide Chart", warning.Message, StringComparison.Ordinal);
        Assert.Contains("TextOverlap", warning.Message, StringComparison.Ordinal);
        Assert.NotNull(warning.LayoutDiagnostic);
        Assert.Equal(PdfCore.PdfLayoutDiagnosticKind.SimplifiedContent, warning.LayoutDiagnostic!.Kind);
        Assert.Equal("PowerPointChart", warning.LayoutDiagnostic.Source);
        Assert.True(warning.LayoutDiagnostic.HasBounds);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("Dense Slide Chart", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    private static byte[] CreateMinimalRgbPng() => PdfPngTestImages.CreateRgbPng(255, 0, 0);

    private static void SetBarChartShape(PowerPointChart chart, C.BarDirectionValues direction, C.BarGroupingValues grouping) {
        C.ChartSpace chartSpace = OpenChartFixture(chart);
        C.BarChart barChart = chartSpace.Descendants<C.BarChart>().Single();
        barChart.GetFirstChild<C.BarDirection>()!.Val = direction;
        barChart.GetFirstChild<C.BarGrouping>()!.Val = grouping;
        PowerPointPackageFixture.WriteChartSpace(chart, chartSpace);
    }

    private static void SetLineChartGrouping(PowerPointChart chart, C.GroupingValues grouping) {
        C.ChartSpace chartSpace = OpenChartFixture(chart);
        C.LineChart lineChart = chartSpace.Descendants<C.LineChart>().Single();
        C.Grouping chartGrouping = lineChart.GetFirstChild<C.Grouping>() ?? lineChart.PrependChild(new C.Grouping());
        chartGrouping.Val = grouping;
        PowerPointPackageFixture.WriteChartSpace(chart, chartSpace);
    }

    private static void ConvertLineChartToAreaChart(PowerPointChart chart, C.GroupingValues grouping) {
        C.ChartSpace chartSpace = OpenChartFixture(chart);
        C.PlotArea plotArea = chartSpace.Descendants<C.PlotArea>().Single();
        C.LineChart lineChart = plotArea.Elements<C.LineChart>().Single();
        var areaChart = new C.AreaChart(new C.Grouping { Val = grouping });
        foreach (C.LineChartSeries lineSeries in lineChart.Elements<C.LineChartSeries>()) {
            var areaSeries = new C.AreaChartSeries();
            foreach (OpenXmlElement child in lineSeries.ChildElements) {
                areaSeries.Append(child.CloneNode(true));
            }

            areaChart.Append(areaSeries);
        }

        foreach (C.AxisId axisId in lineChart.Elements<C.AxisId>()) {
            areaChart.Append((C.AxisId)axisId.CloneNode(true));
        }

        lineChart.InsertAfterSelf(areaChart);
        lineChart.Remove();
        PowerPointPackageFixture.WriteChartSpace(chart, chartSpace);
    }

    private static void ConvertSecondBarSeriesToLineChart(PowerPointChart chart) {
        C.ChartSpace chartSpace = OpenChartFixture(chart);
        C.PlotArea plotArea = chartSpace.Descendants<C.PlotArea>().Single();
        C.BarChart barChart = plotArea.Elements<C.BarChart>().Single();
        C.BarChartSeries barSeries = barChart.Elements<C.BarChartSeries>().Skip(1).Single();
        var lineChart = new C.LineChart(new C.Grouping { Val = C.GroupingValues.Standard });
        var lineSeries = new C.LineChartSeries();
        foreach (OpenXmlElement child in barSeries.ChildElements) {
            lineSeries.Append(child.CloneNode(true));
        }

        lineChart.Append(lineSeries);
        foreach (C.AxisId axisId in barChart.Elements<C.AxisId>()) {
            lineChart.Append((C.AxisId)axisId.CloneNode(true));
        }

        barSeries.Remove();
        barChart.InsertAfterSelf(lineChart);
        PowerPointPackageFixture.WriteChartSpace(chart, chartSpace);
    }

    private static void ConvertLineChartToRadarChart(PowerPointChart chart) {
        C.ChartSpace chartSpace = OpenChartFixture(chart);
        C.PlotArea plotArea = chartSpace.Descendants<C.PlotArea>().Single();
        C.LineChart lineChart = plotArea.Elements<C.LineChart>().Single();
        var radarChart = new C.RadarChart(new C.RadarStyle { Val = C.RadarStyleValues.Standard });
        foreach (C.LineChartSeries lineSeries in lineChart.Elements<C.LineChartSeries>()) {
            var radarSeries = new C.RadarChartSeries();
            foreach (OpenXmlElement child in lineSeries.ChildElements) {
                radarSeries.Append(child.CloneNode(true));
            }

            radarChart.Append(radarSeries);
        }

        foreach (C.AxisId axisId in lineChart.Elements<C.AxisId>()) {
            radarChart.Append((C.AxisId)axisId.CloneNode(true));
        }

        lineChart.InsertAfterSelf(radarChart);
        lineChart.Remove();
        PowerPointPackageFixture.WriteChartSpace(chart, chartSpace);
    }

    private static void MakeFirstBarSeriesCacheSparse(PowerPointChart chart) {
        C.ChartSpace chartSpace = OpenChartFixture(chart);
        C.BarChartSeries series = chartSpace.Descendants<C.BarChartSeries>().Single();
        C.StringCache categoryCache = series.GetFirstChild<C.CategoryAxisData>()!.Descendants<C.StringCache>().Single();
        C.NumberingCache valueCache = series.GetFirstChild<C.Values>()!.Descendants<C.NumberingCache>().Single();
        categoryCache.Elements<C.StringPoint>().Single(point => point.Index?.Value == 1U).Remove();
        valueCache.Elements<C.NumericPoint>().Single(point => point.Index?.Value == 1U).Remove();
        PowerPointPackageFixture.WriteChartSpace(chart, chartSpace);
    }

    private static void MakeFirstBarSeriesCacheEmpty(PowerPointChart chart) {
        C.ChartSpace chartSpace = OpenChartFixture(chart);
        C.BarChartSeries series = chartSpace.Descendants<C.BarChartSeries>().First();
        foreach (C.StringPoint point in series.GetFirstChild<C.CategoryAxisData>()!.Descendants<C.StringPoint>().ToList()) {
            point.Remove();
        }

        foreach (C.NumericPoint point in series.GetFirstChild<C.Values>()!.Descendants<C.NumericPoint>().ToList()) {
            point.Remove();
        }

        PowerPointPackageFixture.WriteChartSpace(chart, chartSpace);
    }

    private static void RemoveFirstScatterSeriesXValues(PowerPointChart chart) {
        C.ChartSpace chartSpace = OpenChartFixture(chart);
        C.ScatterChartSeries series = chartSpace.Descendants<C.ScatterChartSeries>().First();
        series.GetFirstChild<C.XValues>()?.Remove();
        PowerPointPackageFixture.WriteChartSpace(chart, chartSpace);
    }

    private static C.ChartSpace OpenChartFixture(PowerPointChart chart) =>
        PowerPointPackageFixture.ReadChartSpace(chart);

    private static double FindWordStartY(UglyToad.PdfPig.Content.Page page, string word) {
        var lines = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1));

        foreach (var line in lines) {
            var ordered = line.OrderBy(letter => letter.StartBaseLine.X).ToList();
            string text = string.Concat(ordered.Select(letter => letter.Value));
            int index = text.IndexOf(word, StringComparison.Ordinal);
            if (index >= 0) {
                return ordered[index].StartBaseLine.Y;
            }
        }

        throw new InvalidOperationException("Could not find word '" + word + "' in rendered PDF text.");
    }

    private static double FindWordStartX(UglyToad.PdfPig.Content.Page page, string word) {
        var lines = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1));

        foreach (var line in lines) {
            var ordered = line.OrderBy(letter => letter.StartBaseLine.X).ToList();
            string text = string.Concat(ordered.Select(letter => letter.Value));
            int index = text.IndexOf(word, StringComparison.Ordinal);
            if (index >= 0) {
                return ordered[index].StartBaseLine.X;
            }
        }

        throw new InvalidOperationException("Could not find word '" + word + "' in rendered PDF text.");
    }

    private static double AverageLetterFontSize(UglyToad.PdfPig.Content.Page page, string word) {
        var letters = page.Letters.ToList();
        string text = string.Join("", letters.Select(letter => letter.Value));
        int index = text.IndexOf(word, StringComparison.Ordinal);
        Assert.True(index >= 0, "Expected to find word '" + word + "' in PDF text '" + text + "'.");
        return letters.Skip(index).Take(word.Length).Average(letter => letter.FontSize);
    }

    private static void AssertRawPdfContainsAnyBaseFont(string rawPdf, params string[] fontNameParts) {
        Assert.True(
            // Embedded subsets carry a six-letter tag (ABCDEF+) before the font name.
            fontNameParts.Any(fontNamePart => System.Text.RegularExpressions.Regex.IsMatch(rawPdf,
                "/BaseFont /(?:[A-Z]{6}\\+)?" + System.Text.RegularExpressions.Regex.Escape(fontNamePart),
                System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant)),
            "Expected raw PDF to contain one of these BaseFont names: " + string.Join(", ", fontNameParts));
    }
}
