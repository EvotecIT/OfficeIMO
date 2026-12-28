using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointGroupedTextLayoutTests {
    [Theory]
    [InlineData(-20D, 60D, 100D, 40D, false)]
    [InlineData(-50D, 20D, 40D, 160D, false)]
    [InlineData(-20D, 60D, 100D, 40D, true)]
    [InlineData(-50D, 20D, 40D, 160D, true)]
    public void RotatedGroupsAtSlideEdgeRetainTextAndPageSpaceClip(double x, double y, double width, double height, bool nested) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(220));
        var slide = presentation.AddSlide();
        var box = slide.AddTextBox("EDGE",global::OfficeIMO.OfficeLength.Points(x),global::OfficeIMO.OfficeLength.Points(y),global::OfficeIMO.OfficeLength.Points(width),global::OfficeIMO.OfficeLength.Points(height));
        box.FontFamily = "Helvetica";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(8);
        var bar = slide.AddRectangle(OfficeIMO.OfficeLength.Points(x), OfficeIMO.OfficeLength.Points(y), OfficeIMO.OfficeLength.Points(width), OfficeIMO.OfficeLength.Points(height));
        var group = slide.GroupShapes(new PowerPointShape[] { bar, box });
        if (nested) {
            group.HorizontalFlip = true;
            group = slide.GroupShapes(new PowerPointShape[] { group, slide.AddRectangle(OfficeIMO.OfficeLength.Points(x), OfficeIMO.OfficeLength.Points(y), OfficeIMO.OfficeLength.Points(width), OfficeIMO.OfficeLength.Points(height)) });
        }
        group.Rotation = 90;
        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = OfficeIMO.Pdf.PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal("EDGE", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)));
        string operators = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0 0 320 220 re W", operators, StringComparison.Ordinal);
    }

    [Fact]
    public void TextThatGrowsInARotatedGroupIsCutOffOnlyAtTheSlide() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320), OfficeIMO.OfficeLength.Points(220));
        var slide = presentation.AddSlide();
        var bounds = new OfficeIMO.OfficeRect(OfficeIMO.OfficeLength.Points(150), OfficeIMO.OfficeLength.Points(180), OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(20));
        var box = slide.AddTextBox("A\nB\nC\nD\nE\nF", bounds);
        box.TextAutoFit = PowerPointTextAutoFit.Shape;
        var group = slide.GroupShapes(new PowerPointShape[] { slide.AddRectangle(bounds.Left, bounds.Top, bounds.Width, bounds.Height), box });
        group.Rotation = 90;
        string operators = PdfOperatorSearchText.From(presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = OfficeIMO.Pdf.PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        // The group sets this clip on the page. Set again inside its rotation, it would cut the text.
        Assert.Equal(2, operators.Split(new[] { "0 0 320 220 re W" }, StringSplitOptions.None).Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void GroupLocalFontDiscoveryReportsMappedVisibleText(bool nested) {
        const string family = "OfficeIMO Missing Group Font 81C2";
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(220));
        var slide = presentation.AddSlide();
        var box = slide.AddTextBox("MAPPED",global::OfficeIMO.OfficeLength.Points(1000),global::OfficeIMO.OfficeLength.Points(1000),global::OfficeIMO.OfficeLength.Points(160),global::OfficeIMO.OfficeLength.Points(50));
        box.FontFamily = family;
        var group = slide.GroupShapes(new PowerPointShape[] { box, slide.AddRectangle(OfficeIMO.OfficeLength.Points(1000), OfficeIMO.OfficeLength.Points(1060), OfficeIMO.OfficeLength.Points(160), OfficeIMO.OfficeLength.Points(10)) });
        if (nested) group = slide.GroupShapes(new PowerPointShape[] { group, slide.AddRectangle(OfficeIMO.OfficeLength.Points(1000), OfficeIMO.OfficeLength.Points(1080), OfficeIMO.OfficeLength.Points(160), OfficeIMO.OfficeLength.Points(10)) });
        group.Left= OfficeIMO.OfficeLength.Points(40);
        group.Top= OfficeIMO.OfficeLength.Points(40);
        var result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = OfficeIMO.Pdf.PdfResourcePolicy.CreatePortableDeterministic() }
        });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        Assert.Equal("MAPPED", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)));
        Assert.Contains(result.Warnings, warning => warning.Code == "font-family-substitution"
            && warning.Details.TryGetValue("fontFamily", out string? value) && value == family);
    }

    [Theory]
    [InlineData(0.5D, 0.5D, false)]
    [InlineData(2D, 2D, false)]
    [InlineData(2D, 0.5D, false)]
    [InlineData(0.5D, 2D, true)]
    public void GroupedPdfAndSnapshotRetainMatchingTextPositionAndSize(double scaleX, double scaleY, bool nested) {
        var profile = new OfficeRenderingProfile("group-text", new OfficeFontFaceCollection().Add("Fixture",
            OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont()));
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(600),OfficeIMO.OfficeLength.Points(500));
        PowerPointSlide slide = presentation.AddSlide();
        var box = slide.AddTextBox("INK",global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(60));
        box.FontFamily = "Fixture";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(14);
        box.Paragraphs[0].Runs[0].Underline = true;
        var group = slide.GroupShapes(new PowerPointShape[] { box, slide.AddRectangle(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(110), OfficeIMO.OfficeLength.Points(200), OfficeIMO.OfficeLength.Points(10)) });
        if (nested) group = slide.GroupShapes(new PowerPointShape[] { group, slide.AddRectangle(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(130), OfficeIMO.OfficeLength.Points(200), OfficeIMO.OfficeLength.Points(10)) });
        var transform = group.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "grpSpPr").Child(OfficeXmlNamespaces.DrawingML, "xfrm");
        var extents = transform.Child(OfficeXmlNamespaces.DrawingML, "ext");
        var childExtents = transform.Child(OfficeXmlNamespaces.DrawingML, "chExt");
        extents.SetInt64Attribute("cx", (long)Math.Round(childExtents.Int64Attribute("cx")!.Value * scaleX));
        extents.SetInt64Attribute("cy", (long)Math.Round(childExtents.Int64Attribute("cy")!.Value * scaleY));
        slide.PartRef.MarkEdited();
        var imageOptions = new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg };
        imageOptions.RenderingProfile(profile);
        byte[] svg = slide.ToImage(imageOptions).Bytes;
        var snapshot = slide.CreateVisualSnapshot(imageOptions);
        var text = Assert.Single(snapshot.TextSpans, span => span.Text == "INK");
        var result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions().RenderingProfile(profile));
        byte[] bytes = result.ToBytes();
        var canonicalPage = OfficeIMO.Pdf.PdfReadDocument.Open(bytes).Pages[0];
        var expectedText = Assert.Single(canonicalPage.GetTextSpans(), span => span.Text == "INK");
        Assert.Equal(expectedText.X, text.X, 3);
        Assert.Equal(expectedText.Y, text.Y, 3);
        Assert.Equal(expectedText.FontSize, text.FontSize, 3);
        Assert.Equal(expectedText.Advance, text.Advance, 3);
        Assert.Equal(expectedText.RotationDegrees, text.RotationDegrees, 3);
        Assert.Equal("svg", System.Xml.Linq.XDocument.Parse(System.Text.Encoding.UTF8.GetString(svg)).Root!.Name.LocalName);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var page = pdf.GetPage(1);
        var letters = page.Letters;
        Assert.Equal("INK", string.Concat(letters.Select(letter => letter.Value)));
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "text-box-overflow");
    }

    [Theory]
    [InlineData(30D, false, false)]
    [InlineData(0D, true, false)]
    [InlineData(0D, false, true)]
    [InlineData(45D, true, true)]
    public void GroupTransformsPreserveSearchableGlyphGeometry(double rotation, bool horizontalFlip, bool verticalFlip) {
        var profile = new OfficeRenderingProfile("group-transform", new OfficeFontFaceCollection().Add("Fixture",
            OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont()));
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(220));
        var slide = presentation.AddSlide();
        var box = slide.AddTextBox("TRANSFORM",global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(60));
        box.FontFamily = "Fixture";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(14);
        box.Paragraphs[0].Runs[0].Hyperlink("https://officeimo.net/group");
        var group = slide.GroupShapes(new PowerPointShape[] { box, slide.AddRectangle(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(110), OfficeIMO.OfficeLength.Points(200), OfficeIMO.OfficeLength.Points(10)) });
        var options = new PowerPointPdfExportOptions().RenderingProfile(profile);
        using var before = UglyToad.PdfPig.PdfDocument.Open(presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var original = before.GetPage(1).Letters[0];
        var transform = group.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "grpSpPr").Child(OfficeXmlNamespaces.DrawingML, "xfrm");
        transform.SetInt32Attribute("rot", (int)(rotation * 60000D));
        transform.SetBooleanAttribute("flipH", horizontalFlip);
        transform.SetBooleanAttribute("flipV", verticalFlip);
        slide.PartRef.MarkEdited();
        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var after = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var letters = after.GetPage(1).Letters;
        Assert.Equal("TRANSFORM", string.Concat(letters.Select(letter => letter.Value)));
        // A group that is mirrored downwards turns its text upside down. Text is never mirrored itself.
        var matrix = new OfficeImageFrameTransform(rotation, 140, 80, verticalFlip, verticalFlip).CreateDestinationTransform();
        OfficePoint expected = matrix.TransformPoint(new OfficePoint(original.StartBaseLine.X, 220 - original.StartBaseLine.Y));
        Assert.InRange(Math.Abs(expected.X - letters[0].StartBaseLine.X), 0D, 0.1D);
        Assert.InRange(Math.Abs(expected.Y - (220 - letters[0].StartBaseLine.Y)), 0D, 0.1D);
        Assert.Equal(new[] { "https://officeimo.net/group" }, OfficeIMO.Pdf.PdfInspector.Inspect(bytes).LinkUris);
    }
}
