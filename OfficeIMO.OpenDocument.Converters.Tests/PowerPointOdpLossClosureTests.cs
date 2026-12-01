using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using A = DocumentFormat.OpenXml.Drawing;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class PowerPointOdpLossClosureTests {
    [Fact]
    public void DirectEastAsianFontIsReportedBeforeStrictConversion() {
        using PowerPointDocument source = CreatePowerPoint();
        source.Slides[0].AddTextBox("Text",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));
        using var fixture = new PowerPointPptxFixture(source);
        A.Run run = fixture.Package.PresentationPart!.SlideParts.Single()
            .Slide!.Descendants<A.Run>().Single();
        run.RunProperties = new A.RunProperties(new A.EastAsianFont { Typeface = "Noto Sans CJK JP" });

        using PowerPointDocument loaded = fixture.Load();
        AssertPowerPointLoss(loaded, "text-typography");
    }

    [Fact]
    public void LatinFontMetadataBeyondTypefaceIsReported() {
        using PowerPointDocument source = CreatePowerPoint();
        source.Slides[0].AddTextBox("Text",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));
        using var fixture = new PowerPointPptxFixture(source);
        A.Run run = fixture.Package.PresentationPart!.SlideParts.Single()
            .Slide!.Descendants<A.Run>().Single();
        run.RunProperties = new A.RunProperties(new A.LatinFont {
            Typeface = "Arial", Panose = "020B0604020202020204"
        });

        using PowerPointDocument loaded = fixture.Load();
        AssertPowerPointLoss(loaded, "text-typography");
    }

    [Fact]
    public void PresentationDefaultTextStyleIsReported() {
        using PowerPointDocument source = CreatePowerPoint();
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.Presentation!.DefaultTextStyle =
            new DefaultTextStyle(new A.Level1ParagraphProperties { LeftMargin = 914400 });

        using PowerPointDocument loaded = fixture.Load();
        AssertPowerPointLoss(loaded, "presentation-settings");
    }

    [Fact]
    public void PictureBulletIsReportedBeforeStrictConversion() {
        using PowerPointDocument source = CreatePowerPoint();
        source.Slides[0].AddTextBox("Item",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));
        using var fixture = new PowerPointPptxFixture(source);
        A.Paragraph paragraph = fixture.Package.PresentationPart!.SlideParts.Single()
            .Slide!.Descendants<A.Paragraph>().Single();
        paragraph.ParagraphProperties = new A.ParagraphProperties(
            new A.PictureBullet(new A.Blip { Embed = "rId999" }));

        using PowerPointDocument loaded = fixture.Load();
        AssertPowerPointLoss(loaded, "paragraph-layout");
    }

    [Fact]
    public void PlainNotesDrawingIsReportedBeforeStrictConversion() {
        using PowerPointDocument source = CreatePowerPoint();
        source.Slides[0].Notes.Text = "Speaker note";
        source.Slides[0].AddRectangle(OfficeIMO.OfficeLength.Centimeters(1), OfficeIMO.OfficeLength.Centimeters(1), OfficeIMO.OfficeLength.Centimeters(2), OfficeIMO.OfficeLength.Centimeters(1));
        using var fixture = new PowerPointPptxFixture(source);
        var slidePart = fixture.Package.PresentationPart!.SlideParts.Single();
        Shape drawing = slidePart.Slide!.Descendants<Shape>().Single();
        slidePart.NotesSlidePart!.NotesSlide!.CommonSlideData!.ShapeTree!
            .Append((Shape)drawing.CloneNode(true));

        using PowerPointDocument loaded = fixture.Load();
        AssertPowerPointLoss(loaded, "notes-slide-appearance");
    }

    [Fact]
    public void NotesConnectorIsReportedBeforeStrictConversion() {
        using PowerPointDocument source = CreatePowerPoint();
        source.Slides[0].Notes.Text = "Speaker note";
        using var fixture = new PowerPointPptxFixture(source);
        var slidePart = fixture.Package.PresentationPart!.SlideParts.Single();
        slidePart.NotesSlidePart!.NotesSlide!.CommonSlideData!.ShapeTree!
            .Append(new ConnectionShape(
                new NonVisualConnectionShapeProperties(
                    new NonVisualDrawingProperties { Id = 200, Name = "Note connector" },
                    new NonVisualConnectorShapeDrawingProperties(),
                    new ApplicationNonVisualDrawingProperties()),
                new ShapeProperties(new A.PresetGeometry(new A.AdjustValueList()) {
                    Preset = A.ShapeTypeValues.Line
                })));

        using PowerPointDocument loaded = fixture.Load();
        AssertPowerPointLoss(loaded, "notes-slide-appearance");
    }

    [Fact]
    public void UnusedSolidOdpMasterBackgroundIsReported() {
        OdpPresentation source = OdpPresentation.Create();
        OdpSlide slide = source.AddSlide();
        source.MasterPages[0].BackgroundColor = OdfColor.Parse("#336699");
        slide.MasterPageName = null;

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.ForFeature("masters-layouts"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new PowerPointOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss }));
    }

    [Fact]
    public void MalformedUnusedOdpMasterColorRemainsReportedWithoutThrowing() {
        OdpPresentation source = OdpPresentation.Create();
        OdpSlide slide = source.AddSlide();
        source.MasterPages[0].BackgroundColor = OdfColor.Parse("#336699");
        slide.MasterPageName = null;
        var styles = source.Package.GetXml("styles.xml");
        styles.Descendants(OdfNamespaces.Style + "drawing-page-properties").Single()
            .SetAttributeValue(OdfNamespaces.Draw + "fill-color", "invalid");
        source.Package.MarkXmlDirty("styles.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.ForFeature("masters-layouts"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Approximated);
    }

    [Fact]
    public void SolidOdpFillWithTransparencyGradientIsReported() {
        OdpPresentation source = OdpPresentation.Create();
        OdpRectangle rectangle = source.AddSlide().AddRectangle(OdfRect.FromCentimeters(1, 1, 3, 2));
        rectangle.FillColor = OdfColor.Parse("#336699");
        string styleName = (string)rectangle.Element.Attribute(OdfNamespaces.Draw + "style-name")!;
        var style = source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Style + "style")
            .Single(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == styleName);
        style.Element(OdfNamespaces.Style + "graphic-properties")!
            .SetAttributeValue(OdfNamespaces.Draw + "fill-transparency-gradient-name", "Fade");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.ForFeature("shape-appearance"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    private static PowerPointDocument CreatePowerPoint() {
        PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        source.AddSlide(PowerPointSlideLayoutType.Blank);
        return source;
    }

    private static void AssertPowerPointLoss(PowerPointDocument source, string feature) {
        OdfConversionResult<OdpPresentation> conversion = source.ConvertToOpenDocumentWithEvidence();
        Assert.Contains(conversion.Report.ForFeature(feature), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOpenDocumentWithEvidence(
            new PowerPointOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss }));
    }
}
