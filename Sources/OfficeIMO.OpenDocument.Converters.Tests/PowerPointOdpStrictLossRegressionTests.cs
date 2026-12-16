using System.Xml.Linq;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using A = DocumentFormat.OpenXml.Drawing;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class PowerPointOdpStrictLossRegressionTests {
    private static readonly XNamespace Draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
    private static readonly XNamespace Presentation = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0";
    private static readonly XNamespace Style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    private static readonly XNamespace Fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
    private static readonly XNamespace Table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";

    [Fact]
    public void HiddenOdpMasterBackgroundDoesNotBecomeSlideFill() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide();
        source.MasterPages[0].BackgroundColor = OfficeColor.Parse("#336699");
        source.Package.GetXml("content.xml").Descendants(Draw + "page").Single()
            .SetAttributeValue(Presentation + "background-visible", "false");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> result = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = result.Value;
        Assert.Null(converted.Slides[0].GetBackground().Color);
        AssertLoss(source, result, "slide-backgrounds");
    }

    [Fact]
    public void OdpGraphicPaddingIsReportedAsUnmappedAppearance() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide().AddRectangle(OdfTestGeometry.Cm(1, 1, 4, 3)).FillColor = OfficeColor.Parse("#336699");
        source.Package.GetXml("content.xml").Descendants(Style + "graphic-properties").Single()
            .SetAttributeValue(Fo + "padding-left", "0.2cm");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> result = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = result.Value;
        AssertLoss(source, result, "shape-appearance");
    }

    [Fact]
    public void SemiTransparentPowerPointSlideBackgroundIsNotMappedAsOpaque() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        source.AddSlide(PowerPointSlideLayoutType.Blank);
        var color = new A.RgbColorModelHex { Val = "336699" };
        color.Append(new A.Alpha { Val = 50000 });
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideParts.Single().Slide!.CommonSlideData!.Background =
            new Background(new BackgroundProperties(new A.SolidFill(color)));
        using PowerPointDocument loaded = fixture.Load();
        Assert.NotEqual((byte)255, loaded.Slides[0].GetBackground().Color!.Value.A);

        OdfConversionResult<OdpDocument> result = loaded.ConvertToOdpWithEvidence();
        Assert.Null(result.Value.Slides[0].BackgroundColor);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "slide-backgrounds" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => loaded.ConvertToOdpWithEvidence(
            new PowerPointOdpExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void OdpNoteTableIsReportedEvenWhenNotesContainNoPlainParagraph() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide();
        slide.GetOrCreateSpeakerNotes();
        source.Package.GetXml("content.xml").Descendants(Presentation + "notes").Single()
            .Add(new XElement(Table + "table", new XAttribute(Table + "name", "NoteTable")));
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> result = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = result.Value;
        AssertLoss(source, result, "speaker-notes");
    }

    [Fact]
    public void DescendingOdpLineReportsChangedGeometry() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide().AddLine(OfficeLength.Centimeters(5), OfficeLength.Centimeters(1),
            OfficeLength.Centimeters(1), OfficeLength.Centimeters(5));

        OdfConversionResult<PowerPointDocument> result = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = result.Value;
        AssertLoss(source, result, "shape-transforms");
    }

    [Fact]
    public void ExplicitOdpZIndexIsReportedWhenXmlOrderWouldChange() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide();
        slide.AddRectangle(OdfTestGeometry.Cm(1, 1, 4, 3));
        slide.AddRectangle(OdfTestGeometry.Cm(2, 2, 4, 3));
        XElement[] shapes = source.Package.GetXml("content.xml").Descendants(Draw + "rect").ToArray();
        shapes[0].SetAttributeValue(Draw + "z-index", "2");
        shapes[1].SetAttributeValue(Draw + "z-index", "1");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> result = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = result.Value;
        AssertLoss(source, result, "shapes");
    }

    [Fact]
    public void OdpAutomaticAdvanceWithoutTransitionStyleIsReported() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide();
        slide.BackgroundColor = OfficeColor.Parse("#336699");
        source.Package.GetXml("content.xml").Descendants(Style + "drawing-page-properties").Single()
            .SetAttributeValue(Presentation + "transition-change", "automatic");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> result = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = result.Value;
        AssertLoss(source, result, "slide-transitions");
    }

    private static void AssertLoss(OdpDocument source,
        OdfConversionResult<PowerPointDocument> result, string feature) {
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == feature &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }
}
