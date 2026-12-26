using System.Xml.Linq;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using A = DocumentFormat.OpenXml.Drawing;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class PowerPointOdpPresentationSemanticsTests {
    [Fact]
    public void PowerPointSectionsRemainExplicitLoss() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        source.AddSlide(PowerPointSlideLayoutType.Blank);
        source.AddSection("Results", startSlideIndex: 0);

        OdfConversionResult<OdpDocument> conversion = source.ConvertToOdpWithEvidence();
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "sections" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdpWithEvidence(
            new PowerPointOdpExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void AuthoredUnusedBlankLayoutMetadataAddsMasterLayoutLoss() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        source.AddSlide(PowerPointSlideLayoutType.Title);
        int before = source.ConvertToOdpWithEvidence().Report.Mappings
            .Where(mapping => mapping.Feature == "masters-layouts")
            .Sum(mapping => mapping.Count);
        using var fixture = new PowerPointPptxFixture(source);
        SlideLayout blank = fixture.Package.PresentationPart!.SlideMasterParts.First()
            .SlideLayoutParts.Select(part => part.SlideLayout!)
            .Single(layout => layout.Type?.Value == SlideLayoutValues.Blank);
        blank.CommonSlideData!.Name = "Authored unused blank layout";

        using PowerPointDocument loaded = fixture.Load();
        int after = loaded.ConvertToOdpWithEvidence().Report.Mappings
            .Where(mapping => mapping.Feature == "masters-layouts")
            .Sum(mapping => mapping.Count);
        Assert.True(after > before);
    }

    [Fact]
    public void AuthoredSelectedBlankLayoutMetadataIsExplicitLoss() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        source.AddSlide(PowerPointSlideLayoutType.Blank);
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideParts.First().SlideLayoutPart!
            .SlideLayout!.CommonSlideData!.Name = "Authored selected blank layout";

        using PowerPointDocument loaded = fixture.Load();
        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => loaded.ConvertToOdpWithEvidence(
            new PowerPointOdpExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void OdpSpeakerNoteFrameGeometryIsExplicitLoss() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide().GetOrCreateSpeakerNotes().AddParagraph("Presenter note");
        XNamespace presentation = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XNamespace svg = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
        XElement frame = source.Package.GetXml("content.xml").Descendants(presentation + "notes")
            .Descendants(draw + "frame").Single();
        frame.SetAttributeValue(svg + "x", "2cm");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "speaker-notes" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void OdpSpeakerNotesPageStyleIsExplicitLoss() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide().GetOrCreateSpeakerNotes().AddParagraph("Presenter note");
        XNamespace presentation = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        source.Package.GetXml("content.xml").Descendants(presentation + "notes").Single()
            .SetAttributeValue(draw + "style-name", "NotesPageStyle");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "speaker-notes" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void OdpSpeakerNotesInheritedDefaultFrameStyleIsExplicitLoss() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide().GetOrCreateSpeakerNotes().AddParagraph("Presenter note");
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        source.Package.GetXml("styles.xml").Root!.Element(office + "styles")!.Add(
            new XElement(style + "default-style", new XAttribute(style + "family", "graphic"),
                new XElement(style + "graphic-properties", new XAttribute(draw + "fill", "solid"),
                    new XAttribute(draw + "fill-color", "#336699"))));
        source.Package.MarkXmlDirty("styles.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "speaker-notes" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void OdpNonTextPresentationClassIsExplicitLoss() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide().AddRectangle(OdfTestGeometry.Cm(1, 1, 4, 2));
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XNamespace presentation = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0";
        source.Package.GetXml("content.xml").Descendants(draw + "rect").Single()
            .SetAttributeValue(presentation + "class", "graphic");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "placeholder-roles" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void OdpDefaultGraphicStyleMapsDirectSolidFill() {
        OdpDocument source = OdpDocument.Create();
        OdpRectangle rectangle = source.AddSlide().AddRectangle(OdfTestGeometry.Cm(1, 1, 4, 2));
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        source.Package.GetXml("styles.xml").Root!.Element(office + "styles")!.Add(
            new XElement(style + "default-style", new XAttribute(style + "family", "graphic"),
                new XElement(style + "graphic-properties", new XAttribute(draw + "fill", "solid"),
                    new XAttribute(draw + "fill-color", "#336699"))));
        source.Package.MarkXmlDirty("styles.xml");

        Assert.Equal("#336699", rectangle.FillColor?.ToString());
        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.NotNull(target.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single().FillColor);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "shape-appearance" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void TextBodyPictureEffectsAndTextGeometryHaveExplicitLoss() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointTextBox box = slide.AddTextBox("Inset text",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));
        box.TextMarginLeft = global::OfficeIMO.OfficeLength.Points(18);
        slide.AddTextShape(OfficePresetShapeType.Ellipse, "Oval text");
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        using var image = new MemoryStream(png, writable: false);
        slide.AddImage(image).Grayscale = true;

        OdfConversionResult<OdpDocument> conversion = source.ConvertToOdpWithEvidence();
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "shape-appearance" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "shape-geometry" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdpWithEvidence(
            new PowerPointOdpExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void UnusedAuthoredLayoutHasExplicitLoss() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        source.AddSlide(PowerPointSlideLayoutType.Blank);
        using var fixture = new PowerPointPptxFixture(source);
        var master = fixture.Package.PresentationPart!.SlideMasterParts.First();
        var used = fixture.Package.PresentationPart.SlideParts.Single().SlideLayoutPart;
        var unused = master.SlideLayoutParts.First(layout => !ReferenceEquals(layout, used));
        unused.SlideLayout!.CommonSlideData!.Background = new Background(new BackgroundProperties(
            new A.SolidFill(new A.RgbColorModelHex { Val = "336699" })));

        using PowerPointDocument loaded = fixture.Load();
        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => loaded.ConvertToOdpWithEvidence(
            new PowerPointOdpExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void UnusedLayoutPlaceholderGeometryHasExplicitLoss() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        source.AddSlide(PowerPointSlideLayoutType.Blank);
        using var fixture = new PowerPointPptxFixture(source);
        var master = fixture.Package.PresentationPart!.SlideMasterParts.First();
        var unused = master.SlideLayoutParts.First(layout => layout.SlideLayout!
            .CommonSlideData!.ShapeTree!.Elements<Shape>().Any());
        Shape placeholder = unused.SlideLayout!.CommonSlideData!.ShapeTree!.Elements<Shape>().First();
        A.Offset offset = placeholder.ShapeProperties!.GetFirstChild<A.Transform2D>()!.Offset!;
        offset.X = offset.X!.Value + 1000L;

        using PowerPointDocument loaded = fixture.Load();
        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);
    }

    [Fact]
    public void InheritedGraphicStrokeWidthReachesPowerPoint() {
        OdpDocument source = OdpDocument.Create();
        OdpRectangle rectangle = source.AddSlide().AddRectangle(OdfTestGeometry.Cm(1, 1, 5, 3));
        rectangle.StrokeColor = OfficeColor.Parse("#336699");
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace svg = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
        source.Package.GetXml("styles.xml").Root!.Element(office + "styles")!.Add(
            new XElement(style + "style", new XAttribute(style + "name", "WideStroke"),
                new XAttribute(style + "family", "graphic"),
                new XElement(style + "graphic-properties", new XAttribute(svg + "stroke-width", "3pt"))));
        XElement child = source.Package.GetXml("content.xml").Descendants(style + "style")
            .Single(item => (string?)item.Attribute(style + "family") == "graphic");
        child.SetAttributeValue(style + "parent-style-name", "WideStroke");
        source.Package.MarkXmlDirty("styles.xml");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Equal(3, Assert.Single(target.Slides[0].Shapes.OfType<PowerPointAutoShape>()).StrokeWidth?.ToPoints());
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "shape-appearance");
    }

    [Fact]
    public void InheritedSlideOpacityWithoutFillHasExplicitLoss() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide();
        source.MasterPages[0].BackgroundColor = OfficeColor.Parse("#336699");
        slide.BackgroundColor = OfficeColor.Parse("#CC5500");
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        source.Package.GetXml("styles.xml").Root!.Element(office + "styles")!.Add(
            new XElement(style + "style", new XAttribute(style + "name", "FadedSlide"),
                new XAttribute(style + "family", "drawing-page"),
                new XElement(style + "drawing-page-properties", new XAttribute(draw + "opacity", "50%"))));
        XElement child = source.Package.GetXml("content.xml").Descendants(style + "style")
            .Single(item => (string?)item.Attribute(style + "family") == "drawing-page");
        child.SetAttributeValue(style + "parent-style-name", "FadedSlide");
        child.Element(style + "drawing-page-properties")!.Remove();
        source.Package.MarkXmlDirty("styles.xml");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "slide-backgrounds" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void RawOdpCustomShapeHasExplicitLoss() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide();
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        source.Package.GetXml("content.xml").Descendants(draw + "page").Single()
            .Add(new XElement(draw + "custom-shape", new XAttribute(draw + "name", "Star")));
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "shapes" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void GradientMasterWithStaleSolidColorDoesNotProjectColor() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide();
        source.MasterPages[0].BackgroundColor = OfficeColor.Parse("#336699");
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XElement properties = source.Package.GetXml("styles.xml")
            .Descendants(style + "drawing-page-properties").Single();
        properties.SetAttributeValue(draw + "fill", "gradient");
        source.Package.MarkXmlDirty("styles.xml");

        Assert.Null(source.MasterPages[0].BackgroundColor);
        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Null(target.Slides[0].GetBackground().Color);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);
    }

    [Fact]
    public void DefaultNoFillDoesNotSuppressSolidMasterBackground() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide();
        source.MasterPages[0].BackgroundColor = OfficeColor.Parse("#336699");
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        source.Package.GetXml("styles.xml").Root!.Element(office + "styles")!.Add(
            new XElement(style + "default-style", new XAttribute(style + "family", "drawing-page"),
                new XElement(style + "drawing-page-properties", new XAttribute(draw + "fill", "none"))));
        source.Package.MarkXmlDirty("styles.xml");

        using PowerPointDocument target = source.ConvertToPowerPointWithEvidence().Value;
        Assert.Equal("336699", target.Slides[0].GetBackground().Color?.ToRgbHex());

        slide.BackgroundColor = null;
        XElement page = source.Package.GetXml("content.xml").Descendants(draw + "page").Single();
        page.SetAttributeValue(OdfNamespaces.Presentation + "background-visible", "false");
        source.Package.MarkXmlDirty("content.xml");
        using PowerPointDocument suppressed = source.ConvertToPowerPointWithEvidence().Value;
        Assert.Null(suppressed.Slides[0].GetBackground().Color);
    }

    [Fact]
    public void InheritedOdpGradientStylesAreReportedForMasterAndShape() {
        OdpDocument source = OdpDocument.Create();
        OdpRectangle rectangle = source.AddSlide().AddRectangle(OdfTestGeometry.Cm(1, 1, 5, 3));
        source.MasterPages[0].BackgroundColor = OfficeColor.Parse("#336699");
        rectangle.FillColor = OfficeColor.Parse("#CC5500");
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XDocument styles = source.Package.GetXml("styles.xml");
        XElement named = styles.Root!.Element(office + "styles")!;
        named.Add(new XElement(style + "style",
            new XAttribute(style + "name", "GradientMaster"), new XAttribute(style + "family", "drawing-page"),
            new XElement(style + "drawing-page-properties", new XAttribute(draw + "fill", "gradient"))));
        named.Add(new XElement(style + "style",
            new XAttribute(style + "name", "GradientShape"), new XAttribute(style + "family", "graphic"),
            new XElement(style + "graphic-properties", new XAttribute(draw + "fill", "gradient"))));
        XElement masterStyle = styles.Descendants(style + "style").Single(item =>
            (string?)item.Attribute(style + "family") == "drawing-page" &&
            (string?)item.Attribute(style + "name") != "GradientMaster");
        masterStyle.SetAttributeValue(style + "parent-style-name", "GradientMaster");
        masterStyle.Element(style + "drawing-page-properties")!.Remove();
        XDocument content = source.Package.GetXml("content.xml");
        XElement shapeStyle = content.Descendants(style + "style").Single(item =>
            (string?)item.Attribute(style + "family") == "graphic");
        shapeStyle.SetAttributeValue(style + "parent-style-name", "GradientShape");
        shapeStyle.Element(style + "graphic-properties")!.Remove();
        source.Package.MarkXmlDirty("styles.xml");
        source.Package.MarkXmlDirty("content.xml");

        Assert.Null(source.MasterPages[0].BackgroundColor);
        Assert.Null(rectangle.FillColor);
        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Null(target.Slides[0].GetBackground().Color);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "shape-appearance" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void SolidChildMasterDoesNotInheritInactiveGradientMetadata() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide();
        source.MasterPages[0].BackgroundColor = OfficeColor.Parse("#336699");
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XDocument styles = source.Package.GetXml("styles.xml");
        styles.Root!.Element(office + "styles")!.Add(new XElement(style + "style",
            new XAttribute(style + "name", "ParentGradient"),
            new XAttribute(style + "family", "drawing-page"),
            new XElement(style + "drawing-page-properties",
                new XAttribute(draw + "fill", "gradient"),
                new XAttribute(draw + "fill-gradient-name", "UnusedGradient"))));
        XElement child = styles.Descendants(style + "style").Single(item =>
            (string?)item.Attribute(style + "family") == "drawing-page" &&
            (string?)item.Attribute(style + "name") != "ParentGradient");
        child.SetAttributeValue(style + "parent-style-name", "ParentGradient");
        source.Package.MarkXmlDirty("styles.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Equal("336699", target.Slides[0].GetBackground().Color?.ToRgbHex());
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts");
    }

    [Fact]
    public void EmptyMasterAndLayoutDoNotTriggerStrictLoss() {
        using PowerPointDocument powerPoint = OdpDocument.Create().ToPowerPoint();
        powerPoint.AddSlide(PowerPointSlideLayoutType.Blank);
        OdfConversionResult<OdpDocument> fromPowerPoint = powerPoint.ConvertToOdpWithEvidence();
        Assert.DoesNotContain(fromPowerPoint.Report.Mappings, mapping => mapping.Feature == "masters-layouts");
        Assert.False(fromPowerPoint.Report.HasLoss, string.Join(", ", fromPowerPoint.Report.Mappings
            .Where(mapping => mapping.Status != OdfConversionMappingStatus.Converted)
            .Select(mapping => mapping.Feature + ":" + mapping.Count)));
        OdpDocument strictOdp = powerPoint.ConvertToOdpWithEvidence(
            new PowerPointOdpExportOptions { LossPolicy = OfficeLossPolicy.Fail }).Value;
        Assert.Single(strictOdp.Slides);

        OdpDocument odf = OdpDocument.Create();
        odf.AddSlide();
        OdfConversionResult<PowerPointDocument> fromOdp = odf.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = fromOdp.Value;
        Assert.DoesNotContain(fromOdp.Report.Mappings, mapping => mapping.Feature == "masters-layouts");
        using PowerPointDocument strictPowerPoint = odf.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }).Value;
        Assert.Single(strictPowerPoint.Slides);
    }

    [Fact]
    public void ThemeMasterBackgroundReportsLostInheritance() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideMasterParts.First().SlideMaster!
            .CommonSlideData!.Background = new Background(new BackgroundProperties(
                new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 })));
        using PowerPointDocument loaded = fixture.Load();
        loaded.AddSlide(PowerPointSlideLayoutType.Blank);

        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => loaded.ConvertToOdpWithEvidence(
            new PowerPointOdpExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void MasterTextStylesReportInheritedFormattingLoss() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideMasterParts.First().SlideMaster!.TextStyles!
            .ChildElements.First().Append(new A.Level1ParagraphProperties(
                new A.DefaultRunProperties { Bold = true }));
        using PowerPointDocument loaded = fixture.Load();
        loaded.AddSlide(PowerPointSlideLayoutType.Blank)
            .AddTextBox("Inherited text",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));

        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);
    }

    [Fact]
    public void EmptyMasterTextStyleContainersDoNotReportLossForOrdinaryText() {
        using PowerPointDocument source = OdpDocument.Create().ToPowerPoint();
        source.AddSlide(PowerPointSlideLayoutType.Blank)
            .AddTextBox("Ordinary text",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));

        OdfConversionResult<OdpDocument> conversion = source.ConvertToOdpWithEvidence();
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts");
    }

    [Fact]
    public void OdpGradientMasterBackgroundReportsUnsupportedInheritance() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide();
        source.MasterPages[0].BackgroundColor = OfficeColor.Parse("#336699");
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XDocument styles = source.Package.GetXml("styles.xml");
        XElement properties = styles.Descendants(style + "drawing-page-properties").Single();
        properties.SetAttributeValue(draw + "fill", "gradient");
        properties.SetAttributeValue(draw + "fill-color", null);
        properties.SetAttributeValue(draw + "fill-gradient-name", "BackgroundGradient");
        styles.Root!.Element(office + "styles")!.Add(new XElement(draw + "gradient",
            new XAttribute(draw + "name", "BackgroundGradient"),
            new XAttribute(draw + "style", "linear"),
            new XAttribute(draw + "start-color", "#336699"),
            new XAttribute(draw + "end-color", "#99CCFF")));
        source.Package.MarkXmlDirty("styles.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void MasterBackgroundAndDistinctLayoutsSurviveOdpReopen() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideMasterParts.First().SlideMaster!
            .CommonSlideData!.Background = new Background(new BackgroundProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = "336699" })));
        using PowerPointDocument loaded = fixture.Load();
        loaded.AddSlide(PowerPointSlideLayoutType.Title);
        PowerPointSlide overrideSlide = loaded.AddSlide(PowerPointSlideLayoutType.Blank);
        overrideSlide.BackgroundColor = OfficeColor.Parse("CC5500");

        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        OdpDocument reopened = OdpDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        Assert.Single(reopened.MasterPages);
        Assert.Equal(2, reopened.Layouts.Count);
        Assert.Equal(reopened.Slides[0].MasterPageName, reopened.Slides[1].MasterPageName);
        Assert.NotEqual(reopened.Slides[0].LayoutName, reopened.Slides[1].LayoutName);
        Assert.Equal("#336699", reopened.MasterPages[0].BackgroundColor?.ToString());
        Assert.Null(reopened.Slides[0].BackgroundColor);
        Assert.Equal("#CC5500", reopened.Slides[1].BackgroundColor?.ToString());
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "master-associations" &&
            mapping.Status == OdfConversionMappingStatus.Converted && mapping.Count == 2);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "layout-associations" &&
            mapping.Status == OdfConversionMappingStatus.Converted && mapping.Count == 2);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);

        OdfConversionResult<PowerPointDocument> back = reopened.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = back.Value;
        using PowerPointDocument reopenedPowerPoint = PowerPointDocument.Load(new MemoryStream(converted.ToBytes()));
        Assert.Equal("336699", reopenedPowerPoint.Slides[0].GetBackground().Color?.ToRgbHex());
        Assert.Equal("CC5500", reopenedPowerPoint.Slides[1].GetBackground().Color?.ToRgbHex());
    }

    [Fact]
    public void TitleAndBodyPlaceholderRolesSurviveOdpAndPowerPointReopen() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointSlide slide = source.AddSlide();
        PowerPointTextBox title = slide.AddTextBox("Quarterly results",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(40));
        title.PlaceholderType = PowerPointPlaceholderType.Title;
        PowerPointTextBox body = slide.AddTextBox("Revenue grew",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(75),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(80));
        body.PlaceholderType = PowerPointPlaceholderType.Body;

        OdfConversionResult<OdpDocument> toOdp = source.ConvertToOdpWithEvidence();
        Assert.Contains(toOdp.Report.Mappings, mapping => mapping.Feature == "placeholder-roles" &&
            mapping.Status == OdfConversionMappingStatus.Converted && mapping.Count == 2);
        OdpDocument reopenedOdp = OdpDocument.Load(new MemoryStream(toOdp.Value.ToBytes()));
        Assert.True(reopenedOdp.Validate().IsValid);
        Assert.Equal(new[] { "title", "outline" }, reopenedOdp.Slides[0].Shapes
            .OfType<OdpTextBox>().Select(box => box.PresentationClass));

        OdfConversionResult<PowerPointDocument> toPowerPoint = reopenedOdp.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = toPowerPoint.Value;
        Assert.Contains(toPowerPoint.Report.Mappings, mapping => mapping.Feature == "placeholder-roles" &&
            mapping.Status == OdfConversionMappingStatus.Converted && mapping.Count == 2);
        using PowerPointDocument reopenedPowerPoint = PowerPointDocument.Load(new MemoryStream(converted.ToBytes()));
        Assert.Equal(new PowerPointPlaceholderType?[] { PowerPointPlaceholderType.Title, PowerPointPlaceholderType.Body },
            reopenedPowerPoint.Slides[0].TextBoxes.Select(box => box.PlaceholderType));
    }

    [Fact]
    public void UnsupportedOdpPresentationClassIsExplicitLoss() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide().AddTextBox(OdfTestGeometry.Cm(1, 1, 8, 2), "Chart title")
            .PresentationClass = "chart";

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "placeholder-roles" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void UnsupportedSlideOverrideDoesNotExposeMappedMasterColor() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideMasterParts.First().SlideMaster!
            .CommonSlideData!.Background = new Background(new BackgroundProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = "336699" })));
        using PowerPointDocument loaded = fixture.Load();
        loaded.AddSlide(PowerPointSlideLayoutType.Blank).BackgroundGradient(OfficeColor.Parse("FF0000"), OfficeColor.Parse("0000FF"));

        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        OdpDocument reopened = OdpDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        Assert.Equal("#336699", reopened.MasterPages[0].BackgroundColor?.ToString());
        Assert.Contains(reopened.Package.GetXml("content.xml").Descendants(style + "drawing-page-properties"),
            properties => (string?)properties.Attribute(draw + "fill") == "none");
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "slide-backgrounds" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void OdpGradientSlideBackgroundIsExplicitLossWithoutMasterFallback() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide();
        source.MasterPages[0].BackgroundColor = OfficeColor.Parse("#336699");
        slide.BackgroundColor = OfficeColor.Parse("#CC5500");
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XElement properties = source.Package.GetXml("content.xml")
            .Descendants(style + "drawing-page-properties").Single();
        properties.SetAttributeValue(draw + "fill", "gradient");
        properties.SetAttributeValue(draw + "fill-color", null);
        properties.SetAttributeValue(draw + "fill-gradient-name", "Gradient1");
        source.Package.MarkXmlDirty("content.xml");

        Assert.Null(slide.BackgroundColor);
        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Null(target.Slides[0].GetBackground().Color);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "slide-backgrounds" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void AbsentPlaceholderTypeUsesObjectRole() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointTextBox box = source.AddSlide(PowerPointSlideLayoutType.Blank)
            .AddTextBox("Object",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));
        box.PlaceholderType = PowerPointPlaceholderType.Object;
        using var fixture = new PowerPointPptxFixture(source);
        PlaceholderShape placeholder = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<PlaceholderShape>().Single();
        placeholder.Type = null;

        using PowerPointDocument loaded = fixture.Load();
        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        Assert.Equal("object", Assert.Single(conversion.Value.Slides[0].Shapes.OfType<OdpTextBox>()).PresentationClass);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "placeholder-roles" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void MasterBackgroundEffectsAreReportedInsteadOfMappedAsPlainColor() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideMasterParts.First().SlideMaster!
            .CommonSlideData!.Background = new Background(new BackgroundProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = "336699" }), new A.EffectList()));
        using PowerPointDocument loaded = fixture.Load();
        loaded.AddSlide(PowerPointSlideLayoutType.Blank);

        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        Assert.Null(conversion.Value.MasterPages[0].BackgroundColor);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "masters-layouts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated);
    }

    [Fact]
    public void ThemeShapeFillAndTableStyleAreExplicitLoss() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50));
        slide.AddTable(1,1);
        using var fixture = new PowerPointPptxFixture(source);
        ShapeProperties shapeProperties = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<ShapeProperties>().Single();
        shapeProperties.RemoveAllChildren<A.SolidFill>();
        shapeProperties.Append(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }));

        using PowerPointDocument loaded = fixture.Load();
        OdfConversionResult<OdpDocument> conversion = loaded.ConvertToOdpWithEvidence();
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "shape-appearance" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "table-appearance" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => loaded.ConvertToOdpWithEvidence(
            new PowerPointOdpExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void OdpTableCellStyleIsExplicitLoss() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide().AddTable(OdfTestGeometry.Cm(1, 1, 8, 3), 1, 1);
        XNamespace table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
        XElement cell = source.Package.GetXml("content.xml").Descendants(table + "table-cell").Single();
        cell.SetAttributeValue(table + "style-name", "CellStyle");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "table-appearance" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void OdpGradientShapeDoesNotProjectStaleSolidColor() {
        OdpDocument source = OdpDocument.Create();
        OdpRectangle rectangle = source.AddSlide().AddRectangle(OdfTestGeometry.Cm(1, 1, 5, 3));
        rectangle.FillColor = OfficeColor.Parse("#336699");
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XElement properties = source.Package.GetXml("content.xml")
            .Descendants(style + "graphic-properties").Single();
        properties.SetAttributeValue(draw + "fill", "gradient");
        properties.SetAttributeValue(draw + "fill-gradient-name", "Gradient1");
        source.Package.MarkXmlDirty("content.xml");

        Assert.Null(rectangle.FillColor);
        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Null(target.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single().FillColor);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "shape-appearance" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void ShapesWithoutFillStayEmptyAndGradientsKeepAColor() {
        using PowerPointDocument powerPoint = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointSlide slide = powerPoint.AddSlide(PowerPointSlideLayoutType.Blank);
        for (int index = 0; index < 2; index++)
            slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20 + 60 * index), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(powerPoint);
        ShapeProperties[] properties = fixture.Package.PresentationPart!.SlideParts.First().Slide!.Descendants<ShapeProperties>().ToArray();
        foreach (ShapeProperties item in properties) item.RemoveAllChildren<A.SolidFill>();
        properties[0].Append(new A.NoFill());
        properties[1].Append(new A.GradientFill(new A.GradientStopList(
            new A.GradientStop(new A.RgbColorModelHex { Val = "112233" }) { Position = 0 }, new A.GradientStop(new A.RgbColorModelHex { Val = "445566" }) { Position = 100000 })));

        using PowerPointDocument loaded = fixture.Load();
        OdfConversionResult<OdpDocument> fromPowerPoint = loaded.ConvertToOdpWithEvidence();
        // Only the gradient is reported.
        Assert.Equal(1, Assert.Single(fromPowerPoint.Report.Mappings, mapping => mapping.Feature == "shape-appearance").Count);
        OdpShape[] shapes = fromPowerPoint.Value.Slides[0].Shapes.ToArray();
        Assert.Equal("none", shapes[0].ReadGraphicProperty(OdfNamespaces.Draw + "fill"));
        Assert.Equal("none", shapes[0].ReadGraphicProperty(OdfNamespaces.Draw + "stroke"));
        Assert.Equal(OfficeColor.FromRgb(0x11, 0x22, 0x33), shapes[1].FillColor);

        OdfConversionResult<PowerPointDocument> back = fromPowerPoint.Value.ConvertToPowerPointWithEvidence();
        using PowerPointDocument converted = back.Value;
        Assert.DoesNotContain(back.Report.Mappings, mapping => mapping.Feature == "shape-appearance");
        Assert.Null(converted.Slides[0].Shapes[0].FillColor);
    }
}
