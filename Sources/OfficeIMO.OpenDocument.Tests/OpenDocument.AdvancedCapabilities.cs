using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public sealed class OpenDocumentAdvancedCapabilityTests {
    private static readonly byte[] TinyPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");

    [Fact]
    public void AuthorsInspectsAcceptsAndRejectsTrackedParagraphChanges() {
        OdtDocument document = OdtDocument.Create();
        OdtParagraph removed = document.AddParagraph("Restore me");
        OdtTrackedChange deletion = document.DeleteParagraphTracked(removed, "Reviewer", new DateTimeOffset(2026, 7, 10, 8, 0, 0, TimeSpan.Zero));
        OdtTrackedChange insertion = document.AddTrackedParagraphInsertion("Keep me", "Author", new DateTimeOffset(2026, 7, 10, 9, 0, 0, TimeSpan.Zero));

        Assert.Equal(2, document.TrackedChanges.Count);
        Assert.Equal("Restore me", deletion.DeletedText);
        Assert.Single(document.ContentBlocks);
        Assert.Equal("Keep me", document.ContentBlocks[0].Paragraph!.Text);
        Assert.Contains(document.InspectFeatures().Findings, finding => finding.Name == "tracked-changes");

        Assert.True(document.RejectTrackedChange(deletion.Id));
        Assert.True(document.AcceptTrackedChange(insertion.Id));
        Assert.Empty(document.TrackedChanges);
        Assert.Equal(new[] { "Restore me", "Keep me" }, document.ContentBlocks.Select(block => block.Paragraph!.Text));

        OdtDocument reopened = OdtDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { "Restore me", "Keep me" }, reopened.ContentBlocks.Select(block => block.Paragraph!.Text));
        Assert.True(reopened.Validate().IsValid);
    }

    [Fact]
    public void AuthorsAndRoundTripsBasicPresentationAnimation() {
        OdpDocument presentation = OdpDocument.Create();
        OdpSlide slide = presentation.AddSlide("Animated");
        OdpRectangle shape = slide.AddRectangle(OdfTestGeometry.Cm(2, 2, 5, 3));
        OdpAnimation animation = slide.AddFadeInAnimation(shape, TimeSpan.FromSeconds(1.5));
        OdpEllipse laterShape = slide.AddEllipse(OdfTestGeometry.Cm(8, 2, 3, 3));

        Assert.NotNull(shape.XmlId);
        Assert.Throws<ArgumentException>(() => laterShape.XmlId = shape.XmlId);
        Assert.Equal(shape.XmlId, animation.TargetElement);
        Assert.Equal("opacity", animation.AttributeName);
        Assert.Equal(TimeSpan.FromSeconds(1.5), animation.Duration);
        Assert.Contains(presentation.InspectFeatures().Findings,
            finding => finding.Name == "presentation-animations" && finding.Support == OdfFeatureSupport.Editable);

        OdpDocument reopened = OdpDocument.Load(new MemoryStream(presentation.ToBytes()));
        OdpAnimation actual = Assert.Single(Assert.Single(reopened.Slides).Animations);
        Assert.Equal("0", actual.From);
        Assert.Equal("1", actual.To);
        Assert.True(reopened.Validate().IsValid);
    }

    [Fact]
    public void TrackedParagraphDeletionRejectsNestedTableContent() {
        OdtDocument document = OdtDocument.Create();
        OdtParagraph nested = document.AddTable(1, 1, "Nested").Cell(0, 0).Paragraphs[0];

        ArgumentException exception = Assert.Throws<ArgumentException>(() =>
            document.DeleteParagraphTracked(nested, "Reviewer"));

        Assert.Contains("top-level", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(document.TrackedChanges);
        Assert.True(document.Validate().IsValid);
    }

    [Fact]
    public void ProjectsPackageToFlatXmlAndBackWithEmbeddedImageBytes() {
        OdtDocument document = OdtDocument.Create();
        OdtParagraph paragraph = document.AddParagraph("Flat XML");
        paragraph.AddImage(TinyPng, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "pixel.png" });

        XDocument flat = document.ToFlatXml();
        Assert.Equal(OdfMediaTypes.Text, (string?)flat.Root!.Attribute(XName.Get("mimetype", "urn:oasis:names:tc:opendocument:xmlns:office:1.0")));
        Assert.Contains(flat.Descendants(), element => element.Name.LocalName == "binary-data");

        using var stream = new MemoryStream();
        document.Save(stream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
        stream.Position = 0;
        OdtDocument reopened = OdtDocument.Load(stream);
        Assert.Equal("Flat XML", reopened.ContentBlocks[0].Paragraph!.Text);
        Assert.Equal(TinyPng, Assert.Single(reopened.ContentBlocks[0].Paragraph!.Images).ToBytes());
        OdfValidationResult validation = reopened.Validate();
        Assert.True(validation.IsValid, string.Join(Environment.NewLine, validation.Diagnostics.Select(item => item.Id + ": " + item.Message)));
    }

    [Fact]
    public void FlatXmlRoundTripsHeaderImagesAndReportsThemAsRepresented() {
        OdtDocument document = OdtDocument.Create();
        OdtImage image = document.PageLayout.Header.AddParagraph("Logo").AddImage(TinyPng, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "header.png" });
        using var stream = new MemoryStream();

        OdfSaveReport save = document.Save(stream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });

        Assert.DoesNotContain(image.Path, save.LossyEntries);
        stream.Position = 0;
        OdtDocument reopened = OdtDocument.Load(stream);
        Assert.Equal(TinyPng, reopened.PageLayout.Header.Paragraphs.Single().Images.Single().ToBytes());
        Assert.True(reopened.Validate().IsValid);
    }

    [Fact]
    public void FlatXmlExportToleratesMissingOptionalSettingsPart() {
        OdtDocument document = OdtDocument.Create();
        document.AddParagraph("No settings");
        document.Package.RemoveEntry("settings.xml");
        using var stream = new MemoryStream();

        document.Save(stream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });

        stream.Position = 0;
        OdtDocument reopened = OdtDocument.Load(stream);
        Assert.Equal("No settings", reopened.Paragraphs.Single().Text);
        Assert.True(reopened.Validate().IsValid);
    }

    [Fact]
    public void FlatXmlRoundTripsAllThreeDocumentKinds() {
        OdtDocument text = OdtDocument.Create();
        text.AddParagraph("Text");
        OdsDocument sheet = OdsDocument.Create();
        sheet.AddSheet("Data").Cell(0, 0).Number(7D);
        OdpDocument slides = OdpDocument.Create();
        slides.AddSlide("One").AddTextBox(OdfTestGeometry.Cm(1, 1, 5, 2), "Slide");

        OdfDocument reopenedText = ReopenFlat(text);
        OdfDocument reopenedSheet = ReopenFlat(sheet);
        OdfDocument reopenedSlides = ReopenFlat(slides);

        Assert.IsType<OdtDocument>(reopenedText);
        Assert.IsType<OdsDocument>(reopenedSheet);
        Assert.IsType<OdpDocument>(reopenedSlides);
        Assert.True(reopenedText.Validate().IsValid);
        Assert.True(reopenedSheet.Validate().IsValid);
        Assert.True(reopenedSlides.Validate().IsValid);
    }

    [Fact]
    public void FlatXmlRestoresStylesScopedAutomaticStylesAndSourceVersion() {
        OdtDocument document = OdtDocument.Create();
        document.PageLayout.Margins.Left = OfficeLength.Centimeters(3.25);
        OdtParagraph header = document.PageLayout.Header.AddParagraph("Styled header");
        header.Bold = true;
        XDocument flat = document.ToFlatXml();
        flat.Root!.SetAttributeValue(OdfNamespaces.Office + "version", "1.3");
        using var stream = new MemoryStream();
        flat.Save(stream, SaveOptions.DisableFormatting);
        stream.Position = 0;

        OdtDocument reopened = OdtDocument.Load(stream);

        Assert.Equal(OdfVersion.V1_3, reopened.Version);
        Assert.Equal(OfficeLength.Centimeters(3.25), reopened.PageLayout.Margins.Left);
        Assert.True(reopened.PageLayout.Header.Paragraphs.Single().Bold);
        Assert.True(reopened.Validate().IsValid);
    }

    [Fact]
    public void FlatXmlPartitionsReverseOrderedFieldDataStylesThroughTypedReferences() {
        const int styleCount = 3_000;
        var source = OdtDocument.Create();
        XElement header = source.PageLayout.Header.AddParagraph().Element;
        for (int index = 0; index < styleCount; index++) header.Add(new XElement(OdfNamespaces.Text + "date",
            new XAttribute(OdfNamespaces.Style + "data-style-name", "format-" + index), "cache"));
        XDocument flat = source.ToFlatXml();
        XElement automatic = flat.Root!.Element(OdfNamespaces.Office + "automatic-styles")!;
        for (int index = styleCount - 1; index >= 0; index--) {
            var style = new XElement(OdfNamespaces.Number + "date-style",
                new XAttribute(OdfNamespaces.Style + "name", "format-" + index),
                new XElement(OdfNamespaces.Number + "year"));
            automatic.Add(style);
        }
        // Native field bindings may reference automatic data styles. Conditional
        // map targets and parent style bindings must instead reference common styles.
        using var stream = new MemoryStream();
        flat.Save(stream, SaveOptions.DisableFormatting);
        stream.Position = 0;

        OdtDocument reopened = OdtDocument.Load(stream);

        XElement stylesAutomatic = reopened.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "automatic-styles")!;
        Assert.Equal(styleCount, stylesAutomatic.Elements(OdfNamespaces.Number + "date-style")
            .Count(style => ((string?)style.Attribute(OdfNamespaces.Style + "name"))?.StartsWith("format-", StringComparison.Ordinal) == true));
    }

    [Fact]
    public void FlatXmlSaveReportsPackageOnlyContentAsLossy() {
        OdtDocument document = OdtDocument.Create();
        document.AddParagraph("Flat projection");
        document.Package.AddOrReplaceEntry("Thumbnails/thumbnail.png", TinyPng, "image/png");
        using var output = new MemoryStream();

        OfficeConversionException refused = Assert.Throws<OfficeConversionException>(() =>
            document.Save(output, new OdfSaveOptions { Format = OdfFileFormat.FlatXml }));
        Assert.Contains("Thumbnails/thumbnail.png", Assert.IsType<OdfSaveReport>(refused.Report).LossyEntries);
        Assert.Equal(0, output.Length);

        OdfSaveReport save = document.Save(output, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });

        Assert.True(save.HasLoss);
        Assert.ThrowsAny<InvalidOperationException>(() => save.ThrowIfLoss());
        Assert.Contains("Thumbnails/thumbnail.png", save.LossyEntries);
        OfficeDiagnostic diagnostic = Assert.Single(save.Diagnostics,
            item => item.Location == "Thumbnails/thumbnail.png");
        Assert.Equal("ODF_ENTRY_OMITTED", diagnostic.Code);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.Contains("content.xml", save.RewrittenEntries);
    }

    [Fact]
    public void AdvancedCapabilityLinesAreStableAndDistinct() {
        string[] expected = { "formula-evaluation", "conditional-style-maps", "tracked-change-editing", "advanced-charts", "data-pilot-tables", "presentation-animations", "flat-xml", "encryption", "digital-signatures" };
        Assert.Equal(expected, OdfCapabilityCatalog.Advanced.Select(capability => capability.Id));
        Assert.Equal(OdfCapabilityLevel.Limited, OdfCapabilityCatalog.Find("conditional-style-maps")!.Level);
        Assert.Equal(OdfCapabilityLevel.Limited, OdfCapabilityCatalog.Find("encryption")!.Level);
        Assert.Equal(OdfCapabilityLevel.Limited, OdfCapabilityCatalog.Find("digital-signatures")!.Level);
    }

    private static OdfDocument ReopenFlat(OdfDocument document) {
        var stream = new MemoryStream();
        document.Save(stream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
        stream.Position = 0;
        return OdfDocument.Load(stream);
    }
}
