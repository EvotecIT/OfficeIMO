using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointUnchangedSaveTests {
    private const string ApplicationPart = "docProps/app.xml";
    private const string CorePart = "docProps/core.xml";
    private const string PresentationPart = "ppt/presentation.xml";
    private static readonly XNamespace DublinCoreTerms = "http://purl.org/dc/terms/";

    public static IEnumerable<object[]> CorpusPresentations() => OpenXmlSlideTextReaderTests.CorpusPresentations();

    [Fact]
    public void ReadsStrictSlidesThroughThePackage() {
        byte[] source = CreateDeckWithStaleProperties();
        using var actual = PowerPointDocument.Load(new MemoryStream(CreateStrictDeck(source)),
            new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        using var expected = PowerPointDocument.Load(new MemoryStream(source), new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });

        Assert.Equal(expected.Slides.Count, actual.Slides.Count);
        Assert.Equal(expected.Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Text).ToArray(),
            actual.Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Text).ToArray());
    }

    [Fact]
    public void EditsAndAppendsStrictSlidesThroughThePackage() {
        const string slidePart = "ppt/slides/slide1.xml";
        const string extension = "<p:extLst><p:ext uri=\"urn:officeimo:unknown\"><future:payload "
            + "xmlns:future=\"urn:officeimo:unknown\" uri=\"http://purl.oclc.org/ooxml/presentationml/main\">"
            + "<p:sp><p:txBody><a:p><a:r><a:t>Extension-only text</a:t></a:r></a:p></p:txBody></p:sp>"
            + "<!--preserve opaque markup--></future:payload></p:ext></p:extLst>";
        byte[] source = PackageEntries.Rewrite(CreateStrictDeck(CreateDeckWithStaleProperties()), slidePart,
            xml => xml.Replace("</p:spTree>", extension + "</p:spTree>"));

        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        presentation.Slides[0].TextBoxes.Single().Text = "Edited";
        presentation.AddSlide().AddTextBox("Added");
        byte[] saved = presentation.ToBytes();

        using (var oracle = PresentationDocument.Open(new MemoryStream(saved, writable: false), false)) {
            var parts = oracle.PresentationPart!;
            var last = parts.Presentation.SlideIdList!.Elements<DocumentFormat.OpenXml.Presentation.SlideId>().Last();
            Assert.NotNull(((SlidePart)parts.GetPartById(last.RelationshipId!.Value!)).SlideLayoutPart);
        }
        string savedSlide = System.Text.Encoding.UTF8.GetString(ReadParts(saved)[slidePart]);
        Assert.Contains("Extension-only text", savedSlide);
        Assert.Contains("<!--preserve opaque markup-->", savedSlide);
        var payload = XElement.Parse(savedSlide).Descendants(XName.Get("payload", "urn:officeimo:unknown")).Single();
        Assert.Equal("http://purl.oclc.org/ooxml/presentationml/main", (string?)payload.Attribute("uri"));
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        byte[] resaved = reopened.ToBytes();
        Assert.Equal("3", reopened.ApplicationProperties.Slides);
        AssertSamePackage(saved, saved, resaved, keptAsLoaded: false);
        Assert.Equal(new[] { "Edited", "Second", "Added" },
            reopened.Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Text).ToArray());
    }

    [Fact]
    public void SavesStrictPropertyAndThumbnailRelationshipsWithTheirTransitionalTypes() {
        // Strict spells these relationship types differently, not only under another prefix.
        const string strictPrefix = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
        const string thumbnailType = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";
        byte[] source = PackageEntries.Rewrite(CreateStrictDeck(CreateDeckWithStaleProperties()), "_rels/.rels", xml => xml
            .Replace(strictPrefix + "extended-properties", strictPrefix + "extendedProperties")
            .Replace(thumbnailType, strictPrefix + "metadata/thumbnail"));
        source = PackageEntries.Rewrite(source, ApplicationPart, xml => xml.Replace(
            "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties", "http://purl.oclc.org/ooxml/officeDocument/extendedProperties"));
        Assert.Contains(strictPrefix + "metadata/thumbnail", PackageEntries.ReadText(source, "_rels/.rels"), StringComparison.Ordinal);

        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        byte[] saved = presentation.ToBytes();

        List<XElement> relationships = PackageEntries.ReadXml(saved, "_rels/.rels").Root!.Elements().ToList();
        Assert.DoesNotContain(relationships, edge => ((string)edge.Attribute("Type")!).StartsWith(strictPrefix, StringComparison.Ordinal));
        XElement application = Assert.Single(relationships, edge => (string?)edge.Attribute("Type") == OfficeOpcRelationshipTypes.ExtendedProperties);
        Assert.Equal(ApplicationPart, ((string)application.Attribute("Target")!).TrimStart('/'));
        Assert.Single(relationships, edge => (string?)edge.Attribute("Type") == thumbnailType);
        Assert.DoesNotContain(PackageEntries.Names(saved), name => name.StartsWith("docProps/app", StringComparison.Ordinal) && name != ApplicationPart);
        XElement properties = PackageEntries.ReadXml(saved, ApplicationPart).Root!;
        Assert.Equal("http://schemas.openxmlformats.org/officeDocument/2006/extended-properties", properties.Name.NamespaceName);
        Assert.Equal("2", properties.Elements().Single(item => item.Name.LocalName == "Slides").Value);
    }

    [Fact]
    public void ReadsStrictShapeAndRunHyperlinksBeforeSaving() {
        var target = new Uri("https://example.test/strict-slides?view=notes");
        using var author = PowerPointDocument.Create();
        PowerPointTextBox box = author.AddSlide().AddTextBox("Link");
        box.Hyperlink(target);
        box.Paragraphs[0].Runs[0].Hyperlink(target);
        byte[] strict = CreateStrictDeck(author.ToBytes());

        using var presentation = PowerPointDocument.Load(new MemoryStream(strict));
        PowerPointTextBox imported = Assert.Single(Assert.Single(presentation.Slides).TextBoxes);
        Assert.Equal(target, imported.Hyperlink);
        Assert.Equal(target, Assert.Single(Assert.Single(imported.Paragraphs).Runs).Hyperlink);
    }

    [Fact]
    public void ReadingSlidesRejectsTwoEntriesForTheSameSlidePart() {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), PresentationPart, markup => {
            XElement root = XElement.Parse(markup.TrimStart('\uFEFF'));
            XNamespace p = root.Name.Namespace;
            XElement list = root.Element(p + "sldIdLst")!;
            list.Add(new XElement(list.Elements(p + "sldId").First()));
            return root.ToString(SaveOptions.DisableFormatting);
        });

        using var presentation = PowerPointDocument.Load(new MemoryStream(source, writable: false));
        Assert.Throws<InvalidDataException>(() => presentation.Slides[0]);
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void ImportsStrictSlidesWithoutOpeningTheSdk(bool strictSource, bool strictDestination) {
        const string extension = "<p:extLst><p:ext uri=\"urn:officeimo:import-test\"><custom:payload xmlns:custom=\"urn:officeimo:custom\">"
            + "<p:sp><p:txBody><a:p><a:r><a:t>Extension-only text</a:t></a:r></a:p></p:txBody></p:sp>"
            + "</custom:payload></p:ext></p:extLst>";
        byte[] plain = CreateDeckWithStaleProperties();
        byte[] withExtension = PackageEntries.Rewrite(plain, "ppt/slides/slide2.xml", xml => xml.Replace("</p:spTree>", extension + "</p:spTree>"));
        using var source = PowerPointDocument.Load(new MemoryStream(strictSource ? CreateStrictDeck(withExtension) : withExtension));
        using var destination = PowerPointDocument.Load(new MemoryStream(strictDestination ? CreateStrictDeck(plain) : plain));
        PowerPointSlide imported = destination.ImportSlide(source, 1, insertAt: 1);

        byte[] saved = destination.ToBytes();
        Assert.Equal(2, source.Slides.Count);
        string importedPart = imported.PackagePartName!;
        var parts = ReadParts(saved);
        Assert.Contains("Extension-only text", System.Text.Encoding.UTF8.GetString(parts[importedPart.TrimStart('/')]));
        if (strictDestination) {
            XElement relationships = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["ppt/_rels/presentation.xml.rels"]));
            Assert.Equal(importedPart, (string?)relationships.Elements().First().Attribute("Target"));
        }
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        Assert.Equal(new[] { "First", "Second", "Second" }, reopened.Slides.Select(slide => Assert.Single(slide.TextBoxes).Text));
        Assert.True(reopened.Slides[1].Hidden);
        Assert.Equal("Notes", reopened.Slides[1].Notes.Text);
        Assert.Equal(0, CountValidationErrors(saved));
    }

    [Fact]
    public void ImportsNativeStrictSlidesWithProducerDefinedPartNames() {
        const string standard = "/ppt/slides/slide1.xml";
        const string producerName = "/ppt/udata/data-slide.xml";
        const string main = "/ppt/presentation.xml";
        using var author = PowerPointDocument.Create();
        author.AddSlide().AddTextBox("Producer-named slide");
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(CreateStrictDeck(author.ToBytes()), writable: false));
        package.CreateBinaryPart(producerName, package.GetContentType(standard), package.ReadPartBytes(standard));
        string previousRelationships = OfficeOpcPartNames.GetRelationshipsPartName(standard);
        package.CreateBinaryPart(OfficeOpcPartNames.GetRelationshipsPartName(producerName), null,
            package.ReadPartBytes(previousRelationships));
        OfficeXmlTree relationships = package.GetRelationships(main);
        const int rel = OfficeXmlNamespaces.PackageRelationships;
        for (int node = relationships.FindChild(relationships.Root, rel, "Relationship"); node != OfficeXmlTree.NoNode;
            node = relationships.FindNextSibling(node, rel, "Relationship")) {
            string? target = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target");
            if (OfficeOpcPartNames.ResolveRelationshipTarget(OfficeOpcPartNames.GetRelationshipsPartName(main), target) == standard) {
                relationships.SetAttribute(node, OfficeXmlNamespaces.None, "Target", producerName);
            }
        }
        package.DeletePart(previousRelationships);
        package.DeletePart(standard);
        using var source = new MemoryStream();
        package.Save(source);
        source.Position = 0;
        using var from = PowerPointDocument.Load(source);
        using var into = PowerPointDocument.Create();

        PowerPointSlide imported = into.ImportSlide(from, 0);
        Assert.Equal("Producer-named slide", Assert.Single(imported.TextBoxes).Text);
        using var saved = OfficeOpcPackage.Open(new MemoryStream(into.ToBytes(), writable: false));
        using OfficePooledBytes slide = saved.ReadPart(standard);
        var root = System.Xml.Linq.XElement.Parse(System.Text.Encoding.UTF8.GetString(slide.Array, 0, slide.Length));
        Assert.Equal("http://schemas.openxmlformats.org/presentationml/2006/main", root.Name.NamespaceName);
    }

    internal static byte[] CreateStrictDeck(byte[] source) {
        using var strict = new MemoryStream();
        using (var archive = new ZipArchive(strict, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (var part in ReadParts(source)) {
                string name = part.Key;
                byte[] input = part.Value;
                byte[] content = input;
                if (name.EndsWith(".xml", StringComparison.Ordinal) || name.EndsWith(".rels", StringComparison.Ordinal)) {
                    string xml = System.Text.Encoding.UTF8.GetString(input)
                        .Replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships")
                        .Replace("http://schemas.openxmlformats.org/presentationml/2006/main", "http://purl.oclc.org/ooxml/presentationml/main")
                        .Replace("http://schemas.openxmlformats.org/drawingml/2006/main", "http://purl.oclc.org/ooxml/drawingml/main");
                    content = System.Text.Encoding.UTF8.GetBytes(xml);
                }
                using Stream output = archive.CreateEntry(name).Open();
                output.Write(content, 0, content.Length);
            }
        }

        return strict.ToArray();
    }

    [Theory]
    [MemberData(nameof(CorpusPresentations))]
    public void UnchangedCorpusPresentationRemainsStableAcrossSaves(string relativePath) {
        byte[] source = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, relativePath));
        byte[] saved = Resave(source);
        AssertStableResave(source, saved);
    }

    // OFFICEIMO_PPTX_CORPUS adds external producer files to the same package stability check.
    [Fact]
    public void ExternalCorpusPresentationsRemainStableAcrossSaves() {
        string? folder = Environment.GetEnvironmentVariable("OFFICEIMO_PPTX_CORPUS");
        if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) return;
        var failures = new List<string>();
        foreach (string path in Directory.EnumerateFiles(folder, "*.pptx", SearchOption.AllDirectories).OrderBy(file => file, StringComparer.Ordinal)) {
            Exception? failure = Record.Exception(() => CheckCorpusPresentation(path));
            if (failure != null) failures.Add(path + ": " + failure.Message);
        }
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
    }

    private static void CheckCorpusPresentation(string path) {
        byte[] source = File.ReadAllBytes(path);
        PowerPointDocument presentation;
        try {
            presentation = PowerPointDocument.Load(new MemoryStream(source));
        } catch (InvalidDataException) {
            return;
        }
        using (presentation) {
            byte[] saved = presentation.ToBytes();
            AssertStableResave(source, saved);
        }
    }

    [Fact]
    public void SavesWithoutOpeningTheSdkAndRefreshesTheDocumentProperties() {
        byte[] source = CreateDeckWithStaleProperties();
        DateTime before = DateTime.UtcNow.AddSeconds(-1);

        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            saved = presentation.ToBytes();
        }

        XDocument application = PackageEntries.ReadXml(saved, ApplicationPart);
        XNamespace ap = application.Root!.Name.Namespace;
        Assert.Equal("2", application.Root.Element(ap + "Slides")!.Value);
        Assert.Equal("1", application.Root.Element(ap + "HiddenSlides")!.Value);
        Assert.Equal("1", application.Root.Element(ap + "Notes")!.Value);
        Assert.Equal("Standard", application.Root.Element(ap + "PresentationFormat")!.Value);
        DateTime modified = DateTime.Parse(PackageEntries.ReadXml(saved, CorePart).Root!.Element(DublinCoreTerms + "modified")!.Value,
            System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AdjustToUniversal);
        Assert.True(modified >= before, modified.ToString("O"));
        AssertStableResave(source, saved);
        Assert.Equal(0, CountValidationErrors(saved));
    }

    [Fact]
    public void SlideReferencesRemainLiveAfterSavingThePresentation() {
        byte[] source = CreateDeckWithStaleProperties();
        using var presentation = PowerPointDocument.Load(new MemoryStream(source));

        Assert.Equal(2, presentation.Slides.Count);
        PowerPointSlide first = presentation.Slides[0];
        _ = presentation.ToBytes();
        Assert.Same(first, presentation.Slides[0]);
        first.AddTextBox("Added");

        using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
        Assert.Contains(reopened.Slides[0].TextBoxes, box => box.Text == "Added");
    }

    [Fact]
    public void ReadOnlyLoadsCopyTheLoadedPackageWithoutTheSdk() {
        byte[] source = CreateDeckWithStaleProperties();
        using var presentation = PowerPointDocument.Load(new MemoryStream(source),
            new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });

        byte[] saved = presentation.ToBytes();

        Assert.Throws<InvalidOperationException>(() => presentation.Save(new MemoryStream()));
        AssertStableResave(source, saved);
    }

    [Fact]
    public void SaveOnDisposeWritesTheUnchangedPresentationWithoutTheSdk() {
        byte[] source = CreateDeckWithStaleProperties();
        var destination = new MemoryStream();
        destination.Write(source, 0, source.Length);
        destination.Position = 0;

        var presentation = PowerPointDocument.Load(destination, new PowerPointLoadOptions { PersistenceMode = OfficeDocumentPersistenceMode.SaveOnDispose });
        presentation.Dispose();

        AssertSamePackage(source, Resave(source), destination.ToArray());
    }

    [Theory]
    [InlineData("footer")]
    [InlineData("legacy-show")]
    public void SavePreservesFooterExtensionsAndNormalizesLegacyVisibility(string variant) {
        byte[] source = CreateDeckWithStaleProperties();
        source = variant == "footer"
            ? PackageEntries.Rewrite(source, PresentationPart, xml => xml.Replace("</p:presentation>",
                "<p:extLst><p:ext uri=\"urn:officeimo:powerpoint:footer-definitions:1\"/></p:extLst></p:presentation>"))
            : PackageEntries.Rewrite(source, PresentationPart, xml => xml.Replace("<p:sldId ", "<p:sldId show=\"0\" "));

        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        byte[] saved = presentation.ToBytes();

        AssertStableResave(source, saved, keptAsLoaded: variant == "footer");
    }

    [Fact]
    public void ApplicationSignatureStillBlocksSavingThroughTheOwnedPackage() {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), ApplicationPart, xml => Regex.Replace(xml, "</(\\w+:)?Properties>\\s*$", match => "<ap:DigSig xmlns:ap=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><vt:blob xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">AA==</vt:blob></ap:DigSig>" + match.Value));
        using var presentation = PowerPointDocument.Load(new MemoryStream(source));

        using var output = new MemoryStream();
        Assert.Throws<PowerPointSignedDocumentMutationException>(() => presentation.Save(output));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void AnExistingModifiedDateDoesNotBypassCoreDateValidation() {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), CorePart, xml => {
            XElement root = XElement.Parse(xml);
            Assert.NotNull(root.Element(DublinCoreTerms + "modified"));
            root.SetElementValue(DublinCoreTerms + "created", "2001-01-01T00:00:00Z");
            root.Element(DublinCoreTerms + "created")!.RemoveAttributes();
            return root.ToString(SaveOptions.DisableFormatting);
        });
        using var presentation = PowerPointDocument.Load(new MemoryStream(source));

        Assert.Throws<OfficeInvalidFileException>(() => presentation.ToBytes());
    }

    [Fact]
    public void FillsMissingPropertiesWithoutReadingAnExtensionCounter() {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), ApplicationPart, xml =>
            Regex.Replace(xml, "<(\\w+:)?TotalTime>[^<]*</(\\w+:)?TotalTime>", match =>
                "<x:extLst xmlns:x=\"urn:test:property-extension\">" +
                Regex.Replace(match.Value, ">[^<]*<", ">999<") + "</x:extLst>"));
        source = PackageEntries.Rewrite(source, CorePart, xml => Regex.Replace(xml, "<(\\w+:)?modified[^>]*>[^<]*</(\\w+:)?modified>", string.Empty));
        using var presentation = PowerPointDocument.Load(new MemoryStream(source));

        byte[] saved = presentation.ToBytes();

        XElement root = PackageEntries.ReadXml(saved, ApplicationPart).Root!;
        Assert.Equal("0", root.Elements().Single(element => element.Name.LocalName == "TotalTime").Value);
        Assert.Equal("999", root.Element(XName.Get("extLst", "urn:test:property-extension"))!.Value);
        AssertStableResave(source, saved);
    }

    [Fact]
    public void CreatesMissingPropertyPartsAndReusesThemOnTheNextSave() {
        byte[] input = CreateDeckWithStaleProperties();
        using var source = new MemoryStream();
        source.Write(input, 0, input.Length);
        source.Position = 0;
        using (PresentationDocument package = PresentationDocument.Open(source, true)) {
            package.DeletePart(package.ExtendedFilePropertiesPart!);
            package.DeletePart(package.CoreFilePropertiesPart!);
        }
        source.Position = 0;
        using var presentation = PowerPointDocument.Load(source);

        byte[] first = presentation.ToBytes();
        byte[] second = presentation.ToBytes();

        using var firstSaved = PresentationDocument.Open(new MemoryStream(first), false);
        using var secondSaved = PresentationDocument.Open(new MemoryStream(second), false);
        Assert.Equal(firstSaved.CoreFilePropertiesPart!.Uri, secondSaved.CoreFilePropertiesPart!.Uri);
        Assert.Equal(firstSaved.ExtendedFilePropertiesPart!.Uri, secondSaved.ExtendedFilePropertiesPart!.Uri);
        Assert.NotNull(secondSaved.PackageProperties.Modified);
        Assert.Equal("2", secondSaved.ExtendedFilePropertiesPart.Properties!.Slides!.Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InvalidCoreMetadataFailsBeforeWritingThePackage(bool externalRelationship) {
        byte[] source = CreateDeckWithStaleProperties();
        if (externalRelationship) {
            source = PackageEntries.Rewrite(source, "_rels/.rels", xml => {
                XDocument relationships = XDocument.Parse(xml);
                XElement core = relationships.Root!.Elements().Single(relationship =>
                    ((string?)relationship.Attribute("Type"))?.EndsWith("/metadata/core-properties", StringComparison.Ordinal) == true);
                core.SetAttributeValue("Target", "https://example.test/core.xml");
                core.SetAttributeValue("TargetMode", "External");
                return relationships.ToString(SaveOptions.DisableFormatting);
            });
        } else {
            source = PackageEntries.Rewrite(source, CorePart, xml => {
                XDocument core = XDocument.Parse(xml);
                core.Root!.Element(DublinCoreTerms + "modified")!.Remove();
                core.Root.Element(DublinCoreTerms + "created")!
                    .Attribute(XName.Get("type", "http://www.w3.org/2001/XMLSchema-instance"))!.Remove();
                return core.ToString(SaveOptions.DisableFormatting);
            });
        }

        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        using var output = new MemoryStream();
        if (externalRelationship) Assert.Throws<InvalidDataException>(() => presentation.Save(output));
        else Assert.Throws<OfficeInvalidFileException>(() => presentation.Save(output));
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData("<p:sldSz cx=\"4064000\" cy=\"2286000\"/>", "Custom")]
    [InlineData("<p:sldSz cx=\"7559675\" cy=\"10691813\" type=\"A4\"/>", "Custom")]
    [InlineData("<p:sldSz cx=\"9144000\" cy=\"6858000\" type=\"custom\"/>", "Custom")]
    [InlineData("<p:sldSz cx=\"12192000\" cy=\"6858000\"/>", "Widescreen")]
    [InlineData("<p:sldSz cx=\"+12192000\" cy=\"06858000\"/>", "Widescreen")]
    [InlineData("<p:sldSz cx=\"9144000\" cy=\"5143500\" type=\"screen16x9\"/>", "Widescreen")]
    [InlineData("<p:sldSz cx=\"9144000\" cy=\"5715000\" type=\"screen16x10\"/>", "Widescreen")]
    [InlineData("<p:sldSz cx=\"9144000\" cy=\"6858000\" type=\"screen4x3\"/>", "Standard")]
    public void SavingDescribesTheSlideSize(string slideSize, string expected) {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), PresentationPart,
            xml => Regex.Replace(xml, "<p:sldSz [^>]*/>", slideSize));
        Assert.Contains(slideSize, System.Text.Encoding.UTF8.GetString(ReadParts(source)[PresentationPart]));

        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            saved = presentation.ToBytes();
        }

        XDocument application = PackageEntries.ReadXml(saved, ApplicationPart);
        XNamespace ap = application.Root!.Name.Namespace;
        Assert.Equal(expected, application.Root.Element(ap + "PresentationFormat")!.Value);
    }

    // Removing a slide edits the presentation part, so the save reads the slide size from the pending package.
    [Fact]
    public void SavingDescribesTheSlideSizeOfAnEditedPresentation() {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), PresentationPart,
            xml => Regex.Replace(xml, "<p:sldSz [^>]*/>", "<p:sldSz cx=\"4064000\" cy=\"2286000\"/>"));

        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            presentation.RemoveSlide(0);
            saved = presentation.ToBytes();
        }

        XDocument application = PackageEntries.ReadXml(saved, ApplicationPart);
        XNamespace ap = application.Root!.Name.Namespace;
        Assert.Equal("1", application.Root.Element(ap + "Slides")!.Value);
        Assert.Equal("Custom", application.Root.Element(ap + "PresentationFormat")!.Value);
    }

    // The SDK reads markup compatibility as written by default, so a wrapped element is not the one it updates or counts.
    [Fact]
    public void ReadsTheSaveValuesWithMarkupCompatibilityAsWritten() {
        const string compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), PresentationPart, xml => Regex.Replace(xml, "<p:sldSz [^>]*/>",
            match => "<mc:AlternateContent xmlns:mc=\"" + compatibility + "\"><mc:Choice Requires=\"p\">" + match.Value + "</mc:Choice></mc:AlternateContent>"));
        Assert.Contains("mc:AlternateContent", System.Text.Encoding.UTF8.GetString(ReadParts(source)[PresentationPart]));

        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            saved = presentation.ToBytes();
        }

        AssertStableResave(source, saved);
    }

    [Fact]
    public void SavesADirectCounterAlongsideAnUnselectedAlternateContentCounter() {
        const string compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), ApplicationPart, xml => Regex.Replace(xml, "<(\\w+:)?Slides>[^<]*</(\\w+:)?Slides>",
            match => "<mc:AlternateContent xmlns:mc=\"" + compatibility + "\"><mc:Fallback>" + match.Value + "</mc:Fallback></mc:AlternateContent>"));
        Assert.Contains("mc:Fallback", System.Text.Encoding.UTF8.GetString(ReadParts(source)[ApplicationPart]));

        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        byte[] saved = presentation.ToBytes();

        XElement root = PackageEntries.ReadXml(saved, ApplicationPart).Root!;
        Assert.Equal("2", root.Elements().Single(element => element.Name.LocalName == "Slides").Value);
        Assert.Equal(PackageEntries.ReadXml(source, ApplicationPart).Root!.Element(XName.Get("AlternateContent", compatibility))!.Value,
            root.Element(XName.Get("AlternateContent", compatibility))!.Value);
        AssertStableResave(source, saved);
    }

    // Only the entries of the root's slide list are slides; an entry in an extension is not one to the SDK either.
    [Fact]
    public void CountsOnlyTheEntriesOfTheSlideList() {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), PresentationPart, xml => xml.Replace("</p:presentation>",
            "<x:metadata xmlns:x=\"urn:example\"><p:sldId xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" id=\"999\" r:id=\"rIdOther\"/></x:metadata></p:presentation>"));

        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            saved = presentation.ToBytes();
        }

        Assert.Equal("2", PackageEntries.ReadXml(saved, ApplicationPart).Root!.Elements().Single(element => element.Name.LocalName == "Slides").Value);
        AssertStableResave(source, saved);
    }

    [Fact]
    public void TheReturnedBytesBelongToTheCaller() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeckWithStaleProperties()));
        byte[] saved = presentation.ToBytes();

        Array.Clear(saved, 0, saved.Length);

        Assert.Equal(2, presentation.Slides.Count);
    }

    [Fact]
    public void SavingKeepsAPresentationFormatSetThroughTheApplicationProperties() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeckWithStaleProperties()));
        presentation.ApplicationProperties.PresentationFormat = "Kiosk (4:3)";

        byte[] bytes = presentation.ToBytes();

        Assert.Equal("Kiosk (4:3)", presentation.ApplicationProperties.PresentationFormat);
        XDocument application = PackageEntries.ReadXml(bytes, ApplicationPart);
        XNamespace ap = application.Root!.Name.Namespace;
        Assert.Equal("Kiosk (4:3)", application.Root.Element(ap + "PresentationFormat")!.Value);
        Assert.Equal("2", application.Root.Element(ap + "Slides")!.Value);
    }

    [Fact]
    public void SavingKeepsAPresentationFormatSetOnACreatedPresentation() {
        byte[] bytes;
        using (var presentation = PowerPointDocument.Create(new MemoryStream())) {
            presentation.AddSlide();
            presentation.ApplicationProperties.PresentationFormat = "Kiosk";
            bytes = presentation.ToBytes();
        }

        XDocument application = PackageEntries.ReadXml(bytes, ApplicationPart);
        XNamespace ap = application.Root!.Name.Namespace;
        Assert.Equal("Kiosk", application.Root.Element(ap + "PresentationFormat")!.Value);
    }

    [Fact]
    public void SavingDescribesTheSlideSizeAgainOnceThePresentationFormatIsCleared() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeckWithStaleProperties()));
        presentation.ApplicationProperties.PresentationFormat = "Kiosk (4:3)";
        presentation.ApplicationProperties.PresentationFormat = "";

        presentation.ToBytes();

        Assert.Equal("Standard", presentation.ApplicationProperties.PresentationFormat);
    }

    [Fact]
    public void SavingRefreshesPropertiesForBothTheOpenDocumentAndTheSavedPackage() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeckWithStaleProperties()));
        byte[] bytes = presentation.ToBytes();

        Assert.Equal("2", presentation.ApplicationProperties.Slides);
        Assert.Equal("Standard", presentation.ApplicationProperties.PresentationFormat);
        using var saved = PresentationDocument.Open(new MemoryStream(bytes, writable: false), false);
        Assert.Equal("2", saved.ExtendedFilePropertiesPart!.Properties!.Slides!.Text);
        Assert.Equal("Standard", saved.ExtendedFilePropertiesPart.Properties.PresentationFormat!.Text);
        Assert.True(saved.PackageProperties.Modified > new DateTime(2001, 1, 2, 0, 0, 0, DateTimeKind.Utc));
    }

    [Fact]
    public void ACharacterLimitedPresentationUsesTheSettingsAsTheyWereAtLoad() {
        byte[] source = CreateDeckWithStaleProperties();
        var settings = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 10_000_000 };
        using var presentation = PowerPointDocument.Load(new MemoryStream(source), new PowerPointLoadOptions { PackageOptions = settings });

        settings.MaxCharactersInPart = 1;

        Assert.Equal(2, presentation.Slides.Count);
        presentation.Slides[0].TextBoxes.Single().Text = "Edited within the limit";
        byte[] saved = presentation.ToBytes();

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        Assert.Contains(reopened.Slides[0].TextBoxes, box => box.Text == "Edited within the limit");
    }

    [Fact]
    public void RejectsAListedSlideWithTheWrongContentType() {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), "[Content_Types].xml", xml => xml.Replace(
            "PartName=\"/ppt/slides/slide1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"",
            "PartName=\"/ppt/slides/slide1.xml\" ContentType=\"application/xml\""));
        Assert.Contains("PartName=\"/ppt/slides/slide1.xml\" ContentType=\"application/xml\"", System.Text.Encoding.UTF8.GetString(ReadParts(source)["[Content_Types].xml"]));

        Assert.Equal(OfficeLimitOwners.PowerPoint, Assert.Throws<OfficeInvalidFileException>(() => PowerPointDocument.Load(new MemoryStream(source))).Owner);
    }

    [Theory]
    [InlineData(ApplicationPart, true)]
    [InlineData(CorePart, false)]
    public void PackagePropertiesKeepTheirPartCharacterLimitRules(string part, bool atLoad) {
        byte[] source = CreateDeckWithStaleProperties();
        long limit = ReadParts(source)[PresentationPart].Length + 64;
        source = PackageEntries.Rewrite(source, part, xml => xml.Replace("?>", "?>" + new string(' ', (int)limit)));
        var options = new PowerPointLoadOptions { PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = limit } };

        if (atLoad) {
            Assert.Equal("MaxCharactersInPart", Assert.Throws<OfficeLimitExceededException>(() => PowerPointDocument.Load(new MemoryStream(source), options)).LimitName);
            return;
        }

        using var presentation = PowerPointDocument.Load(new MemoryStream(source), options);
        byte[] saved = presentation.ToBytes();
        Assert.Equal(PackageEntries.ReadXml(source, CorePart).Root!.Element(DublinCoreTerms + "created")?.Value,
            PackageEntries.ReadXml(saved, CorePart).Root!.Element(DublinCoreTerms + "created")?.Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NotesKeepThePartCharacterLimitHoweverTheyAreStored(bool interleaved) {
        const string notes = "ppt/notesSlides/notesSlide1.xml";
        using var stream = new MemoryStream();
        using (PowerPointDocument created = PowerPointDocument.Create(stream)) {
            created.AddSlide().Notes.Text = "Note";
            created.Save();
        }
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry(notes)!;
            using var content = new MemoryStream();
            using (Stream input = entry.Open()) input.CopyTo(content);
            entry.Delete();
            byte[] spaces = System.Text.Encoding.ASCII.GetBytes(new string(' ', 200_000));
            content.Write(spaces, 0, spaces.Length);
            byte[] bytes = content.ToArray();
            int middle = interleaved ? bytes.Length / 2 : bytes.Length;
            using (Stream first = archive.CreateEntry(interleaved ? notes + "/[0].piece" : notes).Open()) first.Write(bytes, 0, middle);
            if (interleaved) {
                using Stream last = archive.CreateEntry(notes + "/[1].last.piece").Open();
                last.Write(bytes, middle, bytes.Length - middle);
            }
        }
        var options = new PowerPointLoadOptions { PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 150_000 } };

        using var presentation = PowerPointDocument.Load(new MemoryStream(stream.ToArray()), options);

        Assert.ThrowsAny<System.Xml.XmlException>(() => presentation.Slides[0].Notes.Text);
    }

    [Fact]
    public void CreatesExtendedPropertiesBesideAnOpaquePartAtTheUsualName() {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), "_rels/.rels", xml => {
            XElement root = XElement.Parse(xml);
            root.Elements().Single(edge => ((string?)edge.Attribute("Type"))?.EndsWith("/extended-properties", StringComparison.Ordinal) == true).Remove();
            return root.ToString(SaveOptions.DisableFormatting);
        });
        source = PackageEntries.Rewrite(source, "[Content_Types].xml", xml => {
            XElement root = XElement.Parse(xml);
            root.Elements().Single(part => (string?)part.Attribute("PartName") == "/" + ApplicationPart)
                .SetAttributeValue("ContentType", "application/xml");
            return root.ToString(SaveOptions.DisableFormatting);
        });
        source = PackageEntries.Rewrite(source, ApplicationPart, _ => "<metadata xmlns='urn:example:opaque'>Keep this part</metadata>");

        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        byte[] saved = presentation.ToBytes();

        Assert.Equal(ReadParts(source)[ApplicationPart], ReadParts(saved)[ApplicationPart]);
        XElement edge = PackageEntries.ReadXml(saved, "_rels/.rels").Root!.Elements().Single(item =>
            ((string?)item.Attribute("Type"))?.EndsWith("/extended-properties", StringComparison.Ordinal) == true);
        Assert.Equal("/docProps/app2.xml", (string?)edge.Attribute("Target"));
        Assert.Equal("2", PackageEntries.ReadXml(saved, "docProps/app2.xml").Root!.Elements().Single(item => item.Name.LocalName == "Slides").Value);
    }

    // A slide list entry the SDK cannot resolve fails the load, as it did before.
    [Fact]
    public void ALoadTheSdkRejectsStillFails() {
        byte[] source = PackageEntries.Rewrite(CreateDeckWithStaleProperties(), PresentationPart, xml => Regex.Replace(xml, "r:id=\"rId\\d+\"", "r:id=\"rIdMissing\"", RegexOptions.None, TimeSpan.FromSeconds(1)));

        Assert.ThrowsAny<Exception>(() => PowerPointDocument.Load(new MemoryStream(source)));
    }

    private static byte[] Resave(byte[] source) {
        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        return presentation.ToBytes();
    }

    private static void AssertStableResave(byte[] source, byte[] saved, bool keptAsLoaded = true) =>
        AssertSamePackage(source, saved, Resave(saved), keptAsLoaded);

    // Two decks are the same when their parts, content types and relationships match; docProps/app.xml and
    // presentation.xml hold the same XML; core properties differ only in their modification time; and every other part
    // has the loaded bytes.
    internal static void AssertSamePackage(byte[] source, byte[] expectedBytes, byte[] actualBytes, bool keptAsLoaded = true) {
        Dictionary<string, byte[]> expected = ReadParts(expectedBytes);
        Dictionary<string, byte[]> actual = ReadParts(actualBytes);
        Dictionary<string, byte[]> loaded = ReadParts(source);
        Assert.Equal(expected.Keys.OrderBy(name => name, StringComparer.Ordinal), actual.Keys.OrderBy(name => name, StringComparer.Ordinal));
        foreach (KeyValuePair<string, byte[]> part in actual) {
            if (part.Key == CorePart) {
                List<string> expectedCore = CoreValues(expected[part.Key]);
                List<string> actualCore = CoreValues(part.Value);
                Assert.True(expectedCore.SequenceEqual(actualCore), "Core properties differ. Expected only: "
                    + string.Join(" | ", expectedCore.Except(actualCore)) + "; actual only: " + string.Join(" | ", actualCore.Except(expectedCore)));
                Assert.True(Regex.IsMatch(Modified(part.Value), ModifiedFormat(expected[part.Key])),
                    "Expected '" + Modified(expected[part.Key]) + "', actual '" + Modified(part.Value) + "'.");
            } else if (part.Key == "_rels/.rels") {
                // Nothing in a package refers to its own relationship ids, and .NET Framework's packaging writes them
                // and their targets in its own spelling; what matters is which parts they reach.
                Assert.Equal(PackageRelationships(expected[part.Key]), PackageRelationships(part.Value));
            } else if (part.Key == "[Content_Types].xml") {
                // .NET Framework's packaging lays the catalog out differently; what matters is each part's content type.
                Assert.Equal(ContentTypes(expectedBytes), ContentTypes(actualBytes));
            } else if (part.Key.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || part.Key.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) {
                if (!XNode.DeepEquals(Normalize(expected[part.Key]), Normalize(part.Value)) && Environment.GetEnvironmentVariable("OFFICEIMO_DUMP_DIFF") is { } dump) {
                    File.WriteAllText(Path.Combine(dump, "expected.xml"), Normalize(expected[part.Key]).ToString());
                    File.WriteAllText(Path.Combine(dump, "actual.xml"), Normalize(part.Value).ToString());
                }
                XDocument expectedXml = Normalize(expected[part.Key], part.Key, RelationshipTargets(expected, part.Key));
                XDocument actualXml = Normalize(part.Value, part.Key, RelationshipTargets(actual, part.Key));
                Assert.True(XNode.DeepEquals(expectedXml, actualXml), part.Key + " differs between saves."
                    + Environment.NewLine + Shorten(expectedXml) + Environment.NewLine + Shorten(actualXml));
                if (keptAsLoaded && part.Key != ApplicationPart && loaded.TryGetValue(part.Key, out byte[]? original)) {
                    Assert.True(original.AsSpan().SequenceEqual(part.Value), part.Key + " was not kept as loaded.");
                }
            } else {
                Assert.Equal(expected[part.Key], part.Value);
            }
        }
    }

    private static string Shorten(XDocument document) {
        string text = document.ToString(SaveOptions.DisableFormatting);
        return text.Length <= 2000 ? text : text.Substring(0, 2000) + "...";
    }

    private static List<string> PackageRelationships(byte[] relationships) =>
        XDocument.Load(new MemoryStream(relationships)).Root!.Elements()
            .Where(element => !((string?)element.Attribute("Target") ?? string.Empty).Contains("package/services/metadata/core-properties/"))
            .Select(element => (string?)element.Attribute("Type") + " " + ((string?)element.Attribute("Target") ?? string.Empty).TrimStart('/')
                + " " + ((string?)element.Attribute("TargetMode") ?? "Internal"))
            .OrderBy(value => value, StringComparer.Ordinal)
            .ToList();

    private static List<string> ContentTypes(byte[] package) {
        XDocument catalog = PackageEntries.ReadXml(package, "[Content_Types].xml");
        XNamespace types = "http://schemas.openxmlformats.org/package/2006/content-types";
        var overrides = catalog.Root!.Elements(types + "Override").GroupBy(element => ((string)element.Attribute("PartName")!).ToUpperInvariant())
            .ToDictionary(group => group.Key, group => (string)group.First().Attribute("ContentType")!);
        var defaults = catalog.Root.Elements(types + "Default").GroupBy(element => ((string)element.Attribute("Extension")!).ToUpperInvariant())
            .ToDictionary(group => group.Key, group => (string)group.First().Attribute("ContentType")!);
        return PackageEntries.Names(package).Where(entry => entry != "[Content_Types].xml" && !entry.EndsWith("/", StringComparison.Ordinal)
                && !entry.StartsWith("package/services/metadata/core-properties/", StringComparison.Ordinal))
            .Select(entry => {
                string name = "/" + entry;
                string extension = Path.GetExtension(entry).TrimStart('.').ToUpperInvariant();
                string? type = overrides.TryGetValue(name.ToUpperInvariant(), out string? found) ? found
                    : defaults.TryGetValue(extension, out string? fallback) ? fallback : null;
                return name + "=" + type;
            })
            .OrderBy(value => value, StringComparer.Ordinal)
            .ToList();
    }

    private static string Modified(byte[] core) => XDocument.Load(new MemoryStream(core)).Root!.Element(DublinCoreTerms + "modified")!.Value;

    // The SDK's spelling of the time, with digits generalised.
    private static string ModifiedFormat(byte[] core) => "^" + Regex.Replace(Regex.Escape(Modified(core)), "[0-9]", "[0-9]") + "$";

    // The SDK writes the core properties again in its own order and date spelling (created, modified and lastPrinted);
    // the values are what must match.
    private static List<string> CoreValues(byte[] core) =>
        XDocument.Load(new MemoryStream(core)).Root!.Elements()
            .Where(element => element.Name != DublinCoreTerms + "modified")
            .Select(element => element.Name + "=" + (element.Name.Namespace == DublinCoreTerms || element.Name.LocalName == "lastPrinted"
                ? DateTime.Parse(element.Value, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AdjustToUniversal).ToString("O")
                : element.Value))
            .OrderBy(value => value, StringComparer.Ordinal)
            .ToList();

    // The internal targets of a part's relationships by id, resolved to part names; empty when it has none.
    private static Dictionary<string, string> RelationshipTargets(Dictionary<string, byte[]> parts, string partName) {
        var targets = new Dictionary<string, string>(StringComparer.Ordinal);
        int slash = partName.LastIndexOf('/');
        string folder = slash < 0 ? string.Empty : partName.Substring(0, slash + 1);
        if (!parts.TryGetValue(folder + "_rels/" + partName.Substring(slash + 1) + ".rels", out byte[]? relationships)) return targets;
        var source = new Uri("http://package/" + folder);
        foreach (XElement relationship in XDocument.Load(new MemoryStream(relationships)).Root!.Elements()) {
            string? id = (string?)relationship.Attribute("Id"), target = (string?)relationship.Attribute("Target");
            if (id == null || target == null || (string?)relationship.Attribute("TargetMode") == "External") continue;
            targets[id] = new Uri(source, target).AbsolutePath;
        }
        return targets;
    }

    // Declarations and indentation are the SDK's formatting, not content.
    private static XDocument Normalize(byte[] xml, string? partName = null, Dictionary<string, string>? relationshipTargets = null) {
        XDocument document = XDocument.Load(new MemoryStream(xml));
        // .NET Framework's packaging writes internal targets as absolute part names; compare the parts they reach.
        if (partName != null && partName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) {
            string folder = partName.Contains("_rels/") ? partName.Substring(0, partName.LastIndexOf("_rels/", StringComparison.Ordinal)) : string.Empty;
            var source = new Uri("http://package/" + folder);
            foreach (XElement relationship in document.Root!.Elements().Where(element => (string?)element.Attribute("TargetMode") != "External")) {
                if (relationship.Attribute("Target") is { } target) target.Value = new Uri(source, target.Value).AbsolutePath;
            }
        }
        foreach (XElement element in document.Descendants()) element.Attributes().Where(attribute => attribute.IsNamespaceDeclaration).Remove();
        // A core properties part the SDK creates gets a random name, so its relationship differs between any two saves,
        // and so does the id the SDK gives any relationship it adds.
        document.Descendants().Where(element => element.Name.LocalName == "Relationship"
            && ((string?)element.Attribute("Target") ?? string.Empty).Contains("package/services/metadata/core-properties/")).Remove();
        // .NET Framework's packaging writes external targets as System.Uri spells them, so compare them as URIs.
        foreach (XElement relationship in document.Descendants().Where(element => element.Name.LocalName == "Relationship"
            && (string?)element.Attribute("TargetMode") == "External").ToList()) {
            if (relationship.Attribute("Target") is { } target && Uri.TryCreate(target.Value, UriKind.Absolute, out Uri? uri)) target.Value = uri.AbsoluteUri;
        }
        foreach (XAttribute id in document.Descendants().Where(element => element.Name.LocalName == "Relationship")
            .Select(element => element.Attribute("Id")).OfType<XAttribute>().Where(id => Regex.IsMatch(id.Value, "^R[0-9a-f]{16}$")).ToList()) {
            id.Value = "R";
        }
        // Markup refers to those ids through relationship attributes, such as a picture's r:embed; each compares by the
        // part its relationship reaches, so references to different parts stay different.
        foreach (XAttribute reference in document.Descendants().Attributes()
            .Where(attribute => attribute.Name.NamespaceName == "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                && Regex.IsMatch(attribute.Value, "^R[0-9a-f]{16}$")).ToList()) {
            reference.Value = relationshipTargets != null && relationshipTargets.TryGetValue(reference.Value, out string? target) ? "R:" + target : "R";
        }
        // Relationships have no order, and .NET Framework's packaging writes them in its own after a part is deleted.
        if (partName != null && partName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) {
            List<XElement> relationships = document.Root!.Elements().ToList();
            relationships.ForEach(relationship => relationship.Remove());
            document.Root.Add(relationships.OrderBy(relationship => string.Join("|", relationship.Attributes()
                .OrderBy(attribute => attribute.Name.ToString(), StringComparer.Ordinal).Select(attribute => attribute.Name + "=" + attribute.Value)), StringComparer.Ordinal));
        }
        foreach (XText text in document.DescendantNodes().OfType<XText>().Where(text => string.IsNullOrWhiteSpace(text.Value)).ToList()) text.Remove();
        // The SDK writes attributes in schema order and empty elements in short form.
        foreach (XElement element in document.Descendants().ToList()) {
            element.ReplaceAttributes(element.Attributes().OrderBy(attribute => attribute.Name.ToString(), StringComparer.Ordinal).ToList());
            if (!element.Nodes().Any()) element.Value = string.Empty;
        }
        return document;
    }

    // System.IO.Packaging names a core properties part it creates at random, on every save.
    internal static Dictionary<string, byte[]> ReadParts(byte[] package) =>
        PackageEntries.ReadAll(package, name => !name.StartsWith("package/services/metadata/core-properties/", StringComparison.Ordinal));

    // Two slides, the second hidden and with notes, on a 4:3 slide, saved and then given stale counts.
    internal static byte[] CreateDeckWithStaleProperties() {
        byte[] deck;
        using (var presentation = PowerPointDocument.Create(new MemoryStream())) {
            presentation.SlideSize.Preset(PowerPointSlideSizePreset.Screen4x3);
            presentation.AddSlide().AddTextBox("First");
            PowerPointSlide second = presentation.AddSlide();
            second.AddTextBox("Second");
            second.Hidden = true;
            second.Notes.Text = "Notes";
            deck = presentation.ToBytes();
        }
        deck = PackageEntries.Rewrite(deck, CorePart, xml => Regex.Replace(xml, "(<dcterms:modified[^>]*>)[^<]*(</dcterms:modified>)", "${1}2001-01-01T00:00:00Z${2}"));
        return PackageEntries.Rewrite(deck, ApplicationPart, xml => Regex.Replace(Regex.Replace(Regex.Replace(xml,
            "<Slides>\\d+</Slides>", "<Slides>9</Slides>"), "<HiddenSlides>\\d+</HiddenSlides>", "<HiddenSlides>0</HiddenSlides>"),
            "<PresentationFormat>[^<]*</PresentationFormat>", "<PresentationFormat>On-screen Show (4:3)</PresentationFormat>"));
    }

    private static int CountValidationErrors(byte[] package) {
        using var stream = new MemoryStream(package);
        using PresentationDocument document = PresentationDocument.Open(stream, false);
        return new OpenXmlValidator().Validate(document).Count();
    }
}
