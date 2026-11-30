using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointSlideBatchTests {
    [Fact]
    public void BatchSlidesRespectCurrentRelationshipsIdsOrderAndSavedPackage() {
        using var presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddTextBox("First");
        OfficeOpcEditablePackage package = presentation.EditablePackage!;
        PowerPointPartRef main = presentation.PresentationPartRef;
        OfficeXmlTree root = main.Root.Tree!;
        SetFirstSlideId(root, 1000);
        OfficeXmlTree relationships = package.GetRelationships(main.Name);
        int reserved = 1;
        var used = new OfficeXmlNode(relationships, relationships.Root).ChildNodes().Select(edge => edge.Attribute("Id")).ToHashSet();
        while (used.Contains("rId" + reserved)) reserved++;
        string externalId = "rId" + reserved;
        package.AddRelationship(main.Name, "urn:example:external", "https://example.org/", external: true, id: externalId);
        main.MarkEdited();
        var slides = presentation.AddSlides(4);
        for (int index = 0; index < slides.Count; index++) slides[index].AddTextBox("Batch " + index);
        presentation.RemoveSlide(2);
        presentation.AddSlides(1).Single().AddTextBox("Last");
        byte[] saved = presentation.ToBytes();
        Assert.False(presentation.IsSdkLoaded);
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.Equal(new[] { "First", "Batch 0", "Batch 2", "Batch 3", "Last" },
            reopened.Slides.Select(slide => Assert.Single(slide.TextBoxes).Text));
        using var inspected = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
        SlideId[] ids = inspected.PresentationPart!.Presentation.SlideIdList!.Elements<SlideId>().ToArray();
        Assert.Equal(new uint[] { 1000, 1001, 1003, 1004, 1005 }, ids.Select(slide => slide.Id!.Value));
        Assert.DoesNotContain(ids, slide => slide.RelationshipId?.Value == externalId);
        Assert.Contains(inspected.PresentationPart.ExternalRelationships, edge => edge.Id == externalId);
        Assert.Empty(new OpenXmlValidator().Validate(inspected));
    }

    [Fact]
    public void BatchAppendsSlidesToTheCurrentSectionWithoutOpeningTheSdk() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddTextBox("Opening");
        presentation.AddSection("Opening", 0);
        presentation.StartSectionAtNextSlide("Results");

        IReadOnlyList<PowerPointSlide> slides = presentation.AddSlides(3);
        for (int index = 0; index < slides.Count; index++) slides[index].AddTextBox("Result " + index);

        Assert.Equal(new[] { 1, 2, 3 }, presentation.GetSections()[1].SlideIndices);
        Assert.False(presentation.IsSdkLoaded);
        using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes(), writable: false));
        Assert.Equal(new[] { "Opening", "Result 0", "Result 1", "Result 2" },
            reopened.Slides.Select(slide => Assert.Single(slide.TextBoxes).Text));
        Assert.Equal(new[] { 1, 2, 3 }, reopened.GetSections()[1].SlideIndices);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BatchAfterDeletingTheLastSlideMatchesSdkPartNamesAndRelationshipTargets(bool deleteLast) {
        using var presentation = PowerPointDocument.Create();
        presentation.AddSlides(3);
        presentation.AddSection("Opening", 0);
        presentation.AddSection("Results", 1);
        if (deleteLast) presentation.RemoveSlide(2);
        string appendedSlide = deleteLast ? "slide3.xml" : "slide4.xml";

        byte[] before = presentation.ToBytes();
        using var expectedStream = new MemoryStream();
        expectedStream.Write(before);
        expectedStream.Position = 0;
        using (var sdk = PresentationDocument.Open(expectedStream, true)) {
            PresentationPart main = sdk.PresentationPart!;
            var used = main.Parts.Select(pair => pair.RelationshipId).ToHashSet();
            int next = 1;
            while (used.Contains("rId" + next)) next++;
            SlidePart appended = main.AddNewPart<SlidePart>("rId" + next);
            appended.Slide = new Slide(new CommonSlideData(new ShapeTree()));
            appended.AddPart(main.SlideMasterParts.Single().SlideLayoutParts.First(), "rId1");
        }
        presentation.AddSlides(1);
        Assert.False(presentation.IsSdkLoaded);
        Assert.Equal(Enumerable.Range(1, deleteLast ? 2 : 3), presentation.GetSections()[1].SlideIndices);

        using var expected = new ZipArchive(new MemoryStream(expectedStream.ToArray(), writable: false));
        using var actual = new ZipArchive(new MemoryStream(presentation.ToBytes(), writable: false));
        Assert.NotNull(expected.GetEntry("ppt/slides/" + appendedSlide));
        Assert.Equal(expected.Entries.Select(entry => entry.FullName).OrderBy(name => name, StringComparer.Ordinal),
            actual.Entries.Select(entry => entry.FullName).OrderBy(name => name, StringComparer.Ordinal));

        const string slideRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
        Assert.Equal(ReadRelationships(expected, "ppt/_rels/presentation.xml.rels").Where(rel =>
                rel.Type == slideRelationship && rel.Target.EndsWith("/" + appendedSlide, StringComparison.Ordinal)),
            ReadRelationships(actual, "ppt/_rels/presentation.xml.rels").Where(rel =>
                rel.Type == slideRelationship && rel.Target.EndsWith("/" + appendedSlide, StringComparison.Ordinal)));
        Assert.Equal(ReadRelationships(expected, "ppt/slides/_rels/" + appendedSlide + ".rels"),
            ReadRelationships(actual, "ppt/slides/_rels/" + appendedSlide + ".rels"));
    }

    private static void SetFirstSlideId(OfficeXmlTree tree, uint id) {
        const int p = OfficeXmlNamespaces.PresentationML;
        var root = new OfficeXmlNode(tree, tree.Root);
        root.Child(p, "sldIdLst").Child(p, "sldId").SetUInt32Attribute("id", id);
    }

    [Fact]
    public void BatchPreservesPresentationCommentsAndIgnoresSlideIdsInExtensions() {
        const string pml = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace p = pml;
        XNamespace p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
        using var source = PowerPointDocument.Create();
        source.AddSlide();
        source.AddSection("Opening", 0);
        using var stream = new MemoryStream();
        stream.Write(source.ToBytes());
        stream.Position = 0;
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry original = package.GetEntry("ppt/presentation.xml")!;
            XDocument content;
            using (Stream markup = original.Open()) content = XDocument.Load(markup);
            XElement list = content.Root!.Element(p + "sldIdLst")!;
            list.Add(new XComment("Before the next real slide"));
            XElement extensions = content.Root.Element(p + "extLst") ?? new XElement(p + "extLst");
            if (extensions.Parent == null) content.Root.Add(extensions);
            extensions.Add(new XElement(p + "ext", new XAttribute("uri", "urn:test:opaque"),
                new XElement(p + "sldId", new XAttribute("id", 2147483647))));
            XElement members = extensions.Descendants(p14 + "sldIdLst").Single();
            members.Add(new XComment("Before the next section member"),
                new XElement(p14 + "extLst", new XElement(p14 + "ext", new XAttribute("uri", "urn:test:members"),
                    new XElement(p14 + "sldId", new XAttribute("id", 999)))));
            original.Delete();
            using Stream replacement = package.CreateEntry("ppt/presentation.xml").Open();
            content.Save(replacement);
        }

        stream.Position = 0;
        using var authored = PowerPointDocument.Load(stream);
        authored.AddSlides(2);
        using var result = new ZipArchive(new MemoryStream(authored.ToBytes(), writable: false));
        using Stream saved = result.GetEntry("ppt/presentation.xml")!.Open();
        XElement root = XDocument.Load(saved).Root!;
        Assert.Equal(new uint[] { 256, 257, 258 }, root.Element(p + "sldIdLst")!.Elements(p + "sldId")
            .Select(element => (uint)element.Attribute("id")!));
        XComment slideComment = Assert.Single(root.Element(p + "sldIdLst")!.Nodes().OfType<XComment>());
        Assert.Equal("Before the next real slide", slideComment.Value);
        Assert.Equal(257U, (uint)Assert.IsType<XElement>(slideComment.NextNode).Attribute("id")!);
        XElement savedMembers = root.Descendants(p14 + "sldIdLst").Single();
        Assert.Equal(new uint[] { 256, 257, 258 }, savedMembers.Elements(p14 + "sldId").Select(node => (uint)node.Attribute("id")!));
        Assert.Equal("Before the next section member", Assert.Single(savedMembers.Nodes().OfType<XComment>()).Value);
        XElement tail = savedMembers.Elements().Last();
        Assert.Equal(p14 + "extLst", tail.Name);
        Assert.Equal(999U, (uint)tail.Descendants(p14 + "sldId").Single().Attribute("id")!);
        Assert.Equal("2147483647", (string?)root.Element(p + "extLst")!.Elements(p + "ext")
            .Single(extension => (string?)extension.Attribute("uri") == "urn:test:opaque").Element(p + "sldId")!.Attribute("id"));
        Assert.False(authored.IsSdkLoaded);
    }

    private static (string Id, string Type, string Target)[] ReadRelationships(ZipArchive package, string part) {
        using Stream stream = package.GetEntry(part)!.Open();
        return XDocument.Load(stream).Root!.Elements()
            .Select(element => ((string)element.Attribute("Id")!, (string)element.Attribute("Type")!, (string)element.Attribute("Target")!))
            .ToArray();
    }

    [Fact]
    public void SingleSlideRepairsMissingSectionMembersWithoutOpeningTheSdk() {
        using var source = PowerPointDocument.Create();
        source.AddSlide().AddTitle("Opening");
        source.AddSection("Review", 0);
        PowerPointPartRef main = source.PresentationPartRef;
        OfficeXmlNode sections = main.Root.Child(OfficeXmlNamespaces.PresentationML, "extLst")
            .Child(OfficeXmlNamespaces.PresentationML, "ext").Child(PowerPointTreeSections.P14Namespace, "sectionLst");
        sections.Child(PowerPointTreeSections.P14Namespace, "section")
            .Child(PowerPointTreeSections.P14Namespace, "sldIdLst").Remove();
        main.MarkEdited();
        using var presentation = PowerPointDocument.Load(new MemoryStream(source.ToBytes(), writable: false));

        presentation.AddSlide().AddTitle("Next");
        byte[] saved = presentation.ToBytes();

        Assert.False(presentation.IsSdkLoaded);
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.Equal(2, reopened.Slides.Count);
        PowerPointSectionInfo section = Assert.Single(reopened.GetSections());
        Assert.Equal("Review", section.Name);
        Assert.Equal(new[] { 0, 1 }, section.SlideIndices);
        using var oracle = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
        Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2010).Validate(oracle));
    }

    [Fact]
    public void BatchFailureKeepsOnlyCompletedSlidesAndSectionMembers() {
        byte[] authoredBytes;
        using (PowerPointDocument authored = PowerPointDocument.Create()) {
            authored.AddSlide().AddTextBox("Opening");
            authored.AddSection("Opening", 0);
            authoredBytes = authored.ToBytes();
        }

        using var source = new MemoryStream();
        using (var original = new ZipArchive(new MemoryStream(authoredBytes, writable: false)))
        using (var package = new ZipArchive(source, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (ZipArchiveEntry entry in original.Entries) {
                using Stream input = entry.Open();
                using Stream output = package.CreateEntry(entry.FullName).Open();
                input.CopyTo(output);
            }

            var relationships = package.CreateEntry("ppt/slides/_rels/slide3.xml.rels");
            using var writer = new StreamWriter(relationships.Open());
            writer.Write("""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/" TargetMode="External"/>
                </Relationships>
                """);
        }

        source.Position = 0;
        using PowerPointDocument presentation = PowerPointDocument.Load(source);
        Assert.Throws<InvalidDataException>(() => presentation.AddSlides(2));
        Assert.False(presentation.IsSdkLoaded);
        Assert.Equal(2, presentation.Slides.Count);
        Assert.Equal(new[] { 0, 1 }, Assert.Single(presentation.GetSections()).SlideIndices);

        byte[] saved = presentation.ToBytes();
        using var result = new ZipArchive(new MemoryStream(saved, writable: false));
        Assert.NotNull(result.GetEntry("ppt/slides/slide2.xml"));
        Assert.Null(result.GetEntry("ppt/slides/slide3.xml"));
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.Equal(2, reopened.Slides.Count);
        Assert.Equal(new[] { 0, 1 }, Assert.Single(reopened.GetSections()).SlideIndices);
    }

    [Fact]
    public void BatchValidatesTheSlideIdRangeBeforeAllocatingTheResult() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        Assert.Throws<InvalidOperationException>(() => presentation.AddSlides(int.MaxValue));
        Assert.Empty(presentation.Slides);
    }

    [Fact]
    public void InvalidOrCancelledSlideRequestsDoNotCreateOrphanParts() {
        using var presentation = PowerPointDocument.Create();
        OfficeOpcEditablePackage package = presentation.EditablePackage!;
        PowerPointPartRef main = presentation.PresentationPartRef;
        int before = package.PartNames.Count();
        Assert.Throws<ArgumentOutOfRangeException>(() => presentation.AddSlide(masterIndex: -1));
        Assert.Throws<ArgumentOutOfRangeException>(() => presentation.AddSlides(2, layoutIndex: int.MaxValue));
        Assert.Throws<ArgumentOutOfRangeException>(() => presentation.AddSlides(-1));
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() => presentation.AddSlides(2, cancellationToken: cancellation.Token));
        Assert.Equal(before, package.PartNames.Count());
        Assert.Empty(presentation.Slides);
        Assert.Empty(presentation.AddSlides(0));
        presentation.AddSlide();
        SetFirstSlideId(main.Root.Tree!, 2147483646U);
        main.MarkEdited();
        int oneSlide = package.PartNames.Count();
        Assert.Throws<InvalidOperationException>(() => presentation.AddSlides(2));
        Assert.Equal(oneSlide, package.PartNames.Count());
        Assert.Single(presentation.Slides);
        Assert.Single(presentation.AddSlides(1));
        Assert.Throws<InvalidOperationException>(() => presentation.AddSlide());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void ExhaustedSlideIdsRejectCopiesWithoutChangingThePackage(int copyOperation) {
        using var presentation = PowerPointDocument.Create();
        PowerPointSlide original = presentation.AddSlide();
        original.AddTextBox("Original");
        original.Notes.Text = "Original notes";
        PowerPointPartRef part = presentation.PresentationPartRef;
        SetFirstSlideId(part.Root.Tree!, 2147483647U);
        part.MarkEdited();
        using var other = PowerPointDocument.Create();
        other.AddSlide().AddTextBox("Imported");
        string[] relationships = part.InternalRelationships().Select(edge => edge.Id).OrderBy(id => id).ToArray();
        const int p = OfficeXmlNamespaces.PresentationML;

        for (int attempt = 0; attempt < 2; attempt++) {
            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => {
                if (copyOperation == 0) presentation.DuplicateSlide(0);
                else presentation.ImportSlide(copyOperation == 1 ? presentation : other, 0);
            });
            if (copyOperation == 0) Assert.Contains("slide ID range", exception.Message, StringComparison.Ordinal);
            Assert.Equal(relationships, part.InternalRelationships().Select(edge => edge.Id).OrderBy(id => id));
            OfficeXmlNode entry = Assert.Single(part.Root.Child(p, "sldIdLst").Children(p, "sldId").ToList());
            Assert.Equal(2147483647U, entry.UInt32Attribute("id"));
            Assert.Same(original, Assert.Single(presentation.Slides));
        }

        using var saved = new MemoryStream();
        presentation.Save(saved);
        saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        Assert.Equal("Original", Assert.Single(Assert.Single(reopened.Slides).TextBoxes).Text);
        Assert.Equal("Original notes", reopened.Slides[0].Notes.Text);
        using var package = PowerPointPackageFixture.Open(reopened);
        Assert.Empty(new OpenXmlValidator().Validate(package));
    }
}
