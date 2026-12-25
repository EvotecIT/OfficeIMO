using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using Xunit;
using static OfficeIMO.Tests.PowerPointUnchangedSaveTests;

namespace OfficeIMO.Tests;

/// <summary>
/// Slide-list edits preserve presentation content and relationships in the saved package.
/// </summary>
public class PowerPointSlideOrderWithoutSdkTests {
    public static IEnumerable<object[]> CorpusPresentations() => OpenXmlSlideTextReaderTests.CorpusPresentations();

    [Theory]
    [MemberData(nameof(CorpusPresentations))]
    public void RemovesSlidesFromCorpusInTheExpectedOrder(string relativePath) {
        byte[] source = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, relativePath));
        AssertRemovedSlideOrder(source);
    }

    [Fact]
    public void RemovesAndMovesSlidesWithoutOpeningTheSdk() {
        byte[] source = CreateDeck();
        using var presentation = PowerPointDocument.Load(new MemoryStream(source));

        presentation.RemoveSlide(1);
        presentation.MoveSlide(2, 0);

        Assert.Equal(3, presentation.Slides.Count);
        string text = string.Concat(presentation.ExtractMarkdownChunks().Select(chunk => chunk.Text));
        byte[] saved = presentation.ToBytes();
        Assert.True(text.IndexOf("Fourth", StringComparison.Ordinal) < text.IndexOf("First", StringComparison.Ordinal));
        Assert.DoesNotContain("Second", text);
        Assert.DoesNotContain(ReadParts(saved).Keys, part => part.Contains("notesSlide", StringComparison.Ordinal));
    }

    [Fact]
    public void SlideEditsMadeOneAfterAnotherEachStartFromTheLastResult() {
        using var other = PowerPointDocument.Create();
        other.AddSlide().AddTextBox("Imported");
        using var presentation = PowerPointDocument.Create();
        foreach (string text in new[] { "A", "B", "C" }) presentation.AddSlide().AddTextBox(text);
        presentation.Slides[2].Notes.Text = "Notes";

        presentation.DuplicateSlide(2, 0);
        presentation.MoveSlide(3, 1);
        presentation.ImportSlide(other, 0, 2);
        presentation.RemoveSlide(3);
        presentation.AddSection("Last", 3);
        presentation.DuplicateSlide(2);
        presentation.AddSlide().AddTextBox("D");
        presentation.MoveSlide(5, 0);
        presentation.RemoveSlide(1);

        string[] expected = { "D", "C", "Imported", "Imported", "B" };
        Assert.Equal(expected, Titles(presentation));
        using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
        Assert.Equal(expected, Titles(reopened));
        Assert.Equal("Notes", reopened.Slides[1].Notes.Text);

        static IEnumerable<string> Titles(PowerPointDocument document) => document.Slides.Select(slide => slide.TextBoxes.Single().Text);
    }

    [Fact]
    public void KeepsSectionsInLineWithTheSlides() {
        byte[] source;
        using (var created = PowerPointDocument.Load(new MemoryStream(CreateDeck()))) {
            created.AddSection("Opening", 0);
            created.AddSection("Middle", 1);
            created.AddSection("Closing", 3);
            source = created.ToBytes();
        }

        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        presentation.MoveSlide(0, 2);
        presentation.RemoveSlide(3);

        Assert.Equal(new[] { "Middle", "Opening" }, presentation.GetSections().Select(section => section.Name));
    }

    [Fact]
    public void TheSlidesAfterAnEditAreTheEditedOnes() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()));
        presentation.RemoveSlide(0);
        presentation.MoveSlide(0, 2);

        Assert.Equal(new[] { "Third slide", "Fourth slide", "Second slide" },
            presentation.Slides.Select(slide => slide.TextBoxes.Single().Text));
    }

    [Theory]
    [InlineData(0, 3, new[] { 1, 2, 3, 0 })]
    [InlineData(3, 0, new[] { 3, 0, 1, 2 })]
    public void MoveKeepsOpaqueSlideListMarkup(int from, int to, int[] order) {
        const string partName = "ppt/presentation.xml";
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XNamespace vendor = "urn:fixture:slide-list";
        var extension = new XElement(p + "extLst", new XElement(p + "ext",
            new XAttribute("uri", vendor.NamespaceName), new XElement(p + "sldId", new XAttribute("id", "999"))));
        var compatibility = new XElement(mc + "AlternateContent",
            new XAttribute(XNamespace.Xmlns + "test", vendor.NamespaceName),
            new XElement(mc + "Choice", new XAttribute("Requires", "test"),
                new XElement(p + "sldId", new XAttribute("id", "998"))),
            new XElement(mc + "Fallback", new XElement(vendor + "fallback")));
        byte[] decorated = PackageEntries.Rewrite(CreateDeck(), partName, xml => {
            XDocument document = XDocument.Parse(xml);
            XElement list = document.Root!.Element(p + "sldIdLst")!;
            list.Elements().First().AddAfterSelf(new XComment("keep this comment"), compatibility);
            list.Add(extension);
            return document.ToString(SaveOptions.DisableFormatting);
        });
        string[] expected = { "First slide", "Second slide", "Third slide", "Fourth slide" };

        using var presentation = PowerPointDocument.Load(new MemoryStream(decorated));
        presentation.MoveSlide(from, to);
        byte[] saved = presentation.ToBytes();

        Assert.Equal(order.Select(index => expected[index]),
            presentation.Slides.Select(slide => slide.TextBoxes.Single().Text));
        XElement list = PackageEntries.ReadXml(saved, partName).Root!.Element(p + "sldIdLst")!;
        XElement input = PackageEntries.ReadXml(decorated, partName).Root!.Element(p + "sldIdLst")!;
        Assert.True(XNode.DeepEquals(input.Element(mc + "AlternateContent"), list.Element(mc + "AlternateContent")));
        Assert.True(XNode.DeepEquals(input.Element(p + "extLst"), list.Elements().Last()));
        Assert.Equal("keep this comment", Assert.Single(list.Nodes().OfType<XComment>()).Value);
        Assert.Equal(order.Select(index => input.Elements(p + "sldId").ElementAt(index).Attribute("id")!.Value),
            list.Elements(p + "sldId").Select(entry => entry.Attribute("id")!.Value));
    }

    [Fact]
    public void AppendingADuplicateLeavesTheTerminalExtensionLast() {
        const int p = OfficeXmlNamespaces.PresentationML;
        using var presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddTitle("First");
        var part = presentation.PresentationPartRef;
        OfficeXmlNode list = part.Root.Child(p, "sldIdLst");
        OfficeXmlNode extensions = list.Append(list.CreateElement(p, "extLst"));
        OfficeXmlNode extension = extensions.Append(extensions.CreateElement(p, "ext"));
        extension.SetAttribute("uri", "urn:fixture:copy-slide");
        extension.Append(extension.CreateElement(p, "sldId")).SetAttribute("id", "999");
        part.MarkEdited();

        presentation.DuplicateSlide(0);
        byte[] saved = presentation.ToBytes();

        XNamespace ns = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XElement savedList = PackageEntries.ReadXml(saved, "ppt/presentation.xml").Root!.Element(ns + "sldIdLst")!;
        Assert.Equal(new[] { ns + "sldId", ns + "sldId", ns + "extLst" }, savedList.Elements().Select(node => node.Name));
        Assert.Equal("999", (string?)savedList.Element(ns + "extLst")?.Element(ns + "ext")?.Element(ns + "sldId")?.Attribute("id"));
    }

    [Fact]
    public void RemovingASlideLeavesItsOpaqueListMarkupUntouched() {
        const string partName = "ppt/presentation.xml";
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        byte[] source = PackageEntries.Rewrite(CreateDeck(), partName, xml => {
            XDocument document = XDocument.Parse(xml);
            XElement list = document.Root!.Element(p + "sldIdLst")!;
            XElement removed = list.Elements(p + "sldId").ElementAt(1);
            removed.AddBeforeSelf(new XComment("keep this comment"));
            list.Add(new XElement(p + "extLst", new XElement(p + "ext",
                new XAttribute("uri", "urn:fixture:remove-slide"), new XElement(removed))));
            return document.ToString(SaveOptions.DisableFormatting);
        });
        using var presentation = PowerPointDocument.Load(new MemoryStream(source, writable: false));

        presentation.RemoveSlide(1);
        byte[] saved = presentation.ToBytes();

        XElement initial = PackageEntries.ReadXml(source, partName).Root!.Element(p + "sldIdLst")!;
        XElement listAfter = PackageEntries.ReadXml(saved, partName).Root!.Element(p + "sldIdLst")!;
        Assert.Equal(3, listAfter.Elements(p + "sldId").Count());
        Assert.True(XNode.DeepEquals(initial.Element(p + "extLst"), listAfter.Elements().Last()));
        Assert.Equal("keep this comment", Assert.Single(listAfter.Nodes().OfType<XComment>()).Value);
        Assert.DoesNotContain("ppt/slides/slide2.xml", ReadParts(saved).Keys);
    }

    [Fact]
    public void ARemovedSlideACallerKeepsDoesNotReachASlideThatReusesItsPart() {
        // Slide parts 1, 3 and 4: the next new slide part after removing slide 4 is slide4.xml again.
        byte[] gapped;
        using (var source = PowerPointDocument.Load(new MemoryStream(CreateDeck()))) {
            source.RemoveSlide(1);
            gapped = source.ToBytes();
        }
        using var presentation = PowerPointDocument.Load(new MemoryStream(gapped));
        PowerPointSlide removed = presentation.Slides[2];
        presentation.RemoveSlide(2);
        PowerPointSlide copy = presentation.DuplicateSlide(0);
        Assert.Contains("ppt/slides/slide4.xml", ReadParts(presentation.ToBytes()).Keys);

        Assert.Throws<InvalidOperationException>(() => removed.Hidden = true);

        Assert.False(copy.Hidden);
        Assert.Equal("First slide", copy.TextBoxes.Single().Text);
    }

    [Theory]
    [InlineData("custom show")]
    [InlineData("comment")]
    [InlineData("shared comment author")]
    [InlineData("link")]
    public void SlideRemovalRetainsOtherSlidesWithRelatedContent(string variant) {
        byte[] source;
        using (var created = PowerPointDocument.Load(new MemoryStream(CreateDeck()))) {
            if (variant == "custom show") created.AddCustomShow("Short", new[] { created.Slides[0], created.Slides[2] });
            if (variant is "comment" or "shared comment author") {
                var author = new PowerPointCommentAuthor("Reviewer", "RV");
                if (variant == "shared comment author") created.Slides[2].AddClassicComment("Keep this", author);
                created.Slides[0].AddClassicComment("Check this", author);
            }
            if (variant == "link") created.Slides[1].TextBoxes.Single().Hyperlink(created.Slides[0]);
            source = created.ToBytes();
        }

        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        presentation.RemoveSlide(0);

        using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes(), writable: false));
        Assert.Equal(new[] { "Second slide", "Third slide", "Fourth slide" },
            reopened.Slides.Select(slide => slide.TextBoxes.Single().Text));
    }

    [Fact]
    public void SlideRemovalUnlinksShapesRunsAndUnusedEdgesInTheOwnedPackage() {
        using var source = PowerPointDocument.Create();
        PowerPointSlide first = source.AddSlide();
        PowerPointSlide target = source.AddSlide();
        PowerPointSlide text = source.AddSlide();
        PowerPointSlide unused = source.AddSlide();
        PowerPointAutoShape linkedShape = first.AddRectangle(OfficeLength.Points(20), OfficeLength.Points(20),
            OfficeLength.Points(120), OfficeLength.Points(40));
        linkedShape.Hyperlink(target);
        PowerPointAutoShape keptShape = first.AddRectangle(OfficeLength.Points(20), OfficeLength.Points(80),
            OfficeLength.Points(120), OfficeLength.Points(40));
        keptShape.Hyperlink(text);
        PowerPointTextBox textBox = text.AddTextBox("Go to the removed slide");
        PowerPointTextRun run = textBox.Paragraphs.Single().Runs.Single();
        run.Hyperlink(target);
        target.AddTextBox("Return").Paragraphs.Single().Runs.Single().Hyperlink(first);
        PowerPointCustomShow show = source.AddCustomShow("Only target", new[] { target });

        const string unusedRelationship = "rIdUnusedRemovedSlide";
        string firstPart = first.PartRef.Name;
        string targetPart = target.PartRef.Name;
        string textPart = text.PartRef.Name;
        string unusedPart = unused.PartRef.Name;
        string firstRelationship = string.Empty;
        string runRelationship = string.Empty;
        byte[] linkedDeck = PowerPointPackageFixture.Edit(source, package => {
            var firstSlide = PowerPointPackageFixture.FindSlidePart(package, first);
            var targetSlide = PowerPointPackageFixture.FindSlidePart(package, target);
            var textSlide = PowerPointPackageFixture.FindSlidePart(package, text);
            var unusedSlide = PowerPointPackageFixture.FindSlidePart(package, unused);
            A.HyperlinkOnClick combinedAction = firstSlide.Slide.CommonSlideData!.ShapeTree!
                .Elements<P.Shape>().First().NonVisualShapeProperties!.NonVisualDrawingProperties!.GetFirstChild<A.HyperlinkOnClick>()!;
            combinedAction.Action = "ppaction://customshow?id=" + show.Id;
            firstRelationship = combinedAction.Id!.Value!;
            runRelationship = textSlide.GetIdOfPart(targetSlide);
            P.TextBody textBody = textSlide.Slide.CommonSlideData!.ShapeTree!.Elements<P.Shape>().Single().TextBody!;
            textBody.ListStyle ??= new A.ListStyle();
            textBody.ListStyle.Append(new A.Level1ParagraphProperties(new A.DefaultRunProperties(new A.HyperlinkOnClick {
                Id = runRelationship,
                Action = "ppaction://hlinksldjump"
            })));
            unusedSlide.AddPart(targetSlide, unusedRelationship);
        });

        using var input = OfficeOpcEditablePackage.Open(new MemoryStream(linkedDeck, writable: false));
        OfficeXmlTree textTree = input.GetXml(textPart);
        var textRoot = new OfficeXmlNode(textTree, textTree.Root);
        const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML, r = OfficeXmlNamespaces.Relationships;
        OfficeXmlNode extensions = textRoot.Child(p, "extLst");
        if (extensions.IsNone) extensions = textRoot.Append(textRoot.CreateElement(p, "extLst"));
        OfficeXmlNode payload = extensions.Append(extensions.CreateElement(p, "ext"));
        payload.SetAttribute("uri", "urn:fixture:inbound-link-decoy");
        OfficeXmlNode decoy = payload.Append(payload.CreateElement(a, "hlinkClick"));
        decoy.SetAttribute(r, "id", runRelationship);
        using var packaged = new MemoryStream();
        input.Save(packaged);
        byte[] authored = packaged.ToArray();

        using var presentation = PowerPointDocument.Load(new MemoryStream(authored, writable: false));
        PowerPointTextRun heldRun = presentation.Slides[2].TextBoxes.Single().Paragraphs.Single().Runs.Single();
        PowerPointSlide heldTarget = presentation.Slides[1];
        presentation.RemoveSlide(1);
        Assert.Empty(presentation.CustomShows);
        Assert.DoesNotContain(heldTarget, presentation.Slides);
        Assert.Null(heldRun.Hyperlink);
        byte[] output = presentation.ToBytes();

        using var saved = OfficeOpcEditablePackage.Open(new MemoryStream(output, writable: false));
        Assert.False(saved.PartExists(targetPart));
        Assert.DoesNotContain(firstRelationship, ReadRelationshipIds(saved, firstPart));
        Assert.DoesNotContain(runRelationship, ReadRelationshipIds(saved, textPart));
        Assert.DoesNotContain(unusedRelationship, ReadRelationshipIds(saved, unusedPart));
        OfficeXmlTree savedText = saved.GetXml(textPart);
        var savedRoot = new OfficeXmlNode(savedText, savedText.Root);
        Assert.Empty(savedRoot.ContentDescendants(a, "hlinkClick"));
        Assert.Equal(runRelationship, savedRoot.Child(p, "extLst").Child(p, "ext").Child(a, "hlinkClick").Attribute(r, "id"));

        OfficeXmlTree firstTree = saved.GetXml(firstPart);
        var firstRoot = new OfficeXmlNode(firstTree, firstTree.Root);
        Assert.Single(firstRoot.ContentDescendants(a, "hlinkClick"));

        static IEnumerable<string?> ReadRelationshipIds(OfficeOpcEditablePackage package, string part) {
            OfficeXmlTree tree = package.GetRelationships(part);
            return new OfficeXmlNode(tree, tree.Root).Children(OfficeXmlNamespaces.PackageRelationships, "Relationship").ToList()
                .Select(relationship => relationship.Attribute("Id"));
        }
    }

    [Fact]
    public void SlideRemovalDoesNotRetainAnImageOwnedOnlyByTheRemovedSlide() {
        using var source = PowerPointDocument.Create();
        PowerPointSlide first = source.AddSlide();
        PowerPointSlide removed = source.AddSlide();
        first.AddTextBox("Go to the removed slide").Hyperlink(removed);
        string imageName = string.Empty;
        byte[] bytes = PowerPointPackageFixture.Edit(source, package => {
            SlidePart owner = PowerPointPackageFixture.FindSlidePart(package, removed);
            ImagePart image = owner.AddImagePart(ImagePartType.Png);
            using (var asset = new MemoryStream(Convert.FromBase64String(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="))) {
                image.FeedData(asset);
            }
            imageName = image.Uri.OriginalString;
            PowerPointPackageFixture.FindSlidePart(package, first).AddHyperlinkRelationship(
                new Uri(OfficeOpcPartNames.GetRelativeTarget(first.PartRef.Name, imageName), UriKind.Relative), false, "rIdImageReference");
        });

        using var presentation = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));
        presentation.RemoveSlide(1);

        using var saved = OfficeOpcPackage.Open(new MemoryStream(presentation.ToBytes(), writable: false));
        Assert.False(saved.PartExists(imageName));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SlideRemovalRejectsMalformedRelationshipIdentifiersWithoutChangingTheDeck(bool duplicateOnUnlinkedSlide) {
        using var source = PowerPointDocument.Create();
        PowerPointSlide first = source.AddSlide();
        PowerPointSlide removed = source.AddSlide();
        PowerPointSlide unrelated = source.AddSlide();
        byte[] authored = PowerPointPackageFixture.Edit(source, package => {
            PowerPointPackageFixture.FindSlidePart(package, first).AddPart(
                PowerPointPackageFixture.FindSlidePart(package, removed), "rIdUnusedInbound");
            SlidePart unrelatedPart = PowerPointPackageFixture.FindSlidePart(package, unrelated);
            unrelatedPart.AddHyperlinkRelationship(new Uri("https://example.test/one"), true, "rIdExternalOne");
            unrelatedPart.AddHyperlinkRelationship(new Uri("https://example.test/two"), true, "rIdExternalTwo");
        });
        using var edit = OfficeOpcEditablePackage.Open(new MemoryStream(authored, writable: false));
        OfficeXmlTree tree = edit.GetRelationships((duplicateOnUnlinkedSlide ? unrelated : first).PartRef.Name);
        string originalId = duplicateOnUnlinkedSlide ? "rIdExternalTwo" : "rIdUnusedInbound";
        const int ns = OfficeXmlNamespaces.PackageRelationships;
        var relationshipRoot = new OfficeXmlNode(tree, tree.Root);
        OfficeXmlNode edge = Assert.Single(relationshipRoot.Children(ns, "Relationship").ToList(),
            node => node.Attribute("Id") == originalId);
        edge.SetAttribute("Id", duplicateOnUnlinkedSlide ? "rIdExternalOne" : "bad id");
        using var corrupt = new MemoryStream();
        edit.Save(corrupt);
        byte[] bytes = corrupt.ToArray();

        using var presentation = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));
        Assert.Throws<InvalidDataException>(() => presentation.RemoveSlide(1));
        Assert.Equal(3, presentation.Slides.Count);
    }

    // Opt-in, as the other corpus checks: OFFICEIMO_PPTX_CORPUS names a folder of presentations.
    [Fact]
    public void RemovesSlidesFromExternalCorpusInTheExpectedOrder() {
        string? folder = Environment.GetEnvironmentVariable("OFFICEIMO_PPTX_CORPUS");
        if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) return;
        var failures = new List<string>();
        foreach (string path in Directory.EnumerateFiles(folder, "*.pptx", SearchOption.AllDirectories).OrderBy(file => file, StringComparer.Ordinal)) {
            byte[] source = File.ReadAllBytes(path);
            try {
                using (PowerPointDocument.Load(new MemoryStream(source))) { }
            } catch (Exception) {
                continue;
            }
            Exception? failure = Record.Exception(() => AssertRemovedSlideOrder(source));
            if (failure != null) failures.Add(path + ": " + failure.Message);
        }
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures.Take(40)));
    }

    private static void AssertRemovedSlideOrder(byte[] source) {
        using var original = PowerPointDocument.Load(new MemoryStream(source, writable: false));
        string[] names = original.Slides.Select(slide => slide.PartRef.Name).ToArray();
        if (names.Length == 0) return;
        foreach (int index in new[] { 0, names.Length / 2, names.Length - 1 }.Distinct()) {
            using var edited = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            edited.RemoveSlide(index);
            using var saved = PowerPointDocument.Load(new MemoryStream(edited.ToBytes(), writable: false));
            Assert.Equal(names.Where((_, position) => position != index), saved.Slides.Select(slide => slide.PartRef.Name));
        }
    }

    private static byte[] CreateDeck() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.AddSlide().AddTextBox("First slide");
        PowerPointSlide second = presentation.AddSlide();
        second.AddTextBox("Second slide");
        second.Notes.Text = "Speaker note";
        presentation.AddSlide().AddTextBox("Third slide");
        presentation.AddSlide().AddTextBox("Fourth slide");
        return presentation.ToBytes();
    }
}
