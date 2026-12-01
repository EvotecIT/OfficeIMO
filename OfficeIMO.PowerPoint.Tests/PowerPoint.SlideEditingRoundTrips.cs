using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointSlideEditingRoundTripTests {
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    [Fact]
    public void RemovingASlideClearsBothIncomingRelationshipIdsFromTheSameSlide() {
        const string secondId = "rIdSecondSlideJump";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var source = PowerPointDocument.Create();
        PowerPointSlide surviving = source.AddSlide();
        PowerPointSlide removed = source.AddSlide();
        PowerPointSlide retainedTarget = source.AddSlide();
        retainedTarget.AddTextBox("Destination");
        surviving.AddTextBox("First removed link").SetHyperlink(removed);
        surviving.AddTextBox("Second removed link").SetHyperlink(removed);
        surviving.AddTextBox("Retained link").SetHyperlink(retainedTarget);
        string ownerName = surviving.PartRef.Name;
        string removedName = removed.PartRef.Name;
        using var input = OfficeOpcEditablePackage.Open(new MemoryStream(source.ToBytes()));
        input.AddRelationship(ownerName, PowerPointPartRef.SlideRelationshipType, removedName, id: secondId);
        XElement root = XElement.Parse(Encoding.UTF8.GetString(input.ReadPartBytes(ownerName)));
        root.Descendants(A + "hlinkClick").ElementAt(1).SetAttributeValue(r + "id", secondId);
        byte[] markup = Encoding.UTF8.GetBytes(root.ToString(SaveOptions.DisableFormatting));
        input.ReplacePart(ownerName, markup, markup.Length);
        using var fixture = new MemoryStream();
        input.Save(fixture);
        fixture.Position = 0;
        using var deck = PowerPointDocument.Load(fixture);
        Assert.Equal(2, deck.Slides[0].PartRef.InternalRelationships(PowerPointPartRef.SlideRelationshipType)
            .Count(link => link.TargetPart.Name == removedName));

        deck.RemoveSlide(1);

        byte[] saved = deck.ToBytes();
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        Assert.Equal(2, reopened.Slides.Count);
        Assert.Equal("Destination", Assert.Single(reopened.Slides[1].TextBoxes).Text);
        Assert.Equal(new[] { "First removed link", "Second removed link", "Retained link" },
            reopened.Slides[0].TextBoxes.Select(box => box.Text));
        PowerPointPartRef owner = reopened.Slides[0].PartRef;
        PowerPointRelationship link = Assert.Single(owner.InternalRelationships(PowerPointPartRef.SlideRelationshipType));
        Assert.Equal(reopened.Slides[1].PartRef, link.TargetPart);
        XElement savedRoot = XElement.Parse(Encoding.UTF8.GetString(owner.ReadBytes()));
        XElement action = Assert.Single(savedRoot.Descendants(A + "hlinkClick"));
        Assert.Equal(link.Id, (string?)action.Attribute(r + "id"));
        using var savedPackage = OfficeOpcEditablePackage.Open(new MemoryStream(saved));
        Assert.False(savedPackage.PartExists(removedName));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RemovingASlideClearsIncomingTableCellActions(bool alternate) {
        using var source = PowerPointDocument.Create();
        var surviving = source.AddSlide();
        var removed = source.AddSlide();
        surviving.AddTable(1, 1).GetCell(0, 0).AddText("Go to slide").SetHyperlink(removed);
        byte[] bytes = source.ToBytes();
        if (alternate) {
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(bytes));
            string name = surviving.PartRef.Name;
            XElement root = XElement.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(name)));
            var frame = root.Descendants(P + "graphicFrame").Single();
            frame.ReplaceWith(new XElement(Mc + "AlternateContent",
                new XElement(Mc + "Choice", new XAttribute("Requires", "p"), new XAttribute(XNamespace.Xmlns + "p", P.NamespaceName), new XElement(frame)),
                new XElement(Mc + "Fallback", new XElement(frame))));
            byte[] markup = Encoding.UTF8.GetBytes(root.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(name, markup, markup.Length);
            using var fixture = new MemoryStream();
            package.Save(fixture);
            bytes = fixture.ToArray();
        }
        using var deck = PowerPointDocument.Load(new MemoryStream(bytes));
        deck.RemoveSlide(1);

        using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        PowerPointSlide slide = Assert.Single(reopened.Slides);
        XElement saved = XElement.Parse(Encoding.UTF8.GetString(slide.PartRef.ReadBytes()));
        Assert.Empty(saved.Descendants(A + "hlinkClick"));
        Assert.Empty(slide.PartRef.InternalRelationships(PowerPointPartRef.SlideRelationshipType));
        Assert.Equal(Enumerable.Repeat("Go to slide", alternate ? 2 : 1),
            saved.Descendants(A + "t").Select(text => text.Value).Where(text => text.Length > 0));
    }

    [Fact]
    public void ClearingCorpusTransitionRemovesItsFadeFallback() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Assets", "PowerPointTemplates", "TransitionsThemes.pptx");
        using var deck = PowerPointDocument.Load(path, new PowerPointLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        PowerPointSlide slide = deck.Slides[10];
        Assert.Equal(PowerPointSlideTransition.WarpIn, slide.Transition);
        slide.Transition = PowerPointSlideTransition.None;

        using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        PowerPointSlide saved = reopened.Slides[10];
        Assert.Equal(PowerPointSlideTransition.None, saved.Transition);
        Assert.Empty(XElement.Parse(Encoding.UTF8.GetString(saved.PartRef.ReadBytes())).Descendants(P + "transition"));
    }

    [Fact]
    public void PlaybackSettingsReachTheCorpusTransitionFallback() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Assets", "PowerPointTemplates", "TransitionsThemes.pptx");
        using var deck = PowerPointDocument.Load(path, new PowerPointLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        PowerPointSlide slide = deck.Slides[10];
        slide.TransitionSpeed = PowerPointSlideTransitionSpeed.Fast;
        slide.TransitionDurationSeconds = 1.25;
        slide.TransitionAdvanceOnClick = false;
        slide.TransitionAdvanceAfterSeconds = 3;

        using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        XElement root = XElement.Parse(Encoding.UTF8.GetString(reopened.Slides[10].PartRef.ReadBytes()));
        XElement fallback = root.Elements(Mc + "AlternateContent").Elements(Mc + "Fallback").Elements(P + "transition").Single();
        Assert.NotNull(fallback.Element(P + "fade"));
        Assert.Equal("fast", (string?)fallback.Attribute("spd"));
        Assert.Equal("1250", (string?)fallback.Attribute(XName.Get("dur", "http://schemas.microsoft.com/office/powerpoint/2010/main")));
        Assert.Equal("0", (string?)fallback.Attribute("advClick"));
        Assert.Equal("3000", (string?)fallback.Attribute("advTm"));
    }

    [Theory]
    [InlineData("add")]
    [InlineData("duplicate")]
    [InlineData("import")]
    public void StrictSlideListAllowsRemovalAfterAddingASlide(string operation) {
        using var source = PowerPointDocument.Create();
        source.AddSlide().AddTextBox("First");
        source.AddSlide().AddTextBox("Second");
        using var deck = PowerPointDocument.Load(new MemoryStream(PowerPointUnchangedSaveTests.CreateStrictDeck(source.ToBytes())));
        PowerPointSlide added = operation switch {
            "add" => deck.AddSlide(),
            "duplicate" => deck.DuplicateSlide(1),
            _ => deck.ImportSlide(source, 1)
        };
        added.AddTextBox("Retained");
        deck.RemoveSlide(0);

        using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        Assert.Equal(2, reopened.Slides.Count);
        Assert.Equal("Second", Assert.Single(reopened.Slides[0].TextBoxes).Text);
        Assert.Contains(reopened.Slides[1].TextBoxes, shape => shape.Text == "Retained");
    }

    [Fact]
    public void HeldContinuationCellParagraphAndRunSurviveRemovingTheFirstSlide() {
        using var deck = PowerPointDocument.Create();
        var first = deck.AddSlide();
        var table = first.AddTable(2, 1);
        table.GetCell(0, 0).Text = "First";
        var cell = table.GetCell(1, 0);
        var heldRow = table.GetRow(1);
        cell.Text = "Second";
        var layout = new PowerPointLayoutNativeTable(table, headers: false);
        var rows = layout.Rows;
        var next = deck.AddSlide();
        layout.Slice(rows, new[] { rows[0] }).Bind(first, first.AddTable(1, 1));
        layout.Slice(rows, new[] { rows[1] }).Bind(next, next.AddTable(1, 1));
        PowerPointParagraph paragraph = Assert.Single(cell.Paragraphs);
        PowerPointTextRun run = Assert.Single(cell.Runs);
        PowerPointParagraph paragraphFromRow = Assert.Single(heldRow.GetCell(0).Paragraphs);

        deck.RemoveSlide(0);
        Assert.Equal("Second", paragraph.Text);
        run.Text = "Revised continuation";
        paragraphFromRow.AddText("!");

        using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        PowerPointTable retained = Assert.Single(Assert.Single(reopened.Slides).Tables);
        Assert.Equal("Revised continuation!", retained.GetCell(0, 0).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CopyingASlideHandlesLinksOwnedByAClonedLayout(bool export) {
        using var source = PowerPointDocument.Create();
        var layout = source.SlideMasters[0].AddLayout("Linked layout");
        var entry = source.AddSlide(layout);
        entry.AddTextBox("Entry");
        var dependency = source.AddSlide();
        dependency.AddTextBox("Destination");
        var button = layout.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(10),
            OfficeLength.Points(10), OfficeLength.Points(40), OfficeLength.Points(20));
        var drawing = PowerPointShape.NonVisualDrawingElement(button.XmlElement, create: false);
        var action = drawing.Append(drawing.CreateElement(OfficeXmlNamespaces.DrawingML, "hlinkClick"));
        action.SetAttribute(OfficeXmlNamespaces.Relationships, "id", layout.PartRef.GetOrAddSlideRelationship(dependency.PartRef));
        action.SetAttribute("action", "ppaction://hlinksldjump");
        layout.PartRef.MarkEdited();

        using var stream = new MemoryStream();
        if (export) {
            source.ExportSlide(0, stream);
        } else {
            using var deck = PowerPointDocument.Create();
            deck.ImportSlide(source, 0);
            deck.Save(stream);
        }
        stream.Position = 0;
        using var reopened = PowerPointDocument.Load(stream);
        Assert.Equal(export ? new[] { "Entry" } : new[] { "Entry", "Destination" },
            reopened.Slides.Select(slide => Assert.Single(slide.TextBoxes).Text));
        PowerPointPartRef cloned = reopened.Slides[0].PartRef.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
        var links = cloned.InternalRelationships(PowerPointPartRef.SlideRelationshipType);
        var actions = cloned.Root.Descendants(OfficeXmlNamespaces.DrawingML, "hlinkClick");
        if (export) {
            Assert.Empty(links);
            Assert.Empty(actions);
            return;
        }
        var link = Assert.Single(links);
        Assert.Equal(reopened.Slides[1].PartRef, link.TargetPart);
        var savedAction = Assert.Single(actions);
        Assert.Equal(link.Id, savedAction.Attribute(OfficeXmlNamespaces.Relationships, "id"));
    }

    [Fact]
    public void AnimationAllocationReservesIdsInThePreservedFallback() {
        using var source = PowerPointDocument.Create();
        var slide = source.AddSlide();
        slide.AddRotationAnimation(slide.AddTextBox("Rotate"), 15);
        string name = slide.PartRef.Name.TrimStart('/');
        byte[] bytes = PowerPointUnchangedSaveTests.Rewrite(source.ToBytes(), name, xml => {
            var root = XElement.Parse(xml);
            var list = root.Element(P + "timing")!.Element(P + "tnLst")!;
            list.Add(new XElement(Mc + "AlternateContent",
                new XElement(Mc + "Choice", new XAttribute("Requires", "p"), new XAttribute(XNamespace.Xmlns + "p", P.NamespaceName)),
                new XElement(Mc + "Fallback", new XElement(P + "par", new XElement(P + "cTn", new XAttribute("id", "4"))))));
            return root.ToString(SaveOptions.DisableFormatting);
        });
        using var deck = PowerPointDocument.Load(new MemoryStream(bytes));
        var active = Assert.Single(deck.Slides);
        var action = active.AddRotationAnimation(Assert.Single(active.TextBoxes), 90);

        using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        var saved = XElement.Parse(Encoding.UTF8.GetString(reopened.Slides[0].PartRef.ReadBytes()));
        Assert.Equal(5U, action.TimingId);
        Assert.Single(saved.Descendants(P + "cTn"), node => (string?)node.Attribute("id") == "4");
        Assert.Single(saved.Descendants(P + "cTn"), node => (string?)node.Attribute("id") == "5");
    }

    [Fact]
    public void RemovingAModernCommentPreservesItsLeadingXmlMarkup() {
        using var source = PowerPointDocument.Create();
        var slide = source.AddSlide();
        var author = new PowerPointCommentAuthor("Reviewer", "R");
        source.AddModernComment(slide, author, "Remove");
        source.AddModernComment(slide, author, "Keep");
        string name = PowerPointPackageFixture.ModernComments(slide).Name.TrimStart('/');
        byte[] bytes = PowerPointUnchangedSaveTests.Rewrite(source.ToBytes(), name, xml => {
            var root = XElement.Parse(xml);
            root.Elements().First().AddBeforeSelf(new XComment("producer note"), new XProcessingInstruction("producer", "review"));
            return root.ToString(SaveOptions.DisableFormatting);
        });
        using var deck = PowerPointDocument.Load(new MemoryStream(bytes));
        deck.GetModernComments(deck.Slides[0]).Single(comment => comment.Text == "Remove").Remove();

        using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        Assert.Equal("Keep", Assert.Single(reopened.GetModernComments(reopened.Slides[0])).Text);
        var saved = XElement.Parse(Encoding.UTF8.GetString(PowerPointPackageFixture.ModernComments(reopened.Slides[0]).ReadBytes()));
        Assert.Equal("producer note", Assert.Single(saved.Nodes().OfType<XComment>()).Value);
        Assert.Equal("review", Assert.Single(saved.Nodes().OfType<XProcessingInstruction>()).Data);
    }

    [Fact]
    public void TransitionChoiceCanRequireBothPresentationAndDrawingExtensions() {
        using var source = PowerPointDocument.Create();
        var slide = source.AddSlide();
        slide.Transition = PowerPointSlideTransition.Morph;
        string name = slide.PartRef.Name.TrimStart('/');
        byte[] bytes = PowerPointUnchangedSaveTests.Rewrite(source.ToBytes(), name, xml => {
            var root = XElement.Parse(xml);
            var choice = root.Descendants(Mc + "Choice").Single();
            choice.SetAttributeValue(XNamespace.Xmlns + "a14", "http://schemas.microsoft.com/office/drawing/2010/main");
            choice.SetAttributeValue("Requires", "p159 a14");
            return root.ToString(SaveOptions.DisableFormatting);
        });
        using var deck = PowerPointDocument.Load(new MemoryStream(bytes));
        deck.Slides[0].TransitionSpeed = PowerPointSlideTransitionSpeed.Fast;

        using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        Assert.Equal(PowerPointSlideTransition.Morph, reopened.Slides[0].Transition);
        Assert.Equal(PowerPointSlideTransitionSpeed.Fast, reopened.Slides[0].TransitionSpeed);
    }
}
