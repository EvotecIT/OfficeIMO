using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void SearchRangesEditTheBodyAndFootnotesWithoutLosingTheirHandlesOrMarkup() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string notesPart = "word/footnotes.xml";
        EditPart(fixture, notesPart, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement footnote = root.Elements(W + "footnote").Single(note => (string?)note.Attribute(W + "id") == "1");
            footnote.Element(W + "p")!.Add(new XElement(Custom + "payload", new XElement(Mc + "AlternateContent",
                new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback")))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordRange body = Assert.Single(document.Find("This is more").Ranges);
        WordRange note = Assert.Single(document.Find("first footnote").Ranges);
        WordParagraph held = document.AddParagraph("Other pending text");
        document.AddSection();
        body.Replace("Revised body").Format(paragraph => paragraph.SetBold());
        WordBookmark bookmark = body.AddBookmark("OwnedRange");
        body.AddHyperLink("OwnedRange");
        note.Replace("amended footnote");
        Assert.Equal("Revised body", bookmark.GetRange().Text);
        held.Text = "Retained body edit";

        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        Assert.True(document.IsSdkDeferred);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal("Revised body", Assert.Single(reopened.Find("Revised body").Ranges).Text);
        Assert.Equal("amended footnote", Assert.Single(reopened.Find("amended footnote").Ranges).Text);
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Retained body edit");
        Assert.True(reopened.IsSdkDeferred);

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(notesPart)!.Open();
        XElement branches = XDocument.Load(xml).Descendants(Custom + "payload").Single().Element(Mc + "AlternateContent")!;
        Assert.Equal(new[] { "choice", "fallback" }, branches.Elements().Select(branch => branch.Value));
    }

    [Fact]
    public void CleanupCombinesRunsOnTheOwnedPackageAndPreservesProducerAnnotations() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string part = "word/document.xml";
        const string id = "11AABBCC";
        EditPart(fixture, part, root => root.Element(W + "body")!.AddFirst(
            new XElement(W + "p", new XAttribute(W14 + "paraId", id),
                new XElement(W + "r", new XElement(W + "t", "Cleanup")),
                new XComment("Keep this annotation"),
                new XElement(W + "r", new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), " test")))));
        using WordDocument document = WordDocument.Load(fixture);
        Assert.True(document.CleanupDocument(WordDocumentCleanupOptions.MergeIdenticalRuns) > 0);
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal("Cleanup test", Assert.Single(reopened.Find("Cleanup test").Ranges).Text);
        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XElement paragraph = XDocument.Load(xml).Descendants(W + "p").Single(node => (string?)node.Attribute(W14 + "paraId") == id);
        Assert.Single(paragraph.Elements(W + "r"));
        Assert.Equal("Keep this annotation", Assert.Single(paragraph.Nodes().OfType<XComment>()).Value);
    }

    [Fact]
    public void HeldRangesReplayOwnedAndSdkEditsInOrderAcrossHandoff() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using WordDocument document = WordDocument.Load(fixture);
        document.AddParagraph("ZZMARK ZZMARK ZZMARK");
        IReadOnlyList<WordRange> ranges = document.Find("ZZMARK").Ranges;
        Assert.Equal(3, ranges.Count);
        ranges[0].Replace("Original first replacement");
        _ = document._wordprocessingDocument;
        Assert.Equal("ZZMARK", ranges[1].Text);
        ranges[1].Replace("Middle");
        Assert.Equal("ZZMARK", ranges[2].Text);
        ranges[2].Replace("Last");

        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordRange result = Assert.Single(reopened.Find("Original first replacement Middle Last").Ranges);
        Assert.Equal("Original first replacement Middle Last", result.Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CleanupDoesNotMergeAcrossAnAnnotationInsideARun(bool openSdk) {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string part = "word/document.xml";
        const string id = "11AABBCC";
        EditPart(fixture, part, root => root.Element(W + "body")!.AddFirst(
            new XElement(W + "p", new XAttribute(W14 + "paraId", id),
                new XElement(W + "r", new XElement(W + "t", "Annotated")),
                new XElement(W + "r", new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), " run"),
                    new XComment("Keep this annotation")))));

        using WordDocument document = WordDocument.Load(fixture);
        if (openSdk) _ = document._wordprocessingDocument;
        document.CleanupDocument(WordDocumentCleanupOptions.MergeIdenticalRuns);
        byte[] bytes = document.ToBytes();
        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XElement paragraph = XDocument.Load(xml).Descendants(W + "p").Single(node => (string?)node.Attribute(W14 + "paraId") == id);
        Assert.Equal(new[] { "Annotated", " run" }, paragraph.Elements(W + "r").Select(run => run.Value));
        Assert.Equal("Keep this annotation", Assert.Single(paragraph.DescendantNodes().OfType<XComment>()).Value);
    }

    [Fact]
    public void FormattingAnSdkRunSplitsItWithoutDuplicatingItsAnnotation() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string part = "word/document.xml";
        const string id = "11AABBCC";
        EditPart(fixture, part, root => root.Element(W + "body")!.AddFirst(
            new XElement(W + "p", new XAttribute(W14 + "paraId", id),
                new XElement(W + "r", new XElement(W + "t", "abc"), new XComment("Keep this annotation")))));
        using WordDocument document = WordDocument.Load(fixture);
        _ = document._wordprocessingDocument;
        WordParagraph held = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "abc");
        held.GetRange(1, 1).Format(run => run.SetBold());
        byte[] bytes = document.ToBytes();

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XElement paragraph = XDocument.Load(xml).Descendants(W + "p").Single(node => (string?)node.Attribute(W14 + "paraId") == id);
        XElement[] runs = paragraph.Elements(W + "r").ToArray();
        Assert.Equal(new[] { "a", "b", "c" }, runs.Select(run => run.Value));
        Assert.Single(runs[1].Descendants(W + "b"));
        Assert.Equal("Keep this annotation", Assert.Single(paragraph.DescendantNodes().OfType<XComment>()).Value);
    }

    [Fact]
    public void ReplacingARangeCanJoinParagraphsWithinTheSameBlockContentControl() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string part = "word/document.xml";
        EditPart(fixture, part, root => root.Element(W + "body")!.AddFirst(
            new XElement(W + "sdt", new XElement(W + "sdtPr", new XElement(W + "id", new XAttribute(W + "val", "813"))),
                new XElement(W + "sdtContent",
                    new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "First range paragraph"))),
                    new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "Second range paragraph")))))));
        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph[] blocks = WordDocumentTraversal.GetBlockContentElements(document, WordInlineCollections.Body(document).WChild("sdt"))
            .OfType<WordParagraph>().ToArray();
        Assert.Equal(2, blocks.Length);
        blocks[0].GetRange().ExtendTo(blocks[1].GetRange()).Replace("Joined range paragraph");
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XElement control = XDocument.Load(xml).Root!.Element(W + "body")!.Element(W + "sdt")!;
        Assert.Equal("Joined range paragraph", Assert.Single(control.Element(W + "sdtContent")!.Elements(W + "p")).Value);
    }
}
