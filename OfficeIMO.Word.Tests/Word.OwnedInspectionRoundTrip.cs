using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void FootnoteAndEndnoteOperationsKeepReferencesAndBodiesOnTheOwnedPackage() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph host = document.AddParagraph("Pending note host");
        WordFootNote footnote = host.AddFootNote("First authored footnote");
        WordEndNote endnote = host.AddEndNote("Authored endnote");
        long? removedId = endnote.ReferenceId;
        WordParagraph held = Assert.Single(footnote.Paragraphs!, paragraph => paragraph.Text == "First authored footnote");
        document.AddSection();
        held.Text = "Edited after adding a section";
        endnote.Remove();
        Assert.Equal("Edited after adding a section", Assert.Single(footnote.TextParagraphs!));
        Assert.Contains(document.Sections[0].FootNotes, note => note.ReferenceId == footnote.ReferenceId);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordFootNote saved = Assert.Single(reopened.FootNotes, note => note.ReferenceId == footnote.ReferenceId);
        Assert.Equal("Edited after adding a section", Assert.Single(saved.TextParagraphs!));
        Assert.DoesNotContain(reopened.Sections.SelectMany(section => section.EndNotes), note => note.ReferenceId == removedId);
        Assert.Empty(document.OpenXmlSdkFallbacks);
        Assert.Empty(reopened.OpenXmlSdkFallbacks);
    }

    [Fact]
    public void TextStructureInspectionReadsFootnotesAndPendingEditsThroughOwnedHandles() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using WordDocument original = WordDocument.Load(new MemoryStream(fixture.ToArray()));
        int originalBlocks = original.InspectTextStructure().Sections[0].Elements.Count;
        EditPart(fixture, "word/document.xml", root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement firstParagraph = root.Element(W + "body")!.Elements(W + "p").First();
            firstParagraph.AddAfterSelf(new XElement(W + "p", new XElement(W + "del", new XAttribute(W + "id", "91"),
                new XAttribute(W + "author", "Fixture"), new XElement(W + "r", new XElement(W + "delText", "Deleted paragraph")))));
            firstParagraph.Add(new XElement(Custom + "opaque", new XElement(Mc + "AlternateContent",
                new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(W + "r", new XElement(W + "t", "Opaque choice"))),
                new XElement(Mc + "Fallback", new XElement(W + "r", new XElement(W + "t", "Opaque fallback"))))));
        });
        using WordDocument document = WordDocument.Load(fixture);
        WordFootNote note = document.Paragraphs.Select(paragraph => paragraph.FootNote).OfType<WordFootNote>().First();
        long? noteId = note.ReferenceId;
        WordParagraph noteText = note.Paragraphs!.First(paragraph => !string.IsNullOrWhiteSpace(paragraph.Text));
        WordParagraph held = document.AddParagraph("Pending inspection text").SetBold();
        document.AddSection();

        WordDocumentInfo before = document.InspectTextStructure();
        Assert.Equal(originalBlocks + 1, before.Sections[0].Elements.Count);
        WordParagraphInfo[] paragraphs = before.Sections.SelectMany(section => section.Elements).OfType<WordParagraphInfo>().ToArray();
        Assert.Contains(paragraphs.SelectMany(paragraph => paragraph.Runs), run => run.Footnote != null);
        Assert.Single(paragraphs, paragraph => paragraph.Text == "Pending inspection text");
        Assert.DoesNotContain(paragraphs, paragraph => paragraph.Text.Contains("Opaque", StringComparison.Ordinal));
        Assert.Empty(document.OpenXmlSdkFallbacks);

        held.Text = "Updated after inspection";
        noteText.Text = "Retained note run";
        byte[] bytes = document.ToBytes();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        WordDocumentInfo after = reopened.InspectTextStructure();
        Assert.Contains(after.Sections.SelectMany(section => section.Elements).OfType<WordParagraphInfo>(),
            paragraph => paragraph.Text == "Updated after inspection");
        Assert.Contains(after.Sections.SelectMany(section => section.Elements).OfType<WordParagraphInfo>().SelectMany(paragraph => paragraph.Runs),
            run => run.Footnote?.ReferenceId == noteId && run.Footnote!.Paragraphs.Any(paragraph => paragraph.Text.Contains("Retained note run", StringComparison.Ordinal)));
        Assert.Empty(reopened.OpenXmlSdkFallbacks);

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry("word/document.xml")!.Open();
        XElement branches = XDocument.Load(xml).Descendants(Custom + "opaque").Single().Element(Mc + "AlternateContent")!;
        Assert.Equal(new[] { "Opaque choice", "Opaque fallback" }, branches.Elements().Select(branch => branch.Value));
    }

    [Fact]
    public void NoteInventoryKeepsOpaqueReferencesAndOrphanHandlesSeparate() {
        const string part = "word/document.xml";
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        EditPart(fixture, part, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            root.Element(W + "body")!.AddFirst(new XElement(Custom + "opaque", new XElement(W + "p",
                new XElement(W + "r", new XElement(W + "footnoteReference", new XAttribute(W + "id", "1"))))));
        });
        using WordDocument document = WordDocument.Load(fixture);
        Assert.Single(document.FootNotes, note => note.ReferenceId == 1);
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using MemoryStream orphanFixture = CopyFixture("DocumentWithFootNotes.docx");
        EditPart(orphanFixture, part, root => root.Descendants(W + "footnoteReference").Remove());
        using WordDocument orphanDocument = WordDocument.Load(orphanFixture);
        WordFootNote orphan = Assert.Single(orphanDocument.FootNotes, note => note.ReferenceId == 1);
        string[] contents = orphan.TextParagraphs!.ToArray();
        Assert.NotEmpty(contents);
        Assert.Empty(orphanDocument.OpenXmlSdkFallbacks);
        _ = orphanDocument._wordprocessingDocument;
        Assert.Equal(1L, orphan.ReferenceId);
        Assert.Equal(contents, orphan.TextParagraphs);
    }
}
