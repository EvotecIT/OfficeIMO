using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void BodyAndRunningStoryElementsKeepOwnedHandlesAndSourceMarkup() {
        using MemoryStream fixture = StoryFixture();

        using WordDocument document = WordDocument.Load(fixture);
        WordHeader header = document.Sections.Select(section => section.Headers.Default).OfType<WordHeader>().First();
        header.AddParagraph("Pending header text");
        WordParagraph held = Assert.Single(header.Elements.OfType<WordParagraph>(), paragraph => paragraph.Text == "Pending header text");
        WordParagraph anchor = document.AddParagraph("Body before the fragment");
        document.AddEmbeddedFragmentAfter(anchor, "<html><body><p>Embedded body text</p></body></html>");
        Assert.Single(document.Elements.OfType<WordEmbeddedDocument>());
        document.AddSection();
        held.Text = "Edited header text";

        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains(reopened.Sections.Select(section => section.Headers.Default).OfType<WordHeader>()
            .SelectMany(story => story.Elements).OfType<WordParagraph>(), paragraph => paragraph.Text == "Edited header text");
        Assert.Contains("Embedded body text", Assert.Single(reopened.Elements.OfType<WordEmbeddedDocument>()).GetHtml());
        Assert.Empty(reopened.OpenXmlSdkFallbacks);

        AssertStoryMetadata(bytes);
    }

    [Fact]
    public void AttachedTablesKeepBodyAndRunningStoryHandlesAcrossSectionEdits() {
        using MemoryStream fixture = StoryFixture();

        using WordDocument document = WordDocument.Load(fixture);
        WordHeader header = document.Sections.Select((_, index) => document.GetHeaderForSection(index)).OfType<WordHeader>().First();
        WordTable headerTable = header.AddTable(1, 1);
        WordTableCell heldHeaderCell = Assert.Single(Assert.Single(Assert.Single(header.Tables).Rows).Cells);
        heldHeaderCell.Paragraphs[0].Text = "pending header";
        WordParagraph anchor = document.AddParagraph("table anchor");
        WordTable after = anchor.AddTableAfter(1, 1);
        WordTableCell heldBodyCell = after.Rows[0].Cells[0];
        WordTable sectionTable = document.Sections[0].AddTable(1, 1);
        sectionTable.Rows[0].Cells[0].Paragraphs[0].Text = "first section table";
        WordTable nested = heldBodyCell.AddTable(1, 1);
        nested.Rows[0].Cells[0].Paragraphs[0].Text = "nested table";
        var appended = document.AddTable(1, 1);
        appended.Rows[0].Cells[0].Paragraphs[0].Text = "appended table";
        document.AddSection();
        heldHeaderCell.Paragraphs[0].Text = "edited header";
        heldBodyCell.Paragraphs.Last().Text = "edited host";
        Assert.Equal("edited header", headerTable.Rows[0].Cells[0].Paragraphs[0].Text);

        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains(reopened.Sections[0].Tables.SelectMany(table => table.Paragraphs), p => p.Text == "first section table");
        Assert.Contains(reopened.Tables.SelectMany(table => table.Paragraphs), p => p.Text == "appended table");
        WordTableCell reopenedHost = reopened.Tables.SelectMany(table => table.Rows).SelectMany(row => row.Cells)
            .Single(cell => cell.Paragraphs.Any(p => p.Text == "edited host"));
        Assert.Equal("nested table", Assert.Single(Assert.Single(reopenedHost.NestedTables).Paragraphs).Text);
        Assert.Contains(reopened.Sections.Select((_, index) => reopened.GetHeaderForSection(index)).OfType<WordHeader>()
            .SelectMany(story => story.Tables).SelectMany(table => table.Paragraphs), p => p.Text == "edited header");
        Assert.Empty(reopened.OpenXmlSdkFallbacks);
        AssertStoryMetadata(bytes);
    }

    private static MemoryStream StoryFixture() {
        MemoryStream fixture = CopyFixture("EmptyDocumentWithSectionAndHeader.docx");
        EditPart(fixture, "word/document.xml", root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            root.Element(W + "body")!.AddFirst(new XElement(Custom + "storyMetadata",
                new XComment("body annotation"), new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback")))));
        });
        return fixture;
    }

    private static void AssertStoryMetadata(byte[] bytes) {
        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry("word/document.xml")!.Open();
        XElement metadata = XDocument.Load(xml).Descendants(Custom + "storyMetadata").Single();
        Assert.Single(metadata.Nodes().OfType<XComment>(), comment => comment.Value == "body annotation");
        Assert.Equal(new[] { "choice", "fallback" }, metadata.Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));
    }
}
