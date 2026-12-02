using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void MovingAnExistingBodyParagraphKeepsItsRunAndProducerMarkup() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string part = "word/document.xml";
        const string paragraphId = "27EBF329";
        EditPart(fixture, part, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement paragraph = root.Descendants(W + "p").Single(node => (string?)node.Attribute(W14 + "paraId") == paragraphId);
            paragraph.Add(new XElement(Custom + "payload", new XAttribute("kind", "retained")),
                new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "active", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "inactive", "fallback"))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph held = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "This is more");
        document.AddParagraph("Other pending text");
        Assert.Same(held, document.AddParagraph(held));
        Assert.Same(document.Sections.Last(), held.Parent);
        held.Text = "Edits to the retained run";
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        Assert.True(document.IsSdkDeferred);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Other pending text");
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Edits to the retained run");
        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XElement body = XDocument.Load(xml).Root!.Element(W + "body")!;
        XElement moved = body.Elements(W + "p").Last();
        Assert.Equal(paragraphId, (string?)moved.Attribute(W14 + "paraId"));
        Assert.Equal("retained", (string?)moved.Element(Custom + "payload")?.Attribute("kind"));
        XElement branches = moved.Element(Mc + "AlternateContent")!;
        Assert.Equal("choice", branches.Element(Mc + "Choice")?.Value);
        Assert.Equal("fallback", branches.Element(Mc + "Fallback")?.Value);
    }

    [Fact]
    public void ReplacingCellParagraphsKeepsTheSuppliedParagraphAndItsRun() {
        using MemoryStream fixture = CopyFixture("DocumentWithTables.docx");
        using WordDocument document = WordDocument.Load(fixture);
        WordTable table = document.Tables[0];
        WordTableRow row = table.Rows[0];
        WordTableCell cell = row.Cells[0];
        cell.AddParagraph("Discarded");
        WordParagraph kept = cell.AddParagraph("Kept");
        WordParagraph run = kept.AddText(" run");
        Assert.Same(kept, cell.AddParagraph(kept, removeExistingParagraphs: true));
        Assert.Same(cell, kept.Parent);
        Assert.Same(row, table.Rows[0]);
        Assert.Same(cell, table.Rows[0].Cells[0]);
        run.Text = " updated";
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        Assert.True(document.IsSdkDeferred);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        WordTableCell savedCell = reopened.Tables[0].Rows[0].Cells[0];
        Assert.Equal(new[] { "Kept", " updated" }, savedCell.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AlreadyAttachedParagraphIsRejectedBeforeReplacingCellContent(bool openSdk) {
        using MemoryStream fixture = CopyFixture("DocumentWithTables.docx");
        using WordDocument document = WordDocument.Load(fixture);
        if (openSdk) _ = document._wordprocessingDocument;
        WordTableCell cell = document.Tables[0].Rows[0].Cells[0];
        cell.AddParagraph("Existing cell content");
        WordParagraph first = document.AddParagraph("First");
        WordParagraph second = document.AddParagraph("Second");

        Assert.Throws<InvalidOperationException>(() => first.AddParagraph(second));
        Assert.Throws<InvalidOperationException>(() => cell.AddParagraph(second, removeExistingParagraphs: true));

        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Single(reopened.Paragraphs, paragraph => paragraph.Text == "Second");
        Assert.Contains(reopened.Tables[0].Rows[0].Cells[0].Paragraphs, paragraph => paragraph.Text == "Existing cell content");
    }
}
