using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void CoverPageRemainsBeforeTheTableOfContentsWhenBothAreAppended() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using WordDocument document = WordDocument.Load(fixture);
        document.AddCoverPage(WordCoverPageTemplate.Austin);
        document.AddTableOfContent();

        using var saved = new MemoryStream(document.ToBytes());
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using var package = new ZipArchive(saved, ZipArchiveMode.Read);
        using Stream xml = package.GetEntry("word/document.xml")!.Open();
        XElement body = XDocument.Load(xml).Root!.Element(W + "body")!;
        Assert.Equal(new[] { "Cover Pages", "Table of Contents" }, body.Elements(W + "sdt")
            .Select(control => (string?)control.Element(W + "sdtPr")?.Element(W + "docPartObj")?
                .Element(W + "docPartGallery")?.Attribute(W + "val")));
        Assert.Equal(W + "sectPr", body.Elements().Last().Name);
    }

    [Fact]
    public void CoverPageAndBoundPropertiesRetainTheirOwnedPartsWhenEdited() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using MemoryStream prepared = new MemoryStream();
        using (WordDocument document = WordDocument.Load(fixture)) {
            document.CoverPageProperties.Abstract = "Initial abstract";
            document.AddCoverPage(WordCoverPageTemplate.Element);
            document.Save(prepared);
            Assert.Empty(document.OpenXmlSdkFallbacks);
        }

        string partName;
        using (var package = new ZipArchive(prepared, ZipArchiveMode.Read, leaveOpen: true)) {
            partName = Assert.Single(package.Entries, entry => entry.FullName.StartsWith("customXml/item", StringComparison.Ordinal) &&
                entry.FullName.EndsWith(".xml", StringComparison.Ordinal) && ReadRootName(entry) == "CoverPageProperties").FullName;
        }
        EditPart(prepared, partName, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "w14", "http://schemas.microsoft.com/office/word/2010/wordml");
            root.Add(new XElement(Custom + "publisher", new XComment("publisher annotation"), new XElement(Mc + "AlternateContent",
                new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback")))));
        });

        using WordDocument loaded = WordDocument.Load(prepared);
        WordCoverPage cover = Assert.IsType<WordCoverPage>(loaded.CoverPage);
        WordParagraph held = loaded.AddParagraph("Pending cover edit");
        loaded.AddSection();
        Assert.Equal(loaded.CoverPage!.SdtNode, cover.SdtNode);
        held.Text = "Edited after adding a section";
        loaded.CoverPageProperties.Abstract = "Updated abstract";
        byte[] bytes = loaded.ToBytes();

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal("Updated abstract", reopened.CoverPageProperties.Abstract);
        Assert.NotNull(reopened.CoverPage);
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Edited after adding a section");
        Assert.Empty(loaded.OpenXmlSdkFallbacks);
        Assert.Empty(reopened.OpenXmlSdkFallbacks);
        using var saved = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = saved.GetEntry(partName)!.Open();
        XElement publisher = XDocument.Load(xml).Descendants(Custom + "publisher").Single();
        Assert.Single(publisher.Nodes().OfType<XComment>(), comment => comment.Value == "publisher annotation");
        Assert.Equal(new[] { "choice", "fallback" }, publisher.Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));

        static string? ReadRootName(ZipArchiveEntry entry) {
            using Stream xml = entry.Open();
            return XDocument.Load(xml).Root?.Name.LocalName;
        }
    }
}
