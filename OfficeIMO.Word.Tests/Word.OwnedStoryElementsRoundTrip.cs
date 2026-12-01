using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void BodyAndRunningStoryElementsKeepOwnedHandlesAndSourceMarkup() {
        const string part = "word/document.xml";
        using MemoryStream fixture = CopyFixture("EmptyDocumentWithSectionAndHeader.docx");
        EditPart(fixture, part, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            root.Element(W + "body")!.AddFirst(new XElement(Custom + "storyMetadata",
                new XComment("body annotation"), new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback")))));
        });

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

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XElement metadata = XDocument.Load(xml).Descendants(Custom + "storyMetadata").Single();
        Assert.Single(metadata.Nodes().OfType<XComment>(), comment => comment.Value == "body annotation");
        Assert.Equal(new[] { "choice", "fallback" }, metadata.Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));
    }
}
