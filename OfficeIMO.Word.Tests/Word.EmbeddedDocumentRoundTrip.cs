using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void EmbeddedFragmentsKeepTheirPayloadsAndBothCompatibilityBranches() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string main = "word/document.xml";
        EditPart(fixture, main, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            root.Element(W + "body")!.Elements(W + "p").First().Add(new XElement(Custom + "payload",
                new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "image", "active")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "image", "fallback")))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph paragraph = document.AddParagraph("First pending edit");
        WordEmbeddedDocument html = document.AddEmbeddedFragmentAfter(paragraph, "<p>Existing fragment</p>");
        WordEmbeddedDocument rtf = document.AddEmbeddedDocument(Path.Combine(AppContext.BaseDirectory, "Documents", "SampleFileRTF.rtf"));
        document.AddSection();
        paragraph.Text = "Retained body edit";
        document.AddEmbeddedFragment("Second section fragment", WordAlternativeFormatImportPartType.TextPlain);
        byte[] retainedRtf = rtf.ToBytes();
        Assert.Contains("Existing fragment", html.GetHtml());
        Assert.Equal(2, document.Sections[0].EmbeddedDocuments.Count);
        Assert.Single(document.Sections[1].EmbeddedDocuments);
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        Assert.True(document.IsSdkDeferred);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        List<WordEmbeddedDocument> embeds = reopened.EmbeddedDocuments;
        Assert.Equal(new[] { "text/html", "application/rtf", "text/plain" }, embeds.Select(embed => embed.ContentType));
        Assert.Contains("Existing fragment", embeds[0].GetHtml());
        Assert.Equal(retainedRtf, embeds[1].ToBytes());
        Assert.Contains(reopened.Paragraphs, candidate => candidate.Text == "Retained body edit");
        Assert.True(reopened.IsSdkDeferred);

        embeds[0].Remove();
        using WordDocument removed = WordDocument.Load(new MemoryStream(reopened.ToBytes()));
        Assert.Equal(new[] { "application/rtf", "text/plain" }, removed.EmbeddedDocuments.Select(embed => embed.ContentType));
        using var package = new ZipArchive(new MemoryStream(removed.ToBytes()), ZipArchiveMode.Read);
        Assert.Null(package.GetEntry("word/afchunk.htm"));
        using Stream xml = package.GetEntry(main)!.Open();
        XElement branches = XDocument.Load(xml).Descendants(Custom + "payload").Single().Element(Mc + "AlternateContent")!;
        Assert.Equal("active", branches.Element(Mc + "Choice")?.Value);
        Assert.Equal("fallback", branches.Element(Mc + "Fallback")?.Value);
    }
}
