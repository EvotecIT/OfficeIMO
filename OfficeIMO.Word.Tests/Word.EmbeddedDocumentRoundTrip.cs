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

    [Fact]
    public void ReplacingLinkedTextKeepsTheProducerMarkupAndBothLinkTargets() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string main = "word/document.xml";
        const string relationshipsPart = "word/_rels/document.xml.rels";
        const string linkId = "ExistingFixtureLink";
        const string url = "https://example.test/handbook";
        EditPart(fixture, relationshipsPart, root => root.Add(new XElement(root.Name.Namespace + "Relationship",
            new XAttribute("Id", linkId), new XAttribute("Type", Relationships.NamespaceName + "/hyperlink"),
            new XAttribute("Target", url), new XAttribute("TargetMode", "External"))));
        EditPart(fixture, main, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            root.Element(W + "body")!.AddFirst(new XElement(W + "p",
                new XAttribute(W14 + "paraId", "2A0A1212"),
                new XElement(W + "hyperlink", new XAttribute(Relationships + "id", linkId), new XElement(W + "r",
                    new XElement(W + "rPr", new XElement(W + "b")), new XElement(W + "t", "Before FINDME After"))),
                new XComment("Producer annotation"), new XProcessingInstruction("producer", "keep"),
                new XElement(Custom + "payload", new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback"))))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph held = document.AddParagraph("Pending edit");
        Assert.Equal(1, document.ReplaceTextWithHtmlFragment("FINDME", "<p>Replacement fragment</p>"));
        held.Text = "Retained body edit";
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        Assert.True(document.IsSdkDeferred);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains("Replacement fragment", Assert.Single(reopened.EmbeddedDocuments).GetHtml());
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Retained body edit");

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(main)!.Open();
        using Stream relationships = package.GetEntry(relationshipsPart)!.Open();
        XElement body = XDocument.Load(xml).Root!.Element(W + "body")!;
        XElement[] elements = body.Elements().Take(3).ToArray();
        Assert.Equal(new[] { W + "p", W + "altChunk", W + "p" }, elements.Select(element => element.Name));
        Assert.Equal("2A0A1212", (string?)elements[0].Attribute(W14 + "paraId"));
        XElement[] links = elements.SelectMany(element => element.Elements(W + "hyperlink")).ToArray();
        Assert.Equal(new[] { "Before ", " After" }, links.Select(link => link.Value));
        Assert.All(links, link => Assert.Single(link.Descendants(W + "b")));
        string?[] ids = links.Select(link => (string?)link.Attribute(Relationships + "id")).ToArray();
        Assert.Equal(2, ids.Distinct().Count());
        XElement directory = XDocument.Load(relationships).Root!;
        Assert.All(ids, id => Assert.Equal(url, (string?)Assert.Single(directory.Elements(),
            relationship => (string?)relationship.Attribute("Id") == id).Attribute("Target")));
        XElement branches = body.Descendants(Custom + "payload").Single().Element(Mc + "AlternateContent")!;
        Assert.Equal(new[] { "choice", "fallback" }, branches.Elements().Select(branch => branch.Value));
        Assert.Contains(elements[2].Nodes().OfType<XComment>(), comment => comment.Value == "Producer annotation");
        Assert.Contains(elements[2].Nodes().OfType<XProcessingInstruction>(), instruction => instruction.Target == "producer" && instruction.Data == "keep");
    }

    [Fact]
    public void EditingAConsumedFragmentRunAfterHandoffDoesNotReinsertIt() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        EditPart(fixture, "word/document.xml", root => root.Element(W + "body")!.AddFirst(
            new XElement(W + "p",
                new XElement(W + "r", new XElement(W + "t", "FRAGMENT")),
                new XElement(W + "r", new XElement(W + "t", "Surviving suffix")))));
        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph held = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "FRAGMENT");
        Assert.Equal(1, document.ReplaceTextWithHtmlFragment("FRAGMENT", "<p>Inserted</p>"));
        Assert.Empty(document.OpenXmlSdkFallbacks);
        _ = document._wordprocessingDocument;
        Assert.False(document.IsSdkDeferred);
        held.Text = "Detached edit";

        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Single(reopened.EmbeddedDocuments);
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Surviving suffix");
        Assert.DoesNotContain(reopened.Paragraphs, paragraph => paragraph.Text == "Detached edit");
    }
}
