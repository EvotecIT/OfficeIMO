using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void EmbeddedFontsKeepPendingTextAndSourceFontMetadata() {
        const string fixtureName = "EmptyDocumentWithSectionAndHeader.docx";
        const string fontTablePart = "word/fontTable.xml";
        const string fontName = "NotoSansSC-BaselineSubset";
        string fontPath = Path.Combine(AppContext.BaseDirectory, "Fonts", fontName + ".ttf");
        XNamespace relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using MemoryStream fixture = CopyFixture(fixtureName);
        EditPart(fixture, fontTablePart, fonts => {
            fonts.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            fonts.SetAttributeValue(Mc + "Ignorable", (string?)fonts.Attribute(Mc + "Ignorable") + " vendor");
            fonts.Add(new XElement(W + "font", new XAttribute(W + "name", fontName),
                new XElement(W + "altName", new XAttribute(W + "val", "Publisher name")),
                new XElement(Custom + "fontMetadata", new XComment("source metadata"),
                    new XElement(Mc + "AlternateContent",
                        new XElement(Mc + "Choice", new XAttribute("Requires", "vendor"), new XElement(Custom + "branch", "choice")),
                        new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback"))))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph held = document.AddParagraph("pending font text");
        document.EmbedFont(fontPath);
        document.AddSection();
        held.Text = "edited font text";
        document.EmbedFont(fontPath);
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "edited font text");
        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream tableXml = package.GetEntry(fontTablePart)!.Open();
        XElement font = Assert.Single(XDocument.Load(tableXml).Descendants(W + "font"),
            candidate => (string?)candidate.Attribute(W + "name") == fontName);
        Assert.Equal("Publisher name", (string?)font.Element(W + "altName")?.Attribute(W + "val"));
        XElement metadata = font.Element(Custom + "fontMetadata")!;
        Assert.Single(metadata.Nodes().OfType<XComment>(), comment => comment.Value == "source metadata");
        Assert.Equal(new[] { "choice", "fallback" }, metadata.Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));

        string id = (string)Assert.Single(font.Elements(W + "embedRegular")).Attribute(relationships + "id")!;
        using Stream relsXml = package.GetEntry("word/_rels/fontTable.xml.rels")!.Open();
        XElement link = Assert.Single(XDocument.Load(relsXml).Root!.Elements(), relationship => (string?)relationship.Attribute("Id") == id);
        string target = (string)link.Attribute("Target")!;
        Assert.Equal("/word/fonts/font2.ttf", target);
        using Stream data = package.GetEntry(target.TrimStart('/'))!.Open();
        using var embedded = new MemoryStream();
        data.CopyTo(embedded);
        Assert.Equal(File.ReadAllBytes(fontPath), embedded.ToArray());
    }
}
