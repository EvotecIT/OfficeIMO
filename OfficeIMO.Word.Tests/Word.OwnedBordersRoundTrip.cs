using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void PageAndParagraphBordersKeepTheirOwningHandlesAndProducerMarkup() {
        const string part = "word/document.xml";
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        EditPart(fixture, part, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement section = root.Element(W + "body")!.Element(W + "sectPr")!;
            section.AddFirst(new XElement(W + "pgBorders", new XElement(W + "top", new XAttribute(W + "val", "single")),
                new XComment("producer annotation"), new XElement(Custom + "borderMetadata", new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback"))))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordBorders borders = document.Sections[0].Borders;
        WordParagraph held = document.AddParagraph("Pending paragraph line");
        document.AddSection();
        borders.Type = WordBorder.Shadow;
        borders.BottomFrame = true;
        held.AddHorizontalLine(WordBorderStyle.Double, OfficeColor.Red, size: 16, space: 3);

        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(WordBorder.Shadow, reopened.Sections[0].Borders.Type);
        Assert.Equal(WordBorder.Custom, reopened.Sections[1].Borders.Type);
        Assert.True(reopened.Sections[0].Borders.BottomFrame);
        WordParagraph paragraph = Assert.Single(reopened.Paragraphs, candidate => candidate.Text == "Pending paragraph line");
        Assert.Equal(WordBorderStyle.Double, paragraph.Borders.BottomStyle);
        Assert.Equal(OfficeColor.Red, paragraph.Borders.BottomColor);

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XDocument main = XDocument.Load(xml);
        XElement shadow = main.Descendants(W + "pgBorders").Single(element => (string?)element.Attribute(W + "offsetFrom") == "page");
        Assert.Single(shadow.Nodes().OfType<XComment>(), comment => comment.Value == "producer annotation");
        Assert.Equal(new[] { "choice", "fallback" }, shadow.Element(Custom + "borderMetadata")!
            .Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));
    }
}
