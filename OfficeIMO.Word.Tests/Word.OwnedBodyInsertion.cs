using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void BodyBreaksAndIndexedInsertionKeepOwnedParagraphsAndMarkup() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        EditPart(fixture, "word/document.xml", root => {
            XElement body = root.Element(W + "body")!;
            XElement first = body.Elements(W + "p").First();
            root.SetAttributeValue(XNamespace.Xmlns + "custom", Custom);
            first.AddBeforeSelf(new XComment("Original body boundary"), new XElement(Mc + "AlternateContent",
                new XElement(Mc + "Choice", new XAttribute("Requires", "custom"), new XElement(Custom + "line", "choice")),
                new XElement(Mc + "Fallback", new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "fallback"))))));
        });
        fixture.Position = 0;
        using WordDocument document = WordDocument.Load(fixture);
        Assert.True(document.StyleExists("Normal"));
        Assert.False(document.StyleExists("normal"));
        WordParagraph inserted = document.InsertParagraphAt(0);
        WordParagraph page = document.AddPageBreak();
        document.AddSection();
        WordParagraph column = document.AddBreak(WordBreakType.Column);
        WordParagraph wrapping = document.AddBreak(WordBreakType.TextWrapping);
        inserted.Text = "Retained indexed paragraph";
        Assert.Equal(WordBreakType.Page, page.PageBreak?.BreakType);
        Assert.Equal(WordBreakType.Column, column.Break?.BreakType);
        Assert.Equal(WordBreakType.TextWrapping, wrapping.Break?.BreakType);
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Retained indexed paragraph");
        Assert.Equal(new[] { WordBreakType.Page, WordBreakType.Column, WordBreakType.TextWrapping },
            reopened.Paragraphs.Where(paragraph => paragraph.Break != null).Select(paragraph => paragraph.Break!.BreakType!.Value).Reverse().Take(3).Reverse());
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = zip.GetEntry("word/document.xml")!.Open();
        XElement body = XDocument.Load(xml).Root!.Element(W + "body")!;
        Assert.Equal("Original body boundary", Assert.Single(body.Nodes().OfType<XComment>()).Value);
        XElement alternate = Assert.Single(body.Elements(Mc + "AlternateContent"));
        Assert.Equal("choice", alternate.Element(Mc + "Choice")?.Value);
        Assert.Equal("fallback", alternate.Element(Mc + "Fallback")?.Value);
        Assert.Equal("Retained indexed paragraph", body.Elements(W + "p").First().Value);
    }
}
