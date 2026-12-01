using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void AppliedThemeKeepsPendingEditsAndCompatibilityMarkupOnTheOwnedPackage() {
        const string mainPart = "word/document.xml";
        using MemoryStream fixture = CopyFixture("EmptyDocumentWithSectionAndHeader.docx");
        EditPart(fixture, mainPart, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement paragraph = root.Element(W + "body")!.Elements(W + "p").First();
            paragraph.Add(new XElement(Custom + "themeMetadata", new XComment("theme annotation"),
                new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback")))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordHeader header = document.Sections.Select((_, index) => document.GetHeaderForSection(index)).OfType<WordHeader>().First();
        WordParagraph held = header.AddParagraph("pending header");
        WordParagraph heading = document.AddParagraph("style heading");
        heading.Style = WordParagraphStyles.Heading2;
        Assert.Same(document, document.ApplyTheme(OfficeTheme.Modern));
        document.AddSection();
        held.Text = "edited header";
        heading.AddText(" updated").Bold = false;
        document.ApplyTheme(OfficeTheme.Dark);
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(OfficeTheme.Dark.Name, reopened.Theme.Name);
        Assert.Contains(reopened.Sections.Select((_, index) => reopened.GetHeaderForSection(index)).OfType<WordHeader>()
            .SelectMany(story => story.Paragraphs), paragraph => paragraph.Text == "edited header");
        WordParagraph savedRun = Assert.Single(reopened.Paragraphs, paragraph => paragraph.Text == " updated");
        Assert.Equal(WordParagraphStyles.Heading2, savedRun.Style);
        Assert.False(savedRun.Bold);
        Assert.Equal(WordThemeDefaults.PageText(OfficeTheme.Dark), savedRun.Color);
        Assert.Empty(reopened.OpenXmlSdkFallbacks);

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(mainPart)!.Open();
        XElement metadata = XDocument.Load(xml).Descendants(Custom + "themeMetadata").Single();
        Assert.Single(metadata.Nodes().OfType<XComment>(), comment => comment.Value == "theme annotation");
        Assert.Equal(new[] { "choice", "fallback" }, metadata.Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));
    }
}
