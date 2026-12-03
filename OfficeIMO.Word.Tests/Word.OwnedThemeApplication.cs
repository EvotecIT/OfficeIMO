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
            var format = new XElement(W + "rPr", new XComment("source color comment"),
                new XProcessingInstruction("test-style", "color"), new XElement(W + "color", new XAttribute(W + "val", "AAAAAA")));
            paragraph.Add(new XElement(W + "r", format, new XElement(W + "t", "source color")));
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
        XDocument main = XDocument.Load(xml);
        XElement format = main.Descendants(W + "r").Single(run => (string?)run.Element(W + "t") == "source color").Element(W + "rPr")!;
        Assert.Single(format.Nodes().OfType<XComment>(), comment => comment.Value == "source color comment");
        Assert.Single(format.Nodes().OfType<XProcessingInstruction>(), instruction => instruction.Target == "test-style" && instruction.Data == "color");
        XElement metadata = main.Descendants(Custom + "themeMetadata").Single();
        Assert.Single(metadata.Nodes().OfType<XComment>(), comment => comment.Value == "theme annotation");
        Assert.Equal(new[] { "choice", "fallback" }, metadata.Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));
    }

    [Fact]
    public void AppliedThemeKeepsCellPropertyOrderAroundInterleavedMarkup() {
        const string mainPart = "word/document.xml";
        using MemoryStream fixture = CopyFixture("DocumentWithTables.docx");
        EditPart(fixture, mainPart, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement properties = root.Descendants(W + "tcPr").First();
            properties.Element(W + "shd")?.Remove();
            properties.Element(W + "tcW")?.Remove();
            properties.AddFirst(new XElement(W + "tcW", new XAttribute(W + "type", "dxa"), new XAttribute(W + "w", "1666")));
            properties.AddFirst(new XElement(Custom + "cellMetadata", "width source"));
        });

        using WordDocument document = WordDocument.Load(fixture);
        document.ApplyTheme(OfficeTheme.Modern);
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.NotEmpty(reopened.Tables);
        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(mainPart)!.Open();
        XElement marker = XDocument.Load(xml).Descendants(Custom + "cellMetadata").Single();
        Assert.Equal("width source", marker.Value);
        Assert.Equal(W + "tcW", marker.ElementsAfterSelf().First().Name);
        Assert.NotNull(marker.ElementsAfterSelf(W + "shd").Single());
    }

    [Fact]
    public void RetainedHeadingRestylesItsBoldAfterDetachAndReinsert() {
        using MemoryStream fixture = CopyFixture("EmptyDocumentWithSectionAndHeader.docx");
        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph held = document.AddParagraph("retained detached heading");
        held.OutlineLevel = 2;
        OfficeTheme boldHeading = OfficeTheme.Modern.WithTextStyle(OfficeTheme.Modern.TextStyle.With(headingBold: true));
        OfficeTheme regularHeading = boldHeading.WithTextStyle(boldHeading.TextStyle.With(headingBold: false));
        document.ApplyTheme(boldHeading);
        Assert.True(held.Bold);
        held.ParagraphNode.Remove();

        document.ApplyTheme(regularHeading);
        document.AddParagraph(held);
        document.ApplyTheme(regularHeading);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.False(Assert.Single(reopened.Paragraphs, paragraph => paragraph.Text == "retained detached heading").Bold);
    }
}
