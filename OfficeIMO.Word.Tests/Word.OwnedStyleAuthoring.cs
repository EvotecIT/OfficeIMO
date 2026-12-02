using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void AppliedStylesRetainSourceFormattingAndPendingEditsAcrossSections() {
        const string stylesPart = "word/styles.xml";
        using MemoryStream fixture = CopyFixture("EmptyDocumentWithSectionAndHeader.docx");
        EditPart(fixture, stylesPart, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement normal = root.Elements(W + "style").First(style => (string?)style.Attribute(W + "styleId") == "Normal");
            var metadata = new XElement(Custom + "styleMetadata", new XComment("publisher annotation"),
                new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback"))));
            normal.Element(W + "pPr")?.Remove();
            normal.Element(W + "rPr")?.Remove();
            normal.Add(metadata, new XElement(W + "pPr", new XElement(W + "keepNext")));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordStyle held = document.Styles["Normal"];
        held.FontFamily = "Georgia";
        WordStyle body = document.Styles.AddParagraphStyle("PublisherBody", "Publisher body");
        body.BasedOnStyleId = held.StyleId;
        body.FontSize = OfficeLength.Points(11);
        body.LineSpacing = WordLineSpacing.Exact(OfficeLength.Points(15));
        body.KeepWithNext = true;
        WordParagraph paragraph = document.AddParagraph("styled paragraph");
        paragraph.SetStyleId(body.StyleId);

        document.AddSection();
        held.Italic = false;
        body.Bold = true;
        document.AddParagraph("built-in heading").Style = WordParagraphStyles.Heading2;
        document.AddParagraph("external style").CharacterStyleId = "docDefaults";
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal("Georgia", reopened.Styles["Normal"].FontFamily);
        Assert.False(reopened.Styles["Normal"].Italic);
        WordStyle reopenedBody = reopened.Styles["PublisherBody"];
        Assert.Equal("Normal", reopenedBody.BasedOnStyleId);
        Assert.True(reopenedBody.Bold);
        Assert.True(reopenedBody.KeepWithNext);
        Assert.Equal(OfficeLength.Points(11), reopenedBody.FontSize);
        Assert.Equal(WordLineSpacing.Exact(OfficeLength.Points(15)), reopenedBody.LineSpacing);
        Assert.Equal(reopenedBody.StyleId, Assert.Single(reopened.Paragraphs, p => p.Text == "styled paragraph").StyleId);
        Assert.Empty(reopened.OpenXmlSdkFallbacks);

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(stylesPart)!.Open();
        XDocument styles = XDocument.Load(xml);
        XElement metadata = styles.Descendants(Custom + "styleMetadata").Single();
        Assert.Equal(W + "pPr", metadata.ElementsAfterSelf().First().Name);
        Assert.Equal(W + "rPr", metadata.ElementsAfterSelf().Skip(1).First().Name);
        Assert.Single(styles.Root!.Elements(W + "docDefaults"));
        Assert.Single(metadata.Nodes().OfType<XComment>(), comment => comment.Value == "publisher annotation");
        Assert.Equal(new[] { "choice", "fallback" }, metadata.Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));
    }

    [Fact]
    public void RetainedStyleCanBeEditedAfterThePackageOpensForAnSdkCaller() {
        using MemoryStream fixture = CopyFixture("EmptyDocumentWithSectionAndHeader.docx");
        using WordDocument document = WordDocument.Load(fixture);
        WordStyle style = document.Styles.AddParagraphStyle("Retained");
        style.FontFamily = "Georgia";
        _ = document._wordprocessingDocument;
        style.Bold = true;
        document.AddParagraph("retained style text").SetStyleId(style.StyleId);

        byte[] bytes = document.ToBytes();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal("Georgia", reopened.Styles["Retained"].FontFamily);
        Assert.True(reopened.Styles["Retained"].Bold);
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "retained style text" && paragraph.StyleId == "Retained");
    }

    [Fact]
    public void ReadOnlyAndDisposedStylesRejectBorderEdits() {
        using MemoryStream fixture = CopyFixture("EmptyDocumentWithSectionAndHeader.docx");
        EditPart(fixture, "word/styles.xml", root => {
            XElement normal = root.Elements(W + "style").First(style => (string?)style.Attribute(W + "styleId") == "Normal");
            normal.Element(W + "pPr")?.Remove();
            normal.Element(W + "rPr")?.Remove();
            normal.Add(new XElement(W + "pPr",
                new XElement(W + "pBdr", new XElement(W + "left", new XAttribute(W + "val", "single")))));
            normal.Add(new XElement(W + "rPr", new XComment("before bold"), new XElement(W + "b"), new XComment("after bold")));
        });
        using WordDocument document = WordDocument.Load(fixture);
        WordStyle held = document.Styles["Normal"];
        held.Bold = null;
        byte[] bytes = document.ToBytes();
        document.Dispose();
        Assert.Equal(WordBorderStyle.Single, held.Borders.LeftStyle);
        Assert.Throws<ObjectDisposedException>(() => held.Borders.LeftStyle = WordBorderStyle.Double);
        Assert.False(document.Styles.Remove("Normal"));

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes), new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        WordStyle readOnly = reopened.Styles["Normal"];
        Assert.Equal(WordBorderStyle.Single, readOnly.Borders.LeftStyle);
        Assert.Throws<InvalidOperationException>(() => readOnly.Borders.LeftStyle = null);
        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry("word/styles.xml")!.Open();
        XElement run = XDocument.Load(xml).Descendants(W + "style")
            .Single(style => (string?)style.Attribute(W + "styleId") == "Normal").Element(W + "rPr")!;
        Assert.Empty(run.Elements());
        Assert.Equal(new[] { "before bold", "after bold" }, run.Nodes().OfType<XComment>().Select(c => c.Value));
    }
}
