using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void AppendDocument_ImportedStylesAreVisibleThroughTheDestinationStyles() {
        using WordDocument destination = WordDocument.Create();
        destination.AddParagraph("Destination");
        Assert.False(destination.Styles.Contains("SourceOnlyStyle"));

        using WordDocument source = WordDocument.Create();
        source.Styles.AddParagraphStyle("SourceOnlyStyle", "Source only style");
        source.AddParagraph("Source").SetStyleId("SourceOnlyStyle");

        destination.AppendDocument(source);

        Assert.True(destination.Styles.Contains("SourceOnlyStyle"));
    }

    [Fact]
    public void AppendDocument_TableOfContentsFromTheSourceIsFoundAfterTheBodyWasScanned() {
        using WordDocument destination = WordDocument.Create();
        destination.AddParagraph("Destination");
        Assert.Null(destination.TableOfContent);

        using WordDocument source = WordDocument.Create();
        source.AddTableOfContent();
        source.AddParagraph("Chapter").SetStyle(WordParagraphStyles.Heading1);

        destination.AppendDocument(source);

        Assert.NotNull(destination.TableOfContent);
    }

    [Fact]
    public void AppendDocument_CommentsPartCreatedAfterFootnotesKeepsTheSourceIgnorablePrefixes() {
        using WordDocument destination = WordDocument.Create();
        destination.AddParagraph("Destination").AddFootNote("Destination note");

        byte[] sourceBytes;
        using (WordDocument created = WordDocument.Create()) {
            WordParagraph paragraph = created.AddParagraph("Source");
            paragraph.AddFootNote("Source note");
            paragraph.AddComment("Reviewer", "R", "Source comment");
            sourceBytes = created.ToBytes();
        }
        // Word declares and ignores more extension namespaces on its comments part than OfficeIMO creates.
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        sourceBytes = PackageEntries.RewriteXml(sourceBytes, "word/comments.xml", root => {
            root.SetAttributeValue(XNamespace.Xmlns + "w15", "http://schemas.microsoft.com/office/word/2012/wordml");
            root.SetAttributeValue(mc + "Ignorable", "w14 w15");
        });
        using WordDocument source = WordDocument.Load(new MemoryStream(sourceBytes));

        destination.AppendDocument(source);

        XElement comments = PackageEntries.ReadXml(destination.ToBytes(), "word/comments.xml").Root!;
        Assert.Contains("w15", ((string?)comments.Attribute(mc + "Ignorable") ?? string.Empty).Split(' '));
    }
}
