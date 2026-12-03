using System.IO.Compression;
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

        Assert.True(destination.IsSdkDeferred);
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

        Assert.True(destination.IsSdkDeferred);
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
        sourceBytes = EditZipXml(sourceBytes, "word/comments.xml", root => {
            root.SetAttributeValue(XNamespace.Xmlns + "w15", "http://schemas.microsoft.com/office/word/2012/wordml");
            root.SetAttributeValue(mc + "Ignorable", "w14 w15");
        });
        using WordDocument source = WordDocument.Load(new MemoryStream(sourceBytes));

        destination.AppendDocument(source);

        Assert.True(destination.IsSdkDeferred);
        XElement comments = ReadZipXml(destination.ToBytes(), "word/comments.xml");
        Assert.Contains("w15", ((string?)comments.Attribute(mc + "Ignorable") ?? string.Empty).Split(' '));
    }

    private static byte[] EditZipXml(byte[] package, string entryName, Action<XElement> edit) {
        var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry(entryName)!;
            XDocument xml;
            using (Stream read = entry.Open()) xml = XDocument.Load(read);
            edit(xml.Root!);
            entry.Delete();
            using Stream write = archive.CreateEntry(entryName).Open();
            xml.Save(write);
        }
        return stream.ToArray();
    }

    private static XElement ReadZipXml(byte[] package, string entryName) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        using Stream read = archive.GetEntry(entryName)!.Open();
        return XDocument.Load(read).Root!;
    }
}
