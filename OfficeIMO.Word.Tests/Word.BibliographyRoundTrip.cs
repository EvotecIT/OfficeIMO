using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    private static readonly XNamespace Bibliography = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BibliographyRetainsProducerMarkupAndSourceHandles(bool explicitContentType) {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string part = "customXml/item1.xml";
        const string sourceTag = "FieldManual";
        EditPart(fixture, part, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "mc", Mc);
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", "vendor");
            root.Add(new XElement(Bibliography + "Source",
                new XElement(Bibliography + "Tag", sourceTag),
                new XElement(Bibliography + "SourceType", "Book"),
                new XElement(Bibliography + "Publisher", "Technical Library"),
                new XComment("Imported catalog record"),
                new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "vendor"), new XElement(Custom + "ISBN", "123")),
                    new XElement(Mc + "Fallback", new XElement(Bibliography + "StandardNumber", "456")))),
                new XElement(Custom + "catalog", new XAttribute("revision", "3")));
        });
        if (explicitContentType) {
            EditPart(fixture, "[Content_Types].xml", root => root.Add(new XElement(root.Name.Namespace + "Override",
                new XAttribute("PartName", "/" + part), new XAttribute("ContentType", "application/bibliography+xml"))));
        }

        using WordDocument document = WordDocument.Load(fixture);
        WordBibliographySource source = document.BibliographySources[sourceTag];
        WordParagraph paragraph = document.AddParagraph("Pending edit");
        document.AddSection();
        paragraph.Text = "Retained bibliography paragraph";
        source.Author = "Engineering Library";
        source.Title = "Field manual";
        source.Year = "2024";
        document.AddCitation(sourceTag);
        byte[] first = document.ToBytes();
        source.Year = "2025";
        byte[] second = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);

        AssertSource(first, "2024");
        AssertSource(second, "2025");

        void AssertSource(byte[] bytes, string year) {
            using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
            WordBibliographySource actual = Assert.Single(reopened.BibliographySources).Value;
            Assert.Equal(sourceTag, actual.Tag);
            Assert.Equal(WordBibliographySourceType.Book, actual.SourceType);
            Assert.Equal("Field manual", actual.Title);
            Assert.Equal("Engineering Library", actual.Author);
            Assert.Equal(year, actual.Year);
            Assert.Contains(reopened.Paragraphs, candidate => candidate.Text == "Retained bibliography paragraph");
            Assert.Contains(reopened.InspectFields(), field => field.FieldType == WordFieldType.Citation);
            Assert.True(reopened.IsSdkDeferred);

            using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
            using Stream xml = package.GetEntry(part)!.Open();
            XElement root = XDocument.Load(xml).Root!;
            XElement record = Assert.Single(root.Elements(Bibliography + "Source"));
            Assert.Equal("APA", (string?)root.Attribute("StyleName"));
            Assert.Equal("3", (string?)root.Element(Custom + "catalog")?.Attribute("revision"));
            Assert.Equal("Technical Library", (string?)record.Element(Bibliography + "Publisher"));
            Assert.Equal("Imported catalog record", Assert.Single(record.Nodes().OfType<XComment>()).Value);
            XElement branches = record.Element(Mc + "AlternateContent")!;
            Assert.Equal("123", branches.Element(Mc + "Choice")?.Value);
            Assert.Equal("456", branches.Element(Mc + "Fallback")?.Value);
            Assert.Equal(Custom, branches.GetNamespaceOfPrefix("vendor"));
        }
    }

    [Fact]
    public void BibliographyCreatesOnePartAndClearsRecordsWithoutWritingAnotherPart() {
        using WordDocument document = WordDocument.Create();
        var source = new WordBibliographySource("SourceOne", WordBibliographySourceType.Report) {
            Title = "Field report",
            Year = "2024"
        };
        document.BibliographySources.Add(source.Tag!, source);

        byte[] first = document.ToBytes();
        source.Title = "Revised field report";
        byte[] second = document.ToBytes();
        document.BibliographySources.Clear();
        byte[] cleared = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);

        Assert.Equal("Field report", Reopen(first));
        Assert.Equal("Revised field report", Reopen(second));
        Assert.Null(Reopen(cleared));

        static string? Reopen(byte[] bytes) {
            using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
            Assert.Single(package.Entries, entry => entry.FullName.StartsWith("customXml/item", StringComparison.Ordinal));
            using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
            return reopened.BibliographySources.Values.SingleOrDefault()?.Title;
        }
    }

    [Fact]
    public void BibliographyHonorsTheConfiguredXmlPartLimit() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        const string part = "customXml/item1.xml";
        EditPart(fixture, part, root => root.Add(new XElement(Bibliography + "Source",
            new XElement(Bibliography + "Tag", "Oversized"),
            new XElement(Bibliography + "Title", new string('x', 160_000)))));
        EditPart(fixture, "[Content_Types].xml", root => root.Add(new XElement(root.Name.Namespace + "Override",
            new XAttribute("PartName", "/" + part), new XAttribute("ContentType", "application/bibliography+xml"))));

        using WordDocument document = WordDocument.Load(fixture, new WordLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings { MaxCharactersInPart = 100_000 }
        });
        Assert.True(document.IsSdkDeferred);
        Assert.Throws<XmlException>(() => document.BibliographySources);
        Assert.True(document.IsSdkDeferred);
    }

    [Fact]
    public void BookmarkAllocationReservesIdsInsideUnprojectedMarkup() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        EditPart(fixture, "word/document.xml", root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            root.Element(W + "body")!.Element(W + "p")!.Add(new XElement(Custom + "wrapper",
                new XElement(W + "bookmarkStart", new XAttribute(W + "id", "320"), new XAttribute(W + "name", "Imported")),
                new XElement(W + "bookmarkEnd", new XAttribute(W + "id", "320"))));
        });
        using WordDocument document = WordDocument.Load(fixture);
        WordBookmark bookmark = document.AddBookmark("NewBookmark");
        Assert.Equal(321, bookmark.Id);
        document.AddSection();
        bookmark.Name = "EditedBookmark";
        Assert.Equal(321, bookmark.Paragraph.Bookmark!.Id);
        Assert.Empty(document.OpenXmlSdkFallbacks);
        byte[] bytes = document.ToBytes();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(322, reopened.GetNextBookmarkId());
        List<WordBookmark> bookmarks = reopened.Bookmarks;
        Assert.Equal(321, Assert.Single(bookmarks, item => item.Name == "EditedBookmark").Id);
        Assert.DoesNotContain(bookmarks, item => item.Name == "Imported");
    }

    [Fact]
    public void RetainedBookmarkAndItsParagraphShareTheSameNodeAfterDisposal() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using WordDocument document = WordDocument.Load(fixture);
        WordBookmark bookmark = document.AddBookmark("Original");
        document.Dispose();

        WordRange range = bookmark.GetRange();
        Assert.Empty(range.Text);
        document.OpenSdkPackageAfterDispose();
        bookmark.Name = "Edited";
        Assert.Equal("Edited", bookmark.Paragraph.Bookmark!.Name);
    }
}
