using OfficeIMO.Epub;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class EpubContentBatchContracts {
    private static readonly XNamespace Html = "http://www.w3.org/1999/xhtml";

    [Fact]
    public void TargetAndIncomingLinkCanChangeTogetherWithoutMutatingCallerXml() {
        var book = Book();
        var target = book.GetContentXml("target");
        var source = book.GetContentXml("source");
        target.Descendants(Html + "p").Single().SetAttributeValue("id", "new");
        source.Descendants(Html + "a").Single().SetAttributeValue("href", "target.xhtml#new");
        book.SetContentXml(new Dictionary<string, XDocument> { ["target"] = target, ["source"] = source });
        target.Descendants(Html + "p").Single().Value = "Caller changed";
        var reopened = EpubPublication.Load(new MemoryStream(book.Write().Bytes));
        Assert.Equal("Original", reopened.GetContentXml("target").Descendants(Html + "p").Single().Value);
        Assert.Equal("target.xhtml#new", (string?)reopened.GetContentXml("source").Descendants(Html + "a").Single().Attribute("href"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DanglingIncomingReferenceOrDuplicateIdentifierRollsBackEveryDocument(bool duplicate) {
        var book = Book();
        byte[] before = book.Write().Bytes;
        var target = book.GetContentXml("target");
        var source = book.GetContentXml("source");
        source.Descendants(Html + "a").Single().Value = "Edited";
        if (duplicate) target.Root!.Element(Html + "body")!.Add(new XElement(Html + "p", new XAttribute("id", "old"), "Duplicate"));
        else target.Descendants(Html + "p").Single().SetAttributeValue("id", "new");
        Assert.Throws<InvalidDataException>(() => book.SetContentXml(new Dictionary<string, XDocument> { ["source"] = source, ["target"] = target }));
        Assert.Equal(before, book.Write().Bytes);
    }

    [Fact]
    public void ChapterNestedTooDeeplyToReadCanBeReplaced() {
        using var package = new MemoryStream();
        byte[] bytes = Book().Write().Bytes;
        package.Write(bytes, 0, bytes.Length);
        using (var archive = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = archive.Entries.Single(item => item.FullName.EndsWith("/target.xhtml", StringComparison.Ordinal));
            XDocument chapter;
            using (Stream input = entry.Open()) chapter = XDocument.Load(input);
            XElement parent = chapter.Descendants(Html + "body").Single();
            for (int depth = 0; depth < 300; depth++) {
                var child = new XElement(Html + "div");
                parent.Add(child);
                parent = child;
            }
            string path = entry.FullName;
            entry.Delete();
            using Stream output = archive.CreateEntry(path).Open();
            chapter.Save(output);
        }
        package.Position = 0;
        var book = EpubPublication.Load(package);
        XDocument replacement = Book().GetContentXml("target");
        replacement.Descendants(Html + "p").Single().Value = "Replaced";

        book.SetContentXml(new Dictionary<string, XDocument> { ["target"] = replacement });

        Assert.Equal("Replaced", book.GetContentXml("target").Descendants(Html + "p").Single().Value);
    }

    [Fact]
    public void CancellationLeavesRetainedPublicationUnchanged() {
        var book = Book(); byte[] before = book.Write().Bytes;
        using var cancellation = new CancellationTokenSource(); cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() => book.SetContentXml(new Dictionary<string, XDocument> { ["target"] = book.GetContentXml("target") }, cancellation.Token));
        Assert.Equal(before, book.Write().Bytes);
    }

    [Fact]
    public void AggregateRetentionIsEnforcedWhileBatchPayloadsAreStaged() {
        var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Bounded", Language = "en", Limits = new EpubPublicationLoadOptions {
            MaxExpandedBytes = 12_000,
            MaxEntryBytes = 8_000
        } });
        foreach (string id in new[] { "a", "b", "c" })
            book.AddChapter(id, "EPUB/" + id + ".xhtml", id, "<p>Original</p>");
        byte[] before = book.Write().Bytes;
        var edits = new Dictionary<string, XDocument>();
        foreach (string id in new[] { "a", "b", "c" }) {
            XDocument document = book.GetContentXml(id);
            document.Descendants(Html + "p").Single().Value = new string('x', 5_000);
            edits.Add(id, document);
        }

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => book.SetContentXml(edits));
        Assert.Equal(before, book.Write().Bytes);
    }

    private static EpubPublication Book() {
        var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Editorial", Language = "en" });
        book.AddChapter("target", "EPUB/target.xhtml", "Target", "<p id='old'>Original</p>");
        book.AddChapter("source", "EPUB/source.xhtml", "Source", "<p><a href='target.xhtml#old'>Target</a></p>");
        return book;
    }
}
