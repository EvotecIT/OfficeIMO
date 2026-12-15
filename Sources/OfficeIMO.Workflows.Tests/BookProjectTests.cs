using OfficeIMO.Epub;
using OfficeIMO.Html;
using System.Xml.Linq;

namespace OfficeIMO.Workflows.Tests;

public sealed class BookProjectTests {
    [Fact]
    public void ChapterMergeIsUndoableAndRetainsChapterNavigationAfterProjectReopen() {
        var publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en" });
        publication.AddChapter("one", "EPUB/one.xhtml", "One", "<p>First</p>");
        publication.AddChapter("two", "EPUB/two.xhtml", "Two", "<p>Second</p>");
        var project = BookProject.FromEpub(publication.Write().Bytes);
        project.MergeChapters("one", "two", "second-start");
        Assert.Single(project.Publication.Spine);
        Assert.Equal("EPUB/one.xhtml", project.Publication.Write().Report.MergedEntries["EPUB/two.xhtml"]);
        project.Undo(); Assert.Equal(2, project.Publication.Spine.Count);
        project.Redo();
        var reopened = BookProject.LoadProject(project.ToProjectBytes());
        Assert.Single(reopened.Publication.Spine);
        Assert.Equal("second-start", reopened.Publication.Read().TableOfContents[1].Fragment);
        Assert.Contains("FirstSecond", reopened.Publication.GetContentXml("one").Root!.Element(XName.Get("body", "http://www.w3.org/1999/xhtml"))!.Value);
    }

    [Fact]
    public void ChapterSplitParticipatesInUndoRedoAndProjectPersistence() {
        var publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en" });
        publication.AddChapter("one", "EPUB/one.xhtml", "One", "<h1>First</h1><p id='cut'>Second</p>");
        var project = BookProject.FromEpub(publication.Write().Bytes);
        project.SplitChapter("one", "cut", "two", "EPUB/parts/two.xhtml", "Two");
        Assert.Equal(new[] { "one", "two" }, project.Publication.Spine.Select(item => item.ManifestId));
        project.Undo();
        Assert.Single(project.Publication.Spine);
        Assert.Contains("Second", project.Publication.GetContentXml("one").ToString());
        project.Redo();
        var reopened = BookProject.LoadProject(project.ToProjectBytes());
        Assert.Equal("EPUB/parts/two.xhtml", reopened.Publication.Read().TableOfContents[1].Target);
        Assert.Equal("cut", reopened.Publication.Read().TableOfContents[1].Fragment);
        Assert.DoesNotContain("Second", reopened.Publication.GetContentXml("one").ToString());
    }

    [Fact]
    public void ResourceRenameRepairsNavigationAndParticipatesInUndoRedo() {
        var project = BookProject.Create("Book");
        string id = project.Publication.Spine[0].ManifestId;
        string oldPath = project.Publication.Manifest.Single(item => item.Id == id).Reference.ContainerPath!;
        project.RenameResource(id, "EPUB/edited/first.xhtml");
        Assert.Equal("EPUB/edited/first.xhtml", project.Publication.Read().TableOfContents[0].Target);
        project.Undo();
        Assert.Equal(oldPath, project.Publication.Read().TableOfContents[0].Target);
        project.Redo();
        var reopened = BookProject.LoadProject(project.ToProjectBytes());
        Assert.Equal("EPUB/edited/first.xhtml", reopened.Publication.Read().TableOfContents[0].Target);
    }

    [Theory]
    [InlineData("rename", EpubVersion.Epub3)]
    [InlineData("move", EpubVersion.Epub3)]
    [InlineData("remove", EpubVersion.Epub3)]
    [InlineData("batch", EpubVersion.Epub3)]
    [InlineData("rename", EpubVersion.Epub2)]
    [InlineData("move", EpubVersion.Epub2)]
    [InlineData("remove", EpubVersion.Epub2)]
    [InlineData("batch", EpubVersion.Epub2)]
    public void TruncatedNavigationCannotBeUsedToRewriteThePublication(string operation, EpubVersion version) {
        var publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en", Version = version });
        publication.AddChapter("one", "EPUB/one.xhtml", "One", "<p>One</p>");
        publication.AddChapter("two", "EPUB/two.xhtml", "Two", "<p>Two</p>");
        publication.Navigation(new[] { new EpubNavigationEntry("One", "EPUB/one.xhtml"), new EpubNavigationEntry("Two", "EPUB/two.xhtml") }
            .Concat(Enumerable.Range(0, 10_000).Select(index => new EpubNavigationEntry("Section " + index, "EPUB/one.xhtml"))));
        var project = BookProject.FromEpub(publication.Write().Bytes);
        byte[] before = project.ToEpubBytes();
        Assert.Throws<InvalidDataException>(() => {
            if (operation == "rename") project.RenameChapter(0, "Renamed");
            else if (operation == "move") project.MoveChapter(0, 1);
            else if (operation == "batch") project.ApplyEdits(new BookProjectEdits { Title = "Changed", ChapterTitles = new Dictionary<string, string> { ["one"] = "Renamed" } });
            else project.RemoveChapter(1);
        });
        Assert.Equal(before, project.ToEpubBytes());
    }
    [Theory]
    [InlineData(EpubVersion.Epub3)]
    [InlineData(EpubVersion.Epub2)]
    public void OversizedNavigationIsRetainedWhenItsProjectionCannotBeEdited(EpubVersion version) {
        var publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en", Version = version });
        publication.AddChapter("one", "EPUB/one.xhtml", "One", "<p>One</p>");
        XDocument navigation = publication.GetContentXml("navigation");
        navigation.Root!.Add(new XComment(new string('x', 5 * 1024 * 1024)));
        publication.UpdateResource("navigation", System.Text.Encoding.UTF8.GetBytes(navigation.ToString()));
        var project = BookProject.FromEpub(publication.Write().Bytes);
        byte[] before = project.ToEpubBytes();
        Assert.Throws<InvalidDataException>(() => project.RenameChapter(0, "Changed"));
        Assert.Equal(before, project.ToEpubBytes());
    }
    [Fact]
    public void NavigationBeyondTheReaderDepthIsPreservedWhenRenameIsRejected() {
        var publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en" });
        publication.AddChapter("one", "EPUB/one.xhtml", "One", "<p>One</p>");
        var nested = new EpubNavigationEntry("Leaf", "EPUB/one.xhtml");
        for (int depth = 0; depth < 64; depth++) nested = new EpubNavigationEntry("Level " + depth, "EPUB/one.xhtml", [nested]);
        publication.Navigation([nested]);
        var project = BookProject.FromEpub(publication.Write().Bytes);
        byte[] before = project.ToEpubBytes();
        Assert.Throws<InvalidDataException>(() => project.RenameChapter(0, "Changed"));
        Assert.Equal(before, project.ToEpubBytes());
    }
    [Fact]
    public void RemovingAChapterCannotDiscardTruncatedPageListOrLandmarks() {
        var publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en" });
        publication.AddChapter("one", "EPUB/one.xhtml", "One", "<p>One</p>");
        publication.AddChapter("two", "EPUB/two.xhtml", "Two", "<p>Two</p>");
        publication.Navigation([new("One", "EPUB/one.xhtml"), new("Two", "EPUB/two.xhtml")],
            Enumerable.Range(1, 10_000).Select(index => new EpubNavigationEntry(index.ToString(), "EPUB/one.xhtml")),
            [new("Start", "EPUB/one.xhtml", semanticType: "bodymatter")]);
        var project = BookProject.FromEpub(publication.Write().Bytes);
        byte[] before = project.ToEpubBytes();
        Assert.Throws<InvalidDataException>(() => project.RemoveChapter(1));
        Assert.Equal(before, project.ToEpubBytes());
    }
    [Fact]
    public void ChapterRenameUpdatesOnlyItsPrimaryNavigationLabelIncludingNestedEntries() {
        var publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en" });
        publication.AddChapter("one", "EPUB/one.xhtml", "One", "<h1 id='one'>One</h1><h2 id='details'>Details</h2>");
        publication.AddChapter("two", "EPUB/two.xhtml", "Two", "<p>Two</p>");
        publication.Navigation(new[] {
            new EpubNavigationEntry("Two", "EPUB/two.xhtml", new[] { new EpubNavigationEntry("One", "EPUB/one.xhtml#one") }),
            new EpubNavigationEntry("Details", "EPUB/one.xhtml#details")
        });
        var project = BookProject.FromEpub(publication.Write().Bytes);
        project.RenameChapter(0, "Renamed");
        var toc = project.Publication.Read().TableOfContents;
        Assert.Equal("Renamed", toc[0].Children[0].Label);
        Assert.Equal("Details", toc[1].Label);
    }
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PreviewUsesSpineIdentityWhenAnEarlierChapterExceedsTheReadBudget(bool selectLargeChapter) {
        var publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en" });
        publication.AddChapter("large", "EPUB/large.xhtml", "Large", "<p>Large</p><!--" + new string('x', 5 * 1024 * 1024) + "-->");
        publication.AddChapter("small", "EPUB/small.xhtml", "Small", "<p>Small selected chapter</p>");
        var project = BookProject.FromEpub(publication.Write().Bytes);
        if (selectLargeChapter) Assert.Throws<InvalidDataException>(() => project.PreviewChapter(0));
        else Assert.NotEmpty(Assert.Single(project.PreviewChapter(1)).Bytes!);
    }
    [Theory]
    [InlineData("{\"Version\":99,\"Diagnostics\":[]}", typeof(NotSupportedException))]
    [InlineData("{\"Version\":1,\"Diagnostics\":[],\"Unexpected\":true}", typeof(System.Text.Json.JsonException))]
    [InlineData("{\"Version\":1,\"Diagnostics\":[{\"Code\":\"TEST\",\"Message\":\"Finding\",\"Source\":\"HTML\",\"LossKind\":99}]}", typeof(InvalidDataException))]
    public void InvalidProjectReviewRecordsAreRejected(string review, Type expectedException) {
        using var bytes = new MemoryStream();
        using (var zip = new System.IO.Compression.ZipArchive(bytes, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
            using (var publication = zip.CreateEntry("publication.epub").Open()) publication.Write(BookProject.Create("Book").ToEpubBytes());
            using var record = new StreamWriter(zip.CreateEntry("project.json").Open()); record.Write(review);
        }
        Assert.IsType(expectedException, Record.Exception(() => BookProject.LoadProject(bytes.ToArray())));
    }
    [Fact]
    public void ExistingProjectStylesheetPathsAreRetainedAndForeignIdentifierCollisionsAreAtomic() {
        var publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en" });
        publication.AddStylesheet("book-project-style", "EPUB/styles/custom style.css", "p{color:red}");
        publication.AddChapter("chapter", "EPUB/text/one.xhtml", "One", "<p>Body</p>");
        var project = BookProject.FromEpub(publication.Write().Bytes);
        var content = project.Publication.GetContentXml("chapter");
        XNamespace html = "http://www.w3.org/1999/xhtml";
        content.Root!.Element(html + "head")!.Add(new XElement(html + "base", new XAttribute("href", "../")));
        project.Publication.SetContentXml("chapter", content);
        project.Stylesheet("p{color:blue}");
        Assert.Contains("custom%20style.css", project.Publication.GetContentXml("chapter").ToString());
        project.SaveAsEpub(new MemoryStream()).ThrowIfLoss();
        var foreign = BookProject.Create("Other");
        foreign.Publication.AddResource("book-project-style", "EPUB/data.bin", "application/octet-stream", [1, 2, 3]);
        byte[] before = foreign.ToEpubBytes();
        Assert.Throws<InvalidDataException>(() => foreign.Stylesheet("p{color:red}"));
        Assert.Equal(before, foreign.ToEpubBytes());
    }
    [Fact]
    public void ChapterInsertionRemovalAndUndoRetainTheBookAndStyles() {
        var project = BookProject.Create("Book");
        project.Stylesheet("p{color:navy}");
        string id = project.AddChapter("Second");
        Assert.Equal(2, project.Publication.Spine.Count);
        Assert.Contains("project.css", project.Publication.GetContentXml(id).ToString());
        project.RemoveChapter(1);
        Assert.Single(project.Publication.Spine);
        project.Undo();
        Assert.Equal(2, project.Publication.Spine.Count);
        Assert.Equal("Second", project.Publication.Read().Chapters[1].Title);
        project.Redo();
        Assert.Single(project.Publication.Spine);
        Assert.Throws<InvalidOperationException>(() => project.RemoveChapter(0));
    }
    [Fact]
    public void EditorBatchIsAtomicAndDeletionCannotBreakRetainedChapterLinks() {
        var project = Source();
        byte[] before = project.ToEpubBytes();
        Assert.Throws<InvalidDataException>(() => project.RemoveChapter(1));
        Assert.Equal(before, project.ToEpubBytes());
        Assert.ThrowsAny<Exception>(() => project.ApplyEdits(new BookProjectEdits {
            Title = "Changed", ChapterBodies = new Dictionary<string, string> { ["chapter-2"] = "<!DOCTYPE body [<!ENTITY x 'Unsafe'>]><body xmlns='http://www.w3.org/1999/xhtml'>&x;</body>" }
        }));
        Assert.Equal(before, project.ToEpubBytes());
        project.ApplyEdits(new BookProjectEdits { Title = "Updated", ChapterTitles = new Dictionary<string, string> { ["chapter-1"] = "First" } });
        Assert.Equal("Updated", project.Publication.Title);
        Assert.Equal("First", project.Publication.Read().TableOfContents[0].Label);
        project.Undo();
        Assert.Equal("Book", project.Publication.Title);
    }
    [Fact]
    public void ProjectSaveReopensImportedPublicationAndRetainsReviewAcceptance() {
        var imported = HtmlConversionDocument.Parse("<title>Book</title><h1>One</h1><p>Text</p><script>ignored()</script><h1>Two</h1><p>Final</p>").ToEpubAsync().GetAwaiter().GetResult();
        BookProject project = BookProject.FromImport(imported);
        Assert.False(project.CanExport);
        Assert.Throws<InvalidOperationException>(() => project.ToEpubBytes());
        project.AcknowledgeImportLoss();
        BookProject restored = BookProject.LoadProject(project.ToProjectBytes());
        Assert.True(restored.CanExport);
        Assert.True(restored.ImportLossAcknowledged);
        Assert.Contains(restored.ImportDiagnostics, item => item.Code == "EPUB_IMPORT_ACTIVE_CONTENT_OMITTED");
        Assert.Equal(2, EpubDocument.Load(new MemoryStream(restored.ToEpubBytes())).Chapters.Count);
    }

    [Fact]
    public void ChapterChangesReorderNavigationAndRejectInvalidEditsWithoutChangingTheBook() {
        var project = Source();
        project.MoveChapter(1, 0);
        project.RenameChapter(0, "New title");
        var reopened = EpubDocument.Load(new MemoryStream(project.ToEpubBytes()));
        Assert.Equal(new[] { "New title", "One" }, reopened.Chapters.Select(item => item.Title));
        Assert.Equal(new[] { "New title", "One" }, reopened.TableOfContents.Select(item => item.Label));
        byte[] before = project.ToEpubBytes();
        Assert.ThrowsAny<Exception>(() => project.MoveChapter(0, 99));
        Assert.Equal(before, project.ToEpubBytes());
        Assert.Throws<OperationCanceledException>(() => project.RenameChapter(0, "Cancelled", new CancellationToken(true)));
        Assert.Equal(before, project.ToEpubBytes());
    }

    [Fact]
    public void ProjectStyleAndCoverRemainDeclaredAfterSaveAndExport() {
        var project = Source();
        project.Stylesheet("body{font-family:serif;line-height:1.6}");
        const string png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=";
        project.CoverImage(Convert.FromBase64String(png), "image/png");
        var restored = BookProject.LoadProject(project.ToProjectBytes());
        var reopened = restored.Publication.Read(new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        Assert.Contains(reopened.Resources, item => (item.Properties ?? string.Empty).Split(' ').Contains("cover-image"));
        Assert.Contains(restored.Publication.Manifest, item => item.Id == "book-project-style");
        Assert.All(restored.Publication.Spine, chapter => Assert.Contains("project.css", restored.Publication.GetContentXml(chapter.ManifestId).ToString()));
        restored.SaveAsEpub(new MemoryStream()).ThrowIfLoss();
    }

    [Fact]
    public void FailedImportCannotBeAcceptedAsReadyForExport() {
        var project = BookProject.FromImport(HtmlConversionDocument.Parse("<title>Broken</title><h1>One</h1><a href='#missing'>Missing</a>").ToEpubAsync().GetAwaiter().GetResult());
        Assert.False(project.CanExport);
        Assert.Throws<InvalidOperationException>(project.AcknowledgeImportLoss);
        Assert.Throws<InvalidOperationException>(() => project.ToEpubBytes());
    }
    private static BookProject Source() => BookProject.FromImport(HtmlConversionDocument.Parse(
        "<title>Book</title><h1 id='one'>One</h1><p><a href='#two'>Next</a></p><h1 id='two'>Two</h1><p><a href='#one'>Back</a></p>").ToEpubAsync().GetAwaiter().GetResult());
}
