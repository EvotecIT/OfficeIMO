using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Chm.Tests;

public sealed class ConversionTests {
    [Fact]
    public void LinkedBookRetainsTopicAnchorsTablesAndPortableImages() {
        ChmDocument book = ChmDocument.Load(ChmFixture.Book());
        var html = book.ToHtmlDocumentResult();
        Assert.Equal(2, html.Value.Document.QuerySelectorAll("section[data-chm-topic]").Count);
        Assert.NotNull(html.Value.Document.QuerySelector("#chm-topic-2-part"));
        Assert.Equal("#chm-topic-2-part", html.Value.Document.QuerySelector("a")!.GetAttribute("href"));
        Assert.StartsWith("data:image/png;base64,", html.Value.Document.QuerySelector("img")!.GetAttribute("src"));
        var markdown = book.ConvertToMarkdownWithEvidence();
        Assert.Contains("Café", markdown.Value); Assert.Contains("Second topic", markdown.Value); Assert.Contains("42", markdown.Value);
        Assert.Contains("#chm-topic-2-part", markdown.Value);
        Assert.Contains(markdown.Report.Diagnostics, item => item.Code == "CHM_INDEX_METADATA" && item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Throws<OfficeConversionException>(() => markdown.ThrowIfLoss());
    }

    [Fact]
    public void BookWideAnchorNamesRetainTableHeadersAndAccessibleRelationships() {
        ChmDocument book = ChmDocument.Load(ChmFixture.Archive(new Dictionary<string, byte[]> {
            ["/table.html"] = ChmFixture.Html("<p id='description'>Values</p><table aria-describedby='description'><tr><th id='column'>Name</th></tr>" +
                "<tr><td headers='column'>Example</td></tr></table>")
        }));
        var projection = book.ToHtmlDocumentResult();
        Assert.Equal("chm-topic-1-column", projection.Value.Document.QuerySelector("td")!.GetAttribute("headers"));
        Assert.Equal("chm-topic-1-description", projection.Value.Document.QuerySelector("table")!.GetAttribute("aria-describedby"));
        var epub = book.ConvertToEpubWithEvidence(); Assert.True(epub.Succeeded);
        Assert.NotEmpty(epub.Publication.Write().Value);
    }

    [Fact]
    public void RepeatedAdjacentStylesheetsAreCollapsedWithoutReorderingTheCascade() {
        ChmDocument book = ChmDocument.Load(ChmFixture.Archive(new Dictionary<string, byte[]> {
            ["/1.html"] = ChmFixture.Html("<link rel='stylesheet' href='/a.css'><p>First</p>"),
            ["/2.html"] = ChmFixture.Html("<link rel='stylesheet' href='/a.css'><p>Second</p>"),
            ["/3.html"] = ChmFixture.Html("<link rel='stylesheet' href='/b.css'><link rel='stylesheet' href='/a.css'><p>Third</p>")
        }));
        var projection = book.ToHtmlDocumentResult();
        Assert.Equal(new[] { "chm://archive/a.css", "chm://archive/b.css", "chm://archive/a.css" },
            projection.Value.Document.QuerySelectorAll("link[rel=stylesheet]").Select(link => link.GetAttribute("href")));
    }

    [Fact]
    public async Task EpubReopensWithHierarchyAndEmbeddedResources() {
        ChmDocument book = ChmDocument.Load(ChmFixture.Book());
        EpubManuscriptResult imported = await book.ConvertToEpubWithEvidenceAsync();
        Assert.True(imported.Succeeded, string.Join("\n", imported.Report.Diagnostics.Select(item => item.Code + ": " + item.Message)));
        var result = book.ConvertToEpubBytesWithEvidence(writeOptions: new EpubSaveOptions { ModifiedAt = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero) });
        using var stream = new MemoryStream(result.Value); EpubDocument reopened = EpubDocument.Load(stream);
        Assert.Contains(reopened.Chapters, chapter => chapter.Text.Contains("Café"));
        Assert.Contains(reopened.Chapters, chapter => chapter.Text.Contains("42"));
        EpubNavigationItem group = Assert.Single(reopened.TableOfContents); Assert.Equal("Guide", group.Label); Assert.Equal(2, group.Children.Count);
        Assert.EndsWith("-part", group.Children[1].Fragment);
        Assert.Contains(imported.Publication.Manifest, item => item.MediaType == "image/png");
        Assert.DoesNotContain(reopened.Diagnostics, item => item.Severity == EpubDiagnosticSeverity.Error);
    }

    [Fact]
    public void PdfKeepsTopicPageBoundariesAndSearchableContent() {
        ChmDocument book = ChmDocument.Load(ChmFixture.Book());
        using PdfDocument converted = book.ToPdf(null, out OfficeConversionReport report);
        PdfDocument read = PdfDocument.Load(new System.IO.MemoryStream(converted.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        Assert.Equal(2, read.Pages.Count); string text = read.ExtractText();
        Assert.Contains("Café", text); Assert.Contains("Second topic", text); Assert.Contains("42", text);
        Assert.NotEmpty(read.Pages[0].GetImages());
        Assert.Contains(report.Diagnostics, item => item.Code == "CHM_PDF_TOPIC_LINKS");
    }

    [Fact]
    public void PdfSaveHonoursTheOuterFileConflictAndOutputLimitWithoutChangingCallerOptions() {
        ChmDocument book = ChmDocument.Load(ChmFixture.Book());
        var options = new ChmPdfExportOptions();
        PdfTaggedStructureMode tagging = options.HtmlPdfOptions.PdfOptions.TaggedStructureMode;
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-chm-pdf-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            string path = Path.Combine(folder, "book.pdf");
            book.SaveAsPdf(path, options);
            Assert.NotEqual(PdfTaggedStructureMode.None, tagging);
            Assert.Equal(tagging, options.HtmlPdfOptions.PdfOptions.TaggedStructureMode);
            options.FileConflict = OfficeFileConflictPolicy.Fail;
            Assert.Throws<IOException>(() => book.SaveAsPdf(path, options));
        } finally {
            Directory.Delete(folder, recursive: true);
        }
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => book.ToPdf(new ChmPdfExportOptions { MaxOutputBytes = 64 })).LimitName);
    }

    [Fact]
    public async Task ResourceResolverNeverDelegatesToExternalLocations() {
        ChmDocument original = ChmDocument.Load(ChmFixture.Book());
        ChmDocument book = ChmDocument.Load(ChmFixture.Archive(new Dictionary<string, byte[]> {
            ["/topic.html"] = ChmFixture.Html("<img src='https://example.invalid/pixel.png'><img src='file:///etc/passwd'><img src='pixel.png'>"),
            ["/pixel.png"] = original.FindEntry("/pixel.png")!.GetBytes()
        }));
        int delegated = 0;
        var rendering = new HtmlPdfExportOptions { ResourceResolver = (request, token) => { delegated++; return Task.FromResult<HtmlResolvedResource?>(null); } };
        rendering.PdfOptions.ResourcePolicy.AllowRemoteResourceResolution = true;
        var result = await book.ToPdfAsync(new ChmPdfExportOptions { HtmlPdfOptions = rendering });
        Assert.Equal(0, delegated); Assert.NotEmpty(result.Value.ToBytes());
        Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes())).Pages[0].GetImages());
        rendering.PdfOptions.ResourcePolicy.AllowEmbeddedPackageResources = false;
        var withoutImages = await book.ToPdfAsync(new ChmPdfExportOptions { HtmlPdfOptions = rendering });
        Assert.Empty(PdfDocument.Load(new System.IO.MemoryStream(withoutImages.Value.ToBytes())).Pages[0].GetImages());
    }

    [Fact]
    public void SelectionAggregateBudgetsAndCancellationAreExplicit() {
        ChmDocument book = ChmDocument.Load(ChmFixture.Book());
        var result = book.ConvertToMarkdownWithEvidence(new ChmConversionOptions { TopicPaths = new[] { "/guide/details.html" } });
        Assert.Contains("Second topic", result.Value); Assert.DoesNotContain("Café", result.Value);
        Assert.Single(result.Report.TopicPaths);
        Assert.Throws<ArgumentException>(() => book.ConvertToMarkdownWithEvidence(new ChmConversionOptions { TopicPaths = new[] { "/missing.html" } }));
        Assert.Equal("CHM_CONVERSION_LIMIT", Assert.Throws<OfficeLimitExceededException>(() => book.ConvertToMarkdownWithEvidence(new ChmConversionOptions { MaxTotalHtmlCharacters = 10 })).Code);
        Assert.Equal("CHM_CONVERSION_LIMIT", Assert.Throws<OfficeLimitExceededException>(() => book.ConvertToMarkdownWithEvidence(new ChmConversionOptions { MaxTopics = 1 })).Code);
        Assert.ThrowsAny<OperationCanceledException>(() => book.ToPdf(null, out _, new CancellationToken(true)));
    }

    [Fact]
    public void ActiveContentIsInertAndItsOmissionIsReported() {
        ChmDocument book = ChmDocument.Load(ChmFixture.Archive(new Dictionary<string, byte[]> {
            ["/topic.html"] = ChmFixture.Html("<p onclick='alert(1)'>Visible</p><script>danger()</script><object classid='clsid:example'>Control</object>")
        }));
        var projection = book.ToHtmlDocumentResult();
        Assert.DoesNotContain("danger()", projection.Value.SourceHtml); Assert.DoesNotContain("onclick", projection.Value.SourceHtml);
        Assert.Contains(projection.Report.Diagnostics, item => item.Code == "CHM_ACTIVE_CONTENT_OMITTED");
        Assert.Contains("danger()", book.Topics[0].ReadHtml());
    }
}
