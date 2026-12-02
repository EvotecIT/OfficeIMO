using System.Buffers.Binary;
using System.Xml.Linq;
using OfficeIMO.Epub;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed class PdfEpubWorkflowTests {
    [Fact]
    public async Task AutoPublishesTextPdfWithReadableChaptersAndLocalNavigation() {
        using var files = new ConversionFiles(CreateTextPdf());
        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions());

        Assert.True(result.Succeeded, result.Summary);
        EpubDocument book = files.ReadBook();
        Assert.Equal("Field guide", book.Title);
        Assert.All(book.Chapters, chapter => Assert.False(chapter.IsFixedLayout));
        EpubChapter opening = Assert.Single(book.Chapters,
            chapter => chapter.Text.Contains("Native opening paragraph", StringComparison.Ordinal));
        EpubChapter details = Assert.Single(book.Chapters,
            chapter => chapter.Text.Contains("Native destination paragraph", StringComparison.Ordinal));
        Assert.NotEqual(opening.Path, details.Path);

        var destination = Assert.Single(book.TableOfContents, item => item.Label == "Destination");
        Assert.Equal(details.Path, destination.Target);
        Assert.NotNull(destination.Fragment);
        Assert.Contains(ReadHtml(details).Descendants(), element => (string?)element.Attribute("id") == destination.Fragment);
        Assert.Contains(ReadHtml(opening).Descendants(), element => element.Name.LocalName == "a" &&
            (string?)element.Attribute("href") is string href &&
            ResolveReference(opening.Path, href) == (details.Path, "#" + destination.Fragment));
    }

    [Fact]
    public async Task FixedLayoutPreservesSelectedPageOccurrencesAndRotation() {
        using PdfDocument source = PdfDocument.Load(CreateTextPdf());
        using PdfDocument rotated = source.Pages.Rotate(90, 2);
        using var files = new ConversionFiles(rotated.ToBytes());
        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions {
            Layout = PdfEpubLayout.FixedLayout, RenderDpi = 72
        }, PdfPageSelection.From(2, 1, 2));

        Assert.True(result.Succeeded, result.Summary);
        EpubDocument book = files.ReadBook();
        Assert.Equal(book.Chapters.Select(chapter => chapter.Path), book.PageList.Select(item => item.Target));
        Assert.Collection(book.Chapters,
            chapter => AssertFixedPage(book, chapter, 180, 240),
            chapter => AssertFixedPage(book, chapter, 240, 180),
            chapter => AssertFixedPage(book, chapter, 180, 240));
        Assert.Equal(3, book.Chapters.Select(chapter => chapter.Path).Distinct().Count());
    }

    [Fact]
    public async Task AutoReportsImageOnlyPageAndPublishesBothPagesInFixedLayout() {
        using var files = new ConversionFiles(CreateMixedPdf());

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions { RenderDpi = 72 });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Contains(result.Diagnostics, finding => finding.Code == "PDF_EPUB_AUTO_FIXED_LAYOUT");
        OfficeWorkflowDiagnostic ocr = Assert.Single(result.Diagnostics, finding => finding.Code == "PDF_EPUB_PAGE_OCR_REQUIRED");
        Assert.Equal("page-2", ocr.Details["location"]);
        EpubDocument book = files.ReadBook();
        Assert.Collection(book.Chapters,
            chapter => AssertFixedPage(book, chapter, 240, 180),
            chapter => AssertFixedPage(book, chapter, 240, 180));
    }

    [Fact]
    public async Task PdfEpubReopenIgnoresUnrelatedManuscriptLimits() {
        using var files = new ConversionFiles(CreateTextPdf());
        var manuscript = new EpubManuscriptOptions {
            RetentionLimits = new EpubPublicationLoadOptions { MaxEntries = 1 }
        };

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions(), manuscript: manuscript);

        Assert.True(result.Succeeded, result.Summary);
        Assert.NotEmpty(files.ReadBook().Chapters);
    }

    [Fact]
    public async Task FixedLayoutRequiresCopyPermissionEvenWhenPagesCanBeViewed() {
        using PdfDocument source = PdfDocument.Load(CreateTextPdf());
        byte[] protectedPdf = source.Security.Encrypt(new("reader") {
            OwnerPassword = "owner",
            AllowedPermissions = PdfStandardPermissions.Print
        }).Pdf;
        using PdfDocument view = PdfDocument.Load(protectedPdf, new PdfLoadOptions { Password = "reader" });
        Assert.True(view.Render.DisplayPage(1).Succeeded);
        using var files = new ConversionFiles(protectedPdf);

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions { Layout = PdfEpubLayout.FixedLayout }, password: "reader");

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains(result.Diagnostics, finding => finding.Details.TryGetValue("exceptionType", out string? type) &&
            type == nameof(PdfPermissionDeniedException));
        Assert.False(File.Exists(files.Output));
    }

    [Fact]
    public async Task ReflowableScanFailureDoesNotReplaceExistingOutput() {
        using var files = new ConversionFiles(CreateMixedPdf());
        byte[] previousOutput = [0x12, 0x34, 0x56];
        File.WriteAllBytes(files.Output, previousOutput);

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions { Layout = PdfEpubLayout.Reflowable });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains(result.Diagnostics, finding => finding.Code == "PDF_EPUB_REFLOW_UNAVAILABLE");
        Assert.Equal(previousOutput, File.ReadAllBytes(files.Output));
        Assert.Equal(new[] { "book.epub", "manual.pdf" }, Directory.GetFileSystemEntries(files.DirectoryPath)
            .Select(Path.GetFileName).OrderBy(name => name, StringComparer.Ordinal));
    }

    [Fact]
    public async Task OcrRunsOnlyOnImageOnlyPageAndPublishesBothPagesAsReflow() {
        using var files = new ConversionFiles(CreateMixedPdf());
        var requests = new List<int?>();
        var engine = new DelegateOcrEngine("book-fixture", (request, token) => {
            token.ThrowIfCancellationRequested();
            requests.Add(request.PageNumber);
            return Task.FromResult(new OcrResult {
                Text = "Recovered",
                Spans = [new OcrTextSpan {
                    Text = "Recovered", Level = OcrTextSpanLevel.Word, Confidence = 1,
                    CoordinateUnit = OcrCoordinateUnit.Points,
                    Region = new OcrRegion { X = 24, Y = 40, Width = 62, Height = 12 }
                }]
            });
        }, new OcrEngineCapabilities {
            SupportedMediaTypes = ["image/png"], SupportsWordSpans = true, SupportsConfidence = true
        });

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions { OcrEngine = engine });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(2, Assert.Single(requests));
        OfficeWorkflowDiagnostic ocr = Assert.Single(result.Diagnostics, finding => finding.Code == "PDF_EPUB_PAGE_OCR");
        Assert.Equal("page-2", ocr.Details["location"]);
        EpubDocument book = files.ReadBook();
        Assert.All(book.Chapters, chapter => Assert.False(chapter.IsFixedLayout));
        string text = string.Join("\n", book.Chapters.Select(chapter => chapter.Text));
        Assert.Contains("Native opening paragraph", text, StringComparison.Ordinal);
        Assert.Contains("Recovered", text, StringComparison.Ordinal);
    }

    private static byte[] CreateTextPdf() {
        using PdfDocument document = NewPdf();
        document.H1("Opening")
            .Paragraph(p => p.AddText("Native opening paragraph."))
            .Paragraph(p => p.AddBookmarkLink("See destination", "details"))
            .PageBreak()
            .Bookmark("details").H1("Destination")
            .Paragraph(p => p.AddText("Native destination paragraph."));
        return document.ToBytes();
    }

    private static byte[] CreateMixedPdf() {
        using PdfDocument document = NewPdf();
        document.Paragraph(p => p.AddText("Native opening paragraph."))
            .PageBreak()
            .Canvas(canvas => canvas.Image(OcrSessionWorkflowTests.Png(), OfficeLength.Points(0),
                OfficeLength.Points(0), OfficeLength.Points(240), OfficeLength.Points(180), alternativeText: "Scanned page"));
        return document.ToBytes();
    }

    private static PdfDocument NewPdf() => PdfDocument.Create(new PdfCreateOptions {
        PageSetup = { Size = new PdfPageSize(OfficeLength.Points(240), OfficeLength.Points(180)) },
        CreateOutlineFromHeadings = true,
        DefaultFont = PdfStandardFont.Helvetica
    }).Meta(title: "Field guide");

    private static void AssertFixedPage(EpubDocument book, EpubChapter chapter, int width, int height) {
        Assert.True(chapter.IsFixedLayout);
        XDocument html = ReadHtml(chapter);
        XElement viewport = Assert.Single(html.Descendants(), element => element.Name.LocalName == "meta" &&
            (string?)element.Attribute("name") == "viewport");
        string viewportContent = ((string?)viewport.Attribute("content") ?? "").Replace(" ", string.Empty, StringComparison.Ordinal);
        Assert.Equal(new[] { $"width={width}", $"height={height}" }, viewportContent.Split(','));

        XElement image = Assert.Single(html.Descendants(), element => element.Name.LocalName == "img");
        string src = Assert.IsType<string>((string?)image.Attribute("src"));
        string path = ResolveReference(chapter.Path, src).Path;
        EpubResource resource = Assert.Single(book.Resources, item => item.Path == path && item.MediaType == "image/png");
        byte[] png = Assert.IsType<byte[]>(resource.Data);
        Assert.Equal((width, height), (BinaryPrimitives.ReadInt32BigEndian(png.AsSpan(16)),
            BinaryPrimitives.ReadInt32BigEndian(png.AsSpan(20))));
    }

    private static XDocument ReadHtml(EpubChapter chapter) => XDocument.Parse(Assert.IsType<string>(chapter.Html));

    private static (string Path, string Fragment) ResolveReference(string chapterPath, string reference) {
        var resolved = new Uri(new Uri("https://book.invalid/" + chapterPath), reference);
        return (Uri.UnescapeDataString(resolved.AbsolutePath.TrimStart('/')), resolved.Fragment);
    }

    private sealed class ConversionFiles : IDisposable {
        private readonly DirectoryInfo _directory = Directory.CreateTempSubdirectory("officeimo-pdf-epub-");

        internal ConversionFiles(byte[] pdf) => File.WriteAllBytes(Input, pdf);
        internal string DirectoryPath => _directory.FullName;
        private string Input => Path.Combine(DirectoryPath, "manual.pdf");
        internal string Output => Path.Combine(DirectoryPath, "book.epub");

        internal Task<OfficeWorkflowResult> RunAsync(PdfEpubOptions options, PdfPageSelection? pages = null, EpubManuscriptOptions? manuscript = null, string? password = null) =>
            new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert,
                ConversionRouteId = "pdf-epub",
                InputPath = Input,
                OutputPath = Output,
                ConflictPolicy = OfficePublicationPolicy.Replace,
                PdfPassword = password,
                InputPdfLoadOptions = pages == null ? null : new PdfLoadOptions { PageSelection = pages },
                ConversionOptions = new OfficeConversionOptions {
                    RegisteredSettings = new OfficeWorkflowRouteSettings { PdfEpub = options, EpubManuscript = manuscript }
                }
            });

        internal EpubDocument ReadBook() => EpubDocument.Load(Output, new EpubLoadOptions {
            IncludeRawHtml = true, IncludeResourceData = true, FallbackToHtmlScan = false
        });

        public void Dispose() => _directory.Delete(recursive: true);
    }
}
