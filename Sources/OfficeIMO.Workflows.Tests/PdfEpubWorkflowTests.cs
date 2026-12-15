using System.Buffers.Binary;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Epub;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;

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
        using PdfDocument rotated = source.Edited(copy => copy.Pages.Rotate(90, OfficePageSelector.From(2)));
        using var files = new ConversionFiles(rotated.ToBytes());
        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions {
            Layout = PdfEpubLayout.FixedLayout, RenderDpi = 72
        }, OfficePageSelector.From(2, 1, 2));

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
    public async Task AutoKeepsOnlyTheScannedOccurrenceFixedAndLinksToIt() {
        using var files = new ConversionFiles(CreateMixedPdf());

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions { RenderDpi = 72 }, OfficePageSelector.From(1, 2, 1));

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(new[] { "PDF_EPUB_PAGE_REFLOWABLE", "PDF_EPUB_PAGE_FIXED_LAYOUT", "PDF_EPUB_PAGE_REFLOWABLE" },
            result.Diagnostics.Where(finding => finding.Code is "PDF_EPUB_PAGE_REFLOWABLE" or "PDF_EPUB_PAGE_FIXED_LAYOUT")
                .Select(finding => finding.Code));
        Assert.Contains(result.Diagnostics, finding => finding.Code == "PDF_EPUB_AUTO_HYBRID");
        OfficeDiagnostic ocr = Assert.Single(result.Diagnostics, finding => finding.Code == "PDF_EPUB_PAGE_OCR_REQUIRED");
        Assert.Equal("page-2", ocr.Location);
        EpubDocument book = files.ReadBook();
        Assert.Collection(book.Chapters,
            chapter => Assert.False(chapter.IsFixedLayout),
            chapter => AssertFixedPage(book, chapter, 240, 180),
            chapter => Assert.False(chapter.IsFixedLayout));
        Assert.Contains("Native opening paragraph", book.Chapters[0].Text, StringComparison.Ordinal);
        Assert.Contains("Native opening paragraph", book.Chapters[2].Text, StringComparison.Ordinal);
        Assert.Equal(book.Chapters.Select(chapter => chapter.Path), book.PageList.Select(item => item.Target));
        Assert.Equal(new[] { "Page 1", "Page 2", "Page 1" }, book.PageList.Select(item => item.Label));
        EpubNavigationItem scan = book.PageList[1];
        Assert.Contains(ReadHtml(book.Chapters[0]).Descendants(), element => element.Name.LocalName == "a" &&
            (string?)element.Attribute("href") is string href &&
            ResolveReference(book.Chapters[0].Path, href) == (scan.Target, "#" + scan.Fragment));
    }

    [Fact]
    public async Task AutoKeepsConsecutiveScansSeparateWhenTextLinksBackToTheFirstSelectedScan() {
        using var files = new ConversionFiles(PdfEpubFixture.Mixed(ReadScan("phototest.png"), secondScan: true));

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions { RenderDpi = 72 }, OfficePageSelector.From(2, 1, 3, 2));

        Assert.True(result.Succeeded, result.Summary);
        EpubDocument book = files.ReadBook();
        Assert.Collection(book.Chapters,
            chapter => AssertFixedPage(book, chapter, 240, 180),
            chapter => Assert.False(chapter.IsFixedLayout),
            chapter => AssertFixedPage(book, chapter, 240, 180),
            chapter => AssertFixedPage(book, chapter, 240, 180));
        Assert.Equal(book.Chapters.Select(chapter => chapter.Path), book.PageList.Select(item => item.Target));
        Assert.Equal(new[] { "Page 2", "Page 1", "Page 3", "Page 2" }, book.PageList.Select(item => item.Label));

        EpubChapter text = book.Chapters[1];
        EpubNavigationItem firstScan = book.PageList[0];
        Assert.Contains(ReadHtml(text).Descendants(), element => element.Name.LocalName == "a" &&
            (string?)element.Attribute("href") is string href &&
            ResolveReference(text.Path, href) == (firstScan.Target, "#" + firstScan.Fragment));
    }

    [Fact]
    public async Task AutoPreservesIndependentImageOnlyPdfWhenNoTextCanBeRecovered() {
        using var files = new ConversionFiles(ReadScan("phototest.pdf"));

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions { RenderDpi = 72 });

        Assert.True(result.Succeeded, result.Summary);
        EpubDocument book = files.ReadBook();
        Assert.True(Assert.Single(book.Chapters).IsFixedLayout);
        Assert.Contains(result.Diagnostics, finding => finding.Code == "PDF_EPUB_PAGE_OCR_REQUIRED");
    }

    [Fact]
    public async Task BookmarklessPdfUsesEditedChapterPlanAndKeepsRecoveredTextAndNotes() {
        using var files = new ConversionFiles(PdfEpubFixture.WithoutBookmarks());
        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions {
            EditChapterPlan = plan => {
                Assert.Equal(new[] { "Mapping the Coast", "Chapter II: Soundings" }, plan.Select(chapter => chapter.Title));
                PdfEpubChapterStart second = plan[1];
                Assert.Equal(3, second.PageOccurrence);
                plan[1] = new PdfEpubChapterStart(second.PageOccurrence, second.BlockNumber, "Soundings");
            }
        });

        Assert.True(result.Succeeded, result.Summary + " " + string.Join(" | ", result.Diagnostics.Select(item => item.Message)));
        EpubDocument book = files.ReadBook();
        Assert.Equal(new[] { "Mapping the Coast", "Soundings" }, book.TableOfContents.Select(item => item.Label));
        Assert.Equal(2, book.Chapters.Count);
        string text = string.Join(" ", book.Chapters.Select(chapter => chapter.Text));
        Assert.Contains("Their reconstruction kept", text, StringComparison.Ordinal);
        Assert.Contains("this conversion", text, StringComparison.Ordinal);
        Assert.Contains("Part did survive the winter.", text, StringComparison.Ordinal);
        Assert.Contains("Chapter 3 describes the survey.", text, StringComparison.Ordinal);
        Assert.DoesNotContain("COAST SURVEY BULLETIN", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Page 2", text, StringComparison.Ordinal);
        XDocument chapter = ReadHtml(book.Chapters[1]);
        XNamespace epub = "http://www.idpf.org/2007/ops";
        XElement reference = Assert.Single(chapter.Descendants(), element => (string?)element.Attribute(epub + "type") == "noteref");
        XElement note = Assert.Single(chapter.Descendants(), element => (string?)element.Attribute(epub + "type") == "footnote");
        Assert.Equal("#" + (string?)note.Attribute("id"), (string?)reference.Attribute("href"));
        Assert.Contains(note.Descendants(), element => (string?)element.Attribute("href") == "#" + (string?)reference.Attribute("id"));
    }

    [Fact]
    public async Task ReflowPublishesTextAndReportsOmissionWhenImagesExceedTheResourceLimit() {
        using PdfDocument source = NewPdf();
        source.Content.Paragraph("Readable text remains after image admission.");
        int imageLimit = new EpubManuscriptOptions().MaxResourceCount;
        source.Content.Canvas(canvas => {
            for (int index = 0; index <= imageLimit; index++) {
                byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2,
                    OfficeColor.FromRgb((byte)(index % 256), (byte)(index / 256), 128)));
                canvas.Image(png, OfficeLength.Points(8 + (index % 20) * 10),
                    OfficeLength.Points(44 + (index / 20) * 9), OfficeLength.Points(8),
                    OfficeLength.Points(8), alternativeText: "Color swatch " + index);
            }
        });
        using var files = new ConversionFiles(source.ToBytes());

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions { Layout = PdfEpubLayout.Reflowable });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Contains(result.Diagnostics, finding => finding.Code == OfficeDiagnosticCodes.ImageDataTooLarge &&
            finding.LossKind == OfficeConversionLossKind.Omission);
        EpubDocument book = files.ReadBook();
        Assert.Contains("Readable text remains", Assert.Single(book.Chapters).Text, StringComparison.Ordinal);
        Assert.Equal(imageLimit, book.Resources.Count(resource => resource.MediaType == "image/png"));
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
        Assert.True(view.Render.Pages(PdfImageExportOptions.ForDisplay())[0].Succeeded);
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
    public async Task OcrRunsOnlyOnEligibleScansAndReportsAcceptedConfidence() {
        using var files = new ConversionFiles(PdfEpubFixture.Mixed(ReadScan("phototest.png"), secondScan: true));
        var requests = new List<(int? Page, string? Language, int? Width)>();
        var engine = new DelegateOcrEngine("book-fixture", (request, token) => {
            token.ThrowIfCancellationRequested();
            requests.Add((request.PageNumber, request.Language, request.PixelWidth));
            return Task.FromResult(new OcrResult {
                Text = "Recovered smudge",
                Spans = [new OcrTextSpan {
                    Text = "Recovered", Level = OcrTextSpanLevel.Word, Confidence = 0.875,
                    CoordinateUnit = OcrCoordinateUnit.Points,
                    Region = new OcrRegion { X = 24, Y = 40, Width = 62, Height = 12 }
                }, new OcrTextSpan {
                    Text = "smudge", Level = OcrTextSpanLevel.Word,
                    CoordinateUnit = OcrCoordinateUnit.Points,
                    Region = new OcrRegion { X = 24, Y = 80, Width = 50, Height = 12 }
                }]
            });
        }, new OcrEngineCapabilities {
            SupportedMediaTypes = ["image/png"], SupportsWordSpans = true, SupportsConfidence = true
        });

        OfficeWorkflowResult result = await files.RunAsync(new PdfEpubOptions {
            OcrEngine = engine, OcrOptions = { Language = "eng+pol", Dpi = 96 }, OcrPages = OfficePageSelector.From(1, 2), RenderDpi = 72
        });

        Assert.True(result.Succeeded, result.Summary);
        var request = Assert.Single(requests);
        Assert.Equal(2, request.Page);
        Assert.Equal("eng+pol", request.Language);
        Assert.Equal(320, request.Width);
        Assert.Contains(result.Diagnostics, finding => finding.Code == "PDF_EPUB_OCR_PROVIDER" &&
            finding.Message.StartsWith("ocr-confidence-unavailable:", StringComparison.Ordinal));
        OfficeDiagnostic ocr = Assert.Single(result.Diagnostics, finding => finding.Code == "PDF_EPUB_PAGE_OCR");
        Assert.Equal("page-2", ocr.Location);
        OfficeDiagnostic confidence = Assert.Single(result.Diagnostics, finding => finding.Code == "PDF_EPUB_PAGE_OCR_CONFIDENCE");
        Assert.Equal("page-2", confidence.Location);
        Assert.Contains("0.875", confidence.Message, StringComparison.Ordinal);
        EpubDocument book = files.ReadBook();
        Assert.Single(book.Chapters, chapter => chapter.IsFixedLayout);
        Assert.False(book.Chapters[0].IsFixedLayout);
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

    private static byte[] CreateMixedPdf() => PdfEpubFixture.Mixed(ReadScan("phototest.png"));

    private static byte[] ReadScan(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "PdfEpub", name));

    private static PdfDocument NewPdf() {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = { Size = new OfficePageSize(OfficeLength.Points(240), OfficeLength.Points(180)) },
            CreateOutlineFromHeadings = true,
            DefaultFont = PdfStandardFont.Helvetica
        });
        document.UpdateProperties(new PdfDocumentProperties { Title = "Field guide" });
        return document;
    }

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

        internal Task<OfficeWorkflowResult> RunAsync(PdfEpubOptions options, OfficePageSelector? pages = null, EpubManuscriptOptions? manuscript = null, string? password = null) =>
            new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert,
                ConversionRouteId = "pdf-epub",
                InputPath = Input,
                OutputPath = Output,
                FileConflict = OfficeFileConflictPolicy.Replace,
                PdfPassword = password,
                InputPdfLoadOptions = pages == null ? null : new PdfLoadOptions { PageSelector = pages },
                ConversionOptions = new OfficeConversionOptions {
                    RouteOptions = new OfficeWorkflowRouteOptions { PdfEpub = options, EpubManuscript = manuscript }
                }
            });

        internal EpubDocument ReadBook() => EpubDocument.Load(Output, new EpubLoadOptions {
            IncludeRawHtml = true, IncludeResourceData = true, FallbackToHtmlScan = false
        });

        public void Dispose() => _directory.Delete(recursive: true);
    }
}
