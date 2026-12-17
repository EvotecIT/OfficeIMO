using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Epub;
using OfficeIMO.Epub.Image;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlEpubImageExportTests {
    private static readonly byte[] PixelPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNg+P//HwAF/gL9HjcXBgAAAABJRU5ErkJggg==");

    [Fact]
    public void SharedSelectorChoosesAChapterWithoutFilteringItsRenderedPagesAgain() {
        using var package = new MemoryStream(CreateEpub(includeSecondChapter: true));
        var book = EpubDocument.Load(package, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        var options = new EpubImageExportOptions { Mode = HtmlRenderMode.Paged, Format = OfficeImageExportFormat.Svg,
            PageSelector = OfficePageSelector.Parse("2") };
        var image = Assert.Single(book.ToImages(options));
        Assert.Contains("chapter2.xhtml", image.Source, StringComparison.Ordinal);
        Assert.Contains("Chapter Two", Encoding.UTF8.GetString(image.Bytes), StringComparison.Ordinal);
        Assert.Equal("2", options.PageSelector.Expression);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ParallelChapterRenderingKeepsSelectorOrderAndBytes(bool asynchronous) {
        using var package = new MemoryStream(CreateEpub(includeSecondChapter: true));
        var book = EpubDocument.Load(package, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        var options = new EpubImageExportOptions { Format = OfficeImageExportFormat.Svg, PageSelector = OfficePageSelector.Parse("2,1") };
        IReadOnlyList<OfficeImageExportResult> sequential = book.ToImages(options);
        options.MaxDegreeOfParallelism = 2;
        IReadOnlyList<OfficeImageExportResult> parallel = asynchronous ? (await book.ToImagesAsync(options)).Value : book.ToImages(options);

        Assert.Equal(new[] { "Chapter Two", "Chapter One" }, parallel.Select(image => image.Name));
        Assert.Equal(sequential.Select(image => image.Bytes), parallel.Select(image => image.Bytes));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EpubImageExport_KeepsCaseDistinctResourcePayloads(bool asynchronous) {
        byte[] package = OfficeIMO.Shared.Tests.EpubIntegrityFixtures.Package(new[] {
            ("c", "chapter.xhtml", "application/xhtml+xml", ""),
            ("upper", "images/A.png", "image/png", ""), ("lower", "images/a.png", "image/png", "") },
            "<itemref idref='c'/>", new[] {
                ("chapter.xhtml", OfficeIMO.Shared.Tests.EpubIntegrityFixtures.Xhtml("<p>Case-sensitive image</p><img src='images/a.png' width='64' height='64'/>")),
                ("images/A.png", "not a PNG"), ("images/a.png", "placeholder")
            });
        package = OfficeIMO.Shared.Tests.EpubIntegrityFixtures.ReplaceEntry(package, "EPUB/images/a.png", PixelPng);
        EpubDocument book = EpubDocument.Load(new MemoryStream(package), new EpubLoadOptions {
            IncludeRawHtml = true, IncludeResourceData = true
        });
        var options = new EpubImageExportOptions { Mode = HtmlRenderMode.Continuous };
        IReadOnlyList<OfficeImageExportResult> results = asynchronous
            ? (await book.ToImagesAsync(options)).Value
            : book.ToImages(options);
        OfficeImageExportResult image = Assert.Single(results);
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable);
        Assert.True(image.Bytes.Length > 100);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EpubImageExport_AppliesRelativeHtmlBaseExactlyOnce(bool asynchronous) {
        EpubDocument book = LoadBaseResourceBook("assets/", "pixel.png", "assets/pixel.png");
        var options = new EpubImageExportOptions { Mode = HtmlRenderMode.Continuous };
        OfficeImageExportResult result = Assert.Single(asynchronous
            ? (await book.ToImagesAsync(options)).Value
            : book.ToImages(options));
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EpubImageExport_ExternalHtmlBaseCannotSelectPackageBytes(bool asynchronous) {
        EpubDocument book = LoadBaseResourceBook("https://cdn.example/EPUB/", "images/pixel.png", "images/pixel.png");
        int calls = 0;
        var options = new EpubImageExportOptions {
            Mode = HtmlRenderMode.Continuous,
            ResourceResolver = (request, token) => {
                Assert.Equal("https://cdn.example/EPUB/images/pixel.png", request.Uri.AbsoluteUri);
                calls++;
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(PixelPng, "image/png"));
            }
        };
        OfficeImageExportResult result = Assert.Single(asynchronous
            ? (await book.ToImagesAsync(options)).Value
            : book.ToImages(options));
        Assert.Equal(asynchronous ? 1 : 0, calls);
        if (asynchronous) {
            Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable);
        } else {
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ExternalImagePending);
        }
    }

    [Fact]
    public void EpubImageExport_OtherVirtualOriginPortDoesNotAliasPackageBytes() {
        EpubDocument book = LoadBaseResourceBook("epub://document:123/EPUB/", "images/pixel.png", "images/pixel.png");
        OfficeImageExportResult result = Assert.Single(book.ToImages(new EpubImageExportOptions { Mode = HtmlRenderMode.Continuous }));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable);
    }

    [Fact]
    public void EpubImageExport_RendersInlineDataResources() {
        byte[] package = OfficeIMO.Shared.Tests.EpubIntegrityFixtures.Package(new[] {
            ("c", "chapter.xhtml", "application/xhtml+xml", "") },
            "<itemref idref='c'/>", new[] {
                ("chapter.xhtml", "<html xmlns='http://www.w3.org/1999/xhtml'><body><img src='data:image/png;base64," +
                    Convert.ToBase64String(PixelPng) + "' width='64' height='64'/></body></html>")
            });
        EpubDocument book = EpubDocument.Load(new MemoryStream(package), new EpubLoadOptions { IncludeRawHtml = true });

        OfficeImageExportResult result = Assert.Single(book.ToImages(new EpubImageExportOptions { Mode = HtmlRenderMode.Continuous }));

        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code.Contains("rejected", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
    }

    private static EpubDocument LoadBaseResourceBook(string baseHref, string imageHref, string resourcePath) {
        byte[] package = OfficeIMO.Shared.Tests.EpubIntegrityFixtures.Package(new[] {
            ("c", "chapter.xhtml", "application/xhtml+xml", ""), ("image", resourcePath, "image/png", "") },
            "<itemref idref='c'/>", new[] {
                ("chapter.xhtml", "<html xmlns='http://www.w3.org/1999/xhtml'><head><base href='" + baseHref +
                    "'/></head><body><img src='" + imageHref + "' width='64' height='64'/></body></html>"),
                (resourcePath, "placeholder")
            });
        package = OfficeIMO.Shared.Tests.EpubIntegrityFixtures.ReplaceEntry(package, "EPUB/" + resourcePath, PixelPng);
        return EpubDocument.Load(new MemoryStream(package), new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
    }

    [Fact]
    public void EpubFitWithinBoundsHighRequestedScaleBeforeHtmlSurfaceValidation() {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions { IncludeRawHtml = true });

        var imageOptions1 = new EpubImageExportOptions();
        imageOptions1.Mode = HtmlRenderMode.Continuous;
        imageOptions1.Scale = 100D;
        imageOptions1.MaxOutputWidth = 360;
        imageOptions1.MaxOutputHeight = 360;
        imageOptions1.Format = OfficeImageExportFormat.Png;
        OfficeImageExportResult result = Assert.Single(book.ToImages(imageOptions1));

        Assert.True(result.Width <= 360);
        Assert.True(result.Height <= 360);
    }

    [Fact]
    public void ContinuousEpubRejectsPredictableOutputCountBeforeSavingAnyImages() {
        using var package = new MemoryStream(CreateEpub(includeSecondChapter: true));
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions { IncludeRawHtml = true });
        string folder = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        try {
            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                book.SaveAsImages(folder, new EpubImageExportOptions {
                    Mode = HtmlRenderMode.Continuous,
                    MaxOutputs = 1
                }));
            Assert.Empty(Directory.GetFiles(folder));
            Assert.Equal(2, exception.Actual);
            Assert.Equal(1, exception.Limit);
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public async Task RetainedEpubChapterAndResourcesRenderThroughHtml() {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions {
                IncludeRawHtml = true,
                IncludeResourceData = true
            });

        var imageOptions2 = new EpubImageExportOptions();
        imageOptions2.Mode = HtmlRenderMode.Continuous;
        imageOptions2.Format = OfficeImageExportFormat.Png;
        var results = (await book.ToImagesAsync(imageOptions2)).Value;

        OfficeImageExportResult result = Assert.Single(results);
        Assert.Equal("Chapter One", result.Name);
        Assert.Equal("OEBPS/chapter.xhtml", result.Source);
        Assert.DoesNotContain(
            result.Diagnostics,
            diagnostic => diagnostic.Code ==
                          HtmlRenderDiagnosticCodes.ResourceUnavailable);
        Assert.DoesNotContain(
            result.Diagnostics,
            diagnostic => diagnostic.Code ==
                          OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
    }

    [Fact]
    public void RetainedEpubResourcesRenderSynchronously() {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions {
                IncludeRawHtml = true,
                IncludeResourceData = true
            });

        OfficeImageExportResult result = Assert.Single(
            book.ToImages(new EpubImageExportOptions { Format = OfficeImageExportFormat.Png }));

        Assert.DoesNotContain(
            result.Diagnostics,
            diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ExternalImagePending ||
                          diagnostic.Code == HtmlRenderDiagnosticCodes.ExternalStylesheetPending ||
                          diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable ||
                          diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Svg)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public void StyledEpubExportsThroughEverySharedImageFormat(OfficeImageExportFormat format) {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(package, new EpubLoadOptions { IncludeRawHtml = true });

        OfficeImageExportResult result = Assert.Single(book.ToImages(new EpubImageExportOptions { Format = format }));

        Assert.Equal(format, result.Format);
        Assert.True(result.Bytes.Length > 32);
        if (format == OfficeImageExportFormat.Svg) {
            OfficeDrawing drawing = HtmlSvgPaintAssertions.Read(result.Bytes);
            HtmlSvgPaintAssertions.TextPaint(drawing, result.Bytes, "Styled EPUB", OfficeFontStyle.Italic);
            HtmlSvgPaintAssertions.WavyStrokes(drawing, OfficeColor.FromRgb(0x33, 0x66, 0x99), 2);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EpubRetainedResourceByteLimitHasPreciseDiagnostic(
        bool asynchronous) {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions {
                IncludeRawHtml = true,
                IncludeResourceData = true
            });
        var options = new EpubImageExportOptions {
            MaxResourceBytes = PixelPng.Length - 1L
        };

        IReadOnlyList<OfficeImageExportResult> results = asynchronous
            ? (await book.ToImagesAsync(options)).Value
            : book.ToImages(options);

        OfficeImageExportResult result = Assert.Single(results);
        Assert.Contains(
            result.Diagnostics,
            diagnostic => diagnostic.Code ==
                          HtmlRenderDiagnosticCodes.ResourceByteLimitExceeded);
        Assert.DoesNotContain(
            result.Diagnostics,
            diagnostic => diagnostic.Code ==
                          HtmlRenderDiagnosticCodes.ResourceUnavailable);
    }

    [Fact]
    public void EpubPackageResourcePolicyDoesNotAuthorizeHyperlinks() {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions {
                IncludeRawHtml = true,
                IncludeResourceData = true
            });
        var options = new EpubImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile()
        };

        OfficeImageExportResult result = Assert.Single(book.ToImages(options));

        Assert.Contains(
            result.Diagnostics,
            diagnostic => diagnostic.Code == "HyperlinkRejectedByPolicy");
        Assert.DoesNotContain(
            "epub://",
            Encoding.UTF8.GetString(result.Bytes),
            StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task MissingEpubPackageResourceDoesNotReachExternalFallback() {
        using var package = new MemoryStream(
            CreateEpub(includeImage: false));
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions {
                IncludeRawHtml = true,
                IncludeResourceData = true
            });
        int fallbackCalls = 0;
        var options = new EpubImageExportOptions {
            ResourceResolver = (request, cancellationToken) => {
                cancellationToken.ThrowIfCancellationRequested();
                fallbackCalls++;
                return Task.FromResult<HtmlResolvedResource?>(
                    new HtmlResolvedResource(PixelPng, "image/png"));
            }
        };

        OfficeImageExportResult result = Assert.Single(
            (await book.ToImagesAsync(options)).Value);

        Assert.Equal(0, fallbackCalls);
        Assert.Contains(
            result.Diagnostics,
            diagnostic => diagnostic.Code ==
                          HtmlRenderDiagnosticCodes.ResourceUnavailable);
    }

    [Fact]
    public void EpubWithoutRawHtmlUsesDiagnosedTextFallback() {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(package);

        OfficeImageExportResult result = Assert.Single(
            book.ToImages(new EpubImageExportOptions { Format = OfficeImageExportFormat.Svg }));

        Assert.Contains(
            result.Diagnostics,
            diagnostic => diagnostic.Code ==
                          "EPUB_IMAGE_RAW_HTML_UNAVAILABLE" &&
                          diagnostic.LossKind ==
                          OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void EpubTextFallbackParticipatesInNoLossPolicy() {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(package);
        var options = new EpubImageExportOptions {
            LossPolicy = OfficeLossPolicy.Fail
        };

        Assert.ThrowsAny<OfficeConversionException>(() =>
            book.ToImages(options));
    }

    [Fact]
    public void EpubPackageOmissionsParticipateInNoOmissionsPolicy() {
        using var package = new MemoryStream(CreateEpub(includeImage: false));
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions {
                IncludeRawHtml = true,
                IncludeResourceData = true
            });
        var options = new EpubImageExportOptions {
            LossPolicy = OfficeLossPolicy.Fail
        };

        OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
            book.ToImages(options));

        Assert.Contains(
            exception.Report.Diagnostics,
            diagnostic =>
                diagnostic.Code == "EPUB_IMAGE_EPUB_RESOURCE_MISSING" &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void EpubRetainedPackageWarningsDoNotMasqueradeAsOmissions() {
        using var package = new MemoryStream(
            CreateEpub(includePackageVersion: false));
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions {
                IncludeRawHtml = true,
                IncludeResourceData = true
            });
        var options = new EpubImageExportOptions();

        OfficeImageExportResult result = Assert.Single(
            book.ToImages(options));
        Assert.DoesNotContain(result.Diagnostics, diagnostic =>
            diagnostic.LossKind is OfficeConversionLossKind.Omission or OfficeConversionLossKind.Failure);

        Assert.Contains(
            result.Diagnostics,
            diagnostic =>
                diagnostic.Code == "EPUB_IMAGE_EPUB_PACKAGE_VERSION_MISSING" &&
                diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void EpubRawHtmlLimitFallbackParticipatesInNoOmissionsPolicy() {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions {
                IncludeRawHtml = true,
                IncludeResourceData = true,
                MaxTotalRawHtmlBytes = 1
            });
        var options = new EpubImageExportOptions {
            LossPolicy = OfficeLossPolicy.Fail
        };

        OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
            book.ToImages(options));

        Assert.Contains(
            exception.Report.Diagnostics,
            diagnostic =>
                diagnostic.Code == "EPUB_IMAGE_EPUB_CHAPTER_RAW_HTML_TOTAL_LIMIT" &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    private static byte[] CreateEpub(
        bool includeImage = true,
        bool includePackageVersion = true,
        bool includeSecondChapter = false) {
        using var output = new MemoryStream();
        using (var archive = new ZipArchive(
                   output,
                   ZipArchiveMode.Create,
                   leaveOpen: true)) {
            Write(
                archive,
                "mimetype",
                "application/epub+zip",
                CompressionLevel.NoCompression);
            Write(
                archive,
                "META-INF/container.xml",
                "<?xml version=\"1.0\"?><container xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\" version=\"1.0\"><rootfiles><rootfile full-path=\"OEBPS/content.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>");
            Write(
                archive,
                "OEBPS/content.opf",
                "<?xml version=\"1.0\"?><package xmlns=\"http://www.idpf.org/2007/opf\"" +
                (includePackageVersion ? " version=\"3.0\"" : string.Empty) +
                " unique-identifier=\"id\"><metadata xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:identifier id=\"id\">book</dc:identifier><dc:title>Image Book</dc:title></metadata><manifest><item id=\"chapter\" href=\"chapter.xhtml\" media-type=\"application/xhtml+xml\"/>" +
                (includeSecondChapter ? "<item id=\"chapter2\" href=\"chapter2.xhtml\" media-type=\"application/xhtml+xml\"/>" : string.Empty) +
                "<item id=\"styles\" href=\"styles/book.css\" media-type=\"text/css\"/><item id=\"pixel\" href=\"images/pixel.png\" media-type=\"image/png\"/></manifest><spine><itemref idref=\"chapter\"/>" +
                (includeSecondChapter ? "<itemref idref=\"chapter2\"/>" : string.Empty) +
                "</spine></package>");
            Write(
                archive,
                "OEBPS/chapter.xhtml",
                "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>Chapter One</title><link rel=\"stylesheet\" href=\"styles/book.css\" /></head><body><h1>Chapter One</h1><p>Rendered EPUB content</p><p><span style=\"font-family:Aptos;font-size:18px;color:#336699;font-weight:700;font-style:italic;text-decoration-line:underline line-through;text-decoration-style:wavy;vertical-align:super\">Styled EPUB</span></p><a href=\"next.xhtml\">Next chapter</a><img src=\"images/pixel.png\" alt=\"pixel\"/></body></html>");
            if (includeSecondChapter) {
                Write(
                    archive,
                    "OEBPS/chapter2.xhtml",
                    "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>Chapter Two</title></head><body><h1>Chapter Two</h1><p>Second rendered chapter.</p></body></html>");
            }
            Write(
                archive,
                "OEBPS/styles/book.css",
                "body { color: #123456; }");
            if (includeImage) {
                ZipArchiveEntry image = archive.CreateEntry(
                    "OEBPS/images/pixel.png");
                using Stream stream = image.Open();
                stream.Write(PixelPng, 0, PixelPng.Length);
            }
        }
        return output.ToArray();
    }

    private static void Write(
        ZipArchive archive,
        string path,
        string value,
        CompressionLevel compression = CompressionLevel.Optimal) {
        ZipArchiveEntry entry = archive.CreateEntry(path, compression);
        using Stream stream = entry.Open();
        byte[] bytes = Encoding.UTF8.GetBytes(value);
        stream.Write(bytes, 0, bytes.Length);
    }
}
