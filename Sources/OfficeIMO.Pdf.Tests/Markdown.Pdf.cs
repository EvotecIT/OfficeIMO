using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Tests.Pdf;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using static OfficeIMO.Pdf.PdfCreateOptionsFluent;

namespace OfficeIMO.Tests;

public partial class MarkdownPdfTests {
    private static byte[] CreateMinimalRgbPng() => PdfPngTestImages.CreateRgbPng(1, 1);

    private static string CreateMinimalRgbPngDataUri() =>
        "data:image/png;base64," + Convert.ToBase64String(CreateMinimalRgbPng());

    [Fact]
    public void Markdown_SaveAsPdf_ExportsCoreDocumentStructure() {
        var options = new MarkdownPdfExportOptions();
        string markdown = """
# Release Notes

This is **important**, _portable_, and links to [OfficeIMO](https://github.com/EvotecIT/OfficeIMO).

## Details

- [x] Native PDF engine
- Table and code support

| Area | State |
| --- | --- |
| Markdown | PDF |
| Word | PDF |

```csharp
Console.WriteLine("OfficeIMO");
```
""";

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();

        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(pdf);
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.True(pdf.Length > 0);
        Assert.True(info.PageCount >= 1);
        Assert.Empty(options.Warnings);
        Assert.Contains("Release Notes", text);
        Assert.Contains("Native PDF engine", text);
        Assert.Contains("Markdown", text);
        Assert.Contains("Console.WriteLine", text);
        Assert.Contains(info.Bookmarks, outline => outline.Title == "Release Notes");
    }

    [Fact]
    public void Markdown_SaveAsPdf_RendersOrderedListStartingAtZero() {
        const string markdown = "0. ZeroMarker\n1. NextMarker";
        using PdfCore.PdfDocument document = MarkdownDocument.Parse(markdown).ToPdf(new MarkdownPdfExportOptions { PdfOptions = { PageSetup = { Footer = { Show = false } } } });
        byte[] bytes = document.ToBytes();

        Assert.Equal("%PDF", System.Text.Encoding.ASCII.GetString(bytes, 0, 4));
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Equal("0.ZeroMarker1.NextMarker", pdf.GetPage(1).Text);
    }

    [Fact]
    public void Markdown_SaveAsPdf_PanelLists_DoNotDuplicate_ListItem_LeadParagraphs() {
        string markdown = """
> - Alpha
>   - Beta
""";

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(new MarkdownPdfExportOptions())).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.Equal(1, CountOccurrences(text, "Alpha"));
        Assert.Equal(1, CountOccurrences(text, "Beta"));
    }

    [Fact]
    public void Markdown_SaveAsPdf_LongBlockquotePanelSplitsAcrossPages() {
        string markdown = string.Join("\n", Enumerable.Range(1, 24).Select(index => "> QuoteLine" + index.ToString()));
        var options = new MarkdownPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(180), global::OfficeIMO.OfficeLength.Points(130)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfCore.PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            }
        };

        byte[] pdfBytes = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(pdfBytes));
        string text = PdfCore.PdfReadDocument.Open(pdfBytes).ExtractText();

        Assert.True(pdf.NumberOfPages > 1);
        Assert.Contains("QuoteLine1", text, StringComparison.Ordinal);
        Assert.Contains("QuoteLine24", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_DefaultTextFallbacksCoverCommonSymbolsWhenAvailable() {
        const string symbol = "\u26A0";
        PdfCore.PdfEmbeddedFontFallbackSet? fallbackSet = new PdfCore.PdfCreateOptions()
            .TextFallbacks()
            .EmbeddedFontFallbacks;
        if (fallbackSet == null ||
            !fallbackSet.PlanText(symbol).IsFullyCovered) {
            return;
        }

        var options = new MarkdownPdfExportOptions();
        string markdown = "> Status " + symbol + " marker";

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.Contains("Status", text, StringComparison.Ordinal);
        Assert.Contains("marker", text, StringComparison.Ordinal);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-text-glyph");
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "missing-embedded-font-fallback-glyph");
    }

    [Fact]
    public void Markdown_SaveAsPdf_MultilingualTextFallbacksCoverCjkWhenAvailable() {
        const string cjk = "\u300D\u4E00";
        PdfCore.PdfEmbeddedFontFallbackSet? fallbackSet = new PdfCore.PdfCreateOptions()
            .TextFallbacks(
                PdfCore.PdfTextFallbackFeatures.DocumentFont |
                PdfCore.PdfTextFallbackFeatures.MultilingualFonts |
                PdfCore.PdfTextFallbackFeatures.SymbolAndEmojiFonts)
            .EmbeddedFontFallbacks;
        if (fallbackSet == null || !fallbackSet.PlanText(cjk).IsFullyCovered) return;

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownReader
            .Parse("# Multilingual\n\nText " + cjk)
            .ConvertToPdfWithEvidence(new MarkdownPdfExportOptions {
                PdfOptions = { TextFallbacks = PdfCore.PdfTextFallbackFeatures.Default |
                    PdfCore.PdfTextFallbackFeatures.MultilingualFonts }
            });
        byte[] pdf = result.ToBytes();

        Assert.Equal("%PDF", System.Text.Encoding.ASCII.GetString(pdf, 0, 4));
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-text-glyph");
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "missing-embedded-font-fallback-glyph");
    }

    [Fact]
    public void MarkdownDoc_SaveAsPdf_Renders_SoftBreak_As_Space() {
        var markdown = MarkdownDocument.Create();
        markdown.Add(new ParagraphBlock(new InlineSequence()
            .Text("Alpha")
            .SoftBreak()
            .Text("Beta")));

        byte[] pdf = (markdown.ToPdf(new MarkdownPdfExportOptions())).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.Contains("Alpha Beta", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Alpha\nBeta", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_PreservesExplicitTableColumnAlignment() {
        string markdown = """
# Invoice

| Item | Center Qty | Right Qty |
| :--- | :---: | ---: |
| Service | 77 | 88 |
""";

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(new MarkdownPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(260)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            }
        })).ToBytes();

        PdfTextBounds centerHeader = FindPdfTextBounds(pdf, "Center", "Qty");
        PdfTextBounds rightHeader = FindPdfTextBounds(pdf, "Right", "Qty");
        PdfTextBounds centerQuantity = FindPdfTextBounds(pdf, "77");
        PdfTextBounds rightQuantity = FindPdfTextBounds(pdf, "88");

        Assert.InRange(Math.Abs(centerQuantity.Center - centerHeader.Center), 0D, 2D);
        Assert.InRange(Math.Abs(rightQuantity.Right - rightHeader.Right), 0D, 2D);
    }

    [Theory]
    [InlineData("48pt")]
    [InlineData("64px")]
    [InlineData("1.6933333333333333cm")]
    public void Markdown_SaveAsPdf_UsesTableColumnWidthHints(string width) {
        var defaultTable = new TableBlock();
        defaultTable.HeaderList.Add("Code");
        defaultTable.HeaderList.Add("Description");
        defaultTable.RowList.Add(new[] { "A-100", "Consulting" });

        var narrowFirstColumnTable = new TableBlock();
        narrowFirstColumnTable.HeaderList.Add("Code");
        narrowFirstColumnTable.HeaderList.Add("Description");
        narrowFirstColumnTable.RowList.Add(new[] { "A-100", "Consulting" });
        narrowFirstColumnTable.ColumnWidthList.Add(OfficeLength.Parse(width));
        narrowFirstColumnTable.ColumnWidthList.Add(null);

        var options = new MarkdownPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(260)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            }
        };

        using var defaultDocument = MarkdownDocument.Create();
        defaultDocument.Add(defaultTable);
        using var narrowDocument = MarkdownDocument.Create();
        narrowDocument.Add(narrowFirstColumnTable);
        byte[] defaultPdf = (defaultDocument.ToPdf(options)).ToBytes();
        byte[] narrowPdf = (narrowDocument.ToPdf(options)).ToBytes();

        PdfTextBounds defaultDescription = FindPdfTextBounds(defaultPdf, "Description");
        PdfTextBounds narrowDescription = FindPdfTextBounds(narrowPdf, "Description");

        Assert.True(narrowDescription.Left < defaultDescription.Left - 70D, $"Expected the second column to move left when the first column width is fixed. Default left: {defaultDescription.Left}; narrow left: {narrowDescription.Left}.");
    }

    [Fact]
    public void Markdown_SaveAsPdf_RecordsWarningsForRemoteImages() {
        var options = new MarkdownPdfExportOptions();
        string markdown = """
# Remote Asset

![OfficeIMO logo](https://example.com/logo.png)
""";

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.True(pdf.Length > 0);
        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "RemoteImageDisabled");
        Assert.Equal("OfficeIMO.Markdown.Pdf", warning.Converter);
        Assert.Contains("OfficeIMO logo", text);
    }

    [Fact]
    public void Markdown_ToPdfDocumentResult_ReturnsPdfDocumentAndReportSnapshot() {
        var options = new MarkdownPdfExportOptions();
        string markdown = """
# Remote Asset

![OfficeIMO logo](https://example.com/logo.png)
""";

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ConvertToPdfWithEvidence(options);
        PdfCore.PdfDocument processed = result.Value.Edited(copy => copy.UpdateProperties(new global::OfficeIMO.Pdf.PdfDocumentProperties { Title = "Processed Markdown PDF" }, new global::OfficeIMO.Pdf.PdfMetadataUpdateOptions { AppendRevision = true }));

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "RemoteImageDisabled");
        Assert.True(result.HasWarnings);
        Assert.Equal("OfficeIMO.Markdown.Pdf", warning.Converter);
        Assert.Equal("Processed Markdown PDF", processed.Inspect().Properties.Title);
        Assert.Contains("OfficeIMO logo", result.Value.Reader.Text(), StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_BlocksLocalImagesByDefault() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Markdown.Pdf.LocalImages", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string imagePath = Path.Combine(directory, "pixel.png");
            File.WriteAllBytes(imagePath, CreateMinimalRgbPng());

            var options = new MarkdownPdfExportOptions {
                BaseDirectory = directory
            };
            string markdown = "![Local pixel](pixel.png){width=24 height=24}";

            PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ConvertToPdfWithEvidence(options);
            byte[] pdf = result.ToBytes();
            string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
            IReadOnlyList<PdfCore.PdfExtractedImage> images = PdfCore.PdfImageExtractor.ExtractImages(pdf);

            PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings);
            Assert.Equal("LocalImageDisabled", warning.Code);
            Assert.Contains("[Image unavailable:", text, StringComparison.Ordinal);
            Assert.Empty(images);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public void Markdown_SaveAsPdf_EmbedsRemoteImagesThroughExplicitResolver() {
        Uri? requestedUri = null;
        var options = new MarkdownPdfExportOptions {
            RemoteImageResolver = uri => {
                requestedUri = uri;
                return CreateMinimalRgbPng();
            },
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
        };
        string markdown = """
# Remote Asset

![OfficeIMO logo](https://example.com/logo.png){width=24 height=24}
""";

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        IReadOnlyList<PdfCore.PdfExtractedImage> images = PdfCore.PdfImageExtractor.ExtractImages(pdf);

        Assert.Equal(new Uri("https://example.com/logo.png"), requestedUri);
        Assert.Empty(options.Warnings);
        Assert.DoesNotContain("[Image:", text, StringComparison.Ordinal);
        Assert.Single(images);
        Assert.Equal(1, images[0].Width);
        Assert.Equal(1, images[0].Height);
    }

    [Fact]
    public void Markdown_SaveAsPdf_WarnsWhenResolvedRemoteImageExceedsLimit() {
        var options = new MarkdownPdfExportOptions {
            MaxRemoteImageBytes = 3,
            RemoteImageResolver = _ => new byte[] { 1, 2, 3, 4 },
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
        };
        string markdown = """
# Remote Asset

![OfficeIMO logo](https://example.com/logo.png)
""";

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "ImageTooLarge");
        Assert.Equal("ImageTooLarge", warning.Code);
        Assert.Contains("OfficeIMO logo", text);
        Assert.Contains("[Image unavailable:", text, StringComparison.Ordinal);
    }

    [Fact]
    public void MarkdownPdfConverter_SaveFileAsPdf_ResolvesRelativeLocalImages() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Markdown.Pdf", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string markdownPath = Path.Combine(directory, "README.md");
            string pdfPath = Path.Combine(directory, "README.pdf");
            string imagePath = Path.Combine(directory, "pixel.png");

            File.WriteAllBytes(imagePath, CreateMinimalRgbPng());
            File.WriteAllText(markdownPath, """
# Asset Report

![Local pixel](pixel.png){width=32 height=32}
_Figure 1. Embedded from a relative Markdown path._
""");

            var options = new MarkdownPdfExportOptions {
                BaseDirectory = directory,
                PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
            };
            PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Load(markdownPath).ConvertToPdfWithEvidence(options);
            result.Save(pdfPath);

            byte[] pdf = File.ReadAllBytes(pdfPath);
            string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
            IReadOnlyList<PdfCore.PdfExtractedImage> images = PdfCore.PdfImageExtractor.ExtractImages(pdf);

            Assert.True(pdf.Length > 0);
            Assert.Empty(options.Warnings);
            Assert.Equal(directory, options.BaseDirectory);
            Assert.Contains("Asset Report", text);
            Assert.Contains("Figure 1", text);
            Assert.Single(images);
            Assert.Equal(1, images[0].Width);
            Assert.Equal(1, images[0].Height);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public void MarkdownPdfConverter_SaveFileAsPdf_BlocksLocalImagesOutsideBaseDirectory() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Markdown.Pdf.BaseDirectory", Guid.NewGuid().ToString("N"));
        string markdownDirectory = Path.Combine(directory, "docs");
        Directory.CreateDirectory(markdownDirectory);
        try {
            string markdownPath = Path.Combine(markdownDirectory, "README.md");
            string pdfPath = Path.Combine(markdownDirectory, "README.pdf");
            string outsideImagePath = Path.Combine(directory, "secret.png");

            File.WriteAllBytes(outsideImagePath, CreateMinimalRgbPng());
            File.WriteAllText(markdownPath, """
# Escaped Asset

![Secret pixel](../secret.png){width=32 height=32}
""");

            var options = new MarkdownPdfExportOptions {
                BaseDirectory = markdownDirectory,
                PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
            };
            PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Load(markdownPath).ConvertToPdfWithEvidence(options);
            result.Save(pdfPath);

            byte[] pdf = File.ReadAllBytes(pdfPath);
            string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
            IReadOnlyList<PdfCore.PdfExtractedImage> images = PdfCore.PdfImageExtractor.ExtractImages(pdf);

            PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings);
            Assert.Equal("LocalImageOutsideBaseDirectory", warning.Code);
            Assert.Equal(markdownDirectory, options.BaseDirectory);
            Assert.Contains("[Image unavailable:", text, StringComparison.Ordinal);
            Assert.Empty(images);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void MarkdownPdfConverter_BlocksLocalImageSymlinkThatEscapesBaseDirectory() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Markdown.Pdf.Symlink", Guid.NewGuid().ToString("N"));
        string markdownDirectory = Path.Combine(directory, "docs");
        string outsideDirectory = Path.Combine(directory, "outside");
        string linkPath = Path.Combine(markdownDirectory, "linked.png");
        Directory.CreateDirectory(markdownDirectory);
        Directory.CreateDirectory(outsideDirectory);
        try {
            string outsideImagePath = Path.Combine(outsideDirectory, "secret.png");
            File.WriteAllBytes(outsideImagePath, CreateMinimalRgbPng());
            File.CreateSymbolicLink(linkPath, outsideImagePath);

            var options = new MarkdownPdfExportOptions {
                BaseDirectory = markdownDirectory,
                PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
            };
            PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownReader
                .Parse("![Secret pixel](linked.png){width=32 height=32}")
                .ConvertToPdfWithEvidence(options);

            PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings);
            Assert.Equal("LocalImageOutsideBaseDirectory", warning.Code);
            Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(result.ToBytes()));
        } finally {
            if (File.Exists(linkPath)) File.Delete(linkPath);
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }
#endif

    [Fact]
    public void Markdown_SaveAsPdf_ScalesOversizedLocalImagesIntoContentFrame() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Markdown.Pdf.ScaleDown", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string imagePath = Path.Combine(directory, "pixel.png");
            File.WriteAllBytes(imagePath, CreateMinimalRgbPng());

            var options = new MarkdownPdfExportOptions {
                BaseDirectory = directory,
                PdfOptions = new PdfCore.PdfCreateOptions {
                    CompressContentStreams = false,
                    PageSetup = {
                        Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                    }, ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
            };
            string markdown = "![Wide local image](pixel.png){width=360 height=180}";

            byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
            string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

            Assert.Empty(options.Warnings);
            Assert.Contains("q\n180 0 0 90 20 70 cm\n/Im1 Do\nQ", rawPdf);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public void Markdown_SaveAsPdfReportsSavedPagesAndPreservesFailedDestinations() {
        using var document = OfficeIMO.Markdown.MarkdownDocument.Parse("# Result Adapter\n\nPDF output should report pages and diagnostics.");
        using var stream = new MemoryStream();
        OfficeConversionReport streamResult = document.SaveAsPdf(stream);
        Assert.Null(streamResult.OutputPath);
        Assert.True(streamResult.ItemsWritten > 0);
        Assert.Empty(streamResult.Diagnostics);
        Assert.Contains("Result Adapter", PdfCore.PdfDocument.Load(new MemoryStream(stream.ToArray())).ExtractText());

        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Markdown.Pdf", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string pdfPath = Path.Combine(directory, "result.pdf");
        try {
            OfficeConversionReport pathResult = document.SaveAsPdf(pdfPath);
            Assert.Equal(Path.GetFullPath(pdfPath), pathResult.OutputPath);
            Assert.True(pathResult.ItemsWritten > 0);
            Assert.True(new FileInfo(pdfPath).Length > 0);
            Assert.Throws<ArgumentException>(() => document.SaveAsPdf(directory));
            Assert.True(Directory.Exists(directory));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
        Assert.Throws<ArgumentNullException>(() => OfficeIMO.Markdown.MarkdownDocument.Parse((string)null!));
    }

    [Fact]
    public void Markdown_SaveAsPdf_EmbedsDataUriImages() {
        var options = new MarkdownPdfExportOptions();
        string markdown =
            "# Inline Asset\n\n" +
            "![Inline pixel](" + CreateMinimalRgbPngDataUri() + "){width=24 height=24}\n";

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        IReadOnlyList<PdfCore.PdfExtractedImage> images = PdfCore.PdfImageExtractor.ExtractImages(pdf);

        Assert.True(pdf.Length > 0);
        Assert.Empty(options.Warnings);
        Assert.Contains("Inline Asset", text);
        Assert.DoesNotContain("[Image:", text, StringComparison.Ordinal);
        Assert.Single(images);
        Assert.Equal(1, images[0].Width);
        Assert.Equal(1, images[0].Height);
    }

    [Fact]
    public void Markdown_SaveAsPdf_RendersTaskListsAsCheckboxes() {
        var options = new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.GitHubLike(),
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };
        string markdown = """
# Checklist

- [x] Ship first-party Markdown PDF
- [ ] Add multi-block panel primitive
""";

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(pdf);
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.True(pdf.Length > 0);
        Assert.Empty(options.Warnings);
        Assert.Contains("Ship first-party Markdown PDF", text);
        Assert.Contains("Add multi-block panel primitive", text);
        Assert.DoesNotContain("[x]", text, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("[ ]", text, StringComparison.Ordinal);
        Assert.False(info.HasForms);
        Assert.DoesNotContain("/FT /Btn", rawPdf, StringComparison.Ordinal);
        Assert.Contains(" S\n", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_AppliesChecklistThemeColors() {
        MarkdownPdfStyle theme = MarkdownPdfStyle.Plain();
        theme.ChecklistCheckedIconColor = global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0);
        theme.ChecklistUncheckedIconColor = global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255);
        theme.ChecklistCheckedTextColor = global::OfficeIMO.OfficeColor.FromRgb(0, 128, 0);
        theme.ChecklistUncheckedTextColor = global::OfficeIMO.OfficeColor.FromRgb(255, 0, 255);
        theme.ChecklistCheckedFillColor = global::OfficeIMO.OfficeColor.FromRgb(255, 255, 204);
        theme.ChecklistUncheckedFillColor = global::OfficeIMO.OfficeColor.FromRgb(204, 238, 255);
        var options = new MarkdownPdfExportOptions {
            Style = theme,
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };
        string markdown = """
# Checklist Theme

- [x] Completed item
- [ ] Open item
""";

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Empty(options.Warnings);
        Assert.Contains("1 0 0 RG", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0 0 1 RG", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0 0.502 0 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("1 0 1 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("1 1 0.8 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0.8 0.933 1 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void MarkdownPdfStyle_Maps_SharedMarkdownTheme() {
        MarkdownVisualTheme sharedTheme = MarkdownVisualTheme.Report()
            .WithColors(
                accent: "#ff0000",
                heading: "#00ff00",
                text: "#0000ff",
                border: "#112233",
                tableHeaderBackground: "#ffff00",
                tableHeaderText: "#000000")
            .WithTable(table => {
                table.BorderWidth = OfficeLength.Points(1.25);
                table.CellPaddingX = OfficeLength.Inches(11D / 72D);
                table.CellPaddingY = OfficeLength.Pixels(28D / 3D);
            });

        MarkdownPdfStyle pdfTheme = MarkdownPdfStyle.FromMarkdownTheme(sharedTheme);

        Assert.Equal("Report", pdfTheme.Name);
        Assert.Equal(0, pdfTheme.DocumentHeaderTitleColor!.Value.ToNormalizedRgb().R, 3);
        Assert.Equal(1, pdfTheme.DocumentHeaderTitleColor!.Value.ToNormalizedRgb().G, 3);
        Assert.Equal(0, pdfTheme.DocumentHeaderTitleColor!.Value.ToNormalizedRgb().B, 3);
        Assert.Equal(1, pdfTheme.LinkColor!.Value.ToNormalizedRgb().R, 3);
        Assert.Equal(0, pdfTheme.LinkColor!.Value.ToNormalizedRgb().G, 3);
        Assert.Equal(0, pdfTheme.LinkColor!.Value.ToNormalizedRgb().B, 3);
        Assert.Equal(1.25, pdfTheme.TableStyle!.BorderWidth.ToPoints());
        Assert.Equal(11, pdfTheme.TableStyle.EffectiveCellPaddingLeft);
        Assert.Equal(7, pdfTheme.TableStyle.EffectiveCellPaddingTop);
        Assert.Equal(1, pdfTheme.TableStyle.HeaderFill!.Value.ToNormalizedRgb().R, 3);
        Assert.Equal(1, pdfTheme.TableStyle.HeaderFill!.Value.ToNormalizedRgb().G, 3);
        Assert.Equal(0, pdfTheme.TableStyle.HeaderFill!.Value.ToNormalizedRgb().B, 3);
    }

    [Fact]
    public void Markdown_SaveAsPdf_Renders_With_SharedMarkdownTheme() {
        MarkdownVisualTheme theme = MarkdownVisualTheme.Report()
            .WithColorScheme(MarkdownColorSchemeKind.Emerald)
            .WithTable(table => {
                table.BorderWidth = OfficeLength.Pixels(5D / 3D);
                table.CellPaddingX = OfficeLength.Inches(11D / 72D);
                table.CellPaddingY = OfficeLength.Points(7);
            });
        string markdown = """
# Shared Theme

Markdown PDF should accept the same visual theme object as HTML and Word.

| Surface | Status |
| --- | --- |
| PDF | themed |
""";

        var options = new MarkdownPdfExportOptions {
            Theme = theme,
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.True(pdf.Length > 0);
        Assert.Empty(options.Warnings);
        Assert.Contains("Shared Theme", text);
        Assert.Contains("themed", text);
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);
        Assert.Contains("1.25 w", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_AppliesVisualThemeLinkStyleAcrossInlineSurfaces() {
        MarkdownPdfStyle theme = MarkdownPdfStyle.TechnicalDocument();
        theme.LinkColor = global::OfficeIMO.OfficeColor.FromRgb(128, 0, 128);
        theme.UnderlineLinks = false;
        var options = new MarkdownPdfExportOptions {
            Style = theme,
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };
        string markdown = """
# Link Theme

Paragraph [paragraph link](https://example.com/paragraph).

- [x] [task link](https://example.com/task)

| Surface | Link |
| --- | --- |
| Table | [table link](https://example.com/table) |
""";

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);
        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(pdf);

        Assert.Empty(options.Warnings);
        Assert.Contains("paragraph link", text);
        Assert.Contains("task link", text);
        Assert.Contains("table link", text);
        Assert.Equal("paragraph link", Assert.Single(logical.GetLinksByUri("https://example.com/paragraph")).Contents);
        Assert.Equal("task link", Assert.Single(logical.GetLinksByUri("https://example.com/task")).Contents);
        Assert.Equal("table link", Assert.Single(logical.GetLinksByUri("https://example.com/table")).Contents);
        Assert.True(CountOccurrences(rawPdf, "0.502 0 0.502 rg") >= 3, "Expected the custom theme link fill color on paragraph, checklist, and table links.");
        Assert.DoesNotContain("0.502 0 0.502 RG", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_UsesFrontMatterAndHeadingMetadata() {
        string markdown = """
---
title: PDF Roadmap
author: OfficeIMO
tags: [pdf, markdown, native]
description: Dependency-free export
---
# Visible Heading

Content.
""";

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf()).ToBytes();
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(pdf);

        Assert.Equal("PDF Roadmap", info.Properties.Title);
        Assert.Equal("OfficeIMO", info.Properties.Author);
        Assert.Equal("Dependency-free export", info.Properties.Subject);
        Assert.Equal("pdf, markdown, native", info.Properties.Keywords);
    }

    [Fact]
    public void Markdown_SaveAsPdf_RendersFrontMatterAsDocumentHeader() {
        string markdown = """
---
title: PDF Roadmap
subtitle: Native Markdown export
author: OfficeIMO
date: 2026-06-01
tags: [pdf, markdown]
---
# PDF Roadmap

Content.
""";

        var options = new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.TechnicalDocument(),
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };
        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Empty(options.Warnings);
        Assert.Contains("PDF Roadmap", text);
        Assert.Contains("Native Markdown export", text);
        Assert.Contains("OfficeIMO", text);
        Assert.Contains("2026-06-01", text);
        Assert.Contains("Tags: pdf, markdown", text);
        Assert.Equal(1, CountOccurrences(text, "PDF Roadmap"));
        Assert.DoesNotContain("Key", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Value", text, StringComparison.Ordinal);
        Assert.Contains("0.059 0.09 0.165 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_CanRenderFrontMatterAsTable() {
        string markdown = """
---
title: PDF Roadmap
author:
  name: OfficeIMO
tags: [pdf, yaml]
---
# Visible Heading
""";

        var options = new MarkdownPdfExportOptions {
            FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.Table
        };
        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.Empty(options.Warnings);
        Assert.Contains("Key", text);
        Assert.Contains("Value", text);
        Assert.Contains("title", text);
        Assert.Contains("PDF Roadmap", text);
        Assert.Contains("author.name", text);
        Assert.Contains("pdf, yaml", text);
        Assert.Contains("Visible Heading", text);
    }

    [Fact]
    public void Markdown_SaveAsPdf_RendersSemanticMarkdownBlocks() {
        var toc = new TocBlock {
            Ordered = true
        };
        toc.AddEntry(new TocBlock.Entry {
            Level = 1,
            Text = "PDF Playbook",
            Anchor = "pdf-playbook"
        });

        MarkdownDocument document = MarkdownDocument.Create();
        document.Add(toc);
        document.AddHeading("PDF Playbook", 1);
        document.AddCallout("warning", "Deployment note", "Keep backup enabled.");
        document.AddDetails("More detail", body => body.AddParagraph("Hidden content."), open: true);
        document.AddDefinitionList(list => list.Item("Term", "Definition value"));
        document.Add(new SemanticFencedBlock("diagram", "mermaid", "graph TD\nA-->B", "Flow caption"));
        document.Add(new FootnoteDefinitionBlock("audit", "Footnote audit trail."));

        var options = new MarkdownPdfExportOptions();
        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.True(pdf.Length > 0);
        Assert.Contains(result.Warnings, warning => warning.Code == "unsupported-semantic-fence" && warning.Source == "diagram");
        Assert.Contains("PDF Playbook", text);
        Assert.Contains("Deployment note", text);
        Assert.Contains("Keep backup enabled", text);
        Assert.Contains("More detail", text);
        Assert.Contains("Hidden content", text);
        Assert.Contains("Term", text);
        Assert.Contains("Definition value", text);
        Assert.Contains("diagram", text);
        Assert.Contains("mermaid", text);
        Assert.Contains("graph", text);
        Assert.Contains("Flow caption", text);
        Assert.Contains("audit", text);
        Assert.Contains("Footnote audit trail", text);
    }

    [Fact]
    public void Markdown_SaveAsPdf_RendersFluentTocAsLinkedThemedPanel() {
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddTableOfContents(new MarkdownTocOptions { Title = "Contents", Layout = MarkdownTocLayout.Panel, MaxLevel = 2, PlaceAtTop = true });
        document.AddHeading("PDF Playbook", 1);
        document.AddParagraph("Introductory copy.");
        document.AddHeading("Install", 2);
        document.AddParagraph("Installation notes.");
        document.AddHeading("Validate", 2);
        document.AddParagraph("Validation notes.");

        var options = new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.TechnicalDocument(),
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };

        byte[] pdf = (document.ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(pdf);

        Assert.Empty(options.Warnings);
        Assert.Contains("Contents", text);
        Assert.Contains("PDF Playbook", text);
        Assert.Contains("Install", text);
        Assert.Contains("Validate", text);
        Assert.Contains(logical.GetLinksByDestinationName("pdf-playbook"), link => link.Contents == "Table of contents: PDF Playbook");
        Assert.Contains(logical.GetLinksByDestinationName("install"), link => link.Contents == "Table of contents: Install");
        Assert.Contains(logical.GetLinksByDestinationName("validate"), link => link.Contents == "Table of contents: Validate");
    }

    [Fact]
    public void Markdown_SaveAsPdf_RespectsParsedTocRequireTopLevelFalse() {
        string markdown = """
# PDF Playbook

[TOC min=2 max=2 layout=panel title="Contents" requiretoplevel=false]

## Install

Installation notes.

## Validate

Validation notes.
""";

        var options = new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.TechnicalDocument(),
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(pdf);

        Assert.Empty(options.Warnings);
        Assert.Empty(logical.GetLinksByDestinationName("pdf-playbook"));
        Assert.Contains(logical.GetLinksByDestinationName("install"), link => link.Contents == "Table of contents: Install");
        Assert.Contains(logical.GetLinksByDestinationName("validate"), link => link.Contents == "Table of contents: Validate");
    }

    [Fact]
    public void Markdown_SaveAsPdf_AppliesBuiltInVisualTheme() {
        string markdown = """
# Styled Document

> [!TIP] Better PDFs
> Theme-aware callout.

| Area | State |
| --- | --- |
| Visuals | Technical |
""";

        var options = new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.TechnicalDocument(),
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Empty(options.Warnings);
        Assert.Contains("Better PDFs", text);
        Assert.Contains("Visuals", text);
        Assert.Contains("0.059 0.09 0.165 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void MarkdownPdfStyles_UseDocumentRhythmForTables() {
        MarkdownPdfStyle theme = MarkdownPdfStyle.TechnicalDocument();

        PdfCore.PdfTableStyle tableStyle = theme.TableStyle!;
        PdfCore.PdfTableStyle frontMatterStyle = theme.FrontMatterTableStyle!;

        Assert.True(tableStyle.AutoFitColumns);
        Assert.True(tableStyle.SpacingAfter.ToPoints() >= 8);
        Assert.True(tableStyle.LineHeight >= 1.18);
        Assert.True(frontMatterStyle.AutoFitColumns);
        Assert.True(frontMatterStyle.SpacingAfter.ToPoints() >= 8);
        Assert.Equal(global::OfficeIMO.OfficeTextVerticalAlignment.Top, theme.ChecklistTableStyle!.VerticalAlignments![0]);
        Assert.Equal(global::OfficeIMO.OfficeTextVerticalAlignment.Top, theme.ChecklistTableStyle.VerticalAlignments![1]);
    }

    [Fact]
    public void MarkdownPdfStyles_CloneLinkStyleOptions() {
        MarkdownPdfStyle theme = MarkdownPdfStyle.Report();
        theme.LinkColor = global::OfficeIMO.OfficeColor.FromRgb(12, 34, 56);
        theme.UnderlineLinks = false;

        MarkdownPdfStyle clone = theme.Clone();
        theme.LinkColor = global::OfficeIMO.OfficeColor.FromRgb(90, 90, 90);
        theme.UnderlineLinks = true;

        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(12, 34, 56), clone.LinkColor);
        Assert.False(clone.UnderlineLinks);
    }

    [Fact]
    public void Markdown_SaveAsPdf_KeepsFrontMatterTableAwayFromBodyText() {
        string markdown = """
---
date: 2026-06-01
---
The body paragraph must not touch the front matter table.
""";

        var options = new MarkdownPdfExportOptions {
            FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.Table,
            Style = MarkdownPdfStyle.TechnicalDocument()
        };

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        IReadOnlyList<PdfLineProbe> lines = ExtractPdfLines(pdf);

        Assert.Empty(options.Warnings);
        Assert.True(BaselineGap(lines, "2026-06-01", "The body paragraph") > 18);
    }

    [Fact]
    public void Markdown_SaveAsPdf_KeepsReadableVerticalRhythm() {
        string markdown = """
---
title: Rhythm Gate
description: Spacing should feel like a document, not extracted text.
author: OfficeIMO
---
# Rhythm Gate

This paragraph checks the gap after the document header.

> [!TIP] Rhythm check
> Panels need enough breathing room around their content.

## Checklist

- [x] Completed task keeps a readable row height.
- [ ] Open task keeps a readable row height.

| Surface | Signal |
| --- | --- |
| Table | It follows the checklist without collision. |

```csharp
Console.WriteLine("Rhythm");
```
""";

        var options = new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.TechnicalDocument()
        };

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        IReadOnlyList<PdfLineProbe> lines = ExtractPdfLines(pdf);

        Assert.Empty(options.Warnings);
        Assert.True(BaselineGap(lines, "Rhythm Gate", "This paragraph checks") > 36);
        Assert.InRange(BaselineGap(lines, "Rhythm check", "Panels need enough"), 12, 36);
        Assert.True(BaselineGap(lines, "Panels need enough", "Checklist") > 22);
        Assert.InRange(BaselineGap(lines, "Completed task keeps", "Open task keeps"), 12, 28);
        Assert.True(BaselineGap(lines, "Open task keeps", "Surface") > 14);
        Assert.True(BaselineGap(lines, "Table", "csharp") > 22);
    }

    [Fact]
    public void Markdown_SaveAsPdf_AppliesCodeTypographyFromVisualTheme() {
        string markdown = """
# Code Theme

```csharp
Console.WriteLine("OfficeIMO");
```
""";

        MarkdownPdfStyle theme = MarkdownPdfStyle.Plain();
        theme.CodeBlockLabelFontSize = global::OfficeIMO.OfficeLength.Inches(7D / 72D);
        theme.CodeBlockFontSize = global::OfficeIMO.OfficeLength.Inches(11D / 72D);
        theme.CodeBlockLabelColor = global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0);
        theme.CodeBlockTextColor = global::OfficeIMO.OfficeColor.FromRgb(0, 128, 0);

        var options = new MarkdownPdfExportOptions {
            Style = theme,
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Empty(options.Warnings);
        Assert.Contains("csharp", text);
        Assert.Contains("Console.WriteLine", text);
        Assert.Contains("1 0 0 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0 0.502 0 rg", rawPdf, StringComparison.Ordinal);

        using var savedPdf = PdfPigDocument.Open(pdf);
        var words = savedPdf.GetPage(1).GetWords().ToList();
        var language = Assert.Single(words.Where(word => word.Text == "csharp"));
        Assert.All(language.Letters, letter => Assert.Equal(7D, letter.FontSize, 3));
        var code = Assert.Single(words.Where(word => word.Text.Contains("Console.WriteLine")));
        Assert.All(code.Letters, letter => Assert.Equal(11D, letter.FontSize, 3));
    }

    [Fact]
    public void Markdown_SaveAsPdf_PreservesNestedCalloutBlocks() {
        string markdown = """
# Nested Callout

> [!WARNING] Deployment window
> The change plan includes structured evidence.
>
> | Area | State |
> | --- | --- |
> | Backup | Ready |
> | Rollback | Tested |
>
> - [x] Snapshot copied
> - [ ] Approval recorded
>
> ```powershell
> Invoke-Deployment -WhatIf
> ```
""";

        var options = new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.TechnicalDocument(),
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Empty(options.Warnings);
        Assert.Contains("Deployment window", text);
        Assert.Contains("Backup", text);
        Assert.Contains("Ready", text);
        Assert.Contains("Rollback", text);
        Assert.Contains("Tested", text);
        Assert.Contains("Snapshot copied", text);
        Assert.Contains("Approval recorded", text);
        Assert.DoesNotContain("[x]", text, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("[ ]", text, StringComparison.Ordinal);
        Assert.Contains("powershell", text);
        Assert.Contains("Invoke-Deployment", text);
        Assert.Contains("0.059 0.09 0.165 rg", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("| Backup | Ready |", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_PreservesNestedQuoteBlocks() {
        string markdown = """
# Nested Block Content

> Context with nested structure.
>
> - First decision
> - Second decision
>
> | Decision | Owner |
> | --- | --- |
> | Ship | OfficeIMO |
""";

        var options = new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.Report()
        };

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.Empty(options.Warnings);
        Assert.DoesNotContain("Quote", text, StringComparison.Ordinal);
        Assert.Contains("First decision", text);
        Assert.Contains("Second decision", text);
        Assert.Contains("Ship", text);
        Assert.Contains("Owner", text);
        Assert.Contains("Ship", text);
        Assert.Contains("OfficeIMO", text);
        Assert.DoesNotContain("| Decision | Owner |", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_UsesFrontMatterVisualTheme() {
        string markdown = """
---
pdfTheme: report
---
# Report Theme

| Metric | Value |
| --- | --- |
| Quality | High |
""";

        var options = new MarkdownPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };
        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Empty(options.Warnings);
        Assert.Contains("0.859 0.918 0.996 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_AppliesReportPageDecorations() {
        string markdown = """
---
title: Quarterly Readiness
pdfTheme: report
---

# Quarterly Readiness

The report profile should feel intentionally designed without the Markdown source carrying visual markup.
""";

        var options = new MarkdownPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };
        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.Empty(options.Warnings);
        Assert.Contains("Quarterly Readiness", text);
        Assert.Contains("/ExtGState", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/Shading << /SH", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/ca 0.58", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/CA 0.45", rawPdf, StringComparison.Ordinal);
        Assert.Contains("34 34 544 724 re", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_AppliesTechnicalDocumentPageDecorations() {
        string markdown = """
# Technical Readiness

The technical profile should remain quiet while still giving the page a deliberate document frame.
""";

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.TechnicalDocument(),
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        })).ToBytes();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Contains("/ExtGState", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/Shading << /SH", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/ca 0.82", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/CA 0.55", rawPdf, StringComparison.Ordinal);
        Assert.Contains("36 36 540 720 re", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_AllowsCustomPageDecorationTheme() {
        string markdown = """
# Custom Theme

Markdown should stay semantic while the visual theme controls the page treatment.
""";

        MarkdownPdfStyle theme = MarkdownPdfStyle.WordLike();
        var decoration = new MarkdownPdfPageDecoration {
            BackgroundColor = global::OfficeIMO.OfficeColor.White,
            PageBorder = new PdfCore.PdfPageBorder {
                Color = global::OfficeIMO.OfficeColor.FromRgb(15, 118, 110),
                Width = global::OfficeIMO.OfficeLength.Points(0.8),
                Inset = global::OfficeIMO.OfficeLength.Points(28),
                Opacity = 0.5
            }
        }.AddBackgroundShape(PdfCore.PdfPageBackgroundShape.Rectangle(
            global::OfficeIMO.OfficeLength.Points(42),
            global::OfficeIMO.OfficeLength.Points(700),
            global::OfficeIMO.OfficeLength.Points(128),
            global::OfficeIMO.OfficeLength.Points(32),
            fill: global::OfficeIMO.OfficeColor.FromRgb(204, 251, 241),
            fillOpacity: 0.44));

        theme.PageDecoration = decoration;
        decoration.PageBorder = new PdfCore.PdfPageBorder { Inset = global::OfficeIMO.OfficeLength.Points(80) };

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(new MarkdownPdfExportOptions {
            Style = theme,
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        })).ToBytes();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Contains("42 700 128 32 re", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/ca 0.44", rawPdf, StringComparison.Ordinal);
        Assert.Contains("28 28 556 736 re", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("80 80 452 632 re", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_CanDisableReportPageDecorations() {
        string markdown = """
# Plain Report

The report colors can remain while page decoration is disabled.

| Area | State |
| --- | --- |
| Visuals | Quiet |
""";

        MarkdownPdfStyle theme = MarkdownPdfStyle.Report();
        theme.PageDecoration = null;

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(new MarkdownPdfExportOptions {
            Style = theme,
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        })).ToBytes();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Contains("0.118 0.251 0.686 rg", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("/Shading << /SH", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("34 34 544 724 re", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_PageDecorationRespectsExplicitPdfOptions() {
        string markdown = """
# Overridden Report

Explicit low-level PDF options should win over theme page decoration.
""";

        var options = new MarkdownPdfExportOptions {
            Style = MarkdownPdfStyle.Report(),
            PdfOptions = new PdfCore.PdfCreateOptions {
                CompressContentStreams = false,
                BackgroundColor = global::OfficeIMO.OfficeColor.White,
                PageBorder = new PdfCore.PdfPageBorder {
                    Color = global::OfficeIMO.OfficeColor.Black,
                    Width = global::OfficeIMO.OfficeLength.Points(1),
                    Inset = global::OfficeIMO.OfficeLength.Points(50),
                    Opacity = 1
                },
                PageBackgroundShapes = new[] {
                    PdfCore.PdfPageBackgroundShape.Rectangle(
                        global::OfficeIMO.OfficeLength.Points(12),
                        global::OfficeIMO.OfficeLength.Points(12),
                        global::OfficeIMO.OfficeLength.Points(30),
                        global::OfficeIMO.OfficeLength.Points(30),
                        fill: global::OfficeIMO.OfficeColor.FromRgb(220, 252, 231))
                }
            }
        };

        byte[] pdf = (OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToPdf(options)).ToBytes();
        string rawPdf = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Contains("12 12 30 30 re", rawPdf, StringComparison.Ordinal);
        Assert.Contains("50 50 512 692 re", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("/ca 0.58", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("34 34 544 724 re", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Markdown_SaveAsPdf_WarnsForUnknownFrontMatterVisualTheme() {
        string markdown = """
---
pdfTheme: spaceship
---
# Unknown Theme

Content.
""";

        var options = new MarkdownPdfExportOptions();
        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings);
        Assert.Equal("unsupported-visual-theme", warning.Code);
        Assert.Equal("spaceship", warning.Source);
        Assert.Contains("Unknown Theme", text);
    }

    private static int CountOccurrences(string value, string search) {
        int count = 0;
        int index = 0;
        while ((index = value.IndexOf(search, index, StringComparison.Ordinal)) >= 0) {
            count++;
            index += search.Length;
        }

        return count;
    }

    private sealed record PdfLineProbe(string Text, double BaselineY);

    private static IReadOnlyList<PdfLineProbe> ExtractPdfLines(byte[] pdf) {
        using PdfPigDocument document = PdfPigDocument.Open(new MemoryStream(pdf));
        return document.GetPage(1)
            .Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1))
            .OrderByDescending(group => group.Key)
            .Select(group => new PdfLineProbe(string.Concat(group.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.Value)), group.Key))
            .ToList();
    }

    private static double BaselineGap(IReadOnlyList<PdfLineProbe> lines, string upperText, string lowerText) {
        double upperY = FindBaseline(lines, upperText);
        double lowerY = FindBaseline(lines, lowerText);
        return upperY - lowerY;
    }

    private static double FindBaseline(IReadOnlyList<PdfLineProbe> lines, string text) {
        string normalizedText = NormalizePdfProbeText(text);
        foreach (PdfLineProbe line in lines) {
            if (NormalizePdfProbeText(line.Text).Contains(normalizedText, StringComparison.Ordinal)) {
                return line.BaselineY;
            }
        }

        throw new InvalidOperationException("Could not find rendered PDF line containing '" + text + "'. Lines: " + string.Join(" | ", lines.Select(line => line.Text)));
    }

    private sealed record PdfTextBounds(double Left, double Right) {
        public double Center => (Left + Right) / 2D;
    }

    private static PdfTextBounds FindPdfTextBounds(byte[] pdf, params string[] texts) {
        using PdfPigDocument document = PdfPigDocument.Open(new MemoryStream(pdf));
        var lines = document.GetPage(1)
            .GetWords()
            .GroupBy(word => Math.Round(word.BoundingBox.Bottom, 1))
            .Select(group => group.OrderBy(word => word.BoundingBox.Left).ToList())
            .ToList();

        foreach (var line in lines) {
            for (int index = 0; index <= line.Count - texts.Length; index++) {
                bool matches = true;
                for (int offset = 0; offset < texts.Length; offset++) {
                    if (!string.Equals(line[index + offset].Text, texts[offset], StringComparison.Ordinal)) {
                        matches = false;
                        break;
                    }
                }

                if (matches) {
                    double left = line.Skip(index).Take(texts.Length).Min(word => word.BoundingBox.Left);
                    double right = line.Skip(index).Take(texts.Length).Max(word => word.BoundingBox.Right);
                    return new PdfTextBounds(left, right);
                }
            }
        }

        throw new InvalidOperationException("Could not find rendered PDF text '" + string.Join(" ", texts) + "'.");
    }

    private static string NormalizePdfProbeText(string text) => new string(text.Where(ch => !char.IsWhiteSpace(ch)).ToArray());
}
