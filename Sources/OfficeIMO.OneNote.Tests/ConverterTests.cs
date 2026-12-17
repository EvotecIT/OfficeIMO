using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.OneNote.Html;
using OfficeIMO.OneNote.Markdown;
using OfficeIMO.OneNote.Pdf;
using OfficeIMO.Pdf;
using System.Reflection;
using System.Text;

namespace OfficeIMO.OneNote.Tests;

public sealed class ConverterTests {
    [Fact]
    public void PdfOptionsNameTheMarkdownProjectionStageExplicitly() {
        PropertyInfo? markdownOptions = typeof(OneNotePdfExportOptions).GetProperty("MarkdownOptions");

        Assert.Equal(typeof(MarkdownPdfExportOptions), markdownOptions?.PropertyType);
        Assert.Null(typeof(OneNotePdfExportOptions).GetProperty("PdfOptions"));
    }

    [Fact]
    public void MarkdownTextFollowsTheOutputLimitAndLossPolicyOfASave() {
        OneNoteNotebook notebook = CreateNotebook();
        OneNoteSection section = notebook.SectionGroups[0].Sections[0];
        Func<OneNoteMarkdownExportOptions?, string>[] forms = {
            options => MarkdownText(section, options),
            options => MarkdownText(notebook, options)
        };

        foreach (Func<OneNoteMarkdownExportOptions?, string> write in forms) {
            int size = Encoding.UTF8.GetByteCount(write(null));
            Assert.NotEmpty(write(new OneNoteMarkdownExportOptions { MaxOutputBytes = size }));
            Assert.Throws<OfficeConversionException>(() => write(new OneNoteMarkdownExportOptions { MaxOutputBytes = size - 1 }));
            Assert.ThrowsAny<OfficeConversionException>(() => write(new OneNoteMarkdownExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        }
    }

    [Fact]
    public void SharedProjectionCoversHierarchyContentAndOptionalRelatedPages() {
        OneNoteNotebook notebook = CreateNotebook();
        int assetIndex = 0;

        string currentOnly = MarkdownText(notebook, new OneNoteMarkdownExportOptions {
            AssetUriResolver = _ => "assets/item-" + (++assetIndex) + ".bin"
        });

        Assert.Contains("# Offline notebook", currentOnly);
        Assert.Contains("## Group A", currentOnly);
        Assert.Contains("### Section A", currentOnly);
        Assert.Contains("#### Current page", currentOnly);
        Assert.Contains("**Bold**", currentOnly);
        Assert.Contains("[link](https://example.com/a%20b)", currentOnly);
        Assert.Contains("- Item", currentOnly);
        Assert.Contains("| Column 1 | Column 2 |", currentOnly);
        Assert.Contains("![Diagram](assets/item-1.bin)", currentOnly);
        Assert.Contains("[sample.zip](assets/item-2.bin)", currentOnly);
        Assert.Contains("```math", currentOnly);
        Assert.Contains("x^2", currentOnly);
        Assert.DoesNotContain("Conflict: Conflict copy", currentOnly);
        Assert.DoesNotContain("Version: Historical copy", currentOnly);
        Assert.Equal(2, assetIndex);

        string withRelated = MarkdownText(notebook, new OneNoteMarkdownExportOptions {
            IncludeConflictPages = true,
            IncludeVersionHistory = true
        });

        Assert.Contains("Conflict: Conflict copy", withRelated);
        Assert.Contains("Version: Historical copy", withRelated);
        Assert.Contains("Version: Conflict history", withRelated);
        Assert.Contains("Conflict: Historical conflict", withRelated);
    }

    [Fact]
    public void SemanticHtmlRendersSectionsAtMaximumSectionGroupDepth() {
        var notebook = new OneNoteNotebook { Name = "Depth" };
        var group = new OneNoteSectionGroup { Name = "Allowed group" };
        group.AddSection(SectionWithPage("Deep section", "Deep page"));
        notebook.AddSectionGroup(group);

        string html = notebook.ConvertToHtmlWithEvidence(new OneNoteMarkdownExportOptions {
            MaxSectionGroupDepth = 1
        }).RequireValue();

        Assert.Contains("Allowed group", html, StringComparison.Ordinal);
        Assert.Contains("Deep section", html, StringComparison.Ordinal);
        Assert.Contains("Deep page", html, StringComparison.Ordinal);
    }

    [Fact]
    public void ProjectionProducesReusableMarkdownDocumentAndUtf8Bytes() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];

        MarkdownDocument document = section.ToMarkdown();
        string markdown = MarkdownText(section, null);
        byte[] bytes = System.Text.Encoding.UTF8.GetBytes(MarkdownText(section, null));

        Assert.Contains("Section A", markdown);
        Assert.Contains("Current page", document.ToMarkdown());
        Assert.Equal(markdown, new UTF8Encoding(false).GetString(bytes));
        Assert.Throws<ArgumentOutOfRangeException>(() => section.ToMarkdown(new OneNoteMarkdownExportOptions { HeadingLevel = 0 }));
    }

    [Fact]
    public void NotebookProjectionHonorsInterleavedTableOfContentsOrderAtEveryLevel() {
        var notebook = new OneNoteNotebook { Name = "Ordered" };
        OneNoteSection middle = SectionWithPage("Middle", "Middle page");
        middle.TableOfContentsOrder = 1;
        notebook.AddSection(middle);

        var last = new OneNoteSectionGroup { Name = "Last", TableOfContentsOrder = 2 };
        last.AddSection(SectionWithPage("Last section", "Last page"));
        notebook.AddSectionGroup(last);

        var first = new OneNoteSectionGroup { Name = "First", TableOfContentsOrder = 0 };
        OneNoteSection nestedMiddle = SectionWithPage("Nested middle", "Nested middle page");
        nestedMiddle.TableOfContentsOrder = 1;
        first.AddSection(nestedMiddle);
        var nestedFirst = new OneNoteSectionGroup { Name = "Nested first", TableOfContentsOrder = 0 };
        nestedFirst.AddSection(SectionWithPage("Nested first section", "Nested first page"));
        first.AddSectionGroup(nestedFirst);
        notebook.AddSectionGroup(first);

        string markdown = MarkdownText(notebook, null);

        Assert.True(markdown.IndexOf("## First", StringComparison.Ordinal) < markdown.IndexOf("## Middle", StringComparison.Ordinal));
        Assert.True(markdown.IndexOf("## Middle", StringComparison.Ordinal) < markdown.IndexOf("## Last", StringComparison.Ordinal));
        Assert.True(markdown.IndexOf("### Nested first", StringComparison.Ordinal) < markdown.IndexOf("### Nested middle", StringComparison.Ordinal));
    }

    [Fact]
    public async Task HtmlConversionSupportsDocumentFragmentBytesAndCallerOwnedStreams() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];

        string document = section.ConvertToHtmlWithEvidence(htmlOptions: new MarkdownHtmlExportOptions { AssetMode = MarkdownAssetMode.Offline }).RequireValue();
        string fragment = section.ConvertToHtmlWithEvidence(htmlOptions: new MarkdownHtmlExportOptions { AssetMode = MarkdownAssetMode.Offline }, fragment: true).RequireValue();
        byte[] bytes = System.Text.Encoding.UTF8.GetBytes(section.ConvertToHtmlWithEvidence(htmlOptions: new MarkdownHtmlExportOptions { AssetMode = MarkdownAssetMode.Offline }).RequireValue());
        using var stream = new MemoryStream();
        await section.SaveAsHtmlAsync(stream, new OneNoteHtmlExportOptions { HtmlOptions = { AssetMode = MarkdownAssetMode.Offline } });

        Assert.Contains("<!DOCTYPE html>", document, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Current page", document);
        Assert.Contains("<strong>Bold</strong>", fragment);
        Assert.DoesNotContain("<!DOCTYPE html>", fragment, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Current page", new UTF8Encoding(false).GetString(bytes));
        Assert.True(stream.CanWrite);
        Assert.Contains("Current page", new UTF8Encoding(false).GetString(stream.ToArray()));
    }

    [Fact]
    public async Task PdfConversionProducesValidBytesAndLeavesCallerOwnedStreamOpen() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];

        byte[] bytes = section.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        using var stream = new MemoryStream();
        await section.SaveAsPdfAsync(stream);

        Assert.True(bytes.Length > 100);
        Assert.Equal("%PDF", Encoding.ASCII.GetString(bytes, 0, 4));
        Assert.True(stream.CanWrite);
        Assert.Equal("%PDF", Encoding.ASCII.GetString(stream.ToArray(), 0, 4));
    }

    [Fact]
    public void PdfConversionReportsSemanticProjectionLossInsteadOfSilentlyFlatteningIt() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];
        section.Pages[0].DirectContent[0].Layout = new OneNoteLayout { XHalfInches = 120, YHalfInches = 80, WidthHalfInches = 240 };

        var result = section.ConvertToPdfWithEvidence(null, default);
        OneNoteMarkdownConversionReport projection = Assert.IsType<OneNoteMarkdownConversionReport>(
            Assert.Single(result.SourceConversionReports));

        Assert.Contains(projection.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_CANVAS_FLATTENED");
        Assert.Contains(projection.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER");
        Assert.Contains(projection.Diagnostics, diagnostic =>
            diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.DoesNotContain(result.Warnings, warning =>
            warning.Code.StartsWith("ONENOTE_MARKDOWN_", StringComparison.Ordinal));
        Assert.True(result.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
    }

    [Fact]
    public void NullAssetResolverOutcomeRemainsAReportedProjectionLoss() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];
        var options = new OneNoteMarkdownExportOptions { AssetUriResolver = _ => null };

        OneNoteMarkdownConversionResult markdown = section.ConvertToMarkdownWithEvidence(options);
        var pdf = section.ConvertToPdfWithEvidence(new OneNotePdfExportOptions {
            ProjectionOptions = options
        }, default);

        Assert.True(markdown.HasLoss);
        Assert.Contains(markdown.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER");
        Assert.Contains(markdown.Report.Diagnostics, diagnostic =>
            diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.True(pdf.HasLoss);
        OneNoteMarkdownConversionReport projection = Assert.IsType<OneNoteMarkdownConversionReport>(
            Assert.Single(pdf.SourceConversionReports));
        Assert.Contains(projection.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER");
        Assert.Contains(pdf.Diagnostics, diagnostic =>
            diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.ThrowsAny<OfficeConversionException>(() => pdf.ThrowIfLoss());
    }

    [Fact]
    public void UnreadAndMetadataOnlySectionsRemainTypedOmissionsInMarkdown() {
        var notebook = new OneNoteNotebook { Name = "Incomplete notebook" };
        notebook.DiagnosticList.Add(new OneNoteDiagnostic {
            Code = "ONENOTE_TOC_SECTION_MISSING",
            Severity = OfficeDiagnosticSeverity.Warning,
            Message = "A referenced section is missing."
        });
        notebook.DiagnosticList.Add(new OneNoteDiagnostic {
            Code = "ONENOTE_TOC_STREAM_METADATA_ONLY",
            Severity = OfficeDiagnosticSeverity.Warning,
            Message = "Only hierarchy metadata was available."
        });
        notebook.DiagnosticList.Add(new OneNoteDiagnostic {
            Code = "ONENOTE_FILE_TYPE",
            Severity = OfficeDiagnosticSeverity.Warning,
            Message = "A section could not be read.",
            LossKind = OfficeConversionLossKind.Omission
        });

        OneNoteMarkdownConversionResult result = notebook.ConvertToMarkdownWithEvidence(null);

        Assert.Equal(3, result.Report.Diagnostics.Count(diagnostic =>
            diagnostic.LossKind == OfficeConversionLossKind.Omission));
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic =>
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
    }

    [Fact]
    public async Task PdfAsyncAdaptersObservePreCanceledTokensBeforeProjection() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];
        using var stream = new MemoryStream();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            section.SaveAsPdfAsync(stream, cancellationToken: cancellation.Token));
        Assert.Equal(0, stream.Length);
    }

    [Fact]
    public async Task VisualHtmlUsesTheNativeSvgCanvasAndAccessibleEncodedText() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];
        section.Pages[0].Title = "Visual <script>title</script>";
        var options = new OneNoteHtmlExportOptions {
            Mode = OneNoteHtmlProjectionMode.VisualPages,
            HtmlOptions = { DocumentOutput = { Title = "Canvas export" } },
            PageRendering = new OneNoteImageExportOptions { Scale = 0.5D }
        };

        string document = section.ToHtml(options);
        string fragment = section.ToHtml(FragmentOptions(options));
        using var stream = new MemoryStream();
        await section.SaveAsHtmlAsync(stream, options);

        Assert.Contains("<!DOCTYPE html>", document, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("<svg", document, StringComparison.Ordinal);
        Assert.Contains("data-section-path=\"Section A\"", document, StringComparison.Ordinal);
        Assert.Contains("officeimo-onenote-assistive", document, StringComparison.Ordinal);
        Assert.Contains("Visual &lt;script&gt;title&lt;/script&gt;", document, StringComparison.Ordinal);
        Assert.DoesNotContain("<script>title", document, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<!DOCTYPE html>", fragment, StringComparison.OrdinalIgnoreCase);
        Assert.True(stream.CanWrite);
        Assert.Contains("<svg", Encoding.UTF8.GetString(stream.ToArray()), StringComparison.Ordinal);
    }

    [Fact]
    public void VisualHtmlDecodesAndEmbedsTiffSourceImagesWithoutFallback() {
        byte[] sourceTiff = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(8, 4, OfficeColor.CornflowerBlue),
            OfficeImageExportFormat.Tiff);
        var section = OneNoteSection.Create().Name("TIFF");
        var page = new OneNotePage { Title = "Scan", PageSize = OneNotePageSize.IndexCard };
        page.DirectContent.Add(new OneNoteImage {
            FileName = "scan.tiff",
            MediaType = "image/tiff",
            Bytes = OneNoteBinaryPayload.FromBytes(sourceTiff)
        });
        section.AddPage(page);
        string html = section.ToHtml(new OneNoteHtmlExportOptions { Mode = OneNoteHtmlProjectionMode.VisualPages }, out OfficeConversionReport report);

        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        Assert.Contains("data:image/png;base64,", html, StringComparison.Ordinal);
        Assert.Contains("<image", html, StringComparison.Ordinal);
    }

    [Fact]
    public void VisualHtmlNamespacesGeneratedSvgResourcesPerEmbeddedPage() {
        var section = OneNoteSection.Create().Name("Inline SVG");
        for (int index = 0; index < 2; index++) {
            var page = new OneNotePage { Title = "Page " + index, PageSize = OneNotePageSize.IndexCard };
            var paragraph = new OneNoteParagraph { Layout = new OneNoteLayout { XHalfInches = -0.1D, YHalfInches = 0D, WidthHalfInches = 1D } };
            paragraph.Runs.Add(new OneNoteTextRun { Text = "Clipped" });
            page.DirectContent.Add(paragraph);
            section.AddPage(page);
        }

        string html = section.ToHtml(FragmentOptions());

        Assert.Contains("id=\"officeimo-onenote-page-0-officeimo-group-clip-1\"", html, StringComparison.Ordinal);
        Assert.Contains("url(#officeimo-onenote-page-0-officeimo-group-clip-1)", html, StringComparison.Ordinal);
        Assert.Contains("id=\"officeimo-onenote-page-1-officeimo-group-clip-1\"", html, StringComparison.Ordinal);
        Assert.Contains("url(#officeimo-onenote-page-1-officeimo-group-clip-1)", html, StringComparison.Ordinal);
        Assert.DoesNotContain("id=\"officeimo-group-clip-1\"", html, StringComparison.Ordinal);
    }

    [Fact]
    public async Task VisualPdfWritesVectorPagesWithSearchableTextAtPageGeometry() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];
        section.Pages[0].PageSize = OneNotePageSize.IndexCard;
        OneNoteImage image = Assert.Single(section.Pages[0].DirectContent.OfType<OneNoteImage>());
        image.Bytes = OneNoteBinaryPayload.FromBytes(OfficePngWriter.Encode(new OfficeRasterImage(4, 4, OfficeColor.CornflowerBlue)));
        var options = new OneNotePdfExportOptions { Mode = OneNotePdfProjectionMode.VisualPages };

        var result = section.ConvertToPdfWithEvidence(options, default);
        byte[] bytes = result.ToBytes();
        using var stream = new MemoryStream();
        await section.SaveAsPdfAsync(stream, options);
        PdfDocument loaded = PdfDocument.Load(new System.IO.MemoryStream(bytes));
        OfficeIMO.Pdf.PdfDocumentInfo info = loaded.Inspect();

        Assert.DoesNotContain(result.Warnings, warning => warning.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Equal(1, info.PageCount);
        Assert.InRange(info.Pages[0].Width, 215.9D, 216.1D);
        Assert.InRange(info.Pages[0].Height, 359.9D, 360.1D);
        string text = loaded.ExtractText();
        Assert.Contains("Current page", text, StringComparison.Ordinal);
        Assert.Contains("Bold link", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Page 1 of 1", text, StringComparison.Ordinal);
        // Only the embedded 4x4 picture is an image; the page itself is not a full-page bitmap.
        PdfExtractedImage picture = Assert.Single(loaded.Images.Extract());
        Assert.Equal(4, picture.Width);
        Assert.Equal(4, picture.Height);
        Assert.True(stream.CanWrite);
        Assert.Equal(bytes.Length, stream.Length);
    }

    [Fact]
    public void NativeHyperlinkFieldShowsOnlyItsResultAndCarriesTheTargetAcrossOutputs() {
        // The fixture stores "et dolore " + protected "﷟HYPERLINK \"https://example.com\"" + protected "magna".
        OneNoteSection section = OneNoteSection.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "handwriting_recognition.one"));

        var pdf = section.ConvertToPdfWithEvidence(new OneNotePdfExportOptions { Mode = OneNotePdfProjectionMode.VisualPages }, default);
        PdfDocument loaded = PdfDocument.Load(new System.IO.MemoryStream(pdf.ToBytes()));
        string pdfText = System.Text.RegularExpressions.Regex.Replace(loaded.ExtractText(), @"\s+", " ");
        string markdown = MarkdownText(section, null);
        string visualHtml = section.ToHtml(new OneNoteHtmlExportOptions { Mode = OneNoteHtmlProjectionMode.VisualPages });

        Assert.Contains("et dolore magna aliquyam", pdfText, StringComparison.Ordinal);
        foreach (string output in new[] { pdfText, markdown, visualHtml }) {
            Assert.DoesNotContain("HYPERLINK", output, StringComparison.Ordinal);
            Assert.DoesNotContain("dolore ?", output, StringComparison.Ordinal);
            Assert.DoesNotContain('﷟', output);
        }
        Assert.NotEmpty(loaded.Inspect().GetLinkAnnotationsByUri("https://example.com/"));
        Assert.Contains("[magna](https://example.com)", markdown, StringComparison.Ordinal);
        Assert.Contains("href=\"https://example.com/\"", visualHtml, StringComparison.Ordinal);
    }

    [Fact]
    public void LinksToOtherNotesSurviveWritingAndReachHtmlAndMarkdown() {
        const string target = "onenote:#Plans&section-id={A1B2C3D4-0000-0000-0000-000000000001}&page-id={A1B2C3D4-0000-0000-0000-000000000002}&end";
        var section = OneNoteSection.Create().Name("Links");
        var page = new OneNotePage { Title = "Index" };
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = "Plans", Hyperlink = target });
        page.DirectContent.Add(paragraph);
        section.AddPage(page);

        OneNoteSection roundTrip = OneNoteSection.Load(new System.IO.MemoryStream(section.ToBytes()));
        string html = roundTrip.ToHtml(new OneNoteHtmlExportOptions { HtmlOptions = { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } } });
        string markdown = roundTrip.ToMarkdown().ToMarkdown();

        Assert.Equal(target, Assert.Single(Assert.Single(roundTrip.Pages).Outlines).Children.OfType<OneNoteParagraph>().Single().Runs[0].Hyperlink);
        Assert.Contains("<a href=\"onenote:#Plans&amp;section-id=", html, StringComparison.Ordinal);
        Assert.Contains(">Plans</a>", html, StringComparison.Ordinal);
        Assert.Matches(@"\[Plans\]\(<?onenote:#Plans&section-id=\{A1B2C3D4-0000-0000-0000-000000000001\}&page-id=", markdown);
    }

    [Fact]
    public void VisualPdfMarksAGlyphNoFontCoversAndKeepsItSearchable() {
        // U+0378 is unassigned, so no installed font on any host has a glyph for it.
        var section = OneNoteSection.Create().Name("Uncovered");
        var page = new OneNotePage { Title = "Glyphs", PageSize = OneNotePageSize.IndexCard };
        page.DirectContent.Add(Paragraph("Covered words ͸ stay searchable"));
        section.AddPage(page);

        var result = section.ConvertToPdfWithEvidence(new OneNotePdfExportOptions { Mode = OneNotePdfProjectionMode.VisualPages }, default);
        PdfDocument loaded = PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes()));
        string text = System.Text.RegularExpressions.Regex.Replace(loaded.ExtractText(), @"\s+", " ");

        PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == OfficeDiagnosticCodes.TextGlyphReplaced);
        Assert.Contains("U+0378", warning.Message, StringComparison.Ordinal);
        Assert.Contains("Covered words \u0378 stay searchable", text, StringComparison.Ordinal);
    }

    [Fact]
    public void VisualPdfEmbedsOnlyAPictureWithoutNativePdfFormAsPng() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];
        OneNoteImage image = Assert.Single(section.Pages[0].DirectContent.OfType<OneNoteImage>());
        image.Bytes = OneNoteBinaryPayload.FromBytes(new byte[] { 0x49, 0x49, 0xBC, 0x01, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00 });
        image.MediaType = "image/vnd.ms-photo";
        var options = new OneNotePdfExportOptions {
            Mode = OneNotePdfProjectionMode.VisualPages,
            PageRendering = new OneNoteImageExportOptions { ImageCodec = new SolidCodec(3, 2) }
        };

        var result = section.ConvertToPdfWithEvidence(options, default);
        PdfDocument loaded = PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes()));

        Assert.Contains(result.Warnings, warning => warning.Code == "ONENOTE_PDF_IMAGE_RASTERIZED");
        PdfExtractedImage picture = Assert.Single(loaded.Images.Extract());
        Assert.Equal(3, picture.Width);
        Assert.Equal(2, picture.Height);
        Assert.Contains("Bold link", loaded.ExtractText(), StringComparison.Ordinal);
    }

    private sealed class SolidCodec(int width, int height) : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            image = new OfficeRasterImage(width, height, OfficeColor.Red);
            return true;
        }
    }

    [Fact]
    public void VisualPdfPropagatesPasswordEncryptionToTheSharedPdfWriter() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];
        OneNoteImage image = Assert.Single(section.Pages[0].DirectContent.OfType<OneNoteImage>());
        image.Bytes = OneNoteBinaryPayload.FromBytes(
            OfficePngWriter.Encode(new OfficeRasterImage(4, 4, OfficeColor.CornflowerBlue)));
        var options = new OneNotePdfExportOptions {
            Mode = OneNotePdfProjectionMode.VisualPages,
            MarkdownOptions = { PdfOptions = new PdfCreateOptions().Encryption("open", "owner") }
        };

        byte[] bytes = section.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => PdfDocument.Load(new System.IO.MemoryStream(bytes)).Inspect()).Reason);
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() =>
            PdfDocument.Load(new System.IO.MemoryStream(bytes), new PdfLoadOptions { Password = "wrong" }).Inspect()).Reason);
        Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(
            bytes),
            new PdfLoadOptions { Password = "open" }).Pages);
    }

    [Fact]
    public void VisualPdfKeepsCompressionDefaultWithCallerOptionsAndRespectsOptOut() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];
        OneNoteImage image = Assert.Single(section.Pages[0].DirectContent.OfType<OneNoteImage>());
        image.Bytes = OneNoteBinaryPayload.FromBytes(
            OfficePngWriter.Encode(new OfficeRasterImage(4, 4, OfficeColor.CornflowerBlue)));

        byte[] compressed = section.ToPdf(new OneNotePdfExportOptions {
            Mode = OneNotePdfProjectionMode.VisualPages,
            MarkdownOptions = { PdfOptions = new PdfCreateOptions { Language = "en-US" } }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        byte[] uncompressed = section.ToPdf(new OneNotePdfExportOptions {
            Mode = OneNotePdfProjectionMode.VisualPages,
            MarkdownOptions = { PdfOptions = new PdfCreateOptions { CompressContentStreams = false } }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains("/Filter /FlateDecode", GetFirstPageContentStreamDictionary(compressed), StringComparison.Ordinal);
        Assert.DoesNotContain("/Filter /FlateDecode", GetFirstPageContentStreamDictionary(uncompressed), StringComparison.Ordinal);
    }

    private static string GetFirstPageContentStreamDictionary(byte[] pdf) {
        string raw = Encoding.GetEncoding(28591).GetString(pdf);
        System.Text.RegularExpressions.Match contents = System.Text.RegularExpressions.Regex.Match(
            raw,
            @"/Contents\s+(\d+)\s+0\s+R",
            System.Text.RegularExpressions.RegexOptions.CultureInvariant);
        Assert.True(contents.Success, "The generated page did not reference a content stream.");
        string objectNumber = contents.Groups[1].Value;
        System.Text.RegularExpressions.Match stream = System.Text.RegularExpressions.Regex.Match(
            raw,
            @"(?:^|\n)" + objectNumber + @"\s+0\s+obj\s*(?<dictionary><<.*?>>)\s*stream",
            System.Text.RegularExpressions.RegexOptions.CultureInvariant |
            System.Text.RegularExpressions.RegexOptions.Singleline);
        Assert.True(stream.Success, "The generated page content object did not contain a stream dictionary.");
        return stream.Groups["dictionary"].Value;
    }

    [Fact]
    public void CanonicalPageTraversalSharesNativeTocOrderAcrossVisualExporters() {
        var notebook = new OneNoteNotebook { Name = "Ordered visuals" };
        OneNoteSection second = SectionWithPage("Second", "Page 2");
        second.TableOfContentsOrder = 1;
        notebook.AddSection(second);
        var firstGroup = new OneNoteSectionGroup { Name = "First", TableOfContentsOrder = 0 };
        firstGroup.AddSection(SectionWithPage("Nested", "Page 1"));
        notebook.AddSectionGroup(firstGroup);

        IReadOnlyList<OneNotePageReference> pages = OneNotePageTraversal.Flatten(notebook);
        string html = notebook.ToHtml(FragmentOptions(new OneNoteHtmlExportOptions {
            Mode = OneNoteHtmlProjectionMode.VisualPages,
            PageRendering = new OneNoteImageExportOptions { Scale = 0.25D }
        }));

        Assert.Equal(new[] { "Page 1", "Page 2" }, pages.Select(page => page.Page.Title));
        Assert.Equal(new[] { "First/Nested", "Second" }, pages.Select(page => page.SectionPath));
        Assert.True(html.IndexOf("First/Nested", StringComparison.Ordinal) < html.IndexOf("Second", StringComparison.Ordinal));
    }

    [Fact]
    public void PlainTextProjectionIsSharedForPagesElementsAndCells() {
        OneNoteSection section = CreateNotebook().SectionGroups[0].Sections[0];
        OneNotePage page = section.Pages[0];
        OneNoteTable table = Assert.IsType<OneNoteTable>(page.DirectContent[1]);

        Assert.Contains("Current page", OneNoteMarkdownProjection.ToText(page));
        Assert.Equal("Left", OneNoteMarkdownProjection.ToText(table.Rows[0].Cells[0]));
        Assert.Equal("Bold link", OneNoteMarkdownProjection.ToText(page.DirectContent[0]));
    }

    [Fact]
    public void ProjectionNormalizesRichEditControlsAndUnicodeNoncharactersWithoutMutatingSource() {
        const string nativeText = "Alpha\vBeta\u0001\uFDDF";
        var section = OneNoteSection.Create().Name("Controls");
        var page = new OneNotePage { Title = "Native\vtitle" };
        OneNoteParagraph paragraph = Paragraph(nativeText);
        page.DirectContent.Add(paragraph);
        section.AddPage(page);

        string text = OneNoteMarkdownProjection.ToText(page);
        string markdown = MarkdownText(section, null);
        string html = section.ConvertToHtmlWithEvidence(htmlOptions: new MarkdownHtmlExportOptions { AssetMode = MarkdownAssetMode.Offline }).RequireValue();
        byte[] pdf = section.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains("Native\ntitle", text, StringComparison.Ordinal);
        Assert.Contains("Alpha\nBeta?", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Beta??", text, StringComparison.Ordinal);
        Assert.Contains("Native<br>title", markdown, StringComparison.Ordinal);
        Assert.Contains("Alpha<br>Beta?", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("Beta??", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain('\v', html);
        Assert.DoesNotContain('\u0001', html);
        Assert.DoesNotContain('\uFDDF', html);
        Assert.Equal("%PDF", Encoding.ASCII.GetString(pdf, 0, 4));
        Assert.Equal(nativeText, Assert.Single(paragraph.Runs).Text);
        Assert.Equal("Native\vtitle", page.Title);
    }

    [Fact]
    public void SharedProjectionBoundsCallerSuppliedListIndentationAcrossConverters() {
        var section = OneNoteSection.Create().Name("Lists");
        var page = new OneNotePage { Title = "Extreme list" };
        var paragraph = new OneNoteParagraph {
            List = new OneNoteListInfo { Level = int.MaxValue }
        };
        paragraph.Runs.Add(new OneNoteTextRun { Text = "Bounded item" });
        page.DirectContent.Add(paragraph);
        section.AddPage(page);

        string markdown = MarkdownText(section, null);
        string html = section.ConvertToHtmlWithEvidence(htmlOptions: new MarkdownHtmlExportOptions { AssetMode = MarkdownAssetMode.Offline }).RequireValue();
        byte[] pdf = section.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        string expectedPrefix = new string(' ', OneNoteListInfo.MaxLevel * 2) + "- Bounded item";

        Assert.Contains(expectedPrefix, markdown, StringComparison.Ordinal);
        Assert.Contains("Bounded item", html, StringComparison.Ordinal);
        Assert.Equal("%PDF", Encoding.ASCII.GetString(pdf, 0, 4));
    }

    [Fact]
    public void RecursiveContentIsRejectedAcrossTextMarkdownHtmlAndPdfProjection() {
        var section = OneNoteSection.Create().Name("Cycle");
        var page = new OneNotePage { Title = "Recursive" };
        var outline = new OneNoteOutline();
        outline.Children.Add(outline);
        page.Outlines.Add(outline);
        section.AddPage(page);

        AssertProjectionError("ONENOTE_PROJECTION_CONTENT_CYCLE", () => OneNoteMarkdownProjection.ToText(outline));
        AssertProjectionError("ONENOTE_PROJECTION_CONTENT_CYCLE", () => OneNoteMarkdownProjection.ToMarkdown(outline));
        AssertProjectionError("ONENOTE_PROJECTION_CONTENT_CYCLE", () => section.ToMarkdown());
        AssertProjectionError("ONENOTE_PROJECTION_CONTENT_CYCLE", () => section.ConvertToHtmlWithEvidence().RequireValue());
        AssertProjectionError("ONENOTE_PROJECTION_CONTENT_CYCLE", () => section.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }

    [Fact]
    public void NotebookProjectionRejectsCyclicAndExcessivelyDeepSectionGroups() {
        var cyclicNotebook = new OneNoteNotebook { Name = "Cyclic" };
        var cyclicGroup = new OneNoteSectionGroup { Name = "Loop" };
        cyclicGroup.AddSectionGroup(cyclicGroup);
        cyclicNotebook.AddSectionGroup(cyclicGroup);

        AssertProjectionError("ONENOTE_PROJECTION_GROUP_CYCLE", () => cyclicNotebook.ToMarkdown());

        var deepNotebook = new OneNoteNotebook { Name = "Deep" };
        var parent = new OneNoteSectionGroup { Name = "Parent" };
        parent.AddSectionGroup(new OneNoteSectionGroup { Name = "Child" });
        deepNotebook.AddSectionGroup(parent);

        AssertProjectionError(
            "ONENOTE_PROJECTION_GROUP_DEPTH",
            () => deepNotebook.ToMarkdown(new OneNoteMarkdownExportOptions { MaxSectionGroupDepth = 1 }));
    }

    [Fact]
    public void RelatedPageCyclesRemainIgnoredUntilTheirProjectionIsRequested() {
        var section = OneNoteSection.Create().Name("Related");
        var conflict = new OneNotePage { Title = "Conflict root" };
        conflict.ConflictPages.Add(conflict);
        section.AddPage(conflict);
        var version = new OneNotePage { Title = "Version root" };
        version.VersionHistory.Add(version);
        section.AddPage(version);

        string currentOnly = MarkdownText(section, null);

        Assert.Contains("Conflict root", currentOnly, StringComparison.Ordinal);
        Assert.Contains("Version root", currentOnly, StringComparison.Ordinal);
        AssertProjectionError(
            "ONENOTE_PROJECTION_PAGE_CYCLE",
            () => section.ToMarkdown(new OneNoteMarkdownExportOptions { IncludeConflictPages = true }));
        AssertProjectionError(
            "ONENOTE_PROJECTION_PAGE_CYCLE",
            () => section.ToMarkdown(new OneNoteMarkdownExportOptions { IncludeVersionHistory = true }));
    }

    [Fact]
    public void ProjectionRejectsConfiguredPageAndContentDepthOverruns() {
        var page = new OneNotePage { Title = "Deep page" };
        page.ConflictPages.Add(new OneNotePage { Title = "Nested" });
        var section = OneNoteSection.Create().Name("Depth");
        section.AddPage(page);
        AssertProjectionError(
            "ONENOTE_PROJECTION_PAGE_DEPTH",
            () => section.ToMarkdown(new OneNoteMarkdownExportOptions {
                IncludeConflictPages = true,
                MaxPageRelationshipDepth = 1
            }));

        var parent = new OneNoteOutline();
        parent.Children.Add(new OneNoteParagraph());
        var deepSection = OneNoteSection.Create();
        deepSection.AddPage(new OneNotePage { Outlines = { parent } });
        AssertProjectionError(
            "ONENOTE_PROJECTION_CONTENT_DEPTH",
            () => deepSection.ToMarkdown(new OneNoteMarkdownExportOptions { MaxContentDepth = 1 }));
    }

    [Fact]
    public void ProjectionRejectsSharedModelInstancesBeforeRepeatedExpansion() {
        var sharedContent = new OneNoteParagraph();
        var contentPage = new OneNotePage { Title = "Content" };
        contentPage.DirectContent.Add(sharedContent);
        contentPage.DirectContent.Add(sharedContent);
        var contentSection = OneNoteSection.Create();
        contentSection.AddPage(contentPage);
        AssertProjectionError("ONENOTE_PROJECTION_SHARED_CONTENT", () => contentSection.ToMarkdown());

        var sharedPage = new OneNotePage { Title = "Page" };
        var pageSection = OneNoteSection.Create();
        pageSection.AddPage(sharedPage);
        pageSection.AddPage(sharedPage);
        AssertProjectionError("ONENOTE_PROJECTION_SHARED_PAGE", () => pageSection.ToMarkdown());

        var sharedGroup = new OneNoteSectionGroup { Name = "Group" };
        var notebook = new OneNoteNotebook();
        notebook.AddSectionGroup(sharedGroup);
        notebook.AddSectionGroup(sharedGroup);
        AssertProjectionError("ONENOTE_PROJECTION_SHARED_GROUP", () => notebook.ToMarkdown());
    }

    [Fact]
    public void ProjectionRejectsNullTextRunsBeforeFormatting() {
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(null!);
        var section = OneNoteSection.Create();
        section.AddPage(new OneNotePage { DirectContent = { paragraph } });

        AssertProjectionError("ONENOTE_PROJECTION_NULL_TEXT_RUN", () => OneNoteMarkdownProjection.ToText(paragraph));
        AssertProjectionError("ONENOTE_PROJECTION_NULL_TEXT_RUN", () => OneNoteMarkdownProjection.ToMarkdown(paragraph));
        AssertProjectionError("ONENOTE_PROJECTION_NULL_TEXT_RUN", () => section.ToMarkdown());
        AssertProjectionError("ONENOTE_PROJECTION_NULL_TEXT_RUN", () => section.ConvertToHtmlWithEvidence().RequireValue());
        AssertProjectionError("ONENOTE_PROJECTION_NULL_TEXT_RUN", () => section.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }

    [Fact]
    public void ProjectionDepthOptionsEnforceTheHardTraversalCeiling() {
        int invalid = OneNoteSaveOptions.MaxTraversalDepth + 1;
        var section = OneNoteSection.Create();

        Assert.Throws<ArgumentOutOfRangeException>(() => section.ToMarkdown(new OneNoteMarkdownExportOptions { MaxSectionGroupDepth = invalid }));
        Assert.Throws<ArgumentOutOfRangeException>(() => section.ToMarkdown(new OneNoteMarkdownExportOptions { MaxPageRelationshipDepth = invalid }));
        Assert.Throws<ArgumentOutOfRangeException>(() => section.ToMarkdown(new OneNoteMarkdownExportOptions { MaxContentDepth = invalid }));
    }

    [Fact]
    public void MarkdownProjectionKeepsLiteralLineStartsInsideTheirSourceBlocks() {
        var section = OneNoteSection.Create().Name("Projection");
        var page = new OneNotePage { Title = "Title\n# literal heading" };
        page.DirectContent.Add(Paragraph("Text\n> literal quote\n- literal item\n1. literal ordered item"));
        section.AddPage(page);

        string markdown = MarkdownText(section, null);
        string html = section.ConvertToHtmlWithEvidence(htmlOptions: new MarkdownHtmlExportOptions { AssetMode = MarkdownAssetMode.Offline }).RequireValue();

        Assert.Contains("## Title<br># literal heading", markdown);
        Assert.Contains("Text<br>&gt; literal quote<br>- literal item<br>1. literal ordered item", markdown);
        Assert.DoesNotContain("\n# literal heading", markdown);
        Assert.DoesNotContain("<blockquote", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<li", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void MarkdownAndHtmlProjectionEscapeSourceHtmlAsLiteralText() {
        var section = OneNoteSection.Create().Name("Projection");
        var page = new OneNotePage { Title = "<script>alert('title')</script>" };
        page.DirectContent.Add(Paragraph("<img src=x onerror=alert('body')>"));
        section.AddPage(page);

        string markdown = MarkdownText(section, null);
        string html = section.ConvertToHtmlWithEvidence(htmlOptions: new MarkdownHtmlExportOptions { AssetMode = MarkdownAssetMode.Offline }).RequireValue();

        Assert.Contains("&lt;script&gt;", markdown, StringComparison.Ordinal);
        Assert.Contains("&lt;img", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("<script", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<img src=x", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("&lt;script&gt;", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("&lt;img", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void MarkdownDestinationsEncodeControlsAndHtmlSignificantCharacters() {
        const string unsafeDestination = "https://example.invalid/path\n<script>alert(1)</script>";
        var section = OneNoteSection.Create().Name("Projection");
        var page = new OneNotePage { Title = "Unsafe links" };
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = "link", Hyperlink = unsafeDestination });
        page.DirectContent.Add(paragraph);
        page.DirectContent.Add(new OneNoteImage {
            AltText = "image",
            Hyperlink = unsafeDestination,
            Bytes = OneNoteBinaryPayload.FromBytes(new byte[] { 1 })
        });
        section.AddPage(page);
        var projectionOptions = new OneNoteMarkdownExportOptions { AssetUriResolver = _ => unsafeDestination };

        string markdown = MarkdownText(section, projectionOptions);
        string html = section.ConvertToHtmlWithEvidence(
            projectionOptions,
            new MarkdownHtmlExportOptions { AssetMode = MarkdownAssetMode.Offline }).RequireValue();

        Assert.Contains("https://example.invalid/path%0A%3Cscript%3Ealert%281%29%3C/script%3E", markdown);
        Assert.DoesNotContain("\n<script", markdown, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<script", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("%0A%3Cscript%3E", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void MathProjectionUsesAFenceThatCannotBeClosedBySourceContent() {
        var section = OneNoteSection.Create().Name("Projection");
        var page = new OneNotePage { Title = "Unsafe math" };
        page.DirectContent.Add(new OneNoteMath {
            Latex = "```\n~~~\n<script>alert('math')</script>"
        });
        section.AddPage(page);

        string markdown = MarkdownText(section, null);
        string html = section.ConvertToHtmlWithEvidence(htmlOptions: new MarkdownHtmlExportOptions { AssetMode = MarkdownAssetMode.Offline }).RequireValue();

        Assert.Contains("````math", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("<script", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("&lt;script&gt;", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void MarkdownTableCellEscapesPipeExactlyOnce() {
        var section = OneNoteSection.Create().Name("Projection");
        var page = new OneNotePage { Title = "Table" };
        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        row.Cells.Add(Cell("Left | Right"));
        table.Rows.Add(row);
        page.DirectContent.Add(table);
        section.AddPage(page);

        string markdown = MarkdownText(section, null);

        Assert.Contains(@"Left \| Right", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain(@"\\|", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void MarkdownTableCellEncodesPipeInLinkDestination() {
        var section = OneNoteSection.Create().Name("Projection");
        var page = new OneNotePage { Title = "Table" };
        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        var cell = new OneNoteTableCell();
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = "Link", Hyperlink = "https://example.test/a|b" });
        cell.Content.Add(paragraph);
        row.Cells.Add(cell);
        table.Rows.Add(row);
        page.DirectContent.Add(table);
        section.AddPage(page);

        string markdown = MarkdownText(section, null);

        Assert.Contains("[Link](https://example.test/a%7Cb)", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("a|b", markdown, StringComparison.Ordinal);
    }

    private static OneNoteSection SectionWithPage(string sectionName, string pageTitle) {
        var section = OneNoteSection.Create().Name(sectionName);
        section.AddPage(new OneNotePage { Title = pageTitle });
        return section;
    }

    private static void AssertProjectionError(string code, Action action) {
        OneNoteFormatException exception = Assert.Throws<OneNoteFormatException>(action);
        Assert.Equal(code, exception.Code);
    }

    private static OneNoteNotebook CreateNotebook() {
        var notebook = new OneNoteNotebook { Name = "Offline notebook" };
        var group = new OneNoteSectionGroup { Name = "Group A" };
        var section = OneNoteSection.Create().Name("Section A");
        var page = new OneNotePage { Title = "Current page" };

        var paragraph = new OneNoteParagraph();
        var bold = new OneNoteTextRun { Text = "Bold" };
        bold.Style.Bold = true;
        paragraph.Runs.Add(bold);
        paragraph.Runs.Add(new OneNoteTextRun { Text = " " });
        paragraph.Runs.Add(new OneNoteTextRun { Text = "link", Hyperlink = "https://example.com/a b" });
        page.DirectContent.Add(paragraph);

        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        row.Cells.Add(Cell("Left"));
        row.Cells.Add(Cell("Right"));
        table.Rows.Add(row);
        page.DirectContent.Add(table);

        var listItem = new OneNoteParagraph { List = new OneNoteListInfo { Level = 0 } };
        listItem.Runs.Add(new OneNoteTextRun { Text = "Item" });
        page.DirectContent.Add(listItem);
        page.DirectContent.Add(new OneNoteImage {
            FileName = "diagram.png",
            AltText = "Diagram",
            MediaType = "image/png",
            Bytes = OneNoteBinaryPayload.FromBytes(new byte[] { 1, 2, 3 })
        });
        page.DirectContent.Add(new OneNoteEmbeddedFile {
            FileName = "sample.zip",
            Bytes = OneNoteBinaryPayload.FromBytes(new byte[] { 4, 5, 6 })
        });
        page.DirectContent.Add(new OneNoteMath { Text = "x^2", Latex = "x^2" });

        var conflict = new OneNotePage { Title = "Conflict copy", IsConflictPage = true };
        conflict.DirectContent.Add(Paragraph("Conflict body"));
        conflict.VersionHistory.Add(new OneNotePage { Title = "Conflict history", IsVersionHistoryPage = true });
        page.ConflictPages.Add(conflict);
        var version = new OneNotePage { Title = "Historical copy", IsVersionHistoryPage = true };
        version.DirectContent.Add(Paragraph("Historical body"));
        version.ConflictPages.Add(new OneNotePage { Title = "Historical conflict", IsConflictPage = true });
        page.VersionHistory.Add(version);

        section.AddPage(page);
        group.AddSection(section);
        notebook.AddSectionGroup(group);
        return notebook;
    }

    private static OneNoteTableCell Cell(string text) {
        var cell = new OneNoteTableCell();
        cell.Content.Add(Paragraph(text));
        return cell;
    }

    private static OneNoteParagraph Paragraph(string text) {
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = text });
        return paragraph;
    }

    private static OneNoteHtmlExportOptions FragmentOptions(OneNoteHtmlExportOptions? options = null) {
        OneNoteHtmlExportOptions copy = options?.Clone() ?? new OneNoteHtmlExportOptions { Mode = OneNoteHtmlProjectionMode.VisualPages };
        copy.HtmlOptions.DocumentOutput.Shell = OfficeHtmlShell.Fragment;
        return copy;
    }

    private static string MarkdownText(OneNoteSection section, OneNoteMarkdownExportOptions? options) {
        using var output = new MemoryStream();
        section.SaveAsMarkdown(output, options);
        return System.Text.Encoding.UTF8.GetString(output.ToArray());
    }

    private static string MarkdownText(OneNoteNotebook notebook, OneNoteMarkdownExportOptions? options) {
        using var output = new MemoryStream();
        notebook.SaveAsMarkdown(output, options);
        return System.Text.Encoding.UTF8.GetString(output.ToArray());
    }
}
