using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PdfTextRun = OfficeIMO.Pdf.PdfTextRun;

namespace OfficeIMO.Markdown.Pdf;

/// <summary>
/// First-party Markdown to PDF conversion helpers.
/// </summary>
public static partial class MarkdownPdfConverterExtensions {


    internal static PdfCore.PdfDocument ConvertToPdfDocument(MarkdownDocument document, MarkdownPdfExportOptions options) {
        ArgumentNullException.ThrowIfNull(document);

        MarkdownPdfStyle visualTheme = ResolveVisualTheme(document, options);
        PdfCore.PdfCreateOptions pdfOptions = PdfCore.PdfCreateOptions.CreateConversionSnapshot(options.PdfOptions);
        pdfOptions.MaxGeneratedOutputBytes = options.MaxOutputBytes;
        OfficeTheme? sourceTheme = visualTheme.SourceTheme;
        if (sourceTheme != null) {
            pdfOptions.Theme ??= sourceTheme;
            if (!ReferenceEquals(pdfOptions.Theme, sourceTheme)) {
                sourceTheme = pdfOptions.Theme;
                visualTheme = MarkdownPdfStyle.FromMarkdownTheme(MarkdownVisualTheme.FromOfficeTheme(sourceTheme!));
            }
            // A themed conversion composes with the theme's defaults, so read them while preparing the document too.
            pdfOptions = pdfOptions.CreateDocumentSnapshot(useThemeDefaults: true);
            if (PdfCore.PdfStandardFontMapper.TryMapFontFamily(pdfOptions.FontFamily, out PdfCore.PdfStandardFont font)) {
                pdfOptions.DefaultFont = font;
            }
        }
        pdfOptions.UseContentStreamCompressionByDefault();
        pdfOptions.ReportDiagnosticsTo(options.Report, "OfficeIMO.Markdown.Pdf");

        ApplyMarkdownTextFallbackOptions(pdfOptions, options, document, sourceTheme != null);
        options.Math = MathLayout.Prepare(document, pdfOptions, options);
        // The writer embeds theme fallback fonts for standard slots unless the resource policy forbids installed fonts.
        if (!pdfOptions.ResourcePolicy.AllowSystemFontEmbedding) pdfOptions.EmbedDefaultFonts = false;

        if (options.CreateOutlineFromHeadings) {
            pdfOptions.CreateOutlineFromHeadings = true;
        }

        PdfCore.PdfDocument pdf = sourceTheme != null
            ? PdfCore.PdfDocument.Create(pdfOptions)
            : PdfCore.PdfDocument.CreateForImportedLayout(pdfOptions);
        PdfCore.PdfTheme? documentTheme = visualTheme.DocumentThemeSnapshot;
        if (documentTheme != null && sourceTheme == null) {
            pdf.Theme(documentTheme);
        }
        if (sourceTheme != null && pdfOptions.HasExplicitDefaultTableStyle) {
            visualTheme.TableStyle = pdfOptions.DefaultTableStyle;
        }
        if (sourceTheme != null) {
            options.PdfOptions = pdfOptions;
        }
        ApplyMarkdownDefaultFont(pdf, pdfOptions);
        if (sourceTheme == null) visualTheme.ApplyPageDecorations(pdf, pdfOptions);

        IReadOnlyList<IMarkdownBlock> topLevelBlocks = GetPdfTopLevelBlocks(document);
        options.Anchors = new AnchorContext(document, topLevelBlocks, options);
        ApplyMetadata(pdf, document, options);
        string? promotedFrontMatterTitle = GetPromotedFrontMatterTitle(document, options);
        RenderBlocks(pdf, topLevelBlocks.Where(block => !(block is FootnoteDefinitionBlock)), document, options, visualTheme, promotedFrontMatterTitle);
        RenderBlocks(pdf, topLevelBlocks.OfType<FootnoteDefinitionBlock>(), document, options, visualTheme);
        if (topLevelBlocks.Count == 0) {
            pdf.Paragraph(paragraph => paragraph.AddText(string.Empty));
        }

        return pdf;
    }

    /// <summary>
    /// Converts a Markdown document model to a PDF document and returns conversion diagnostics with it.
    /// </summary>
    internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this MarkdownDocument document, MarkdownPdfExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
        ConvertSnapshot(document, MarkdownPdfExportOptions.CreateEffective(options), cancellationToken);

    /// <summary>
    /// Converts with settings that were already copied and validated: an entry point's own snapshot, or a wrapper's nested
    /// Markdown options. The settings are copied again for the call, so one snapshot can serve several conversions.
    /// </summary>
    internal static PdfCore.PdfDocumentConversionResult ConvertSnapshot(MarkdownDocument document, MarkdownPdfExportOptions effective, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(document);

        MarkdownPdfExportOptions operation = effective.Clone();
        operation.CancellationToken = cancellationToken;
        // A file loaded from disk shows its own relative images: they resolve inside the file's folder,
        // while a changed resource policy or an explicit base directory is kept as given.
        if (operation.BaseDirectory == null && document.FilePath != null && operation.IncludeImages) {
            operation.BaseDirectory = Path.GetDirectoryName(document.FilePath);
            PdfCore.PdfResourcePolicy policy = operation.PdfOptions.ResourcePolicy;
            if (operation.RestrictLocalImagesToBaseDirectory && IsDefaultResourcePolicy(policy)) {
                PdfCore.PdfResourcePolicy local = policy.Clone();
                local.AllowLocalFileAccess = true;
                operation.PdfOptions.ResourcePolicy = local;
            }
        }
        PdfCore.PdfDocument pdf = ConvertToPdfDocument(document, operation);
        return new PdfCore.PdfDocumentConversionResult(pdf, operation.Report);
    }

    private static bool IsDefaultResourcePolicy(PdfCore.PdfResourcePolicy policy) {
        PdfCore.PdfResourcePolicy defaults = PdfCore.PdfResourcePolicy.CreateDefault();
        return policy.AllowSystemFontEmbedding == defaults.AllowSystemFontEmbedding
            && policy.AllowDocumentFontEmbedding == defaults.AllowDocumentFontEmbedding
            && policy.AllowLocalFileAccess == defaults.AllowLocalFileAccess
            && policy.AllowRemoteResourceResolution == defaults.AllowRemoteResourceResolution
            && policy.AllowDataUris == defaults.AllowDataUris
            && policy.AllowEmbeddedPackageResources == defaults.AllowEmbeddedPackageResources;
    }

    private static void ApplyMarkdownDefaultFont(PdfCore.PdfDocument pdf, PdfCore.PdfCreateOptions pdfOptions) {
        if (PdfCore.PdfStandardFontMapper.TryMapFontFamily(pdfOptions.FontFamily, out PdfCore.PdfStandardFont font)) {
            pdf.DefaultTextStyle(style => style.Font(PdfCore.PdfStandardFontMapper.GetFontFamily(font)));
        }
    }

    private static IReadOnlyList<IMarkdownBlock> GetPdfTopLevelBlocks(MarkdownDocument document) {
        var (blocks, _) = document.GetBlocksAndHeadingSlugs();
        if (document.DocumentHeader == null) {
            return blocks;
        }

        var withFrontMatter = new List<IMarkdownBlock>(blocks.Count + 1) {
            document.DocumentHeader
        };
        withFrontMatter.AddRange(blocks);
        return withFrontMatter;
    }



















    private static MarkdownPdfStyle ResolveVisualTheme(MarkdownDocument document, MarkdownPdfExportOptions options) {
        MarkdownPdfStyle? explicitTheme = options.Style;
        if (explicitTheme != null) {
            return explicitTheme;
        }

        MarkdownVisualTheme? sharedTheme = options.ThemeSnapshot;
        if (sharedTheme != null) {
            return MarkdownPdfStyle.FromMarkdownTheme(sharedTheme);
        }

        if (options.ThemeFromFrontMatter && document.DocumentHeader != null) {
            string? frontMatterPdfTheme = GetFrontMatterMetadata(document.DocumentHeader, "pdfTheme")
                ?? GetFrontMatterMetadata(document.DocumentHeader, "pdf-theme");
            if (frontMatterPdfTheme != null) {
                if (TryResolveTheme(frontMatterPdfTheme, out MarkdownPdfStyle? theme)) {
                    return theme!;
                }

                AddWarning(options, "unsupported-visual-theme", frontMatterPdfTheme, "The requested Markdown PDF visual theme is not recognized; the configured fallback visual profile is used.");
            }

            string? frontMatterTheme = GetFrontMatterMetadata(document.DocumentHeader, "theme")
                ?? GetFrontMatterMetadata(document.DocumentHeader, "visualTheme")
                ?? GetFrontMatterMetadata(document.DocumentHeader, "visual-theme");
            if (frontMatterTheme != null) {
                if (TryResolveTheme(frontMatterTheme, out MarkdownPdfStyle? theme)) {
                    return theme!;
                }

                AddWarning(options, "unsupported-visual-theme", frontMatterTheme, "The requested Markdown visual theme is not recognized; the configured fallback visual profile is used.");
            }
        }

        // A theme on the PDF options is the opt-in every PDF converter shares; without one the page stays neutral.
        return options.PdfOptions.Theme is { } pdfTheme
            ? MarkdownPdfStyle.FromMarkdownTheme(MarkdownVisualTheme.FromOfficeTheme(pdfTheme))
            : MarkdownPdfStyle.Plain();
    }

    private static bool TryResolveTheme(string themeName, out MarkdownPdfStyle? theme) {
        theme = null;
        if (MarkdownVisualTheme.TryCreate(themeName, out MarkdownVisualTheme? markdownTheme)) {
            theme = MarkdownPdfStyle.FromMarkdownTheme(markdownTheme!);
            return true;
        }
        return false;
    }

    private static void RenderBlocks(PdfCore.PdfDocument pdf, IEnumerable<IMarkdownBlock> blocks, MarkdownDocument document, MarkdownPdfExportOptions options, MarkdownPdfStyle visualTheme, string? skipFirstHeadingTitle = null) {
        bool skippedPromotedHeading = false;
        var materializedBlocks = blocks as IReadOnlyList<IMarkdownBlock> ?? blocks.ToList();
        for (int i = 0; i < materializedBlocks.Count; i++) {
            IMarkdownBlock block = materializedBlocks[i];
            if (!skippedPromotedHeading && skipFirstHeadingTitle != null && block is HeadingBlock heading && heading.Level == 1 && IsSameNormalizedText(heading.Text, skipFirstHeadingTitle)) {
                skippedPromotedHeading = true;
                options.Anchors?.Register(pdf, block);
                continue;
            }

            if (block is HeadingBlock tocTitleHeading &&
                i + 1 < materializedBlocks.Count &&
                materializedBlocks[i + 1] is TocBlock toc &&
                ShouldRenderTocAsPanel(toc) &&
                toc.IncludeTitle &&
                IsSameNormalizedText(tocTitleHeading.Text, toc.Title)) {
                options.Anchors?.Register(pdf, block);
                continue;
            }

            // A lead-in such as "Build and preview:" stays on the page of the code block it introduces.
            if (block is ParagraphBlock leadIn && i + 1 < materializedBlocks.Count &&
                materializedBlocks[i + 1] is CodeBlock or SemanticFencedBlock && EndsWithColon(leadIn.Inlines)) {
                options.Anchors?.Register(pdf, block);
                RenderParagraph(pdf, leadIn.Inlines, options, visualTheme, keepWithNext: true);
                continue;
            }

            RenderBlock(pdf, block, document, options, visualTheme);
        }
    }

    private static void ApplyMetadata(PdfCore.PdfDocument pdf, MarkdownDocument document, MarkdownPdfExportOptions options) {
        PdfCore.PdfDocumentMetadata metadata = options.PdfOptions.Metadata;
        string? title = NormalizeMetadata(metadata.Title);
        string? author = NormalizeMetadata(metadata.Author);
        string? subject = NormalizeMetadata(metadata.Subject);
        string? keywords = NormalizeMetadata(metadata.Keywords);

        if (options.MetadataFromFrontMatter) {
            FrontMatterBlock? frontMatter = document.DocumentHeader;
            if (frontMatter != null) {
                title ??= GetFrontMatterMetadata(frontMatter, "title");
                author ??= GetFrontMatterMetadata(frontMatter, "author");
                subject ??= GetFrontMatterMetadata(frontMatter, "subject") ?? GetFrontMatterMetadata(frontMatter, "description") ?? GetFrontMatterMetadata(frontMatter, "summary");
                keywords ??= GetFrontMatterMetadata(frontMatter, "keywords") ?? GetFrontMatterMetadata(frontMatter, "tags");
            }
        }

        if (title == null && options.TitleFromFirstHeading) {
            title = NormalizeMetadata(document.Blocks.OfType<HeadingBlock>().FirstOrDefault()?.Text);
        }

        if (title != null || author != null || subject != null || keywords != null) {
            pdf.Meta(title, author, subject, keywords);
        }
    }

    private static string? GetFrontMatterMetadata(FrontMatterBlock frontMatter, string key) {
        FrontMatterBlock.Entry? entry = frontMatter.FindEntry(key);
        return entry == null ? null : NormalizeMetadata(FrontMatterBlock.FormatValue(entry.Value));
    }

    private static string? GetPromotedFrontMatterTitle(MarkdownDocument document, MarkdownPdfExportOptions options) {
        if (options.FrontMatterRenderMode != MarkdownPdfFrontMatterRenderMode.DocumentHeader || document.DocumentHeader == null) {
            return null;
        }

        return GetFrontMatterMetadata(document.DocumentHeader, "title");
    }
}
