using OfficeIMO.Html.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Html;

namespace OfficeIMO.Epub.Image;

/// <summary>EPUB image-export entry points backed by OfficeIMO.Html.</summary>
public static partial class EpubImageExportExtensions {
    private static readonly HashSet<string> PackageOmissionDiagnosticCodes =
        new HashSet<string>(StringComparer.Ordinal) {
            "epub.archive.duplicate-path",
            "epub.archive.unsafe-path",
            "epub.chapter.encrypted",
            "epub.chapter.count-limit",
            "epub.chapter.invalid-encoding",
            "epub.chapter.invalid-xhtml",
            "epub.chapter.text-total-limit",
            "epub.chapter.raw-html-total-limit",
            "epub.chapter.size-limit",
            "epub.encryption.resource-missing",
            "epub.encryption.unsupported",
            "epub.manifest.duplicate-id",
            "epub.manifest.invalid-path",
            "epub.resource.count-limit",
            "epub.resource.encrypted",
            "epub.resource.missing",
            "epub.resource.size-limit",
            "epub.resource.total-size-limit",
            "epub.spine.manifest-id-missing",
            "epub.spine.fallback-missing",
            "epub.spine.fallback-cycle",
            "epub.spine.remote-resource",
            "epub.spine.resource-missing",
            "epub.spine.unsupported-media-type"
        };

    // Streams the chapters PageSelector picks, in selector order. Options are the validated snapshot of one call.
    private static void RenderImages(
        EpubDocument source,
        OfficeImageExportConsumer consumer,
        EpubImageExportOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(source);
        IReadOnlyList<EpubChapter> chapters = SelectChapters(source, options);
        var resources = new EpubChapterResources(source, cancellationToken);
        int parallelism = Math.Min(options.MaxDegreeOfParallelism, chapters.Count);
        OfficeImageExportBatchProcessor.Run(
            options,
            (accept, token) => {
                if (parallelism <= 1) {
                    foreach (EpubChapter chapter in chapters) RenderChapter(source, chapter, options, resources, accept, false, token);
                    return;
                }
                // Chapters are separate documents over a read-only package snapshot, so a window of them renders at once.
                // Each chapter's images wait in a buffer until the chapters before it are emitted, which keeps selector order.
                for (int offset = 0; offset < chapters.Count; offset += parallelism) {
                    token.ThrowIfCancellationRequested();
                    var window = new Task<List<OfficeImageExportResult>>[Math.Min(parallelism, chapters.Count - offset)];
                    for (int index = 0; index < window.Length; index++) {
                        EpubChapter chapter = chapters[offset + index];
                        window[index] = Task.Run(() => {
                            var buffer = new List<OfficeImageExportResult>();
                            RenderChapter(source, chapter, options, resources, buffer.Add, true, token);
                            return buffer;
                        }, token);
                    }
                    foreach (List<OfficeImageExportResult> buffer in Task.WhenAll(window).GetAwaiter().GetResult()) {
                        foreach (OfficeImageExportResult result in buffer) accept(result);
                    }
                }
            },
            consumer,
            cancellationToken,
            options.Mode == HtmlRenderMode.Continuous ? chapters.Count : (int?)null);
    }

    private static async Task RenderImagesAsync(
        EpubDocument source,
        OfficeImageExportAsyncConsumer consumer,
        EpubImageExportOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(source);
        IReadOnlyList<EpubChapter> chapters = SelectChapters(source, options);
        var resources = new EpubChapterResources(source, cancellationToken);
        int parallelism = Math.Min(options.MaxDegreeOfParallelism, chapters.Count);
        await OfficeImageExportBatchProcessor.RunAsync(
            options,
            async (accept, token) => {
                if (parallelism <= 1) {
                    foreach (EpubChapter chapter in chapters) {
                        await RenderChapterAsync(source, chapter, options, resources, accept, false, token).ConfigureAwait(false);
                    }
                    return;
                }
                for (int offset = 0; offset < chapters.Count; offset += parallelism) {
                    token.ThrowIfCancellationRequested();
                    var window = new Task<List<OfficeImageExportResult>>[Math.Min(parallelism, chapters.Count - offset)];
                    for (int index = 0; index < window.Length; index++) {
                        EpubChapter chapter = chapters[offset + index];
                        window[index] = Task.Run(async () => {
                            var buffer = new List<OfficeImageExportResult>();
                            await RenderChapterAsync(source, chapter, options, resources, (result, _) => {
                                buffer.Add(result);
                                return Task.CompletedTask;
                            }, true, token).ConfigureAwait(false);
                            return buffer;
                        }, token);
                    }
                    foreach (List<OfficeImageExportResult> buffer in await Task.WhenAll(window).ConfigureAwait(false)) {
                        foreach (OfficeImageExportResult result in buffer) await accept(result, token).ConfigureAwait(false);
                    }
                }
            },
            consumer,
            cancellationToken,
            options.Mode == HtmlRenderMode.Continuous ? chapters.Count : (int?)null).ConfigureAwait(false);
    }

    private static void RenderChapter(EpubDocument source, EpubChapter chapter, EpubImageExportOptions options,
        EpubChapterResources resources, OfficeImageExportConsumer accept, bool parallelChapters, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        EpubChapterRenderPreparation preparation = PrepareChapter(chapter, options, resources, parallelChapters, cancellationToken);
        preparation.Document.RenderImages(
            options.Format,
            result => accept(CompleteResult(result, source, chapter, preparation.Diagnostics, options)),
            preparation.Options,
            cancellationToken);
    }

    private static Task RenderChapterAsync(EpubDocument source, EpubChapter chapter, EpubImageExportOptions options,
        EpubChapterResources resources, OfficeImageExportAsyncConsumer accept, bool parallelChapters, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        EpubChapterRenderPreparation preparation = PrepareChapter(chapter, options, resources, parallelChapters, cancellationToken);
        return preparation.Document.RenderImagesAsync(
            options.Format,
            (result, token) => accept(CompleteResult(result, source, chapter, preparation.Diagnostics, options), token),
            preparation.Options,
            cancellationToken);
    }

    private static IReadOnlyList<EpubChapter> SelectChapters(
        EpubDocument source,
        EpubImageExportOptions options) {
        if (source.Chapters.Count == 0) {
            throw new InvalidOperationException("The EPUB does not contain any extracted chapters.");
        }
        if (options.PageSelector == null) return source.Chapters.ToArray();
        return options.PageSelector.Resolve(source.Chapters.Count, options.MaxOutputs)
            .Select(number => source.Chapters[number - 1])
            .ToArray();
    }

    private static EpubChapterRenderPreparation PrepareChapter(
        EpubChapter chapter,
        EpubImageExportOptions options,
        EpubChapterResources resources,
        bool parallelChapters,
        CancellationToken cancellationToken) {
        EpubImageExportOptions effective = options.Clone();
        // The shared selector was consumed as chapter selection, before per-chapter pagination.
        effective.PageSelector = null;
        // Acceptance policy, loss policy and progress apply once, to the results with the package and chapter diagnostics.
        effective.Policy = new OfficeImageExportPolicy();
        effective.LossPolicy = OfficeLossPolicy.Report;
        effective.Progress = null;
        // Chapters already render side by side; their pages encode one at a time so the total stays within the limit.
        if (parallelChapters) effective.MaxDegreeOfParallelism = 1;
        var diagnostics = new List<OfficeImageExportDiagnostic>();
        if (string.IsNullOrWhiteSpace(chapter.Html)) {
            diagnostics.Add(new OfficeImageExportDiagnostic(
                OfficeImageExportDiagnosticSeverity.Warning,
                "EPUB_IMAGE_RAW_HTML_UNAVAILABLE",
                "Raw chapter HTML was not retained; the extracted chapter text was rendered instead.",
                chapter.Path,
                OfficeConversionLossKind.Approximation));
        }
        if (chapter.Encryption?.RequiresDecryption == true) {
            diagnostics.Add(new OfficeImageExportDiagnostic(
                OfficeImageExportDiagnosticSeverity.Warning,
                "EPUB_IMAGE_CHAPTER_ENCRYPTED",
                "The chapter declares unsupported encryption and may be incomplete.",
                chapter.Path,
                OfficeConversionLossKind.Omission));
        }
        HtmlConversionDocument document = resources.PrepareDocument(chapter, effective, options.IncludeChapterHeadings, cancellationToken);
        return new EpubChapterRenderPreparation(document, effective, diagnostics.AsReadOnly());
    }

    private static OfficeImageExportResult CompleteResult(
        OfficeImageExportResult result,
        EpubDocument source,
        EpubChapter chapter,
        IReadOnlyList<OfficeImageExportDiagnostic> chapterDiagnostics,
        EpubImageExportOptions options) {
        var diagnostics = new List<OfficeImageExportDiagnostic>();
        if (options.IncludePackageDiagnostics) {
            foreach (EpubDiagnostic diagnostic in source.Diagnostics) {
                OfficeImageExportDiagnosticSeverity severity =
                    diagnostic.Severity == EpubDiagnosticSeverity.Error
                        ? OfficeImageExportDiagnosticSeverity.Error
                        : diagnostic.Severity == EpubDiagnosticSeverity.Warning
                            ? OfficeImageExportDiagnosticSeverity.Warning
                            : OfficeImageExportDiagnosticSeverity.Info;
                diagnostics.Add(new OfficeImageExportDiagnostic(
                    severity,
                    "EPUB_IMAGE_" + NormalizeCode(diagnostic.Code),
                    diagnostic.Message,
                    diagnostic.Path,
                    severity == OfficeImageExportDiagnosticSeverity.Error
                        ? OfficeConversionLossKind.Failure
                        : severity == OfficeImageExportDiagnosticSeverity.Warning &&
                          IsPackageOmissionDiagnostic(diagnostic.Code)
                            ? OfficeConversionLossKind.Omission
                            : severity == OfficeImageExportDiagnosticSeverity.Warning
                                ? OfficeConversionLossKind.Approximation
                                : OfficeConversionLossKind.None));
            }
        }
        diagnostics.AddRange(chapterDiagnostics);
        diagnostics.AddRange(result.Diagnostics);
        string name = string.IsNullOrWhiteSpace(chapter.Title)
            ? "Chapter " + chapter.Order
            : chapter.Title!;
        if (options.Mode == HtmlRenderMode.Paged) {
            name += " - " + (result.Name ?? "Page");
        }
        return new OfficeImageExportResult(
            result.Format,
            result.Width,
            result.Height,
            result.Bytes,
            name,
            chapter.Path,
            diagnostics);
    }

    private static bool IsPackageOmissionDiagnostic(string code) {
        return !string.IsNullOrWhiteSpace(code) &&
               PackageOmissionDiagnosticCodes.Contains(code);
    }

    private static string NormalizeCode(string code) {
        if (string.IsNullOrWhiteSpace(code)) return "DIAGNOSTIC";
        var builder = new StringBuilder();
        bool underscore = false;
        foreach (char character in code) {
            char value = char.IsLetterOrDigit(character)
                ? char.ToUpperInvariant(character)
                : '_';
            if (value == '_' && underscore) continue;
            builder.Append(value);
            underscore = value == '_';
        }
        return builder.ToString().Trim('_');
    }

    private sealed class EpubChapterRenderPreparation {
        internal EpubChapterRenderPreparation(
            HtmlConversionDocument document,
            EpubImageExportOptions options,
            IReadOnlyList<OfficeImageExportDiagnostic> diagnostics) {
            Document = document;
            Options = options;
            Diagnostics = diagnostics;
        }

        internal HtmlConversionDocument Document { get; }
        internal EpubImageExportOptions Options { get; }
        internal IReadOnlyList<OfficeImageExportDiagnostic> Diagnostics { get; }
    }
}
