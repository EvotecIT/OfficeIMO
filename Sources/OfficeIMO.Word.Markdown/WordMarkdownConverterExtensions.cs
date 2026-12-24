using OfficeIMO.Markdown;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Word.Markdown {
    /// <summary>
    /// Extension methods enabling Markdown conversions for <see cref="WordDocument"/> instances.
    /// </summary>
    public static partial class WordMarkdownConverterExtensions {
        private static WordMarkdownExportOptions CreateFileSaveOptions(string markdownPath, WordMarkdownExportOptions? options) {
            WordMarkdownExportOptions effectiveOptions = WordMarkdownExportOptions.CreateEffective(options);
            string markdownFolder = Path.GetDirectoryName(Path.GetFullPath(markdownPath)) ?? Directory.GetCurrentDirectory();
            // A saved Markdown file has a folder next to it, so images are written as files there instead of
            // inflating the text with base64 data URIs. In-memory conversion keeps data URIs.
            // Rename numbers the Markdown file only, so images written beside it could replace another document's.
            if (effectiveOptions.ImageExportMode == OfficeImageExportMode.Auto)
                effectiveOptions.ImageExportMode = effectiveOptions.FileConflict == OfficeFileConflictPolicy.Rename ? OfficeImageExportMode.Embedded : OfficeImageExportMode.Files;
            if (effectiveOptions.ImageExportMode == OfficeImageExportMode.Files) {
                effectiveOptions.ImageFileNamePrefix = Path.GetFileNameWithoutExtension(markdownPath) + "-";
                if (string.IsNullOrEmpty(effectiveOptions.ImageDirectory)) effectiveOptions.ImageDirectory = markdownFolder;
                else effectiveOptions.ImagePathPrefix = WordToMarkdownConverter.EncodeLinkPath(MakeMarkdownRelativePath(markdownFolder, effectiveOptions.ImageDirectory!));
            }

            if (effectiveOptions.VisualFallbackMode != WordMarkdownVisualFallbackMode.SvgFile) {
                return effectiveOptions;
            }

            string markdownDirectory = Path.GetDirectoryName(markdownPath) ?? Directory.GetCurrentDirectory();
            if (string.IsNullOrEmpty(effectiveOptions.VisualFallbackDirectory)) {
                string markdownFileName = Path.GetFileNameWithoutExtension(markdownPath);
                string sidecarDirectoryName = string.IsNullOrEmpty(markdownFileName) ? "assets" : markdownFileName + ".assets";
                effectiveOptions.VisualFallbackDirectory = Path.Combine(markdownDirectory, sidecarDirectoryName);
                if (string.IsNullOrEmpty(effectiveOptions.VisualFallbackPathPrefix)) {
                    effectiveOptions.VisualFallbackPathPrefix = WordToMarkdownConverter.EncodeLinkPath(sidecarDirectoryName);
                }
                return effectiveOptions;
            }

            effectiveOptions.VisualFallbackFileNamePrefix = Path.GetFileNameWithoutExtension(markdownPath) + "-";
            if (string.IsNullOrEmpty(effectiveOptions.VisualFallbackPathPrefix)) {
                effectiveOptions.VisualFallbackPathPrefix = WordToMarkdownConverter.EncodeLinkPath(MakeMarkdownRelativePath(markdownDirectory, effectiveOptions.VisualFallbackDirectory!));
            }

            return effectiveOptions;
        }

        /// <summary>Routes everything a conversion with these settings reports into one list.</summary>
        internal static List<WordMarkdownConversionDiagnostic> CollectDiagnostics(WordMarkdownExportOptions effectiveOptions) {
            var diagnostics = new List<WordMarkdownConversionDiagnostic>();
            var typedMessages = new HashSet<string>(StringComparer.Ordinal);
            Action<WordMarkdownConversionDiagnostic>? callerDiagnostic = effectiveOptions.DiagnosticSink;
            effectiveOptions.DiagnosticSink = diagnostic => {
                diagnostics.Add(diagnostic); typedMessages.Add(diagnostic.Message); callerDiagnostic?.Invoke(diagnostic);
            };
            effectiveOptions.WarningSink = message => {
                if (!typedMessages.Contains(message))
                    diagnostics.Add(new WordMarkdownConversionDiagnostic(
                        OfficeDiagnosticCodes.WordToMarkdownWarning, message, OfficeConversionLossKind.Approximation));
            };
            return diagnostics;
        }

        private static WordToMarkdownResult ConvertToMarkdownResult(
            WordDocument document,
            WordMarkdownExportOptions effectiveOptions,
            CancellationToken cancellationToken = default) {
            List<WordMarkdownConversionDiagnostic> diagnostics = CollectDiagnostics(effectiveOptions);
            MarkdownDocument value = OfficeInvalidFile.Convert(OfficeLimitOwners.Word,
                () => new WordToMarkdownConverter().ConvertToDocument(document, effectiveOptions, cancellationToken));
            return new WordToMarkdownResult(value, new WordMarkdownConversionReport(diagnostics));
        }

        private static string RenderMarkdown(MarkdownDocument document) {
            string markdown = document.ToMarkdown();
            return string.IsNullOrEmpty(markdown)
                ? string.Empty
                : markdown.Replace("\r\n", "\n").TrimEnd('\n');
        }

        private static string MakeMarkdownRelativePath(string baseDirectory, string targetDirectory) {
            try {
                string baseFullPath = Path.GetFullPath(baseDirectory);
                if (!baseFullPath.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal) &&
                    !baseFullPath.EndsWith(Path.AltDirectorySeparatorChar.ToString(), StringComparison.Ordinal)) {
                    baseFullPath += Path.DirectorySeparatorChar;
                }

                string targetFullPath = Path.GetFullPath(targetDirectory);
                var baseUri = new Uri(baseFullPath);
                var targetUri = new Uri(targetFullPath.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                    ? targetFullPath
                    : targetFullPath + Path.DirectorySeparatorChar);
                string relative = Uri.UnescapeDataString(baseUri.MakeRelativeUri(targetUri).ToString());
                return relative.TrimEnd('/').Replace('\\', '/');
            } catch {
                return Path.GetFileName(targetDirectory.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
            }
        }

        /// <summary>Converts Markdown into <paramref name="target"/>, a copy of the template file or a new document.</summary>
        private static MarkdownToWordResult ConvertToWordResult(
            MarkdownDocument markdown,
            MarkdownWordExportOptions effectiveOptions,
            WordDocument? target,
            CancellationToken cancellationToken) {
            if (effectiveOptions.SourceDirectory == null && !string.IsNullOrWhiteSpace(markdown.FilePath)) {
                effectiveOptions.SourceDirectory = Path.GetDirectoryName(markdown.FilePath);
            }
            effectiveOptions.IntoExistingContent = target != null || effectiveOptions.TemplatePath != null;
            var diagnostics = new List<WordMarkdownConversionDiagnostic>();
            Action<WordMarkdownConversionDiagnostic>? callerDiagnostic = effectiveOptions.DiagnosticSink;
            effectiveOptions.DiagnosticSink = diagnostic => {
                diagnostics.Add(diagnostic);
                callerDiagnostic?.Invoke(diagnostic);
            };

            cancellationToken.ThrowIfCancellationRequested();
            WordDocument value;
            if (target != null) {
                value = new MarkdownToWordConverter().ConvertIntoTemplate(markdown, target, effectiveOptions, cancellationToken);
            } else if (effectiveOptions.TemplatePath != null) {
                value = WordDocument.Create(new WordCreateOptions { Template = effectiveOptions.TemplatePath });
                try {
                    new MarkdownToWordConverter().ConvertIntoTemplate(markdown, value, effectiveOptions, cancellationToken);
                } catch {
                    value.Dispose();
                    throw;
                }
            } else {
                value = new MarkdownToWordConverter().Convert(markdown, effectiveOptions, cancellationToken);
            }
            return new MarkdownToWordResult(value, new WordMarkdownConversionReport(diagnostics));
        }
    }
}
