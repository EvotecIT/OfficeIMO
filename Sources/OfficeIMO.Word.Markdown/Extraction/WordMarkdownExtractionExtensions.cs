using System.Diagnostics;
using System.Text;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Markdown;

/// <summary>
/// Chunked extraction helpers intended for AI ingestion.
/// </summary>
public static class WordMarkdownExtractionExtensions {
    /// <summary>
    /// Extracts the document as block-aligned Markdown chunks with basic location metadata.
    /// </summary>
    /// <remarks>
    /// This method is dependency-free and deterministic.
    /// <see cref="OfficeOutputOptions.OnReport"/> receives the report once the last chunk has been read,
    /// and <see cref="OfficeLossPolicy.Fail"/> then throws if content was left out.
    /// Chunks are best-effort capped by <see cref="WordMarkdownChunkingOptions.MaxChars"/> and only split between blocks.
    /// </remarks>
    public static IEnumerable<WordMarkdownChunk> ExtractMarkdownChunks(
        this WordDocument document,
        WordMarkdownExportOptions? markdownOptions = null,
        WordMarkdownChunkingOptions? chunking = null,
        string? sourcePath = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        var timer = Stopwatch.StartNew();
        using WordDocument? filled = document.CreateSnapshotWithPropertyFields();
        if (filled != null) document = filled;
        markdownOptions = WordMarkdownExportOptions.CreateEffective(markdownOptions);
        List<WordMarkdownConversionDiagnostic> diagnostics = WordMarkdownConverterExtensions.CollectDiagnostics(markdownOptions);
        using WordDocument? visible = WordToMarkdownConverter.LeaveOutHiddenText(document, markdownOptions);
        if (visible != null) document = visible;
        chunking ??= new WordMarkdownChunkingOptions();

        if (chunking.MaxChars < 256) chunking.MaxChars = 256;

        var converter = new WordToMarkdownConverter();
        var headingStack = new List<(int Level, string Text)>();

        var current = new StringBuilder(capacity: Math.Min(chunking.MaxChars, 16_384));
        int chunkIndex = 0;
        int? firstBlockIndex = null;
        string? firstHeadingPath = null;
        var warnings = new List<string>(capacity: 2);

        int blockIndex = 0;

        // List lookups would otherwise rebuild the style and numbering catalog, and field
        // visibility would rewalk the story, for every paragraph. A scope can't stay open across
        // yield return, where it would leak into the caller's code, so both are built once and
        // made current around each conversion. Like any enumeration, this assumes the document
        // doesn't change meanwhile.
        var conversionState = new ConversionState(document);
        converter.UseWrittenLabels(document, cancellationToken);

        foreach (var section in WordDocumentTraversal.EnumerateSections(document)) {
            cancellationToken.ThrowIfCancellationRequested();

            IReadOnlyList<WordElement> elements = section.Elements;
            if (elements.Count == 0) {
                var combined = new List<WordElement>(section.Paragraphs.Count + section.Tables.Count);
                combined.AddRange(section.Paragraphs);
                combined.AddRange(section.Tables);
                elements = combined;
            }
            elements = WordToMarkdownConverter.ExpandBlockControls(elements, markdownOptions, cancellationToken);
            converter.MarkSeparateTextBoxes(elements);

            var convertedParagraphs = new HashSet<OfficeXmlNode>();
            for (int i = 0; i < elements.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();

                string? blockMarkdown;
                using (conversionState.Enter()) {
                    blockMarkdown = ConvertBlock(elements, i, markdownOptions, converter, headingStack, convertedParagraphs, cancellationToken);
                }

                if (string.IsNullOrWhiteSpace(blockMarkdown)) continue;

                var headingPath = BuildHeadingPath(headingStack);
                AppendBlockOrFlush(
                    chunking,
                    markdownOptions,
                    sourcePath,
                    headingPath,
                    blockMarkdown!,
                    blockIndex,
                    ref chunkIndex,
                    ref firstBlockIndex,
                    ref firstHeadingPath,
                    current,
                    warnings,
                    out var flushed);

                if (flushed != null) yield return flushed;
                blockIndex++;
            }
        }

        // Footnotes as a final block (same as converter, but chunk-aware).
        if (chunking.IncludeFootnotes && (document.Footnotes.Count > 0 || document.Endnotes.Count > 0)) {
            cancellationToken.ThrowIfCancellationRequested();
            var sb = new StringBuilder();
            sb.AppendLine("## Footnotes");
            sb.AppendLine();
            using (conversionState.Enter()) {
                foreach (OfficeIMO.Markdown.IMarkdownBlock note in converter.BuildNotes(document, markdownOptions)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    sb.AppendLine(note.RenderMarkdown());
                }
            }

            var headingPath = BuildHeadingPath(headingStack);
            AppendBlockOrFlush(
                chunking,
                markdownOptions,
                sourcePath,
                headingPath,
                sb.ToString().TrimEnd(),
                blockIndex,
                ref chunkIndex,
                ref firstBlockIndex,
                ref firstHeadingPath,
                current,
                warnings,
                out var flushed);
            if (flushed != null) yield return flushed;
        }

        // Final flush.
        if (current.Length > 0) {
            yield return BuildChunk(
                sourcePath,
                chunkIndex,
                firstBlockIndex,
                firstHeadingPath,
                current.ToString().TrimEnd(),
                warnings.Count > 0 ? warnings.ToArray() : null);
        }
        WordToMarkdownConverter.ReportOmittedComments(document, markdownOptions);
        OfficeConversionReport report = WordMarkdownConverterExtensions.CreateReport(new WordMarkdownConversionReport(diagnostics), "Word", "Markdown", timer.Elapsed);
        markdownOptions.OnReport?.Invoke(report);
        if (markdownOptions.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
    }

    // Converts one section element, or returns null for a run wrapper of a paragraph that an earlier
    // wrapper already converted.
    private static string? ConvertBlock(
        IReadOnlyList<WordElement> elements,
        int i,
        WordMarkdownExportOptions markdownOptions,
        WordToMarkdownConverter converter,
        List<(int Level, string Text)> headingStack,
        HashSet<OfficeXmlNode> convertedParagraphs,
        CancellationToken cancellationToken) {
        var el = elements[i];
        // Track heading path for better chunk metadata (best-effort), whichever way the heading is rendered below.
        if (el is WordParagraph heading && heading.Style.HasValue && !convertedParagraphs.Contains(heading.Node())
            && WordHeadingStyleMapper.GetLevelForHeadingStyle(heading.Style.Value) is > 0 and int level) {
            UpdateHeadingStack(headingStack, level, SafePlainTextFromParagraph(heading, markdownOptions, converter));
        }

        // Text boxes, equations, charts, SmartArt, tables and the other elements with content of their own go through the document converter.
        if (el is not WordParagraph p || p.IsTextBox || p._document.EquationOccurrences(p.Node()).Count > 0 ||
            (!convertedParagraphs.Contains(p.Node()) && WordGraphicText.IsIn(p))) {
            return converter.RenderElement(el, convertedParagraphs, markdownOptions, cancellationToken);
        }

        bool hasRuns = false;
        try {
            hasRuns = p.GetRuns().Any();
        } catch (InvalidOperationException ex) {
            Debug.WriteLine($"GetRuns() failed for paragraph during chunk extraction: {ex.Message}");
            hasRuns = false;
        }

        // Only render once per underlying OpenXml paragraph (see converter logic).
        // Also look ahead to detect checkbox state across wrappers.
        bool paraHasCheckbox = p.IsCheckBox;
        bool paraCheckboxChecked = p.CheckBox?.IsChecked == true;
        int j = i + 1;
        while (j < elements.Count && elements[j] is WordParagraph p2 && p2.Equals(p)) {
            if (p2.IsCheckBox) { paraHasCheckbox = true; paraCheckboxChecked = p2.CheckBox?.IsChecked == true; }
            j++;
        }
        if (hasRuns && !convertedParagraphs.Add(p.Node())) return null;

        return converter.ConvertParagraph(p, markdownOptions, paraHasCheckbox, paraCheckboxChecked);
    }

    private sealed class ConversionState {
        private readonly WordDocument _document;
        private readonly WordListNumberingResolver.StyleCatalog _listNumberingCatalog;
        private readonly WordComplexFieldRunVisibility.ConversionCache _fieldVisibility = new();

        internal ConversionState(WordDocument document) {
            _document = document;
            _listNumberingCatalog = WordDocumentTraversal.CreateListNumberingCatalog(document);
        }

        internal Scope Enter() => new(
            WordDocumentTraversal.UseListNumberingCatalog(_document, _listNumberingCatalog),
            WordComplexFieldRunVisibility.BeginConversionScope(_fieldVisibility));

        internal readonly struct Scope : IDisposable {
            private readonly IDisposable _listNumbering;
            private readonly IDisposable _fieldVisibility;

            internal Scope(IDisposable listNumbering, IDisposable fieldVisibility) {
                _listNumbering = listNumbering;
                _fieldVisibility = fieldVisibility;
            }

            public void Dispose() {
                _fieldVisibility.Dispose();
                _listNumbering.Dispose();
            }
        }
    }

    private static readonly System.Text.RegularExpressions.Regex EmbeddedImageData = new(@"\]\(data:image/[^)\s]*\)",
        System.Text.RegularExpressions.RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    private static void AppendBlockOrFlush(
        WordMarkdownChunkingOptions chunking,
        WordMarkdownExportOptions markdownOptions,
        string? sourcePath,
        string? headingPath,
        string blockMarkdown,
        int blockIndex,
        ref int chunkIndex,
        ref int? firstBlockIndex,
        ref string? firstHeadingPath,
        StringBuilder current,
        List<string> warnings,
        out WordMarkdownChunk? flushed) {
        flushed = null;

        // Add a blank line between blocks.
        string block = blockMarkdown.TrimEnd();
        var blockWarnings = new List<string>();
        if (block.Length > chunking.MaxChars) {
            // Embedded image data would use up the chunk, so it goes before any text does.
            string withoutImages = EmbeddedImageData.Replace(block, "]()");
            if (withoutImages.Length != block.Length) {
                block = withoutImages;
                blockWarnings.Add("The data of an embedded image exceeded MaxChars and was left out.");
            }
        }
        if (block.Length > chunking.MaxChars) {
            // Hard-cap a single pathological block so callers don't accidentally ingest megabytes in one chunk.
            block = block.Substring(0, chunking.MaxChars) + "\n\n<!-- truncated -->";
            blockWarnings.Add("A single block exceeded MaxChars and was truncated.");
        }
        foreach (string warning in blockWarnings) {
            markdownOptions.DiagnosticSink?.Invoke(new WordMarkdownConversionDiagnostic(OfficeDiagnosticCodes.WordToMarkdownWarning,
                warning, OfficeConversionLossKind.Omission, location: "Chunk", format: "Word"));
        }
        int extra = (current.Length == 0 ? 0 : 2) + block.Length;

        if (current.Length > 0 && (current.Length + extra) > chunking.MaxChars) {
            flushed = BuildChunk(
                sourcePath,
                chunkIndex,
                firstBlockIndex,
                firstHeadingPath,
                current.ToString().TrimEnd(),
                warnings.Count > 0 ? warnings.ToArray() : null);
            chunkIndex++;
            current.Clear();
            warnings.Clear();
            firstBlockIndex = null;
            firstHeadingPath = null;
        }

        warnings.AddRange(blockWarnings);
        if (firstBlockIndex == null) {
            firstBlockIndex = blockIndex;
            firstHeadingPath = headingPath;
        }

        if (current.Length > 0) current.AppendLine().AppendLine();
        current.Append(block);
    }

    private static WordMarkdownChunk BuildChunk(
        string? sourcePath,
        int chunkIndex,
        int? firstBlockIndex,
        string? headingPath,
        string markdown,
        string[]? warnings) {
        var id = BuildStableId("word-md", sourcePath, chunkIndex, firstBlockIndex);
        return new WordMarkdownChunk {
            Id = id,
            Location = new WordMarkdownLocation {
                Path = sourcePath,
                BlockIndex = firstBlockIndex,
                HeadingPath = headingPath
            },
            Text = markdown,
            Markdown = markdown,
            Warnings = warnings
        };
    }

    private static string? BuildHeadingPath(List<(int Level, string Text)> stack) {
        if (stack.Count == 0) return null;
        var sb = new StringBuilder();
        for (int i = 0; i < stack.Count; i++) {
            if (i > 0) sb.Append(" > ");
            sb.Append(stack[i].Text);
        }
        var s = sb.ToString().Trim();
        return s.Length == 0 ? null : s;
    }

    private static void UpdateHeadingStack(List<(int Level, string Text)> stack, int level, string text) {
        if (level < 1) return;
        if (string.IsNullOrWhiteSpace(text)) text = $"Heading {level}";

        // Remove any existing headings at this level or deeper, then push.
        for (int i = stack.Count - 1; i >= 0; i--) {
            if (stack[i].Level >= level) stack.RemoveAt(i);
        }
        stack.Add((level, text.Trim()));
    }

    private static string SafePlainTextFromParagraph(WordParagraph paragraph, WordMarkdownExportOptions opt, WordToMarkdownConverter converter) {
        try {
            // Reuse run rendering (may include basic markup, but is good enough for a heading path label).
            var s = converter.RenderRuns(paragraph, opt);
            return string.IsNullOrWhiteSpace(s) ? "Heading" : CollapseWhitespace(s);
        } catch {
            return "Heading";
        }
    }

    private static string CollapseWhitespace(string text) {
        var sb = new StringBuilder(text.Length);
        bool prevWs = false;
        for (int i = 0; i < text.Length; i++) {
            char c = text[i];
            bool ws = char.IsWhiteSpace(c);
            if (ws) {
                if (!prevWs) sb.Append(' ');
                prevWs = true;
            } else {
                sb.Append(c);
                prevWs = false;
            }
        }
        return sb.ToString().Trim();
    }

    private static string BuildStableId(string kind, string? path, int chunkIndex, int? blockIndex) {
        // Keep IDs short, stable and ASCII-only; avoid leaking full paths when caller doesn't provide one.
        var safe = string.IsNullOrWhiteSpace(path) ? "memory" : System.IO.Path.GetFileName(path!.Trim());
        var b = blockIndex.HasValue ? blockIndex.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) : "na";
        return $"{kind}:{safe}:c{chunkIndex}:b{b}";
    }
}
