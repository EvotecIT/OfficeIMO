using OfficeIMO.Markdown.Html;
using OfficeIMO.Html;

namespace OfficeIMO.Reader.Html;

/// <summary>
/// HTML ingestion adapter for <see cref="OfficeDocumentReader"/>.
/// </summary>
internal static partial class HtmlReaderAdapter {
    /// <summary>
    /// Reads an HTML file and emits normalized chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(string htmlPath, ReaderOptions? readerOptions = null, ReaderHtmlOptions? htmlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(htmlPath);
        if (htmlPath.Length == 0) throw new ArgumentException("HTML path cannot be empty.", nameof(htmlPath));
        if (!File.Exists(htmlPath)) throw new FileNotFoundException($"HTML file '{htmlPath}' doesn't exist.", htmlPath);

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        ReaderInputLimits.EnforceFileSize(htmlPath, effectiveReaderOptions.MaxInputBytes);
        var source = ReaderSource.FromPath(htmlPath, effectiveReaderOptions.ComputeHashes, cancellationToken);

        using var fs = new FileStream(htmlPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        foreach (var chunk in Read(fs, source, effectiveReaderOptions, htmlOptions, cancellationToken)) {
            yield return chunk;
        }
    }

    /// <summary>
    /// Reads an HTML stream and emits normalized chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(Stream htmlStream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderHtmlOptions? htmlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(htmlStream);
        if (!htmlStream.CanRead) throw new ArgumentException("HTML stream must be readable.", nameof(htmlStream));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var source = ReaderSource.FromName(sourceName, "document.html", effectiveReaderOptions);
        foreach (var chunk in Read(htmlStream, source, effectiveReaderOptions, htmlOptions, cancellationToken)) {
            yield return chunk;
        }
    }

    private static IEnumerable<ReaderChunk> Read(Stream htmlStream, ReaderSource source, ReaderOptions effectiveReaderOptions, ReaderHtmlOptions? htmlOptions, CancellationToken cancellationToken) {
        var parseStream = ReaderInputLimits.EnsureSeekableReadStream(htmlStream, effectiveReaderOptions.MaxInputBytes, out var ownsParseStream, cancellationToken);
        try {
            source.Measure(parseStream, effectiveReaderOptions.ComputeHashes, cancellationToken);
            ReaderHtmlOptions effectiveHtmlOptions = ReaderHtmlOptionsCloner.CloneOrDefault(htmlOptions);
            string html = ReadAllText(parseStream, effectiveHtmlOptions.Encoding, source, cancellationToken);
            foreach (var chunk in ReadContent(html, source, effectiveReaderOptions, htmlOptions, cancellationToken)) {
                yield return chunk;
            }
        } finally {
            if (ownsParseStream) {
                parseStream.Dispose();
            }
        }
    }

    /// <summary>
    /// Reads an HTML string and emits normalized chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> ReadContent(string html, string sourceName = "document.html", ReaderOptions? readerOptions = null, ReaderHtmlOptions? htmlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(html);
        ArgumentNullException.ThrowIfNull(sourceName);

        var effective = readerOptions ?? new ReaderOptions();
        var source = BuildSourceFromHtml(sourceName, html, effective);

        foreach (var chunk in ReadContent(html, source, effective, htmlOptions, cancellationToken)) {
            yield return chunk;
        }
    }

    internal static IEnumerable<ReaderChunk> ReadContent(string html, ReaderSource source, ReaderOptions effective, ReaderHtmlOptions? htmlOptions, CancellationToken cancellationToken) {
        var effectiveHtmlOptions = ReaderHtmlOptionsCloner.CloneOrDefault(htmlOptions);
        HtmlConversionDocument conversionDocument = ParseConversionDocument(
            html,
            effectiveHtmlOptions,
            effective.StrictFormatLimits,
            effectiveHtmlOptions.HtmlToMarkdownOptions?.BaseUri,
            cancellationToken);
        string markdown = conversionDocument.ToMarkdown(effectiveHtmlOptions.HtmlToMarkdownOptions, cancellationToken).ToMarkdown(effectiveHtmlOptions.HtmlToMarkdownOptions?.Output);

        return ChunkMarkdown(markdown, source, effective, effectiveHtmlOptions, cancellationToken);
    }

    private static IEnumerable<ReaderChunk> ChunkMarkdown(string markdown, ReaderSource source,
        ReaderOptions effective, ReaderHtmlOptions effectiveHtmlOptions, CancellationToken cancellationToken) {
        markdown = ShortenPictureData(markdown);
        int maxChars = effective.MaxChars > 0 ? effective.MaxChars : 8_000;
        string logicalSourceName = source.Path;
        if (string.IsNullOrWhiteSpace(markdown)) {
            yield return source.Enrich(BuildWarningChunk(logicalSourceName, "html-warning-0000", "HTML content produced no markdown text."), effective.ComputeHashes);
            yield break;
        }

        var parts = SplitMarkdown(
            markdown,
            maxChars,
            chunkByHeadings: effectiveHtmlOptions.ChunkByHeadings,
            cancellationToken);
        var sourceTables = DocumentReaderEngine.ExtractMarkdownTables(markdown, effective, cancellationToken);

        int chunkIndex = 0;
        int tableIndex = 0;
        foreach (var part in parts) {
            cancellationToken.ThrowIfCancellationRequested();
            // A table belongs to the part that its first line is in.
            int? nextStartLine = chunkIndex + 1 < parts.Count ? parts[chunkIndex + 1].StartLine : null;
            var tables = new List<ReaderTable>();
            while (tableIndex < sourceTables.Count && (nextStartLine == null || sourceTables[tableIndex].Location!.StartLine < nextStartLine
                || sourceTables[tableIndex].Location!.StartLine == part.StartLine)) {
                tables.Add(sourceTables[tableIndex++]);
            }

            var location = new ReaderLocation {
                Path = logicalSourceName,
                BlockIndex = chunkIndex,
                StartLine = part.StartLine,
                HeadingPath = part.HeadingPath
            };
            ReaderHeadingPath.SetHierarchyPath(location, part.HierarchyHeadingPath);
            yield return source.Enrich(new ReaderChunk {
                Id = string.Concat("html-", chunkIndex.ToString("D4", CultureInfo.InvariantCulture)),
                Kind = ReaderInputKind.Html,
                Location = location,
                Text = part.Text,
                Markdown = part.Text,
                ContinuesPreviousChunk = part.Continues,
                Tables = tables.Count > 0 ? tables : null,
                Warnings = chunkIndex == 0 && source.Warning is { } warning ? new[] { warning }.Concat(part.Warnings ?? Array.Empty<string>()).ToArray() : part.Warnings
            }, effective.ComputeHashes);

            chunkIndex++;
        }
    }

    private static HtmlLoadOptions CreateConversionOptions(ReaderHtmlOptions options, bool strict, Uri? projectionBaseUri) {
        HtmlLoadOptions conversionOptions = options.LoadOptions?.Clone()
            ?? (strict ? HtmlLoadOptions.UntrustedDefaults : new HtmlLoadOptions());
        conversionOptions.BodyContentsOnly = false;
        conversionOptions.IncludeNormalizedHtml = false;
        if (projectionBaseUri != null) conversionOptions.BaseUri = projectionBaseUri;

        int? projectionLimit = options.HtmlToMarkdownOptions?.MaxInputCharacters;
        if (projectionLimit.HasValue &&
            (!conversionOptions.Limits.MaxInputCharacters.HasValue || conversionOptions.Limits.MaxInputCharacters.Value > projectionLimit.Value)) {
            conversionOptions.Limits.MaxInputCharacters = projectionLimit;
        }

        return conversionOptions;
    }

    private static HtmlConversionDocument ParseConversionDocument(string html, ReaderHtmlOptions options, bool strict, Uri? projectionBaseUri, CancellationToken cancellationToken) {
        try {
            return HtmlConversionDocument.Parse(html, CreateConversionOptions(options, strict, projectionBaseUri), cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Html &&
            exception.Code == HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded
            && options.HtmlToMarkdownOptions?.MaxInputCharacters.HasValue == true) {
            // The shared parser enforces the Markdown limit earlier; the failure keeps the name of the Markdown option.
            throw new OfficeLimitExceededException("markdown", "MaxInputCharacters", exception.Limit, exception.Actual,
                "Input exceeds MaxInputCharacters (" + exception.Limit + ").", exception);
        }
    }

    private static IReadOnlyList<MarkdownPart> SplitMarkdown(string markdown, int maxChars, bool chunkByHeadings, CancellationToken cancellationToken) {
        if (string.IsNullOrWhiteSpace(markdown)) return Array.Empty<MarkdownPart>();

        var normalized = markdown
            .Replace("\r\n", "\n")
            .Replace('\r', '\n');
        var lines = normalized.Split('\n');

        var parts = new List<MarkdownPart>(capacity: Math.Max(1, lines.Length / 16));
        var headingStack = new List<(int Level, string Text)>();
        var currentText = new StringBuilder(Math.Min(maxChars, 4 * 1024));
        var currentWarnings = new List<string>(2);
        int currentStartLine = 1;
        string? currentHeadingPath = null;
        string? currentHierarchyHeadingPath = null;

        bool continues = false;
        var fence = new ReaderMarkdownFence();

        void FlushCurrent(bool insideLine = false) {
            if (currentText.Length == 0) return;

            var text = insideLine ? currentText.ToString() : currentText.ToString().TrimEnd();
            if (text.Length > 0) {
                parts.Add(new MarkdownPart(
                    text,
                    currentStartLine,
                    currentHeadingPath,
                    currentHierarchyHeadingPath,
                    currentWarnings.Count == 0 ? null : currentWarnings.ToArray(),
                    continues));
            }
            continues = insideLine;

            currentText.Clear();
            currentWarnings.Clear();
        }

        for (int i = 0; i < lines.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();

            var line = lines[i];
            int lineNo = i + 1;

            int headingLevel = 0;
            string headingText = string.Empty;
            bool isHeading = false;
            if (!fence.Contains(line) && chunkByHeadings) {
                isHeading = TryParseAtxHeading(line, out headingLevel, out headingText);
            }

            if (isHeading && currentText.Length > 0) {
                FlushCurrent();
            }

            if (isHeading) {
                UpdateHeadingStack(headingStack, headingLevel, headingText);
            }

            if (currentText.Length == 0) {
                currentStartLine = lineNo;
                currentHeadingPath = chunkByHeadings ? BuildHeadingPath(headingStack) : null;
                currentHierarchyHeadingPath = chunkByHeadings ? BuildHierarchyHeadingPath(headingStack) : null;
            }

            if (line.Length > maxChars) {
                if (currentText.Length > 0) {
                    AddSplitWarning(currentWarnings);
                    FlushCurrent();
                }

                int segmentIndex = 0;
                while (segmentIndex < line.Length) {
                    if (currentText.Length == 0) {
                        currentStartLine = lineNo;
                        currentHeadingPath = chunkByHeadings ? BuildHeadingPath(headingStack) : null;
                        currentHierarchyHeadingPath = chunkByHeadings ? BuildHierarchyHeadingPath(headingStack) : null;
                    }

                    int take = DocumentReaderEngine.GetAdapterCutLength(line, segmentIndex, maxChars);
                    currentText.Append(line, segmentIndex, take);
                    segmentIndex += take;
                    AddSplitWarning(currentWarnings);

                    if (segmentIndex < line.Length) {
                        FlushCurrent(insideLine: true);
                    }
                }

                continue;
            }

            if (WouldExceed(maxChars, currentText, line)) {
                AddSplitWarning(currentWarnings);
                FlushCurrent();
                currentStartLine = lineNo;
                currentHeadingPath = chunkByHeadings ? BuildHeadingPath(headingStack) : null;
                currentHierarchyHeadingPath = chunkByHeadings ? BuildHierarchyHeadingPath(headingStack) : null;
            }

            AppendLine(currentText, line);
        }

        FlushCurrent();
        return parts;
    }

    private static string ReadAllText(Stream stream, Encoding? explicitEncoding, ReaderSource source, CancellationToken cancellationToken) {
        var sb = new StringBuilder();
        var buffer = new char[16 * 1024];
        Stream input = HtmlTextEncodingResolver.Default.PrepareHtmlStream(stream, explicitEncoding, out Encoding encoding);
        if (stream.CanSeek) stream.Position = 0;
        if (explicitEncoding == null && stream.CanSeek && GuessEncoding(stream, cancellationToken) is { } guessed) {
            encoding = guessed;
            source.Warning = ReaderTextEncodingGuess.Describe(guessed, "ReaderHtmlOptions.Encoding");
        }
        using var reader = new StreamReader(input, encoding, detectEncodingFromByteOrderMarks: explicitEncoding == null, bufferSize: 16 * 1024, leaveOpen: true);

        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            var read = reader.Read(buffer, 0, buffer.Length);
            if (read <= 0) break;
            sb.Append(buffer, 0, read);
        }

        return sb.ToString();
    }

    /// <summary>Names the encoding of a page that declares none and is not UTF-8. Browsers read all of them as Windows-1252.</summary>
    private static Encoding? GuessEncoding(Stream stream, CancellationToken cancellationToken) {
        var bytes = new byte[(int)Math.Min(ReaderTextEncodingGuess.ProbeBytes, stream.Length)];
        int count = 0;
        for (int read; count < bytes.Length && (read = stream.Read(bytes, count, bytes.Length - count)) > 0;) count += read;
        stream.Position = 0;
        return HtmlTextEncodingResolver.Default.DeclaresHtmlEncoding(bytes, count) ? null
            : ReaderTextEncodingGuess.Guess(stream, cancellationToken);
    }

    private static ReaderChunk BuildWarningChunk(string sourceName, string id, string warning) {
        return new ReaderChunk {
            Id = id,
            Kind = ReaderInputKind.Html,
            Location = new ReaderLocation {
                Path = sourceName,
                BlockIndex = 0
            },
            Text = warning,
            Warnings = new[] { warning }
        };
    }

    private static bool TryParseAtxHeading(string line, out int level, out string text) {
        level = 0;
        text = string.Empty;
        if (line == null) return false;

        int i = 0;
        while (i < line.Length && line[i] == '#') i++;
        if (i < 1 || i > 6) return false;
        if (i >= line.Length) return false;
        if (line[i] != ' ' && line[i] != '\t') return false;

        level = i;
        text = line.Substring(i).Trim();
        text = text.Replace("\\\\", "\\");
        if (text.Length == 0) text = "Heading " + level.ToString(CultureInfo.InvariantCulture);
        return true;
    }

    private static void UpdateHeadingStack(List<(int Level, string Text)> stack, int level, string text) {
        if (level < 1) return;
        if (string.IsNullOrWhiteSpace(text)) text = "Heading " + level.ToString(CultureInfo.InvariantCulture);

        for (int i = stack.Count - 1; i >= 0; i--) {
            if (stack[i].Level >= level) stack.RemoveAt(i);
        }
        stack.Add((level, CollapseWhitespace(text)));
    }

    private static string? BuildHeadingPath(List<(int Level, string Text)> stack) {
        string[] values = stack
            .Select(static heading => heading.Text.Trim())
            .Where(static heading => heading.Length > 0)
            .ToArray();
        return values.Length == 0 ? null : string.Join(" > ", values);
    }

    private static string? BuildHierarchyHeadingPath(List<(int Level, string Text)> stack) {
        return ReaderHeadingPath.Combine(stack.Select(static heading => heading.Text));
    }

    private static bool WouldExceed(int maxChars, StringBuilder current, string nextLine) {
        int nextLength = nextLine?.Length ?? 0;
        int extra = (current.Length == 0 ? 0 : 1) + nextLength;
        return current.Length > 0 && (current.Length + extra) > maxChars;
    }

    private static void AppendLine(StringBuilder builder, string line) {
        if (builder.Length > 0) builder.AppendLine();
        builder.Append(line ?? string.Empty);
    }

    private static void AddSplitWarning(List<string> warnings) {
        const string splitWarning = "HTML content was split due to MaxChars.";
        for (int i = 0; i < warnings.Count; i++) {
            if (string.Equals(warnings[i], splitWarning, StringComparison.Ordinal)) {
                return;
            }
        }

        warnings.Add(splitWarning);
    }

    private static string CollapseWhitespace(string value) {
        if (string.IsNullOrEmpty(value)) return string.Empty;

        var sb = new StringBuilder(value.Length);
        bool previousWhitespace = false;
        for (int i = 0; i < value.Length; i++) {
            var ch = value[i];
            bool isWhitespace = char.IsWhiteSpace(ch);
            if (isWhitespace) {
                if (!previousWhitespace) sb.Append(' ');
                previousWhitespace = true;
            } else {
                sb.Append(ch);
                previousWhitespace = false;
            }
        }

        return sb.ToString().Trim();
    }

    private static ReaderSource BuildSourceFromHtml(string sourceName, string html, ReaderOptions options) {
        ReaderSource source = ReaderSource.FromName(sourceName, "document.html", options);
        source.Length = Encoding.UTF8.GetByteCount(html);
        source.SourceHash = options.ComputeHashes ? OfficeDocumentAssetHash.ComputeSha256Hex(html) : null;
        return source;
    }

    private sealed class MarkdownPart {
        public MarkdownPart(string text, int startLine, string? headingPath, string? hierarchyHeadingPath, IReadOnlyList<string>? warnings, bool continues) {
            Text = text;
            StartLine = startLine;
            HeadingPath = headingPath;
            HierarchyHeadingPath = hierarchyHeadingPath;
            Warnings = warnings;
            Continues = continues;
        }

        public string Text { get; }
        public int StartLine { get; }
        public string? HeadingPath { get; }
        public string? HierarchyHeadingPath { get; }
        public IReadOnlyList<string>? Warnings { get; }
        /// <summary>Whether the previous part was cut inside a line and this one goes on with it.</summary>
        public bool Continues { get; }
    }
}
