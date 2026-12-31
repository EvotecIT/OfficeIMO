using OfficeIMO.Epub;

namespace OfficeIMO.Reader.Epub;

/// <summary>
/// EPUB ingestion adapter for <see cref="OfficeDocumentReader"/>.
/// </summary>
internal static partial class EpubReaderAdapter {
    /// <summary>
    /// Reads EPUB content from a file path and emits normalized chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(string epubPath, ReaderOptions? readerOptions = null, EpubLoadOptions? epubOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(epubPath);
        if (epubPath.Length == 0) throw new ArgumentException("EPUB path cannot be empty.", nameof(epubPath));
        if (!File.Exists(epubPath)) throw new FileNotFoundException($"EPUB file '{epubPath}' doesn't exist.", epubPath);

        var options = readerOptions ?? new ReaderOptions();
        ReaderInputLimits.EnforceFileSize(epubPath, options.MaxInputBytes);
        var source = ReaderSource.FromPath(epubPath, options.ComputeHashes, cancellationToken).AsContainer();
        var document = EpubDocument.Load(epubPath, CreateStructuredOptions(epubOptions, options.StrictFormatLimits), cancellationToken);
        return ReadDocument(document, source, options, cancellationToken);
    }

    /// <summary>
    /// Reads EPUB content from a stream and emits normalized chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(Stream epubStream, string? sourceName = null, ReaderOptions? readerOptions = null, EpubLoadOptions? epubOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(epubStream);
        if (!epubStream.CanRead) throw new ArgumentException("EPUB stream must be readable.", nameof(epubStream));

        var options = readerOptions ?? new ReaderOptions();
        var parseStream = ReaderInputLimits.EnsureSeekableReadStream(epubStream, options.MaxInputBytes, out var ownsParseStream, cancellationToken);
        ReaderSource source;
        EpubDocument document;
        try {
            source = ReaderSource.FromStream(parseStream, sourceName, "document.epub", options, options.ComputeHashes, cancellationToken).AsContainer();
            document = EpubDocument.Load(parseStream, CreateStructuredOptions(epubOptions, options.StrictFormatLimits), cancellationToken);
        } finally {
            if (ownsParseStream) {
                parseStream.Dispose();
            }
        }

        return ReadDocument(document, source, options, cancellationToken);
    }

    private static IEnumerable<ReaderChunk> ReadDocument(EpubDocument document, ReaderSource source, ReaderOptions options,
        CancellationToken cancellationToken, ReaderInputKind kind = ReaderInputKind.Epub) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(options);

        int maxChars = options.MaxChars > 0 ? options.MaxChars : 8_000;
        var sourcePath = source.Path;
        var fileName = Path.GetFileName(sourcePath);

        int warningIndex = 0;
        foreach (var warning in document.Warnings) {
            cancellationToken.ThrowIfCancellationRequested();
            var warningChunk = source.Enrich(BuildWarningChunk(sourcePath, warning, warningIndex++, kind), options.ComputeHashes);
            ApplyVirtualSourceMetadata(warningChunk, warningChunk.Location.Path, options.ComputeHashes);
            yield return warningChunk;
        }

        int blockIndex = warningIndex;
        foreach (var chapter in document.Chapters) {
            cancellationToken.ThrowIfCancellationRequested();

            if (!string.IsNullOrWhiteSpace(chapter.Html)) {
                IReadOnlyList<ReaderChunk> structuredChunks = ReadStructuredChapter(
                    chapter,
                    source,
                    options,
                    blockIndex,
                    kind,
                    cancellationToken);
                if (structuredChunks.Count > 0) {
                    foreach (ReaderChunk structuredChunk in structuredChunks) {
                        yield return structuredChunk;
                    }
                    blockIndex += structuredChunks.Count;
                    continue;
                }
            }

            int chunkPart = 0;
            foreach ((string piece, bool continues) in SplitText(chapter.Text, maxChars)) {
                cancellationToken.ThrowIfCancellationRequested();

                var chunkId = BuildId(fileName, chapter.Order, chunkPart);
                var wasSplit = chapter.Text.Length > maxChars;

                string? chapterTitle = ChapterTitle(chapter);
                string? displayHeading = string.IsNullOrWhiteSpace(chapterTitle) ? null : chapterTitle!.Trim();
                var location = new ReaderLocation {
                    Path = BuildVirtualPath(sourcePath, chapter.Path),
                    BlockIndex = blockIndex,
                    SourceBlockIndex = chapter.Order > 0 ? chapter.Order - 1 : null,
                    HeadingPath = displayHeading
                };
                ReaderHeadingPath.SetHierarchyPath(
                    location,
                    ReaderHeadingPath.Combine(new[] { chapterTitle }));
                var chunk = source.Enrich(new ReaderChunk {
                    Id = chunkId,
                    Kind = kind,
                    Location = location,
                    Text = piece,
                    Markdown = continues ? piece : BuildMarkdown(ChapterTitle(chapter), piece),
                    ContinuesPreviousChunk = continues,
                    Warnings = wasSplit ? new[] { "Chapter content was split due to MaxChars." } : null
                }, options.ComputeHashes);
                ApplyVirtualSourceMetadata(chunk, chunk.Location.Path, options.ComputeHashes);
                yield return chunk;

                blockIndex++;
                chunkPart++;
            }
            if (chunkPart == 0) {
                yield return BuildEmptyChapterChunk(
                    chapter,
                    source,
                    options,
                    blockIndex,
                    kind,
                    warnings: null);
                blockIndex++;
            }
        }
    }

    private static string BuildMarkdown(string? title, string text) {
        var heading = title;
        if (heading == null) return text;

        var headingTrimmed = heading.Trim();
        if (headingTrimmed.Length == 0) return text;

        return "## " + headingTrimmed + Environment.NewLine + Environment.NewLine + text;
    }

    private static IEnumerable<(string Text, bool Continues)> SplitText(string text, int maxChars) {
        if (string.IsNullOrWhiteSpace(text)) yield break;
        if (text.Length <= maxChars) {
            yield return (text, false);
            yield break;
        }

        int index = 0;
        while (index < text.Length) {
            int take = DocumentReaderEngine.GetAdapterCutLength(text, index, maxChars);
            int end = index + take;

            if (end < text.Length) {
                int split = text.LastIndexOf(' ', end - 1, take);
                if (split > index + 128) {
                    end = split;
                }
            }

            var piece = text.Substring(index, end - index).Trim();
            if (piece.Length > 0) yield return (piece, DocumentReaderEngine.IsInsideWord(text, index));

            index = end;
            while (index < text.Length && char.IsWhiteSpace(text[index])) index++;
        }
    }

    private static string BuildId(string fileName, int chapterOrder, int chunkPart) {
        var safeFile = Sanitize(fileName);
        return string.Concat(
            "epub-",
            safeFile,
            "-ch",
            chapterOrder.ToString("D4", CultureInfo.InvariantCulture),
            "-",
            chunkPart.ToString("D4", CultureInfo.InvariantCulture));
    }

    private static ReaderChunk BuildWarningChunk(string epubPath, string warning, int warningIndex, ReaderInputKind kind) {
        var warningPath = ResolveWarningPath(epubPath, warning);

        return new ReaderChunk {
            Id = $"epub-warning-{warningIndex.ToString("D4", CultureInfo.InvariantCulture)}",
            Kind = kind,
            Location = new ReaderLocation {
                Path = warningPath,
                BlockIndex = warningIndex
            },
            Text = warning,
            Warnings = new[] { warning }
        };
    }

    private static string ResolveWarningPath(string epubPath, string warning) {
        if (string.IsNullOrWhiteSpace(warning)) return epubPath;

        if (warning.Contains("container.xml", StringComparison.OrdinalIgnoreCase)) {
            return BuildVirtualPath(epubPath, "META-INF/container.xml");
        }

        var quotedValue = TryExtractQuotedValue(warning);
        if (IsArchiveRelativePath(quotedValue)) {
            return BuildVirtualPath(epubPath, quotedValue!);
        }

        return epubPath;
    }

    private static string? TryExtractQuotedValue(string text) {
        if (string.IsNullOrEmpty(text)) return null;

        var start = text.IndexOf('\'');
        if (start < 0 || start + 1 >= text.Length) return null;

        var end = text.IndexOf('\'', start + 1);
        if (end <= start + 1) return null;

        return text.Substring(start + 1, end - start - 1).Trim();
    }

    private static bool IsArchiveRelativePath(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return false;
        if (Path.IsPathRooted(value)) return false;

        var normalized = value!.Replace('\\', '/');
        return normalized.IndexOf('/') >= 0 || Path.GetExtension(normalized).Length > 0;
    }

    private static void ApplyVirtualSourceMetadata(ReaderChunk chunk, string? virtualPath, bool computeHashes) {
        ArgumentNullException.ThrowIfNull(chunk);
        if (string.IsNullOrWhiteSpace(virtualPath)) return;

        var effectiveVirtualPath = virtualPath!;
        chunk.Location.Path = effectiveVirtualPath;
        chunk.SourceId = ReaderSource.IdForMember(effectiveVirtualPath);

        if (computeHashes) {
            chunk.ChunkHash = DocumentReaderEngine.ComputeChunkHash(chunk);
        }
    }

    private static string BuildVirtualPath(string epubPath, string chapterPath) {
        if (string.IsNullOrWhiteSpace(chapterPath)) return epubPath;
        return epubPath + "::" + chapterPath.Replace('\\', '/');
    }

    private static string Sanitize(string value) {
        if (string.IsNullOrWhiteSpace(value)) return "document";

        var sb = new StringBuilder(value.Length);
        foreach (var ch in value) {
            if ((ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z') || (ch >= '0' && ch <= '9')) {
                sb.Append(char.ToLowerInvariant(ch));
            } else {
                sb.Append('-');
            }
        }

        return sb.ToString().Trim('-');
    }
}
