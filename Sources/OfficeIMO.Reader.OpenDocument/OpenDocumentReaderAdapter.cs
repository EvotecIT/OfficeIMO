using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

/// <summary>Native OpenDocument ingestion adapter for <see cref="OfficeDocumentReader"/>.</summary>
internal static partial class OpenDocumentReaderAdapter {
    private const int MaxTableColumns = 256;

    /// <summary>Reads an ODT, ODS, or ODP file and emits format-aligned chunks.</summary>
    public static IEnumerable<ReaderChunk> Read(string path, ReaderOptions? options = null, ReaderOpenDocumentOptions? openDocumentOptions = null,
        CancellationToken cancellationToken = default) => OdfReaderAdmission.Enumerate(() => ReadPathCore(path, options, openDocumentOptions, cancellationToken));

    private static IEnumerable<ReaderChunk> ReadPathCore(string path, ReaderOptions? options, ReaderOpenDocumentOptions? openDocumentOptions,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(path);
        if (!File.Exists(path)) throw new FileNotFoundException($"OpenDocument file '{path}' doesn't exist.", path);
        ReaderOptions effective = options ?? new ReaderOptions();
        ReaderInputLimits.EnforceFileSize(path, effective.MaxInputBytes);
        ReaderOpenDocumentOptions formatOptions = (openDocumentOptions ?? new ReaderOpenDocumentOptions()).Clone();
        OdfDocument document = LoadSource(path, effective, formatOptions, cancellationToken);
        formatOptions = formatOptions.For(document, effective.StrictFormatLimits);
        foreach (ReaderChunk chunk in ReadDocument(document, Path.GetFullPath(path), effective, formatOptions, cancellationToken)) yield return chunk;
    }

    /// <summary>Reads an ODT, ODS, or ODP stream without closing the caller's stream.</summary>
    public static IEnumerable<ReaderChunk> Read(Stream stream, string? sourceName = null, ReaderOptions? options = null, ReaderOpenDocumentOptions? openDocumentOptions = null,
        CancellationToken cancellationToken = default) => OdfReaderAdmission.Enumerate(() => ReadStreamCore(stream, sourceName, options, openDocumentOptions, cancellationToken));

    private static IEnumerable<ReaderChunk> ReadStreamCore(Stream stream, string? sourceName, ReaderOptions? options, ReaderOpenDocumentOptions? openDocumentOptions,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("OpenDocument stream must be readable.", nameof(stream));
        ReaderOptions effective = options ?? new ReaderOptions();
        Stream parseStream = ReaderInputLimits.EnsureSeekableReadStream(stream, effective.MaxInputBytes, out bool ownsStream, cancellationToken);
        try {
            ReaderOpenDocumentOptions formatOptions = (openDocumentOptions ?? new ReaderOpenDocumentOptions()).Clone();
            string logicalName = string.IsNullOrWhiteSpace(sourceName) ? "document.odf" : sourceName!.Trim();
            OdfDocument document = LoadSource(parseStream, logicalName, effective, formatOptions, cancellationToken);
            formatOptions = formatOptions.For(document, effective.StrictFormatLimits);
            foreach (ReaderChunk chunk in ReadDocument(document, logicalName, effective, formatOptions, cancellationToken)) yield return chunk;
        } finally {
            if (ownsStream) parseStream.Dispose();
        }
    }

    private static OdfDocument LoadSource(string path, ReaderOptions readerOptions,
        ReaderOpenDocumentOptions formatOptions, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var options = CreateOpenOptions(readerOptions, formatOptions);
        string extension = Path.GetExtension(path).ToLowerInvariant();
        if (GetFlatKind(extension) is OdfDocumentKind flatKind)
            return RequireFlatKind(OdfDocument.Load(path, options, token), flatKind);

        if (IsPackagedExtension(extension)) return OdfDocument.Load(path, options, token);
        using var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return LoadSource(input, path, readerOptions, formatOptions, token);
    }

    private static OdfDocument LoadSource(Stream input, string sourceName, ReaderOptions readerOptions,
        ReaderOpenDocumentOptions formatOptions, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var options = CreateOpenOptions(readerOptions, formatOptions);
        string extension = Path.GetExtension(sourceName).ToLowerInvariant();
        if (GetFlatKind(extension) is OdfDocumentKind flatKind)
            return RequireFlatKind(OdfDocument.Load(input, options, token), flatKind);

        // Load tells a flat XML document from a package by its content.
        return OdfDocument.Load(input, options, token);
    }

    private static bool IsPackagedExtension(string extension) => extension is ".odt" or ".ods" or ".odp" or ".odg";

    private static OdfDocumentKind? GetFlatKind(string extension) =>
        extension switch {
            ".fodt" => OdfDocumentKind.Text,
            ".fods" => OdfDocumentKind.Spreadsheet,
            ".fodp" => OdfDocumentKind.Presentation,
            ".fodg" => OdfDocumentKind.Graphics,
            _ => null
        };

    private static OdfDocument RequireFlatKind(OdfDocument document, OdfDocumentKind expected) {
        if (document.Kind != expected) {
            throw new InvalidDataException($"Flat OpenDocument content has kind {document.Kind}; the source extension requires {expected}.");
        }
        return document;
    }

    private static IEnumerable<ReaderChunk> ReadDocument(OdfDocument document, string sourceName, ReaderOptions options, ReaderOpenDocumentOptions formatOptions,
        CancellationToken cancellationToken, ProjectionBudget? budget = null) {
        budget ??= new ProjectionBudget(formatOptions);
        foreach (ReaderChunk source in ReadUnboundedDocument(document, sourceName, options, formatOptions, budget, cancellationToken)) {
            int limit = options.MaxChars > 0 ? options.MaxChars : 8000;
            if (Math.Max(source.Text?.Length ?? 0, source.Markdown?.Length ?? 0) <= limit) {
                yield return source;
                continue;
            }
            var chunking = new ReaderHierarchicalChunkingOptions {
                MaxTokens = limit, OverlapTokens = 0, MaxInputChunks = 1,
                IncludeContextInText = false, TokenCounter = CharacterCounter.Instance
            };
            ReaderChunkHierarchyResult split = ReaderHierarchicalChunker.Chunk(new[] { source }, chunking, cancellationToken);
            if (split.Diagnostics.Any(diagnostic => diagnostic.Code == "hierarchical-output-chunk-limit")) {
                throw ReaderLimit.Exceeded("OpenDocument.MaxOutputChunks", chunking.MaxOutputChunks);
            }
            string content = string.IsNullOrWhiteSpace(source.Markdown) ? source.Text ?? string.Empty : source.Markdown!;
            for (int index = 0; index < split.Chunks.Count; index++) {
                ReaderChunk chunk = split.Chunks[index];
                // The parts of a table are cut between rows.
                chunk.ContinuesPreviousChunk = index > 0 && split.Segments[index].TableRowOffset == null
                    && DocumentReaderEngine.IsInsideWord(content, split.Segments[index].StartCharacter);
                chunk.TokenEstimate = ReaderHeuristicTokenCounter.Instance.CountTokens(chunk.Text ?? string.Empty);
                yield return chunk;
            }
        }
    }

    private sealed class ProjectionBudget {
        private readonly long _maximum;
        private long _remaining;
        private const int MaximumTableCells = 1_000_000;
        private int _remainingCells = MaximumTableCells;

        private int _remainingSheetCells;

        internal int RemainingSheetCells => _remainingSheetCells;

        internal void TakeWideSheetHeader(int columns) => _remainingSheetCells = Math.Max(0, _remainingSheetCells - columns);

        internal bool TryTakeSheetRow(int columns) {
            if (_remainingSheetCells < columns) return false;
            _remainingSheetCells -= columns;
            return true;
        }

        internal void CheckTableCells(int count) {
            if (count > _remainingCells) throw ReaderLimit.Exceeded("OpenDocument.MaxTableCells", MaximumTableCells);
        }

        internal void ReserveTableCells(int count) {
            CheckTableCells(count);
            _remainingCells -= count;
        }

        internal ProjectionBudget(ReaderOpenDocumentOptions options) : this(options.MaxExtractedCharacters) => _remainingSheetCells = options.SheetCells;

        internal ProjectionBudget(long maximum) {
            if (maximum < 1) throw new ArgumentOutOfRangeException(nameof(ReaderOpenDocumentOptions.MaxExtractedCharacters));
            _remaining = _maximum = maximum;
        }

        internal void RestoreCharacters() => _remaining = _maximum;

        internal void LimitRemainingCharacters(long remaining) => _remaining = Math.Min(_remaining, remaining);

        internal string ReadParagraph(OdtParagraph paragraph, ref int remainingInCell) {
            // The native ceiling counts source characters, including collapsible whitespace.
            return Read(OdfTextCodec.ReadDisplayed(paragraph.Element, ref remainingInCell));
        }

        internal string Read(string text) {
            if (text.Length > _remaining) throw ReaderLimit.Exceeded("OpenDocument.MaxExtractedCharacters", _maximum);
            _remaining -= text.Length;
            return text;
        }
    }

    private sealed class CharacterCounter : IReaderTokenCounter {
        internal static readonly CharacterCounter Instance = new CharacterCounter();
        public string Id => "officeimo.reader.characters";
        public int CountTokens(string text) => text.Length;
    }

    private static IEnumerable<ReaderChunk> ReadUnboundedDocument(OdfDocument document, string sourceName, ReaderOptions options, ReaderOpenDocumentOptions formatOptions, ProjectionBudget budget,
        CancellationToken cancellationToken) {
        if (document is OdtDocument text) {
            foreach (ReaderChunk chunk in ReadTextDocument(text, sourceName, options, budget, cancellationToken)) yield return chunk;
        } else if (document is OdsDocument spreadsheet) {
            foreach (ReaderChunk chunk in ReadSpreadsheet(spreadsheet, sourceName, options, formatOptions, budget, cancellationToken)) yield return chunk;
        } else if (document is OdpDocument presentation) {
            foreach (ReaderChunk chunk in ReadPresentation(presentation, sourceName, options, formatOptions, budget, cancellationToken)) yield return chunk;
        } else if (document is OdgDocument drawing) {
            foreach (ReaderChunk chunk in ReadDrawing(drawing, sourceName, options, formatOptions.MaxDrawingPages, budget, cancellationToken)) yield return chunk;
        }
    }

    private static OdfLoadOptions CreateOpenOptions(ReaderOptions options, ReaderOpenDocumentOptions formatOptions) {
        var result = new OdfLoadOptions { Password = options.OpenPassword,
            DeferBinaryPayloads = options.Projection == ReaderProjection.TextAndMetadata };
        if (options.MaxInputBytes.HasValue) result.MaxInputBytes = options.MaxInputBytes.Value;
        if (formatOptions.MaxXmlCharacters is long characters) {
            result.MaxXmlCharacters = options.StrictFormatLimits && !formatOptions.HasExplicitXmlLimit
                ? ReaderOptions.SafeXmlCharacters : characters;
        }
        if (options.StrictFormatLimits) {
            result.MaxEntryUncompressedBytes = 128L * 1024 * 1024;
            result.MaxTotalUncompressedBytes = 512L * 1024 * 1024;
        }
        return result;
    }

    private static string BuildId(string sourceName, string kind, int index, int part = 0) {
        string safe = new string(Path.GetFileNameWithoutExtension(sourceName).ToLowerInvariant()
            .Select(character => char.IsLetterOrDigit(character) ? character : '-')
            .ToArray()).Trim('-');
        if (safe.Length == 0) safe = "document";
        return string.Concat("odf-", safe, "-", kind, "-", index.ToString("D4", CultureInfo.InvariantCulture), "-", part.ToString("D3", CultureInfo.InvariantCulture));
    }
}
