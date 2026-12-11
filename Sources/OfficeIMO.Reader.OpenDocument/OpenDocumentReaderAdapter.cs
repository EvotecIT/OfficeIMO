using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

/// <summary>Native OpenDocument ingestion adapter for <see cref="OfficeDocumentReader"/>.</summary>
internal static partial class OpenDocumentReaderAdapter {
    private const int MaximumTableColumns = 256;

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
        Stream parseStream = ReaderInputLimits.EnsureSeekableReadStream(stream, effective.MaxInputBytes, cancellationToken, out bool ownsStream);
        try {
            ReaderOpenDocumentOptions formatOptions = (openDocumentOptions ?? new ReaderOpenDocumentOptions()).Clone();
            string logicalName = string.IsNullOrWhiteSpace(sourceName) ? "document.odf" : sourceName!.Trim();
            OdfDocument document = LoadSource(parseStream, logicalName, effective, formatOptions, cancellationToken);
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
            return RequireFlatKind(OdfDocument.LoadFlatXml(path, options), flatKind);

        if (IsPackagedExtension(extension)) return OdfDocument.Load(path, options);
        using var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return LoadSource(input, path, readerOptions, formatOptions, token);
    }

    private static OdfDocument LoadSource(Stream input, string sourceName, ReaderOptions readerOptions,
        ReaderOpenDocumentOptions formatOptions, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var options = CreateOpenOptions(readerOptions, formatOptions);
        string extension = Path.GetExtension(sourceName).ToLowerInvariant();
        if (GetFlatKind(extension) is OdfDocumentKind flatKind)
            return RequireFlatKind(OdfDocument.LoadFlatXml(input, options), flatKind);

        return !IsPackagedExtension(extension) && DocumentReaderEngine.HasXmlRoot(input, "document",
            "urn:oasis:names:tc:opendocument:xmlns:office:1.0", readerOptions.DetectionMaxProbeBytes, token)
            ? OdfDocument.LoadFlatXml(input, options)
            : OdfDocument.Load(input, options);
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
        CancellationToken cancellationToken) {
        foreach (ReaderChunk source in ReadUnboundedDocument(document, sourceName, options, formatOptions, new ProjectionBudget(formatOptions.MaxExtractedCharacters), cancellationToken)) {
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
                throw new ReaderResourceLimitException("OpenDocument.MaxOutputChunks", chunking.MaxOutputChunks);
            }
            foreach (ReaderChunk chunk in split.Chunks) {
                chunk.TokenEstimate = ReaderHeuristicTokenCounter.Instance.CountTokens(chunk.Text ?? string.Empty);
                yield return chunk;
            }
        }
    }

    private sealed class ProjectionBudget {
        private readonly long _maximum;
        private long _remaining;
        private const int MaximumTableCells = 100_000;
        private int _remainingCells = MaximumTableCells;

        internal void CheckTableCells(int count) {
            if (count > _remainingCells) throw new ReaderResourceLimitException("OpenDocument.MaxTableCells", MaximumTableCells);
        }

        internal void ReserveTableCells(int count) {
            CheckTableCells(count);
            _remainingCells -= count;
        }

        internal ProjectionBudget(long maximum) {
            if (maximum < 1) throw new ArgumentOutOfRangeException(nameof(ReaderOpenDocumentOptions.MaxExtractedCharacters));
            _remaining = _maximum = maximum;
        }
        internal string ReadParagraph(OdtParagraph paragraph, ref int remainingInCell) {
            int available = (int)Math.Min(_remaining, remainingInCell);
            int remaining = available;
            try {
                string text = OdfTextCodec.Read(paragraph.Element, ref remaining);
                remainingInCell -= available - remaining;
                return Read(text);
            } catch (OfficeInspectionResourceLimitException ex) when (ex.LimitName == nameof(OdfTextCodec.MaximumDecodedCharacters)) {
                if (_remaining < remainingInCell)
                    throw new ReaderResourceLimitException("OpenDocument.MaxExtractedCharacters", _maximum, ex);
                throw OdfTextCodec.Limit(nameof(OdfTextCodec.MaximumDecodedCharacters), OdfTextCodec.MaximumDecodedCharacters);
            }
        }

        internal string Read(string text) {
            if (text.Length > _remaining) throw new ReaderResourceLimitException("OpenDocument.MaxExtractedCharacters", _maximum);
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
        } else if (document is OdpPresentation presentation) {
            foreach (ReaderChunk chunk in ReadPresentation(presentation, sourceName, options, formatOptions, budget, cancellationToken)) yield return chunk;
        } else if (document is OdgDocument drawing) {
            foreach (ReaderChunk chunk in ReadDrawing(drawing, sourceName, options, budget, cancellationToken)) yield return chunk;
        }
    }

    private static OdfLoadOptions CreateOpenOptions(ReaderOptions options, ReaderOpenDocumentOptions formatOptions) {
        var result = new OdfLoadOptions { Password = options.OpenPassword,
            DeferBinaryPayloads = options.Projection == ReaderProjection.TextAndMetadata };
        if (options.MaxInputBytes.HasValue) result.MaxPackageBytes = options.MaxInputBytes.Value;
        if (formatOptions.MaxXmlCharacters.HasValue) result.MaxXmlCharacters = formatOptions.MaxXmlCharacters.Value;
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
