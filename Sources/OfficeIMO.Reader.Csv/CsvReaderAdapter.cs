using OfficeIMO.Csv;

namespace OfficeIMO.Reader.Csv;

/// <summary>
/// CSV/TSV ingestion helpers for <see cref="OfficeDocumentReader"/>.
/// </summary>
internal static class CsvReaderAdapter {
    /// <summary>
    /// Reads CSV/TSV content from a path with table-aware chunking.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(string path, ReaderOptions? readerOptions = null, ReaderCsvOptions? csvOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (path.Length == 0) throw new ArgumentException("Path cannot be empty.", nameof(path));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        ReaderInputLimits.EnforceFileSize(path, effectiveReaderOptions.MaxInputBytes);

        var source = ReaderSource.FromPath(path, effectiveReaderOptions.ComputeHashes, cancellationToken);
        var options = Normalize(csvOptions);
        var extension = GetNormalizedExtension(path);

        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, FileOptions.SequentialScan);
        foreach (var chunk in ReadDecoded(stream, source, extension == ".tsv", options, effectiveReaderOptions, cancellationToken)) {
            yield return chunk;
        }
    }

    // Honours ReaderOptions.TextEncoding for BOM-less legacy CSV, such as Shift-JIS or Windows-1250 exports from Excel.
    private static IEnumerable<ReaderChunk> ReadDecoded(Stream stream, ReaderSource source, bool isTsv,
        ReaderCsvOptions options, ReaderOptions readerOptions, CancellationToken cancellationToken) {
        var decoding = new ReaderTextDecoding();
        using var textReader = decoding.Open(stream, readerOptions, cancellationToken);
        var records = CsvDocument.ReadRecords(textReader, CreateCsvReaderOptions(isTsv, options.Delimiter, cancellationToken));
        // The warning goes out as soon as a replacement has happened, ahead of the chunk that holds it, so a consumer
        // that stops after the first chunks still sees it.
        bool warned = false;
        bool guessReported = false;
        foreach (var chunk in ReadCsvRecords(records, source, options, readerOptions.ComputeHashes, cancellationToken)) {
            if (!guessReported && decoding.GuessWarning is { } guess) {
                guessReported = true;
                yield return source.Enrich(BuildWarningChunk(source.Path, "csv-warning-encoding-guess", guess), readerOptions.ComputeHashes);
            }
            if (!warned && decoding.InvalidSequences > 0) {
                warned = true;
                yield return BuildEncodingWarning(source, readerOptions);
            }
            yield return chunk;
        }
        if (!warned && decoding.InvalidSequences > 0) yield return BuildEncodingWarning(source, readerOptions);
    }

    private static ReaderChunk BuildEncodingWarning(ReaderSource source, ReaderOptions readerOptions) =>
        source.Enrich(BuildWarningChunk(source.Path, "csv-warning-encoding",
            "CSV input contained byte sequences that are invalid for the selected text encoding; they were replaced with U+FFFD. " +
            "Set ReaderOptions.TextEncoding for legacy code-page files."), readerOptions.ComputeHashes);

    /// <summary>
    /// Reads CSV/TSV content from a stream with table-aware chunking.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(Stream stream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderCsvOptions? csvOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var options = Normalize(csvOptions);
        var extension = GetNormalizedExtension(sourceName);

        var parseStream = ReaderInputLimits.EnsureSeekableReadStream(
            stream,
            effectiveReaderOptions.MaxInputBytes,
            out var ownsParseStream,
            cancellationToken);

        try {
            var isTsv = extension == ".tsv";
            var source = ReaderSource.FromStream(parseStream, sourceName, isTsv ? "document.tsv" : "document.csv", effectiveReaderOptions,
                effectiveReaderOptions.ComputeHashes, cancellationToken);
            foreach (var chunk in ReadDecoded(parseStream, source, isTsv, options, effectiveReaderOptions, cancellationToken)) {
                yield return chunk;
            }
        } finally {
            if (ownsParseStream) {
                parseStream.Dispose();
            }
        }
    }

    // TSV follows the IANA rule (quotes are data, one record per line); ragged rows stay readable.
    private static CsvLoadOptions CreateCsvReaderOptions(bool tsv, char? delimiter, CancellationToken cancellationToken) {
        CsvLoadOptions options = tsv ? CsvProfiles.CreateLoadOptions(CsvProfile.Tsv) : new CsvLoadOptions();
        options.CancellationToken = cancellationToken;
        options.DetectDelimiter = !tsv && !delimiter.HasValue;
        if (delimiter.HasValue) options.Delimiter = delimiter.Value;
        options.Parsing.RecoverStrayQuotes = !tsv;
        options.HasHeaderRow = false;
        options.SkipCommentRowsBeforeHeader = false;
        options.SkipCommentRows = false;
        options.RecognizeW3CFieldsHeader = false;
        options.GenerateMissingHeaderNames = false;
        options.ColumnCountMismatchPolicy = CsvColumnCountMismatchPolicy.PadMissingFieldsAndIgnoreExtraFields;
        return options;
    }

    private static IEnumerable<ReaderChunk> ReadCsvRecords(IEnumerable<IReadOnlyList<string>> records, ReaderSource source, ReaderCsvOptions options, bool computeHashes, CancellationToken cancellationToken) {
        var sourcePath = source.Path;
        string[]? headers = null;

        var rows = new List<IReadOnlyList<string>>(capacity: options.ChunkRows);
        int chunkIndex = 0;
        int rowIndex = 0;

        foreach (var record in records) {
            cancellationToken.ThrowIfCancellationRequested();
            if (record.Count > options.MaxColumns) {
                throw ReaderLimit.Document("MaxColumns", options.MaxColumns, $"CSV record contains {record.Count} columns, exceeding the configured limit of {options.MaxColumns}.");
            }

            var values = record.Select(static value => value ?? string.Empty).ToArray();
            if (headers == null && options.HasHeaderRow) {
                headers = values;
                continue;
            }

            rows.Add(values);
            rowIndex++;

            if (rows.Count >= options.ChunkRows) {
                headers ??= GenerateDefaultHeaders(rows);
                yield return source.Enrich(BuildCsvChunk(sourcePath, headers, options.HasHeaderRow, rows, chunkIndex, rowIndex - rows.Count, options.IncludeMarkdown), computeHashes);
                rows = new List<IReadOnlyList<string>>(capacity: options.ChunkRows);
                chunkIndex++;
            }
        }

        if (rows.Count > 0) {
            headers ??= GenerateDefaultHeaders(rows);
            yield return source.Enrich(BuildCsvChunk(sourcePath, headers, options.HasHeaderRow, rows, chunkIndex, rowIndex - rows.Count, options.IncludeMarkdown), computeHashes);
            yield break;
        }

        if (rowIndex == 0) {
            if (headers != null) {
                yield return source.Enrich(BuildCsvChunk(
                        sourcePath,
                        headers,
                        hasHeaderRow: true,
                        Array.Empty<IReadOnlyList<string>>(),
                        chunkIndex,
                        sourceRowStart: 0,
                        includeMarkdown: options.IncludeMarkdown), computeHashes);
            } else {
                yield return source.Enrich(BuildWarningChunk(sourcePath, "csv-warning-0000", "CSV content produced no rows."), computeHashes);
            }
        }
    }

    private static string[] GenerateDefaultHeaders(IReadOnlyList<IReadOnlyList<string>> rows) {
        var maxColumns = rows.Count == 0 ? 1 : rows.Max(static row => row.Count);
        var headers = new string[maxColumns];
        for (int i = 0; i < headers.Length; i++) {
            headers[i] = "Column" + (i + 1).ToString(CultureInfo.InvariantCulture);
        }

        return headers;
    }

    private static ReaderChunk BuildCsvChunk(
        string path,
        IReadOnlyList<string> headers,
        bool hasHeaderRow,
        IReadOnlyList<IReadOnlyList<string>> rows,
        int chunkIndex,
        int sourceRowStart,
        bool includeMarkdown) {
        var effectiveHeaders = ExpandHeaders(headers, rows);
        var normalizedRows = NormalizeRows(rows, effectiveHeaders.Length);
        var table = new ReaderTable {
            Title = Path.GetFileName(path),
            Columns = effectiveHeaders,
            GeneratedColumns = ReaderTable.FindGeneratedColumns(effectiveHeaders,
                column => hasHeaderRow && column < headers.Count && !string.IsNullOrWhiteSpace(headers[column])),
            ColumnProfiles = ReaderTableProfiler.CreateProfiles(effectiveHeaders, normalizedRows),
            Rows = normalizedRows,
            TotalRowCount = normalizedRows.Count,
            Truncated = false
        };

        return new ReaderChunk {
            Id = "csv-" + chunkIndex.ToString("D4", CultureInfo.InvariantCulture),
            Kind = ReaderInputKind.Csv,
            Location = new ReaderLocation {
                Path = path,
                BlockIndex = chunkIndex,
                SourceBlockIndex = sourceRowStart
            },
            Text = BuildPlain(effectiveHeaders, normalizedRows),
            Markdown = includeMarkdown ? BuildMarkdown(effectiveHeaders, normalizedRows) : null,
            Tables = new[] { table }
        };
    }

    private static ReaderChunk BuildWarningChunk(string path, string id, string warning) {
        return new ReaderChunk {
            Id = id,
            Kind = ReaderInputKind.Csv,
            Location = new ReaderLocation {
                Path = path,
                BlockIndex = 0
            },
            Text = warning,
            Warnings = new[] { warning }
        };
    }

    private static string[] ExpandHeaders(IReadOnlyList<string> headers, IReadOnlyList<IReadOnlyList<string>> rows) {
        int maxColumns = headers.Count;
        foreach (var row in rows) {
            if (row.Count > maxColumns) {
                maxColumns = row.Count;
            }
        }

        var expanded = new string[maxColumns];
        for (int i = 0; i < maxColumns; i++) {
            if (i < headers.Count && !string.IsNullOrWhiteSpace(headers[i])) {
                expanded[i] = headers[i].Trim();
            } else {
                expanded[i] = "Column" + (i + 1).ToString(CultureInfo.InvariantCulture);
            }
        }

        EnsureUniqueHeaders(expanded);
        return expanded;
    }

    private static IReadOnlyList<IReadOnlyList<string>> NormalizeRows(IReadOnlyList<IReadOnlyList<string>> rows, int columnCount) {
        var normalized = new IReadOnlyList<string>[rows.Count];
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            var row = rows[rowIndex];
            if (row.Count == columnCount) {
                normalized[rowIndex] = row.ToArray();
                continue;
            }

            var values = new string[columnCount];
            for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
                values[columnIndex] = columnIndex < row.Count ? row[columnIndex] ?? string.Empty : string.Empty;
            }

            normalized[rowIndex] = values;
        }

        return normalized;
    }

    private static void EnsureUniqueHeaders(string[] headers) {
        var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < headers.Length; i++) {
            var original = string.IsNullOrWhiteSpace(headers[i])
                ? "Column" + (i + 1).ToString(CultureInfo.InvariantCulture)
                : headers[i];

            if (!seen.ContainsKey(original)) {
                seen[original] = 1;
            } else {
                var suffix = seen[original] + 1;
                string candidate;
                do {
                    candidate = original + "_" + suffix.ToString(CultureInfo.InvariantCulture);
                    suffix++;
                } while (seen.ContainsKey(candidate));

                seen[original] = suffix - 1;
                headers[i] = candidate;
                seen[candidate] = 1;
                continue;
            }

            headers[i] = original;
        }
    }

    private static string BuildPlain(IReadOnlyList<string> headers, IReadOnlyList<IReadOnlyList<string>> rows) {
        var sb = new StringBuilder();
        sb.AppendLine(string.Join(" | ", headers));
        foreach (var row in rows) {
            sb.AppendLine(string.Join(" | ", row));
        }

        return sb.ToString().TrimEnd();
    }

    private static string BuildMarkdown(IReadOnlyList<string> headers, IReadOnlyList<IReadOnlyList<string>> rows) =>
        ReaderMarkdownTableWriter.Write(headers, rows, ReaderMarkdownTableWriter.CellStyle.Csv);

    private static ReaderCsvOptions Normalize(ReaderCsvOptions? options) {
        var source = options ?? new ReaderCsvOptions();

        var normalized = new ReaderCsvOptions {
            Delimiter = source.Delimiter,
            MaxColumns = source.MaxColumns,
            ChunkRows = source.ChunkRows,
            HasHeaderRow = source.HasHeaderRow,
            IncludeMarkdown = source.IncludeMarkdown
        };

        if (normalized.ChunkRows < 1) {
            normalized.ChunkRows = 1;
        }

        if (normalized.MaxColumns < 1) {
            throw new ArgumentOutOfRangeException(nameof(ReaderCsvOptions.MaxColumns), normalized.MaxColumns, "CSV column limit must be greater than zero.");
        }

        return normalized;
    }

    private static string GetNormalizedExtension(string? sourceName) {
        var ext = Path.GetExtension((sourceName ?? string.Empty).Trim());
        return ext.ToLowerInvariant();
    }
}
