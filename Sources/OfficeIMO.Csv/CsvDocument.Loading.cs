using OfficeIMO.Core.Internal;
using System.Text;

namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    /// <summary>
    /// Loads a CSV document from disk.
    /// </summary>
    /// <remarks>Without options, a <c>.tsv</c> or <c>.tab</c> path (optionally compressed) uses <see cref="CsvProfile.Tsv"/>.</remarks>
    /// <param name="path">The file to read.</param>
    /// <param name="options">Reading options, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static CsvDocument Load(string path, CsvLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Finish(LoadFromPath(path, LoadSettings(options, path, cancellationToken)), options);

    /// <summary>
    /// The settings of one document load: a copy of the options (or the defaults for the path), reading the whole
    /// input, bound to the read's progress and cancellation.
    /// </summary>
    private static CsvParsingSettings LoadSettings(CsvLoadOptions? options, string? path, CancellationToken cancellationToken)
    {
        CsvParsingSettings settings = options?.Parsing.Clone()
            ?? (path is null ? new CsvParsingSettings() : CsvProfiles.CreateDefaultParsingSettings(path));
        settings.StreamsInput = false;
        settings.BeginRead(cancellationToken);
        return settings;
    }

    /// <summary>Applies the schema options to a loaded document.</summary>
    private static CsvDocument Finish(CsvDocument document, CsvLoadOptions? options) =>
        OfficeReportDelivery.LoadValue("CSV", options?.OnReport, () => {
            if (options?.Schema is { } schema) document._schema = schema;
            else if (options is { InferSchema: true }) document.EnsureInferredSchema(options.SchemaSampleRows);
            return document;
        });

    private static CsvDocument LoadFromPath(string path, CsvParsingSettings fileOptions)
    {
        path = Path.GetFullPath(path);
        var encoding = fileOptions.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        var document = LoadInternal(
            () => CsvFile.OpenTextReader(path, fileOptions, FileBufferSize),
            fileOptions,
            encoding,
            () => CsvFile.OpenReadStream(path, fileOptions, Utf8StreamingDataReaderFileBufferSize, useAsync: false));
        document.FilePath = path;
        return document;
    }

    /// <summary>
    /// Reads a CSV file in a single pass and invokes an action for each data row.
    /// </summary>
    /// <param name="path">Source CSV path.</param>
    /// <param name="rowAction">Action receiving the header and current row values.</param>
    /// <param name="options">Optional load settings.</param>
    internal static void ReadRows(string path, Action<IReadOnlyList<string>, IReadOnlyList<string>> rowAction, CsvLoadOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        ArgumentNullException.ThrowIfNull(rowAction);

        var fileOptions = options?.Clone() ?? new CsvLoadOptions();
        var readerFactory = () => CsvFile.OpenTextReader(path, fileOptions, FileBufferSize);
        var resolvedOptions = ResolveReaderOptions(readerFactory, fileOptions);
        using var reader = readerFactory();
        ReadRows(reader, rowAction, resolvedOptions);
    }

    /// <summary>
    /// Reads a CSV file in a single pass while reusing the row value buffer for unquoted rows.
    /// </summary>
    /// <param name="path">Source CSV path.</param>
    /// <param name="rowAction">Action receiving the header and current row values. Row values must not be captured after the callback returns.</param>
    /// <param name="options">Optional load settings.</param>
    internal static void ReadRowsReusable(string path, Action<IReadOnlyList<string>, IReadOnlyList<string>> rowAction, CsvLoadOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        ArgumentNullException.ThrowIfNull(rowAction);

        var fileOptions = options?.Clone() ?? new CsvLoadOptions();
        var readerFactory = () => CsvFile.OpenTextReader(path, fileOptions, FileBufferSize);
        var resolvedOptions = ResolveReaderOptions(readerFactory, fileOptions);
        using var reader = readerFactory();
        ReadRowsReusable(reader, rowAction, resolvedOptions);
    }

    /// <summary>
    /// Reads CSV data in a single pass and invokes an action for each data row.
    /// </summary>
    /// <param name="reader">Source text reader.</param>
    /// <param name="rowAction">Action receiving the header and current row values.</param>
    /// <param name="options">Optional load settings.</param>
    internal static void ReadRows(TextReader reader, Action<IReadOnlyList<string>, IReadOnlyList<string>> rowAction, CsvLoadOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(reader);

        ArgumentNullException.ThrowIfNull(rowAction);

        options ??= new CsvLoadOptions();
        if (options.DetectDelimiter)
        {
            var text = reader.ReadToEnd();
            var resolvedOptions = ResolveReaderOptions(() => new StringReader(text), options);
            using var bufferedReader = new StringReader(text);
            ReadRows(bufferedReader, rowAction, resolvedOptions);
            return;
        }

        var recordsToSkip = GetInitialRecordsToSkip(options);
        var explicitHeader = NormalizeExplicitHeader(options);
        if (explicitHeader is not null)
        {
            ReadRecordsSkippingInitial(reader, options, recordsToSkip, record =>
            {
                InvokeRowAction(rowAction, AppendStaticColumnsToHeader(explicitHeader, options), record, options);
            });

            return;
        }

        IReadOnlyList<string>? header = null;
        if (options.HasHeaderRow)
        {
            CsvParser.ReadRecordsWithMetadata(reader, options, record =>
            {
                if (header is null)
                {
                    var isW3CFieldsHeader = TryGetW3CFieldsHeader(record.Values, options, out var w3cHeader);
                    if (options.SkipCommentRowsBeforeHeader && IsCommentRecord(record, options) && !isW3CFieldsHeader)
                    {
                        return;
                    }

                    if (recordsToSkip > 0)
                    {
                        recordsToSkip--;
                        return;
                    }

                    if (isW3CFieldsHeader)
                    {
                        header = AppendStaticColumnsToHeader(NormalizeParsedHeader(w3cHeader, options), options);
                        return;
                    }

                    header = AppendStaticColumnsToHeader(NormalizeParsedHeader(record.Values, options), options);
                    return;
                }

                InvokeRowAction(rowAction, header, record.Values, options);
            });

            return;
        }

        ReadRecordsSkippingInitial(reader, options, recordsToSkip, record =>
        {
            header ??= AppendStaticColumnsToHeader(GenerateDefaultHeader(record.Length), options);
            InvokeRowAction(rowAction, header, record, options);
        });
    }

    /// <summary>
    /// Reads CSV data in a single pass while reusing the row value buffer for unquoted rows.
    /// </summary>
    /// <param name="reader">Source text reader.</param>
    /// <param name="rowAction">Action receiving the header and current row values. Row values must not be captured after the callback returns.</param>
    /// <param name="options">Optional load settings.</param>
    internal static void ReadRowsReusable(TextReader reader, Action<IReadOnlyList<string>, IReadOnlyList<string>> rowAction, CsvLoadOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(reader);

        ArgumentNullException.ThrowIfNull(rowAction);

        options ??= new CsvLoadOptions();
        if (options.DetectDelimiter)
        {
            var text = reader.ReadToEnd();
            var resolvedOptions = ResolveReaderOptions(() => new StringReader(text), options);
            using var bufferedReader = new StringReader(text);
            ReadRowsReusable(bufferedReader, rowAction, resolvedOptions);
            return;
        }

        var recordsToSkip = GetInitialRecordsToSkip(options);
        var explicitHeader = NormalizeExplicitHeader(options);
        if (explicitHeader is not null)
        {
            ReadRecordsReusableSkippingInitial(reader, options, recordsToSkip, record =>
            {
                InvokeRowAction(rowAction, AppendStaticColumnsToHeader(explicitHeader, options), record, options);
            });

            return;
        }

        IReadOnlyList<string>? header = null;
        if (options.HasHeaderRow)
        {
            if (!options.SkipCommentRows)
            {
                CsvParser.ReadRecordsReusableWithMetadataUntilAccepted(
                    reader,
                    options,
                    record =>
                    {
                        var isW3CFieldsHeader = TryGetW3CFieldsHeader(record.Values, options, out var w3cHeader);
                        if (options.SkipCommentRowsBeforeHeader && IsCommentRecord(record, options) && !isW3CFieldsHeader)
                        {
                            return false;
                        }

                        if (recordsToSkip > 0)
                        {
                            recordsToSkip--;
                            return false;
                        }

                        header = isW3CFieldsHeader
                            ? AppendStaticColumnsToHeader(NormalizeParsedHeader(w3cHeader, options), options)
                            : AppendStaticColumnsToHeader(NormalizeParsedHeader(record.Values, options), options);
                        return true;
                    },
                    values => InvokeRowAction(rowAction, header!, values, options));

                return;
            }

            CsvParser.ReadRecordsReusableWithMetadata(reader, options, record =>
            {
                if (header is null)
                {
                    var isW3CFieldsHeader = TryGetW3CFieldsHeader(record.Values, options, out var w3cHeader);
                    if (options.SkipCommentRowsBeforeHeader && IsCommentRecord(record, options) && !isW3CFieldsHeader)
                    {
                        return;
                    }

                    if (recordsToSkip > 0)
                    {
                        recordsToSkip--;
                        return;
                    }

                    if (isW3CFieldsHeader)
                    {
                        header = AppendStaticColumnsToHeader(NormalizeParsedHeader(w3cHeader, options), options);
                        return;
                    }

                    header = AppendStaticColumnsToHeader(NormalizeParsedHeader(record.Values, options), options);
                    return;
                }

                InvokeRowAction(rowAction, header, record.Values, options);
            });

            return;
        }

        ReadRecordsReusableSkippingInitial(reader, options, recordsToSkip, record =>
        {
            header ??= AppendStaticColumnsToHeader(GenerateDefaultHeader(record.Count), options);
            InvokeRowAction(rowAction, header, record, options);
        });
    }

    /// <summary>
    /// Loads a CSV document from a stream.
    /// </summary>
    /// <param name="stream">Source stream.</param>
    /// <param name="options">Reading options, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static CsvDocument Load(Stream stream, CsvLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Finish(LoadFromStream(stream, LoadSettings(options, null, cancellationToken)), options);

    private static CsvDocument LoadFromStream(Stream stream, CsvParsingSettings options)
    {
        ArgumentNullException.ThrowIfNull(stream);

        if (!stream.CanRead)
        {
            throw new ArgumentException("Stream must be readable.", nameof(stream));
        }

        var encoding = options.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        byte[] snapshot = OfficeInvalidFile.ReadLimited(CsvFile.LimitOwner, () => OfficeStreamReader.ReadAllBytes(
            stream,
            options.CancellationToken,
            options.MaxInputBytes));
        return LoadInternal(
            () => CsvFile.OpenTextReader(
                new MemoryStream(snapshot, writable: false),
                options,
                leaveOpen: false,
                FileBufferSize),
            options,
            encoding,
            () => CsvFile.OpenReadStream(new MemoryStream(snapshot, writable: false), options, leaveOpen: false));
    }

    /// <summary>Asynchronously loads a CSV document from disk.</summary>
    public static async Task<CsvDocument> LoadAsync(string path, CsvLoadOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        CsvParsingSettings resolved = LoadSettings(options, path, cancellationToken);
        CancellationToken effectiveCancellation = cancellationToken;
        Encoding encoding = resolved.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        byte[] content;
        using (Stream input = CsvFile.OpenReadStream(path, resolved, FileBufferSize, useAsync: true))
        {
            content = await OfficeStreamReader.ReadRemainingBytesAsync(input, effectiveCancellation).ConfigureAwait(false);
        }

        // The content is already bounded and decompressed.
        CsvParsingSettings parsing = resolved.Clone();
        parsing.CompressionType = CsvCompressionType.None;
        parsing.MaxInputBytes = long.MaxValue;
        var document = LoadInternal(
            () => CsvFile.OpenTextReader(new MemoryStream(content, writable: false), parsing, leaveOpen: false, FileBufferSize),
            parsing,
            encoding,
            () => CsvFile.OpenReadStream(new MemoryStream(content, writable: false), parsing, leaveOpen: false));
        document.FilePath = Path.GetFullPath(path);
        return Finish(document, options);
    }

    /// <summary>Asynchronously loads a CSV document from a caller-owned stream.</summary>
    public static async Task<CsvDocument> LoadAsync(Stream stream, CsvLoadOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
        CsvParsingSettings resolved = LoadSettings(options, null, cancellationToken);
        CancellationToken effectiveCancellation = cancellationToken;
        Encoding encoding = resolved.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        byte[] snapshot = await OfficeInvalidFile.ReadLimitedAsync(CsvFile.LimitOwner, () => OfficeStreamReader.ReadAllBytesAsync(
            stream,
            effectiveCancellation,
            resolved.MaxInputBytes)).ConfigureAwait(false);
        return Finish(LoadInternal(
            () => CsvFile.OpenTextReader(
                new MemoryStream(snapshot, writable: false),
                resolved,
                leaveOpen: false,
                FileBufferSize),
            resolved,
            encoding,
            () => CsvFile.OpenReadStream(new MemoryStream(snapshot, writable: false), resolved, leaveOpen: false)), options);
    }

    /// <summary>
    /// Parses a CSV document from text.
    /// </summary>
    /// <param name="text">The CSV text.</param>
    /// <param name="options">Reading options, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the parse.</param>
    public static CsvDocument Parse(string text, CsvLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Finish(ParseText(text, LoadSettings(options, null, cancellationToken)), options);

    private static CsvDocument ParseText(string text, CsvParsingSettings options)
    {
        var encoding = options.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        return LoadInternal(() => new StringReader(text), options, encoding, OpenUtf8(text), text);
    }

    /// <summary>Opens text for the UTF-8 record reader, or returns null when it cannot be represented as UTF-8.</summary>
    private static Func<Stream?> OpenUtf8(string text) =>
#if NET8_0_OR_GREATER
        () => CsvUtf8TextStream.TryCreate(text);
#else
        () => null;
#endif

    private static CsvDocument LoadInternal(
        Func<TextReader> readerFactory,
        CsvParsingSettings options,
        Encoding encoding,
        Func<Stream?> openUtf8,
        string? sourceText = null)
    {
        options = ResolveParsingSettings(readerFactory, options);
        var initialRecordsToSkip = GetInitialRecordsToSkip(options);
        var document = new CsvDocument(
            options.Mode,
            CsvParser.GetDelimiterChar(options),
            options.Culture,
            encoding,
            options.ColumnCountMismatchPolicy,
            options.EffectiveDateTimeFormats,
            options.MappingErrorValuePolicy);
            document._mappingErrors = options.MappingErrors;
            document._delimiterText = CsvParser.GetDelimiterText(options);
            document._unquotedEscapeMode = options.QuotesAreData ? options.EscapeMode : null;
            if (options.ParseErrors is { } parseErrors) document.ParseErrors = parseErrors.AsReadOnly();

        CsvParsingSettings utf8Options = options;
        if (sourceText is not null)
        {
            // The text is already decoded, so the byte settings do not apply to it.
            utf8Options = options.Clone();
            utf8Options.Encoding = null;
            utf8Options.DetectEncodingFromByteOrderMarks = false;
        }

        if (document.TryLoadUtf8Records(openUtf8, utf8Options)) return document;

        var explicitHeader = NormalizeExplicitHeader(options);
        if (explicitHeader is not null)
        {
            document.AssignHeader(AppendStaticColumnsToHeader(explicitHeader, options));
            if (options.Mode == CsvLoadMode.InMemory)
            {
                using var explicitHeaderReader = readerFactory();
                var skipped = 0;
                foreach (var record in CsvParser.Parse(explicitHeaderReader, options))
                {
                    if (skipped < initialRecordsToSkip)
                    {
                        skipped++;
                        continue;
                    }

                    document.AddParsedRowInternal(record, options);
                }
            }
            else
            {
                document._streamingSource = new CsvStreamingSource(readerFactory, options, skipRecordCount: initialRecordsToSkip, document._header.Count, sourceText);
            }

            return document;
        }

        using var reader = readerFactory();
        using var enumerator = CsvParser.ParseWithMetadata(reader, options).GetEnumerator();

        if (options.HasHeaderRow)
        {
            if (!TryReadHeader(enumerator, options, out var header, out var consumedRecordCount))
            {
                return document;
            }

            document.AssignHeader(header);

            if (options.Mode == CsvLoadMode.InMemory)
            {
                while (enumerator.MoveNext())
                {
                    document.AddParsedRowInternal(enumerator.Current.Values, options);
                }
            }
            else
            {
                document._streamingSource = new CsvStreamingSource(readerFactory, options, consumedRecordCount, document._header.Count, sourceText);
            }

            return document;
        }

        var skippedInitialRecords = 0;
        while (skippedInitialRecords < initialRecordsToSkip && enumerator.MoveNext())
        {
            skippedInitialRecords++;
        }

        if (!enumerator.MoveNext())
        {
            return document;
        }

        var firstRecord = enumerator.Current;
        document.AssignHeader(AppendStaticColumnsToHeader(GenerateDefaultHeader(firstRecord.Values.Count), options));

        if (options.Mode == CsvLoadMode.InMemory)
        {
            document.AddParsedRowInternal(firstRecord.Values, options);
            while (enumerator.MoveNext())
            {
                document.AddParsedRowInternal(enumerator.Current.Values, options);
            }
        }
        else
        {
            document._streamingSource = new CsvStreamingSource(readerFactory, options, skipRecordCount: initialRecordsToSkip, document._header.Count, sourceText);
        }

        return document;
    }

    private static void InvokeRowAction(
        Action<IReadOnlyList<string>, IReadOnlyList<string>> rowAction,
        IReadOnlyList<string> header,
        IReadOnlyList<string> values,
        CsvParsingSettings options)
    {
        rowAction(header, BuildParsedStringValues(values, header.Count, options));
    }

    private static string[]? NormalizeExplicitHeader(CsvParsingSettings options)
    {
        if (options.Headers is null)
        {
            return null;
        }

        if (options.Headers.Length == 0)
        {
            throw new ArgumentException("Explicit header must contain at least one column.", nameof(options));
        }

        var header = new string[options.Headers.Length];
        for (var i = 0; i < options.Headers.Length; i++)
        {
            header[i] = options.Headers[i] ?? string.Empty;
        }

        return NormalizeParsedHeader(header, options).ToArray();
    }

    private static bool TryReadHeader(
        IEnumerator<CsvParser.CsvParsedRecord> enumerator,
        CsvParsingSettings options,
        out IReadOnlyList<string> header,
        out int consumedRecordCount)
    {
        consumedRecordCount = 0;
        var initialRecordsToSkip = GetInitialRecordsToSkip(options);
        while (enumerator.MoveNext())
        {
            consumedRecordCount++;
            var record = enumerator.Current;
            var isW3CFieldsHeader = TryGetW3CFieldsHeader(record.Values, options, out var w3cHeader);

            if (options.SkipCommentRowsBeforeHeader && IsCommentRecord(record, options) && !isW3CFieldsHeader)
            {
                continue;
            }

            if (initialRecordsToSkip > 0)
            {
                initialRecordsToSkip--;
                continue;
            }

            if (isW3CFieldsHeader)
            {
                header = AppendStaticColumnsToHeader(NormalizeParsedHeader(w3cHeader, options), options);
                return true;
            }

            header = AppendStaticColumnsToHeader(NormalizeParsedHeader(record.Values, options), options);
            return true;
        }

        header = Array.Empty<string>();
        return false;
    }

    private static bool TryGetW3CFieldsHeader(IReadOnlyList<string> record, CsvParsingSettings options, out IReadOnlyList<string> header)
    {
        header = Array.Empty<string>();
        if (!options.RecognizeW3CFieldsHeader || record.Count == 0)
        {
            return false;
        }

        const string prefix = "#Fields:";
        if (record.Count == 1 && record[0].StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
        {
            var fields = record[0].Substring(prefix.Length)
                .Trim()
                .Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            if (fields.Length > 0)
            {
                header = fields;
                return true;
            }
        }

        if (string.Equals(record[0], prefix, StringComparison.OrdinalIgnoreCase) && record.Count > 1)
        {
            var fields = record.Skip(1).Where(field => field.Length > 0).ToArray();
            if (fields.Length > 0)
            {
                header = fields;
                return true;
            }
        }

        return false;
    }

    private static int GetInitialRecordsToSkip(CsvParsingSettings options)
    {
        if (options.SkipInitialRecords < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options), "SkipInitialRecords cannot be negative.");
        }

        return options.SkipInitialRecords;
    }

    private static void ReadRecordsSkippingInitial(TextReader reader, CsvParsingSettings options, int recordsToSkip, Action<string[]> recordAction)
    {
        if (recordsToSkip == 0)
        {
            CsvParser.ReadRecords(reader, options, recordAction);
            return;
        }

        CsvParser.ReadRecords(reader, options, record =>
        {
            if (recordsToSkip > 0)
            {
                recordsToSkip--;
                return;
            }

            recordAction(record);
        });
    }

    private static void ReadRecordsReusableSkippingInitial(TextReader reader, CsvParsingSettings options, int recordsToSkip, Action<IReadOnlyList<string>> recordAction)
    {
        if (recordsToSkip == 0)
        {
            CsvParser.ReadRecordsReusable(reader, options, recordAction);
            return;
        }

        CsvParser.ReadRecordsReusable(reader, options, record =>
        {
            if (recordsToSkip > 0)
            {
                recordsToSkip--;
                return;
            }

            recordAction(record);
        });
    }

    private static void ReadRecordsWithMetadataSkippingInitial(TextReader reader, CsvParsingSettings options, int recordsToSkip, Action<CsvParser.CsvParsedRecord> recordAction)
    {
        if (recordsToSkip == 0)
        {
            CsvParser.ReadRecordsWithMetadata(reader, options, recordAction);
            return;
        }

        CsvParser.ReadRecordsWithMetadata(reader, options, record =>
        {
            if (recordsToSkip > 0)
            {
                recordsToSkip--;
                return;
            }

            recordAction(record);
        });
    }

    private static void ReadRecordsReusableWithMetadataSkippingInitial(TextReader reader, CsvParsingSettings options, int recordsToSkip, Action<CsvParser.CsvParsedRecord> recordAction)
    {
        if (recordsToSkip == 0)
        {
            CsvParser.ReadRecordsReusableWithMetadata(reader, options, recordAction);
            return;
        }

        CsvParser.ReadRecordsReusableWithMetadata(reader, options, record =>
        {
            if (recordsToSkip > 0)
            {
                recordsToSkip--;
                return;
            }

            recordAction(record);
        });
    }

    private static bool IsCommentRecord(CsvParser.CsvParsedRecord record, CsvParsingSettings options) =>
        record.StartsWithCommentCharacter;
}
