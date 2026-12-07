using System.Data.Common;

namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    // Large explicit schema samples are faster when streamed twice than kept live through reader traversal.
    private const int StreamingInferredReaderBufferLimit = 1000;
    private const long MemoryBackedCsvFileLimit = 32L * 1024 * 1024;
    private const int StreamingDataReaderFileBufferSize = 128 * 1024;
    private const int Utf8StreamingDataReaderFileBufferSize = 1;

    /// <summary>
    /// Creates a forward-only data reader over a CSV file.
    /// </summary>
    /// <param name="path">Source CSV path.</param>
    /// <param name="options">Parsing and projection settings. Columns are strings unless a schema is supplied or inferred.</param>
    /// <param name="progress">Receives progress every <see cref="CsvReaderOptions.ProgressReportInterval"/> records.</param>
    /// <param name="cancellationToken">Cancels opening and every later read.</param>
    /// <returns>A data reader suitable for DataTable loading and provider bulk-copy APIs.</returns>
    public static CsvDataReader OpenReader(string path, CsvReaderOptions? options = null, IProgress<CsvProgress>? progress = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        CsvReaderOptions read = CsvReaderOptions.ForRead(options ?? CsvProfiles.CreateDefaultReaderOptions(path), progress, cancellationToken);
        return OpenReaderCore(path, read).WithParseErrors(read.ParseErrors);
    }

    private static CsvDataReader OpenReaderCore(string path, CsvReaderOptions options)
    {
        options = options.Clone();
        // OpenReader is the forward-only entry point. Reader routing remains
        // internal so callers cannot accidentally request streaming through Load.
        options.Mode = CsvLoadMode.Stream;
        if (options.SchemaSampleRows <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options), "Schema sample size must be greater than zero.");
        }

        // Detect the delimiter from a sample first so the detected file can still stream.
        options = ResolveReaderOptions(() => CsvFile.OpenTextReader(path, options, FileBufferSize), options);

#if NET8_0_OR_GREATER
        if (CanInferSchemaWhileStreaming(options) &&
            CsvFile.ResolveCompression(options.CompressionType, path) == CsvCompressionType.None)
        {
            options = InferSchemaFromSample(sampling => OpenReaderCore(path, sampling), options);
        }

        if (CanUseStreamSpanDataReader(options)
            && CsvFile.ResolveCompression(options.CompressionType, path) == CsvCompressionType.None)
        {
            if (CanUseUtf8StreamDataReader(options))
            {
                Stream utf8Stream = CsvFile.OpenReadStream(
                    path,
                    options,
                    Utf8StreamingDataReaderFileBufferSize,
                    useAsync: false);
                if (CsvParser.CsvUtf8StreamDataReaderRowSource.TryCreate(
                        utf8Stream,
                        options,
                        out CsvParser.CsvUtf8StreamDataReaderRowSource? utf8Rows))
                {
                    if (TryCreateStreamSpanDataReader(utf8Rows!, options, out CsvDataReader? utf8DataReader))
                    {
                        return CsvParallelDataReader.Apply(utf8DataReader!, options);
                    }
                }
                else
                {
                    utf8Stream.Dispose();
                }
            }

            if (!CsvParser.UsesTextDelimiter(options))
            {
                var spanReader = CsvFile.OpenTextReader(path, options, StreamingDataReaderFileBufferSize);
                if (TryCreateStreamSpanDataReader(spanReader, options, out CsvDataReader? dataReader))
                {
                    return CsvParallelDataReader.Apply(dataReader!, options);
                }
            }
        }

        if (CanUseMemoryBackedFileDataReader(path, options))
        {
            using var boundedReader = CsvFile.OpenTextReader(path, options, FileBufferSize);
            var text = ReadAllTextWithCancellation(
                boundedReader,
                options.CancellationToken);
            return ParseText(text, options.Parsing).CreateDataReaderCore(options, options.CancellationToken);
        }
#else
        if (CanInferSchemaWhileStreaming(options) &&
            CsvFile.ResolveCompression(options.CompressionType, path) == CsvCompressionType.None)
        {
            options = InferSchemaFromSample(sampling => OpenReaderCore(path, sampling), options);
        }

        if (CanUseStreamSpanDataReader(options) && CanUseUtf8StreamDataReader(options)
            && CsvFile.ResolveCompression(options.CompressionType, path) == CsvCompressionType.None)
        {
            Stream utf8Stream = CsvFile.OpenReadStream(path, options, Utf8StreamingDataReaderFileBufferSize, useAsync: false);
            if (CsvParser.CsvUtf8StreamDataReaderRowSource.TryCreate(utf8Stream, options, out var utf8Rows))
            {
                if (TryCreateStreamSpanDataReader(utf8Rows!, options, out CsvDataReader? utf8DataReader))
                {
                    return CsvParallelDataReader.Apply(utf8DataReader!, options);
                }
            }
            else
            {
                utf8Stream.Dispose();
            }
        }
#endif

        if (!CanUseSinglePassFileDataReader(options))
        {
            return LoadFromPath(path, options.Parsing).CreateDataReaderCore(options, options.CancellationToken);
        }

        options = ResolveReaderOptions(() => CsvFile.OpenTextReader(path, options, FileBufferSize), options);
        var reader = CsvFile.OpenTextReader(path, options, FileBufferSize);
        IEnumerator<IReadOnlyList<string>>? records = null;

        try
        {
            records = CsvParser.ParseReusable(reader, options).GetEnumerator();
            if (!records.MoveNext())
            {
                records.Dispose();
                reader.Dispose();
                return CsvParallelDataReader.Apply(CreateEmptyDataReader(options), options);
            }

            if (ShouldUseGeneralDataReaderForFirstHeaderRecord(records.Current, options))
            {
                records.Dispose();
                reader.Dispose();
                return LoadFromPath(path, options.Parsing).CreateDataReaderCore(options, options.CancellationToken);
            }

            var header = AppendStaticColumnsToHeader(NormalizeParsedHeader(records.Current, options), options);
            var columns = CreateDataReaderColumns(header, options);
            var rows = EnumerateRemainingStringRows(records);
            var rowOwner = new CsvFileDataReaderRowOwner(reader, records);
            records = null;
            return CsvParallelDataReader.Apply(new CsvDataReader(
                columns,
                rows,
                header.Count - (options.StaticColumns?.Count ?? 0),
                options,
                options.Culture,
                options.DateTimeFormats,
                rowOwner), options);
        }
        catch
        {
            records?.Dispose();
            reader.Dispose();
            throw;
        }
    }

#if NET8_0_OR_GREATER
    private static void ValidateAsyncReaderOptions(CsvReaderOptions? options)
    {
        if (options is { SchemaSampleRows: <= 0 })
        {
            throw new ArgumentOutOfRangeException(nameof(options), "Schema sample size must be greater than zero.");
        }

        if (options?.Parsing.UsesCustomQuoting == true)
        {
            throw new NotSupportedException("The asynchronous reader supports only the RFC 4180 double quote; use OpenReader for other quote or escape characters.");
        }
    }
#endif

    /// <summary>
    /// Opens a forward-only data reader over a CSV stream.
    /// </summary>
    /// <param name="stream">Readable CSV stream. The stream remains open after the reader is disposed.</param>
    /// <param name="options">Parsing and projection settings. Columns are strings unless a schema is supplied or inferred.</param>
    /// <param name="progress">Receives progress every <see cref="CsvReaderOptions.ProgressReportInterval"/> records.</param>
    /// <param name="cancellationToken">Cancels opening and every later read.</param>
    /// <returns>A data reader suitable for DataTable loading and provider bulk-copy APIs.</returns>
    public static CsvDataReader OpenReader(
        Stream stream,
        CsvReaderOptions? options = null,
        IProgress<CsvProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);

        if (!stream.CanRead)
        {
            throw new ArgumentException("Stream must be readable.", nameof(stream));
        }

        CsvReaderOptions read = CsvReaderOptions.ForRead(options, progress, cancellationToken);
        return OpenReaderCore(stream, read).WithParseErrors(read.ParseErrors);
    }

    private static CsvDataReader OpenReaderCore(Stream stream, CsvReaderOptions options)
    {
        options = options.Clone();
        options.Mode = CsvLoadMode.Stream;
        if (options.SchemaSampleRows <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options), "Schema sample size must be greater than zero.");
        }

        if (!stream.CanSeek)
        {
            return CanUseSinglePassFileDataReader(options)
                ? CreateSinglePassNonSeekableDataReader(stream, options)
                : LoadFromStream(stream, options.Parsing).CreateDataReaderCore(options, options.CancellationToken);
        }

        long startPosition = stream.Position;
        if (options.DetectDelimiter)
        {
            // Detect from a sample, then read the stream again from where it started.
            options = ResolveReaderOptions(() =>
            {
                stream.Position = startPosition;
                return CsvFile.OpenTextReader(stream, options, leaveOpen: true, FileBufferSize);
            }, options);
            stream.Position = startPosition;
        }

        if (CanInferSchemaWhileStreaming(options))
        {
            options = InferSchemaFromSample(sampling =>
            {
                stream.Position = startPosition;
                return OpenReaderCore(stream, sampling);
            }, options);
            stream.Position = startPosition;
        }

#if !NET8_0_OR_GREATER
        if (CanUseStreamSpanDataReader(options) && CanUseUtf8StreamDataReader(options))
        {
            Stream utf8Stream = CsvFile.OpenReadStream(stream, options, leaveOpen: true);
            if (CsvParser.CsvUtf8StreamDataReaderRowSource.TryCreate(utf8Stream, options, out var utf8Rows))
            {
                if (TryCreateStreamSpanDataReader(utf8Rows!, options, out CsvDataReader? utf8DataReader))
                {
                    return CsvParallelDataReader.Apply(utf8DataReader!, options);
                }
            }
            else
            {
                utf8Stream.Dispose();
            }

            stream.Position = startPosition;
        }
#endif

        if (!CanUseSinglePassFileDataReader(options)
#if NET8_0_OR_GREATER
            && !CanUseStreamSpanDataReader(options)
#endif
            )
        {
            return CreateBufferedDataReaderFromCurrentPosition(stream, startPosition, options);
        }

#if NET8_0_OR_GREATER
        if (CanUseStreamSpanDataReader(options))
        {
            if (CanUseUtf8StreamDataReader(options))
            {
                Stream utf8Stream = CsvFile.OpenReadStream(stream, options, leaveOpen: true);
                if (CsvParser.CsvUtf8StreamDataReaderRowSource.TryCreate(utf8Stream, options, out var utf8Rows))
                {
                    if (TryCreateStreamSpanDataReader(utf8Rows!, options, out CsvDataReader? utf8DataReader))
                    {
                        return CsvParallelDataReader.Apply(utf8DataReader!, options);
                    }
                }
                else
                {
                    utf8Stream.Dispose();
                }

                stream.Position = startPosition;
            }

            if (!CsvParser.UsesTextDelimiter(options))
            {
                var spanReader = CsvFile.OpenTextReader(stream, options, leaveOpen: true, StreamingDataReaderFileBufferSize);
                if (TryCreateStreamSpanDataReader(spanReader, options, out CsvDataReader? dataReader))
                {
                    return CsvParallelDataReader.Apply(dataReader!, options);
                }

                stream.Position = startPosition;
            }

            if (!CanUseSinglePassFileDataReader(options))
            {
                return CreateBufferedDataReaderFromCurrentPosition(stream, startPosition, options);
            }
        }
#endif

        var reader = CsvFile.OpenTextReader(stream, options, leaveOpen: true, FileBufferSize);
        IEnumerator<IReadOnlyList<string>>? records = null;
        try
        {
            records = CsvParser.ParseReusable(reader, options).GetEnumerator();
            if (!records.MoveNext())
            {
                records.Dispose();
                reader.Dispose();
                return CsvParallelDataReader.Apply(CreateEmptyDataReader(options), options);
            }

            if (ShouldUseGeneralDataReaderForFirstHeaderRecord(records.Current, options))
            {
                records.Dispose();
                reader.Dispose();
                stream.Position = startPosition;
                return CreateBufferedDataReaderFromCurrentPosition(stream, startPosition, options);
            }

            var header = AppendStaticColumnsToHeader(NormalizeParsedHeader(records.Current, options), options);
            var columns = CreateDataReaderColumns(header, options);
            var rows = EnumerateRemainingStringRows(records);
            var rowOwner = new CsvFileDataReaderRowOwner(reader, records);
            records = null;
            return CsvParallelDataReader.Apply(new CsvDataReader(
                columns,
                rows,
                header.Count - (options.StaticColumns?.Count ?? 0),
                options,
                options.Culture,
                options.DateTimeFormats,
                rowOwner), options);
        }
        catch
        {
            records?.Dispose();
            reader.Dispose();
            throw;
        }
    }

    private static CsvDataReader CreateSinglePassNonSeekableDataReader(
        Stream stream,
        CsvReaderOptions options)
    {
        var reader = CsvFile.OpenTextReader(stream, options, leaveOpen: true, FileBufferSize);
        IEnumerator<CsvParser.CsvParsedRecord>? records = null;
        try
        {
            records = CsvParser.ParseWithMetadata(reader, options).GetEnumerator();
            if (!TryReadHeader(records, options, out IReadOnlyList<string> header, out _))
            {
                records.Dispose();
                reader.Dispose();
                return CsvParallelDataReader.Apply(CreateEmptyDataReader(options), options);
            }

            var columns = CreateDataReaderColumns(header, options);
            var rows = EnumerateRemainingParsedRows(records);
            var rowOwner = new CsvFileDataReaderRowOwner(reader, records);
            records = null;
            return CsvParallelDataReader.Apply(new CsvDataReader(
                columns,
                rows,
                header.Count - (options.StaticColumns?.Count ?? 0),
                options,
                options.Culture,
                options.DateTimeFormats,
                rowOwner), options);
        }
        catch
        {
            records?.Dispose();
            reader.Dispose();
            throw;
        }
    }

    private static CsvDataReader CreateBufferedDataReaderFromCurrentPosition(
        Stream stream,
        long startPosition,
        CsvReaderOptions options)
    {
        byte[] snapshot;
        try
        {
            snapshot = OfficeIMO.Core.Internal.OfficeStreamReader.ReadRemainingBytes(
                stream,
                options.CancellationToken,
                options.MaxInputBytes);
        }
        finally
        {
            stream.Position = startPosition;
        }

        using var snapshotStream = new MemoryStream(snapshot, writable: false);
        return LoadFromStream(snapshotStream, options.Parsing).CreateDataReaderCore(options, options.CancellationToken);
    }

    /// <summary>
    /// Creates a forward-only data reader over the document rows.
    /// </summary>
    /// <param name="options">Reader projection options. When omitted, all columns are emitted as strings.</param>
    /// <param name="cancellationToken">Cancels every read of the returned reader.</param>
    /// <returns>A data reader suitable for DataTable loading and provider bulk-copy APIs.</returns>
    public CsvDataReader CreateDataReader(CsvReaderOptions? options = null, CancellationToken cancellationToken = default) =>
        CreateDataReaderCore(CsvReaderOptions.ForRead(options, null, cancellationToken), cancellationToken, ownParseErrors: true);

    // ownParseErrors: true for a reader over an already loaded document, which reports only the records it skips;
    // false when the document was loaded for this one read, whose loading errors belong to the same list.
    internal CsvDataReader CreateDataReaderCore(
        CsvReaderOptions? options,
        CancellationToken cancellationToken,
        bool ownParseErrors = false)
    {
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new CsvReaderOptions();
        if (options.SchemaSampleRows <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options), "Schema sample size must be greater than zero.");
        }

        if (options.Schema is null &&
            _schema is null &&
            options.InferSchema &&
            _mode == CsvLoadMode.Stream &&
            _streamingSource is not null &&
            (options.SchemaSampleRows <= StreamingInferredReaderBufferLimit ||
                _streamingSource.CanCreateDataReaderTextRowSource))
        {
            CsvParsingSettings inferredRead = ownParseErrors ? _streamingSource.ForRead() : _streamingSource.Options.Clone();
            return CsvParallelDataReader.Apply(
                CreateStreamingInferredDataReader(options.SchemaSampleRows, inferredRead, cancellationToken),
                options).WithParseErrors(inferredRead.ParseErrors);
        }

        var schema = options.Schema ?? _schema ?? (options.InferSchema
            ? InferSchema(options.SchemaSampleRows, cancellationToken)
            : null);
        cancellationToken.ThrowIfCancellationRequested();
        var columns = CreateDataReaderColumns(_header, schema);
        if (_mode == CsvLoadMode.Stream && _streamingSource is not null)
        {
            // Each data reader owns the records it skips, so repeated reads neither share nor exhaust one MaxParseErrors budget.
            CsvParsingSettings read = ownParseErrors ? _streamingSource.ForRead() : _streamingSource.Options.Clone();
            if (_streamingSource.TryCreateDataReaderTextRowSource(read, out var textRows))
            {
                return CsvParallelDataReader.Apply(new CsvDataReader(
                    columns,
                    textRows!,
                    _streamingSource.SourceColumnCount,
                    read,
                    _culture,
                    _dateTimeFormats), options).WithParseErrors(read.ParseErrors);
            }

            return CsvParallelDataReader.Apply(new CsvDataReader(
                columns,
                _streamingSource.ReadReusableStringRows(read),
                _streamingSource.SourceColumnCount,
                read,
                _culture,
                _dateTimeFormats), options).WithParseErrors(read.ParseErrors);
        }

        var rows = EnumerateRawRows();
        return CsvParallelDataReader.Apply(new CsvDataReader(
            columns,
            rows,
            _culture,
            _dateTimeFormats,
            _delimiter,
            _mappingErrorValuePolicy,
            _rowsAreParsedStringsOnly,
            processingCancellationToken: cancellationToken,
            delimiterText: DelimiterText), options);
    }

    private static bool CanUseSinglePassFileDataReader(CsvReaderOptions options) =>
        options.Mode == CsvLoadMode.Stream &&
        options.HasHeaderRow &&
        options.Header is null &&
        options.SkipInitialRecords == 0 &&
        !options.DetectDelimiter &&
        (!options.InferSchema || options.Schema is not null);

#if NET8_0_OR_GREATER
    private static bool TryCreateHeaderlessTextDataReader(
        string text,
        CsvReaderOptions options,
        out CsvDataReader? dataReader)
    {
        if (options.HasHeaderRow ||
            options.Header is not null ||
            options.DetectDelimiter ||
            options.Schema is not null ||
            options.InferSchema ||
            !CsvParser.CanReadDataReaderRowsFromText(text, options))
        {
            dataReader = null;
            return false;
        }

        var recordsToSkip = GetInitialRecordsToSkip(options);
        if (!CsvParser.TryGetFirstTextDataReaderRecordFieldCount(
            text,
            options,
            recordsToSkip,
            out var sourceColumnCount))
        {
            dataReader = CreateEmptyDataReader(options);
            return true;
        }

        var header = GenerateDefaultHeader(sourceColumnCount);
        var columns = CreateDataReaderColumns(header, options);
        var rows = new CsvParser.CsvTextDataReaderRowSource(
            text,
            options,
            recordsToSkip,
            sourceColumnCount);
        dataReader = new CsvDataReader(
            columns,
            rows,
            sourceColumnCount,
            options,
            options.Culture,
            options.DateTimeFormats);
        return true;
    }

#endif

    private static bool CanUseStreamSpanDataReader(
        CsvReaderOptions options) =>
        (CanUseSinglePassFileDataReader(options)
            || (options.Mode == CsvLoadMode.Stream
                && (options.Header is not null || !options.HasHeaderRow)
                && options.SkipInitialRecords == 0
                && !options.DetectDelimiter))
        && !options.InferSchema
        && options.StaticColumns is null
        // A multi-character delimiter is read by the UTF-8 reader only.
        && (!CsvParser.UsesTextDelimiter(options) || CanUseUtf8StreamDataReader(options))
        // Canonical interning reports progress after yielding the current record.
        && (!options.InternStrings || options.ProgressCallback is null || options.ProgressReportInterval <= 0)
        && !options.NormalizeQuotes
        && !options.Parsing.DecodesBackslashEscapes;

    /// <summary>Whether an inferred schema can come from a streamed sample of the input.</summary>
    private static bool CanInferSchemaWhileStreaming(CsvReaderOptions options)
    {
        if (!options.InferSchema || options.Schema is not null)
        {
            return false;
        }

        CsvReaderOptions sampling = options.Clone();
        sampling.InferSchema = false;
        return CanUseStreamSpanDataReader(sampling)
#if !NET8_0_OR_GREATER
            // Older targets stream through the UTF-8 reader only.
            && CanUseUtf8StreamDataReader(sampling)
#endif
            ;
    }

    /// <summary>
    /// Infers the schema from the first <see cref="CsvReaderOptions.SchemaSampleRows"/> rows of a
    /// string reader opened by <paramref name="open"/>; the caller then reads the input again with it.
    /// </summary>
    private static CsvReaderOptions InferSchemaFromSample(Func<CsvReaderOptions, CsvDataReader> open, CsvReaderOptions options)
    {
        CsvReaderOptions sampling = options.Clone();
        sampling.InferSchema = false;
        sampling.ParallelProcessing = null;
        // The final read parses the same records again; only it reports progress and parse errors.
        sampling.ProgressCallback = null;
        sampling.ParseErrors = null;
        var columns = new List<InferredColumn>();
        int sampledRows = 0;
        using (CsvDataReader reader = open(sampling))
        {
            for (int ordinal = 0; ordinal < reader.FieldCount; ordinal++)
            {
                columns.Add(new InferredColumn(reader.GetName(ordinal)));
            }

            while (sampledRows < options.SchemaSampleRows && reader.Read())
            {
                options.CancellationToken.ThrowIfCancellationRequested();
                for (int ordinal = 0; ordinal < columns.Count; ordinal++)
                {
                    columns[ordinal].Observe(reader.IsDBNull(ordinal) ? null : reader.GetString(ordinal),
                        options.Culture, options.DateTimeFormats);
                }

                sampledRows++;
            }
        }

        CsvReaderOptions resolved = options.Clone();
        resolved.Schema = new CsvSchema(columns.Select(column => column.ToSchemaColumn(sampledRows)).ToList());
        resolved.InferSchema = false;
        return resolved;
    }

    private static bool CanUseUtf8StreamDataReader(CsvReaderOptions options)
    {
        string delimiterText = CsvParser.GetDelimiterText(options);
        // The UTF-8 reader recognizes only the RFC 4180 double quote.
        return !options.Parsing.UsesCustomQuoting &&
            (options.Encoding is null || options.Encoding.CodePage == Encoding.UTF8.CodePage) &&
            // Custom replacements can remove a record or introduce CSV syntax during decoding.
            (options.Encoding is null || options.Encoding.DecoderFallback is DecoderExceptionFallback ||
                options.Encoding.DecoderFallback is DecoderReplacementFallback { DefaultString: "\uFFFD" }) &&
            delimiterText.All(character => character is > (char)0 and <= (char)127 and not '"' and not '\r' and not '\n') &&
            options.CommentCharacter is > (char)0 and <= (char)127;
    }

    private static bool TryCreateStreamSpanDataReader(
        TextReader reader,
        CsvReaderOptions options,
        out CsvDataReader? dataReader)
    {
        var rows = new CsvParser.CsvStreamDataReaderRowSource(reader, options);
        return TryCreateStreamSpanDataReader(rows, options, out dataReader);
    }

    private static bool TryCreateStreamSpanDataReader(
        ICsvDataReaderHeaderRowSource rows,
        CsvReaderOptions options,
        out CsvDataReader? dataReader)
    {
        try
        {
            IReadOnlyList<string>? explicitHeader = NormalizeExplicitHeader(options);
            if (explicitHeader is not null)
            {
                rows.SetSourceColumnCount(explicitHeader.Count);
                dataReader = new CsvDataReader(
                    CreateDataReaderColumns(explicitHeader, options),
                    rows,
                    explicitHeader.Count,
                    options,
                    options.Culture,
                    options.DateTimeFormats);
                return true;
            }

            if (!rows.Read())
            {
                rows.Dispose();
                dataReader = CreateEmptyDataReader(options);
                return true;
            }

            if (!options.HasHeaderRow)
            {
                IReadOnlyList<string> generatedHeader = GenerateDefaultHeader(rows.FieldCount);
                rows.SetSourceColumnCount(generatedHeader.Count);
                dataReader = new CsvDataReader(
                    CreateDataReaderColumns(generatedHeader, options),
                    rows,
                    generatedHeader.Count,
                    options,
                    options.Culture,
                    options.DateTimeFormats,
                    hasBufferedTextRow: true);
                return true;
            }

            var firstRecord = new string[rows.FieldCount];
            for (int index = 0; index < firstRecord.Length; index++)
            {
                firstRecord[index] = rows.GetString(index);
            }

            if (ShouldUseGeneralDataReaderForFirstHeaderRecord(firstRecord, options))
            {
                rows.Dispose();
                dataReader = null;
                return false;
            }

            IReadOnlyList<string> header = NormalizeParsedHeader(firstRecord, options);
            rows.SetSourceColumnCount(header.Count);
            CsvDataColumnProjection[] columns = CreateDataReaderColumns(header, options);
            dataReader = new CsvDataReader(
                columns,
                rows,
                header.Count,
                options,
                options.Culture,
                options.DateTimeFormats);
            return true;
        }
        catch
        {
            rows.Dispose();
            throw;
        }
    }

#if NET8_0_OR_GREATER
    private static bool CanUseMemoryBackedFileDataReader(
        string path,
        CsvReaderOptions options)
    {
        return (options.Schema is not null || options.InferSchema) &&
            CanUseMemoryBackedFileText(path, options);
    }

    private static bool CanUseMemoryBackedFileText(string path, CsvParsingSettings options)
    {
        if (options.Mode != CsvLoadMode.Stream ||
            CsvFile.ResolveCompression(options.CompressionType, path) != CsvCompressionType.None)
        {
            return false;
        }

        var fileLength = new FileInfo(path).Length;
        return fileLength <= MemoryBackedCsvFileLimit &&
            fileLength <= options.EffectiveInputLimit &&
            (options.MaxDecompressedBytes is null || fileLength <= options.MaxDecompressedBytes.Value);
    }
#endif

    internal static string ReadAllTextWithCancellation(
        TextReader reader,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(reader);

        var text = new StringBuilder();
        var buffer = new char[FileBufferSize];
        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int count = reader.Read(buffer, 0, buffer.Length);
            if (count == 0)
            {
                break;
            }

            text.Append(buffer, 0, count);
        }

        cancellationToken.ThrowIfCancellationRequested();
        return text.ToString();
    }

    private static bool ShouldUseGeneralDataReaderForFirstHeaderRecord(IReadOnlyList<string> record, CsvReaderOptions options)
    {
        if (record.Count == 0)
        {
            return false;
        }

        if (options.RecognizeW3CFieldsHeader && TryGetW3CFieldsHeader(record, options, out _))
        {
            return true;
        }

        return options.SkipCommentRowsBeforeHeader &&
            record[0].Length > 0 &&
            record[0][0] == options.CommentCharacter;
    }

    private static CsvDataReader CreateEmptyDataReader(CsvReaderOptions options)
    {
        var columns = CreateDataReaderColumns(Array.Empty<string>(), options);
        return new CsvDataReader(columns, Array.Empty<IReadOnlyList<string>>(), sourceColumnCount: 0, options, options.Culture, options.DateTimeFormats);
    }

    private static CsvDataColumnProjection[] CreateDataReaderColumns(IReadOnlyList<string> header, CsvReaderOptions options)
    {
        return CreateDataReaderColumns(header, options.Schema);
    }

    private static CsvDataColumnProjection[] CreateDataReaderColumns(IReadOnlyList<string> header, CsvSchema? schema)
    {
        if (schema is null)
        {
            return CsvDataProjectionBuilder.Create(header, schemaColumns: null);
        }

        if (schema.Columns.Count == header.Count)
        {
            var namesMatchByOrdinal = true;
            for (var i = 0; i < header.Count; i++)
            {
                if (!string.Equals(header[i], schema.Columns[i].Name, StringComparison.OrdinalIgnoreCase))
                {
                    namesMatchByOrdinal = false;
                    break;
                }
            }

            if (namesMatchByOrdinal)
            {
                return CsvDataProjectionBuilder.CreateByOrdinal(header, schema.Columns);
            }
        }

        var schemaColumns = schema.Columns.ToDictionary(column => column.Name, StringComparer.OrdinalIgnoreCase);
        return CsvDataProjectionBuilder.Create(header, schemaColumns);
    }

    private static IEnumerable<IReadOnlyList<string>> EnumerateRemainingStringRows(
        IEnumerator<IReadOnlyList<string>> records)
    {
        while (records.MoveNext())
        {
            yield return records.Current;
        }
    }

    private static IEnumerable<IReadOnlyList<string>> EnumerateRemainingParsedRows(
        IEnumerator<CsvParser.CsvParsedRecord> records)
    {
        while (records.MoveNext())
        {
            yield return records.Current.Values;
        }
    }

    private CsvDataReader CreateStreamingInferredDataReader(
        int schemaSampleSize,
        CsvParsingSettings read,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
#if NET8_0_OR_GREATER
        if (_streamingSource!.TryCreateDataReaderTextRowSource(_streamingSource.ForProbe(), out var inferenceRows))
        {
            var rowsForInference = inferenceRows!;
            CsvSchema schema;
            using (rowsForInference)
            {
                schema = InferSchema(
                    rowsForInference,
                    schemaSampleSize,
                    _streamingSource.Options.NullValue,
                    cancellationToken);
            }

            var columns = CreateDataReaderColumns(_header, schema);
            if (_streamingSource.TryCreateDataReaderTextRowSource(read, out var typedRows))
            {
                return new CsvDataReader(
                    columns,
                    typedRows!,
                    _streamingSource.SourceColumnCount,
                    read,
                    _culture,
                    _dateTimeFormats);
            }
        }
#endif

        return CreateStreamingStringInferredDataReader(schemaSampleSize, read, cancellationToken);
    }

    private sealed class CsvFileDataReaderRowOwner : IDisposable
    {
        private TextReader? _reader;
        private IDisposable? _records;

        internal CsvFileDataReaderRowOwner(TextReader reader, IDisposable records)
        {
            _reader = reader;
            _records = records;
        }

        public void Dispose()
        {
            _records?.Dispose();
            _records = null;
            _reader?.Dispose();
            _reader = null;
        }
    }
}
