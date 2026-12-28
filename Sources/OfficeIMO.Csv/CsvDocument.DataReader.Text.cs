#nullable enable

namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    /// <summary>Opens a forward-only reader over decoded CSV text.</summary>
    /// <param name="reader">Text source, left open after opening and disposal.</param>
    /// <param name="options">Parsing and projection settings. Text is charged as UTF-8 against MaxInputBytes.</param>
    /// <returns>A CSV reader positioned before its first row.</returns>
    /// <param name="cancellationToken">Cancels opening and every later read.</param>
    /// <remarks>The text is buffered during opening; use the Stream overload for byte-based input.</remarks>
    public static CsvDataReader OpenReader(TextReader reader, CsvLoadOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(reader);
        options = CsvLoadOptions.ForRead(options, cancellationToken);
        return OpenTextReaderCore(reader, options).WithParseErrors(options.ParseErrors);
    }

    private static CsvDataReader OpenTextReaderCore(TextReader reader, CsvLoadOptions options)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxInputBytes, nameof(options));
        options.CancellationToken.ThrowIfCancellationRequested();
        if (reader is StringReader)
        {
            return OpenTextReaderCore(reader.ReadToEnd(), options);
        }

        var text = new StringBuilder();
#if NET8_0_OR_GREATER
        if (CsvUtf8Text.Read(reader, options, text) is { } utf8)
        {
            return TryOpenUtf8TextReader(utf8.OpenRead, options, out CsvDataReader? utf8Reader)
                ? utf8Reader!
                : CreateTextReader(utf8.ToString(), options);
        }
#endif

        var buffer = new char[4096];
        int count;
        while ((count = reader.Read(buffer, 0, buffer.Length)) != 0)
        {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (text.Length + (long)count > options.MaxInputBytes)
                throw CsvFile.SizeLimit(nameof(options.MaxInputBytes), options.MaxInputBytes);
            text.Append(buffer, 0, count);
        }
        return OpenTextReaderCore(text.ToString(), options);
    }

    private static CsvDataReader OpenTextReaderCore(string text, CsvLoadOptions options)
    {
#if NET8_0_OR_GREATER
        CheckTextLength(text, options);
        if (CsvUtf8TextStream.TryCreate(text) is { } utf8 && TryOpenUtf8TextReader(utf8.Reopen, options, out CsvDataReader? reader)) return reader!;
#endif
        return CreateTextReader(text, options);
    }

#if NET8_0_OR_GREATER
    /// <summary>
    /// Reads text through the UTF-8 record reader, which files and streams use, when the options allow it.
    /// <paramref name="open"/> opens the text from its start as UTF-8.
    /// </summary>
    private static bool TryOpenUtf8TextReader(Func<Stream> open, CsvLoadOptions options, out CsvDataReader? dataReader)
    {
        dataReader = null;
        if (options.SchemaSampleRows <= 0) return false;
        options = options.Clone();
        options.Mode = CsvLoadMode.Stream;
        // The text is already decoded, so the byte settings do not apply to it.
        options.Encoding = null;
        options.DetectEncodingFromByteOrderMarks = false;
        options = ResolveReaderOptions(
            () => new StreamReader(open(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false), detectEncodingFromByteOrderMarks: false), options);
        CsvLoadOptions read = options;
        if (CanInferSchemaWhileStreaming(options))
        {
            read = InferSchemaFromSample(
                sampling => TryOpenUtf8TextReader(open, sampling, out CsvDataReader? sample) ? sample! : null, options);
            if (read.InferSchema) return false;
        }

        if (!CanUseStreamSpanDataReader(read) || !CanUseUtf8StreamDataReader(read) ||
            !CsvParser.CsvUtf8StreamDataReaderRowSource.TryCreate(open(), read, out var rows) ||
            !TryCreateStreamSpanDataReader(rows!, read, out dataReader)) return false;
        dataReader = CsvParallelDataReader.Apply(dataReader!, read);
        return true;
    }
#endif

    private static void CheckTextLength(string text, CsvLoadOptions options)
    {
        // A UTF-16 code unit expands to at most three UTF-8 bytes (a surrogate pair
        // expands to four bytes total). Avoid scanning ordinary bounded inputs merely
        // to prove that they fit comfortably below the configured byte limit.
        if (text.Length > options.MaxInputBytes / 3 &&
            Encoding.UTF8.GetByteCount(text) > options.MaxInputBytes)
        {
            throw CsvFile.SizeLimit(nameof(options.MaxInputBytes), options.MaxInputBytes);
        }
    }

    /// <summary>
    /// Creates a forward-only data reader over already-decoded CSV text.
    /// </summary>
    /// <param name="text">Decoded CSV text.</param>
    /// <param name="options">Parsing and projection settings; decoded text is charged as UTF-8 against MaxInputBytes.</param>
    /// <returns>A data reader suitable for DataTable loading and provider bulk-copy APIs.</returns>
    internal static CsvDataReader CreateTextReader(
        string text,
        CsvLoadOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(text);

        options = options?.Clone() ?? new CsvLoadOptions();
        // Entry points that did not bind a read still count skipped records, so MaxParseErrors applies.
        if (options.ParseErrors is null && options.ParseErrorAction == CsvParseErrorAction.SkipRow)
        {
            options.ParseErrors = new List<CsvParseError>();
        }

        if (options.MaxInputBytes <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options),
                "MaxInputBytes must be greater than zero.");
        }

        var utf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        CheckTextLength(text, options);

        options.Mode = CsvLoadMode.Stream;
        if (options.SchemaSampleRows <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options),
                "Schema sample size must be greater than zero.");
        }

#if NET8_0_OR_GREATER
        if (TryCreateHeaderlessTextDataReader(text, options, out CsvDataReader? textDataReader))
        {
            return CsvParallelDataReader.Apply(textDataReader!, options);
        }
#endif

        CsvDocument document = LoadInternal(
            () => new StringReader(text), options, utf8, OpenUtf8(text), text);
        return document.CreateDataReaderCore(options, options.CancellationToken);
    }

}
