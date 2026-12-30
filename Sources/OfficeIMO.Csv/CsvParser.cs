using System.Text;

namespace OfficeIMO.Csv;

internal static partial class CsvParser
{
    private readonly struct CsvLine
    {
        public CsvLine(string text, string separator, int physicalLineNumber)
        {
            Text = text;
            Separator = separator;
            PhysicalLineNumber = physicalLineNumber;
        }

        public string Text { get; }

        public string Separator { get; }

        public int PhysicalLineNumber { get; }
    }

    internal readonly struct CsvParsedRecord
    {
        public CsvParsedRecord(IReadOnlyList<string> values, bool startsWithCommentCharacter)
        {
            Values = values;
            StartsWithCommentCharacter = startsWithCommentCharacter;
        }

        public IReadOnlyList<string> Values { get; }

        public bool StartsWithCommentCharacter { get; }
    }

    public static IEnumerable<string[]> Parse(TextReader reader, CsvParsingSettings options)
    {
        if (UsesTextDelimiter(options))
        {
            return ParseLineOrQuotedTextDelimiter(reader, options);
        }

        return ParseLineOrQuoted(reader, options);
    }

    public static void ReadRecords(TextReader reader, CsvParsingSettings options, Action<string[]> recordAction)
    {
        ArgumentNullException.ThrowIfNull(recordAction);

        if (UsesTextDelimiter(options))
        {
            ReadLineOrQuotedTextDelimiter(reader, options, recordAction);
            return;
        }

        ReadLineOrQuoted(reader, options, recordAction);
    }

    internal static IEnumerable<CsvParsedRecord> ParseWithMetadata(TextReader reader, CsvParsingSettings options)
    {
        if (UsesTextDelimiter(options))
        {
            return ParseLineOrQuotedTextDelimiterWithMetadata(reader, options);
        }

        return ParseLineOrQuotedWithMetadata(reader, options);
    }

    internal static void ReadRecordsWithMetadata(TextReader reader, CsvParsingSettings options, Action<CsvParsedRecord> recordAction)
    {
        ArgumentNullException.ThrowIfNull(recordAction);

        var records = UsesTextDelimiter(options)
            ? ParseLineOrQuotedTextDelimiterWithMetadata(reader, options)
            : ParseLineOrQuotedWithMetadata(reader, options);

        foreach (var record in records)
        {
            recordAction(record);
        }
    }

    public static void ReadRecordsReusable(TextReader reader, CsvParsingSettings options, Action<IReadOnlyList<string>> recordAction)
    {
        ArgumentNullException.ThrowIfNull(recordAction);

        if (UsesTextDelimiter(options))
        {
            ReadLineOrQuotedTextDelimiterReusable(reader, options, recordAction);
            return;
        }

        ReadLineOrQuotedReusable(reader, options, recordAction);
    }

    internal static void ReadRecordsReusableWithMetadata(TextReader reader, CsvParsingSettings options, Action<CsvParsedRecord> recordAction)
    {
        ArgumentNullException.ThrowIfNull(recordAction);

        if (UsesTextDelimiter(options))
        {
            ReadLineOrQuotedTextDelimiterReusableWithMetadata(reader, options, recordAction);
            return;
        }

        ReadLineOrQuotedReusableWithMetadata(reader, options, recordAction);
    }

#if NET8_0_OR_GREATER
    internal static void ReadFieldSpans(TextReader reader, CsvParsingSettings options, int recordsToSkip, CsvFieldSpanAction fieldAction)
    {
        ArgumentNullException.ThrowIfNull(fieldAction);

        var visitor = new CsvFieldSpanActionVisitor(fieldAction);
        ReadFieldSpans(reader, options, recordsToSkip, ref visitor);
    }

    internal static void ReadFieldSpans<TVisitor>(TextReader reader, CsvParsingSettings options, int recordsToSkip, ref TVisitor fieldVisitor)
        where TVisitor : struct, ICsvFieldSpanVisitor
    {
        if (recordsToSkip < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(recordsToSkip), "SkipInitialRecords cannot be negative.");
        }

        if (RequiresFieldMaterialization(options))
        {
            ReadFieldSpansMaterialized(reader, options, recordsToSkip, ref fieldVisitor);
            return;
        }

        if (UsesTextDelimiter(options))
        {
            ReadFieldSpansTextDelimiter(reader, options, recordsToSkip, ref fieldVisitor);
            return;
        }

        ReadFieldSpansLineOrQuoted(reader, options, recordsToSkip, ref fieldVisitor);
    }

    // Span visitors receive source text directly; limits and escape decoding need materialized fields.
    private static bool RequiresFieldMaterialization(CsvParsingSettings options) =>
        options.MaxFieldLength.HasValue || options.MaxQuotedFieldLength.HasValue || options.DecodesBackslashEscapes;

    private static bool NeedsLogicalCommentSkipping(CsvParsingSettings options) =>
        options.SkipCommentRows ||
        (options.HasHeaderRow &&
            options.Headers is null &&
            options.SkipCommentRowsBeforeHeader);

    private static void ReadFieldSpansMaterialized<TVisitor>(TextReader reader, CsvParsingSettings options, int recordsToSkip, ref TVisitor fieldVisitor)
        where TVisitor : struct, ICsvFieldSpanVisitor
    {
        var recordIndex = 0;
        var projectedFieldVisitor = fieldVisitor as ICsvProjectedFieldSpanVisitor;
        foreach (var record in ParseReusable(reader, options))
        {
            if (recordsToSkip > 0)
            {
                recordsToSkip--;
                continue;
            }

            VisitParsedFields(record, recordIndex, projectedFieldVisitor, ref fieldVisitor);
            recordIndex++;
        }
    }
#endif

    private static void ReadLineOrQuoted(TextReader reader, CsvParsingSettings options, Action<string[]> recordAction)
    {
        var delimiter = GetDelimiterChar(options);
        var trim = options.TrimWhitespace;
        var strictQuotes = options.QuoteParsingMode == CsvQuoteParsingMode.Strict;
        var allowEmpty = options.AllowEmptyLines;
        var lineNumber = 1;
        var emittedRecordCount = 0;
        var pendingLines = new Queue<CsvLine>();
        var stringCache = CreateStringCache(options);
        using var lineReader = new CsvLineReader(reader, options);

        while (ReadLineWithSeparator(lineReader, pendingLines, out var lineSeparator) is { } line)
        {
            ThrowIfCancellationRequested(options);
            var startsWithCommentCharacter = IsRawCommentLine(line, options);
            if (TrySkipCommentRecordBeforeParsing(lineReader, pendingLines, startsWithCommentCharacter, line, lineSeparator, options, emittedRecordCount, ref lineNumber))
            {
                lineNumber++;
                continue;
            }

            if (TrySplitUnquotedRecord(line, delimiter, trim, options.QuotesAreData, out var record))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount) &&
                    ShouldEmitRecord(record, allowEmpty))
                {
                    if (!TryPrepareParsedRecord(record, options, lineNumber, quotedRecord: false, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    recordAction(record);
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }

                lineNumber++;
                continue;
            }

            string[] fields;
            try
            {
                if (!TryParseQuotedRecordWithContinuations(lineReader, pendingLines, line, lineSeparator, delimiter, trim, strictQuotes, options, ref lineNumber, out fields))
                {
                    throw new CsvParseException("Unterminated quoted field.", lineNumber);
                }
            }
            catch (CsvParseException ex) when (HandleParseError(options, ex, lineNumber))
            {
                lineNumber++;
                continue;
            }

            if (ShouldEmitRecord(fields, allowEmpty))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount))
                {
                    if (!TryPrepareParsedRecord(fields, options, lineNumber, quotedRecord: true, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    recordAction(fields);
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }
            }

            lineNumber++;
        }
    }

    private static IEnumerable<string[]> ParseLineOrQuoted(TextReader reader, CsvParsingSettings options)
    {
        foreach (var record in ParseLineOrQuotedWithMetadata(reader, options))
        {
            if (record.Values is string[] fields)
            {
                yield return fields;
            }
        }
    }

    private static IEnumerable<CsvParsedRecord> ParseLineOrQuotedWithMetadata(TextReader reader, CsvParsingSettings options)
    {
        var delimiter = GetDelimiterChar(options);
        var trim = options.TrimWhitespace;
        var strictQuotes = options.QuoteParsingMode == CsvQuoteParsingMode.Strict;
        var allowEmpty = options.AllowEmptyLines;
        var lineNumber = 1;
        var emittedRecordCount = 0;
        char[]? delimiters = null;
        var pendingLines = new Queue<CsvLine>();
        var stringCache = CreateStringCache(options);
        using var lineReader = new CsvLineReader(reader, options);

        while (ReadLineWithSeparator(lineReader, pendingLines, out var lineSeparator) is { } line)
        {
            ThrowIfCancellationRequested(options);
            var startsWithCommentCharacter = IsRawCommentLine(line, options);
            if (TrySkipCommentRecordBeforeParsing(lineReader, pendingLines, startsWithCommentCharacter, line, lineSeparator, options, emittedRecordCount, ref lineNumber))
            {
                lineNumber++;
                continue;
            }

            if (options.DetectionSplit is null && TrySplitUnquotedRecord(line, delimiter, trim, options.QuotesAreData, out var record))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount) &&
                    ShouldEmitRecord(record, allowEmpty))
                {
                    if (!TryPrepareParsedRecord(record, options, lineNumber, quotedRecord: false, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    yield return new CsvParsedRecord(record, startsWithCommentCharacter);
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }

                lineNumber++;
                continue;
            }

            string[] fields;
            try
            {
                if (options.RecoverStrayQuotes)
                {
                    fields = ParseRecordRecoveringStrayQuotes(lineReader, pendingLines, line, lineSeparator, delimiters ??= options.DetectionSplit?.Delimiters ?? new[] { delimiter }, options, ref lineNumber);
                }
                else if (!TryParseQuotedRecordWithContinuations(lineReader, pendingLines, line, lineSeparator, delimiter, trim, strictQuotes, options, ref lineNumber, out fields))
                {
                    throw new CsvParseException("Unterminated quoted field.", lineNumber);
                }
            }
            catch (CsvParseException ex) when (HandleParseError(options, ex, lineNumber))
            {
                lineNumber++;
                continue;
            }

            if (ShouldEmitRecord(fields, allowEmpty))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount))
                {
                    if (!TryPrepareParsedRecord(fields, options, lineNumber, quotedRecord: true, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    yield return new CsvParsedRecord(fields, startsWithCommentCharacter);
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }
            }

            lineNumber++;
        }
    }

    private static void ReadLineOrQuotedReusable(TextReader reader, CsvParsingSettings options, Action<IReadOnlyList<string>> recordAction)
    {
        var delimiter = GetDelimiterChar(options);
        var trim = options.TrimWhitespace;
        var strictQuotes = options.QuoteParsingMode == CsvQuoteParsingMode.Strict;
        var allowEmpty = options.AllowEmptyLines;
        var lineNumber = 1;
        var reusableRecord = new List<string>(64);
        var reusableQuotedRecord = new List<string>(64);
        var emittedRecordCount = 0;
        var pendingLines = new Queue<CsvLine>();
        var stringCache = CreateStringCache(options);
        using var lineReader = new CsvLineReader(reader, options);

        while (pendingLines.Count > 0 || true)
        {
            ThrowIfCancellationRequested(options);
            string? fastLine = null;
            string lineSeparator;
            CsvLineReadResult readResult;
            if (pendingLines.Count == 0)
            {
                readResult = lineReader.ReadUnquotedRecordOrLine(delimiter, trim, options.CommentCharacter, reusableRecord, out fastLine, out lineSeparator);
            }
            else
            {
                lineSeparator = string.Empty;
                readResult = CsvLineReadResult.Line;
            }

            if (readResult == CsvLineReadResult.EndOfReader)
            {
                break;
            }

            if (readResult == CsvLineReadResult.UnquotedRecord)
            {
                if (ShouldEmitRecord(reusableRecord, allowEmpty))
                {
                    if (!TryPrepareParsedRecord(reusableRecord, options, lineNumber, quotedRecord: false, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    recordAction(reusableRecord);
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }

                lineNumber++;
                continue;
            }

            var line = pendingLines.Count > 0
                ? ReadLineWithSeparator(lineReader, pendingLines, out lineSeparator)
                : fastLine;
            if (line is null)
            {
                break;
            }

            var startsWithCommentCharacter = IsRawCommentLine(line, options);
            if (TrySkipCommentRecordBeforeParsing(lineReader, pendingLines, startsWithCommentCharacter, line, lineSeparator, options, emittedRecordCount, ref lineNumber))
            {
                lineNumber++;
                continue;
            }

            if (TrySplitUnquotedRecord(line, delimiter, trim, options.QuotesAreData, reusableRecord))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount) &&
                    ShouldEmitRecord(reusableRecord, allowEmpty))
                {
                    if (!TryPrepareParsedRecord(reusableRecord, options, lineNumber, quotedRecord: false, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    recordAction(reusableRecord);
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }

                lineNumber++;
                continue;
            }

            try
            {
                if (!TryParseQuotedRecordWithContinuations(lineReader, pendingLines, line, lineSeparator, delimiter, trim, strictQuotes, options, ref lineNumber, reusableQuotedRecord))
                {
                    throw new CsvParseException("Unterminated quoted field.", lineNumber);
                }
            }
            catch (CsvParseException ex) when (HandleParseError(options, ex, lineNumber))
            {
                lineNumber++;
                continue;
            }

            if (ShouldEmitRecord(reusableQuotedRecord, allowEmpty))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount))
                {
                    if (!TryPrepareParsedRecord(reusableQuotedRecord, options, lineNumber, quotedRecord: true, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    recordAction(reusableQuotedRecord);
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }
            }

            lineNumber++;
        }
    }

    private static void ReadLineOrQuotedReusableWithMetadata(TextReader reader, CsvParsingSettings options, Action<CsvParsedRecord> recordAction)
    {
        var delimiter = GetDelimiterChar(options);
        var trim = options.TrimWhitespace;
        var strictQuotes = options.QuoteParsingMode == CsvQuoteParsingMode.Strict;
        var allowEmpty = options.AllowEmptyLines;
        var lineNumber = 1;
        var reusableRecord = new List<string>(64);
        var reusableQuotedRecord = new List<string>(64);
        var emittedRecordCount = 0;
        var pendingLines = new Queue<CsvLine>();
        var stringCache = CreateStringCache(options);
        using var lineReader = new CsvLineReader(reader, options);

        while (pendingLines.Count > 0 || true)
        {
            ThrowIfCancellationRequested(options);
            string? fastLine = null;
            string lineSeparator;
            CsvLineReadResult readResult;
            if (pendingLines.Count == 0)
            {
                readResult = lineReader.ReadUnquotedRecordOrLine(delimiter, trim, options.CommentCharacter, reusableRecord, out fastLine, out lineSeparator);
            }
            else
            {
                lineSeparator = string.Empty;
                readResult = CsvLineReadResult.Line;
            }

            if (readResult == CsvLineReadResult.EndOfReader)
            {
                break;
            }

            if (readResult == CsvLineReadResult.UnquotedRecord)
            {
                if (ShouldEmitRecord(reusableRecord, allowEmpty))
                {
                    if (!TryPrepareParsedRecord(reusableRecord, options, lineNumber, quotedRecord: false, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    recordAction(new CsvParsedRecord(reusableRecord, startsWithCommentCharacter: false));
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }

                lineNumber++;
                continue;
            }

            var line = pendingLines.Count > 0
                ? ReadLineWithSeparator(lineReader, pendingLines, out lineSeparator)
                : fastLine;
            if (line is null)
            {
                break;
            }

            var startsWithCommentCharacter = IsRawCommentLine(line, options);
            if (TrySkipCommentRecordBeforeParsing(lineReader, pendingLines, startsWithCommentCharacter, line, lineSeparator, options, emittedRecordCount, ref lineNumber))
            {
                lineNumber++;
                continue;
            }

            if (TrySplitUnquotedRecord(line, delimiter, trim, options.QuotesAreData, reusableRecord))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount) &&
                    ShouldEmitRecord(reusableRecord, allowEmpty))
                {
                    if (!TryPrepareParsedRecord(reusableRecord, options, lineNumber, quotedRecord: false, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    recordAction(new CsvParsedRecord(reusableRecord, startsWithCommentCharacter));
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }

                lineNumber++;
                continue;
            }

            try
            {
                if (!TryParseQuotedRecordWithContinuations(lineReader, pendingLines, line, lineSeparator, delimiter, trim, strictQuotes, options, ref lineNumber, reusableQuotedRecord))
                {
                    throw new CsvParseException("Unterminated quoted field.", lineNumber);
                }
            }
            catch (CsvParseException ex) when (HandleParseError(options, ex, lineNumber))
            {
                lineNumber++;
                continue;
            }

            if (ShouldEmitRecord(reusableQuotedRecord, allowEmpty))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount))
                {
                    if (!TryPrepareParsedRecord(reusableQuotedRecord, options, lineNumber, quotedRecord: true, stringCache))
                    {
                        lineNumber++;
                        continue;
                    }

                    recordAction(new CsvParsedRecord(reusableQuotedRecord, startsWithCommentCharacter));
                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }
            }

            lineNumber++;
        }
    }

#if NET8_0_OR_GREATER
    private static void ReadFieldSpansLineOrQuoted<TVisitor>(TextReader reader, CsvParsingSettings options, int recordsToSkip, ref TVisitor fieldVisitor)
        where TVisitor : struct, ICsvFieldSpanVisitor
    {
        var delimiter = GetDelimiterChar(options);
        var trim = options.TrimWhitespace;
        var strictQuotes = options.QuoteParsingMode == CsvQuoteParsingMode.Strict;
        var allowEmpty = options.AllowEmptyLines;
        var lineNumber = 1;
        var emittedRecordCount = 0;
        var recordIndex = 0;
        var reusableQuotedRecord = new List<string>(64);
        var pendingLines = new Queue<CsvLine>();
        var projectedFieldVisitor = fieldVisitor as ICsvProjectedFieldSpanVisitor;
        using var lineReader = new CsvLineReader(reader, options);

        while (pendingLines.Count > 0 || true)
        {
            ThrowIfCancellationRequested(options);
            string? fastLine = null;
            string lineSeparator;
            CsvLineReadResult readResult;
            if (pendingLines.Count == 0)
            {
                // Separators inside quoted fields are consumed by the line reader itself.
                lineNumber = lineReader.PhysicalLineSeparatorsConsumed + 1;
            }

            // Progress reports the physical line on which the record starts.
            int recordStartLineNumber = pendingLines.Count > 0 ? pendingLines.Peek().PhysicalLineNumber : lineNumber;
            if (pendingLines.Count == 0)
            {
                readResult = lineReader.ReadUnquotedFieldSpansOrLine(
                    delimiter,
                    trim,
                    options.CommentCharacter,
                    allowEmpty,
                    recordsToSkip == 0,
                    recordIndex,
                    projectedFieldVisitor,
                    ref fieldVisitor,
                    out var fieldCount,
                    out var isEmptyRecord,
                    out fastLine,
                    out lineSeparator);

                if (readResult == CsvLineReadResult.EndOfReader)
                {
                    break;
                }

                if (readResult == CsvLineReadResult.UnquotedRecord)
                {
                    if (fieldCount != 0 && (allowEmpty || !isEmptyRecord))
                    {
                        if (recordsToSkip > 0)
                        {
                            recordsToSkip--;
                        }
                        else
                        {
                            recordIndex++;
                        }

                        emittedRecordCount++;
                        ReportProgress(options, emittedRecordCount, lineNumber);
                    }

                    lineNumber++;
                    continue;
                }
            }
            else
            {
                lineSeparator = string.Empty;
                readResult = CsvLineReadResult.Line;
            }

            var line = pendingLines.Count > 0
                ? ReadLineWithSeparator(lineReader, pendingLines, out lineSeparator)
                : fastLine;
            if (line is null)
            {
                break;
            }

            var startsWithCommentCharacter = IsRawCommentLine(line, options);
            if (TrySkipCommentRecordBeforeParsing(lineReader, pendingLines, startsWithCommentCharacter, line, lineSeparator, options, emittedRecordCount, ref lineNumber))
            {
                lineNumber++;
                continue;
            }

            if ((options.QuotesAreData || line.IndexOf('"') < 0) && TrySplitUnquotedRecord(line, delimiter, trim, options.QuotesAreData, out var record))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount) &&
                    ShouldEmitRecord(record, allowEmpty))
                {
                    if (recordsToSkip > 0)
                    {
                        recordsToSkip--;
                    }
                    else
                    {
                        VisitParsedFields(record, recordIndex, projectedFieldVisitor, ref fieldVisitor);
                        recordIndex++;
                    }

                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, lineNumber);
                }

                lineNumber++;
                continue;
            }

            try
            {
                if (!TryParseQuotedRecordContinuations(
                        lineReader,
                        pendingLines,
                        line,
                        lineSeparator,
                        delimiter,
                        trim,
                        strictQuotes,
                        reusableQuotedRecord,
                        ref lineNumber) &&
                    !TryParseQuotedRecord(line, delimiter, trim, strictQuotes, lineNumber, reusableQuotedRecord))
                {
                    throw new CsvParseException("Unterminated quoted field.", lineNumber);
                }
            }
            catch (CsvParseException ex) when (HandleParseError(options, ex, lineNumber))
            {
                lineNumber++;
                continue;
            }

            if (ShouldEmitRecord(reusableQuotedRecord, allowEmpty))
            {
                if (!ShouldSkipCommentRecord(startsWithCommentCharacter, line, options, emittedRecordCount))
                {
                    if (recordsToSkip > 0)
                    {
                        recordsToSkip--;
                    }
                    else
                    {
                        VisitParsedFields(reusableQuotedRecord, recordIndex, projectedFieldVisitor, ref fieldVisitor);
                        recordIndex++;
                    }

                    emittedRecordCount++;
                    ReportProgress(options, emittedRecordCount, recordStartLineNumber);
                }
            }

            lineNumber++;
        }
    }

    private static void VisitParsedFields<TVisitor>(
        IReadOnlyList<string> fields,
        int recordIndex,
        ICsvProjectedFieldSpanVisitor? projectedFieldVisitor,
        ref TVisitor fieldVisitor)
        where TVisitor : struct, ICsvFieldSpanVisitor
    {
        for (var fieldIndex = 0; fieldIndex < fields.Count; fieldIndex++)
        {
            if (CsvFieldSpanProjection.ShouldVisitField(projectedFieldVisitor, recordIndex, fieldIndex))
            {
                fieldVisitor.VisitFieldValue(recordIndex, fieldIndex, fields[fieldIndex]);
            }
        }
    }
#endif

    private static bool TrySplitUnquotedRecord(string line, char delimiter, bool trim, bool quotesAreData, out string[] fields)
    {
        var fieldCount = 1;
        for (var i = 0; i < line.Length; i++)
        {
            var value = line[i];
            if (value == '"' && !quotesAreData)
            {
                fields = Array.Empty<string>();
                return false;
            }

            if (value == delimiter)
            {
                fieldCount++;
            }
        }

        fields = new string[fieldCount];
        var fieldIndex = 0;
        var start = 0;
        for (var i = 0; i < line.Length; i++)
        {
            if (line[i] != delimiter)
            {
                continue;
            }

            fields[fieldIndex] = GetUnquotedField(line, start, i - start, trim);
            fieldIndex++;
            start = i + 1;
        }

        fields[fieldIndex] = GetUnquotedField(line, start, line.Length - start, trim);
        return true;
    }

    private static bool TrySplitUnquotedRecord(string line, char delimiter, bool trim, bool quotesAreData, List<string> fields)
    {
        fields.Clear();
        var start = 0;
        for (var i = 0; i < line.Length; i++)
        {
            var value = line[i];
            if (value == '"' && !quotesAreData)
            {
                fields.Clear();
                return false;
            }

            if (value != delimiter)
            {
                continue;
            }

            fields.Add(GetUnquotedField(line, start, i - start, trim));
            start = i + 1;
        }

        fields.Add(GetUnquotedField(line, start, line.Length - start, trim));
        return true;
    }

    private static string GetUnquotedField(string line, int start, int length, bool trim)
    {
        if (length == 0)
        {
            return string.Empty;
        }

        if (!trim)
        {
            return line.Substring(start, length);
        }

        var end = start + length - 1;
        while (start <= end && char.IsWhiteSpace(line[start]))
        {
            start++;
        }

        while (end >= start && char.IsWhiteSpace(line[end]))
        {
            end--;
        }

        if (end < start)
        {
            return string.Empty;
        }

        return line.Substring(start, end - start + 1);
    }

    private static bool ShouldSkipCommentRecord(bool startsWithCommentCharacter, string firstLine, CsvParsingSettings options, int emittedRecordCount)
    {
        if (!options.SkipCommentRows || !startsWithCommentCharacter)
        {
            return false;
        }

        return !CanReadW3CFieldsHeader(options, emittedRecordCount) || !IsW3CFieldsLine(firstLine, options);
    }

    private static bool TrySkipCommentRecordBeforeParsing(CsvLineReader reader, Queue<CsvLine> pendingLines, bool startsWithCommentCharacter, string firstLine, string firstLineSeparator, CsvParsingSettings options, int emittedRecordCount, ref int lineNumber)
    {
        if (!ShouldSkipCommentRecordBeforeParsing(startsWithCommentCharacter, firstLine, options, emittedRecordCount))
        {
            return false;
        }

        var delimiter = GetDelimiterChar(options);
        if (options.QuotesAreData || TryParseQuotedRecordLenient(firstLine, delimiter, options.TrimWhitespace, out _))
        {
            return true;
        }

        var continuations = new List<CsvLine>();
        var state = new QuotedRecordState();
        UpdateQuotedRecordState(firstLine, delimiter, options.TrimWhitespace, ref state);
        int continuationLimit = options.MaxCommentContinuationLines;
        if (continuationLimit <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options), "MaxCommentContinuationLines must be greater than zero.");
        }

        while (continuations.Count < continuationLimit)
        {
            var next = ReadLineWithSeparator(reader, pendingLines, out var nextSeparator);
            if (next == null)
            {
                EnqueueContinuations(pendingLines, continuations);
                return true;
            }

            continuations.Add(new CsvLine(
                next,
                nextSeparator,
                lineNumber + continuations.Count + 1));
            UpdateQuotedRecordState(next, delimiter, options.TrimWhitespace, ref state);
            if (!state.InQuotes)
            {
                lineNumber += continuations.Count;
                return true;
            }

            if (!LooksLikeDelimitedRawComment(firstLine, delimiter) && LooksLikeDelimitedRawComment(next, delimiter))
            {
                EnqueueContinuations(pendingLines, continuations);
                return true;
            }
        }

        EnqueueContinuations(pendingLines, continuations);
        return true;
    }

    private static void EnqueueContinuations(Queue<CsvLine> pendingLines, List<CsvLine> continuations)
    {
        foreach (var continuation in continuations)
        {
            pendingLines.Enqueue(continuation);
        }
    }

    private static bool LooksLikeDelimitedRawComment(string line, char delimiter) =>
        line.IndexOf(delimiter) >= 0 ||
        line.IndexOf(',') >= 0 ||
        line.IndexOf(';') >= 0 ||
        line.IndexOf('|') >= 0 ||
        line.IndexOf('\t') >= 0;

    private static bool ShouldSkipCommentRecordBeforeParsing(bool startsWithCommentCharacter, string firstLine, CsvParsingSettings options, int emittedRecordCount)
    {
        if (!startsWithCommentCharacter)
        {
            return false;
        }

        var canReadW3CFieldsHeader = CanReadW3CFieldsHeader(options, emittedRecordCount) && IsW3CFieldsLine(firstLine, options);
        if (canReadW3CFieldsHeader)
        {
            return false;
        }

        return options.SkipCommentRows ||
            (options.HasHeaderRow &&
                options.Headers is null &&
                options.SkipCommentRowsBeforeHeader &&
                emittedRecordCount <= GetParserInitialRecordsToSkip(options));
    }

    private static bool IsRawCommentLine(string line, CsvParsingSettings options) =>
        line.Length > 0 && line[0] == options.CommentCharacter;

    private static bool CanReadW3CFieldsHeader(CsvParsingSettings options, int emittedRecordCount) =>
        emittedRecordCount <= GetParserInitialRecordsToSkip(options) &&
        options.HasHeaderRow &&
        options.Headers is null &&
        options.RecognizeW3CFieldsHeader;

    private static int GetParserInitialRecordsToSkip(CsvParsingSettings options)
    {
        if (options.SkipInitialRecords < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options), "SkipInitialRecords cannot be negative.");
        }

        return options.SkipInitialRecords;
    }

    private static bool IsW3CFieldsLine(string line, CsvParsingSettings options) =>
        options.RecognizeW3CFieldsHeader && line.StartsWith("#Fields:", StringComparison.OrdinalIgnoreCase);

    private static string? ReadLineWithSeparator(CsvLineReader reader, Queue<CsvLine> pendingLines, out string separator)
    {
        if (pendingLines.Count > 0)
        {
            var pending = pendingLines.Dequeue();
            separator = pending.Separator;
            return pending.Text;
        }

        return reader.ReadLine(out separator);
    }

    private static bool ShouldEmitRecord(IReadOnlyList<string> fields, bool allowEmpty)
    {
        return fields.Count != 0 &&
            (allowEmpty || fields.Count != 1 || fields[0].Length != 0);
    }

    private static void ThrowIfCancellationRequested(CsvParsingSettings options)
    {
        if (options.CancellationToken.CanBeCanceled)
        {
            options.CancellationToken.ThrowIfCancellationRequested();
        }
    }

    private static void ReportProgress(CsvParsingSettings options, long emittedRecordCount, int lineNumber)
    {
        if (options.ProgressCallback is null || options.ProgressReportInterval <= 0)
        {
            return;
        }

        if (emittedRecordCount % options.ProgressReportInterval == 0)
        {
            options.ProgressCallback(new CsvProgress(emittedRecordCount, lineNumber));
        }
    }

    private static bool HandleParseError(CsvParsingSettings options, CsvParseException exception, int lineNumber)
    {
        if (options.ParseErrors is { } errors)
        {
            errors.Add(new CsvParseError(exception.LineNumber ?? lineNumber, exception.Message, exception));
            if (options.MaxParseErrors >= 0 && errors.Count > options.MaxParseErrors)
            {
                throw new CsvParseException($"CSV parse error limit of {options.MaxParseErrors} was exceeded.", lineNumber, exception);
            }
        }

        if (options.ParseErrorAction == CsvParseErrorAction.SkipRow)
        {
            return true;
        }

        throw exception;
    }

    /// <summary>
    /// Skips the record or throws <paramref name="exception"/> as the parser's
    /// <c>catch … when (HandleParseError(…))</c> filters do: past the error limit the original error
    /// is thrown, still collected.
    /// </summary>
    private static void SkipOrThrowParseError(CsvParsingSettings options, CsvParseException exception, int lineNumber)
    {
        bool skip;
        try
        {
            skip = HandleParseError(options, exception, lineNumber);
        }
        catch (CsvParseException)
        {
            skip = false;
        }

        if (!skip)
        {
            throw exception;
        }
    }

    private static void PrepareParsedRecord(string[] fields, CsvParsingSettings options, int lineNumber, bool quotedRecord, CsvStringCache? stringCache)
    {
        for (var i = 0; i < fields.Length; i++)
        {
            fields[i] = PrepareParsedField(fields[i], options, lineNumber, quotedRecord, stringCache);
        }
    }

    private static void PrepareParsedRecord(List<string> fields, CsvParsingSettings options, int lineNumber, bool quotedRecord, CsvStringCache? stringCache)
    {
        for (var i = 0; i < fields.Count; i++)
        {
            fields[i] = PrepareParsedField(fields[i], options, lineNumber, quotedRecord, stringCache);
        }
    }

    private static bool TryPrepareParsedRecord(string[] fields, CsvParsingSettings options, int lineNumber, bool quotedRecord, CsvStringCache? stringCache)
    {
        try
        {
            PrepareParsedRecord(fields, options, lineNumber, quotedRecord, stringCache);
            return true;
        }
        catch (CsvParseException ex) when (HandleParseError(options, ex, lineNumber))
        {
            return false;
        }
    }

    private static bool TryPrepareParsedRecord(List<string> fields, CsvParsingSettings options, int lineNumber, bool quotedRecord, CsvStringCache? stringCache)
    {
        try
        {
            PrepareParsedRecord(fields, options, lineNumber, quotedRecord, stringCache);
            return true;
        }
        catch (CsvParseException ex) when (HandleParseError(options, ex, lineNumber))
        {
            return false;
        }
    }

    private static bool HasFieldLengthLimits(CsvParsingSettings options) =>
        options.MaxFieldLength.HasValue || options.MaxQuotedFieldLength.HasValue;

    /// <summary>
    /// The longest field text a record may hold. Every field of a record whose text contains a quote
    /// is also held to <see cref="CsvParsingSettings.MaxQuotedFieldLength"/>.
    /// </summary>
    private static int GetFieldLengthLimit(CsvParsingSettings options, bool quotedRecord) =>
        Math.Min(
            options.MaxFieldLength ?? int.MaxValue,
            quotedRecord ? options.MaxQuotedFieldLength ?? int.MaxValue : int.MaxValue);

    /// <summary>Describes a field longer than <see cref="GetFieldLengthLimit"/> allows.</summary>
    /// <remarks>
    /// With <see cref="CsvParseErrorAction.SkipRow"/> the field is one more reason to skip its record, so the failure is the parse error
    /// the record is listed with. Otherwise the limit ends the read.
    /// </remarks>
    private static Exception CreateFieldLengthException(CsvParsingSettings options, int length, int lineNumber)
    {
        bool overFieldLength = options.MaxFieldLength is { } maxFieldLength && length > maxFieldLength;
        int? limit = overFieldLength ? options.MaxFieldLength : options.MaxQuotedFieldLength;
        var error = new CsvParseException(
            $"CSV {(overFieldLength ? "field" : "quoted field")} length {length} exceeds the configured maximum of {limit}.", lineNumber);
        if (options.ParseErrorAction == CsvParseErrorAction.SkipRow)
        {
            return error;
        }

        options.ParseErrors?.Add(new CsvParseError(lineNumber, error.Message, error));
        return new OfficeLimitExceededException("csv",
            overFieldLength ? nameof(CsvLoadOptions.MaxFieldLength) : nameof(CsvLoadOptions.MaxQuotedFieldLength),
            limit, length, error.Message, error, detail: "Line " + lineNumber.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>Skips a record with a field over the limits, or ends the read.</summary>
    private static void SkipOrThrowFieldLength(CsvParsingSettings options, int length, int lineNumber)
    {
        Exception failure = CreateFieldLengthException(options, length, lineNumber);
        if (failure is not CsvParseException error)
        {
            throw failure;
        }

        SkipOrThrowParseError(options, error, lineNumber);
    }

    private static string PrepareParsedField(string value, CsvParsingSettings options, int lineNumber, bool quotedField, CsvStringCache? stringCache)
    {
        string? nullMarker = null;
        if (options.DecodesBackslashEscapes)
        {
            nullMarker = options.NullValue;
            // CsvParsingSettings.IsNullMarker recognizes the marker by its instance.
            value = nullMarker is not null && string.Equals(value, nullMarker, StringComparison.Ordinal)
                ? nullMarker
                : CsvBackslashEscapes.Decode(value);
        }

        if (HasFieldLengthLimits(options) && value.Length > GetFieldLengthLimit(options, quotedField))
        {
            throw CreateFieldLengthException(options, value.Length, lineNumber);
        }

        if (options.NormalizeQuotes)
        {
            value = NormalizeSmartQuotes(value);
        }

        // Sharing strings would merge the marker with text that decodes to the same characters.
        return nullMarker is not null && string.Equals(value, nullMarker, StringComparison.Ordinal)
            ? value
            : ReuseFieldString(value, stringCache);
    }

    private static string NormalizeSmartQuotes(string value)
    {
        var replacementIndex = value.IndexOfAny(new[] { '\u2018', '\u2019', '\u201A', '\u201B', '\u201C', '\u201D', '\u201E', '\u201F' });
        if (replacementIndex < 0)
        {
            return value;
        }

        var chars = value.ToCharArray();
        for (var i = replacementIndex; i < chars.Length; i++)
        {
            chars[i] = chars[i] switch
            {
                '\u2018' or '\u2019' or '\u201A' or '\u201B' => '\'',
                '\u201C' or '\u201D' or '\u201E' or '\u201F' => '"',
                _ => chars[i]
            };
        }

        return new string(chars);
    }
}
