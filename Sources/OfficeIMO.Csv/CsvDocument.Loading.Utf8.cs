namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    /// <summary>
    /// Fills an in-memory document through the UTF-8 record reader that data readers use.
    /// Returns false, leaving the document empty, when the options or the input need the general text parser.
    /// </summary>
    private bool TryLoadUtf8Records(Func<Stream?> openUtf8, CsvParsingSettings options)
    {
        if (options.Mode != CsvLoadMode.InMemory || options.DetectDelimiter || options.NormalizeQuotes ||
            !CanUseUtf8StreamDataReader(options) ||
            // A strict decoder refuses the whole input, including skipped comments and records, which only the
            // general parser decodes.
            options.Encoding?.DecoderFallback is DecoderExceptionFallback ||
            (options.HasHeaderRow && options.Headers is null && options.SkipInitialRecords != 0))
        {
            return false;
        }

        string[]? explicitHeader = NormalizeExplicitHeader(options);
        Stream? stream = openUtf8();
        if (stream is null) return false;
        if (!CsvParser.CsvUtf8StreamDataReaderRowSource.TryCreate(stream, options, out var source))
        {
            stream.Dispose();
            return false;
        }

        int reportedErrors = options.ParseErrors?.Count ?? 0;
        using CsvParser.CsvUtf8StreamDataReaderRowSource rows = source!;
        if (explicitHeader is not null || !options.HasHeaderRow)
        {
            if (explicitHeader is not null) AssignHeader(AppendStaticColumnsToHeader(explicitHeader, options));
            for (int skipped = GetInitialRecordsToSkip(options); skipped > 0; skipped--)
            {
                if (!rows.Read()) return true;
            }

            if (!rows.Read()) return true;
            int columnCount = explicitHeader?.Length ?? rows.FieldCount;
            if (explicitHeader is null) AssignHeader(AppendStaticColumnsToHeader(GenerateDefaultHeader(columnCount), options));
            // The first row is already read, so its width is checked here instead of by the reader.
            if (rows.FieldCount != columnCount && options.ColumnCountMismatchPolicy == CsvColumnCountMismatchPolicy.Strict)
            {
                throw new CsvException($"Row contains {rows.FieldCount} values but header defines {columnCount} columns.");
            }

            AddUtf8Row(rows, Math.Min(columnCount, rows.FieldCount), columnCount, options);
            AddUtf8Rows(rows, columnCount, options);
            return true;
        }

        rows.HoldProgress();
        if (!rows.Read()) return true;
        var first = new string[rows.FieldCount];
        for (int index = 0; index < first.Length; index++) first[index] = rows.GetString(index);
        if (ShouldUseGeneralDataReaderForFirstHeaderRecord(first, options))
        {
            // The general parser reads the input again and reports the same errors and progress.
            options.ParseErrors?.RemoveRange(reportedErrors, options.ParseErrors.Count - reportedErrors);
            return false;
        }

        rows.ReleaseProgress();
        IReadOnlyList<string> header = NormalizeParsedHeader(first, options);
        AssignHeader(AppendStaticColumnsToHeader(header, options));
        AddUtf8Rows(rows, header.Count, options);
        return true;
    }

    private void AddUtf8Rows(CsvParser.CsvUtf8StreamDataReaderRowSource rows, int columnCount, CsvParsingSettings options)
    {
        rows.SetSourceColumnCount(columnCount);
        while (rows.Read()) AddUtf8Row(rows, columnCount, columnCount, options);
        _rowsAreParsedStringsOnly = _rows.Count > 0 && options.NullValue is null && options.StaticColumns is not { Count: > 0 };
    }

    private void AddUtf8Row(CsvParser.CsvUtf8StreamDataReaderRowSource rows, int fieldCount, int columnCount, CsvParsingSettings options)
    {
        string? nullValue = options.NullValue;
        var values = new object?[_header.Count];
        for (int index = 0; index < columnCount; index++)
        {
            values[index] = index >= fieldCount || rows.IsMissing(index)
                ? string.Empty
                : nullValue is not null && rows.IsNull(index, nullValue) ? null : rows.GetString(index);
        }

        if (options.StaticColumns is { Count: > 0 } staticColumns)
        {
            int index = columnCount;
            foreach (var staticColumn in staticColumns) values[index++] = staticColumn.Value;
        }

        _rows.Add(new CsvRow(this, values));
    }
}
