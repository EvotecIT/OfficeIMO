#if NET8_0_OR_GREATER
using CsvDataReaderTextRowSource = OfficeIMO.Csv.CsvParser.CsvTextDataReaderRowSource;
#else
using CsvDataReaderTextRowSource = OfficeIMO.Csv.ICsvDataReaderTextRowSource;
#endif

namespace OfficeIMO.Csv;

internal sealed class CsvStreamingSource
{
    private readonly Func<TextReader> _readerFactory;
    private readonly CsvParsingSettings _options;
    private readonly int _skipRecordCount;
    private readonly int _headerCount;
    private readonly string? _sourceText;

    public CsvStreamingSource(Func<TextReader> readerFactory, CsvParsingSettings options, int skipRecordCount, int headerCount, string? sourceText = null)
    {
        _readerFactory = readerFactory;
        _options = options.Clone();
        _skipRecordCount = skipRecordCount;
        _headerCount = headerCount;
        _sourceText = sourceText;
    }

    public CsvParsingSettings Options => _options;

    /// <summary>Settings for one pass over the source, with its own skipped-record list so MaxParseErrors applies per pass.</summary>
    public CsvParsingSettings ForRead()
    {
        var read = _options.Clone();
        read.ParseErrors = read.ParseErrorAction == CsvParseErrorAction.SkipRow ? new List<CsvParseError>() : null;
        return read;
    }

    /// <summary>Settings for a sampling pass; the read that follows parses the same records and reports them.</summary>
    public CsvParsingSettings ForProbe()
    {
        var probe = _options.Clone();
        probe.ParseErrors = null;
        return probe;
    }

    public int SourceColumnCount => _headerCount - (_options.StaticColumns?.Count ?? 0);

    public bool CanCreateDataReaderTextRowSource
    {
        get
        {
#if NET8_0_OR_GREATER
            return _sourceText is not null && CsvParser.CanReadDataReaderRowsFromText(_sourceText, _options);
#else
            return false;
#endif
        }
    }

    public bool TryCreateDataReaderTextRowSource(CsvParsingSettings options, out CsvDataReaderTextRowSource? rows)
    {
#if NET8_0_OR_GREATER
        if (CanCreateDataReaderTextRowSource)
        {
            rows = new CsvParser.CsvTextDataReaderRowSource(_sourceText!, options, _skipRecordCount, SourceColumnCount);
            return true;
        }
#endif

        rows = null;
        return false;
    }

    public IEnumerable<object?[]> ReadRows(CsvParsingSettings options)
    {
        using var reader = _readerFactory();
        var skipped = 0;
        foreach (var record in CsvParser.Parse(reader, options))
        {
            if (skipped < _skipRecordCount)
            {
                skipped++;
                continue;
            }

            yield return CsvDocument.BuildParsedObjectValues(record, _headerCount, options);
        }
    }

    internal IEnumerable<object?[]> ReadReusableRows(CsvParsingSettings options)
    {
        using var reader = _readerFactory();
        var skipped = 0;
        object?[]? row = null;
        foreach (var record in CsvParser.ParseReusable(reader, options))
        {
            if (skipped < _skipRecordCount)
            {
                skipped++;
                continue;
            }

            row = CsvDocument.FillParsedObjectValues(record, _headerCount, options, row);
            yield return row;
        }
    }

    internal IEnumerable<IReadOnlyList<string>> ReadReusableStringRows(CsvParsingSettings options)
    {
        using var reader = _readerFactory();
        var skipped = 0;
        foreach (var record in CsvParser.ParseReusable(reader, options))
        {
            if (skipped < _skipRecordCount)
            {
                skipped++;
                continue;
            }

            yield return record;
        }
    }
}
