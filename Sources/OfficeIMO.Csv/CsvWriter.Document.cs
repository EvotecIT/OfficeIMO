using System.Globalization;
using System.Text;

namespace OfficeIMO.Csv;

internal static partial class CsvWriter
{
    /// <returns>The number of data rows written.</returns>
    public static long Write(TextWriter writer, CsvDocument document, CsvSaveOptions options)
    {
        if (options.UsesCustomQuoting)
        {
            using TextWriter quoting = CsvQuotingTextWriter.Wrap(writer, options, leaveOpen: true);
            return WriteCore(quoting, document, options);
        }

        return WriteCore(writer, document, options);
    }

    private static long WriteCore(TextWriter writer, CsvDocument document, CsvSaveOptions options)
    {
        var delimiter = GetDelimiterChar(options);
        var delimiterText = GetDelimiterText(options);
        var culture = options.ValueCulture;
        var newLine = options.NewLine;
        var formulaInjectionPolicy = options.FormulaInjectionPolicy;
        var quoteMode = options.ResolvedQuoteMode;
        var quoteFields = CreateQuoteFieldSet(options.QuoteFields);

        WriteHeader(writer, document, options, delimiter, delimiterText, quoteFields);

        long rows = 0;
        bool defaultText = UsesDefaultRecordText(options, delimiterText, quoteFields);
        if (writer is StringWriter textWriter && defaultText)
        {
            StringBuilder output = textWriter.GetStringBuilder();
            foreach (var row in document.AsEnumerable())
            {
                AppendRecordDefault(output, row.Values, delimiter, newLine, culture);
                rows++;
            }
            return rows;
        }
        var buffer = new StringBuilder();
        foreach (var row in document.AsEnumerable())
        {
            rows++;
            if (defaultText)
            {
                WriteRecordBufferedDefault(writer, buffer, row.Values, delimiter, newLine, culture);
            }
            else if (delimiterText.Length == 1)
            {
                WriteRecordBuffered(writer, buffer, row.Values, delimiter, newLine, culture, formulaInjectionPolicy, quoteMode, quoteFields, document.Headers, options.DateTimeFormat, options.ConvertToUtc, options.NullValue);
            }
            else
            {
                WriteRecordBuffered(writer, buffer, row.Values, delimiterText, newLine, culture, formulaInjectionPolicy, quoteMode, quoteFields, document.Headers, options.DateTimeFormat, options.ConvertToUtc, options.NullValue);
            }
        }
        return rows;
    }

    private static void WriteHeader(TextWriter writer, CsvDocument document, CsvSaveOptions options, char delimiter, string delimiterText, HashSet<string>? quoteFields)
    {
        if (!options.IncludeHeaderRow || document.Headers.Count == 0) return;

        if (delimiterText.Length == 1)
        {
            WriteRecord(writer, document.Headers, delimiter, options.NewLine, CultureInfo.InvariantCulture, options.FormulaInjectionPolicy, options.ResolvedQuoteMode, quoteFields, document.Headers);
        }
        else
        {
            WriteRecord(writer, document.Headers, delimiterText, options.NewLine, CultureInfo.InvariantCulture, options.FormulaInjectionPolicy, options.ResolvedQuoteMode, quoteFields, document.Headers);
        }
    }

    private static bool UsesDefaultRecordText(CsvSaveOptions options, string delimiterText, HashSet<string>? quoteFields) =>
        delimiterText.Length == 1
        && options.NullValue == null && options.DateTimeFormat == null && !options.ConvertToUtc
        && options.FormulaInjectionPolicy == CsvFormulaInjectionPolicy.Preserve
        && options.ResolvedQuoteMode == CsvQuoteMode.AsNeeded && quoteFields == null;

#if NET8_0_OR_GREATER
    private const int InMemoryBatchCharacters = 16 * 1024;

    /// <summary>
    /// Writes rows held in memory straight into the result string, or returns null when the options need the general
    /// writer. A first pass formats the rows into a small reused builder only to count the characters; the second
    /// formats them again into the string itself. The text therefore never sits in builder chunks that the garbage
    /// collector has to promote, and no second full-size copy exists next to the result.
    /// </summary>
    internal static string? TryWriteInMemoryToString(CsvDocument document, CsvSaveOptions options)
    {
        if (options.UsesCustomQuoting || document.InMemoryRows is not { } rows) return null;
        var delimiterText = GetDelimiterText(options);
        var quoteFields = CreateQuoteFieldSet(options.QuoteFields);
        if (!UsesDefaultRecordText(options, delimiterText, quoteFields) || !HasOnlyRepeatableValues(rows)) return null;

        var text = new InMemoryText(document, rows, options, GetDelimiterChar(options), delimiterText, quoteFields);
        long length = 0;
        for (text.Reset(); text.FillBatch();) length += text.Batch.Length;
        if (length > Array.MaxLength) return null;

        try
        {
            return string.Create((int)length, text, static (destination, state) =>
            {
                int written = 0;
                for (state.Reset(); state.FillBatch();)
                {
                    StringBuilder batch = state.Batch;
                    // A value that formats differently the second time cannot fit the counted length.
                    if (batch.Length > destination.Length - written) throw new InMemoryTextChangedException();
                    batch.CopyTo(0, destination.Slice(written), batch.Length);
                    written += batch.Length;
                }
                if (written != destination.Length) throw new InMemoryTextChangedException();
            });
        }
        catch (InMemoryTextChangedException)
        {
            return null;
        }
    }

    /// <summary>
    /// The two passes format every value twice, so they are used only when every value is a type whose text is the
    /// same each time; a custom <see cref="object.ToString"/> is left to the general writer, which formats it once.
    /// </summary>
    private static bool HasOnlyRepeatableValues(List<CsvRow> rows)
    {
        foreach (CsvRow row in rows)
            foreach (object? value in row.Values)
                if (value is not (null or string or bool or char or byte or sbyte or short or ushort or int or uint or long or ulong
                    or float or double or decimal or DateTime or DateTimeOffset or TimeSpan or Guid or Enum
                    or DateOnly or TimeOnly))
                    return false;
        return true;
    }

    private sealed class InMemoryText(CsvDocument document, List<CsvRow> rows, CsvSaveOptions options, char delimiter, string delimiterText, HashSet<string>? quoteFields)
    {
        private int _next = -1;

        internal StringBuilder Batch { get; } = new(InMemoryBatchCharacters + 1024);

        internal void Reset() => _next = -1;

        /// <summary>Formats the header, then rows, into <see cref="Batch"/> until it is full; false once nothing is left.</summary>
        internal bool FillBatch()
        {
            Batch.Clear();
            if (_next < 0)
            {
                using (var header = new StringWriter(Batch, CultureInfo.InvariantCulture))
                    WriteHeader(header, document, options, delimiter, delimiterText, quoteFields);
                _next = 0;
            }

            CultureInfo culture = options.ValueCulture;
            string newLine = options.NewLine;
            while (_next < rows.Count && Batch.Length < InMemoryBatchCharacters)
                AppendRecordDefault(Batch, rows[_next++].Values, delimiter, newLine, culture);
            return Batch.Length > 0;
        }
    }

    private sealed class InMemoryTextChangedException : Exception;
#endif
}
