using System.Globalization;
using System.Text;

namespace OfficeIMO.Csv;

internal static partial class CsvWriter
{
    // Reuses the canonical quoting/formatting code. Only one encoded record is
    // staged at a time, so asynchronous saving does not duplicate the whole file.
    internal static async Task<long> WriteAsync(TextWriter writer, CsvDocument document,
        CsvSaveOptions options, CancellationToken cancellationToken, string? initialSeparator = null,
        Func<Task>? drainOutput = null)
    {
        string delimiter = GetDelimiterText(options);
        var quoteFields = CreateQuoteFieldSet(options.QuoteFields);
        bool defaultFormatting = delimiter.Length == 1 && options.NullValue == null
            && options.DateTimeFormat == null && !options.ConvertToUtc
            && options.FormulaInjectionPolicy == CsvFormulaInjectionPolicy.Preserve
            && options.ResolvedQuoteMode == CsvQuoteMode.AsNeeded && quoteFields == null && !options.UsesCustomQuoting;
        var buffer = new StringBuilder();
        using var recordWriter = new StringWriter(buffer, CultureInfo.InvariantCulture);
        // Other quote or escape characters rewrite each completed record into the buffer.
        TextWriter recordTarget = CsvQuotingTextWriter.Wrap(recordWriter, options, leaveOpen: true);

        async Task EmitAsync()
        {
            cancellationToken.ThrowIfCancellationRequested();
            recordTarget.Flush();
            if (initialSeparator != null)
            {
#if NET8_0_OR_GREATER
                await writer.WriteAsync(initialSeparator.AsMemory(), cancellationToken).ConfigureAwait(false);
#else
                await writer.WriteAsync(initialSeparator).ConfigureAwait(false);
#endif
                initialSeparator = null;
            }
#if NET8_0_OR_GREATER
            foreach (ReadOnlyMemory<char> chunk in buffer.GetChunks())
                await writer.WriteAsync(chunk, cancellationToken).ConfigureAwait(false);
#else
            await writer.WriteAsync(buffer.ToString()).ConfigureAwait(false);
#endif
            buffer.Clear();
            if (drainOutput != null) await drainOutput().ConfigureAwait(false);
        }

        if (options.IncludeHeaderRow && document.Headers.Count > 0)
        {
            if (delimiter.Length == 1)
                WriteRecord(recordTarget, document.Headers, delimiter[0], options.NewLine,
                    CultureInfo.InvariantCulture, options.FormulaInjectionPolicy, options.ResolvedQuoteMode, quoteFields, document.Headers);
            else
                WriteRecord(recordTarget, document.Headers, delimiter, options.NewLine,
                    CultureInfo.InvariantCulture, options.FormulaInjectionPolicy, options.ResolvedQuoteMode, quoteFields, document.Headers);
            await EmitAsync().ConfigureAwait(false);
        }
        long rows = 0;
        foreach (var row in document.AsEnumerable())
        {
            rows++;
            cancellationToken.ThrowIfCancellationRequested();
            if (defaultFormatting)
                AppendRecordDefault(buffer, row.Values, delimiter[0], options.NewLine, options.ValueCulture);
            else if (delimiter.Length == 1)
                WriteRecord(recordTarget, row.Values, delimiter[0], options.NewLine, options.ValueCulture,
                    options.FormulaInjectionPolicy, options.ResolvedQuoteMode, quoteFields, document.Headers, options.DateTimeFormat, options.ConvertToUtc, options.NullValue);
            else
                WriteRecord(recordTarget, row.Values, delimiter, options.NewLine, options.ValueCulture,
                    options.FormulaInjectionPolicy, options.ResolvedQuoteMode, quoteFields, document.Headers, options.DateTimeFormat, options.ConvertToUtc, options.NullValue);
            await EmitAsync().ConfigureAwait(false);
        }

        if (recordTarget is CsvQuotingTextWriter quoting)
        {
            // A last record without a line break leaves its field open until the rewrite completes.
            quoting.Complete();
            await EmitAsync().ConfigureAwait(false);
        }
#if NET8_0_OR_GREATER
        await writer.FlushAsync(cancellationToken).ConfigureAwait(false);
#else
        cancellationToken.ThrowIfCancellationRequested();
        await writer.FlushAsync().ConfigureAwait(false);
#endif
        return rows;
    }
}
