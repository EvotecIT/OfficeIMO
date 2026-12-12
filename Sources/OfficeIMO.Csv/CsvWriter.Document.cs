using System.Globalization;
using System.Text;

namespace OfficeIMO.Csv;

internal static partial class CsvWriter
{
    public static void Write(TextWriter writer, CsvDocument document, CsvSaveOptions options)
    {
        if (options.UsesCustomQuoting)
        {
            using TextWriter quoting = CsvQuotingTextWriter.Wrap(writer, options, leaveOpen: true);
            WriteCore(quoting, document, options);
            return;
        }

        WriteCore(writer, document, options);
    }

    private static void WriteCore(TextWriter writer, CsvDocument document, CsvSaveOptions options)
    {
        var delimiter = GetDelimiterChar(options);
        var delimiterText = GetDelimiterText(options);
        var culture = options.ValueCulture;
        var includeHeader = options.IncludeHeader;
        var newLine = options.NewLine;
        var formulaInjectionPolicy = options.FormulaInjectionPolicy;
        var quoteMode = options.ResolvedQuoteMode;
        var quoteFields = CreateQuoteFieldSet(options.QuoteFields);

        if (includeHeader && document.Header.Count > 0)
        {
            if (delimiterText.Length == 1)
            {
                WriteRecord(writer, document.Header, delimiter, newLine, CultureInfo.InvariantCulture, formulaInjectionPolicy, quoteMode, quoteFields, document.Header);
            }
            else
            {
                WriteRecord(writer, document.Header, delimiterText, newLine, CultureInfo.InvariantCulture, formulaInjectionPolicy, quoteMode, quoteFields, document.Header);
            }
        }

        if (writer is StringWriter textWriter && delimiterText.Length == 1
            && options.NullValue == null && options.DateTimeFormat == null && !options.ConvertToUtc
            && formulaInjectionPolicy == CsvFormulaInjectionPolicy.Preserve
            && quoteMode == CsvQuoteMode.AsNeeded && quoteFields == null)
        {
            StringBuilder output = textWriter.GetStringBuilder();
            foreach (var row in document.AsEnumerable())
                AppendRecordDefault(output, row.Values, delimiter, newLine, culture);
            return;
        }
        foreach (var row in document.AsEnumerable())
        {
            if (delimiterText.Length == 1)
            {
                WriteRecord(writer, row.Values, delimiter, newLine, culture, formulaInjectionPolicy, quoteMode, quoteFields, document.Header, options.DateTimeFormat, options.ConvertToUtc, options.NullValue);
            }
            else
            {
                WriteRecord(writer, row.Values, delimiterText, newLine, culture, formulaInjectionPolicy, quoteMode, quoteFields, document.Header, options.DateTimeFormat, options.ConvertToUtc, options.NullValue);
            }
        }
    }

}
