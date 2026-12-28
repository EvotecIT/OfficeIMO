using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Csv;

internal static partial class CsvWriter
{
#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> DefaultCommaQuoteCharacters =
        System.Buffers.SearchValues.Create(new[] { '"', ',', '\r', '\n' });

    // Initialize these only when a non-comma export needs them.
    private static class NonCommaQuoteCharacters
    {
        static NonCommaQuoteCharacters() { }

        internal static readonly System.Buffers.SearchValues<char> Semicolon =
            System.Buffers.SearchValues.Create("\";\r\n");
        internal static readonly System.Buffers.SearchValues<char> Tab =
            System.Buffers.SearchValues.Create("\"\t\r\n");
    }
#endif

    internal static bool UsesTextDelimiter(CsvSaveOptions options) =>
        !string.IsNullOrEmpty(options.DelimiterText) && options.DelimiterText!.Length > 1;

    internal static char GetDelimiterChar(CsvSaveOptions options) =>
        string.IsNullOrEmpty(options.DelimiterText)
            ? options.DelimiterChar
            : options.DelimiterText![0];

    internal static string GetDelimiterText(CsvSaveOptions options) =>
        string.IsNullOrEmpty(options.DelimiterText)
            ? options.DelimiterChar.ToString()
            : options.DelimiterText!;

    internal static HashSet<string>? CreateQuoteFieldSet(IList<string>? quoteFields)
    {
        if (quoteFields == null || quoteFields.Count == 0)
        {
            return null;
        }

        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var field in quoteFields)
        {
            if (!string.IsNullOrWhiteSpace(field))
            {
                set.Add(field);
            }
        }

        return set.Count == 0 ? null : set;
    }

    internal static void WriteRecord(
        TextWriter writer,
        IEnumerable<object?> values,
        char delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        var first = true;
        var index = 0;
        foreach (var value in values)
        {
            if (!first)
            {
                writer.Write(delimiter);
            }
            else
            {
                first = false;
            }

            var text = FormatValue(value, culture, dateTimeFormat, useUtc, nullValue);
            if (ShouldEscapeFormulaValue(value, formulaInjectionPolicy))
            {
                text = ApplyFormulaInjectionPolicy(text, formulaInjectionPolicy);
            }

            WriteEscaped(writer, text, delimiter, FieldQuoteMode(value, quoteMode), ShouldQuoteField(quoteFields, fieldNames, index));
            index++;
        }

        writer.Write(newLine);
    }

    internal static void WriteRecord<T>(
        TextWriter writer,
        IReadOnlyList<T> values,
        char delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        for (var i = 0; i < values.Count; i++)
        {
            if (i > 0)
            {
                writer.Write(delimiter);
            }

            var value = values[i];
            var text = FormatValue(value, culture, dateTimeFormat, useUtc, nullValue);
            if (ShouldEscapeFormulaValue(value, formulaInjectionPolicy))
            {
                text = ApplyFormulaInjectionPolicy(text, formulaInjectionPolicy);
            }

            WriteEscaped(writer, text, delimiter, FieldQuoteMode(value, quoteMode), ShouldQuoteField(quoteFields, fieldNames, i));
        }

        writer.Write(newLine);
    }

    internal static void WriteRecord<T>(
        TextWriter writer,
        IReadOnlyList<T> values,
        string delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        for (var i = 0; i < values.Count; i++)
        {
            if (i > 0)
            {
                writer.Write(delimiter);
            }

            var value = values[i];
            var text = FormatValue(value, culture, dateTimeFormat, useUtc, nullValue);
            if (ShouldEscapeFormulaValue(value, formulaInjectionPolicy))
            {
                text = ApplyFormulaInjectionPolicy(text, formulaInjectionPolicy);
            }

            WriteEscaped(writer, text, delimiter, FieldQuoteMode(value, quoteMode), ShouldQuoteField(quoteFields, fieldNames, i));
        }

        writer.Write(newLine);
    }

    internal static void WriteRecordBuffered<T>(
        TextWriter writer,
        StringBuilder buffer,
        IReadOnlyList<T> values,
        char delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        buffer.Clear();
        for (var i = 0; i < values.Count; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValue(buffer, values[i], delimiter, culture, formulaInjectionPolicy, quoteMode, ShouldQuoteField(quoteFields, fieldNames, i), dateTimeFormat, useUtc, nullValue);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteRecordBuffered<T>(
        TextWriter writer,
        StringBuilder buffer,
        IReadOnlyList<T> values,
        string delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        buffer.Clear();
        for (var i = 0; i < values.Count; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValue(buffer, values[i], delimiter, culture, formulaInjectionPolicy, quoteMode, ShouldQuoteField(quoteFields, fieldNames, i), dateTimeFormat, useUtc, nullValue);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteRecordBuffered(
        TextWriter writer,
        StringBuilder buffer,
        object?[] values,
        char delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        buffer.Clear();
        for (var i = 0; i < values.Length; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValue(buffer, values[i], delimiter, culture, formulaInjectionPolicy, quoteMode, ShouldQuoteField(quoteFields, fieldNames, i), dateTimeFormat, useUtc, nullValue);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteRecordBufferedDefault(
        TextWriter writer,
        StringBuilder buffer,
        object?[] values,
        char delimiter,
        string newLine,
        CultureInfo culture)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        buffer.Clear();
        for (var i = 0; i < values.Length; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValueDefault(buffer, values[i], delimiter, culture);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void AppendRecordDefault(
        StringBuilder buffer,
        object?[] values,
        char delimiter,
        string newLine,
        CultureInfo culture)
    {
        for (var i = 0; i < values.Length; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValueDefault(buffer, values[i], delimiter, culture);
        }

        buffer.Append(newLine);
    }

    internal static void WriteRecordBufferedDefault(
        TextWriter writer,
        StringBuilder buffer,
        string?[] values,
        char delimiter,
        string newLine)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        buffer.Clear();
        for (var i = 0; i < values.Length; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedTextDefault(buffer, values[i], delimiter);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void AppendRecordDefault(
        StringBuilder buffer,
        string?[] values,
        char delimiter,
        string newLine)
    {
        for (var i = 0; i < values.Length; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedTextDefault(buffer, values[i], delimiter);
        }

        buffer.Append(newLine);
    }

    internal static void WriteRecordBufferedDefault<TState>(
        TextWriter writer,
        StringBuilder buffer,
        int valueCount,
        TState state,
        Func<TState, int, object?> valueAccessor,
        char delimiter,
        string newLine,
        CultureInfo culture)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        ArgumentNullException.ThrowIfNull(valueAccessor);

        buffer.Clear();
        for (var i = 0; i < valueCount; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValueDefault(buffer, valueAccessor(state, i), delimiter, culture);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteRecordBufferedDefault<TState>(
        TextWriter writer,
        StringBuilder buffer,
        int valueCount,
        TState state,
        Func<TState, int, string?> valueAccessor,
        char delimiter,
        string newLine)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        ArgumentNullException.ThrowIfNull(valueAccessor);

        buffer.Clear();
        for (var i = 0; i < valueCount; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedTextDefault(buffer, valueAccessor(state, i), delimiter);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteRecordDefault(
        TextWriter writer,
        string?[] values,
        char delimiter,
        string newLine)
    {
        for (var i = 0; i < values.Length; i++)
        {
            if (i > 0)
            {
                writer.Write(delimiter);
            }

            WriteEscapedDefault(writer, values[i], delimiter);
        }

        writer.Write(newLine);
    }

    internal static void WriteRecordDefaultAdaptive(
        TextWriter writer,
        StringBuilder buffer,
        string?[] values,
        char delimiter,
        string newLine)
    {
        if (!TextRowNeedsEscaping(values, delimiter))
        {
            WritePlainTextRecordBuffered(writer, buffer, values, delimiter, newLine);
            return;
        }

        WriteRecordBufferedDefault(writer, buffer, values, delimiter, newLine);
    }

    internal static void WriteRecordBufferedAlwaysQuoted(
        TextWriter writer,
        StringBuilder buffer,
        object?[] values,
        char delimiter,
        string newLine,
        CultureInfo culture)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        buffer.Clear();
        for (var i = 0; i < values.Length; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendAlwaysQuotedValue(buffer, values[i], culture);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteRecordBufferedAlwaysQuoted(
        TextWriter writer,
        StringBuilder buffer,
        string?[] values,
        char delimiter,
        string newLine)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        buffer.Clear();
        for (var i = 0; i < values.Length; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendAlwaysQuotedTextValue(buffer, values[i]);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteRecordBufferedAlwaysQuoted<TState>(
        TextWriter writer,
        StringBuilder buffer,
        int valueCount,
        TState state,
        Func<TState, int, string?> valueAccessor,
        char delimiter,
        string newLine)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        ArgumentNullException.ThrowIfNull(valueAccessor);

        buffer.Clear();
        for (var i = 0; i < valueCount; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendAlwaysQuotedTextValue(buffer, valueAccessor(state, i));
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteRecordBufferedAlwaysQuoted(
        TextWriter writer,
        StringBuilder buffer,
        IReadOnlyList<string> values,
        char delimiter,
        string newLine,
        CultureInfo culture)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        buffer.Clear();
        for (var i = 0; i < values.Count; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendAlwaysQuotedValue(buffer, values[i], culture);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }


    internal static void WriteRecord<TState>(
        TextWriter writer,
        int valueCount,
        TState state,
        Func<TState, int, object?> valueAccessor,
        char delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        ArgumentNullException.ThrowIfNull(valueAccessor);

        for (var i = 0; i < valueCount; i++)
        {
            if (i > 0)
            {
                writer.Write(delimiter);
            }

            var value = valueAccessor(state, i);
            var text = FormatValue(value, culture, dateTimeFormat, useUtc, nullValue);
            if (ShouldEscapeFormulaValue(value, formulaInjectionPolicy))
            {
                text = ApplyFormulaInjectionPolicy(text, formulaInjectionPolicy);
            }

            WriteEscaped(writer, text, delimiter, FieldQuoteMode(value, quoteMode), ShouldQuoteField(quoteFields, fieldNames, i));
        }

        writer.Write(newLine);
    }

    internal static void WriteRecordBuffered<TState>(
        TextWriter writer,
        StringBuilder buffer,
        int valueCount,
        TState state,
        Func<TState, int, object?> valueAccessor,
        char delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        ArgumentNullException.ThrowIfNull(valueAccessor);

        buffer.Clear();
        for (var i = 0; i < valueCount; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValue(buffer, valueAccessor(state, i), delimiter, culture, formulaInjectionPolicy, quoteMode, ShouldQuoteField(quoteFields, fieldNames, i), dateTimeFormat, useUtc, nullValue);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteRecordBuffered<TState>(
        TextWriter writer,
        StringBuilder buffer,
        int valueCount,
        TState state,
        Func<TState, int, object?> valueAccessor,
        string delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        ArgumentNullException.ThrowIfNull(valueAccessor);

        buffer.Clear();
        for (var i = 0; i < valueCount; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValue(buffer, valueAccessor(state, i), delimiter, culture, formulaInjectionPolicy, quoteMode, ShouldQuoteField(quoteFields, fieldNames, i), dateTimeFormat, useUtc, nullValue);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteTextRecordBuffered<TState>(
        TextWriter writer,
        StringBuilder buffer,
        int valueCount,
        TState state,
        Func<TState, int, string?> valueAccessor,
        char delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        ArgumentNullException.ThrowIfNull(valueAccessor);

        buffer.Clear();
        for (var i = 0; i < valueCount; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValue(buffer, valueAccessor(state, i), delimiter, culture, formulaInjectionPolicy, quoteMode, ShouldQuoteField(quoteFields, fieldNames, i), dateTimeFormat, useUtc, nullValue);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static void WriteTextRecordBuffered<TState>(
        TextWriter writer,
        StringBuilder buffer,
        int valueCount,
        TState state,
        Func<TState, int, string?> valueAccessor,
        string delimiter,
        string newLine,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        ISet<string>? quoteFields,
        IReadOnlyList<string>? fieldNames,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        ArgumentNullException.ThrowIfNull(buffer);

        ArgumentNullException.ThrowIfNull(valueAccessor);

        buffer.Clear();
        for (var i = 0; i < valueCount; i++)
        {
            if (i > 0)
            {
                buffer.Append(delimiter);
            }

            AppendEscapedValue(buffer, valueAccessor(state, i), delimiter, culture, formulaInjectionPolicy, quoteMode, ShouldQuoteField(quoteFields, fieldNames, i), dateTimeFormat, useUtc, nullValue);
        }

        WriteBufferedRecordLine(writer, buffer, newLine);
    }

    internal static string FormatValue(object? value, CultureInfo culture, string? dateTimeFormat = null, bool useUtc = false, string? nullValue = null)
    {
        if (value is null || ReferenceEquals(value, DBNull.Value))
        {
            return nullValue ?? string.Empty;
        }

        if (value is byte[] bytes) return Convert.ToBase64String(bytes);

        if (value is DateTime dateTime)
        {
            if (useUtc)
            {
                dateTime = dateTime.ToUniversalTime();
            }

            return string.IsNullOrEmpty(dateTimeFormat)
                ? OfficeRoundTripText.Format(dateTime)
                : dateTime.ToString(dateTimeFormat, culture);
        }

        if (value is DateTimeOffset dateTimeOffset)
        {
            if (useUtc)
            {
                dateTimeOffset = dateTimeOffset.ToUniversalTime();
            }

            return string.IsNullOrEmpty(dateTimeFormat)
                ? OfficeRoundTripText.Format(dateTimeOffset)
                : dateTimeOffset.ToString(dateTimeFormat, culture);
        }

        if (OfficeRoundTripText.TryFormat(value, culture, out string roundTripText))
        {
            return roundTripText;
        }

        if (value is IFormattable formattable)
        {
            return formattable.ToString(null, culture);
        }

        return value.ToString() ?? string.Empty;
    }

    private static bool IsKnownCsvSafeSpanFormattedValue(object value)
    {
        return value is decimal
            or int
            or DateTime
            or double
            or long
            or DateTimeOffset
            or Guid
            or TimeSpan
            or float
            or byte
            or sbyte
            or short
            or ushort
            or uint
            or ulong;
    }

    private static bool ShouldEscapeFormulaValue(
        object? value,
        CsvFormulaInjectionPolicy formulaInjectionPolicy)
    {
        if (formulaInjectionPolicy != CsvFormulaInjectionPolicy.Escape)
        {
            return false;
        }

        return value is null || ReferenceEquals(value, DBNull.Value) || !IsFormulaSafeTypedValue(value);
    }

    private static bool IsFormulaSafeTypedValue(object value)
    {
        if (value is bool or CsvNumericText || IsKnownCsvSafeSpanFormattedValue(value))
        {
            return true;
        }

#if NET6_0_OR_GREATER
        return value is DateOnly or TimeOnly;
#else
        return false;
#endif
    }

    internal static void WriteBufferedRecordLine(TextWriter writer, StringBuilder buffer, string newLine)
    {
#if NET6_0_OR_GREATER
        if (string.Equals(newLine, writer.NewLine, StringComparison.Ordinal))
        {
            writer.WriteLine(buffer);
            return;
        }

        writer.Write(buffer);
        writer.Write(newLine);
#else
        if (string.Equals(newLine, writer.NewLine, StringComparison.Ordinal))
        {
            writer.WriteLine(buffer.ToString());
            return;
        }

        buffer.Append(newLine);
        writer.Write(buffer.ToString());
#endif
    }

    private static void AppendEscapedValue(
        StringBuilder buffer,
        object? value,
        char delimiter,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        bool forceQuote,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        if (value is null || ReferenceEquals(value, DBNull.Value))
        {
            if (nullValue is not null)
            {
                var nullText = nullValue;
                if (formulaInjectionPolicy == CsvFormulaInjectionPolicy.Escape)
                {
                    nullText = ApplyFormulaInjectionPolicy(nullText, formulaInjectionPolicy);
                }

                WriteEscaped(buffer, nullText, delimiter, FieldQuoteMode(value, quoteMode), forceQuote);
            }
            else if (quoteMode < CsvQuoteMode.Never && (quoteMode == CsvQuoteMode.Always || forceQuote))
            {
                buffer.Append("\"\"");
            }

            return;
        }

        if (value is string text)
        {
            if (ShouldEscapeFormulaValue(value, formulaInjectionPolicy))
            {
                text = ApplyFormulaInjectionPolicy(text, formulaInjectionPolicy);
            }

            WriteEscaped(buffer, text, delimiter, quoteMode, forceQuote);
            return;
        }

        if ((dateTimeFormat is not null || useUtc) &&
            (value is DateTime || value is DateTimeOffset))
        {
            var formattedDate = FormatValue(value, culture, dateTimeFormat, useUtc, nullValue);
            if (ShouldEscapeFormulaValue(value, formulaInjectionPolicy))
            {
                formattedDate = ApplyFormulaInjectionPolicy(formattedDate, formulaInjectionPolicy);
            }

            WriteEscaped(buffer, formattedDate, delimiter, quoteMode, forceQuote);
            return;
        }

#if NET6_0_OR_GREATER
        if (value is bool boolValue)
        {
            AppendEscapedSpan(buffer, boolValue ? "True" : "False", delimiter, prefixApostrophe: false, quoteMode, forceQuote);
            return;
        }

        if (value is ISpanFormattable spanFormattable)
        {
            Span<char> destination = stackalloc char[128];
            if (TryFormatDefault(spanFormattable, destination, out var charsWritten, culture))
            {
                var formattedSpan = destination[..charsWritten];
                var prefixApostrophe = ShouldEscapeFormulaValue(value, formulaInjectionPolicy) && StartsWithFormulaTrigger(formattedSpan);
                AppendEscapedSpan(buffer, formattedSpan, delimiter, prefixApostrophe, quoteMode, forceQuote);
                return;
            }
        }
#endif

        var formatted = FormatValue(value, culture);
        if (ShouldEscapeFormulaValue(value, formulaInjectionPolicy))
        {
            formatted = ApplyFormulaInjectionPolicy(formatted, formulaInjectionPolicy);
        }

        WriteEscaped(buffer, formatted, delimiter, quoteMode, forceQuote);
    }

    private static void AppendEscapedValue(
        StringBuilder buffer,
        object? value,
        string delimiter,
        CultureInfo culture,
        CsvFormulaInjectionPolicy formulaInjectionPolicy,
        CsvQuoteMode quoteMode,
        bool forceQuote,
        string? dateTimeFormat = null,
        bool useUtc = false,
        string? nullValue = null)
    {
        if (value is null || ReferenceEquals(value, DBNull.Value))
        {
            if (nullValue is not null)
            {
                string nullText = ShouldEscapeFormulaValue(value, formulaInjectionPolicy)
                    ? ApplyFormulaInjectionPolicy(nullValue, formulaInjectionPolicy)
                    : nullValue;
                WriteEscaped(buffer, nullText, delimiter, FieldQuoteMode(value, quoteMode), forceQuote);
            }
            else if (quoteMode < CsvQuoteMode.Never && (quoteMode == CsvQuoteMode.Always || forceQuote))
            {
                buffer.Append("\"\"");
            }

            return;
        }

        if (value is string text)
        {
            if (ShouldEscapeFormulaValue(value, formulaInjectionPolicy))
                text = ApplyFormulaInjectionPolicy(text, formulaInjectionPolicy);
            WriteEscaped(buffer, text, delimiter, quoteMode, forceQuote);
            return;
        }

#if NET6_0_OR_GREATER
        if (value is bool boolValue)
        {
            AppendEscapedSpan(buffer, boolValue ? "True" : "False", delimiter,
                prefixApostrophe: false, quoteMode, forceQuote);
            return;
        }

        if (value is DateTime dateTime)
        {
            if (useUtc) dateTime = dateTime.ToUniversalTime();
            Span<char> destination = stackalloc char[128];
            if (TryFormatDate(dateTime, destination, out int written, dateTimeFormat, culture))
            {
                AppendEscapedSpan(buffer, destination[..written], delimiter,
                    prefixApostrophe: false, quoteMode, forceQuote);
                return;
            }
        }
        else if (value is DateTimeOffset dateTimeOffset)
        {
            if (useUtc) dateTimeOffset = dateTimeOffset.ToUniversalTime();
            Span<char> destination = stackalloc char[128];
            if (string.IsNullOrEmpty(dateTimeFormat)
                    ? TryFormatRoundTrip(dateTimeOffset, destination, out int written)
                    : dateTimeOffset.TryFormat(destination, out written, dateTimeFormat.AsSpan(), culture))
            {
                AppendEscapedSpan(buffer, destination[..written], delimiter,
                    prefixApostrophe: false, quoteMode, forceQuote);
                return;
            }
        }
        else if (value is ISpanFormattable spanFormattable && IsFormulaSafeTypedValue(value))
        {
            Span<char> destination = stackalloc char[128];
            if (TryFormatDefault(spanFormattable, destination, out int written, culture))
            {
                AppendEscapedSpan(buffer, destination[..written], delimiter,
                    prefixApostrophe: false, quoteMode, forceQuote);
                return;
            }
        }
#endif

        string formattedValue = FormatValue(value, culture, dateTimeFormat, useUtc, nullValue);
        if (ShouldEscapeFormulaValue(value, formulaInjectionPolicy))
            formattedValue = ApplyFormulaInjectionPolicy(formattedValue, formulaInjectionPolicy);
        WriteEscaped(buffer, formattedValue, delimiter, quoteMode, forceQuote);
    }

    private static void AppendEscapedValueDefault(
        StringBuilder buffer,
        object? value,
        char delimiter,
        CultureInfo culture)
    {
        if (value is null || ReferenceEquals(value, DBNull.Value))
        {
            return;
        }

        if (value is string text)
        {
            WriteEscapedDefault(buffer, text, delimiter);
            return;
        }

#if NET6_0_OR_GREATER
        if (value is bool boolValue)
        {
            WriteEscapedDefault(buffer, boolValue ? "True" : "False", delimiter);
            return;
        }

        switch (value)
        {
            case decimal number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case int number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case DateTime dateTime:
                AppendKnownValueDefault(buffer, dateTime, delimiter, culture);
                return;
            case double number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case long number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case DateTimeOffset dateTimeOffset:
                AppendKnownValueDefault(buffer, dateTimeOffset, delimiter, culture);
                return;
            case Guid guid:
                AppendKnownValueDefault(buffer, guid, delimiter, culture);
                return;
            case TimeSpan timeSpan:
                AppendKnownValueDefault(buffer, timeSpan, delimiter, culture);
                return;
            case float number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case byte number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case sbyte number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case short number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case ushort number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case uint number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case ulong number:
                AppendKnownValueDefault(buffer, number, delimiter, culture);
                return;
            case DateOnly dateOnly:
                AppendKnownValueDefault(buffer, dateOnly, delimiter, culture);
                return;
            case TimeOnly timeOnly:
                AppendKnownValueDefault(buffer, timeOnly, delimiter, culture);
                return;
        }

        if (value is ISpanFormattable spanFormattable)
        {
            Span<char> destination = stackalloc char[128];
            if (TryFormatDefault(spanFormattable, destination, out var charsWritten, culture))
            {
                var formatted = destination[..charsWritten];
                if (delimiter == ',' && ReferenceEquals(culture, CultureInfo.InvariantCulture) && IsKnownCsvSafeSpanFormattedValue(value))
                {
                    buffer.Append(formatted);
                }
                else
                {
                    AppendEscapedSpanDefault(buffer, formatted, delimiter);
                }

                return;
            }
        }
#endif

        WriteEscapedDefault(buffer, FormatValue(value, culture), delimiter);
    }

    private static void AppendAlwaysQuotedValue(
        StringBuilder buffer,
        object? value,
        CultureInfo culture)
    {
        buffer.Append('"');
        if (value is null || ReferenceEquals(value, DBNull.Value))
        {
            buffer.Append('"');
            return;
        }

        if (value is string text)
        {
            AppendQuotedText(buffer, text);
            return;
        }

#if NET6_0_OR_GREATER
        if (value is bool boolValue)
        {
            buffer.Append(boolValue ? "True\"" : "False\"");
            return;
        }

        if (value is ISpanFormattable spanFormattable)
        {
            Span<char> destination = stackalloc char[128];
            if (TryFormatDefault(spanFormattable, destination, out var charsWritten, culture))
            {
                var formatted = destination[..charsWritten];
                if (ReferenceEquals(culture, CultureInfo.InvariantCulture) && IsKnownCsvSafeSpanFormattedValue(value))
                {
                    buffer.Append(formatted);
                    buffer.Append('"');
                }
                else
                {
                    AppendQuotedSpan(buffer, formatted);
                }

                return;
            }
        }
#endif

        AppendQuotedText(buffer, FormatValue(value, culture));
    }

    private static void AppendAlwaysQuotedTextValue(StringBuilder buffer, string? value)
    {
        buffer.Append('"');
        if (value == null)
        {
            buffer.Append('"');
            return;
        }

        AppendQuotedText(buffer, value);
    }

    private static bool ShouldQuoteField(ISet<string>? quoteFields, IReadOnlyList<string>? fieldNames, int index)
    {
        return quoteFields != null &&
            fieldNames != null &&
            index >= 0 &&
            index < fieldNames.Count &&
            quoteFields.Contains(fieldNames[index]);
    }

    private static string ApplyFormulaInjectionPolicy(string text, CsvFormulaInjectionPolicy policy)
    {
        if (policy != CsvFormulaInjectionPolicy.Escape || !StartsWithFormulaTrigger(text))
        {
            return text;
        }

        return "'" + text;
    }

    private static bool StartsWithFormulaTrigger(string text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return false;
        }

        var index = 0;
        while (index < text.Length && text[index] == ' ')
        {
            index++;
        }

        if (index >= text.Length)
        {
            return false;
        }

        return text[index] == '='
            || text[index] == '+'
            || text[index] == '-'
            || text[index] == '@'
            || text[index] == '\t'
            || text[index] == '\r'
            || text[index] == '\n';
    }

#if NET6_0_OR_GREATER
    private static bool StartsWithFormulaTrigger(ReadOnlySpan<char> text)
    {
        if (text.IsEmpty)
        {
            return false;
        }

        var index = 0;
        while (index < text.Length && text[index] == ' ')
        {
            index++;
        }

        if (index >= text.Length)
        {
            return false;
        }

        return text[index] == '='
            || text[index] == '+'
            || text[index] == '-'
            || text[index] == '@'
            || text[index] == '\t'
            || text[index] == '\r'
            || text[index] == '\n';
    }
#endif

}
