using System.Text;

namespace OfficeIMO.Csv;

internal static partial class CsvParser
{
    /// <summary>
    /// Reads one record that contains quotes and never fails. A quote encloses a field only where the field starts,
    /// and only when the field also closes before a delimiter or line end; every other quote is text. A quote that
    /// is never closed therefore costs neither the rows after it nor the read.
    /// </summary>
    private static string[] ParseRecordRecoveringStrayQuotes(
        CsvLineReader reader,
        Queue<CsvLine> pendingLines,
        string line,
        string separator,
        char delimiter,
        CsvParsingSettings options,
        ref int lineNumber)
    {
        var trim = options.TrimWhitespace;
        var fields = new List<string>(16);
        var index = 0;
        while (true)
        {
            var open = index;
            while (trim && open < line.Length && line[open] != delimiter && char.IsWhiteSpace(line[open]))
            {
                open++;
            }

            var recordLine = line;
            if (open >= line.Length || line[open] != '"' ||
                !TryReadRecoverableQuotedField(reader, pendingLines, ref line, ref separator, open, delimiter, trim, options, ref lineNumber, out var value, out var end))
            {
                end = line.IndexOf(delimiter, index);
                if (end < 0)
                {
                    end = line.Length;
                }

                value = GetUnquotedField(line, index, end - index, trim);
            }
            else if (options.KeepRecoveredQuotes)
            {
                value = ReferenceEquals(recordLine, line)
                    ? line.Substring(open, end - open)
                    : "\"" + value.Replace("\"", "\"\"") + "\"";
            }

            fields.Add(value);
            if (end >= line.Length)
            {
                return fields.ToArray();
            }

            index = end + 1;
        }
    }

    private static bool TryReadRecoverableQuotedField(
        CsvLineReader reader,
        Queue<CsvLine> pendingLines,
        ref string line,
        ref string separator,
        int open,
        char delimiter,
        bool trim,
        CsvParsingSettings options,
        ref int lineNumber,
        out string value,
        out int end)
    {
        var builder = new StringBuilder();
        List<CsvLine>? continuations = null;
        var current = line;
        var currentSeparator = separator;
        var start = open + 1;
        while (true)
        {
            var quote = current.IndexOf('"', start);
            if (quote < 0)
            {
                ThrowIfCancellationRequested(options);
                builder.Append(current, start, current.Length - start).Append(currentSeparator);
                var next = ReadLineWithSeparator(reader, pendingLines, out currentSeparator);
                if (next is null)
                {
                    break;
                }

                continuations ??= new List<CsvLine>();
                continuations.Add(new CsvLine(next, currentSeparator, lineNumber + continuations.Count + 1));
                current = next;
                start = 0;
                continue;
            }

            if (quote + 1 < current.Length && current[quote + 1] == '"')
            {
                builder.Append(current, start, quote + 1 - start);
                start = quote + 2;
                continue;
            }

            if (TryCloseQuotedField(current, quote, delimiter, out end))
            {
                builder.Append(current, start, quote - start);
                if (!trim)
                {
                    builder.Append(current, quote + 1, end - quote - 1);
                }

                value = builder.ToString();
                line = current;
                separator = currentSeparator;
                lineNumber += continuations?.Count ?? 0;
                return true;
            }

            // Text follows the quote, so it does not close the field. Across lines, or right after a delimiter,
            // this is the opening quote of another field: the first one was a stray.
            if (continuations is null && (quote == start || current[quote - 1] != delimiter) &&
                TryReadFieldWithInnerQuotes(current, start, quote, delimiter, builder, out end))
            {
                value = trim ? builder.ToString().TrimEnd() : builder.ToString();
                return true;
            }

            break;
        }

        if (continuations is not null)
        {
            PrependContinuations(pendingLines, continuations);
        }

        value = string.Empty;
        end = 0;
        return false;
    }

    /// <summary>Whether only whitespace separates the quote from the next delimiter or the line end.</summary>
    private static bool TryCloseQuotedField(string text, int quote, char delimiter, out int end)
    {
        end = quote + 1;
        while (end < text.Length && text[end] != delimiter && char.IsWhiteSpace(text[end]))
        {
            end++;
        }

        return end == text.Length || text[end] == delimiter;
    }

    /// <summary>
    /// Reads <c>"5" pipe"</c>, where a quote inside a quoted field was not doubled, up to the quote that closes the
    /// field. Without one, as in <c>"one"two</c>, the first pair of quotes is dropped and the text runs to the delimiter.
    /// </summary>
    private static bool TryReadFieldWithInnerQuotes(string text, int start, int innerQuote, char delimiter, StringBuilder builder, out int end)
    {
        for (var quote = text.IndexOf('"', innerQuote + 1); quote >= 0; quote = text.IndexOf('"', quote + 1))
        {
            if (TryCloseQuotedField(text, quote, delimiter, out end))
            {
                builder.Append(text, start, quote - start);
                return true;
            }

            if (text[quote - 1] == delimiter)
            {
                break;
            }
        }

        end = text.IndexOf(delimiter, innerQuote + 1);
        if (end < 0)
        {
            end = text.Length;
        }

        builder.Append(text, start, innerQuote - start).Append(text, innerQuote + 1, end - innerQuote - 1);
        return true;
    }
}
