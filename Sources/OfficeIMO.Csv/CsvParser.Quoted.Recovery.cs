using System.Text;

namespace OfficeIMO.Csv;

/// <summary>
/// Splits records the same way for every candidate, so that candidates are compared on the same records. Any candidate
/// starts a field, and a record is returned as its fields with the character that ends each of them in between.
/// Fields keep their quotes.
/// </summary>
internal sealed class CsvDetectionSplit
{
    internal CsvDetectionSplit(char[] delimiters, bool textContinues)
    {
        Delimiters = delimiters;
        TextContinues = textContinues;
    }

    internal char[] Delimiters { get; }

    /// <summary>Whether the text is only a prefix, so a quoted field that is open at its end may close later.</summary>
    internal bool TextContinues { get; }

    /// <summary>Whether the text ended inside a quoted field that was read as one field because the text continues.</summary>
    internal bool EndedInsideQuotes { get; set; }
}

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
        char[] delimiters,
        CsvParsingSettings options,
        ref int lineNumber)
    {
        var split = options.DetectionSplit;
        var trim = options.TrimWhitespace;
        var fields = new List<string>(16);
        // Where the last search for the end of a field with inner quotes stopped in this line. Fields before it share the answer.
        var searchedTo = -1;
        var index = 0;
        while (true)
        {
            var open = index;
            while (open < line.Length && !IsDelimiter(line[open], delimiters) && char.IsWhiteSpace(line[open]))
            {
                open++;
            }

            var recordLine = line;
            // Whitespace before the quote does not keep it from enclosing the field. It is part of the value unless trimmed.
            var padding = trim ? string.Empty : line.Substring(index, open - index);
            if (open >= line.Length || line[open] != '"' || options.QuotesAreData ||
                !TryReadRecoverableQuotedField(reader, pendingLines, ref line, ref separator, open, delimiters, trim, options, ref lineNumber, ref searchedTo, out var value, out var end))
            {
                end = line.IndexOfAny(delimiters, index);
                if (end < 0)
                {
                    end = line.Length;
                }

                value = split is null ? GetUnquotedField(line, index, end - index, trim) : line.Substring(index, end - index);
            }
            else if (split is null)
            {
                value = padding + value;
            }
            else
            {
                value = padding + (ReferenceEquals(recordLine, line)
                    ? line.Substring(open, end - open)
                    : "\"" + value.Replace("\"", "\"\"") + "\"");
            }

            fields.Add(value);
            if (end >= line.Length)
            {
                return fields.ToArray();
            }

            if (split is not null)
            {
                fields.Add(line[end].ToString());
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
        char[] delimiters,
        bool trim,
        CsvParsingSettings options,
        ref int lineNumber,
        ref int searchedTo,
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
                    if (options.DetectionSplit is { TextContinues: true } split)
                    {
                        split.EndedInsideQuotes = true;
                        value = builder.ToString();
                        // The text is used up, and the field ends with it.
                        line = string.Empty;
                        end = 0;
                        return true;
                    }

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

            if (TryCloseQuotedField(current, quote, delimiters, out end))
            {
                builder.Append(current, start, quote - start);
                if (!trim)
                {
                    builder.Append(current, quote + 1, end - quote - 1);
                }

                value = builder.ToString();
                line = current;
                separator = currentSeparator;
                if (continuations is not null)
                {
                    searchedTo = -1;
                }

                lineNumber += continuations?.Count ?? 0;
                return true;
            }

            // Text follows the quote, so it does not close the field. Across lines, or right after a delimiter,
            // this is the opening quote of another field: the first one was a stray.
            if (continuations is null && (quote == start || !IsDelimiter(current[quote - 1], delimiters)) &&
                TryReadFieldWithInnerQuotes(current, start, quote, delimiters, builder, ref searchedTo, out end))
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
    private static bool TryCloseQuotedField(string text, int quote, char[] delimiters, out int end)
    {
        end = quote + 1;
        while (end < text.Length && !IsDelimiter(text[end], delimiters) && char.IsWhiteSpace(text[end]))
        {
            end++;
        }

        return end == text.Length || IsDelimiter(text[end], delimiters);
    }

    private static bool IsDelimiter(char value, char[] delimiters) => Array.IndexOf(delimiters, value) >= 0;

    /// <summary>
    /// Reads <c>"5" pipe"</c>, where a quote inside a quoted field was not doubled, up to the quote that closes the
    /// field. Without one, as in <c>"one"two</c>, the first pair of quotes is dropped and the text runs to the delimiter.
    /// </summary>
    private static bool TryReadFieldWithInnerQuotes(string text, int start, int innerQuote, char[] delimiters, StringBuilder builder, ref int searchedTo, out int end)
    {
        var quote = innerQuote < searchedTo ? -1 : text.IndexOf('"', innerQuote + 1);
        for (; quote >= 0; quote = text.IndexOf('"', quote + 1))
        {
            if (TryCloseQuotedField(text, quote, delimiters, out end))
            {
                // The caller trims the whitespace after the quote when it is not wanted.
                builder.Append(text, start, quote - start).Append(text, quote + 1, end - quote - 1);
                return true;
            }

            if (IsDelimiter(text[quote - 1], delimiters) || OpensPaddedField(text, quote, delimiters))
            {
                searchedTo = quote;
                break;
            }
        }

        if (quote < 0 && innerQuote >= searchedTo)
        {
            searchedTo = text.Length;
        }

        end = text.IndexOfAny(delimiters, innerQuote + 1);
        if (end < 0)
        {
            end = text.Length;
        }

        builder.Append(text, start, innerQuote - start).Append(text, innerQuote + 1, end - innerQuote - 1);
        return true;
    }

    /// <summary>
    /// Whether a quote after a delimiter and whitespace encloses the next field. Text can hold the same characters,
    /// so its own closing quote must end the field as well.
    /// </summary>
    private static bool OpensPaddedField(string text, int quote, char[] delimiters)
    {
        var before = quote - 1;
        while (before >= 0 && !IsDelimiter(text[before], delimiters) && char.IsWhiteSpace(text[before]))
        {
            before--;
        }

        if (before < 0 || !IsDelimiter(text[before], delimiters))
        {
            return false;
        }

        var close = text.IndexOf('"', quote + 1);
        while (close >= 0 && close + 1 < text.Length && text[close + 1] == '"')
        {
            close = text.IndexOf('"', close + 2);
        }

        return close >= 0 && TryCloseQuotedField(text, close, delimiters, out _);
    }
}
