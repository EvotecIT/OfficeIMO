namespace OfficeIMO.Markdown;

internal static class HtmlTextEncoder {
    private static readonly char[] AsciiSpecialCharacters = { '&', '<', '>', '"', '\'' };

    internal static string Encode(string? text, MarkdownHtmlExportOptions? options) {
        if (options?.EscapeNonAsciiText == false) {
            return Encode(text);
        }

        // WebUtility returns the input itself when nothing needs encoding.
        return System.Net.WebUtility.HtmlEncode(text ?? string.Empty);
    }

    internal static string Encode(string? text) {
        if (string.IsNullOrEmpty(text)) {
            return string.Empty;
        }

        var value = text!;
        int first = value.IndexOfAny(AsciiSpecialCharacters);
        if (first < 0) {
            return value;
        }

        var builder = new StringBuilder(value.Length + 16);
        AppendEscaped(builder, value, first);
        return builder.ToString();
    }

    /// <summary>Appends <paramref name="text"/> encoded with the same policy as <see cref="Encode(string?, MarkdownHtmlExportOptions?)"/>.</summary>
    internal static void Append(StringBuilder builder, string? text, MarkdownHtmlExportOptions? options) {
        if (string.IsNullOrEmpty(text)) {
            return;
        }

        Append(builder, text!, 0, text!.Length, options);
    }

#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> AsciiSpecialCharacterValues =
        System.Buffers.SearchValues.Create("&<>\"'");
    // ASCII characters that come out unchanged under either policy.
    private static readonly System.Buffers.SearchValues<char> UnchangedAsciiCharacterValues = CreateUnchangedAsciiCharacterValues();

    private static System.Buffers.SearchValues<char> CreateUnchangedAsciiCharacterValues() {
        var characters = new System.Collections.Generic.List<char>(128);
        for (char value = (char)0; value < (char)128; value++) {
            if (value is not ('&' or '<' or '>' or '"' or '\'')) {
                characters.Add(value);
            }
        }

        return System.Buffers.SearchValues.Create(characters.ToArray());
    }
#endif

    /// <summary>
    /// Appends the <paramref name="length"/> characters of <paramref name="text"/> at <paramref name="start"/>
    /// encoded as <see cref="Append(StringBuilder, string?, MarkdownHtmlExportOptions?)"/> encodes them as a string.
    /// </summary>
    internal static void Append(StringBuilder builder, string text, int start, int length, MarkdownHtmlExportOptions? options) {
        if (length <= 0) {
            return;
        }

        int end = start + length;
        bool escapeNonAscii = options?.EscapeNonAsciiText != false;
        // The first character that is not plain ASCII text: one of the five special characters, or
        // with non-ASCII escaping any character from 128 up.
#if NET8_0_OR_GREATER
        int found = escapeNonAscii
            ? text.AsSpan(start, length).IndexOfAnyExcept(UnchangedAsciiCharacterValues)
            : text.AsSpan(start, length).IndexOfAny(AsciiSpecialCharacterValues);
        int first = found < 0 ? end : start + found;
#else
        int first = start;
        while (first < end) {
            char current = text[first];
            if (current is '&' or '<' or '>' or '"' or '\'' || (escapeNonAscii && current >= 128)) {
                break;
            }

            first++;
        }
#endif
        if (first == end) {
            builder.Append(text, start, length);
            return;
        }

        // The five special characters are written the same under both policies, so the range is escaped
        // in place unless a non-ASCII character needs WebUtility's numeric encoding.
        if (escapeNonAscii && ContainsNonAscii(text, first, end)) {
            builder.Append(System.Net.WebUtility.HtmlEncode(length == text.Length ? text : text.Substring(start, length)));
            return;
        }

        AppendEscaped(builder, text, start, end, first);
    }

    private static bool ContainsNonAscii(string text, int start, int end) {
#if NET8_0_OR_GREATER
        return !System.Text.Ascii.IsValid(text.AsSpan(start, end - start));
#else
        for (int i = start; i < end; i++) {
            if (text[i] >= 128) {
                return true;
            }
        }

        return false;
#endif
    }

    // The next of the five special characters from start, or end when there is none.
    private static int FindSpecialCharacter(string value, int start, int end) {
#if NET8_0_OR_GREATER
        int found = value.AsSpan(start, end - start).IndexOfAny(AsciiSpecialCharacterValues);
        return found < 0 ? end : start + found;
#else
        int found = value.IndexOfAny(AsciiSpecialCharacters, start, end - start);
        return found < 0 ? end : found;
#endif
    }

    private static void AppendEscaped(StringBuilder builder, string value, int first) =>
        AppendEscaped(builder, value, 0, value.Length, first);

    private static void AppendEscaped(StringBuilder builder, string value, int start, int end, int first) {
        builder.Append(value, start, first - start);
        int position = first;
        while (position < end) {
            string? replacement = value[position] switch {
                '&' => "&amp;",
                '<' => "&lt;",
                '>' => "&gt;",
                '"' => "&quot;",
                '\'' => "&#39;",
                _ => null
            };
            if (replacement != null) {
                builder.Append(replacement);
                position++;
            }

            int next = FindSpecialCharacter(value, position, end);
            builder.Append(value, position, next - position);
            position = next;
        }
    }
}
