namespace OfficeIMO.Markdown;

using System.Text;

internal static partial class MarkdownEscaper {
    internal static bool UsesBackslashLiteralText => MarkdownRenderContext.Options?.TextEscapingMode == MarkdownTextEscapingMode.LiteralBackslash;

    internal static string EscapeTextForWriter(string? text) => UsesBackslashLiteralText ? EscapeBackslashLiteralText(text) : EscapeText(text);

    internal static string EscapeLiteralTextForWriter(string? text) => UsesBackslashLiteralText ? EscapeBackslashLiteralText(text) : EscapeLiteralText(text);

    internal static string EscapeLineStartTextForWriter(string? text) => UsesBackslashLiteralText ? EscapeBackslashLiteralText(text) : EscapeMarkdownLineStarts(EscapeConvertedText(text));

    internal static string EscapeConvertedTextForWriter(string? text) => UsesBackslashLiteralText ? EscapeBackslashLiteralText(text) : EscapeConvertedText(text);

    /// <summary>Escapes text from another format: the usual punctuation, and marks that would read as a tag, a character reference, code, strikethrough, highlight, insertion or superscript.</summary>
    private static string EscapeConvertedText(string? text, bool isEscaped = false) {
        string escaped = isEscaped ? text ?? string.Empty : EscapeText(text);
#if NET8_0_OR_GREATER
        if (escaped.AsSpan().IndexOfAny(ConvertedTextReservedValues) < 0) return escaped;
#else
        if (escaped.IndexOfAny(ConvertedTextReserved) < 0) return escaped;
#endif
        var sb = new StringBuilder(escaped.Length + 8);
        Dictionary<(char Marker, int Length), int>? closings = null;
        for (int index = 0; index < escaped.Length; index++) {
            char c = escaped[index];
            if (c is '~' or '=' or '+' or '^') {
                // A run is decided once, for all of its characters.
                int end = index;
                while (end < escaped.Length && escaped[end] == c) end++;
                bool isPaired = OpensPair(escaped, index, end, closings ??= FindLastClosings(escaped));
                for (; index < end; index++) {
                    if (isPaired) sb.Append('\\');
                    sb.Append(c);
                }

                index--;
                continue;
            }

            bool escape = c switch {
                '`' => true,
                '<' => index + 1 < escaped.Length && (escaped[index + 1] is '/' or '!' or '?' || char.IsLetter(escaped[index + 1])),
                '&' => IsEntityLikeAmpersand(escaped, index),
                _ => false
            };
            if (escape) sb.Append('\\');
            sb.Append(c);
        }

        return sb.ToString();
    }

#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> ConvertedTextReservedValues = System.Buffers.SearchValues.Create("`~<&=+^");
#else
    private static readonly char[] ConvertedTextReserved = ['`', '~', '<', '&', '=', '+', '^'];
#endif

    // A run such as "~~" is markup only when text follows it and a later run that matches it ends text.
    private static bool OpensPair(string text, int start, int end, Dictionary<(char Marker, int Length), int> closings) {
        char marker = text[start];
        if (end == text.Length || char.IsWhiteSpace(text[end]) || (marker is '=' or '+' && end - start < 2)) return false;
        return closings.TryGetValue((marker, MatchedLength(marker, end - start)), out int last) && last >= end;
    }

    // Only "~" runs need the same length: any two "^" runs match, and "=" and "+" runs of two or more.
    private static int MatchedLength(char marker, int length) => marker switch {
        '^' => 1,
        '=' or '+' => Math.Min(length, 2),
        _ => length
    };

    // Where the last run of each marker and length that directly follows text starts.
    private static Dictionary<(char Marker, int Length), int> FindLastClosings(string text) {
        var closings = new Dictionary<(char Marker, int Length), int>();
        for (int index = 0; index < text.Length; index++) {
            char marker = text[index];
            if (marker is not ('~' or '=' or '+' or '^')) continue;
            int start = index;
            while (index + 1 < text.Length && text[index + 1] == marker) index++;
            if (start > 0 && !char.IsWhiteSpace(text[start - 1])) closings[(marker, MatchedLength(marker, index + 1 - start))] = start;
        }

        return closings;
    }

    /// <summary>
    /// Escapes literal content once, using Markdown punctuation rather than character references. The existing
    /// line-start rules protect headings, lists and fences; explicit inline/structured nodes retain their markup.
    /// </summary>
    internal static string EscapeBackslashLiteralText(string? text) {
        if (string.IsNullOrEmpty(text)) { return string.Empty; }
        bool superscriptPair = text!.IndexOf('^') != text.LastIndexOf('^');
        StringBuilder? escaped = null;
        for (int index = 0; index < text.Length; index++) {
            char character = text[index];
            if (RequiresBackslash(text, index, character, superscriptPair)) {
                // Most text needs no escapes; copy it only once one is found.
                escaped ??= new StringBuilder(text.Length + 8).Append(text, 0, index);
                escaped.Append('\\');
            }

            escaped?.Append(character);
        }
        return EscapeMarkdownLineStarts(escaped?.ToString() ?? text, preserveDefinitionText: true);
    }

    private static bool RequiresBackslash(string text, int index, char character, bool superscriptPair) {
        bool entity = character == '&' && IsEntityLikeAmpersand(text, index);
        bool highlight = character == '=' && ((index > 0 && text[index - 1] == '=') || (index + 1 < text.Length && text[index + 1] == '='));
        bool insertion = character == '+' && ((index > 0 && text[index - 1] == '+') || (index + 1 < text.Length && text[index + 1] == '+'));
        return "<>\\`*_{}[]|#~".IndexOf(character) >= 0 || entity || highlight || insertion || (character == '^' && superscriptPair);
    }
}
