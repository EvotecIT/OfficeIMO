namespace OfficeIMO.Markdown;

using System.Text;

internal static partial class MarkdownEscaper {
    internal static bool UsesBackslashLiteralText => MarkdownRenderContext.Options?.TextEscapingMode == MarkdownTextEscapingMode.LiteralBackslash;

    internal static string EscapeTextForWriter(string? text) => UsesBackslashLiteralText ? EscapeBackslashLiteralText(text) : EscapeText(text);

    internal static string EscapeLiteralTextForWriter(string? text) => UsesBackslashLiteralText ? EscapeBackslashLiteralText(text) : EscapeLiteralText(text);

    internal static string EscapeLineStartTextForWriter(string? text) => UsesBackslashLiteralText ? EscapeBackslashLiteralText(text) : EscapeMarkdownLineStarts(EscapeConvertedText(text));

    internal static string EscapeConvertedTextForWriter(string? text) => UsesBackslashLiteralText ? EscapeBackslashLiteralText(text) : EscapeConvertedText(text);

    /// <summary>Escapes text from another format: the usual punctuation, and marks that would read as a tag, a character reference, code, strikethrough, highlight, insertion or superscript.</summary>
    private static string EscapeConvertedText(string? text) {
        string escaped = EscapeText(text);
        if (escaped.IndexOfAny(ConvertedTextReserved) < 0) return escaped;
        var sb = new StringBuilder(escaped.Length + 8);
        for (int index = 0; index < escaped.Length; index++) {
            char c = escaped[index];
            bool escape = c switch {
                '`' => true,
                '~' or '=' or '+' or '^' => IsPairedOpening(escaped, index),
                '<' => index + 1 < escaped.Length && (escaped[index + 1] is '/' or '!' or '?' || char.IsLetter(escaped[index + 1])),
                '&' => IsEntityLikeAmpersand(escaped, index),
                _ => false
            };
            if (escape) sb.Append('\\');
            sb.Append(c);
        }

        return sb.ToString();
    }

    private static readonly char[] ConvertedTextReserved = ['`', '~', '<', '&', '=', '+', '^'];

    // A run such as "~~" is markup only when text follows it and a later run of the same character ends text.
    private static bool IsPairedOpening(string text, int index) {
        char marker = text[index];
        int end = index;
        while (end < text.Length && text[end] == marker) end++;
        int start = index;
        while (start > 0 && text[start - 1] == marker) start--;
        if (end == text.Length || char.IsWhiteSpace(text[end]) || (marker is '=' or '+' && end - start < 2)) return false;
        int length = end - start;
        for (int i = end; i < text.Length; i++) {
            if (text[i] != marker) continue;
            int run = i;
            while (i < text.Length && text[i] == marker) i++;
            if (i - run == length && !char.IsWhiteSpace(text[run - 1])) return true;
        }

        return false;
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
