namespace OfficeIMO.Markdown;

using System.Text;

/// <summary>
/// Shared helper for escaping Markdown-reserved characters across inline renderers.
/// </summary>
internal static partial class MarkdownEscaper {
    // Inline HTML is allowed in rendered Markdown (e.g., <u> for underline), so we intentionally
    // do not escape angle brackets here to preserve legitimate HTML passthroughs.
    // Allows: "Use <u>underline</u> for emphasis" -> "Use <u>underline</u> for emphasis"
    // Escapes: "Text [link](url)" -> "Text \\[link\\](url)"; the escaped brackets already keep "(url)" literal.
    private static readonly char[] GeneralReserved = ['\\', '[', ']', '(', ')', '|', '*', '_'];
#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> GeneralReservedValues = System.Buffers.SearchValues.Create(GeneralReserved);
    private static readonly System.Buffers.SearchValues<char> UrlReservedValues = System.Buffers.SearchValues.Create(@"\()[]|");
#endif
    private static readonly char[] HighlightReserved = ['\\', '[', ']', '(', ')', '|', '*', '_', '='];
    private static readonly char[] AngleUrlReserved = ['\\', '<', '>'];
    private static readonly char[] UrlReserved = ['\\', '(', ')', '[', ']', '|'];

    /// <summary>Escapes Markdown-reserved punctuation in literal inline text.</summary>
    public static string EscapeText(string? text) => Escape(text, GeneralReserved, escapeParenthesesOnlyWhenSyntax: true);

    /// <summary>
    /// Escapes literal inline text and any line-leading syntax that Markdown would otherwise parse
    /// as a heading, quote, list, fence, thematic break, definition, or HTML block.
    /// </summary>
    public static string EscapeTextAndLineStarts(string? text) => EscapeMarkdownLineStarts(EscapeText(text));

    /// <summary>
    /// Escapes literal text so Markdown punctuation, HTML-like text, and character-reference-like
    /// text are preserved as text when parsed again.
    /// </summary>
    public static string EscapeLiteralText(string? text) => EscapeMarkdownLineStarts(EncodeLiteralMarkdownText(text), escapeIndentation: true);

    internal static string EscapeRenderedLineStarts(string? text) => string.IsNullOrEmpty(text) ? string.Empty : EscapeMarkdownLineStarts(text!);
    internal static string EscapeRenderedListItemLineStarts(string? text, bool escapeHtml = true, bool? escapeFirstLineHtml = null) => string.IsNullOrEmpty(text) ? string.Empty : EscapeMarkdownLineStarts(text!, preserveDefinitionText: true, escapeHtml: escapeHtml, escapeFirstLineHtml: escapeFirstLineHtml);
    /// <summary>Escapes literal table-cell text, including character-reference-like ampersands.</summary>
    internal static string EscapeLiteralTableCellText(string? text) => EncodeLiteralMarkdownText(text);
    internal static string EscapeEmphasis(string? text) => EscapeTextForWriter(text);
    internal static string EscapeHighlightText(string? text) => Escape(text, HighlightReserved);
    internal static string EscapeInsertedText(string? text) => Escape(text, ['\\', '[', ']', '(', ')', '|', '*', '_', '+']);
    /// <summary>Escapes literal text for placement between Markdown superscript delimiters.</summary>
    public static string EscapeLiteralSuperscriptText(string? text) =>
        EscapeMarkdownLineStarts(EncodeLiteralMarkdownText(text, additionalReserved: '^'));
    /// <summary>Escapes literal text for placement between Markdown subscript delimiters.</summary>
    public static string EscapeLiteralSubscriptText(string? text) =>
        EscapeMarkdownLineStarts(EncodeLiteralMarkdownText(text, additionalReserved: '~'));
    internal static string EscapeSuperscriptText(string? text) => Escape(text, ['\\', '[', ']', '(', ')', '|', '*', '_', '^']);
    internal static string EscapeSubscriptText(string? text) => Escape(text, ['\\', '[', ']', '(', ')', '|', '*', '_', '~']);
    internal static string EscapeLinkText(string? text) => Escape(text, GeneralReserved, escapeParenthesesOnlyWhenSyntax: true, keepAddresses: false);
    /// <summary>Escapes Markdown-reserved delimiters in a link destination; one with spaces is written in angle brackets.</summary>
    public static string EscapeLinkUrl(string? text) => EscapeLinkUrl(text, hasTitle: false);
    internal static string EscapeLinkUrl(string? text, bool hasTitle) {
        if (string.IsNullOrEmpty(text)) return hasTitle ? "<>" : string.Empty;
        bool needsAngleBrackets = text![0] == '<';
        foreach (char c in text) {
            // Line breaks cannot be written in a destination at all.
            if (c is '\n' or '\r') return EscapeLinkUrl(text.Replace("\r", "%0D").Replace("\n", "%0A"), hasTitle);
            needsAngleBrackets |= c <= ' ' || c == '\x7F';
        }

        string escaped = Escape(text, needsAngleBrackets ? AngleUrlReserved : UrlReserved);
        escaped = EscapeEntityStarts(escaped);
        return needsAngleBrackets ? "<" + escaped + ">" : escaped;
    }
    private static string EscapeEntityStarts(string text) {
        if (text.IndexOf('&') < 0 || text.IndexOf(';') < 0) return text;
        StringBuilder? sb = null;
        for (int index = 0; index < text.Length; index++) {
            if (text[index] == '&' && IsEntityLikeAmpersand(text, index)) {
                sb ??= new StringBuilder(text.Length + 4).Append(text, 0, index);
                sb.Append('\\');
            }
            sb?.Append(text[index]);
        }
        return sb?.ToString() ?? text;
    }
    internal static string EscapeImageAlt(string? text) => Escape(text, GeneralReserved, escapeParenthesesOnlyWhenSyntax: true, keepAddresses: false);

    /// <summary>Escapes alternative text that holds no markup, so what looks like a tag or a character reference stays text.</summary>
    internal static string EscapePlainImageAlt(string? text) => EscapeConvertedText(EscapeImageAlt(text), isEscaped: true);

    /// <summary>Formats an optional Markdown link or image title using a non-colliding delimiter.</summary>
    public static string FormatOptionalTitle(string? title) {
        if (string.IsNullOrEmpty(title)) return string.Empty;

        // A title may end up in parentheses, where an unescaped '(' or ')' would end it early, so both stay escaped.
        var t = EscapeEntityStarts(Escape(title, GeneralReserved));
        // A character reference keeps a line break without breaking the line in a table row or a heading.
        t = t.Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", "&#10;");

        // Prefer a delimiter that doesn't occur in the title, to avoid having to escape it.
        if (t.IndexOf('"') < 0) return " \"" + EscapeTitleContent(t, '"') + "\"";
        if (t.IndexOf('\'') < 0) return " '" + EscapeTitleContent(t, '\'') + "'";
        if (t.IndexOf(')') < 0) return " (" + EscapeTitleContent(t, ')') + ")";

        // Fallback: escape double quotes.
        return " \"" + EscapeTitleContent(t, '"') + "\"";
    }

    private static string Escape(string? text, char[] reserved, bool escapeParenthesesOnlyWhenSyntax = false, bool keepAddresses = true) {
        if (string.IsNullOrEmpty(text)) return string.Empty;
        int first = IndexOfReserved(text!, reserved);
        if (first < 0) return text!;

        StringBuilder? sb = null;
        int wordEnd = 0;
        int addressStart = 0;
        int addressEnd = 0;
        keepAddresses = keepAddresses && escapeParenthesesOnlyWhenSyntax && !IsInLinkLabel
            && MarkdownRenderContext.WriteContext?.Document.ReadWithoutBareAddresses != true;
        for (int index = first; index < text!.Length; index++) {
            char c = text[index];
            if (c == '_' && keepAddresses && index >= wordEnd) {
                FindAddress(text, index, ref wordEnd, out addressStart, out addressEnd);
            }
            bool escape = Array.IndexOf(reserved, c) >= 0
                // An underscore inside a word cannot start or end emphasis, and a backslash would change an address.
                && !(c == '_' && escapeParenthesesOnlyWhenSyntax && (IsInsideWord(text, index) || (index > addressStart && index < addressEnd)))
                && (!escapeParenthesesOnlyWhenSyntax || c is not ('(' or ')') || ParenthesisIsSyntax(text, index, c));
            if (escape) {
                sb ??= new StringBuilder(text.Length + 4).Append(text, 0, index);
                sb.Append('\\');
            }
            sb?.Append(c);
        }
        return sb?.ToString() ?? text;
    }

    // Most text holds no reserved character, so this search is the usual cost of writing it.
    private static int IndexOfReserved(string text, char[] reserved) {
#if NET8_0_OR_GREATER
        if (ReferenceEquals(reserved, GeneralReserved)) return text.AsSpan().IndexOfAny(GeneralReservedValues);
        if (ReferenceEquals(reserved, UrlReserved)) return text.AsSpan().IndexOfAny(UrlReservedValues);
#endif
        return text.IndexOfAny(reserved);
    }

    // Set while the label of a link is written: it holds no other link, so an address in it is ordinary text.
    [ThreadStatic]
    internal static bool IsInLinkLabel;

    private static bool IsInsideWord(string text, int index) =>
        index > 0 && index + 1 < text.Length && char.IsLetterOrDigit(text[index - 1]) && char.IsLetterOrDigit(text[index + 1]);

    // The address in the white-space delimited word around index, which starts after the previous word.
    private static void FindAddress(string text, int index, ref int wordEnd, out int addressStart, out int addressEnd) {
        int start = index;
        while (start > wordEnd && !char.IsWhiteSpace(text[start - 1])) start--;
        wordEnd = index;
        while (wordEnd < text.Length && !char.IsWhiteSpace(text[wordEnd])) wordEnd++;
        if (!MarkdownReader.TryFindBareAddress(text.Substring(start, wordEnd - start), out addressStart, out addressEnd)) {
            addressStart = addressEnd = 0;
            return;
        }

        addressStart += start;
        addressEnd += start;
        // Punctuation at the end is not part of the address, but a backslash before it would be.
        while (addressEnd < wordEnd && (text[addressEnd] == '~' || char.IsPunctuation(text[addressEnd]))) addressEnd++;
    }

    // Brackets are always escaped, so a parenthesis inside literal text cannot open a link destination.
    // It still matters in two places: at the start of the text, where the preceding inline may have ended
    // with ']' (a footnote reference) or be a bare URL that would take the parenthesis into its address,
    // and as the ')' of an ordered list marker such as "1)".
    private static bool ParenthesisIsSyntax(string text, int index, char c) {
        if (index == 0) return true;
        if (c == '(') return false;
        int digitsEnd = index;
        int digitsStart = index;
        while (digitsStart > 0 && text[digitsStart - 1] >= '0' && text[digitsStart - 1] <= '9') digitsStart--;
        int digits = digitsEnd - digitsStart;
        if (digits == 0 || digits > 9) return false;
        int lineStart = digitsStart;
        int spaces = 0;
        while (lineStart > 0 && text[lineStart - 1] == ' ' && spaces < 3) { lineStart--; spaces++; }
        return lineStart == 0 || text[lineStart - 1] is '\n' or '\r';
    }

    /// <summary>Keeps a paragraph that starts with text from being read as another block.</summary>
    internal static string EscapeParagraphStart(string text) {
        int start = 0;
        while (start < text.Length && text[start] is ' ' or '\t') start++;
        if (start == text.Length) return text;
        // Indentation of a tab or four spaces would make it code.
        if (start > 3 || text.IndexOf('\t', 0, start) >= 0) {
            text = text.Substring(start);
            start = 0;
        }

        // The line break ends an empty first line.
        if (text[start] is '=' or '\n' or '\r') return text;
        int newline = text.IndexOf('\n');
        int position = FindBlockMarkerToEscape(newline < 0 ? text : text.Substring(0, newline).TrimEnd('\r'), start);
        return position < 0 ? text : text.Insert(position, "\\");
    }

    private static string EscapeMarkdownLineStarts(string text, bool preserveDefinitionText = false, bool escapeIndentation = false, bool escapeHtml = true, bool? escapeFirstLineHtml = null) {
        if (string.IsNullOrEmpty(text)) {
            return string.Empty;
        }

        if (text.IndexOf('\n') < 0) {
            return EscapeMarkdownLineStart(text, preserveDefinitionText, escapeIndentation, escapeFirstLineHtml ?? escapeHtml);
        }

        StringBuilder sb = new StringBuilder(text.Length + 8);
        int start = 0;
        while (start < text.Length) {
            int newlineIndex = text.IndexOf('\n', start);
            int length = newlineIndex < 0 ? text.Length - start : newlineIndex - start;
            sb.Append(EscapeMarkdownLineStart(
                text.Substring(start, length),
                preserveDefinitionText, escapeIndentation, start == 0 ? escapeFirstLineHtml ?? escapeHtml : escapeHtml));
            if (newlineIndex < 0) {
                break;
            }

            sb.Append('\n');
            start = newlineIndex + 1;
        }

        return sb.ToString();
    }

    private static string EscapeMarkdownLineStart(string line, bool preserveDefinitionText = false, bool escapeIndentation = false, bool escapeHtml = true) {
        if (line.Length == 0) {
            return line;
        }

        if (escapeIndentation) {
            int columns = 0;
            for (int index = 0; index < line.Length && columns < 4; index++) {
                if (line[index] == ' ') columns++;
                else if (line[index] == '\t') columns += 4 - columns % 4;
                else break;
            }
            // Encoding one leading character preserves the whitespace as text while
            // preventing CommonMark from interpreting the line as indented code.
            if (columns >= 4) return (line[0] == '\t' ? "&#9;" : "&#32;") + line.Substring(1);
        }

        int markerIndex = 0;
        while (markerIndex < line.Length && markerIndex < 3 && line[markerIndex] == ' ') {
            markerIndex++;
        }

        if (markerIndex >= line.Length) {
            return line;
        }

        if (escapeHtml && IsHtmlBlockOpener(line, markerIndex)) {
            return line.Insert(markerIndex, "\\");
        }

        int escapeIndex = FindBlockMarkerToEscape(line, markerIndex);
        if (escapeIndex >= 0) {
            return line.Insert(escapeIndex, "\\");
        }

        // Literal-backslash text has already escaped reference-label brackets in the inline writer.
        // Its colon is ordinary text; retaining it also keeps subsequent paragraph/list passes entity-free.
        if (UsesBackslashLiteralText) {
            return line;
        }

        int definitionSeparatorIndex = GetDefinitionListSeparatorIndex(line, markerIndex);
        return definitionSeparatorIndex >= 0 && (!preserveDefinitionText || StartsWithReferenceDefinitionLikeLabel(line, markerIndex, definitionSeparatorIndex))
            ? line.Substring(0, definitionSeparatorIndex) + "&#58;" + line.Substring(definitionSeparatorIndex + 1)
            : line;
    }

    /// <summary>Finds where a backslash keeps a line from starting a heading, quote, list, fence or underline, or -1.</summary>
    internal static int FindBlockMarkerToEscape(string line, int markerIndex = 0) =>
        line[markerIndex] == '>'
        || IsHeadingMarker(line, markerIndex)
        || IsUnorderedListMarker(line, markerIndex)
        || IsFencedCodeMarker(line, markerIndex)
        || IsSetextHeadingUnderline(line, markerIndex)
            ? markerIndex
            : GetOrderedListSeparatorIndex(line, markerIndex);

    private static bool IsHeadingMarker(string line, int markerIndex) {
        int index = markerIndex;
        while (index < line.Length && line[index] == '#') {
            index++;
        }

        int markerLength = index - markerIndex;
        return markerLength is >= 1 and <= 6
               && (index >= line.Length || char.IsWhiteSpace(line[index]));
    }

    private static bool IsUnorderedListMarker(string line, int markerIndex) {
        char marker = line[markerIndex];
        if (marker != '-' && marker != '+' && marker != '*') {
            return false;
        }

        int next = markerIndex + 1;
        if (next >= line.Length || char.IsWhiteSpace(line[next])) {
            return true;
        }

        if (marker != '-') {
            return false;
        }

        int count = 0;
        for (int i = markerIndex; i < line.Length; i++) {
            if (line[i] != '-') {
                return false;
            }

            count++;
        }

        return count >= 3;
    }

    private static bool IsSetextHeadingUnderline(string line, int markerIndex) {
        char marker = line[markerIndex];
        if (marker != '=' && marker != '-') {
            return false;
        }

        int index = markerIndex;
        while (index < line.Length && line[index] == marker) {
            index++;
        }

        while (index < line.Length) {
            if (!char.IsWhiteSpace(line[index])) {
                return false;
            }

            index++;
        }

        return index > markerIndex;
    }

    private static bool IsFencedCodeMarker(string line, int markerIndex) {
        char marker = line[markerIndex];
        if (marker != '`' && marker != '~') {
            return false;
        }

        int count = 0;
        for (int i = markerIndex; i < line.Length && line[i] == marker; i++) {
            count++;
        }

        // A backtick later on the line makes it code or text instead.
        return count >= 3 && (marker == '~' || line.IndexOf('`', markerIndex + count) < 0);
    }

    private static bool IsHtmlBlockOpener(string line, int markerIndex) {
        if (line[markerIndex] != '<') {
            return false;
        }

        if (StartsWithAt(line, markerIndex, "<!--")) {
            return true;
        }

        if (StartsWithAt(line, markerIndex, "<?")
            || StartsWithAt(line, markerIndex, "<![CDATA[")
            || StartsWithAt(line, markerIndex, "<!\\[CDATA\\[")) {
            return true;
        }

        if (StartsWithAt(line, markerIndex, "<!")) {
            return markerIndex + 2 < line.Length && line[markerIndex + 2] >= 'A' && line[markerIndex + 2] <= 'Z';
        }

        if (StartsWithAt(line, markerIndex, "</")) {
            return markerIndex + 2 < line.Length && IsHtmlTagNameStart(line[markerIndex + 2]);
        }

        return markerIndex + 1 < line.Length && IsHtmlTagNameStart(line[markerIndex + 1]);
    }

    private static bool StartsWithAt(string text, int startIndex, string value) {
        if (startIndex < 0 || startIndex + value.Length > text.Length) {
            return false;
        }

        return string.Compare(text, startIndex, value, 0, value.Length, StringComparison.Ordinal) == 0;
    }

    private static bool IsHtmlTagNameStart(char value) {
        return value >= 'A' && value <= 'Z'
               || value >= 'a' && value <= 'z';
    }

    private static int GetOrderedListSeparatorIndex(string line, int markerIndex) {
        int index = markerIndex;
        int digitCount = 0;
        while (index < line.Length && char.IsDigit(line[index]) && digitCount < 9) {
            index++;
            digitCount++;
        }

        if (digitCount == 0 || index >= line.Length || (line[index] != '.' && line[index] != ')')) {
            return -1;
        }

        int afterSeparator = index + 1;
        return afterSeparator >= line.Length || char.IsWhiteSpace(line[afterSeparator])
            ? index
            : -1;
    }

    private static int GetDefinitionListSeparatorIndex(string line, int markerIndex) {
        for (int index = markerIndex + 1; index < line.Length; index++) {
            if (line[index] != ':') {
                continue;
            }

            int afterSeparator = index + 1;
            return afterSeparator >= line.Length || char.IsWhiteSpace(line[afterSeparator])
                ? index
                : -1;
        }

        return -1;
    }

    private static bool StartsWithReferenceDefinitionLikeLabel(string line, int markerIndex, int colonIndex) {
        if (markerIndex < 0 || colonIndex <= markerIndex || colonIndex > line.Length) {
            return false;
        }

        string label = line.Substring(markerIndex, colonIndex - markerIndex).TrimEnd();
        if (label.Length == 0) {
            return false;
        }

        label = label.Replace(@"\*", "*")
            .Replace(@"\[", "[")
            .Replace(@"\]", "]");

        return (label.Length >= 2 && label[0] == '[' && label[label.Length - 1] == ']')
               || (label.Length >= 3 && label[0] == '*' && label[1] == '[' && label[label.Length - 1] == ']');
    }

    private static string EscapeTitleContent(string text, char delimiter) {
        if (string.IsNullOrEmpty(text)) return string.Empty;

        // Protect delimiter. (The title content is already escaped for common Markdown punctuation.)
        StringBuilder? sb = null;
        for (int i = 0; i < text.Length; i++) {
            char c = text[i];
            if (c == delimiter) {
                sb ??= new StringBuilder(text.Length + 4);
                sb.Append('\\').Append(c);
            } else {
                sb?.Append(c);
            }
        }
        return sb?.ToString() ?? text;
    }

    private static string EncodeLiteralMarkdownText(
        string? text,
        char? additionalReserved = null) {
        string value = text ?? string.Empty;
        if (value.Length == 0) {
            return string.Empty;
        }

        StringBuilder? sb = null;
        for (int i = 0; i < value.Length; i++) {
            string? replacement = additionalReserved.HasValue && value[i] == additionalReserved.Value
                ? "\\" + value[i]
                : value[i] switch {
                '\\' => @"\\",
                '[' => @"\[",
                ']' => @"\]",
                '(' => @"\(",
                ')' => @"\)",
                '|' => @"\|",
                '*' => @"\*",
                '_' => @"\_",
                '`' => @"\`",
                '~' => @"\~",
                '=' => @"\=",
                '<' => "&lt;",
                '>' => "&gt;",
                '&' when IsEntityLikeAmpersand(value, i) => "&amp;",
                    _ => null
                };

            if (replacement == null) {
                sb?.Append(value[i]);
                continue;
            }

            sb ??= new StringBuilder(value.Length + 16).Append(value, 0, i);
            sb.Append(replacement);
        }

        return sb?.ToString() ?? value;
    }

    private static bool IsEntityLikeAmpersand(string value, int index) {
        int semicolonIndex = value.IndexOf(';', index + 1, Math.Min(32, value.Length - index - 1));
        if (semicolonIndex < 0) {
            return false;
        }

        int entityStart = index + 1;
        if (entityStart >= semicolonIndex) {
            return false;
        }

        if (value[entityStart] == '#') {
            int numericStart = entityStart + 1;
            if (numericStart >= semicolonIndex) {
                return false;
            }

            if (value[numericStart] == 'x' || value[numericStart] == 'X') {
                int hexStart = numericStart + 1;
                if (hexStart >= semicolonIndex) {
                    return false;
                }

                for (int i = hexStart; i < semicolonIndex; i++) {
                    char c = value[i];
                    if (!((c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F'))) {
                        return false;
                    }
                }

                return true;
            }

            for (int i = numericStart; i < semicolonIndex; i++) {
                if (!char.IsDigit(value[i])) {
                    return false;
                }
            }

            return true;
        }

        for (int i = entityStart; i < semicolonIndex; i++) {
            char c = value[i];
            if (!((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (i > entityStart && char.IsDigit(c)))) {
                return false;
            }
        }

        return true;
    }
}
