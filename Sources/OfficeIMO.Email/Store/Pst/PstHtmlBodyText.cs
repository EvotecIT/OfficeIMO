using System.Net;

namespace OfficeIMO.Email.Store;

/// <summary>Extracts a bounded plain-text alternative from stored Outlook HTML.</summary>
internal static class PstHtmlBodyText {
    private static readonly HashSet<string> Blocks = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "address", "article", "aside", "blockquote", "div", "dl", "dt", "dd", "footer", "h1", "h2", "h3",
        "h4", "h5", "h6", "header", "hr", "li", "main", "ol", "p", "pre", "section", "table", "tr", "ul"
    };

    private static readonly HashSet<string> Hidden = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "head", "script", "style", "template"
    };

    /// <summary>The plain text a PST item without a text body gets when it is read.</summary>
    internal static string FromRichBody(EmailBody body, int maximumCharacters, CancellationToken cancellationToken) {
        string text = Extract(body.Html, maximumCharacters, cancellationToken);
        return text.Length != 0 ? text : EmailStoreSearchText.RtfToText(body.Rtf, maximumCharacters,
            cancellationToken, preserveParagraphs: true);
    }

    internal static string Extract(string? html, int maximumCharacters, CancellationToken cancellationToken) {
        if (string.IsNullOrEmpty(html) || maximumCharacters <= 0) return string.Empty;
        var text = new StringBuilder(Math.Min(html!.Length, maximumCharacters));
        int pendingBreaks = 0;
        bool pendingSpace = false;
        bool preformatted = false;
        int position = 0;
        long checkAt = 0;
        while (position < html.Length && text.Length < maximumCharacters) {
            if (position >= checkAt) {
                cancellationToken.ThrowIfCancellationRequested();
                checkAt = (long)position + 1024;
            }
            char value = html[position++];
            if (value == '<' && position < html.Length) {
                if (StartsAt(html, position, "!--")) {
                    int commentEnd = html.IndexOf("-->", position + 3, StringComparison.Ordinal);
                    position = commentEnd < 0 ? html.Length : commentEnd + 3;
                    continue;
                }

                bool closing = html[position] == '/';
                int nameStart = closing ? position + 1 : position;
                bool declaration = html[position] == '!' || html[position] == '?';
                // HTML starts a tag only at an ASCII letter; "<" before other text is literal.
                if (declaration || (nameStart < html.Length && IsAsciiLetter(html[nameStart]))) {
                    int nameEnd = nameStart;
                    while (nameEnd < html.Length && IsNameCharacter(html[nameEnd])) nameEnd++;
                    int tagEnd = FindTagEnd(html, nameEnd);
                    position = tagEnd < 0 ? html.Length : tagEnd + 1;
                    if (declaration || tagEnd < 0) continue;
                    string tag = html.Substring(nameStart, nameEnd - nameStart);
                    if (!closing && Hidden.Contains(tag)) {
                        position = SkipHidden(html, position, tag);
                    } else if (tag.Equals("br", StringComparison.OrdinalIgnoreCase)) {
                        if (text.Length != 0 && pendingBreaks < maximumCharacters) pendingBreaks++;
                    } else if (Blocks.Contains(tag)) {
                        if (text.Length != 0 && pendingBreaks == 0) pendingBreaks = 1;
                        if (tag.Equals("pre", StringComparison.OrdinalIgnoreCase)) preformatted = !closing;
                    } else if (tag.Equals("td", StringComparison.OrdinalIgnoreCase) ||
                        tag.Equals("th", StringComparison.OrdinalIgnoreCase)) {
                        // A cell start also separates cells, because HTML lets their end tags be omitted.
                        if (text.Length != 0) pendingSpace = true;
                    }
                    continue;
                }
            }

            if (value == '&') {
                int semicolon = FindEntityEnd(html, position);
                if (semicolon >= 0) {
                    string entity = html.Substring(position - 1, semicolon - position + 2);
                    string decoded = WebUtility.HtmlDecode(entity);
                    if (decoded != entity) {
                        foreach (char character in decoded) Append(character);
                        position = semicolon + 1;
                        continue;
                    }
                }
            }
            Append(value);
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (text.Length != 0 && char.IsHighSurrogate(text[text.Length - 1])) text.Length--;
        return text.ToString();

        void Append(char value) {
            if (!preformatted && IsHtmlWhitespace(value)) {
                if (text.Length != 0) pendingSpace = true;
                return;
            }
            int remaining = maximumCharacters - text.Length;
            if (pendingBreaks > 0) {
                text.Append('\n', Math.Min(remaining, pendingBreaks));
            } else if (pendingSpace && remaining > 0 && text[text.Length - 1] != '\n') {
                text.Append(' ');
            }
            pendingBreaks = 0;
            pendingSpace = false;
            if (text.Length < maximumCharacters) text.Append(value);
        }
    }

    private static int FindEntityEnd(string html, int position) {
        int end = position;
        if (end < html.Length && html[end] == '#') end++;
        while (end < html.Length && end - position < 32 && char.IsLetterOrDigit(html[end])) end++;
        return end < html.Length && html[end] == ';' && end > position ? end : -1;
    }

    private static bool IsAsciiLetter(char value) => value is >= 'a' and <= 'z' or >= 'A' and <= 'Z';

    private static bool IsNameCharacter(char value) => char.IsLetterOrDigit(value) || value is ':' or '-' or '_';

    private static bool IsHtmlWhitespace(char value) => value is ' ' or '\t' or '\r' or '\n' or '\f';

    private static bool StartsAt(string value, int offset, string prefix) =>
        value.Length - offset >= prefix.Length &&
        string.CompareOrdinal(value, offset, prefix, 0, prefix.Length) == 0;

    private static int FindTagEnd(string html, int position) {
        char quote = '\0';
        while (position < html.Length) {
            char value = html[position];
            if (quote != '\0') {
                if (value == quote) quote = '\0';
            } else if (value is '"' or '\'') {
                quote = value;
            } else if (value == '>') {
                return position;
            }
            position++;
        }
        return -1;
    }

    private static int SkipHidden(string html, int position, string tag) {
        if (tag.Equals("head", StringComparison.OrdinalIgnoreCase)) {
            // The head end tag can be omitted, so the body start also ends the head.
            int body = FindTagStart(html, position, "<body");
            int end = SkipToClosing(html, position, tag);
            return body >= 0 && body < end ? body : end;
        }
        return SkipToClosing(html, position, tag);
    }

    private static int FindTagStart(string html, int position, string start) {
        int match;
        while ((match = html.IndexOf(start, position, StringComparison.OrdinalIgnoreCase)) >= 0) {
            position = match + start.Length;
            if (position < html.Length && !IsNameCharacter(html[position])) return match;
        }
        return -1;
    }

    private static int SkipToClosing(string html, int position, string tag) {
        string closing = "</" + tag;
        int match;
        while ((match = html.IndexOf(closing, position, StringComparison.OrdinalIgnoreCase)) >= 0) {
            position = match + closing.Length;
            if (position == html.Length || IsNameCharacter(html[position])) continue;
            int end = FindTagEnd(html, position);
            return end < 0 ? html.Length : end + 1;
        }
        return html.Length;
    }
}
