namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    private static readonly bool[] PotentialInlineStartLookup = CreatePotentialInlineStartLookup();

    private static bool[] CreatePotentialInlineStartLookup() {
        var lookup = new bool[128];
        lookup['['] = true;
        lookup['!'] = true;
        lookup['`'] = true;
        lookup['*'] = true;
        lookup['_'] = true;
        lookup['~'] = true;
        lookup['='] = true;
        lookup['+'] = true;
        lookup['^'] = true;
        return lookup;
    }

    // Characters at which a plain text run may end: the potential inline starts, line feeds,
    // backslash escapes, entities and angle brackets.
    private static readonly char[] PlainTextRunStops = { '[', '!', '`', '*', '_', '~', '=', '+', '^', '\n', '\\', '&', '<' };

    /// <summary>
    /// Finds where a text run that started before <paramref name="position"/> ends when no autolink,
    /// abbreviation or parser extension can start inside it: at the first potential inline start, line feed,
    /// escaped character, entity, or angle bracket that starts inline HTML or an angle autolink.
    /// </summary>
    private static int FindPlainTextRunEnd(string text, int position, bool allowInlineHtml, bool allowLinks, bool allowImages) {
        while (position < text.Length) {
            int next = text.IndexOfAny(PlainTextRunStops, position);
            if (next < 0) {
                return text.Length;
            }

            position = next;
            char value = text[position];
            switch (value) {
                case '\\':
                    if (position + 1 < text.Length && IsBackslashEscapable(text[position + 1])) {
                        return position;
                    }
                    break;
                case '&':
                    if (TryConsumeHtmlEntityText(text, position, out _, out _)) {
                        return position;
                    }
                    break;
                case '<':
                    if (allowInlineHtml || IsAngleAutolinkStart(text, position)) {
                        return position;
                    }
                    break;
                case '[' when !allowLinks:
                case '!' when !allowImages:
                    break;
                default:
                    return position;
            }

            position++;
        }

        return position;
    }

    internal static bool IsBackslashEscapable(char c) {
        // CommonMark backslash-escapable ASCII punctuation.
        return c switch {
            '\\' => true,
            '`' => true,
            '*' => true,
            '_' => true,
            '{' => true,
            '}' => true,
            '[' => true,
            ']' => true,
            '(' => true,
            ')' => true,
            '#' => true,
            '$' => true,
            '%' => true,
            '&' => true,
            '+' => true,
            ',' => true,
            '-' => true,
            '.' => true,
            '/' => true,
            ':' => true,
            ';' => true,
            '<' => true,
            '!' => true,
            '"' => true,
            '\'' => true,
            '|' => true,
            '>' => true,
            '?' => true,
            '@' => true,
            '^' => true,
            '~' => true,
            '=' => true,
            _ => false
        };
    }

    private static bool IsIntrawordDelimiter(string text, int start, int markerLength) {
        // Pragmatic GFM-ish rule: treat '_' emphasis markers as disabled when they appear inside "words".
        // This avoids accidentally italicizing identifiers like foo_bar_baz.
        if (string.IsNullOrEmpty(text)) return false;
        int left = start - 1;
        int right = start + markerLength;
        if (left < 0 || right >= text.Length) return false;
        return char.IsLetterOrDigit(text[left]) && char.IsLetterOrDigit(text[right]);
    }

    private static bool IsPotentialInlineStart(char c, bool allowInlineHtml, bool allowLinks, bool allowImages) {
        if (allowInlineHtml && c == '<') return true;
        if (c < PotentialInlineStartLookup.Length && PotentialInlineStartLookup[c]) {
            if (!allowLinks && c == '[') return false;
            if (!allowImages && c == '!') return false;
            return true;
        }
        return false;
    }

    // The next character that can matter to ContainsPotentialInlineSyntax, or the end. Plain text, the
    // usual case, is passed over many characters at a time where the platform can.
    private static int NextPotentialInlineSyntax(string text, int start, int end) {
#if NET8_0_OR_GREATER
        int offset = text.AsSpan(start, end - start).IndexOfAny(PotentialInlineSyntaxValues);
        return offset < 0 ? end : start + offset;
#else
        return start;
#endif
    }

#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> PotentialInlineSyntaxValues = CreatePotentialInlineSyntaxValues();

    private static System.Buffers.SearchValues<char> CreatePotentialInlineSyntaxValues() {
        var characters = new List<char> { '\\', '&', '\n', '<', '$' };
        for (int i = 0; i < PotentialInlineStartLookup.Length; i++) {
            if (PotentialInlineStartLookup[i]) {
                characters.Add((char)i);
            }
        }

        return System.Buffers.SearchValues.Create(characters.ToArray());
    }
#endif

    private static bool ContainsPotentialInlineSyntax(
        string text,
        MarkdownLoadOptions options,
        bool allowLinks,
        bool allowImages) =>
        ContainsPotentialInlineSyntax(text, 0, text.Length, options, allowLinks, allowImages);

    private static bool ContainsPotentialInlineSyntax(
        string text,
        int start,
        int end,
        MarkdownLoadOptions options,
        bool allowLinks,
        bool allowImages) {
        for (int i = NextPotentialInlineSyntax(text, start, end); i < end; i = NextPotentialInlineSyntax(text, i + 1, end)) {
            char value = text[i];
            if (value == '\\' || value == '&' || value == '\n' ||
                IsPotentialInlineStart(value, options.InlineHtml, allowLinks, allowImages)) {
                return true;
            }

            if (value == '$' && options.Math) {
                return true;
            }
        }

        return allowLinks && ContainsPotentialBareAutolinkSyntax(text, start, end, options);
    }

    // Whether the text of a bracketed label without a definition can hold inlines of its own. A "!" that opens no
    // image and an "@" on its own, as in "[!NOTE]" and "[@]", cannot, so such a label stays one piece of text.
    private static bool LabelMayContainInlines(string label, MarkdownLoadOptions options) {
        if (!ContainsPotentialInlineSyntax(label, options, allowLinks: true, allowImages: true)) {
            return false;
        }

        bool isLoneMarker = label.Length > 0 && label[0] is '!' or '@' && (label.Length == 1 || label[1] != '[');
        return !isLoneMarker || ContainsPotentialInlineSyntax(label.Substring(1), options, allowLinks: true, allowImages: true);
    }

    private static readonly char[] BareAutolinkMarkerCharacters = { ':', '.', '@' };

    // One pass over the text: every bare autolink form contains ':' (schemes), '.' (www.) or '@' (email),
    // so only those positions are compared against the enabled prefixes.
    private static bool ContainsPotentialBareAutolinkSyntax(string text, MarkdownLoadOptions options) =>
        !string.IsNullOrEmpty(text) && ContainsPotentialBareAutolinkSyntax(text, 0, text.Length, options);

    private static bool ContainsPotentialBareAutolinkSyntax(string text, int start, int end, MarkdownLoadOptions options) {
        if (start >= end) {
            return false;
        }

        bool urls = options.AutolinkUrls;
        bool www = options.AutolinkWwwUrls;
        bool schemes = options.AutolinkBareSchemeUrls;
        bool emails = options.AutolinkEmails;
        if (!urls && !www && !schemes && !emails) {
            return false;
        }

        var wwwComparison = options.AutolinkRequireLowercaseWwwPrefix
            ? StringComparison.Ordinal
            : StringComparison.OrdinalIgnoreCase;
        var schemeComparison = options.AutolinkRequireLowercaseBareSchemePrefix
            ? StringComparison.Ordinal
            : StringComparison.OrdinalIgnoreCase;
        for (int index = text.IndexOfAny(BareAutolinkMarkerCharacters, start, end - start); index >= 0; index = text.IndexOfAny(BareAutolinkMarkerCharacters, index + 1, end - index - 1)) {
            char value = text[index];
            if (value == '@') {
                if (emails) {
                    return true;
                }

                continue;
            }

            if (value == '.') {
                if (www && index > start && (text[index - 1] is 'w' or 'W') && EndsWithAt(text, index, "www", wwwComparison)) {
                    return true;
                }

                continue;
            }

            bool slashes = index + 2 < text.Length && text[index + 1] == '/' && text[index + 2] == '/';
            if (urls && slashes
                && (EndsWithAt(text, index, "http", StringComparison.Ordinal) || EndsWithAt(text, index, "https", StringComparison.Ordinal))) {
                return true;
            }

            if (schemes
                && (IsEnabledBareSchemeAt(text, index, options, "mailto", "mailto:", schemeComparison)
                    || (slashes && IsEnabledBareSchemeAt(text, index, options, "ftp", "ftp://", schemeComparison))
                    || IsEnabledBareSchemeAt(text, index, options, "tel", "tel:", schemeComparison)
                    || IsEnabledBareSchemeAt(text, index, options, "xmpp", "xmpp:", schemeComparison))) {
                return true;
            }
        }

        return false;
    }

    private static bool EndsWithAt(string text, int index, string value, StringComparison comparison) =>
        index >= value.Length && string.Compare(text, index - value.Length, value, 0, value.Length, comparison) == 0;

    private static bool IsEnabledBareSchemeAt(
        string text,
        int colonIndex,
        MarkdownLoadOptions options,
        string name,
        string scheme,
        StringComparison comparison) =>
        EndsWithAt(text, colonIndex, name, comparison) && IsBareSchemePrefixEnabled(options, scheme);
}
