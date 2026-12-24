namespace OfficeIMO.AsciiDoc;

internal sealed class AsciiDocInlineParser {
    private readonly AsciiDocSyntaxFactory _factory;
    private readonly AsciiDocLoadOptions _options;
    private readonly System.Threading.CancellationToken _cancellationToken;
    private int _nodeCount;
    private int _failedMacroNameStart = -1;
    private int _failedMacroNameEnd;
    private Dictionary<string, (int Start, int End)>? _failedTokenSearches;
    private Dictionary<char, (int Start, int Found)>? _foundCharacters;
    private RangeSearches _range = new RangeSearches(0);

    internal AsciiDocInlineParser(AsciiDocSyntaxFactory factory, AsciiDocLoadOptions options, System.Threading.CancellationToken cancellationToken = default) {
        _factory = factory;
        _options = options;
        _cancellationToken = cancellationToken;
    }

    internal AsciiDocInlineSequence Parse(int start, int end) => ParseRange(start, end, 0);

    private AsciiDocInlineSequence ParseRange(int start, int end, int depth) {
        if (depth > _options.MaxInlineNestingDepth) throw AsciiDocDocument.Limit("MaxInlineNestingDepth", _options.MaxInlineNestingDepth);
        var items = new List<AsciiDocInline>();
        var syntax = new List<AsciiDocSyntaxNode>();
        RangeSearches outerRange = _range;
        _range = new RangeSearches(start);
        int textStart = start;
        int index = start;
        while (index < end) {
            if ((index & 1023) == 0) _cancellationToken.ThrowIfCancellationRequested();
            // An escape consumes itself and the following character. Because the parser
            // advances past both characters, it never lands on an escaped backslash and
            // does not need to rescan the preceding run for every slash.
            if (_factory.Source.Text[index] == '\\') { index += Math.Min(2, end - index); continue; }
            AsciiDocInline? item = TryParseExplicit(index, end, depth, out int next);
            if (item == null) { index++; continue; }
            AddText(textStart, index, items, syntax);
            Add(item, items, syntax);
            index = next;
            textStart = index;
        }
        AddText(textStart, end, items, syntax);
        _range = outerRange;
        AsciiDocSyntaxNode sequenceSyntax = _factory.Node(AsciiDocSyntaxKind.InlineSequence, start, end, syntax);
        return new AsciiDocInlineSequence(sequenceSyntax, items);
    }

    private AsciiDocInline? TryParseExplicit(int start, int end, int depth, out int next) {
        next = start;
        string source = _factory.Source.Text;
        if (source[start] == '<' && start + 1 < end && source[start + 1] == '<') return ParseReference(start, end, false, out next);
        if (source[start] == '[' && start + 1 < end && source[start + 1] == '[') return ParseReference(start, end, true, out next);
        if (source[start] == '{') return ParseAttributeReference(start, end, out next);
        if (AsciiDocText.IsAsciiLetter(source[start])) {
            AsciiDocInline? macro = ParseMacro(start, end, depth, out next);
            if (macro != null) return macro;
        }
        if (source[start] == '+') return ParsePassthrough(start, end, out next);
        return ParseFormatting(start, end, depth, out next);
    }

    private AsciiDocInline? ParseReference(int start, int end, bool anchor, out int next) {
        string source = _factory.Source.Text;
        bool bibliography = anchor && start + 2 < end && source[start + 2] == '[';
        int markerLength = bibliography ? 3 : 2;
        string close = anchor ? new string(']', markerLength) : ">>";
        int closing = FindToken(source, close, start + markerLength, end);
        if (closing < 0) { next = start; return null; }
        int contentStart = start + markerLength;
        string content = source.Substring(contentStart, closing - contentStart);
        int comma = FindUnescaped(content, ',');
        string target = comma < 0 ? content : content.Substring(0, comma);
        string? label = comma < 0 ? null : content.Substring(comma + 1);
        next = closing + markerLength;
        AsciiDocSyntaxKind kind = anchor ? AsciiDocSyntaxKind.InlineAnchor : AsciiDocSyntaxKind.InlineCrossReference;
        AsciiDocSyntaxNode syntax = _factory.Node(kind, start, next);
        return anchor
            ? new AsciiDocAnchorInline(syntax, target, label, bibliography)
            : new AsciiDocCrossReferenceInline(syntax, target, label);
    }

    private AsciiDocInline? ParseAttributeReference(int start, int end, out int next) {
        string source = _factory.Source.Text;
        next = start;
        // Braces before a character that a name cannot contain all fail on that character.
        if (start < _range.FailedNameEnd || FindUnescaped(source, '}', start + 1, end) < 0) return null;
        int closing = start + 1;
        while (closing < end && source[closing] != '}' && AsciiDocText.IsAttributeNameCharacter(source[closing])) {
            if ((closing & 1023) == 0) _cancellationToken.ThrowIfCancellationRequested();
            if (source[closing] == '\\') {
                closing++;
                if (closing >= end || !AsciiDocText.IsAttributeNameCharacter(source[closing])) break;
            }
            closing++;
        }
        // An escaped brace is part of the name, so stopping on a brace means that the reference closes there.
        if (closing >= end || source[closing] != '}') {
            _range.FailedNameEnd = Math.Min(closing, end);
            return null;
        }
        if (closing == start + 1) return null;
        string name = source.Substring(start + 1, closing - start - 1);
        next = closing + 1;
        return new AsciiDocAttributeReferenceInline(_factory.Node(AsciiDocSyntaxKind.InlineAttributeReference, start, next), name);
    }

    private AsciiDocInline? ParseMacro(int start, int end, int depth, out int next) {
        // Suffixes of a failed identifier use the same target and brackets.
        // Scanning each suffix again would be quadratic on long literal words.
        if (start >= _failedMacroNameStart && start < _failedMacroNameEnd) {
            next = start;
            return null;
        }
        string source = _factory.Source.Text;
        int nameEnd = start + 1;
        while (nameEnd < end && (AsciiDocText.IsAsciiLetter(source[nameEnd]) || char.IsDigit(source[nameEnd]) || source[nameEnd] == '_' || source[nameEnd] == '-')) {
            if ((nameEnd & 1023) == 0) _cancellationToken.ThrowIfCancellationRequested();
            nameEnd++;
        }
        _failedMacroNameStart = start;
        _failedMacroNameEnd = nameEnd;
        if (nameEnd >= end || source[nameEnd] != ':') {
            next = start;
            return null;
        }
        // Footnotes may immediately follow a word. Retain the failed-name cache
        // for the prefix, but let the next scan recognize the supported suffix.
        const string footnoteName = "footnote";
        int footnoteStart = nameEnd - footnoteName.Length;
        if (footnoteStart > start && string.CompareOrdinal(source, footnoteStart, footnoteName, 0, footnoteName.Length) == 0) {
            _failedMacroNameEnd = footnoteStart;
            next = start;
            return null;
        }
        string name = source.Substring(start, nameEnd - start);
        int open = FindUnescaped(source, '[', nameEnd + 1, end);
        if (open < 0) { next = start; return null; }
        // Text macros end at the next bracket. Others can hold brackets inside quoted attribute values.
        int close = FindUnescaped(source, ']', open + 1, end);
        if (close >= 0 && name != footnoteName && !IsStem(name) && name != "pass") close = FindAttributeListEnd(source, open, end);
        if (close < 0) { next = start; return null; }
        string target = source.Substring(nameEnd + 1, open - nameEnd - 1);
        string attributes = source.Substring(open + 1, close - open - 1);
        next = close + 1;
        AsciiDocSyntaxKind kind = IsStem(name) ? AsciiDocSyntaxKind.InlineStem : AsciiDocSyntaxKind.InlineMacro;
        AsciiDocSyntaxNode syntax = _factory.Node(kind, start, next);
        if (name == "footnote") return new AsciiDocFootnoteInline(syntax, target, attributes, ParseRange(open + 1, close, depth + 1));
        return IsStem(name) && target.Length == 0
            ? new AsciiDocStemInline(syntax, name, attributes)
            : new AsciiDocMacroInline(syntax, name, target, attributes);
    }

    private AsciiDocInline? ParsePassthrough(int start, int end, out int next) {
        string source = _factory.Source.Text;
        int length = 1;
        while (length < 3 && start + length < end && source[start + length] == '+') length++;
        string marker = new string('+', length);
        int close = FindToken(source, marker, start + length, end);
        if (close < 0 || close == start + length) { next = start; return null; }
        next = close + length;
        string content = source.Substring(start + length, close - start - length);
        return new AsciiDocPassthroughInline(_factory.Node(AsciiDocSyntaxKind.InlinePassthrough, start, next), marker, content);
    }

    private AsciiDocInline? ParseFormatting(int start, int end, int depth, out int next) {
        string source = _factory.Source.Text;
        if (!TryGetStyle(source[start], out AsciiDocInlineStyle style)) { next = start; return null; }
        int length = start + 1 < end && source[start + 1] == source[start] ? 2 : 1;
        if (length == 1 && !IsConstrainedOpening(source, start, end)) { next = start; return null; }
        string marker = new string(source[start], length);
        int search = start + length;
        int close = -1;
        // Without a usable closing marker here, later markers of the same style have none either.
        if (length == 2 || !_range.FailedClosings.Contains(marker)) {
            while ((close = FindToken(source, marker, search, end)) >= 0) {
                if (close > start + length && (length == 2 || IsConstrainedClosing(source, close, length, end))) break;
                search = close + length;
            }
            if (close < 0 && length == 1) _range.FailedClosings.Add(marker);
        }
        if (close < 0) { next = start; return null; }
        AsciiDocInlineSequence content = ParseRange(start + length, close, depth + 1);
        next = close + length;
        var children = new List<AsciiDocSyntaxNode> {
            _factory.Node(AsciiDocSyntaxKind.InlineFormattingMarker, start, start + length),
            content.Syntax,
            _factory.Node(AsciiDocSyntaxKind.InlineFormattingMarker, close, next)
        };
        AsciiDocSyntaxNode syntax = _factory.Node(AsciiDocSyntaxKind.InlineFormatted, start, next, children);
        return new AsciiDocFormattedInline(syntax, style, marker, content);
    }

    private void AddText(int start, int end, List<AsciiDocInline> items, List<AsciiDocSyntaxNode> syntaxNodes) {
        if (end <= start) return;
        AsciiDocSyntaxNode syntax = _factory.Node(AsciiDocSyntaxKind.InlineText, start, end);
        Add(new AsciiDocTextInline(syntax), items, syntaxNodes);
    }

    private void Add(AsciiDocInline item, List<AsciiDocInline> items, List<AsciiDocSyntaxNode> syntaxNodes) {
        _nodeCount++;
        if (_nodeCount > _options.MaxInlineNodeCount) throw AsciiDocDocument.Limit("MaxInlineNodeCount", _options.MaxInlineNodeCount);
        items.Add(item);
        syntaxNodes.Add(item.Syntax);
    }

    private static bool TryGetStyle(char marker, out AsciiDocInlineStyle style) {
        switch (marker) {
            case '*': style = AsciiDocInlineStyle.Strong; return true;
            case '_': style = AsciiDocInlineStyle.Emphasis; return true;
            case '`': style = AsciiDocInlineStyle.Monospace; return true;
            case '#': style = AsciiDocInlineStyle.Highlight; return true;
            case '~': style = AsciiDocInlineStyle.Subscript; return true;
            case '^': style = AsciiDocInlineStyle.Superscript; return true;
            default: style = default; return false;
        }
    }

    private static bool IsConstrainedOpening(string source, int start, int end) {
        int inner = start + 1;
        return AsciiDocInlineFormattingRules.CanOpen(start == 0 ? null : (char?)source[start - 1], inner < end ? (char?)source[inner] : null);
    }

    private static bool IsConstrainedClosing(string source, int close, int length, int end) {
        int afterIndex = close + length;
        return AsciiDocInlineFormattingRules.CanClose(close > 0 ? (char?)source[close - 1] : null, afterIndex < end ? (char?)source[afterIndex] : null);
    }

    private static bool IsStem(string name) =>
        string.Equals(name, "stem", StringComparison.Ordinal) ||
        string.Equals(name, "latexmath", StringComparison.Ordinal) ||
        string.Equals(name, "asciimath", StringComparison.Ordinal);

    private int FindToken(string source, string token, int start, int end) {
        if (WasFailedSearch(source, token, start, end)) return -1;
        for (int index = start; index + token.Length <= end; index++) {
            if ((index & 1023) == 0) _cancellationToken.ThrowIfCancellationRequested();
            if (source[index] == '\\') { index++; continue; }
            bool match = true;
            for (int offset = 0; offset < token.Length; offset++) {
                if (source[index + offset] != token[offset]) { match = false; break; }
            }
            if (match) return index;
        }
        RememberFailedSearch(source, token, start, end);
        return -1;
    }

    private int FindUnescaped(string source, char token, int start, int end) {
        string key = token.ToString();
        if (WasFailedSearch(source, key, start, end)) return -1;
        // Many unfinished constructs can share one distant closing character.
        bool isSource = ReferenceEquals(source, _factory.Source.Text);
        if (isSource && _foundCharacters != null && _foundCharacters.TryGetValue(token, out var known)
            && start >= known.Start && start <= known.Found && known.Found < end) return known.Found;
        for (int index = start; index < end; index++) {
            if ((index & 1023) == 0) _cancellationToken.ThrowIfCancellationRequested();
            if (source[index] == '\\') { index++; continue; }
            if (source[index] != token) continue;
            if (isSource) (_foundCharacters ??= new Dictionary<char, (int Start, int Found)>())[token] = (start, index);
            return index;
        }
        RememberFailedSearch(source, key, start, end);
        return -1;
    }

    private bool WasFailedSearch(string source, string token, int start, int end) =>
        ReferenceEquals(source, _factory.Source.Text) && _failedTokenSearches != null &&
        _failedTokenSearches.TryGetValue(token, out var range) && start >= range.Start && end <= range.End;

    private void RememberFailedSearch(string source, string token, int start, int end) {
        if (!ReferenceEquals(source, _factory.Source.Text)) return;
        (_failedTokenSearches ??= new Dictionary<string, (int Start, int End)>(StringComparer.Ordinal))[token] = (start, end);
    }

    private int FindUnescaped(string source, char token) => FindUnescaped(source, token, 0, source.Length);

    /// <summary>Finds the end of an attribute list, ignoring brackets inside quoted values.</summary>
    private int FindAttributeListEnd(string source, int open, int end) {
        // Two scans that reach the same position in the same quote state end the same way. Once one
        // scan of this range has failed, later ones record their path and stop where they join it.
        byte[]? visited = _range.VisitedBrackets;
        char quote = '\0';
        bool atValueStart = true;
        for (int index = open + 1; index < end; index++) {
            if ((index & 1023) == 0) _cancellationToken.ThrowIfCancellationRequested();
            char current = source[index];
            // Up to the first character, the meaning of a quote depends on where the list opened.
            if (visited != null && !atValueStart) {
                byte state = quote == '\0' ? (byte)1 : quote == '"' ? (byte)2 : (byte)4;
                if ((visited[index - _range.Start] & state) != 0) return -1;
                visited[index - _range.Start] |= state;
            }
            if (!char.IsWhiteSpace(current)) atValueStart = false;
            if (current == '\\') { index++; continue; }
            if (quote != '\0') {
                if (current == quote) quote = '\0';
                continue;
            }
            if (AsciiDocAttributeSyntax.IsValueQuote(source, index, open + 1, end, _cancellationToken)) quote = current;
            // The marks of a successful scan stay behind the macro that it completes.
            else if (current == ']') return index;
        }
        if (visited == null) _range.VisitedBrackets = new byte[end - _range.Start];
        return -1;
    }

    /// <summary>Search results that hold for one parsed range, where the end decides which markers can close.</summary>
    private sealed class RangeSearches {
        private HashSet<string>? _failedClosings;
        internal RangeSearches(int start) => Start = start;
        internal int Start { get; }
        internal int FailedNameEnd { get; set; }
        internal byte[]? VisitedBrackets { get; set; }
        internal HashSet<string> FailedClosings => _failedClosings ??= new HashSet<string>(StringComparer.Ordinal);
    }
}
