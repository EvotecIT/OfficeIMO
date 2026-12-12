using System.Runtime.CompilerServices;

namespace OfficeIMO.Yaml;

/// <summary>
/// The YAML 1.2.2 scanner. It turns the decoded text into <see cref="YamlToken"/> values without allocating.
/// Whitespace, line breaks and comments are not tokens: they are the gaps between token spans.
/// </summary>
/// <remarks>
/// The scanner is a ref struct over the current text span so string input is never copied. Everything that must
/// survive between reads (positions, indentation and flow stacks, implicit-key candidates and the token queue) lives
/// in <see cref="YamlScanContext"/>. Buffered input grows the span in place while a token is scanned; it is only
/// compacted between tokens.
/// </remarks>
internal ref partial struct YamlScanner {
    private const int MaxImplicitKeyLength = 1024;

    private ReadOnlySpan<char> _text;
    private readonly YamlScanContext _c;

    public YamlScanner(ReadOnlySpan<char> text, YamlScanContext context) {
        _text = text;
        _c = context;
    }

    /// <summary>Gets the current text span. Absolute offsets map to it by subtracting <see cref="YamlScanContext.Base"/>.</summary>
    public readonly ReadOnlySpan<char> Text => _text;

    // ---------------------------------------------------------------- token queue

    /// <summary>Returns the next token, scanning ahead as far as implicit keys require.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public ref YamlToken Peek() {
        YamlScanContext c = _c;
        if (c.ReadyCount > 0) return ref c.Tokens[c.TokenHead];
        return ref PeekAhead();
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private ref YamlToken PeekAhead() {
        YamlScanContext c = _c;
        while (NeedMoreTokens(out int level)) {
            if (level < c.FlowLevel) ScanNestedKey(level);
            else FetchNextToken();
        }
        return ref c.Tokens[c.TokenHead];
    }

    /// <summary>Consumes the token returned by <see cref="Peek"/>.</summary>
    public void Skip() {
        YamlScanContext c = _c;
        c.TokenHead++;
        c.TokenCount--;
        c.ReadyCount--;
        c.TokensParsed++;
        if (c.TokenCount == 0) c.TokenHead = 0;
    }

    private bool NeedMoreTokens(out int level) {
        YamlScanContext c = _c;
        level = c.FlowLevel;
        if (c.TokenCount == 0) return !c.StreamEndProduced;
        if (c.StreamEndProduced) {
            c.ReadyCount = c.TokenCount;
            return false;
        }
        // The parser peeks several times per token; candidates go stale only when the position moves.
        if (c.Base + c.Pos != c.StaleCheckedAt) StaleSimpleKeys();
        // A level's candidate was saved before the next level opened, so token numbers grow with the level and the
        // lowest candidate is the only one that can wait on the head token.
        YamlSimpleKey[] keys = c.SimpleKeys;
        for (int i = 0; i <= c.FlowLevel; i++) {
            if (!keys[i].Possible) continue;
            c.ReadyCount = keys[i].TokenNumber - c.TokensParsed;
            level = i;
            return c.ReadyCount == 0;
        }
        c.ReadyCount = c.TokenCount;
        return false;
    }

    private void ScanNestedKey(int level) {
        YamlScanContext c = _c;
        int line = c.Line, oldest = c.StaleOldest;
        // Only a line break or the length limit can expire an outer key inside a flow collection.
        do {
            FetchNextToken();
        } while (c.FlowLevel > level && c.Line == line &&
            c.Base + c.Pos - oldest <= MaxImplicitKeyLength && !c.StreamEndProduced);
    }

    private void Enqueue(in YamlToken token) {
        YamlScanContext c = _c;
        EnsureTokenCapacity();
        c.Tokens[c.TokenHead + c.TokenCount] = token;
        c.TokenCount++;
    }

    private void Insert(int tokenNumber, in YamlToken token) {
        YamlScanContext c = _c;
        EnsureTokenCapacity();
        int index = c.TokenHead + (tokenNumber - c.TokensParsed);
        YamlToken[] tokens = c.Tokens;
        // The queue holds a few tokens, so shifting them one by one beats Array.Copy, whose fixed cost dominated
        // reading block mappings (two inserts per key).
        for (int i = c.TokenHead + c.TokenCount; i > index; i--) tokens[i] = tokens[i - 1];
        tokens[index] = token;
        c.TokenCount++;
    }

    private void EnsureTokenCapacity(int needed = 1) {
        YamlScanContext c = _c;
        if (c.TokenHead + c.TokenCount > c.Tokens.Length - needed) MakeTokenSpace(c, needed);
    }

    private static void MakeTokenSpace(YamlScanContext c, int needed) {
        if (c.TokenHead > 0) {
            Array.Copy(c.Tokens, c.TokenHead, c.Tokens, 0, c.TokenCount);
            c.TokenHead = 0;
            if (c.TokenCount <= c.Tokens.Length - needed) return;
        }
        c.Tokens = YamlScanContext.Grow(c.Tokens, c.TokenCount);
    }

    /// <summary>Records the end of a token that has a source span, for block ends, empty nodes and line tracking.</summary>
    private void Finish(ref YamlToken token) {
        Track(in token);
        Enqueue(token);
    }

    /// <summary>Records the end of a token as <see cref="Finish"/> does, for a token the parser takes without the queue.</summary>
    private void Track(in YamlToken token) {
        YamlScanContext c = _c;
        c.LastEnd = token.End;
        c.LastEndLine = token.EndLine;
        c.LastEndColumn = token.EndColumn;
        c.LastLine = token.EndColumn == 0 && token.EndLine > token.StartLine ? token.EndLine - 1 : token.EndLine;
    }

    // ---------------------------------------------------------------- character access

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private char At(int index) => (uint)index < (uint)_text.Length ? _text[index] : AtSlow(index);

    private char AtSlow(int index) {
        if (index < 0) return '\0';
        while (index >= _text.Length && Fill()) { }
        return index < _text.Length ? _text[index] : '\0';
    }

    /// <summary>Returns whether a character exists at the index, reading more buffered input if needed.</summary>
    private bool HasChar(int index) {
        while (index >= _text.Length) {
            if (!Fill()) return false;
        }
        return true;
    }

    private bool Fill() {
        YamlScanContext c = _c;
        if (c.IsFinal) return false;
        bool read = c.Fill();
        _text = new ReadOnlySpan<char>(c.Buffer, 0, c.Length);
        return read;
    }

    private void CompactAtSafePoint() {
        YamlScanContext c = _c;
        if (c.Source is null) return;
        int before = c.Base;
        c.Compact();
        if (c.Base != before) _text = new ReadOnlySpan<char>(c.Buffer, 0, c.Length);
    }

    private readonly int Absolute(int relative) => relative + _c.Base;

    /// <summary>Advances over characters that contain no line break.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private void Advance(int count) {
        _c.Pos += count;
        _c.Column += count;
    }

    /// <summary>Advances over one line break (<c>\r\n</c>, <c>\n</c> or <c>\r</c>) at the current position.</summary>
    private void AdvanceBreak() {
        YamlScanContext c = _c;
        if (At(c.Pos) == '\r' && At(c.Pos + 1) == '\n') c.Pos += 2;
        else c.Pos += 1;
        c.Line++;
        c.Column = 0;
    }

    private bool IsDocumentMarker(int index, char marker) =>
        At(index) == marker && At(index + 1) == marker && At(index + 2) == marker && YamlChars.IsBlankOrBreakOrNul(At(index + 3)) && !IsNulCharacter(index + 3);

    private bool IsDocumentMarkerAt(int index) {
        char ch = At(index);
        return (ch == '-' || ch == '.') && IsDocumentMarker(index, ch);
    }

    /// <summary>True when the character at the index is a real U+0000 rather than the end of input.</summary>
    private bool IsNulCharacter(int index) => At(index) == '\0' && HasChar(index);

    private YamlToken NewToken(YamlTokenKind kind, int start, int startLine, int startColumn) {
        YamlScanContext c = _c;
        return new YamlToken {
            Kind = kind,
            Start = Absolute(start),
            StartLine = startLine,
            StartColumn = startColumn,
            End = Absolute(c.Pos),
            EndLine = c.Line,
            EndColumn = c.Column
        };
    }

    private YamlToken ZeroWidth(YamlTokenKind kind, int offset, int line, int column) => new YamlToken {
        Kind = kind,
        Start = offset,
        End = offset,
        StartLine = line,
        StartColumn = column,
        EndLine = line,
        EndColumn = column
    };

    // ---------------------------------------------------------------- errors

    private readonly YamlException Error(string code, string message) {
        YamlScanContext c = _c;
        return new YamlException(code, message, new OfficeTextPosition((long)c.Base + c.Pos, c.Line + 1, c.Column + 1));
    }

    private static YamlException Error(string code, string message, int offset, int line, int column) =>
        new YamlException(code, message, new OfficeTextPosition(offset, line + 1, column + 1));

    private void CheckScalarLength(int startRelative, int startLine, int startColumn) {
        YamlScanContext c = _c;
        if (c.Pos - startRelative > c.MaxScalarLength) {
            throw new YamlLimitExceededException(nameof(YamlReaderOptions.MaxScalarLength), c.MaxScalarLength, new OfficeTextPosition(Absolute(startRelative), startLine + 1, startColumn + 1));
        }
    }

    // ---------------------------------------------------------------- dispatch

    private void FetchNextToken() {
        if (StartToken()) DispatchToken();
    }

    /// <summary>
    /// Moves to the next token's first character, closing block collections indented deeper than its column. Returns
    /// false when the token was queued already: the stream start or end.
    /// </summary>
    private bool StartToken() {
        YamlScanContext c = _c;
        if (!c.StreamStartProduced) {
            FetchStreamStart();
            return false;
        }
        if (--c.CancelCountdown <= 0) {
            c.CancelCountdown = YamlScanContext.CancelInterval;
            c.Cancellation.ThrowIfCancellationRequested();
        }

        // Flow punctuation and values often follow another token directly or after one space.
        // Leave comments, tabs, indentation, key expiry and buffer boundaries to the general path.
        int pos = c.Pos;
        if (c.FlowLevel > 0 && c.Column > 0 && c.LastLine == c.Line && pos + 1 < _text.Length) {
            if (_text[pos] == ' ') pos++;
            int offset = c.Base + pos;
            if (_text[pos] > ' ' && _text[pos] != '#' &&
                c.StaleLine == c.Line && offset - c.StaleOldest <= MaxImplicitKeyLength) {
                Advance(pos - c.Pos);
                c.TabBefore = false;
                c.StaleCheckedAt = offset;
                return true;
            }
        }

        if (c.FlowLevel == 0 || c.Column == 0 || c.Pos >= _text.Length || _text[c.Pos] <= ' ' || _text[c.Pos] == '#') {
            ScanToNextToken();
        } else {
            c.TabBefore = false;
        }
        // In block context with no implicit-key candidate there is nothing to go stale, and nothing to close unless the
        // line is indented less than the open collection.
        if (c.FlowLevel > 0 || c.SimpleKeys[0].Possible) {
            if (c.StaleCheckedAt != c.Base + c.Pos) StaleSimpleKeys();
        } else {
            c.StaleCheckedAt = c.Base + c.Pos;
        }
        if (c.FlowLevel == 0 && c.Indent > c.Column) UnrollIndent(c.Column);

        int p = c.Pos;
        char ch = At(p);
        if (ch == '\0' && !HasChar(p)) {
            FetchStreamEnd();
            return false;
        }

        if (c.FlowLevel > 0 && c.LastLine != c.Line && c.Column <= c.Indent) {
            // Real files close flow collections under their key; outside strict mode that is accepted and reported.
            if (c.Strict || (c.Column == 0 && IsDocumentMarkerAt(p))) {
                throw Error(YamlErrorCodes.InvalidIndentation, "Flow content must be indented more than the enclosing block collection.");
            }
            ReportFlowLine(Absolute(p), c.Line, c.Column);
        }
        return true;
    }

    /// <summary>Queues the token that starts at the current position, after <see cref="StartToken"/>.</summary>
    private void DispatchToken() {
        YamlScanContext c = _c;
        int p = c.Pos;
        char ch = At(p);
        if (c.Column == 0) {
            if (ch == '%') {
                if (c.InDocument) throw Error(YamlErrorCodes.InvalidDocument, "A directive must follow a document end marker ('...') or start the stream.");
                FetchDirective();
                return;
            }
            if (ch == '-' && IsDocumentMarker(p, '-')) {
                FetchDocumentIndicator(YamlTokenKind.DocumentStart);
                return;
            }
            if (ch == '.' && IsDocumentMarker(p, '.')) {
                FetchDocumentIndicator(YamlTokenKind.DocumentEnd);
                return;
            }
        }

        c.InDocument = true;
        char next = At(p + 1);
        bool flow = c.FlowLevel > 0;
        switch (ch) {
            case '[':
                FetchFlowCollectionStart(YamlTokenKind.FlowSequenceStart);
                return;
            case '{':
                FetchFlowCollectionStart(YamlTokenKind.FlowMappingStart);
                return;
            case ']':
                FetchFlowCollectionEnd(YamlTokenKind.FlowSequenceEnd);
                return;
            case '}':
                FetchFlowCollectionEnd(YamlTokenKind.FlowMappingEnd);
                return;
            case ',':
                FetchFlowEntry();
                return;
            case '-':
                if (YamlChars.IsBlankOrBreakOrNul(next)) {
                    FetchBlockEntry();
                    return;
                }
                break;
            case '?':
                if (YamlChars.IsBlankOrBreakOrNul(next)) {
                    FetchKey();
                    return;
                }
                break;
            case ':':
                if (YamlChars.IsBlankOrBreakOrNul(next) || (flow && (YamlChars.IsFlowIndicator(next) || c.AdjacentValue))) {
                    FetchValue();
                    return;
                }
                break;
            case '*':
                FetchAnchor(YamlTokenKind.Alias);
                return;
            case '&':
                FetchAnchor(YamlTokenKind.Anchor);
                return;
            case '!':
                FetchTag();
                return;
            case '|':
            case '>':
                if (!flow) {
                    FetchBlockScalar(ch == '|' ? YamlStyle.Literal : YamlStyle.Folded);
                    return;
                }
                break;
            case '\'':
                FetchFlowScalar(single: true);
                return;
            case '"':
                FetchFlowScalar(single: false);
                return;
        }

        if (CanStartPlain(ch, next, flow)) {
            FetchPlainScalar();
            return;
        }
        if (ch == '%' ) throw Error(YamlErrorCodes.InvalidDocument, "A directive must start at the beginning of a line, outside a document.");
        if (ch == '#') throw Error(YamlErrorCodes.InvalidCharacter, "A comment must be separated from the preceding token by whitespace.");
        if (ch == '\t') throw Error(YamlErrorCodes.InvalidIndentation, "A tab character cannot be used here.");
        throw Error(YamlErrorCodes.InvalidCharacter, "Found a character that cannot start any token: '" + Describe(ch) + "'.");
    }

    private static string Describe(char ch) =>
        ch < 0x20 || ch == 0x7F || ch is '￾' or '￿' or '﻿' ? "\\u" + ((int)ch).ToString("X4", CultureInfo.InvariantCulture) : ch.ToString();

    private static bool CanStartPlain(char ch, char next, bool flow) {
        if (YamlChars.IsAlphanumeric(ch)) return true;
        if (YamlChars.IsBlankOrBreakOrNul(ch)) return false;
        if (ch == '-' || ch == '?' || ch == ':') {
            return !YamlChars.IsBlankOrBreakOrNul(next) && !(flow && YamlChars.IsFlowIndicator(next));
        }
        if (YamlChars.IsIndicator(ch)) return false;
        return !YamlChars.IsNonPrintable(ch) && ch != '﻿';
    }

    // ---------------------------------------------------------------- block mapping entries without the queue

    /// <summary>
    /// Fetches the next key of the open block mapping for a parser expecting one, with the token queue empty. When the
    /// key is a one-line plain scalar at the mapping's indentation followed by ':' on its line, the case that dominates
    /// block files, the key and scalar tokens are taken as consumed and returned as the scalar, and the value token is
    /// queued: what fetching and consuming them through the queue would leave. Otherwise the token is queued as
    /// <see cref="FetchNextToken"/> queues it and the method returns false.
    /// </summary>
    public bool TryFetchBlockKey(out YamlToken scalar) {
        YamlScanContext c = _c;
        scalar = default;
        if (!StartToken()) return false;
        if (c.TokenCount != 0 || c.Column != c.Indent || !c.SimpleKeyAllowed || !StartsBlockPlain()) {
            DispatchToken();
            return false;
        }
        c.InDocument = true;
        SaveSimpleKey();
        c.SimpleKeyAllowed = false;
        c.AdjacentValue = false;
        YamlToken token = ScanPlainScalar();
        if (token.EndLine == token.StartLine) {
            ref YamlSimpleKey key = ref c.SimpleKeys[0];
            int p = c.Pos;
            while (YamlChars.IsBlank(At(p))) p++;
            if (At(p) == ':' && YamlChars.IsBlankOrBreakOrNul(At(p + 1)) && Absolute(p) - key.Offset <= MaxImplicitKeyLength) {
                // The mapping is open at this column, so no mapping start precedes the key token.
                key.Possible = false;
                c.TokensParsed += 2;
                Advance(p - c.Pos);
                int start = c.Pos, line = c.Line, column = c.Column;
                Advance(1);
                YamlToken value = NewToken(YamlTokenKind.Value, start, line, column);
                Finish(ref value);
                c.StaleCheckedAt = Absolute(c.Pos);
                scalar = token;
                return true;
            }
        }
        // A required candidate that is no key stays queued for the general path and its error.
        Finish(ref token);
        return false;
    }

    /// <summary>
    /// Fetches the value of a mapping entry after its ':' for a parser expecting one, with the token queue empty.
    /// A plain or quoted scalar on the indicator's line is taken as consumed and returned, as fetching and consuming it through the
    /// queue would leave the scanner: no implicit key is possible after the indicator, so nothing waits on the next
    /// token. Otherwise the token is queued as <see cref="FetchNextToken"/> queues it and the method returns false.
    /// </summary>
    public bool TryFetchMappingValue(out YamlToken scalar) {
        YamlScanContext c = _c;
        scalar = default;
        if (!StartToken()) return false;
        if (c.TokenCount != 0 || c.SimpleKeyAllowed || c.LastLine != c.Line) {
            DispatchToken();
            return false;
        }
        char ch = At(c.Pos);
        if (ch is '\'' or '"') {
            c.InDocument = true;
            scalar = ScanFlowScalar(single: ch == '\'');
            c.AdjacentValue = true;
        } else if (ch == '*') {
            c.InDocument = true;
            c.AdjacentValue = false;
            scalar = ScanAnchor(YamlTokenKind.Alias);
        } else if (c.FlowLevel == 0 ? StartsBlockPlain() : YamlChars.IsAlphanumeric(ch)) {
            c.InDocument = true;
            c.AdjacentValue = false;
            scalar = ScanPlainScalar();
        } else {
            DispatchToken();
            return false;
        }
        Track(in scalar);
        c.TokensParsed++;
        return true;
    }

    /// <summary>
    /// Fetches the item of a block sequence entry after its '-' for a parser expecting one, with the token queue empty.
    /// A one-line plain or quoted scalar on the indicator's line that is not a key is taken as consumed and returned: the rest of
    /// its line settles its implicit-key candidate. Otherwise the tokens are queued as <see cref="FetchNextToken"/>
    /// queues them and the method returns false.
    /// </summary>
    public bool TryFetchBlockItem(out YamlToken scalar) {
        YamlScanContext c = _c;
        scalar = default;
        if (!StartToken()) return false;
        if (c.TokenCount != 0 || c.FlowLevel != 0 || !c.SimpleKeyAllowed || c.LastLine != c.Line) {
            DispatchToken();
            return false;
        }
        char first = At(c.Pos);
        bool quoted = first is '\'' or '"';
        bool alias = first == '*';
        if (!quoted && !alias && !StartsBlockPlain()) {
            DispatchToken();
            return false;
        }
        c.InDocument = true;
        SaveSimpleKey();
        c.SimpleKeyAllowed = false;
        YamlToken token;
        if (quoted) {
            token = ScanFlowScalar(single: first == '\'');
            c.AdjacentValue = true;
        } else if (alias) {
            c.AdjacentValue = false;
            token = ScanAnchor(YamlTokenKind.Alias);
        } else {
            c.AdjacentValue = false;
            token = ScanPlainScalar();
        }
        if (token.EndLine == token.StartLine) {
            ref YamlSimpleKey key = ref c.SimpleKeys[0];
            int p = c.Pos;
            while (YamlChars.IsBlank(At(p))) p++;
            char ch = At(p);
            if (!key.Required && (ch == '#' || YamlChars.IsBreak(ch) || (ch == '\0' && !HasChar(p)))) {
                key.Possible = false;
                Track(in token);
                c.TokensParsed++;
                scalar = token;
                return true;
            }
            // A quoted or alias candidate waits for its ':' through the queue, as fetching it there does.
            if (!quoted && !alias && SettleBlockKey(ref token)) return false;
        }
        Finish(ref token);
        return false;
    }

    /// <summary>
    /// Whether a plain scalar starts at the current position in block context: <see cref="DispatchToken"/> would fetch
    /// one. A '-' or '.' at the start of a line may be a document marker and is left to it.
    /// </summary>
    private bool StartsBlockPlain() {
        char ch = At(_c.Pos);
        if (YamlChars.IsAlphanumeric(ch)) return true;
        if (_c.Column == 0 && ch is '-' or '.') return false;
        return CanStartPlain(ch, At(_c.Pos + 1), flow: false);
    }

    // ---------------------------------------------------------------- whitespace, comments, line breaks

    /// <summary>
    /// Skips whitespace, comments and line breaks before the next token and applies the tab rules: a tab may not
    /// stand in for indentation the enclosing block structure requires, and a tab before a block indicator or an
    /// implicit key that opens a block collection is rejected later through <see cref="YamlScanContext.TabBefore"/>.
    /// </summary>
    private void ScanToNextToken() {
        YamlScanContext c = _c;
        int lines = 0;
        // The position and column stay in locals while blanks and line breaks are skipped; the context is updated
        // before anything that reads it (comments, compaction, errors) and at the end.
        int pos = c.Pos, column = c.Column;
        while (true) {
            if (column == 0 && !c.InDocument && At(pos) == '﻿') {
                pos++;
            }

            int firstTabColumn = -1;
            int runStart = pos;
            char current;
            while (true) {
                current = At(pos);
                if (current == ' ') {
                    pos++;
                    column++;
                    continue;
                }
                if (current == '\t') {
                    if (firstTabColumn < 0) firstTabColumn = column;
                    pos++;
                    column++;
                    continue;
                }
                break;
            }

            // A line start separates a comment like whitespace does; only a block scalar ends exactly there.
            if (current == '#' && (pos > runStart || Absolute(pos) != c.LastEnd || column == 0)) {
                c.Pos = pos;
                c.Column = column;
                SkipComment();
                pos = c.Pos;
                column = c.Column;
                current = At(pos);
            }

            if (current == '\n' || current == '\r') {
                pos += current == '\r' && At(pos + 1) == '\n' ? 2 : 1;
                c.Line++;
                column = 0;
                if (c.FlowLevel == 0) c.SimpleKeyAllowed = true;
                if (++lines >= 64) {
                    lines = 0;
                    if (--c.CancelCountdown <= 0) {
                        c.CancelCountdown = YamlScanContext.CancelInterval;
                        c.Cancellation.ThrowIfCancellationRequested();
                    }
                    c.Pos = pos;
                    c.Column = 0;
                    CompactAtSafePoint();
                    pos = c.Pos;
                }
                continue;
            }

            c.Pos = pos;
            c.Column = column;
            c.TabBefore = false;
            if (firstTabColumn >= 0 && !(current == '\0' && !HasChar(c.Pos))) {
                bool firstOnLine = c.LastLine != c.Line;
                if (firstOnLine && firstTabColumn <= c.Indent) {
                    throw Error(YamlErrorCodes.InvalidIndentation, "A tab character cannot be used for indentation.", Absolute(c.Pos - (c.Column - firstTabColumn)), c.Line, firstTabColumn);
                }
                c.TabBefore = true;
            }
            return;
        }
    }

    /// <summary>Skips a comment that starts at the current '#', recording it when comment events are requested.</summary>
    private void SkipComment() {
        YamlScanContext c = _c;
        int start = c.Pos;
        int startColumn = c.Column;
        while (true) {
            int index = YamlChars.IndexOfLineEnd(_text.Slice(c.Pos));
            if (index < 0) {
                Advance(_text.Length - c.Pos);
                if (Fill()) continue;
                break;
            }
            Advance(index);
            char ch = _text[c.Pos];
            if (YamlChars.IsBreak(ch)) break;
            throw Error(YamlErrorCodes.InvalidCharacter, "Comments cannot contain control characters.");
        }
        if (c.IncludeComments) {
            if (c.CommentHead + c.CommentCount >= c.Comments.Length) {
                if (c.CommentHead > 0) {
                    Array.Copy(c.Comments, c.CommentHead, c.Comments, 0, c.CommentCount);
                    c.CommentHead = 0;
                }
                if (c.CommentCount >= c.Comments.Length) c.Comments = YamlScanContext.Grow(c.Comments, c.CommentCount);
            }
            c.Comments[c.CommentHead + c.CommentCount] = new YamlComment {
                Start = Absolute(start),
                End = Absolute(c.Pos),
                Line = c.Line,
                Column = startColumn
            };
            c.CommentCount++;
        }
    }

    /// <summary>Skips blanks and an optional comment to the end of the line; anything else is an error.</summary>
    private void SkipToLineEnd(string context, string code) {
        YamlScanContext c = _c;
        int before = c.Pos;
        while (YamlChars.IsBlank(At(c.Pos))) Advance(1);
        char ch = At(c.Pos);
        if (ch == '#') {
            if (c.Pos == before) throw Error(YamlErrorCodes.InvalidCharacter, "A comment must be separated from " + context + " by whitespace.");
            SkipComment();
            ch = At(c.Pos);
        }
        if (YamlChars.IsBreak(ch) || (ch == '\0' && !HasChar(c.Pos))) return;
        throw Error(code, "Unexpected content after " + context + ".");
    }

    // ---------------------------------------------------------------- implicit keys and indentation

    private void StaleSimpleKeys() {
        YamlScanContext c = _c;
        YamlSimpleKey[] keys = c.SimpleKeys;
        int absolute = Absolute(c.Pos);
        c.StaleCheckedAt = absolute;
        int line = c.Line;
        // Deep flow collections hold a candidate per level; without this the check would cost the depth on every token.
        if (line == c.StaleLine && absolute - c.StaleOldest <= MaxImplicitKeyLength) return;
        int oldest = int.MaxValue;
        for (int i = 0; i <= c.FlowLevel; i++) {
            ref YamlSimpleKey key = ref keys[i];
            if (key.Possible && (key.Line < line || absolute - key.Offset > MaxImplicitKeyLength)) {
                if (key.Required) ThrowStaleKey(in key);
                key.Possible = false;
            }
            if (key.Possible && key.Offset < oldest) oldest = key.Offset;
        }
        c.StaleLine = line;
        c.StaleOldest = oldest;
    }

    private static void ThrowStaleKey(in YamlSimpleKey key) =>
        throw Error(YamlErrorCodes.InvalidKey, "Could not find the ':' that completes this implicit key.", key.Offset, key.Line, key.Column);

    private void SaveSimpleKey() {
        YamlScanContext c = _c;
        if (!c.SimpleKeyAllowed) return;
        RemoveSimpleKey();
        ref YamlSimpleKey key = ref c.SimpleKeys[c.FlowLevel];
        key.Possible = true;
        key.Required = c.FlowLevel == 0 && c.Indent == c.Column;
        key.TabBefore = c.TabBefore;
        key.TokenNumber = c.TokensParsed + c.TokenCount;
        key.Offset = Absolute(c.Pos);
        key.Line = c.Line;
        key.Column = c.Column;
        if (key.Offset < c.StaleOldest) c.StaleOldest = key.Offset;
    }

    private void RemoveSimpleKey() {
        YamlScanContext c = _c;
        ref YamlSimpleKey key = ref c.SimpleKeys[c.FlowLevel];
        if (key.Possible && key.Required) {
            throw Error(YamlErrorCodes.InvalidKey, "Could not find the ':' that completes this implicit key.", key.Offset, key.Line, key.Column);
        }
        key.Possible = false;
    }

    private void IncreaseFlowLevel() {
        YamlScanContext c = _c;
        if (c.FlowLevel + c.IndentCount >= c.MaxDepth) ThrowDepth();
        c.FlowLevel++;
        if (c.FlowLevel >= c.SimpleKeys.Length) c.SimpleKeys = YamlScanContext.Grow(c.SimpleKeys, c.FlowLevel);
        c.SimpleKeys[c.FlowLevel] = default;
    }

    private void DecreaseFlowLevel() {
        YamlScanContext c = _c;
        if (c.FlowLevel > 0) c.FlowLevel--;
        if (c.FlowLevel == 0) c.FlowLenientReported = false;
    }

    /// <summary>Records the first under-indented line of the outermost flow collection; later lines of it are not repeated.</summary>
    private void ReportFlowLine(int offset, int line, int column) {
        YamlScanContext c = _c;
        if (c.FlowLenientReported) return;
        c.FlowLenientReported = true;
        c.AddFinding(YamlLenientKind.FlowLine, offset, line, column);
    }

    private readonly void ThrowDepth() {
        YamlScanContext c = _c;
        throw new YamlLimitExceededException(nameof(YamlReaderOptions.MaxDepth), c.MaxDepth, new OfficeTextPosition((long)c.Base + c.Pos, c.Line + 1, c.Column + 1));
    }

    /// <summary>Opens a block collection when the column is deeper than the current indentation.</summary>
    private bool RollIndent(int column, int tokenNumber, YamlTokenKind kind, int offset, int line) {
        YamlScanContext c = _c;
        if (c.FlowLevel > 0 || c.Indent >= column) return false;
        if (c.FlowLevel + c.IndentCount >= c.MaxDepth) ThrowDepth();
        if (c.IndentCount >= c.Indents.Length) c.Indents = YamlScanContext.Grow(c.Indents, c.IndentCount);
        c.Indents[c.IndentCount++] = c.Indent;
        c.Indent = column;
        YamlToken token = ZeroWidth(kind, offset, line, column);
        if (tokenNumber < 0) Enqueue(token);
        else Insert(tokenNumber, token);
        return true;
    }

    /// <summary>Closes block collections deeper than the column. Block ends sit at the end of the last content.</summary>
    private void UnrollIndent(int column) {
        YamlScanContext c = _c;
        if (c.FlowLevel > 0) return;
        while (c.Indent > column) {
            Enqueue(ZeroWidth(YamlTokenKind.BlockEnd, c.LastEnd, c.LastEndLine, c.LastEndColumn));
            c.Indent = c.Indents[--c.IndentCount];
        }
    }

    // ---------------------------------------------------------------- simple tokens

    private void FetchStreamStart() {
        YamlScanContext c = _c;
        c.Indent = -1;
        c.SimpleKeyAllowed = true;
        c.SimpleKeys[0] = default;
        c.StreamStartProduced = true;
        Enqueue(ZeroWidth(YamlTokenKind.StreamStart, Absolute(c.Pos), 0, 0));
    }

    private void FetchStreamEnd() {
        YamlScanContext c = _c;
        UnrollIndent(-1);
        RemoveSimpleKey();
        c.SimpleKeyAllowed = false;
        c.StreamEndProduced = true;
        Enqueue(ZeroWidth(YamlTokenKind.StreamEnd, Absolute(c.Pos), c.Line, c.Column));
    }

    private void FetchDocumentIndicator(YamlTokenKind kind) {
        YamlScanContext c = _c;
        UnrollIndent(-1);
        RemoveSimpleKey();
        c.SimpleKeyAllowed = false;
        c.AdjacentValue = false;
        int start = c.Pos;
        int line = c.Line;
        Advance(3);
        YamlToken token = NewToken(kind, start, line, 0);
        if (kind == YamlTokenKind.DocumentEnd) {
            c.InDocument = false;
            Finish(ref token);
            SkipToLineEnd("a document end marker", YamlErrorCodes.InvalidDocument);
        } else {
            c.InDocument = true;
            c.DocumentStartLine = line;
            Finish(ref token);
        }
    }

    private void FetchFlowCollectionStart(YamlTokenKind kind) {
        YamlScanContext c = _c;
        SaveSimpleKey();
        IncreaseFlowLevel();
        c.SimpleKeyAllowed = true;
        c.AdjacentValue = false;
        int start = c.Pos, line = c.Line, column = c.Column;
        Advance(1);
        YamlToken token = NewToken(kind, start, line, column);
        Finish(ref token);
    }

    private void FetchFlowCollectionEnd(YamlTokenKind kind) {
        YamlScanContext c = _c;
        RemoveSimpleKey();
        DecreaseFlowLevel();
        c.SimpleKeyAllowed = false;
        c.AdjacentValue = true;
        int start = c.Pos, line = c.Line, column = c.Column;
        Advance(1);
        YamlToken token = NewToken(kind, start, line, column);
        Finish(ref token);
    }

    private void FetchFlowEntry() {
        YamlScanContext c = _c;
        RemoveSimpleKey();
        c.SimpleKeyAllowed = true;
        c.AdjacentValue = false;
        int start = c.Pos, line = c.Line, column = c.Column;
        Advance(1);
        YamlToken token = NewToken(YamlTokenKind.FlowEntry, start, line, column);
        Finish(ref token);
    }

    private void FetchBlockEntry() {
        YamlScanContext c = _c;
        if (c.FlowLevel > 0) throw Error(YamlErrorCodes.UnexpectedToken, "A block sequence entry ('- ') cannot appear inside a flow collection.");
        if (!c.SimpleKeyAllowed) throw Error(YamlErrorCodes.UnexpectedToken, "A block sequence entry is not allowed here; block collections start on a new line.");
        if (c.TabBefore) throw Error(YamlErrorCodes.InvalidIndentation, "A tab character cannot separate block collection indicators.");
        RollIndent(c.Column, -1, YamlTokenKind.BlockSequenceStart, Absolute(c.Pos), c.Line);
        RemoveSimpleKey();
        c.SimpleKeyAllowed = true;
        c.AdjacentValue = false;
        int start = c.Pos, line = c.Line, column = c.Column;
        Advance(1);
        YamlToken token = NewToken(YamlTokenKind.BlockEntry, start, line, column);
        Finish(ref token);
    }

    private void FetchKey() {
        YamlScanContext c = _c;
        if (c.FlowLevel == 0) {
            if (!c.SimpleKeyAllowed) throw Error(YamlErrorCodes.UnexpectedToken, "An explicit key ('? ') is not allowed here; block collections start on a new line.");
            if (c.TabBefore) throw Error(YamlErrorCodes.InvalidIndentation, "A tab character cannot separate block collection indicators.");
            RollIndent(c.Column, -1, YamlTokenKind.BlockMappingStart, Absolute(c.Pos), c.Line);
        }
        RemoveSimpleKey();
        c.SimpleKeyAllowed = c.FlowLevel == 0;
        c.AdjacentValue = false;
        int start = c.Pos, line = c.Line, column = c.Column;
        Advance(1);
        YamlToken token = NewToken(YamlTokenKind.Key, start, line, column);
        Finish(ref token);
    }

    private void FetchValue() {
        YamlScanContext c = _c;
        ref YamlSimpleKey key = ref c.SimpleKeys[c.FlowLevel];
        if (key.Possible) {
            Insert(key.TokenNumber, ZeroWidth(YamlTokenKind.Key, key.Offset, key.Line, key.Column));
            bool opened = RollIndent(key.Column, key.TokenNumber, YamlTokenKind.BlockMappingStart, key.Offset, key.Line);
            if (opened && key.TabBefore) {
                throw Error(YamlErrorCodes.InvalidIndentation, "A tab character cannot indent a block mapping.", key.Offset, key.Line, key.Column);
            }
            key.Possible = false;
            c.SimpleKeyAllowed = false;
        } else {
            if (c.FlowLevel == 0) {
                if (!c.SimpleKeyAllowed) throw Error(YamlErrorCodes.InvalidValue, "A mapping value is not allowed here.");
                RollIndent(c.Column, -1, YamlTokenKind.BlockMappingStart, Absolute(c.Pos), c.Line);
            }
            c.SimpleKeyAllowed = c.FlowLevel == 0;
        }
        c.AdjacentValue = false;
        int start = c.Pos, line = c.Line, column = c.Column;
        Advance(1);
        YamlToken token = NewToken(YamlTokenKind.Value, start, line, column);
        Finish(ref token);
    }

    private void FetchAnchor(YamlTokenKind kind) {
        YamlScanContext c = _c;
        SaveSimpleKey();
        c.SimpleKeyAllowed = false;
        c.AdjacentValue = false;
        YamlToken token = ScanAnchor(kind);
        if (kind == YamlTokenKind.Anchor && c.Unity && c.FlowLevel == 0 && token.StartLine == c.DocumentStartLine && SkipUnityStripped()) {
            token.Flags |= YamlTokenFlags.Stripped;
            token.End = Absolute(c.Pos);
            token.EndLine = c.Line;
            token.EndColumn = c.Column;
        }
        Finish(ref token);
    }

    /// <summary>
    /// Unity dialect: consumes <c> stripped</c> when it ends the <c>---</c> line after a document's anchor, as Unity
    /// writes for prefab placeholders. Returns <see langword="false"/> and consumes nothing otherwise.
    /// </summary>
    private bool SkipUnityStripped() {
        YamlScanContext c = _c;
        const string word = "stripped";
        int p = c.Pos;
        int blanks = 0;
        while (At(p + blanks) is ' ' or '\t') blanks++;
        if (blanks == 0) return false;
        for (int i = 0; i < word.Length; i++) {
            if (At(p + blanks + i) != word[i]) return false;
        }
        int after = p + blanks + word.Length;
        char next = At(after);
        int tail = after;
        while (At(tail) is ' ' or '\t') tail++;
        if (!(At(tail) is '\n' or '\r' or '\0' || (At(tail) == '#' && tail > after))) return false;
        if (!YamlChars.IsBlankOrBreakOrNul(next)) return false;
        Advance(blanks + word.Length);
        return true;
    }

    /// <summary>Scans an anchor or alias at the current '&amp;' or '*' into a token with its name as the value.</summary>
    private YamlToken ScanAnchor(YamlTokenKind kind) {
        YamlScanContext c = _c;
        int start = c.Pos, line = c.Line, column = c.Column;
        Advance(1);
        int nameStart = c.Pos;
        while (true) {
            char ch = At(c.Pos);
            if (YamlChars.IsBlankOrBreakOrNul(ch) || YamlChars.IsFlowIndicator(ch) || YamlChars.IsNonPrintable(ch) || ch == '﻿') break;
            Advance(1);
        }
        if (c.Pos == nameStart) {
            throw Error(YamlErrorCodes.InvalidAnchor, kind == YamlTokenKind.Alias ? "An alias needs an anchor name after '*'." : "An anchor needs a name after '&'.");
        }
        YamlToken token = NewToken(kind, start, line, column);
        token.ValueStart = Absolute(nameStart);
        token.ValueEnd = Absolute(c.Pos);
        return token;
    }

    private void FetchTag() {
        YamlScanContext c = _c;
        SaveSimpleKey();
        c.SimpleKeyAllowed = false;
        c.AdjacentValue = false;
        int start = c.Pos, line = c.Line, column = c.Column;
        YamlTokenFlags flags = YamlTokenFlags.None;
        int suffixStart;
        int suffixEnd;
        int handleEnd;
        if (At(start + 1) == '<') {
            Advance(2);
            suffixStart = c.Pos;
            while (true) {
                char ch = At(c.Pos);
                if (ch == '%') { ScanPercentEscape(); flags |= YamlTokenFlags.PercentEscapes; continue; }
                if (!YamlChars.IsUri(ch)) break;
                Advance(1);
            }
            suffixEnd = c.Pos;
            if (At(c.Pos) != '>' || suffixEnd == suffixStart) throw Error(YamlErrorCodes.InvalidTag, "A verbatim tag must be a non-empty URI closed by '>'.");
            Advance(1);
            flags |= YamlTokenFlags.Verbatim;
            handleEnd = start;
        } else {
            int p = start + 1;
            while (YamlChars.IsWord(At(p))) p++;
            if (At(p) == '!') {
                handleEnd = p + 1;
            } else {
                handleEnd = start + 1;
            }
            Advance(handleEnd - start);
            suffixStart = c.Pos;
            while (true) {
                char ch = At(c.Pos);
                if (ch == '%') { ScanPercentEscape(); flags |= YamlTokenFlags.PercentEscapes; continue; }
                if (!YamlChars.IsTagChar(ch)) break;
                Advance(1);
            }
            suffixEnd = c.Pos;
            if (suffixEnd == suffixStart && handleEnd - start > 1) {
                throw Error(YamlErrorCodes.InvalidTag, "A tag with a named or secondary handle needs a suffix.");
            }
        }
        char after = At(c.Pos);
        if (!YamlChars.IsBlankOrBreakOrNul(after) && !(c.FlowLevel > 0 && YamlChars.IsFlowIndicator(after))) {
            throw Error(YamlErrorCodes.InvalidTag, "A tag must be followed by whitespace.");
        }
        YamlToken token = NewToken(YamlTokenKind.Tag, start, line, column);
        token.Flags = flags;
        token.ValueStart = Absolute(suffixStart);
        token.ValueEnd = Absolute(suffixEnd);
        token.Extra = Absolute(handleEnd);
        Finish(ref token);
    }

    private void ScanPercentEscape() {
        if (YamlChars.HexValue(At(_c.Pos + 1)) < 0 || YamlChars.HexValue(At(_c.Pos + 2)) < 0) {
            throw Error(YamlErrorCodes.InvalidTag, "A '%' in a tag must be followed by two hexadecimal digits.");
        }
        Advance(3);
    }

    private void FetchPlainScalar() {
        YamlScanContext c = _c;
        // A block implicit-key candidate saved at this scalar is settled by the rest of its line.
        bool blockCandidate = c.FlowLevel == 0 && c.SimpleKeyAllowed;
        SaveSimpleKey();
        c.SimpleKeyAllowed = false;
        c.AdjacentValue = false;
        YamlToken token = ScanPlainScalar();
        if (blockCandidate && token.EndLine == token.StartLine && SettleBlockKey(ref token)) return;
        Finish(ref token);
    }

    /// <summary>
    /// Settles the block implicit-key candidate of a one-line plain scalar from the rest of its line, which in block
    /// context holds only blanks before a ':' indicator, a comment or the line end. A key is queued with its mapping
    /// start, key, scalar and value tokens in order, as fetching the ':' would insert them; a scalar that is no key
    /// drops its candidate, so the parser does not scan the next line before returning it. A required candidate that is
    /// no key, a key past the length limit and anything unexpected keep the general path and its errors.
    /// </summary>
    private bool SettleBlockKey(ref YamlToken token) {
        YamlScanContext c = _c;
        ref YamlSimpleKey key = ref c.SimpleKeys[0];
        int p = c.Pos;
        while (YamlChars.IsBlank(At(p))) p++;
        char ch = At(p);
        if (ch == ':') {
            if (!YamlChars.IsBlankOrBreakOrNul(At(p + 1)) || Absolute(p) - key.Offset > MaxImplicitKeyLength) return false;
            bool opened = RollIndent(key.Column, -1, YamlTokenKind.BlockMappingStart, key.Offset, key.Line);
            if (opened && key.TabBefore) {
                throw Error(YamlErrorCodes.InvalidIndentation, "A tab character cannot indent a block mapping.", key.Offset, key.Line, key.Column);
            }
            Enqueue(ZeroWidth(YamlTokenKind.Key, key.Offset, key.Line, key.Column));
            key.Possible = false;
            Finish(ref token);
            Advance(p - c.Pos);
            int start = c.Pos, line = c.Line, column = c.Column;
            Advance(1);
            YamlToken value = NewToken(YamlTokenKind.Value, start, line, column);
            Finish(ref value);
            c.StaleCheckedAt = Absolute(c.Pos);
            return true;
        }
        if (key.Required || !(ch == '#' || YamlChars.IsBreak(ch) || (ch == '\0' && !HasChar(p)))) return false;
        key.Possible = false;
        Finish(ref token);
        return true;
    }

    private void FetchFlowScalar(bool single) {
        YamlScanContext c = _c;
        SaveSimpleKey();
        c.SimpleKeyAllowed = false;
        YamlToken token = ScanFlowScalar(single);
        // In flow style a colon immediately after a quoted key is always an
        // indicator. Emit the pair in order rather than shifting a queued scalar.
        if (c.FlowLevel > 0 && c.Pos < _text.Length && _text[c.Pos] == ':' &&
            token.StartLine == token.EndLine && token.End - token.Start <= MaxImplicitKeyLength &&
            c.CancelCountdown > 1) {
            ref YamlSimpleKey key = ref c.SimpleKeys[c.FlowLevel];
            if (key.Possible && key.Offset == token.Start) {
                key.Possible = false;
                c.CancelCountdown--;
                c.AdjacentValue = false;
                int start = c.Pos, line = c.Line, column = c.Column;
                Advance(1);
                YamlToken value = NewToken(YamlTokenKind.Value, start, line, column);
                // Only the colon determines where the following token starts.
                Track(in value);
                EnsureTokenCapacity(3);
                int tail = c.TokenHead + c.TokenCount;
                YamlToken[] tokens = c.Tokens;
                tokens[tail] = ZeroWidth(YamlTokenKind.Key, key.Offset, key.Line, key.Column);
                tokens[tail + 1] = token;
                tokens[tail + 2] = value;
                c.TokenCount += 3;
                return;
            }
        }
        c.AdjacentValue = true;
        Finish(ref token);
    }

    private void FetchBlockScalar(YamlStyle style) {
        YamlScanContext c = _c;
        RemoveSimpleKey();
        c.SimpleKeyAllowed = true;
        c.AdjacentValue = false;
        YamlToken token = ScanBlockScalar(style);
        Finish(ref token);
    }
}
