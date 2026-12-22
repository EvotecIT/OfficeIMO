namespace OfficeIMO.Yaml;

public sealed partial class YamlReader {
    /// <summary>Blank and comment lines skipped at once before the scanner, which checks for cancellation, takes over.</summary>
    private const int MaxSkippedLines = 64;

    /// <summary>The longest flow collection, in characters and nested levels, checked ahead where it could be an implicit key.</summary>
    private const int MaxFlowLookahead = YamlScanner.MaxImplicitKeyLength;
    private const int MaxFlowLookaheadDepth = 4;

    // The next token's position, found while looking past the end of a value, so the next event starts from it. It holds
    // while the scanner is still at _nextFrom. Offsets are absolute.
    private int _nextFrom = -1;
    private int _next;
    private int _nextLine;
    private int _nextColumn;

    // The ':' of the implicit block key that starts at _keyStart, found while closing or opening a collection before it.
    private int _keyStart = -1;
    private int _keyColon;

    /// <summary>
    /// Reads the next event straight from the text when it has the plain shape most of a file has: one-line plain or
    /// quoted keys, values and items, the starts and ends of the collections around them, and the <c>---</c> between
    /// documents. It leaves the scanner where fetching and consuming the same tokens through the queue would. Anything
    /// else, including everything that is an error, returns false with nothing changed, and the scanner reads the event.
    /// </summary>
    private bool TryReadDirect() {
        YamlScanContext c = _c;
        // Queued tokens and recorded comments belong to the scanner, and so does the periodic cancellation check.
        if (_state > YamlParserState.LastDirect || c.TokenCount != 0 || c.IncludeComments || c.CancelCountdown <= 1) return false;
        ReadOnlySpan<char> text = CurrentText;
        bool read;
        switch (_state) {
            case YamlParserState.BlockMappingKey:
                read = TryReadKey(c, text);
                break;
            case YamlParserState.BlockMappingValueContent:
                read = TryReadValue(c, text);
                break;
            case YamlParserState.BlockSequenceEntry:
            case YamlParserState.IndentlessSequenceEntry:
                read = TryReadItem(c, text);
                break;
            case YamlParserState.FlowMappingValueContent:
                read = TryReadFlowValue(c, text);
                break;
            case YamlParserState.DocumentEnd:
                read = TryEndDocument(c, text);
                break;
            case YamlParserState.DocumentStart:
                read = TryStartDocument(c, text);
                break;
            case YamlParserState.DocumentContent:
                read = TryOpenRoot(c, text);
                break;
            default:
                read = TryReadFlowEntry(c, text);
                break;
        }
        if (read) c.CancelCountdown--;
        return read;
    }

    // ---------------------------------------------------------------- documents

    /// <summary>Ends a document that has no <c>...</c> marker before the <c>---</c> of the next one.</summary>
    private bool TryEndDocument(YamlScanContext c, ReadOnlySpan<char> text) {
        if (!TryFindNext(c, text) || !IsDocumentStart(c, text)) return false;
        SetCollection(YamlTokenType.DocumentEnd, YamlStyle.None, _lastEnd, 0, _lastEndLine, _lastEndColumn);
        _event.Implicit = true;
        _implicitDocumentAllowed = false;
        _state = YamlParserState.DocumentStart;
        return true;
    }

    /// <summary>Takes the <c>---</c> of a document without directives. Unity documents keep earlier directives, which the parser tracks.</summary>
    private bool TryStartDocument(YamlScanContext c, ReadOnlySpan<char> text) {
        if (_options.Dialect == YamlDialect.Unity || !TryFindNext(c, text) || !IsDocumentStart(c, text)) return false;
        _tagDirectiveCount = 0;
        _versionMajor = _versionMinor = -1;
        _documentSchema = _options.Schema ?? YamlSchema.Core;
        int start = _next, line = _nextLine;
        SetCollection(YamlTokenType.DocumentStart, YamlStyle.None, start, 3, line, 0);
        MoveTo(c, start + 3, line, 3);
        c.SimpleKeys[0].Possible = false;
        c.SimpleKeyAllowed = c.AdjacentValue = false;
        c.InDocument = true;
        c.DocumentStartLine = line;
        Push(YamlParserState.DocumentEnd);
        _state = YamlParserState.DocumentContent;
        return true;
    }

    /// <summary>Opens a document's root mapping or sequence on a line below its <c>---</c>.</summary>
    private bool TryOpenRoot(YamlScanContext c, ReadOnlySpan<char> text) {
        if (!TryFindNext(c, text) || _nextLine == c.Line) return false;
        bool sequence = IsItem(text, _next - c.Base);
        if (!sequence && !TryFindKey(c, text)) return false;
        // The scanner reads into a flow collection in the first item before it reports the root, and may find an error there.
        if (sequence && FirstItemIsFlow(text, _next - c.Base)) return false;
        // Opening pushes the state after the root, which the document's start has pushed already.
        YamlParserState after = Pop();
        if (TryOpenBlock(c, sequence ? YamlTokenType.SequenceStart : YamlTokenType.MappingStart,
            sequence ? YamlParserState.BlockSequenceEntry : YamlParserState.BlockMappingKey, after, _next, _nextLine, _nextColumn)) return true;
        Push(after);
        return false;
    }

    /// <summary>Whether the item at a position, or the first item of the sequences it holds, is a flow collection.</summary>
    private static bool FirstItemIsFlow(ReadOnlySpan<char> text, int p) {
        while ((uint)p < (uint)text.Length && text[p] is '-' or ' ') p++;
        return (uint)p < (uint)text.Length && text[p] is '[' or '{';
    }

    // ---------------------------------------------------------------- block collections

    private bool TryReadKey(YamlScanContext c, ReadOnlySpan<char> text) {
        if (!TryFindNext(c, text)) return false;
        int column = _nextColumn, line = _nextLine;
        if (column != c.Indent) return column < c.Indent && TryEndBlock(c, text, YamlTokenType.MappingEnd);
        // Without a line break since the last token, only a position the scanner left at a line start can begin a key.
        if (line == c.Line && !c.SimpleKeyAllowed) return false;
        if (!TryFindKey(c, text)) return column == 0 && TryEndBlock(c, text, YamlTokenType.MappingEnd);
        TakeKey(c, text, _next, _keyColon, line, column);
        _state = YamlParserState.BlockMappingValueContent;
        return true;
    }

    private bool TryReadValue(YamlScanContext c, ReadOnlySpan<char> text) {
        // After the ':' of an explicit key ('? '), the value may itself be a key.
        if (c.SimpleKeyAllowed) return false;
        int p = c.Pos;
        while ((uint)p < (uint)text.Length && text[p] == ' ') p++;
        if ((uint)p >= (uint)text.Length) return false;
        char ch = text[p];
        int column = c.Column + (p - c.Pos);
        if (ch is '[' or '{') return TryOpenFlow(c, p, c.Line, column, YamlParserState.BlockMappingKey);
        if (!(YamlChars.IsBreak(ch) || (ch == '#' && p > c.Pos))) {
            if (!TryReadScalar(c, text, p, c.Line, column, flow: false)) return false;
            _state = YamlParserState.BlockMappingKey;
            return true;
        }

        if (!TryFindNext(c, text)) return false;
        int next = _next;
        column = _nextColumn;
        if (column < c.Indent) return false;
        if (IsItem(text, next - c.Base)) {
            if (column > c.Indent) return TryOpenBlock(c, YamlTokenType.SequenceStart, YamlParserState.BlockSequenceEntry, YamlParserState.BlockMappingKey, next, _nextLine, column);
            // A sequence may stand at its key's own indentation; it then ends at the next key instead of a shallower line.
            if (_depth >= _options.MaxDepth) return false;
            _depth++;
            Push(YamlParserState.BlockMappingKey);
            StartBlock(c, YamlTokenType.SequenceStart, YamlParserState.IndentlessSequenceEntry, next, _nextLine, column);
            return true;
        }
        if (!TryFindKey(c, text)) return false;
        if (column > c.Indent) return TryOpenBlock(c, YamlTokenType.MappingStart, YamlParserState.BlockMappingKey, YamlParserState.BlockMappingKey, next, _nextLine, column);
        // The next key follows directly, so the value is omitted.
        TakeEmpty();
        _state = YamlParserState.BlockMappingKey;
        return true;
    }

    private bool TryReadItem(YamlScanContext c, ReadOnlySpan<char> text) {
        if (!TryFindNext(c, text)) return false;
        int column = _nextColumn, line = _nextLine;
        int dash = _next - c.Base;
        if (column != c.Indent || !IsItem(text, dash)) {
            if (_state == YamlParserState.BlockSequenceEntry) return column <= c.Indent && TryEndBlock(c, text, YamlTokenType.SequenceEnd);
            if (column > c.Indent || !CanEndBlockBefore(c, text)) return false;
            // The mapping goes on, or a shallower collection does: only the sequence at the key's indentation ends here.
            _state = Pop();
            _depth--;
            SetCollection(YamlTokenType.SequenceEnd, YamlStyle.Block, _lastEnd, 0, _lastEndLine, _lastEndColumn);
            return true;
        }
        if (line == c.Line && !c.SimpleKeyAllowed) return false;

        int p = dash + 1;
        while ((uint)p < (uint)text.Length && text[p] == ' ') p++;
        if ((uint)p >= (uint)text.Length) return false;
        int startColumn = column + (p - dash);
        int colon = FindKeyColon(c, text, p);
        if (colon < 0) {
            if (text[p] is '[' or '{') return CannotBeKey(c, text, p, line, startColumn) && TryOpenFlow(c, p, line, startColumn, _state);
            return TryReadScalar(c, text, p, line, startColumn, flow: false, mayBeKey: true);
        }

        // An item that is a mapping: '- name: value'.
        if (_depth >= _options.MaxDepth || c.IndentCount >= c.MaxDepth) return false;
        int start = p + c.Base;
        _keyStart = start;
        _keyColon = colon + c.Base;
        c.LastEnd = dash + 1 + c.Base;
        c.LastEndLine = c.LastLine = line;
        c.LastEndColumn = column + 1;
        return TryOpenBlock(c, YamlTokenType.MappingStart, YamlParserState.BlockMappingKey, _state, start, line, startColumn);
    }

    /// <summary>Opens a block collection deeper than the current one at a position that is left to be read again as its first key or item.</summary>
    private bool TryOpenBlock(YamlScanContext c, YamlTokenType type, YamlParserState state, YamlParserState after, int start, int line, int column) {
        if (_depth >= _options.MaxDepth || c.IndentCount >= c.MaxDepth) return false;
        _depth++;
        if (c.IndentCount >= c.Indents.Length) c.Indents = YamlScanContext.Grow(c.Indents, c.IndentCount);
        c.Indents[c.IndentCount++] = c.Indent;
        c.Indent = column;
        Push(after);
        StartBlock(c, type, state, start, line, column);
        return true;
    }

    private void StartBlock(YamlScanContext c, YamlTokenType type, YamlParserState state, int start, int line, int column) {
        SetCollection(type, YamlStyle.Block, start, 0, line, column);
        c.Pos = start - c.Base;
        c.Line = line;
        c.Column = column;
        c.SimpleKeyAllowed = true;
        _lastEnd = start;
        _lastEndLine = line;
        _lastEndColumn = column;
        _nextFrom = _next = start;
        _nextLine = line;
        _nextColumn = column;
        _state = state;
    }

    /// <summary>Closes the innermost block collection before a line that belongs to a shallower one or to the next document.</summary>
    private bool TryEndBlock(YamlScanContext c, ReadOnlySpan<char> text, YamlTokenType type) {
        if (_nextColumn == c.Indent ? !IsDocumentStart(c, text) : !CanEndBlockBefore(c, text)) return false;
        SetCollection(type, YamlStyle.Block, c.LastEnd, 0, c.LastEndLine, c.LastEndColumn);
        if (c.LastEnd >= _lastEnd) {
            _lastEnd = c.LastEnd;
            _lastEndLine = c.LastEndLine;
            _lastEndColumn = c.LastEndColumn;
        }
        c.Indent = c.Indents[--c.IndentCount];
        _state = Pop();
        _depth--;
        return true;
    }

    /// <summary>
    /// Whether the next token is an item, a key or a document start marker. The scanner reads that token before it
    /// reports the end of the collection, and these cannot fail to scan, so the end may be reported without reading it.
    /// </summary>
    private bool CanEndBlockBefore(YamlScanContext c, ReadOnlySpan<char> text) =>
        IsItem(text, _next - c.Base) || TryFindKey(c, text) || IsDocumentStart(c, text);

    private bool IsDocumentStart(YamlScanContext c, ReadOnlySpan<char> text) {
        int p = _next - c.Base;
        return _nextColumn == 0 && p + 3 < text.Length && text[p] == '-' && text[p + 1] == '-' && text[p + 2] == '-'
            && (text[p + 3] == ' ' || YamlChars.IsBreak(text[p + 3]));
    }

    // ---------------------------------------------------------------- flow collections

    private bool TryReadFlowEntry(YamlScanContext c, ReadOnlySpan<char> text) {
        if (!TryFindNext(c, text) || !IsFlowIndented(c)) return false;
        int next = _next - c.Base, line = _nextLine, column = _nextColumn;
        bool mapping = _state is YamlParserState.FlowMappingFirstKey or YamlParserState.FlowMappingKey;
        char close = mapping ? '}' : ']';
        char ch = text[next];
        if (_state is YamlParserState.FlowMappingKey or YamlParserState.FlowSequenceEntry && ch != close) {
            if (ch != ',' || !TryFindNextFrom(c, text, next + 1, line, column + 1, out _) || !IsFlowIndented(c)) return false;
            next = _next - c.Base;
            line = _nextLine;
            column = _nextColumn;
            ch = text[next];
        }
        if (ch == close) {
            _state = Pop();
            _depth--;
            if (--c.FlowLevel == 0) c.FlowLenientReported = false;
            SetCollection(mapping ? YamlTokenType.MappingEnd : YamlTokenType.SequenceEnd, YamlStyle.Flow, next + c.Base, 1, line, column);
            MoveTo(c, next + 1 + c.Base, line, column + 1);
            c.SimpleKeyAllowed = false;
            c.AdjacentValue = true;
            return true;
        }
        if (mapping) {
            int colon = FindFlowKeyColon(c, text, next);
            if (colon < 0) return false;
            TakeKey(c, text, next + c.Base, colon + c.Base, line, column);
            c.AdjacentValue = false;
            _state = YamlParserState.FlowMappingValueContent;
            return true;
        }
        if (ch is '[' or '{') return CannotBeKey(c, text, next, line, column) && TryOpenFlow(c, next, line, column, YamlParserState.FlowSequenceEntry);
        if (!TryReadScalar(c, text, next, line, column, flow: true, mayBeKey: true)) return false;
        _state = YamlParserState.FlowSequenceEntry;
        return true;
    }

    private bool TryReadFlowValue(YamlScanContext c, ReadOnlySpan<char> text) {
        if (!TryFindNext(c, text) || !IsFlowIndented(c)) return false;
        int next = _next - c.Base;
        char ch = text[next];
        if (ch is '[' or '{') return TryOpenFlow(c, next, _nextLine, _nextColumn, YamlParserState.FlowMappingKey);
        if (ch is ',' or '}') TakeEmpty();
        else if (!TryReadScalar(c, text, next, _nextLine, _nextColumn, flow: true)) return false;
        _state = YamlParserState.FlowMappingKey;
        return true;
    }

    private bool TryOpenFlow(YamlScanContext c, int p, int line, int column, YamlParserState after) {
        if (_depth >= _options.MaxDepth || c.FlowLevel + c.IndentCount >= c.MaxDepth) return false;
        bool mapping = CurrentText[p] == '{';
        _depth++;
        c.FlowLevel++;
        if (c.FlowLevel >= c.SimpleKeys.Length) c.SimpleKeys = YamlScanContext.Grow(c.SimpleKeys, c.FlowLevel);
        c.SimpleKeys[c.FlowLevel] = default;
        Push(after);
        _state = mapping ? YamlParserState.FlowMappingFirstKey : YamlParserState.FlowSequenceFirstEntry;
        SetCollection(mapping ? YamlTokenType.MappingStart : YamlTokenType.SequenceStart, YamlStyle.Flow, p + c.Base, 1, line, column);
        MoveTo(c, p + 1 + c.Base, line, column + 1);
        c.SimpleKeyAllowed = true;
        c.AdjacentValue = false;
        return true;
    }

    /// <summary>
    /// Whether the next token is on the last token's line or indented as flow content must be. The scanner reports or
    /// rejects others, and looks for document markers at line starts.
    /// </summary>
    private bool IsFlowIndented(YamlScanContext c) => _nextLine == c.LastLine || (_nextColumn > c.Indent && _nextColumn > 0);

    /// <summary>
    /// Whether a flow collection in a place where an implicit key may stand is certainly none, because it closes on its
    /// line and no ':' follows. The scanner reads such a collection whole before it reports its start, so a collection
    /// with text the scanner might reject, or one that is long, deep or followed by anything unusual, returns false too:
    /// reading it entry by entry could report another error first.
    /// </summary>
    private bool CannotBeKey(YamlScanContext c, ReadOnlySpan<char> text, int start, int line, int column) {
        if (c.MaxScalarLength < MaxFlowLookahead || c.FlowLevel + c.IndentCount + MaxFlowLookaheadDepth >= c.MaxDepth) return false;
        int depth = 0;
        int limit = Math.Min(text.Length, start + MaxFlowLookahead);
        int p = start;
        while (true) {
            if ((uint)p >= (uint)limit) return false;
            char ch = text[p];
            if (ch is '[' or '{') {
                if (++depth > MaxFlowLookaheadDepth) return false;
            } else if (ch is ']' or '}') {
                if (--depth == 0) break;
            } else if (ch is '"' or '\'') {
                p = FindQuoteEnd(text, p);
                if (p < 0) return false;
                continue;
            } else if (!(YamlChars.IsWord(ch) || ch is ' ' or ',' or ':' or '.' or '_' or '/' or '=' or '+')
                || (ch == '-' && ((uint)(p + 1) >= (uint)limit || YamlChars.IsBlankOrBreakOrNul(text[p + 1])))) {
                return false;
            }
            p++;
        }
        p++;
        int after = p;
        while ((uint)p < (uint)text.Length && text[p] == ' ') p++;
        if ((uint)p >= (uint)text.Length) return false;
        if (c.FlowLevel > 0) return text[p] is ',' or ']' or '}';
        return TryFindNextFrom(c, text, after, line, column + (after - start), out _) && _nextLine != line && CanEndBlockBefore(c, text);
    }

    // ---------------------------------------------------------------- scalars

    /// <summary>
    /// Reads a one-line scalar at a position. With <paramref name="mayBeKey"/> it is one only if the rest of its line
    /// shows that it is no implicit key.
    /// </summary>
    private bool TryReadScalar(YamlScanContext c, ReadOnlySpan<char> text, int p, int line, int column, bool flow, bool mayBeKey = false) {
        char ch = text[p];
        if (ch is '"' or '\'') {
            int close = FindQuoteEnd(text, p);
            if (close < 0 || close - p > c.MaxScalarLength || (mayBeKey && !EndsEntry(c, text, close, line, column + (close - p), flow))) return false;
            SetScalar(ch == '"' ? YamlStyle.DoubleQuoted : YamlStyle.SingleQuoted, isKey: false, p + c.Base, close + c.Base, 1, line, column);
            MoveTo(c, close + c.Base, line, column + (close - p));
            c.AdjacentValue = true;
        } else {
            if (!StartsPlain(text, p, flow)) return false;
            int stop = FindPlainStop(text, p, flow);
            if (stop < 0) return false;
            int end = TrimEnd(text, stop);
            if (end - p > c.MaxScalarLength || !EndsPlain(c, text, stop, line, column + (stop - p), flow)) return false;
            SetScalar(YamlStyle.Plain, isKey: false, p + c.Base, end + c.Base, 0, line, column);
            MoveTo(c, end + c.Base, line, column + (end - p));
            // The next token was found from the stop on, and only blanks stand between the scalar and it.
            if (YamlChars.IsBreak(text[stop])) _nextFrom = end + c.Base;
            c.AdjacentValue = false;
        }
        c.SimpleKeyAllowed = false;
        return true;
    }

    /// <summary>Whether a plain scalar ends where its text stops rather than continuing on a later line or being a key.</summary>
    private bool EndsPlain(YamlScanContext c, ReadOnlySpan<char> text, int stop, int line, int column, bool flow) {
        char ch = text[stop];
        if (YamlChars.IsBreak(ch)) {
            if (!TryFindNextFrom(c, text, stop, line, column, out bool comment)) return false;
            if (!flow) return comment || _nextColumn <= c.Indent;
            // In flow context the lines of one collection need no indentation of their own, so only an indicator ends the text.
            return _nextColumn > c.Indent && YamlChars.IsFlowIndicator(text[_next - c.Base]);
        }
        return flow ? ch is ',' or ']' or '}' : ch == '#';
    }

    /// <summary>Whether only an entry's end follows a quoted scalar, so it is no implicit key.</summary>
    private bool EndsEntry(YamlScanContext c, ReadOnlySpan<char> text, int p, int line, int column, bool flow) {
        int start = p;
        while ((uint)p < (uint)text.Length && text[p] == ' ') p++;
        if ((uint)p >= (uint)text.Length) return false;
        char ch = text[p];
        if (!flow) return YamlChars.IsBreak(ch) || (ch == '#' && p > start);
        if (!YamlChars.IsBreak(ch)) return ch is ',' or ']';
        return TryFindNextFrom(c, text, p, line, column + (p - start), out _) && _nextColumn > c.Indent && text[_next - c.Base] is ',' or ']';
    }

    /// <summary>Takes a one-line implicit key and the ':' after it.</summary>
    private void TakeKey(YamlScanContext c, ReadOnlySpan<char> text, int start, int colon, int line, int column) {
        char ch = text[start - c.Base];
        YamlStyle style = ch == '"' ? YamlStyle.DoubleQuoted : ch == '\'' ? YamlStyle.SingleQuoted : YamlStyle.Plain;
        SetScalar(style, isKey: true, start, TrimEnd(text, colon - c.Base) + c.Base, style == YamlStyle.Plain ? 0 : 1, line, column);
        MoveTo(c, colon + 1, line, column + (colon - start) + 1);
        c.SimpleKeyAllowed = false;
    }

    /// <summary>Takes an omitted value, which stands at the end of the last token.</summary>
    private void TakeEmpty() => SetScalar(YamlStyle.Plain, isKey: false, _lastEnd, _lastEnd, 0, _lastEndLine, _lastEndColumn);

    // ---------------------------------------------------------------- searches

    /// <summary>Finds the next token after the scanner's position, past blanks, line breaks and comments.</summary>
    private bool TryFindNext(YamlScanContext c, ReadOnlySpan<char> text) {
        int from = c.Base + c.Pos;
        if (_nextFrom == from) return true;
        if (!TryFindNextFrom(c, text, c.Pos, c.Line, c.Column, out _)) return false;
        _nextFrom = from;
        return true;
    }

    /// <summary>
    /// Finds the next token from a position. Tabs, control characters in comments, long runs of empty lines and the end
    /// of the text at hand are left to the scanner.
    /// </summary>
    private bool TryFindNextFrom(YamlScanContext c, ReadOnlySpan<char> text, int p, int line, int column, out bool comment) {
        comment = false;
        _nextFrom = -1;
        int lines = 0;
        while ((uint)p < (uint)text.Length) {
            char ch = text[p];
            if (ch == ' ') {
                int blanks = CountSpaces(text, p);
                p += blanks;
                column += blanks;
                continue;
            }
            if (ch == '#') {
                // A comment needs a blank or line start before it.
                if (column != 0 && (p == 0 || text[p - 1] != ' ')) return false;
                int length = YamlChars.IndexOfLineEnd(text.Slice(p));
                if (length < 0) return false;
                comment = true;
                p += length;
                ch = text[p];
                if (!YamlChars.IsBreak(ch)) return false;
            }
            if (ch == '\n') {
                p++;
            } else if (ch == '\r') {
                if ((uint)(p + 1) >= (uint)text.Length) return false;
                p += text[p + 1] == '\n' ? 2 : 1;
            } else {
                if (ch < ' ') return false;
                _next = p + c.Base;
                _nextLine = line;
                _nextColumn = column;
                return true;
            }
            line++;
            column = 0;
            if (++lines > MaxSkippedLines) return false;
        }
        return false;
    }

    private static int CountSpaces(ReadOnlySpan<char> text, int p) {
        int start = p;
        int near = Math.Min(text.Length, p + 12);
        while (p < near && text[p] == ' ') p++;
        // Deeply nested lines start with long runs of spaces.
        while ((uint)(p + 3) < (uint)text.Length && text[p] == ' ' && text[p + 1] == ' ' && text[p + 2] == ' ' && text[p + 3] == ' ') p += 4;
        while ((uint)p < (uint)text.Length && text[p] == ' ') p++;
        return p - start;
    }

    /// <summary>Finds the ':' of a one-line implicit block key at the next token.</summary>
    private bool TryFindKey(YamlScanContext c, ReadOnlySpan<char> text) {
        if (_keyStart == _next) return true;
        int start = _next - c.Base;
        // At a line start '...' may be a document end marker.
        if (_nextColumn == 0 && text[start] == '.') return false;
        int colon = FindKeyColon(c, text, start);
        if (colon < 0) return false;
        _keyStart = _next;
        _keyColon = colon + c.Base;
        return true;
    }

    /// <summary>Returns the ':' after a one-line plain or quoted implicit key in block context, or -1 when the text is no such key.</summary>
    private static int FindKeyColon(YamlScanContext c, ReadOnlySpan<char> text, int start) {
        int colon;
        if (text[start] is '"' or '\'') {
            colon = FindQuoteEnd(text, start);
            if (colon < 0) return -1;
            while ((uint)colon < (uint)text.Length && text[colon] == ' ') colon++;
            if ((uint)(colon + 1) >= (uint)text.Length || text[colon] != ':' || !(text[colon + 1] == ' ' || YamlChars.IsBreak(text[colon + 1]))) return -1;
        } else {
            if (!StartsPlain(text, start, flow: false)) return -1;
            colon = FindPlainStop(text, start, flow: false);
            if (colon < 0 || text[colon] != ':') return -1;
        }
        return colon - start > YamlScanner.MaxImplicitKeyLength || colon - start > c.MaxScalarLength ? -1 : colon;
    }

    /// <summary>Returns the ':' after a one-line key of a flow mapping, or -1. After a quoted key the ':' needs no blank behind it.</summary>
    private static int FindFlowKeyColon(YamlScanContext c, ReadOnlySpan<char> text, int start) {
        int colon;
        if (text[start] is '"' or '\'') {
            colon = FindQuoteEnd(text, start);
            if (colon < 0) return -1;
            while ((uint)colon < (uint)text.Length && text[colon] == ' ') colon++;
            if ((uint)(colon + 1) >= (uint)text.Length) return -1;
        } else {
            if (!StartsPlain(text, start, flow: true)) return -1;
            colon = FindPlainStop(text, start, flow: true);
            if (colon < 0) return -1;
        }
        return text[colon] != ':' || colon - start > YamlScanner.MaxImplicitKeyLength || colon - start > c.MaxScalarLength ? -1 : colon;
    }

    /// <summary>Whether plain text starts at a position, apart from the few characters that need a closer look.</summary>
    private static bool StartsPlain(ReadOnlySpan<char> text, int p, bool flow) {
        char ch = text[p];
        if (YamlChars.StartsPlainText(ch)) return true;
        return ch == '-' && (uint)(p + 1) < (uint)text.Length && (flow ? YamlChars.IsAlphanumeric(text[p + 1]) : text[p + 1] > ' ' && text[p + 1] != '-');
    }

    /// <summary>
    /// Finds where a plain scalar's line stops: a ':' or '#' that is an indicator, a flow indicator in flow context, a
    /// line break or a control character. Returns -1 when the text at hand ends first.
    /// </summary>
    private static int FindPlainStop(ReadOnlySpan<char> text, int p, bool flow) {
        while (true) {
            int length = YamlChars.IndexOfPlainStop(text.Slice(p), flow);
            if (length < 0) return -1;
            p += length;
            char ch = text[p];
            if (ch == ':') {
                if ((uint)(p + 1) >= (uint)text.Length) return -1;
                char next = text[p + 1];
                if (next == '\0') return -1;
                if (YamlChars.IsBlankOrBreakOrNul(next) || (flow && YamlChars.IsFlowIndicator(next))) return p;
            } else if (ch != '#' || YamlChars.IsBlank(text[p - 1])) {
                return p;
            }
            p++;
        }
    }

    /// <summary>Returns the position after the closing quote of a one-line quoted scalar without escapes, or -1.</summary>
    private static int FindQuoteEnd(ReadOnlySpan<char> text, int p) {
        char quote = text[p];
        ReadOnlySpan<char> rest = text.Slice(p + 1);
        int length = quote == '"' ? YamlChars.IndexOfDoubleQuotedStop(rest) : YamlChars.IndexOfSingleQuotedStop(rest);
        if (length < 0 || rest[length] != quote) return -1;
        int after = p + length + 2;
        // '' is an escaped quote, and a buffered reader may not have its second character yet.
        return (uint)after >= (uint)text.Length || text[after] == quote ? -1 : after;
    }

    /// <summary>Returns whether a '-' at a position is a block sequence entry with something after it on its line.</summary>
    private static bool IsItem(ReadOnlySpan<char> text, int p) => text[p] == '-' && (uint)(p + 1) < (uint)text.Length && text[p + 1] == ' ';

    /// <summary>Returns the end of the text before a position without its trailing blanks; the text starts with another character.</summary>
    private static int TrimEnd(ReadOnlySpan<char> text, int end) {
        while (YamlChars.IsBlank(text[end - 1])) end--;
        return end;
    }

    // ---------------------------------------------------------------- results

    /// <summary>Moves the scanner to the end of a consumed token.</summary>
    private void MoveTo(YamlScanContext c, int end, int line, int column) {
        c.Pos = end - c.Base;
        c.Line = c.LastLine = line;
        c.Column = column;
        c.LastEnd = _lastEnd = end;
        c.LastEndLine = _lastEndLine = line;
        c.LastEndColumn = _lastEndColumn = column;
    }

    private void SetScalar(YamlStyle style, bool isKey, int start, int end, int quote, int line, int column) {
        ref YamlEvent ev = ref _event;
        ev.Type = YamlTokenType.Scalar;
        ev.Style = style;
        ev.IsKey = isKey;
        ev.ValueStart = start + quote;
        ev.ValueEnd = end - quote;
        SetSpan(ref ev, start, end - start, line, column);
    }

    private void SetCollection(YamlTokenType type, YamlStyle style, int start, int length, int line, int column) {
        ref YamlEvent ev = ref _event;
        ev.Type = type;
        ev.Style = style;
        ev.IsKey = false;
        ev.ValueStart = ev.ValueEnd = 0;
        SetSpan(ref ev, start, length, line, column);
    }

    private static void SetSpan(ref YamlEvent ev, int start, int length, int line, int column) {
        ev.Flags = YamlTokenFlags.None;
        ev.Chomping = YamlChomping.Clip;
        ev.Implicit = ev.HasTag = ev.Stripped = false;
        ev.Indent = 0;
        ev.AnchorStart = ev.AnchorEnd = -1;
        ev.Start = start;
        ev.End = start + length;
        ev.StartLine = ev.EndLine = line;
        ev.StartColumn = column;
        ev.EndColumn = column + length;
    }
}
