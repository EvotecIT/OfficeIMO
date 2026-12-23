namespace OfficeIMO.Pdf;

// Complete syntax is read here in one pass over the characters, without a token array. The reader refuses everything
// the token parser would repair, report or reject - incomplete or repeated entries, unreadable numbers, limits - so
// that parser stays the only source of such results. What the reader accepts has the same value in both.
internal static partial class PdfSyntax {
    private enum CompleteTokenKind { End, OpenDictionary, CloseDictionary, OpenArray, CloseArray, Name, Literal, Hex, Bare, Unsupported }

    private readonly struct CompleteToken {
        internal CompleteToken(CompleteTokenKind kind, int start, int length) {
            Kind = kind;
            Start = start;
            Length = length;
        }

        internal CompleteTokenKind Kind { get; }
        internal int Start { get; }
        internal int Length { get; }
        internal PdfToken AsText => new(Start, Length);
    }

    // Entries of the containers being read. Each container is created at its final size when it closes.
    [ThreadStatic] private static List<KeyValuePair<string, PdfObject>>? t_openEntries;
    [ThreadStatic] private static List<PdfObject>? t_openItems;

    /// <summary>Returns the dictionary between its delimiters, or null when the token parser has to read it.</summary>
    private static PdfDictionary? TryParseCompleteDictionary<TText>(TText text, int start, int length, PdfReadLimits limits,
        bool trackStringSpans, bool trackStringOffsets, CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        // Taken from the thread while in use, so nothing can see another read's entries.
        List<KeyValuePair<string, PdfObject>> entries = t_openEntries ?? new List<KeyValuePair<string, PdfObject>>();
        List<PdfObject> items = t_openItems ?? new List<PdfObject>();
        t_openEntries = null;
        t_openItems = null;
        var reader = new CompleteObjectReader<TText>(text, start, start + length, limits, trackStringSpans, trackStringOffsets, entries, items, cancellationToken);
        PdfDictionary? dictionary = reader.ReadDictionary(0, topLevel: true);
        entries.Clear();
        items.Clear();
        if (entries.Capacity <= 4096) t_openEntries = entries;
        if (items.Capacity <= 4096) t_openItems = items;
        return dictionary;
    }

    private struct CompleteObjectReader<TText> where TText : struct, IPdfContentText {
        private readonly TText _text;
        private readonly int _end;
        private readonly PdfReadLimits _limits;
        private readonly bool _trackStringSpans, _trackStringOffsets;
        private readonly List<KeyValuePair<string, PdfObject>>? _entries;
        private readonly List<PdfObject>? _items;
        private readonly CancellationToken _cancellationToken;
        private int _position;
        private int _tokens;

        internal CompleteObjectReader(TText text, int start, int end, PdfReadLimits limits, bool trackStringSpans, bool trackStringOffsets,
            List<KeyValuePair<string, PdfObject>>? entries, List<PdfObject>? items, CancellationToken cancellationToken) {
            _text = text;
            _position = start;
            _end = end;
            _limits = limits;
            _trackStringSpans = trackStringSpans;
            _trackStringOffsets = trackStringOffsets;
            _entries = entries;
            _items = items;
            _cancellationToken = cancellationToken;
            _tokens = 0;
        }

        /// <summary>Reads entries up to the closing delimiter, which the text of a top-level dictionary may leave out.</summary>
        internal PdfDictionary? ReadDictionary(int depth, bool topLevel) {
            _cancellationToken.ThrowIfCancellationRequested();
            int first = _entries!.Count;
            while (true) {
                CompleteToken key = Next();
                if (key.Kind == CompleteTokenKind.Name) {
                    PdfObject? value = ReadValue(Next(), depth);
                    if (value is null) return null;
                    _entries.Add(new KeyValuePair<string, PdfObject>(DecodeName(_text, key.Start + 1, key.Length - 1, _cancellationToken), value));
                    continue;
                }
                if (topLevel ? !IsTopLevelEnd(key) : key.Kind != CompleteTokenKind.CloseDictionary) return null;
                var dictionary = new PdfDictionary(_entries.Count - first);
                for (int index = first; index < _entries.Count; index++) {
                    KeyValuePair<string, PdfObject> entry = _entries[index];
                    SetDictionaryItem(dictionary, entry.Key, entry.Value);
                }
                _entries.RemoveRange(first, _entries.Count - first);
                // A repeated key makes the dictionary incomplete.
                return dictionary.HasIncompleteSyntax ? null : dictionary;
            }
        }

        private PdfObject? ReadValue(CompleteToken token, int depth) {
            if (depth > _limits.MaxObjectNestingDepth) return null;
            switch (token.Kind) {
                case CompleteTokenKind.OpenDictionary:
                    return ReadDictionary(depth + 1, topLevel: false);
                case CompleteTokenKind.OpenArray:
                    int first = _items!.Count;
                    while (true) {
                        token = Next();
                        if (token.Kind == CompleteTokenKind.CloseArray) break;
                        PdfObject? item = ReadValue(token, depth + 1);
                        if (item is null) return null;
                        _items.Add(item);
                    }
                    var array = new PdfArray(_items.Count - first);
                    for (int index = first; index < _items.Count; index++) array.Items.Add(_items[index]);
                    _items.RemoveRange(first, _items.Count - first);
                    return array;
                case CompleteTokenKind.Name:
                    return new PdfName(DecodeName(_text, token.Start + 1, token.Length - 1, _cancellationToken));
                case CompleteTokenKind.Literal:
                    return CreateString(PdfStringParser.ParseLiteralToBytes(_text, token.Start + 1, token.Length - 2, _cancellationToken), token);
                case CompleteTokenKind.Hex:
                    return CreateString(PdfTextString.DecodeHexBytes(_text, token.Start + 1, token.Length - 2, _cancellationToken), token);
                case CompleteTokenKind.Bare:
                    if (TryReadReference(token, out int objectNumber, out int generation)) return new PdfReference(objectNumber, generation);
                    if (IsPdfNumberStart(_text[token.Start]))
                        return token.AsText.TryParseDouble(_text, out double number, _cancellationToken) ? new PdfNumber(number) : null;
                    if (token.AsText.Equals(_text, "true")) return new PdfBoolean(true);
                    if (token.AsText.Equals(_text, "false")) return new PdfBoolean(false);
                    return token.AsText.Equals(_text, "null") ? PdfNull.Instance : null;
                default:
                    return null;
            }
        }

        private readonly PdfStringObj CreateString(byte[] bytes, CompleteToken token) => CreateParsedString(bytes,
            _trackStringSpans ? token.Length : null, _trackStringSpans && _trackStringOffsets ? token.Start : null, _cancellationToken);

        /// <summary>Records what load-time passes need from the dictionary instead of building it.</summary>
        internal bool ScanDictionary(DeferredObjectScan scan, int depth, bool topLevel) {
            _cancellationToken.ThrowIfCancellationRequested();
            int keysStart = scan.BeginDictionary();
            while (true) {
                CompleteToken key = Next();
                if (key.Kind == CompleteTokenKind.Name) {
                    if (!scan.TryAddKey(key.AsText, _text, keysStart)) return false;
                    TopLevelKey topLevelKey = topLevel ? ClassifyTopLevelKey(key.AsText, _text) : TopLevelKey.None;
                    // Every load walks the page-tree nodes, so deferring one only scans it twice. Their keys usually come
                    // early, and the eager parser builds the same value.
                    if (topLevelKey == TopLevelKey.Kids) return false;
                    if (topLevelKey == TopLevelKey.Encrypt) scan.MarkEncryptKey();
                    if (topLevelKey == TopLevelKey.Parent) scan.MarkParentKey();
                    if (!ScanValue(Next(), scan, depth, topLevelKey)) return false;
                    if (topLevelKey == TopLevelKey.Type && scan.IsPagesNodeType) return false;
                    continue;
                }
                if (topLevel ? !IsTopLevelEnd(key) : key.Kind != CompleteTokenKind.CloseDictionary) return false;
                // Leaf pages are built when a page is read; the page-tree walk uses their summary. Other values with a
                // /Parent (fields, outline items, annotations) stay eager, as they always were.
                if (topLevel && scan.HasParentKey && !scan.IsPageType) return false;
                scan.EndDictionary(keysStart);
                return true;
            }
        }

        /// <summary>Scans an array that is the whole text.</summary>
        internal bool ScanTopLevelArray(DeferredObjectScan scan) =>
            ScanValue(Next(), scan, 0, TopLevelKey.None) && Next().Kind == CompleteTokenKind.End;

        private bool ScanValue(CompleteToken token, DeferredObjectScan scan, int depth, TopLevelKey topLevelKey) {
            if (depth > _limits.MaxObjectNestingDepth) return false;
            switch (token.Kind) {
                case CompleteTokenKind.OpenDictionary:
                    return ScanDictionary(scan, depth + 1, topLevel: false);
                case CompleteTokenKind.OpenArray:
                    while (true) {
                        token = Next();
                        if (token.Kind == CompleteTokenKind.CloseArray) return true;
                        if (!ScanValue(token, scan, depth + 1, TopLevelKey.None)) return false;
                    }
                case CompleteTokenKind.Name:
                    return scan.TryAddName(token.AsText, _text, topLevelKey);
                case CompleteTokenKind.Literal:
                case CompleteTokenKind.Hex:
                    return true;
                case CompleteTokenKind.Bare:
                    if (TryReadReference(token, out int objectNumber, out int generation)) {
                        scan.AddReference(objectNumber, generation, topLevelKey);
                        return true;
                    }
                    if (IsPdfNumberStart(_text[token.Start])) return token.AsText.IsNumber(_text, _cancellationToken);
                    return token.AsText.Equals(_text, "true") || token.AsText.Equals(_text, "false") || token.AsText.Equals(_text, "null");
                default:
                    return false;
            }
        }

        private bool IsTopLevelEnd(CompleteToken token) =>
            token.Kind == CompleteTokenKind.End || token.Kind == CompleteTokenKind.CloseDictionary && Next().Kind == CompleteTokenKind.End;

        // Other integer spellings that would also form a reference reach the R as a value and are refused there.
        private bool TryReadReference(CompleteToken token, out int objectNumber, out int generation) {
            generation = 0;
            if (!TryReadShortInteger(token, out objectNumber)) return false;
            int position = _position, tokens = _tokens;
            if (TryReadShortInteger(Next(), out generation)) {
                CompleteToken keyword = Next();
                if (keyword.Kind == CompleteTokenKind.Bare && keyword.Length == 1 && _text[keyword.Start] == 'R') return true;
            }
            _position = position;
            _tokens = tokens;
            return false;
        }

        private readonly bool TryReadShortInteger(CompleteToken token, out int value) {
            value = 0;
            if (token.Kind != CompleteTokenKind.Bare || token.Length > 9) return false;
            for (int index = token.Start; index < token.Start + token.Length; index++) {
                int digit = _text[index] - '0';
                if ((uint)digit > 9) return false;
                value = value * 10 + digit;
            }
            return true;
        }

        private CompleteToken Next() {
            int position = _position;
            while (position < _end) {
                char skipped = _text[position];
                if (skipped == '%') {
                    while (position < _end && _text[position] is not ('\n' or '\r')) {
                        if ((position & 4095) == 0) _cancellationToken.ThrowIfCancellationRequested();
                        position++;
                    }
                } else if (skipped < 256 && WhiteSpaceCharacters[skipped]) {
                    position++;
                } else {
                    break;
                }
            }
            if (position >= _end) {
                _position = position;
                return default;
            }
            if (++_tokens > _limits.MaxTokensPerObject) return Unsupported();
            int start = position;
            char first = _text[position++];
            CompleteTokenKind kind;
            switch (first) {
                case '[':
                    kind = CompleteTokenKind.OpenArray;
                    break;
                case ']':
                    kind = CompleteTokenKind.CloseArray;
                    break;
                case '>':
                    if (position >= _end || _text[position++] != '>') return Unsupported();
                    kind = CompleteTokenKind.CloseDictionary;
                    break;
                case '<':
                    if (position < _end && _text[position] == '<') {
                        position++;
                        kind = CompleteTokenKind.OpenDictionary;
                        break;
                    }
                    kind = CompleteTokenKind.Hex;
                    while (position < _end && _text[position] != '>') {
                        if ((position & 4095) == 0) _cancellationToken.ThrowIfCancellationRequested();
                        char digit = _text[position++];
                        if (!char.IsWhiteSpace(digit) && !TryHexNibble(digit, out _)) return Unsupported();
                    }
                    if (position++ >= _end) return Unsupported();
                    break;
                case '(':
                    kind = CompleteTokenKind.Literal;
                    for (int depth = 1; depth > 0;) {
                        if (position >= _end || depth > _limits.MaxObjectNestingDepth) return Unsupported();
                        // An escape moves two characters, so a run of them can step over every multiple of 4096.
                        if ((position & 4095) <= 1) _cancellationToken.ThrowIfCancellationRequested();
                        char character = _text[position++];
                        if (character == '\\') position++;
                        else if (character == '(') depth++;
                        else if (character == ')') depth--;
                    }
                    break;
                case ')':
                    return Unsupported();
                default:
                    kind = first == '/' ? CompleteTokenKind.Name : CompleteTokenKind.Bare;
                    while (position < _end && !EndsBareToken(_text[position])) position++;
                    break;
            }
            _position = position;
            return new CompleteToken(kind, start, position - start);
        }

        private static CompleteToken Unsupported() => new(CompleteTokenKind.Unsupported, 0, 0);
    }
}
