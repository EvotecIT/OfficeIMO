using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>
/// Bounded lexical interpreter shared by text, visual, and XObject content-stream visitors.
/// It owns PDF operand parsing, operator boundaries, comments, and inline-image framing once.
/// </summary>
internal static class PdfContentStreamInterpreter {
    internal static void Interpret(
        PdfContentSource content,
        int maxOperations,
        Action<PdfContentOperation> visit,
        Func<string, int>? inlineImageComponentCount = null,
        int maxNestingDepth = PdfReadLimits.DefaultMaxContentNestingDepth,
        int maxOperands = PdfReadLimits.DefaultMaxContentOperands,
        bool dispatchInvalidOperations = false,
        Func<PdfArray, int>? inlineImageArrayComponentCount = null,
        PdfContentOperands? operandBuffer = null,
        int maxGraphicsStateDepth = PdfReadLimits.DefaultMaxGraphicsStateDepth,
        Func<bool>? stopRequested = null,
        bool replayGeometry = false,
        Func<string, bool>? isForm = null) {
        content.ThrowIfNull(nameof(content));
        Guard.NotNull(visit, nameof(visit));
        var limits = new PdfContentOperationReplay.Limits(maxOperations, maxOperands, maxNestingDepth, maxGraphicsStateDepth);
        PdfContentOperationReplay? replay = operandBuffer is not null && stopRequested is null &&
            !dispatchInvalidOperations && t_activeGraphicsStateDepth == 0
            ? content.OperationReplay
            : null;
        if (replayGeometry && replay?.GetProgram(limits, content.ReplayPrefix is not null) is { } program) {
            Replay(program, content.ReplayPrefix, visit, operandBuffer!);
            return;
        }
        PdfContentOperationReplay.Builder? capture = content.ReplayPrefix is null
            ? replay?.Start(limits)
            : null;
        if (content.Bytes is byte[] bytes) {
            new Reader<PdfByteArrayContentText>(new PdfByteArrayContentText(bytes), maxOperations, maxOperands, maxNestingDepth, maxGraphicsStateDepth, inlineImageComponentCount, inlineImageArrayComponentCount, dispatchInvalidOperations, operandBuffer, content.WrapperDepth, isForm)
                .InterpretAll(visit, stopRequested, capture);
        } else {
            new Reader<PdfStringContentText>(new PdfStringContentText(content.Text!), maxOperations, maxOperands, maxNestingDepth, maxGraphicsStateDepth, inlineImageComponentCount, inlineImageArrayComponentCount, dispatchInvalidOperations, operandBuffer, content.WrapperDepth, isForm)
                .InterpretAll(visit, stopRequested, capture);
        }
    }

    internal static bool InterpretUntil(
        PdfContentSource content,
        int maxOperations,
        Func<PdfContentOperation, bool> visit,
        Func<string, int>? inlineImageComponentCount = null,
        int maxNestingDepth = PdfReadLimits.DefaultMaxContentNestingDepth,
        int maxOperands = PdfReadLimits.DefaultMaxContentOperands,
        bool dispatchInvalidOperations = false,
        Func<PdfArray, int>? inlineImageArrayComponentCount = null,
        int maxGraphicsStateDepth = PdfReadLimits.DefaultMaxGraphicsStateDepth) {
        content.ThrowIfNull(nameof(content));
        Guard.NotNull(visit, nameof(visit));
        return content.Bytes is byte[] bytes
            ? new Reader<PdfByteArrayContentText>(new PdfByteArrayContentText(bytes), maxOperations, maxOperands, maxNestingDepth, maxGraphicsStateDepth, inlineImageComponentCount, inlineImageArrayComponentCount, dispatchInvalidOperations, wrapperDepth: content.WrapperDepth)
                .InterpretUntil(visit)
            : new Reader<PdfStringContentText>(new PdfStringContentText(content.Text!), maxOperations, maxOperands, maxNestingDepth, maxGraphicsStateDepth, inlineImageComponentCount, inlineImageArrayComponentCount, dispatchInvalidOperations, wrapperDepth: content.WrapperDepth)
                .InterpretUntil(visit);
    }

    /// <summary>Returns the position after the inline image whose dictionary starts at <paramref name="index"/>, just past its BI operator.</summary>
    /// <remarks>The resources are not known here, so an image in a colour space they name is followed to its EI operator instead.</remarks>
    internal static int FindInlineImageEnd(string content, int index) =>
        new Reader<PdfStringContentText>(new PdfStringContentText(content), int.MaxValue, int.MaxValue, PdfReadLimits.DefaultMaxContentNestingDepth,
            PdfReadLimits.DefaultMaxGraphicsStateDepth, static name => name is "DeviceGray" or "CalGray" ? 1 : 0, null, dispatchInvalidOperations: false).FindInlineImageEnd(index);

    private static void Replay(PdfContentOperationReplay.Program program, string? prefix,
        Action<PdfContentOperation> visit, PdfContentOperands args) {
        int prefixLength = prefix?.Length ?? 0;
        try {
            if (prefix is not null) {
                Interpret(prefix, 2, visit, operandBuffer: args);
                t_activeGraphicsStateDepth = 1;
            }
            foreach (PdfContentOperationReplay.Entry entry in program.Entries) {
                args.Clear();
                args.AppendRange(program.Operands, entry.OperandStart, entry.OperandCount, detachArrays: false);
                Dispatch(new PdfContentOperation(entry.Name, args, prefixLength + entry.Offset, null, false));
            }
            if (prefix is not null) {
                args.Clear();
                Dispatch(new PdfContentOperation("Q", args, prefixLength + program.SourceLength + 1, null, false));
            }
        } finally {
            t_activeGraphicsStateDepth = 0;
            args.Clear();
        }

        void Dispatch(PdfContentOperation operation) {
            if (operation.Name == "q") t_activeGraphicsStateDepth++;
            else if (operation.Name == "Q" && t_activeGraphicsStateDepth > 0) t_activeGraphicsStateDepth--;
            visit(operation);
        }
    }

    // Graphics states saved by content streams still being interpreted on this thread. When a visitor
    // interprets a nested stream from the callback of the stream that invokes it, both keep their saved
    // states, so the nested stream starts from the open stream's count. Each reader restores the value it
    // started with when it finishes or throws.
    [ThreadStatic]
    private static int t_activeGraphicsStateDepth;

    /// <summary>
    /// Runs a pass that reads the page from its start. When it is started while other content is being read, the states
    /// that content has saved don't count against it.
    /// </summary>
    internal static T StartFromPage<T>(Func<T> read) {
        int activeDepth = t_activeGraphicsStateDepth;
        t_activeGraphicsStateDepth = 0;
        try {
            return read();
        } finally {
            t_activeGraphicsStateDepth = activeDepth;
        }
    }

    // Operators are short Latin-1 tokens; reusing one instance per operator avoids a string per operation.
    private static readonly KnownOperator[] KnownOperators = CreateKnownOperators();

    /// <summary>What the interpreter itself does for an operator, beyond passing it to the visitor.</summary>
    private enum OperatorEffect : byte { None, InlineImage, BeginMarkedContent, EndMarkedContent, SaveState, RestoreState }

    private struct KnownOperator {
        internal string? Name;
        internal int Key;
        internal OperatorEffect Effect;
    }

    // An open-addressed table that is less than a third full, so a lookup rarely looks at a second slot.
    private const int KnownOperatorSlots = 256;

    private static int GetOperatorSlot(int key) => (int)(unchecked((uint)key * 2654435761U) >> 24);

    private static bool TryGetKnownOperator(int key, out KnownOperator known) {
        KnownOperator[] operators = KnownOperators;
        for (int slot = GetOperatorSlot(key); ; slot = (slot + 1) & (KnownOperatorSlots - 1)) {
            known = operators[slot];
            if (known.Name is null) return false;
            if (known.Key == key) return true;
        }
    }

    private static KnownOperator[] CreateKnownOperators() {
        string[] operators = {
            "b", "B", "b*", "B*", "BDC", "BI", "BMC", "BT", "BX", "c", "cm", "CS", "cs", "d", "d0", "d1", "Do", "DP",
            "EI", "EMC", "ET", "EX", "f", "F", "f*", "G", "g", "gs", "h", "i", "ID", "j", "J", "K", "k", "l", "m", "M",
            "MP", "n", "q", "Q", "re", "RG", "rg", "ri", "s", "S", "SC", "sc", "SCN", "scn", "sh", "T*", "Tc", "Td",
            "TD", "Tf", "Tj", "TJ", "TL", "Tm", "Tr", "Ts", "Tw", "Tz", "v", "w", "W", "W*", "y"
        };
        var known = new KnownOperator[KnownOperatorSlots];
        foreach (string op in operators) {
            if (!TryGetOperatorKey(op, 0, op.Length, out int key)) continue;
            int slot = GetOperatorSlot(key);
            while (known[slot].Name is not null) slot = (slot + 1) & (KnownOperatorSlots - 1);
            known[slot] = new KnownOperator {
                Name = op,
                Key = key,
                Effect = op switch {
                    "BI" => OperatorEffect.InlineImage,
                    "BDC" or "BMC" => OperatorEffect.BeginMarkedContent,
                    "EMC" => OperatorEffect.EndMarkedContent,
                    "q" => OperatorEffect.SaveState,
                    "Q" => OperatorEffect.RestoreState,
                    _ => OperatorEffect.None
                }
            };
        }
        return known;
    }

    private static readonly bool[] Delimiters = CreateDelimiters();

    // NUL is white space in PDF content (ISO 32000-1, 7.2.2).
    internal static bool IsWhiteSpace(char value) => value == '\0' || char.IsWhiteSpace(value);

    private static bool[] CreateDelimiters() {
        var delimiters = new bool[256];
        for (int value = 0; value < delimiters.Length; value++) delimiters[value] = IsWhiteSpace((char)value);
        foreach (char value in "/[]()<>%") delimiters[value] = true;
        return delimiters;
    }

    // Packs up to three Latin-1 characters with the length. Longer tokens are not interned.
    private static bool TryGetOperatorKey(string source, int start, int length, out int key) =>
        TryGetOperatorKey(new PdfStringContentText(source), start, length, out key);

    private static bool TryGetOperatorKey<TText>(TText source, int start, int length, out int key)
        where TText : struct, IPdfContentText {
        key = 0;
        if (length is < 1 or > 3) return false;
        int packed = length << 24;
        for (int index = 0; index < length; index++) {
            char character = source[start + index];
            if (character > 0xFF) return false;
            packed |= character << (index * 8);
        }
        key = packed;
        return true;
    }

    // Generic over the content representation so decoded stream bytes are read directly. The byte
    // view behaves exactly like the Latin-1 string the reader used before: one character per byte.
    private sealed class Reader<TText> where TText : struct, IPdfContentText {
        private const int CacheSlots = 64;
        private readonly TText _content;
        private readonly int _maxOperations;
        private readonly int _maxOperands;
        private readonly int _maxNestingDepth;
        private readonly int _maxGraphicsStateDepth;
        private readonly int _wrapperDepth;
        private readonly Func<string, bool>? _isForm;
        private readonly Func<string, int>? _inlineImageComponentCount;
        private readonly Func<PdfArray, int>? _inlineImageArrayComponentCount;
        private readonly bool _dispatchInvalidOperations;
        private readonly PdfContentOperands _operands;
        private readonly bool _borrowOperands;
        private int _index;
        private int _operationCount;
        private int _operandCount;
        private int _markedContentDepth;
        private int _graphicsStateDepth;
        private bool _hasInvalidOperand;
        private bool _hasNoInlineImageEnd;
        private bool _hasOpenTrailingComment;
        private string?[]? _rawNames;
        private string?[]? _decodedNames;
        private PdfContentOperands?[]? _arrayScratch;
        // Borrowed operands may also borrow their mixed arrays, such as TJ arrays. A synchronous
        // visitor reads them only during its callback, so the lists are reused by later operations.
        private List<PdfContentOperands>? _borrowedArrays;
        private int _borrowedArrayCount;

        internal Reader(
            TText content,
            int maxOperations,
            int maxOperands,
            int maxNestingDepth,
            int maxGraphicsStateDepth,
            Func<string, int>? inlineImageComponentCount,
            Func<PdfArray, int>? inlineImageArrayComponentCount,
            bool dispatchInvalidOperations,
            PdfContentOperands? operandBuffer = null,
            int wrapperDepth = 0,
            Func<string, bool>? isForm = null) {
            _wrapperDepth = wrapperDepth;
            _isForm = isForm;
            _content = content;
            _maxOperations = maxOperations;
            _maxOperands = maxOperands;
            _maxNestingDepth = maxNestingDepth;
            _maxGraphicsStateDepth = maxGraphicsStateDepth;
            _inlineImageComponentCount = inlineImageComponentCount;
            _inlineImageArrayComponentCount = inlineImageArrayComponentCount;
            _dispatchInvalidOperations = dispatchInvalidOperations;
            // An explicitly supplied buffer belongs to a synchronous visitor. Its contents
            // are valid only during that callback; ordinary visitors retain stable snapshots.
            _borrowOperands = operandBuffer != null;
            _operands = operandBuffer ?? new PdfContentOperands();
            _operands.Clear();
        }

        internal int FindInlineImageEnd(int index) {
            _index = index;
            _ = ReadInlineImage();
            return _index;
        }

        internal bool InterpretUntil(Func<PdfContentOperation, bool> visit) {
            int inheritedGraphicsStateDepth = t_activeGraphicsStateDepth;
            try {
                return InterpretOperations(visit, null, null, inheritedGraphicsStateDepth, null);
            } finally {
                t_activeGraphicsStateDepth = inheritedGraphicsStateDepth;
            }
        }

        // Visits every operation until the content ends or the optional stop check asks to stop, calling the
        // visitor directly rather than through a wrapping predicate.
        internal void InterpretAll(Action<PdfContentOperation> visit, Func<bool>? stopRequested,
            PdfContentOperationReplay.Builder? capture) {
            int inheritedGraphicsStateDepth = t_activeGraphicsStateDepth;
            try {
                if (InterpretOperations(null, visit, stopRequested, inheritedGraphicsStateDepth, capture)) {
                    capture?.Complete(_operationCount, _operandCount, _graphicsStateDepth, _operands.Count,
                        _hasInvalidOperand, _hasOpenTrailingComment);
                }
            } finally {
                t_activeGraphicsStateDepth = inheritedGraphicsStateDepth;
            }
        }

        private bool InterpretOperations(
            Func<PdfContentOperation, bool>? visitUntil,
            Action<PdfContentOperation>? visitAll,
            Func<bool>? stopRequested,
            int inheritedGraphicsStateDepth,
            PdfContentOperationReplay.Builder? capture) {
            while (_index < _content.Length) {
                SkipWhitespaceAndComments();
                if (_index >= _content.Length) {
                    break;
                }

                char current = _content[_index];
                if (current == ']') {
                    _index++;
                    continue;
                }

                if (TryReadOperand(0, _operands)) {
                    continue;
                }

                int operatorOffset = _index;
                string name = ReadOperator(out OperatorEffect effect);
                if (name.Length == 0) {
                    _index++;
                    continue;
                }

                if (++_operationCount > _maxOperations) {
                    throw PdfReadLimit.Exceeded(
                        nameof(PdfReadLimits.MaxContentOperations),
                        _maxOperations,
                        _operationCount);
                }

                // A few bytes can draw a form millions of times, and each draw costs far more than an ordinary operator.
                if (_isForm != null && name == "Do" && _operands.Count > 0 && _operands[_operands.Count - 1] is string drawn && _isForm(drawn)) {
                    long counted = _operationCount + (long)PdfReadLimits.OperationsPerFormDraw - 1L;
                    if (counted > _maxOperations) throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxContentOperations), _maxOperations, counted);
                    _operationCount = (int)counted;
                }

                bool hasInvalidOperand = _hasInvalidOperand;
                _hasInvalidOperand = false;
                PdfContentInlineImage? inlineImage = null;
                if (effect == OperatorEffect.InlineImage) {
                    // Inline image framing can depend on the visitor's resource resolver.
                    capture?.Reject();
                    inlineImage = ReadInlineImage();
                    if (inlineImage is not null) inlineImage.EndOffset = _index;
                }
                bool hasInvalidInlineImageOperand = _hasInvalidOperand;
                bool invalidOperation = hasInvalidOperand || hasInvalidInlineImageOperand;
                bool skipOperation = hasInvalidInlineImageOperand && !_dispatchInvalidOperations ||
                    hasInvalidOperand && !_dispatchInvalidOperations && !CanDispatchWithInvalidOperands(name);
                if (invalidOperation) {
                    capture?.Reject();
                    ClearOperands();
                }
                // An unmatched restore must never pop a synthetic transform or form clip. The
                // generated suffix owns those saves. Count the operator even when it is ignored.
                if (effect == OperatorEffect.RestoreState && _graphicsStateDepth == 0) capture?.Reject();
                if (_wrapperDepth > 0 && effect == OperatorEffect.RestoreState && _graphicsStateDepth <= _wrapperDepth &&
                    operatorOffset < _content.Length - 2 * _wrapperDepth) {
                    capture?.Reject();
                    ClearOperands();
                    continue;
                }
                var operation = new PdfContentOperation(
                    name,
                    _borrowOperands ? _operands : _operands.ToObjectArray(),
                    operatorOffset,
                    inlineImage,
                    invalidOperation);
                if (!_borrowOperands || skipOperation) ClearOperands();
                _hasInvalidOperand = false;
                if (skipOperation) {
                    continue;
                }

                if (effect == OperatorEffect.None) {
                    // Most operators change nothing the interpreter counts.
                } else if (effect == OperatorEffect.BeginMarkedContent) {
                    if (++_markedContentDepth > _maxNestingDepth)
                        throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxContentNestingDepth), _maxNestingDepth, _markedContentDepth);
                } else if (effect == OperatorEffect.EndMarkedContent && _markedContentDepth > 0) {
                    _markedContentDepth--;
                } else if (effect == OperatorEffect.SaveState) {
                    long activeDepth = (long)inheritedGraphicsStateDepth + ++_graphicsStateDepth;
                    if (activeDepth > _maxGraphicsStateDepth)
                        throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxGraphicsStateDepth), _maxGraphicsStateDepth, activeDepth);
                    t_activeGraphicsStateDepth = (int)activeDepth;
                } else if (effect == OperatorEffect.RestoreState && _graphicsStateDepth > 0) {
                    // A stream restores only states it saved; extra Q cannot reach the invoking content's states.
                    t_activeGraphicsStateDepth = inheritedGraphicsStateDepth + --_graphicsStateDepth;
                }

                capture?.Add(name, operatorOffset, _operands, _graphicsStateDepth);
                bool keepReading;
                try {
                    if (visitAll != null) {
                        visitAll(operation);
                        keepReading = stopRequested == null || !stopRequested();
                    } else {
                        keepReading = visitUntil!(operation);
                    }
                } finally {
                    if (_borrowOperands) ClearOperands();
                }
                if (!keepReading) {
                    return false;
                }
            }

            if (_dispatchInvalidOperations && (_hasInvalidOperand || _operands.Count > 0)) {
                if (++_operationCount > _maxOperations) {
                    throw PdfReadLimit.Exceeded(
                        nameof(PdfReadLimits.MaxContentOperations),
                        _maxOperations,
                        _operationCount);
                }
                ClearOperands();
                _hasInvalidOperand = false;
                var trailingOperation = new PdfContentOperation(
                    string.Empty,
                    Array.Empty<object>(),
                    _content.Length,
                    null,
                    hasInvalidOperands: true);
                if (visitAll != null) {
                    visitAll(trailingOperation);
                    return stopRequested == null || !stopRequested();
                }
                return visitUntil!(trailingOperation);
            }

            return true;
        }

        // Reads one operand into a typed list: numbers stay unboxed and strings stay in its buffer.
        private bool TryReadOperand(int nestingDepth, PdfContentOperands target) {
            if (_index >= _content.Length) {
                return false;
            }

            char current = _content[_index];
            if (current == '/') {
                target.AddObject(ReadName());
                CountOperand();
                return true;
            }

            if (current == '(') {
                ReadLiteralString(target);
                CountOperand();
                return true;
            }

            if (current == '<') {
                if (_index + 1 < _content.Length && _content[_index + 1] == '<') {
                    int childDepth = EnsureNestingBudget(nestingDepth);
                    target.AddObject(ReadDictionary(childDepth));
                } else {
                    ReadHexString(target);
                }
                CountOperand();
                return true;
            }

            if (current == '[') {
                target.AddObject(ReadArray(EnsureNestingBudget(nestingDepth), borrowMixedResult: _borrowOperands && nestingDepth == 0));
                CountOperand();
                return true;
            }

            if (IsNumberStart(current)) {
                double? number = ReadNumber();
                if (number.HasValue) {
                    target.AddNumber(number.Value);
                } else {
                    _hasInvalidOperand = true;
                }

                CountOperand();
                return true;
            }

            return false;
        }

        private bool TryReadValue(int nestingDepth, out object? value) {
            value = null;
            if (_index >= _content.Length) {
                return false;
            }

            char current = _content[_index];
            if (current == '/') {
                value = ReadName();
                CountOperand();
                return true;
            }

            if (current == '(') {
                value = ReadLiteralStringBytes();
                CountOperand();
                return true;
            }

            if (current == '<') {
                if (_index + 1 < _content.Length && _content[_index + 1] == '<') {
                    int childDepth = EnsureNestingBudget(nestingDepth);
                    value = ReadDictionary(childDepth);
                } else {
                    value = ReadHexStringBytes();
                }
                CountOperand();
                return true;
            }

            if (current == '[') {
                value = ReadArray(EnsureNestingBudget(nestingDepth), borrowMixedResult: _borrowOperands && nestingDepth == 0);
                CountOperand();
                return true;
            }

            if (IsNumberStart(current)) {
                double? number = ReadNumber();
                if (number.HasValue) {
                    value = PdfContentNumberBoxes.Box(number.Value);
                } else {
                    _hasInvalidOperand = true;
                }

                CountOperand();
                return true;
            }

            return false;
        }

        private string ReadName() {
            TText content = _content;
            int end = content.Length;
            int start = _index + 1;
            int index = start;
            uint hash = 2166136261;
            for (; index < end; index++) {
                char current = content[index];
                if (IsDelimiter(current)) break;
                hash = unchecked((hash ^ current) * 16777619);
            }
            _index = index;

            // Resource and tag names repeat throughout a stream; decode each distinct spelling once.
            int length = index - start;
            int slot = (int)(hash % CacheSlots);
            _rawNames ??= new string?[CacheSlots];
            _decodedNames ??= new string?[CacheSlots];
            string? raw = _rawNames[slot];
            if (raw != null && raw.Length == length && EqualsAt(start, raw)) {
                return _decodedNames[slot]!;
            }

            raw = _content.Substring(start, length);
            string decoded = PdfSyntax.DecodeName(raw);
            _rawNames[slot] = raw;
            _decodedNames[slot] = decoded;
            return decoded;
        }


        // Scans the number token and, in the same pass, accumulates a plain decimal such as "12", "-0.5" or
        // "612.000" with at most 15 significant digits and 22 fractional digits. Both the digits and the power of
        // ten are exact doubles, so one IEEE division yields the correctly rounded value that double.TryParse
        // returns on this runtime. Any other token text is parsed by the general number parser.
        private double? ReadNumber() {
            TText content = _content;
            int start = _index;
            int end = content.Length;
            int index = start;
            bool negative = false;
            bool simple = true;
            bool seenPoint = false;
            bool seenDigit = false;
            long mantissa = 0;
            int digits = 0;
            int fractionDigits = 0;
            for (; index < end; index++) {
                char current = content[index];
                uint digit = (uint)(current - '0');
                if (digit <= 9) {
                    seenDigit = true;
                    if (mantissa == 0 && digit == 0) {
                        if (seenPoint) fractionDigits++;
                        continue;
                    }
                    if (++digits > 15) {
                        simple = false;
                    } else {
                        mantissa = (mantissa * 10) + digit;
                    }
                    if (seenPoint) fractionDigits++;
                } else if (current == '.') {
                    if (seenPoint) simple = false;
                    seenPoint = true;
                } else if (current == '-' || current == '+') {
                    if (index == start) {
                        negative = current == '-';
                    } else {
                        simple = false;
                    }
                } else if (current == 'e' || current == 'E' || char.IsDigit(current) || index == start) {
                    // The first character always belongs to the token: the caller checked that it starts a number.
                    simple = false;
                } else {
                    break;
                }
            }
            _index = index;
            // A sign or point without digits is zero, as viewers read it, and does not refuse the operator.
            if (!seenDigit && simple) return 0D;

#if NET8_0_OR_GREATER
            if (simple && seenDigit && fractionDigits <= 22) {
                double magnitude = fractionDigits == 0 ? mantissa : mantissa / ExactPowersOfTen[fractionDigits];
                return negative ? -magnitude : magnitude;
            }
#else
            // Older runtimes parse every number with the general parser.
            _ = simple && seenDigit && negative && fractionDigits >= 0;
#endif
            bool parsed = _content.TryParseDouble(start, _index - start, out double value);
            return parsed && !double.IsNaN(value) && !double.IsInfinity(value)
                ? value
                : (double?)null;
        }

#if NET8_0_OR_GREATER
        private static readonly double[] ExactPowersOfTen = {
            1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11,
            1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19, 1e20, 1e21, 1e22
        };
#endif

        private byte[] ReadLiteralStringBytes() {
            int start = ScanLiteralString(out int length);
            return ParseLiteralBytes(start, length);
        }

        private void ReadLiteralString(PdfContentOperands target) {
            int start = ScanLiteralString(out int length);
            byte[] buffer = target.BeginString(length, out int offset);
            target.CommitString(offset, DecodeLiteralInto(start, length, buffer, offset));
        }

        private int ScanLiteralString(out int length) {
            TText content = _content;
            int contentEnd = content.Length;
            int index = _index + 1;
            int start = index;
            int depth = 1;
            bool escaped = false;
            while (index < contentEnd && depth > 0) {
                char current = content[index++];
                if (escaped) {
                    escaped = false;
                } else if (current == '\\') {
                    escaped = true;
                } else if (current == '(') {
                    depth++;
                } else if (current == ')') {
                    depth--;
                }
            }

            _index = index;
            if (depth != 0 || escaped) _hasInvalidOperand = true;

            int end = _index - (depth == 0 || escaped ? 1 : 0);
            length = end - start;
            return start;
        }

        private byte[] ReadHexStringBytes() {
            int start = ScanHexString(out int length);
            return DecodeHexBytes(start, length);
        }

        private void ReadHexString(PdfContentOperands target) {
            int start = ScanHexString(out int length);
            byte[] buffer = target.BeginString((length + 1) / 2, out int offset);
            target.CommitString(offset, DecodeHexInto(start, length, buffer, offset));
        }

        private int ScanHexString(out int length) {
            TText content = _content;
            int start = _index + 1;
            int end = start;
            while (end < content.Length && content[end] != '>') end++;

            length = end - start;
            if (end < content.Length) {
                end++;
            } else {
                _hasInvalidOperand = true;
            }
            _index = end;

            return start;
        }

        // Same decoding as PdfStringParser.ParseLiteralToBytes over the reader's content.
        private byte[] ParseLiteralBytes(int start, int length) {
            if (length == 0) return Array.Empty<byte>();
            var bytes = new byte[length];
            int count = DecodeLiteralInto(start, length, bytes, 0);
            if (count == bytes.Length) return bytes;
            var result = new byte[count];
            Buffer.BlockCopy(bytes, 0, result, 0, count);
            return result;
        }

        // Escapes only remove characters, so the decoded bytes never exceed the source length.
        private int DecodeLiteralInto(int start, int length, byte[] bytes, int offset) {
            int count = offset;
            int end = start + length;
            for (int i = start; i < end; i++) {
                char c = _content[i];
                if (c == '\\') {
                    if (i + 1 >= end) break;
                    char n = _content[++i];
                    switch (n) {
                        case 'n': bytes[count++] = (byte)'\n'; break;
                        case 'r': bytes[count++] = (byte)'\r'; break;
                        case 't': bytes[count++] = (byte)'\t'; break;
                        case 'b': bytes[count++] = (byte)'\b'; break;
                        case 'f': bytes[count++] = (byte)'\f'; break;
                        case '\\': bytes[count++] = (byte)'\\'; break;
                        case '(': bytes[count++] = (byte)'('; break;
                        case ')': bytes[count++] = (byte)')'; break;
                        case '\n': break;
                        case '\r':
                            if (i + 1 < end && _content[i + 1] == '\n') i++;
                            break;
                        default:
                            if (IsOctalDigit(n)) {
                                int v = n - '0';
                                for (int k = 0; k < 2 && i + 1 < end && IsOctalDigit(_content[i + 1]); k++) {
                                    v = (v << 3) + (_content[++i] - '0');
                                }
                                bytes[count++] = (byte)(v & 0xFF);
                            } else {
                                bytes[count++] = (byte)(n & 0xFF);
                            }
                            break;
                    }
                } else {
                    bytes[count++] = (byte)(c & 0xFF);
                }
            }

            return count - offset;
        }

        private static bool IsOctalDigit(char c) => c >= '0' && c <= '7';

        // Same decoding as PdfTextString.DecodeHexBytes over the reader's content.
        private byte[] DecodeHexBytes(int start, int length) {
            int end = start + length;
            int nibbleCount = 0;
            for (int i = start; i < end; i++) {
                if (TryHexNibble(_content[i], out _)) nibbleCount++;
            }

            if (nibbleCount == 0) return Array.Empty<byte>();
            var bytes = new byte[(nibbleCount + 1) / 2];
            int highNibble = -1;
            int byteIndex = 0;
            for (int i = start; i < end; i++) {
                char ch = _content[i];
                if (char.IsWhiteSpace(ch)) continue;
                // Viewers skip stray characters in hex strings instead of failing the content stream.
                if (!TryHexNibble(ch, out int nibble)) continue;
                if (highNibble < 0) {
                    highNibble = nibble;
                } else {
                    bytes[byteIndex++] = (byte)((highNibble << 4) | nibble);
                    highNibble = -1;
                }
            }

            if (highNibble >= 0) bytes[byteIndex] = (byte)(highNibble << 4);
            return bytes;
        }

        // One pass of DecodeHexBytes with the same handling of invalid characters.
        private int DecodeHexInto(int start, int length, byte[] bytes, int offset) {
            TText content = _content;
            int end = start + length;
            int highNibble = -1;
            int byteIndex = offset;
            int first = start;
            // Nearly every string is only pairs of digits. The loop below takes over at the first character that is not.
            for (; first + 1 < end; first += 2) {
                if (!TryHexNibble(content[first], out int high) || !TryHexNibble(content[first + 1], out int low)) break;
                bytes[byteIndex++] = (byte)((high << 4) | low);
            }
            for (int i = first; i < end; i++) {
                char ch = _content[i];
                if (char.IsWhiteSpace(ch)) continue;
                // Viewers skip stray characters in hex strings instead of failing the content stream.
                if (!TryHexNibble(ch, out int nibble)) continue;
                if (highNibble < 0) {
                    highNibble = nibble;
                } else {
                    bytes[byteIndex++] = (byte)((highNibble << 4) | nibble);
                    highNibble = -1;
                }
            }

            if (highNibble >= 0) bytes[byteIndex++] = (byte)(highNibble << 4);
            return byteIndex - offset;
        }

        private static bool TryHexNibble(char c, out int nibble) {
            nibble = c - '0';
            if ((uint)nibble <= 9) return true;
            // The lower-case letters differ from the upper-case ones by a single bit.
            nibble = (c | 0x20) - 'a' + 10;
            if ((uint)(nibble - 10) <= 5) return true;
            nibble = 0;
            return false;
        }

        private bool EqualsAt(int start, string value) {
            for (int index = 0; index < value.Length; index++) {
                if (_content[start + index] != value[index]) return false;
            }
            return true;
        }

        private void ClearOperands() {
            _operands.Clear();
            for (int index = 0; index < _borrowedArrayCount; index++) {
                _borrowedArrays![index].Clear();
            }
            _borrowedArrayCount = 0;
        }

        private object ReadArray(int nestingDepth, bool borrowMixedResult = false) {
            _index++;
            // Each nesting level collects into its own reusable typed list; the result is sized exactly.
            if (_arrayScratch == null || _arrayScratch.Length <= nestingDepth) {
                Array.Resize(ref _arrayScratch, Math.Max(4, nestingDepth + 1));
            }
            PdfContentOperands values = _arrayScratch[nestingDepth] ??= new PdfContentOperands();
            values.Clear();
            bool terminated = false;
            while (_index < _content.Length) {
                SkipWhitespaceAndComments();
                if (_index >= _content.Length) {
                    break;
                }

                if (_content[_index] == ']') {
                    _index++;
                    terminated = true;
                    break;
                }

                if (!TryReadOperand(nestingDepth, values)) {
                    string token = ReadOperator(out _);
                    if (string.Equals(token, "true", StringComparison.Ordinal)) {
                        values.AddObject(true);
                        CountOperand();
                    } else if (string.Equals(token, "false", StringComparison.Ordinal)) {
                        values.AddObject(false);
                        CountOperand();
                    } else if (string.Equals(token, "R", StringComparison.Ordinal) &&
                        values.Count >= 2 &&
                        TryReadReferencePart(values, values.Count - 2, out int objectNumber) &&
                        TryReadReferencePart(values, values.Count - 1, out int generation)) {
                        values.RemoveLast();
                        values.RemoveLast();
                        values.AddObject(new PdfReference(objectNumber, generation));
                    } else if (token.Length == 0) {
                        _index++;
                    }
                }
            }
            if (!terminated) _hasInvalidOperand = true;

            object result;
            if (values.AllNumbers()) {
                result = values.ToNumberArray();
            } else if (borrowMixedResult) {
                _borrowedArrays ??= new List<PdfContentOperands>();
                if (_borrowedArrayCount == _borrowedArrays.Count) _borrowedArrays.Add(new PdfContentOperands(values.Count));
                PdfContentOperands borrowed = _borrowedArrays[_borrowedArrayCount++];
                borrowed.CopyFrom(values);
                result = borrowed;
            } else {
                result = values.ToList();
            }
            values.Clear();
            return result;
        }

        private static bool TryReadReferencePart(PdfContentOperands values, int index, out int result) {
            result = 0;
            if (!values.TryGetNumber(index, out double number) ||
                number < 0D ||
                number > int.MaxValue ||
                number != Math.Truncate(number)) {
                return false;
            }

            result = (int)number;
            return true;
        }

        private PdfContentDictionary ReadDictionary(int nestingDepth) {
            int dictionaryStart = _index;
            _index += 2;
            var dictionary = new PdfContentDictionary();
            bool terminated = false;
            while (_index < _content.Length) {
                SkipWhitespaceAndComments();
                if (IsAt(">>")) {
                    _index += 2;
                    terminated = true;
                    break;
                }

                if (_index >= _content.Length) {
                    break;
                }

                if (_content[_index] != '/') {
                    SkipOneValue(nestingDepth);
                    continue;
                }

                string key = ReadName();
                CountOperand();
                SkipWhitespaceAndComments();
                if (TryReadValue(nestingDepth, out object? value)) {
                    if (value is not null) {
                        dictionary.Set(key, value);
                    }
                } else {
                    string token = ReadOperator(out _);
                    if (string.Equals(token, "true", StringComparison.Ordinal)) {
                        dictionary.Set(key, true);
                        CountOperand();
                    } else if (string.Equals(token, "false", StringComparison.Ordinal)) {
                        dictionary.Set(key, false);
                        CountOperand();
                    }
                }
            }
            if (!terminated) _hasInvalidOperand = true;

            dictionary.SetOptionalContentSource(_content.Source, dictionaryStart, Math.Max(0, _index - dictionaryStart));
            return dictionary;
        }

        private void SkipOneValue(int nestingDepth = 0) {
            if (TryReadValue(nestingDepth, out _)) {
                return;
            }

            string token = ReadOperator(out _);
            if (token.Length == 0 && _index < _content.Length) {
                _index++;
            }
        }

        private string ReadOperator(out OperatorEffect effect) {
            effect = OperatorEffect.None;
            if (_index >= _content.Length) {
                return string.Empty;
            }

            int start = _index++;
            char first = _content[start];
            if (first == '\'' || first == '"') {
                return first == '\'' ? "'" : "\"";
            }

            TText content = _content;
            int end = content.Length;
            int index = _index;
            while (index < end && !IsDelimiter(content[index])) index++;
            _index = index;

            int length = index - start;
            if (!TryGetOperatorKey(content, start, length, out int key) || !TryGetKnownOperator(key, out KnownOperator known))
                return content.Substring(start, length);
            effect = known.Effect;
            return known.Name!;
        }

        private PdfContentInlineImage? ReadInlineImage() {
            var dictionary = new PdfDictionary();
            while (_index < _content.Length) {
                SkipWhitespaceAndComments();
                if (_index >= _content.Length) {
                    return null;
                }

                if (IsOperatorAt("ID")) {
                    _index += 2;
                    break;
                }

                if (_content[_index] != '/') {
                    SkipOneValue();
                    continue;
                }

                string key = NormalizeInlineImageKey(ReadName());
                CountOperand();
                SkipWhitespaceAndComments();
                if (TryReadInlineImageValue(key, out PdfObject? value) && value is not null) {
                    dictionary.Items[key] = value;
                }
            }

            if (_index < _content.Length && _content[_index] == '\r') {
                _index += _index + 1 < _content.Length && _content[_index + 1] == '\n' ? 2 : 1;
            } else if (_index < _content.Length && IsWhiteSpace(_content[_index])) {
                _index++;
            }

            int dataStart = _index;
            bool hasRawLength = TryGetRawInlineImageLength(dictionary, out int rawLength);
            int dataLength = hasRawLength
                ? rawLength
                : PdfInlineImageDataScanner.FindLength(_content, dataStart);
            if (dataLength < 0 || dataStart + dataLength > _content.Length) {
                _index = _content.Length;
                return null;
            }

            byte[] data = ReadBytes(dataStart, dataLength);
            _index = dataStart + dataLength;
            SkipWhitespaceAndComments();
            if (IsOperatorAt("EI")) {
                _index += 2;
            } else if (hasRawLength && !_hasNoInlineImageEnd && PdfInlineImageDataScanner.FindLength(_content, _index) is >= 0 and int excess) {
                // More data than the image uses.
                _index += excess;
                SkipWhitespaceAndComments();
                _index += 2;
            } else {
                // The search reached the end of the content, so it need not run again for the images that follow.
                _hasNoInlineImageEnd |= hasRawLength;
                _hasInvalidOperand = true;
            }

            return new PdfContentInlineImage(dictionary, data);
        }

        private bool TryReadInlineImageValue(string key, out PdfObject? value) {
            value = null;
            if (_index >= _content.Length) {
                return false;
            }

            char current = _content[_index];
            if (current == '/') {
                value = new PdfName(NormalizeInlineImageName(ReadName(), key));
                CountOperand();
                return true;
            }

            if (IsNumberStart(current)) {
                double? number = ReadNumber();
                if (number.HasValue) {
                    value = new PdfNumber(number.Value);
                } else {
                    _hasInvalidOperand = true;
                }

                CountOperand();
                return true;
            }

            if (current == '[') {
                object arrayValue = ReadArray(EnsureNestingBudget(0));
                var array = new PdfArray();
                IEnumerable<object> items = arrayValue is double[] numbers
                    ? numbers.Cast<object>()
                    : (IEnumerable<object>)arrayValue;
                foreach (object item in items) {
                    PdfObject? converted = ConvertToPdfObject(item, key);
                    if (converted is not null) {
                        array.Items.Add(converted);
                    }
                }

                value = array;
                CountOperand();
                return true;
            }

            if (current == '<') {
                if (_index + 1 < _content.Length && _content[_index + 1] == '<') {
                    PdfContentDictionary contentDictionary = ReadDictionary(EnsureNestingBudget(0));
                    value = ConvertDictionary(contentDictionary);
                } else {
                    value = new PdfStringObj(ReadHexStringBytes());
                }

                CountOperand();
                return true;
            }

            string token = ReadOperator(out _);
            if (string.Equals(token, "true", StringComparison.Ordinal)) {
                value = new PdfBoolean(true);
                CountOperand();
                return true;
            }

            if (string.Equals(token, "false", StringComparison.Ordinal)) {
                value = new PdfBoolean(false);
                CountOperand();
                return true;
            }

            return false;
        }

        private void CountOperand() {
            int observedCount = ++_operandCount;
            if (observedCount > _maxOperands) {
                throw PdfReadLimit.Exceeded(
                    nameof(PdfReadLimits.MaxContentOperands),
                    _maxOperands,
                    observedCount);
            }
        }

        private int EnsureNestingBudget(int currentDepth) {
            int observedDepth = currentDepth + 1;
            if (observedDepth > _maxNestingDepth) {
                throw PdfReadLimit.Exceeded(
                    nameof(PdfReadLimits.MaxContentNestingDepth),
                    _maxNestingDepth,
                    observedDepth);
            }

            return observedDepth;
        }

        private static PdfDictionary ConvertDictionary(PdfContentDictionary contentDictionary) {
            var dictionary = new PdfDictionary();
            foreach (KeyValuePair<string, object> item in contentDictionary.Items) {
                PdfObject? value = ConvertToPdfObject(item.Value);
                if (value is not null) {
                    dictionary.Items[item.Key] = value;
                }
            }

            return dictionary;
        }

        private static PdfObject? ConvertToPdfObject(object value, string? ownerKey = null) {
            if (value is PdfObject pdfObject) {
                return pdfObject;
            }

            if (value is double number) {
                return new PdfNumber(number);
            }

            if (value is string name) {
                return new PdfName(NormalizeInlineImageName(name, ownerKey));
            }

            if (value is bool boolean) {
                return new PdfBoolean(boolean);
            }

            if (value is byte[] bytes) {
                return new PdfStringObj(bytes);
            }

            if (value is PdfContentDictionary dictionary) {
                return ConvertDictionary(dictionary);
            }

            if (value is double[] numbers) {
                var array = new PdfArray();
                foreach (double item in numbers) {
                    array.Items.Add(new PdfNumber(item));
                }

                return array;
            }

            if (value is List<object> values) {
                var array = new PdfArray();
                foreach (object item in values) {
                    PdfObject? converted = ConvertToPdfObject(item, ownerKey);
                    if (converted is not null) {
                        array.Items.Add(converted);
                    }
                }

                return array;
            }

            return null;
        }

        private bool TryGetRawInlineImageLength(PdfDictionary dictionary, out int length) {
            length = 0;
            if (dictionary.Items.ContainsKey("Filter")) {
                return false;
            }

            int width = ReadPositiveInteger(dictionary, "Width");
            int height = ReadPositiveInteger(dictionary, "Height");
            if (width <= 0 || height <= 0) {
                return false;
            }

            int bitsPerComponent = ReadPositiveInteger(dictionary, "BitsPerComponent");
            bool imageMask = dictionary.Items.TryGetValue("ImageMask", out PdfObject? maskObject) &&
                maskObject is PdfBoolean mask &&
                mask.Value;
            if (imageMask && bitsPerComponent == 0) {
                bitsPerComponent = 1;
            }

            int components = imageMask ? 1 : GetInlineImageComponentCount(dictionary);
            if (bitsPerComponent <= 0 || components <= 0) {
                return false;
            }

            long rowBytes = (((long)width * components * bitsPerComponent) + 7L) / 8L;
            long byteCount = rowBytes * height;
            if (byteCount <= 0L || byteCount > int.MaxValue) {
                return false;
            }

            length = (int)byteCount;
            return true;
        }

        private int GetInlineImageComponentCount(PdfDictionary dictionary) {
            if (!dictionary.Items.TryGetValue("ColorSpace", out PdfObject? value)) {
                return 1;
            }
            if (value is PdfArray array) {
                return GetInlineImageArrayComponentCount(array);
            }
            if (value is not PdfName name) {
                return 0;
            }
            string colorSpace = name.Name;
            switch (colorSpace) {
                case "DeviceRGB":
                    return 3;
                case "DeviceCMYK":
                    return 4;
                default:
                    return _inlineImageComponentCount == null
                        ? 1
                        : Math.Max(0, _inlineImageComponentCount(colorSpace));
            }
        }

        private int GetInlineImageArrayComponentCount(PdfArray array) {
            if (array.Items.Count == 0 || array.Items[0] is not PdfName kind) {
                return 0;
            }

            switch (kind.Name) {
                case "DeviceGray":
                case "CalGray":
                case "Indexed":
                case "Separation":
                    return 1;
                case "DeviceRGB":
                case "CalRGB":
                case "Lab":
                    return 3;
                case "DeviceCMYK":
                    return 4;
                case "DeviceN":
                case "NChannel":
                    return array.Items.Count > 1 && array.Items[1] is PdfArray colorants && colorants.Items.Count > 0
                        ? colorants.Items.Count
                        : 0;
                default:
                    return Math.Max(0, _inlineImageArrayComponentCount?.Invoke(array) ?? 0);
            }
        }
        private static int ReadPositiveInteger(PdfDictionary dictionary, string key) =>
            dictionary.Items.TryGetValue(key, out PdfObject? value) &&
            value is PdfNumber number &&
            number.Value > 0D &&
            number.Value <= int.MaxValue
                ? (int)number.Value
                : 0;

        private byte[] ReadBytes(int start, int length) {
            var bytes = new byte[length];
            for (int i = 0; i < length; i++) {
                bytes[i] = (byte)_content[start + i];
            }

            return bytes;
        }

        private void SkipWhitespaceAndComments() {
            TText content = _content;
            int length = content.Length;
            int index = _index;
            while (index < length) {
                char current = content[index];
                if (IsWhiteSpace(current)) {
                    index++;
                    continue;
                }

                if (current != '%') break;
                while (index < length && content[index] is not ('\r' or '\n')) index++;
                if (index == length) _hasOpenTrailingComment = true;
            }
            _index = index;
        }

        private bool IsOperatorAt(string value) =>
            IsAt(value) &&
            (_index == 0 || IsDelimiter(_content[_index - 1])) &&
            (_index + value.Length >= _content.Length || IsDelimiter(_content[_index + value.Length]));

        private bool IsAt(string value) =>
            _index + value.Length <= _content.Length &&
            EqualsAt(_index, value);

        private static bool IsNumberStart(char value) =>
            value == '-' || value == '+' || value == '.' || char.IsDigit(value);

        private static bool CanDispatchWithInvalidOperands(string value) {
            switch (value) {
                case "q":
                case "Q":
                case "h":
                case "W":
                case "W*":
                case "S":
                case "s":
                case "f":
                case "F":
                case "f*":
                case "B":
                case "B*":
                case "b":
                case "b*":
                case "n":
                case "BT":
                case "ET":
                case "w":
                case "J":
                case "j":
                case "Tc":
                case "Tw":
                case "Tz":
                case "TL":
                case "Tf":
                case "Tr":
                case "Ts":
                case "Td":
                case "TD":
                case "Tm":
                case "T*":
                case "d0":
                case "d1":
                case "BMC":
                case "BDC":
                case "EMC":
                case "BX":
                case "EX":
                case "BI":
                    return true;
                default:
                    return false;
            }
        }

        private static bool IsDelimiter(char value) =>
            value < 256 ? Delimiters[value] : char.IsWhiteSpace(value);

        private static string NormalizeInlineImageKey(string key) {
            switch (key) {
                case "W": return "Width";
                case "H": return "Height";
                case "BPC": return "BitsPerComponent";
                case "CS": return "ColorSpace";
                case "F": return "Filter";
                case "D": return "Decode";
                case "DP": return "DecodeParms";
                case "IM": return "ImageMask";
                default: return key;
            }
        }

        private static string NormalizeInlineImageName(string name, string? ownerKey) {
            if (string.Equals(ownerKey, "ColorSpace", StringComparison.Ordinal)) {
                switch (name) {
                    case "G": return "DeviceGray";
                    case "RGB": return "DeviceRGB";
                    case "CMYK": return "DeviceCMYK";
                    case "I": return "Indexed";
                }
            }

            if (string.Equals(ownerKey, "Filter", StringComparison.Ordinal)) {
                switch (name) {
                    case "Fl": return "FlateDecode";
                    case "AHx": return "ASCIIHexDecode";
                    case "A85": return "ASCII85Decode";
                    case "RL": return "RunLengthDecode";
                    case "DCT": return "DCTDecode";
                }
            }

            return name;
        }
    }
}

internal readonly struct PdfContentOperation {
    internal PdfContentOperation(
        string name,
        IReadOnlyList<object> operands,
        int operatorOffset,
        PdfContentInlineImage? inlineImage,
        bool hasInvalidOperands) {
        Name = name;
        Operands = operands;
        OperatorOffset = operatorOffset;
        InlineImage = inlineImage;
        HasInvalidOperands = hasInvalidOperands;
    }

    internal string Name { get; }
    internal IReadOnlyList<object> Operands { get; }
    internal int OperatorOffset { get; }
    internal PdfContentInlineImage? InlineImage { get; }
    internal bool HasInvalidOperands { get; }
}

internal sealed class PdfContentDictionary {
    // Inline dictionaries in content streams, mostly marked-content properties, usually hold one to three entries.
    // Entries stay in insertion order in one array and are found by a linear scan; larger dictionaries add a key
    // index so lookups stay constant time.
    private const int IndexThreshold = 8;

    private KeyValuePair<string, object>[] _entries = Array.Empty<KeyValuePair<string, object>>();
    private int _count;
    private Dictionary<string, int>? _index;
    private object? _optionalContentSource;
    private int _optionalContentStart;
    private int _optionalContentLength;
    private PdfInlineOptionalContentReferences? _optionalContentReferences;

    internal PdfContentDictionaryItems Items => new PdfContentDictionaryItems(this);

    internal int Count => _count;

    internal KeyValuePair<string, object> EntryAt(int position) => _entries[position];

    internal int IndexOf(string key) {
        if (_index is not null) return _index.TryGetValue(key, out int position) ? position : -1;
        for (int position = 0; position < _count; position++) {
            if (string.Equals(_entries[position].Key, key, StringComparison.Ordinal)) return position;
        }
        return -1;
    }

    /// <summary>Adds or replaces an entry; a replaced entry keeps its position, as a dictionary would.</summary>
    internal void Set(string key, object value) {
        int existing = IndexOf(key);
        if (existing >= 0) {
            _entries[existing] = new KeyValuePair<string, object>(key, value);
            return;
        }
        if (_count == _entries.Length) Array.Resize(ref _entries, _count == 0 ? 2 : _count * 2);
        _entries[_count] = new KeyValuePair<string, object>(key, value);
        _count++;
        if (_index is not null) {
            _index[key] = _count - 1;
        } else if (_count > IndexThreshold) {
            _index = new Dictionary<string, int>(_count, StringComparer.Ordinal);
            for (int position = 0; position < _count; position++) _index[_entries[position].Key] = position;
        }
    }

    // Only /OC marked content reads these references, so the dictionary text is scanned on first use.
    internal PdfInlineOptionalContentReferences? OptionalContentReferences {
        get {
            if (_optionalContentReferences is null && _optionalContentSource is not null) {
                _optionalContentReferences = _optionalContentSource is string text
                    ? PdfInlineOptionalContentReferenceParser.Parse(text, _optionalContentStart, _optionalContentLength)
                    // The parser reads only inside the dictionary window, so byte content passes that slice.
                    : PdfInlineOptionalContentReferenceParser.Parse(
                        PdfEncoding.Latin1GetString((byte[])_optionalContentSource, _optionalContentStart, _optionalContentLength),
                        0,
                        _optionalContentLength);
            }
            return _optionalContentReferences;
        }
    }

    internal void SetOptionalContentSource(object source, int start, int length) {
        _optionalContentSource = source;
        _optionalContentStart = start;
        _optionalContentLength = length;
        _optionalContentReferences = null;
    }
}

/// <summary>Read view over a <see cref="PdfContentDictionary"/> with the dictionary members its readers use.</summary>
internal readonly struct PdfContentDictionaryItems : IEnumerable<KeyValuePair<string, object>> {
    private readonly PdfContentDictionary _owner;

    internal PdfContentDictionaryItems(PdfContentDictionary owner) => _owner = owner;

    public int Count => _owner.Count;

    public object this[string key] {
        get {
            int position = _owner.IndexOf(key);
            if (position < 0) throw new KeyNotFoundException($"The key '{key}' was not present in the dictionary.");
            return _owner.EntryAt(position).Value;
        }
    }

    public bool ContainsKey(string key) => _owner.IndexOf(key) >= 0;

    public bool TryGetValue(string key, out object? value) {
        int position = _owner.IndexOf(key);
        value = position >= 0 ? _owner.EntryAt(position).Value : null;
        return position >= 0;
    }

    public IEnumerable<string> Keys {
        get {
            PdfContentDictionary owner = _owner;
            for (int position = 0; position < owner.Count; position++) yield return owner.EntryAt(position).Key;
        }
    }

    public IEnumerable<object> Values {
        get {
            PdfContentDictionary owner = _owner;
            for (int position = 0; position < owner.Count; position++) yield return owner.EntryAt(position).Value;
        }
    }

    public Enumerator GetEnumerator() => new Enumerator(_owner);

    IEnumerator<KeyValuePair<string, object>> IEnumerable<KeyValuePair<string, object>>.GetEnumerator() => GetEnumerator();

    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

    internal struct Enumerator : IEnumerator<KeyValuePair<string, object>> {
        private readonly PdfContentDictionary _owner;
        private int _position;

        internal Enumerator(PdfContentDictionary owner) {
            _owner = owner;
            _position = -1;
        }

        public KeyValuePair<string, object> Current => _owner.EntryAt(_position);

        object System.Collections.IEnumerator.Current => Current;

        public bool MoveNext() => ++_position < _owner.Count;

        public void Reset() => _position = -1;

        public void Dispose() {
        }
    }
}

internal sealed class PdfContentInlineImage {
    internal PdfContentInlineImage(PdfDictionary dictionary, byte[] data) {
        Dictionary = dictionary;
        Data = data;
    }

    internal PdfDictionary Dictionary { get; }
    internal byte[] Data { get; }
    /// <summary>The content offset just after the image, where the next operand or operator starts.</summary>
    internal int EndOffset { get; set; }
}
