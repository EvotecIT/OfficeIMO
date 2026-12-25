namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    // One run of emphasis markers found while reading an inline text. The nodes around it are collected
    // flat; runs are matched once the whole text is read, then the nodes between two matched runs move
    // into one formatting node.
    private struct InlineDelimiterRun {
        public char Marker;
        public int Start;
        public int Length;
        public bool CanOpen;
        public bool CanClose;
        // Number of nodes read before this run.
        public int NodeIndex;
        // Markers not used by a match yet. A run closes with its left markers and opens with its right ones.
        public int Remaining;
        public int ClosedLength;
        // The previous run that can still open, or -1.
        public int PreviousOpener;
        // Matches this run closes, innermost first, and matches it opens, outermost first.
        public int FirstClosing;
        public int LastClosing;
        public int FirstOpening;
    }

    private struct InlineDelimiterMatch {
        public int Length;
        public int OpenStart;
        public int CloseStart;
        public int NextClosing;
        public int NextOpening;
    }

    // The marker runs of one inline parse and their matches.
    private sealed class InlineDelimiterRuns {
        // Keeps nested link labels and the parents that wait for them from allocating.
        private const int PoolSize = 4;
        private const int MaximumRetainedRuns = 128;
        [ThreadStatic] private static InlineDelimiterRuns?[]? t_pool;

        // Below this opener no match exists for a closing run of the same marker, length class and
        // ability to open, so later runs of that kind do not search there again.
        private const int SearchFloorCount = 17;
        private readonly int[] _searchFloors = new int[SearchFloorCount];
        private InlineDelimiterRun[] _runs = new InlineDelimiterRun[8];
        private InlineDelimiterMatch[] _matches = new InlineDelimiterMatch[8];
        private int _count;
        private int _matchCount;

        internal static InlineDelimiterRuns Rent() {
            var pool = t_pool;
            if (pool != null) {
                for (int i = 0; i < pool.Length; i++) {
                    var pooled = pool[i];
                    if (pooled != null) {
                        pool[i] = null;
                        pooled._count = 0;
                        pooled._matchCount = 0;
                        return pooled;
                    }
                }
            }

            return new InlineDelimiterRuns();
        }

        internal void Return() {
            if (_runs.Length > MaximumRetainedRuns || _matches.Length > MaximumRetainedRuns) {
                return;
            }

            var pool = t_pool ??= new InlineDelimiterRuns?[PoolSize];
            for (int i = 0; i < pool.Length; i++) {
                if (pool[i] == null) {
                    pool[i] = this;
                    return;
                }
            }
        }

        internal void Add(char marker, int start, int length, bool canOpen, bool canClose, int nodeIndex) {
            if (_count == _runs.Length) {
                Array.Resize(ref _runs, _runs.Length * 2);
            }

            _runs[_count++] = new InlineDelimiterRun {
                Marker = marker,
                Start = start,
                Length = length,
                CanOpen = canOpen,
                CanClose = canClose,
                NodeIndex = nodeIndex,
                Remaining = length,
                PreviousOpener = -1,
                FirstClosing = -1,
                LastClosing = -1,
                FirstOpening = -1
            };
        }

        // Matches every closing run with the nearest run that can open it. Runs between the two are
        // dropped from the opener chain: formatting nodes nest and never cross.
        private void Match() {
            for (int i = 0; i < _searchFloors.Length; i++) {
                _searchFloors[i] = -1;
            }

            int lastOpener = -1;
            for (int index = 0; index < _count; index++) {
                ref InlineDelimiterRun closer = ref _runs[index];
                if (closer.CanClose) {
                    int floorIndex = GetSearchFloorIndex(closer);
                    int minimumLength = closer.Marker is '=' or '+' ? 2 : 1;
                    while (closer.Remaining >= minimumLength) {
                        int openerIndex = lastOpener;
                        int length = 0;
                        while (openerIndex > _searchFloors[floorIndex]
                            && (length = GetMatchLength(_runs[openerIndex], closer)) == 0) {
                            openerIndex = _runs[openerIndex].PreviousOpener;
                        }

                        if (length == 0) {
                            _searchFloors[floorIndex] = lastOpener;
                            break;
                        }

                        ref InlineDelimiterRun opener = ref _runs[openerIndex];
                        AddMatch(ref opener, ref closer, length);
                        lastOpener = opener.Remaining > 0 ? openerIndex : opener.PreviousOpener;
                    }
                }

                if (closer.CanOpen && closer.Remaining > 0) {
                    closer.PreviousOpener = lastOpener;
                    lastOpener = index;
                }
            }
        }

        private void AddMatch(ref InlineDelimiterRun opener, ref InlineDelimiterRun closer, int length) {
            if (_matchCount == _matches.Length) {
                Array.Resize(ref _matches, _matches.Length * 2);
            }

            int match = _matchCount++;
            opener.Remaining -= length;
            closer.Remaining -= length;
            _matches[match] = new InlineDelimiterMatch {
                Length = length,
                OpenStart = opener.Start + opener.ClosedLength + opener.Remaining,
                CloseStart = closer.Start + closer.ClosedLength,
                NextClosing = -1,
                NextOpening = opener.FirstOpening
            };
            opener.FirstOpening = match;
            closer.ClosedLength += length;
            if (closer.LastClosing < 0) {
                closer.FirstClosing = match;
            } else {
                _matches[closer.LastClosing].NextClosing = match;
            }

            closer.LastClosing = match;
        }

        // Number of markers a pair of runs uses, or 0 when the two do not match.
        private static int GetMatchLength(in InlineDelimiterRun opener, in InlineDelimiterRun closer) {
            if (opener.Marker != closer.Marker) {
                return 0;
            }

            switch (closer.Marker) {
                case '~':
                    // One-tilde and two-tilde runs match only their own length, and as a whole.
                    return opener.Remaining == closer.Remaining ? closer.Remaining : 0;
                case '=':
                case '+':
                    return opener.Remaining >= 2 && closer.Remaining >= 2 ? 2 : 0;
                case '^':
                    return 1;
                default:
                    // A run that can both open and close matches another only when their lengths do not add
                    // up to a multiple of three, unless both are such multiples: "*a**b*" keeps its "**".
                    if ((opener.CanClose || closer.CanOpen)
                        && (opener.Length + closer.Length) % 3 == 0
                        && closer.Length % 3 != 0) {
                        return 0;
                    }

                    return opener.Remaining >= 2 && closer.Remaining >= 2 ? 2 : 1;
            }
        }

        private static int GetSearchFloorIndex(in InlineDelimiterRun closer) {
            switch (closer.Marker) {
                case '*':
                    return closer.Length % 3 + (closer.CanOpen ? 3 : 0);
                case '_':
                    return 6 + closer.Length % 3 + (closer.CanOpen ? 3 : 0);
                case '~':
                    return closer.Length == 1 ? 12 : 13;
                case '=':
                    return 14;
                case '+':
                    return 15;
                default:
                    return 16;
            }
        }

        // Rebuilds the flat node list with the formatting nodes the matched runs describe. Markers no
        // match used stay as text.
        internal InlineSequence Build(InlineSequence flat, MarkdownLoadOptions options, MarkdownInlineSourceMap? sourceMap) {
            Match();
            Stack<InlineSequence>? open = null;
            var current = new InlineSequence(flat.NodeCount + _count) { AutoSpacing = false };
            int node = 0;
            for (int index = 0; index < _count; index++) {
                ref InlineDelimiterRun run = ref _runs[index];
                while (node < run.NodeIndex) {
                    current.AddRaw(flat.NodeAt(node++));
                }

                for (int match = run.FirstClosing; match >= 0; match = _matches[match].NextClosing) {
                    ref InlineDelimiterMatch pair = ref _matches[match];
                    MarkdownInline inline = CreateFormattingInline(run.Marker, pair.Length, current, options);
                    SetFormattingMarkerSpans(inline, sourceMap, run.Marker, pair.OpenStart, pair.Length, pair.CloseStart, pair.Length);
                    current = open!.Pop();
                    current.AddRaw((IMarkdownInline)inline);
                }

                if (run.Remaining > 0) {
                    var literal = new MarkdownTextRun(RepeatCharacter(run.Marker, run.Remaining));
                    MarkdownInlineSourceSpans.Set(literal, sourceMap?.GetSpan(run.Start + run.ClosedLength, run.Remaining));
                    current.AddRaw(literal);
                }

                for (int match = run.FirstOpening; match >= 0; match = _matches[match].NextOpening) {
                    (open ??= new Stack<InlineSequence>()).Push(current);
                    current = new InlineSequence(4) { AutoSpacing = false };
                }
            }

            while (node < flat.NodeCount) {
                current.AddRaw(flat.NodeAt(node++));
            }

            return current;
        }
    }

    private static MarkdownInline CreateFormattingInline(char marker, int length, InlineSequence content, MarkdownLoadOptions options) =>
        marker switch {
            '~' when length == 1 && !options.SingleTildeStrikethrough => new SubscriptSequenceInline(content),
            '~' => new StrikethroughSequenceInline(content),
            '=' => new HighlightSequenceInline(content),
            '+' => new InsertedSequenceInline(content),
            '^' => new SuperscriptSequenceInline(content),
            _ when length == 2 => new BoldSequenceInline(content),
            _ => new ItalicSequenceInline(content)
        };

    private static void SetFormattingMarkerSpans(
        MarkdownInline inline,
        MarkdownInlineSourceMap? sourceMap,
        char marker,
        int openingIndex,
        int openingLength,
        int closingIndex,
        int closingLength) {
        if (inline == null || sourceMap == null) {
            return;
        }

        MarkdownInlineSourceSpans.Set(
            inline,
            sourceMap.GetSpan(openingIndex, closingIndex + closingLength - openingIndex));
        MarkdownInlineMetadataSourceSpans.SetFormattingMarkers(
            inline,
            openingLength > 0 ? new string(marker, openingLength) : string.Empty,
            sourceMap.GetSpan(openingIndex, openingLength),
            closingLength > 0 ? new string(marker, closingLength) : string.Empty,
            sourceMap.GetSpan(closingIndex, closingLength));
    }

    // Escaped punctuation is consumed as text by the inline parser and cannot participate in lookahead runs.
    private static bool IsEscapedEmphasisMarker(string text, int start) {
        int backslashes = 0;
        for (int i = start - 1; i >= 0 && text[i] == '\\'; i--) backslashes++;
        return (backslashes & 1) != 0;
    }

    private static void GetDelimiterFlags(string text, int start, char marker, int runLen, bool cjkFriendlyEmphasis, out bool canOpen, out bool canClose) {
        canOpen = false;
        canClose = false;
        if (string.IsNullOrEmpty(text) || start < 0 || start >= text.Length || IsEscapedEmphasisMarker(text, start)) return;

        char prev = start > 0 ? text[start - 1] : '\0';
        int nextIndex = start + runLen;
        char next = nextIndex < text.Length ? text[nextIndex] : '\0';

        bool prevWs = prev == '\0' || char.IsWhiteSpace(prev);
        bool nextWs = next == '\0' || char.IsWhiteSpace(next);
        bool prevPunct = prev != '\0' && IsPunctuationOrSymbol(text, start - 1, before: true);
        bool nextPunct = next != '\0' && IsPunctuationOrSymbol(text, nextIndex, before: false);
        bool prevCjk = IsCjkFriendlyEmphasisCharacter(prev);
        bool nextCjk = IsCjkFriendlyEmphasisCharacter(next);

        bool leftFlanking = !nextWs && (!nextPunct || prevWs || prevPunct || (cjkFriendlyEmphasis && marker == '*' && (prevCjk || nextCjk)));
        bool rightFlanking = !prevWs && (!prevPunct || nextWs || nextPunct || (cjkFriendlyEmphasis && marker == '*' && (prevCjk || nextCjk)));

        if (marker == '~') {
            // Pragmatic GFM-like strike and Markdig emphasis-extra subscript both hug non-whitespace text.
            canOpen = !nextWs;
            canClose = !prevWs;
            return;
        }

        if (marker == '=') {
            // Pragmatic mark/highlight handling: "==" opens/closes when it hugs non-whitespace text.
            canOpen = runLen >= 2 && !nextWs;
            canClose = runLen >= 2 && !prevWs;
            return;
        }

        if (marker == '+') {
            // Markdig emphasis extras: "++" opens/closes inserted text when it hugs non-whitespace text.
            canOpen = runLen >= 2 && !nextWs;
            canClose = runLen >= 2 && !prevWs;
            return;
        }

        if (marker == '^') {
            // Markdig emphasis extras: "^" opens/closes superscript when it hugs non-whitespace text.
            canOpen = !nextWs;
            canClose = !prevWs;
            return;
        }

        if (marker == '*') {
            canOpen = leftFlanking;
            canClose = rightFlanking;
            return;
        }

        // '_' is more restrictive (avoid intraword emphasis like foo_bar_baz).
        if (marker == '_') {
            canOpen = leftFlanking && (!rightFlanking || prevPunct || prevWs);
            canClose = rightFlanking && (!leftFlanking || nextPunct || nextWs);
            return;
        }
    }

    // Emoji and other symbols outside the Basic Multilingual Plane are read as the surrogate pair they are.
    private static bool IsPunctuationOrSymbol(string text, int index, bool before) {
        char value = text[index];
        if (char.IsSurrogate(value)) {
            int high = before ? index - 1 : index;
            return high >= 0
                && high + 1 < text.Length
                && char.IsSurrogatePair(text[high], text[high + 1])
                && (char.IsPunctuation(text, high) || char.IsSymbol(text, high));
        }

        return char.IsPunctuation(value) || char.IsSymbol(value);
    }

    private static bool IsCjkFriendlyEmphasisCharacter(char c) =>
        c is >= '\u3000' and <= '\u303F'
            or >= '\u3040' and <= '\u30FF'
            or >= '\u31F0' and <= '\u31FF'
            or >= '\u3400' and <= '\u4DBF'
            or >= '\u4E00' and <= '\u9FFF'
            or >= '\uAC00' and <= '\uD7AF'
            or >= '\uFF00' and <= '\uFFEF';
}
