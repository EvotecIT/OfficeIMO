using System.Runtime.CompilerServices;

namespace OfficeIMO.Archives.Compression;

internal sealed partial class PpmdDecoder {
    private const int RootSymbols = 256, SingleColumns = 64;
    private const int VariantHSingleRows = 128, VariantISingleRows = 25;
    private const int VariantHEscapeRows = 25, VariantHEscapeColumns = 16, VariantIEscapeRows = 24, VariantIEscapeColumns = 32;
    private const int CountLimit = 124;
    // Set in every context record, so that no live record looks like a free block.
    private const int LiveRecord = 1;
    private const int EscapeEstimatorSize = 4;
    private const int RescaledFlag = 4, HighSymbolFlag = 8, HighSuffixFlag = 16;
    private static readonly byte[] QuantizerH = CreateQuantizer(3, 256), QuantizerI = CreateQuantizer(5, 260);
    private static readonly byte[] SuffixStep = CreateSuffixStep();
    private static readonly byte[] EscapeSeeds = { 25, 14, 9, 7, 5, 5, 4, 4, 4, 3, 3, 3, 2, 2, 2, 2 };
    private static readonly int[] SingleSeeds = { 15581, 7999, 22975, 18675, 25761, 23228, 26162, 24657 };
    private static readonly ushort[] SingleStartH = CreateSingleStart(VariantHSingleRows, row => row + 2);
    private static readonly ushort[] SingleStartI = CreateSingleStart(VariantISingleRows, row => FirstAbove(row) + 1);
    private static readonly EscapeEstimator[] EscapeStartH = CreateEscapeStart(VariantHEscapeRows, VariantHEscapeColumns, 4, row => 40 * row + 80);
    private static readonly EscapeEstimator[] EscapeStartI = CreateEscapeStart(VariantIEscapeRows, VariantIEscapeColumns, 7, row => 16 * (FirstAbove(row + 3) - 3) + 40);

    private readonly ushort[] _single;
    private readonly EscapeEstimator[] _escapes;
    private readonly byte[] _masked = new byte[RootSymbols];
    private readonly int[] _candidates = new int[RootSymbols];
    private byte _mask;
    private int _current, _top, _hit;
    private int _deficit;
    private int _lucky, _run, _runBase, _escapeSeed;
    private int _previousHigh;
    private byte _previous;

    private struct EscapeEstimator {
        internal ushort Sum;
        internal byte Shift, Left;
    }

    /// <summary>Maps numbers to rows: single values below <paramref name="start"/>, then runs of 1, 2, 3 and so on.</summary>
    private static byte[] CreateQuantizer(int start, int length) {
        var rows = new byte[length];
        for (int i = 0, row = 0, left = 1, run = 1; i < length; i++) {
            rows[i] = (byte)row;
            if (--left > 0) continue;
            left = ++row <= start ? 1 : ++run;
        }
        return rows;
    }

    private static int FirstAbove(int row) {
        int index = 0;
        while (QuantizerI[index] <= row) index++;
        return index;
    }

    private static byte[] CreateSuffixStep() {
        var steps = new byte[RootSymbols];
        for (int symbols = 2; symbols <= steps.Length; symbols++) steps[symbols - 1] = (byte)(symbols == 2 ? 2 : symbols < 12 ? 4 : 6);
        return steps;
    }

    private static ushort[] CreateSingleStart(int rows, Func<int, int> divisor) {
        var cells = new ushort[rows * SingleColumns];
        for (int i = 0; i < cells.Length; i++) cells[i] = (ushort)(16384 - SingleSeeds[i % 8] / divisor(i / SingleColumns));
        return cells;
    }

    private static EscapeEstimator[] CreateEscapeStart(int rows, int columns, byte left, Func<int, int> sum) {
        var cells = new EscapeEstimator[rows * columns];
        for (int i = 0; i < cells.Length; i++) cells[i] = new EscapeEstimator { Sum = (ushort)sum(i / columns), Shift = 3, Left = left };
        return cells;
    }

    private static int High(int symbol) => symbol >= 64 ? 1 : 0;

    private int Symbols(int context) => _nodes[context].Symbol + 1;

    private void Restart() {
        // A small model fills up often, so every new start counts as work.
        _budget.Charge(0, (NodesPerUnit + RootSymbols) * NodeSize + _single.Length * sizeof(ushort) + _escapes.Length * EscapeEstimatorSize);
        ResetArena();
        Node[] nodes = _nodes;
        int root = _gapHigh -= NodesPerUnit, entries = _gapLow;
        _gapLow += RootSymbols;
        nodes[root] = new Node { Symbol = RootSymbols - 1, Count = LiveRecord };
        nodes[root + 1] = new Node { Total = RootSymbols + 1, Link = entries };
        for (int i = 0; i < RootSymbols; i++) nodes[entries + i] = new Node { Symbol = (byte)i, Count = 1 };
        _current = _top = root;
        _deficit = _order;
        _runBase = _run = -Math.Min(_order, 12) - 1;
        _lucky = 0;
        (_variantI ? SingleStartI : SingleStartH).CopyTo(_single, 0);
        (_variantI ? EscapeStartI : EscapeStartH).CopyTo(_escapes, 0);
    }

    /// <summary>Decodes the next symbol and updates the model. Returns <see cref="EndMark"/> once the root is escaped.</summary>
    private int DecodeSymbol() {
        if (_partial && (_gapHigh - _gapLow < _symbolReserve || _textEnd / NodeSize + 2 >= _unitsStart)) GrowArena();
        _current = _top;
        bool found = _nodes[_current].Symbol != 0 ? DecodeInSeveral() : DecodeInSingle();
        if (!found) {
            if (!DecodeAfterEscape()) return EndMark;
        } else if (_deficit == 0) {
            int next = _nodes[_hit].Link;
            if (next >= _unitsStart) {
                _top = next;
                return _previous;
            }
        }
        byte symbol = _previous;
        if (_variantI) GrowModelI(symbol);
        else GrowModelH(symbol);
        return symbol;
    }

    private bool DecodeInSeveral() {
        Node[] nodes = _nodes;
        ref Node body = ref nodes[_current + 1];
        int stored = body.Total, first = body.Link;
        uint total = Share((uint)stored);
        ref Node entry = ref nodes[first];
        int count = entry.Count;
        if (_code < unchecked((uint)count * _range)) {
            _range *= (uint)count;
            Refill();
            _lucky = 2 * count > stored || _variantI && 2 * count == stored ? 1 : 0;
            _run += _lucky;
            _previous = entry.Symbol;
            _hit = first;
        } else {
            uint position = _code / _range;
            if (position >= total) throw Damaged();
            int end = first + nodes[_current].Symbol, index = first;
            uint start = (uint)count;
            while (true) {
                if (index == end) return EscapeSeveral(first, end, start, total);
                count = nodes[++index].Count;
                if (position < start + (uint)count) break;
                start += (uint)count;
            }
            Take(start, (uint)count);
            _lucky = 0;
            entry = ref nodes[index];
            _previous = entry.Symbol;
            _hit = index;
            if (count + 4 > nodes[index - 1].Count) {
                (nodes[index - 1], entry) = (entry, nodes[index - 1]);
                entry = ref nodes[--_hit];
            }
        }
        body.Total += 4;
        entry.Count = (byte)(count + 4);
        if (count + 4 > CountLimit) Rescale();
        return true;
    }

    private bool EscapeSeveral(int first, int end, uint start, uint total) {
        Take(start, total - start);
        _lucky = 0;
        _previousHigh = 8 * High(_previous);
        ClearMask();
        for (int i = first; i <= end; i++) _masked[_nodes[i].Symbol] = _mask;
        return false;
    }

    private bool DecodeInSingle() {
        ref Node header = ref _nodes[_current];
        ref Node entry = ref _nodes[_current + 1];
        int column = _lucky + SuffixStep[_nodes[header.Link].Symbol] + (_run < 0 ? 32 : 0), row;
        if (_variantI) {
            row = QuantizerI[entry.Count - 1];
            column += header.Count & ~LiveRecord;
        } else {
            _previousHigh = 8 * High(_previous);
            row = entry.Count - 1;
            column += _previousHigh + 16 * High(entry.Symbol);
        }
        ref ushort cell = ref _single[row * SingleColumns + column];
        int chance = cell, step = (chance + 32) >> 7;
        uint split = (_range >> 14) * (uint)chance;
        if (_code < split) {
            _range = split;
            Refill();
            cell = (ushort)(chance - step + 128);
            _lucky = 1;
            _run++;
            if (entry.Count < (_variantI ? 196 : 128)) entry.Count++;
            _previous = entry.Symbol;
            _hit = _current + 1;
            return true;
        }
        _code -= split;
        if (_carryless) {
            _low = unchecked(_low + split);
            _range &= ~0x3fffu;
        }
        _range -= split;
        Refill();
        cell = (ushort)(chance - step);
        _escapeSeed = EscapeSeeds[(chance - step) >> 10];
        _lucky = 0;
        ClearMask();
        _masked[entry.Symbol] = _mask;
        return false;
    }

    private void ClearMask() {
        if (++_mask != 0) return;
        Array.Clear(_masked, 0, _masked.Length);
        _mask = 1;
    }

    private bool DecodeAfterEscape() {
        Node[] nodes = _nodes;
        byte[] masked = _masked;
        int[] found = _candidates;
        while (true) {
            int escaped = nodes[_current].Symbol;
            do {
                _deficit++;
                _current = nodes[_current].Link;
                if (_current == 0) return false;
            } while (nodes[_current].Symbol == escaped);

            int symbols = Symbols(_current);
            // Only damaged data can escape into a context with one symbol, because shorter contexts hold every longer one's symbols.
            if (symbols == 1) throw Damaged();
            ref Node body = ref nodes[_current + 1];
            int first = body.Link, candidates = 0;
            uint sum = 0;
            // Which symbols are masked is hard to predict, so the loop has no branch on it.
            ReadOnlySpan<Node> entries = nodes.AsSpan(first, symbols);
            for (int i = 0; i < entries.Length && candidates < found.Length; i++) {
                int open = (masked[entries[i].Symbol] ^ _mask) + 255 >> 8;
                found[candidates] = first + i;
                candidates += open;
                sum += (uint)(entries[i].Count & -open);
            }

            int estimator = symbols == RootSymbols ? -1 : SelectEstimator(symbols, escaped + 1, body.Total);
            uint escape = 1;
            if (estimator >= 0) {
                ref EscapeEstimator cell = ref _escapes[estimator];
                int share = cell.Sum >> cell.Shift;
                cell.Sum -= (ushort)share;
                if (share > 1) escape = (uint)share;
            }
            uint total = Share(sum + escape), position = _code / _range;
            if (position >= total) throw Damaged();
            if (position < sum) {
                TakeCandidate(position);
                if (estimator >= 0) Settle(ref _escapes[estimator]);
                _run = _runBase;
                body.Total += 4;
                ref Node entry = ref nodes[_hit];
                _previous = entry.Symbol;
                entry.Count += 4;
                if (entry.Count > CountLimit) Rescale();
                return true;
            }
            Take(sum, total - sum);
            if (estimator >= 0) _escapes[estimator].Sum += (ushort)(sum + escape);
            for (int i = 0; i < candidates; i++) masked[nodes[found[i]].Symbol] = _mask;
        }
    }

    private void TakeCandidate(uint position) {
        uint start = 0;
        for (int i = 0; ; i++) {
            uint count = _nodes[_candidates[i]].Count;
            if (position < start + count) {
                Take(start, count);
                _hit = _candidates[i];
                return;
            }
            start += count;
        }
    }

    private int SelectEstimator(int symbols, int escaped, int total) {
        ref Node header = ref _nodes[_current];
        int shorter = Symbols(header.Link);
        if (_variantI)
            return (QuantizerI[symbols + 1] - 3) * VariantIEscapeColumns + (total > 11 * symbols ? 1 : 0)
                + (2 * symbols < shorter + escaped ? 2 : 0) + (header.Count & ~LiveRecord);
        int added = symbols - escaped;
        return QuantizerH[added - 1] * VariantHEscapeColumns + (added < shorter - symbols ? 1 : 0)
            + (total < 11 * symbols ? 2 : 0) + (escaped > added ? 4 : 0) + _previousHigh;
    }

    private static void Settle(ref EscapeEstimator cell) {
        if (cell.Shift >= 7 || --cell.Left != 0) return;
        cell.Sum <<= 1;
        cell.Left = (byte)(3 << cell.Shift++);
    }

    /// <summary>Halves the counts of the current context once the decoded symbol's count has passed its limit.</summary>
    private void Rescale() {
        Node[] nodes = _nodes;
        ref Node header = ref nodes[_current];
        ref Node body = ref nodes[_current + 1];
        int first = body.Link, symbols = header.Symbol + 1, end = first + symbols;
        Node hit = nodes[_hit];
        for (int i = _hit; i > first; i--) nodes[i] = nodes[i - 1];
        nodes[first] = hit;
        // Symbols may only disappear from contexts of the maximum order.
        int keep = _deficit != 0 ? 1 : 0, escape = body.Total, sum = 0;
        for (int i = first; i < end; i++) {
            Node entry = nodes[i];
            escape -= entry.Count;
            entry.Count = (byte)((entry.Count + (i == first ? 4 : 0) + keep) >> 1);
            sum += entry.Count;
            int place = i;
            for (; place > first && entry.Count > nodes[place - 1].Count; place--) nodes[place] = nodes[place - 1];
            nodes[place] = entry;
        }
        _hit = first;
        if (nodes[end - 1].Count == 0) {
            int left = symbols;
            while (nodes[first + left - 1].Count == 0) left--;
            escape += symbols - left;
            header.Symbol = (byte)(left - 1);
            if (left == 1) {
                Node entry = nodes[first];
                int count = entry.Count;
                if (_variantI) {
                    if (escape <= 0) throw Damaged();
                    count = Math.Min(41, (2 * count + escape - 1) / escape);
                    header.Count = (byte)(LiveRecord | header.Count & HighSuffixFlag | HighSymbolFlag * High(entry.Symbol));
                } else {
                    do {
                        escape >>= 1;
                        count = (count + 1) >> 1;
                    } while (escape > 1);
                }
                entry.Count = (byte)count;
                Push(first, ClassOfUnits[UnitsFor(symbols)]);
                body = entry;
                _hit = _current + 1;
                return;
            }
            _hit = first = body.Link = Shrink(first, UnitsFor(symbols), UnitsFor(left));
        }
        body.Total = (ushort)(sum + escape - (escape >> 1));
        if (_variantI) header.Count |= RescaledFlag;
    }
}
