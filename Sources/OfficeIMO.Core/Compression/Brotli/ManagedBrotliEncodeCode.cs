namespace OfficeIMO.Compression;

/// <summary>Builds deterministic, canonical codes and writes their RFC 7932 representation.</summary>
internal sealed class ManagedBrotliEncodeCode {
    private static readonly byte[] LengthOrder = { 1, 2, 3, 4, 0, 5, 17, 6, 16, 7, 8, 9, 10, 11, 12, 13, 14, 15 };
    private readonly int[] _wireCodes;
    private readonly byte[] _lengths;
    private readonly int[] _symbols;

    internal ManagedBrotliEncodeCode(int[] frequencies) {
        _lengths = new byte[frequencies.Length];
        _wireCodes = new int[frequencies.Length];
        _symbols = Enumerable.Range(0, frequencies.Length).Where(symbol => frequencies[symbol] != 0).ToArray();
        if (_symbols.Length == 0) _symbols = new[] { 0 };
        if (_symbols.Length == 1) return;

        int maximum = BuildLengths(frequencies);
        if (maximum > 15) {
            // Complete balanced code as a bounded fallback for very skewed distributions.
            Array.Sort(_symbols, (a, b) => {
                int frequency = frequencies[b].CompareTo(frequencies[a]);
                return frequency != 0 ? frequency : a.CompareTo(b);
            });
            maximum = Width(_symbols.Length - 1);
            int shortCount = (1 << maximum) - _symbols.Length;
            for (int i = 0; i < _symbols.Length; i++) _lengths[_symbols[i]] = (byte)(i < shortCount ? maximum - 1 : maximum);
        }

        var counts = new int[maximum + 1];
        var next = new int[maximum + 1];
        foreach (int symbol in _symbols) counts[_lengths[symbol]]++;
        for (int i = 1; i < next.Length; i++) next[i] = (next[i - 1] + counts[i - 1]) << 1;
        for (int symbol = 0; symbol < _lengths.Length; symbol++) {
            int length = _lengths[symbol];
            if (length != 0) _wireCodes[symbol] = ManagedBrotliPrefixCode.Reverse(next[length]++, length);
        }
    }

    internal void Write(ManagedBrotliBitWriter bits, int symbol) => bits.Write(_wireCodes[symbol], _lengths[symbol]);

    internal void WriteHeader(ManagedBrotliBitWriter bits) {
        if (_symbols.Length <= 4) {
            bits.Write(1, 2);
            bits.Write(_symbols.Length - 1, 2);
            int width = Width(_lengths.Length - 1);
            foreach (int symbol in _symbols.OrderBy(symbol => _lengths[symbol]).ThenBy(symbol => symbol)) bits.Write(symbol, width);
            if (_symbols.Length == 4) bits.Write(_lengths[_symbols[0]] == 2 && _symbols.All(s => _lengths[s] == 2) ? 0 : 1, 1);
            return;
        }

        var tokens = new List<LengthToken>();
        int last = Array.FindLastIndex(_lengths, value => value != 0);
        for (int i = 0; i <= last; ) {
            if (_lengths[i] != 0) {
                tokens.Add(new LengthToken(_lengths[i++], 0));
                continue;
            }

            int start = i;
            while (_lengths[i] == 0) i++;
            WriteZeroRun(tokens, i - start);
        }

        // A fixed complete alphabet for code lengths makes the secondary header small
        // and keeps encoding independent of platform-specific priority queues.
        bits.Write(0, 2);
        foreach (int symbol in LengthOrder) {
            if (symbol < 14) bits.Write(1, 2); // RFC wire code for length 4
            else bits.Write(15, 4);            // RFC wire code for length 5
        }
        foreach (var token in tokens) {
            int canonical = token.Symbol < 14 ? token.Symbol : token.Symbol + 14;
            int width = token.Symbol < 14 ? 4 : 5;
            bits.Write(ManagedBrotliPrefixCode.Reverse(canonical, width), width);
            if (token.Symbol == 17) bits.Write(token.Extra, 3);
        }
    }

    private static void WriteZeroRun(List<LengthToken> tokens, int count) {
        if (count < 3) {
            for (int i = 0; i < count; i++) tokens.Add(new LengthToken(0, 0));
            return;
        }
        if (count > 10) {
            int tail = ((count - 3) & 7) + 3;
            WriteZeroRun(tokens, ((count - tail) >> 3) + 2);
            count = tail;
        }
        tokens.Add(new LengthToken(17, count - 3));
    }

    private int BuildLengths(int[] frequencies) {
        var queue = new SortedSet<Node>(Comparer<Node>.Create((a, b) => {
            int weight = a.Weight.CompareTo(b.Weight);
            return weight == 0 ? a.Id.CompareTo(b.Id) : weight;
        }));
        foreach (int symbol in _symbols) queue.Add(new Node(symbol, frequencies[symbol]));
        int id = frequencies.Length;
        while (queue.Count > 1) {
            Node left = queue.Min!;
            queue.Remove(left);
            Node right = queue.Min!;
            queue.Remove(right);
            queue.Add(new Node(id++, left.Weight + right.Weight, left, right));
        }
        return SetLengths(queue.Min!, 0);
    }

    private int SetLengths(Node node, int depth) {
        if (node.Left == null) {
            _lengths[node.Id] = (byte)depth;
            return depth;
        }
        return Math.Max(SetLengths(node.Left, depth + 1), SetLengths(node.Right!, depth + 1));
    }

    private static int Width(int value) {
        int width = 0;
        while (value > 0) { width++; value >>= 1; }
        return width;
    }

    private readonly struct LengthToken {
        internal LengthToken(int symbol, int extra) { Symbol = symbol; Extra = extra; }
        internal int Symbol { get; }
        internal int Extra { get; }
    }

    private sealed class Node {
        internal Node(int id, int weight, Node? left = null, Node? right = null) {
            Id = id; Weight = weight; Left = left; Right = right;
        }
        internal int Id { get; }
        internal int Weight { get; }
        internal Node? Left { get; }
        internal Node? Right { get; }
    }
}
