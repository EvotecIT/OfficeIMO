namespace OfficeIMO.Archives.SevenZip;

/// <summary>Range-encodes LZMA payloads with history shared across a 7z folder or an xz block.</summary>
internal sealed partial class LzmaArchiveEncoder : IDisposable {
    internal const byte ModelProperties = 93; // lc=3, lp=0, pb=2
    private const int PositionContexts = 16;
    private const int LiteralModelSize = 768;
    private const int RawChunkBytes = 1 << 16;
    private const int IncompressibleCheckBytes = 4096;
    private const int MaximumMatch = 273;

    private readonly ushort[] _matches = new ushort[12 * PositionContexts];
    private readonly ushort[] _repeats = new ushort[12 * 4];
    private readonly ushort[] _shortRepeats = new ushort[12 * PositionContexts];
    private readonly ushort[] _distanceSlots = new ushort[4 * 64];
    private readonly ushort[] _smallDistances = new ushort[115];
    private readonly ushort[] _alignment = new ushort[16];
    private readonly ushort[] _literals = new ushort[8 * LiteralModelSize];
    private readonly LengthModel _newLength = new();
    private readonly LengthModel _repeatLength = new();
    private readonly MemoryStream _encoded = new(RawChunkBytes);
    private readonly MatchFinder _finder;
    // The last step of the cheapest known way to each position, its lead when it has one, and the cost of that way.
    private readonly Token[]? _paths;
    private readonly Token[]? _leads;
    private readonly int[]? _costs;
    private readonly ModelState[]? _states;
    private readonly Token[]? _steps;
    private readonly int _horizon;
    // The optimal parse takes a match at least this long without weighing the positions it covers.
    private readonly int _nice;
    private readonly int _shortestMatch;
    private readonly SearchKind _search;
    private readonly bool _lzma1;
    // The coder of the open LZMA1 stream, and the one every segment reuses.
    private LzmaRangeEncoder? _streamCoder;
    private LzmaRangeEncoder? _coder;
    private ModelState _model;
    private bool _initial = true;
    private bool _needsProperties = true;
    private bool _needsModelReset = true;
    // Finder position of the next byte of an LZMA1 stream, which selects the position context of an end marker.
    private int _nextPosition = 1;

    /// <param name="level">The compression level.</param>
    /// <param name="lzma1">Writes one LZMA stream instead of LZMA2 chunks.</param>
    /// <param name="expectedBytes">The most bytes the caller expects to encode, which sizes the search tables. More can follow.</param>
    internal LzmaArchiveEncoder(ArchiveCompressionLevel level, bool lzma1 = false, long expectedBytes = long.MaxValue) {
        // Nice is the match length taken whole without pricing alternatives; the shortest new match leaves out
        // two-byte matches except at the smallest level, where the longer window can still use them.
        (int dictionary, int chunk, int depth, int horizon, _nice, _shortestMatch) = ArchiveCompressionLevels.Validate(level) switch {
            ArchiveCompressionLevel.Fastest => (1 << 16, 1 << 16, 4, 0, MaximumMatch, 3),
            ArchiveCompressionLevel.Fast => (1 << 20, 1 << 16, 12, 0, MaximumMatch, 3),
            ArchiveCompressionLevel.Best => (1 << 25, 1 << 16, 48, 1024, 128, 3),
            ArchiveCompressionLevel.Smallest => (1 << 26, 1 << 16, 96, 2048, MaximumMatch, 2),
            _ => (1 << 23, 1 << 16, 8, 768, 64, 3)
        };
        _search = horizon == 0 ? SearchKind.Chain : level == ArchiveCompressionLevel.Default ? SearchKind.Prefixes : SearchKind.Tree;
        DictionaryBytes = dictionary;
        ChunkBytes = chunk;
        _horizon = horizon;
        _lzma1 = lzma1;
        _finder = new MatchFinder(dictionary, depth, _search, _nice, chunk, expectedBytes);
        if (horizon != 0) {
            int longest = 4 * horizon;
            _paths = new Token[longest + 1];
            _leads = new Token[longest + 1];
            _costs = new int[longest + 1];
            _states = new ModelState[longest + 1];
            _steps = new Token[longest];
        }
    }

    internal int ChunkBytes { get; }
    internal int DictionaryBytes { get; }
    internal byte DictionaryProperty {
        get {
            int log = 0;
            for (int bytes = DictionaryBytes; bytes > 1; bytes >>= 1) log++;
            return (byte)(2 * (log - 12));
        }
    }

    /// <summary>Writes the next plain segment as one range-coded chunk or a series of raw LZMA2 chunks.</summary>
    internal int WriteChunk(Stream destination, byte[] input, int count, CancellationToken token) {
        int start = _finder.Append(input, count);
        if (_lzma1) {
            if (_streamCoder == null) {
                ResetModels();
                _streamCoder = Coder(destination);
            }
            Encode(_streamCoder, start, count, token);
            _nextPosition = start + count;
            return 0;
        }

        _encoded.SetLength(0);
        if (_needsModelReset) ResetModels();
        LzmaRangeEncoder coder = Coder(_encoded);
        bool encoded = Encode(coder, start, count, token, storable: true);
        coder.Finish();
        int headerBytes = _needsProperties ? 6 : 5;
        int rawSize = count + 3 * ((count + RawChunkBytes - 1) / RawChunkBytes);
        if (!encoded || _encoded.Length > RawChunkBytes || _encoded.Length + headerBytes >= rawSize) {
            for (int offset = 0; offset < count;) {
                int size = Math.Min(RawChunkBytes, count - offset);
                destination.WriteByte(_initial ? (byte)1 : (byte)2);
                _initial = false;
                WriteSize(destination, size);
                destination.Write(input, offset, size);
                offset += size;
            }
            _needsModelReset = true;
            return rawSize;
        }

        int control = _initial ? 0xe0 : _needsProperties ? 0xc0 : _needsModelReset ? 0xa0 : 0x80;
        destination.WriteByte((byte)(control | ((count - 1) >> 16)));
        WriteSize(destination, count);
        WriteSize(destination, (int)_encoded.Length);
        if (_needsProperties) destination.WriteByte(ModelProperties);
        _encoded.WriteTo(destination);
        _initial = false;
        _needsProperties = _needsModelReset = false;
        return (int)_encoded.Length + headerBytes;
    }

    /// <summary>Ends the stream. An LZMA1 stream can end with the end-of-stream marker, which lzip requires and the
    /// size-delimited 7z and LZMA-alone streams leave out.</summary>
    internal void Finish(Stream destination, bool endMarker = false) {
        if (_lzma1) {
            if (endMarker) {
                if (_streamCoder == null) {
                    ResetModels();
                    _streamCoder = Coder(destination);
                    _nextPosition = 1;
                }
                WriteEndMarker(_streamCoder);
            }
            _streamCoder?.Finish();
            _streamCoder = null;
        } else {
            destination.WriteByte(0);
        }
        _initial = _needsProperties = _needsModelReset = true;
        _nextPosition = 1;
        _finder.Reset();
    }

    /// <summary>Starts a new LZMA2 stream with this encoder's buffers. Its output is the same as a new encoder's.</summary>
    internal void Restart(long expectedBytes) {
        _initial = _needsProperties = _needsModelReset = true;
        _finder.Restart(expectedBytes);
    }

    /// <summary>Encodes a segment. When <paramref name="storable"/> is set, the caller stores the segment raw if
    /// coding doesn't make it smaller, so coding may stop early; the rest is then only indexed for later matches.
    /// Returns false when it stopped.</summary>
    private bool Encode(LzmaRangeEncoder coder, int start, int count, CancellationToken token, bool storable = false) {
        int end = start + count;
        int period = count >= 512 ? FindPeriod(start, count) : 0;
        if (period != 0) {
            WritePeriodic(coder, start, end, period, token);
            return true;
        }
        // Once an eighth of the segment has gone in without the output getting any smaller, the rest is coded
        // greedily: matches are still taken, but positions are no longer priced one by one. If the output still
        // isn't smaller a little later, the segment will be stored, and coding stops.
        bool optimal = _horizon != 0;
        int check = optimal || storable ? start + count / 8 : int.MaxValue;
        // An LZMA1 coder carries earlier segments' output, so only this segment's output is compared with its input.
        long writtenBefore = coder.Written;
        for (int position = start; position < end;) {
            token.ThrowIfCancellationRequested();
            if (position >= check) {
                check = position + IncompressibleCheckBytes;
                if (coder.Written - writtenBefore >= position - start) {
                    if (!optimal) {
                        if (storable) {
                            _finder.IndexUntil(end);
                            return false;
                        }
                        check = int.MaxValue;
                    }
                    optimal = false;
                }
            }
            if (optimal) {
                position += WriteOptimal(coder, position, Math.Min(_steps!.Length, end - position));
            } else {
                Token choice = ChooseGreedy(position, end);
                WriteToken(coder, position, choice);
                _finder.IndexUntil(position + choice.Length);
                position += choice.Length;
            }
        }
        token.ThrowIfCancellationRequested();
        return true;
    }

    private LzmaRangeEncoder Coder(Stream output) {
        if (_coder == null) _coder = new LzmaRangeEncoder(output);
        else _coder.Restart(output);
        return _coder;
    }

    private int FindPeriod(int start, int count) {
        ReadOnlySpan<byte> source = _finder.Bytes.AsSpan(start, count);
        // Long, fully periodic spans can be represented by one distance and maximum-length repeats.
        // Test a short prefix before comparing the whole span.
        for (int period = 1; period <= 64; period++) {
            if (source.Slice(period, 8).SequenceEqual(source.Slice(0, 8))
                && source.Slice(period).SequenceEqual(source.Slice(0, count - period))) return period;
        }
        return 0;
    }

    private void WritePeriodic(LzmaRangeEncoder coder, int start, int end, int period, CancellationToken token) {
        int position = start;
        byte[] source = _finder.Bytes;
        bool continued = position > period && source.AsSpan(position - period, period).SequenceEqual(source.AsSpan(position, period));
        if (!continued) {
            int prefixEnd = position + period;
            while (position < prefixEnd) {
                Token prefix = ChooseGreedy(position, prefixEnd);
                WriteToken(coder, position, prefix);
                position += prefix.Length;
                _finder.IndexUntil(position);
            }
        }

        int distance = period - 1;
        while (position < end) {
            token.ThrowIfCancellationRequested();
            int length = Math.Min(MaximumMatch, end - position);
            Token step = new(length, 4, distance);
            for (int kind = 0; kind < 4; kind++) {
                if (_model.Distance(kind) != distance) continue;
                if (kind == 0 || length >= 2) step = new Token(length, kind, 0);
                break;
            }
            if (length == 1 && step.Kind == 4) step = LiteralToken;
            WriteToken(coder, position, step);
            position += step.Length;
        }
        _finder.IndexPeriodic(end, period);
    }

    private Token ChooseGreedy(int position, int end) {
        Token best = new(1, -1, 0);
        int score = 0;
        int maximum = Math.Min(MaximumMatch, end - position);
        for (int rep = 0; rep < 4; rep++) {
            int length = _finder.RepeatLength(position, _model.Distance(rep), maximum, rep == 0);
            if (length < (rep == 0 ? 1 : 2) || length * 4 <= score) continue;
            best = new Token(length, rep, 0);
            score = length * 4;
        }
        if (best.Kind >= 0 && best.Length == maximum) return best;
        Match match = _finder.Search(position, maximum);
        if (match.Length >= 3 && match.Length * 4 - 7 > score)
            best = new Token(match.Length, 4, match.Distance);
        return best;
    }

    private void WriteToken(LzmaRangeEncoder coder, int at, Token token) {
        int context = (at - 1) & 3;
        int state = _model.State;
        int index = state * PositionContexts + context;
        coder.Bit(_matches, index, token.Kind < 0 ? 0 : 1);
        if (token.Kind < 0) {
            WriteLiteral(coder, _finder.Bytes, at, state, _model.First);
        } else {
            int kind = state * 4;
            coder.Bit(_repeats, kind, token.Kind == 4 ? 0 : 1);
            if (token.Kind == 4) {
                _newLength.Write(coder, context, token.Length);
                WriteDistance(coder, token.Length, (uint)token.Distance);
            } else {
                coder.Bit(_repeats, kind + 1, token.Kind == 0 ? 0 : 1);
                if (token.Kind == 0) coder.Bit(_shortRepeats, index, token.Length == 1 ? 0 : 1);
                else {
                    coder.Bit(_repeats, kind + 2, token.Kind == 1 ? 0 : 1);
                    if (token.Kind > 1) coder.Bit(_repeats, kind + 3, token.Kind - 2);
                }
                if (token.Length >= 2) _repeatLength.Write(coder, context, token.Length);
            }
        }
        _model = _model.After(token);
    }

    private void WriteLiteral(LzmaRangeEncoder coder, byte[] input, int at, int state, int distance) {
        int start = ((at == 1 ? 0 : input[at - 1]) >> 5) * LiteralModelSize;
        bool matched = state >= 7;
        coder.Literal(_literals, start, input[at], matched ? input[at - distance - 1] : 0, matched);
    }

    private void WriteDistance(LzmaRangeEncoder coder, int length, uint distance) {
        int tree = Math.Min(3, length - 2) * 64;
        if (distance < 4) { coder.Tree(_distanceSlots, tree, 6, (int)distance); return; }
        int slot = DistanceSlot(distance, out int bits);
        uint start = (uint)(2 + slot % 2) << bits;
        uint suffix = distance - start;
        coder.Tree(_distanceSlots, tree, 6, slot);
        if (slot < 14) coder.ReversedTree(_smallDistances, (int)start - slot, bits, suffix);
        else {
            coder.Bypass(bits - 4, suffix >> 4);
            coder.ReversedTree(_alignment, 0, 4, suffix & 15);
        }
    }

    /// <summary>The end-of-stream marker: a new match of length 2 whose zero-based distance is 0xFFFFFFFF, in distance
    /// slot 63 with 30 direct bits set.</summary>
    private void WriteEndMarker(LzmaRangeEncoder coder) {
        int context = (_nextPosition - 1) & 3;
        int state = _model.State;
        coder.Bit(_matches, state * PositionContexts + context, 1);
        coder.Bit(_repeats, state * 4, 0);
        _newLength.Write(coder, context, 2);
        coder.Tree(_distanceSlots, 0, 6, 63);
        coder.Bypass(26, 0x3FFFFFFFu >> 4);
        coder.ReversedTree(_alignment, 0, 4, 15);
    }

    private static int DistanceSlot(uint distance, out int bits) {
        bits = 0;
        if (distance < 4) return (int)distance;
        bits = 1;
        while (distance >= (4u << bits)) bits++;
        return 2 * (bits + 1) + (int)((distance >> bits) & 1);
    }

    private static void WriteSize(Stream output, int length) {
        int encoded = length - 1;
        output.WriteByte((byte)(encoded >> 8));
        output.WriteByte((byte)encoded);
    }

    private void ResetModels() {
        Center(_matches);
        Center(_repeats);
        Center(_shortRepeats);
        Center(_distanceSlots);
        Center(_smallDistances);
        Center(_alignment);
        Center(_literals);
        _newLength.Reset();
        _repeatLength.Reset();
        _unpriced = 0;
        _model = default;
    }

    private static void Center(ushort[] model) {
        for (int index = 0; index < model.Length; index++) model[index] = 1024;
    }

    public void Dispose() => _encoded.Dispose();
}
