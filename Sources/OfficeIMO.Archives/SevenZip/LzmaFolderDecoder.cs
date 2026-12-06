namespace OfficeIMO.Archives.SevenZip;

internal enum LzmaEndMode { OptionalMarker, RequireMarker, NoMarker }

/// <summary>Decodes LZMA and LZMA2 streams, either into one admitted output buffer (7z folders) or through a sliding
/// dictionary that writes completed output to a sink (xz and lzip).</summary>
internal sealed class LzmaFolderDecoder {
    private const int PositionContextCount = 16;
    private const int LiteralModelSize = 768;
    private const int MaxMatchLength = 273;
    private const int StreamingSlice = 64 * 1024;
    private byte[] _output;
    private readonly uint _dictionarySize;
    private readonly LzmaOutputSink? _sink;
    // Unknown-length streams charge expansion as they decode. 7z reserves its declared folder size up front.
    private readonly ArchiveBlockBudget? _budget;
    private readonly bool _chargeChunkExpansion;
    // lzip requires the end marker's match length to be 2.
    private bool _strictEndMarker;
    // Set when a literal or match would write past the output end the decoder was given.
    private bool _reachedOutputEnd;
    private int _flushed;
    private readonly ushort[] _matches = new ushort[12 * PositionContextCount];
    private readonly ushort[] _shortRepeats = new ushort[12 * PositionContextCount];
    private readonly ushort[] _repeatKinds = new ushort[12 * 4];
    private readonly ushort[] _distanceSlots = new ushort[4 * 64];
    private readonly ushort[] _smallDistances = new ushort[115];
    private readonly ushort[] _distanceAlignment = new ushort[16];
    private readonly LengthModel _newLength = new();
    private readonly LengthModel _repeatLength = new();
    private readonly uint[] _recent = new uint[4];
    private ushort[] _literals = Array.Empty<ushort>();
    private int _position;
    private long _historyStart;
    private int _state;
    private int _literalContextBits;
    private int _literalPositionMask;
    private int _positionMask;

    private LzmaFolderDecoder(byte[] output, uint dictionarySize, LzmaOutputSink? sink = null,
        ArchiveBlockBudget? budget = null, bool chargeChunkExpansion = false) {
        _output = output;
        _dictionarySize = dictionarySize;
        _sink = sink;
        _budget = budget;
        _chargeChunkExpansion = chargeChunkExpansion;
    }

    /// <summary>Total bytes produced so far, including bytes already written to the sink.</summary>
    internal long Produced => (_sink?.Written ?? 0) + _position - _flushed;

    /// <summary>Work charged for each streaming decoder before it is created: its initial 64 KiB history buffer and
    /// fixed models. A block or member that produces nothing still pays it. Streaming decoders also charge each LZMA2
    /// chunk (its packed and plain sizes) or LZMA slice before decoding it, and the history they copy when it slides or
    /// grows. Expanded bytes are charged as they are decoded: each LZMA2 chunk's declared size before it is decoded, and
    /// each LZMA symbol before it writes bytes to history. The sink charges selected bytes when it publishes them.</summary>
    internal const int StreamingSetupWork = 64 * 1024 + 4096;

    /// <summary>Creates a decoder that streams through a sliding dictionary. History is allocated as output grows, up
    /// to about twice the dictionary size (see <see cref="GrowthTarget"/>).</summary>
    internal static LzmaFolderDecoder CreateStreaming(uint dictionarySize, LzmaOutputSink sink, ArchiveBlockBudget budget,
        bool chargeChunkExpansion = true) {
        budget.Charge(0, StreamingSetupWork);
        return new(new byte[StreamingSlice], Math.Max(4096u, dictionarySize), sink, budget, chargeChunkExpansion);
    }

    /// <summary>Streams a size-delimited 7z LZMA folder, preserving one range coder and the sliding match history.</summary>
    internal void DecodeLzmaStreaming(Stream source, int properties, ArchiveBlockBudget budget, CancellationToken token) {
        ConfigureModels(properties, lzma2: false, budget);
        DecodeStreamingSegment(source, source.Length, _sink!.MaximumTotal, LzmaEndMode.OptionalMarker, token);
        Flush();
    }

    /// <summary>Decodes exactly one raw LZMA1 stream in a bounded ZIP or LZMA-alone member extent.</summary>
    internal void DecodeLzmaMember(Stream source, int properties, long? decodedBytes, LzmaEndMode endMode,
        ArchiveBlockBudget budget, CancellationToken token) {
        budget.Charge(0, LzmaRangeDecoder.BoundedInputBufferBytes);
        ConfigureModels(properties, lzma2: false, budget);
        if (decodedBytes is long length) {
            DecodeStreamingSegment(source, source.Length - source.Position, length, endMode, token, strictRange: true);
            Flush();
        } else {
            DecodeUnknownLength(source, budget, token, requireInputEnd: true);
        }
    }

    private void DecodeStreamingSegment(Stream source, long packedBytes, long decodedBytes, LzmaEndMode endMode,
        CancellationToken token, bool strictRange = false) {
        long expected = Produced + decodedBytes;
        var reader = new LzmaRangeDecoder(source, packedBytes, strictRange);
        while (Produced < expected) {
            token.ThrowIfCancellationRequested();
            long remaining = expected - Produced;
            EnsureFits((int)Math.Min(remaining, StreamingSlice + MaxMatchLength));
            int nextSlice = _position + (int)Math.Min(remaining, StreamingSlice);
            int outputEnd = _position + (int)Math.Min(remaining, _output.Length - _position);
            while (_position < nextSlice) {
                if (!DecodeSymbol(reader, outputEnd))
                    throw new ArchiveCorruptionException("The LZMA stream ended before its declared output size.");
            }
        }
        if (!reader.Finished || endMode == LzmaEndMode.RequireMarker) {
            if (endMode == LzmaEndMode.NoMarker || reader.Finished || DecodeSymbol(reader, _position) || !reader.Finished)
                throw new ArchiveCorruptionException("The LZMA stream does not finish at its declared packed size.");
        }
        token.ThrowIfCancellationRequested();
    }

    /// <summary>Decodes one LZMA stream that ends with an end marker (lzip) and leaves the source at the byte after it.</summary>
    internal void DecodeLzmaUntilEndMarker(Stream source, int properties, ArchiveBlockBudget budget, CancellationToken token) {
        ConfigureModels(properties, lzma2: false, budget);
        _strictEndMarker = true;
        DecodeUnknownLength(source, budget, token, requireInputEnd: false);
    }

    private void DecodeUnknownLength(Stream source, ArchiveBlockBudget budget, CancellationToken token, bool requireInputEnd) {
        var reader = new LzmaRangeDecoder(source, source.Length - source.Position, strictRange: requireInputEnd, readAhead: requireInputEnd);
        while (true) {
            token.ThrowIfCancellationRequested();
            // The output size is unknown until the end marker, so each slice is charged as a full slice before it is decoded.
            budget.Charge(0, StreamingSlice + MaxMatchLength);
            EnsureFits(StreamingSlice + MaxMatchLength, exact: false);
            int softEnd = _position + StreamingSlice;
            // The output limit applies before any literal or match is written to history, so decoding stops at it; an
            // end marker exactly at the limit is still accepted.
            long room = Math.Max(0, _sink!.MaximumTotal - Produced);
            int hardEnd = (int)Math.Min(_output.Length, _position + room);
            try {
                while (_position < softEnd) {
                    if (!DecodeSymbol(reader, hardEnd, budget)) {
                        if (!reader.CodeIsZero) throw new ArchiveCorruptionException("The LZMA end marker is not followed by a flushed range coder.");
                        if (requireInputEnd && !reader.Finished) throw new ArchiveCorruptionException("Bytes follow the LZMA end marker.");
                        token.ThrowIfCancellationRequested();
                        Flush();
                        return;
                    }
                }
            } catch (Exception corruption) when ((corruption is InvalidDataException or ArchiveCorruptionException) && _reachedOutputEnd && hardEnd < _output.Length && !_sink.DestinationFailed) {
                token.ThrowIfCancellationRequested();
                _sink.Admit(Produced + MaxMatchLength + 1);
                throw;
            }
        }
    }

    /// <summary>Decodes an LZMA2 stream through the sliding dictionary until its end-of-stream control byte.</summary>
    internal void DecodeLzma2Streaming(Stream source, ArchiveBlockBudget budget, CancellationToken token) {
        DecodeLzma2Chunks(this, source, budget, token);
        Flush();
    }

    private void Flush() {
        if (_sink == null || _position == _flushed) return;
        _sink.Write(_output, _flushed, _position - _flushed);
        _flushed = _position;
    }

    internal static void DecodeLzma(Stream source, byte[] properties, byte[] output, ArchiveBlockBudget budget, CancellationToken token) {
        uint dictionary = SevenZipInput.UInt32At(properties, 1);
        var decoder = new LzmaFolderDecoder(output, Math.Max(4096u, dictionary));
        decoder.ConfigureModels(properties[0], lzma2: false, budget);
        decoder.DecodeSegment(source, source.Length, output.Length, allowEndMarker: true, token);
    }

    internal static void DecodeLzma2(Stream source, byte[] properties, byte[] output, ArchiveBlockBudget budget, CancellationToken token) {
        var decoder = new LzmaFolderDecoder(output, Lzma2DictionarySize(properties[0]));
        DecodeLzma2Chunks(decoder, source, budget, token);
        if (decoder._position != output.Length || source.Position != source.Length)
            throw new ArchiveCorruptionException("The 7z LZMA2 stream does not end at its declared boundaries.");
    }

    /// <summary>Dictionary size named by an LZMA2 property byte (0 to 40).</summary>
    internal static uint Lzma2DictionarySize(int property) =>
        property == 40 ? uint.MaxValue : (uint)(2 + property % 2) << (11 + property / 2);

    private static void DecodeLzma2Chunks(LzmaFolderDecoder decoder, Stream source, ArchiveBlockBudget budget, CancellationToken token) {
        bool requireDictionary = true;
        bool requireProperties = true;
        while (true) {
            token.ThrowIfCancellationRequested();
            int control = Octet(source);
            if (control == 0) break;
            if (control == 1 || control >= 0xe0) {
                decoder._historyStart = decoder._position;
                requireDictionary = false;
                requireProperties = true;
            }
            if (requireDictionary) throw new ArchiveCorruptionException("The 7z LZMA2 stream is missing its initial dictionary reset.");

            if (control is 1 or 2) {
                int plainSize = ReadChunkSize(source);
                // Copying an uncompressed chunk reads and writes each byte once.
                decoder.ChargeChunk(plainSize, 2L * plainSize, token);
                decoder.EnsureFits(plainSize);
                SevenZipInput.Fill(source, decoder._output, decoder._position, plainSize, token);
                // An uncompressed chunk updates the history without rebuilding the range models.
                decoder._position += plainSize;
                continue;
            }
            if (control < 0x80) throw new ArchiveCorruptionException("The 7z LZMA2 chunk control byte is reserved.");

            int plainLength = ((control & 31) << 16) + ReadChunkSize(source);
            int packedLength = ReadChunkSize(source);
            bool newProperties = control >= 0xc0;
            bool resetModels = control >= 0xa0;
            if (requireProperties && !newProperties)
                throw new ArchiveCorruptionException("The 7z LZMA2 chunk is missing new properties after a dictionary reset.");
            decoder.ChargeChunk(plainLength, (long)packedLength + plainLength, token);
            if (resetModels) {
                // Many short runs that reset the probability tables cost more than their output size.
                if (newProperties) {
                    int properties = Octet(source);
                    token.ThrowIfCancellationRequested();
                    decoder.ConfigureModels(properties, lzma2: true, budget);
                }
                else decoder.ResetModels(budget);
                requireProperties = false;
            }
            if (decoder._sink != null && !decoder._chargeChunkExpansion) {
                decoder.DecodeStreamingSegment(source, packedLength, plainLength, LzmaEndMode.NoMarker, token);
            } else {
                decoder.DecodeSegment(source, packedLength, plainLength, allowEndMarker: false, token);
            }
        }
    }

    /// <summary>Charges a streaming LZMA2 chunk before it is decoded: cancellation first, then its work, then its declared
    /// output against the local limit, and only then its expansion against the shared budget.</summary>
    private void ChargeChunk(int plain, long work, CancellationToken token) {
        if (_budget == null || _sink == null) return;
        token.ThrowIfCancellationRequested();
        _budget.Charge(0, work);
        _sink.Admit(Produced + plain);
        if (_chargeChunkExpansion) _budget.Charge(plain, 0);
    }

    private void ConfigureModels(int properties, bool lzma2, ArchiveBlockBudget budget) {
        int literalBits = properties % 9;
        int positionBits = properties / 9 % 5;
        int matchPositionBits = properties / 45;
        if (matchPositionBits > 4 || lzma2 && literalBits + positionBits > 4)
            throw new ArchiveCorruptionException("The 7z LZMA literal and position properties are invalid.");
        _literalContextBits = literalBits;
        _literalPositionMask = (1 << positionBits) - 1;
        _positionMask = (1 << matchPositionBits) - 1;
        int count = LiteralModelSize << (literalBits + positionBits);
        ChargeReset(budget, count);
        if (_literals.Length != count) _literals = new ushort[count];
        ResetModels();
    }

    private void ResetModels(ArchiveBlockBudget budget) {
        ChargeReset(budget, _literals.Length);
        ResetModels();
    }

    private static void ChargeReset(ArchiveBlockBudget budget, int literals) =>
        budget.Charge(0, 4096 + 2L * literals);

    private void ResetModels() {
        _state = 0;
        Array.Clear(_recent, 0, _recent.Length);
        Center(_matches);
        Center(_shortRepeats);
        Center(_repeatKinds);
        Center(_distanceSlots);
        Center(_smallDistances);
        Center(_distanceAlignment);
        Center(_literals);
        _newLength.Reset();
        _repeatLength.Reset();
    }

    private void DecodeSegment(Stream source, long packedBytes, int decodedBytes, bool allowEndMarker, CancellationToken token) {
        EnsureFits(decodedBytes);
        var reader = new LzmaRangeDecoder(source, packedBytes);
        int end = _position + decodedBytes;
        int nextCheck = _position;
        while (_position < end) {
            if (_position >= nextCheck) {
                token.ThrowIfCancellationRequested();
                nextCheck = _position + Math.Min(8192, end - _position);
            }
            if (!DecodeSymbol(reader, end)) throw new ArchiveCorruptionException("The LZMA stream ended before its declared output size.");
        }
        if (!reader.Finished && (!allowEndMarker || DecodeSymbol(reader, end) || !reader.Finished))
            throw new ArchiveCorruptionException("The LZMA stream does not finish at its declared packed size.");
    }

    private bool DecodeSymbol(LzmaRangeDecoder reader, int end, ArchiveBlockBudget? expansion = null) {
        int context = (int)((_position - _historyStart) & _positionMask);
        int stateAndContext = _state * PositionContextCount + context;
        if (reader.Bit(_matches, stateAndContext) == 0) {
            if (_position == end) throw OutputEnd("The LZMA stream exceeds its declared output size.");
            byte literal = ReadLiteral(reader);
            expansion?.Charge(1, 0);
            _output[_position++] = literal;
            _state = _state < 4 ? 0 : _state - (_state < 10 ? 3 : 6);
            return true;
        }

        int length = 1;
        int kind = _state * 4;
        if (reader.Bit(_repeatKinds, kind) == 0) {
            length = _newLength.Read(reader, context);
            uint distance = ReadDistance(reader, length - 2);
            if (distance == uint.MaxValue) {
                if (_strictEndMarker && length != 2) throw new ArchiveCorruptionException("The LZMA end marker has a match length other than 2.");
                return false;
            }
            Remember(3, distance);
            _state = _state < 7 ? 7 : 10;
        } else {
            bool shortRepeat = reader.Bit(_repeatKinds, kind + 1) == 0;
            if (shortRepeat) {
                shortRepeat = reader.Bit(_shortRepeats, stateAndContext) == 0;
            } else {
                int index = reader.Bit(_repeatKinds, kind + 2) == 0 ? 1 : 2 + reader.Bit(_repeatKinds, kind + 3);
                Remember(index, _recent[index]);
            }
            if (!shortRepeat) length = _repeatLength.Read(reader, context);
            _state = _state < 7 ? (shortRepeat ? 9 : 8) : 11;
        }
        if (length > end - _position) throw OutputEnd("An LZMA match exceeds its declared output size.");
        int from = HistoryOffset(_recent[0]);
        expansion?.Charge(length, 0);
        for (int i = 0; i < length; i++) _output[_position++] = _output[from++];
        return true;
    }

    private ArchiveCorruptionException OutputEnd(string message) {
        _reachedOutputEnd = true;
        return new ArchiveCorruptionException(message);
    }

    private byte ReadLiteral(LzmaRangeDecoder reader) {
        int previous = _position > _historyStart ? _output[_position - 1] : 0;
        int positionContext = (int)((_position - _historyStart) & _literalPositionMask);
        int context = (positionContext << _literalContextBits) | (previous >> (8 - _literalContextBits));
        int baseIndex = context * LiteralModelSize;
        int prefix = 1;
        if (_state >= 7) {
            int neighbour = _output[HistoryOffset(_recent[0])];
            for (int shift = 7; shift >= 0; shift--) {
                int expected = (neighbour >> shift) & 1;
                int bit = reader.Bit(_literals, baseIndex + 256 * (expected + 1) + prefix);
                prefix = 2 * prefix + bit;
                if (bit != expected) break;
            }
        }
        while (prefix < 256) prefix = 2 * prefix + reader.Bit(_literals, baseIndex + prefix);
        return (byte)(prefix - 256);
    }

    private uint ReadDistance(LzmaRangeDecoder reader, int length) {
        int slot = reader.Tree(_distanceSlots, Math.Min(3, length) * 64, 6);
        if (slot < 4) return (uint)slot;
        int bits = slot / 2 - 1;
        uint start = (uint)(2 + slot % 2) << bits;
        uint suffix = slot < 14
            ? reader.ReversedTree(_smallDistances, (int)start - slot, bits)
            : (reader.Bypass(bits - 4) << 4) | reader.ReversedTree(_distanceAlignment, 0, 4);
        return start | suffix;
    }

    private void Remember(int last, uint distance) {
        for (int i = last; i > 0; i--) _recent[i] = _recent[i - 1];
        _recent[0] = distance;
    }

    private int HistoryOffset(uint distance) {
        if (distance >= _dictionarySize || distance >= _position - _historyStart)
            throw new ArchiveCorruptionException("An LZMA match points outside its initialized dictionary.");
        return _position - (int)distance - 1;
    }

    /// <summary>Makes room for <paramref name="count"/> more bytes. An exact count is a declared chunk size and is
    /// checked against the output limit; a working slice is checked when it is written.</summary>
    private void EnsureFits(int count, bool exact = true) {
        // A declared chunk is admitted before it is decoded, whether or not it fits in the current buffer.
        if (exact && _sink != null) _sink.Admit(Produced + count);
        if (count <= _output.Length - _position) return;
        if (_sink == null) throw new ArchiveCorruptionException("A 7z compressed chunk exceeds its declared output size.");
        Flush();
        // Keep the reachable history: the dictionary, or everything since the last dictionary reset if that is shorter.
        int keep = (int)Math.Min(_position, Math.Min(_dictionarySize, _position - _historyStart));
        int shift = _position - keep;
        if (shift > 0) {
            _budget?.Charge(0, keep);
            Buffer.BlockCopy(_output, shift, _output, 0, keep);
            _position = keep;
            _flushed = keep;
            _historyStart -= shift;
        }
        if (count > _output.Length - _position) {
            long grown = GrowthTarget(_output.Length, (long)_position + count, _dictionarySize);
            _budget?.Charge(0, _output.Length);
            Array.Resize(ref _output, (int)grown);
        }
        // Keep the distance from the last reset bounded so long streams cannot overflow it; the low bits select contexts.
        if (_position - _historyStart > (long)_dictionarySize + 1024) {
            long distance = _position - _historyStart;
            long target = (long)_dictionarySize + 16;
            _historyStart = _position - (target + ((distance - target) & 15));
        }
    }

    /// <summary>Largest history buffer a single array can hold.</summary>
    internal const long MaxHistoryBytes = int.MaxValue - 64;

    /// <summary>Next history capacity: doubled, up to the dictionary plus spare room of one more dictionary (at least two
    /// maximum chunks), at least what is needed and at most what one array holds. Each slide then frees about as much as
    /// it copies, so copying stays near one pass over the output. Needing more than that is a decoder capacity limit,
    /// not corrupt input.</summary>
    internal static long GrowthTarget(int length, long needed, uint dictionarySize) {
        if (needed > MaxHistoryBytes)
            throw new NotSupportedException("The LZMA history needs more than the 2 GiB a single buffer can hold.");
        long spare = Math.Max(dictionarySize, 2L * (2 * 1024 * 1024 + MaxMatchLength + StreamingSlice));
        long grown = Math.Max(needed, Math.Min(2L * length, dictionarySize + spare));
        return Math.Min(grown, MaxHistoryBytes);
    }

    private static int Octet(Stream stream) {
        int value = stream.ReadByte();
        if (value < 0) throw new ArchiveCorruptionException("The 7z LZMA2 stream is truncated.");
        return value;
    }

    private static int ReadChunkSize(Stream stream) => (Octet(stream) << 8) + Octet(stream) + 1;

    private static void Center(ushort[] weights) {
        for (int i = 0; i < weights.Length; i++) weights[i] = 1024;
    }

    private sealed class LengthModel {
        private readonly ushort[] _tiers = new ushort[2];
        private readonly ushort[] _positions = new ushort[2 * PositionContextCount * 8];
        private readonly ushort[] _long = new ushort[256];

        internal void Reset() {
            Center(_tiers);
            Center(_positions);
            Center(_long);
        }

        internal int Read(LzmaRangeDecoder reader, int context) {
            if (reader.Bit(_tiers, 0) == 0) return 2 + reader.Tree(_positions, context * 8, 3);
            if (reader.Bit(_tiers, 1) == 0) return 10 + reader.Tree(_positions, (PositionContextCount + context) * 8, 3);
            return 18 + reader.Tree(_long, 0, 8);
        }
    }
}
