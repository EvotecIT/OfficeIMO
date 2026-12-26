using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Compression;

/// <summary>Decodes PPMd variant H (7z and RAR 2.9 to 4) and variant I revision 1 (ZIP method 98). The model depends on where its
/// memory manager places every record, so both variants keep the exact block layout and restart or trim at the exact same symbol.
/// RAR combines the model of 7z with the carryless range coder of ZIP.</summary>
internal sealed partial class PpmdDecoder {
    internal const int SevenZipPropertySize = 5;
    private const int ZipHeaderSize = 2, MinimumZipStream = 4, MinimumSevenZipStream = 5;
    private const int OutputSize = 32 * 1024, InputSize = 8 * 1024;
    private const int MinimumOrder = 2, MaximumOrder = 64;
    private const uint MinimumArena = 2048, MaximumArena = uint.MaxValue - 36;
    private const int EndMark = -1;

    private readonly Stream? _source;
    private readonly ArchiveBlockBudget _budget;
    private readonly CancellationToken _token;
    private readonly bool _variantI;
    private readonly bool _carryless;
    private readonly bool _trimsWhenFull;
    private readonly int _order;
    private readonly uint _arenaBytes;
    private readonly byte[] _input;
    private Func<int>? _nextByte;
    private long _unread;
    private int _inputNext, _inputEnd;
    private uint _low, _range = uint.MaxValue, _code;

    private PpmdDecoder(Stream? source, bool variantI, int order, uint arenaSize, bool trimsWhenFull, ArchiveBlockBudget budget,
        CancellationToken token) {
        _source = source;
        _variantI = variantI;
        _carryless = variantI || source == null;
        _order = order;
        _arenaBytes = arenaSize;
        _trimsWhenFull = trimsWhenFull;
        _budget = budget;
        _token = token;
        _unread = source == null ? 0 : source.Length - source.Position;
        _input = new byte[(int)Math.Max(1, Math.Min(_unread, InputSize))];
        _single = new ushort[(variantI ? VariantISingleRows : VariantHSingleRows) * SingleColumns];
        _escapes = new EscapeEstimator[variantI ? VariantIEscapeRows * VariantIEscapeColumns : VariantHEscapeRows * VariantHEscapeColumns];
        AllocateArena(arenaSize);
    }

    /// <summary>The model memory in the coder properties of a 7z folder.</summary>
    internal static uint SevenZipArenaSize(byte[] properties) => ArchiveLittleEndian.Read32(properties, 1);

    internal static bool HasValidSevenZipProperties(byte[] properties) =>
        properties.Length == SevenZipPropertySize && properties[0] is >= MinimumOrder and <= MaximumOrder
        && SevenZipArenaSize(properties) is >= MinimumArena and <= MaximumArena;

    /// <summary>Decodes a 7z folder of exactly <paramref name="length"/> bytes. The caller has validated the properties and
    /// checked the arena size against its limit.</summary>
    internal static void DecodeSevenZip(Stream source, byte[] properties, long length, Action<byte[], int, int> emit,
        ArchiveBlockBudget budget, CancellationToken token) {
        if (source.Length - source.Position < MinimumSevenZipStream) throw Truncated();
        var decoder = new PpmdDecoder(source, variantI: false, properties[0], SevenZipArenaSize(properties), trimsWhenFull: false, budget, token);
        decoder.Decode(length, emit);
    }

    /// <summary>Decodes one ZIP method 98 member, which starts with its model parameters.</summary>
    internal static long DecodeZip(Stream source, Action<byte[], int, int> emit, long length, ArchiveBlockBudget budget, CancellationToken token) {
        if (source.Length - source.Position < ZipHeaderSize + MinimumZipStream) throw Truncated();
        int parameters = source.ReadByte();
        parameters |= source.ReadByte() << 8;
        int order = (parameters & 15) + 1, method = parameters >> 12;
        uint arenaSize = (uint)((parameters >> 4 & 255) + 1) << 20;
        if (method == 2) throw new NotSupportedException("ZIP PPMd members that freeze the model when memory runs out are unsupported.");
        if (method > 2) throw new NotSupportedException($"ZIP PPMd model restoration method {method} is unsupported.");
        if (order < MinimumOrder) throw ArchiveCorruption.Create("The ZIP PPMd model order is outside the defined range.");
        ArchiveLimits.Check(arenaSize, budget.MaximumWindow, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
        var decoder = new PpmdDecoder(source, variantI: true, order, arenaSize, trimsWhenFull: method == 1, budget, token);
        decoder.Decode(length, emit);
        return length;
    }

    /// <summary>Creates the model of a RAR block. The model outlives the block: later blocks of the member or its solid group can
    /// continue it. RAR mixes such blocks with others, so the input is taken byte by byte and never read ahead.</summary>
    internal static PpmdDecoder CreateForRar(int order, uint arenaSize, ArchiveBlockBudget budget, CancellationToken token) {
        ArchiveLimits.Check(arenaSize, budget.MaximumWindow, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
        return new PpmdDecoder(null, variantI: false, order, arenaSize, trimsWhenFull: false, budget, token);
    }

    internal bool HasParameters(int order, uint arenaSize) => _order == order && _arenaBytes == arenaSize;

    /// <summary>Starts the range coder of a RAR block and, when the block asks for it, a new model.</summary>
    internal void StartRarBlock(Func<int> nextByte, bool restart) {
        _nextByte = nextByte;
        _low = 0;
        _code = 0;
        _range = uint.MaxValue;
        StartRange();
        if (restart) Restart();
    }

    /// <summary>Reads the next byte value of a RAR block. The format has its own end codes, so an escaped root is damage.</summary>
    internal int ReadRarSymbol() {
        int symbol = DecodeSymbol();
        return symbol != EndMark ? symbol : throw Damaged();
    }

    private void Decode(long length, Action<byte[], int, int> emit) {
        StartRange();
        Restart();
        var output = new byte[(int)Math.Min(length, OutputSize)];
        while (length > 0) {
            _token.ThrowIfCancellationRequested();
            int count = (int)Math.Min(length, output.Length);
            for (int i = 0; i < count; i++) {
                int symbol = DecodeSymbol();
                if (symbol == EndMark) throw ArchiveCorruption.Create("The PPMd stream ends before its declared length.");
                output[i] = (byte)symbol;
            }
            emit(output, 0, count);
            length -= count;
        }
        // 7-Zip closes ZIP members with an end mark and lets 7z folders rely on the declared length. Either is accepted in both.
        if (!Finished && (DecodeSymbol() != EndMark || !Finished))
            throw ArchiveCorruption.Create("The PPMd stream does not finish at its declared length.");
        _token.ThrowIfCancellationRequested();
    }

    private bool Finished => _code == 0 && _unread == 0 && _inputNext == _inputEnd;

    private void StartRange() {
        if (!_carryless && ReadInput() != 0) throw ArchiveCorruption.Create("The PPMd range stream has an invalid prefix.");
        for (int i = 0; i < 4; i++) _code = _code << 8 | ReadInput();
        if (_code == uint.MaxValue) throw ArchiveCorruption.Create("The PPMd range stream has an invalid initial value.");
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private void Refill() {
        if (_carryless) RefillCarryless();
        else while (_range < 1u << 24) {
            _code = _code << 8 | ReadInput();
            _range <<= 8;
        }
    }

    private void RefillCarryless() {
        while (true) {
            if ((_low ^ unchecked(_low + _range)) >= 1u << 24) {
                if (_range >= 1u << 15) return;
                _range = unchecked(0 - _low) & 0x7fff;
            }
            _code = _code << 8 | ReadInput();
            _range <<= 8;
            _low <<= 8;
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private uint ReadInput() {
        if (_inputNext == _inputEnd) FillInput();
        return _input[_inputNext++];
    }

    private void FillInput() {
        if (_nextByte != null) {
            _input[0] = (byte)_nextByte();
            _inputNext = 0;
            _inputEnd = 1;
            return;
        }
        if (_unread == 0) throw Truncated();
        int read = _source!.Read(_input, 0, (int)Math.Min(_unread, _input.Length));
        if (read <= 0) throw Truncated();
        _unread -= read;
        _inputNext = 0;
        _inputEnd = read;
    }

    /// <summary>Divides the range into <paramref name="total"/> shares. In variant I a small range caps the number of shares,
    /// which takes them from the escape.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private uint Share(uint total) {
        if (_carryless && total > _range) total = _variantI ? _range : 0;
        if (total == 0) throw Damaged();
        _range /= total;
        return total;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private void Take(uint start, uint width) {
        uint skipped = unchecked(start * _range);
        if (_carryless) _low = unchecked(_low + skipped);
        _code -= skipped;
        _range *= width;
        Refill();
    }

    private static OfficeInvalidFileException Truncated() => ArchiveCorruption.Create("The PPMd range stream is truncated.");

    private static OfficeInvalidFileException Damaged() => ArchiveCorruption.Create("The PPMd stream is damaged.");
}
