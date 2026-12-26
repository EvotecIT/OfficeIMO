using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Decodes the LZ and PPMd blocks of legacy RAR version-29 members.</summary>
internal sealed partial class Rar29Decoder {
    private const int Terminal = 256;
    private const int Filter = 257;
    private readonly Tables? _first;

    private Rar29Decoder(Tables? first, int prefixBits) {
        _first = first;
        PrefixBits = prefixBits;
    }

    /// <summary>The bits before the body, or zero when the header was not kept and is read again with the content.</summary>
    internal int PrefixBits { get; }

    /// <summary>Checks the first block header and returns the bytes it takes. A table is kept when <paramref name="keepTable"/> is set.</summary>
    internal static Rar29Decoder ReadPrefix(Stream source, bool keepTable, out int prefixBytes, CancellationToken token) {
        var bits = new PackedBits(source, token);
        bool text = bits.Read(1) != 0;
        Tables? tables = null;
        if (text) TextHeader.Read(bits).RequireModel(null);
        else tables = ReadTables(bits, previous: null, first: true, token);
        int prefixBits = checked((int)bits.Position);
        prefixBytes = (prefixBits + 7) / 8;
        return keepTable && !text ? new Rar29Decoder(tables, prefixBits) : new Rar29Decoder(null, 0);
    }

    /// <summary>Copies and verifies one member. The input starts at the byte containing its first body bit.</summary>
    internal void CopyVerified(Stream source, int dictionary, long length, uint expectedCrc, Stream privateOutput, ArchiveBlockBudget budget,
        CancellationToken token) {
        var bits = new PackedBits(source, token);
        var blocks = new BlockState();
        ReadStart(bits, blocks, budget, token);
        var output = new DecodedOutput(privateOutput, length, new History(dictionary, length, budget.MaximumWindow), token);
        Decode(bits, source.Length, blocks, output, expectedCrc, padding: 0, budget, token);
        output.RequireSupported();
    }

    /// <summary>Copies and verifies one standalone member whose first header was not read before. A decrypted stream can end in
    /// cipher padding with any content, up to <paramref name="padding"/> bytes.</summary>
    internal static void CopyVerified(Stream source, int padding, int dictionary, long length, uint expectedCrc, Stream privateOutput,
        ArchiveBlockBudget budget, CancellationToken token) {
        var bits = new PackedBits(source, token);
        var blocks = new BlockState();
        ReadLeadingHeader(bits, blocks, budget, token);
        var output = new DecodedOutput(privateOutput, length, new History(dictionary, length, budget.MaximumWindow), token);
        Decode(bits, source.Length, blocks, output, expectedCrc, padding, budget, token);
        output.RequireSupported();
    }

    /// <summary>Uses the table read with the inventory, or reads the first header here.</summary>
    private void ReadStart(PackedBits bits, BlockState blocks, ArchiveBlockBudget budget, CancellationToken token) {
        bits.Read(PrefixBits % 8);
        if (_first != null) blocks.Use(_first);
        else ReadLeadingHeader(bits, blocks, budget, token);
    }

    private static void ReadLeadingHeader(PackedBits bits, BlockState blocks, ArchiveBlockBudget budget, CancellationToken token) {
        try {
            ReadHeader(bits, blocks, budget, token);
        } catch (UnsupportedProfileException error) {
            throw new UnsupportedProfileException(error.Message) { AtStart = true };
        }
    }

    private static void ReadHeader(PackedBits bits, BlockState blocks, ArchiveBlockBudget budget, CancellationToken token) {
        budget.Charge(0, TableWork);
        if (bits.Read(1) != 0) blocks.StartText(TextHeader.Read(bits), bits, budget, token);
        else blocks.Use(ReadTables(bits, blocks.Tables, first: blocks.IsNew, token));
    }

    private static void Decode(PackedBits bits, long packedBytes, BlockState blocks, DecodedOutput output, uint expectedCrc, int padding,
        ArchiveBlockBudget budget, CancellationToken token) {
        while (blocks.InText ? DecodeText(blocks, output, budget, token) : DecodeMatches(bits, blocks, output, budget, token)) {
            bits.Read(bits.AlignmentBits);
            ReadHeader(bits, blocks, budget, token);
        }

        // RAR writes eight bytes after the end code of a PPMd block that no reader needs. The checksum covers the content.
        bool zeroBits = bits.Read(bits.AlignmentBits) == 0;
        if (!blocks.InText && (packedBytes - bits.Position / 8 > padding || padding == 0 && !zeroBits))
            throw Invalid("The legacy RAR block has nonzero padding or extra packed bytes.");
        output.Finish(expectedCrc);
    }

    /// <summary>Decodes an LZ block. Returns whether another block of the member follows.</summary>
    private static bool DecodeMatches(PackedBits bits, BlockState blocks, DecodedOutput output, ArchiveBlockBudget budget, CancellationToken token) {
        Tables tables = blocks.Tables!;
        MatchState matches = blocks.Matches;
        var main = new HuffmanLookup(tables.Main);
        while (true) {
            token.ThrowIfCancellationRequested();
            int symbol = main.Read(bits);
            if (symbol < Terminal) {
                output.Literal((byte)symbol);
            } else if (symbol > Filter) {
                output.Copy(matches.Read(symbol, tables, bits));
            } else if (symbol == Filter) {
                output.ReadFilter(bits.NextByte, matches, budget);
            } else {
                if (bits.Read(1) != 0) return true;
                blocks.NextHasHeader = bits.Read(1) != 0;
                return false;
            }
        }
    }

    /// <summary>Decodes a PPMd block. An escape byte introduces everything that is not a plain byte. Returns whether another
    /// block of the member follows.</summary>
    private static bool DecodeText(BlockState blocks, DecodedOutput output, ArchiveBlockBudget budget, CancellationToken token) {
        Compression.PpmdDecoder model = blocks.Model!;
        int escape = blocks.Escape;
        while (true) {
            token.ThrowIfCancellationRequested();
            int symbol = model.ReadRarSymbol();
            if (symbol != escape) {
                output.Literal((byte)symbol);
                continue;
            }
            switch (model.ReadRarSymbol()) {
                case 0:
                    return true;
                case 2:
                    // The range coder ends with the member, so the next one of a solid group needs a header.
                    blocks.NextHasHeader = true;
                    return false;
                case 3:
                    output.ReadFilter(model.ReadRarSymbol, blocks.Matches, budget);
                    break;
                case 4:
                    int distance = model.ReadRarSymbol() << 16;
                    distance |= model.ReadRarSymbol() << 8;
                    distance |= model.ReadRarSymbol();
                    output.Copy(new Match(distance + 2, model.ReadRarSymbol() + 32));
                    break;
                case 5:
                    output.Copy(new Match(1, model.ReadRarSymbol() + 4));
                    break;
                default:
                    output.Literal((byte)escape);
                    break;
            }
        }
    }

    private static OfficeInvalidFileException Invalid(string message) => ArchiveCorruption.Create(message);

    internal sealed class UnsupportedProfileException : NotSupportedException {
        internal UnsupportedProfileException(string message) : base(message) { }
        /// <summary>Whether the first table of the member was refused, before anything confirmed that its bytes are meaningful.</summary>
        internal bool AtStart { get; init; }
        /// <summary>Whether only the member's filter was refused. Its raw bytes were decoded, so a solid group can continue.
        /// Its checksum covers the filtered bytes and stays unchecked.</summary>
        internal bool KeepsHistory { get; init; }
    }

    /// <summary>Holds the verified compressed prefix state of one requested solid group.</summary>
    internal sealed class SolidState {
        private readonly History _history;
        private readonly BlockState _blocks = new();

        /// <summary>The group's first member sets the dictionary. The total covers every member that will be decoded.</summary>
        internal SolidState(int dictionary, long totalLength, long windowLimit) => _history = new History(dictionary, totalLength, windowLimit);

        /// <summary>A group starter has a cached fresh table, or its first header is read here. Each continuation begins at
        /// packed bit zero.</summary>
        internal void CopyVerified(Rar29Decoder? starter, bool startsGroup, Stream source, int padding, long length, uint expectedCrc, Stream privateOutput,
            ArchiveBlockBudget budget, CancellationToken token) {
            var bits = new PackedBits(source, token);
            if (starter != null) starter.ReadStart(bits, _blocks, budget, token);
            else if (!startsGroup && _blocks.IsNew) throw Invalid("A legacy RAR continuation has no verified preceding block.");
            else if (startsGroup || _blocks.NextHasHeader) ReadLeadingHeader(bits, _blocks, budget, token);
            var output = new DecodedOutput(privateOutput, length, _history, token);
            // A thrown decode discards this group. Only a verified member supplies the next table, model and hint.
            Decode(bits, source.Length, _blocks, output, expectedCrc, padding, budget, token);
            output.RequireSupported();
        }
    }

    /// <summary>What a block takes over from the blocks before it, in one member or in a solid group.</summary>
    private sealed class BlockState {
        internal MatchState Matches { get; } = new();
        /// <summary>The last LZ table. PPMd blocks leave it alone.</summary>
        internal Tables? Tables { get; private set; }
        internal Compression.PpmdDecoder? Model { get; private set; }
        internal int Escape { get; private set; } = 2;
        internal bool InText { get; private set; }
        internal bool IsNew => Tables == null && Model == null;
        /// <summary>Whether the next member of a solid group starts with a block header.</summary>
        internal bool NextHasHeader { get; set; }

        internal void Use(Tables tables) {
            Tables = tables;
            InText = false;
            Matches.ResetLowDistance();
        }

        internal void StartText(TextHeader header, PackedBits bits, ArchiveBlockBudget budget, CancellationToken token) {
            header.RequireModel(Model);
            if (header.Restarts && (Model == null || !Model.HasParameters(header.Order, header.ModelBytes)))
                Model = Compression.PpmdDecoder.CreateForRar(header.Order, header.ModelBytes, budget, token);
            if (header.Escape is int escape) Escape = escape;
            Model!.StartRarBlock(bits.NextByte, header.Restarts);
            InText = true;
        }
    }

    /// <summary>The bytes that open a PPMd block. A block either starts a new model or goes on with the last one.</summary>
    private readonly record struct TextHeader(bool Restarts, int Order, uint ModelBytes, int? Escape) {
        internal static TextHeader Read(PackedBits bits) {
            int flags = bits.Read(7), order = (flags & 31) + 1;
            bool restarts = (flags & 32) != 0;
            uint modelBytes = restarts ? (uint)(bits.Read(8) + 1) << 20 : 0;
            int? escape = (flags & 64) != 0 ? bits.Read(8) : null;
            return new TextHeader(restarts, order > 16 ? 16 + 3 * (order - 16) : order, modelBytes, escape);
        }

        internal void RequireModel(Compression.PpmdDecoder? current) {
            if (!Restarts && current == null) throw Invalid("A legacy RAR PPMd block continues a model that no earlier block started.");
            if (Restarts && Order < 2) throw Invalid("A legacy RAR PPMd block has an invalid model order.");
        }
    }

    /// <summary>A ring of decoded bytes for matches and for output that is not written yet. It starts small and grows with the
    /// decoded data, so a declared dictionary or length allocates nothing by itself.</summary>
    private sealed class History {
        internal const int StagingBytes = 65536;
        private readonly int _capacity, _dictionary;
        private readonly long _windowLimit;
        private long _total;

        internal History(int dictionary, long totalLength, long windowLimit) {
            _dictionary = dictionary;
            _windowLimit = windowLimit;
            _capacity = (int)Math.Max(1, Math.Min(totalLength, Math.Max(StagingBytes, Math.Min(dictionary, windowLimit))));
            Bytes = new byte[Math.Min(_capacity, StagingBytes)];
        }

        internal byte[] Bytes { get; private set; }
        internal int Capacity => _capacity;
        internal int Next { get; set; }

        /// <summary>Checks a distance against the dictionary, the caller's limit and the bytes decoded before the match.</summary>
        internal void CheckDistance(int distance, long pending) {
            if (distance < 1 || distance > _dictionary || distance > _total + pending)
                throw Invalid("A legacy RAR match distance exceeds the available history.");
            if (distance > _windowLimit) ArchiveLimits.Check(distance, _windowLimit, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
        }

        internal void Commit(int next) {
            _total += next - Next;
            Next = next;
        }

        /// <summary>Makes room at the end of the array, by growing it or by starting the ring over.</summary>
        internal void MakeRoom() {
            if (Bytes.Length == _capacity) {
                Next = 0;
                return;
            }
            var larger = new byte[(int)Math.Min(_capacity, 2L * Bytes.Length)];
            Buffer.BlockCopy(Bytes, 0, larger, 0, Bytes.Length);
            Bytes = larger;
        }
    }

    /// <summary>Writes one member's part of the history to its private destination and checks its length and CRC-32.</summary>
    private sealed class DecodedOutput {
        private readonly Stream _destination;
        private readonly History _history;
        private readonly CancellationToken _token;
        private readonly long _length;
        private FilterStage? _filters;
        private byte[] _bytes = Array.Empty<byte>();
        private uint _crc = OfficeCrc32.Begin();
        private long _remaining;
        // The bytes from the history's position to _next are not written yet. They are at _stop.
        private int _next, _stop;

        internal DecodedOutput(Stream destination, long length, History history, CancellationToken token) {
            _destination = destination;
            _length = _remaining = length;
            _history = history;
            _token = token;
            Continue();
        }

        internal void Literal(byte value) {
            RequireSpace(1);
            _bytes[_next++] = value;
            if (_next == _stop) Flush();
        }

        internal void Copy(Match match) {
            RequireSpace(match.Length);
            _history.CheckDistance(match.Distance, _next - _history.Next);
            for (int left = match.Length; left > 0;) {
                byte[] bytes = _bytes;
                int target = _next, source = target - match.Distance;
                if (source < 0) source += bytes.Length;
                int count = Math.Min(left, Math.Min(bytes.Length - source, _stop - target));
                if (match.Distance >= count && count >= 16) Buffer.BlockCopy(bytes, source, bytes, target, count);
                else for (int i = 0; i < count; i++) bytes[target + i] = bytes[source + i];
                left -= count;
                _next += count;
                if (_next == _stop) Flush();
            }
        }

        // Kept out of the decoding loop, which rarely needs it.
        [MethodImpl(MethodImplOptions.NoInlining)]
        internal void ReadFilter(Func<int> nextByte, MatchState matches, ArchiveBlockBudget budget) {
            // Ranges count from the bytes decoded so far, so the stage has to have seen all of them.
            if (_next != _history.Next) Flush();
            _filters ??= new FilterStage(_length - _remaining, _length, _history.Capacity, budget, Write, _token);
            _filters.ReadCommand(nextByte, matches.Programs ??= new FilterPrograms());
        }

        /// <summary>Reports a filter that can't be applied, once the member is decoded and its solid group can go on without it.</summary>
        internal void RequireSupported() {
            if (_filters?.Refusal is { } refusal) throw new UnsupportedProfileException(refusal) { KeepsHistory = true };
        }

        internal void Finish(uint expectedCrc) {
            if (_remaining != 0) throw Invalid("The legacy RAR block ended before its declared decoded size.");
            if (_filters != null) {
                if (_next != _history.Next) Flush();
                if (_filters.Refusal == null && OfficeCrc32.Complete(_crc) != expectedCrc)
                    throw Invalid("The legacy RAR member checksum does not match.");
                return;
            }
            int start = _history.Next, count = _next - start;
            if (OfficeCrc32.Complete(OfficeCrc32.Append(_crc, _bytes, start, count)) != expectedCrc)
                throw Invalid("The legacy RAR member checksum does not match.");
            _token.ThrowIfCancellationRequested();
            if (count != 0) _destination.Write(_bytes, start, count);
            _history.Commit(_next);
            _token.ThrowIfCancellationRequested();
        }

        private void RequireSpace(int count) {
            if (count > _remaining) throw Invalid("The legacy RAR block exceeds its declared decoded size.");
            _remaining -= count;
        }

        private void Flush() {
            _token.ThrowIfCancellationRequested();
            int start = _history.Next, count = _next - start;
            if (_filters == null) Write(_bytes, start, count);
            else _filters.Append(_bytes, start, count);
            _history.Commit(_next);
            if (_next == _bytes.Length) _history.MakeRoom();
            Continue();
        }

        private void Write(byte[] bytes, int offset, int count) {
            _crc = OfficeCrc32.Append(_crc, bytes, offset, count);
            _destination.Write(bytes, offset, count);
        }

        private void Continue() {
            _bytes = _history.Bytes;
            _next = _history.Next;
            _stop = Math.Min(_bytes.Length, _next + History.StagingBytes);
        }
    }
}
