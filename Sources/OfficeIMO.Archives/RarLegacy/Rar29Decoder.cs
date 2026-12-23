using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Decodes bounded general LZ blocks for one standalone legacy RAR version-29 member.</summary>
internal sealed partial class Rar29Decoder {
    private const int Terminal = 256;
    private const int Filter = 257;
    private readonly Tables? _first;

    private Rar29Decoder(Tables? first, int prefixBits) {
        _first = first;
        PrefixBits = prefixBits;
    }

    /// <summary>The bits before the body, or zero when the table was not kept and is read again with the content.</summary>
    internal int PrefixBits { get; }

    /// <summary>Checks the first table and returns the bytes it takes. The table itself is kept when <paramref name="keepTable"/> is set.</summary>
    internal static Rar29Decoder ReadPrefix(Stream source, bool keepTable, out int prefixBytes, CancellationToken token) {
        var bits = new PackedBits(source, token);
        Tables tables = ReadTables(bits, previous: null, token);
        int prefixBits = checked((int)bits.Position);
        prefixBytes = (prefixBits + 7) / 8;
        return keepTable ? new Rar29Decoder(tables, prefixBits) : new Rar29Decoder(null, 0);
    }

    /// <summary>Copies and verifies one member. The input starts at the byte containing its first body bit.</summary>
    internal void CopyVerified(Stream source, int dictionary, long length, uint expectedCrc, Stream privateOutput, ArchiveBlockBudget budget,
        CancellationToken token) {
        var bits = new PackedBits(source, token);
        bits.Read(PrefixBits % 8);
        Tables tables = _first ?? ReadLeadingTables(bits, previous: null, budget, token);
        var output = new DecodedOutput(privateOutput, length, new History(dictionary, length, budget.MaximumWindow), token);
        Decode(bits, source.Length, tables, new MatchState(), output, expectedCrc, padding: 0, budget, token);
        output.RequireSupported();
    }

    /// <summary>Copies and verifies one standalone member whose table was not read before. A decrypted stream can end in
    /// cipher padding with any content, up to <paramref name="padding"/> bytes.</summary>
    internal static void CopyVerified(Stream source, int padding, int dictionary, long length, uint expectedCrc, Stream privateOutput,
        ArchiveBlockBudget budget, CancellationToken token) {
        var bits = new PackedBits(source, token);
        Tables tables = ReadLeadingTables(bits, previous: null, budget, token);
        var output = new DecodedOutput(privateOutput, length, new History(dictionary, length, budget.MaximumWindow), token);
        Decode(bits, source.Length, tables, new MatchState(), output, expectedCrc, padding, budget, token);
        output.RequireSupported();
    }

    private static Tables ReadLeadingTables(PackedBits bits, Tables? previous, ArchiveBlockBudget budget, CancellationToken token) {
        budget.Charge(0, TableWork);
        try {
            return ReadTables(bits, previous, token);
        } catch (UnsupportedProfileException error) {
            throw new UnsupportedProfileException(error.Message) { AtStart = true };
        }
    }

    private static (Tables Tables, bool NextHasTable) Decode(PackedBits bits, long packedBytes, Tables tables, MatchState matches,
        DecodedOutput output, uint expectedCrc, int padding, ArchiveBlockBudget budget, CancellationToken token) {
        bool nextHasTable;
        var main = new HuffmanLookup(tables.Main);
        while (true) {
            token.ThrowIfCancellationRequested();
            int symbol = main.Read(bits);
            if (symbol < Terminal) {
                output.Literal((byte)symbol);
            } else if (symbol > Filter) {
                output.Copy(matches.Read(symbol, tables, bits));
            } else if (symbol == Terminal) {
                if (bits.Read(1) == 0) {
                    nextHasTable = bits.Read(1) != 0;
                    break;
                }
                bits.Read(bits.AlignmentBits);
                budget.Charge(0, TableWork);
                tables = ReadTables(bits, tables, token);
                main = new HuffmanLookup(tables.Main);
                matches.ResetLowDistance();
            } else {
                output.ReadFilter(bits, matches, budget);
            }
        }

        bool zeroBits = bits.Read(bits.AlignmentBits) == 0;
        if (packedBytes - bits.Position / 8 > padding || padding == 0 && !zeroBits)
            throw Invalid("The legacy RAR block has nonzero padding or extra packed bytes.");
        output.Finish(expectedCrc);
        return (tables, nextHasTable);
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
        private readonly MatchState _matches = new();
        private Tables? _tables;
        private bool _nextHasTable;

        /// <summary>The group's first member sets the dictionary. The total covers every member that will be decoded.</summary>
        internal SolidState(int dictionary, long totalLength, long windowLimit) => _history = new History(dictionary, totalLength, windowLimit);

        /// <summary>A group starter has a cached fresh table, or reads it here when it was encrypted. Each continuation begins at
        /// packed bit zero.</summary>
        internal void CopyVerified(Rar29Decoder? starter, bool startsGroup, Stream source, int padding, long length, uint expectedCrc, Stream privateOutput,
            ArchiveBlockBudget budget, CancellationToken token) {
            var bits = new PackedBits(source, token);
            Tables current;
            if (starter != null) {
                bits.Read(starter.PrefixBits % 8);
                current = starter._first ?? ReadLeadingTables(bits, previous: null, budget, token);
            } else if (startsGroup) {
                current = ReadLeadingTables(bits, previous: null, budget, token);
            } else {
                current = _tables ?? throw Invalid("A legacy RAR continuation has no verified preceding LZ table.");
                if (_nextHasTable) {
                    current = ReadLeadingTables(bits, current, budget, token);
                    _matches.ResetLowDistance();
                }
            }
            var output = new DecodedOutput(privateOutput, length, _history, token);
            // A thrown decode discards this group. Only a verified member supplies the next table and hint.
            (_tables, _nextHasTable) = Decode(bits, source.Length, current, _matches, output, expectedCrc, padding, budget, token);
            output.RequireSupported();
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
        internal void ReadFilter(PackedBits bits, MatchState matches, ArchiveBlockBudget budget) {
            // Ranges count from the bytes decoded so far, so the stage has to have seen all of them.
            if (_next != _history.Next) Flush();
            _filters ??= new FilterStage(_length - _remaining, _length, _history.Capacity, budget, Write, _token);
            _filters.ReadCommand(bits, matches.Programs ??= new FilterPrograms());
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
