using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Decodes bounded general LZ blocks for one standalone legacy RAR version-29 member.</summary>
internal sealed partial class Rar29Decoder {
    private const int Terminal = 256;
    private const int Filter = 257;
    internal const int WindowSize = 131072;
    private readonly Tables _first;

    private Rar29Decoder(Tables first, int prefixBits) {
        _first = first;
        PrefixBits = prefixBits;
    }

    internal int PrefixBits { get; }

    internal static Rar29Decoder ReadPrefix(Stream source, CancellationToken token) {
        var bits = new PackedBits(source, token);
        Tables tables = ReadTables(bits, previous: null, token);
        return new Rar29Decoder(tables, checked((int)bits.Position));
    }

    /// <summary>Copies and verifies one member. The input starts at the byte containing its first body bit.</summary>
    internal void CopyVerified(Stream source, int dictionary, long length, uint expectedCrc, Stream privateOutput, ArchiveBlockBudget budget,
        CancellationToken token) {
        var bits = new PackedBits(source, token);
        bits.Read(PrefixBits % 8);
        var output = new DecodedOutput(privateOutput, dictionary, length, budget.MaximumWindow, token);
        Decode(bits, source.Length, _first, new MatchState(), output, expectedCrc, padding: 0, budget, token);
    }

    /// <summary>Copies and verifies one standalone member whose table was not read before. A decrypted stream can end in
    /// cipher padding with any content, up to <paramref name="padding"/> bytes.</summary>
    internal static void CopyVerified(Stream source, int padding, int dictionary, long length, uint expectedCrc, Stream privateOutput,
        ArchiveBlockBudget budget, CancellationToken token) {
        var bits = new PackedBits(source, token);
        Tables tables = ReadLeadingTables(bits, previous: null, budget, token);
        var output = new DecodedOutput(privateOutput, dictionary, length, budget.MaximumWindow, token);
        Decode(bits, source.Length, tables, new MatchState(), output, expectedCrc, padding, budget, token);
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
        while (true) {
            token.ThrowIfCancellationRequested();
            int symbol = tables.Main.Read(bits);
            if (symbol < Terminal) {
                output.Literal((byte)symbol);
            } else if (symbol == Terminal) {
                if (bits.Read(1) == 0) {
                    nextHasTable = bits.Read(1) != 0;
                    break;
                }
                bits.Read(bits.AlignmentBits);
                budget.Charge(0, TableWork);
                tables = ReadTables(bits, tables, token);
                matches.ResetLowDistance();
            } else if (symbol == Filter) {
                throw new UnsupportedProfileException("A legacy RAR version-29 filter command is outside the supported profile.");
            } else {
                output.Copy(matches.Read(symbol, tables, bits));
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
    }

    /// <summary>Holds the verified compressed prefix state of one requested solid group.</summary>
    internal sealed class SolidState {
        private readonly RetainedHistory _history;
        private readonly MatchState _matches = new();
        private Tables? _tables;
        private bool _nextHasTable;

        internal SolidState(int historyCapacity) => _history = new RetainedHistory(historyCapacity);

        /// <summary>A group starter has a cached fresh table, or reads it here when it was encrypted. Each continuation begins at
        /// packed bit zero.</summary>
        internal void CopyVerified(Rar29Decoder? starter, bool startsGroup, Stream source, int padding, int dictionary, long length, uint expectedCrc, Stream privateOutput,
            ArchiveBlockBudget budget, CancellationToken token) {
            var bits = new PackedBits(source, token);
            Tables current;
            if (starter != null) {
                bits.Read(starter.PrefixBits % 8);
                current = starter._first;
            } else if (startsGroup) {
                current = ReadLeadingTables(bits, previous: null, budget, token);
            } else {
                current = _tables ?? throw Invalid("A legacy RAR continuation has no verified preceding LZ table.");
                if (_nextHasTable) {
                    current = ReadLeadingTables(bits, current, budget, token);
                    _matches.ResetLowDistance();
                }
            }
            var output = new DecodedOutput(privateOutput, dictionary, length, budget.MaximumWindow, token, _history);
            // A thrown decode discards this group. Only a verified member supplies the next table and hint.
            (_tables, _nextHasTable) = Decode(bits, source.Length, current, _matches, output, expectedCrc, padding, budget, token);
        }
    }

    private sealed class RetainedHistory(int capacity) {
        private readonly byte[] _bytes = new byte[capacity];
        private int _next;
        internal int ValidHistory { get; private set; }
        internal byte[] Bytes => _bytes;
        internal int Next => _next;

        internal void Append(byte value) {
            _bytes[_next++] = value;
            if (_next == _bytes.Length) _next = 0;
            if (ValidHistory < WindowSize) ValidHistory++;
        }
    }

    /// <summary>Keeps match history across table changes, separately from output staging when the caller caps it.</summary>
    private sealed class DecodedOutput {
        private readonly Stream _destination;
        private readonly long _length, _window;
        private readonly int _dictionary;
        private readonly CancellationToken _token;
        private readonly byte[] _buffer;
        private readonly RetainedHistory? _history;
        private uint _crc = OfficeCrc32.Begin();
        private long _produced;
        private int _next;

        internal DecodedOutput(Stream destination, int dictionary, long length, long window, CancellationToken token, RetainedHistory? history = null) {
            _destination = destination;
            _length = length;
            _window = window;
            _dictionary = Math.Min(dictionary, WindowSize);
            _token = token;
            int capacity = (int)Math.Min(_dictionary, length);
            _buffer = new byte[capacity];
            // With a full window the output ring already retains enough history for a match.
            _history = history ?? (window < capacity ? new RetainedHistory((int)window) : null);
        }

        internal void Literal(byte value) {
            RequireSpace(1);
            Append(value);
        }

        internal void Copy(Match match) {
            RequireSpace(match.Length);
            long available = _history?.ValidHistory ?? _produced;
            if (match.Distance < 1 || match.Distance > _dictionary || match.Distance > available)
                throw Invalid("A legacy RAR match distance exceeds the available history.");
            ArchiveLimits.Check(match.Distance, _window, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
            byte[] history = _history?.Bytes ?? _buffer;
            int source = (_history?.Next ?? _next) - match.Distance;
            if (source < 0) source += history.Length;
            for (int i = 0; i < match.Length; i++) {
                Append(history[source++]);
                if (source == history.Length) source = 0;
            }
        }

        internal void Finish(uint expectedCrc) {
            if (_produced != _length) throw Invalid("The legacy RAR block ended before its declared decoded size.");
            if (OfficeCrc32.Complete(OfficeCrc32.Append(_crc, _buffer, 0, _next)) != expectedCrc)
                throw Invalid("The legacy RAR member checksum does not match.");
            _token.ThrowIfCancellationRequested();
            if (_next != 0) _destination.Write(_buffer, 0, _next);
            _token.ThrowIfCancellationRequested();
        }

        private void RequireSpace(int count) {
            if (count > _length - _produced) throw Invalid("The legacy RAR block exceeds its declared decoded size.");
        }

        private void Append(byte value) {
            _history?.Append(value);
            _buffer[_next++] = value;
            _produced++;
            if (_next != _buffer.Length) return;
            _token.ThrowIfCancellationRequested();
            _crc = OfficeCrc32.Append(_crc, _buffer, 0, _next);
            _destination.Write(_buffer, 0, _next);
            _next = 0;
        }
    }
}
