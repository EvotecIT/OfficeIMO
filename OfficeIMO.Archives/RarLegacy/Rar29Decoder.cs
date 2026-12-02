using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Decodes bounded general LZ blocks for one standalone legacy RAR version-29 member.</summary>
internal sealed partial class Rar29Decoder {
    private const int Terminal = 256;
    private const int Filter = 257;
    private const int WindowSize = 65536;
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
    internal void CopyVerified(Stream source, long length, uint expectedCrc, Stream privateOutput, ArchiveBlockBudget budget,
        CancellationToken token) {
        var bits = new PackedBits(source, token);
        bits.Read(PrefixBits % 8);
        var output = new DecodedOutput(privateOutput, length, budget.MaximumWindow, token);
        var matches = new MatchState();
        Tables tables = _first;
        while (true) {
            token.ThrowIfCancellationRequested();
            int symbol = tables.Main.Read(bits);
            if (symbol < Terminal) {
                output.Literal((byte)symbol);
            } else if (symbol == Terminal) {
                if (bits.Read(1) == 0) {
                    bits.Read(1); // The next member's table state does not apply to a standalone member.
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

        if (bits.Read(bits.AlignmentBits) != 0 || bits.Position / 8 != source.Length)
            throw Invalid("The legacy RAR block has nonzero padding or extra packed bytes.");
        output.Finish(expectedCrc);
    }

    private static InvalidDataException Invalid(string message) => new(message);

    internal sealed class UnsupportedProfileException : NotSupportedException {
        internal UnsupportedProfileException(string message) : base(message) { }
    }

    /// <summary>Keeps match history across table changes, separately from output staging when the caller caps it.</summary>
    private sealed class DecodedOutput {
        private readonly Stream _destination;
        private readonly long _length, _window;
        private readonly CancellationToken _token;
        private readonly byte[] _buffer;
        private readonly byte[]? _limitedHistory;
        private uint _crc = OfficePngCrc32.Begin();
        private long _produced;
        private int _next;
        private int _nextHistory;

        internal DecodedOutput(Stream destination, long length, long window, CancellationToken token) {
            _destination = destination;
            _length = length;
            _window = window;
            _token = token;
            int capacity = (int)Math.Min(WindowSize, length);
            _buffer = new byte[capacity];
            // With a full window the output ring already retains enough history for a match.
            if (window < capacity) _limitedHistory = new byte[(int)window];
        }

        internal void Literal(byte value) {
            RequireSpace(1);
            Append(value);
        }

        internal void Copy(Match match) {
            RequireSpace(match.Length);
            if (match.Distance < 1 || match.Distance > WindowSize || match.Distance > _produced)
                throw Invalid("A legacy RAR match distance exceeds the available history.");
            ArchiveLimits.Check(match.Distance, _window, nameof(ArchiveReadOptions.MaxWindowBytes));
            byte[] history = _limitedHistory ?? _buffer;
            int source = (_limitedHistory == null ? _next : _nextHistory) - match.Distance;
            if (source < 0) source += history.Length;
            for (int i = 0; i < match.Length; i++) {
                Append(history[source++]);
                if (source == history.Length) source = 0;
            }
        }

        internal void Finish(uint expectedCrc) {
            if (_produced != _length) throw Invalid("The legacy RAR block ended before its declared decoded size.");
            if (OfficePngCrc32.Complete(OfficePngCrc32.Append(_crc, _buffer, 0, _next)) != expectedCrc)
                throw Invalid("The legacy RAR member checksum does not match.");
            _token.ThrowIfCancellationRequested();
            if (_next != 0) _destination.Write(_buffer, 0, _next);
            _token.ThrowIfCancellationRequested();
        }

        private void RequireSpace(int count) {
            if (count > _length - _produced) throw Invalid("The legacy RAR block exceeds its declared decoded size.");
        }

        private void Append(byte value) {
            if (_limitedHistory is { } history) {
                history[_nextHistory++] = value;
                if (_nextHistory == history.Length) _nextHistory = 0;
            }
            _buffer[_next++] = value;
            _produced++;
            if (_next != _buffer.Length) return;
            _token.ThrowIfCancellationRequested();
            _crc = OfficePngCrc32.Append(_crc, _buffer, 0, _next);
            _destination.Write(_buffer, 0, _next);
            _next = 0;
        }
    }
}
