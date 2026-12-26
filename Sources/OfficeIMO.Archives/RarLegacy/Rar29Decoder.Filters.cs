using OfficeIMO.Archives.Rar5;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class Rar29Decoder {
    internal enum FilterKind { Unsupported, X86Calls, X86CallsAndJumps, Rgb, Audio, Delta }

    /// <summary>One filter program of a member or solid group. Its body is only used to recognise it.</summary>
    internal sealed class FilterProgram {
        internal FilterProgram(FilterKind kind, string? refusal = null) {
            Kind = kind;
            Refusal = refusal;
        }

        internal FilterKind Kind { get; }
        internal string? Refusal { get; }
        /// <summary>The length of the program's last range, which a later command can leave out.</summary>
        internal uint LastLength { get; set; }

        internal static FilterProgram Recognise(byte[] body) {
            byte check = 0;
            for (int i = 1; i < body.Length; i++) check ^= body[i];
            if (check != body[0]) throw Invalid("A legacy RAR filter program does not match its check byte.");
            uint crc = OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), body, 0, body.Length));
            return (body.Length, crc) switch {
                (53, 0xad576887) => new FilterProgram(FilterKind.X86Calls),
                (57, 0x3cd7e57e) => new FilterProgram(FilterKind.X86CallsAndJumps),
                (149, 0x1c2c5dc8) => new FilterProgram(FilterKind.Rgb),
                (216, 0xbc85e701) => new FilterProgram(FilterKind.Audio),
                (29, 0x0e06077d) => new FilterProgram(FilterKind.Delta),
                (120, 0x3769893f) => new FilterProgram(FilterKind.Unsupported, "The legacy RAR member uses the Itanium filter, which is not supported."),
                _ => new FilterProgram(FilterKind.Unsupported, FormattableString.Invariant(
                    $"The legacy RAR member uses an unknown filter, which is not supported. Its program has {body.Length} bytes and CRC-32 {crc:X8}."))
            };
        }
    }

    /// <summary>The programs that filter commands refer to by number. A solid group keeps them from member to member.</summary>
    internal sealed class FilterPrograms {
        private const int MaximumPrograms = 1024;
        private readonly List<FilterProgram> _known = new();
        private int _current;

        internal void Clear() {
            _known.Clear();
            _current = 0;
        }

        /// <summary>Returns the program with this index, or null when the command has to bring a new one.</summary>
        internal FilterProgram? Select(uint? index) {
            if (index > _known.Count) throw Invalid("A legacy RAR filter command skips a program number.");
            if (index is uint selected) _current = (int)selected;
            return _current < _known.Count ? _known[_current] : null;
        }

        internal void Add(FilterProgram program) {
            if (_known.Count == MaximumPrograms) throw Invalid("The legacy RAR member defines too many filter programs.");
            _known.Add(program);
        }
    }

    /// <summary>Applies filters between the raw decoded bytes and the member's output. Only the range being filtered is buffered.
    /// The ranges have to be in order and apart, as RAR writes them.</summary>
    internal sealed class FilterStage {
        private const uint MaximumStart = 4 * 1024 * 1024;
        private const int MaximumPending = 8192, MaximumProgramBytes = 65536, MaximumGlobalBytes = 8192, CommandWork = 64;
        private readonly long _length, _historyBytes;
        private readonly ArchiveBlockBudget _budget;
        private readonly Action<byte[], int, int> _write;
        private readonly CancellationToken _token;
        private readonly Queue<Range> _ranges = new();
        private byte[] _raw = Array.Empty<byte>(), _result = Array.Empty<byte>();
        private long _position, _end, _rawBytes, _resultBytes;
        private int _filled;

        internal FilterStage(long position, long length, long historyBytes, ArchiveBlockBudget budget, Action<byte[], int, int> write,
            CancellationToken token) {
            _position = position;
            _length = length;
            _historyBytes = historyBytes;
            _budget = budget;
            _write = write;
            _token = token;
        }

        /// <summary>Why the member can't be read, once one of its ranges needs an unsupported program. Nothing more is written then.</summary>
        internal string? Refusal { get; private set; }

        /// <summary>Reads one command. Every raw byte decoded before it must have been appended.</summary>
        internal void ReadCommand(Func<int> nextByte, FilterPrograms programs) {
            _token.ThrowIfCancellationRequested();
            int flags = nextByte(), size = (flags & 7) + 1;
            if (size == 7) size = nextByte() + 7;
            else if (size == 8) size = nextByte() << 8 | nextByte();
            _budget.Charge(0, CommandWork + size);
            var bytes = new byte[size];
            for (int i = 0; i < bytes.Length; i++) bytes[i] = (byte)nextByte();
            using var source = new MemoryStream(bytes, writable: false);
            // The command has its own bit sequence. Bits left at its end mean nothing.
            var block = new PackedBits(source, _token);

            uint? index = null;
            if ((flags & 0x80) != 0) {
                uint number = ReadNumber(block);
                if (number == 0) {
                    programs.Clear();
                    DropRanges();
                }
                index = number == 0 ? 0 : number - 1;
            }
            FilterProgram? program = programs.Select(index);
            uint start = ReadNumber(block);
            if ((flags & 0x40) != 0) start = unchecked(start + 258);
            uint? length = (flags & 0x20) != 0 ? ReadNumber(block) : null;
            int mask = (flags & 0x10) != 0 ? block.Read(7) : 0;
            uint first = 0, second = 0;
            for (int register = 0; register < 7; register++) {
                if ((mask >> register & 1) == 0) continue;
                uint value = ReadNumber(block);
                if (register == 0) first = value;
                else if (register == 1) second = value;
            }
            if (program == null) {
                program = FilterProgram.Recognise(ReadBytes(block, size, 1, MaximumProgramBytes));
                programs.Add(program);
            }
            if ((flags & 8) != 0) ReadBytes(block, size, 0, MaximumGlobalBytes);
            if (mask > 3 && program.Kind != FilterKind.Unsupported) throw Invalid("A legacy RAR filter command sets an unexpected register.");

            program.LastLength = length ?? program.LastLength;
            Add(program, start, program.LastLength, first, second);
        }

        /// <summary>Queues a range that starts this many bytes after the current position.</summary>
        internal void Add(FilterProgram program, uint start, uint length, uint first, uint second) {
            if (start >= MaximumStart) throw Invalid("A legacy RAR filter starts too far ahead.");
            long begin = _position + start;
            if (length == 0 || begin >= _length || Refusal != null) return;
            if (begin < _end) throw Invalid("Legacy RAR filter ranges overlap or are out of order.");
            if (length > _length - begin) throw Invalid("A legacy RAR filter range passes the end of its member.");
            if (_ranges.Count == MaximumPending) throw Invalid("The legacy RAR member has too many pending filter ranges.");
            if (program.Kind != FilterKind.Unsupported) {
                bool inPlace = program.Kind is FilterKind.X86Calls or FilterKind.X86CallsAndJumps;
                bool valid = length <= (inPlace ? 245760 : 131072) && program.Kind switch {
                    FilterKind.Delta => first is >= 1 and <= 1024,
                    FilterKind.Audio => first is >= 1 and <= 128,
                    FilterKind.Rgb => first >= 6 && first % 3 == 0 && first <= length + 3 && second <= 2,
                    _ => true
                };
                if (!valid) throw Invalid("A legacy RAR filter has a length or parameter that RAR does not use.");
                _rawBytes = Math.Max(_rawBytes, length);
                if (!inPlace) _resultBytes = Math.Max(_resultBytes, length);
                ArchiveLimits.Check(_historyBytes + _rawBytes + _resultBytes, _budget.MaximumWindow, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
                _budget.Charge(0, 3L * length);
            }
            _end = begin + length;
            _ranges.Enqueue(new Range(program, begin, unchecked((int)length), unchecked((int)first), unchecked((int)second)));
        }

        /// <summary>Passes on raw bytes, and holds back those of the first range until it is complete.</summary>
        internal void Append(byte[] bytes, int offset, int count) {
            while (count > 0) {
                int take = count;
                if (Refusal != null) {
                    _position += count;
                    return;
                }
                if (_ranges.Count == 0 || _position < _ranges.Peek().Start) {
                    if (_ranges.Count != 0) take = (int)Math.Min(count, _ranges.Peek().Start - _position);
                    _write(bytes, offset, take);
                } else {
                    Range range = _ranges.Peek();
                    if (range.Program.Refusal is { } refusal) {
                        Refusal = refusal;
                        continue;
                    }
                    if (_raw.Length < range.Length) _raw = new byte[range.Length];
                    take = Math.Min(count, range.Length - _filled);
                    Buffer.BlockCopy(bytes, offset, _raw, _filled, take);
                    _filled += take;
                    if (_filled == range.Length) Apply(_ranges.Dequeue());
                }
                _position += take;
                offset += take;
                count -= take;
            }
        }

        private void Apply(Range range) {
            _token.ThrowIfCancellationRequested();
            byte[] output = _raw;
            if (range.Program.Kind is FilterKind.X86Calls or FilterKind.X86CallsAndJumps) {
                RarLegacyFilters.ApplyX86(_raw, range.Length, range.Start, range.Program.Kind == FilterKind.X86CallsAndJumps, _token);
            } else {
                if (_result.Length < range.Length) _result = new byte[range.Length];
                output = _result;
                if (range.Program.Kind == FilterKind.Delta) Rar5Filters.ApplyDelta(_raw, output, range.Length, range.First, _token);
                else if (range.Program.Kind == FilterKind.Audio) RarLegacyFilters.ApplyAudio(_raw, output, range.Length, range.First, _token);
                else RarLegacyFilters.ApplyRgb(_raw, output, range.Length, range.First, range.Second, _token);
            }
            _filled = 0;
            _write(output, 0, range.Length);
        }

        /// <summary>Forgets the pending ranges. Bytes held back for the first one stay as they are.</summary>
        private void DropRanges() {
            if (_filled != 0) _write(_raw, 0, _filled);
            _filled = 0;
            _ranges.Clear();
            _end = 0;
        }

        private static uint ReadNumber(PackedBits block) {
            switch (block.Read(2)) {
                case 0: return (uint)block.Read(4);
                case 1:
                    int value = block.Read(8);
                    // A small value in this form stands for a number just below 2^32.
                    return value >= 16 ? (uint)value : 0xffffff00 + (uint)(16 * value + block.Read(4));
                case 2: return (uint)block.Read(16);
                default: return (uint)block.Read(16) << 16 | (uint)block.Read(16);
            }
        }

        private static byte[] ReadBytes(PackedBits block, int blockBytes, int minimum, int maximum) {
            uint count = ReadNumber(block);
            if (count < minimum || count > maximum || count > (8L * blockBytes - block.Position) / 8)
                throw Invalid("A legacy RAR filter command holds data of an invalid size.");
            var bytes = new byte[count];
            for (int i = 0; i < bytes.Length; i++) bytes[i] = (byte)block.Read(8);
            return bytes;
        }

        private readonly record struct Range(FilterProgram Program, long Start, int Length, int First, int Second);
    }
}
