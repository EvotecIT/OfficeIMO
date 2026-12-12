using System.Buffers.Binary;

namespace OfficeIMO.Archives.Compression;

/// <summary>Transforms branch operands over one continuous folder or block.</summary>
internal sealed partial class BranchFilter {
    private readonly bool _encode;
    private const int X86InstructionSize = 5;
    private const int WordSize = 4;
    private const int RecentRejectionMask = 0b111;
    private readonly ArchiveBranchFilter _kind;
    private readonly Action<byte[], int, int> _emit;
    private readonly byte[] _scratch = new byte[8192];
    private uint _address;
    private int _pending;
    private int _recentRejections;
    private bool _finished;
    private bool _faulted;

    internal static int Alignment(ArchiveBranchFilter kind) => kind switch {
        ArchiveBranchFilter.X86 => 1,
        ArchiveBranchFilter.ArmThumb or ArchiveBranchFilter.RiscV => 2,
        ArchiveBranchFilter.IA64 => 16,
        ArchiveBranchFilter.Arm or ArchiveBranchFilter.Arm64 or ArchiveBranchFilter.PowerPC or ArchiveBranchFilter.Sparc => 4,
        _ => throw new ArgumentOutOfRangeException(nameof(kind))
    };

    internal BranchFilter(ArchiveBranchFilter kind, uint startOffset, Action<byte[], int, int> emit, bool encode = false) {
        if (startOffset % Alignment(kind) != 0) throw new ArgumentOutOfRangeException(nameof(startOffset));
        _encode = encode;
        _emit = emit ?? throw new ArgumentNullException(nameof(emit));
        _kind = kind;
        _address = startOffset;
    }

    /// <summary>Consumes input without modifying its buffer or emitting an unresolved instruction tail.</summary>
    internal void Write(byte[] buffer, int offset, int count) {
        EnsureActive();
        if (buffer == null) throw new ArgumentNullException(nameof(buffer));
        if (offset < 0) throw new ArgumentOutOfRangeException(nameof(offset));
        if (count < 0 || count > buffer.Length - offset) throw new ArgumentOutOfRangeException(nameof(count));

        try {
            while (count != 0) {
                int take = Math.Min(count, _scratch.Length - _pending);
                Buffer.BlockCopy(buffer, offset, _scratch, _pending, take);
                int available = _pending + take;
                int decoded = _kind switch {
                    ArchiveBranchFilter.X86 => TransformX86(available),
                    ArchiveBranchFilter.IA64 => TransformBundles(available),
                    ArchiveBranchFilter.ArmThumb => TransformThumb(available),
                    ArchiveBranchFilter.RiscV => TransformRiscV(available),
                    _ => TransformWords(available)
                };
                _pending = available - decoded;
                if (decoded != 0) {
                    _emit(_scratch, 0, decoded);
                    Buffer.BlockCopy(_scratch, decoded, _scratch, 0, _pending);
                    _address = unchecked(_address + (uint)decoded);
                }
                offset += take;
                count -= take;
            }
        } catch {
            _faulted = true;
            throw;
        }
    }

    /// <summary>Emits the incomplete instruction tail unchanged at the end of the context.</summary>
    internal void Finish() {
        if (_finished) return;
        EnsureActive();
        try {
            if (_pending != 0) _emit(_scratch, 0, _pending);
            _pending = 0;
            _finished = true;
        } catch {
            _faulted = true;
            throw;
        }
    }

    private int TransformX86(int length) {
        int offset = 0;
        // Bits 0 through 2 record rejections one through three bytes before this offset.
        int recentRejections = _recentRejections;
        while (offset <= length - X86InstructionSize) {
            recentRejections &= RecentRejectionMask;
            if (_scratch[offset] is 0xe8 or 0xe9) {
                if (TryTransformX86(offset, recentRejections)) {
                    recentRejections = 0;
                    offset += X86InstructionSize;
                    continue;
                }
                recentRejections = (recentRejections << 1) | 1;
            } else {
                recentRejections <<= 1;
            }
            offset++;
        }
        _recentRejections = recentRejections;
        return offset;
    }

    private bool TryTransformX86(int offset, int recentRejections) {
        if (!IsCanonicalSignByte(_scratch[offset + 4])) return false;
        // Two prior rejections block conversion. A single rejection protects its high operand byte.
        if ((recentRejections & (recentRejections - 1)) != 0) return false;
        int protectedBytes = recentRejections switch {
            1 => 3,
            2 => 2,
            4 => 1,
            _ => 0
        };
        if (protectedBytes != 0 && IsCanonicalSignByte(_scratch[offset + protectedBytes])) return false;

        uint pc = Adjustment(unchecked(_address + (uint)offset + X86InstructionSize));
        uint operand = unchecked(ArchiveLittleEndian.Read32(_scratch, offset + 1) + pc);
        if (protectedBytes != 0 && IsCanonicalSignByte((byte)(operand >> ((protectedBytes - 1) * 8)))) {
            // The recode complements only the bytes up to the protected byte and applies the PC again.
            uint lowBits = (1U << (protectedBytes * 8)) - 1;
            operand = unchecked((operand ^ lowBits) + pc);
        }
        ArchiveLittleEndian.Write32(_scratch, offset + 1, SignExtend(operand, 25));
        return true;
    }

    private uint Adjustment(uint value) => _encode ? value : unchecked(0U - value);

    private int TransformWords(int length) {
        int complete = length - length % WordSize;
        for (int offset = 0; offset < complete; offset += WordSize) {
            uint word = ArchiveLittleEndian.Read32(_scratch, offset);
            uint address = unchecked(_address + (uint)offset);
            uint decoded = _kind switch {
                ArchiveBranchFilter.Arm => TransformArm(word, address),
                ArchiveBranchFilter.Arm64 => TransformArm64(word, address),
                _ => BinaryPrimitives.ReverseEndianness(TransformBigEndian(BinaryPrimitives.ReverseEndianness(word), address))
            };
            if (decoded != word) ArchiveLittleEndian.Write32(_scratch, offset, decoded);
        }
        return complete;
    }

    private uint TransformArm(uint word, uint address) {
        const uint Opcode = 0xeb00_0000;
        const uint ImmediateMask = 0x00ff_ffff;
        if ((word & ~ImmediateMask) != Opcode) return word;
        uint pc = unchecked(address + 8U);
        return Opcode | (unchecked(word + Adjustment(pc >> 2)) & ImmediateMask);
    }

    private uint TransformArm64(uint word, uint address) {
        const uint BlOpcode = 0x9400_0000;
        const uint BlImmediateMask = 0x03ff_ffff;
        if ((word & ~BlImmediateMask) == BlOpcode)
            return BlOpcode | (unchecked(word + Adjustment(address >> 2)) & BlImmediateMask);

        const uint AdrpOpcode = 0x9000_0000;
        const uint AdrpOpcodeMask = 0x9f00_0000;
        if ((word & AdrpOpcodeMask) != AdrpOpcode) return word;

        const uint AdrpImmediateMask = 0x001f_ffff;
        const uint AdrpUpperImmediateMask = AdrpImmediateMask & ~3U;
        const uint AdrpPreserved = AdrpOpcodeMask | 31U; // Opcode and destination register.
        uint pages = ((word >> 29) & 3U) | ((word >> 3) & AdrpUpperImmediateMask);
        if ((SignExtend(pages, 18) & AdrpImmediateMask) != pages) return word;

        uint restoredPages = SignExtend(unchecked(pages + Adjustment(address >> 12)), 18);
        return (word & AdrpPreserved) | ((restoredPages & 3U) << 29) | ((restoredPages & AdrpUpperImmediateMask) << 3);
    }

    private static bool IsCanonicalSignByte(byte value) => value is 0 or 0xff;

    private static uint SignExtend(uint value, int width) {
        int shift = 32 - width;
        return unchecked((uint)((int)(value << shift) >> shift));
    }

    private void EnsureActive() {
        if (_finished || _faulted) throw new InvalidOperationException("The branch filter has finished or failed.");
    }
}
