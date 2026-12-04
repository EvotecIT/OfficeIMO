namespace OfficeIMO.Archives.Compression;

internal enum BranchFilterKind {
    X86,
    Arm,
    Arm64
}

/// <summary>Restores branch-relative operands over one continuous filter context.</summary>
internal sealed class BranchFilterDecoder {
    private const int X86InstructionSize = 5;
    private const int WordSize = 4;
    private const int RecentRejectionMask = 0b111;
    private readonly BranchFilterKind _kind;
    private readonly Action<byte[], int, int> _emit;
    private readonly byte[] _scratch = new byte[8192];
    private uint _address;
    private int _pending;
    private int _recentRejections;
    private bool _finished;
    private bool _faulted;

    /// <summary>Starts a filter context at the supplied address. The emitter borrows the buffer for the duration of each call.</summary>
    internal BranchFilterDecoder(BranchFilterKind kind, uint startOffset, Action<byte[], int, int> emit) {
        if (kind is not (BranchFilterKind.X86 or BranchFilterKind.Arm or BranchFilterKind.Arm64))
            throw new ArgumentOutOfRangeException(nameof(kind));
        if (kind != BranchFilterKind.X86 && (startOffset & (WordSize - 1)) != 0)
            throw new ArgumentOutOfRangeException(nameof(startOffset), "The ARM filter start must be four-byte aligned.");
        _emit = emit ?? throw new ArgumentNullException(nameof(emit));
        _kind = kind;
        _address = startOffset;
    }

    /// <summary>Consumes compressed-coder output without modifying its buffer or emitting an unresolved instruction tail.</summary>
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
                int decoded = _kind == BranchFilterKind.X86 ? DecodeX86(available) : DecodeWords(available);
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

    private int DecodeX86(int length) {
        int offset = 0;
        // Bits 0 through 2 record rejections one through three bytes before this offset.
        int recentRejections = _recentRejections;
        while (offset <= length - X86InstructionSize) {
            recentRejections &= RecentRejectionMask;
            if (_scratch[offset] is 0xe8 or 0xe9) {
                if (TryDecodeX86(offset, recentRejections)) {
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

    private bool TryDecodeX86(int offset, int recentRejections) {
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

        uint pc = unchecked(_address + (uint)offset + X86InstructionSize);
        uint operand = unchecked(ArchiveLittleEndian.Read32(_scratch, offset + 1) - pc);
        if (protectedBytes != 0 && IsCanonicalSignByte((byte)(operand >> ((protectedBytes - 1) * 8)))) {
            // The recode complements only the bytes up to the protected byte and subtracts the PC again.
            uint lowBits = (1U << (protectedBytes * 8)) - 1;
            operand = unchecked((operand ^ lowBits) - pc);
        }
        ArchiveLittleEndian.Write32(_scratch, offset + 1, SignExtend(operand, 25));
        return true;
    }

    private int DecodeWords(int length) {
        int complete = length - length % WordSize;
        for (int offset = 0; offset < complete; offset += WordSize) {
            uint word = ArchiveLittleEndian.Read32(_scratch, offset);
            uint address = unchecked(_address + (uint)offset);
            uint decoded = _kind == BranchFilterKind.Arm ? DecodeArm(word, address) : DecodeArm64(word, address);
            if (decoded != word) ArchiveLittleEndian.Write32(_scratch, offset, decoded);
        }
        return complete;
    }

    private static uint DecodeArm(uint word, uint address) {
        const uint Opcode = 0xeb00_0000;
        const uint ImmediateMask = 0x00ff_ffff;
        if ((word & ~ImmediateMask) != Opcode) return word;
        uint pc = unchecked(address + 8U);
        return Opcode | (unchecked(word - (pc >> 2)) & ImmediateMask);
    }

    private static uint DecodeArm64(uint word, uint address) {
        const uint BlOpcode = 0x9400_0000;
        const uint BlImmediateMask = 0x03ff_ffff;
        if ((word & ~BlImmediateMask) == BlOpcode)
            return BlOpcode | (unchecked(word - (address >> 2)) & BlImmediateMask);

        const uint AdrpOpcode = 0x9000_0000;
        const uint AdrpOpcodeMask = 0x9f00_0000;
        if ((word & AdrpOpcodeMask) != AdrpOpcode) return word;

        const uint AdrpImmediateMask = 0x001f_ffff;
        const uint AdrpUpperImmediateMask = AdrpImmediateMask & ~3U;
        const uint AdrpPreserved = AdrpOpcodeMask | 31U; // Opcode and destination register.
        uint pages = ((word >> 29) & 3U) | ((word >> 3) & AdrpUpperImmediateMask);
        if ((SignExtend(pages, 18) & AdrpImmediateMask) != pages) return word;

        uint restoredPages = SignExtend(unchecked(pages - (address >> 12)), 18);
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
