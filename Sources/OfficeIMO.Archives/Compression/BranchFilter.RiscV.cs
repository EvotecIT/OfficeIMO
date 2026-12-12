using System.Buffers.Binary;

namespace OfficeIMO.Archives.Compression;

internal sealed partial class BranchFilter {
    private int TransformRiscV(int length) {
        int offset = 0;
        // JAL also requires the full lookahead, even though it consumes only one word.
        while (offset <= length - 8) {
            uint word = ArchiveLittleEndian.Read32(_scratch, offset);
            uint pc = unchecked(_address + (uint)offset);
            if ((word & 0xfff) is 0xef or 0x2ef) {
                ArchiveLittleEndian.Write32(_scratch, offset, TransformJal(word, pc));
                offset += 4;
            } else if ((word & 127) == 0x17) {
                offset += TransformAuipc(offset, word, pc);
            } else {
                offset += 2;
            }
        }
        return offset;
    }

    private uint TransformJal(uint word, uint pc) {
        uint opcode = word & 0xfff;
        if (_encode) {
            uint relative = ((word >> 11) & 0x100000) | (word & 0xff000)
                | ((word >> 9) & 0x800) | ((word >> 20) & 0x7fe);
            uint target = unchecked(relative + pc) >> 1;
            return opcode | ((target >> 4) & 0xf000) | ((target & 0xff00) << 8) | (target << 24);
        }
        uint absolute = ((word & 0xf000) << 4) | ((word >> 8) & 0xff00) | (word >> 24);
        uint delta = unchecked((absolute << 1) - pc);
        return opcode | ((delta & 0x100000) << 11) | (delta & 0xff000)
            | ((delta & 0x800) << 9) | ((delta & 0x7fe) << 20);
    }

    private int TransformAuipc(int offset, uint word, uint pc) {
        uint next = ArchiveLittleEndian.Read32(_scratch, offset + 4);
        uint register = (word >> 7) & 31;
        uint first, second;
        if (register is 0 or 2) {
            // The marker carries the following instruction's opcode and base register.
            uint suffix = word >> 12;
            uint original = suffix >> 15;
            if (register != 2 || original is 0 or 2 || (suffix & 3) != 3) return 4;
            uint delta = _encode ? next : unchecked(BinaryPrimitives.ReverseEndianness(next) - pc);
            uint upper = _encode ? delta : unchecked(delta + 0x800);
            first = (upper & 0xfffff000) | (original << 7) | 0x17;
            second = (delta << 20) | suffix;
        } else {
            if ((next & 3) != 3 || ((next >> 15) & 31) != register) return 6;
            first = (next << 12) | 0x117;
            uint upper = word & 0xfffff000;
            // Decoding an ordinary pair restores an escaped marker without address arithmetic.
            second = _encode
                ? BinaryPrimitives.ReverseEndianness(unchecked(pc + upper + SignExtend(next >> 20, 12)))
                : upper | (next >> 20);
        }
        ArchiveLittleEndian.Write32(_scratch, offset, first);
        ArchiveLittleEndian.Write32(_scratch, offset + 4, second);
        return 8;
    }
}
