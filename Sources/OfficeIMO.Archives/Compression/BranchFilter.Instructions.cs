namespace OfficeIMO.Archives.Compression;

internal sealed partial class BranchFilter {
    private uint TransformBigEndian(uint word, uint address) {
        if (_kind == ArchiveBranchFilter.PowerPC) {
            const uint field = 0x03ff_fffc;
            if ((word & ~field) != 0x4800_0001) return word;
            return (word & ~field) | (unchecked(word + Adjustment(address)) & field);
        }

        // SPARC CALL only when the 30-bit displacement is a sign-extended 23-bit value.
        const uint displacement = 0x3fff_ffff;
        uint value = word & displacement;
        if ((word >> 30) != 1 || (SignExtend(value, 23) & displacement) != value) return word;
        return 0x4000_0000 | (SignExtend(unchecked(value + Adjustment(address >> 2)), 23) & displacement);
    }

    private int TransformThumb(int length) {
        int offset = 0;
        while (offset <= length - 4) {
            uint high = ArchiveLittleEndian.Read16(_scratch, offset);
            uint low = ArchiveLittleEndian.Read16(_scratch, offset + 2);
            if ((high >> 11) != 30 || (low >> 11) != 31) {
                offset += 2;
                continue;
            }
            uint target = (high << 11) | (low & 0x7ff);
            uint pc = unchecked(_address + (uint)offset + 4);
            target = unchecked(target + Adjustment(pc >> 1));
            ArchiveLittleEndian.Write16(_scratch, offset, (ushort)(0xf000 | ((target >> 11) & 0x7ff)));
            ArchiveLittleEndian.Write16(_scratch, offset + 2, (ushort)(0xf800 | (target & 0x7ff)));
            offset += 4;
        }
        return offset;
    }

    private int TransformBundles(int length) {
        int complete = length - length % 16;
        for (int offset = 0; offset < complete; offset += 16) {
            int firstSlot = (_scratch[offset] & 30) switch {
                16 or 24 or 28 => 2,
                18 => 1,
                22 => 0,
                _ => 3
            };
            uint index = unchecked(_address + (uint)offset) >> 4;
            for (int slot = firstSlot; slot < 3; slot++) {
                // Six bytes cover the 41-bit instruction and the adjacent slot fragments.
                int bit = 5 + 41 * slot;
                int start = offset + bit / 8;
                int shift = bit % 8;
                ulong window = ArchiveLittleEndian.Read32(_scratch, start)
                    | ((ulong)ArchiveLittleEndian.Read16(_scratch, start + 4) << 32);
                ulong instruction = window >> shift;
                if (((instruction >> 37) & 15) != 5 || ((instruction >> 9) & 7) != 0) continue;
                uint target = (uint)((instruction >> 13) & 0xfffff) | (uint)((instruction >> 16) & 0x100000);
                target = unchecked(target + Adjustment(index));
                const ulong mask = (0xfffffUL << 13) | (1UL << 36);
                ulong bits = ((ulong)(target & 0xfffff) << 13) | ((ulong)(target & 0x100000) << 16);
                window = (window & ~(mask << shift)) | (bits << shift);
                ArchiveLittleEndian.Write32(_scratch, start, (uint)window);
                ArchiveLittleEndian.Write16(_scratch, start + 4, (ushort)(window >> 32));
            }
        }
        return complete;
    }
}
