namespace OfficeIMO.Archives.Rar5;

/// <summary>Reverses the RAR5 byte transforms without changing the LZ history.</summary>
internal static class Rar5Filters {
    internal static void ApplyDelta(byte[] raw, byte[] output, int length, int channels, CancellationToken token) {
        int input = 0;
        for (int channel = 0; channel < channels; channel++) {
            byte previous = 0;
            for (int index = channel; index < length; index += channels) {
                if ((input & 0xffff) == 0) token.ThrowIfCancellationRequested();
                previous = unchecked((byte)(previous - raw[input++]));
                output[index] = previous;
            }
        }
    }

    internal static void ApplyX86(byte[] bytes, int length, long start, bool jumps, CancellationToken token) {
        const uint positionModulus = 1u << 24;
        int nextCheck = 0;
        for (int index = 0; index < length - 4; index++) {
            if (index >= nextCheck) {
                token.ThrowIfCancellationRequested();
                nextCheck = index + 65536;
            }
            byte opcode = bytes[index];
            if (opcode != 0xe8 && (!jumps || opcode != 0xe9)) continue;
            uint position = (uint)((start + index + 1) % positionModulus);
            uint address = ArchiveLittleEndian.Read32(bytes, index + 1);
            if (address < positionModulus) address = unchecked(address - position);
            else if (address > uint.MaxValue - position) address = unchecked(address + positionModulus);
            for (int octet = 0; octet < 4; octet++)
                bytes[index + 1 + octet] = unchecked((byte)(address >> (8 * octet)));
            index += 4;
        }
    }

    internal static void ApplyArm(byte[] bytes, int length, long start, CancellationToken token) {
        for (int index = 0; index < length - 3; index += 4) {
            if ((index & 0xffff) == 0) token.ThrowIfCancellationRequested();
            if (bytes[index + 3] != 0xeb) continue;
            int address = bytes[index] | (bytes[index + 1] << 8) | (bytes[index + 2] << 16);
            int position = (int)(((start + index) / 4) & 0xffffff);
            int restored = address - position;
            bytes[index] = unchecked((byte)restored);
            bytes[index + 1] = unchecked((byte)(restored >> 8));
            bytes[index + 2] = unchecked((byte)(restored >> 16));
        }
    }
}
