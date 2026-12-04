namespace OfficeIMO.Mobi;

internal static class PalmDocEncoder {
    // Each 4096-byte record has its own dictionary. Limit candidate probes to bound repetitive inputs.
    internal static byte[] Compress(ReadOnlySpan<byte> block) {
        var heads = new int[4096];
        var previous = new int[block.Length];
        using var output = new MemoryStream(block.Length);
        int position = 0;
        while (position < block.Length) {
            int length = 0, distance = 0;
            if (position + 2 < block.Length) {
                int candidate = heads[Hash(block, position)] - 1;
                int maximum = Math.Min(10, block.Length - position);
                for (int probe = 0; candidate >= 0 && position - candidate <= 2047 && probe < 32; probe++) {
                    int matched = 0;
                    while (matched < maximum && block[candidate + matched] == block[position + matched]) matched++;
                    if (matched > length) {
                        length = matched;
                        distance = position - candidate;
                        if (length == maximum) break;
                    }
                    candidate = previous[candidate] - 1;
                }
            }

            int count;
            byte next = block[position];
            if (length >= 3) {
                int pair = 0x8000 | (distance << 3) | (length - 3);
                output.WriteByte((byte)(pair >> 8));
                output.WriteByte((byte)pair);
                count = length;
            } else if (next == 32 && position + 1 < block.Length && block[position + 1] is >= 0x40 and <= 0x7f) {
                output.WriteByte((byte)(block[position + 1] | 0x80));
                count = 2;
            } else if (IsLiteral(next)) {
                output.WriteByte(next);
                count = 1;
            } else {
                count = 1;
                while (count < 8 && position + count < block.Length && !IsLiteral(block[position + count])) count++;
                output.WriteByte((byte)count);
                for (int i = 0; i < count; i++) output.WriteByte(block[position + i]);
            }

            int end = position + count;
            for (; position < end && position + 2 < block.Length; position++) {
                int hash = Hash(block, position);
                previous[position] = heads[hash];
                heads[hash] = position + 1;
            }
            position = end;
        }
        return output.ToArray();
    }

    private static bool IsLiteral(byte value) => value == 0 || value is >= 9 and <= 127;

    private static int Hash(ReadOnlySpan<byte> block, int position) =>
        ((block[position] * 251 + block[position + 1]) * 251 + block[position + 2]) & 4095;
}
