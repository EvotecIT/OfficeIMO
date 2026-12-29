using System.IO.Compression;

namespace OfficeIMO.Compression;

internal static partial class ManagedBrotliData {
    internal const int MaximumWindow = (1 << 24) - 16;

    // RFC 7932 sections 5 and 6. The bases are the lower ends of the specified ranges.
    internal static readonly int[] InsertBase = { 0, 1, 2, 3, 4, 5, 6, 8, 10, 14, 18, 26, 34, 50, 66, 98, 130, 194, 322, 578, 1090, 2114, 6210, 22594 };
    internal static readonly int[] InsertExtra = { 0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 7, 8, 9, 10, 12, 14, 24 };
    internal static readonly int[] CopyBase = { 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 14, 18, 22, 30, 38, 54, 70, 102, 134, 198, 326, 582, 1094, 2118 };
    internal static readonly int[] CopyExtra = { 0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 7, 8, 9, 10, 24 };
    internal static readonly int[] InsertGroup = { 0, 0, 0, 0, 8, 8, 0, 16, 8, 16, 16 };
    internal static readonly int[] CopyGroup = { 0, 8, 0, 8, 0, 8, 16, 0, 16, 8, 16 };
    internal static readonly int[] BlockBase = { 1, 5, 9, 13, 17, 25, 33, 41, 49, 65, 81, 97, 113, 145, 177, 209, 241, 305, 369, 497, 753, 1265, 2289, 4337, 8433, 16625 };
    internal static readonly int[] BlockExtra = { 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 6, 6, 7, 8, 9, 10, 11, 12, 13, 24 };

    /// <summary>What each command symbol stands for: the insert base in bits 0-15, the copy base in bits 16-31, and the extra bit
    /// counts of the insert length in bits 32-39 and of the copy length in bits 40-47.</summary>
    internal static readonly ulong[] Commands = BuildCommands();

    private static ulong[] BuildCommands() {
        var commands = new ulong[704];
        for (int symbol = 0; symbol < commands.Length; symbol++) {
            int insert = InsertGroup[symbol >> 6] + ((symbol >> 3) & 7), copy = CopyGroup[symbol >> 6] + (symbol & 7);
            commands[symbol] = (uint)InsertBase[insert] | (ulong)CopyBase[copy] << 16 | (ulong)InsertExtra[insert] << 32 | (ulong)CopyExtra[copy] << 40;
        }
        return commands;
    }

    internal static int LiteralContext(int mode, int last, int previous) {
        switch (mode) {
            case 0: return last & 63;
            case 1: return last >> 2;
            case 2: return Context0[last] | Context1[previous];
            default: return (Context2[last] << 3) | Context2[previous];
        }
    }

    /// <summary>The literal context as the sum of what the last byte and the one before it add, per context mode.</summary>
    internal static class LiteralContexts {
        internal static readonly byte[][] Last = Build(static (mode, value) => LiteralContext(mode, value, 0));
        internal static readonly byte[][] Previous = Build(static (mode, value) => LiteralContext(mode, 0, value));

        private static byte[][] Build(Func<int, int, int> context) =>
            Enumerable.Range(0, 4).Select(mode => Enumerable.Range(0, 256).Select(value => (byte)context(mode, value)).ToArray()).ToArray();
    }

    private static class Dictionary {
        private const int Size = 122784;
        internal static readonly int[] Depth = { 0, 0, 0, 0, 10, 10, 11, 11, 10, 10, 10, 10, 10, 9, 9, 8, 7, 7, 8, 7, 7, 6, 6, 5, 5 };
        internal static readonly int[] Offsets = BuildOffsets();
        internal static readonly int[] TransformOffsets = BuildTransformOffsets();
        internal static byte[] Words => Content.Value;

        // Only a dictionary reference loads the embedded data.
        private static readonly Lazy<byte[]> Content = new(Load);

        private static int[] BuildOffsets() {
            var offsets = new int[25];
            for (int length = 4; length < 24; length++) {
                offsets[length + 1] = offsets[length] + (length << Depth[length]);
            }
            return offsets;
        }

        private static int[] BuildTransformOffsets() {
            var offsets = new int[121];
            int cursor = 0;
            for (int i = 0; i < offsets.Length; i++) {
                offsets[i] = cursor;
                cursor = Array.IndexOf(Transforms, (byte)0, cursor) + 2;
                cursor = Array.IndexOf(Transforms, (byte)0, cursor) + 1;
            }
            return offsets;
        }

        private static byte[] Load() {
            using Stream resource = typeof(ManagedBrotliData).Assembly.GetManifestResourceStream("OfficeIMO.Core.BrotliDictionary")
                ?? throw new InvalidOperationException("The RFC 7932 dictionary resource is missing.");
            using var deflate = new DeflateStream(resource, CompressionMode.Decompress);
            var data = new byte[Size];
            int offset = 0;
            while (offset != data.Length) {
                int read = deflate.Read(data, offset, data.Length - offset);
                if (read == 0) throw new InvalidDataException("The RFC 7932 dictionary resource is truncated.");
                offset += read;
            }
            if (deflate.ReadByte() != -1) throw new InvalidDataException("The RFC 7932 dictionary resource has an invalid length.");
            return data;
        }
    }

    internal static int TransformWord(ManagedBrotliBitReader input, int length, int wordId, byte[] output) {
        if (length < 4 || length > 24) throw input.Invalid("a dictionary word length from 4 through 24");
        int depth = Dictionary.Depth[length];
        int transform = wordId >> depth;
        if (transform >= Dictionary.TransformOffsets.Length) throw input.Invalid("a dictionary transform from 0 through 120");

        int cursor = Dictionary.TransformOffsets[transform];
        int written = AppendAffix(output, 0, ref cursor);
        int operation = Transforms[cursor++];
        int wordOffset = Dictionary.Offsets[length] + (wordId & ((1 << depth) - 1)) * length;
        if (operation >= 12) {
            length = Math.Max(0, length - (operation - 11));
        } else if (operation >= 3) {
            int omit = Math.Min(length, operation - 2);
            wordOffset += omit;
            length -= omit;
        }

        Buffer.BlockCopy(Dictionary.Words, wordOffset, output, written, length);
        if (operation == 1 || operation == 2) {
            int end = written + length;
            for (int index = written; index < end; ) {
                int first = output[index];
                int width = first < 192 ? 1 : first < 224 ? 2 : 3;
                if (width == 1) {
                    if (first >= 'a' && first <= 'z') output[index] ^= 32;
                } else if (index + width <= end) {
                    output[index + width - 1] ^= (byte)(width == 2 ? 32 : 5);
                }
                if (operation == 1) break;
                index += width;
            }
        }
        return AppendAffix(output, written + length, ref cursor);
    }

    private static int AppendAffix(byte[] output, int offset, ref int cursor) {
        while (Transforms[cursor] != 0) output[offset++] = Transforms[cursor++];
        cursor++;
        return offset;
    }
}
