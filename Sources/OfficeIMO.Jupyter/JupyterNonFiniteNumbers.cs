namespace OfficeIMO.Jupyter;

/// <summary>
/// Python writes the numbers NaN, Infinity and -Infinity into notebooks although JSON has no such values. They are read as null
/// and as numbers beyond the double range, which Python, JavaScript and .NET all take for infinity.
/// </summary>
internal static class JupyterNonFiniteNumbers {
    /// <summary>Returns the JSON with the values replaced, or <see langword="null"/> when it holds none.</summary>
    internal static byte[]? Replace(ReadOnlySpan<byte> json, out int notANumberCount) {
        notANumberCount = 0;
        MemoryStream? replaced = null;
        int copied = 0;
        for (int index = 0; index < json.Length; index++) {
            if (json[index] == (byte)'"') {
                while (++index < json.Length && json[index] != (byte)'"') {
                    if (json[index] == (byte)'\\') index++;
                }
                continue;
            }

            if (json[index] is not ((byte)'N' or (byte)'I')) continue;
            bool notANumber = StartsWith(json, index, "NaN"u8);
            if (!notANumber && !StartsWith(json, index, "Infinity"u8)) return null;
            int length = notANumber ? 3 : 8;
            int before = index > 0 && json[index - 1] == (byte)'-' ? index - 2 : index - 1;
            // A part of a longer token, as in 1Infinity, is not one of the values.
            if (!EndsToken(json, before) || !EndsToken(json, index + length)) return null;
            if (notANumber) notANumberCount++;
            replaced ??= new MemoryStream(json.Length + 64);
            Write(replaced, json.Slice(copied, index - copied));
            // The sign of a negative infinity is already copied.
            Write(replaced, notANumber ? "null"u8 : "1e999"u8);
            index += length - 1;
            copied = index + 1;
        }

        if (replaced == null) return null;
        Write(replaced, json.Slice(copied));
        return replaced.ToArray();
    }

    private static bool EndsToken(ReadOnlySpan<byte> json, int index) => (uint)index >= (uint)json.Length
        || json[index] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n' or (byte)',' or (byte)':' or (byte)'[' or (byte)']' or (byte)'{' or (byte)'}';

    private static bool StartsWith(ReadOnlySpan<byte> json, int index, ReadOnlySpan<byte> value) => json.Slice(index).StartsWith(value);

    private static void Write(MemoryStream destination, ReadOnlySpan<byte> bytes) {
#if NET8_0_OR_GREATER
        destination.Write(bytes);
#else
        byte[] copy = bytes.ToArray();
        destination.Write(copy, 0, copy.Length);
#endif
    }
}
