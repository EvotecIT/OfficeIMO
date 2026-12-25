#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif
using System.Text;

namespace OfficeIMO.Pdf;

internal static class PdfEncoding {
    internal static string DecodeCancellable(Encoding encoding, byte[] bytes, int index, int count,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!cancellationToken.CanBeCanceled) return encoding.GetString(bytes, index, count);

        var decoder = encoding.GetDecoder();
        var chars = new char[8192];
        var builder = new StringBuilder(count);
        int end = index + count;
        while (index < end) {
            cancellationToken.ThrowIfCancellationRequested();
            int chunk = Math.Min(4096, end - index);
            int charsUsed = decoder.GetChars(bytes, index, chunk, chars, 0, index + chunk == end);
            builder.Append(chars, 0, charsUsed);
            index += chunk;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return StringBuilderToStringCancellable(builder, 0, builder.Length, cancellationToken);
    }

    internal static string Latin1GetStringCancellable(byte[] bytes, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!cancellationToken.CanBeCanceled) return Latin1GetString(bytes);
#if NET8_0_OR_GREATER
        return string.Create(bytes.Length, (Bytes: bytes, Token: cancellationToken), (chars, state) => {
            for (int i = 0; i < state.Bytes.Length; i++) {
                if ((i & 4095) == 0) state.Token.ThrowIfCancellationRequested();
                chars[i] = (char)state.Bytes[i];
            }
            state.Token.ThrowIfCancellationRequested();
        });
#else
        var chars = new char[bytes.Length];
        for (int i = 0; i < bytes.Length; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            chars[i] = (char)bytes[i];
        }
        cancellationToken.ThrowIfCancellationRequested();
        return CharArrayToStringCancellable(chars, cancellationToken);
#endif
    }

    /// <summary>Joins byte segments into one buffer, inserting <paramref name="separator"/> between segments.</summary>
    internal static byte[] JoinSegments(IReadOnlyList<byte[]> segments, byte separator) {
        long total = 0;
        for (int index = 0; index < segments.Count; index++) {
            if (index > 0) total++;
            total += segments[index].Length;
        }
        if (total == 0) return Array.Empty<byte>();
        var result = new byte[checked((int)total)];
        int offset = 0;
        for (int index = 0; index < segments.Count; index++) {
            if (index > 0) result[offset++] = separator;
            byte[] segment = segments[index];
            Buffer.BlockCopy(segment, 0, result, offset, segment.Length);
            offset += segment.Length;
        }
        return result;
    }

    /// <summary>Decodes byte segments as Latin-1 into one string, inserting <paramref name="separator"/> between segments.</summary>
    internal static string Latin1JoinSegments(IReadOnlyList<byte[]> segments, char separator) {
        long total = 0;
        for (int index = 0; index < segments.Count; index++) {
            if (index > 0) total++;
            total += segments[index].Length;
        }
        if (total == 0) return string.Empty;
        int length = checked((int)total);
#if NET8_0_OR_GREATER
        return string.Create(length, (Segments: segments, Separator: separator), static (destination, state) => {
            int offset = 0;
            for (int index = 0; index < state.Segments.Count; index++) {
                if (index > 0) destination[offset++] = state.Separator;
                byte[] segment = state.Segments[index];
                offset += Encoding.Latin1.GetChars(segment, destination.Slice(offset));
            }
        });
#else
        string result = new string('\0', length);
        unsafe {
            fixed (char* destination = result) {
                int offset = 0;
                for (int index = 0; index < segments.Count; index++) {
                    if (index > 0) destination[offset++] = separator;
                    byte[] segment = segments[index];
                    for (int i = 0; i < segment.Length; i++) destination[offset++] = (char)segment[i];
                }
            }
        }
        return result;
#endif
    }

#if NET8_0_OR_GREATER
    /// <summary>Concatenates the per-code strings of <paramref name="codes"/> whose total length is already known.</summary>
    internal static string ConcatCodeStrings(string[] map, byte[] codes, int length) {
        if (length == 0) return string.Empty;
        return string.Create(length, (Map: map, Codes: codes), static (destination, state) => {
            int offset = 0;
            foreach (byte code in state.Codes) {
                string value = state.Map[code];
                value.AsSpan().CopyTo(destination.Slice(offset));
                offset += value.Length;
            }
        });
    }
#endif

    internal static string[] CreateSingleCharacterStrings(char[] map) {
        var strings = new string[map.Length];
        for (int index = 0; index < map.Length; index++) strings[index] = map[index].ToString();
        return strings;
    }

    // Preserve the one-byte-to-one-character mapping on older target frameworks.
    public static string Latin1GetString(byte[] bytes) {
#if NET8_0_OR_GREATER
        return Encoding.Latin1.GetString(bytes);
#else
        var chars = new char[bytes.Length];
        for (int i = 0; i < bytes.Length; i++) chars[i] = (char)bytes[i];
        return new string(chars);
#endif
    }

    public static string Latin1GetString(byte[] bytes, int index, int count) {
#if NET8_0_OR_GREATER
        return Encoding.Latin1.GetString(bytes, index, count);
#else
        var chars = new char[count];
        for (int i = 0; i < count; i++) chars[i] = (char)bytes[index + i];
        return new string(chars);
#endif
    }

    internal static string Latin1GetString(ReadOnlySpan<byte> bytes) {
#if NET8_0_OR_GREATER
        return Encoding.Latin1.GetString(bytes);
#else
        var chars = new char[bytes.Length];
        for (int i = 0; i < bytes.Length; i++) chars[i] = (char)bytes[i];
        return new string(chars);
#endif
    }

    internal static string Latin1GetStringCancellable(byte[] bytes, int index, int count,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return Latin1GetStringCancellable(bytes.AsSpan(index, count), cancellationToken);
    }

    internal static string Latin1GetStringCancellable(ReadOnlySpan<byte> bytes,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!cancellationToken.CanBeCanceled) return Latin1GetString(bytes);
        var chars = new char[bytes.Length];
        for (int i = 0; i < bytes.Length; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            chars[i] = (char)bytes[i];
        }
        cancellationToken.ThrowIfCancellationRequested();
        return CharArrayToStringCancellable(chars, cancellationToken);
    }

    public static byte[] Latin1GetBytes(string s) {
        var bytes = new byte[s.Length];
        Latin1GetBytes(s, bytes, 0);
        return bytes;
    }

    // Internal callers supply an owned destination with room for every source code unit.
    internal static void Latin1GetBytes(string s, byte[] destination, int offset) {
#if NET8_0_OR_GREATER
        KeepLowBytes(s.AsSpan(), destination.AsSpan(offset, s.Length));
#else
        for (int i = 0; i < s.Length; i++) destination[offset + i] = (byte)(s[i] & 0xFF);
#endif
    }

#if NET8_0_OR_GREATER
    // Unlike Encoding.Latin1, characters above 0xFF keep their low byte instead of becoming a question mark.
    private static void KeepLowBytes(System.ReadOnlySpan<char> source, System.Span<byte> destination) {
        int index = 0;
        if (Vector128.IsHardwareAccelerated) {
            System.ReadOnlySpan<ushort> units = MemoryMarshal.Cast<char, ushort>(source);
            Vector128<ushort> low = Vector128.Create((ushort)0xFF);
            for (; index <= source.Length - 16; index += 16) {
                Vector128.Narrow(Vector128.Create(units.Slice(index, 8)) & low, Vector128.Create(units.Slice(index + 8, 8)) & low)
                    .CopyTo(destination.Slice(index, 16));
            }
        }
        for (; index < source.Length; index++) destination[index] = (byte)source[index];
    }
#endif

    internal static byte[] Latin1GetBytesCancellable(string value, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var bytes = new byte[value.Length];
        for (int i = 0; i < value.Length; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            bytes[i] = (byte)(value[i] & 0xFF);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    internal static byte[] Latin1GetBytesCancellable(StringBuilder value, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var bytes = new byte[value.Length];
#if NET6_0_OR_GREATER
        int offset = 0;
        foreach (System.ReadOnlyMemory<char> chunk in value.GetChunks()) {
            System.ReadOnlySpan<char> span = chunk.Span;
            for (int index = 0; index < span.Length; index++) {
                if (((offset + index) & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                bytes[offset + index] = (byte)(span[index] & 0xFF);
            }
            offset += span.Length;
        }
#else
        var chars = new char[4096];
        for (int offset = 0; offset < bytes.Length; offset += chars.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(chars.Length, bytes.Length - offset);
            value.CopyTo(offset, chars, 0, count);
            for (int index = 0; index < count; index++) bytes[offset + index] = (byte)(chars[index] & 0xFF);
        }
#endif
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    internal static string StringBuilderToStringCancellable(StringBuilder builder, int start, int length, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (length == 0) return string.Empty;
#if NET8_0_OR_GREATER
        return string.Create(length, (Builder: builder, Start: start, Token: cancellationToken), static (destination, state) => {
            int sourceOffset = 0;
            int destinationOffset = 0;
            foreach (System.ReadOnlyMemory<char> chunk in state.Builder.GetChunks()) {
                state.Token.ThrowIfCancellationRequested();
                int skip = Math.Max(0, state.Start - sourceOffset);
                int count = Math.Min(Math.Max(0, chunk.Length - skip), destination.Length - destinationOffset);
                if (count > 0) {
                    for (int copied = 0; copied < count; copied += 4096) {
                        state.Token.ThrowIfCancellationRequested();
                        int copyCount = Math.Min(4096, count - copied);
                        chunk.Span.Slice(skip + copied, copyCount).CopyTo(destination.Slice(destinationOffset + copied, copyCount));
                    }
                    destinationOffset += count;
                }
                sourceOffset += chunk.Length;
                if (destinationOffset == destination.Length) break;
            }
            state.Token.ThrowIfCancellationRequested();
        });
#else
        char[] characters = new char[length];
        for (int offset = 0; offset < length; offset += 65536) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(65536, length - offset);
            builder.CopyTo(start + offset, characters, offset, count);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return CharArrayToStringCancellable(characters, cancellationToken);
#endif
    }

    internal static string StringSliceCancellable(string source, int start, int length, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (start < 0 || length < 0 || start > source.Length - length) {
            throw new ArgumentOutOfRangeException(nameof(start));
        }
        if (length == 0) return string.Empty;
        if (start == 0 && length == source.Length) return source;
#if NET8_0_OR_GREATER
        return string.Create(length, (Source: source, Start: start, Token: cancellationToken), static (destination, state) => {
            for (int offset = 0; offset < destination.Length; offset += 4096) {
                state.Token.ThrowIfCancellationRequested();
                int count = Math.Min(4096, destination.Length - offset);
                state.Source.AsSpan(state.Start + offset, count).CopyTo(destination.Slice(offset, count));
            }
            state.Token.ThrowIfCancellationRequested();
        });
#else
        var characters = new char[length];
        for (int offset = 0; offset < length; offset += 4096) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(4096, length - offset);
            source.CopyTo(start + offset, characters, offset, count);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return CharArrayToStringCancellable(characters, cancellationToken);
#endif
    }

    internal static string CharArrayToStringCancellable(char[] characters, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!cancellationToken.CanBeCanceled) return new string(characters);
#if NET8_0_OR_GREATER
        return string.Create(characters.Length, (Characters: characters, Token: cancellationToken), static (destination, state) => {
            for (int offset = 0; offset < destination.Length; offset += 4096) {
                state.Token.ThrowIfCancellationRequested();
                int count = Math.Min(4096, destination.Length - offset);
                state.Characters.AsSpan(offset, count).CopyTo(destination.Slice(offset, count));
            }
            state.Token.ThrowIfCancellationRequested();
        });
#else
        // string.Create is unavailable on these targets. Fill a fresh string in
        // chunks so the last, potentially large copy can still observe cancellation.
        string result = new string('\0', characters.Length);
        unsafe {
            fixed (char* destination = result) {
                for (int offset = 0; offset < characters.Length; offset += 4096) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int count = Math.Min(4096, characters.Length - offset);
                    for (int index = 0; index < count; index++) {
                        destination[offset + index] = characters[offset + index];
                    }
                }
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return result;
#endif
    }

    // Encodes a StringBuilder's content to Latin1 bytes without materializing an intermediate string.
    // Page content streams are large and built in a StringBuilder, so skipping the ToString() saves a
    // full-length string allocation per page.
    public static byte[] Latin1GetBytes(StringBuilder sb) {
        var bytes = new byte[sb.Length];
        Latin1GetBytes(sb, bytes);
        return bytes;
    }

    /// <summary>Encodes into a buffer with room for every character and returns the number of bytes written.</summary>
    internal static int Latin1GetBytes(StringBuilder sb, byte[] bytes) {
#if NET6_0_OR_GREATER
        int pos = 0;
        foreach (System.ReadOnlyMemory<char> chunk in sb.GetChunks()) {
#if NET8_0_OR_GREATER
            KeepLowBytes(chunk.Span, bytes.AsSpan(pos, chunk.Length));
            pos += chunk.Length;
#else
            System.ReadOnlySpan<char> span = chunk.Span;
            for (int i = 0; i < span.Length; i++) bytes[pos++] = (byte)(span[i] & 0xFF);
#endif
        }
        return pos;
#else
        // GetChunks is unavailable here and the StringBuilder indexer walks the chunk linked list per
        // access (super-linear), so decode via a single string, matching the original ToString() path.
        string text = sb.ToString();
        Latin1GetBytes(text, bytes, 0);
        return text.Length;
#endif
    }
}

