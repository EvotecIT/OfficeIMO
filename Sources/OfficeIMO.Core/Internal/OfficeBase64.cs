#if NET8_0_OR_GREATER
using System.Buffers;
using System.Buffers.Text;
#endif

namespace OfficeIMO.Core.Internal;

/// <summary>Shared byte-oriented base64 kernels and MIME whitespace/padding handling.</summary>
internal static class OfficeBase64 {
    private const string Alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
#if NET8_0_OR_GREATER
    private static readonly SearchValues<byte> AlphabetBytes = SearchValues.Create(
        "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"u8);
    private static readonly SearchValues<byte> MimeWhiteSpace = SearchValues.Create(" \t\r\n\f\v"u8);
#endif
    private static readonly int[] DecodeTable = CreateDecodeTable();

    /// <summary>Decodes base64 text from a document with the same result on every runtime.</summary>
    /// <remarks>
    /// Padding, whitespace and errors follow <see cref="Convert.FromBase64String(string)"/>. Some producers,
    /// Microsoft Word among them, leave bits set in the last symbol that the padding makes unused. Convert ignores
    /// those bits up to .NET 10 and on .NET Framework, and rejects the text from .NET 11, so they are cleared here.
    /// </remarks>
    internal static byte[] FromBase64String(string value, int offset = 0) {
        if (value == null) throw new ArgumentNullException(nameof(value));
#if NET8_0_OR_GREATER
        ReadOnlySpan<char> input = value.AsSpan(offset);
        if (Base64.IsValid(input, out int length)) {
            if (length == 0) return Array.Empty<byte>();
            var output = new byte[length];
            if (Convert.TryFromBase64Chars(input, output, out int written) && written == length) return output;
        }
        int position = FindUnusedBits(input, out char symbol);
        if (position >= 0) {
            char[] cleared = input.ToArray();
            cleared[position] = symbol;
            return Convert.FromBase64CharArray(cleared, 0, cleared.Length);
        }
#endif
        // Keep Convert's exception details on malformed data and its scalar implementation on older targets.
        return Convert.FromBase64String(offset == 0 ? value : value.Substring(offset));
    }

#if NET8_0_OR_GREATER
    /// <summary>Decodes document base64 into caller-owned storage, ignoring unused bits in the last symbol.</summary>
    internal static bool TryFromBase64Chars(ReadOnlySpan<char> input, Span<byte> output, out int written) {
        int position = FindUnusedBits(input, out char symbol);
        if (position < 0) return Convert.TryFromBase64Chars(input, output, out written);
        char[] cleared = ArrayPool<char>.Shared.Rent(input.Length);
        try {
            input.CopyTo(cleared);
            cleared[position] = symbol;
            return Convert.TryFromBase64Chars(cleared.AsSpan(0, input.Length), output, out written);
        } finally {
            ArrayPool<char>.Shared.Return(cleared, clearArray: true);
        }
    }

    /// <summary>Finds a last symbol whose unused bits are set and returns its position and cleared symbol, or -1.</summary>
    private static int FindUnusedBits(ReadOnlySpan<char> input, out char cleared) {
        cleared = default;
        int padding = 0;
        for (int index = input.Length - 1; index >= 0; index--) {
            char current = input[index];
            if (current is ' ' or '\t' or '\r' or '\n') continue;
            if (current == '=') {
                if (++padding > 2) return -1;
                continue;
            }
            int value = padding == 0 || current > 127 ? -1 : DecodeValue((byte)current);
            int unused = padding == 2 ? 0x0F : 0x03;
            if (value < 0 || (value & unused) == 0) return -1;
            cleared = Alphabet[value & ~unused];
            return index;
        }
        return -1;
    }
#endif

    /// <summary>Incrementally validates MIME base64 without allocating or decoding payloads.</summary>
    internal struct MimeAnalysis {
        private long _characters;
        private int _padding;
        private bool _invalid;

        internal void Append(byte[] input, int offset, int count) {
            if (_invalid) return;
            int end = checked(offset + count);
            while (offset < end) {
#if NET8_0_OR_GREATER
                if (_padding == 0) {
                    int run = input.AsSpan(offset, end - offset).IndexOfAnyExcept(AlphabetBytes);
                    if (run < 0) run = end - offset;
                    _characters += run;
                    offset += run;
                    if (offset == end) break;
                }
#else
                if (_padding == 0) {
                    int start = offset;
                    int[] table = DecodeTable;
                    while (offset < end && table[input[offset]] >= 0) offset++;
                    _characters += offset - start;
                    if (offset == end) break;
                }
#endif
                byte value = input[offset++];
                if (IsMimeWhiteSpace(value)) {
                    while (offset < end && IsMimeWhiteSpace(input[offset])) offset++;
                    continue;
                }
                _characters++;
                if (value == '=') {
                    // Saturating at three keeps arbitrarily long padding invalid across chunks.
                    if (_padding < 3) _padding++;
                } else if (_padding != 0 || DecodeValue(value) < 0) {
                    _invalid = true;
                    return;
                }
            }
        }

        internal bool HasInvalidData => _invalid;
        internal bool IsValid => !_invalid && _padding <= 2 &&
            (_padding == 0 ? _characters % 4 != 1 : _characters % 4 == 0);
        internal bool RecoveredPadding => IsValid && _padding == 0 && _characters % 4 != 0;
        internal long DecodedLength => _characters / 4 * 3 - _padding +
            (_padding == 0 ? _characters % 4 == 2 ? 1 : _characters % 4 == 3 ? 2 : 0 : 0);
    }

    /// <summary>Returns the decoded MIME length, or the original length when malformed data must be preserved.</summary>
    /// <remarks>Previously collected analysis may be reused only for the same unchanged input range.</remarks>
    internal static long GetMimeDecodedLength(byte[] input, int offset, int count,
        out bool valid, out bool recoveredPadding, MimeAnalysis? validatedAnalysis = null) {
        MimeAnalysis analysis;
        if (validatedAnalysis.HasValue) analysis = validatedAnalysis.Value;
        else {
            analysis = new MimeAnalysis();
            analysis.Append(input, offset, count);
        }
        valid = analysis.IsValid;
        recoveredPadding = valid && analysis.RecoveredPadding;
        return valid ? analysis.DecodedLength : count;
    }

    /// <summary>Copies MIME base64 without its six ASCII whitespace characters. In-place compaction is supported.</summary>
    internal static int CompactMime(byte[] input, int offset, int count, byte[] output, int outputOffset) {
        int start = outputOffset;
        int end = checked(offset + count);
        while (offset < end) {
            int run;
#if NET8_0_OR_GREATER
            run = input.AsSpan(offset, end - offset).IndexOfAny(MimeWhiteSpace);
            if (run < 0) run = end - offset;
#else
            int next = offset;
            while (next < end && !IsMimeWhiteSpace(input[next])) next++;
            run = next - offset;
#endif
            if (run != 0) {
#if NET8_0_OR_GREATER
                input.AsSpan(offset, run).CopyTo(output.AsSpan(outputOffset, run));
#else
                Buffer.BlockCopy(input, offset, output, outputOffset, run);
#endif
                outputOffset += run;
                offset += run;
            }
            while (offset < end && IsMimeWhiteSpace(input[offset])) offset++;
        }
        return outputOffset - start;
    }

    /// <summary>Decodes MIME bytes into bounded caller-owned storage, recovering missing terminal padding.</summary>
    /// <remarks>Previously collected analysis may be reused only for the same unchanged input range.</remarks>
    internal static bool TryDecodeMime(byte[] input, int offset, int count, byte[] output,
        out int written, out bool recoveredPadding, MimeAnalysis? validatedAnalysis = null) {
        MimeAnalysis analysis;
        if (validatedAnalysis.HasValue) analysis = validatedAnalysis.Value;
        else {
            analysis = new MimeAnalysis();
            analysis.Append(input, offset, count);
        }
        recoveredPadding = analysis.RecoveredPadding;
        written = 0;
#if NET8_0_OR_GREATER
        if (!analysis.IsValid || analysis.DecodedLength > output.Length) return false;
        // Encoders write whole groups on every line, so all lines but the last decode without copying them together.
        int lines = DecodeWholeLines(input.AsSpan(offset, count), output, out int decodedLines);
        offset += lines;
        count -= lines;
        byte[] compact = ArrayPool<byte>.Shared.Rent(checked(count + 3));
        try {
            int compactLength = CompactMime(input, offset, count, compact, 0);
            int padding = (4 - compactLength % 4) % 4;
            recoveredPadding = padding != 0;
            for (int index = 0; index < padding; index++) compact[compactLength++] = (byte)'=';
            bool completed = TryDecodeBlock(compact, compactLength, output.AsSpan(decodedLines), out written);
            written += decodedLines;
            return completed;
        } finally {
            ArrayPool<byte>.Shared.Return(compact);
        }
#else
        bool decoded = DecodeScalar(input, offset, count, output, true, out written, out recoveredPadding);
        return analysis.IsValid && decoded;
#endif
    }

#if NET8_0_OR_GREATER
    /// <summary>
    /// Decodes the leading lines of validated MIME base64 that hold whole groups without padding, and returns how many
    /// input bytes they take.
    /// </summary>
    private static int DecodeWholeLines(ReadOnlySpan<byte> input, Span<byte> output, out int written) {
        written = 0;
        int position = 0;
        while (position < input.Length) {
            ReadOnlySpan<byte> line = input.Slice(position);
            int length = line.IndexOfAny(MimeWhiteSpace);
            if (length < 0) length = line.Length;
            if (length % 4 != 0 || length > 0 && line[length - 1] == '=') break;
            if (length > 0) {
                if (Base64.DecodeFromUtf8(line.Slice(0, length), output.Slice(written), out _, out int bytes) != OperationStatus.Done) break;
                written += bytes;
            }
            position += length;
            while (position < input.Length && IsMimeWhiteSpace(input[position])) position++;
        }
        return position;
    }
#endif

    /// <summary>Decodes a whitespace-free padded block, as produced by MIME compaction or an ordinary encoder.</summary>
    /// <remarks>
    /// Bits that the padding makes unused are ignored, as <see cref="FromBase64String"/> does. The runtime byte decoder
    /// rejects them, so they are cleared in <paramref name="input"/>, which the caller owns.
    /// </remarks>
    internal static bool TryDecodeBlock(byte[] input, int count, byte[] output, out int written) {
#if NET8_0_OR_GREATER
        return TryDecodeBlock(input, count, output.AsSpan(), out written);
#else
        return DecodeScalar(input, 0, count, output, false, out written, out _);
#endif
    }

#if NET8_0_OR_GREATER
    private static bool TryDecodeBlock(byte[] input, int count, Span<byte> output, out int written) {
        if (count >= 4 && input[count - 1] == '=') {
            int last = input[count - 2] == '=' ? count - 3 : count - 2;
            int value = DecodeValue(input[last]);
            if (value >= 0) input[last] = (byte)Alphabet[value & (last == count - 3 ? ~0x0F : ~0x03)];
        }
        OperationStatus status = Base64.DecodeFromUtf8(input.AsSpan(0, count), output,
            out int consumed, out written);
        return status == OperationStatus.Done && consumed == count;
    }
#endif

    /// <summary>Encodes one complete byte range to ASCII without an intermediate string or character array.</summary>
    internal static int EncodeToUtf8(byte[] input, int offset, int count, byte[] output, int outputOffset) {
#if NET8_0_OR_GREATER
        OperationStatus status = Base64.EncodeToUtf8(input.AsSpan(offset, count), output.AsSpan(outputOffset),
            out int consumed, out int written);
        if (status != OperationStatus.Done || consumed != count)
            throw new ArgumentException("The Base64 output buffer is too small.", nameof(output));
        return written;
#else
        int required = checked((count + 2) / 3 * 4);
        if (outputOffset < 0 || outputOffset > output.Length - required)
            throw new ArgumentException("The Base64 output buffer is too small.", nameof(output));
        int start = outputOffset;
        int end = checked(offset + count);
        while (offset + 2 < end) {
            int value = input[offset++] << 16 | input[offset++] << 8 | input[offset++];
            output[outputOffset++] = (byte)Alphabet[value >> 18];
            output[outputOffset++] = (byte)Alphabet[value >> 12 & 63];
            output[outputOffset++] = (byte)Alphabet[value >> 6 & 63];
            output[outputOffset++] = (byte)Alphabet[value & 63];
        }
        if (offset < end) {
            int first = input[offset++];
            int second = offset < end ? input[offset] : -1;
            output[outputOffset++] = (byte)Alphabet[first >> 2];
            output[outputOffset++] = (byte)Alphabet[(first & 3) << 4 | (second < 0 ? 0 : second >> 4)];
            output[outputOffset++] = second < 0 ? (byte)'=' : (byte)Alphabet[(second & 15) << 2];
            output[outputOffset++] = (byte)'=';
        }
        return outputOffset - start;
#endif
    }

    private static bool DecodeScalar(byte[] input, int offset, int count, byte[] output, bool mime,
        out int written, out bool recoveredPadding) {
        written = 0;
        recoveredPadding = false;
        int group = 0, first = 0, second = 0, third = 0;
        bool sawPadding = false;
        int end = checked(offset + count);
        int[] table = DecodeTable;
        for (int index = offset; index < end; index++) {
            if (group == 0 && !sawPadding) {
                // Almost all of a payload is unbroken groups. White space, padding and invalid bytes have negative values.
                while (end - index >= 4 && output.Length - written >= 3) {
                    int bits = table[input[index]] << 18 | table[input[index + 1]] << 12 | table[input[index + 2]] << 6 | table[input[index + 3]];
                    if (bits < 0) break;
                    output[written] = (byte)(bits >> 16);
                    output[written + 1] = (byte)(bits >> 8);
                    output[written + 2] = (byte)bits;
                    written += 3;
                    index += 4;
                }
                if (index == end) break;
            }
            byte current = input[index];
            if (mime && IsMimeWhiteSpace(current)) continue;
            int value;
            if (current == '=') {
                value = -2;
                sawPadding = true;
            } else {
                value = DecodeValue(current);
                if (sawPadding || value < 0) return false;
            }
            switch (group++) {
                case 0: first = value; break;
                case 1: second = value; break;
                case 2: third = value; break;
                default:
                    if (!WriteQuartet(output, ref written, first, second, third, value)) return false;
                    group = 0;
                    break;
            }
        }
        if (group == 0) return true;
        if (!mime || group == 1) return false;
        bool recovered = WriteQuartet(output, ref written, first, second, group == 2 ? -2 : third, -2);
        recoveredPadding = recovered;
        return recovered;
    }

    private static bool WriteQuartet(byte[] output, ref int written, int first, int second, int third, int fourth) {
        if (first < 0 || second < 0 || third == -2 && fourth != -2 || written >= output.Length) return false;
        output[written++] = (byte)(first << 2 | second >> 4);
        if (third == -2) return true;
        if (third < 0 || written >= output.Length) return false;
        output[written++] = (byte)(second << 4 | third >> 2);
        if (fourth == -2) return true;
        if (fourth < 0 || written >= output.Length) return false;
        output[written++] = (byte)(third << 6 | fourth);
        return true;
    }

    private static int DecodeValue(byte value) => DecodeTable[value];

    private static int[] CreateDecodeTable() {
        var table = new int[256];
        for (int index = 0; index < table.Length; index++) table[index] = -1;
        for (int index = 0; index < Alphabet.Length; index++) table[Alphabet[index]] = index;
        return table;
    }

    private static bool IsMimeWhiteSpace(byte value) =>
        value == ' ' || value == '\t' || value == '\r' || value == '\n' || value == '\f' || value == '\v';
}
