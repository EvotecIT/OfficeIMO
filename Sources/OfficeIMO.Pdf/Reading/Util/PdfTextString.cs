using System.Text;

namespace OfficeIMO.Pdf;

internal static class PdfTextString {
    internal static int GetDecodedCharacterCount(byte[] bytes) {
        if (bytes == null || bytes.Length == 0) {
            return 0;
        }

        if (bytes.Length >= 2 &&
            (bytes[0] == 0xFE && bytes[1] == 0xFF || bytes[0] == 0xFF && bytes[1] == 0xFE)) {
            return (bytes.Length - 2) / 2;
        }

        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) {
            return Encoding.UTF8.GetCharCount(bytes, 3, bytes.Length - 3);
        }

        return bytes.Length;
    }

    private static readonly Encoding StrictUtf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);

    /// <summary>Whether the bytes are valid UTF-8 with characters beyond ASCII and no byte order mark that says so.</summary>
    internal static bool IsUnmarkedUtf8(byte[] bytes) {
        if (Array.FindIndex(bytes, static value => value >= 0x80) < 0 ||
            bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) return false;
        try {
            StrictUtf8.GetCharCount(bytes);
            return true;
        } catch (DecoderFallbackException) {
            return false;
        }
    }

    public static string Decode(byte[] bytes, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (bytes == null || bytes.Length == 0) {
            return string.Empty;
        }

        if (bytes.Length >= 2) {
            if (bytes[0] == 0xFE && bytes[1] == 0xFF) {
                return DecodeUtf16BigEndian(bytes, 2, cancellationToken);
            }

            if (bytes[0] == 0xFF && bytes[1] == 0xFE) {
                return DecodeUtf16LittleEndian(bytes, 2, cancellationToken);
            }
        }

        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) {
            return PdfEncoding.DecodeCancellable(Encoding.UTF8, bytes, 3, bytes.Length - 3, cancellationToken);
        }

        return PdfDocEncoding.Decode(bytes, cancellationToken);
    }

    public static byte[] Encode(string value, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (string.IsNullOrEmpty(value)) {
            return Array.Empty<byte>();
        }

        if (CanEncodeAsAscii(value, cancellationToken)) {
            return PdfEncoding.Latin1GetBytesCancellable(value, cancellationToken);
        }

        var result = new byte[2 + (value.Length * 2)];
        result[0] = 0xFE;
        result[1] = 0xFF;
        for (int i = 0; i < value.Length; i++) {
            if ((i & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            char ch = value[i];
            result[2 + (i * 2)] = (byte)(ch >> 8);
            result[3 + (i * 2)] = (byte)(ch & 0xFF);
        }

        cancellationToken.ThrowIfCancellationRequested();
        return result;
    }

    /// <summary>Uses compact bytes only where ASCII and PDFDocEncoding agree; other semantic text uses BOM-prefixed UTF-16BE.</summary>
    internal static bool CanEncodeAsAscii(string value, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        for (int i = 0; i < value.Length; i++) {
            if ((i & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (value[i] < ' ' || value[i] > '~') return false;
        }
        return true;
    }

    public static string DecodeHex(string raw) {
        if (string.IsNullOrWhiteSpace(raw)) {
            return string.Empty;
        }

        return Decode(DecodeHexBytes(raw));
    }

    public static string DecodeLiteral(string inner) {
        if (string.IsNullOrEmpty(inner)) {
            return string.Empty;
        }

        return Decode(PdfStringParser.ParseLiteralToBytes(inner));
    }

    private static string DecodeUtf16BigEndian(byte[] bytes, int offset,
        System.Threading.CancellationToken cancellationToken) {
        var builder = new StringBuilder((bytes.Length - offset) / 2);
        for (int i = offset; i + 1 < bytes.Length; i += 2) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            builder.Append((char)((bytes[i] << 8) | bytes[i + 1]));
        }

        cancellationToken.ThrowIfCancellationRequested();
        return PdfEncoding.StringBuilderToStringCancellable(builder, 0, builder.Length, cancellationToken);
    }

    private static string DecodeUtf16LittleEndian(byte[] bytes, int offset,
        System.Threading.CancellationToken cancellationToken) {
        var builder = new StringBuilder((bytes.Length - offset) / 2);
        for (int i = offset; i + 1 < bytes.Length; i += 2) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            builder.Append((char)(bytes[i] | (bytes[i + 1] << 8)));
        }

        cancellationToken.ThrowIfCancellationRequested();
        return PdfEncoding.StringBuilderToStringCancellable(builder, 0, builder.Length, cancellationToken);
    }

    internal static byte[] DecodeHexBytes(string raw) => DecodeHexBytes(raw, 0, raw.Length);

    internal static byte[] DecodeHexBytes(string source, int start, int length,
        System.Threading.CancellationToken cancellationToken = default) =>
        DecodeHexBytes(new PdfStringContentText(source), start, length, cancellationToken);

    internal static byte[] DecodeHexBytes<TText>(TText source, int start, int length,
        System.Threading.CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        cancellationToken.ThrowIfCancellationRequested();
        if (start < 0 || length < 0 || start > source.Length - length) throw new ArgumentOutOfRangeException(nameof(start));
        int end = start + length;
        int nibbleCount = 0;
        for (int i = start; i < end; i++) {
            if (((i - start) & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (!char.IsWhiteSpace(source[i])) nibbleCount++;
        }

        if (nibbleCount == 0) return Array.Empty<byte>();
        var bytes = new byte[(nibbleCount + 1) / 2];
        int highNibble = -1;
        int byteIndex = 0;
        for (int i = start; i < end; i++) {
            if (((i - start) & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            char ch = source[i];
            if (char.IsWhiteSpace(ch)) continue;
            int nibble = HexNibble(ch);
            if (highNibble < 0) {
                highNibble = nibble;
            } else {
                bytes[byteIndex++] = (byte)((highNibble << 4) | nibble);
                highNibble = -1;
            }
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (highNibble >= 0) bytes[byteIndex] = (byte)(highNibble << 4);
        return bytes;
    }

    private static int HexNibble(char c) {
        if (c >= '0' && c <= '9') return c - '0';
        if (c >= 'a' && c <= 'f') return 10 + (c - 'a');
        if (c >= 'A' && c <= 'F') return 10 + (c - 'A');
        throw new FormatException($"Invalid hex character '{c}'.");
    }
}
