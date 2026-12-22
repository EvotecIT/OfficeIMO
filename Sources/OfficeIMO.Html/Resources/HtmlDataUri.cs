using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Html;

/// <summary>Media-neutral data URI with bounded-size inspection and byte decoding.</summary>
public sealed class HtmlDataUri {
    private readonly string _source;
    private readonly int _dataStart;
    private string? _data;

    private HtmlDataUri(string metadata, string mediaType, string source, int dataStart, bool isBase64) {
        Metadata = metadata;
        MediaType = mediaType;
        _source = source;
        _dataStart = dataStart;
        IsBase64 = isBase64;
    }

    /// <summary>Metadata without the leading <c>data:</c> prefix.</summary>
    public string Metadata { get; }

    /// <summary>Declared media type.</summary>
    public string MediaType { get; }

    /// <summary>Raw payload after the comma separator.</summary>
    public string Data => _data ??= _source.Substring(_dataStart);

    /// <summary>Whether the payload uses base64 encoding.</summary>
    public bool IsBase64 { get; }

    /// <summary>Tries to parse a data URI with an explicit media type.</summary>
    public static bool TryParse(string? source, out HtmlDataUri dataUri) {
        dataUri = null!;
        if (string.IsNullOrWhiteSpace(source) || !source!.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        int commaIndex = source.IndexOf(',');
        if (commaIndex <= "data:".Length) {
            return false;
        }

        string metadata = source.Substring("data:".Length, commaIndex - "data:".Length);
        string mediaType = GetContentType(metadata);
        if (mediaType.Length == 0) {
            return false;
        }

        dataUri = new HtmlDataUri(
            metadata,
            mediaType,
            source,
            commaIndex + 1,
            HasBase64Flag(metadata));
        return true;
    }

    // Size estimation and decoding read the same normalized payload; a font payload is large.
    private string? _normalizedBase64;

    private string NormalizedBase64Payload =>
        _normalizedBase64 ??= NormalizeBase64Payload(Uri.UnescapeDataString(Data));

    /// <summary>
    /// Whether the payload is unescaped, unspaced and padded, so it is decoded where it stands in the source.
    /// An embedded font or image is large, and most need no normalized copy.
    /// </summary>
    private bool IsPlainBase64 {
        get {
            if (((_source.Length - _dataStart) & 3) != 0) return false;
            return HtmlInlinePayload.Base64End(_source, _dataStart) == _source.Length;
        }
    }

    /// <summary>Decodes the payload as bytes.</summary>
    public byte[] DecodeBytes() {
        if (!IsBase64) {
            return DecodePercentEncodedBytes(Data);
        }

        return IsPlainBase64
            ? OfficeBase64.FromBase64String(_source, _dataStart)
            : OfficeBase64.FromBase64String(NormalizedBase64Payload);
    }

    /// <summary>Attempts to decode the payload as bytes.</summary>
    public bool TryDecodeBytes(out byte[] bytes) {
        bytes = Array.Empty<byte>();
        try {
            bytes = DecodeBytes();
            return bytes.Length > 0;
        } catch (Exception exception) when (exception is FormatException || exception is UriFormatException) {
            return false;
        }
    }

    /// <summary>Decodes the payload using its declared charset, or UTF-8 when no charset is declared.</summary>
    public string DecodeText(Dom.IHtmlEncodingProvider? encodingProvider = null) =>
        (encodingProvider == null ? HtmlTextEncodingResolver.Default : new HtmlTextEncodingResolver(encodingProvider)).ResolveDataUriEncoding(Metadata).GetString(DecodeBytes());

    /// <summary>Attempts to decode the payload using its declared charset, or UTF-8 when none is declared.</summary>
    public bool TryDecodeText(out string text, Dom.IHtmlEncodingProvider? encodingProvider = null) {
        text = string.Empty;
        try {
            text = DecodeText(encodingProvider);
            return true;
        } catch (ArgumentException) {
            return false;
        } catch (FormatException) {
            return false;
        }
    }

    /// <summary>Calculates decoded byte count without allocating the decoded payload.</summary>
    public long EstimateDecodedByteCount() {
        if (!IsBase64) {
            return CountPercentDecodedBytes(Data);
        }

        bool plain = IsPlainBase64;
        string payload = plain ? _source : NormalizedBase64Payload;
        int length = plain ? _source.Length - _dataStart : payload.Length;
        if (length == 0 || length % 4 != 0) {
            throw new FormatException("Invalid base64 data URI payload length.");
        }

        int padding = payload.EndsWith("==", StringComparison.Ordinal) ? 2
            : payload.EndsWith("=", StringComparison.Ordinal) ? 1
            : 0;
        return ((long)length / 4L * 3L) - padding;
    }

    /// <summary>Attempts to calculate decoded byte count without allocating the decoded payload.</summary>
    public bool TryEstimateDecodedByteCount(out long byteCount) {
        byteCount = 0;
        try {
            byteCount = EstimateDecodedByteCount();
            return true;
        } catch (FormatException) {
            return false;
        }
    }

    private static byte[] DecodePercentEncodedBytes(string data) {
        using var stream = new MemoryStream();
        var text = new StringBuilder();
        for (int index = 0; index < data.Length; index++) {
            char character = data[index];
            if (character != '%') {
                text.Append(character);
                continue;
            }

            FlushTextBytes(text, stream);
            stream.WriteByte(ReadEscapedByte(data, index));
            index += 2;
        }

        FlushTextBytes(text, stream);
        return stream.ToArray();
    }

    private static long CountPercentDecodedBytes(string data) {
        long count = 0L;
        var text = new StringBuilder();
        for (int index = 0; index < data.Length; index++) {
            char character = data[index];
            if (character != '%') {
                text.Append(character);
                continue;
            }

            count += Encoding.UTF8.GetByteCount(text.ToString());
            text.Clear();
            _ = ReadEscapedByte(data, index);
            count++;
            index += 2;
        }

        count += Encoding.UTF8.GetByteCount(text.ToString());
        return count;
    }

    private static void FlushTextBytes(StringBuilder text, Stream stream) {
        if (text.Length == 0) {
            return;
        }

        byte[] bytes = Encoding.UTF8.GetBytes(text.ToString());
        stream.Write(bytes, 0, bytes.Length);
        text.Clear();
    }

    private static byte ReadEscapedByte(string data, int percentIndex) {
        if (percentIndex + 2 >= data.Length
            || !TryReadHex(data[percentIndex + 1], out byte high)
            || !TryReadHex(data[percentIndex + 2], out byte low)) {
            throw new UriFormatException("Invalid percent escape in data URI payload.");
        }

        return (byte)((high << 4) | low);
    }

    private static bool TryReadHex(char value, out byte nibble) {
        if (value >= '0' && value <= '9') {
            nibble = (byte)(value - '0');
            return true;
        }

        if (value >= 'A' && value <= 'F') {
            nibble = (byte)(value - 'A' + 10);
            return true;
        }

        if (value >= 'a' && value <= 'f') {
            nibble = (byte)(value - 'a' + 10);
            return true;
        }

        nibble = 0;
        return false;
    }

    private static string GetContentType(string metadata) {
        int separatorIndex = metadata.IndexOf(';');
        string contentType = separatorIndex >= 0 ? metadata.Substring(0, separatorIndex) : metadata;
        return TrimAsciiWhitespace(contentType);
    }

    private static bool HasBase64Flag(string metadata) {
        int separator = metadata.LastIndexOf(';');
        if (separator < 0) return false;
        string finalSegment = TrimAsciiWhitespace(metadata.Substring(separator + 1));
        return finalSegment.Equals("base64", StringComparison.OrdinalIgnoreCase);
    }

    private static string TrimAsciiWhitespace(string value) {
        int start = 0;
        while (start < value.Length && IsAsciiWhitespace(value[start])) start++;
        int end = value.Length;
        while (end > start && IsAsciiWhitespace(value[end - 1])) end--;
        return start == 0 && end == value.Length ? value : value.Substring(start, end - start);
    }

    private static string NormalizeBase64Payload(string payload) {
        if ((payload.Length & 3) == 0 && !ContainsAsciiWhitespace(payload)) return payload;
        var builder = new StringBuilder(payload.Length);
        foreach (char character in payload) {
            if (!IsAsciiWhitespace(character)) {
                builder.Append(character);
            }
        }

        int remainder = builder.Length & 3;
        if (remainder == 2) builder.Append("==");
        else if (remainder == 3) builder.Append('=');
        return builder.ToString();
    }

    private static bool ContainsAsciiWhitespace(string value) {
        // Everything before the first character outside the alphabet is known not to be whitespace.
        for (int index = HtmlInlinePayload.Base64End(value, 0); index < value.Length; index++) {
            if (IsAsciiWhitespace(value[index])) return true;
        }
        return false;
    }

    private static bool IsAsciiWhitespace(char value) => value is '\t' or '\n' or '\f' or '\r' or ' ';
}
