namespace OfficeIMO.Email;

/// <summary>The source of a MIME body whose transfer encoding could not be decoded.</summary>
internal sealed class MimeUndecodedBody {
    private readonly string _text;

    internal MimeUndecodedBody(string text, byte[] payload, string contentType, string transferEncoding) {
        _text = text;
        Payload = payload;
        ContentType = contentType;
        TransferEncoding = transferEncoding;
    }

    /// <summary>Encoded bytes as they were sent.</summary>
    internal byte[] Payload { get; }

    /// <summary>Source content type. Its charset belongs to the encoded text.</summary>
    internal string ContentType { get; }
    internal string TransferEncoding { get; }

    /// <summary>Whether a payload that could not be decoded really is encoded. Some mailers send readable text under a wrong
    /// or misspelled encoding name; that text is the body. Text has markup, spaces or non-ASCII letters all through it.</summary>
    internal static bool LooksEncoded(byte[] payload) {
        int textual = 0, count = 0;
        foreach (byte value in payload) {
            if (value is (byte)'\r' or (byte)'\n') continue;
            count++;
            if (value is (byte)' ' or (byte)'<' or (byte)'>' or >= 0x80) textual++;
        }
        return count > 0 && textual < (count + 31) / 32;
    }

    internal MimeUndecodedBody? IfUnchanged(string? text) =>
        string.Equals(text, _text, StringComparison.Ordinal) ? this : null;
}
