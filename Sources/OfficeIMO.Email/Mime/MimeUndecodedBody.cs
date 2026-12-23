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
    /// or misspelled encoding name; that text is the body. Text has markup, spaces or non-ASCII letters all through it.
    /// Under an unknown encoding name, a payload too short to have any is taken as text too.</summary>
    internal static bool LooksEncoded(byte[] payload, bool unknownEncoding) {
        int textual = 0, count = 0;
        foreach (byte value in payload) {
            if (value is (byte)'\r' or (byte)'\n') continue;
            count++;
            if (value is (byte)' ' or (byte)'<' or (byte)'>' or >= 0x80) textual++;
        }
        return count > (unknownEncoding ? 32 : 0) && textual < (count + 31) / 32;
    }

    internal MimeUndecodedBody? IfUnchanged(string? text) =>
        string.Equals(text, _text, StringComparison.Ordinal) ? this : null;

    /// <summary>Reports that another message received the encoded source of this body where a reader expects its text.</summary>
    internal static EmailDiagnostic CreateCopiedDiagnostic(string kind) => new EmailDiagnostic("EMAIL_BODY_CONTENT_NOT_DECODED",
        string.Concat("The ", kind, " body could not be decoded when the message was read, so its encoded source was copied instead of its text."),
        location: string.Concat("body/", kind));
}
