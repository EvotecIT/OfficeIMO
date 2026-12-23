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

    internal MimeUndecodedBody? IfUnchanged(string? text) =>
        string.Equals(text, _text, StringComparison.Ordinal) ? this : null;
}
