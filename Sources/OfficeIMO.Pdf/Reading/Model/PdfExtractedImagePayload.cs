using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>The extracted bytes of an image and the facts that depend on how they were produced.</summary>
internal sealed class PdfExtractedImagePayload {
    internal PdfExtractedImagePayload(
        byte[] bytes,
        bool ownsBytes,
        string? fileExtension,
        string? mimeType,
        bool isImageFile,
        string? transparencyMaskKind,
        bool transparencyMaskResolved) {
        // A payload built for this image, such as a normalized PNG, is not shared; source stream bytes are.
        _bytes = ownsBytes ? bytes : (byte[])bytes.Clone();
        Facts = new PdfExtractedImagePayloadFacts(fileExtension, mimeType, isImageFile, transparencyMaskKind, transparencyMaskResolved);
    }

    internal PdfExtractedImagePayload(byte[] ownedBytes, PdfExtractedImagePayloadFacts facts) {
        _bytes = ownedBytes;
        Facts = facts;
    }

    internal PdfExtractedImagePayload(OfficeDeferredImageBytes deferred, PdfExtractedImagePayloadFacts facts) {
        _deferred = deferred;
        Facts = facts;
    }

    private readonly byte[]? _bytes;
    private readonly OfficeDeferredImageBytes? _deferred;

    internal byte[] Bytes => _bytes ?? _deferred!.GetBytes();
    /// <summary>Stands for bytes that are built when a drawing needs them, or null when they exist already.</summary>
    internal byte[]? DeferredHandle => _deferred?.Handle;
    internal PdfExtractedImagePayloadFacts Facts { get; }
}

/// <summary>An image that was left for later could not be built as expected, so its page has to be read without that.</summary>
internal sealed class PdfDeferredImageException : Exception {
    internal PdfDeferredImageException(Exception? innerException = null) : base("A deferred PDF image could not be built.", innerException) { }
}

/// <summary>What an extracted payload is, kept apart from its bytes so a deferred image can answer without holding them.</summary>
internal sealed class PdfExtractedImagePayloadFacts {
    internal PdfExtractedImagePayloadFacts(
        string? fileExtension,
        string? mimeType,
        bool isImageFile,
        string? transparencyMaskKind,
        bool transparencyMaskResolved) {
        FileExtension = fileExtension;
        MimeType = mimeType;
        IsImageFile = isImageFile;
        TransparencyMaskKind = transparencyMaskKind;
        TransparencyMaskResolved = transparencyMaskResolved;
    }

    internal string? FileExtension { get; }
    internal string? MimeType { get; }
    internal bool IsImageFile { get; }
    internal string? TransparencyMaskKind { get; }
    internal bool TransparencyMaskResolved { get; }
}
