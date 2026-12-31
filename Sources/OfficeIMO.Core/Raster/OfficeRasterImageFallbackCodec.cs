namespace OfficeIMO.Drawing;

/// <summary>
/// Reusable final codec in a raster pipeline: it delegates formats not handled by Drawing to an
/// optional codec, then emits a visible placeholder and diagnostic instead of silently dropping content.
/// </summary>
internal sealed class OfficeRasterImageFallbackCodec : IOfficeRasterImageCodec {
    private readonly IOfficeRasterImageCodec? _innerCodec;
    private readonly ICollection<OfficeDiagnostic>? _diagnostics;
    private readonly string? _source;

    /// <summary>Creates a fallback around an optional application-supplied decoder.</summary>
    public OfficeRasterImageFallbackCodec(
        IOfficeRasterImageCodec? innerCodec = null,
        ICollection<OfficeDiagnostic>? diagnostics = null,
        string? source = null) {
        _innerCodec = innerCodec;
        _diagnostics = diagnostics;
        _source = source;
    }

    internal IOfficeRasterImageCodec? SourceCodec => _innerCodec;

    internal void AddCodecUnavailableDiagnostic(OfficeRasterDecodeInfo info) {
        if (info.CodecUnavailableReason == OfficeRasterCodecUnavailableReason.None) return;
        _diagnostics?.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Error,
            global::OfficeIMO.OfficeDiagnosticCodes.ImageCodecUnavailable,
            info.CodecUnavailableReason + ": " + info.Diagnostic, _source));
    }

    internal OfficeRasterImage CreateFallbackImage(string? contentType, int width, int height, string? detail) {
        AddDiagnostic(contentType, detail);
        return CreatePlaceholder(width, height);
    }

    /// <inheritdoc />
    public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
        if (_innerCodec != null) {
            try {
                if (_innerCodec.TryDecode((byte[])encodedBytes.Clone(), contentType, out image) && image != null) {
                    AddCallerCodecDiagnostic(contentType);
                    return true;
                }
            } catch (Exception exception) when (
                exception is ArgumentException ||
                exception is FormatException ||
                exception is InvalidOperationException ||
                exception is IOException ||
                exception is NotSupportedException ||
                exception is OverflowException) {
                AddDiagnostic(contentType, exception.Message);
                image = CreatePlaceholder();
                return true;
            }
        }

        if (OfficeMetafileSvgConverter.IsMetafile(encodedBytes) && OfficeRasterImageDecoder.TryDecode(encodedBytes,
                (OfficeRasterDecodeOptions?)null, out image, out OfficeRasterDecodeInfo info) && image != null) {
            if (info.OmittedContent != null) AddMetafileOmissionDiagnostic(info.OmittedContent);
            return true;
        }

        AddDiagnostic(contentType, null);
        image = CreatePlaceholder();
        return true;
    }

    internal void AddCallerCodecDiagnostic(string? contentType) {
        string format = string.IsNullOrWhiteSpace(contentType) ? "unknown image data" : contentType!;
        _diagnostics?.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Information,
            OfficeImageExportDiagnosticCodes.SourceImageDecodedByCallerCodec,
            "The caller-supplied codec decoded " + format + ".",
            _source));
    }

    internal void AddStaticFrameDiagnostic(OfficeRasterDecodeInfo info) {
        _diagnostics?.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning,
            OfficeImageExportDiagnosticCodes.SourceImageStaticFrameSelected,
            info.Diagnostic ?? "The selected static image does not retain animation or other frames/pages.",
            _source, OfficeConversionLossKind.Omission));
    }

    internal void AddMetafileOmissionDiagnostic(string omitted) => _diagnostics?.Add(OfficeMetafileSvgConverter.CreateOmissionDiagnostic(omitted, _source));

    internal void AddDecodeOmissionDiagnostic(string message) => _diagnostics?.Add(OfficeImageExportDiagnostics.Create(
        OfficeDiagnosticSeverity.Warning, OfficeImageExportDiagnosticCodes.SourceImageDecodeOmitted, message, _source, OfficeConversionLossKind.Omission));

    internal void AddColorNoteDiagnostic(string note) => _diagnostics?.Add(OfficeImageExportDiagnostics.CreateColorNote(note, _source));

    private void AddDiagnostic(string? contentType, string? detail) {
        string format = string.IsNullOrWhiteSpace(contentType) ? "unknown image data" : contentType!;
        string message = "Drawing could not decode " + format + "; a visible placeholder was rendered.";
        if (!string.IsNullOrWhiteSpace(detail)) message += " " + detail;
        _diagnostics?.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning,
            OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback,
            message,
            _source,
            OfficeConversionLossKind.Omission));
    }

    private static OfficeRasterImage CreatePlaceholder(int width = 32, int height = 32) {
        var image = new OfficeRasterImage(width, height, OfficeColor.FromRgb(245, 245, 245));
        OfficeColor border = OfficeColor.FromRgb(150, 150, 150);
        OfficeColor cross = OfficeColor.FromRgb(190, 70, 70);
        if (width == height) {
            for (int offset = 0; offset < width; offset++) {
                image.SetPixel(offset, 0, border);
                image.SetPixel(offset, height - 1, border);
                image.SetPixel(0, offset, border);
                image.SetPixel(width - 1, offset, border);
                image.SetPixel(offset, offset, cross);
                image.SetPixel(width - 1 - offset, offset, cross);
            }
            return image;
        }
        for (int x = 0; x < width; x++) {
            image.SetPixel(x, 0, border);
            image.SetPixel(x, height - 1, border);
        }
        for (int y = 0; y < height; y++) {
            image.SetPixel(0, y, border);
            image.SetPixel(width - 1, y, border);
            int x = height == 1 ? 0 : (int)((long)y * (width - 1) / (height - 1));
            image.SetPixel(x, y, cross);
            image.SetPixel(width - 1 - x, y, cross);
        }
        return image;
    }
}
