using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

// Foreign images are page content, separate from decorative stencil preview artwork.
internal static partial class VisioForeignImage {
    private const int MaximumEncodedBytes = 64 * 1024 * 1024;
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/visio/2012/main";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal static bool IsForeign(VisioShape shape) => string.Equals(shape.Type ?? MasterShape(shape)?.Type, "Foreign", StringComparison.OrdinalIgnoreCase);
    private static VisioShape? MasterShape(VisioShape shape) => shape.MasterShape ?? shape.Master?.Shape;
    private static XElement? ForeignData(VisioShape shape) => shape.PreservedShapeChildren
        .Select(entry => entry.RawElement).FirstOrDefault(element => element?.Name == Ns + "ForeignData");

    /// <summary>The picture a foreign shape shows, or <c>null</c> for other embedded content.</summary>
    private static VisioForeignResource? FindImage(VisioShape shape) {
        VisioShape owner = shape;
        XElement? foreign = ForeignData(owner);
        if (foreign == null && MasterShape(shape) is VisioShape master) { owner = master; foreign = ForeignData(master); }
        string? id = (string?)foreign?.Element(Ns + "Rel")?.Attribute(Relationships + "id");
        VisioForeignResource? resource = owner.ForeignResources.FirstOrDefault(candidate => candidate.RelationshipId == id);
        // An embedded object is shown by the picture stored with it.
        bool preview = resource?.Preview != null;
        resource = resource?.Preview ?? resource;
        return resource != null && resource.RelationshipType.EndsWith("/image", StringComparison.Ordinal) &&
            (preview || (string?)foreign?.Attribute("ForeignType") is "Bitmap" or "Metafile" or "EnhMetaFile") ? resource : null;
    }

    /// <summary>Gets the bytes of a Windows metafile that can be drawn, so a drawing keeps it as a vector picture.</summary>
    internal static bool TryGetMetafile(VisioShape shape, CancellationToken cancellationToken, out byte[] bytes, out string? omitted) {
        omitted = null;
        bytes = FindImage(shape)?.Bytes ?? Array.Empty<byte>();
        return bytes.Length <= MaximumEncodedBytes && OfficeMetafileSvgConverter.TryConvertPreferred(bytes, null, out _, out omitted, cancellationToken);
    }

    /// <summary>Encodes the picture for vector output: a Windows metafile as SVG, anything else as decoded PNG.</summary>
    internal static byte[] Encode(VisioShape shape, IOfficeRasterImageCodec? codec, ICollection<OfficeDiagnostic>? diagnostics,
        string? source, out string contentType, CancellationToken cancellationToken) {
        if (FindImage(shape) is VisioForeignResource image && image.Bytes.Length <= MaximumEncodedBytes &&
            OfficeMetafileSvgConverter.TryConvertPreferred(image.Bytes, codec, out byte[] svg, out string? omitted, cancellationToken)) {
            if (omitted != null) diagnostics?.Add(OfficeMetafileSvgConverter.CreateOmissionDiagnostic(omitted, Location(shape, source)));
            contentType = "image/svg+xml";
            return svg;
        }
        contentType = "image/png";
        return OfficePngWriter.Encode(Decode(shape, codec, diagnostics, source, cancellationToken), cancellationToken: cancellationToken);
    }

    internal static OfficeRasterImage Decode(VisioShape shape, IOfficeRasterImageCodec? codec,
        ICollection<OfficeDiagnostic>? diagnostics, string? source, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        VisioForeignResource? resource = FindImage(shape);
        bool image = resource != null;
        string location = Location(shape, source);
        if (image) {
            byte[] bytes = PrepareBitmap(resource!.Bytes);
            if (!ReferenceEquals(bytes, resource.Bytes))
                diagnostics?.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Information,
                    "VISIO_BITMAP_SIZE_NORMALIZED", "A zero BMP file-size field was supplied for decoding; the original embedded bytes remain unchanged.", location));
            var options = new OfficeRasterDecodeOptions {
                MaxEncodedBytes = MaximumEncodedBytes, MaxDecodedPixels = 32_000_000,
                CancellationToken = cancellationToken, ImageCodec = codec
            };
            if (OfficeRasterImageDecoder.TryDecode(bytes, options, out OfficeRasterImage? raster, out OfficeRasterDecodeInfo info) && raster != null) {
                if (info.UsedCallerCodec)
                    new OfficeRasterImageFallbackCodec(null, diagnostics, location).AddCallerCodecDiagnostic(resource.ContentType);
                if (info.FramesOrPagesDiscarded || info.AnimationDiscarded)
                    diagnostics?.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                        OfficeImageExportDiagnosticCodes.SourceImageStaticFrameSelected,
                        info.Diagnostic ?? "Only the first image frame or page is rendered.", location, OfficeConversionLossKind.Omission));
                if (info.OmittedContent != null) diagnostics?.Add(OfficeMetafileSvgConverter.CreateOmissionDiagnostic(info.OmittedContent, location));
                if (info.ColorNote is string colorNote) diagnostics?.Add(OfficeImageExportDiagnostics.CreateColorNote(colorNote, location));
                return raster;
            }
        }
        // The object itself and unrecognized payloads never enter the image codec, even when they resemble images.
        new OfficeRasterImageFallbackCodec(null, diagnostics, location).TryDecode(Array.Empty<byte>(),
            image ? "unsupported image or image outside the decoding limits" : "unsupported or unavailable Visio foreign content", out OfficeRasterImage? placeholder);
        return placeholder!;
    }

    private static string Location(VisioShape shape, string? source) =>
        (source ?? "Visio page") + " / " + (shape.NameU ?? shape.Id);

    // Some independent VDX producers embed BMP streams with an unspecified bfSize.
    // Supply the bounded payload length only for decoding; all other BMP checks remain shared.
    internal static byte[] PrepareBitmap(byte[] bytes) {
        if (bytes.Length < 54 || bytes[0] != 'B' || bytes[1] != 'M' || bytes[2] != 0 || bytes[3] != 0 || bytes[4] != 0 || bytes[5] != 0) return bytes;
        byte[] copy = (byte[])bytes.Clone();
        for (int index = 0; index < 4; index++) copy[2 + index] = (byte)(bytes.Length >> (index * 8));
        return copy;
    }
}
