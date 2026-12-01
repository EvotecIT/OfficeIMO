using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOpenDocumentConversionExtensions {
    private const string ThumbnailRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";
    private static readonly Lazy<byte[]?> DefaultPowerPointThumbnail = new(() => {
        using PowerPointDocument baseline = PowerPointDocument.Create(new MemoryStream(),
            new PowerPointCreateOptions());
        return ReadPowerPointThumbnail(baseline.RootRelatedPart(ThumbnailRelationship));
    });

    private static byte[]? ReadPowerPointThumbnail(PowerPointPartRef part) {
        if (part.IsNone) return null;
        const int maximumThumbnailBytes = 1024 * 1024;
        using Stream stream = part.OpenContentStream(CancellationToken.None);
        using MemoryStream copy = new();
        byte[] buffer = new byte[8192];
        int read;
        while ((read = stream.Read(buffer, 0, buffer.Length)) > 0) {
            if (copy.Length + read > maximumThumbnailBytes) return null;
            copy.Write(buffer, 0, read);
        }
        return copy.ToArray();
    }

    private static int CountUnmappedPowerPointThumbnail(PowerPointDocument source) {
        PowerPointPartRef part = source.RootRelatedPart(ThumbnailRelationship);
        if (part.IsNone) return 0;
        byte[]? baseline = DefaultPowerPointThumbnail.Value;
        if (baseline == null) return 1;
        using Stream stream = part.OpenContentStream(CancellationToken.None);
        byte[] buffer = new byte[8192];
        int offset = 0;
        while (offset < baseline.Length) {
            int read = stream.Read(buffer, 0, Math.Min(buffer.Length, baseline.Length - offset));
            if (read == 0) return 1;
            for (int index = 0; index < read; index++) {
                if (buffer[index] != baseline[offset + index]) return 1;
            }
            offset += read;
        }
        return stream.ReadByte() == -1 ? 0 : 1;
    }
}
