using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

/// <summary>Preserves native ODF admission identity without treating corrupt data as a quota.</summary>
internal static class OdfAdmission {
    internal static OfficeLimitExceededException Limit(string name, long maximum, Exception? inner = null) =>
        OfficeInspectionLimit.Exceeded("opendocument", name, maximum, inner);

    internal static byte[] ReadSnapshot(Stream stream, long maximum, CancellationToken cancellationToken = default) {
        try { return OfficeStreamReader.ReadAllBytes(stream, cancellationToken, maximum); }
        catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw Limit(nameof(OdfLoadOptions.MaxPackageBytes), maximum, exception);
        }
    }
}
