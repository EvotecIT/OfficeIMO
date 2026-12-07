using System.IO.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing.Binary;

namespace OfficeIMO.PowerPoint.LegacyPpt;

internal sealed partial class LegacyPptDocument {
    private static bool HasSmartArtPictureFallback(IReadOnlyList<OfficeArtProperty> properties) {
        const int maximumPackageBytes = 8 * 1024 * 1024;
        // The native picture's metroBlob is an Office round-trip package. Only inventory its entries.
        var package = properties.LastOrDefault(property => property.PropertyId == 0x03a9);
        if (package == null || !package.HasCompleteComplexData || package.Value > maximumPackageBytes
            || package.CopyComplexData() is not { Length: > 4 } bytes
            || bytes[0] != 'P' || bytes[1] != 'K' || bytes[2] != 3 || bytes[3] != 4) return false;
        var directory = OfficeArchiveSafety.ScanZipCentralDirectory(bytes, entryLimit: 64);
        if (!directory.IsValid || directory.LimitExceeded) return false;

        try {
            using var stream = new MemoryStream(bytes, writable: false);
            using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
            return archive.GetEntry("drs/e2oDoc.xml") != null
                && archive.Entries.Any(entry => entry.FullName.StartsWith("drs/diagrams/data", StringComparison.Ordinal)
                    && entry.FullName.EndsWith(".xml", StringComparison.Ordinal));
        } catch (Exception exception) when (exception is InvalidDataException or IOException) {
            return false;
        }
    }
}
