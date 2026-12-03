using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Provides inert inspection of native Crystal report candidates.</summary>
public static class CrystalReportImport {
    /// <summary>Inspects the compound container of a Crystal report candidate.</summary>
    /// <remarks>This operation reads directory metadata without decoding the report definition or saved data.</remarks>
    public static CrystalReportContainer InspectContainer(string path, OfficeLegacyImportLimits? limits = null,
        CancellationToken cancellationToken = default) {
        using var source = File.OpenRead(path);
        return InspectContainer(source, limits, cancellationToken);
    }

    /// <summary>Inspects from the stream's current position and leaves the caller's stream open.</summary>
    public static CrystalReportContainer InspectContainer(Stream source, OfficeLegacyImportLimits? limits = null,
        CancellationToken cancellationToken = default) {
        OfficeLegacyImportLimits settings = limits?.Clone() ?? new OfficeLegacyImportLimits();
        byte[] bytes = OfficeLegacyImportBuffer.ReadAll(source, settings, cancellationToken);
        using var container = new MemoryStream(bytes, writable: false);
        try {
            if (!OfficeCompoundFileReader.TryInspectDirectory(container, settings.MaxInputBytes,
                    settings.MaxCompoundStreams, cancellationToken, out var entries, out var error,
                    preserveResourceLimits: true)) {
                throw new InvalidDataException(error ?? "The input is not a readable compound report container.");
            }

            var streams = entries.Where(entry => entry.IsStream && !entry.IsFallback)
                .Select(entry => new CrystalContainerStream(entry.Path, checked((long)entry.Size))).ToArray();
            cancellationToken.ThrowIfCancellationRequested();
            using var sha256 = SHA256.Create();
            string digest = BitConverter.ToString(sha256.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
            return new CrystalReportContainer(digest, streams);
        } catch (OfficeCompoundStreamLimitExceededException exception) {
            throw new OfficeInspectionResourceLimitException("crystal-report-container", exception.LimitName,
                exception.MaximumValue, exception);
        }
    }
}
