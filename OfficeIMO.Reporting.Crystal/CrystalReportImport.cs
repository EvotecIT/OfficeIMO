using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Provides inert inspection of native Crystal report candidates.</summary>
public static class CrystalReportImport {
    /// <summary>Inspects the compound container of a Crystal report candidate.</summary>
    /// <remarks>This operation reads directory metadata and the plaintext definition header.</remarks>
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
            var contents = streams.FirstOrDefault(entry => string.Equals(entry.Path, "Contents", StringComparison.OrdinalIgnoreCase));
            CrystalDefinitionEnvelope? envelope = contents is null ? null : ReadDefinitionEnvelope(container, contents, settings, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            using var sha256 = SHA256.Create();
            string digest = BitConverter.ToString(sha256.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
            return new CrystalReportContainer(digest, streams, envelope);
        } catch (OfficeCompoundStreamLimitExceededException exception) {
            throw new OfficeInspectionResourceLimitException("crystal-report-container", exception.LimitName,
                exception.MaximumValue, exception);
        }
    }

    internal static byte[] ReadDefinitionPayload(Stream source, byte[]? formatKey,
        OfficeLegacyImportLimits? limits = null, CancellationToken cancellationToken = default) {
        OfficeLegacyImportLimits settings = limits?.Clone() ?? new OfficeLegacyImportLimits();
        byte[] bytes = OfficeLegacyImportBuffer.ReadAll(source, settings, cancellationToken);
        using var container = new MemoryStream(bytes, writable: false);
        try {
            using var compound = new OfficeCompoundFileReader.ReadSession(container, CompoundOptions(settings),
                leaveOpen: true, cancellationToken);
            if (compound.HasInvalidDirectoryTree) throw new InvalidDataException("The Crystal report directory tree is invalid.");
            var contents = compound.Entries.SingleOrDefault(entry => entry.IsStream && !entry.IsFallback
                && string.Equals(entry.Path, "Contents", StringComparison.OrdinalIgnoreCase))
                ?? throw new InvalidDataException("The Crystal report has no root Contents stream.");
            using Stream definition = compound.OpenStream(contents.Path);
            return CrystalDefinitionPayload.Read(definition, settings, formatKey, cancellationToken);
        } catch (OfficeCompoundStreamLimitExceededException exception) {
            throw new OfficeInspectionResourceLimitException("crystal-report-container", exception.LimitName, exception.MaximumValue, exception);
        } catch (OfficeDecompressionSizeLimitException exception) {
            throw new OfficeInspectionResourceLimitException("crystal-report-definition", nameof(settings.MaxResourceBytes), settings.MaxResourceBytes, exception);
        }
    }

    private static CrystalDefinitionEnvelope? ReadDefinitionEnvelope(Stream container, CrystalContainerStream contents,
        OfficeLegacyImportLimits settings, CancellationToken cancellationToken) {
        container.Position = 0;
        if (!OfficeCompoundFileReader.TryOpenStream(container, CompoundOptions(settings),
                (path, _) => string.Equals(path, contents.Path, StringComparison.OrdinalIgnoreCase),
                leaveOpen: true, cancellationToken, out Stream? stream, out _, CrystalDefinitionEnvelope.MaximumPrefixLength)) {
            return null;
        }

        using (stream) {
            byte[] prefix = new byte[checked((int)stream!.Length)];
            stream.ReadExactly(prefix);
            return CrystalDefinitionEnvelope.Read(prefix, contents.Length);
        }
    }

    private static OfficeCompoundReadOptions CompoundOptions(OfficeLegacyImportLimits settings) => new(
        maxDirectoryEntries: settings.MaxCompoundStreams, maxStreamCount: settings.MaxCompoundStreams,
        maxStreamBytes: settings.MaxInputBytes, maxTotalStreamBytes: settings.MaxInputBytes, preserveResourceLimits: true);
}
