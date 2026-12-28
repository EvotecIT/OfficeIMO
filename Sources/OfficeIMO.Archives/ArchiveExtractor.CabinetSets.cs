using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    /// <summary>Verifies a complete, explicitly ordered cabinet set and publishes selected portable members together.
    /// Streams are consumed from their current positions and left open. Embedded links never select other sources.</summary>
    internal static ArchiveExtractionResult ExtractCabinetVolumes(IReadOnlyList<Stream> orderedVolumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(orderedVolumes);
        return ExtractCabinetVolumes(destinationDirectory, options, cancellationToken,
            limits => CabinetVolumeSources.Snapshot(orderedVolumes, limits, cancellationToken, out _));
    }

    private static ArchiveExtractionResult ExtractCabinetVolumes(string destinationDirectory, ArchiveExtractionOptions? options,
        CancellationToken cancellationToken, Func<ArchiveLimits, byte[][]> snapshot) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        cancellationToken.ThrowIfCancellationRequested();
        RequireAllowedFormat(limits, ArchiveFormatKind.Cab);
        var output = ResolveDestination(destinationDirectory, limits);
        byte[][] volumes = snapshot(limits);
        const int directoryRecords = ArchiveReaderOptions.DefaultMaxDirectoryRecords;
        var directoryBudget = new OfficeCabinetDirectoryBudget(directoryRecords);
        OfficeCabinetArchiveReader.SetInspection cabinet;
        try {
            cabinet = OfficeCabinetArchiveReader.InspectSet(volumes, limits.Expanded, limits.Entry, limits.Entries,
                directoryBudget, cancellationToken);
        } catch (OfficeCabinetException error) { throw limits.Translate(error, directoryMaximum: directoryRecords); }
        limits.Operation.AdmitEntries(cabinet.Members.Count);
        var paths = new ArchivePaths(limits);
        var selected = new List<int>();
        var targets = new string[cabinet.Members.Count];
        foreach (OfficeCabinetMemberInfo member in cabinet.Members) {
            cancellationToken.ThrowIfCancellationRequested();
            if (paths.Select(member.Name) is not { } path) continue;
            selected.Add(member.Ordinal);
            targets[member.Ordinal] = path;
        }
        return Publish(output, limits, ArchiveFormatKind.Cab, cancellationToken, (staging, files) => {
            long total = 0;
            cabinet.ExtractSelected(selected, limits.Expanded, limits.DecompressionWork,
                (ordinal, bytes) => WriteCabinetFile(staging, targets[ordinal], bytes, cabinet.Members[ordinal].Timestamp, limits, files, ref total, cancellationToken), cancellationToken);
            return total;
        });
    }
}
