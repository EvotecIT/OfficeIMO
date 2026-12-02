using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

internal static class CabinetVolumeSources {
    internal static byte[][] Snapshot(IReadOnlyList<Stream> orderedVolumes, ArchiveLimits limits, CancellationToken token, out long length) {
        ArgumentNullException.ThrowIfNull(orderedVolumes);
        int count = orderedVolumes.Count;
        if (count == 0) throw new ArgumentException("Supply at least one cabinet volume.", nameof(orderedVolumes));
        ArchiveLimits.Check(count, Math.Min(limits.Cabinets, 65536), nameof(ArchiveExtractionOptions.MaxCabinetCount));
        var parts = new byte[count][];
        length = 0;
        byte[]? buffer = null;
        for (int index = 0; index < parts.Length; index++) {
            token.ThrowIfCancellationRequested();
            Stream source = orderedVolumes[index] ?? throw new ArgumentException("A cabinet volume is null.", nameof(orderedVolumes));
            if (!source.CanRead) throw new ArgumentException("A cabinet volume must be readable.", nameof(orderedVolumes));
            long maximum = Math.Min(limits.Input - length, int.MaxValue);
            if (source.CanSeek) {
                long remaining = source.Length - source.Position;
                ArchiveLimits.Check(remaining, maximum, nameof(ArchiveExtractionOptions.MaxInputBytes));
                limits.Operation.AdmitInput(remaining);
                parts[index] = OfficeArchiveSafety.ReadEntryBytes(source, remaining, maximum, token);
            } else {
                using var spool = new ArchiveSpillStream();
                ArchiveReader.AppendSnapshot(source, spool, limits, buffer ??= new byte[65536], token, maximum);
                spool.Position = 0;
                parts[index] = OfficeArchiveSafety.ReadEntryBytes(spool, spool.Length, maximum, token);
            }
            length += parts[index].LongLength;
        }
        return parts;
    }
}
