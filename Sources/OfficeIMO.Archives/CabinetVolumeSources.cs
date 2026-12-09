using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

internal static class CabinetVolumeSources {
    internal static byte[][] Snapshot(IReadOnlyList<Stream> orderedVolumes, ArchiveLimits limits, CancellationToken token, out long length) {
        ArgumentNullException.ThrowIfNull(orderedVolumes);
        return Snapshot(orderedVolumes.Count, index => orderedVolumes[index]
            ?? throw new ArgumentException("A cabinet volume is null.", nameof(orderedVolumes)),
            ownsVolumes: false, limits, token, out length);
    }

    internal static byte[][] Snapshot(IReadOnlyList<string> orderedPaths, ArchiveLimits limits, CancellationToken token, out long length) {
        ArgumentNullException.ThrowIfNull(orderedPaths);
        return Snapshot(orderedPaths.Count, index => {
            string path = orderedPaths[index];
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        }, ownsVolumes: true, limits, token, out length);
    }

    private static byte[][] Snapshot(int count, Func<int, Stream> open, bool ownsVolumes,
        ArchiveLimits limits, CancellationToken token, out long length) {
        if (count == 0) throw new ArgumentException("Supply at least one cabinet volume.");
        ArchiveLimits.Check(count, Math.Min(limits.Cabinets, 65536), nameof(ArchiveExtractionOptions.MaxCabinetCount));
        var parts = new byte[count][];
        length = 0;
        byte[]? buffer = null;
        for (int index = 0; index < parts.Length; index++) {
            token.ThrowIfCancellationRequested();
            Stream source = open(index);
            using var owned = ownsVolumes ? source : null;
            if (!source.CanRead) throw new ArgumentException("A cabinet volume must be readable.");
            long maximum = Math.Min(limits.Input - length, int.MaxValue);
            if (source.CanSeek) {
                long remaining = source.Length - source.Position;
                ArchiveLimits.Check(remaining, maximum, nameof(ArchiveExtractionOptions.MaxInputBytes));
                limits.Operation.AdmitInput(remaining);
                parts[index] = OfficeArchiveSafety.ReadEntryBytes(source, remaining, maximum, token);
            } else {
                using var spool = new ArchiveSpillStream();
                ArchiveFormatReader.AppendSnapshot(source, spool, limits, buffer ??= new byte[65536], token, maximum);
                spool.Position = 0;
                parts[index] = OfficeArchiveSafety.ReadEntryBytes(spool, spool.Length, maximum, token);
            }
            length += parts[index].LongLength;
        }
        return parts;
    }
}
