namespace OfficeIMO.Archives;

/// <summary>Copies ordered ZIP parts into private storage while preserving their logical disk starts.</summary>
internal static class ZipVolumeSnapshots {
    private const int MaximumVolumeCount = 1024;
    internal static readonly IReadOnlyList<long> SingleVolume = Array.AsReadOnly(new long[] { 0 });

    internal static (Stream Source, IReadOnlyList<long> Starts) Create(IReadOnlyList<Stream> orderedVolumes,
        ArchiveLimits limits, CancellationToken token, bool restorePositions = false) {
        ArgumentNullException.ThrowIfNull(orderedVolumes);
        return Create(orderedVolumes.Count, index => orderedVolumes[index]
            ?? throw new ArgumentException("A ZIP volume stream cannot be null.", nameof(orderedVolumes)),
            limits, token, leaveOpen: true, restorePositions);
    }

    internal static (Stream Source, IReadOnlyList<long> Starts) Create(IReadOnlyList<string> orderedPaths,
        ArchiveLimits limits, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(orderedPaths);
        return Create(orderedPaths.Count, index => {
            string path = orderedPaths[index];
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        }, limits, token, leaveOpen: false, restorePositions: false);
    }

    private static (Stream Source, IReadOnlyList<long> Starts) Create(int count, Func<int, Stream> open,
        ArchiveLimits limits, CancellationToken token, bool leaveOpen, bool restorePositions) {
        if (count == 0) throw new ArgumentException("Supply at least one ZIP volume.");
        ArchiveLimits.Check(count, MaximumVolumeCount, "MaxVolumeCount");
        token.ThrowIfCancellationRequested();
        var snapshot = new ArchiveSpillStream();
        try {
            var starts = new long[count];
            var buffer = new byte[81920];
            for (int index = 0; index < count; index++) {
                token.ThrowIfCancellationRequested();
                Stream source = open(index);
                using var owned = leaveOpen ? null : source;
                long offset = snapshot.Length;
                starts[index] = offset;
                if (restorePositions && source.CanSeek) {
                    long originalPosition = source.Position;
                    try {
                        source.Position = 0;
                        ArchiveFormatReader.AppendSnapshot(source, snapshot, limits, buffer, token);
                    } finally {
                        source.Position = originalPosition;
                    }
                } else ArchiveFormatReader.AppendSnapshot(source, snapshot, limits, buffer, token);
                if (snapshot.Length == offset) throw new ArchiveCorruptionException("A ZIP volume cannot be empty.");
            }
            snapshot.Position = 0;
            return (snapshot, starts);
        } catch { snapshot.Dispose(); throw; }
    }
}
