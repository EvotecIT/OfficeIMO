namespace OfficeIMO.Archives.Rar5;

/// <summary>Owns the ordered immutable inputs of one RAR5 operation.</summary>
internal sealed class Rar5VolumeSnapshots : IDisposable {
    private const int MaximumInMemoryBytes = 64 * 1024 * 1024;
    private readonly List<Stream> _volumes;

    private Rar5VolumeSnapshots(int count) => _volumes = new List<Stream>(count);

    internal IReadOnlyList<Stream> Volumes => _volumes;
    internal long Length { get; private set; }

    internal static Rar5VolumeSnapshots Create(IReadOnlyList<string> paths, ArchiveLimits limits, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(paths);
        return Create(paths.Count, nameof(paths), limits, token, (index, remaining, memoryLimit) => {
            string path = paths[index];
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            if (source.Length > remaining) throw ArchiveLimits.Exceeded(nameof(ArchiveInspectionOptions.MaxInputBytes), limits.Input);
            return ArchiveFormatReader.Snapshot(source, limits, token, remaining, memoryLimit);
        });
    }

    internal static Rar5VolumeSnapshots Create(IReadOnlyList<Stream> volumes, ArchiveLimits limits, CancellationToken token,
        bool restoreSeekablePositions) {
        ArgumentNullException.ThrowIfNull(volumes);
        return Create(volumes.Count, nameof(volumes), limits, token, (index, remaining, memoryLimit) => {
            Stream source = volumes[index] ?? throw new ArgumentException("A RAR5 volume stream cannot be null.", nameof(volumes));
            if (!restoreSeekablePositions || !source.CanSeek)
                return ArchiveFormatReader.Snapshot(source, limits, token, remaining, memoryLimit);
            long originalPosition = source.Position;
            Stream? snapshot = null;
            try {
                if (source.Length > remaining) throw ArchiveLimits.Exceeded(nameof(ArchiveInspectionOptions.MaxInputBytes), limits.Input);
                source.Position = 0;
                snapshot = ArchiveFormatReader.Snapshot(source, limits, token, remaining, memoryLimit);
                return snapshot;
            } finally {
                try { source.Position = originalPosition; }
                catch { snapshot?.Dispose(); throw; }
            }
        });
    }

    private static Rar5VolumeSnapshots Create(int count, string parameter, ArchiveLimits limits, CancellationToken token,
        Func<int, long, int, Stream> snapshot) {
        token.ThrowIfCancellationRequested();
        if (count == 0) throw new ArgumentException("Supply at least one RAR5 volume.", parameter);
        ArchiveLimits.Check(count, Rar5Archive.MaxVolumeCount, "MaxVolumeCount");
        var result = new Rar5VolumeSnapshots(count);
        try {
            for (int index = 0; index < count; index++) {
                token.ThrowIfCancellationRequested();
                int memoryLimit = (int)Math.Min(ArchiveSpillStream.DefaultMemoryLimit, Math.Max(0, MaximumInMemoryBytes - result.Length));
                Stream volume = snapshot(index, limits.Input - result.Length, memoryLimit);
                result._volumes.Add(volume);
                result.Length += volume.Length;
            }
            return result;
        } catch { result.Dispose(); throw; }
    }

    public void Dispose() {
        foreach (Stream volume in _volumes) volume.Dispose();
        _volumes.Clear();
    }
}
