using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Owns the aggregate snapshot of an explicitly ordered legacy RAR volume set.</summary>
internal sealed class RarLegacyVolumeSources : IDisposable {
    private readonly ArchiveSpillStream _snapshot;

    private RarLegacyVolumeSources(ArchiveSpillStream snapshot, Stream[] volumes, bool? newNaming) {
        _snapshot = snapshot;
        Volumes = volumes;
        NewNaming = newNaming;
    }

    internal IReadOnlyList<Stream> Volumes { get; }
    internal long Length => _snapshot.Length;
    internal bool? NewNaming { get; }

    internal static RarLegacyVolumeSources Snapshot(IReadOnlyList<Stream> volumes, ArchiveLimits limits, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(volumes);
        int count = volumes.Count;
        ValidateCount(count);
        return Snapshot(count, i => volumes[i] ?? throw new ArgumentException("A legacy RAR volume stream cannot be null.", nameof(volumes)),
            leaveOpen: true, newNaming: null, limits, token);
    }

    internal static RarLegacyVolumeSources SnapshotPaths(IReadOnlyList<string> volumePaths, ArchiveLimits limits, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(volumePaths);
        ValidateCount(volumePaths.Count);
        string[] paths = volumePaths.ToArray();
        bool newNaming = CheckPaths(paths, token);
        return Snapshot(paths.Length, i => new FileStream(paths[i], FileMode.Open, FileAccess.Read, FileShare.Read),
            leaveOpen: false, newNaming, limits, token);
    }

    private static RarLegacyVolumeSources Snapshot(int count, Func<int, Stream> open, bool leaveOpen, bool? newNaming,
        ArchiveLimits limits, CancellationToken token) {
        var spool = new ArchiveSpillStream();
        try {
            var volumes = new Stream[count];
            var buffer = new byte[81920];
            for (int i = 0; i < count; i++) {
                token.ThrowIfCancellationRequested();
                Stream source = open(i);
                using var owned = leaveOpen ? null : source;
                long offset = spool.Length;
                ArchiveFormatReader.AppendSnapshot(source, spool, limits, buffer, token);
                volumes[i] = new SeekableReadWindowStream(spool, offset, spool.Length - offset);
            }
            return new RarLegacyVolumeSources(spool, volumes, newNaming);
        } catch { spool.Dispose(); throw; }
    }

    public void Dispose() => _snapshot.Dispose();

    private static bool CheckPaths(string[] paths, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(paths[0]);
        string first = Path.GetFileName(paths[0]);
        string stem = Path.GetFileNameWithoutExtension(first);
        string extension = Path.GetExtension(first);
        // Only the first volume can be a self-extracting file.
        if (!new[] { ".rar", ".exe", ".sfx" }.Contains(extension, StringComparer.OrdinalIgnoreCase) || stem.Length == 0)
            throw InvalidNames();
        int part = stem.LastIndexOf(".part", StringComparison.OrdinalIgnoreCase);
        string digits = part > 0 ? stem.Substring(part + 5) : string.Empty;
        // An old-naming stem can itself end in .partNN. Its first successor retains that stem.
        bool oldSuccessor = paths.Length > 1 &&
            string.Equals(Path.GetFileName(paths[1]), stem + ".r00", StringComparison.OrdinalIgnoreCase);
        bool newNaming = !oldSuccessor && digits.Length != 0 && digits.All(digit => digit is >= '0' and <= '9');
        if (newNaming && (digits.Length > 10 || !int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out int firstPart) ||
            firstPart != 1 || paths.Length.ToString(CultureInfo.InvariantCulture).Length > digits.Length))
            throw InvalidNames();
        if (!newNaming && paths.Length > 101) throw InvalidNames();
        for (int i = 1; i < paths.Length; i++) {
            token.ThrowIfCancellationRequested();
            ArgumentException.ThrowIfNullOrWhiteSpace(paths[i]);
            string expected = newNaming
                ? stem.Substring(0, part + 5) + (i + 1).ToString("D" + digits.Length, CultureInfo.InvariantCulture) + ".rar"
                : stem + ".r" + (i - 1).ToString("D2", CultureInfo.InvariantCulture);
            if (!string.Equals(Path.GetFileName(paths[i]), expected, StringComparison.OrdinalIgnoreCase))
                throw InvalidNames();
        }
        return newNaming;
    }

    private static void ValidateCount(int count) {
        if (count == 0) throw new ArgumentException("Supply at least one legacy RAR volume.");
        ArchiveLimits.Check(count, RarLegacyArchive.MaxVolumeCount, "MaxVolumeCount");
    }

    private static ArgumentException InvalidNames() =>
        new("Supply legacy RAR paths from the first volume in contiguous .partNN.rar or .rar/.rNN order. A self-extracting first volume can end in .exe or .sfx.", "volumePaths");
}
