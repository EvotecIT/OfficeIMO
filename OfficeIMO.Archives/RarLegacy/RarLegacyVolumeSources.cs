using System.Globalization;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Opens explicitly ordered volumes using shared snapshot and input limits.</summary>
internal static class RarLegacyVolumeSources {
    internal static Stream[] Snapshot(IReadOnlyList<Stream> volumes, ArchiveLimits limits, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(volumes);
        ValidateCount(volumes.Count);
        var snapshots = new List<Stream>(volumes.Count);
        long total = 0;
        try {
            for (int i = 0; i < volumes.Count; i++) {
                token.ThrowIfCancellationRequested();
                Stream source = volumes[i] ?? throw new ArgumentException("A legacy RAR volume stream cannot be null.", nameof(volumes));
                Stream snapshot = ArchiveReader.Snapshot(source, limits, token, limits.Input - total);
                snapshots.Add(snapshot);
                total += snapshot.Length;
            }
            return snapshots.ToArray();
        } catch {
            foreach (Stream snapshot in snapshots) snapshot.Dispose();
            throw;
        }
    }

    internal static T WithPaths<T>(IReadOnlyList<string> volumePaths, CancellationToken token,
        Func<IReadOnlyList<Stream>, bool, T> action) {
        ArgumentNullException.ThrowIfNull(volumePaths);
        ValidateCount(volumePaths.Count);
        string[] paths = volumePaths.ToArray();
        bool newNaming = CheckPaths(paths, token);
        var sources = new List<Stream>(paths.Length);
        try {
            foreach (string path in paths) {
                token.ThrowIfCancellationRequested();
                sources.Add(new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read));
            }
            return action(sources, newNaming);
        } finally {
            foreach (Stream source in sources) source.Dispose();
        }
    }

    private static bool CheckPaths(string[] paths, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(paths[0]);
        string first = Path.GetFileName(paths[0]);
        string stem = Path.GetFileNameWithoutExtension(first);
        if (!string.Equals(Path.GetExtension(first), ".rar", StringComparison.OrdinalIgnoreCase) || stem.Length == 0)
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
        new("Supply legacy RAR paths from the first volume in contiguous .partNN.rar or .rar/.rNN order.", "volumePaths");
}
