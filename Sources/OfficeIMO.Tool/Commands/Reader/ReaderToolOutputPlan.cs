using System.Text;

namespace OfficeIMO.Tool.Commands.Reader;

/// <summary>
/// Validates a complete set of prospective file and directory outputs in linear path-depth time.
/// </summary>
internal sealed class ReaderToolOutputPlan {
    private readonly string _conflictMessage;
    private readonly List<string> _filePaths = new();
    private readonly List<string> _directoryPaths = new();
    private readonly List<OutputGroup> _recoverableGroups = new();

    internal ReaderToolOutputPlan(string conflictMessage) {
        _conflictMessage = conflictMessage;
    }

    internal void AddFile(string path) => _filePaths.Add(path);

    internal void AddDirectory(string path) => _directoryPaths.Add(path);

    /// <summary>Registers a primary output and its optional exclusive asset subtree as one admission unit.</summary>
    internal void AddFileGroup(string primary, string? assets, Action<ReaderToolOutputException> unavailable) =>
        _recoverableGroups.Add(new OutputGroup(primary, assets, unavailable));

    internal void Validate(CancellationToken cancellationToken) {
        try {
            var root = new PathNode();
            var physicalFileIdentities = new HashSet<string>(StringComparer.Ordinal);
            var pathKeyNormalizer = new PathKeyNormalizer();
            foreach (string filePath in _filePaths) {
                cancellationToken.ThrowIfCancellationRequested();
                AddFile(root, physicalFileIdentities, PrepareFile(filePath, pathKeyNormalizer));
            }

            foreach (OutputGroup group in _recoverableGroups) {
                cancellationToken.ThrowIfCancellationRequested();
                PreparedFile primary;
                PreparedFile? assets;
                try {
                    primary = PrepareFile(group.Primary, pathKeyNormalizer);
                    assets = group.Assets == null ? null : PrepareFile(group.Assets, pathKeyNormalizer);
                } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException) {
                    group.Unavailable(new ReaderToolOutputException("Could not validate planned output '" + group.Primary + "'.", exception));
                    continue;
                }

                // Both destinations are inspected before admitting either one. Collisions remain global errors.
                AddFile(root, physicalFileIdentities, primary);
                if (assets is PreparedFile assetDirectory) AddFile(root, physicalFileIdentities, assetDirectory);
            }

            foreach (string directoryPath in _directoryPaths) {
                cancellationToken.ThrowIfCancellationRequested();
                string fullPath = Path.GetFullPath(directoryPath);
                EnsureDirectoryDoesNotDescendFromFile(
                    root,
                    pathKeyNormalizer.Normalize(fullPath),
                    fullPath);
            }
        } catch (ReaderToolOutputException) {
            throw;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new ReaderToolOutputException("Could not validate planned output paths.", exception);
        }
    }

    private static PreparedFile PrepareFile(string path, PathKeyNormalizer normalizer) {
        string fullPath = Path.GetFullPath(path);
        string? identity = File.Exists(fullPath) ? OfficeImoToolPathSafety.GetPhysicalIdentityKey(fullPath) : null;
        return new PreparedFile(fullPath, normalizer.Normalize(fullPath), identity);
    }

    private void AddFile(PathNode root, HashSet<string> physicalFileIdentities, PreparedFile file) {
        if (file.Identity != null && !physicalFileIdentities.Add(file.Identity)) ThrowConflict(file.FullPath);
        AddFile(root, file.NormalizedPath, file.FullPath);
    }

    private void AddFile(PathNode root, string normalizedPath, string originalPath) {
        var visited = new List<PathNode>();
        PathNode node = root;
        visited.Add(node);
        foreach (string segment in GetSegments(normalizedPath)) {
            if (node.FilePath != null) ThrowConflict(originalPath);
            if (!node.Children.TryGetValue(segment, out PathNode? child)) {
                child = new PathNode();
                node.Children.Add(segment, child);
            }
            node = child;
            visited.Add(node);
        }

        if (node.FirstFilePath != null) ThrowConflict(originalPath);
        node.FilePath = originalPath;
        foreach (PathNode visitedNode in visited) {
            visitedNode.FirstFilePath ??= originalPath;
        }
    }

    private void EnsureDirectoryDoesNotDescendFromFile(
        PathNode root,
        string normalizedPath,
        string originalPath) {
        PathNode node = root;
        foreach (string segment in GetSegments(normalizedPath)) {
            if (node.FilePath != null) ThrowDirectoryConflict(originalPath);
            if (!node.Children.TryGetValue(segment, out PathNode? child)) return;
            node = child;
        }
        if (node.FilePath != null) ThrowDirectoryConflict(originalPath);
    }

    private static IEnumerable<string> GetSegments(string path) =>
        path.Split(
            new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar },
            StringSplitOptions.RemoveEmptyEntries);

    private void ThrowConflict(string path) =>
        throw new ReaderToolOutputException(_conflictMessage + Path.GetFullPath(path));

    private static void ThrowDirectoryConflict(string path) =>
        throw new ReaderToolOutputException(
            "A planned output directory conflicts with a planned output file: " + Path.GetFullPath(path));

    private sealed record OutputGroup(string Primary, string? Assets, Action<ReaderToolOutputException> Unavailable);
    private readonly record struct PreparedFile(string FullPath, string NormalizedPath, string? Identity);

    private sealed class PathNode {
        internal Dictionary<string, PathNode> Children { get; } = new(StringComparer.Ordinal);
        internal string? FilePath { get; set; }
        internal string? FirstFilePath { get; set; }
    }

    private sealed class PathKeyNormalizer {
        private readonly Dictionary<string, bool> _normalizationBehavior = new(StringComparer.Ordinal);

        internal string Normalize(string path) {
            string key = OfficeImoToolPathSafety.NormalizePath(path);
            string directory = FindExistingDirectory(path);
            string directoryKey = OfficeImoToolPathSafety.NormalizePath(directory);
            if (!_normalizationBehavior.TryGetValue(directoryKey, out bool normalizeUnicode)) {
                normalizeUnicode = DetectUnicodeNormalizationAliases(directory);
                _normalizationBehavior.Add(directoryKey, normalizeUnicode);
            }
            return normalizeUnicode ? key.Normalize(NormalizationForm.FormC) : key;
        }

        private static string FindExistingDirectory(string path) {
            string? candidate = Directory.Exists(path) ? path : Path.GetDirectoryName(path);
            while (!string.IsNullOrEmpty(candidate) && !Directory.Exists(candidate)) {
                string? parent = Path.GetDirectoryName(candidate);
                if (string.IsNullOrEmpty(parent) || string.Equals(parent, candidate, StringComparison.Ordinal)) break;
                candidate = parent;
            }
            if (string.IsNullOrEmpty(candidate) || !Directory.Exists(candidate)) {
                throw new DirectoryNotFoundException("No existing parent directory was found for '" + path + "'.");
            }
            return candidate;
        }

        private static bool DetectUnicodeNormalizationAliases(string directory) {
            string probeName = ".officeimo-normalization-plan-" + Guid.NewGuid().ToString("N") + "-\u00e9";
            string alternateName = probeName.Normalize(NormalizationForm.FormD);
            string probePath = Path.Combine(directory, probeName);
            string alternatePath = Path.Combine(directory, alternateName);
            using (new FileStream(
                       probePath,
                       FileMode.CreateNew,
                       FileAccess.Write,
                       FileShare.Delete,
                       bufferSize: 1,
                       FileOptions.DeleteOnClose)) {
                return File.Exists(alternatePath);
            }
        }
    }
}
