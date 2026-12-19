using OfficeIMO.Core.Internal;
namespace OfficeIMO;

internal static class OfficeFilePublisher {
    internal static async Task<string> PublishAsync(
        string stagingPath,
        string requestedPath,
        OfficeFileConflictPolicy policy,
        IOfficePublicationGuard? guard,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        switch (policy) {
            case OfficeFileConflictPolicy.Fail:
                await EnsurePublicationAllowedAsync(guard, requestedPath, false, cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                if (!OfficeFileCommit.TryCommitTemporaryFileIfAbsent(stagingPath, requestedPath))
                    throw new IOException("The output file already exists: " + requestedPath + ". Choose another path, or set FileConflict to Replace or Rename.");
                return requestedPath;
            case OfficeFileConflictPolicy.Replace:
                await EnsurePublicationAllowedAsync(guard, requestedPath, false, cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                OfficeFileCommit.CommitTemporaryFileAtomically(stagingPath, requestedPath);
                return requestedPath;
            case OfficeFileConflictPolicy.Rename:
                for (int suffix = 0; suffix < 10_000; suffix++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string candidate = suffix == 0 ? requestedPath : AddSuffix(requestedPath, suffix);
                    if (!await CanPublishAsync(guard, candidate, false, cancellationToken).ConfigureAwait(false)) continue;
                    if (Directory.Exists(candidate)) continue;
                    try {
                        if (OfficeFileCommit.TryCommitTemporaryFileIfAbsent(stagingPath, candidate)) return candidate;
                    } catch (IOException) when (Directory.Exists(candidate)) {
                        // A directory can claim the name after the precheck. Keep the staged artifact for the next suffix.
                    }
                }
                throw new IOException("No available numbered output path could be reserved.");
            default:
                throw new ArgumentOutOfRangeException(nameof(policy), policy, "Unsupported conflict policy.");
        }
    }
    internal static string AddSuffix(string path, int suffix) {
        string name = Path.GetFileName(path);
        string extension = name.EndsWith(Epub.EpubSaveOptions.KoboExtension, StringComparison.OrdinalIgnoreCase)
            ? name.Substring(name.Length - Epub.EpubSaveOptions.KoboExtension.Length) : Path.GetExtension(name);
        string stem = name.Substring(0, name.Length - extension.Length);
        return Path.Combine(Path.GetDirectoryName(path)!,
            stem + " (" + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture) + ")" + extension);
    }

    private static async Task<bool> CanPublishAsync(
        IOfficePublicationGuard? guard, string path, bool isDirectory, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        bool allowed = guard is null || await guard.CanPublishAsync(path, isDirectory, cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        return allowed;
    }

    private static async Task EnsurePublicationAllowedAsync(
        IOfficePublicationGuard? guard, string path, bool isDirectory, CancellationToken cancellationToken) {
        if (!await CanPublishAsync(guard, path, isDirectory, cancellationToken).ConfigureAwait(false)) {
            throw new IOException("The output destination is in use by the application: " + path);
        }
    }
}
