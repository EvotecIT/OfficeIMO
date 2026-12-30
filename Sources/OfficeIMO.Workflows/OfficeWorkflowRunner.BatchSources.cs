using OfficeIMO.Internal;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    /// <summary>
    /// The files that an output must not replace: every selected local source of a batch, or every output it already published.
    /// Each file is looked up once, so checking an output costs the same in a batch of ten as in a batch of ten thousand.
    /// </summary>
    /// <remarks>
    /// A destination is refused when it is the same file, also through a link, or lies where a file was selected, also after
    /// that file was moved or replaced. Nothing is published once a selected file that was missing at the start appears, because
    /// that file was never compared with the outputs.
    /// </remarks>
    private sealed class WorkflowFileIndex {
        private readonly HashSet<string> _files = new(StringComparer.Ordinal);
        private readonly HashSet<string> _folders = new(StringComparer.Ordinal);
        private readonly HashSet<string> _visitedFolders = new(StringComparer.Ordinal);
        private readonly List<string> _missingSources = new();

        internal void AddSource(string location) {
            Add(location);
            if (OfficeStorageIdentity.GetLocalPath(location) is { } local && !Exists(local)) _missingSources.Add(local);
        }

        internal void Add(string location) {
            if (OfficeStorageIdentity.GetLocalPath(location) is not { } local) {
                _files.Add(OfficeStorageIdentity.Normalize(location));
                return;
            }
            try {
                string physical = OfficePathIdentity.ResolvePhysicalPath(local);
                _files.Add(OfficePathIdentity.GetPathIdentityKey(physical));
                _files.Add(PlaceKey(physical));
                for (string? folder = Path.GetDirectoryName(physical); folder is not null && _visitedFolders.Add(folder); folder = Path.GetDirectoryName(folder)) {
                    _folders.Add(OfficePathIdentity.GetPathIdentityKey(folder));
                    _folders.Add(PlaceKey(folder));
                }
            } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
                // A file that cannot be inspected fails its own request. Its place stays protected from the others.
                _files.Add(PlaceKey(local));
            }
        }

        internal bool IsSeparate(string path, bool isDirectory) {
            if (_missingSources.Exists(Exists)) throw new IOException("A selected source that was missing appeared while the batch was running.");
            if (OfficeStorageIdentity.GetLocalPath(path) is not { } local) return !_files.Contains(OfficeStorageIdentity.Normalize(path));
            string physical = OfficePathIdentity.ResolvePhysicalPath(local);
            string identity = OfficePathIdentity.GetPathIdentityKey(physical), place = PlaceKey(physical);
            if (_files.Contains(identity) || _files.Contains(place)) return false;
            return !isDirectory || !_folders.Contains(identity) && !_folders.Contains(place);
        }

        private static bool Exists(string path) => File.Exists(path) || Directory.Exists(path);

        private static string PlaceKey(string physicalPath) => "place:" + OfficePathIdentity.Normalize(physicalPath,
            caseInsensitive: !System.Runtime.InteropServices.RuntimeInformation.IsOSPlatform(System.Runtime.InteropServices.OSPlatform.Linux));
    }

    private sealed class SeparateFilePublicationGuard(WorkflowFileIndex files, IOfficePublicationGuard? host) : IOfficePublicationGuard {
        public async Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken token) {
            if (!files.IsSeparate(path, isDirectory)) return false;
            if (host is not null && !await host.CanPublishAsync(path, isDirectory, token).ConfigureAwait(false)) return false;
            token.ThrowIfCancellationRequested();
            return files.IsSeparate(path, isDirectory);
        }
    }
}
