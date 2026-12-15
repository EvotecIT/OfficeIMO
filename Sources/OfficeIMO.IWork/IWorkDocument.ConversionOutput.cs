using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.IWork;

public sealed partial class IWorkSourceDocument {
    /// <summary>Rejects the opened source and its bundle members, including files moved since capture.</summary>
    internal string GetConversionDestination(string path, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        if (IsSourceDestination(destination, token)) {
            throw new ArgumentException("The conversion destination must be separate from the iWork source package.", nameof(path));
        }
        return destination;
    }

    internal OfficeConversionReport SaveConverted(OfficeConversionReport report, string requestedPath, byte[] bytes,
        IWorkConversionOptions options, CancellationToken token) {
        if (_sourceIdentity is null) return OfficeConversionOutput.Save(report, requestedPath, bytes, options, token);
        string destination = ResolveConversionDestination(requestedPath, token);
        // A renamed save only creates new files, so it cannot replace a source entry.
        if (options.FileConflict == OfficeFileConflictPolicy.Rename) {
            return InRequestedFolder(OfficeConversionOutput.Save(report, destination, bytes, options, token), requestedPath);
        }
        OfficeConversionFailures.Run(report, () => {
            OfficeOutputBytes.Check(bytes, options);
            OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict), destination);
            string staged = OfficeFileCommit.StageAllBytesWithCancellation(destination, bytes, token);
            try {
                CommitConversionOutput(staged, destination, options.FileConflict, token);
            } finally {
                OfficeFileCommit.DeleteIfExists(staged);
            }
        });
        return OfficeConversionOutput.WithPath(report, requestedPath);
    }

    internal async Task<OfficeConversionReport> SaveConvertedAsync(OfficeConversionReport report, string requestedPath,
        byte[] bytes, IWorkConversionOptions options, CancellationToken token) {
        if (_sourceIdentity is null) {
            return await OfficeConversionOutput.SaveAsync(report, requestedPath, bytes, options, token).ConfigureAwait(false);
        }
        string destination = ResolveConversionDestination(requestedPath, token);
        if (options.FileConflict == OfficeFileConflictPolicy.Rename) {
            return InRequestedFolder(await OfficeConversionOutput.SaveAsync(report, destination, bytes, options, token).ConfigureAwait(false), requestedPath);
        }
        await OfficeConversionFailures.RunAsync(report, async () => {
            OfficeOutputBytes.Check(bytes, options);
            OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict), destination);
            string staged = await OfficeFileCommit.StageAllBytesAsync(destination, bytes, token).ConfigureAwait(false);
            try {
                CommitConversionOutput(staged, destination, options.FileConflict, token);
            } finally {
                OfficeFileCommit.DeleteIfExists(staged);
            }
        }).ConfigureAwait(false);
        return OfficeConversionOutput.WithPath(report, requestedPath);
    }

    // The file is saved through the resolved folder; the report names it in the folder the caller asked for.
    private static OfficeConversionReport InRequestedFolder(OfficeConversionReport report, string requestedPath) =>
        OfficeConversionOutput.WithPath(report, Path.Combine(Path.GetDirectoryName(requestedPath)!, Path.GetFileName(report.OutputPath!)));

    private string ResolveConversionDestination(string path, CancellationToken token) {
        string parent = Path.GetDirectoryName(path) ?? throw new ArgumentException("The destination requires a parent directory.", nameof(path));
        return GetConversionDestination(Path.Combine(OfficePathIdentity.ResolvePhysicalPath(parent), Path.GetFileName(path)), token);
    }

    private void CommitConversionOutput(string staged, string destination, OfficeFileConflictPolicy conflict, CancellationToken token) {
        GetConversionDestination(destination, token);
        if (conflict == OfficeFileConflictPolicy.Fail || !File.Exists(destination)) {
            OfficeFileCommit.PublishGuardedFileIfAbsent(staged, destination);
            return;
        }
        // Check the actual displaced file before discarding it. A rename can change the
        // destination after validation even though the same path was used to stage the output.
        if (!OfficeFileCommit.TryCommitTemporaryFileWithDisplacedValidation(staged, destination,
                displaced => !IsSourceDestination(displaced, token),
                installed => GetConversionDestination(installed, token))) {
            throw new IOException("A captured iWork source entry moved into the conversion destination during publication.");
        }
    }

    private bool IsSourceDestination(string destination, CancellationToken token) {
        if (_sourceIdentity is { } identity && OfficePathIdentity.IsAtOrWithinIdentity(destination, identity)
            || FilePath is { } source && OfficePathIdentity.AreEquivalent(source, destination)) return true;
        if (SourceDirectoryPath is not { } bundle) return false;
        if (OfficePathIdentity.IsSameOrDescendant(destination, bundle)) return true;
        if (!OfficePathIdentity.TryGetPathMetadata(OfficePathIdentity.ResolvePhysicalPath(destination), out OfficeFileMetadata output)) return false;
        foreach (OfficePhysicalFileIdentity member in _sourceMemberIdentities) {
            token.ThrowIfCancellationRequested();
            if (OfficePathIdentity.AreIdentitiesEquivalent(member, output.Identity)) return true;
        }
        return false;
    }
}
