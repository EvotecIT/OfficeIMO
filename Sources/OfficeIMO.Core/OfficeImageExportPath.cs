using OfficeIMO.Core.Internal;
using System.Globalization;

namespace OfficeIMO.Drawing;

internal static class OfficeImageExportPath {
    internal static string NormalizeFile(string path, OfficeImageExportFormat format) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        string expectedExtension = format.GetFileExtension();
        string resolved = Path.GetFullPath(path);
        string extension = Path.GetExtension(resolved);
        if (string.IsNullOrEmpty(extension)) {
            resolved += expectedExtension;
        } else if (!format.HasFileExtension(extension)) {
            throw new ArgumentException(
                "Output path extension '" + extension + "' does not match the selected " + format +
                " format. Use " + expectedExtension + " or omit the extension.",
                nameof(path));
        }

        return resolved;
    }

    internal static string WriteAllBytes(
        string path,
        OfficeImageExportFormat format,
        byte[] bytes,
        OfficeFileConflictPolicy conflictPolicy) {
        ValidateConflictPolicy(conflictPolicy);
        return CommitAllBytes(NormalizeFile(path, format), bytes, conflictPolicy);
    }

    internal static Task<string> WriteAllBytesAsync(
        string path,
        OfficeImageExportFormat format,
        byte[] bytes,
        OfficeFileConflictPolicy conflictPolicy,
        CancellationToken cancellationToken) {
        ValidateConflictPolicy(conflictPolicy);
        return CommitAllBytesAsync(NormalizeFile(path, format), bytes, conflictPolicy, cancellationToken);
    }

    /// <summary>
    /// Writes <paramref name="bytes"/> to the full path <paramref name="resolved"/> under <paramref name="conflictPolicy"/>
    /// and returns the path written: the given one, or the first free numbered name for <see cref="OfficeFileConflictPolicy.Rename"/>.
    /// </summary>
    internal static string CommitAllBytes(string resolved, byte[] bytes, OfficeFileConflictPolicy conflictPolicy,
        CancellationToken cancellationToken = default) {
        ValidateConflictPolicy(conflictPolicy);
        cancellationToken.ThrowIfCancellationRequested();
        if (conflictPolicy != OfficeFileConflictPolicy.Rename) {
            OfficeFileCommit.WriteAllBytes(resolved, bytes, ToCommitPolicy(conflictPolicy));
            return resolved;
        }

        string stagingPath = OfficeFileCommit.StageAllBytesWithCancellation(resolved, bytes, cancellationToken);
        try {
            for (int suffix = 1; suffix < int.MaxValue; suffix++) {
                cancellationToken.ThrowIfCancellationRequested();
                string candidate = suffix == 1 ? resolved : CreateSuffixedPath(resolved, suffix);
                if (OfficeFileCommit.TryCommitTemporaryFileIfAbsent(stagingPath, candidate)) {
                    stagingPath = string.Empty;
                    return candidate;
                }
            }

            throw new IOException("Could not allocate a unique export destination.");
        } finally {
            OfficeFileCommit.DeleteIfExists(stagingPath);
        }
    }

    /// <summary>Asynchronous form of <see cref="CommitAllBytes"/>.</summary>
    internal static async Task<string> CommitAllBytesAsync(
        string resolved,
        byte[] bytes,
        OfficeFileConflictPolicy conflictPolicy,
        CancellationToken cancellationToken) {
        ValidateConflictPolicy(conflictPolicy);
        if (conflictPolicy != OfficeFileConflictPolicy.Rename) {
            await OfficeFileCommit.WriteAllBytesAsync(
                resolved,
                bytes,
                ToCommitPolicy(conflictPolicy),
                cancellationToken).ConfigureAwait(false);
            return resolved;
        }

        string stagingPath = await OfficeFileCommit.StageAllBytesAsync(
            resolved,
            bytes,
            cancellationToken).ConfigureAwait(false);
        try {
            for (int suffix = 1; suffix < int.MaxValue; suffix++) {
                cancellationToken.ThrowIfCancellationRequested();
                string candidate = suffix == 1 ? resolved : CreateSuffixedPath(resolved, suffix);
                if (OfficeFileCommit.TryCommitTemporaryFileIfAbsent(stagingPath, candidate)) {
                    stagingPath = string.Empty;
                    return candidate;
                }
            }

            throw new IOException("Could not allocate a unique export destination.");
        } finally {
            OfficeFileCommit.DeleteIfExists(stagingPath);
        }
    }

    internal static OfficeFileCommit.ConflictPolicy ToCommitPolicy(OfficeFileConflictPolicy policy) =>
        policy == OfficeFileConflictPolicy.Replace
            ? OfficeFileCommit.ConflictPolicy.Replace
            : OfficeFileCommit.ConflictPolicy.FailIfExists;

    private static void ValidateConflictPolicy(OfficeFileConflictPolicy policy) {
        if (!Enum.IsDefined(typeof(OfficeFileConflictPolicy), policy)) {
            throw new ArgumentOutOfRangeException(nameof(policy));
        }
    }

    private static string CreateSuffixedPath(string path, int suffix) {
        string? directory = Path.GetDirectoryName(path);
        if (string.IsNullOrEmpty(directory)) directory = Directory.GetCurrentDirectory();
        string baseName = Path.GetFileNameWithoutExtension(path);
        string extension = Path.GetExtension(path);
        return Path.Combine(directory, baseName + "-" + suffix.ToString(CultureInfo.InvariantCulture) + extension);
    }
}
